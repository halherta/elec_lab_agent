"""
docx_builder.py
Builds professional Electronics Lab Sheets in .docx format using python-docx.

Equation pipeline (reliable, Word-native):
  LaTeX  ->  pandoc --mathml  ->  extract <m:oMath> XML  ->  inject into paragraph

pandoc is the single source of truth for OMML generation - it produces the same
high-quality math that Word itself would write.  Results are LRU-cached so each
unique equation is only converted once per session (~110ms first call, 0ms after).
"""

import re
import subprocess
import zipfile
import tempfile
import os
from functools import lru_cache
from pathlib import Path
from lxml import etree

from docx import Document
from docx.shared import Inches, Pt, RGBColor, Twips
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE

# ── Namespaces ─────────────────────────────────────────────────────────────────
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# ── Colour palette ─────────────────────────────────────────────────────────────
C_NAVY  = RGBColor(0x1F, 0x49, 0x7D)
C_STEEL = RGBColor(0x2E, 0x74, 0xB5)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_DGREY = RGBColor(0x60, 0x60, 0x60)


# =============================================================================
# Equation engine  -  pandoc-based, LRU-cached
# =============================================================================

@lru_cache(maxsize=512)
def _pandoc_omml_str(latex: str, display: bool) -> str | None:
    """
    Convert one LaTeX expression to a raw <m:oMath>...</m:oMath> XML string
    using pandoc.  Cached - each unique expression costs one pandoc call.
    """
    md_src = f"$$\n{latex}\n$$" if display else f"${latex}$"

    md_fd, md_path = tempfile.mkstemp(suffix=".md")
    docx_path = md_path.replace(".md", ".docx")
    try:
        with os.fdopen(md_fd, "w") as fh:
            fh.write(md_src)

        result = subprocess.run(
            ["pandoc", md_path, "-f", "markdown",
             "-t", "docx", "--mathml", "-o", docx_path],
            capture_output=True, timeout=20,
        )
        if result.returncode != 0:
            return None

        with zipfile.ZipFile(docx_path) as zf:
            doc_xml = zf.read("word/document.xml").decode("utf-8")

        match = re.search(r"<m:oMath>.*?</m:oMath>", doc_xml, re.DOTALL)
        return match.group(0) if match else None

    except Exception:
        return None
    finally:
        if os.path.exists(md_path):
            os.unlink(md_path)
        if os.path.exists(docx_path):
            os.unlink(docx_path)


def latex_to_omml(latex: str, display: bool = True) -> etree._Element | None:
    """
    Return a parsed <m:oMath> lxml element ready to append to a paragraph.
    Returns None on failure (caller should fall back to plain text).
    """
    raw = _pandoc_omml_str(latex.strip(), display)
    if raw is None:
        return None
    wrapped = f'<root xmlns:m="{M_NS}">{raw}</root>'
    try:
        root = etree.fromstring(wrapped.encode("utf-8"))
        return root[0]
    except etree.XMLSyntaxError:
        return None


def _make_omml_para(omath_el: etree._Element) -> etree._Element:
    """Wrap an <m:oMath> in a centred <m:oMathPara> for display equations."""
    wrapped = (
        f'<root xmlns:m="{M_NS}">'
        '<m:oMathPara>'
        '<m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>'
        '</m:oMathPara>'
        '</root>'
    )
    root = etree.fromstring(wrapped.encode())
    para_el = root[0]
    para_el.append(omath_el)
    return para_el


def _fallback_run(para, latex: str) -> None:
    """Insert raw LaTeX as red italic text when conversion fails."""
    run = para.add_run(f"[{latex}]")
    run.font.italic    = True
    run.font.color.rgb = RGBColor(0xCC, 0x00, 0x00)


# =============================================================================
# Document-level XML helpers
# =============================================================================

def _set_cell_bg(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex_color)
    tcPr.append(shd)


def _set_cell_borders(cell, color: str = "AAAAAA", sz: int = 4) -> None:
    tcPr  = cell._tc.get_or_add_tcPr()
    tcBdr = OxmlElement("w:tcBorders")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"),   "single")
        el.set(qn("w:sz"),    str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        tcBdr.append(el)
    tcPr.append(tcBdr)


def _set_cell_margins(cell, top=80, bottom=80, left=120, right=120) -> None:
    tcPr  = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom),
                      ("left", left), ("right", right)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"),    str(val))
        el.set(qn("w:type"), "dxa")
        tcMar.append(el)
    tcPr.append(tcMar)


def _para_spacing(para, before: int = 0, after: int = 60) -> None:
    pPr = para._p.get_or_add_pPr()
    sp  = OxmlElement("w:spacing")
    sp.set(qn("w:before"), str(before))
    sp.set(qn("w:after"),  str(after))
    pPr.append(sp)


def _para_shade(para, hex_fill: str) -> None:
    pPr = para._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex_fill)
    pPr.append(shd)


def _para_indent(para, left_dxa: int) -> None:
    pPr = para._p.get_or_add_pPr()
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), str(left_dxa))
    pPr.append(ind)


def _hr(doc, color: str = "1F497D", sz: int = 12) -> None:
    """A paragraph whose bottom border acts as a horizontal rule."""
    p   = doc.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bot  = OxmlElement("w:bottom")
    bot.set(qn("w:val"),   "single")
    bot.set(qn("w:sz"),    str(sz))
    bot.set(qn("w:space"), "1")
    bot.set(qn("w:color"), color)
    pBdr.append(bot)
    pPr.append(pBdr)
    _para_spacing(p, 0, 0)


def _answer_lines(doc, n: int = 4, spacing: int = 320) -> None:
    """Insert n ruled answer lines."""
    for _ in range(n):
        p   = doc.add_paragraph()
        pPr = p._p.get_or_add_pPr()
        pBdr = OxmlElement("w:pBdr")
        bot  = OxmlElement("w:bottom")
        bot.set(qn("w:val"),   "single")
        bot.set(qn("w:sz"),    "4")
        bot.set(qn("w:space"), "1")
        bot.set(qn("w:color"), "BBBBBB")
        pBdr.append(bot)
        pPr.append(pBdr)
        _para_spacing(p, 0, spacing)


# =============================================================================
# Paragraph builders that handle inline $...$ equations
# =============================================================================

def _add_mixed_paragraph(doc, text: str,
                         font_size: float = 10,
                         font_name: str = "Calibri",
                         bold: bool = False,
                         color: RGBColor | None = None,
                         indent_left: int = 0,
                         before: int = 0,
                         after: int = 60,
                         alignment=WD_ALIGN_PARAGRAPH.LEFT) -> None:
    """
    Add a paragraph that may contain inline equations delimited by $...$.
    Text runs and oMath elements are interleaved inside the same <w:p>.
    """
    parts = re.split(r"\$(.+?)\$", text)
    para  = doc.add_paragraph()
    para.alignment = alignment
    _para_spacing(para, before, after)
    if indent_left:
        _para_indent(para, indent_left)

    for i, part in enumerate(parts):
        if not part:
            continue
        if i % 2 == 0:
            run = para.add_run(part)
            run.font.name = font_name
            run.font.size = Pt(font_size)
            run.font.bold = bold
            if color:
                run.font.color.rgb = color
        else:
            omml = latex_to_omml(part, display=False)
            if omml is not None:
                para._p.append(omml)
            else:
                _fallback_run(para, part)


def _add_display_equation(doc, latex: str,
                          caption: str = "",
                          label: str = "") -> None:
    """Centred display equation with optional equation number and caption."""
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _para_spacing(para, 60, 20)

    omml = latex_to_omml(latex, display=True)
    if omml is not None:
        para._p.append(_make_omml_para(omml))
    else:
        _fallback_run(para, latex)

    if caption or label:
        cp  = doc.add_paragraph()
        lbl = f"({label})\u2002" if label else ""
        run = cp.add_run(f"{lbl}{caption}")
        run.font.italic    = True
        run.font.size      = Pt(9)
        run.font.color.rgb = C_DGREY
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _para_spacing(cp, 0, 80)


# =============================================================================
# Section heading helpers
# =============================================================================

def _h1(doc, text: str) -> None:
    """Navy filled banner - Section level 1."""
    p   = doc.add_paragraph()
    run = p.add_run(text.upper())
    run.font.name      = "Calibri"
    run.font.size      = Pt(11)
    run.font.bold      = True
    run.font.color.rgb = C_WHITE
    _para_shade(p, "1F497D")
    _para_indent(p, 120)
    _para_spacing(p, 120, 60)


def _h2(doc, text: str) -> None:
    """Steel-blue sub-heading - Section level 2."""
    _hr(doc, color="2E74B5", sz=6)
    p   = doc.add_paragraph()
    run = p.add_run(text)
    run.font.name      = "Calibri"
    run.font.size      = Pt(10.5)
    run.font.bold      = True
    run.font.color.rgb = C_STEEL
    _para_spacing(p, 40, 30)


def _h3(doc, text: str) -> None:
    """Navy italic heading - Section level 3."""
    p   = doc.add_paragraph()
    run = p.add_run(text)
    run.font.name      = "Calibri"
    run.font.size      = Pt(10)
    run.font.bold      = True
    run.font.italic    = True
    run.font.color.rgb = C_NAVY
    _para_spacing(p, 40, 20)


# =============================================================================
# Main builder class
# =============================================================================

class LabDocumentBuilder:
    """
    Converts a structured lab dict (from the LLM) into a .docx file.

    Expected lab dict schema:
    {
      "title":        str,
      "course":       str,
      "lab_number":   str | int,
      "duration":     str,
      "institution":  str,
      "objectives":   [str, ...],
      "background": [
        {"type": "text",              "content": str},
        {"type": "equation",          "latex": str, "caption": str, "label": str},
        {"type": "heading",           "content": str},
        {"type": "figure_placeholder","caption": str},
      ],
      "pre_lab":    [str, ...],
      "equipment":  [{"name": str, "spec": str, "qty": int} | str, ...],
      "procedure":  [{"step": str, "equations": [str, ...]} | str, ...],
      "data_tables":[{"title": str, "headers": [str], "rows": int, "units": [str]}, ...],
      "questions":  [str, ...],
      "conclusion_prompt": str,
    }
    """

    F_BODY = "Calibri"
    F_HEAD = "Calibri"

    def __init__(self, output_path: str):
        self.output_path = output_path
        self.doc = Document()
        self._setup_page()
        self._setup_styles()

    def _setup_page(self) -> None:
        sec = self.doc.sections[0]
        sec.page_width   = Inches(8.5)
        sec.page_height  = Inches(11)
        sec.left_margin  = sec.right_margin  = Inches(1.0)
        sec.top_margin   = sec.bottom_margin = Inches(1.0)

    def _setup_styles(self) -> None:
        normal = self.doc.styles["Normal"]
        normal.font.name = self.F_BODY
        normal.font.size = Pt(10)

    # ── Header banner ────────────────────────────────────────────────────────

    def _build_header(self, lab: dict) -> None:
        inst   = lab.get("institution", "Department of Electrical Engineering")
        course = lab.get("course", "Electronics Lab")
        labno  = lab.get("lab_number", "")
        title  = lab.get("title", "Untitled Lab")

        p = self.doc.add_paragraph()
        r = p.add_run(inst.upper())
        r.font.name = self.F_HEAD; r.font.size = Pt(9)
        r.font.bold = True; r.font.color.rgb = C_NAVY
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _para_spacing(p, 0, 20)

        p2 = self.doc.add_paragraph()
        r2 = p2.add_run(f"{course}  \u00b7  LAB {labno}")
        r2.font.name = self.F_HEAD; r2.font.size = Pt(10)
        r2.font.bold = True; r2.font.color.rgb = C_STEEL
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _para_spacing(p2, 0, 40)

        p3 = self.doc.add_paragraph()
        r3 = p3.add_run(title)
        r3.font.name = self.F_HEAD; r3.font.size = Pt(16)
        r3.font.bold = True; r3.font.color.rgb = C_NAVY
        p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _para_spacing(p3, 0, 40)

        _hr(self.doc, color="1F497D", sz=18)

        # Metadata row
        tbl = self.doc.add_table(rows=2, cols=4)
        tbl.style     = "Table Grid"
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        labels = ["Duration", "Date", "Student Name", "Student ID"]
        vals   = [lab.get("duration", "2 Hours"), "_____________________",
                  "_____________________", "___________"]
        widths = [Inches(1.3), Inches(1.8), Inches(3.0), Inches(2.0)]

        for i, (lbl, val, w) in enumerate(zip(labels, vals, widths)):
            hc = tbl.rows[0].cells[i]
            dc = tbl.rows[1].cells[i]
            hc.width = dc.width = w
            _set_cell_bg(hc, "1F497D")
            _set_cell_borders(hc, "FFFFFF", 4)
            _set_cell_borders(dc, "AAAAAA", 4)
            _set_cell_margins(hc); _set_cell_margins(dc)
            hp = hc.paragraphs[0]
            hr = hp.add_run(lbl)
            hr.font.bold = True; hr.font.color.rgb = C_WHITE
            hr.font.name = self.F_HEAD; hr.font.size = Pt(9)
            hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            dp = dc.paragraphs[0]
            dr = dp.add_run(val)
            dr.font.name = self.F_BODY; dr.font.size = Pt(10)
            dp.alignment = WD_ALIGN_PARAGRAPH.CENTER

        self.doc.add_paragraph()

    # ── Objectives ───────────────────────────────────────────────────────────

    def _build_objectives(self, items: list) -> None:
        _h1(self.doc, "1. Learning Objectives")
        for obj in items:
            _add_mixed_paragraph(self.doc, obj, indent_left=240,
                                 before=0, after=50)

    # ── Background ───────────────────────────────────────────────────────────

    def _build_background(self, blocks: list) -> None:
        _h1(self.doc, "2. Background Theory")
        eq_n = 1
        for block in blocks:
            btype = block.get("type", "text")
            if btype == "text":
                _add_mixed_paragraph(self.doc, block.get("content", ""),
                                     after=80)
            elif btype == "equation":
                lbl = block.get("label", str(eq_n))
                _add_display_equation(self.doc,
                                      block.get("latex", ""),
                                      block.get("caption", ""),
                                      lbl)
                eq_n += 1
            elif btype == "heading":
                _h2(self.doc, block.get("content", ""))
            elif btype == "figure_placeholder":
                self._figure_box(block.get("caption", "Figure"))

    def _figure_box(self, caption: str) -> None:
        tbl = self.doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = tbl.rows[0].cells[0]
        cell.width = Inches(5.0)
        _set_cell_bg(cell, "F0F4F8")
        _set_cell_borders(cell, "AAAAAA", 6)
        _set_cell_margins(cell, 200, 200, 200, 200)
        p   = cell.paragraphs[0]
        run = p.add_run(f"[ Figure: {caption} ]")
        run.font.italic    = True
        run.font.size      = Pt(9)
        run.font.color.rgb = RGBColor(0x80, 0x80, 0x80)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for _ in range(4):
            _para_spacing(cell.add_paragraph(), 0, 0)
        self.doc.add_paragraph()

    # ── Pre-lab ──────────────────────────────────────────────────────────────

    def _build_prelab(self, questions: list) -> None:
        if not questions:
            return
        _h1(self.doc, "3. Pre-Lab Questions")
        note = self.doc.add_paragraph()
        nr   = note.add_run(
            "Complete these questions BEFORE the lab session and bring "
            "your answers to class."
        )
        nr.font.italic = True; nr.font.size = Pt(9)
        nr.font.color.rgb = C_STEEL
        _para_spacing(note, 0, 80)

        for i, q in enumerate(questions, 1):
            _add_mixed_paragraph(self.doc, f"Q{i}.  {q}",
                                 before=40, after=10)
            tbl  = self.doc.add_table(rows=1, cols=1)
            tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
            cell = tbl.rows[0].cells[0]
            cell.width = Inches(6.5)
            _set_cell_bg(cell, "FAFAFA")
            _set_cell_borders(cell, "CCCCCC", 4)
            _set_cell_margins(cell)
            for _ in range(4):
                cell.add_paragraph()
            self.doc.add_paragraph()

    # ── Equipment ────────────────────────────────────────────────────────────

    def _build_equipment(self, items: list) -> None:
        if not items:
            return
        _h1(self.doc, "4. Equipment & Components")

        tbl = self.doc.add_table(rows=1, cols=3)
        tbl.style     = "Table Grid"
        tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
        headers = ["Item / Component", "Specification / Part Number", "Qty"]
        widths  = [Inches(2.8), Inches(4.2), Inches(0.9)]

        for i, (h, w) in enumerate(zip(headers, widths)):
            cell = tbl.rows[0].cells[i]
            cell.width = w
            _set_cell_bg(cell, "1F497D")
            _set_cell_borders(cell, "FFFFFF", 4)
            _set_cell_margins(cell)
            p   = cell.paragraphs[0]
            run = p.add_run(h)
            run.font.bold = True; run.font.color.rgb = C_WHITE
            run.font.name = self.F_HEAD; run.font.size = Pt(9.5)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        for j, item in enumerate(items):
            row = tbl.add_row()
            bg  = "F2F2F2" if j % 2 == 0 else "FFFFFF"
            if isinstance(item, str):
                name, spec, qty = item, "", "1"
            else:
                name = item.get("name", "")
                spec = item.get("spec", "")
                qty  = str(item.get("qty", 1))
            for k, (val, w) in enumerate(zip([name, spec, qty], widths)):
                cell = row.cells[k]
                cell.width = w
                _set_cell_bg(cell, bg)
                _set_cell_borders(cell, "CCCCCC", 4)
                _set_cell_margins(cell)
                p   = cell.paragraphs[0]
                run = p.add_run(val)
                run.font.name = self.F_BODY; run.font.size = Pt(10)
                if k == 2:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        self.doc.add_paragraph()

    # ── Procedure ────────────────────────────────────────────────────────────

    def _build_procedure(self, steps: list) -> None:
        if not steps:
            return
        _h1(self.doc, "5. Procedure")

        for i, step in enumerate(steps, 1):
            text = step if isinstance(step, str) else step.get("step", "")
            eqs  = [] if isinstance(step, str) else step.get("equations", [])

            p    = self.doc.add_paragraph()
            bold = p.add_run(f"Step {i}:\u2003")
            bold.font.bold = True; bold.font.name = self.F_HEAD
            bold.font.size = Pt(10); bold.font.color.rgb = C_NAVY

            parts = re.split(r"\$(.+?)\$", text)
            for pi, part in enumerate(parts):
                if not part:
                    continue
                if pi % 2 == 0:
                    run = p.add_run(part)
                    run.font.name = self.F_BODY; run.font.size = Pt(10)
                else:
                    omml = latex_to_omml(part, display=False)
                    if omml is not None:
                        p._p.append(omml)
                    else:
                        _fallback_run(p, part)
            _para_spacing(p, 40, 20)

            for eq in eqs:
                _add_display_equation(self.doc, eq)

    # ── Data tables ──────────────────────────────────────────────────────────

    def _build_data_tables(self, tables: list) -> None:
        if not tables:
            return
        _h1(self.doc, "6. Data Collection & Results")

        for tdef in tables:
            title   = tdef.get("title", "Data Table")
            headers = tdef.get("headers", [])
            n_rows  = int(tdef.get("rows", 6))
            units   = tdef.get("units", [])

            pt  = self.doc.add_paragraph()
            rt  = pt.add_run(f"Table: {title}")
            rt.font.bold = True; rt.font.name = self.F_HEAD
            rt.font.size = Pt(10); rt.font.color.rgb = C_NAVY
            _para_spacing(pt, 80, 20)

            n_cols = len(headers) if headers else 4
            col_w  = Inches(6.5 / n_cols)

            tbl = self.doc.add_table(rows=1, cols=n_cols)
            tbl.style     = "Table Grid"
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

            # Header row
            for j, h in enumerate(headers):
                cell = tbl.rows[0].cells[j]
                cell.width = col_w
                _set_cell_bg(cell, "2E74B5")
                _set_cell_borders(cell, "FFFFFF", 4)
                _set_cell_margins(cell)
                p   = cell.paragraphs[0]
                run = p.add_run(h)
                run.font.bold = True; run.font.color.rgb = C_WHITE
                run.font.name = self.F_HEAD; run.font.size = Pt(9)
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER

            # Units sub-row
            if units:
                urow = tbl.add_row()
                for j in range(n_cols):
                    cell = urow.cells[j]
                    cell.width = col_w
                    _set_cell_bg(cell, "D6E4F0")
                    _set_cell_borders(cell, "AAAAAA", 4)
                    _set_cell_margins(cell)
                    p   = cell.paragraphs[0]
                    run = p.add_run(units[j] if j < len(units) else "")
                    run.font.italic = True
                    run.font.size   = Pt(9); run.font.color.rgb = C_NAVY
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

            # Empty data rows
            for ri in range(n_rows):
                row = tbl.add_row()
                bg  = "FFFFFF" if ri % 2 == 0 else "F9F9F9"
                row.height      = Twips(360)
                row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
                for j in range(n_cols):
                    cell = row.cells[j]
                    cell.width = col_w
                    _set_cell_bg(cell, bg)
                    _set_cell_borders(cell, "CCCCCC", 4)

            self.doc.add_paragraph()

    # ── Questions ────────────────────────────────────────────────────────────

    def _build_questions(self, questions: list) -> None:
        if not questions:
            return
        _h1(self.doc, "7. Analysis & Discussion Questions")
        for i, q in enumerate(questions, 1):
            _add_mixed_paragraph(self.doc, f"{i}.\u2003{q}",
                                 before=40, after=10)
            _answer_lines(self.doc, n=4, spacing=320)

    # ── Conclusion ───────────────────────────────────────────────────────────

    def _build_conclusion(self, prompt: str = "") -> None:
        _h1(self.doc, "8. Conclusion")
        text = prompt or (
            "Summarize the results of this experiment. Discuss any discrepancies "
            "between theoretical predictions and measured values, and identify "
            "possible sources of error."
        )
        _add_mixed_paragraph(self.doc, text, after=80)
        _answer_lines(self.doc, n=8, spacing=320)

    # ── Footer ───────────────────────────────────────────────────────────────

    def _build_footer(self, lab: dict) -> None:
        footer = self.doc.sections[0].footer
        fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        fp.clear()

        left = fp.add_run(
            f"{lab.get('course','')}  |  Lab {lab.get('lab_number','')}  |  "
            f"{lab.get('title','')}"
        )
        left.font.size      = Pt(8)
        left.font.color.rgb = RGBColor(0x80, 0x80, 0x80)

        # Right-aligned page number via tab stop
        pPr  = fp._p.get_or_add_pPr()
        tabs = OxmlElement("w:tabs")
        tab  = OxmlElement("w:tab")
        tab.set(qn("w:val"), "right")
        tab.set(qn("w:pos"), "9360")
        tabs.append(tab)
        pPr.append(tabs)

        fp.add_run("\t").font.size = Pt(8)

        # PAGE number field
        for tag in ("begin", "separate", "end"):
            if tag == "separate":
                instr = OxmlElement("w:instrText")
                instr.text = " PAGE "
                r = OxmlElement("w:r"); r.append(instr)
                fp._p.append(r)
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), tag)
            r2 = OxmlElement("w:r"); r2.append(fc)
            fp._p.append(r2)

        _hr(self.doc, color="1F497D", sz=6)

    # ── Public entry point ───────────────────────────────────────────────────

    def build(self, lab: dict) -> str:
        """Build the complete lab document. Returns the saved file path."""
        self._build_header(lab)
        self._build_objectives(lab.get("objectives", []))
        self._build_background(lab.get("background", []))
        self._build_prelab(lab.get("pre_lab", []))
        self._build_equipment(lab.get("equipment", []))
        self._build_procedure(lab.get("procedure", []))
        self._build_data_tables(lab.get("data_tables", []))
        self._build_questions(lab.get("questions", []))
        self._build_conclusion(lab.get("conclusion_prompt", ""))
        self._build_footer(lab)
        self.doc.save(self.output_path)
        return self.output_path


# =============================================================================
# ODT conversion
# =============================================================================

def convert_to_odt(docx_path: str) -> str:
    """Convert a .docx to .odt using LibreOffice headless."""
    docx_path = Path(docx_path)
    result = subprocess.run(
        ["libreoffice", "--headless", "--convert-to", "odt",
         "--outdir", str(docx_path.parent), str(docx_path)],
        capture_output=True, text=True, timeout=60,
    )
    odt_path = docx_path.parent / (docx_path.stem + ".odt")
    if odt_path.exists():
        return str(odt_path)
    raise RuntimeError(
        f"LibreOffice ODT conversion failed:\n{result.stderr}\n{result.stdout}"
    )
