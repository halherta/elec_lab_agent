"""
lab_agent.py
Orchestrates the Electronics Lab generation pipeline:
  1. Build system + user prompts
  2. Stream from selected LLM
  3. Parse JSON response
  4. Generate .docx (and optionally .odt)
"""

import json
import re
import os
import datetime
from pathlib import Path
from typing import Generator, Callable

from llm_client import stream_llm
from docx_builder import LabDocumentBuilder, convert_to_odt

# Always anchor relative paths to the script's own directory so the app
# works no matter which directory it is launched from.
_here = Path(__file__).resolve().parent

def _resolve_dir(env_var: str, default_name: str) -> Path:
    raw = os.getenv(env_var, "").strip()
    if raw:
        p = Path(raw)
        resolved = p if p.is_absolute() else _here / p
    else:
        resolved = _here / default_name
    resolved.mkdir(parents=True, exist_ok=True)
    return resolved

OUTPUT_DIR = _resolve_dir("OUTPUT_DIR", "output_labs")
LOG_DIR    = _resolve_dir("LOG_DIR",    ".log")

# ─── Prompt templates ──────────────────────────────────────────────────────────

DEFAULT_SYSTEM_PROMPT = """\
You are an expert Electronics Engineering professor and technical writer specializing \
in designing university-level laboratory sheets. You have deep expertise in:
- Analog Circuits (op-amps, filters, amplifiers, diodes, transistors)
- Digital Circuits (combinational/sequential logic, HDL, timing analysis)
- Embedded Systems (microcontrollers, interrupts, ADC/DAC, communication protocols)
- PCB Design (schematic capture, layout, DRC, signal integrity)

Your task is to generate a comprehensive, self-directed lab sheet for college students \
that can be completed in approximately 2 hours. The lab must follow a strict structured \
JSON format so it can be rendered into a professional Word document.

CRITICAL FORMATTING RULES:
1. All mathematical equations MUST be written in valid LaTeX math notation \
   (e.g., "\\\\frac{V_{out}}{V_{in}}", "V_o = A_v \\\\cdot V_i").
2. Inline equations in text fields use $...$ delimiters.
3. The lab must be self-directed: students need ALL background info, equations, \
   and context to complete the work without referring to other resources.
4. Tables must have realistic column headers and appropriate number of rows for 2-hr lab.
5. Questions must test understanding, not just recall.
6. Equipment list should be realistic and specific (part numbers where relevant).
7. Procedure steps must be clear, numbered, and safe.

CONCISENESS RULES (important — long responses get truncated):
- Keep each "text" content block under 200 words
- Keep each procedure step under 80 words
- Keep each question under 60 words
- Limit background to max 8 blocks total
- Limit procedure to max 6 steps
- Limit questions to max 6 items
- Use abbreviations where standard (e.g. "V", "mA", "kΩ")

OUTPUT FORMAT: Respond ONLY with a valid JSON object matching the schema below. \
Do NOT include any text before or after the JSON. Do NOT use markdown code fences.

JSON SCHEMA:
{
  "title": "string - descriptive lab title",
  "course": "string - course code and name",
  "lab_number": "string or integer",
  "duration": "2 Hours",
  "institution": "string - institution/department name",
  "objectives": ["string", ...],  // 3-5 specific, measurable learning objectives
  "background": [
    {"type": "heading", "content": "string"},
    {"type": "text", "content": "string with optional $inline_latex$ equations"},
    {"type": "equation", "latex": "LaTeX string", "caption": "description", "label": "1"},
    {"type": "figure_placeholder", "caption": "description of circuit/diagram"}
  ],
  "pre_lab": ["question string", ...],  // 2-3 questions to be done before class
  "equipment": [
    {"name": "item name", "spec": "value/part number", "qty": 1}
  ],
  "procedure": [
    {"step": "instruction text", "equations": ["latex_if_needed"]}
  ],
  "data_tables": [
    {
      "title": "table title",
      "headers": ["col1", "col2", ...],
      "rows": 8,
      "units": ["unit1", "unit2", ...]
    }
  ],
  "questions": ["question text", ...],  // 4-6 analysis questions
  "conclusion_prompt": "string - specific guidance for conclusion"
}
"""

DEFAULT_USER_PROMPT_TEMPLATE = """\
Generate a complete electronics lab sheet with the following specifications:

**Topic / Title:** {topic}
**Course Area:** {course_area}
**Course Code:** {course_code}
**Lab Number:** {lab_number}
**Institution / Department:** {institution}
**Special Instructions / Notes:**
{extra_notes}

The lab should:
- Be completable in exactly 2 hours by a junior-level engineering student
- Include sufficient background theory so students are self-directed
- Have at least 3 well-designed data collection tables
- Include circuit diagrams as figure placeholders (described clearly)
- Use realistic component values and measurements
- Include at most 5 analysis/discussion questions.
- Use proper LaTeX notation for ALL equations
"""


def build_user_prompt(
    topic: str,
    course_area: str,
    course_code: str,
    lab_number: str,
    institution: str,
    extra_notes: str,
    custom_template: str = "",
) -> str:
    template = custom_template or DEFAULT_USER_PROMPT_TEMPLATE
    return template.format(
        topic        = topic,
        course_area  = course_area,
        course_code  = course_code,
        lab_number   = lab_number,
        institution  = institution,
        extra_notes  = extra_notes or "None",
    )


# ─── JSON extraction & repair ─────────────────────────────────────────────────

def _clean_raw(raw: str) -> str:
    """Strip markdown fences and leading/trailing whitespace."""
    raw = re.sub(r"```(?:json)?\s*", "", raw)
    raw = re.sub(r"```", "", raw)
    return raw.strip()


def _fix_trailing_commas(s: str) -> str:
    return re.sub(r",\s*([\]\}])", r"", s)


def _truncation_repair(raw: str) -> dict | None:
    """
    Handle truncated JSON (hit max_tokens mid-stream).
    Walk backwards from the end to find the last complete value,
    then close any open arrays/objects.
    """
    # Try progressively shorter cuts
    for i in range(len(raw) - 1, max(len(raw) - 2000, 0), -1):
        c = raw[i]
        if c not in ('}', ']', '"', '0', '1', '2', '3', '4',
                     '5', '6', '7', '8', '9', 'e', 'l', 'n'):
            continue
        candidate = _fix_trailing_commas(raw[:i + 1])
        opens_brace  = candidate.count('{') - candidate.count('}')
        opens_bracket = candidate.count('[') - candidate.count(']')
        if opens_brace < 0 or opens_bracket < 0:
            continue
        closing = (']' * opens_bracket) + ('}' * opens_brace)
        try:
            return json.loads(candidate + closing)
        except json.JSONDecodeError:
            continue
    return None


def extract_json(raw: str) -> dict:
    """
    Extract and repair a JSON object from LLM output.
    Strategies (in order):
      1. Direct parse after stripping fences
      2. Remove trailing commas
      3. Truncation recovery (close open braces/arrays)
    Raises ValueError with a clear message if all strategies fail.
    """
    cleaned = _clean_raw(raw)

    start = cleaned.find("{")
    if start == -1:
        raise ValueError("No JSON object found in LLM response")
    json_str = cleaned[start:]

    # Strategy 1: direct
    try:
        return json.loads(json_str)
    except json.JSONDecodeError:
        pass

    # Strategy 2: trailing commas
    fixed = _fix_trailing_commas(json_str)
    try:
        return json.loads(fixed)
    except json.JSONDecodeError:
        pass

    # Strategy 3: truncation repair
    repaired = _truncation_repair(fixed)
    if repaired is not None:
        return repaired

    # All strategies failed
    raise ValueError(
        f"Failed to parse JSON (tried 3 repair strategies).\n"
        f"Response length: {len(raw)} chars.\n"
        f"First 500 chars of extracted JSON:\n{json_str[:500]}"
    )


# ─── Main agent pipeline ───────────────────────────────────────────────────────

def generate_lab(
    # Lab parameters
    topic:        str,
    course_area:  str,
    course_code:  str,
    lab_number:   str,
    institution:  str,
    extra_notes:  str,
    # LLM settings
    provider_name: str,
    custom_model:  str  = "",
    # Prompt overrides
    system_prompt: str  = "",
    user_prompt_template: str = "",
    # Output options
    generate_odt:  bool = True,
    # Streaming callback
    on_token: Callable[[str], None] | None = None,
) -> dict:
    """
    Full pipeline: prompt → LLM stream → parse JSON → build docx (+ odt).
    Returns a result dict with keys: docx_path, odt_path, lab_data, session_id, error
    """
    session_id = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    sys_prompt  = system_prompt or DEFAULT_SYSTEM_PROMPT
    user_prompt = build_user_prompt(
        topic, course_area, course_code, lab_number, institution,
        extra_notes, user_prompt_template
    )

    # ── Stream from LLM ──
    raw_chunks = []
    try:
        for token in stream_llm(
            provider_name = provider_name,
            system_prompt = sys_prompt,
            user_prompt   = user_prompt,
            custom_model  = custom_model,
            session_id    = session_id,
        ):
            raw_chunks.append(token)
            if on_token:
                on_token(token)
    except Exception as e:
        return {"error": str(e), "session_id": session_id,
                "docx_path": None, "odt_path": None, "lab_data": None}

    raw_response = "".join(raw_chunks)

    # ── Parse JSON ──
    try:
        lab_data = extract_json(raw_response)
    except ValueError as e:
        return {"error": str(e), "session_id": session_id,
                "raw_response": raw_response,
                "docx_path": None, "odt_path": None, "lab_data": None}

    # ── Sanitize / fill defaults ──
    lab_data.setdefault("title",       topic)
    lab_data.setdefault("course",      course_code)
    lab_data.setdefault("lab_number",  lab_number)
    lab_data.setdefault("duration",    "2 Hours")
    lab_data.setdefault("institution", institution)

    # ── Build docx ──
    # Sanitise title: keep only alphanumeric, hyphen, space; collapse spaces to _
    raw_title  = lab_data.get("title", topic or "Lab")
    safe_title = re.sub(r"[^\w\- ]", "", raw_title)[:50].strip().replace(" ", "_")
    if not safe_title:                      # fallback if title was all special chars
        safe_title = "Lab"
    lab_num_safe = re.sub(r"[^\w\-]", "", str(lab_number)) or "X"
    filename   = f"Lab{lab_num_safe}_{safe_title}_{session_id}"
    # Guarantee we produce a FILE path, never a directory path
    docx_path  = str((OUTPUT_DIR / filename).with_suffix(".docx"))

    try:
        builder = LabDocumentBuilder(docx_path)
        builder.build(lab_data)
    except Exception as e:
        return {"error": f"DOCX build error: {e}", "session_id": session_id,
                "lab_data": lab_data, "docx_path": None, "odt_path": None}

    # ── Convert to ODT ──
    odt_path = None
    if generate_odt:
        try:
            odt_path = convert_to_odt(docx_path)
        except Exception as e:
            odt_path = f"ODT conversion failed: {e}"

    return {
        "error":      None,
        "session_id": session_id,
        "lab_data":   lab_data,
        "docx_path":  docx_path,
        "odt_path":   odt_path,
        "raw_response": raw_response,
    }
