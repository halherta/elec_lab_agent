"""
app.py
Gradio UI for the Electronics Lab Agent.
Run:  python app.py
"""

import os
import json
import threading
import datetime
from pathlib import Path
from dotenv import load_dotenv

load_dotenv()

import sys
import gradio as gr

# Ensure imports resolve correctly regardless of launch directory
_app_dir = Path(__file__).resolve().parent
if str(_app_dir) not in sys.path:
    sys.path.insert(0, str(_app_dir))

from llm_client import provider_list, PROVIDERS, LOG_DIR
from lab_agent  import (
    generate_lab,
    DEFAULT_SYSTEM_PROMPT,
    DEFAULT_USER_PROMPT_TEMPLATE,
    OUTPUT_DIR,
)

# ─── Constants ────────────────────────────────────────────────────────────────

COURSE_AREAS = [
    "Analog Circuits",
    "Digital Circuits",
    "Embedded Systems",
    "PCB Design",
    "Mixed-Signal Circuits",
    "Power Electronics",
    "RF & Communications Circuits",
    "Electronic Instrumentation",
]

TOPIC_EXAMPLES = {
    "Analog Circuits": [
        "Inverting and Non-Inverting Op-Amp Configurations",
        "RC Low-Pass and High-Pass Filter Frequency Response",
        "BJT Common-Emitter Amplifier Biasing and Small-Signal Analysis",
        "Diode Characteristics and Rectifier Circuits",
        "Schmitt Trigger and Comparator Applications",
    ],
    "Digital Circuits": [
        "Combinational Logic Design with NAND/NOR Gates",
        "D Flip-Flop and Shift Register Implementation",
        "4-bit Binary Ripple Counter Design and Timing Analysis",
        "Seven-Segment Display Decoder using Karnaugh Maps",
        "Finite State Machine Design and FPGA Implementation",
    ],
    "Embedded Systems": [
        "GPIO Control and Interrupt Handling on ARM Cortex-M",
        "PWM Motor Speed Control with PID Feedback",
        "I2C Communication with an External Sensor",
        "ADC Sampling and Signal Reconstruction (Nyquist Theorem)",
        "UART Serial Communication and Protocol Analysis",
    ],
    "PCB Design": [
        "Schematic Capture and Netlist Generation for a Linear Regulator",
        "Two-Layer PCB Layout Design Rules and DRC",
        "Decoupling Capacitor Placement and Power Integrity",
        "High-Speed Signal Trace Impedance Control",
        "Thermal Management and Heat Sink Selection",
    ],
}

CSS = """
#header { 
    background: linear-gradient(135deg, #1F497D 0%, #2E74B5 100%);
    padding: 20px 24px;
    border-radius: 10px;
    margin-bottom: 16px;
}
#header h1 { color: white !important; margin: 0; font-size: 1.6em; }
#header p  { color: #D6E4F0 !important; margin: 4px 0 0; font-size: 0.95em; }

.section-card {
    border: 1px solid #D1D9E0;
    border-radius: 8px;
    padding: 16px;
    background: #FAFCFE;
    margin-bottom: 12px;
}
.gr-button-primary { 
    background: linear-gradient(135deg, #1F497D, #2E74B5) !important;
    border: none !important;
    font-weight: 600 !important;
    font-size: 1.05em !important;
}
.status-ok   { color: #1a7a3e; font-weight: 600; }
.status-err  { color: #cc2222; font-weight: 600; }
.log-box textarea { font-family: monospace; font-size: 0.82em; }
"""


def get_topic_examples(course_area: str) -> gr.Dropdown:
    examples = TOPIC_EXAMPLES.get(course_area, [])
    return gr.Dropdown(choices=examples, value=None, label="Topic Quick-Pick (optional)")


def run_generation(
    # Lab params
    topic, course_area, course_code, lab_number, institution, extra_notes,
    # LLM
    provider_name, custom_model,
    # Prompts
    system_prompt, user_prompt_template,
    # Options
    generate_odt,
    # Progress
    progress=gr.Progress(track_tqdm=True),
):
    """Gradio generator function — yields status updates then final result."""

    if not topic.strip():
        yield ("❌ Please enter a lab topic.", None, None, "", "", "")
        return

    status_tokens = []

    def on_token(t):
        status_tokens.append(t)

    progress(0.05, desc="Connecting to LLM…")
    yield ("⏳ Connecting to LLM and generating lab content…", None, None, "", "", "")

    # Run in current thread (Gradio streams via generator)
    result = generate_lab(
        topic               = topic,
        course_area         = course_area,
        course_code         = course_code,
        lab_number          = str(lab_number),
        institution         = institution,
        extra_notes         = extra_notes,
        provider_name       = provider_name,
        custom_model        = custom_model,
        system_prompt       = system_prompt,
        user_prompt_template= user_prompt_template,
        generate_odt        = generate_odt,
        on_token            = on_token,
    )

    progress(0.9, desc="Building documents…")

    if result.get("error"):
        err = result["error"]
        raw = result.get("raw_response", "")[:3000]
        yield (
            f"❌ Error: {err}",
            None,
            None,
            f"Session: {result['session_id']}\n\nRaw response (first 3000 chars):\n{raw}",
            "",
            "",
        )
        return

    lab  = result["lab_data"]
    docx = result["docx_path"] or ""
    odt  = result["odt_path"]  or ""
    sid  = result["session_id"]
    log_file = str(LOG_DIR / f"{sid}.log")

    # Build a pretty summary
    summary = f"""✅ Lab generated successfully!

📄 Title:      {lab.get('title', '')}
📚 Course:     {lab.get('course', '')}  |  Lab #{lab.get('lab_number', '')}
🏫 Institution:{lab.get('institution', '')}
⏱  Duration:   {lab.get('duration', '')}

Sections generated:
  • Objectives:   {len(lab.get('objectives', []))} items
  • Background:   {len(lab.get('background', []))} blocks
  • Pre-Lab Qs:   {len(lab.get('pre_lab', []))} questions
  • Equipment:    {len(lab.get('equipment', []))} items
  • Procedure:    {len(lab.get('procedure', []))} steps
  • Data Tables:  {len(lab.get('data_tables', []))} tables
  • Questions:    {len(lab.get('questions', []))} items

📁 DOCX: {docx}
📁 ODT:  {odt}
📋 Log:  {log_file}
"""

    # JSON preview (truncated)
    lab_json = json.dumps(lab, indent=2)
    if len(lab_json) > 4000:
        lab_json = lab_json[:4000] + "\n... (truncated)"

    import os as _os
    # gr.File requires a real existing file path or None — never an empty string or dir
    docx_out = docx if (docx and _os.path.isfile(docx)) else None
    odt_out  = odt  if (odt  and _os.path.isfile(odt)  and not odt.startswith("ODT")) else None

    progress(1.0, desc="Done!")
    yield (summary, docx_out, odt_out, lab_json, log_file, sid)


def load_log(session_id: str) -> str:
    if not session_id:
        return "No session selected."
    log_file = LOG_DIR / f"{session_id}.log"
    if log_file.exists():
        content = log_file.read_text(encoding="utf-8")
        return content[-8000:] if len(content) > 8000 else content
    return f"Log file not found: {log_file}"


def list_output_files():
    files = sorted(OUTPUT_DIR.glob("*.docx"), key=lambda x: x.stat().st_mtime, reverse=True)
    return "\n".join(str(f) for f in files[:20]) or "No files yet."


# ─── Build UI ─────────────────────────────────────────────────────────────────

with gr.Blocks(
    title="Electronics Lab Agent",
    css=CSS,
    theme=gr.themes.Soft(primary_hue="blue", secondary_hue="slate"),
) as demo:

    # Header
    gr.HTML("""
    <div id="header">
        <h1>⚡ Electronics Lab Agent</h1>
        <p>AI-powered self-directed lab sheet generator for Electronics Engineering courses</p>
    </div>
    """)

    with gr.Tabs():

        # ── TAB 1: Generate Lab ────────────────────────────────────────────────
        with gr.TabItem("🔬 Generate Lab"):
            with gr.Row():
                # Left column — inputs
                with gr.Column(scale=2):

                    with gr.Group(elem_classes="section-card"):
                        gr.Markdown("### 📋 Lab Parameters")
                        with gr.Row():
                            course_area_dd = gr.Dropdown(
                                choices=COURSE_AREAS,
                                value="Analog Circuits",
                                label="Course Area",
                            )
                            course_code_tb = gr.Textbox(
                                value="ELE 301",
                                label="Course Code",
                                placeholder="e.g. ELE 301",
                            )
                        topic_examples_dd = gr.Dropdown(
                            choices=TOPIC_EXAMPLES["Analog Circuits"],
                            label="Topic Quick-Pick (optional)",
                            value=None,
                        )
                        topic_tb = gr.Textbox(
                            label="Lab Topic / Title ✱",
                            placeholder="e.g. Inverting Op-Amp Amplifier: Gain and Bandwidth",
                            lines=2,
                        )
                        with gr.Row():
                            lab_num_tb  = gr.Textbox(value="1", label="Lab Number")
                            institution_tb = gr.Textbox(
                                value="Department of Electrical Engineering",
                                label="Institution / Department",
                            )
                        extra_notes_tb = gr.Textbox(
                            label="Additional Notes / Constraints",
                            placeholder="e.g. Use LM741 op-amp, include Bode plot, focus on slew rate…",
                            lines=3,
                        )

                    with gr.Group(elem_classes="section-card"):
                        gr.Markdown("### 🤖 LLM Configuration")
                        provider_dd = gr.Dropdown(
                            choices=provider_list(),
                            value=provider_list()[0],
                            label="LLM Provider / Model",
                        )
                        custom_model_tb = gr.Textbox(
                            label="Custom Model Name (for Jan / Ollama, or override)",
                            placeholder="e.g. llama3:8b, mistral, phi3",
                        )
                        with gr.Row():
                            generate_odt_cb = gr.Checkbox(
                                value=True,
                                label="Also generate .odt (LibreOffice format)",
                            )

                    gen_btn = gr.Button(
                        "⚡ Generate Lab Sheet",
                        variant="primary",
                        size="lg",
                    )

                # Right column — output
                with gr.Column(scale=2):
                    status_tb = gr.Textbox(
                        label="Status",
                        lines=12,
                        interactive=False,
                        elem_id="status-box",
                    )
                    with gr.Row():
                        docx_out = gr.File(label="📄 Download DOCX", interactive=False,
                                           type="filepath", value=None)
                        odt_out  = gr.File(label="📄 Download ODT",  interactive=False,
                                           type="filepath", value=None)

        # ── TAB 2: Prompt Editor ───────────────────────────────────────────────
        with gr.TabItem("✏️ Edit Prompts"):
            gr.Markdown(
                "Customize the system and user prompts. Changes apply to the next generation."
            )
            with gr.Row():
                with gr.Column():
                    system_prompt_ta = gr.Textbox(
                        value=DEFAULT_SYSTEM_PROMPT,
                        label="System Prompt",
                        lines=25,
                        max_lines=40,
                    )
                with gr.Column():
                    user_prompt_ta = gr.Textbox(
                        value=DEFAULT_USER_PROMPT_TEMPLATE,
                        label="User Prompt Template (use {topic}, {course_area}, etc.)",
                        lines=25,
                        max_lines=40,
                    )
            with gr.Row():
                reset_sys_btn  = gr.Button("↩ Reset System Prompt",  size="sm")
                reset_user_btn = gr.Button("↩ Reset User Template",   size="sm")
            reset_sys_btn.click(
                fn=lambda: DEFAULT_SYSTEM_PROMPT, outputs=system_prompt_ta
            )
            reset_user_btn.click(
                fn=lambda: DEFAULT_USER_PROMPT_TEMPLATE, outputs=user_prompt_ta
            )

        # ── TAB 3: Logs & Files ────────────────────────────────────────────────
        with gr.TabItem("📋 Logs & Files"):
            with gr.Row():
                with gr.Column():
                    session_id_tb = gr.Textbox(
                        label="Session ID (from last generation)",
                        placeholder="20250315_143022",
                    )
                    load_log_btn = gr.Button("Load Log", size="sm")
                    log_ta = gr.Textbox(
                        label="LLM Interaction Log",
                        lines=20,
                        max_lines=40,
                        interactive=False,
                        elem_id="log-box",
                    )
                with gr.Column():
                    refresh_files_btn = gr.Button("🔄 Refresh File List", size="sm")
                    files_ta = gr.Textbox(
                        label="Generated Lab Files (most recent first)",
                        lines=20,
                        interactive=False,
                    )

            load_log_btn.click(fn=load_log, inputs=session_id_tb, outputs=log_ta)
            refresh_files_btn.click(fn=list_output_files, outputs=files_ta)

        # ── TAB 4: JSON Preview ────────────────────────────────────────────────
        with gr.TabItem("🔍 JSON Preview"):
            gr.Markdown(
                "Structured JSON data returned by the LLM for the last generated lab."
            )
            json_ta = gr.Code(
                label="Lab JSON Data",
                language="json",
                lines=40,
                interactive=False,
            )

    # ─── Hidden state for session_id ──────────────────────────────────────────
    session_id_state = gr.State("")

    # ─── Wire up topic examples ───────────────────────────────────────────────
    course_area_dd.change(
        fn=get_topic_examples,
        inputs=course_area_dd,
        outputs=topic_examples_dd,
    )
    topic_examples_dd.change(
        fn=lambda v: v or "",
        inputs=topic_examples_dd,
        outputs=topic_tb,
    )

    # ─── Main generation button ───────────────────────────────────────────────
    gen_btn.click(
        fn=run_generation,
        inputs=[
            topic_tb, course_area_dd, course_code_tb, lab_num_tb,
            institution_tb, extra_notes_tb,
            provider_dd, custom_model_tb,
            system_prompt_ta, user_prompt_ta,
            generate_odt_cb,
        ],
        outputs=[status_tb, docx_out, odt_out, json_ta, session_id_tb, session_id_state],
        show_progress=True,
    )


if __name__ == "__main__":
    print(f"📁 Output directory : {OUTPUT_DIR.resolve()}")
    print(f"📋 Log directory    : {LOG_DIR.resolve()}")
    demo.launch(
        server_name="0.0.0.0",
        server_port=7860,
        share=False,
        show_error=True,
    )
