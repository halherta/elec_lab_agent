# Electronics Lab Agent

> AI-powered generator for self-directed university Electronics Engineering lab sheets — from topic to polished `.docx` in seconds.

![Python](https://img.shields.io/badge/Python-3.11%2B-blue?logo=python)
![Gradio](https://img.shields.io/badge/UI-Gradio-orange?logo=gradio)
![License](https://img.shields.io/badge/License-MIT-green)
![LLM](https://img.shields.io/badge/LLM-Claude%20%7C%20GPT--4o%20%7C%20Gemini-purple)

---

![screenshot](https://github.com/halherta/elec_lab_agent/blob/main/images/elec_lab_agent.png)

## Overview

The Electronics Lab Agent is a multi-LLM pipeline that takes a lab topic and course details as input and outputs a fully structured, print-ready lab sheet as a Word document (`.docx`) and optionally an OpenDocument (`.odt`) file. It is designed for Electronics Engineering professors and course coordinators who want to rapidly produce high-quality, self-directed lab materials for students.

The generated lab includes:

- Learning objectives
- Background theory with LaTeX-rendered equations and circuit diagram placeholders
- Pre-lab questions
- Equipment list with part numbers
- Step-by-step procedure
- Data collection tables
- Analysis and discussion questions
- Conclusion guidance

All content is produced by a large language model guided by an expert-authored prompt. The result is rendered into a professional Word document via `python-docx`.

---

## Features

- **Multi-provider LLM support** — Claude (Anthropic), GPT-4o (OpenAI), Gemini (Google), Jan (local), and Ollama (local)
- **Streaming output** — tokens stream in real time so you see progress immediately
- **Robust JSON extraction** — three-stage repair pipeline handles truncated or malformed LLM output
- **LaTeX math rendering** — equations in the generated JSON are converted and embedded in the Word document
- **ODT export** — optional LibreOffice-compatible format via `soffice` conversion
- **Editable prompts** — the Gradio UI exposes both system and user prompt templates for full customization
- **Session logging** — every prompt/response pair is written to a timestamped log file
- **Quick-pick topic menu** — curated examples for Analog, Digital, Embedded, and PCB lab types

---

## Architecture

```
app.py               Gradio web UI (inputs, progress, downloads)
├── lab_agent.py     Orchestration pipeline (prompt → LLM → JSON → docx)
│   ├── llm_client.py     Multi-provider streaming LLM client
│   └── docx_builder.py   Word document renderer (python-docx + LaTeX)
```

**Pipeline flow:**

```
User input
  └─► build_user_prompt()
        └─► stream_llm()          # streams tokens from chosen provider
              └─► extract_json()  # 3-stage JSON repair
                    └─► LabDocumentBuilder.build()   # renders .docx
                          └─► convert_to_odt()       # optional
```

---

## Supported Course Areas

| Area | Example Topics |
|---|---|
| Analog Circuits | Op-amp configurations, RC filters, BJT amplifiers, diode rectifiers |
| Digital Circuits | NAND/NOR logic, flip-flops, counters, FSM design |
| Embedded Systems | GPIO/interrupts, PWM/PID, I2C/UART, ADC/DAC |
| PCB Design | Schematic capture, layout DRC, signal integrity, thermal management |
| Mixed-Signal Circuits | — |
| Power Electronics | — |
| RF & Communications | — |
| Electronic Instrumentation | — |

---

## Prerequisites

- Python 3.11 or later
- `pip` package manager
- (Optional) LibreOffice installed and `soffice` on your `PATH` for ODT export
- (Optional) A running [Jan](https://jan.ai/) or [Ollama](https://ollama.com/) server for local LLM inference

---

## Installation

```bash
# 1. Clone the repository
git clone https://github.com/halherta/electronics-lab-agent.git
cd electronics-lab-agent

# 2. Install dependencies
pip install -r requirements.txt

# 3. Configure API keys
cp .env.example .env
# Edit .env and add your keys
```

---

## Configuration

Copy `.env.example` to `.env` and fill in the keys for whichever providers you intend to use:

```dotenv
# Anthropic (Claude)
ANTHROPIC_API_KEY=sk-ant-...

# OpenAI (GPT-4o)
OPENAI_API_KEY=sk-...

# Google (Gemini)
GOOGLE_API_KEY=AIza...

# Local providers (optional)
JAN_API_BASE=http://localhost:1337/v1
JAN_API_KEY=jan-local
OLLAMA_API_BASE=http://localhost:11434

# Output paths (optional — defaults to ./output_labs and ./.log)
OUTPUT_DIR=output_labs
LOG_DIR=.log
```

---

## Usage

### Web UI (recommended)

```bash
python app.py
```

Open your browser at `http://localhost:7860`.

1. **Generate Lab** tab — fill in the topic, course code, institution, and any special instructions, pick your LLM provider, and click **Generate Lab Sheet**.
2. **Edit Prompts** tab — customize the system or user prompt template before generating.
3. **Logs & Files** tab — inspect raw LLM interaction logs and browse previously generated files.
4. **JSON Preview** tab — view the structured JSON returned by the model for the last run.

### Programmatic usage

```python
from lab_agent import generate_lab

result = generate_lab(
    topic        = "Inverting Op-Amp Amplifier: Gain and Bandwidth",
    course_area  = "Analog Circuits",
    course_code  = "ELE 301",
    lab_number   = "3",
    institution  = "Department of Electrical Engineering",
    extra_notes  = "Use LM741. Include Bode plot. Focus on slew rate.",
    provider_name= "Anthropic – Claude Sonnet 4.6",
)

if result["error"] is None:
    print("DOCX saved to:", result["docx_path"])
    print("ODT  saved to:", result["odt_path"])
else:
    print("Error:", result["error"])
```

---

## Lab Output Structure

Every generated lab document contains the following sections:

| Section | Description |
|---|---|
| **Header** | Title, course code, lab number, institution, duration |
| **Learning Objectives** | 3–5 specific, measurable outcomes |
| **Background Theory** | Headings, prose, equations (LaTeX), circuit diagram placeholders |
| **Pre-Lab Questions** | 2–3 questions to complete before the session |
| **Equipment List** | Components and instruments with part numbers and quantities |
| **Procedure** | Numbered steps with inline equations where needed |
| **Data Tables** | Ready-to-fill tables with headers and units |
| **Analysis Questions** | 4–6 discussion/calculation questions |
| **Conclusion Guidance** | Specific prompt to guide student conclusions |

---

## LLM Providers

| Display Name | Provider | Default Model |
|---|---|---|
| Anthropic – Claude Sonnet 4.6 | `anthropic` | `claude-sonnet-4-6` |
| Anthropic – Claude Opus 4.6 | `anthropic` | `claude-opus-4-6` |
| OpenAI – GPT-4o | `openai` | `gpt-4o` |
| OpenAI – GPT-4o mini | `openai` | `gpt-4o-mini` |
| Google – Gemini 1.5 Pro | `gemini` | `gemini-1.5-pro` |
| Google – Gemini 2.0 Flash | `gemini` | `gemini-2.0-flash` |
| Jan (local) | `jan` | configurable |
| Ollama (local) | `ollama` | configurable |

To use a custom model with Jan or Ollama, enter the model name in the **Custom Model Name** field in the UI, or pass `custom_model="llama3:8b"` in the Python API.

---

## Project Structure

```
electronics-lab-agent/
├── app.py               # Gradio web interface
├── lab_agent.py         # Generation pipeline & prompt templates
├── llm_client.py        # Multi-provider streaming LLM client
├── docx_builder.py      # Word document builder (python-docx)
├── requirements.txt     # Python dependencies
├── .env.example         # Environment variable template
├── output_labs/         # Generated .docx / .odt files (auto-created)
└── .log/                # Session logs (auto-created)
```

---

## Requirements

```
python-docx>=1.2.0
lxml>=5.0.0
latex2mathml>=3.77.0
gradio>=4.0.0
anthropic>=0.40.0
openai>=1.50.0
google-generativeai>=0.8.0
python-dotenv>=1.0.0
requests>=2.32.0
sympy>=1.13.0
```

---

## Contributing

Contributions are welcome! Ideas for improvement:

- Additional document export formats (PDF, LaTeX)
- New course area templates and topic banks
- Automatic circuit diagram generation
- Lab difficulty level selector
- Batch generation mode

Please open an issue or submit a pull request.

---

## License

This project is licensed under the MIT License. See [`LICENSE`](LICENSE) for details.
