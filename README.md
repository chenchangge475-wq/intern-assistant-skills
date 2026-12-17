# Intern Assistant & Weekly Report Skills

Antigravity / Agent skills for weekly internship workflows:

- **`intern-assistant`**: Summarize weekly documents into plain language with terminology explanations, transcribe audio recordings locally via `sherpa-onnx` (SenseVoice) or `faster-whisper`, append dated sections to a persistent Word (`.docx`) notebook with clickable & strikethrough task checkboxes, and generate P0/P1/P2 priority recommendations.
- **`weekly-report`**: Convert raw notes, chat logs, or intern notebook entries into a concise, result-oriented Chinese Markdown weekly report.

## Directory Structure

```text
├── intern-assistant/
│   ├── SKILL.md
│   ├── references/examples.md
│   └── scripts/
│       ├── transcribe_audio.py   # Local ASR (sherpa-onnx / faster-whisper)
│       ├── append_entry.py       # Pure-stdlib OOXML .docx manager (checkbox + strikethrough)
│       └── read_doc.py           # Extract text from .docx / .pdf / .txt / .md
└── weekly-report/
    ├── SKILL.md
    └── references/examples.md
```

## Setup (Local ASR & Scripts)

```powershell
uv venv ~/.gemini/intern-assistant/.venv --python 3.11
uv pip install --python ~/.gemini/intern-assistant/.venv/Scripts/python.exe sherpa-onnx faster-whisper av numpy pypdf
```

Copy `intern-assistant/` and `weekly-report/` into `~/.gemini/config/skills/` (or your workspace `.agents/skills/`).
