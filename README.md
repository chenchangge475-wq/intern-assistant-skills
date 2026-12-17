# Intern Assistant & Weekly Report Skills / 实习助手与周报技能集

[中文说明](#中文说明) | [English](#english)

---

## 中文说明

面向 Antigravity / Agent 的实习日常自动化技能集，包含以下两个 Skill：

- **`intern-assistant`（实习助手）**：
  - 读取每周发来的文档（`.pdf` / `.docx` / `.md` / `.txt` / `.csv`）与图片，整理为通俗白话摘要并随文解释专业术语；
  - 使用本地离线语音识别（`sherpa-onnx` SenseVoice 或 `faster-whisper`）转写会议/沟通录音（不上传音频），提炼核心要点与关键数字、人名、时间节点；
  - 按日期追加写入同一份 Word（`.docx`）笔记文档，附带可点击勾选且完成可自动加删除线的任务清单；
  - 结合素材与实习生视角自主分析，给出 `P0 / P1 / P2` 优先级任务建议。
- **`weekly-report`（写周报）**：
  - 将零散口述、聊天记录、待办清单、Bug 整理表或实习笔记，一键整理为结构清晰、结果导向的中文 Markdown 周报。

### 目录结构

```text
├── intern-assistant/
│   ├── SKILL.md
│   ├── references/examples.md
│   └── scripts/
│       ├── transcribe_audio.py   # 本地 ASR 转写（sherpa-onnx / faster-whisper）
│       ├── append_entry.py       # 纯标准库 OOXML .docx 管理（支持复选框与删除线）
│       └── read_doc.py           # 提取 .docx / .pdf / .txt / .md 文本
└── weekly-report/
    ├── SKILL.md
    └── references/examples.md
```

### 快速安装（Windows + 本地 ASR）

1. 使用 `uv` 创建独立 Python 3.11 环境并安装语音与文档依赖：

```powershell
uv venv ~/.gemini/intern-assistant/.venv --python 3.11
uv pip install --python ~/.gemini/intern-assistant/.venv/Scripts/python.exe sherpa-onnx faster-whisper av numpy pypdf
```

2. 将 `intern-assistant/` 和 `weekly-report/` 复制到全局配置目录 `~/.gemini/config/skills/`（或工作区的 `.agents/skills/`）。

3. 日常使用：
   - 整理文件或录音：直接发送素材并说「帮我整理一下 / 记进实习笔记」；
   - 勾选完成任务：说「XX 做完了」，自动在 Word 中勾选 `☒` 并加删除线；
   - 生成周报：说「我想写周报」并附上口述、表格或笔记。

---

## English

Antigravity / Agent skills for weekly internship workflows:

- **`intern-assistant`**:
  - Reads weekly documents (`.pdf`, `.docx`, `.md`, `.txt`, `.csv`) and screenshots, turning them into plain-language summaries with clear explanations of domain jargon;
  - Transcribes audio recordings 100% locally via `sherpa-onnx` (SenseVoice int8) or `faster-whisper` without uploading audio;
  - Appends dated sections into a persistent Word (`.docx`) notebook with clickable checkboxes (`w14:checkbox`) and automatic strikethrough when marked done;
  - Produces `P0 / P1 / P2` prioritized action items, including proactive intern-oriented learning and follow-up suggestions.
- **`weekly-report`**:
  - Converts raw notes, chat logs, bug/issue sheets, or intern notebook entries into a concise, result-oriented Chinese Markdown weekly report.

### Directory Structure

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

### Setup (Local ASR & Scripts)

1. Create an isolated Python 3.11 environment via `uv` and install dependencies:

```powershell
uv venv ~/.gemini/intern-assistant/.venv --python 3.11
uv pip install --python ~/.gemini/intern-assistant/.venv/Scripts/python.exe sherpa-onnx faster-whisper av numpy pypdf
```

2. Copy `intern-assistant/` and `weekly-report/` into `~/.gemini/config/skills/` (or `.agents/skills/` in your workspace).
