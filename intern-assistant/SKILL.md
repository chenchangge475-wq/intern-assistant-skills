---
name: intern-assistant
description: >-
  实习助手：每周把用户发来的文件和录音整理成「实习助手笔记」Word 文档。
  文件阅读并简化成大白话（术语用人话解释）；录音用本机 ASR 转写后总结。
  每次内容按日期追加进同一个 Word 文档，下方带可勾选且完成可划掉的任务清单，
  并结合素材与自主分析给出 P0/P1/P2 优先级建议（包含适合实习生做或学的主动建议）。
  当用户发来文件或录音并说「帮我整理 / 记一下 / 归档 / 总结一下」、提到实习笔记、实习助手、
  周记、「这周做了什么」「帮我列下要做什么」「XX 做完了」时使用。
---

# 实习助手：文件白话化 + 本地录音转写 + 笔记 Word

## 运行环境

本技能自带独立 Python 虚拟环境（不依赖系统 PATH）：
- Python 解释器：`C:\Users\chenchang.ge\.gemini\intern-assistant\.venv\Scripts\python.exe`
- 脚本目录：`scripts/`（相对本 `SKILL.md` 所在目录）

以下所有命令中的 `<PY>` 均指上述 Python 路径，`<SKILL>` 指本 skill 目录。

## 固定文档路径规则（保证每周记进同一个 Word）

1. 先检查默认路径配置：
   ```powershell
   & "<PY>" "<SKILL>\scripts\append_entry.py" --get-doc
   ```
2. 如果 `is_saved` 为 `true`：直接用返回的 `doc_path`（无需传 `--doc`，或传 `--doc auto`）。
3. 如果 `is_saved` 为 `false`：
   - 本次先写入当前工作目录下的 `实习助手笔记.docx`（或用户本次指定的路径）。
   - 若用户指定了固定目录/路径，立即保存以便跨周复用：
     ```powershell
     & "<PY>" "<SKILL>\scripts\append_entry.py" --set-doc "D:\实习\实习助手笔记.docx"
     ```
   - 若尚未保存固定路径，写完后提醒用户："如果想每周自动记进同一份 Word，告诉我一个固定路径（比如 `D:\实习\实习助手笔记.docx`），我记住后以后都写到那里。"

## 工作流程

### 1. 收素材并读取/转写

| 素材类型 | 处理方式 |
|---|---|
| 纯文本 / Markdown / CSV | 直接用 `read_file` 读取 |
| 图片 / 截图 | 直接用 `read_file` 看图 |
| Word (`.docx`) / 重型 PDF | 运行 `& "<PY>" "<SKILL>\scripts\read_doc.py" "<文件路径>"` 提取全文（短 PDF 也可先用 `read_file`） |
| 音频（`mp3` / `m4a` / `wav` / `flac` / `ogg` / `mp4`） | 用本机 ASR 脚本转写（100% 本地，不上传）：<br>`& "<PY>" "<SKILL>\scripts\transcribe_audio.py" "<音频路径>" --language zh` |
| 只有口述、没有附件 | 直接按口述内容整理，不索要文件 |

录音转写注意：
- 默认使用 `sherpa-onnx`（SenseVoice int8 模型，首次自动下载约 165MB 至 `~/.cache/whisper-asr`，之后离线秒级转写）。
- 如需切换 Whisper 模型（如纯英文长录音或对比复核），可加 `--engine faster-whisper --model small`。
- 返回 JSON 中 `text` 为全文，`segments` 带起止秒数；总结以全文为主。
- 如果转写结果杂乱、大段空白或明显跑题，如实告知用户"这段录音没转清楚"，不要硬编。

### 2. 消化素材

- **文件 → 白话化**：一句话说清"这是个啥"；3~6 条白话要点；出现行业术语/内部黑话时用一句人话解释（格式：`术语：解释`）。
- **录音 → 总结**：一句话概括主题；3~6 条要点（讲了什么 / 决定了什么 / 提到谁与时间节点）。人名、数字、百分比、截止时间必须原样保留。
- **不编造**：素材里没有的信息不要脑补；缺关键信息时标 `(待补充)`。

### 3. 写入 Word 文档

构造 `entry.json`（推荐写入临时文件如 `$env:TEMP\intern_entry.json` 再传入）：

```json
{
  "date": "2026-12-17",
  "files": [
    {
      "name": "文件名",
      "summary": "一句话说清这是什么",
      "points": ["白话要点 1", "白话要点 2"],
      "terms": ["术语：一句人话解释"]
    }
  ],
  "recordings": [
    {
      "name": "录音名",
      "summary": "一句话总结",
      "points": ["要点 1", "要点 2"]
    }
  ],
  "tasks": [
    "动词开头的具体待办（带截止时间/对接人）",
    "分析出来的建议任务（我的建议）"
  ],
  "priorities": [
    {"level": "P0", "text": "这两天就得做的事", "reason": "为什么紧急"},
    {"level": "P1", "text": "本周要做的事", "reason": "为什么"},
    {"level": "P2", "text": "之后做或建议补的知识", "reason": "为什么（我的建议）"}
  ]
}
```

执行写入：
```powershell
& "<PY>" "<SKILL>\scripts\append_entry.py" --doc auto --input "$env:TEMP\intern_entry.json"
```

规则：
- **同日不重复**：如果同一天整理了新素材，先用 `--list` 看已有记录或把新旧内容合并进当天的 `entry.json`；脚本遇到同日期默认会原地替换该日期节（不会产生重复日期），如确实要新增同日第二段可加 `--allow-duplicate`。
- **`tasks` 写法**：动词开头的具体可验收动作；分析得出、素材没直说的条目末尾标 `(我的建议)`。
- **`priorities` 写法**：必须包含至少一条主动分析得出的建议（比如该提前补的背景知识、该找谁提前对齐的事），并标明 `(我的建议)`。

### 4. 完成任务打勾划掉

当用户说"XX 做完了 / 搞定了"时：
1. 运行 `--list` 确认任务关键词和日期：
   ```powershell
   & "<PY>" "<SKILL>\scripts\append_entry.py" --doc auto --list
   ```
2. 执行勾选并加删除线：
   ```powershell
   & "<PY>" "<SKILL>\scripts\append_entry.py" --doc auto --check "<任务关键词>" --date "YYYY-MM-DD"
   ```
   该命令会把 Word 里的 `☐` 变成 `☒`（内容控件可点击），并同时给任务文字加上删除线。
3. 在回复里确认已划掉该任务，并顺便提示当前剩余最高优先级（P0/P1）是什么。

### 5. 回复用户

- 直接在聊天里给出：**白话总结**（文件/录音要点 + 术语解释）+ **待办清单** + **优先级建议**（P0/P1/P2 带理由）。
- 最后一行告知写入的 Word 文档路径和对应日期节（例如：`已写入 D:\实习\实习助手笔记.docx 的 2026-12-17 周四 这一节。`）。
- 如需把本周笔记直接整理成发给导师/上级的周报，可配合 `weekly-report` skill 输出 Markdown 周报。

## 优先级判断准则（实习生视角）

1. **有明确截止时间 / 被点名负责的** > 无明确期限的。
2. **卡住别人下游工作的** > 只影响自己进度的。
3. **导师/上级口头交代的** > 文档里顺带提到的。
4. 学习类、复盘类建议放 P2（除非下周马上要用）。

## 底线

- 不编造转写文本、数字、人名和时间；听不清就如实标注 `(待补充)`。
- 不删改 Word 里其他旧日期节的内容。
- 详细示例见 [examples.md](./references/examples.md)。
