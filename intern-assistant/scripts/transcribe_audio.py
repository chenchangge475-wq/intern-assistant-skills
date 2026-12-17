#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Local audio transcription script (runs 100% locally, never uploads audio).

Engines (auto-selected in priority order, or forced with --engine):
  1. sherpa-onnx (SenseVoice int8): ~165MB model, fast on CPU, strong Chinese/English + punctuation.
  2. faster-whisper (CTranslate2): Whisper small/base/medium int8, with hf-mirror fallback.

Usage:
  python transcribe_audio.py <audio_file> [--engine auto|sherpa|faster-whisper] [--model small] [--language zh] [--out out.json]
"""

import argparse
import json
import os
import re
import shutil
import sys
import tarfile
import time
import urllib.request
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

CACHE = Path(os.environ.get("WHISPER_CACHE") or Path.home() / ".cache" / "whisper-asr")

SENSEVOICE_DIR = "sherpa-onnx-sense-voice-zh-en-ja-ko-yue-int8-2024-07-17"
SENSEVOICE_URL = (
    "https://github.com/k2-fsa/sherpa-onnx/releases/download/asr-models/"
    + SENSEVOICE_DIR
    + ".tar.bz2"
)
SENSEVOICE_MIRRORS = [
    SENSEVOICE_URL,
    "https://gh-proxy.com/" + SENSEVOICE_URL,
]

SPECIAL_TAG_RE = re.compile(r"<\|[^|]+\|>")

INSTALL_HINT = (
    "缺少本地语音识别引擎。请使用 intern-assistant 虚拟环境运行，或安装依赖：\n"
    "  uv pip install sherpa-onnx faster-whisper av numpy"
)


def download(url: str, dest: Path, desc: str = "模型"):
    """Download url to dest with progress on stderr."""
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    tmp = dest.with_suffix(dest.suffix + ".part")
    with urllib.request.urlopen(req, timeout=120) as r, open(tmp, "wb") as f:
        total = int(r.headers.get("Content-Length") or 0)
        got = 0
        while True:
            chunk = r.read(1 << 20)
            if not chunk:
                break
            f.write(chunk)
            got += len(chunk)
            if total:
                pct = got * 100 // total
                print(
                    f"\r  {desc} {got/1e6:.1f}/{total/1e6:.1f} MB ({pct}%)",
                    end="",
                    file=sys.stderr,
                    flush=True,
                )
    print(file=sys.stderr)
    if dest.exists():
        dest.unlink()
    tmp.rename(dest)


def ensure_sensevoice() -> Path:
    """Download and extract SenseVoice int8 model once into CACHE."""
    mdir = CACHE / SENSEVOICE_DIR
    if (mdir / "model.int8.onnx").exists() and (mdir / "tokens.txt").exists():
        return mdir
    CACHE.mkdir(parents=True, exist_ok=True)
    tarball = CACHE / (SENSEVOICE_DIR + ".tar.bz2")
    if not tarball.exists():
        last = None
        for url in SENSEVOICE_MIRRORS:
            try:
                print("首次使用：下载 SenseVoice 中文识别模型（约 165MB，仅需一次）...", file=sys.stderr)
                download(url, tarball, "SenseVoice")
                break
            except Exception as e:
                last = e
                print(f"  下载源失败 ({url}): {e}", file=sys.stderr)
        else:
            raise SystemExit(f"模型下载失败：{last}")

    extract_to = CACHE / "_extract"
    if extract_to.exists():
        shutil.rmtree(extract_to)
    with tarfile.open(tarball, "r:bz2") as t:
        t.extractall(extract_to)
    src = extract_to / SENSEVOICE_DIR
    if mdir.exists():
        shutil.rmtree(mdir)
    shutil.copytree(
        src,
        mdir,
        ignore=shutil.ignore_patterns("test_wavs", "*.wav", "LICENSE", "README*"),
    )
    shutil.rmtree(extract_to)
    try:
        tarball.unlink()
    except OSError:
        pass
    return mdir


def decode_audio_16k(path: Path):
    """Decode any audio/video container to 16kHz mono float32 numpy array via PyAV."""
    import av
    import numpy as np

    container = av.open(str(path))
    stream = next((s for s in container.streams if s.type == "audio"), None)
    if stream is None:
        raise ValueError("文件中没有音轨")
    resampler = av.AudioResampler(format="flt", layout="mono", rate=16000)
    chunks = []
    for frame in container.decode(stream):
        for rf in resampler.resample(frame):
            arr = rf.to_ndarray()
            if arr.ndim > 1:
                arr = arr[0]
            chunks.append(arr.astype("float32"))
    if not chunks:
        raise ValueError("没有解码到音频数据")
    samples = np.concatenate(chunks)
    duration = len(samples) / 16000.0
    return samples, duration


def split_by_silence(samples, sr: int = 16000, min_sec: float = 12.0, max_sec: float = 26.0):
    """Split samples at low-energy pauses between min_sec and max_sec to avoid cutting words."""
    import numpy as np

    total = len(samples)
    if total <= int(max_sec * sr):
        return [(0, total)]

    win = int(0.05 * sr)  # 50ms energy window
    ranges = []
    start = 0
    while start < total:
        hard_end = min(start + int(max_sec * sr), total)
        if hard_end >= total:
            ranges.append((start, total))
            break
        search_from = start + int(min_sec * sr)
        best_pos = hard_end
        if search_from < hard_end - win:
            segment = samples[search_from:hard_end]
            n_frames = len(segment) // win
            if n_frames > 0:
                frames = segment[: n_frames * win].reshape(n_frames, win)
                rms = np.sqrt(np.mean(frames * frames, axis=1))
                min_idx = int(np.argmin(rms))
                best_pos = search_from + min_idx * win + win // 2
        ranges.append((start, best_pos))
        start = best_pos
    return ranges


def clean_sensevoice_text(text: str) -> str:
    return SPECIAL_TAG_RE.sub("", text).strip()


def transcribe_sherpa(path: Path, model_name: str, language: str):
    import sherpa_onnx

    mdir = ensure_sensevoice()
    lang_map = {"zh": "zh", "en": "en", "ja": "ja", "ko": "ko", "yue": "yue", "auto": "auto"}
    sv_lang = lang_map.get(language, "auto")
    recognizer = sherpa_onnx.OfflineRecognizer.from_sense_voice(
        model=str(mdir / "model.int8.onnx"),
        tokens=str(mdir / "tokens.txt"),
        language=sv_lang,
        use_itn=True,
        num_threads=min(4, os.cpu_count() or 4),
    )
    samples, duration = decode_audio_16k(path)
    t0 = time.time()
    segments, texts = [], []
    for s_idx, e_idx in split_by_silence(samples, 16000):
        piece = samples[s_idx:e_idx]
        if len(piece) < 1600:  # < 0.1s
            continue
        stream = recognizer.create_stream()
        stream.accept_waveform(16000, piece)
        recognizer.decode_stream(stream)
        text = clean_sensevoice_text(stream.result.text)
        if text:
            segments.append(
                {
                    "start": round(s_idx / 16000.0, 2),
                    "end": round(e_idx / 16000.0, 2),
                    "text": text,
                }
            )
            texts.append(text)
    return {
        "language": sv_lang,
        "duration": round(duration, 1),
        "text": "".join(texts),
        "segments": segments,
        "engine": "sherpa-onnx(sense-voice)",
        "elapsed": round(time.time() - t0, 1),
    }


def transcribe_fw(path: Path, model_name: str, language: str):
    from faster_whisper import WhisperModel

    endpoints = [None, "https://hf-mirror.com"]
    last = None
    for ep in endpoints:
        if ep:
            os.environ["HF_ENDPOINT"] = ep
        try:
            model = WhisperModel(
                model_name,
                device="cpu",
                compute_type="int8",
                download_root=str(CACHE),
            )
            break
        except Exception as e:
            last = e
            if not any(
                k in str(e).lower()
                for k in ("connection", "timeout", "getaddrinfo", "max retries", "ssl")
            ):
                raise
    else:
        raise RuntimeError(f"faster-whisper 模型加载失败：{last}")

    t0 = time.time()
    lang_arg = None if language == "auto" else language
    seg_iter, info = model.transcribe(str(path), language=lang_arg, vad_filter=True)
    segments, texts = [], []
    for seg in seg_iter:
        t = seg.text.strip()
        if t:
            segments.append(
                {"start": round(seg.start, 2), "end": round(seg.end, 2), "text": t}
            )
            texts.append(t)
    return {
        "language": info.language,
        "duration": round(info.duration, 1),
        "text": "".join(texts),
        "segments": segments,
        "engine": f"faster-whisper({model_name})",
        "elapsed": round(time.time() - t0, 1),
    }


def pick_engine(requested: str):
    available = []
    try:
        import sherpa_onnx  # noqa: F401
        available.append("sherpa")
    except Exception:
        pass
    try:
        from faster_whisper import WhisperModel  # noqa: F401
        available.append("faster-whisper")
    except Exception:
        pass

    if not available:
        print(INSTALL_HINT, file=sys.stderr)
        sys.exit(3)

    if requested == "auto":
        return available[0]
    if requested not in available:
        raise SystemExit(f"请求的引擎 {requested} 不可用，当前可用：{available}")
    return requested


def main():
    ap = argparse.ArgumentParser(description="本地语音转写（不上传录音）")
    ap.add_argument("audio", nargs="+", help="音频文件，可多个（mp3/m4a/wav/flac/ogg/mp4…）")
    ap.add_argument(
        "--engine",
        default="auto",
        choices=["auto", "sherpa", "faster-whisper"],
        help="转写引擎（默认 auto，优先 sherpa SenseVoice）",
    )
    ap.add_argument(
        "--model",
        default="small",
        help="faster-whisper 模型尺寸 tiny/base/small/medium（默认 small）",
    )
    ap.add_argument("--language", default="zh", help="语言代码 zh/en/auto 等（默认 zh）")
    ap.add_argument("--format", default="json", choices=["json", "txt"], help="输出格式")
    ap.add_argument("--out", help="单文件时将结果写入指定文件")
    ap.add_argument("--out-dir", help="多文件时将结果写入该目录")
    args = ap.parse_args()

    engine = pick_engine(args.engine)
    fns = {"sherpa": transcribe_sherpa, "faster-whisper": transcribe_fw}
    results = []
    for a in args.audio:
        p = Path(a)
        if not p.exists():
            results.append({"file": str(p), "error": "文件不存在"})
            continue
        try:
            r = fns[engine](p, args.model, args.language)
        except Exception as e:
            r = {"file": str(p), "error": f"转写失败: {type(e).__name__}: {e}"}
        r["file"] = str(p)
        results.append(r)

    if args.format == "txt":
        output_text = "\n\n".join(
            f"[{Path(r['file']).name}]\n{r.get('text') or r.get('error', '')}"
            for r in results
        )
    else:
        payload = results[0] if len(results) == 1 else results
        output_text = json.dumps(payload, ensure_ascii=False, indent=2)

    if args.out:
        Path(args.out).write_text(output_text, encoding="utf-8")
        print(f"已写入 {args.out}")
    elif args.out_dir:
        d = Path(args.out_dir)
        d.mkdir(parents=True, exist_ok=True)
        ext = ".txt" if args.format == "txt" else ".transcript.json"
        for r in results:
            out = d / (Path(r["file"]).stem + ext)
            content = (
                r.get("text") or r.get("error", "")
                if args.format == "txt"
                else json.dumps(r, ensure_ascii=False, indent=2)
            )
            out.write_text(content, encoding="utf-8")
            print(f"已写入 {out}")
    else:
        print(output_text)


if __name__ == "__main__":
    main()
