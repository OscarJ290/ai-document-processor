"""
AI Document Processor - Portfolio Project
Author: Oscar J. Villa García
Description: Extracts structured data from PDFs, images and text files using Claude API.
             Outputs clean JSON and Excel reports. Zero templates needed.
"""

import os, re, sys, json, math, base64, logging, argparse
from pathlib import Path
from datetime import datetime
from dotenv import load_dotenv
import requests
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

load_dotenv()

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
log = logging.getLogger(__name__)

OUTPUT_DIR = Path(__file__).parent.parent / "output"
CLAUDE_API = "https://api.anthropic.com/v1/messages"
MODEL = os.getenv("ANTHROPIC_MODEL", "claude-sonnet-5-5")
DEFAULT_TIMEOUT = 300  # seconds
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".gif"}
TEXT_EXTS  = {".txt", ".md", ".csv", ".json", ".xml", ".html"}
PDF_EXT = ".pdf"
SUPPORTED_EXTS = IMAGE_EXTS | TEXT_EXTS | {PDF_EXT}

# A ```json ... ``` or ``` ... ``` fence wrapping the whole response.
CODE_FENCE_RE = re.compile(r"```(?:json)?[ \t]*\n?(.*?)\n?[ \t]*```", re.DOTALL | re.IGNORECASE)

SYSTEM_PROMPT = """You are a document data extraction expert.
Extract ALL structured information from the provided document.
Return ONLY a valid JSON object — no markdown, no explanation.
Use snake_case keys. Group related fields into nested objects.
If a value is not found, use null. Always include a "document_type" field."""

def get_timeout():
    """Return the API timeout in seconds, taken from ANTHROPIC_TIMEOUT when it is set."""
    raw = os.getenv("ANTHROPIC_TIMEOUT")
    if raw is None:
        return DEFAULT_TIMEOUT
    try:
        timeout = float(raw)
    except ValueError:
        timeout = math.nan
    if not math.isfinite(timeout) or timeout <= 0:
        raise ValueError(f"ANTHROPIC_TIMEOUT must be a positive number of seconds, got {raw!r}.")
    return timeout

def call_claude(messages, system=""):
    api_key = os.getenv("ANTHROPIC_API_KEY")
    if not api_key:
        raise EnvironmentError("ANTHROPIC_API_KEY not set.")
    payload = {"model": MODEL, "max_tokens": 16000, "messages": messages}
    if system:
        payload["system"] = system
    resp = requests.post(CLAUDE_API, headers={"x-api-key": api_key, "anthropic-version": "2023-06-01", "content-type": "application/json"}, json=payload, timeout=get_timeout())
    if resp.status_code >= 400:
        try:
            err = resp.json().get("error", {})
            detail = f"{err.get('type', 'error')}: {err.get('message', '')}"
        except ValueError:
            detail = resp.text[:500]
        detail = detail.replace(api_key, "[redacted]")
        raise requests.HTTPError(f"Claude API returned HTTP {resp.status_code}: {detail}", response=resp)
    body = resp.json()
    # The response can hold thinking blocks before the text, so collect only text blocks.
    texts = [block["text"] for block in body.get("content", []) if block.get("type") == "text"]
    if not texts:
        raise RuntimeError(f"Claude API returned no text (stop_reason: {body.get('stop_reason')})")
    return "".join(texts)

def encode_file(path):
    ext = path.suffix.lower()
    media_map = {".pdf": "application/pdf", ".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".webp": "image/webp", ".gif": "image/gif"}
    return base64.standard_b64encode(path.read_bytes()).decode("utf-8"), media_map.get(ext, "application/octet-stream")

def build_message(file_path, extraction_hint=""):
    ext = file_path.suffix.lower()
    hint_text = f"\n\nExtraction focus: {extraction_hint}" if extraction_hint else ""
    if ext in IMAGE_EXTS or ext == PDF_EXT:
        data, media_type = encode_file(file_path)
        content_type = "document" if ext == PDF_EXT else "image"
        return [{"role": "user", "content": [{"type": content_type, "source": {"type": "base64", "media_type": media_type, "data": data}}, {"type": "text", "text": f"Extract all structured data from this document.{hint_text}"}]}]
    text = file_path.read_text(encoding="utf-8", errors="ignore")
    return [{"role": "user", "content": f"Extract all structured data from this document:\n\n{text}{hint_text}"}]

def strip_code_fence(text):
    text = text.strip()
    match = CODE_FENCE_RE.fullmatch(text)
    return match.group(1).strip() if match else text

def process_file(file_path, extraction_hint=""):
    if file_path.suffix.lower() not in SUPPORTED_EXTS:
        raise ValueError(f"unsupported file type '{file_path.suffix}'")
    log.info(f"Processing: {file_path.name}")
    messages = build_message(file_path, extraction_hint)
    raw = call_claude(messages, system=SYSTEM_PROMPT)
    clean = strip_code_fence(raw)
    try:
        data = json.loads(clean)
    except json.JSONDecodeError:
        data = {"raw_extraction": raw}
    data["_source_file"] = file_path.name
    data["_processed_at"] = datetime.now().isoformat()
    return data

def collect_files(target):
    """Return the files to process: the target itself, or the supported files in a folder."""
    if not target.is_dir():
        return [target]
    files = []
    for f in sorted(target.iterdir()):
        if not f.is_file():
            continue
        if f.name.startswith("."):
            log.warning(f"Skipping hidden file: {f.name}")
            continue
        if f.suffix.lower() not in SUPPORTED_EXTS:
            log.warning(f"Skipping unsupported file type: {f.name}")
            continue
        files.append(f)
    return files

def process_batch(files, extraction_hint=""):
    """Process each file on its own; a failure is recorded in results and the batch goes on."""
    results = []
    for f in files:
        try:
            results.append(process_file(f, extraction_hint))
        except Exception as e:
            log.error(f"Failed: {f.name}: {type(e).__name__}: {e}")
            results.append({"_source_file": f.name, "_error": f"{type(e).__name__}: {e}"})
    return results

def flatten(d, prefix=""):
    result = {}
    for k, v in d.items():
        key = f"{prefix}.{k}" if prefix else k
        if isinstance(v, dict):
            result.update(flatten(v, key))
        elif isinstance(v, list):
            result[key] = ", ".join(str(i) for i in v)
        else:
            result[key] = v
    return result

def save_outputs(results, label="extraction"):
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    json_path = OUTPUT_DIR / f"{label}_{ts}.json"
    json_path.write_text(json.dumps(results, indent=2, ensure_ascii=False), encoding="utf-8")
    df = pd.DataFrame([flatten(r) for r in results])
    xlsx_path = OUTPUT_DIR / f"{label}_{ts}.xlsx"
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Extracted Data")
        ws = writer.book.active
        for col in range(1, len(df.columns)+1):
            cell = ws.cell(row=1, column=col)
            cell.fill = PatternFill("solid", fgColor="1F4E79")
            cell.font = Font(bold=True, color="FFFFFF")
            ws.column_dimensions[get_column_letter(col)].width = 22
        ws.freeze_panes = "A2"
    log.info(f"Saved: {json_path} | {xlsx_path}")
    return {"json": json_path, "xlsx": xlsx_path}

def main(argv=None):
    parser = argparse.ArgumentParser(description="AI Document Processor — Claude API")
    parser.add_argument("input", help="Path to file or directory")
    parser.add_argument("--hint", default="", help="Extraction focus hint")
    parser.add_argument("--label", default="extraction")
    args = parser.parse_args(argv)
    try:
        get_timeout()  # stop before processing any file if the setting is invalid
    except ValueError as e:
        log.error(str(e))
        return 1
    target = Path(args.input).resolve()
    files = collect_files(target)
    if not files:
        log.error(f"No supported files found in {target}")
        return 1
    results = process_batch(files, args.hint)
    failed = sum(1 for r in results if "_error" in r)
    paths = save_outputs(results, args.label)
    print(f"\nProcessed {len(results)} document(s): {len(results) - failed} ok, {failed} failed\n   JSON  -> {paths['json']}\n   Excel -> {paths['xlsx']}")
    return 1 if failed else 0

if __name__ == "__main__":
    sys.exit(main())
