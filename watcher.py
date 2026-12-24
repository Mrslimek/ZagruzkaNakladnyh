#!/usr/bin/env python3
"""Watcher: PDFs in pdf/ -> OCR (OpenRouter) -> JSON -> XLSX -> trusted folder.

Polls the inbox folder, waits until a PDF stops changing (copy finished),
recognizes new invoices via document_parsing.py, builds canonical
XLSX via json_to_xlsx.py and copies it to the trusted Excel folder.
Already processed files are skipped (state kept in watcher_state.json).

Usage (from project root):
    uv run python watcher.py                 # watch forever (Ctrl+C to stop)
    uv run python watcher.py --once          # single pass, then exit
    uv run python watcher.py --trusted-dir "C:\\path\\to\\trusted"
"""
import argparse
import json
import os
import shutil
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent
STATE_FILE = ROOT / "watcher_state.json"
LOG_FILE = ROOT / "watcher.log"


def load_env_file():
    """Load .env next to this script into os.environ (existing vars win)."""
    path = ROOT / ".env"
    try:
        lines = path.read_text(encoding="utf-8").splitlines()
    except OSError:
        return
    for line in lines:
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, value = line.partition("=")
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and value:
            os.environ.setdefault(key, value)


def log(msg):
    line = f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {msg}"
    print(line, flush=True)
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(line + "\n")


def load_state():
    if STATE_FILE.exists():
        try:
            return json.loads(STATE_FILE.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def save_state(state):
    STATE_FILE.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")


def default_trusted_dir():
    desktop = Path.home() / "Desktop"
    for cand in sorted(desktop.glob("*/xlsx/zagruzka_nakladnoy")):
        if cand.is_dir():
            return cand
    return ROOT / "xlsx" / "zagruzka_nakladnoy"


def run_step(args, label):
    log(f"{label}: " + " ".join(str(a) for a in args))
    proc = subprocess.run(args, cwd=ROOT, capture_output=True, text=True, encoding="utf-8", errors="replace")
    tail = (proc.stdout or "")[-1500:] + (proc.stderr or "")[-1500:]
    if proc.returncode != 0:
        log(f"{label} FAILED rc={proc.returncode}:\n{tail}")
        return False
    log(f"{label} OK")
    return True


_PAGE_COUNT_CACHE = {}


def pdf_page_count(pdf: Path):
    try:
        st = pdf.stat()
        cache_key = (str(pdf), st.st_size, int(st.st_mtime))
    except OSError:
        return 1
    if cache_key in _PAGE_COUNT_CACHE:
        return _PAGE_COUNT_CACHE[cache_key]
    count = 1
    if pdf.suffix.lower() == ".pdf":
        try:
            import pymupdf as fitz
            with fitz.open(pdf) as doc:
                count = doc.page_count or 1
        except Exception as e:
            log(f"WARN cannot count pages of {pdf.name} ({e!r}), assuming 1 page")
            count = 1
    _PAGE_COUNT_CACHE[cache_key] = count
    return count


def ensure_xlsx(number, trusted_dir: Path):
    results_dir = ROOT / "results"
    result_json = results_dir / f"{number}.result.json"
    xlsx = results_dir / f"{number}.xlsx"
    trusted_xlsx = trusted_dir / f"{number}.xlsx"
    if not result_json.exists():
        return False
    if not xlsx.exists():
        if not run_step([sys.executable, "json_to_xlsx.py", str(result_json)], f"XLSX {number}"):
            return False
    trusted_dir.mkdir(parents=True, exist_ok=True)
    if (not trusted_xlsx.exists()) or trusted_xlsx.stat().st_mtime < xlsx.stat().st_mtime:
        shutil.copy2(xlsx, trusted_xlsx)
        log(f"COPIED {number}.xlsx -> {trusted_xlsx}")
    return True


def _save_partial_state(state, name, key, pages_map, numbers):
    state[name] = {"key": key + "#partial", "numbers": numbers, "pages": pages_map,
                   "done_at": datetime.now().isoformat(timespec="seconds")}
    save_state(state)


def process_multipage(pdf: Path, trusted_dir: Path, model: str, state: dict, failed: set, pages_count: int):
    name = pdf.name
    key = f"{name}|{pdf.stat().st_size}|{int(pdf.stat().st_mtime)}"
    results_dir = ROOT / "results"
    results_dir.mkdir(parents=True, exist_ok=True)
    entry = state.get(name, {})
    pages_map = dict(entry.get("pages", {})) if entry.get("key") in (key, key + "#partial") else {}
    numbers = list(entry.get("numbers", [])) if entry.get("key") in (key, key + "#partial") else []
    log(f"MULTIPAGE {name}: {pages_count} pages")
    tmp_dir = results_dir / "_split_tmp"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    for idx in range(1, pages_count + 1):
        page_key = f"{key}#p{idx}"
        if page_key in failed:
            continue
        known = pages_map.get(str(idx))
        if known is not None:
            if known:
                if known not in numbers:
                    numbers.append(known)
                if not ensure_xlsx(known, trusted_dir):
                    failed.add(page_key)
            continue
        jpg = tmp_dir / f"{pdf.stem}_p{idx}.jpg"
        split_json = results_dir / f"_split_{pdf.stem}_p{idx}.result.json"
        try:
            import pymupdf as fitz
            zoom = 200 / 72
            with fitz.open(pdf) as doc:
                pix = doc[idx - 1].get_pixmap(matrix=fitz.Matrix(zoom, zoom))
            jpg.write_bytes(pix.tobytes("jpeg"))
        except Exception as e:
            log(f"RENDER {name} p{idx} FAILED: {e!r}")
            failed.add(page_key)
            continue
        ok = run_step(
            [sys.executable, "document_parsing.py", str(jpg),
             "--model", model, "--reasoning-effort", "low", "--max-tokens", "8192",
             "--out", str(split_json)],
            f"OCR {name} p{idx}")
        try:
            jpg.unlink(missing_ok=True)
        except OSError:
            pass
        if not ok:
            failed.add(page_key)
            continue
        try:
            data = json.loads(split_json.read_text(encoding="utf-8"))
        except Exception as e:
            log(f"PAGE JSON {name} p{idx} unreadable: {e!r}")
            failed.add(page_key)
            continue
        num = str(data.get("number") or "").strip()
        if not num or not data.get("items"):
            log(f"SKIP page {idx} of {name}: no invoice number/items recognized")
            pages_map[str(idx)] = ""
            _save_partial_state(state, name, key, pages_map, numbers)
            try:
                split_json.unlink(missing_ok=True)
            except OSError:
                pass
            continue
        target = num
        if (results_dir / f"{target}.result.json").exists() and target not in numbers:
            target = f"{num}_p{idx}"
            log(f"WARN duplicate invoice number {num} in {name} p{idx}, saving as {target}")
        meta_src = Path(str(split_json)[:-len(".json")] + ".meta.json")
        shutil.move(str(split_json), str(results_dir / f"{target}.result.json"))
        if meta_src.exists():
            shutil.move(str(meta_src), str(results_dir / f"{target}.result.meta.json"))
        pages_map[str(idx)] = target
        numbers.append(target)
        _save_partial_state(state, name, key, pages_map, numbers)
        if not ensure_xlsx(target, trusted_dir):
            failed.add(page_key)
    try:
        tmp_dir.rmdir()
    except OSError:
        pass
    if len(pages_map) >= pages_count:
        state[name] = {"key": key, "numbers": numbers, "pages": pages_map,
                       "xlsx_dir": str(trusted_dir),
                       "done_at": datetime.now().isoformat(timespec="seconds")}
        save_state(state)
        log(f"DONE MULTIPAGE {name}: {', '.join(numbers) if numbers else 'no invoices recognized'}")
    else:
        _save_partial_state(state, name, key, pages_map, numbers)


def process_pdf(pdf: Path, trusted_dir: Path, model: str, state: dict, failed: set):
    name = pdf.name
    number = Path(name).stem.split("_")[0]
    key = f"{name}|{pdf.stat().st_size}|{int(pdf.stat().st_mtime)}"
    if key in failed:
        return
    results_dir = ROOT / "results"
    result_json = results_dir / f"{number}.result.json"
    xlsx = results_dir / f"{number}.xlsx"
    trusted_xlsx = trusted_dir / f"{number}.xlsx"

    # State is the source of truth: once processed, never re-copy the XLSX
    # even if the user renamed/moved it in the trusted folder (e.g. +prefix).
    already = state.get(name, {}).get("key") == key
    if already:
        return

    pages_count = pdf_page_count(pdf)
    if pages_count > 1:
        process_multipage(pdf, trusted_dir, model, state, failed, pages_count)
        return

    if not result_json.exists():
        ok = run_step(
            [sys.executable, "document_parsing.py", str(pdf), "--render-pdf",
             "--model", model, "--reasoning-effort", "low", "--max-tokens", "8192"],
            f"OCR {number}")
        if not ok:
            failed.add(key)
            return
    if not ensure_xlsx(number, trusted_dir):
        failed.add(key)
        return
    state[name] = {"key": key, "number": number, "xlsx": str(trusted_xlsx),
                   "done_at": datetime.now().isoformat(timespec="seconds")}
    save_state(state)
    log(f"DONE {number} ({name})")

def file_stable(path: Path, cache: dict):
    try:
        st = path.stat()
    except OSError:
        return False
    sig = (st.st_size, st.st_mtime)
    prev = cache.get(path)
    cache[path] = sig
    return prev == sig


def scan_once(inbox: Path, trusted_dir: Path, model: str, state: dict, failed: set, stable_cache: dict, once: bool = False):
    pdfs = sorted(p for p in inbox.glob("*.pdf")
                  if not p.name.startswith(("~$", ".")))
    for pdf in pdfs:
        number = pdf.stem.split("_")[0]
        cur_key = f"{pdf.name}|{pdf.stat().st_size}|{int(pdf.stat().st_mtime)}"
        if state.get(pdf.name, {}).get("key") == cur_key:
            continue
        results_dir = ROOT / "results"
        done_everything = pdf_page_count(pdf) == 1 \
            and (results_dir / f"{number}.result.json").exists() \
            and (results_dir / f"{number}.xlsx").exists() \
            and (trusted_dir / f"{number}.xlsx").exists()
        if done_everything:
            key = f"{pdf.name}|{pdf.stat().st_size}|{int(pdf.stat().st_mtime)}"
            if state.get(pdf.name, {}).get("key") != key:
                state[pdf.name] = {"key": key, "number": number,
                                   "xlsx": str(trusted_dir / f"{number}.xlsx"),
                                   "done_at": datetime.now().isoformat(timespec="seconds")}
                save_state(state)
                log(f"FOUND DONE {number} ({pdf.name}) - пропускаем, копия в доверенной папке есть")
            continue
        if not once and not file_stable(pdf, stable_cache):
            continue
        process_pdf(pdf, trusted_dir, model, state, failed)


def main():
    ap = argparse.ArgumentParser(description="Watcher PDF -> XLSX -> trusted folder")
    ap.add_argument("--inbox", default=str(ROOT / "pdf"), help="folder with incoming PDFs")
    ap.add_argument("--xlsx-dir", "--trusted-dir", dest="trusted_dir", default=None, help="where to put ready XLSX (default: Desktop\\*\\xlsx\\zagruzka_nakladnoy)")
    ap.add_argument("--model", default="meta/muse-ember-1.1")
    ap.add_argument("--interval", type=int, default=5, help="polling interval, seconds")
    ap.add_argument("--once", action="store_true", help="single scan and exit")
    args = ap.parse_args()

    inbox = Path(args.inbox)
    trusted_dir = Path(args.trusted_dir) if args.trusted_dir else default_trusted_dir()
    inbox.mkdir(parents=True, exist_ok=True)
    trusted_dir.mkdir(parents=True, exist_ok=True)
    load_env_file()
    proxy_file = ROOT / "proxy.txt"
    if proxy_file.exists() and not os.environ.get("HTTPS_PROXY"):
        proxy_url = proxy_file.read_text(encoding="utf-8").strip()
        if proxy_url:
            os.environ["HTTPS_PROXY"] = proxy_url
            os.environ["https_proxy"] = proxy_url
    if not os.environ.get("HTTPS_PROXY") and os.environ.get("PROXY_URL"):
        os.environ["HTTPS_PROXY"] = os.environ["PROXY_URL"]
        os.environ["https_proxy"] = os.environ["PROXY_URL"]
    state = load_state()
    failed = set()
    stable_cache = {}
    log(f"START inbox={inbox} trusted={trusted_dir} model={args.model} once={args.once}")
    while True:
        try:
            scan_once(inbox, trusted_dir, args.model, state, failed, stable_cache, once=args.once)
        except Exception as e:
            log(f"SCAN ERROR: {e!r}")
        if args.once:
            break
        time.sleep(args.interval)


if __name__ == "__main__":
    main()
