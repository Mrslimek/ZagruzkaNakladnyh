#!/usr/bin/env python3
"""Тест: скан товарной накладной -> JSON через OpenRouter (Gemini Flash-Lite).

Использование:
    export OPENROUTER_API_KEY=sk-or-...
    python3 document_parsing.py /path/to/scan.jpg

Опции:
    --model ID        модель OpenRouter (по умолчанию google/gemini-2.5-flash-lite,
                      можно также задать env OPENROUTER_MODEL)
    --out FILE        куда писать распарсенный JSON (по умолчанию results/<номер>.result.json)
    --timeout SEC     таймаут запроса (по умолчанию 180)
    --dry-run         не вызывать API, только показать, что будет отправлено

Требуется только стандартная библиотека Python. Ключ берётся из OPENROUTER_API_KEY
и никуда не печатается.
"""
import argparse
import base64
import json
import os
import shutil
import statistics
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.request

API_URL = "https://openrouter.ai/api/v1/chat/completions"
DEFAULT_MODEL = os.environ.get("OPENROUTER_MODEL", "google/gemini-2.5-flash-lite")

PROMPT = """Ты распознаёшь отсканированную товарную накладную (форма ТН-1, Республика Беларусь).

Верни ТОЛЬКО JSON по заданной схеме, без пояснений и без markdown-обёртки.

Правила:
- Переписывай текст точно как напечатано: наименования, адреса, номера.
- Номер документа — строка, сохраняй ведущие нули (например "0971084").
- Дату документа верни в ISO-формате ГГГГ-ММ-ДД.
- Все суммы, цены и количества — числами (не строками), десятичный разделитель — точка.
  Цены и суммы округляй до 2 знаков как напечатано.
- Ставку НДС верни числом процентов (например 20), если напечатано "20%".
- items — только строки товаров из товарного раздела, без строки "ИТОГО" и без подписей.
- sender бери СТРОГО из блока, подписанного "Грузоотправитель" (первый блок, выше на листе),
  receiver — СТРОГО из блока "Грузополучатель" (второй блок, ниже). Не определяй отправителя
  по смыслу покупки/продажи и не меняй их местами.
- В верхней части листа есть строка "УНП Грузоотправителя: ... УНП Грузополучателя: ...".
  Перепиши ОБА номера полностью цифрами в unp отправителя и получателя соответственно.
  Если цифра не читается — ставь null, не угадывай.
- Наименования товаров переписывай буква в букву, как напечатано, не заменяя похожие слова
  "более осмысленными" (следи за словами типа Прижимной vs Пружинна — читай каждую букву).
  Латинские коды и бренды (BF, BA002/1NM, NIELSEN, RS-Foam) пиши латиницей, при этом
  "ПВХ" — кириллицей. Адреса (дом, помещение, корпус) переписывай точно по цифрам.
- Если поля на документе нет или оно не читается — ставь null. Ничего не додумывай.
- Колонки таблицы на бланке: 1 Наименование товара, 2 Единица измерения, 3 Количество,
  4 Цена, 5 Стоимость без НДС, 6 Ставка НДС %, 7 Сумма НДС, 8 Стоимость с НДС, 9 Примечание.
- В totals занеси напечатанные итоги: стоимость без НДС, всего НДС, стоимость с НДС."""

SCHEMA = {
    "type": "object",
    "additionalProperties": False,
    "required": ["document_type", "series", "number", "date", "sender", "receiver",
                 "basis", "items", "totals", "vat_amount_in_words", "total_in_words"],
    "properties": {
        "document_type": {"type": ["string", "null"]},
        "series": {"type": ["string", "null"]},
        "number": {"type": ["string", "null"]},
        "date": {"type": ["string", "null"]},
        "sender": {
            "type": "object", "additionalProperties": False,
            "required": ["name", "unp", "address"],
            "properties": {
                "name": {"type": ["string", "null"]},
                "unp": {"type": ["string", "null"]},
                "address": {"type": ["string", "null"]},
            },
        },
        "receiver": {
            "type": "object", "additionalProperties": False,
            "required": ["name", "unp", "address"],
            "properties": {
                "name": {"type": ["string", "null"]},
                "unp": {"type": ["string", "null"]},
                "address": {"type": ["string", "null"]},
            },
        },
        "basis": {"type": ["string", "null"]},
        "items": {
            "type": "array",
            "items": {
                "type": "object", "additionalProperties": False,
                "required": ["name", "unit", "quantity", "price", "amount_without_vat",
                             "vat_rate_percent", "vat_amount", "amount_with_vat", "note"],
                "properties": {
                    "name": {"type": ["string", "null"]},
                    "unit": {"type": ["string", "null"]},
                    "quantity": {"type": ["number", "null"]},
                    "price": {"type": ["number", "null"]},
                    "amount_without_vat": {"type": ["number", "null"]},
                    "vat_rate_percent": {"type": ["number", "null"]},
                    "vat_amount": {"type": ["number", "null"]},
                    "amount_with_vat": {"type": ["number", "null"]},
                    "note": {"type": ["string", "null"]},
                },
            },
        },
        "totals": {
            "type": "object", "additionalProperties": False,
            "required": ["amount_without_vat", "vat_amount", "amount_with_vat"],
            "properties": {
                "amount_without_vat": {"type": ["number", "null"]},
                "vat_amount": {"type": ["number", "null"]},
                "amount_with_vat": {"type": ["number", "null"]},
            },
        },
        "vat_amount_in_words": {"type": ["string", "null"]},
        "total_in_words": {"type": ["string", "null"]},
    },
}

MIME_BY_EXT = {
    ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png",
    ".webp": "image/webp", ".gif": "image/gif", ".pdf": "application/pdf",
}


def render_pdf_first_page(path, pdf_dpi=200):
    """JPEG 1-й страницы PDF. PyMuPDF (ставится через uv) или системный pdftoppm."""
    try:
        import pymupdf as fitz
    except ImportError:
        fitz = None
    if fitz is not None:
        zoom = pdf_dpi / 72
        with fitz.open(path) as doc:
            pix = doc[0].get_pixmap(matrix=fitz.Matrix(zoom, zoom))
        return pix.tobytes("jpeg")
    if not shutil.which("pdftoppm"):
        raise SystemExit(
            "--render-pdf: нет PyMuPDF и нет pdftoppm. "
            "Выполните `uv sync` (зависимость PyMuPDF в pyproject.toml) "
            "или поставьте системный poppler-utils и добавьте его в PATH."
        )
    fd, tmp_jpg = tempfile.mkstemp(suffix=".jpg")
    os.close(fd)
    os.unlink(tmp_jpg)
    try:
        subprocess.run(
            ["pdftoppm", "-jpeg", "-r", str(pdf_dpi), "-singlefile", path, tmp_jpg[:-4]],
            check=True, capture_output=True,
        )
        with open(tmp_jpg, "rb") as f:
            return f.read()
    finally:
        if os.path.exists(tmp_jpg):
            os.unlink(tmp_jpg)


def build_content(path, render_pdf=False, pdf_dpi=200):
    ext = os.path.splitext(path)[1].lower()
    mime = MIME_BY_EXT.get(ext)
    if not mime:
        raise SystemExit(f"Неподдерживаемый тип файла: {path} (нужен jpg/png/webp/pdf)")
    if mime == "application/pdf" and render_pdf:
        raw = render_pdf_first_page(path, pdf_dpi)
        mime = "image/jpeg"
    else:
        with open(path, "rb") as f:
            raw = f.read()
    b64 = base64.b64encode(raw).decode("ascii")
    data_uri = f"data:{mime};base64,{b64}"
    if mime == "application/pdf":
        part = {"type": "file", "file": {"filename": os.path.basename(path), "file_data": data_uri}}
    else:
        part = {"type": "image_url", "image_url": {"url": data_uri}}
    return [{"type": "text", "text": PROMPT}, part], mime


def default_out_path(input_path):
    """results/<номер накладной>.result.json рядом с местом запуска.

    Номер — первый токен имени входного файла (0413726_YaR_2026-12-08.pdf -> 0413726),
    чтобы имя результата не зависело от модели и суффиксов скана.
    """
    stem = os.path.splitext(os.path.basename(input_path))[0]
    number = stem.split("_")[0] if stem.split("_")[0].isdigit() else stem
    return os.path.join("results", f"{number}.result.json")


def build_payload(model, path, render_pdf=False, pdf_dpi=200, max_tokens=4096, require_params=True, reasoning_effort=None):
    content, mime = build_content(path, render_pdf, pdf_dpi)
    payload = {
        "model": model,
        "messages": [{"role": "user", "content": content}],
        "temperature": 0,
        "max_tokens": max_tokens,
        "response_format": {
            "type": "json_schema",
            "json_schema": {"name": "tovarnaya_nakladnaya", "strict": True, "schema": SCHEMA},
        },
    }
    if require_params:
        payload["provider"] = {"require_parameters": True}
    if reasoning_effort:
        payload["reasoning"] = {"effort": reasoning_effort}
    return payload, mime


def extract_json(text):
    text = text.strip()
    if text.startswith("```"):
        lines = text.splitlines()
        text = "\n".join(l for l in lines if not l.strip().startswith("```")).strip()
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        start, end = text.find("{"), text.rfind("}")
        if start >= 0 and end > start:
            return json.loads(text[start:end + 1])
        raise


def check_totals(data):
    """Локальная сверка сумм. Предупреждения идут в stderr, stdout не трогаем."""
    warns = []
    items = data.get("items") or []
    calc_amounts, printed_amounts, printed_vats = [], [], []
    for i, it in enumerate(items, 1):
        q, p = it.get("quantity"), it.get("price")
        amt = it.get("amount_without_vat")
        if q is not None and p is not None:
            expected = round(q * p, 2)
            calc_amounts.append(expected)
            if amt is not None and abs(expected - amt) > 0.02:
                warns.append(f"строка {i}: количество*цена={expected}, напечатано={amt}")
        elif amt is not None:
            calc_amounts.append(amt)
        if amt is not None:
            printed_amounts.append(amt)
        if it.get("vat_amount") is not None:
            printed_vats.append(it["vat_amount"])
    totals = data.get("totals") or {}
    t_amt = totals.get("amount_without_vat")
    if t_amt is not None and calc_amounts:
        s = round(statistics.fsum(calc_amounts), 2)
        if abs(s - t_amt) > 0.05:
            warns.append(f"итого без НДС: расчёт {s}, напечатано {t_amt}")
    t_vat = totals.get("vat_amount")
    if t_vat is not None and printed_vats:
        s = round(statistics.fsum(printed_vats), 2)
        if abs(s - t_vat) > 0.05:
            warns.append(f"НДС по строкам: {s}, напечатано {t_vat}")
    t_all = totals.get("amount_with_vat")
    if t_amt is not None and t_vat is not None and t_all is not None:
        if abs(round(t_amt + t_vat, 2) - t_all) > 0.05:
            warns.append(f"без НДС + НДС = {round(t_amt + t_vat, 2)}, напечатано всего {t_all}")
    return warns


def main():
    ap = argparse.ArgumentParser(description="Скан накладной -> JSON через OpenRouter")
    ap.add_argument("path", help="путь к скану (jpg/png/webp/pdf)")
    ap.add_argument("--model", default=DEFAULT_MODEL, help="ID модели OpenRouter")
    ap.add_argument("--out", help="файл для результата (по умолчанию рядом с входным)")
    ap.add_argument("--timeout", type=int, default=180)
    ap.add_argument("--render-pdf", action="store_true", help="PDF: отрендерить 1-ю страницу в JPEG и слать картинкой")
    ap.add_argument("--pdf-dpi", type=int, default=200, help="DPI рендера PDF (по умолчанию 200)")
    ap.add_argument("--max-tokens", type=int, default=4096, help="max_tokens ответа (reasoning-моделям нужно больше)")
    ap.add_argument("--no-require-params", action="store_true", help="не слать provider.require_parameters (для моделей, где роутинг иначе даёт 404)")
    ap.add_argument("--reasoning-effort", choices=["minimal", "low", "medium", "high"], help="уровень reasoning для моделей с размышлениями")
    ap.add_argument("--dry-run", action="store_true", help="показать запрос и выйти, API не дёргать")
    args = ap.parse_args()

    if not os.path.isfile(args.path):
        raise SystemExit(f"Файл не найден: {args.path}")

    payload, mime = build_payload(
        args.model, args.path, args.render_pdf, args.pdf_dpi,
        max_tokens=args.max_tokens, require_params=not args.no_require_params,
        reasoning_effort=args.reasoning_effort,
    )

    if args.dry_run:
        preview = json.loads(json.dumps(payload))
        for part in preview["messages"][0]["content"]:
            if part["type"] in ("image_url", "file"):
                holder = part.get("image_url") or part.get("file")
                url = holder.get("url") or holder.get("file_data") or ""
                holder[("url" if "url" in holder else "file_data")] = url[:60] + f"...<base64, {len(url)} симв.>"
        print(json.dumps(preview, ensure_ascii=False, indent=2))
        return

    api_key = os.environ.get("OPENROUTER_API_KEY")
    if not api_key:
        raise SystemExit("Не задан OPENROUTER_API_KEY. Выполни: export OPENROUTER_API_KEY=sk-or-...")

    body = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(
        API_URL, data=body, method="POST",
        headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"},
    )
    t0 = time.time()
    try:
        with urllib.request.urlopen(req, timeout=args.timeout) as resp:
            raw_body = resp.read().decode("utf-8", errors="replace")
    except urllib.error.HTTPError as e:
        err = e.read().decode("utf-8", errors="replace")[:4000]
        err_path = os.path.splitext(
            args.out or default_out_path(args.path)
        )[0] + ".error.txt"
        os.makedirs(os.path.dirname(err_path) or ".", exist_ok=True)
        with open(err_path, "w", encoding="utf-8") as f:
            f.write(f"HTTP {e.code} model={args.model}\n{err}")
        print(f"Ошибка сохранена: {err_path}", file=sys.stderr)
        raise SystemExit(f"OpenRouter HTTP {e.code}:\n{err}")
    except urllib.error.URLError as e:
        raise SystemExit(f"Сеть/API недоступны: {e.reason}")
    elapsed = round(time.time() - t0, 1)

    api = json.loads(raw_body)
    choice = (api.get("choices") or [{}])[0]
    content = ((choice.get("message") or {}).get("content") or "")
    out_path = args.out or default_out_path(args.path)
    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    meta_path = os.path.splitext(out_path)[0] + ".meta.json"

    try:
        data = extract_json(content)
    except Exception:
        raw_path = os.path.splitext(out_path)[0] + ".raw.txt"
        with open(raw_path, "w", encoding="utf-8") as f:
            f.write(content)
        with open(meta_path, "w", encoding="utf-8") as f:
            json.dump({"requested_model": args.model, "served_model": api.get("model"),
                       "usage": api.get("usage"), "finish_reason": choice.get("finish_reason"),
                       "elapsed_sec": elapsed, "input_file": os.path.abspath(args.path),
                       "input_mime": mime, "parse_error": True}, f, ensure_ascii=False, indent=2)
        print(f"Не удалось распарсить JSON. Сырой ответ сохранён: {raw_path}, meta: {meta_path}", file=sys.stderr)
        print(f"Модель провайдера: {api.get('model')}, finish_reason: {choice.get('finish_reason')}", file=sys.stderr)
        raise SystemExit(2)

    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    with open(meta_path, "w", encoding="utf-8") as f:
        json.dump({"requested_model": args.model, "served_model": api.get("model"),
                   "usage": api.get("usage"), "finish_reason": choice.get("finish_reason"),
                   "elapsed_sec": elapsed, "input_file": os.path.abspath(args.path),
                   "input_mime": mime, "input_bytes": os.path.getsize(args.path)}, f, ensure_ascii=False, indent=2)

    usage = api.get("usage") or {}
    print(f"Модель: {api.get('model')} | токены in/out: {usage.get('prompt_tokens')}/{usage.get('completion_tokens')} "
          f"| цена: ${usage.get('cost')} | время: {elapsed}с", file=sys.stderr)
    print(f"JSON сохранён: {out_path}", file=sys.stderr)
    warns = check_totals(data)
    if warns:
        print("Предупреждения сверки сумм:", file=sys.stderr)
        for w in warns:
            print(f"  ! {w}", file=sys.stderr)
    else:
        print("Сверка сумм: OK", file=sys.stderr)

    print(json.dumps(data, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
