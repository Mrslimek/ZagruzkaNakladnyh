#!/usr/bin/env python3
"""JSON от OpenRouter-скрипта распознавания -> XLSX по шаблону товарной накладной.

Использование:
    python3 json_to_xlsx.py result.json [output.xlsx] [--template template.xlsx]

Заполняет шаблон-образец (по умолчанию Tovarnaya_nakladnaya_0971084.xlsx из Примеры/):
шапку (серия/номер/дата), УНП, отправителя/получателя одной ячейкой "имя, адрес"
(так ждёт загрузчик в 1С), основание, строки товара с формулами сумм,
строку ИТОГО и суммы прописью (генерируются из чисел, а не из OCR).
Грузополучатель с каноническими реквизитами из .env
(RECEIVER_UNP / RECEIVER_NAME / RECEIVER_ADDRESS) заполняется вместо OCR.
Спорные/mismatch-ячейки подсвечиваются жёлтым,
предупреждения печатаются в stderr.
"""
import argparse
import copy
import json
import os
import statistics
import sys
from datetime import date

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
_LOCAL_TEMPLATE = os.path.join(_SCRIPT_DIR, "template.xlsx")
DEFAULT_TEMPLATE = (
    os.path.expanduser("~/Downloads/1С/Примеры/Tovarnaya_nakladnaya_0971084.xlsx")
    if not os.path.exists(_LOCAL_TEMPLATE) else _LOCAL_TEMPLATE
)

def _load_env_file():
    """Simple KEY=VALUE loader for .env next to this script. Real env wins."""
    env = {}
    path = os.path.join(_SCRIPT_DIR, ".env")
    try:
        with open(path, encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                key, _, value = line.partition("=")
                env[key.strip()] = value.strip().strip('"').strip("'")
    except OSError:
        pass
    return env


def receiver_constants():
    env = _load_env_file()

    def get(key):
        return os.environ.get(key) or env.get(key) or ""

    unp = get("RECEIVER_UNP").strip()
    name = get("RECEIVER_NAME").strip()
    address = get("RECEIVER_ADDRESS").strip()
    if unp and name:
        return {unp: (name, address)}
    return {}

# OCR unit abbreviations -> canonical names in the 1C units catalog (ЕдиницыИзмерений).
# Values must match catalog names exactly as stored (prefix search in 1C);
# verified against the ЕдиницыИзмерений catalog (SC116) of the base.
# Anything not in the map stays empty in the XLSX (and is reported as a warning).
UNIT_MAP = {
    "шт": "Штука", "штука": "Штука", "штук": "Штука",
    "м": "Метр", "метр": "Метр", "метра": "Метр",
    "мм": "Миллиметр", "миллиметр": "Миллиметр",
    "см": "См", "сантиметр": "См",
    "км": "Км", "километр": "Км",
    "пог.м": "Пог.м.", "п.м": "Пог.м.", "мп": "Пог.м.",
    "погонный метр": "Пог.м.", "погонные метры": "Пог.м.",
    "м2": "кв.метр", "кв.м": "кв.метр", "квм": "кв.метр", "квадратный метр": "кв.метр",
    "м3": "м3", "куб.м": "м3", "кубический метр": "м3",
    "л": "Литр; кубический дециметр", "литр": "Литр; кубический дециметр", "литра": "Литр; кубический дециметр", "литров": "Литр; кубический дециметр",
    "кг": "Килограмм", "килограмм": "Килограмм",
    "г": "Грамм", "грамм": "Грамм",
    "т": "Тонна; метрическая тонна", "тонна": "Тонна; метрическая тонна",
    "лист": "Лист", "листа": "Лист", "листов": "Лист",
    "пар": "Пара (2 шт.)", "пара": "Пара (2 шт.)",
    "упак": "Упаковка", "упаковка": "Упаковка", "упаковки": "Упаковка",
    "рул": "Рулон", "рулон": "Рулон", "рулона": "Рулон",
    "компл": "Компл", "комплект": "Компл",
    "кор": "Коробка", "коробка": "Коробка", "коробки": "Коробка",
    "ящ": "Ящик", "ящик": "Ящик", "ящика": "Ящик",
    "флакон": "Флакон", "бутылка": "Бутылка", "банка": "Банка",
}


def normalize_unit(raw):
    if raw is None:
        return None
    s = str(raw).strip().lower().replace("²", "2").replace("³", "3").replace("ё", "е")
    s = s.replace(". ", ".").strip().rstrip(".")
    s = " ".join(s.split())
    if not s:
        return None
    return UNIT_MAP.get(s)


MONTHS_GEN = ["января", "февраля", "марта", "апреля", "мая", "июня",
              "июля", "августа", "сентября", "октября", "ноября", "декабря"]

ONES_M = ["ноль", "один", "два", "три", "четыре", "пять", "шесть", "семь", "восемь", "девять"]
ONES_F = ["ноль", "одна", "две", "три", "четыре", "пять", "шесть", "семь", "восемь", "девять"]
TEENS = ["десять", "одиннадцать", "двенадцать", "тринадцать", "четырнадцать",
         "пятнадцать", "шестнадцать", "семнадцать", "восемнадцать", "девятнадцать"]
TENS = ["", "", "двадцать", "тридцать", "сорок", "пятьдесят", "шестьдесят",
        "семьдесят", "восемьдесят", "девяносто"]
HUNDREDS = ["", "сто", "двести", "триста", "четыреста", "пятьсот",
            "шестьсот", "семьсот", "восемьсот", "девятьсот"]


def _hundreds(n, feminine=False):
    ones = ONES_F if feminine else ONES_M
    parts = []
    if HUNDREDS[n // 100]:
        parts.append(HUNDREDS[n // 100])
    r = n % 100
    if 10 <= r <= 19:
        parts.append(TEENS[r - 10])
    else:
        if TENS[r // 10]:
            parts.append(TENS[r // 10])
        if r % 10:
            parts.append(ones[r % 10])
    return parts


def _plural(n, forms):
    if 11 <= n % 100 <= 14:
        return forms[2]
    if n % 10 == 1:
        return forms[0]
    if 2 <= n % 10 <= 4:
        return forms[1]
    return forms[2]


def amount_in_words(amount):
    amount = round(float(amount), 2)
    rub = int(amount)
    kop = round((amount - rub) * 100)
    if kop == 100:
        rub += 1
        kop = 0
    parts = []
    thousands, rest = divmod(rub, 1000)
    millions, thousands = divmod(thousands, 1000)
    if millions:
        parts += _hundreds(millions) + [_plural(millions, ("миллион", "миллиона", "миллионов"))]
    if thousands:
        parts += _hundreds(thousands, feminine=True) + [
            _plural(thousands, ("тысяча", "тысячи", "тысяч"))]
    parts += _hundreds(rest)
    if not parts:
        parts = ["ноль"]
    words = " ".join(parts) + " " + _plural(rub, ("рубль", "рубля", "рублей"))
    words += f" {kop:02d} " + _plural(kop, ("копейка", "копейки", "копеек"))
    return words[0].upper() + words[1:]


def fmt_money(amount):
    return f"{amount:,.2f}".replace(",", " ").replace(".", ",") + " BYN"


def date_title_words(iso_date):
    if not iso_date:
        return ""
    y, m, d = (int(x) for x in iso_date.split("-")[:3])
    return f"{d} {MONTHS_GEN[m - 1]} {y} г."


def find_row(ws, needle, col=1, start=1, stop=None):
    stop = stop or ws.max_row
    for r in range(start, stop + 1):
        v = ws.cell(row=r, column=col).value
        if isinstance(v, str) and needle in v:
            return r
    return None


def main():
    ap = argparse.ArgumentParser(description="JSON накладной -> XLSX по шаблону")
    ap.add_argument("json_path", help="JSON от document_parsing.py")
    ap.add_argument("output", nargs="?", help="выходной xlsx (по умолчанию рядом с JSON)")
    ap.add_argument("--template", default=DEFAULT_TEMPLATE)
    args = ap.parse_args()

    try:
        from openpyxl import load_workbook
        from openpyxl.styles import PatternFill
    except ImportError:
        raise SystemExit("Нужен openpyxl: uv run --with openpyxl python3 json_to_xlsx.py ...")

    if ".meta." in os.path.basename(args.json_path) or args.json_path.endswith(".meta.json"):
        raise SystemExit("Это .meta.json (служебный файл запроса), а не результат распознавания")

    with open(args.json_path, encoding="utf-8") as f:
        data = json.load(f)

    if not data.get("items") and not data.get("sender"):
        raise SystemExit("В JSON нет items/sender — похоже на meta-файл, а не на результат распознавания")

    wb = load_workbook(args.template)
    ws = wb.active

    warnings = []
    yellow = PatternFill("solid", fgColor="FFFF00")

    def warn(cell_desc, msg):
        warnings.append(f"{cell_desc}: {msg}")

    # --- строки таблицы: подгоняем число строк под количество товаров ---
    header_row = find_row(ws, "Наименование товара")
    if header_row is None:
        raise SystemExit("В шаблоне не найден заголовок 'Наименование товара'")
    first_item = header_row + 2
    totals_row = find_row(ws, "ИТОГО", start=first_item)
    if totals_row is None:
        raise SystemExit("В шаблоне не найдена строка ИТОГО")

    items = data.get("items") or []
    n = len(items)
    excess = (totals_row - first_item) - n
    if excess < 0:
        # insert_rows ломает объединённые ячейки шаблона (пропись/подписи) — снимаем их заранее
        for rng in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(rng))
        insert_at = totals_row
        ws.insert_rows(insert_at, -excess)
        for r in range(insert_at, insert_at - excess):
            ws.row_dimensions[r].height = 28
            for c in range(1, 10):
                src = ws.cell(row=first_item, column=c)
                dst = ws.cell(row=r, column=c)
                dst.font = copy.copy(src.font)
                dst.border = copy.copy(src.border)
                dst.fill = copy.copy(src.fill)
                dst.alignment = copy.copy(src.alignment)
                dst.number_format = src.number_format
    elif excess > 0:
        ws.delete_rows(first_item + n, excess)

    totals_row = find_row(ws, "ИТОГО", start=first_item)
    last_item = first_item + n - 1

    # --- заголовок ---
    title_row = find_row(ws, "ТОВАРНАЯ НАКЛАДНАЯ", stop=first_item)
    if title_row:
        title = "ТОВАРНАЯ НАКЛАДНАЯ"
        if data.get("series"):
            title += f" Серия {data['series']}"
        if data.get("number"):
            title += f" № {data['number']}"
        if data.get("date"):
            title += f" от {date_title_words(data['date'])}"
        ws.cell(row=title_row, column=1).value = title

    sender = data.get("sender") or {}
    receiver = data.get("receiver") or {}
    recv_const = receiver_constants().get(str(receiver.get("unp") or ""))
    if recv_const:
        receiver_name, receiver_address = recv_const
    else:
        receiver_name = receiver.get("name") or ""
        receiver_address = receiver.get("address") or ""

    def put_label_row(label, col_value, value, label_col=1):
        r = find_row(ws, label, col=label_col, stop=first_item)
        if r is None:
            warn(f"шапка {label}", "не найдена строка в шаблоне")
            return None
        cell = ws.cell(row=r, column=col_value)
        cell.value = value
        return cell

    def check_unp(value, cell, descr):
        s = "" if value is None else str(value)
        if not (len(s) == 9 and s.isdigit()):
            if cell is not None:
                cell.fill = yellow
            warn(descr, f"УНП не 9 цифр: {value!r}")

    c = put_label_row("УНП Грузоотправителя", 2, sender.get("unp"))
    check_unp(sender.get("unp"), c, "УНП отправителя")
    c = put_label_row("УНП Грузополучателя", 5, receiver.get("unp"), label_col=4)
    check_unp(receiver.get("unp"), c, "УНП получателя")

    def join_party(name, address):
        name, address = (name or "").strip(), (address or "").strip()
        return f"{name}, {address}" if name and address else (name or address)

    put_label_row("Грузоотправитель", 2, join_party(sender.get("name"), sender.get("address")))
    put_label_row("Грузополучатель", 2, join_party(receiver_name, receiver_address))
    put_label_row("Основание отпуска", 2, data.get("basis"))

    # --- строки товаров ---
    calc_amounts, calc_vats = [], []
    for i, it in enumerate(items):
        r = first_item + i
        qty, price = it.get("quantity"), it.get("price")
        rate = it.get("vat_rate_percent")
        ws.cell(row=r, column=1).value = it.get("name")
        raw_unit = it.get("unit")
        unit = normalize_unit(raw_unit)
        ws.cell(row=r, column=2).value = unit or None
        if raw_unit and not unit:
            warn(f"строка {i + 1} B", f"единица не распознана: {str(raw_unit).strip()!r} (оставлена пустой)")
        c_qty = ws.cell(row=r, column=3)
        c_price = ws.cell(row=r, column=4)
        c_qty.value = qty
        c_price.value = price
        if qty is None:
            c_qty.fill = yellow
            warn(f"строка {i + 1} C", "нет количества")
        if price is None:
            c_price.fill = yellow
            warn(f"строка {i + 1} D", "нет цены")
        if rate is not None:
            rate_f = float(rate)
            ws.cell(row=r, column=6).value = f"{rate_f:g}%"
        amount = round(qty * price, 2) if (qty is not None and price is not None) else None
        c_amt = ws.cell(row=r, column=5)
        c_vat = ws.cell(row=r, column=7)
        c_tot = ws.cell(row=r, column=8)
        if amount is not None:
            c_amt.value = f"=ROUND(C{r}*D{r},2)"
            calc_amounts.append(amount)
            printed = it.get("amount_without_vat")
            if printed is not None and abs(printed - amount) > 0.02:
                c_amt.fill = yellow
                warn(f"строка {i + 1} E", f"расчёт {amount} != напечатано {printed}")
        if amount is not None and rate is not None:
            vat = round(amount * float(rate) / 100, 2)
            calc_vats.append(vat)
            c_vat.value = f"=ROUND(E{r}*{float(rate) / 100:.10g},2)"
            printed_vat = it.get("vat_amount")
            if printed_vat is not None and abs(printed_vat - vat) > 0.02:
                c_vat.fill = yellow
                warn(f"строка {i + 1} G", f"расчёт {vat} != напечатано {printed_vat}")
            c_tot.value = f"=ROUND(E{r}+G{r},2)"
            printed_tot = it.get("amount_with_vat")
            if printed_tot is not None and abs(printed_tot - (amount + vat)) > 0.02:
                c_tot.fill = yellow
                warn(f"строка {i + 1} H", f"расчёт {round(amount + vat, 2)} != напечатано {printed_tot}")
        ws.cell(row=r, column=9).value = it.get("note")

    # --- итого ---
    if n:
        ws.cell(row=totals_row, column=5).value = f"=SUM(E{first_item}:E{last_item})"
        ws.cell(row=totals_row, column=7).value = f"=SUM(G{first_item}:G{last_item})"
        ws.cell(row=totals_row, column=8).value = f"=SUM(H{first_item}:H{last_item})"
    sum_amt = round(statistics.fsum(calc_amounts), 2) if calc_amounts else None
    sum_vat = round(statistics.fsum(calc_vats), 2) if calc_vats else None
    sum_tot = round(sum_amt + sum_vat, 2) if (sum_amt is not None and sum_vat is not None) else None

    totals_json = data.get("totals") or {}
    for col, calc, key, letter in (
            (5, sum_amt, "amount_without_vat", "E"),
            (7, sum_vat, "vat_amount", "G"),
            (8, sum_tot, "amount_with_vat", "H")):
        printed = totals_json.get(key)
        if printed is not None and calc is not None and abs(printed - calc) > 0.05:
            ws.cell(row=totals_row, column=col).fill = yellow
            warn(f"ИТОГО {letter}", f"расчёт {calc} != напечатано {printed}")

    # --- суммы прописью (генерируем из чисел) ---
    r_vat = find_row(ws, "Всего сумма НДС", start=totals_row)
    r_tot = find_row(ws, "Всего стоимость с НДС", start=totals_row)
    if r_vat and sum_vat is not None:
        ws.cell(row=r_vat, column=2).value = f"{amount_in_words(sum_vat)} ({fmt_money(sum_vat)})"
    if r_tot and sum_tot is not None:
        ws.cell(row=r_tot, column=2).value = f"{amount_in_words(sum_tot)} ({fmt_money(sum_tot)})"

    # Подписи ниже итогов в шаблоне — от образца предыдущей накладной: зачищаем значения.
    if r_tot:
        for r in range(r_tot + 1, ws.max_row + 1):
            for c in range(1, 10):
                if c == 1:
                    continue
                cell = ws.cell(row=r, column=c)
                if type(cell).__name__ != "MergedCell":
                    cell.value = None

    # <номер>.result.json -> <номер>.xlsx рядом с JSON (results/)
    base = os.path.splitext(args.json_path)[0]
    if base.endswith(".result"):
        base = base[: -len(".result")]
    output = args.output or (base + ".xlsx")
    os.makedirs(os.path.dirname(os.path.abspath(output)), exist_ok=True)
    wb.save(output)
    print(f"XLSX сохранён: {output}", file=sys.stderr)
    print(f"Строк товаров: {n}, итого без НДС={sum_amt}, НДС={sum_vat}, всего={sum_tot}", file=sys.stderr)
    if warnings:
        print("Предупреждения (подсвечено жёлтым в файле):", file=sys.stderr)
        for w in warnings:
            print(f"  ! {w}", file=sys.stderr)
    else:
        print("Предупреждений нет", file=sys.stderr)
    print(output)


if __name__ == "__main__":
    main()
