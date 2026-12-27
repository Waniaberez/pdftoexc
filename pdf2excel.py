# -*- coding: utf-8 -*-
"""PDF → Excel (консольная программа, только параметры командной строки).

Накладные М-15 (текстовые PDF): два листа — «Товарная таблица» и «Реквизиты документа».
Обычные текстовые PDF: перенос текста по строкам/страницам.

Запуск:
    pdf2excel.exe <входной.pdf> [выход.xlsx]
    pdf2excel.exe <папка с PDF> [папка вывода] [--no-split-columns] [--per-page]
    pdf2excel.exe --help
"""

import os
import re
import sys
import traceback
from bisect import bisect_right
from pathlib import Path

try:
    import pymupdf as fitz
except ImportError:
    import fitz

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


DEFAULT_DIR = Path.home() / "Desktop"

# ---------------------------------------------------------------------------
# Общие стили
# ---------------------------------------------------------------------------

HEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
THIN = Side(style="thin")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_CENTER_NOWRAP = Alignment(horizontal="center", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")

M15_HEADERS = [
    "Корреспондирующий счет (счет, субсчет)",
    "Корреспондирующий счет (код аналитического учета)",
    "Наименование, сорт, марка, размер",
    "Номенклатурный номер",
    "Код единицы измерения",
    "Единица измерения",
    "Количество (надлежит отпустить)",
    "Количество (отпущено)",
    "Цена, руб. коп.",
    "Сумма без учета НДС, руб. коп.",
    "Сумма НДС, руб. коп.",
    "Всего с учетом НДС, руб. коп.",
    "Инвентарный номер",
    "Номер паспорта",
    "Порядковый номер записи по складской картотеке",
]

M15_WIDTHS = {
    "A": 18, "B": 18, "C": 48, "D": 18, "E": 14, "F": 14, "G": 18, "H": 18,
    "I": 15, "J": 18, "K": 15, "L": 18, "M": 15, "N": 15, "O": 20,
}

ITEM_KEYS = {
    7: "qty_required", 8: "qty_issued", 9: "price",
    10: "sum_no_vat", 11: "vat", 12: "sum_with_vat",
}

TRANSLIT = {
    "А": "A", "Б": "B", "В": "V", "Г": "G", "Д": "D", "Е": "E", "Ё": "E",
    "Ж": "Zh", "З": "Z", "И": "I", "Й": "Y", "К": "K", "Л": "L", "М": "M",
    "Н": "N", "О": "O", "П": "P", "Р": "R", "С": "S", "Т": "T", "У": "U",
    "Ф": "F", "Х": "Kh", "Ц": "Ts", "Ч": "Ch", "Ш": "Sh", "Щ": "Shch",
    "Ъ": "", "Ы": "Y", "Ь": "", "Э": "E", "Ю": "Yu", "Я": "Ya",
    "а": "a", "б": "b", "в": "v", "г": "g", "д": "d", "е": "e", "ё": "e",
    "ж": "zh", "з": "z", "и": "i", "й": "y", "к": "k", "л": "l", "м": "m",
    "н": "n", "о": "o", "п": "p", "р": "r", "с": "s", "т": "t", "у": "u",
    "ф": "f", "х": "kh", "ц": "ts", "ч": "ch", "ш": "sh", "щ": "shch",
    "ъ": "", "ы": "y", "ь": "", "э": "e", "ю": "yu", "я": "ya",
}


# ---------------------------------------------------------------------------
# Обычный (универсальный) режим: текст PDF → строки Excel
# ---------------------------------------------------------------------------

def _clean_text(text):
    text = "".join(ch for ch in str(text) if ch == "\t" or ord(ch) >= 32)
    return text[:32767]


def _extract_lines(page):
    words = page.get_text("words")
    if not words:
        return []

    sorted_words = sorted(words, key=lambda w: ((w[1] + w[3]) * 0.5, w[0]))
    lines = []
    for w in sorted_words:
        yc = (w[1] + w[3]) * 0.5
        h = max(1.0, w[3] - w[1])
        placed = False
        for line in reversed(lines[-6:]):
            tol = max(2.0, 0.35 * min(h, line["h"]))
            if abs(yc - line["yc"]) <= tol:
                line["words"].append(w)
                line["h"] = max(line["h"], h)
                placed = True
                break
        if not placed:
            lines.append({"yc": yc, "h": h, "words": [w]})

    lines.sort(key=lambda ln: (ln["yc"], min(w[0] for w in ln["words"])))
    return lines


def _split_line(line, split_columns):
    words = sorted(line["words"], key=lambda w: w[0])
    if not split_columns:
        text = " ".join(w[4] for w in words)
        return [(text, words[0][0], max(w[2] for w in words))]

    threshold = max(7.0, line["h"] * 1.15)
    groups = []
    current = [words[0]]
    for w in words[1:]:
        gap = w[0] - max(x[2] for x in current)
        if gap > threshold:
            groups.append(current)
            current = [w]
        else:
            current.append(w)
    groups.append(current)

    cells = []
    for group in groups:
        text = " ".join(w[4] for w in group)
        cells.append((text, min(w[0] for w in group), max(w[2] for w in group)))
    return cells


def _column_centers(lines_cells):
    starts = []
    for cells in lines_cells:
        if len(cells) > 1:
            starts.extend(c[1] for c in cells)
    if not starts:
        return []

    starts.sort()
    clusters = [[starts[0]]]
    for x in starts[1:]:
        if x - clusters[-1][-1] <= 18.0:
            clusters[-1].append(x)
        else:
            clusters.append([x])
    return [sum(c) / len(c) for c in clusters]


def _page_rows(page, split_columns=True):
    lines = _extract_lines(page)
    if not lines:
        return []
    line_cells = [_split_line(line, split_columns) for line in lines]
    centers = _column_centers(line_cells) if split_columns else []

    rows = []
    for cells in line_cells:
        if not split_columns or not centers or len(cells) == 1:
            rows.append([_clean_text(cells[0][0])] if cells else [])
            continue

        used = set()
        row = {}
        for text, x0, _ in cells:
            idx = min(range(len(centers)), key=lambda i: abs(x0 - centers[i]))
            if idx in used and len(used) < len(centers):
                idx = min((i for i in range(len(centers)) if i not in used),
                          key=lambda i: abs(x0 - centers[i]))
            used.add(idx)
            row[idx] = _clean_text(text)

        if not row:
            continue
        width = max(row) + 1
        rows.append([row.get(i, "") for i in range(width)])
    return rows


def _style_sheet(ws):
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    widths = {}
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            if cell.value is None:
                continue
            text = str(cell.value)
            length = max((len(part) for part in text.split("\n")), default=0)
            widths[cell.column] = max(widths.get(cell.column, 0), length)
    for col, length in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = min(60, max(10, length + 2))


def convert_generic(pdf_path, xlsx_path, split_columns=True, per_page=False, progress=None):
    pdf_path = Path(pdf_path)
    xlsx_path = Path(xlsx_path)
    doc = fitz.open(str(pdf_path))
    if doc.needs_pass:
        doc.close()
        raise ValueError("PDF защищён паролем — снимите защиту и повторите.")

    wb = Workbook()
    if per_page:
        wb.remove(wb.active)
    else:
        ws = wb.active
        ws.title = "PDF"

    total = doc.page_count
    for index, page in enumerate(doc):
        rows = _page_rows(page, split_columns=split_columns)
        if per_page:
            ws = wb.create_sheet(title=f"Стр. {index + 1}")
        for row in rows:
            ws.append(row)
        if not per_page and rows and index < total - 1:
            ws.append([])
        if progress:
            progress(index + 1, total)

    doc.close()
    if not wb.worksheets:
        wb.create_sheet(title="PDF")
    for sheet in wb.worksheets:
        _style_sheet(sheet)
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(xlsx_path))
    return xlsx_path


# ---------------------------------------------------------------------------
# Накладная М-15: разбор PDF
# ---------------------------------------------------------------------------

def _collapse(text):
    return re.sub(r"\s+", " ", str(text).replace("\xa0", " ")).strip()


def _group_lines(words, tol=2.5):
    ws = sorted(words, key=lambda w: ((w[1] + w[3]) / 2.0, w[0]))
    lines = []
    for w in ws:
        yc = (w[1] + w[3]) / 2.0
        for line in reversed(lines[-3:]):
            if abs(yc - line["yc"]) <= tol:
                line["words"].append(w)
                line["ys"].append(yc)
                line["yc"] = sum(line["ys"]) / len(line["ys"])
                break
        else:
            lines.append({"yc": yc, "ys": [yc], "words": [w]})
    for line in lines:
        line["words"].sort(key=lambda w: w[0])
        line["text"] = _collapse(" ".join(w[4] for w in line["words"]))
    lines.sort(key=lambda ln: ln["yc"])
    return lines


def _segments(page):
    h, v = [], []
    for dr in page.get_drawings():
        for it in dr["items"]:
            if it[0] == "l":
                a, b = it[1], it[2]
                if abs(a.y - b.y) < 1.2 and abs(a.x - b.x) >= 3:
                    h.append(((a.y + b.y) / 2.0, min(a.x, b.x), max(a.x, b.x)))
                elif abs(a.x - b.x) < 1.2 and abs(a.y - b.y) >= 3:
                    v.append(((a.x + b.x) / 2.0, min(a.y, b.y), max(a.y, b.y)))
            elif it[0] == "re":
                r = it[1]
                if r.width >= 3 and r.height < 1.5:
                    h.append(((r.y0 + r.y1) / 2.0, r.x0, r.x1))
                elif r.height >= 3 and r.width < 1.5:
                    v.append(((r.x0 + r.x1) / 2.0, r.y0, r.y1))
    return h, v


def _cluster_values(values, tol):
    vals = sorted(values)
    clusters = []
    for v in vals:
        if clusters and v - clusters[-1][-1] <= tol:
            clusters[-1].append(v)
        else:
            clusters.append([v])
    return [sum(c) / len(c) for c in clusters]


def _covered_length(intervals):
    if not intervals:
        return 0.0
    iv = sorted(intervals)
    total = 0.0
    cs, ce = iv[0]
    for s, e in iv[1:]:
        if s <= ce + 2.0:
            ce = max(ce, e)
        else:
            total += ce - cs
            cs, ce = s, e
    return total + ce - cs


def _full_h_lines(h_segs, min_len=400):
    out = []
    for yc in _cluster_values([y for y, _, _ in h_segs], 1.8):
        iv = [(x0, x1) for y, x0, x1 in h_segs if abs(y - yc) <= 2.0]
        if _covered_length(iv) >= min_len:
            out.append((yc, min(a for a, _ in iv), max(b for _, b in iv)))
    return sorted(out)


def _v_boundaries(v_segs, y_top, y_bot, x_min, x_max, min_cover=0.5):
    need = (y_bot - y_top) * min_cover
    out = []
    for xc in _cluster_values([x for x, _, _ in v_segs if x_min - 3 <= x <= x_max + 3], 1.9):
        iv = [(max(y0, y_top), min(y1, y_bot)) for x, y0, y1 in v_segs
              if abs(x - xc) <= 2.0 and min(y1, y_bot) - max(y0, y_top) > 0]
        if _covered_length(iv) >= need:
            out.append(xc)
    return sorted(out)


def _is_m15(doc):
    if doc.page_count == 0:
        return False
    text = _collapse(doc[0].get_text("text"))
    return ("М-15" in text) and ("НАКЛАДНАЯ" in text) and ("отпуск материалов" in text)


_NUM_RE = re.compile(r"^-?\d+(?:\.\d+)?$")


def _parse_number(text):
    t = _collapse(text).replace("\u2212", "-")
    if not t:
        return None
    compact = t.replace(" ", "")
    normalized = compact.replace(",", ".")
    if _NUM_RE.match(normalized):
        value = float(normalized)
        if value.is_integer():
            return int(value)
        return value
    return t


def _parse_int(text):
    t = _collapse(text)
    if not t:
        return None
    if re.fullmatch(r"\d+", t) and (len(t) == 1 or not t.startswith("0")):
        return int(t)
    return t


def _line_has_total_label(ln):
    return ln["text"].startswith("Всего отпущено")


def _find_numbers_line(lines):
    for ln in lines:
        tokens = [w[4] for w in ln["words"]]
        if tokens == [str(i) for i in range(1, 16)]:
            return ln
    return None


def _parse_product_rows(page):
    words = page.get_text("words")
    if not words:
        return []
    lines = _group_lines(words)
    num_line = _find_numbers_line(lines)
    if num_line is None:
        return []

    y_num = num_line["yc"]
    centers = [((w[0] + w[2]) / 2.0) for w in num_line["words"]]
    h_segs, v_segs = _segments(page)
    full_h = _full_h_lines(h_segs)

    limit_y = None
    for ln in lines:
        if ln["yc"] > y_num and _line_has_total_label(ln):
            limit_y = ln["yc"]
            break
    if limit_y is None:
        limit_y = page.rect.height

    bounds = [(y, x0, x1) for y, x0, x1 in full_h if y_num + 3.5 <= y <= limit_y - 2.0]
    if len(bounds) < 2:
        return _parse_rows_by_anchors(lines, num_line, centers)

    x_left = min(b[1] for b in bounds)
    x_right = max(b[2] for b in bounds)
    vb = _v_boundaries(v_segs, bounds[0][0], bounds[-1][0], x_left, x_right)
    if len(vb) == 16:
        col_bounds = vb
    else:
        mids = [(centers[i] + centers[i + 1]) / 2.0 for i in range(14)]
        col_bounds = [centers[0] - 25.0] + mids + [centers[-1] + 25.0]

    items = []
    for (top, _, _), (bot, _, _) in zip(bounds[:-1], bounds[1:]):
        if bot - top < 4:
            continue
        row_words = [w for w in words if top < (w[1] + w[3]) / 2.0 < bot]
        if not row_words:
            continue
        item = _make_item(row_words, col_bounds)
        if item is not None:
            items.append(item)
    return items


def _parse_rows_by_anchors(lines, num_line, centers):
    """Резервный разбор, если в PDF нет линий таблицы: строки по колонкам 4–15."""
    ncols = 15
    mids = [(centers[i] + centers[i + 1]) / 2.0 for i in range(14)]
    col_bounds = [centers[0] - 25.0] + mids + [centers[-1] + 25.0]

    def col_of(word):
        xc = (word[0] + word[2]) / 2.0
        return max(0, min(ncols - 1, bisect_right(col_bounds, xc) - 1))

    anchors = []
    for ln in lines:
        if ln["yc"] <= num_line["yc"] + 1:
            continue
        if any(col_of(w) >= 3 for w in ln["words"]):
            anchors.append(ln["yc"])
    if not anchors:
        return []

    items = []
    prev_y = num_line["yc"]
    for anchor_y in anchors:
        band_top = prev_y + 0.5
        band_bot = anchor_y + 4.0
        row_words = [w for ln in lines for w in ln["words"] if band_top < (w[1] + w[3]) / 2.0 < band_bot]
        item = _make_item(row_words, col_bounds)
        if item is not None:
            items.append(item)
        prev_y = anchor_y
    return items


def _make_item(row_words, col_bounds):
    row_lines = _group_lines(row_words)
    ncols = len(col_bounds) - 1
    cells = [[] for _ in range(ncols)]
    for ln in row_lines:
        chunks = []
        cur = [ln["words"][0]]
        for w in ln["words"][1:]:
            gap = w[0] - max(x[2] for x in cur)
            if gap > 8.0:
                chunks.append(cur)
                cur = [w]
            else:
                cur.append(w)
        chunks.append(cur)
        for chunk in chunks:
            xc = (min(w[0] for w in chunk) + max(w[2] for w in chunk)) / 2.0
            idx = max(0, min(ncols - 1, bisect_right(col_bounds, xc) - 1))
            text = _collapse(" ".join(w[4] for w in chunk))
            if text:
                cells[idx].append(text)

    joined = [_collapse(" ".join(c)) for c in cells]
    if not any(joined):
        return None
    name = joined[2]
    name = re.sub(r"(?<=\d)[хХ](?=\d)", "x", name)
    return {
        "name": name,
        "nomen": joined[3],
        "unit_code": _parse_int(joined[4]),
        "unit": joined[5],
        "qty_required": _parse_number(joined[6]),
        "qty_issued": _parse_number(joined[7]),
        "price": _parse_number(joined[8]),
        "sum_no_vat": _parse_number(joined[9]),
        "vat": _parse_number(joined[10]),
        "sum_with_vat": _parse_number(joined[11]),
        "inv_no": joined[12],
        "passport": joined[13],
        "card_no": joined[14],
    }


def _header_table_cells(page, words):
    """Ячейки строки значений шапки М-15 (дата, подразделения и т.д.)."""
    h_segs, v_segs = _segments(page)
    full_h = _full_h_lines(h_segs)
    top = next(((y, a, b) for y, a, b in full_h if 118 <= y <= 130 and b - a >= 400), None)
    if top is None:
        return []
    row_top = next(((y, a, b) for y, a, b in full_h if y >= top[0] + 30 and b - a >= 400), None)
    if row_top is None:
        return []
    bottom = next(((y, a, b) for y, a, b in full_h if y > row_top[0] + 3 and b - a >= 400), None)
    if bottom is None:
        return []
    vb = _v_boundaries(v_segs, row_top[0] + 1, bottom[0] - 1, top[1], top[2], 0.6)
    if len(vb) != 10:
        return []
    cells = []
    for i in range(len(vb) - 1):
        cw = [w for w in words
              if vb[i] - 1 <= (w[0] + w[2]) / 2.0 <= vb[i + 1] + 1
              and row_top[0] + 1 < (w[1] + w[3]) / 2.0 < bottom[0] - 1]
        cw.sort(key=lambda w: ((w[1] + w[3]) / 2.0, w[0]))
        cells.append(_collapse(" ".join(w[4] for w in cw)))
    return cells


def _join_words_in_box(words, x0, x1, y0, y1):
    selected = [w for w in words
                if x0 <= (w[0] + w[2]) / 2.0 <= x1 and y0 <= (w[1] + w[3]) / 2.0 <= y1]
    selected.sort(key=lambda w: ((w[1] + w[3]) / 2.0, w[0]))
    return _collapse(" ".join(w[4] for w in selected))


def _org_value(words):
    label = next((w for w in words if w[4] == "Организация"), None)
    if label is None:
        return ""
    lyc = (label[1] + label[3]) / 2.0
    selected = [w for w in words
                if w[0] >= label[2] + 25 and w[2] <= 682 and abs((w[1] + w[3]) / 2.0 - lyc) <= 16]
    if not selected:
        return ""
    lines = _group_lines(selected)
    return _collapse(" ".join(ln["text"] for ln in lines))


def _find_date_fallback(words):
    for w in words:
        if re.fullmatch(r"\d{2}\.\d{2}\.\d{4}", w[4]) and w[0] < 300 and 110 < (w[1] + w[3]) / 2.0 < 240:
            return w[4]
    return ""


def _value_after_label(lines, label, x_min=115, x_max=770):
    for ln in lines:
        ws = ln["words"]
        if ws and ws[0][4] == label and ws[0][0] < 100:
            rest = [w for w in ws[1:] if x_min < w[0] < x_max]
            return _collapse(" ".join(w[4] for w in rest))
    return ""


def _otpustil_value(lines):
    for ln in lines:
        ws = ln["words"]
        if ws and ws[0][4] == "Отпустил":
            rest = []
            for w in ws[1:]:
                if w[4] == "Получил":
                    break
                if w[0] > 100:
                    rest.append(w)
            return _collapse(" ".join(w[4] for w in rest))
    return ""


def _vsego_otpuscheno(lines):
    for i, ln in enumerate(lines):
        t = ln["text"]
        if t.startswith("Всего отпущено"):
            head = _collapse(t[len("Всего отпущено"):])
            tail = ""
            if i + 1 < len(lines):
                nxt = lines[i + 1]["text"]
                if nxt.startswith("на сумму"):
                    tail = nxt.split(",")[0].strip()
            m = re.match(r"^(.+?)\s+наименован\w*$", head)
            if m:
                word = m.group(1).strip()
                low = word.lower()
                if low == "один":
                    head = "Одно наименование"
                elif low in ("два", "три", "четыре"):
                    head = f"{word} наименования"
                else:
                    head = f"{word} наименований"
            return _collapse(f"{head} {tail}")
    return ""


def _edo_data(doc, page1_lines, full_text):
    result = {}

    operator = ""
    m = re.search(r"оператора ЭДО\s+(.+?)\s+Подписи отправителя", full_text)
    if not m:
        m = re.search(r"оператора ЭДО\s+(.+?)(?:\s+Организация,|\s+Подписи|$)", full_text)
    if m:
        operator = _collapse(m.group(1))
    brand = ""
    m_brand = re.search(r"Передан(?:а)? через\s+(\S+)\s+\d{2}\.\d{2}\.\d{4}", full_text)
    if m_brand:
        brand = m_brand.group(1).strip(";,. ")
    if operator and brand and brand.lower() not in operator.lower():
        operator = f"{operator} ({brand})"
    if operator:
        result["operator"] = operator

    doc_id = ""
    m = re.search(r"Идентификатор документа\s+([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})", full_text)
    if not m:
        m = re.search(r"Идентификатор документа\s+([A-Za-z0-9-]{8,})", full_text)
    if m:
        doc_id = m.group(1)
    else:
        m = re.search(r"([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})", full_text)
        if m:
            doc_id = m.group(1)
    if doc_id:
        result["doc_id"] = doc_id

    sign_dt = ""
    dt_re = r"\d{2}\.\d{2}\.\d{4}\s+\d{2}:\d{2}(?::\d{2})?\s+GMT[+-]\d{2}:\d{2}"
    m = re.search(r"Передан(?:а)? через\s+\S+\s+(" + dt_re + r")", full_text)
    if not m:
        pages_text = [doc[i].get_text("text") for i in range(1, doc.page_count)] if doc.page_count > 1 else []
        search_area = _collapse(" ".join(pages_text))
        m = re.search(r"(?<!с )(?<!по )(" + dt_re + r")", search_area)
    if not m:
        m = re.search(r"(?<!с )(?<!по )(" + dt_re + r")", full_text)
    if m:
        sign_dt = _collapse(m.group(1))
        otpustil = _otpustil_value(page1_lines)
        surname = otpustil.split()[0] if otpustil else ""
        if surname:
            mm = re.search(re.escape(surname) + r"\s+[А-ЯЁ][а-яё]+\s+[А-ЯЁ][а-яё]+", full_text)
            if mm:
                sign_dt = f"{sign_dt} ({mm.group(0)})"
    if sign_dt:
        result["sign_dt"] = sign_dt

    m = re.search(r"Ожидается\s+ответная\s+подпись", full_text)
    if m:
        result["status"] = "Ожидается ответная подпись"
    else:
        m = re.search(r"(Документ\s+подписан[^.]*)", full_text)
        if m:
            result["status"] = _collapse(m.group(1))
    return result


def parse_m15(doc):
    page1 = doc[0]
    p1_words = page1.get_text("words")
    p1_lines = _group_lines(p1_words)
    text1 = _collapse(page1.get_text("text"))
    full_text = _collapse(" ".join(page.get_text("text") for page in doc))

    number = ""
    doc_title = ""
    for i, ln in enumerate(p1_lines):
        m = re.match(r"^НАКЛАДНАЯ\s*№\s*(\S+)", ln["text"])
        if m:
            number = m.group(1)
            title_phrase = "на отпуск материалов на сторону"
            if i + 1 < len(p1_lines) and p1_lines[i + 1]["text"].startswith("на отпуск"):
                title_phrase = p1_lines[i + 1]["text"]
            doc_title = f"Накладная № {number} {title_phrase} (Форма № М-15)"
            break

    m = re.search(r"ОКУД\s+(\d{4,})", text1)
    okud = m.group(1) if m else ""

    hdr = _header_table_cells(page1, p1_words)
    date_str = hdr[0] if hdr else ""
    sender_unit = hdr[2] if hdr else ""
    resp_unit = hdr[6] if hdr else ""
    if not date_str:
        date_str = _find_date_fallback(p1_words)
    if not sender_unit:
        sender_unit = _join_words_in_box(p1_words, 200, 292, 158, 200)
    if not resp_unit:
        resp_unit = _join_words_in_box(p1_words, 565, 662, 158, 200)

    org = _org_value(p1_words)
    osnovanie = _value_after_label(p1_lines, "Основание")
    komu = _value_after_label(p1_lines, "Кому", x_max=415)
    vsego = _vsego_otpuscheno(p1_lines)
    otpustil = _otpustil_value(p1_lines)

    requisites = [
        ("Документ", doc_title),
        ("Форма по ОКУД", okud),
        ("Дата составления", date_str),
        ("Организация (Отправитель)", org),
        ("Структурное подразделение отправителя", sender_unit),
        ("Ответственный за поставку (подразделение)", resp_unit),
        ("Основание", osnovanie),
        ("Кому (Получатель)", komu),
        ("Всего отпущено", vsego),
        ("Отпустил", otpustil),
    ]

    edo = _edo_data(doc, p1_lines, full_text)
    if edo.get("operator"):
        requisites.append(("Оператор ЭДО", edo["operator"]))
    if edo.get("doc_id"):
        requisites.append(("Идентификатор документа ЭДО", edo["doc_id"]))
    if edo.get("sign_dt"):
        requisites.append(("Дата и время подписания отправителем", edo["sign_dt"]))
    if edo.get("status"):
        requisites.append(("Статус подписи получателя", edo["status"]))

    items = []
    for page in doc:
        items.extend(_parse_product_rows(page))

    return {
        "number": number,
        "date": date_str,
        "items": items,
        "requisites": requisites,
    }


# ---------------------------------------------------------------------------
# Накладная М-15: сборка книги Excel
# ---------------------------------------------------------------------------

def _items_plural(n):
    if 11 <= n % 100 <= 14:
        return "наименований"
    last = n % 10
    if last == 1:
        return "наименование"
    if 2 <= last <= 4:
        return "наименования"
    return "наименований"


def _is_number(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def build_m15_workbook(data, xlsx_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Товарная таблица"

    for idx, header in enumerate(M15_HEADERS, start=1):
        cell = ws.cell(row=1, column=idx, value=header)
        cell.font = Font(name="Calibri", size=11, bold=True)
        cell.fill = HEADER_FILL
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER
    ws.row_dimensions[1].height = 42
    for col, width in M15_WIDTHS.items():
        ws.column_dimensions[col].width = width

    items = data["items"]
    count = len(items)
    for r, item in enumerate(items, start=2):
        values = [
            None, None, item.get("name") or None, item.get("nomen") or None,
            item.get("unit_code"), item.get("unit") or None,
            item.get("qty_required"), item.get("qty_issued"), item.get("price"),
            item.get("sum_no_vat"), item.get("vat"), item.get("sum_with_vat"),
            item.get("inv_no") or None, item.get("passport") or None,
            item.get("card_no") or None,
        ]
        for cidx, value in enumerate(values, start=1):
            cell = ws.cell(row=r, column=cidx, value=value)
            cell.border = BORDER
            if cidx in (4, 5, 6):
                cell.alignment = ALIGN_CENTER_NOWRAP
            elif cidx in (7, 8):
                cell.alignment = ALIGN_RIGHT
                cell.number_format = "#,##0.000"
            elif cidx in (9, 10, 11, 12) and _is_number(value):
                cell.alignment = ALIGN_RIGHT
                cell.number_format = "#,##0.00"
            else:
                cell.alignment = ALIGN_LEFT_WRAP
        ws.row_dimensions[r].height = 28

    if count:
        last_row = count + 1
        total_row = count + 2
        ws.cell(row=total_row, column=3, value=f"Итого ({count} {_items_plural(count)})")
        unit_counts = {}
        for item in items:
            unit = (item.get("unit") or "").strip()
            if unit:
                unit_counts[unit] = unit_counts.get(unit, 0) + 1
        unit = max(unit_counts, key=unit_counts.get) if unit_counts else ""
        ws.cell(row=total_row, column=6, value=unit or None)
        numeric_cols = [7, 8]
        for cidx in (9, 10, 11, 12):
            if any(_is_number(item.get(ITEM_KEYS[cidx])) for item in items):
                numeric_cols.append(cidx)
        for cidx in range(1, 16):
            cell = ws.cell(row=total_row, column=cidx)
            cell.font = Font(name="Calibri", size=11, bold=True)
            cell.border = BORDER
            if cidx in numeric_cols:
                letter = get_column_letter(cidx)
                cell.value = f"=SUM({letter}2:{letter}{last_row})"
                cell.alignment = ALIGN_RIGHT
                cell.number_format = "#,##0.000" if cidx in (7, 8) else "#,##0.00"
            elif cidx == 6:
                cell.alignment = ALIGN_CENTER_NOWRAP
            else:
                cell.alignment = ALIGN_LEFT
        ws.row_dimensions[total_row].height = 24

    ws2 = wb.create_sheet("Реквизиты документа")
    ws2.column_dimensions["A"].width = 40
    ws2.column_dimensions["B"].width = 85
    for cidx, title in ((1, "Поле"), (2, "Значение")):
        cell = ws2.cell(row=1, column=cidx, value=title)
        cell.font = Font(name="Calibri", size=11, bold=True)
        cell.fill = HEADER_FILL
        cell.alignment = ALIGN_LEFT
        cell.border = BORDER
    ws2.row_dimensions[1].height = 24
    for r, (field, value) in enumerate(data["requisites"], start=2):
        cell_a = ws2.cell(row=r, column=1, value=field)
        cell_b = ws2.cell(row=r, column=2, value=value)
        cell_a.font = Font(name="Calibri", size=11, bold=True)
        cell_a.alignment = ALIGN_LEFT_WRAP
        cell_b.alignment = ALIGN_LEFT_WRAP
        cell_a.border = BORDER
        cell_b.border = BORDER
        ws2.row_dimensions[r].height = 24

    xlsx_path = Path(xlsx_path)
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(xlsx_path))
    return xlsx_path


# ---------------------------------------------------------------------------
# Определение типа PDF и имя выходного файла
# ---------------------------------------------------------------------------

def _translit(text):
    return "".join(TRANSLIT.get(ch, ch) for ch in text)


def suggested_m15_filename(data, pdf_path):
    pdf_path = Path(pdf_path)
    number = data.get("number") or ""
    date = data.get("date") or ""
    if not date:
        m = re.search(r"(\d{2}\.\d{2}\.\d{4})", pdf_path.stem)
        date = m.group(1) if m else ""
    if not number:
        m = re.search(r"№\s*(\S+)", pdf_path.stem)
        number = m.group(1) if m else ""
    if not number and not date:
        return pdf_path.stem + ".xlsx"

    def safe(value):
        return re.sub(r'[\\/:*?"<>|]+', "_", value).strip(" .")

    parts = ["Nakladnaya"]
    if number:
        parts.append(_translit(safe(number)))
    if date:
        parts.append(safe(date))
    return "_".join(parts) + ".xlsx"


def analyze_pdf(pdf_path):
    pdf_path = Path(pdf_path)
    doc = fitz.open(str(pdf_path))
    try:
        if doc.needs_pass:
            raise ValueError("PDF защищён паролем — снимите защиту и повторите.")
        if _is_m15(doc):
            data = parse_m15(doc)
            return {"kind": "m15", "data": data, "filename": suggested_m15_filename(data, pdf_path)}
        return {"kind": "generic", "data": None, "filename": pdf_path.stem + ".xlsx"}
    finally:
        doc.close()


def convert_file(pdf_path, xlsx_path=None, split_columns=True, per_page=False, progress=None):
    pdf_path = Path(pdf_path)
    info = analyze_pdf(pdf_path)
    if xlsx_path is None:
        xlsx_path = pdf_path.parent / info["filename"]
    xlsx_path = Path(xlsx_path)
    if info["kind"] == "m15":
        build_m15_workbook(info["data"], xlsx_path)
        if progress:
            progress(1, 1)
    else:
        convert_generic(pdf_path, xlsx_path, split_columns=split_columns, per_page=per_page, progress=progress)
    return xlsx_path, info


# ---------------------------------------------------------------------------
# Командная строка
# ---------------------------------------------------------------------------

USAGE = """PDF → Excel. Параметры командной строки (без диалоговых окон):

  pdf2excel.exe <входной.pdf> [выход.xlsx]
  pdf2excel.exe <папка с PDF> [папка вывода]

Если выходной файл/папка не указаны, результат сохраняется рядом с PDF.
В stdout выводится только полный путь созданного .xlsx (по одному в строке);
сообщения об ошибках и итоги — в stderr.
Для накладных М-15 имя файла: Nakladnaya_<номер>_<дата>.xlsx.
Для остальных PDF имя файла: <имя PDF>.xlsx.

Параметры:
  --no-split-columns   обычные PDF: не разбивать строки на столбцы
  --per-page           обычные PDF: каждая страница — отдельный лист
  -h, --help           показать эту справку
"""


def _print_usage(stream=sys.stdout):
    print(USAGE, file=stream)


def run_cli(args):
    split_columns = True
    per_page = False
    positional = []
    for arg in args:
        if arg in ("-h", "--help", "/?"):
            _print_usage(sys.stdout)
            return 0
        if arg == "--no-split-columns":
            split_columns = False
        elif arg == "--split-columns":
            split_columns = True
        elif arg == "--per-page":
            per_page = True
        elif arg == "--convert":
            continue
        elif arg.startswith("-") and not Path(arg).exists():
            print(f"ERROR: неизвестный параметр: {arg}", file=sys.stderr)
            _print_usage(sys.stderr)
            return 2
        else:
            positional.append(arg)

    if not positional:
        _print_usage(sys.stderr)
        return 2

    src = Path(positional[0]).expanduser()
    dst = Path(positional[1]).expanduser() if len(positional) >= 2 else None

    if not src.exists():
        print(f"ERROR: путь не найден: {src}", file=sys.stderr)
        return 1

    if src.is_dir():
        pdfs = sorted(
            (p for p in src.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"),
            key=lambda p: p.name.lower(),
        )
        if not pdfs:
            print(f"ERROR: в папке нет PDF-файлов: {src}", file=sys.stderr)
            return 1
        if dst is None:
            dst = src
        dst = dst.expanduser()
        dst.mkdir(parents=True, exist_ok=True)
        failed = 0
        for pdf in pdfs:
            try:
                out, _info = convert_file(pdf, dst / analyze_pdf(pdf)["filename"],
                                          split_columns=split_columns, per_page=per_page)
            except Exception as exc:
                failed += 1
                print(f"ERROR {pdf.name}: {exc}", file=sys.stderr)
            else:
                print(str(Path(out).resolve()), flush=True)
        print(f"Готово: {len(pdfs) - failed} из {len(pdfs)}.", file=sys.stderr)
        return 1 if failed else 0

    if src.suffix.lower() != ".pdf":
        print(f"ERROR: входной файл должен быть PDF: {src}", file=sys.stderr)
        return 1

    if dst is not None and (dst.is_dir() or str(positional[1]).endswith(("/", "\\"))):
        try:
            filename = analyze_pdf(src)["filename"]
        except Exception as exc:
            print(f"ERROR: {exc}", file=sys.stderr)
            return 1
        dst.mkdir(parents=True, exist_ok=True)
        dst = dst / filename

    try:
        out, info = convert_file(src, dst, split_columns=split_columns, per_page=per_page)
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    print(str(Path(out).resolve()))
    return 0


def _process_parent_names():
    """Цепочка имён процессов: [сам процесс, ..., родитель, ...] (только Windows)."""
    if sys.platform != "win32":
        return []
    try:
        import ctypes
        from ctypes import wintypes

        TH32CS_SNAPPROCESS = 0x00000002

        class PROCESSENTRY32W(ctypes.Structure):
            _fields_ = [
                ("dwSize", wintypes.DWORD),
                ("cntUsage", wintypes.DWORD),
                ("th32ProcessID", wintypes.DWORD),
                ("th32DefaultHeapID", ctypes.c_void_p),
                ("th32ModuleID", wintypes.DWORD),
                ("cntThreads", wintypes.DWORD),
                ("th32ParentProcessID", wintypes.DWORD),
                ("pcPriClassBase", wintypes.LONG),
                ("dwFlags", wintypes.DWORD),
                ("szExeFile", wintypes.WCHAR * 260),
            ]

        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
        k32.CreateToolhelp32Snapshot.argtypes = [wintypes.DWORD, wintypes.DWORD]
        k32.Process32FirstW.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32W)]
        k32.Process32FirstW.restype = wintypes.BOOL
        k32.Process32NextW.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32W)]
        k32.Process32NextW.restype = wintypes.BOOL
        k32.CloseHandle.argtypes = [wintypes.HANDLE]

        snap = k32.CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
        if not snap or snap == wintypes.HANDLE(-1).value:
            return []
        parents = {}
        entry = PROCESSENTRY32W()
        entry.dwSize = ctypes.sizeof(PROCESSENTRY32W)
        ok = k32.Process32FirstW(snap, ctypes.byref(entry))
        while ok:
            parents[int(entry.th32ProcessID)] = (int(entry.th32ParentProcessID), entry.szExeFile)
            ok = k32.Process32NextW(snap, ctypes.byref(entry))
        k32.CloseHandle(snap)

        names = []
        pid = os.getpid()
        seen = set()
        for _ in range(8):
            if pid not in parents or pid in seen:
                break
            seen.add(pid)
            ppid, name = parents[pid]
            names.append(name)
            pid = ppid
        return names
    except Exception:
        return []


def _launched_from_explorer():
    force = os.environ.get("PDF2EXCEL_PAUSE", "").strip().lower()
    if force in ("1", "true", "yes"):
        return True
    if force in ("0", "false", "no"):
        return False
    for name in _process_parent_names()[1:]:
        low = name.lower()
        if low.startswith("pdf2excel"):
            continue
        return low == "explorer.exe"
    return False


def _pause_before_exit():
    if sys.platform != "win32" or not _launched_from_explorer():
        return
    try:
        import msvcrt
        print("\nНажмите любую клавишу для выхода...", file=sys.stderr, flush=True)
        msvcrt.getwch()
    except Exception:
        pass


def main():
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")
        except Exception:
            pass
    try:
        code = run_cli(sys.argv[1:])
    except SystemExit as exc:
        code = exc.code if isinstance(exc.code, int) else 1
    except BaseException:
        traceback.print_exc()
        code = 1
    _pause_before_exit()
    sys.exit(code)


if __name__ == "__main__":
    main()
