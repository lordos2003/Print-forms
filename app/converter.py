# -*- coding: utf-8 -*-
"""Ядро преобразования: отчет о продукции и материалах -> печатная форма (.xls).

Входной файл может быть настоящим .xls (BIFF) или .xlsx (в т.ч. с расширением .xls,
как экспорт из Диадок). Из отчета берутся только строки продукции (целые номера
в колонке «№»), одинаковые позиции объединяются с суммированием количества.
Результат записывается по образцу Книга1.xls.

Второй тип входа — УПД / счет-фактура (услуги переработки): из него формируется
плоский файл «Услуги № N от ДД.ММ.ГГГГ.xls» для загрузки в 1С.
"""
from __future__ import annotations

import os
import re
from dataclasses import dataclass

import xlrd
import xlwt

# --- Точные параметры файла-образца Книга1.xls -------------------------------

SHEET_NAME = "Лист1"
HEADERS = ("Продукция", "Количество", "Счет учета", "Материалы", "Количество материала")
# Ширины колонок в единицах 1/256 символа (первые три сняты с файла-образца).
COL_WIDTHS = (15246, 2816, 2503, 16500, 5504)
ROW_HEIGHT = 288  # twips (1/20 pt)

FONT_NAME = "Calibri"
FONT_HEIGHT = 11  # pt

DEFAULT_ACCOUNT = "10.01"          # «Счет учета» в файле «Продукты»
DEFAULT_EXPENSE_ACCOUNT = "10.01"  # «Счет учета» в файле «Расход материалов»
DEFAULT_VAT_ACCOUNT = "19.03"  # «Счет НДС» в файле «Услуги» (УПД)
DEFAULT_COUNTRY = "Россия"  # «Страна происхождения» в файле «Расход материалов»
EXPENSE_PREFIX = "Расход материалов"

# --- Чтение входного файла ----------------------------------------------------


def _clean(text):
    """Неразрывные пробелы -> обычные, обрезка краёв."""
    if not isinstance(text, str):
        return text
    return text.replace("\xa0", " ").strip()


_LEADING_DASH_RE = re.compile(r"^[\s\-–——‒―]+")


def _clean_name(text):
    """Название продукции/материала: обрезка краёв + ведущие тире («- Отлив...»
    -> «Отлив...»). Встречается в некоторых отчетах Диадока. Внутренние тире
    («т4-т4 Кассета...») не трогаем. Пробелы внутри не нормализуем: 1С ищет
    номенклатуру по точному наименованию, и в каталоге пробелы могут быть как
    в исходном документе."""
    text = _clean(text)
    if isinstance(text, str):
        text = _LEADING_DASH_RE.sub("", text)
    return text


def _pdf_row_from_tokens(tokens):
    """Собирает строку таблицы из токенов одной строки PDF (по возрастанию X).

    Возвращает [№, '', наименование, количество|None, 'шт'] или None, если это
    не строка таблицы (заголовок, подвал, подписи). № — целое (продукция)
    или дробное (материал N.M).
    """
    kind = None
    no_idx = -1
    for i, (_, text) in enumerate(tokens):
        kind = _parse_position_no(text)
        if kind is not None:
            no_idx = i
            break
    if kind is None:
        return None

    qty = None
    qty_idx = None
    for i in range(len(tokens) - 1, no_idx, -1):
        value = _qty_token_value(tokens[i][1])
        if value is not None:
            qty = int(value) if value == int(value) else value
            qty_idx = i
            break
    end = qty_idx if qty_idx is not None else len(tokens)
    # хвостовую единицу измерения «шт» в наименование не включаем
    while end - 1 > no_idx and tokens[end - 1][1].strip().lower() == "шт":
        end -= 1
    name = " ".join(text for _, text in tokens[no_idx + 1:end]).strip()
    if not name:
        return None
    return [kind[1], None, name, qty, "шт"]


def _qty_token_value(text):
    """Число из токена количества ('2', '0,27', '1 шт') или None."""
    text = text.strip().lower()
    if text == "шт":
        return None
    m = re.match(r"^(\d+(?:[.,]\d+)?)(?:\s*шт)?$", text)
    if m:
        return float(m.group(1).replace(",", "."))
    return None


_UUID_RE = re.compile(r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$")


def _is_service_text(text):
    """Служебные фрагменты PDF: штамп Диадок, номера страниц, идентификаторы.

    Штамп «Передан через Диадок … 12:44 GMT+03:00; …» лежит в одной строке
    с последней позицией страницы и без фильтра попадает в наименование.
    """
    if ":" in text or "Передан" in text or "Диадок" in text:
        return True
    if "\n" in text or "\r" in text:
        return True  # склеенный фрагмент из нескольких строк таблицы/штампа
    if text.startswith("Страница") or "Идентификатор" in text:
        return True
    return bool(_UUID_RE.match(text))


def _read_pdf(path):
    """Читает PDF-отчет: строки таблиц со всех страниц, заголовок — из текста 1-й страницы.

    Возвращает (sheets, title); каждая строка — список ячеек, как в xlsx.
    """
    import pypdfium2 as pdfium

    sheets = []
    title = ""
    pdf = pdfium.PdfDocument(path)
    try:
        for page in pdf:
            tp = page.get_textpage()
            if not title:
                full = tp.get_text_range() or ""
                for line in full.splitlines():
                    if "отчет о продукции" in _clean(line).lower():
                        title = _clean(line)
                        break
            rects = []
            for i in range(tp.count_rects(0, -1)):
                left, bottom, right, top = tp.get_rect(i)
                text = _clean(tp.get_text_bounded(left, bottom, right, top))
                if text and not _is_service_text(text):
                    rects.append((left, bottom, right, top, text))
            if rects:
                sheets.append(_pdf_page_rows(rects))
    finally:
        pdf.close()

    if not sheets:
        raise ValueError(
            "В PDF не найдено текста таблиц. Если это скан (картинка без текста), "
            "используйте файл отчета в формате .xls/.xlsx")
    return sheets, title


def _pdf_page_rows(rects):
    """Группирует текстовые фрагменты страницы в строки таблицы (по вертикали)."""
    items = sorted(rects, key=lambda r: (-(r[1] + r[3]) / 2, r[0]))
    rows = []
    current, anchor_cy = [], None
    for left, bottom, right, top, text in items:
        cy = (bottom + top) / 2
        if anchor_cy is None or abs(cy - anchor_cy) <= 4.0:
            current.append((left, text))
            anchor_cy = cy if anchor_cy is None else anchor_cy
        else:
            row = _pdf_row_from_tokens(sorted(current))
            if row:
                rows.append(row)
            current, anchor_cy = [(left, text)], cy
    row = _pdf_row_from_tokens(sorted(current))
    if row:
        rows.append(row)
    return rows


def _read_book(path):
    """Читает файл в (sheets, title); лист = список строк, строка = список ячеек."""
    with open(path, "rb") as f:
        magic = f.read(4)
    if magic[:4] == b"%PDF":
        return _read_pdf(path)
    if magic[:2] == b"PK":  # xlsx (даже если расширение .xls)
        import io

        import openpyxl

        # openpyxl проверяет расширение имени файла, поэтому отдаем поток байтов
        with open(path, "rb") as f:
            data = io.BytesIO(f.read())
        wb = openpyxl.load_workbook(data, data_only=True, read_only=True)
        sheets = []
        for ws in wb.worksheets:
            sheets.append([list(row) for row in ws.iter_rows(values_only=True)])
        wb.close()
        return sheets, ""
    book = xlrd.open_workbook(path)
    sheets = []
    for sh in book.sheets():
        rows = []
        for r in range(sh.nrows):
            row = []
            for c in range(sh.ncols):
                cell = sh.cell(r, c)
                if cell.ctype == xlrd.XL_CELL_DATE:
                    row.append(cell.value)
                elif cell.ctype == xlrd.XL_CELL_NUMBER:
                    row.append(cell.value)
                elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    row.append(bool(cell.value))
                elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    row.append(None)
                else:
                    row.append(cell.value)
            rows.append(row)
        sheets.append(rows)
    return sheets, ""


def _is_number(value):
    """Похоже ли значение на число (для поиска колонки «Количество»)."""
    if isinstance(value, bool) or value is None:
        return False
    if isinstance(value, (int, float)):
        return True
    if isinstance(value, str):
        text = _clean(value).replace("\xa0", "").replace(" ", "").replace(",", ".")
        try:
            float(text)
            return True
        except ValueError:
            return False
    return False


def _detect_layout(sheet_rows):
    """Определяет колонки № / Продукция / Количество по данным листа.

    Заголовок может отсутствовать (листы-продолжения), а колонки — сдвигаться
    от листа к листу (на последнем листе количество в другой колонке).
    Возвращает (col_no, col_name, col_qty) или None, если строк продукции нет.
    """
    n_cols = max((len(r) for r in sheet_rows), default=0)
    if n_cols == 0:
        return None

    # Строки продукции: есть целое число (№) и длинный текст (наименование)
    int_count = [0] * n_cols
    product_rows = []
    for row in sheet_rows:
        if not any(_parse_int(v) is not None for v in row):
            continue
        if not any(isinstance(v, str) and len(_clean(v)) >= 10 for v in row):
            continue
        product_rows.append(row)
        counted = set()
        for i, v in enumerate(row):
            if i not in counted and _parse_int(v) is not None:
                int_count[i] += 1
                counted.add(i)
    if not product_rows:
        return None

    # № — колонка с чаще всего целыми числами (при равенстве — левее)
    best = max(int_count)
    if best == 0:
        return None
    col_no = int_count.index(best)

    # Наименование — самый частый длинный текст правее №
    text_count = [0] * n_cols
    for row in product_rows:
        for i in range(col_no + 1, n_cols):
            v = row[i] if i < len(row) else None
            if isinstance(v, str) and len(_clean(v)) >= 10:
                text_count[i] += 1
    if max(text_count, default=0) == 0:
        return None
    col_name = text_count.index(max(text_count))

    # Количество — самая «числовая» колонка правее наименования
    num_count = [0] * n_cols
    for row in product_rows:
        for i in range(col_name + 1, n_cols):
            v = row[i] if i < len(row) else None
            if _is_number(v):
                num_count[i] += 1
    tail = num_count[col_name + 1:]
    col_qty = None
    if tail and max(tail) > 0:
        col_qty = num_count.index(max(tail), col_name + 1)
    return col_no, col_name, col_qty


def _parse_int(value):
    """Номер позиции: целое (1, 2) или None ('1.1' и прочее не считаются продукцией)."""
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return int(value) if value == int(value) else None
    if isinstance(value, str):
        text = _clean(value).replace(",", ".")
        try:
            num = float(text)
        except ValueError:
            return None
        return int(num) if num == int(num) else None
    return None


def _parse_qty(value):
    """Количество: число или None, если ячейка пуста/не число.

    Строки вида '0,27' или '2 шт' понимаются как числа.
    """
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return value
    if isinstance(value, str) and not _clean(value):
        return None
    text = _clean(value).replace("\xa0", "").replace(" ", "").replace(",", ".")
    try:
        num = float(text)
    except ValueError:
        m = re.match(r"^\d+(?:\.\d+)?", text)  # например «2шт» -> 2
        if not m:
            return None
        num = float(m.group(0))
    return int(num) if num == int(num) else num


@dataclass
class Product:
    """Строка продукции отчета."""

    name: str
    qty: float
    materials: list  # [(наименование, количество|None), ...] — позиции N.1, N.2...


@dataclass
class ReportInfo:
    """Извлеченные данные отчета (Product) или УПД (Service)."""

    title: str  # первая строка отчета (название с номером и датой)
    items: list  # [Product, ...] / [Service, ...] в порядке следования в документе


@dataclass
class ExpenseItem:
    """Строка документа расхода материалов."""

    name: str
    qty: float
    decimals: int | None = None  # знаков после запятой по формату исходной ячейки


@dataclass
class Service:
    """Строка услуг УПД (счета-фактуры)."""

    name: str        # наименование услуги — как в отчете о продукции
    qty: float | None       # количество
    price: float | None     # цена за единицу
    cost: float | None      # стоимость без налога
    rate: str               # налоговая ставка («22%»)
    tax: float | None       # сумма налога
    total: float | None     # стоимость с налогом


def _parse_position_no(value):
    """Номер позиции: ('int', n) для продукции, ('frac', x) для материалов (8.6), None иначе."""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, int):
        return ("int", value)
    if isinstance(value, float):
        return ("int", int(value)) if value == int(value) else ("frac", value)
    if isinstance(value, str):
        text = _clean(value).replace("\xa0", "").replace(" ", "").replace(",", ".")
        try:
            num = float(text)
        except ValueError:
            return None
        return ("int", int(num)) if num == int(num) else ("frac", num)
    return None


def extract_report(path):
    """Читает отчет: строки продукции + их материалы (позиции N.1, N.2...), без объединения."""
    sheets, title = _read_book(path)
    if not sheets:
        raise ValueError("В файле нет листов с данными")

    if not title:  # в xlsx/xls заголовок отчета лежит среди строк листа
        for sheet in sheets:
            for row in sheet:
                for value in row:
                    if isinstance(value, str) and "отчет о продукции" in _clean(value).lower():
                        title = _clean(value)
                        break
                if title:
                    break
            if title:
                break

    items = []  # [Product, ...] — в порядке следования в отчете
    current_materials = None  # материалы последней строки продукции
    for sheet in sheets:
        layout = _detect_layout(sheet)
        if layout is None:
            continue  # лист без строк продукции
        col_no, col_name, col_qty = layout
        for row in sheet:
            kind = _parse_position_no(row[col_no] if col_no < len(row) else None)
            name = _clean_name(row[col_name] if col_name < len(row) else None)
            if kind is None or not name:
                continue  # служебная строка (подписи, «Страница...»)
            raw_qty = row[col_qty] if col_qty is not None and col_qty < len(row) else None
            if kind[0] == "int":
                qty = _parse_qty(raw_qty)
                items.append(Product(name=name, qty=0 if qty is None else qty, materials=[]))
                current_materials = items[-1].materials
            elif current_materials is not None:
                # материал N.M относится к последней продукции, даже если лист
                # продолжается на следующей странице
                current_materials.append((name, _parse_qty(raw_qty)))

    if not items:
        raise ValueError("В файле не найдено строк продукции (целые номера в колонке «№»)")
    return ReportInfo(title=title, items=items)


# --- Акт на списание материалов («Расход материалов») --------------------------

_EXPENSE_MARKERS = ("акт на списание", "о переработке материалов")


def _is_expense_text(low):
    """Текст похож на документ расхода материалов: акт на списание (форма
    «Расход материалов») или отчет о переработке материалов (форма М-29)."""
    if any(m in low for m in _EXPENSE_MARKERS):
        return True
    if "наименование материала" in low and "направление расхода" in low:
        return True
    return "фактический расход" in low and "списать на себестоимость" in low


def _expense_header_colmap(sheet):
    """Шапка таблицы расхода: (строка шапки, кол №, кол наименования, кол количества).

    Количество: «Фактический расход» (форма М-29), иначе «Списать» (акт на
    списание), иначе «Количество» — запасной вариант. Шапка ищется в верхней
    части листа (№ — по заголовку «№ п/п», иначе первая колонка). None, если
    шапки нет.
    """
    for r, row in enumerate(sheet[:100]):
        headers = [_flat_ws(v).lower() if isinstance(v, str) else "" for v in row]
        name_col = None
        for i, h in enumerate(headers):
            if ("наименование материала" in h
                    or ("наименование" in h and "материал" in h)
                    or h.startswith("номенклатура")):
                name_col = i
                break
        qty_col = next(
            (i for i, h in enumerate(headers) if h.startswith("фактический расход")), None)
        if qty_col is None:
            qty_col = next((i for i, h in enumerate(headers) if h.startswith("списать")), None)
        if qty_col is None:
            qty_col = next((i for i, h in enumerate(headers) if h.startswith("количество")), None)
        if name_col is None or qty_col is None:
            continue
        no_col = next(
            (i for i, h in enumerate(headers) if h.startswith("№") or h == "п/п"), None)
        return r, (no_col if no_col is not None else 0), name_col, qty_col
    return None


def _format_decimals(fmt):
    """Число знаков после запятой, которое показывает формат ячейки Excel.

    '#,##0.000_ ;[Red]\\-#,##0.000\\ ' -> 3; '#,##0.00' -> 2; '0' -> 0;
    'General' / пусто -> None (значение не округляем)."""
    if not fmt:
        return None
    text = str(fmt).strip()
    if not text or text.lower() == "general":
        return None
    text = text.split(";")[0]  # секция положительных чисел
    text = re.sub(r'"[^"]*"', "", text)      # текстовые вставки
    text = re.sub(r"\\.", "", text)           # экранированные символы
    text = re.sub(r"\[[^\]]*\]", "", text)    # [Red], условия, [ч]
    m = re.search(r"\.([0#?]+)", text)
    if m:
        return len(m.group(1))
    return 0 if re.search(r"[0#?]", text) else None


def _read_book_with_formats(path):
    """Читает книгу для расхода материалов: (sheets, formats).

    formats[i][r][c] — строка числового формата ячейки (или None) —
    нужна, чтобы округлить количество ровно до показанных в документе
    знаков после запятой (в ячейке может лежать 212.00398866 при формате
    «0,000», который Excel показывает как 212,004).
    """
    with open(path, "rb") as f:
        magic = f.read(4)
    if magic[:2] == b"PK":  # xlsx
        import io

        import openpyxl

        with open(path, "rb") as f:
            data = io.BytesIO(f.read())
        wb = openpyxl.load_workbook(data, data_only=True)
        sheets, formats = [], []
        for ws in wb.worksheets:
            rows, fmts = [], []
            for row in ws.iter_rows():
                vals, frow = [], []
                for cell in row:
                    vals.append(cell.value)
                    is_num = (isinstance(cell.value, (int, float))
                              and not isinstance(cell.value, bool))
                    frow.append(cell.number_format if is_num else None)
                rows.append(vals)
                fmts.append(frow)
            sheets.append(rows)
            formats.append(fmts)
        wb.close()
        return sheets, formats

    book = xlrd.open_workbook(path, formatting_info=True)
    sheets, formats = [], []
    for sh in book.sheets():
        rows, fmts = [], []
        for r in range(sh.nrows):
            row, frow = [], []
            for c in range(sh.ncols):
                cell = sh.cell(r, c)
                if cell.ctype == xlrd.XL_CELL_DATE:
                    value = cell.value
                elif cell.ctype == xlrd.XL_CELL_NUMBER:
                    value = cell.value
                elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    value = bool(cell.value)
                elif cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    value = None
                else:
                    value = cell.value
                fmt = None
                if cell.ctype == xlrd.XL_CELL_NUMBER:
                    try:
                        xf = book.xf_list[sh.cell_xf_index(r, c)]
                        fmt = book.format_map[xf.format_key].format_str
                    except (IndexError, KeyError):
                        fmt = None
                row.append(value)
                frow.append(fmt)
            rows.append(row)
            fmts.append(frow)
        sheets.append(rows)
        formats.append(fmts)
    return sheets, formats


def extract_expense(path):
    """Читает документ расхода материалов: строки Номенклатура + Количество.

    Количество — из столбца «Фактический расход» (форма М-29) или «Списать»
    (акт на списание); «Количество» — запасной вариант. Строки, где списывать
    нечего (количество 0 или пусто), пропускаются. Номер строки (№ п/п) не
    обязателен: в актах после пронумерованной части бывают строки без номера,
    но с наименованием и количеством к списанию — они тоже берутся. Значение
    берётся как есть, а число знаков после запятой (формат ячейки) сохраняется —
    в выходном файле оно выглядит так же, как в документе (212.00398866 с
    форматом 0,000 → 212,004). Таблица может начинаться не с первой строки
    листа; итоги и подписи отбрасываются (у них нет наименования и количества).
    """
    with open(path, "rb") as f:
        magic = f.read(4)
    if magic[:4] == b"%PDF":
        raise ValueError(
            "Акт на списание в PDF пока не поддерживается — используйте файл .xls/.xlsx")
    sheets, formats = _read_book_with_formats(path)
    if not sheets:
        raise ValueError("В файле нет листов с данными")

    title = ""
    num_line = ""
    items = []
    for si, sheet in enumerate(sheets):
        for row in sheet:
            for value in row:
                if not isinstance(value, str):
                    continue
                text = _flat_ws(value)
                low = text.lower()
                if not title and any(m in low for m in _EXPENSE_MARKERS):
                    title = text
                if (not num_line and re.search(r"№\s*\d+", text)
                        and re.search(r"[а-яё]+\.?\s+\d{4}", low)):
                    num_line = text
        layout = _expense_header_colmap(sheet)
        if layout is None:
            continue
        hdr_row, _col_no, col_name, col_qty = layout
        for r in range(hdr_row + 1, len(sheet)):
            row = sheet[r]
            def cell(col):
                return row[col] if col < len(row) else None

            name = _clean_name(cell(col_name))
            if not isinstance(name, str) or not name:
                continue  # итоговая/служебная строка или пустая строка
            qty = _parse_qty(cell(col_qty))
            if qty is None or qty == 0:
                continue  # списывать нечего — строка пропускается
            fmt = None
            if col_qty < len(formats[si][r]):
                fmt = formats[si][r][col_qty]
            decimals = _format_decimals(fmt)
            items.append(ExpenseItem(name=name, qty=qty, decimals=decimals))

    if not items:
        raise ValueError("В файле не найдено строк материалов (таблица акта на списание)")
    full_title = " ".join(part for part in (title, num_line) if part)
    return ReportInfo(title=full_title, items=items)


_MONTH_TITLES = (
    ("январ", "Январь"), ("феврал", "Февраль"), ("март", "Март"), ("апрел", "Апрель"),
    ("май", "Май"), ("мая", "Май"), ("июн", "Июнь"), ("июл", "Июль"),
    ("август", "Август"), ("сентябр", "Сентябрь"), ("октябр", "Октябрь"),
    ("ноябр", "Ноябрь"), ("декабр", "Декабрь"),
)


def _expense_stamp(title):
    """«АКТ … № 4. Ноябрь 2026г.» -> «№ 4 Ноябрь 2026» (день в акте не указан)."""
    if not title:
        return None
    m_no = re.search(r"№\s*(\d+)", title)
    if not m_no:
        return None
    m_my = re.search(r"([а-яё]+)\.?\s+(\d{4})", title.lower())
    if m_my:
        word, year = m_my.group(1), m_my.group(2)
        for stem, month in _MONTH_TITLES:
            if word.startswith(stem):
                return f"№ {m_no.group(1)} {month} {year}"
    return None


def _expense_name_marker(src_name):
    """Тип документа из имени исходного файла: «Акт» / «М-29» (если слово есть)."""
    stem = os.path.splitext(os.path.basename(src_name))[0]
    low = stem.lower()
    markers = []
    if "м-29" in low:
        markers.append("М-29")
    if re.search(r"(?<![а-яёa-z])акт(?![а-яёa-z])", low):
        markers.append("Акт")
    return " ".join(markers)


def _expense_basename(title, src_name):
    """Имя файла расхода материалов: «Расход материалов Акт № 4 Ноябрь 2026»,
    «Расход материалов М-29 № 10 Ноябрь 2026» (тип — из имени исходного файла)."""
    prefix = EXPENSE_PREFIX
    marker = _expense_name_marker(src_name)
    if marker:
        prefix = f"{EXPENSE_PREFIX} {marker}"
    stamp = _expense_stamp(title)
    if stamp:
        return f"{prefix} {stamp}"
    root, _ = os.path.splitext(os.path.basename(src_name))
    return f"{prefix} {root}"


def is_expense_path(path):
    """Файл «Расход материалов …» — единственный результат, без парных файлов."""
    return os.path.basename(path).startswith(EXPENSE_PREFIX + " ")


# --- Формирование печатной формы ----------------------------------------------


_MONTHS = {
    "января": "01", "февраля": "02", "марта": "03", "апреля": "04",
    "мая": "05", "июня": "06", "июля": "07", "августа": "08",
    "сентября": "09", "октября": "10", "ноября": "11", "декабря": "12",
}


def _report_stamp(title):
    """«Отчет о продукции и материалах № 65 от 23 ноября 2026 г.» ->
    «№ 65 от 23.11.2026» (для имен выходных файлов). Понимает и числовые даты
    УПД: «Счет-фактура № 685 от 23.11.2026», «от 23.11.26». None, если в
    заголовке нет номера или даты."""
    if not title:
        return None
    m_no = re.search(r"№\s*(\d+)", title)
    if not m_no:
        return None
    m_date = re.search(r"от\s+(\d{1,2})\s+([а-яё]+)\s+(\d{4})", title.lower())
    if m_date and m_date.group(2) in _MONTHS:
        day = f"{int(m_date.group(1)):02d}"
        return f"№ {m_no.group(1)} от {day}.{_MONTHS[m_date.group(2)]}.{m_date.group(3)}"
    m_num = re.search(r"от\s+(\d{1,2})[.](\d{1,2})[.](\d{2,4})", title)
    if m_num:
        day, mon, year = int(m_num.group(1)), int(m_num.group(2)), int(m_num.group(3))
        if 1 <= mon <= 12 and 1 <= day <= 31:
            year = year + 2000 if year < 100 else year
            return f"№ {m_no.group(1)} от {day:02d}.{mon:02d}.{year:04d}"
    return None


def _products_basename(title, src_name):
    """Имя файла с продукцией: «Продукты № 65 от 23.11.2026». Без номера/даты
    в заголовке — из имени исходного файла."""
    stamp = _report_stamp(title)
    if stamp:
        return f"Продукты {stamp}"
    root, _ = os.path.splitext(os.path.basename(src_name))
    return f"Продукты {root}"


def suggest_output_path(src_path, folder=None):
    """Имя файла результата: «Продукты …» для отчета, «Услуги …» для УПД
    (по умолчанию рядом с исходным файлом)."""
    kind, info = _extract_any(src_path)
    if kind == "упд":
        base = _services_basename(info.title, src_path)
    elif kind == "расход":
        base = _expense_basename(info.title, src_path)
    else:
        base = _products_basename(info.title, src_path)
    folder = os.path.abspath(folder) if folder else os.path.dirname(os.path.abspath(src_path))
    path = os.path.join(folder, f"{base}.xls")
    n = 1
    while os.path.exists(path):
        n += 1
        path = os.path.join(folder, f"{base} ({n}).xls")
    return path


def _format_qty(qty):
    """Количество для ячейки: 2 -> '2', 0.27 -> '0,27' (как в отчете)."""
    if qty is None:
        return ""
    if qty == int(qty):
        return str(int(qty))
    return f"{qty:.2f}".replace(".", ",")


def write_form(items, account, out_path):
    """Записывает печатную форму по образцу Книга1.xls (+ материалы).

    items — список Product; account — значение «Счет учета».
    Каждый материал — отдельной строкой (для импорта в 1С по столбцам):
    в D — один материал, в E — его количество (числом). Продукция, количество
    и счет пишутся один раз на блок материалов и объединяются по вертикали
    (по центру), как в образце пользователя. Кассета без материалов — одна
    строка с пустыми D/E.
    """
    book = xlwt.Workbook(encoding="utf-8")
    sheet = book.add_sheet(SHEET_NAME)

    font = xlwt.Font()
    font.name = FONT_NAME
    font.height = FONT_HEIGHT * 20

    center = xlwt.Alignment()
    center.vert = xlwt.Alignment.VERT_CENTER  # объединенный блок — по вертикали по центру

    plain = xlwt.XFStyle()
    plain.font = font

    name_style = xlwt.XFStyle()
    name_style.font = font
    name_style.alignment = center

    text_style = xlwt.XFStyle()
    text_style.font = font
    text_style.num_format_str = "@"  # текстовый формат, как в образце (колонки B и C)
    text_style.alignment = center

    for col, width in enumerate(COL_WIDTHS):
        sheet.col(col).width = width

    # Как в образце: колонка A и заголовок C — General, B и данные C — текстовый '@'
    for col, header in enumerate(HEADERS):
        sheet.write(0, col, header, text_style if col == 1 else plain)
    r = 1
    for product in items:
        rows = product.materials or [("", None)]
        end = r + len(rows) - 1
        # кассета/количество/счет — одной ячейкой на блок, по вертикали по центру
        if len(rows) > 1:
            sheet.write_merge(r, end, 0, 0, product.name, name_style)
            sheet.write_merge(r, end, 1, 1, product.qty, text_style)
            sheet.write_merge(r, end, 2, 2, account, text_style)
        else:
            sheet.write(r, 0, product.name, name_style)
            sheet.write(r, 1, product.qty, text_style)
            sheet.write(r, 2, account, text_style)
        for name, qty in rows:
            sheet.write(r, 3, name, plain)
            if qty is not None:
                sheet.write(r, 4, qty, plain)  # число, без «сохранено как текст»
            r += 1
    for row in range(r):
        sheet.row(row).height_mismatch = False
        sheet.row(row).height = ROW_HEIGHT

    # печатная форма из 4 колонок не влезает в портретный лист — альбомная ориентация
    if hasattr(sheet, "landscape"):
        sheet.landscape = True
    if hasattr(sheet, "fit_num_pages"):
        sheet.fit_num_pages = 1
        sheet.fit_width_to_pages = 1
        sheet.fit_height_to_pages = 0

    sheet.panes_frozen = False
    book.save(out_path)


def materials_load_path_for(out_path):
    """Имя файла с материалами: «Продукты X.xls» -> «Материалы X.xls»."""
    folder, name = os.path.split(out_path)
    if name.startswith("Продукты "):
        name = name[len("Продукты "):]
    return os.path.join(folder, f"Материалы {name}")


def _materials_totals(items):
    """Сводная по материалам отчета: одинаковые материалы суммируются
    (имя -> суммарное количество|None) в порядке первого появления."""
    totals = {}
    for product in items:
        for name, qty in product.materials:
            cell = totals.setdefault(name, [None])
            if qty is not None:
                cell[0] = qty if cell[0] is None else cell[0] + qty
    return totals


def write_load_file(items, account, out_path):
    """Плоский файл «Продукция» для загрузки в 1С (объединенные ячейки
    загрузчик «Загрузка данных из табличного документа» не понимает — он
    берет все строки листа подряд): одна строка на кассету, Продукция |
    Количество | Счет учета, количество — числом (как рабочий
    «результат_ChatGPT.xls» пользователя).
    """
    book = xlwt.Workbook(encoding="utf-8")
    font = xlwt.Font()
    font.name = FONT_NAME
    font.height = FONT_HEIGHT * 20

    plain = xlwt.XFStyle()
    plain.font = font

    text_style = xlwt.XFStyle()
    text_style.font = font
    text_style.num_format_str = "@"  # счет учета — текстом, как в образце

    sheet = book.add_sheet("Продукция")
    sheet.col(0).width = COL_WIDTHS[0]
    sheet.col(1).width = COL_WIDTHS[1]
    sheet.col(2).width = COL_WIDTHS[2]
    for col, header in enumerate(("Продукция", "Количество", "Счет учета")):
        sheet.write(0, col, header, text_style if col == 1 else plain)
    for r, product in enumerate(items, start=1):
        sheet.write(r, 0, product.name, plain)
        sheet.write(r, 1, product.qty, plain)  # число
        sheet.write(r, 2, account, text_style)

    book.save(out_path)


def write_materials_load(items, out_path):
    """Плоский файл «Материалы» для загрузки в 1С: Материал |
    Количество материала — сводная за отчет, одинаковые листы алюминия
    просуммированы (~5–7 строк), количество — числом.
    """
    book = xlwt.Workbook(encoding="utf-8")
    font = xlwt.Font()
    font.name = FONT_NAME
    font.height = FONT_HEIGHT * 20

    plain = xlwt.XFStyle()
    plain.font = font

    sheet = book.add_sheet("Материалы")
    sheet.col(0).width = COL_WIDTHS[3]
    sheet.col(1).width = COL_WIDTHS[1]
    sheet.write(0, 0, "Материал", plain)
    sheet.write(0, 1, "Количество материала", plain)
    for r, (name, (total,)) in enumerate(_materials_totals(items).items(), start=1):
        sheet.write(r, 0, name, plain)
        if total is not None:
            sheet.write(r, 1, round(total, 6), plain)  # число

    book.save(out_path)


EXPENSE_SHEET = "Расход материалов"
EXPENSE_HEADERS = ("Номенклатура", "Количество", "Счет учета", "Страна происхождения")
EXPENSE_COL_WIDTHS = (15246, 2816, 2503, 5120)


def write_expense_load(items, out_path, account=DEFAULT_ACCOUNT, country=DEFAULT_COUNTRY):
    """Плоский файл «Расход материалов» для загрузки в 1С из акта на списание.

    Одна строка акта — одна строка файла: Номенклатура | Количество | Счет
    учета | Страна происхождения. Количество — числом, счет и страна —
    текстовым форматом «@» (как «Счет учета» в файле «Продукты»).
    """
    book = xlwt.Workbook(encoding="utf-8")
    font = xlwt.Font()
    font.name = FONT_NAME
    font.height = FONT_HEIGHT * 20

    plain = xlwt.XFStyle()
    plain.font = font

    text_style = xlwt.XFStyle()
    text_style.font = font
    text_style.num_format_str = "@"  # счет и страна — текстом

    sheet = book.add_sheet(EXPENSE_SHEET)
    for col, width in enumerate(EXPENSE_COL_WIDTHS):
        sheet.col(col).width = width
    for col, header in enumerate(EXPENSE_HEADERS):
        sheet.write(0, col, header, plain)
    qty_styles = {}

    def qty_style(decimals):
        # тот же вид числа, что в исходном документе (3 знака — «212,004»)
        if decimals is None:
            return plain
        if decimals not in qty_styles:
            style = xlwt.XFStyle()
            style.font = font
            style.num_format_str = "0" if decimals <= 0 else "#,##0." + "0" * decimals
            qty_styles[decimals] = style
        return qty_styles[decimals]

    for r, item in enumerate(items, start=1):
        sheet.write(r, 0, item.name, plain)
        sheet.write(r, 1, item.qty, qty_style(item.decimals))  # число
        sheet.write(r, 2, account, text_style)
        sheet.write(r, 3, country, text_style)

    book.save(out_path)


# --- УПД (счет-фактура): услуги -------------------------------------------------

SERVICE_SHEET = "Услуги"
SERVICE_COST_ITEM = "Услуга переработки давальческого сырья"
SERVICE_HEADERS = (
    "Наименование товара", "Количество", "Цена за единицу", "Стоимость товаров",
    "Налоговая ставка", "Сумма налога", "Статья затрат", "Счет НДС",
)
SERVICE_COL_WIDTHS = (15246, 2816, 3840, 4352, 4096, 3072, 9728, 2503)

_UPD_MARKERS = ("универсальный передаточный документ", "счет-фактура", "счёт-фактура")


def detect_doc_kind(path):
    """Тип входного документа: «упд» (УПД/счет-фактура — услуги), «расход»
    (акт на списание материалов) или «отчет» (о продукции и материалах).
    По тексту первой страницы PDF или ячеек книги."""
    with open(path, "rb") as f:
        magic = f.read(4)
    if magic[:4] == b"%PDF":
        import pypdfium2 as pdfium

        pdf = pdfium.PdfDocument(path)
        try:
            tp = pdf[0].get_textpage()
            text = tp.get_text_range() or ""
        finally:
            pdf.close()
    else:
        sheets, _ = _read_book(path)
        text = "\n".join(
            v for sheet in sheets for row in sheet for v in row if isinstance(v, str))
    low = _clean(text).lower()
    if _is_expense_text(low):
        return "расход"
    return "упд" if any(m in low for m in _UPD_MARKERS) else "отчет"


def _extract_any(src_path):
    """(тип, ReportInfo): «упд» — Service, «расход» — ExpenseItem, «отчет» — Product."""
    kind = detect_doc_kind(src_path)
    if kind == "упд":
        return "упд", extract_upd(src_path)
    if kind == "расход":
        return "расход", extract_expense(src_path)
    return "отчет", extract_report(src_path)


def _flat_ws(value):
    """Строка с заменой переводов строк и любых пробельных серий одним пробелом."""
    if not isinstance(value, str):
        return ""
    return re.sub(r"\s+", " ", _clean(value)).strip()


def _upd_num(value):
    """Число из ячейки/фрагментов УПД: '1 518.03', '1.00', '636,07', 2 -> float.

    Разделитель тысяч (пробел) убирается; запятая считается десятичным
    разделителем, если в строке нет точки. None, если числа нет."""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    t = _clean(value)
    if not t:
        return None
    t = re.sub(r"\s+", "", t)
    if "," in t and "." in t:
        t = t.replace(",", "")  # запятая — разделитель тысяч
    elif "," in t:
        t = t.replace(",", ".")
    try:
        return float(t)
    except ValueError:
        return None


# «Изготовление» + следующие за ним слова из строчных букв — служебное начало
# услуги УПД («Изготовление фасадных кассет», «Изготовление фасадных отливов»).
# Имя позиции начинается со слова с заглавной («Кассета», «Отлив») или с
# «тN-тN» (есть цифры) — на них снятие префикса останавливается.
_SERVICE_PREFIX_RE = re.compile(r"^Изготовление\s+(?:[а-яё]+\s+)*")


def _clean_service_name(text):
    """Имя услуги УПД -> имя позиции как в отчете о продукции: служебное начало
    «Изготовление фасадных кассет …» снимается, остается «т1-т1 Кассета …» /
    «Отлив, …». Нужно, чтобы номенклатура в 1С совпадала с файлом «Продукты»
    (единица «шт» в 1С тоже подставляется по совпавшей номенклатуре)."""
    if not isinstance(text, str):
        return text
    stripped = _SERVICE_PREFIX_RE.sub("", text).strip()
    if not stripped or re.fullmatch(r"[а-яё]+", stripped):
        return text  # кроме служебного начала позиции нет — имя не меняем
    return stripped


_UPD_PAGE_W = 841.9  # A4 альбомная (pt) — эталонная ширина страницы формы УПД

# Границы колонок табличной части УПД (постановление № 1137) в pt при ширине
# страницы 841.9; сняты с УПД № 685 от 23.11.2026. При другой ширине страницы
# координаты масштабируются пропорционально. Код и условное обозначение единицы
# («796», «шт») лежат в незанятых интервалах 164–210 и 210–262 и в разбор не
# попадают: в 1С единица подставляется автоматически по номенклатуре.
_UPD_COLS = (
    ("no", 70.0, 96.0),
    ("name", 96.0, 164.0),
    ("qty", 262.0, 345.0),
    ("price", 345.0, 412.0),
    ("cost", 412.0, 462.0),
    ("rate", 512.0, 566.0),
    ("tax", 566.0, 620.0),
    ("total", 620.0, 683.0),
)

# Токены-линейки над таблицей («А 1 1а 1б 2 2а …»), чтобы строка «1» из линейки
# не сработала как № позиции. «11» из набора исключен — это легальный № строки.
_UPD_RULER_TOKENS = {"А", "1а", "2а", "10а"}


def _upd_is_service_text(text):
    """Служебные фрагменты УПД-PDF: штамп Диадока, номера страниц, GUID."""
    t = text.strip()
    if not t:
        return True
    if "Передан через Диадок" in t or _UUID_RE.match(t):
        return True
    if t.startswith("Страница") and "из" in t:
        return True
    return t.startswith("Идентификатор документа")


def _y_groups(rects, tol=4.0):
    """Группирует прямоугольники текста в строки по вертикали (сверху вниз)."""
    items = sorted(rects, key=lambda r: (-(r[1] + r[3]) / 2, r[0]))
    groups, current, anchor_cy = [], [], None
    for rect in items:
        cy = (rect[1] + rect[3]) / 2
        if anchor_cy is None or abs(cy - anchor_cy) <= tol:
            current.append(rect)
            anchor_cy = cy if anchor_cy is None else anchor_cy
        else:
            groups.append(current)
            current, anchor_cy = [rect], cy
    if current:
        groups.append(current)
    return groups


def _upd_group_fields(group, cols):
    """Раскладывает фрагменты группы по колонкам УПД: ключ -> [(x, текст), ...]."""
    buckets = {}
    for left, _bottom, right, _top, text in group:
        cx = (left + right) / 2
        for key, lo, hi in cols:
            if lo <= cx < hi:
                buckets.setdefault(key, []).append((left, text))
                break
    return buckets


def _upd_row_from_group(group, cols):
    """Строка услуги из горизонтальной группы фрагментов или None (не строка)."""
    b = _upd_group_fields(group, cols)
    if "no" not in b:
        return None
    no = _parse_int("".join(t for _, t in sorted(b["no"])))
    if no is None:
        return None

    def num(key):
        if key not in b:
            return None
        return _upd_num("".join(t for _, t in sorted(b[key])))

    def text(key):
        return " ".join(t for _, t in sorted(b.get(key, [])))

    return Service(
        name=_flat_ws(text("name")),
        qty=num("qty"),
        price=num("price"),
        cost=num("cost"),
        rate=_flat_ws(text("rate")),
        tax=num("tax"),
        total=num("total"),
    )


def _extract_upd_pdf(path):
    """УПД из PDF: (title, [Service, ...], totals|None).

    Колонки определяются по x-координатам фрагментов (форма УПД фиксированная).
    Имя услуги может быть разорвано между страницами: продолжение — группа,
    целиком лежащая в колонке наименования, она дописывается к последней строке.
    Строка «Всего к оплате» завершает таблицу — ее суммы возвращаются для сверки.
    """
    import pypdfium2 as pdfium

    title = ""
    items = []
    totals = None
    pdf = pdfium.PdfDocument(path)
    try:
        for page in pdf:
            tp = page.get_textpage()
            width, _height = page.get_size()
            scale = width / _UPD_PAGE_W
            cols = [(key, lo * scale, hi * scale) for key, lo, hi in _UPD_COLS]
            name_lo = next(lo for key, lo, _hi in cols if key == "name")
            name_hi = next(hi for key, _lo, hi in cols if key == "name")

            rects = []
            for i in range(tp.count_rects(0, -1)):
                left, bottom, right, top = tp.get_rect(i)
                text = _flat_ws(tp.get_text_bounded(left, bottom, right, top))
                if text and not _upd_is_service_text(text):
                    rects.append((left, bottom, right, top, text))

            if not title:
                for _l, _b, _r, _t, text in rects:
                    low = text.lower()
                    if "универсальный передаточный документ" in low or "счет-фактура" in low:
                        title = text
                        break

            for group in _y_groups(rects):
                texts = [t for _l, _b, _r, _t, t in group]
                if any(t in _UPD_RULER_TOKENS for t in texts):
                    continue  # линейка колонок формы над таблицей
                if any("всего к оплате" in t.lower() for t in texts):
                    b = _upd_group_fields(group, cols)
                    totals = tuple(
                        _upd_num("".join(t for _, t in sorted(b.get(key, []))))
                        for key in ("cost", "tax", "total"))
                    break  # после итогов идут только подписи
                row = _upd_row_from_group(group, cols)
                if row is not None:
                    items.append(row)
                    continue
                # продолжение имени строки (в т.ч. с предыдущей страницы):
                # вся группа целиком внутри колонки наименования
                if items and all(
                        left >= name_lo and right <= name_hi
                        for left, _b, right, _t, _x in group):
                    items[-1].name = _flat_ws(items[-1].name + " " + " ".join(texts))
            else:
                continue
            break  # «Всего к оплате» найдена — страницы дальше не смотрим
    finally:
        pdf.close()
    return title, items, totals


_UPD_BOOK_KEYS = (
    ("no", lambda t: t.startswith("№")),
    ("name", lambda t: t.startswith("наименование")),
    ("qty", lambda t: t.startswith("количество") and "материал" not in t),
    ("price", lambda t: t.startswith("цена")),
    ("cost", lambda t: "без налога" in t and "всего" in t),
    ("total", lambda t: "с налогом" in t and "всего" in t),
    ("rate", lambda t: "налоговая ставка" in t),
    ("tax", lambda t: t.startswith("сумма налога")),
)


def _upd_book_colmap(sheet):
    """Колонки таблицы УПД в книге: ключ -> индекс колонки (по тексту шапки)."""
    colmap = {}
    for row in sheet[:12]:
        for i, value in enumerate(row):
            if not isinstance(value, str):
                continue
            t = _flat_ws(value).lower()
            if not t:
                continue
            for key, pred in _UPD_BOOK_KEYS:
                if key not in colmap and pred(t):
                    colmap[key] = i
                    break
    return colmap


def _extract_upd_book(path):
    """УПД из xls/xlsx: (title, [Service, ...], None). Колонки — по шапке."""
    sheets, _ = _read_book(path)
    title = ""
    items = []
    for sheet in sheets:
        colmap = _upd_book_colmap(sheet)
        if "no" not in colmap or "name" not in colmap:
            continue

        def cell(row, key):
            i = colmap[key]
            return row[i] if i < len(row) else None

        for row in sheet:
            no = _parse_int(cell(row, "no"))
            if no is None:
                continue  # шапка, итоги («Всего к оплате»), служебные строки
            items.append(Service(
                name=_flat_ws(cell(row, "name")),
                qty=_upd_num(cell(row, "qty")),
                price=_upd_num(cell(row, "price")),
                cost=_upd_num(cell(row, "cost")),
                rate=_flat_ws(cell(row, "rate")),
                tax=_upd_num(cell(row, "tax")),
                total=_upd_num(cell(row, "total")),
            ))
    if not title:
        for marker in _UPD_MARKERS[:2]:
            for sheet in sheets:
                for row in sheet:
                    for value in row:
                        if isinstance(value, str) and marker in _flat_ws(value).lower():
                            title = _flat_ws(value)
                            break
                    if title:
                        break
                if title:
                    break
            if title:
                break
    return title, items, None


def extract_upd(path):
    """Читает УПД / счет-фактуру: строки услуг без объединения, 1:1 как в документе.

    Если в документе есть строка «Всего к оплате», суммы по строкам сверяются
    с ней (стоимость без налога, сумма налога, стоимость с налогом).
    """
    with open(path, "rb") as f:
        magic = f.read(4)
    if magic[:4] == b"%PDF":
        title, items, totals = _extract_upd_pdf(path)
    else:
        title, items, totals = _extract_upd_book(path)
    if not items:
        raise ValueError("В файле не найдено строк услуг (УПД / счет-фактура)")
    for s in items:  # имена — как в отчете о продукции, для совпадения в 1С
        s.name = _clean_service_name(s.name)
    if totals and all(v is not None for v in totals):
        rows_cost = round(sum(s.cost or 0 for s in items), 2)
        rows_tax = round(sum(s.tax or 0 for s in items), 2)
        rows_total = round(sum(s.total or 0 for s in items), 2)
        if any(abs(a - b) > 0.05 for a, b in zip((rows_cost, rows_tax, rows_total), totals)):
            raise ValueError(
                "Суммы строк услуг не сходятся с «Всего к оплате» документа: "
                f"по строкам {rows_cost} / {rows_tax} / {rows_total}, "
                f"в документе {totals[0]} / {totals[1]} / {totals[2]}")
    return ReportInfo(title=title, items=items)


def _services_basename(title, src_name):
    """Имя файла с услугами: «Услуги № 685 от 23.11.2026». Без номера/даты
    в заголовке — из имени исходного файла."""
    stamp = _report_stamp(title)
    if stamp:
        return f"Услуги {stamp}"
    root, _ = os.path.splitext(os.path.basename(src_name))
    return f"Услуги {root}"


def is_services_path(path):
    """Файл «Услуги …» (из УПД) — единственный результат, без парных файлов."""
    return os.path.basename(path).startswith("Услуги ")


def write_services_load(items, out_path, vat_account=DEFAULT_VAT_ACCOUNT):
    """Плоский файл «Услуги» для загрузки в 1С из УПД (счета-фактуры).

    Одна строка УПД — одна строка файла: Наименование товара | Количество |
    Цена за единицу | Стоимость товаров | Налоговая ставка | Сумма налога |
    Статья затрат (константа) | Счет НДС. «Стоимость с налогом» («Всего»)
    не выгружаем: 1С считает ее сама (Сумма + НДС), а автоматическая
    «Нумерация колонок» загрузчика тогда совпадает с файлом 1:1.
    Суммы — числами, статья затрат и счет — текстом (формат «@», как «Счет
    учета» в файле «Продукты»). Единицу измерения не выгружаем: в 1С «шт»
    подставляется автоматически по совпавшей номенклатуре.
    """
    book = xlwt.Workbook(encoding="utf-8")
    font = xlwt.Font()
    font.name = FONT_NAME
    font.height = FONT_HEIGHT * 20

    plain = xlwt.XFStyle()
    plain.font = font

    text_style = xlwt.XFStyle()
    text_style.font = font
    text_style.num_format_str = "@"  # счет НДС — текстом, как «Счет учета»

    sheet = book.add_sheet(SERVICE_SHEET)
    for col, width in enumerate(SERVICE_COL_WIDTHS):
        sheet.col(col).width = width
    for col, header in enumerate(SERVICE_HEADERS):
        sheet.write(0, col, header, text_style if col == 7 else plain)
    for r, s in enumerate(items, start=1):
        sheet.write(r, 0, s.name, plain)
        if s.qty is not None:
            sheet.write(r, 1, round(s.qty, 6), plain)  # число
        if s.price is not None:
            sheet.write(r, 2, round(s.price, 6), plain)
        if s.cost is not None:
            sheet.write(r, 3, round(s.cost, 6), plain)
        if s.rate:
            sheet.write(r, 4, s.rate, plain)
        if s.tax is not None:
            sheet.write(r, 5, round(s.tax, 6), plain)
        sheet.write(r, 6, SERVICE_COST_ITEM, text_style)  # статья затрат — текстом, как счет
        sheet.write(r, 7, vat_account, text_style)

    book.save(out_path)


def make_form(src_path, account, out_path, vat_account=DEFAULT_VAT_ACCOUNT,
              country=DEFAULT_COUNTRY, expense_account=DEFAULT_EXPENSE_ACCOUNT):
    """Полный цикл: чтение документа -> файлы для загрузки в 1С.

    Отчет о продукции: два плоских файла — out_path «Продукты № N от
    ДД.ММ.ГГГГ.xls» (лист «Продукция», одна строка на кассету) и рядом
    «Материалы № N от ДД.ММ.ГГГГ.xls» (лист «Материалы», сводная за отчет);
    account — «Счет учета» в «Продукты».
    УПД / счет-фактура: один файл «Услуги № N от ДД.ММ.ГГГГ.xls» (лист
    «Услуги», по строке на услугу; vat_account — колонка «Счет НДС»).
    Акт на списание материалов / М-29: один файл «Расход материалов … .xls»
    (лист «Расход материалов»; expense_account — «Счет учета», country —
    «Страна происхождения»).
    Печатная форма (write_form) не формируется — по решению пользователя;
    функция сохранена на случай возврата.
    Возвращает (число позиций, суммарное количество).
    """
    kind, info = _extract_any(src_path)
    if kind == "упд":
        write_services_load(info.items, out_path, vat_account or DEFAULT_VAT_ACCOUNT)
        return len(info.items), round(sum(s.qty or 0 for s in info.items), 6)
    if kind == "расход":
        write_expense_load(info.items, out_path,
                           expense_account or DEFAULT_EXPENSE_ACCOUNT,
                           country or DEFAULT_COUNTRY)
        return len(info.items), round(sum(item.qty or 0 for item in info.items), 6)

    write_load_file(info.items, account or DEFAULT_ACCOUNT, out_path)
    mat_path = materials_load_path_for(out_path)
    root, ext = os.path.splitext(mat_path)  # суффикс, если имя занято
    n = 1
    while os.path.exists(mat_path):
        n += 1
        mat_path = f"{root} ({n}){ext}"
    write_materials_load(info.items, mat_path)
    return len(info.items), sum(product.qty for product in info.items)
