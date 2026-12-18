# -*- coding: utf-8 -*-
"""Тест конвертера: извлечение продукции+материалов, сверка выхода с Книга1.xls."""
import os
import re
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "app"))
os.chdir(os.path.join(os.path.dirname(__file__), ".."))

import converter
import xlrd

FULL = "Печатная форма Отчет о продукции и материалах № 65 от 23.11.2026.xlsx"
UPD = "Печатная форма УПД №685 от 23.11.26.pdf"
OUT = os.path.join("_build", "test_out.xls")
KASSETA = "т1-т1 Кассета фасадная КИ, 600х{0}х, АМГ2м 2,00 мм , без окраски"
T4 = "т4-т4 Кассета фасадная КИ, 1215х785х315, АМГ2м 2,00 мм , без окраски"
LIST = "Лист алюм. АМГ2М, 2мм "

# --- Проверки без фикстур: штампы с числовой датой -------------------------------
assert converter._report_stamp("Отчет о продукции и материалах № 65 от 23 ноября 2026 г.") \
    == "№ 65 от 23.11.2026"
assert converter._report_stamp("Универсальный передаточный документ № 685 от 23.11.2026") \
    == "№ 685 от 23.11.2026"
assert converter._report_stamp("Счет-фактура № 685 от 23.11.26") == "№ 685 от 23.11.2026"

# --- Проверки без фикстур: имена услуг УПД ----------------------------------------
# префикс «Изготовление …» снимается для любых позиций (кассеты, отливы и т.д.)
assert converter._clean_service_name(
    "Изготовление фасадных кассет т1-т1 Кассета фасадная КИ, 600х380х") == \
    "т1-т1 Кассета фасадная КИ, 600х380х"
assert converter._clean_service_name("Изготовление фасадных отливов Отлив, 2400х267х") == \
    "Отлив, 2400х267х"
assert converter._clean_service_name("Изготовление отливов Отлив, 2400х267х") == \
    "Отлив, 2400х267х"
assert converter._clean_service_name("Изготовление фасадных кассет") == \
    "Изготовление фасадных кассет"  # целиком префикс не опустошаем
assert converter._clean_service_name("Кассета фасадная") == "Кассета фасадная"

# --- УПД в виде таблицы (xls/xlsx): колонки по шапке (синтетический файл) ---------
import openpyxl

wbx = openpyxl.Workbook()
wsx = wbx.active
wsx.append(["Универсальный передаточный документ № 777 от 01.12.2026"])
wsx.append([
    "Код товара / работ, услуг", "№", "Наименование товара (описание выполненных работ)",
    "Код вида товара", "Код", "Условное обозначение (национальное)", "Количество (объем)",
    "Цена (тариф) за единицу измерения",
    "Стоимость товаров (работ, услуг), имущественных прав без налога – всего",
    "В том числе сумма акциза", "Налоговая ставка",
    "Сумма налога, предъявляемая покупателю",
    "Стоимость товаров (работ, услуг), имущественных прав с налогом – всего",
])
wsx.append([None, 1, "Изготовление фасадных кассет т1-т1 Кассета фасадная КИ, 600х380х",
            None, 796, "шт", 2, 636.07, 1272.14, "Без акциза", "22%", 279.87, 1552.01])
wsx.append([None, 2, "Изготовление фасадных кассет т1-т1 Кассета фасадная КИ, 600х777х",
            None, 796, "шт", 1, 823.77, 823.77, "Без акциза", "22%", 181.23, 1005.00])
wsx.append(["Всего к оплате", None, None, None, None, None, None, None, 2095.91, "x", "x",
            461.10, 2557.01])
XLSX_UPD = os.path.join("_build", "test_upd.xlsx")
wbx.save(XLSX_UPD)

assert converter.detect_doc_kind(XLSX_UPD) == "упд"
ux = converter.extract_upd(XLSX_UPD)
assert ux.title == "Универсальный передаточный документ № 777 от 01.12.2026", ux.title
assert len(ux.items) == 2, f"Строк услуг из xlsx: {len(ux.items)} (итог «Всего к оплате» не строка)"
a, b = ux.items
assert (a.name, a.qty, a.price, a.cost, a.rate, a.tax, a.total) == \
    ("т1-т1 Кассета фасадная КИ, 600х380х", 2.0, 636.07, 1272.14, "22%", 279.87, 1552.01), a
assert (b.qty, b.price, b.cost, b.tax, b.total) == (1.0, 823.77, 823.77, 181.23, 1005.00), b
SVC_X = os.path.join("_build", "test_services_x.xls")
converter.make_form(XLSX_UPD, "10.01", SVC_X, "19.03")
svx = xlrd.open_workbook(SVC_X).sheet_by_name("Услуги")
assert svx.nrows == 3 and svx.cell_value(1, 0) == a.name and svx.cell_value(2, 1) == 1.0
print("УПД из xlsx (колонки по шапке, итог отброшен): OK")

# --- Акт на списание материалов («Расход материалов»): синтетический файл ---------
wb_act = openpyxl.Workbook()
ws_act = wb_act.active
ws_act.title = "Акт"
ws_act.append(["АКТ на списание материально-производственных запасов. Цех 1."])
ws_act.append(["№ 12. Ноябрь 2026г."])
ws_act.append([])
ws_act.append([
    "№ п/п", "Наименование материала", "Код материала", "Единица измерения",
    "Количество", "Стоимость", "Списать", "Стоимость", "Остаток", "Стоимость",
    "Направление расхода",
])
ws_act.append([1, "Сверло по металлу HSS-G 4,2*14/55, 10 шт",
               None, "шт", 2, 100.0, 3, 150.0, 0, 0, "Расходный материал для инструмента"])
ws_act.append([2, "Перчатки рабочие нитриловые",
               None, "шт", 10, 50.0, 8, 40.0, 0, 0, "Индивидуальные средства защиты"])
# строка без порядкового номера, но со списываемым количеством — тоже берётся
ws_act.append([None, "Шайба квадратная кладочная (ШК-К)",
               None, "шт", 4, 20.0, 4, 20.0, 0, 0, "Крепление лесов"])
ws_act.append([None, None, None, None, None, 150.0, None, 210.0, None, 0, None])
ws_act.append([None, "Всего по настоящему акту списано материалов на общую сумму: 190,00"])
XLSX_ACT = os.path.join(
    "_build", "01 Акт на списание материально-производственных запасов. ВП3. Ноябрь 2026.xlsx")
wb_act.save(XLSX_ACT)

assert converter.detect_doc_kind(XLSX_ACT) == "расход"
ex = converter.extract_expense(XLSX_ACT)
assert ex.title.startswith("АКТ на списание") and "№ 12" in ex.title, ex.title
# количество — из столбца «Списать» (3 и 8), а не из «Количество» (2 и 10);
# строка без № (4 шт.) не теряется
assert [(i.name, i.qty) for i in ex.items] == [
    ("Сверло по металлу HSS-G 4,2*14/55, 10 шт", 3),
    ("Перчатки рабочие нитриловые", 8),
    ("Шайба квадратная кладочная (ШК-К)", 4),
], ex.items
exp_suggest = converter.suggest_output_path(XLSX_ACT, "_build")
# из имени источника удалена только «материально-производственных запасов.»
assert re.sub(r"\s*\(\d+\)\.xls$", ".xls", os.path.basename(exp_suggest)) == \
    "01 Акт на списание ВП3. Ноябрь 2026.xls", exp_suggest
EXP_OUT = os.path.join("_build", "test_expense_out.xls")
rows_n, total = converter.make_form(XLSX_ACT, "10.01", EXP_OUT, "19.03",
                                   "Беларусь", "10.08")
assert (rows_n, total) == (3, 15), (rows_n, total)
eb = xlrd.open_workbook(EXP_OUT, formatting_info=True)
assert eb.sheet_names() == ["Расход материалов"], eb.sheet_names()
es = eb.sheet_by_name("Расход материалов")
assert es.ncols == 4 and es.nrows == 4
assert [es.cell_value(0, c) for c in range(4)] == list(converter.EXPENSE_HEADERS)
assert es.cell_value(1, 0) == ex.items[0].name
assert es.cell_value(1, 1) == 3.0 and es.cell_type(1, 1) == xlrd.XL_CELL_NUMBER
assert es.cell_value(1, 2) == "10.08" and es.cell_type(1, 2) == xlrd.XL_CELL_TEXT
assert es.cell_value(1, 3) == "Беларусь" and es.cell_type(1, 3) == xlrd.XL_CELL_TEXT
assert es.cell_value(2, 1) == 8.0
assert es.cell_value(2, 2) == "10.08" and es.cell_value(2, 3) == "Беларусь"
assert es.cell_value(3, 0) == "Шайба квадратная кладочная (ШК-К)"
assert es.cell_value(3, 1) == 4.0 and es.cell_value(3, 2) == "10.08"
fmt2 = eb.format_map[eb.xf_list[es.cell_xf_index(1, 2)].format_key].format_str
fmt3 = eb.format_map[eb.xf_list[es.cell_xf_index(1, 3)].format_key].format_str
assert fmt2 == "@" and fmt3 == "@", (fmt2, fmt3)
# значения по умолчанию: счет 10.01, страна Россия
EXP_DEF = os.path.join("_build", "test_expense_def.xls")
converter.make_form(XLSX_ACT, converter.DEFAULT_ACCOUNT, EXP_DEF)
ed = xlrd.open_workbook(EXP_DEF).sheet_by_name("Расход материалов")
assert ed.cell_value(1, 2) == "10.01" and ed.cell_value(1, 3) == "Россия"
print("Расход материалов из xlsx (4 колонки, счет/страна настраиваются): OK")

# --- Форма М-29 (отчет о переработке материалов): количество из «Фактический расход» ---
wb_m29 = openpyxl.Workbook()
ws_m29 = wb_m29.active
ws_m29.title = "СП"
ws_m29.append([None, "Отчет № 77 Ноябрь 2026г.\nо переработке материалов и комплектующих"])
ws_m29.append([])
ws_m29.append([
    None, "№ п/п", "Наименование материалов", "Ед. изм.", "Общий объём",
    "Наименование вида работ", "Количество выполненных работ",
    "Списано за прошлые отчетные периоды", "Остаток на начало отчётного периода",
    "Приход за отчётный период", "Расход на выполненный объём",
    "Фактический расход ", "Списать на себестоимость",
    "Переходящий остаток на начало следующего отчетного периода",
])
ws_m29.append([None, 1, "Анкер фасадный EJOT SDP-KB-10Sx100 D", "шт.", 23149,
               "Монтаж кронштейнов", 100, 0, 100, 0, 212.00398866000006,
               212.00398866000006, 999, 93])
ws_m29.append([None, 2, "Прокладка паронитовая ПОН-Б 138х40мм", "шт.", 18305,
               None, None, 0, 50, 0, 25, 25, 30, 20])
ws_m29.append([None, 3, "Анкер фасадный EJOT SDP-KB-10Sx120 D", "шт.", 13262,
               None, None, 0, 0, 0, 0, 0, 0, 0])
ws_m29.append([None, None, "Председатель комиссии:", None, None, None, None, None,
               None, None, None, None, None, None])
ws_m29.cell(row=4, column=12).number_format = "#,##0.000_ ;[Red]\\-#,##0.000\\ "
ws_m29.cell(row=5, column=12).number_format = "#,##0.00"
ws_m29.cell(row=6, column=12).number_format = "#,##0.000_ ;[Red]\\-#,##0.000\\ "
XLSX_M29 = os.path.join("_build", "10 М-29. Мангазея. Ноябрь 2026.xlsx")
wb_m29.save(XLSX_M29)

assert converter.detect_doc_kind(XLSX_M29) == "расход"
m29 = converter.extract_expense(XLSX_M29)
# значение берётся как в документе (без подгона), формат ячейки — 3 знака,
# поэтому Excel и в исходном, и в выходном файле покажет 212,004
assert [i.name for i in m29.items] == [
    "Анкер фасадный EJOT SDP-KB-10Sx100 D",
    "Прокладка паронитовая ПОН-Б 138х40мм",
]  # строка с «Фактический расход» = 0 пропущена
assert abs(m29.items[0].qty - 212.00398866) < 1e-8 and m29.items[0].decimals == 3
assert m29.items[1].qty == 25.0 and m29.items[1].decimals == 2
assert f"{m29.items[0].qty:,.3f}" == "212.004"
m29_suggest = converter.suggest_output_path(XLSX_M29, "_build")
# «М-29 …» — имя исходного файла не меняется (только расширение .xls)
assert re.sub(r"\s*\(\d+\)\.xls$", ".xls", os.path.basename(m29_suggest)) == \
    "10 М-29. Мангазея. Ноябрь 2026.xls", m29_suggest
M29_OUT = os.path.join("_build", "test_m29_out.xls")
rows_n, total = converter.make_form(XLSX_M29, "10.01", M29_OUT)
assert rows_n == 2 and abs(total - 237.003989) < 1e-8, (rows_n, total)
m29b = xlrd.open_workbook(M29_OUT, formatting_info=True)
m29s = m29b.sheet_by_name("Расход материалов")
assert abs(m29s.cell_value(1, 1) - 212.00398866) < 1e-8 and m29s.cell_value(2, 1) == 25.0
m29_fmt = m29b.format_map[m29b.xf_list[m29s.cell_xf_index(1, 1)].format_key].format_str
assert m29_fmt == "#,##0.000", m29_fmt
# имя результата: удаляется только «материально-производственных запасов.»
assert converter._expense_basename("Счет-фактура № 1.xlsx") == "Счет-фактура № 1"
assert converter._expense_basename(
    "04 АКТ на списание материально-производственных запасов. Гольяново 3.2.xlsx") == \
    "04 АКТ на списание Гольяново 3.2"
print("Форма М-29 (количество из «Фактический расход», нулевые строки пропущены, формат 0,000 сохранён): OK")

# Рабочий акт на списание (если файл есть локально)
ACT = os.path.join(
    "Расход материалов",
    "04 Акт на списание материально-производственных запасов. ПРЯД3. Ноябрь 2026.xlsx")
if os.path.exists(ACT):
    assert converter.detect_doc_kind(ACT) == "расход"
    ax = converter.extract_expense(ACT)
    assert len(ax.items) == 19, len(ax.items)
    assert sum(i.qty for i in ax.items) == 393, sum(i.qty for i in ax.items)
    assert ax.items[0].name.startswith("D.BOR Сверло")
    assert converter._expense_basename(ACT) == \
        "04 Акт на списание ПРЯД3. Ноябрь 2026"
    print("Акт на списание (ПРЯД3, ноябрь 2026): 19 строк, 393 шт: OK")

# --- Рабочие документы не публикуются: без фикстур тесты аккуратно пропускаем -----
if not (os.path.exists(FULL) and os.path.exists(UPD)):
    missing = "; ".join(p for p in (FULL, UPD) if not os.path.exists(p))
    print(f"Нет фикстур ({missing}) — рабочие документы не входят в репозиторий, "
          f"тесты пропущены")
    sys.exit(0)

info = full = converter.extract_report(FULL)
print("Title:", info.title)

# Материалы кассеты №1 (позиции 1.1-1.7 из отчета, количество как в исходнике)
M1 = [
    (LIST + "1200х2000мм, Шелковая нить, PE", None),
    (LIST + "1200х2800мм, Шелковая нить, PE", None),
    (LIST + "1500х2400мм, Шелковая нить, PE", 0.01),
    (LIST + "1500х2600мм, Шелковая нить, PE", 0.27),
    (LIST + "1200х2600мм, Шелковая нить, PE", 0.02),
    (LIST + "1200х3000мм, Шелковая нить, PE", 0.01),
    (LIST + "1200х2400мм, Шелковая нить, PE", 0.04),
]
expected_qty = [1, 2, 2, 2, 2, 1, 1, 2]
expected_names = [T4] + [KASSETA.format(s) for s in (775, 780, 780, 775, 365, 780, 780)]

assert [p.name for p in info.items[:8]] == expected_names, "Наименования не совпали"
assert [p.qty for p in info.items[:8]] == expected_qty, "Количества не совпали"
assert len(info.items) == 227, f"Строк продукции: {len(info.items)}, ожидалось 227"
assert sum(p.qty for p in info.items) == 312, "Сумма штук по полному файлу должна быть 312"
assert info.items[0].materials == M1, f"Материалы №1: {info.items[0].materials}"
assert sum(len(p.materials) for p in info.items) == 227 * 7, "Материалов должно быть 7 на кассету"
# материалы №8: 8.1-8.5 на листе 1, 8.6-8.7 продолжаются на листе 2
m8 = info.items[7].materials
assert len(m8) == 7, f"Материалов у №8: {len(m8)}"
assert m8[5] == (LIST + "1200х2000мм, Шелковая нить, PE", None), f"8.6: {m8[5]}"
assert m8[6] == (LIST + "1200х2800мм, Шелковая нить, PE", None), f"8.7: {m8[6]}"
print("Полный файл: 227 кассет, 312 шт, 1589 материалов (сквозная нумерация по листам): OK")

suggested = converter.suggest_output_path(FULL, "_build")
print("Suggested output:", os.path.basename(suggested))
# при повторных прогонах рядом уже есть файл — имя получает суффикс (2), (3)…
base = re.sub(r"\s*\(\d+\)\.xls$", ".xls", os.path.basename(suggested))
assert base == "Продукты № 65 от 23.11.2026.xls", base
# материалы: «Продукты X.xls» -> «Материалы X.xls»
mat_base = re.sub(r"\s*\(\d+\)\.xls$", ".xls",
                  os.path.basename(converter.materials_load_path_for(suggested)))
assert mat_base == "Материалы № 65 от 23.11.2026.xls", mat_base

converter.make_form(FULL, "10.01", OUT)  # OUT — файл для загрузки в 1С (два листа)
print("Loader file written:", OUT)
PRINT_OUT = os.path.join("_build", "test_print.xls")  # печатная форма (write_form напрямую)
converter.write_form(info.items, "10.01", PRINT_OUT)
print("Print form written:", PRINT_OUT)

import openpyxl

obr = openpyxl.load_workbook(os.path.join("_build", "obrazec.xlsx"), data_only=True)["Лист1"]
for r in range(2, 10):
    p = full.items[r - 2]
    exp_name = obr.cell(r, 1).value.replace("\xa0", " ").strip()
    exp_qty = obr.cell(r, 2).value
    assert (p.name, p.qty) == (exp_name, exp_qty), f"Образец, строка {r}"
print("Первая страница = образцу: OK")

# --- PDF-версия того же отчета --------------------------------------------------
PDF = "Печатная форма Отчет о продукции и материалах № 65 от 23.11.2026.pdf"
if os.path.exists(PDF):
    pdf_info = converter.extract_report(PDF)
    assert pdf_info.title == info.title, f"Заголовок из PDF: {pdf_info.title!r}"
    assert pdf_info.items == full.items, "Извлечение из PDF не совпало с xlsx (с материалами)"
    print("PDF: 227 кассет, 1589 материалов, совпадает с xlsx: OK")

# --- Отчет № 66 (PDF): ведущие тире в названиях убираются -----------------------
PDF66 = "Печатная форма Отчет о продукции и материалах № 66 от 24.11.2026.pdf"
if os.path.exists(PDF66):
    assert converter._clean_name("- Отлив, 2400х267х") == "Отлив, 2400х267х"
    assert converter._clean_name("— Штука") == "Штука"
    assert converter._clean_name("т4-т4 Кассета") == "т4-т4 Кассета"  # внутреннее тире не трогаем
    r66 = converter.extract_report(PDF66)
    assert len(r66.items) == 241, f"Строк продукции: {len(r66.items)}"
    assert sum(p.qty for p in r66.items) == 387, f"Сумма штук: {sum(p.qty for p in r66.items)}"
    dashed = [p.name for p in r66.items if p.name.lstrip().startswith(("-", "–", "—"))]
    assert not dashed, f"Остались ведущие тире: {dashed[:3]}"
    # у 138 «Отливов» тире было — теперь имя начинается с «Отлив»
    otlivy = [p.name for p in r66.items if "Отлив" in p.name]
    assert len(otlivy) == 138, f"Отливов: {len(otlivy)}"
    # остальное из исходника не меняем (« мм ,» и «х,» есть и в утвержденном образце № 65)
    assert otlivy[0].startswith("Отлив,") and " мм , без окраски" in otlivy[0], otlivy[0]
    # материалы: чистые и без потерь
    assert sum(len(p.materials) for p in r66.items) == 1685, "Материалов в № 66"
    assert all(not n.lstrip().startswith("-") for p in r66.items for n, _ in p.materials)
    print("Отчет 66 (PDF): 241 строка, 387 шт, ведущие тире убраны (138 Отливов): OK")

# --- Сверка выхода с образцом ---------------------------------------------------
tpl = xlrd.open_workbook("Книга1.xls", formatting_info=True).sheet_by_index(0)
got = xlrd.open_workbook(PRINT_OUT, formatting_info=True).sheet_by_index(0)

assert got.name == tpl.name, f"Лист: {got.name!r} != {tpl.name!r}"
# первые три ширины колонок — как в образце, четвертая — «Материалы»
assert [got.colinfo_map[c].width for c in range(3)] == [tpl.colinfo_map[c].width for c in range(3)], "Ширины колонок"
assert got.ncols == 5, f"Колонок: {got.ncols}"
assert got.colinfo_map[3].width == converter.COL_WIDTHS[3]
assert got.colinfo_map[4].width == converter.COL_WIDTHS[4]
# каждый материал — отдельной строкой: кассета повторяется, D/E — одна пара
total_mat_rows = sum(len(p.materials) for p in info.items)
assert got.nrows == 1 + total_mat_rows, f"Строк: {got.nrows}, ожидалось {1 + total_mat_rows}"

for r in range(min(tpl.nrows, got.nrows)):
    assert got.rowinfo_map[r].height == 288, f"Высота строки {r+1}: {got.rowinfo_map[r].height}"
    for c in range(3):
        tx, gx = tpl.cell_xf_index(r, c), got.cell_xf_index(r, c)
        tf = tpl.book.font_list[tpl.book.xf_list[tx].font_index]
        gf = got.book.font_list[got.book.xf_list[gx].font_index]
        assert tf.name == gf.name and tf.height == gf.height and tf.bold == gf.bold, f"Шрифт r{r+1}c{c+1}"
        tfmt = tpl.book.format_map[tpl.book.xf_list[tx].format_key].format_str
        gfmt = got.book.format_map[got.book.xf_list[gx].format_key].format_str
        assert tfmt == gfmt, f"Формат r{r+1}c{c+1}: {tfmt!r} != {gfmt!r}"

assert [got.cell_value(0, c) for c in range(5)] == list(converter.HEADERS)
# блоки: кассета/количество/счет один раз и объединены по вертикали,
# материалы построчно в D, количества в E — числом
r = 1
merged_expected = []
for product in info.items:
    start = r
    for name, qty in product.materials:
        assert got.cell_value(r, 3) == name, f"Строка {r}: материал"
        exp_qty = "" if qty is None else qty  # E — число
        assert got.cell_value(r, 4) == exp_qty, f"Строка {r}: количество материала {got.cell_value(r, 4)!r}"
        r += 1
    assert got.cell_value(start, 0) == product.name, f"Строка {start}: продукция"
    assert got.cell_value(start, 1) == product.qty, f"Строка {start}: количество кассеты"
    assert got.cell_value(start, 2) == "10.01", f"Строка {start}: счет учета"
    for rr in range(start + 1, r):  # в остальном блоке A/B/C пустые
        for c in range(3):
            assert got.cell_value(rr, c) in ("", None), f"Строка {rr} колонка {c}: не пусто в блоке"
    if r - start > 1:
        merged_expected += [(start, r, c, c + 1) for c in range(3)]
assert len(got.merged_cells) == len(merged_expected), \
    f"Объединений: {len(got.merged_cells)}, ожидалось {len(merged_expected)}"
assert sorted(got.merged_cells) == sorted(merged_expected), "Диапазоны объединения не совпали"
# выборочная сверка первой кассеты (1.1-1.7 из отчета)
first = info.items[0].materials
assert got.cell_value(1, 3) == "Лист алюм. АМГ2М, 2мм 1200х2000мм, Шелковая нить, PE"
assert got.cell_value(1, 4) == ""                       # у 1.1 количества нет
assert got.cell_value(3, 3) == first[2][0]
assert got.cell_value(3, 4) == 0.01                     # число, не текст
assert got.cell_value(4, 4) == 0.27
print(f"Сверка с Книга1.xls + материалы построчно, блоки объединены, E — числа "
      f"({got.nrows - 1} строк материалов на {len(info.items)} кассет): OK")

# --- Файлы для загрузки в 1С: «Продукция» и «Материалы», оба плоские -------------
lb = xlrd.open_workbook(OUT, formatting_info=True)
assert lb.sheet_names() == ["Продукция"], lb.sheet_names()

pr = lb.sheet_by_name("Продукция")
assert pr.nrows == 1 + len(info.items), f"Продукция: строк {pr.nrows}"
assert [pr.cell_value(0, c) for c in range(3)] == ["Продукция", "Количество", "Счет учета"]
assert pr.ncols == 3, f"Колонок в «Продукция»: {pr.ncols}"
assert pr.cell_value(1, 0) == info.items[0].name
assert pr.cell_value(1, 1) == info.items[0].qty and pr.cell_type(1, 1) == xlrd.XL_CELL_NUMBER
assert pr.cell_value(1, 2) == "10.01"
assert sum(pr.cell_value(r, 1) for r in range(1, pr.nrows)) == 312, "сумма количеств на листе"

MLOAD = converter.materials_load_path_for(OUT)
assert os.path.isfile(MLOAD), "файл «Материалы» не создан"
mb = xlrd.open_workbook(MLOAD, formatting_info=True)
assert mb.sheet_names() == ["Материалы"], mb.sheet_names()
ma = mb.sheet_by_name("Материалы")
assert ma.ncols == 2, f"Колонок в «Материалы»: {ma.ncols}"
assert [ma.cell_value(0, c) for c in range(2)] == ["Материал", "Количество материала"]
exp_totals = converter._materials_totals(info.items)
assert ma.nrows == 1 + len(exp_totals), f"Материалы: строк {ma.nrows} (сводная ~5-7 строк)"
for r, (name, (total,)) in enumerate(exp_totals.items(), start=1):
    assert ma.cell_value(r, 0) == name, f"строка {r}: материал"
    assert ma.cell_value(r, 1) == ("" if total is None else round(total, 6)), f"строка {r}: сумма"
    assert ma.cell_type(r, 1) in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_NUMBER), f"строка {r}: тип количества"
print("Файлы для 1С: «Продукция» (1 строка на кассету) + «Материалы» (сводная): OK")

# --- УПД № 685 (PDF): третий файл «Услуги» ---------------------------------------
assert converter.detect_doc_kind(FULL) == "отчет", "отчет № 65 распознан как УПД"
assert converter.detect_doc_kind(UPD) == "упд", "УПД не распознан"

u = converter.extract_upd(UPD)
print("УПД title:", u.title)
S0 = u.items[0]
assert S0.name == KASSETA.format("380"), S0.name
assert (S0.qty, S0.price, S0.cost) == (1.0, 636.07, 636.07)
assert (S0.rate, S0.tax, S0.total) == ("22%", 139.93, 776.0)
# строка 7: наименование разорвано между страницами 2 и 3 — склеено
S7 = u.items[6]
assert S7.name == KASSETA.format("777"), S7.name
assert (S7.qty, S7.price, S7.cost, S7.tax, S7.total) == (1.0, 1518.03, 1518.03, 333.97, 1852.0)
assert len(u.items) == 227, f"Строк услуг: {len(u.items)}, ожидалось 227"
assert sum(s.qty for s in u.items) == 312, "Сумма штук по УПД должна быть 312"
# сверка с «Всего к оплате» самого документа (проверка полноты извлечения)
assert round(sum(s.cost for s in u.items), 2) == 743887.63
assert round(sum(s.tax for s in u.items), 2) == 163655.37
assert round(sum(s.total for s in u.items), 2) == 907543.00
# имена услуг = именам кассет из отчета (как мультимножество), без «Изготовление …»:
# тогда 1С находит номенклатуру и сама подставляет единицу «шт»
assert not any(s.name.startswith("Изготовление") for s in u.items), \
    [s.name for s in u.items if s.name.startswith("Изготовление")][:3]
assert sorted(s.name for s in u.items) == sorted(p.name for p in full.items), \
    "Имена услуг не совпали с именами продукции отчета"
# последние строки документа, «Всего к оплате» и подписи не попали в услуги
assert all(s.name for s in u.items), "Есть строки с пустым наименованием"
assert "Всего" not in u.items[-1].name, u.items[-1].name
print(f"УПД № 685: {len(u.items)} строк услуг, 312 шт, суммы и имена сходятся с отчетом: OK")

svc = converter.suggest_output_path(UPD, "_build")
assert re.sub(r"\s*\(\d+\)\.xls$", ".xls", os.path.basename(svc)) == "Услуги № 685 от 23.11.2026.xls", svc
SVC_OUT = os.path.join("_build", "test_services.xls")
rows_n, total = converter.make_form(UPD, "10.01", SVC_OUT, "19.03")
assert rows_n == 227 and total == 312, (rows_n, total)
assert converter.is_services_path(svc) and not converter.is_services_path(suggested)

sb = xlrd.open_workbook(SVC_OUT, formatting_info=True)
assert sb.sheet_names() == ["Услуги"], sb.sheet_names()
sv = sb.sheet_by_name("Услуги")
assert sv.ncols == 8, f"Колонок в «Услугах»: {sv.ncols}"
assert [sv.cell_value(0, c) for c in range(8)] == list(converter.SERVICE_HEADERS)
assert sv.cell_value(1, 0) == S0.name
assert sv.cell_value(1, 1) == 1.0 and sv.cell_type(1, 1) == xlrd.XL_CELL_NUMBER
assert sv.cell_value(1, 2) == 636.07 and sv.cell_type(1, 2) == xlrd.XL_CELL_NUMBER
assert sv.cell_value(1, 3) == 636.07 and sv.cell_type(1, 3) == xlrd.XL_CELL_NUMBER
assert sv.cell_value(1, 4) == "22%"
assert sv.cell_value(1, 5) == 139.93 and sv.cell_type(1, 5) == xlrd.XL_CELL_NUMBER
assert sv.cell_value(1, 6) == "Услуга переработки давальческого сырья"
assert sv.cell_value(1, 7) == "19.03" and sv.cell_type(1, 7) == xlrd.XL_CELL_TEXT
# обе «справочные» колонки — текстовым форматом «@», как «Счет учета» в «Продуктах»
fmt6 = sb.format_map[sb.xf_list[sv.cell_xf_index(1, 6)].format_key].format_str
fmt7 = sb.format_map[sb.xf_list[sv.cell_xf_index(1, 7)].format_key].format_str
assert fmt6 == "@" and fmt7 == "@", (fmt6, fmt7)
assert sv.cell_value(sv.nrows - 1, 7) == "19.03", "Счет НДС на последней строке"
assert sum(sv.cell_value(r, 1) for r in range(1, sv.nrows)) == 312, "сумма количеств на листе"
print(f"Файл «Услуги»: {sv.nrows - 1} строк, 8 колонок (без «Всего» — 1С считает сама): OK")


