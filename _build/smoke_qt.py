# -*- coding: utf-8 -*-
"""Smoke-тест Qt-интерфейса: обработка файла, темы, drag&drop-событие, скриншоты."""
import os
import sys

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
os.environ.setdefault("QT_QPA_FONTDIR", "C:\\Windows\\Fonts")
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "app"))

from PySide6.QtWidgets import QApplication
from PySide6.QtCore import QSettings, QMimeData, QUrl, QPoint, Qt
from PySide6.QtGui import QDragEnterEvent, QDropEvent

SRC = os.path.join(os.path.dirname(__file__), "..",
                   "Печатная форма Отчет о продукции и материалах № 65 от 23.11.2026.xlsx")
OUT_DIR = os.path.dirname(os.path.abspath(__file__))
SHOTS = os.path.join(OUT_DIR, "shots")
os.makedirs(SHOTS, exist_ok=True)

if not os.path.exists(SRC):
    print(f"Нет фикстуры {SRC!r} — рабочие документы не публикуются, smoke пропущен")
    sys.exit(0)

QSettings().clear()
app = QApplication(sys.argv)

import main as ui

win = ui.MainWindow()
win.resize(880, 760)

# 1. Добавление файла через кнопку
win.add_files([SRC])
assert len(win.files) == 1, "файл не добавился"
assert win.run_btn.isEnabled(), "кнопка не активна"
print("add_files: OK")

# 2. Drag&drop: событие броска на зону (как из Проводника)
mime = QMimeData()
mime.setUrls([QUrl.fromLocalFile(SRC)])
drop = QDropEvent(QPoint(50, 50), Qt.CopyAction, mime, Qt.LeftButton, Qt.NoModifier)
win.drop.dropEvent(drop)
assert len(win.files) == 1, "drop: дубликат не должен добавляться"
mime2 = QMimeData()
mime2.setUrls([QUrl.fromLocalFile(os.path.join(OUT_DIR, "icon.ico"))])
drop2 = QDropEvent(QPoint(50, 50), Qt.CopyAction, mime2, Qt.LeftButton, Qt.NoModifier)
win.drop.dropEvent(drop2)
assert len(win.files) == 1, "drop: не-excel файл должен отбрасываться"
print("dropEvent: OK")

# 3. Синхронный прогон воркера
test_q = []
worker = ui.Worker([SRC], "10.01", OUT_DIR)
worker.file_done.connect(lambda s, o, t: test_q.append((o, t)))
worker.run()
assert len(test_q) == 1 and os.path.isfile(test_q[0][0]), f"воркер: {test_q}"
assert test_q[0][1] == 312, f"total: {test_q[0][1]}"
name = os.path.basename(test_q[0][0])
assert name.startswith("Продукты "), f"имя результата: {name}"
mat_name = "Материалы " + name[len("Продукты "):]
assert os.path.isfile(os.path.join(OUT_DIR, mat_name)), f"не создан: {mat_name}"
print("worker: OK ->", name, "+", mat_name)

# 3b. УПД → файл «Услуги», счет НДС из поля интерфейса
UPD = os.path.join(os.path.dirname(__file__), "..", "Печатная форма УПД №685 от 23.11.26.pdf")
assert win.vat_edit.text() == "19.03", "поле «Счет НДС» по умолчанию"
assert win.account_edit.text() == "10.01", "поле «Счет учета (Продукты)» по умолчанию"
assert win.expense_account_edit.text() == "10.01", \
    "поле «Счет учета (Расход материалов)» по умолчанию"
assert win.country_edit.text() == "Россия", "поле «Страна происхождения» по умолчанию"
assert win.folder_edit.text() == "", "папка по умолчанию должна быть пустой"
assert "рядом с исходным файлом" in win.folder_edit.placeholderText()
if os.path.exists(UPD):
    test_q2 = []
    worker2 = ui.Worker([UPD], "10.01", OUT_DIR, "21.01")
    worker2.file_done.connect(lambda s, o, t: test_q2.append((o, t)))
    worker2.run()
    assert len(test_q2) == 1 and os.path.isfile(test_q2[0][0]), f"воркер УПД: {test_q2}"
    assert os.path.basename(test_q2[0][0]).startswith("Услуги "), \
        f"имя результата: {test_q2[0][0]}"
    assert test_q2[0][1] == 312, f"total УПД: {test_q2[0][1]}"
    import xlrd
    sv = xlrd.open_workbook(test_q2[0][0]).sheet_by_name("Услуги")
    assert sv.cell_value(1, 7) == "21.01", sv.cell_value(1, 7)  # счет НДС из поля
    assert sv.cell_value(1, 6) == "Услуга переработки давальческого сырья"
    print("worker УПД: OK ->", os.path.basename(test_q2[0][0]))

# 3c. Акт на списание → файл «Расход материалов», счет и страна из полей
ACT = os.path.join(os.path.dirname(__file__), "..", "Расход материалов",
                   "04 Акт на списание материально-производственных запасов. ПРЯД3. Ноябрь 2026.xlsx")
if os.path.exists(ACT):
    test_q3 = []
    worker3 = ui.Worker([ACT], "10.01", OUT_DIR, "19.03", "Казахстан", "10.08")
    worker3.file_done.connect(lambda s, o, t: test_q3.append((o, t)))
    worker3.run()
    assert len(test_q3) == 1 and os.path.isfile(test_q3[0][0]), f"воркер расхода: {test_q3}"
    assert os.path.basename(test_q3[0][0]).startswith(
        "04 Акт на списание ПРЯД3. Ноябрь 2026"), \
        f"имя результата: {test_q3[0][0]}"
    assert test_q3[0][1] == 393, f"total расхода: {test_q3[0][1]}"
    import xlrd
    import converter
    es = xlrd.open_workbook(test_q3[0][0]).sheet_by_name("Расход материалов")
    assert [es.cell_value(0, c) for c in range(4)] == list(converter.EXPENSE_HEADERS)
    assert es.cell_value(1, 2) == "10.08" and es.cell_value(1, 3) == "Казахстан"
    print("worker Расход материалов: OK ->", os.path.basename(test_q3[0][0]))
    # у «Продуктов» счет учета отдельный, не совпадает со счетом расхода
    test_q4 = []
    worker4 = ui.Worker([SRC], "10.77", OUT_DIR, "19.03", "Россия", "10.08")
    worker4.file_done.connect(lambda s, o, t: test_q4.append((o, t)))
    worker4.run()
    pr = xlrd.open_workbook(test_q4[0][0]).sheet_by_name("Продукция")
    assert pr.cell_value(1, 2) == "10.77", pr.cell_value(1, 2)
    print("worker Продукты (отдельный счет учета): OK ->",
          os.path.basename(test_q4[0][0]))

# 4. Прогон через интерфейс
win.folder_edit.setText(OUT_DIR)
win.run()
app.processEvents()
win.worker.wait()
app.processEvents()
assert win.results_hint.text().startswith("Готово: 1 из 1"), win.results_hint.text()
print("run через кнопку: OK —", win.results_hint.text())

# 5. Скриншоты тем
win.folder_edit.setText(OUT_DIR)
win._show_error_row(None, "Пример ошибки: файл занят другим приложением")
app.processEvents()
win.grab().save(os.path.join(SHOTS, "qt_dark.png"))
win.settings.setValue("theme", "light")
win.apply_theme()
app.processEvents()
win.grab().save(os.path.join(SHOTS, "qt_light.png"))
win.settings.setValue("theme", "dark")
win.apply_theme()
print("screenshots: OK")
print("SMOKE OK")
