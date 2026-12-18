# -*- coding: utf-8 -*-
"""Печатная форма — преобразование отчетов о продукции в печатную форму .xls.

Интерфейс на PySide6 (Qt): нативный drag&drop через OLE (в отличие от tkdnd,
который в этой среде не доставляет броски), тёмная/светлая темы, drag&drop
файлов, карточки. Логика преобразования — в converter.py.
"""
from __future__ import annotations

import os
import sys

from PySide6.QtCore import QSettings, Qt, QThread, QTimer, Signal, QRectF, QPointF
from PySide6.QtGui import QColor, QIcon, QPainter, QPainterPath, QPen, QPixmap, QBrush, QLinearGradient
from PySide6.QtWidgets import (
    QApplication, QFileDialog, QFrame, QHBoxLayout, QLabel, QLineEdit, QMainWindow,
    QPushButton, QToolButton, QVBoxLayout, QWidget, QSizePolicy,
)

from converter import (
    DEFAULT_ACCOUNT, DEFAULT_COUNTRY, DEFAULT_EXPENSE_ACCOUNT, DEFAULT_VAT_ACCOUNT,
    is_expense_path, is_services_path, make_form, materials_load_path_for,
    suggest_output_path
)

APP_NAME = "Печатная форма"
APP_VERSION = "1.12"  # единая точка: .spec отсюда берет версию в имя exe
EXTENSIONS = (".xls", ".xlsx", ".xlsm", ".pdf")

# --- Темы ---------------------------------------------------------------------

DARK = {
    "bg": "#1B1B1F", "card": "#242428", "card_border": "#333338",
    "drop_bg": "#202024", "accent": "#4CC2FF", "accent_hover": "#6ED0FF",
    "accent_text": "#003046", "text": "#F2F2F3", "muted": "#9A9AA3",
    "field": "#2E2E33", "field_border": "#3F3F45", "danger": "#FF7A7A",
    "success": "#6BD48E", "chip": "#313136", "scroll": "#3A3A40",
}
LIGHT = {
    "bg": "#F3F3F5", "card": "#FFFFFF", "card_border": "#E4E4E8",
    "drop_bg": "#F7F7F9", "accent": "#005FB8", "accent_hover": "#2B7CD3",
    "accent_text": "#FFFFFF", "text": "#1B1B1F", "muted": "#6B6B75",
    "field": "#FFFFFF", "field_border": "#D6D6DC", "danger": "#C42B1C",
    "success": "#0F7B3C", "chip": "#ECECF0", "scroll": "#D0D0D6",
}


def _with_alpha(hex_color: str, alpha: float) -> str:
    """Цвет в rgba() с прозрачностью — для полупрозрачных надписей."""
    h = hex_color.lstrip("#")
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    return f"rgba({r},{g},{b},{alpha})"


def build_qss(t: dict) -> str:
    return f"""
    QWidget {{ background: {t['bg']}; color: {t['text']}; font-family: 'Segoe UI Variable Text','Segoe UI'; font-size: 14px; }}
    QLabel {{ background: transparent; }}
    QLabel#Title {{ font-size: 22px; font-weight: 600; }}
    QLabel#Version {{ color: {_with_alpha(t['muted'], 0.6)}; font-size: 13px; }}
    QLabel#Subtitle {{ color: {t['muted']}; font-size: 13px; }}
    QLabel#CardTitle {{ font-size: 15px; font-weight: 600; }}
    QLabel#Hint {{ color: {t['muted']}; font-size: 12px; }}
    QLabel#ErrorText {{ color: {t['danger']}; font-size: 12px; }}
    QFrame#Card {{ background: {t['card']}; border: 1px solid {t['card_border']}; border-radius: 12px; }}
    QFrame#DropZone {{ background: {t['drop_bg']}; border: 2px dashed {t['field_border']}; border-radius: 12px; }}
    QFrame#DropZone:hover, QFrame#DropZone[dragOver="true"] {{ border-color: {t['accent']}; }}
    QPushButton#Primary {{
        background: {t['accent']}; color: {t['accent_text']}; border: none;
        border-radius: 8px; padding: 11px 18px; font-size: 14px; font-weight: 600;
    }}
    QPushButton#Primary:hover {{ background: {t['accent_hover']}; }}
    QPushButton#Primary:disabled {{ background: {t['field']}; color: {t['muted']}; }}
    QPushButton#Secondary {{
        background: transparent; color: {t['text']}; border: 1px solid {t['field_border']};
        border-radius: 8px; padding: 8px 14px;
    }}
    QPushButton#Secondary:hover {{ background: {t['chip']}; }}
    QToolButton#Link {{ background: transparent; border: none; color: {t['accent']}; padding: 4px 8px; }}
    QToolButton#Link:hover {{ color: {t['accent_hover']}; }}
    QToolButton#Ghost {{ background: transparent; border: none; color: {t['muted']}; border-radius: 6px; }}
    QToolButton#Ghost:hover {{ background: {t['chip']}; color: {t['text']}; }}
    QLineEdit {{
        background: {t['field']}; border: 1px solid {t['field_border']};
        border-radius: 8px; padding: 8px 12px; color: {t['text']};
    }}
    QLineEdit:focus {{ border-color: {t['accent']}; }}
    QFrame#Chip {{ background: {t['chip']}; border-radius: 8px; }}
    QLabel#ChipText {{ background: transparent; font-size: 13px; }}
    QFrame#ResultRow {{ background: transparent; }}
    QLabel#OkText {{ color: {t['success']}; font-size: 12px; }}
    QLabel#ErrText {{ color: {t['danger']}; font-size: 12px; }}
    QScrollBar:vertical {{ background: transparent; width: 10px; margin: 2px; }}
    QScrollBar::handle:vertical {{ background: {t['scroll']}; border-radius: 4px; min-height: 30px; }}
    QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
    QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{ background: transparent; }}
    QToolTip {{ background: {t['card']}; color: {t['text']}; border: 1px solid {t['card_border']}; padding: 4px; }}
    """


# --- Иконка приложения ----------------------------------------------------------

def make_app_icon() -> QIcon:
    """Иконка: скругленный градиентный квадрат со стилизованной таблицей."""
    pix = QPixmap(256, 256)
    pix.fill(Qt.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.Antialiasing)
    grad = QLinearGradient(0, 0, 256, 256)
    grad.setColorAt(0.0, QColor("#4CC2FF"))
    grad.setColorAt(1.0, QColor("#0F6CBD"))
    path = QPainterPath()
    path.addRoundedRect(QRectF(16, 16, 224, 224), 56, 56)
    p.fillPath(path, QBrush(grad))
    pen = QPen(QColor(255, 255, 255, 235), 14)
    pen.setCapStyle(Qt.RoundCap)
    p.setPen(pen)
    p.drawLine(QPointF(56, 100), QPointF(200, 100))
    p.drawLine(QPointF(56, 156), QPointF(200, 156))
    p.drawLine(QPointF(128, 100), QPointF(128, 200))
    p.end()
    return QIcon(pix)


# --- Фоновая обработка ------------------------------------------------------------

class Worker(QThread):
    file_done = Signal(str, str, float)  # исходный файл, файл результата, всего шт
    file_failed = Signal(str, str)       # исходный файл, текст ошибки
    all_done = Signal(int, int)          # успешно, всего

    def __init__(self, files, account, folder, vat_account=DEFAULT_VAT_ACCOUNT,
                 country=DEFAULT_COUNTRY, expense_account=DEFAULT_EXPENSE_ACCOUNT,
                 parent=None):
        super().__init__(parent)
        self.files = files
        self.account = account
        self.folder = folder
        self.vat_account = vat_account
        self.country = country
        self.expense_account = expense_account

    def run(self):
        ok = 0
        for src in self.files:
            try:
                out = suggest_output_path(src, self.folder)
                _, total_qty = make_form(src, self.account, out, self.vat_account,
                                         self.country, self.expense_account)
                self.file_done.emit(src, out, total_qty)
                ok += 1
            except Exception as exc:  # показываем пользователю текст ошибки
                self.file_failed.emit(src, str(exc))
        self.all_done.emit(ok, len(self.files))


# --- Зона перетаскивания ------------------------------------------------------------

class DropZone(QFrame):
    files_dropped = Signal(list)
    browse_requested = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("DropZone")
        self.setAcceptDrops(True)
        self.setCursor(Qt.PointingHandCursor)
        self.setFixedHeight(92)  # фиксированная высота: не сжимается и не переполняется

        layout = QVBoxLayout(self)
        layout.setAlignment(Qt.AlignCenter)
        layout.setSpacing(6)
        icon = QLabel("⇪")
        icon.setAlignment(Qt.AlignCenter)
        icon.setStyleSheet("background: transparent; font-size: 26px;")
        self._text = QLabel("Перетащите файлы отчетов, УПД или актов сюда")
        self._text.setAlignment(Qt.AlignCenter)
        self._text.setStyleSheet("background: transparent; font-weight: 600; font-size: 14px;")
        self._hint = QLabel("или нажмите, чтобы выбрать  ·  .xls, .xlsx, .pdf")
        self._hint.setAlignment(Qt.AlignCenter)
        self._hint.setObjectName("Hint")
        self._hint.setStyleSheet("background: transparent;")
        layout.addWidget(icon)
        layout.addWidget(self._text)
        layout.addWidget(self._hint)

    def set_texts(self, count):
        if count:
            self._text.setText("Добавить еще файлы")
            self._hint.setText("можно перетащить или выбрать")
        else:
            self._text.setText("Перетащите файлы отчетов, УПД или актов сюда")
            self._hint.setText("или нажмите, чтобы выбрать  ·  .xls, .xlsx, .pdf")

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            self.setProperty("dragOver", True)
            self.style().unpolish(self)
            self.style().polish(self)

    def dragLeaveEvent(self, event):
        self.setProperty("dragOver", False)
        self.style().unpolish(self)
        self.style().polish(self)

    def dropEvent(self, event):
        self.setProperty("dragOver", False)
        self.style().unpolish(self)
        self.style().polish(self)
        files = [u.toLocalFile() for u in event.mimeData().urls() if u.toLocalFile()]
        if files:
            self.files_dropped.emit(files)

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.browse_requested.emit()


# --- Чип файла -----------------------------------------------------------------------

class FileChip(QFrame):
    removed = Signal(object)

    def __init__(self, path, parent=None):
        super().__init__(parent)
        self.setObjectName("Chip")
        self.path = path
        row = QHBoxLayout(self)
        row.setContentsMargins(12, 6, 6, 6)
        row.setSpacing(6)
        name = QLabel(os.path.basename(path))
        name.setObjectName("ChipText")
        name.setToolTip(path)
        name.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        remove = QToolButton()
        remove.setObjectName("Ghost")
        remove.setText("✕")
        remove.setCursor(Qt.PointingHandCursor)
        remove.setToolTip("Убрать файл")
        remove.clicked.connect(lambda: self.removed.emit(self))
        row.addWidget(name, 1)
        row.addWidget(remove)


# --- Главное окно ---------------------------------------------------------------------

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.settings = QSettings("GalaktykaTools", APP_NAME)
        self.settings.remove("folder")  # папка всегда по умолчанию — рядом с исходником
        self.files = []
        self.worker = None
        self.setWindowIcon(make_app_icon())
        self.setWindowTitle(f"{APP_NAME} — формирование печатных форм .xls")
        self.setMinimumSize(700, 540)
        self.resize(860, 700)

        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(28, 22, 28, 20)
        root.setSpacing(14)

        # Заголовок
        header = QHBoxLayout()
        title_box = QVBoxLayout()
        title_row = QHBoxLayout()
        title_row.setSpacing(8)
        title = QLabel(APP_NAME)
        title.setObjectName("Title")
        version = QLabel(f"v{APP_VERSION}")
        version.setObjectName("Version")
        version.setToolTip(f"Версия приложения: {APP_VERSION}")
        title_row.addWidget(title)
        title_row.addWidget(version)
        title_row.addStretch(1)
        title_box.addLayout(title_row)
        subtitle = QLabel("Отчет о продукции, УПД и расход материалов → файлы для загрузки в 1С")
        subtitle.setObjectName("Subtitle")
        title_box.addWidget(subtitle)
        header.addLayout(title_box, 1)
        self.theme_btn = QToolButton()
        self.theme_btn.setObjectName("Ghost")
        self.theme_btn.setText("Тема")
        self.theme_btn.setToolTip("Переключить светлую / тёмную тему")
        self.theme_btn.setCursor(Qt.PointingHandCursor)
        self.theme_btn.clicked.connect(self.toggle_theme)
        header.addWidget(self.theme_btn)
        root.addLayout(header)

        # Карточки (без прокрутки: содержимое сжимается под размер окна)
        body_lay = root
        body_lay.setSpacing(14)

        # Карточка 1: файлы
        card_files = QFrame()
        card_files.setObjectName("Card")
        files_lay = QVBoxLayout(card_files)
        files_lay.setContentsMargins(18, 16, 18, 16)
        files_lay.setSpacing(10)
        lbl = QLabel("Файлы документов")
        lbl.setObjectName("CardTitle")
        files_lay.addWidget(lbl)

        self.drop = DropZone()
        self.drop.files_dropped.connect(self.add_files)
        self.drop.browse_requested.connect(self.browse_files)
        files_lay.addWidget(self.drop)

        self.chips_box = QVBoxLayout()
        self.chips_box.setSpacing(6)
        files_lay.addLayout(self.chips_box)
        self.files_hint = QLabel("")
        self.files_hint.setObjectName("Hint")
        self.files_hint.setWordWrap(True)
        files_lay.addWidget(self.files_hint)
        body_lay.addWidget(card_files)

        # Карточка 2: параметры
        card_opt = QFrame()
        card_opt.setObjectName("Card")
        opt_lay = QVBoxLayout(card_opt)
        opt_lay.setContentsMargins(18, 16, 18, 16)
        opt_lay.setSpacing(12)
        lbl2 = QLabel("Параметры")
        lbl2.setObjectName("CardTitle")
        opt_lay.addWidget(lbl2)

        fields_row = QHBoxLayout()
        fields_row.setSpacing(12)

        acc_box = QVBoxLayout()
        acc_lbl = QLabel("Счет учета (Продукты)")
        acc_lbl.setObjectName("Hint")
        self.account_edit = QLineEdit(self.settings.value("account", DEFAULT_ACCOUNT))
        self.account_edit.setFixedWidth(130)
        self.account_edit.setToolTip(
            "Значение колонки «Счет учета» в файле «Продукты» (отчет о продукции)")
        acc_box.addWidget(acc_lbl)
        acc_box.addWidget(self.account_edit)
        fields_row.addLayout(acc_box)

        expense_acc_box = QVBoxLayout()
        expense_acc_lbl = QLabel("Счет учета (Расход материалов)")
        expense_acc_lbl.setObjectName("Hint")
        self.expense_account_edit = QLineEdit(
            self.settings.value("expense_account", DEFAULT_EXPENSE_ACCOUNT))
        self.expense_account_edit.setFixedWidth(130)
        self.expense_account_edit.setToolTip(
            "Значение колонки «Счет учета» в файле «Расход материалов» "
            "(акт на списание / М-29)")
        expense_acc_box.addWidget(expense_acc_lbl)
        expense_acc_box.addWidget(self.expense_account_edit)
        fields_row.addLayout(expense_acc_box)

        vat_box = QVBoxLayout()
        vat_lbl = QLabel("Счет НДС (Услуги)")
        vat_lbl.setObjectName("Hint")
        self.vat_edit = QLineEdit(self.settings.value("vat_account", DEFAULT_VAT_ACCOUNT))
        self.vat_edit.setFixedWidth(130)
        self.vat_edit.setToolTip(
            "Значение колонки «Счет НДС» в файле «Услуги» (загрузка из УПД)")
        vat_box.addWidget(vat_lbl)
        vat_box.addWidget(self.vat_edit)
        fields_row.addLayout(vat_box)

        country_box = QVBoxLayout()
        country_lbl = QLabel("Страна происхождения")
        country_lbl.setObjectName("Hint")
        self.country_edit = QLineEdit(self.settings.value("country", DEFAULT_COUNTRY))
        self.country_edit.setFixedWidth(150)
        self.country_edit.setToolTip(
            "Значение колонки «Страна происхождения» в файле «Расход материалов»")
        country_box.addWidget(country_lbl)
        country_box.addWidget(self.country_edit)
        fields_row.addLayout(country_box)
        fields_row.addStretch(1)
        opt_lay.addLayout(fields_row)

        dir_lbl = QLabel("Папка для сохранения")
        dir_lbl.setObjectName("Hint")
        dir_row = QHBoxLayout()
        self.folder_edit = QLineEdit("")
        self.folder_edit.setPlaceholderText("по умолчанию — рядом с исходным файлом")
        self.folder_edit.setToolTip(
            "Если поле пустое, файлы сохраняются в папку исходного файла")
        browse = QPushButton("Обзор…")
        browse.setObjectName("Secondary")
        browse.setCursor(Qt.PointingHandCursor)
        browse.clicked.connect(self.browse_folder)
        dir_row.addWidget(self.folder_edit, 1)
        dir_row.addWidget(browse)
        opt_lay.addWidget(dir_lbl)
        opt_lay.addLayout(dir_row)
        body_lay.addWidget(card_opt)

        # Кнопка формирования
        self.run_btn = QPushButton("Сформировать печатные формы")
        self.run_btn.setObjectName("Primary")
        self.run_btn.setCursor(Qt.PointingHandCursor)
        self.run_btn.setEnabled(False)
        self.run_btn.clicked.connect(self.run)
        root.addWidget(self.run_btn)

        # Карточка 3: результаты
        card_res = QFrame()
        card_res.setObjectName("Card")
        res_lay = QVBoxLayout(card_res)
        res_lay.setContentsMargins(18, 16, 18, 16)
        res_lay.setSpacing(8)
        lbl3 = QLabel("Результат")
        lbl3.setObjectName("CardTitle")
        res_lay.addWidget(lbl3)
        self.results_box = QVBoxLayout()
        self.results_box.setSpacing(6)
        res_lay.addLayout(self.results_box)
        self.results_hint = QLabel("Здесь появятся созданные файлы")
        self.results_hint.setObjectName("Hint")
        res_lay.addWidget(self.results_hint)
        self.results_card = card_res
        card_res.setVisible(False)
        body_lay.addWidget(card_res)
        body_lay.addStretch(1)

        self.apply_theme()
        self._sync_state()

    # --- Тема -------------------------------------------------------------------

    def apply_theme(self):
        theme = self.settings.value("theme", "dark")
        self.tokens = DARK if theme == "dark" else LIGHT
        self.theme_btn.setText("Тема: тёмная" if theme == "dark" else "Тема: светлая")
        app = QApplication.instance()
        app.setStyleSheet(build_qss(self.tokens))

    def toggle_theme(self):
        theme = self.settings.value("theme", "dark")
        self.settings.setValue("theme", "light" if theme == "dark" else "dark")
        self.apply_theme()

    # --- Файлы ---------------------------------------------------------------------

    def add_files(self, paths):
        for p in paths:
            p = os.path.normpath(p)
            if not os.path.isfile(p):
                continue
            if os.path.splitext(p)[1].lower() not in EXTENSIONS:
                continue
            if p not in self.files:
                self.files.append(p)
                chip = FileChip(p)
                chip.removed.connect(self.remove_chip)
                self.chips_box.addWidget(chip)
        self._sync_state()

    def remove_chip(self, chip):
        if chip.path in self.files:
            self.files.remove(chip.path)
        self.chips_box.removeWidget(chip)
        chip.deleteLater()
        self._sync_state()

    def browse_files(self):
        start = self.settings.value("folder", "") or os.path.expanduser("~")
        files, _ = QFileDialog.getOpenFileNames(
            self, "Выберите файлы документов", start,
            "Документы (*.xls *.xlsx *.xlsm *.pdf);;Все файлы (*.*)",
        )
        if files:
            self.add_files(files)

    def browse_folder(self):
        start = self.folder_edit.text().strip()
        if not start and self.files:
            start = os.path.dirname(self.files[0])
        if not start:
            start = os.path.expanduser("~")
        folder = QFileDialog.getExistingDirectory(self, "Папка для сохранения", start)
        if folder:
            self.folder_edit.setText(folder)

    def _fit_to_content(self):
        """Минимум окна следует за содержимым (защита от наложений),
        при нехватке места окно автоматически подрастает."""
        QTimer.singleShot(0, self._apply_fit)

    def _apply_fit(self):
        # минимум окна = комфортный размер содержимого: сжать ниже нельзя,
        # поэтому тексты никогда не наезжают друг на друга и прокрутки не нужны
        screen = QApplication.primaryScreen().availableGeometry()
        hint = self.sizeHint()
        min_w = min(hint.width(), max(700, screen.width() - 80))
        min_h = min(hint.height() + 10, max(540, screen.height() - 80))
        self.setMinimumSize(min_w, min_h)
        if self.height() < min_h or self.width() < min_w:
            self.resize(max(self.width(), min_w), max(self.height(), min_h))

    def _sync_state(self):
        self.run_btn.setEnabled(bool(self.files) and self.worker is None)
        n = len(self.files)
        self.drop.set_texts(n)
        if n:
            total = sum(os.path.getsize(p) for p in self.files) // 1024
            self.files_hint.setText(f"Выбрано файлов: {n} · всего {total} КБ")
        else:
            self.files_hint.setText("Можно выбрать несколько файлов — для каждого будет создана своя печатная форма.")
        self._fit_to_content()

    # --- Формирование ----------------------------------------------------------------

    def _clear_results(self):
        while self.results_box.count():
            item = self.results_box.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.deleteLater()

    def run(self):
        if not self.files:
            return
        folder = self.folder_edit.text().strip() or None
        if folder and not os.path.isdir(folder):
            self.results_card.setVisible(True)
            self._clear_results()
            self._show_error_row(None, f"Папка не существует: {folder}")
            return
        self.settings.setValue("account", self.account_edit.text().strip())
        self.settings.setValue("expense_account", self.expense_account_edit.text().strip())
        self.settings.setValue("vat_account", self.vat_edit.text().strip())
        self.settings.setValue("country", self.country_edit.text().strip())

        self._clear_results()
        self.results_card.setVisible(True)
        self.results_hint.setText("Формирование…")
        self.run_btn.setEnabled(False)
        self.run_btn.setText("Формирование…")

        account = self.account_edit.text().strip() or DEFAULT_ACCOUNT
        expense_account = (self.expense_account_edit.text().strip()
                           or DEFAULT_EXPENSE_ACCOUNT)
        vat_account = self.vat_edit.text().strip() or DEFAULT_VAT_ACCOUNT
        country = self.country_edit.text().strip() or DEFAULT_COUNTRY
        self.worker = Worker(list(self.files), account, folder, vat_account,
                             country, expense_account)
        self.worker.file_done.connect(self._on_file_done)
        self.worker.file_failed.connect(self._show_error_row)
        self.worker.all_done.connect(self._on_all_done)
        self.worker.start()

    def _on_file_done(self, src, out, total_qty):
        row = QFrame()
        row.setObjectName("ResultRow")
        r = QHBoxLayout(row)
        r.setContentsMargins(0, 0, 0, 0)
        r.setSpacing(8)
        ok = QLabel("✓")
        ok.setObjectName("OkText")
        ok.setFixedWidth(16)
        qty = int(total_qty) if float(total_qty) == int(total_qty) else total_qty
        if is_services_path(out) or is_expense_path(out):  # УПД/акт → один файл
            text = QLabel(f"{os.path.basename(src)}  →  {os.path.basename(out)} · всего {qty} шт")
            text.setToolTip(out)
        else:
            text = QLabel(f"{os.path.basename(src)}  →  {os.path.basename(out)} · всего {qty} шт"
                          f" · + 2 файла для 1С")
            text.setToolTip(f"{out}\n{materials_load_path_for(out)}")
        text.setWordWrap(True)
        open_btn = QToolButton()
        open_btn.setObjectName("Link")
        open_btn.setText("Открыть")
        open_btn.setCursor(Qt.PointingHandCursor)
        open_btn.clicked.connect(lambda: self._open(out))
        r.addWidget(ok)
        r.addWidget(text, 1)
        r.addWidget(open_btn)
        self.results_box.addWidget(row)
        self._fit_to_content()

    def _show_error_row(self, src, message):
        row = QFrame()
        row.setObjectName("ResultRow")
        r = QHBoxLayout(row)
        r.setContentsMargins(0, 0, 0, 0)
        err = QLabel("✕")
        err.setObjectName("ErrText")
        name = os.path.basename(src) if src else "Ошибка"
        text = QLabel(f"{name}: {message}")
        text.setObjectName("ErrText")
        text.setWordWrap(True)
        r.addWidget(err)
        r.addWidget(text, 1)
        self.results_box.addWidget(row)
        self._fit_to_content()

    def _on_all_done(self, ok, total):
        self.results_hint.setText(f"Готово: {ok} из {total}." if ok else "Не удалось сформировать ни одной формы.")
        self.run_btn.setText("Сформировать печатные формы")
        self.run_btn.setEnabled(True)
        self.worker = None
        self._sync_state()

    def _open(self, path):
        if os.path.isfile(path):
            os.startfile(path)  # noqa: S606 — стандартный способ открыть файл в Windows

    def closeEvent(self, event):
        self.settings.setValue("geometry", self.saveGeometry())
        if self.worker is not None and self.worker.isRunning():
            self.worker.wait(3000)
        super().closeEvent(event)


def main():
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(APP_VERSION)
    window = MainWindow()
    geometry = QSettings("GalaktykaTools", APP_NAME).value("geometry")
    if geometry:
        window.restoreGeometry(geometry)
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
