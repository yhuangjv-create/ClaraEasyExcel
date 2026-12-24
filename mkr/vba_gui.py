"""VBA setup + preview screens.

Kept in a separate module so the formula screens stay untouched.  The shared
palette lives in mkr.gui, imported lazily to avoid a circular import.
"""
from __future__ import annotations

import json
import re
from pathlib import Path

from PySide6.QtCore import QEvent, QMimeData, QPoint, QRect, QSize, Qt, QTimer, Signal
from PySide6.QtGui import (
    QColor,
    QFont,
    QGuiApplication,
    QPainter,
    QPen,
    QStandardItem,
    QStandardItemModel,
)
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLayout,
    QLineEdit,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QStyle,
    QStyledItemDelegate,
    QStyleOptionViewItem,
    QVBoxLayout,
    QWidget,
)

from mkr import __version__
from mkr.config import Config
from mkr.examples import get_example, has_example, preview_example, save_example
from mkr.i18n import tr
from mkr.vba import get_template

try:
    import win32gui as _win32gui
except Exception:  # pragma: no cover - non-Windows fallback
    _win32gui = None


class _ComboItemDelegate(QStyledItemDelegate):
    """Give popup rows their real (padded) height.

    The stylesheet pads ``QComboBox QAbstractItemView::item`` (20px min-height
    plus 5px vertical padding), but Qt's ``sizeHintForRow`` may ignore that
    padding, so the native popup sizes itself short and clips the last row.
    ``_POPUP_ROW_MIN`` mirrors that stylesheet rule; reporting it here makes
    the popup tall enough for every row.
    """

    _POPUP_ROW_MIN = 30  # 20px min-height + 5px padding top and bottom

    def sizeHint(self, option, index):
        size = super().sizeHint(option, index)
        height = max(size.height(), option.fontMetrics.height() + 10, self._POPUP_ROW_MIN)
        return QSize(size.width(), height)


class _WidePopupComboBox(QComboBox):
    """Popup auto-expands so every item is fully visible without scrolling."""

    _MAX_VISIBLE_ROWS = 10
    _EXTRA_WIDTH = 0  # room for a leading tick box in subclasses

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.setMaxVisibleItems(self._MAX_VISIBLE_ROWS)
        self.setItemDelegate(_ComboItemDelegate(self))

    def showPopup(self):
        super().showPopup()
        view = self.view()
        if view is None:
            return
        fm = self.fontMetrics()
        widest = self.width()
        for i in range(self.count()):
            widest = max(widest, fm.horizontalAdvance(self.itemText(i)))
        view.setMinimumWidth(widest + 56 + self._EXTRA_WIDTH)
        container = view.window()
        if container is not view:
            # The native popup frame paints a light band around the list; make
            # it use the popup's own background so the edges blend in.
            bg = view.palette().base().color().name()
            container.setStyleSheet(f"background: {bg};")
            self._fit_popup(view, container)

    def _fit_popup(self, view, container) -> None:
        """Make the popup tall enough to show every row — no scrollbar.

        Qt sizes the popup from ``sizeHintForRow``, which is unreliable with a
        styled item view; grow it explicitly (shrinking only if the window
        would leave the screen).
        """
        rows = min(self.count(), self._MAX_VISIBLE_ROWS)
        if rows <= 0:
            return
        row_h = view.sizeHintForRow(0)
        if row_h <= 0:
            return
        # The view's own frame/padding and the native popup frame both consume
        # vertical space that is not part of the rows.
        extra = (view.height() - view.viewport().height()) + max(
            0, container.height() - view.height()
        )
        wanted = row_h * rows + extra
        geo = container.geometry()
        if geo.height() >= wanted:
            return
        screen = container.screen() or QGuiApplication.primaryScreen()
        avail = screen.availableGeometry() if screen is not None else None
        if avail is not None:
            if geo.top() + wanted - 1 > avail.bottom():
                top = geo.bottom() - wanted + 1
                if top >= avail.top():
                    geo.moveTop(top)
                else:
                    wanted = avail.bottom() - geo.top() + 1
        geo.setHeight(wanted)
        container.setGeometry(geo)


class _CheckItemDelegate(_ComboItemDelegate):
    """Popup row that starts with a tick box, followed by a long label."""

    _BOX = 14
    _INDENT = 30

    def paint(self, painter, option, index):
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        opt.text = ""
        widget = opt.widget
        style = widget.style() if widget is not None else QApplication.style()
        style.drawControl(QStyle.CE_ItemViewItem, opt, painter, widget)

        checked = index.data(Qt.CheckStateRole) == Qt.Checked
        ui = _ui()
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing, True)
        box = QRect(
            opt.rect.left() + 8,
            opt.rect.center().y() - self._BOX // 2,
            self._BOX,
            self._BOX,
        )
        if checked:
            painter.setPen(QPen(QColor(ui._ACCENT_HOVER), 1))
            painter.setBrush(QColor(ui._ACCENT_HOVER))
            painter.drawRoundedRect(box, 3, 3)
            painter.setPen(QPen(QColor(ui._TEXT), 2))
            painter.drawLine(
                box.left() + 3, box.center().y(), box.center().x(), box.bottom() - 3
            )
            painter.drawLine(
                box.center().x(), box.bottom() - 3, box.right() - 3, box.top() + 4
            )
        else:
            painter.setPen(QPen(QColor(ui._TEXT_DIM), 1))
            painter.setBrush(Qt.NoBrush)
            painter.drawRoundedRect(box, 3, 3)
        painter.setPen(QPen(QColor(opt.palette.text().color()), 1))
        text_rect = opt.rect.adjusted(self._INDENT, 0, -6, 0)
        painter.drawText(
            text_rect,
            Qt.AlignVCenter | Qt.AlignLeft,
            str(index.data(Qt.DisplayRole) or ""),
        )
        painter.restore()


class _ChoiceRadios(QWidget):
    """Choice rendered as one radio per line, with a big coloured dot.

    Used for two-option choices and for any template that asks for `radios`,
    so every wording stays visible instead of hiding inside a dropdown.
    """

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        column = QVBoxLayout(self)
        column.setContentsMargins(2, 0, 0, 0)
        column.setSpacing(2)
        self._buttons: list[tuple[str, QRadioButton]] = []
        self._row = column
        self.setStyleSheet(_ui().Style.RADIO)

    def add_item(self, value: str, text: str) -> None:
        button = QRadioButton(text)
        button.setCursor(Qt.PointingHandCursor)
        if not self._buttons:
            button.setChecked(True)
        self._row.addWidget(button)
        self._buttons.append((value, button))

    def showEvent(self, event):
        super().showEvent(event)
        # Re-applied on show so a theme rebuild is picked up.
        self.setStyleSheet(_ui().Style.RADIO)

    def value(self) -> str:
        for value, button in self._buttons:
            if button.isChecked():
                return value
        return ""

    def set_value(self, value: str) -> None:
        for item_value, button in self._buttons:
            button.setChecked(item_value == value)


class _MultiCheckComboBox(_WidePopupComboBox):
    """Dropdown where every row can be ticked — several options in one field."""

    _EXTRA_WIDTH = 34

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self._model = QStandardItemModel(self)
        self.setModel(self._model)
        self.setEditable(True)
        self.setInsertPolicy(QComboBox.NoInsert)
        line = self.lineEdit()
        line.setReadOnly(True)
        line.installEventFilter(self)
        self.view().viewport().installEventFilter(self)
        self.setItemDelegate(_CheckItemDelegate(self))

    def add_check_item(self, value: str, text: str) -> None:
        item = QStandardItem(text)
        item.setData(value, Qt.UserRole)
        item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsUserCheckable)
        item.setData(Qt.Unchecked, Qt.CheckStateRole)
        self._model.appendRow(item)

    def set_checked(self, values) -> None:
        if isinstance(values, str):
            chosen = {part.strip() for part in values.split(",") if part.strip()}
        else:
            chosen = set(values)
        for row in range(self._model.rowCount()):
            item = self._model.item(row)
            state = Qt.Checked if item.data(Qt.UserRole) in chosen else Qt.Unchecked
            item.setCheckState(state)
        self._refresh_text()

    def checked_values(self) -> list[str]:
        return [
            str(self._model.item(row).data(Qt.UserRole))
            for row in range(self._model.rowCount())
            if self._model.item(row).checkState() == Qt.Checked
        ]

    def _toggle(self, index) -> None:
        item = self._model.itemFromIndex(index)
        if item is None:
            return
        state = Qt.Unchecked if item.checkState() == Qt.Checked else Qt.Checked
        item.setCheckState(state)
        self._refresh_text()

    def eventFilter(self, obj, event):
        if obj is self.lineEdit() and event.type() == QEvent.MouseButtonPress:
            if self.view().isVisible():
                super().hidePopup()
            else:
                self.showPopup()
            return True
        view = self.view()
        if obj is view.viewport():
            # Fast clicks arrive as MouseButtonDblClick, so both types toggle.
            if event.type() in (QEvent.MouseButtonPress, QEvent.MouseButtonDblClick):
                if event.button() == Qt.LeftButton:
                    # Handle the click on the row here; Qt's own item view
                    # ignores hits on the tick-box area.
                    index = view.indexAt(event.position().toPoint())
                    if index.isValid():
                        self._toggle(index)
                return True
            if event.type() == QEvent.MouseButtonRelease:
                return True  # keep the popup open after ticking a row
        return super().eventFilter(obj, event)

    def _refresh_text(self) -> None:
        count = len(self.checked_values())
        if count == 0:
            text = "未选择" if Config.get().lang == "zh" else "Nothing selected"
        elif Config.get().lang == "zh":
            text = f"已选 {count} 项"
        else:
            text = f"{count} selected"
        self.lineEdit().setText(text)


def _excel_is_foreground() -> bool:
    """True while the user is working inside an Excel window."""
    if _win32gui is None:
        return False
    try:
        return _win32gui.GetClassName(_win32gui.GetForegroundWindow()) == "XLMAIN"
    except Exception:
        return False


def _first_cell(address: str) -> str:
    """'A1:D200' → 'A1'; 'J:J' → '' (no single cell in a whole-column pick)."""
    head = str(address or "").replace("$", "").split(":")[0]
    return head if any(ch.isdigit() for ch in head) else ""


def _column_letter(address: str) -> str:
    """'J5' / 'A1:D200' / 'J:J' / 'Sheet1!J5' → 'J'."""
    head = str(address or "").rsplit("!", 1)[-1].replace("$", "").split(":")[0]
    return "".join(ch for ch in head if ch.isalpha()).upper()


def _column_number(letters: str) -> int:
    number = 0
    for ch in letters:
        number = number * 26 + (ord(ch) - 64)
    return number


def _column_name(number: int) -> str:
    name = ""
    while number > 0:
        number, remainder = divmod(number - 1, 26)
        name = chr(65 + remainder) + name
    return name


def _column_letters(address: str) -> str:
    """'J:J' / 'J5' / 'B:D' / 'J5:K40' → 'J' / 'J' / 'B,C,D' / 'J,K'."""
    parts = str(address or "").replace("$", "").split(":")
    first = _column_letter(parts[0])
    if not first:
        return ""
    last = _column_letter(parts[1]) if len(parts) > 1 else first
    if not last:
        last = first
    start = _column_number(first)
    end = _column_number(last)
    if start > end:
        start, end = end, start
    if end - start > 49:
        return ""
    return ",".join(_column_name(index) for index in range(start, end + 1))


# Sheet-name boxes that describe the source sheet: when left blank they show
# the active worksheet (and its workbook) as a placeholder.  Templates whose
# sheets live in other files (the A/B reconciliation files) are deliberately
# not listed: with two workbooks open there is no telling which one is meant.
_SHEET_ARG_KEYS = ("sheet",)

# Boxes that describe an area/column in Excel.  A fresh selection in Excel is
# written into the first empty one of these, without the user clicking the box
# first.  Order matters: it decides which box a selection goes to.
_AUTO_PICK_KEYS = (
    "range",
    "tier_range",
    "point_range",
    "item_range",
    "key_columns",
    "group_columns",
    "value_column",
    "result_column",
    "column",
    "key_column",
    "key_a",
    "key_b",
    "value_a",
    "value_b",
)



_EXCEL_SUFFIXES = (".xlsx", ".xlsm", ".xlsb", ".xls")


def _dropped_excel_path(mime: QMimeData) -> str:
    """First Excel file path carried by a drag, or "" when there is none."""
    if mime is None or not mime.hasUrls():
        return ""
    for url in mime.urls():
        path = url.toLocalFile()
        if path and Path(path).suffix.lower() in _EXCEL_SUFFIXES:
            return path
    return ""


class _ExcelFileLineEdit(QLineEdit):
    """Path box that accepts an Excel file dragged in from Explorer."""

    fileDropped = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)

    def dragEnterEvent(self, event) -> None:
        if _dropped_excel_path(event.mimeData()):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event) -> None:
        if _dropped_excel_path(event.mimeData()):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event) -> None:
        path = _dropped_excel_path(event.mimeData())
        if not path:
            # Never paste a dropped file's URL text over the path already set.
            event.ignore()
            return
        # Qt hands over forward slashes on Windows; show the native form.
        text = str(Path(path))
        self.setText(text)
        self.setCursorPosition(len(text))
        self.setFocus()
        self.fileDropped.emit()
        event.acceptProposedAction()


def _sheet_placeholder(lang: str, sheet: str, workbook: str) -> str:
    if not sheet:
        return ""
    key = "vba_current_sheet_wb" if workbook else "vba_current_sheet"
    return tr(key, lang=lang, sheet=sheet, workbook=workbook)


def _first_number(text: str) -> int:
    match = re.search(r"\d+", text or "")
    if not match:
        return 0
    try:
        return int(match.group(0))
    except ValueError:
        return 0


def _keep_nth_text(lang: str, occurrence: str) -> str:
    number = _first_number(occurrence) or 2
    if lang == "zh":
        return f"保留第 {number} 次出现的结果"
    return f"Keep occurrence {number}"


def _split_keep_choice(text: str) -> tuple[str, str]:
    """Editable keep choice text → ("first"/"last"/"nth", occurrence)."""
    number = _first_number(text)
    if number > 0:
        return "nth", str(number)
    if "last" in text.lower() or "最后" in text:
        return "last", "1"
    return "first", "1"


class _KeepChoiceDelegate(_ComboItemDelegate):
    """Draw the Nth-occurrence number as a small editable token."""

    ACCENT = "#1a73e8"

    def paint(self, painter, option, index) -> None:
        text = str(index.data(Qt.DisplayRole) or "")
        match = re.search(r"\d+", text)
        if not match:
            super().paint(painter, option, index)
            return

        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        opt.text = ""
        style = opt.widget.style() if opt.widget is not None else QApplication.style()
        style.drawControl(QStyle.CE_ItemViewItem, opt, painter, opt.widget)

        painter.save()
        painter.setFont(opt.font)
        metrics = painter.fontMetrics()
        left_text = text[: match.start()]
        number = match.group(0)
        right_text = text[match.end():]
        left_w = metrics.horizontalAdvance(left_text)
        number_w = metrics.horizontalAdvance(number)
        right_w = metrics.horizontalAdvance(right_text)
        gap = 4
        pill_w = number_w + 12
        total = left_w + gap + pill_w + gap + right_w
        rect = option.rect
        if total > rect.width() - 12:
            painter.restore()
            super().paint(painter, option, index)
            return

        selected = bool(option.state & QStyle.State_Selected)
        text_color = (
            option.palette.highlightedText().color()
            if selected
            else opt.palette.text().color()
        )
        x = rect.left() + 6

        painter.setPen(text_color)
        painter.drawText(
            QRect(x, rect.top(), left_w, rect.height()),
            Qt.AlignVCenter | Qt.AlignLeft,
            left_text,
        )
        x += left_w + gap
        pill = QRect(x, rect.top() + 4, pill_w, rect.height() - 8)
        painter.setPen(QPen(QColor(self.ACCENT), 1))
        painter.setBrush(QColor(26, 115, 232, 30))
        painter.drawRoundedRect(pill, 4, 4)
        painter.setPen(QColor(self.ACCENT))
        painter.drawText(pill, Qt.AlignCenter, number)
        x += pill_w + gap
        painter.setPen(text_color)
        painter.drawText(
            QRect(x, rect.top(), right_w + 2, rect.height()),
            Qt.AlignVCenter | Qt.AlignLeft,
            right_text,
        )
        painter.restore()



def _ui():
    from mkr import gui as gui_module

    return gui_module


class FlowLayout(QLayout):
    """Lay widgets left-to-right and move them to a new line when full.

    Each button keeps its full label on one line; when the row is too narrow
    the buttons themselves wrap onto the next line instead of squeezing the
    text into a vertical strip of single characters.
    """

    def __init__(self, parent=None, spacing: int = 4) -> None:
        super().__init__(parent)
        self._items: list = []
        self._spacing = spacing
        self.setContentsMargins(0, 0, 0, 0)

    def addItem(self, item) -> None:  # noqa: N802 - Qt override
        self._items.append(item)

    def count(self) -> int:
        return len(self._items)

    def itemAt(self, index: int):  # noqa: N802 - Qt override
        if 0 <= index < len(self._items):
            return self._items[index]
        return None

    def takeAt(self, index: int):  # noqa: N802 - Qt override
        if 0 <= index < len(self._items):
            return self._items.pop(index)
        return None

    def expandingDirections(self):  # noqa: N802 - Qt override
        return Qt.Orientation(0)

    def hasHeightForWidth(self) -> bool:  # noqa: N802 - Qt override
        return True

    def heightForWidth(self, width: int) -> int:  # noqa: N802 - Qt override
        return self._do_layout(QRect(0, 0, width, 0), test_only=True)

    def setGeometry(self, rect: QRect) -> None:  # noqa: N802 - Qt override
        super().setGeometry(rect)
        self._do_layout(rect, test_only=False)

    def sizeHint(self):  # noqa: N802 - Qt override
        return self.minimumSize()

    def minimumSize(self):  # noqa: N802 - Qt override
        size = QSize()
        for item in self._items:
            size = size.expandedTo(item.minimumSize())
        margins = self.contentsMargins()
        return QSize(
            size.width() + margins.left() + margins.right(),
            size.height() + margins.top() + margins.bottom(),
        )

    def _do_layout(self, rect: QRect, *, test_only: bool) -> int:
        margins = self.contentsMargins()
        effective = rect.adjusted(
            margins.left(), margins.top(), -margins.right(), -margins.bottom()
        )
        x = effective.x()
        y = effective.y()
        line_height = 0
        for item in self._items:
            widget = item.widget()
            if widget is not None and widget.isHidden():
                continue
            hint = item.sizeHint()
            next_x = x + hint.width() + self._spacing
            if next_x - self._spacing > effective.right() + 1 and line_height > 0:
                x = effective.x()
                y += line_height + self._spacing
                next_x = x + hint.width() + self._spacing
                line_height = 0
            if not test_only:
                item.setGeometry(QRect(QPoint(x, y), hint))
            x = next_x
            line_height = max(line_height, hint.height())
        return y + line_height - rect.y() + margins.bottom()


class VbaSetupScreen(QWidget):
    generated = Signal()
    cancelled = Signal()
    # Same actions as the last screen, so a filled-in form can run right away.
    run_requested = Signal()
    undo_requested = Signal()

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.template = None
        self._fields: dict[str, QWidget] = {}
        # Live "click a cell in Excel → fill the focused box" helper.
        self._pick_key: str | None = None
        self._pick_last_ref = ""
        self._pick_filled = False
        # Values we auto-detected from Excel, per field: a selection may refresh
        # a box only while it still holds what we wrote (manual typing wins).
        self._auto_values: dict[str, str] = {}
        self._auto_pick_index = 0
        # Source-file boxes the user has typed into: once edited, we stop
        # overwriting them with the live frontmost workbook.
        self._source_user_edited: set[str] = set()
        self._template_name = ""
        # Values to prefill once instead of the built-in defaults (used when
        # restoring the last session); consumed by _rebuild_form().
        self._pending_values: dict[str, str] = {}
        self._pick_timer = QTimer(self)
        self._pick_timer.setInterval(300)
        self._pick_timer.timeout.connect(self._poll_excel_pick)
        app = QApplication.instance()
        if app is not None:
            app.focusChanged.connect(self._on_focus_changed)
        self._build_ui()

    def _build_ui(self) -> None:
        style = _ui().Style
        v = QVBoxLayout(self)
        v.setContentsMargins(10, 6, 10, 7)
        v.setSpacing(5)

        self.title = QLabel()
        self.title.setStyleSheet(style.LABEL_TITLE)
        self.title.setWordWrap(True)
        v.addWidget(self.title)

        self.desc = QLabel()
        self.desc.setStyleSheet(style.LABEL)
        self.desc.setWordWrap(True)
        v.addWidget(self.desc)

        self.hint = QLabel()
        self.hint.setStyleSheet(style.LABEL_TIP)
        self.hint.setWordWrap(True)
        v.addWidget(self.hint)

        # Settings files: only shown for templates that support them.
        self.config_row = QWidget()
        config_layout = QHBoxLayout(self.config_row)
        config_layout.setContentsMargins(0, 0, 0, 0)
        config_layout.setSpacing(6)
        self.btn_config_import = QPushButton()
        self.btn_config_import.setStyleSheet(style.BTN_GHOST)
        self.btn_config_import.clicked.connect(self._import_config)
        self.btn_config_export = QPushButton()
        self.btn_config_export.setStyleSheet(style.BTN_GHOST)
        self.btn_config_export.clicked.connect(self._export_config)
        config_layout.addWidget(self.btn_config_import)
        config_layout.addWidget(self.btn_config_export)
        config_layout.addStretch(1)
        self.config_row.setVisible(False)
        v.addWidget(self.config_row)

        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.scroll.setStyleSheet("QScrollArea { background: transparent; border: none; }")
        self.form_host = QWidget()
        self.form_layout = QVBoxLayout(self.form_host)
        self.form_layout.setContentsMargins(0, 2, 0, 2)
        self.form_layout.setSpacing(6)
        self.scroll.setWidget(self.form_host)
        v.addWidget(self.scroll, stretch=1)

        self.error = QLabel()
        self.error.setStyleSheet(style.LABEL_WARN)
        self.error.setWordWrap(True)
        v.addWidget(self.error)

        self.note = QLabel()
        self.note.setStyleSheet(style.LABEL)
        self.note.setWordWrap(True)
        self.note.setVisible(False)
        v.addWidget(self.note)

        bottom = QHBoxLayout()
        self.btn_cancel = QPushButton()
        self.btn_cancel.setStyleSheet(style.BTN_GHOST)
        self.btn_cancel.clicked.connect(self.cancelled.emit)
        bottom.addWidget(self.btn_cancel)
        self.btn_example = QPushButton()
        self.btn_example.setStyleSheet(style.BTN_GHOST)
        self.btn_example.setVisible(False)
        self._example_menu = QMenu(self)
        self._act_example_preview = self._example_menu.addAction("")
        self._act_example_preview.triggered.connect(self._preview_example)
        self._act_example_download = self._example_menu.addAction("")
        self._act_example_download.triggered.connect(self._download_example)
        self.btn_example.setMenu(self._example_menu)
        bottom.addWidget(self.btn_example)
        bottom.addStretch(1)
        self.btn_generate = QPushButton()
        self.btn_generate.setStyleSheet(style.BTN)
        self.btn_generate.clicked.connect(self._on_generate)
        bottom.addWidget(self.btn_generate)
        v.addLayout(bottom)

        # Second row: 撤销运行 sits bottom-left, 直接运行 bottom-right.
        actions = QHBoxLayout()
        self.btn_undo_now = QPushButton()
        self.btn_undo_now.setStyleSheet(style.BTN_GHOST)
        self.btn_undo_now.clicked.connect(self.undo_requested.emit)
        self.btn_undo_now.setVisible(False)
        actions.addWidget(self.btn_undo_now)
        actions.addStretch(1)
        self.btn_run_now = QPushButton()
        self.btn_run_now.setStyleSheet(style.BTN_GHOST)
        self.btn_run_now.clicked.connect(self._on_run_now)
        actions.addWidget(self.btn_run_now)
        v.addLayout(actions)

    # ---------- lifecycle ----------
    def start(self, name: str, values: dict[str, str] | None = None) -> None:
        self.template = get_template(name)
        if name != self._template_name:
            self._auto_values = {}
            self._source_user_edited = set()
            self._template_name = name
        self._auto_pick_index = 0
        self.error.setText("")
        self.show_note("")
        self._pick_key = None
        self._pick_last_ref = ""
        # Restored session values (or {} for the normal, default-filled form).
        self._pending_values = dict(values or {})
        self.refresh_texts()

    def refresh_texts(self) -> None:
        lang = Config.get().lang
        self.hint.setText(tr("vba_setup_hint", lang=lang))
        self.btn_cancel.setText(tr("vba_cancel", lang=lang))
        self.btn_generate.setText(tr("vba_generate", lang=lang))
        self.btn_run_now.setText(tr("vba_run", lang=lang))
        self.btn_run_now.setToolTip(tr("vba_run_note", lang=lang))
        self.btn_undo_now.setText(tr("vba_undo", lang=lang))
        self.btn_config_import.setText(tr("vba_config_import", lang=lang))
        self.btn_config_export.setText(tr("vba_config_export", lang=lang))
        self.config_row.setVisible(bool(self.template and self.template.supports_config))
        self.btn_example.setText(tr("example_button", lang=lang))
        self._act_example_preview.setText(tr("example_preview", lang=lang))
        self._act_example_download.setText(tr("example_download", lang=lang))
        self._sync_example_menu()
        if self.template is None:
            self.title.setText("")
            self.desc.setText("")
            return
        self.title.setText(
            self.template.zh_title if lang == "zh" else self.template.en_title
        )
        self.desc.setText(
            self.template.zh_desc if lang == "zh" else self.template.en_desc
        )
        self._rebuild_form(lang)

    # ---------- bundled example ----------
    def _sync_example_menu(self) -> None:
        """Show the example button only for templates that ship a workbook."""
        key = self.template.name if self.template else ""
        example = get_example(key) if key else None
        self.btn_example.setVisible(example is not None and has_example(key))
        if example is None:
            return
        lang = Config.get().lang
        self.btn_example.setToolTip(example.zh_summary if lang == "zh" else example.en_summary)

    def _preview_example(self) -> None:
        lang = Config.get().lang
        try:
            preview_example(self.template.name)
        except OSError:
            self.error.setText(tr("example_missing", lang=lang))
        else:
            self.error.setText("")

    def _download_example(self) -> None:
        lang = Config.get().lang
        key = self.template.name if self.template else ""
        if not has_example(key):
            self.error.setText(tr("example_missing", lang=lang))
            return
        suggested = str(Path.home() / "Desktop" / f"{key} 示例.xlsx")
        path, _ = QFileDialog.getSaveFileName(
            self, tr("example_save_title", lang=lang), suggested, "Excel (*.xlsx)"
        )
        if not path:
            return
        try:
            target = save_example(key, path)
        except OSError:
            self.error.setText(tr("example_missing", lang=lang))
            return
        self.error.setText(tr("example_saved", lang=lang, path=str(target)))

    def _rebuild_form(self, lang: str) -> None:
        previous = self._pending_values or (self.values() if self._fields else {})
        self._pending_values = {}
        current_sheet, current_workbook = self._current_sheet_info()
        self._pick_key = None
        self._clear_form()
        self._fields = {}
        style = _ui().Style
        # Templates may declare side-by-side columns (A table | B table). At
        # most two fit across; extra columns wrap into rows below instead of
        # stretching the form wider than the window.
        columns = [column for column in self.template.form_columns if column]
        column_of: dict[str, QVBoxLayout] = {}
        if len(columns) >= 2:
            for start in range(0, len(columns), 2):
                row = QHBoxLayout()
                row.setSpacing(14)
                for keys in columns[start:start + 2]:
                    box = QVBoxLayout()
                    box.setSpacing(6)
                    row.addLayout(box, 1)
                    for key in keys:
                        column_of[key] = box
                self.form_layout.addLayout(row)
        for arg in self.template.args():
            layout = column_of.get(arg.key, self.form_layout)
            compact = arg.key in column_of
            label_text = arg.zh_label if lang == "zh" else arg.en_label
            if arg.required:
                label_text += " *"
            label = QLabel(label_text)
            label.setStyleSheet(style.LABEL_STEP)
            layout.addWidget(label)

            if arg.kind == "multi":
                widget = _MultiCheckComboBox()
                widget.setStyleSheet(style.INPUT)
                for value, zh_label, en_label in arg.choices:
                    widget.add_check_item(value, zh_label if lang == "zh" else en_label)
                widget.set_checked(previous.get(arg.key, arg.default))
            elif arg.kind == "choice" and (
                arg.radios or (len(arg.choices) == 2 and arg.key != "keep")
            ):
                # Radios keep every wording visible: two options are one click
                # away, and templates that ask for `radios` want the same for 3+.
                widget = _ChoiceRadios()
                for value, zh_label, en_label in arg.choices:
                    widget.add_item(value, zh_label if lang == "zh" else en_label)
                widget.set_value(previous.get(arg.key, arg.default))
            elif arg.kind == "choice":
                widget = _WidePopupComboBox()
                widget.setStyleSheet(style.INPUT)
                for value, zh_label, en_label in arg.choices:
                    widget.addItem(zh_label if lang == "zh" else en_label, value)
                if arg.key == "keep":
                    # The Nth occurrence is edited right inside the list item.
                    widget.setEditable(True)
                    widget.setInsertPolicy(QComboBox.NoInsert)
                    nth_index = widget.findData("nth")
                    nth_text = _keep_nth_text(lang, previous.get("occurrence", "2"))
                    widget.setItemText(nth_index, nth_text)
                    wanted = previous.get("keep") or arg.default or "first"
                    if wanted == "nth":
                        widget.setCurrentIndex(nth_index)
                        widget.setCurrentText(nth_text)
                    else:
                        widget.setCurrentIndex(max(0, widget.findData(wanted)))
                    widget.setToolTip(
                        "选中后数字会高亮，可直接输入，或按 ↑/↓ 调整"
                        if lang == "zh"
                        else "The number is highlighted after picking; type it or use ↑/↓"
                    )
                    widget.setItemDelegate(_KeepChoiceDelegate(widget))
                    line = widget.lineEdit()
                    if line is not None:
                        line.installEventFilter(self)
                    widget.currentIndexChanged.connect(
                        lambda _index, box=widget: self._select_keep_number(box)
                    )
                else:
                    index = widget.findData(previous.get(arg.key, arg.default))
                    widget.setCurrentIndex(max(0, index))
            else:
                if arg.role == "excel_file":
                    widget = _ExcelFileLineEdit()
                else:
                    widget = QLineEdit()
                widget.setStyleSheet(style.INPUT)
                widget.setText(previous.get(arg.key, arg.default))
                if arg.key in _SHEET_ARG_KEYS:
                    widget.setPlaceholderText(
                        _sheet_placeholder(lang, current_sheet, current_workbook)
                    )
                elif arg.role == "excel_file":
                    widget.setPlaceholderText(
                        "可将 Excel 文件拖到这里"
                        if lang == "zh"
                        else "Drag an Excel file here"
                    )
                if arg.key in self._pick_keys() and arg.key not in previous:
                    # A pristine default (e.g. column "A") may still be replaced
                    # by a live Excel selection; user-typed text may not.
                    self._auto_values[arg.key] = widget.text()
                if arg.role == "source_file" or arg.autofill_source:
                    # Track manual edits so the live frontmost workbook never
                    # clobbers a path the user typed (or cleared).
                    widget.textEdited.connect(
                        lambda _t, k=arg.key: self._source_user_edited.add(k)
                    )
                if arg.autofill_source and isinstance(widget, _ExcelFileLineEdit):
                    # A dropped path is a user choice as well: keep it.
                    widget.fileDropped.connect(
                        lambda k=arg.key: self._source_user_edited.add(k)
                    )
            layout.addWidget(widget)
            self._fields[arg.key] = widget

            hint_text = arg.zh_hint if lang == "zh" else arg.en_hint
            if hint_text:
                if compact:
                    # Half-width columns have no room for a hint line, so the
                    # same text becomes the tooltip instead.
                    label.setToolTip(hint_text)
                    widget.setToolTip(hint_text)
                else:
                    hint = QLabel(hint_text)
                    hint.setStyleSheet(style.LABEL_TIP)
                    hint.setWordWrap(True)
                    layout.addWidget(hint)

        self._refresh_source_file_defaults()
        self.form_layout.addStretch(1)

    def _clear_form(self) -> None:
        self._clear_layout(self.form_layout)

    @classmethod
    def _clear_layout(cls, layout) -> None:
        while layout.count():
            item = layout.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.deleteLater()
                continue
            child = item.layout()
            if child is not None:
                cls._clear_layout(child)

    def _select_keep_number(self, box: QComboBox) -> None:
        """Highlight just the N digits so the number reads as editable."""
        match = re.search(r"\d+", box.currentText())
        if not match:
            return
        line = box.lineEdit()
        if line is None:
            return
        line.setFocus()
        line.setSelection(match.start(), match.end() - match.start())

    def _bump_keep_number(self, box: QComboBox, delta: int) -> None:
        text = box.currentText()
        match = re.search(r"\d+", text)
        if not match:
            return
        number = max(1, min(9999, int(match.group(0)) + delta))
        box.setEditText(text[:match.start()] + str(number) + text[match.end():])
        self._select_keep_number(box)

    def eventFilter(self, obj, event) -> bool:
        keep_box = self._fields.get("keep") if self._fields else None
        if (
            isinstance(keep_box, QComboBox)
            and keep_box.isEditable()
            and obj is keep_box.lineEdit()
            and event.type() == QEvent.KeyPress
            and event.key() in (Qt.Key_Up, Qt.Key_Down)
        ):
            self._bump_keep_number(keep_box, 1 if event.key() == Qt.Key_Up else -1)
            return True
        return super().eventFilter(obj, event)

    def values(self) -> dict[str, str]:
        result: dict[str, str] = {}
        for key, widget in self._fields.items():
            if isinstance(widget, _MultiCheckComboBox):
                result[key] = ",".join(widget.checked_values())
            elif isinstance(widget, _ChoiceRadios):
                result[key] = widget.value()
            elif isinstance(widget, QComboBox):
                if key == "keep":
                    keep_value, occurrence = _split_keep_choice(widget.currentText())
                    result["keep"] = keep_value
                    result["occurrence"] = occurrence
                else:
                    result[key] = str(widget.currentData() or "")
            else:
                result[key] = widget.text()
        return result

    # ---------- settings files ----------
    def _import_config(self) -> None:
        lang = Config.get().lang
        path, _ = QFileDialog.getOpenFileName(
            self,
            tr("vba_config_import_title", lang=lang),
            "",
            "JSON (*.json)",
        )
        if not path:
            return
        try:
            data = json.loads(Path(path).read_text(encoding="utf-8"))
            values = data.get("values", data) if isinstance(data, dict) else None
            if not isinstance(values, dict):
                raise ValueError(path)
        except Exception:
            QMessageBox.warning(
                self,
                tr("vba_config_import_title", lang=lang),
                tr("vba_config_bad_file", lang=lang),
            )
            return
        self._apply_config(values)
        QMessageBox.information(
            self,
            tr("vba_config_import_title", lang=lang),
            tr("vba_config_loaded", lang=lang),
        )

    def _apply_config(self, values: dict) -> None:
        """Fill the form from a settings file; unknown keys are ignored."""
        for arg in self.template.args():
            if arg.key not in values or arg.key not in self._fields:
                continue
            widget = self._fields[arg.key]
            raw = str(values[arg.key])
            if isinstance(widget, _MultiCheckComboBox):
                widget.set_checked([part for part in raw.split(",") if part])
            elif isinstance(widget, _ChoiceRadios):
                widget.set_value(raw)
            elif isinstance(widget, QComboBox):
                index = widget.findData(raw)
                if index >= 0:
                    widget.setCurrentIndex(index)
            else:
                widget.setText(raw)
                if arg.role == "source_file" or arg.autofill_source:
                    self._source_user_edited.add(arg.key)
        self.error.setText("")

    def _export_config(self) -> None:
        lang = Config.get().lang
        default = f"{self.template.name}.json"
        path, _ = QFileDialog.getSaveFileName(
            self,
            tr("vba_config_export_title", lang=lang),
            default,
            "JSON (*.json)",
        )
        if not path:
            return
        payload = {
            "template": self.template.name,
            "version": __version__,
            "values": self.values(),
        }
        Path(path).write_text(
            json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        QMessageBox.information(
            self,
            tr("vba_config_export_title", lang=lang),
            tr("vba_config_saved", lang=lang),
        )

    # ---------- Excel cell picker ----------
    def _bridge(self):
        bridge = getattr(self.window(), "bridge", None)
        if bridge is None:
            return None
        try:
            if not bridge.is_connected():
                return None
        except Exception:
            return None
        return bridge

    def _current_sheet_info(self) -> tuple[str, str]:
        """(active worksheet, active workbook) or ("", "") when disconnected."""
        bridge = self._bridge()
        if bridge is None:
            return "", ""
        try:
            snap = bridge.read_selection("cell") or {}
        except Exception:
            return "", ""
        return str(snap.get("sheet") or ""), str(snap.get("workbook") or "")

    def _on_focus_changed(self, old, new) -> None:
        """Arm the picker when a text box gets focus; keep it armed in Excel.

        Selecting a cell moves the foreground to Excel, so ``new`` becomes None
        — we must not disarm there, otherwise the pick would never happen.
        """
        if not self.isVisible():
            return
        if new is None:
            return
        for key, widget in self._fields.items():
            if widget is new and isinstance(new, QLineEdit):
                self._pick_key = key
                self._pick_last_ref = self._selection_ref()
                self._pick_filled = False
                if key in _SHEET_ARG_KEYS:
                    sheet_name, workbook_name = self._current_sheet_info()
                    new.setPlaceholderText(
                        _sheet_placeholder(Config.get().lang, sheet_name, workbook_name)
                    )
                return
        self._pick_key = None

    def _selection_ref(self) -> str:
        bridge = self._bridge()
        if bridge is None:
            return ""
        try:
            snap = bridge.read_selection("range") or {}
        except Exception:
            return ""
        return str(snap.get("ref") or "")

    def _poll_excel_pick(self) -> None:
        if not self.isVisible():
            return
        # Follow manual workbook/worksheet switches even when no field is armed.
        self._refresh_sheet_placeholders()
        self._refresh_source_file_defaults()
        if not _excel_is_foreground():
            return
        bridge = self._bridge()
        if bridge is None:
            return
        try:
            snap = bridge.read_selection("range")
        except Exception:
            return
        if not snap:
            return
        ref = str(snap.get("ref") or "")
        if not ref or ref == self._pick_last_ref:
            return
        self._pick_last_ref = ref
        address = str(snap.get("address") or "")
        # A dragged region belongs in the area box even when some other text
        # box happens to hold focus — otherwise the pick is swallowed by, say,
        # the 工作表名称 box and 处理区域 stays empty.
        if self._pick_key and (":" not in address or self._pick_key in self._pick_keys()):
            self._pick_filled = True
            self._apply_pick(snap, bridge)
        else:
            self._auto_fill_from_selection(snap)

    def _auto_fill_from_selection(self, snap: dict) -> None:
        """Put a fresh Excel selection into the next area box.

        Boxes are filled in form order (e.g. 分组列 → 值列, or A 表键列 →
        B 表键列 → A 表值列 → B 表值列).  A box that still holds its default
        or the value we last auto-detected may be replaced; once the user
        types something else we leave it alone.
        """
        address = str(snap.get("address") or "")
        if not address:
            return
        target = self._next_auto_target()
        if not target:
            return
        value = self._pick_value(target, address)
        if not value:
            return
        widget = self._fields[target]
        widget.setText(value)
        widget.setCursorPosition(len(value))
        self._auto_values[target] = value
        self.error.setText("")

    def _pick_keys(self) -> tuple[str, ...]:
        """Auto-pick keys for this template, minus any it opts out of."""
        skipped = getattr(self.template, "no_pick", frozenset())
        return tuple(key for key in _AUTO_PICK_KEYS if key not in skipped)

    def _next_auto_target(self) -> str:
        keys = [k for k in self._pick_keys() if isinstance(self._fields.get(k), QLineEdit)]
        if not keys:
            return ""
        # Stay on the last box once every box has been filled.
        start = min(self._auto_pick_index, len(keys) - 1)
        for pos in range(start, len(keys)):
            key = keys[pos]
            widget = self._fields[key]
            if widget.text() == self._auto_values.get(key, widget.text()):
                self._auto_pick_index = pos + 1
                return key
        return ""

    @staticmethod
    def _pick_value(key: str, address: str) -> str:
        if key in ("range", "tier_range", "point_range", "item_range"):
            return address
        if key in (
            "column",
            "key_column",
            "value_column",
            "result_column",
            "key_a",
            "key_b",
            "value_a",
            "value_b",
        ):
            return _column_letter(address)
        if key in ("key_columns", "group_columns"):
            return _column_letters(address)
        return ""

    def _apply_pick(self, snap: dict, bridge) -> None:
        widget = self._fields.get(self._pick_key or "")
        if not isinstance(widget, QLineEdit):
            return
        key = self._pick_key or ""
        if key in ("range", "tier_range", "point_range", "item_range"):
            value = str(snap.get("address") or "")
        elif key in ("sheet_a", "sheet_b"):
            # A/B worksheets belong to the dropped files, so a selection in the
            # frontmost workbook says nothing about them.
            return
        elif key == "sheet":
            value = str(snap.get("sheet") or "")
            widget.setPlaceholderText(_sheet_placeholder(
                Config.get().lang, value, str(snap.get("workbook") or "")))
        elif key in (
            "column",
            "key_column",
            "value_column",
            "result_column",
            "key_a",
            "key_b",
            "value_a",
            "value_b",
        ):
            value = _column_letter(str(snap.get("address") or ""))
        elif key in ("key_columns", "group_columns"):
            value = _column_letters(str(snap.get("address") or ""))
        else:
            cell = _first_cell(str(snap.get("address") or ""))
            ref = str(snap.get("ref") or "")
            if not cell or "!" not in ref:
                return
            address = f"{ref.split('!', 1)[0]}!{cell}"
            try:
                raw = bridge.read_cell_value(address)
            except Exception:
                return
            if raw is None:
                return
            if isinstance(raw, float) and raw.is_integer():
                raw = int(raw)
            value = str(raw)
        if not value:
            return
        widget.setText(value)
        widget.setCursorPosition(len(value))
        self.error.setText("")

    def showEvent(self, event) -> None:
        super().showEvent(event)
        self._refresh_sheet_placeholders()
        self._refresh_source_file_defaults()
        self._pick_timer.start()

    def _refresh_sheet_placeholders(self) -> None:
        """Keep the source-sheet boxes showing the live active sheet/workbook."""
        if not self._fields:
            return
        sheet_name, workbook_name = self._current_sheet_info()
        lang = Config.get().lang
        text = _sheet_placeholder(lang, sheet_name, workbook_name)
        for key in _SHEET_ARG_KEYS:
            widget = self._fields.get(key)
            if isinstance(widget, QLineEdit) and widget.placeholderText() != text:
                widget.setPlaceholderText(text)

    def _source_file_keys(self) -> list[str]:
        if self.template is None:
            return []
        return [
            arg.key
            for arg in self.template.args()
            if arg.role == "source_file" or arg.autofill_source
        ]

    def _frontmost_workbook_full_name(self) -> str:
        bridge = self._bridge()
        if bridge is None:
            return ""
        try:
            return bridge.workbook_full_name()
        except Exception:
            return ""

    def _refresh_source_file_defaults(self) -> None:
        """Fill source-file boxes with the frontmost open workbook's path.

        Runs while the widget is open: a box auto-fills the workbook in front,
        and tracks which workbook is frontmost — switching to another window
        updates the value until the user edits the box by hand.
        """
        if not self._fields:
            return
        keys = self._source_file_keys()
        if not keys:
            return
        frontmost = self._frontmost_workbook_full_name()
        if not frontmost:
            return
        for key in keys:
            widget = self._fields.get(key)
            if not isinstance(widget, QLineEdit):
                continue
            if key in self._source_user_edited:
                continue
            if widget.text() != frontmost:
                widget.setText(frontmost)
                widget.setCursorPosition(len(frontmost))

    def hideEvent(self, event) -> None:
        self._pick_timer.stop()
        self._pick_key = None
        super().hideEvent(event)

    def _on_generate(self) -> None:
        if self.template is None:
            return
        errors = self.template.validate(self.values())
        if errors:
            self.error.setText("\n".join(errors))
            return
        self.error.setText("")
        self.generated.emit()

    def _on_run_now(self) -> None:
        if self.template is None:
            return
        errors = self.template.validate(self.values())
        if errors:
            self.error.setText("\n".join(errors))
            return
        self.error.setText("")
        self.run_requested.emit()

    def set_undo_available(self, available: bool) -> None:
        """Show 撤销运行 on the form only while a direct run can be reverted."""
        self.btn_undo_now.setVisible(available)

    def show_note(self, text: str, *, warn: bool = False) -> None:
        """Run feedback straight on the form, since 直接运行 stays here."""
        style = _ui().Style
        self.note.setStyleSheet(style.LABEL_WARN if warn else style.LABEL)
        self.note.setText(text)
        self.note.setVisible(bool(text))

    def apply_style(self) -> None:
        style = _ui().Style
        self.title.setStyleSheet(style.LABEL_TITLE)
        self.desc.setStyleSheet(style.LABEL)
        self.hint.setStyleSheet(style.LABEL_TIP)
        self.error.setStyleSheet(style.LABEL_WARN)
        self.btn_cancel.setStyleSheet(style.BTN_GHOST)
        self.btn_run_now.setStyleSheet(style.BTN_GHOST)
        self.btn_undo_now.setStyleSheet(style.BTN_GHOST)
        self.btn_generate.setStyleSheet(style.BTN)


class VbaPreviewScreen(QWidget):
    insert_requested = Signal()
    run_requested = Signal()
    undo_requested = Signal()
    copy_requested = Signal()
    back_requested = Signal()
    go_home = Signal()
    trust_requested = Signal()
    save_as_requested = Signal()
    recheck_requested = Signal()

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.template = None
        self.code = ""
        self.module_name = ""
        self._issues = []
        self._status: dict | None = None
        self._result = ""
        self.result_warn = False
        self._build_ui()

    def _build_ui(self) -> None:
        style = _ui().Style
        v = QVBoxLayout(self)
        v.setContentsMargins(10, 6, 10, 7)
        v.setSpacing(5)

        self.title = QLabel()
        self.title.setStyleSheet(style.LABEL_TITLE)
        self.title.setWordWrap(True)
        v.addWidget(self.title)

        self.module_label = QLabel()
        self.module_label.setStyleSheet(style.LABEL)
        v.addWidget(self.module_label)

        self.status_label = QLabel()
        self.status_label.setStyleSheet(style.LABEL_TIP)
        self.status_label.setWordWrap(True)
        v.addWidget(self.status_label)

        # Shown only when the Trust Center blocks automation: the tool brings
        # up Excel's own settings dialog, but the user must tick the box.
        self.trust_hint = QLabel()
        self.trust_hint.setStyleSheet(style.LABEL_TIP)
        self.trust_hint.setWordWrap(True)
        self.trust_hint.setVisible(False)
        v.addWidget(self.trust_hint)

        trust_row = QHBoxLayout()
        trust_row.setSpacing(4)
        self.btn_trust = QPushButton()
        self.btn_trust.setStyleSheet(style.BTN)
        self.btn_trust.clicked.connect(self.trust_requested.emit)
        self.btn_trust.setVisible(False)
        trust_row.addWidget(self.btn_trust)
        trust_row.addStretch(1)
        v.addLayout(trust_row)

        # Shown when the workbook is .xlsx: the tool opens Excel's own Save As
        # dialog so the user only has to pick the folder and confirm.
        self.save_as_hint = QLabel()
        self.save_as_hint.setStyleSheet(style.LABEL_TIP)
        self.save_as_hint.setWordWrap(True)
        self.save_as_hint.setVisible(False)
        v.addWidget(self.save_as_hint)

        save_as_row = QHBoxLayout()
        save_as_row.setSpacing(4)
        self.btn_save_as = QPushButton()
        self.btn_save_as.setStyleSheet(style.BTN)
        self.btn_save_as.clicked.connect(self.save_as_requested.emit)
        self.btn_save_as.setVisible(False)
        save_as_row.addWidget(self.btn_save_as)
        save_as_row.addStretch(1)
        v.addLayout(save_as_row)

        recheck_row = QHBoxLayout()
        recheck_row.setSpacing(4)
        self.btn_recheck = QPushButton()
        self.btn_recheck.setStyleSheet(style.BTN_GHOST)
        self.btn_recheck.clicked.connect(self.recheck_requested.emit)
        self.btn_recheck.setVisible(False)
        recheck_row.addWidget(self.btn_recheck)
        recheck_row.addStretch(1)
        v.addLayout(recheck_row)

        code_head = QLabel()
        code_head.setStyleSheet(style.LABEL)
        v.addWidget(code_head)

        self.code_view = QPlainTextEdit()
        self.code_view.setReadOnly(True)
        self.code_view.setLineWrapMode(QPlainTextEdit.LineWrapMode.NoWrap)
        self.code_view.setFont(QFont("Consolas", 9))
        self.code_view.setMinimumHeight(180)
        v.addWidget(self.code_view, stretch=1)

        self.checks = QLabel()
        self.checks.setStyleSheet(style.LABEL_TIP)
        self.checks.setWordWrap(True)
        v.addWidget(self.checks)

        self.result_label = QLabel()
        self.result_label.setStyleSheet(style.LABEL_WARN)
        self.result_label.setWordWrap(True)
        v.addWidget(self.result_label)

        self._bottom_bar = QWidget()
        bottom = FlowLayout(self._bottom_bar, spacing=4)
        self.btn_home = QPushButton()
        self.btn_home.setStyleSheet(style.BTN_GHOST)
        self.btn_home.clicked.connect(self.go_home.emit)
        bottom.addWidget(self.btn_home)
        self.btn_copy = QPushButton()
        self.btn_copy.setStyleSheet(style.BTN_GHOST)
        self.btn_copy.clicked.connect(self.copy_requested.emit)
        bottom.addWidget(self.btn_copy)
        self.btn_back = QPushButton()
        self.btn_back.setStyleSheet(style.BTN_GHOST)
        self.btn_back.clicked.connect(self.back_requested.emit)
        bottom.addWidget(self.btn_back)
        self.btn_run = QPushButton()
        self.btn_run.setStyleSheet(style.BTN_GHOST)
        self.btn_run.clicked.connect(self.run_requested.emit)
        bottom.addWidget(self.btn_run)
        self.btn_undo = QPushButton()
        self.btn_undo.setStyleSheet(style.BTN_GHOST)
        self.btn_undo.clicked.connect(self.undo_requested.emit)
        self.btn_undo.setVisible(False)
        bottom.addWidget(self.btn_undo)
        self.btn_insert = QPushButton()
        self.btn_insert.setStyleSheet(style.BTN)
        self.btn_insert.clicked.connect(self.insert_requested.emit)
        bottom.addWidget(self.btn_insert)
        v.addWidget(self._bottom_bar)

        self._code_head = code_head
        self._tips = QLabel()
        self._tips.setStyleSheet(style.LABEL_TIP)
        self._tips.setWordWrap(True)
        v.insertWidget(1, self._tips)

    # ---------- data ----------
    def set_content(self, template, code: str, issues, status: dict | None) -> None:
        self.template = template
        self.code = code
        self.module_name = template.module_name
        self._issues = list(issues)
        self._status = status
        self._result = ""
        self.result_label.clear()
        self.refresh_texts()

    @property
    def has_blockers(self) -> bool:
        return any(issue.severity == "error" for issue in self._issues)

    def show_message(self, text: str, *, warn: bool = False) -> None:
        self._result = text
        self.result_warn = warn
        style = _ui().Style
        self.result_label.setStyleSheet(style.LABEL_WARN if warn else style.LABEL)
        self.result_label.setText(text)

    def set_status(self, status: dict | None) -> None:
        """Refresh the live-workbook state after the user changes Excel settings."""
        self._status = status
        self._render_status(Config.get().lang)

    def set_undo_available(self, available: bool) -> None:
        """Show the undo button only while a direct run can still be reverted."""
        self.btn_undo.setVisible(available)

    # ---------- rendering ----------
    def refresh_texts(self) -> None:
        lang = Config.get().lang
        self.btn_home.setText(tr("vba_home", lang=lang))
        self.btn_copy.setText(tr("vba_copy", lang=lang))
        self.btn_back.setText(tr("vba_back_edit", lang=lang))
        self.btn_run.setText(tr("vba_run", lang=lang))
        self.btn_undo.setText(tr("vba_undo", lang=lang))
        self.btn_insert.setText(tr("vba_insert", lang=lang))
        self._code_head.setText(tr("vba_code", lang=lang))
        self.btn_trust.setText(tr("vba_trust_open", lang=lang))
        self.btn_save_as.setText(tr("vba_save_as", lang=lang))
        self.btn_recheck.setText(tr("vba_trust_recheck", lang=lang))
        self.trust_hint.setText(
            tr("vba_trust_steps", lang=lang) + "\n" + tr("vba_trust_manual", lang=lang)
        )
        self.save_as_hint.setText(
            tr("vba_save_as_steps", lang=lang)
            + "\n"
            + tr("vba_save_as_manual", lang=lang)
        )
        if self.template is None:
            return

        self.title.setText(
            self.template.zh_title if lang == "zh" else self.template.en_title
        )
        self.module_label.setText(f"{tr('vba_module', lang=lang)}: {self.module_name}")
        self.code_view.setPlainText(self.code)

        tips = self.template.zh_tips if lang == "zh" else self.template.en_tips
        self._tips.setText(
            tr("vba_tips", lang=lang) + "：" + "  ".join(f"· {tip}" for tip in tips)
        )
        self._render_status(lang)
        self._render_checks(lang)

    def _error_text(self, error: str, detail: str, lang: str) -> str:
        mapping = {
            "vbom_disabled": "vba_vbom_off",
            "vbom_pending_restart": "vba_vbom_pending",
            "vbom_restart_needed": "vba_restart_needed",
            "macro_workbook_required": "vba_xlsm_required",
            "save_workbook_first": "vba_saved_required",
            "excel_not_connected": "vba_no_excel",
            "excel_busy": "vba_excel_busy",
            "insert_failed": "vba_insert_failed",
        }
        key = mapping.get(error)
        text = tr(key, lang=lang) if key else error
        # The raw COM text ("not trusted for the VB project") is noise once the
        # UI already explains the setting; keep it for other failures.
        if detail and not error.startswith("vbom_"):
            text = f"{text}\n{detail}"
        return text

    def _render_status(self, lang: str) -> None:
        blocking = any(issue.severity == "error" for issue in self._issues)
        # Folder-level macros create their own file; the live workbook (or its
        # absence) must not block "Run now".
        standalone = bool(
            self.template is not None
            and not getattr(self.template, "needs_workbook", True)
        )
        vbom_off = bool(
            self._status is not None
            and not self._status.get("ok")
            and self._status.get("error") == "vbom_disabled"
        )
        # Setting is on, but the running Excel only reads it at start-up: "Run
        # now" restarts it once, so this state must not disable anything.
        vbom_pending = bool(
            self._status is not None
            and not self._status.get("ok")
            and self._status.get("error")
            in ("vbom_pending_restart", "vbom_restart_needed")
        )
        # .xlsx cannot store a module; offer the guided Save As flow.
        need_macro = False
        if self._status is not None:
            if self._status.get("ok"):
                need_macro = not (self._status.get("data") or {}).get("macro_enabled")
            elif self._status.get("error") == "macro_workbook_required":
                need_macro = True
        self.trust_hint.setVisible(vbom_off)
        self.btn_trust.setVisible(vbom_off)
        self.save_as_hint.setVisible(need_macro)
        self.btn_save_as.setVisible(need_macro)
        self.btn_recheck.setVisible(vbom_off or need_macro)
        enabled = False
        run_enabled = False
        if self._status is None:
            text = tr("vba_status_none", lang=lang)
        elif not self._status.get("ok"):
            text = self._error_text(
                str(self._status.get("error", "")),
                str(self._status.get("detail") or ""),
                lang,
            )
            if vbom_pending and not blocking:
                run_enabled = True
        else:
            data = self._status.get("data") or {}
            if not data.get("macro_enabled"):
                # .xlsx cannot store a module, but Run now still works: the run
                # hops to a macro-enabled copy.  Only inserting a module needs
                # a real .xlsm, hence the Save As hint stays visible.
                text = tr("vba_xlsm_autorun", lang=lang)
                if not blocking and data.get("saved"):
                    run_enabled = True
            else:
                text = tr("vba_status_ready", lang=lang)
                if data.get("workbook"):
                    text += f" · {data['workbook']}"
                if not blocking:
                    enabled = True
                    run_enabled = bool(data.get("saved"))
                else:
                    text += f" — {tr('vba_blocked', lang=lang)}"
        self.status_label.setText(text)
        self.btn_insert.setEnabled(enabled)
        self.btn_run.setEnabled(run_enabled)
        self.btn_run.setToolTip(tr("vba_run_note", lang=lang))
        if need_macro:
            self.btn_run.setToolTip(tr("vba_run_note_convert", lang=lang))
        if standalone:
            text = tr("vba_status_standalone", lang=lang)
            if blocking:
                text += f" — {tr('vba_blocked', lang=lang)}"
            self.status_label.setText(text)
            self.btn_run.setEnabled(not blocking)
            self.btn_run.setToolTip(tr("vba_run_note_standalone", lang=lang))

    def _render_checks(self, lang: str) -> None:
        if not self._issues:
            self.checks.setText(tr("vba_checks_ok", lang=lang))
            return
        lines: list[str] = []
        errors = [i for i in self._issues if i.severity == "error"]
        warnings = [i for i in self._issues if i.severity != "error"]
        if errors:
            lines.append(f"{tr('vba_check_errors', lang=lang)}:")
            for issue in errors:
                text = issue.zh_message if lang == "zh" else issue.en_message
                lines.append(f"  · {text}")
        if warnings:
            lines.append(f"{tr('vba_check_warnings', lang=lang)}:")
            for issue in warnings:
                text = issue.zh_message if lang == "zh" else issue.en_message
                lines.append(f"  · {text}")
        self.checks.setText("\n".join(lines))

    def apply_style(self) -> None:
        style = _ui().Style
        self.title.setStyleSheet(style.LABEL_TITLE)
        self.module_label.setStyleSheet(style.LABEL)
        self.status_label.setStyleSheet(style.LABEL_TIP)
        self.trust_hint.setStyleSheet(style.LABEL_TIP)
        self.save_as_hint.setStyleSheet(style.LABEL_TIP)
        self.checks.setStyleSheet(style.LABEL_TIP)
        self.result_label.setStyleSheet(style.LABEL_WARN)
        self._tips.setStyleSheet(style.LABEL_TIP)
        self.btn_trust.setStyleSheet(style.BTN)
        self.btn_save_as.setStyleSheet(style.BTN)
        self.btn_recheck.setStyleSheet(style.BTN_GHOST)
        for button in (
            self.btn_home,
            self.btn_copy,
            self.btn_back,
            self.btn_run,
            self.btn_undo,
        ):
            button.setStyleSheet(style.BTN_GHOST)
        self.btn_insert.setStyleSheet(style.BTN)
