"""PySide6 sidecar window — floating, always-on-top, borderless with custom title bar.

Three screens stacked in a QStackedWidget: Home → Wizard → Preview.
Language button toggles zh/en by mutating Config.lang and calling refresh_texts().
"""
from __future__ import annotations

import colorsys
import re
import sys
from pathlib import Path
from typing import Any, Callable

from PySide6.QtCore import QEasingCurve, QEvent, QPropertyAnimation, QSize, Qt, QTimer, Signal
from PySide6.QtGui import (
    QBrush,
    QColor,
    QGuiApplication,
    QIcon,
    QLinearGradient,
    QPainter,
    QPen,
)
from PySide6.QtWidgets import (
    QAbstractButton,
    QAbstractItemView,
    QApplication,
    QColorDialog,
    QComboBox,
    QFileDialog,
    QFrame,
    QGraphicsDropShadowEffect,
    QGraphicsOpacityEffect,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QScrollBar,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from mkr import __version__
from mkr.config import DEFAULT_THEME, Config
from mkr.examples import get_example, has_example, preview_example, save_example
from mkr.excel_bridge import ExcelComBridge
from mkr.formulas import base as fbase  # noqa: F401 — triggers registry
from mkr.formulas import probe
from mkr.formulas.base import ArgStep, FormulaBase, all_formula_names, get_formula
from mkr.i18n import tr
from mkr.intent import detect
from mkr.license import License
from mkr.smart import execute as smart_execute
from mkr.vba import all_template_names, check_code, get_template
from mkr.vba_gui import VbaPreviewScreen, VbaSetupScreen, _WidePopupComboBox

# ---------- theme palette ------------------------------------------------
# One base colour drives the whole theme: every surface / text colour is
# derived from it so contrast stays readable for any user-picked colour.
_BG = "#5C2D91"
_BG_CARD = "#4E2578"
_BG_DEEP = "#3A1A5C"
_BORDER = "#C9B6E8"
_ACCENT = "#431F66"
_ACCENT_HOVER = "#744DA9"
_TEXT = "#F6F1FD"
_TEXT_DIM = "#DCCEF2"
_WARN = "#FFD27A"
# Pale halo around a picked control, so the gold "chosen" mark reads as a ring
# rather than a flat disc.  Shared by the radios and the settings checkbox.
_WARN_RING = "#FFE9B8"
_OK = "#E9DFFB"

DEFAULT_BASE = DEFAULT_THEME

# Compact default window (v1.3.4): ~24 % narrower and ~30 % shorter than the
# original 420x600, so the sidecar covers less of the spreadsheet.  A little
# wider since the title bar gained the settings button.
DEFAULT_W, DEFAULT_H = 356, 420
MIN_W, MIN_H = 300, 360
# Size shipped by earlier builds.  A saved geometry identical to it means the
# user never resized the window, so it is safe to open at the new default.
_LEGACY_DEFAULT = (420, 600)


def _left_button_down() -> bool:
    """True while the physical left mouse button is held anywhere on screen.

    Pick mode must never confirm mid-drag: a column-header drag from B to D
    pauses on B:B long enough for a poll to fire, and popping the window back
    to the front during a drag also aborts the drag itself.
    """
    try:
        import ctypes

        return bool(ctypes.windll.user32.GetAsyncKeyState(0x01) & 0x8000)
    except Exception:
        return False


def _render_picked_ref(meta: dict, target_workbook: str, target_path: str) -> str:
    """Sheet-qualified ref for a picked cell, workbook-qualified when needed.

    A formula that points into another workbook must carry the
    ``'[Book.xlsx]Sheet2'!B:D`` prefix — otherwise Excel resolves the sheet
    name inside the *host* workbook and the reference silently breaks (the
    "only Sheet1 vs Sheet2" symptom).
    """
    ref = str(meta.get("ref") or "")
    workbook = str(meta.get("workbook") or "")
    if not ref or not workbook or not target_workbook:
        return ref
    same_book = workbook == target_workbook and (
        not meta.get("path")
        or not target_path
        or str(meta["path"]).lower() == target_path.lower()
    )
    if same_book:
        return ref
    sheet = str(meta.get("sheet") or "")
    inner = f"[{workbook}]{sheet}".replace("'", "''")
    return f"'{inner}'!{meta.get('address', '')}"


def _hex_to_rgb(value: str) -> tuple[int, int, int]:
    v = value.lstrip("#")
    if len(v) == 3:
        v = "".join(ch * 2 for ch in v)
    return int(v[0:2], 16), int(v[2:4], 16), int(v[4:6], 16)


def _rgb_to_hex(rgb) -> str:
    return "#{:02X}{:02X}{:02X}".format(*(max(0, min(255, round(c))) for c in rgb))


def _mix(color_a: str, color_b: str, t: float) -> str:
    """Linear blend: t=0 → a, t=1 → b."""
    a, b = _hex_to_rgb(color_a), _hex_to_rgb(color_b)
    return _rgb_to_hex(tuple(x + (y - x) * t for x, y in zip(a, b)))


def _luminance(value: str) -> float:
    def _ch(raw: int) -> float:
        c = raw / 255
        return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4

    r, g, b = (_ch(c) for c in _hex_to_rgb(value))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _hls(value: str) -> tuple[float, float, float]:
    r, g, b = _hex_to_rgb(value)
    return colorsys.rgb_to_hls(r / 255, g / 255, b / 255)


def _from_hls(h: float, light: float, sat: float) -> str:
    return _rgb_to_hex(tuple(c * 255 for c in colorsys.hls_to_rgb(h, light, sat)))


def _shift(value: str, lightness: float, saturation: float | None = None) -> str:
    """Keep the hue, set a new HLS lightness (and optionally saturation)."""
    h, _, sat = _hls(value)
    return _from_hls(h, lightness, sat if saturation is None else saturation)


def normalize_hex(value: str | None) -> str | None:
    if not value:
        return None
    v = value.strip().lstrip("#")
    if len(v) == 3:
        v = "".join(ch * 2 for ch in v)
    if len(v) != 6:
        return None
    try:
        int(v, 16)
    except ValueError:
        return None
    return "#" + v.upper()


def windows_accent_hex() -> str | None:
    """Windows 10/11 accent colour.  AccentColorMenu stores ABGR."""
    try:
        import winreg

        key = r"Software\Microsoft\Windows\CurrentVersion\Explorer\Accent"
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key) as k:
            val = int(winreg.QueryValueEx(k, "AccentColorMenu")[0])
        return _rgb_to_hex((val & 0xFF, (val >> 8) & 0xFF, (val >> 16) & 0xFF))
    except Exception:
        return None


def derive_palette(base: str) -> dict[str, str]:
    """Derive every theme colour from one base colour.

    Text colour follows WCAG AA: use light text whenever white reaches 4.5:1
    on the base, otherwise fall back to dark ink on light surfaces.
    """
    h, light, sat = _hls(base)
    lum = _luminance(base)
    use_light_text = (1.05 / (lum + 0.05)) >= 4.5
    if use_light_text:  # dark base → light text
        return {
            "card": _from_hls(h, max(light - 0.07, 0.05), sat),
            "deep": _from_hls(h, max(light * 0.62, 0.04), sat),
            "accent": _from_hls(h, max(light * 0.72, 0.05), min(sat + 0.05, 1)),
            "accent_hover": _from_hls(h, min(max(light * 1.2, light + 0.06), 0.88), sat),
            "border": _mix(base, "#FFFFFF", 0.62),
            "text": _mix(base, "#FFFFFF", 0.92),
            "text_dim": _mix(base, "#FFFFFF", 0.76),
            "warn": "#FFD27A",
        }
    # light base → dark ink text
    return {
        "card": _from_hls(h, 0.94, max(sat * 0.4, 0.05)),
        "deep": _from_hls(h, 0.97, max(sat * 0.3, 0.04)),
        "accent": _from_hls(h, min(light * 0.45, 0.30), min(sat * 0.9, 1)),
        "accent_hover": _from_hls(h, min(light * 0.6, 0.40), min(sat * 0.95, 1)),
        "border": _from_hls(h, 0.32, min(sat * 0.8, 1)),
        "text": _mix(base, "#1A1200", 0.90),
        "text_dim": _mix(base, "#1A1200", 0.74),
        "warn": "#7A1300",
    }


class Style:
    """QSS strings; values are (re)generated by _rebuild_style()."""
    WINDOW = ""
    CARD = ""
    BTN = ""
    BTN_GHOST = ""
    BTN_TITLE = ""
    INPUT = ""
    LABEL = ""
    LABEL_TITLE = ""
    LABEL_STEP = ""
    LABEL_TIP = ""
    LABEL_WARN = ""
    RADIO = ""
    LIST = ""
    PREVIEW_BOX = ""
    STATUS = ""


_ACCENT_SOFT = "#43265F"
_SURFACE_HOVER = "#4B2B6E"
_BORDER_SOFT = "#7C6399"
_BG_TOP = "#6836A1"
_ON_ACCENT = "#FFFFFF"


def _rebuild_style() -> None:
    global _ACCENT_SOFT, _SURFACE_HOVER, _BORDER_SOFT, _BG_TOP, _ON_ACCENT
    _ACCENT_SOFT = _mix(_BG_CARD, _ACCENT, 0.22)
    _SURFACE_HOVER = _mix(_BG_CARD, _ACCENT_HOVER, 0.18)
    _BORDER_SOFT = _mix(_BORDER, _BG, 0.55)
    _BG_TOP = _mix(_BG, "#FFFFFF", 0.07)
    _ON_ACCENT = "#FFFFFF" if _luminance(_ACCENT) < 0.55 else "#111318"

    Style.WINDOW = f"""
        QWidget {{ background: {_BG}; color: {_TEXT};
                   font-family: "Microsoft YaHei UI", "Microsoft YaHei", "Segoe UI";
                   font-size: 12px; }}
        QLabel {{ background: transparent; }}
        QToolTip {{ background: #16181F; color: #F5F7FF; border: 1px solid #3D4352;
                    border-radius: 7px; padding: 6px 9px; font-size: 11px; }}
        QScrollBar:vertical {{ background: transparent; width: 9px; margin: 2px; }}
        QScrollBar::handle:vertical {{ background: {_mix(_BORDER, _BG, 0.30)};
                                       border-radius: 4px; min-height: 26px; }}
        QScrollBar::handle:vertical:hover {{ background: {_ACCENT_HOVER}; }}
        QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
        QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{ background: transparent; }}
        QScrollBar:horizontal {{ background: transparent; height: 9px; margin: 2px; }}
        QScrollBar::handle:horizontal {{ background: {_mix(_BORDER, _BG, 0.30)};
                                         border-radius: 4px; min-width: 26px; }}
        QScrollBar::handle:horizontal:hover {{ background: {_ACCENT_HOVER}; }}
        QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{ width: 0; }}
        QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {{ background: transparent; }}
        QComboBox QAbstractItemView {{ background: {_BG_CARD}; color: {_TEXT};
            border: 1px solid {_BORDER_SOFT}; border-radius: 9px; padding: 4px; outline: none;
            selection-background-color: {_ACCENT_SOFT}; selection-color: {_TEXT}; }}
        QComboBox QAbstractItemView::item {{ padding: 5px 8px; border-radius: 6px; min-height: 20px; }}
        QComboBox QAbstractItemView::item:hover {{ background: {_ACCENT_SOFT}; }}
        QComboBox QAbstractItemView::item:selected {{ background: {_ACCENT}; color: {_ON_ACCENT}; }}
        QMenu {{ background: {_BG_CARD}; color: {_TEXT}; border: 1px solid {_BORDER_SOFT};
                 border-radius: 10px; padding: 6px; }}
        QMenu::item {{ padding: 6px 16px; border-radius: 6px; }}
        QMenu::item:selected {{ background: {_ACCENT_SOFT}; color: {_TEXT}; }}
        QMessageBox {{ background: {_BG_CARD}; }}
        QMessageBox QLabel {{ color: {_TEXT}; background: transparent; }}
        QMessageBox QPushButton {{ background: {_BG_DEEP}; color: {_TEXT};
            border: 1px solid {_BORDER_SOFT}; border-radius: 8px;
            padding: 6px 18px; min-width: 62px; }}
        QMessageBox QPushButton:hover {{ background: {_ACCENT_SOFT}; border-color: {_ACCENT_HOVER}; }}
        QMessageBox QPushButton:pressed {{ background: {_ACCENT}; color: {_ON_ACCENT}; }}
    """
    Style.CARD = f"""
        QFrame {{ background: {_BG_CARD}; border: 1px solid {_BORDER_SOFT};
                  border-radius: 11px; padding: 8px; }}
    """
    Style.BTN = f"""
        QPushButton {{
            background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                        stop:0 {_mix(_ACCENT, "#FFFFFF", 0.14)}, stop:1 {_ACCENT});
            color: {_ON_ACCENT}; border: 1px solid {_mix(_ACCENT, "#FFFFFF", 0.20)};
            border-radius: 9px; padding: 6px 15px; font-weight: bold;
        }}
        QPushButton:hover {{
            background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                        stop:0 {_ACCENT_HOVER}, stop:1 {_mix(_ACCENT_HOVER, _ACCENT, 0.40)});
            border: 1px solid {_mix(_ACCENT_HOVER, "#FFFFFF", 0.35)};
        }}
        QPushButton:pressed {{ background: {_mix(_ACCENT, "#000000", 0.18)};
                               border-color: {_mix(_ACCENT, "#000000", 0.30)}; }}
        QPushButton:disabled {{ background: {_mix(_BG_DEEP, _BG, 0.35)}; color: {_TEXT_DIM};
                                border: 1px solid {_BORDER_SOFT}; }}
        QPushButton:focus {{ border: 1px solid {_TEXT}; }}
    """
    Style.BTN_GHOST = f"""
        QPushButton {{ background: transparent; color: {_TEXT};
                       border: 1px solid {_BORDER_SOFT}; border-radius: 9px;
                       padding: 5px 12px; }}
        QPushButton:hover {{ background: {_ACCENT_SOFT}; color: {_TEXT};
                             border: 1px solid {_ACCENT_HOVER}; }}
        QPushButton:pressed {{ background: {_mix(_ACCENT_SOFT, _ACCENT, 0.40)};
                               border-color: {_ACCENT}; }}
        QPushButton:disabled {{ color: {_TEXT_DIM}; border-color: {_BORDER_SOFT}; }}
        QPushButton:focus {{ border: 1px solid {_TEXT}; }}
    """
    Style.BTN_TITLE = f"""
        QPushButton {{ background: transparent; color: {_TEXT_DIM}; border: 1px solid transparent;
                       border-radius: 8px; font-size: 13px; padding: 2px 7px; }}
        QPushButton:hover {{ color: {_TEXT}; background: {_ACCENT_SOFT};
                             border: 1px solid {_ACCENT_HOVER}; }}
        QPushButton:pressed {{ background: {_ACCENT}; color: {_ON_ACCENT}; border-color: {_ACCENT}; }}
    """
    Style.INPUT = f"""
        QLineEdit, QComboBox, QPlainTextEdit {{
            background: {_BG_DEEP}; border: 1px solid {_BORDER_SOFT}; border-radius: 9px;
            color: {_TEXT}; padding: 6px 9px;
            selection-background-color: {_ACCENT_HOVER}; selection-color: {_ON_ACCENT};
        }}
        QLineEdit:hover, QComboBox:hover, QPlainTextEdit:hover {{
            border: 1px solid {_ACCENT_HOVER};
            background: {_mix(_BG_DEEP, _BG_CARD, 0.35)};
        }}
        QLineEdit:focus, QComboBox:focus, QPlainTextEdit:focus {{
            border: 2px solid {_ACCENT_HOVER}; padding: 5px 8px;
            background: {_mix(_BG_DEEP, _BG_CARD, 0.25)};
        }}
        QLineEdit:disabled, QComboBox:disabled, QPlainTextEdit:disabled {{
            color: {_TEXT_DIM}; background: {_mix(_BG_DEEP, _BG, 0.40)};
        }}
    """
    Style.LABEL = f"color: {_TEXT_DIM}; font-size: 11px;"
    # Two-option choices: an 18px dot that turns into a solid gold disc when
    # picked, so the current option is obvious at a glance.
    Style.RADIO = f"""
        QRadioButton {{ color: {_TEXT_DIM}; font-size: 12px; spacing: 10px; padding: 3px 0px; }}
        QRadioButton:hover {{ color: {_TEXT}; }}
        QRadioButton::indicator {{
            width: 18px; height: 18px; border-radius: 10px;
            border: 2px solid {_BORDER_SOFT}; background: {_BG_DEEP};
        }}
        QRadioButton::indicator:hover {{ border: 2px solid {_WARN}; }}
        QRadioButton::indicator:checked {{
            border: 2px solid {_WARN_RING}; background: {_WARN};
        }}
        QRadioButton:checked {{ color: {_TEXT}; font-weight: 600; }}
    """
    Style.LABEL_TITLE = f"color: {_TEXT}; font-size: 15px; font-weight: bold;"
    Style.LABEL_STEP = f"color: {_TEXT}; font-size: 13px; font-weight: bold;"
    Style.LABEL_TIP = f"color: {_TEXT_DIM}; font-size: 11px; padding: 1px 2px;"
    Style.LABEL_WARN = f"color: {_WARN}; font-size: 11px; padding: 1px 2px;"
    Style.LIST = """
        QListWidget { background: transparent; border: none; outline: none; padding: 2px; }
        QListWidget::item { background: transparent; border: none; margin: 2px 0; }
        QListWidget::item:hover { background: transparent; }
        QListWidget::item:selected { background: transparent; }
    """
    Style.PREVIEW_BOX = f"""
        QFrame {{ background: {_BG_DEEP}; border: 1px solid {_BORDER_SOFT}; border-radius: 10px;
                  padding: 9px; font-family: "Cascadia Mono", "Consolas", "Courier New";
                  font-size: 12px; color: {_TEXT}; }}
    """
    Style.STATUS = f"color: {_TEXT_DIM}; font-size: 11px; padding: 3px 2px 1px 2px;"


def _frame_style() -> str:
    """Rounded window shell with a soft vertical gradient."""
    bottom = _mix(_BG, "#000000", 0.12)
    return (
        f"QWidget#sidecarFrame {{ background: qlineargradient(x1:0, y1:0, x2:0, y2:1,"
        f" stop:0 {_BG_TOP}, stop:0.45 {_BG}, stop:1 {bottom});"
        f" border-radius: 16px; border: 1px solid {_BORDER_SOFT}; }}"
    )


def _add_shadow(widget, blur: int = 24, dy: int = 6, alpha: int = 110) -> None:
    effect = QGraphicsDropShadowEffect(widget)
    effect.setBlurRadius(blur)
    effect.setOffset(0, dy)
    effect.setColor(QColor(0, 0, 0, alpha))
    widget.setGraphicsEffect(effect)


def set_base_color(base: str | None = None) -> str:
    """Rebuild the whole palette from `base` (None → Windows accent colour)."""
    global _BG, _BG_CARD, _BG_DEEP, _BORDER, _ACCENT, _ACCENT_HOVER, _TEXT, _TEXT_DIM, _WARN, _OK
    chosen = normalize_hex(base) or windows_accent_hex() or DEFAULT_BASE
    pal = derive_palette(chosen)
    _BG = chosen
    _BG_CARD = pal["card"]
    _BG_DEEP = pal["deep"]
    _BORDER = pal["border"]
    _ACCENT = pal["accent"]
    _ACCENT_HOVER = pal["accent_hover"]
    _TEXT = pal["text"]
    _TEXT_DIM = pal["text_dim"]
    _WARN = pal["warn"]
    _OK = pal["text_dim"]
    _rebuild_style()
    return chosen


_rebuild_style()


# ==========================================================================
# Home screen — search box + recommended formula cards
# ==========================================================================
# Item role recording whether a card opens the formula wizard or a VBA template.
CARD_KIND_ROLE = int(Qt.ItemDataRole.UserRole) + 1
# Item role marking a card that sits in the “Recent” block (right-click removes it).
CARD_RECENT_ROLE = int(Qt.ItemDataRole.UserRole) + 2


def _text_has(text: str, needle: str) -> bool:
    """True when `text` contains `needle`; ASCII needles match whole words.

    Without the word boundary "sum" hits "summary sheet" and the merge macro
    pollutes a SUM search.  Chinese needles have no word boundaries, so they
    keep plain substring matching.
    """
    if not needle:
        return False
    haystack = text.lower()
    if needle.isascii():
        pattern = rf"(?<![a-z0-9]){re.escape(needle)}(?![a-z0-9])"
        return re.search(pattern, haystack) is not None
    return needle in haystack


class HomeScreen(QWidget):
    open_wizard = Signal(str)  # formula name
    open_vba = Signal(str)  # VBA template key
    smart_requested = Signal(str)  # plain-language ask (v2.0.0)

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self._vba_mode = True
        self._build_ui()

    def _build_ui(self) -> None:
        v = QVBoxLayout(self)
        v.setContentsMargins(10, 6, 10, 7)
        v.setSpacing(5)

        self.prompt_label = QLabel()
        self.prompt_label.setWordWrap(True)
        self.prompt_label.setStyleSheet(Style.LABEL_TITLE)
        v.addWidget(self.prompt_label)

        self.search = QLineEdit()
        self.search.setStyleSheet(Style.INPUT)
        self.search.returnPressed.connect(self._on_search)
        v.addWidget(self.search)

        mode_row = QHBoxLayout()
        mode_row.setSpacing(4)
        # VBA automation leads: it is the default view, so its button comes first.
        self.btn_mode_vba = QPushButton()
        self.btn_mode_vba.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_mode_vba.clicked.connect(lambda: self._set_mode(True))
        mode_row.addWidget(self.btn_mode_vba)
        self.btn_mode_formula = QPushButton()
        self.btn_mode_formula.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_mode_formula.clicked.connect(lambda: self._set_mode(False))
        mode_row.addWidget(self.btn_mode_formula)
        mode_row.addStretch(1)
        v.addLayout(mode_row)

        head_row = QHBoxLayout()
        head_row.setSpacing(6)
        self.recom_head = QLabel()
        self.recom_head.setStyleSheet(Style.LABEL)
        head_row.addWidget(self.recom_head)
        head_row.addStretch(1)
        # “File → Recent” style controls: hide / settings / clear live here.
        self.btn_recent_menu = QPushButton()
        self.btn_recent_menu.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_recent_menu.setStyleSheet(Style.BTN_TITLE)
        self.btn_recent_menu.clicked.connect(self._show_recent_menu)
        head_row.addWidget(self.btn_recent_menu)
        v.addLayout(head_row)

        self.list_widget = QListWidget()
        self.list_widget.setStyleSheet(Style.LIST)
        # Cards are always fitted to the viewport width (see _fit_item), so a
        # horizontal scrollbar must never appear in the compact window.
        self.list_widget.setHorizontalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAlwaysOff
        )
        self.list_widget.itemClicked.connect(self._on_card_clicked)
        self.list_widget.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.list_widget.customContextMenuRequested.connect(self._on_card_context_menu)
        v.addWidget(self.list_widget, stretch=1)

    # ---------- runtime text refresh ----------
    def refresh_texts(self) -> None:
        cfg = Config.get()
        lang = cfg.lang
        self.prompt_label.setText(
            tr("vba_home_prompt" if self._vba_mode else "home_prompt", lang=lang)
        )
        self.search.setPlaceholderText(
            tr("vba_home_placeholder" if self._vba_mode else "home_placeholder", lang=lang)
        )
        self.btn_mode_formula.setText(tr("mode_formula", lang=lang))
        self.btn_mode_vba.setText(tr("mode_vba", lang=lang))
        self.btn_recent_menu.setText(tr("recent_manage", lang=lang))
        self.btn_recent_menu.setToolTip(
            tr("recent_hidden_tip", lang=lang)
            if cfg.recent_hidden
            else tr("recent_manage", lang=lang)
        )
        self._sync_mode_buttons()
        self._render_cards("")  # re-render all cards with current lang

    def _set_mode(self, vba: bool) -> None:
        if self._vba_mode == vba:
            return
        self._vba_mode = vba
        self.search.clear()
        self.refresh_texts()

    def _sync_mode_buttons(self) -> None:
        self.btn_mode_formula.setStyleSheet(
            Style.BTN if not self._vba_mode else Style.BTN_GHOST
        )
        self.btn_mode_vba.setStyleSheet(
            Style.BTN if self._vba_mode else Style.BTN_GHOST
        )

    # ---------- search & card rendering ----------
    def _on_search(self) -> None:
        query = self.search.text().strip()
        self._render_cards(query)
        # v2.0.0: Enter also *runs* a plain-language ask — "给A列求和" lands in
        # the cell Excel still has selected.  The cards stay listed below, so a
        # wrong guess costs one click on the wizard instead of a stuck formula.
        if query:
            self.smart_requested.emit(query)

    def show_smart_note(self, text: str) -> None:
        """Gold one-liner above the results: what the smart write just did."""
        item = QListWidgetItem(text)
        item.setFlags(Qt.ItemFlag.NoItemFlags)
        item.setData(Qt.ItemDataRole.ForegroundRole, QColor(_WARN))
        font = item.font()
        font.setBold(True)
        item.setFont(font)
        item.setSizeHint(QSize(1, 24))
        self.list_widget.insertItem(0, item)

    def _render_cards(self, query: str) -> None:
        cfg = Config.get()
        lang = cfg.lang
        self.list_widget.clear()

        # Search always spans formulas *and* VBA templates, regardless of the
        # mode button: typing "拆分" in formula mode must still surface the
        # split macro.  The mode only decides what the empty state lists.
        if query:
            self._render_search_results(query, lang)
            return

        if self._vba_mode:
            self._render_vba_cards(lang)
            return

        recent = [] if cfg.recent_hidden else self._recent_rows()
        self.recom_head.setText(
            tr("home_recent", lang=lang)
            if recent
            else tr("home_all", lang=lang)
        )
        for kind, name in recent:
            self._add_card(kind, name, lang, badge=True, compact=True, recent=True)
        if recent:
            self.list_widget.addItem(self._section_item(tr("home_all", lang=lang)))
        # The full catalogue always lists every formula: the recent block is a
        # shortcut on top of it, it must not take entries away.
        for name in all_formula_names():
            self._add_card("formula", name, lang)

    def _render_search_results(self, query: str, lang: str) -> None:
        rows = self._search_rows(query)
        self.recom_head.setText(tr("search_results", lang=lang))
        if not rows:
            item = QListWidgetItem(tr("search_no_match", lang=lang))
            item.setFlags(Qt.ItemFlag.NoItemFlags)
            self.list_widget.addItem(item)
            return

        for kind, name in rows:
            self._add_card(kind, name, lang, badge=True)

    def _search_rows(self, query: str) -> list[tuple[str, str]]:
        """Formulas and VBA templates ranked together by match strength.

        Score 0 = exact name/title, 1 = name/title contains the query,
        2 = description/tips contain it.  Sorting is stable, so templates and
        formulas keep their registry order within a score.
        """
        needle = query.strip()
        upper = needle.upper().lstrip("=")
        lower = needle.lower()
        formula_names = all_formula_names(include_generic=True)
        template_names = all_template_names()
        scored: list[tuple[int, str, str]] = []

        for name in formula_names:
            if upper and name.upper() == upper:
                scored.append((0, "formula", name))
        for name in template_names:
            template = get_template(name)
            if template is None:
                continue
            titles = {name.lower(), template.zh_title.lower(), template.en_title.lower()}
            if lower in titles:
                scored.append((0, "vba", name))
        for name in template_names:
            template = get_template(name)
            if template is None:
                continue
            heads = f"{template.zh_title} {template.en_title}"
            if lower in name.lower() or _text_has(heads, lower):
                scored.append((1, "vba", name))
        for hit in detect(needle):
            scored.append((1, "formula", hit.formula))
        for name in formula_names:
            if upper and upper in name.upper():
                scored.append((1, "formula", name))
        for name in formula_names:
            formula = get_formula(name)
            if formula is None:
                continue
            text = f"{formula.zh_name} {formula.en_name}"
            if _text_has(text, lower):
                scored.append((2, "formula", name))
        for name in template_names:
            template = get_template(name)
            if template is None:
                continue
            text = " ".join(
                [template.zh_desc, template.en_desc, *template.zh_tips, *template.en_tips]
            )
            if _text_has(text, lower):
                scored.append((2, "vba", name))

        scored.sort(key=lambda row: row[0])
        rows: list[tuple[str, str]] = []
        seen: set[tuple[str, str]] = set()
        for _, kind, name in scored:
            key = (kind, name)
            if key in seen:
                continue
            seen.add(key)
            rows.append((kind, name))
        return rows

    def _render_vba_cards(self, lang: str) -> None:
        recent = [] if Config.get().recent_hidden else self._recent_rows()
        self.recom_head.setText(
            tr("home_recent", lang=lang)
            if recent
            else tr("vba_all", lang=lang)
        )
        for kind, name in recent:
            self._add_card(kind, name, lang, badge=True, compact=True, recent=True)
        if recent:
            self.list_widget.addItem(self._section_item(tr("vba_all", lang=lang)))
        # Every template stays in the full list — see _render_cards.
        for name in all_template_names():
            self._add_card("vba", name, lang)

    @staticmethod
    def _feature(kind: str, name: str):
        """The formula / template object behind a (kind, name) pair, if any."""
        if kind == "formula":
            return get_formula(name)
        if kind == "vba":
            return get_template(name)
        return None

    def _recent_rows(self, limit: int | None = None) -> list[tuple[str, str]]:
        """Recently used features, newest first, each one listed at most once.

        Entries are de-duplicated by the resolved feature object, not by the
        stored string: the same macro can be saved as the registry key
        (“MERGEFOLDERWORKBOOKS”) or the class name (“MergeFolderWorkbooks”),
        and a formula can be stored under an alias (CONCATENATE / CONCAT).
        """
        limit = Config.get().recent_limit if limit is None else limit
        rows: list[tuple[str, str]] = []
        seen: set[int] = set()
        for entry in Config.get().recent_features:
            kind = str(entry.get("kind") or "")
            name = str(entry.get("name") or "")
            feature = self._feature(kind, name)
            if feature is None or id(feature) in seen:
                continue  # retired feature, or already listed above
            seen.add(id(feature))
            rows.append((kind, name))
            if len(rows) >= limit:
                break
        return rows

    def _add_card(
        self,
        kind: str,
        name: str,
        lang: str,
        *,
        badge: bool = False,
        compact: bool = False,
        recent: bool = False,
    ) -> None:
        if kind == "vba":
            template = get_template(name)
            if template is None:
                return
            card = _build_vba_card(template, lang, badge=badge, compact=compact)
        else:
            f = get_formula(name)
            if f is None:
                return
            card = _build_card(f, lang, compact=compact)
        item = QListWidgetItem()
        item.setData(Qt.ItemDataRole.UserRole, name)
        item.setData(CARD_KIND_ROLE, kind)
        if recent:
            item.setData(CARD_RECENT_ROLE, True)
        self.list_widget.addItem(item)
        self.list_widget.setItemWidget(item, card)
        self._fit_item(item, card)

    def _section_item(self, text: str) -> QListWidgetItem:
        """A non-clickable dim heading separating “recent” from “all”."""
        item = QListWidgetItem(text)
        item.setFlags(Qt.ItemFlag.NoItemFlags)
        item.setData(Qt.ItemDataRole.ForegroundRole, QColor(_TEXT_DIM))
        font = item.font()
        font.setBold(True)
        item.setFont(font)
        item.setSizeHint(QSize(1, 22))
        return item

    # ---------- “Recent” menu — the File → Recent logic ----------
    def _recent_menu(self) -> QMenu:
        """Hide / settings / clear, laid out like a “Recent files” dropdown."""
        cfg = Config.get()
        lang = cfg.lang
        menu = QMenu(self)
        hide = menu.addAction(tr("recent_hide", lang=lang))
        hide.setCheckable(True)
        hide.setChecked(cfg.recent_hidden)
        hide.toggled.connect(self._set_recent_hidden)
        menu.addAction(tr("recent_settings", lang=lang), self._recent_settings)
        clear = menu.addAction(tr("recent_clear", lang=lang))
        clear.setEnabled(bool(cfg.recent_features))
        clear.triggered.connect(self._clear_recent)
        return menu

    def _show_recent_menu(self) -> None:
        menu = self._recent_menu()
        # Anchor under the button, like the reference “Recent files” button.
        menu.exec(self.btn_recent_menu.mapToGlobal(self.btn_recent_menu.rect().bottomLeft()))

    def _set_recent_hidden(self, hidden: bool) -> None:
        cfg = Config.get()
        cfg.recent_hidden = hidden
        cfg.save()
        self.refresh_texts()

    def _recent_settings(self) -> None:
        cfg = Config.get()
        lang = cfg.lang
        value, ok = QInputDialog.getInt(
            self,
            tr("recent_settings", lang=lang),
            tr("recent_limit_label", lang=lang),
            cfg.recent_limit,
            1,
            50,
        )
        if not ok:
            return
        cfg.recent_limit = value
        cfg.save()
        self.refresh_texts()

    def _clear_recent(self) -> None:
        Config.get().clear_recent_features()
        self.refresh_texts()

    def _remove_recent(self, kind: str, name: str) -> None:
        Config.get().remove_recent_feature(kind, name)
        self.refresh_texts()

    def _on_card_context_menu(self, pos) -> None:
        """Right-click a “Recent” card → remove just that entry."""
        item = self.list_widget.itemAt(pos)
        if item is None or not item.data(CARD_RECENT_ROLE):
            return
        name = item.data(Qt.ItemDataRole.UserRole)
        kind = item.data(CARD_KIND_ROLE)
        menu = QMenu(self)
        menu.addAction(
            tr("recent_remove", lang=Config.get().lang),
            lambda: self._remove_recent(kind, name),
        )
        menu.exec(self.list_widget.viewport().mapToGlobal(pos))

    def _fit_item(self, item: QListWidgetItem, card: QWidget) -> None:
        """Make a card exactly as wide as the viewport.

        A card's natural sizeHint can be wider than the compact window (long
        example formulas), which used to produce a horizontal scrollbar and
        cut-off text.  Sizing the row to the viewport keeps text wrapped and
        the list scrolling vertically only.
        """
        width = max(120, self.list_widget.viewport().width())
        # Same rule as _refit_cards: never hand the card less than its layout
        # minimum, otherwise the labels get squeezed and the headline is
        # clipped at the top.
        height = max(card.heightForWidth(width), card.minimumSizeHint().height()) + 4
        item.setSizeHint(QSize(width, height))

    def _refit_cards(self) -> None:
        rows: list[tuple[QListWidgetItem, QWidget]] = []
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            card = self.list_widget.itemWidget(item)
            if card is not None:
                rows.append((item, card))
        if not rows:
            return
        width = max(120, self.list_widget.viewport().width())
        heights: list[int] = []
        for _, card in rows:
            # Never go below the layout minimum: giving the card less than it
            # needs squeezes the labels and clips the top of the bold headline
            # (that was the "pressed together" look reported in v1.3.6).
            h = max(card.heightForWidth(width), card.minimumSizeHint().height())
            heights.append(h + 4)  # + the item's 2px top/bottom margin
        # Share any leftover height between the rows (capped) so the headline
        # row gets the breathing room and the list has no empty block below.
        spare = self.list_widget.viewport().height() - sum(heights)
        grow = min(spare // len(rows), 30) if spare > 0 else 0
        for (item, _), h in zip(rows, heights):
            item.setSizeHint(QSize(width, h + grow))

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        # Deferred: the viewport only reaches its final width after layout.
        QTimer.singleShot(0, self._refit_cards)

    def _on_card_clicked(self, item: QListWidgetItem) -> None:
        name = item.data(Qt.ItemDataRole.UserRole)
        if not name:
            return
        kind = item.data(CARD_KIND_ROLE) or (
            "vba" if self._vba_mode else "formula"
        )
        if kind == "vba":
            self.open_vba.emit(name)
        else:
            self.open_wizard.emit(name)

    def apply_style(self) -> None:
        """Re-apply every widget-level stylesheet after a theme change."""
        self.prompt_label.setStyleSheet(Style.LABEL_TITLE)
        self.search.setStyleSheet(Style.INPUT)
        self.recom_head.setStyleSheet(Style.LABEL)
        self.btn_recent_menu.setStyleSheet(Style.BTN_TITLE)
        self.list_widget.setStyleSheet(Style.LIST)
        self._sync_mode_buttons()


def _build_card(f: FormulaBase, lang: str, *, compact: bool = False) -> QWidget:
    card = QWidget()
    card.setObjectName("formulaCard")
    card.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
    # Scope the rules to the card itself.  A bare `QWidget` selector also
    # matched every QLabel inside, so each text line painted its own rounded
    # background and had its own :hover — hovering a description lit up one
    # line at a time.  With `QWidget#formulaCard` only the card reacts, and it
    # highlights as one block.
    card.setStyleSheet(
        f"QWidget#formulaCard {{ background: qlineargradient(x1:0, y1:0, x2:0, y2:1,"
        f" stop:0 {_mix(_BG_CARD, '#FFFFFF', 0.05)}, stop:1 {_mix(_BG_CARD, '#000000', 0.06)});"
        f" border: 1px solid {_BORDER_SOFT}; border-top-color: {_mix(_BORDER_SOFT, '#FFFFFF', 0.25)};"
        f" border-radius: 10px; }}"
        f"QWidget#formulaCard:hover {{ background: {_SURFACE_HOVER};"
        f" border: 1px solid {_ACCENT_HOVER}; }}"
    )
    card.setCursor(Qt.CursorShape.PointingHandCursor)
    v = QVBoxLayout(card)
    v.setContentsMargins(9, 6, 9, 6)
    # Breathing room between the bold headline and the mono example — at 1px
    # the 13px Chinese glyphs and the 11px code line looked glued together.
    v.setSpacing(5)
    # Rows may be given extra height by _refit_cards — keep the two lines
    # together and centre that block instead of stretching a single line.
    v.addStretch(1)

    # One headline row only: the formula name already carries the one-line
    # summary (“VLOOKUP 条件查找”), so the paragraph under it was removed and
    # the freed room goes to this row.
    title = QLabel(f.zh_name if lang == "zh" else f.en_name)
    title.setStyleSheet(
        f"background: transparent; color: {_TEXT}; font-weight: bold; "
        f"font-size: 12px; padding-bottom: 2px;"
    )
    # Let the mouse fall through to the card, so the whole card gets :hover
    # instead of the individual line under the cursor.
    title.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
    v.addWidget(title)

    # compact=True (the “Recent” section) keeps only the headline: the row is a
    # shortcut, and the small example line is what made those rows heavy.
    if not compact:
        example_text = (f.zh_example if lang == "zh" else f.en_example) or f.zh_example
        example = QLabel(example_text)
        example.setStyleSheet(
            f"background: transparent; color: {_TEXT_DIM}; "
            f"font-family: Consolas; font-size: 11px;"
        )
        example.setWordWrap(True)
        example.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        v.addWidget(example)
    v.addStretch(1)
    return card


def _build_vba_card(t, lang: str, *, badge: bool = False, compact: bool = False) -> QWidget:
    card = QWidget()
    card.setObjectName("formulaCard")
    card.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
    card.setStyleSheet(
        f"QWidget#formulaCard {{ background: qlineargradient(x1:0, y1:0, x2:0, y2:1,"
        f" stop:0 {_mix(_BG_CARD, '#FFFFFF', 0.05)}, stop:1 {_mix(_BG_CARD, '#000000', 0.06)});"
        f" border: 1px solid {_BORDER_SOFT}; border-top-color: {_mix(_BORDER_SOFT, '#FFFFFF', 0.25)};"
        f" border-radius: 10px; }}"
        f"QWidget#formulaCard:hover {{ background: {_SURFACE_HOVER};"
        f" border: 1px solid {_ACCENT_HOVER}; }}"
    )
    card.setCursor(Qt.CursorShape.PointingHandCursor)
    v = QVBoxLayout(card)
    v.setContentsMargins(9, 6, 9, 6)
    v.setSpacing(5)
    v.addStretch(1)

    title_text = t.zh_title if lang == "zh" else t.en_title
    if badge:
        title_text = f"VBA · {title_text}"
    title = QLabel(title_text)
    title.setStyleSheet(
        f"background: transparent; color: {_TEXT}; font-weight: bold; "
        f"font-size: 12px; padding-bottom: 2px;"
    )
    title.setWordWrap(True)
    title.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
    v.addWidget(title)

    if not compact:
        level = tr(f"vba_level_{t.level}", lang=lang)
        desc_text = t.zh_desc if lang == "zh" else t.en_desc
        desc = QLabel(f"{level} · {desc_text}")
        desc.setStyleSheet(f"background: transparent; color: {_TEXT_DIM}; font-size: 11px;")
        desc.setWordWrap(True)
        desc.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, True)
        v.addWidget(desc)
    v.addStretch(1)
    return card


# ==========================================================================
# Wizard screen — step by step parameter input
# ==========================================================================
class WizardScreen(QWidget):
    prev = Signal()
    next_ready = Signal()
    done = Signal()
    cancelled = Signal()

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.formula: FormulaBase | None = None
        self.steps: list[Any] = []  # ArgStep
        self.values: dict[str, str] = {}
        # key → {'workbook','path','sheet','address','ref','text'} for args
        # filled by the Excel pick, so the formula can add a [Book] prefix
        # when the pick lives in another workbook.
        self._picked: dict[str, dict] = {}
        self.current = 0
        self._next_slot: Any = None  # slot currently wired to btn_next
        # Live, non-blocking cell picking (see _pick_from_excel):
        #   _pick_awaiting=True → the poll timer below watches Excel's selection
        self._pick_awaiting = False
        self._pick_mode = "cell"
        self._pick_base: dict | None = None   # {'sheet','address','ref'} at entry
        self._pick_last: str | None = None    # previous poll result (debounce)
        self._pick_ticks = 0
        self._pick_pressed = False            # left button seen down since enter
        self._pick_click_done = False         # a full click (down→up) completed
        self._pick_ignore_up = False          # up from a down that crossed a rebase
        self._pick_minimized = False  # did we minimise the window for pick mode?
        self._pick_timer = QTimer(self)
        self._pick_timer.setInterval(200)  # 200 ms → a click is captured in ~400 ms
        self._pick_timer.timeout.connect(self._poll_pick)
        # Passive watcher: mirrors selections made directly in Excel even
        # when the user never presses “Pick cell” / “Pick range”.
        self._watch_last: str = ""
        self._watch_timer = QTimer(self)
        self._watch_timer.setInterval(400)
        self._watch_timer.timeout.connect(self._poll_external_pick)
        self._watch_timer.start()
        self._build_ui()

    def _poll_external_pick(self) -> None:
        """Adopt a cell/range the user selected directly in Excel."""
        if not self.isVisible() or self._pick_awaiting or not self.steps:
            return
        step = self.steps[self.current]
        if step.kind not in ("cell", "range"):
            return
        if self.input_line.hasFocus():
            return  # the user is typing a reference by hand — don't clobber
        bridge = getattr(self.window(), "bridge", None)
        if bridge is None or not bridge.is_connected():
            return
        try:
            snap = bridge.read_selection(step.kind)
        except Exception:
            return
        ref = str((snap or {}).get("ref") or "")
        if not ref or ref == self._watch_last:
            return
        self._watch_last = ref
        self._apply_external_pick(snap)

    def _apply_external_pick(self, snap: dict) -> None:
        """Like _apply_pick, but never steals focus back from Excel."""
        ref = str(snap.get("ref") or "")
        if not ref:
            return
        step = self.steps[self.current]
        self.input_line.setText(ref)
        self.values[step.key] = ref
        if snap.get("workbook"):
            self._picked[step.key] = {**snap, "text": ref}
        else:
            self._picked.pop(step.key, None)
        self.warn_label.setText("")

    def _build_ui(self) -> None:
        outer = QVBoxLayout(self)
        outer.setContentsMargins(10, 6, 10, 7)
        outer.setSpacing(4)

        # Scroll area holds everything except the bottom button row, so the
        # tips / hints area can scroll when the window is too small to show
        # them all at once.  The button row stays pinned to the bottom.
        self._scroll = QScrollArea()
        self._scroll.setWidgetResizable(True)
        self._scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        self._scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)

        scroll_host = QWidget()
        v = QVBoxLayout(scroll_host)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(4)

        self.step_title = QLabel()
        self.step_title.setStyleSheet(Style.LABEL_STEP)
        v.addWidget(self.step_title)

        self.zh_label = QLabel()
        self.zh_label.setStyleSheet(Style.LABEL)
        self.zh_label.setWordWrap(True)
        v.addWidget(self.zh_label)

        self.en_label = QLabel()
        self.en_label.setStyleSheet(Style.LABEL)
        self.en_label.setWordWrap(True)
        v.addWidget(self.en_label)

        self.input_line = QLineEdit()
        self.input_line.setStyleSheet(Style.INPUT)
        self.input_line.returnPressed.connect(self._on_next)
        v.addWidget(self.input_line)

        self.input_combo = _WidePopupComboBox()
        self.input_combo.setStyleSheet(Style.INPUT)
        self.input_combo.setVisible(False)
        v.addWidget(self.input_combo)

        pick_row = QHBoxLayout()
        self.btn_pick_cell = QPushButton()
        self.btn_pick_cell.setStyleSheet(Style.BTN_GHOST)
        self.btn_pick_cell.clicked.connect(lambda: self._pick_from_excel("cell"))
        pick_row.addWidget(self.btn_pick_cell)
        self.btn_pick_range = QPushButton()
        self.btn_pick_range.setStyleSheet(Style.BTN_GHOST)
        self.btn_pick_range.clicked.connect(lambda: self._pick_from_excel("range"))
        pick_row.addWidget(self.btn_pick_range)
        pick_row.addStretch(1)
        v.addLayout(pick_row)

        self.hint_label = QLabel()
        self.hint_label.setStyleSheet(Style.LABEL_TIP)
        self.hint_label.setWordWrap(True)
        v.addWidget(self.hint_label)

        self.warn_label = QLabel()
        self.warn_label.setStyleSheet(Style.LABEL_WARN)
        self.warn_label.setWordWrap(True)
        v.addWidget(self.warn_label)

        # tips for this formula
        self.tips_label = QLabel()
        self.tips_label.setStyleSheet(Style.LABEL_TIP)
        self.tips_label.setWordWrap(True)
        self.tips_label.setVisible(False)
        v.addWidget(self.tips_label)

        v.addStretch(1)

        self._scroll.setWidget(scroll_host)
        outer.addWidget(self._scroll, stretch=1)

        # bottom buttons (outside scroll area → always visible)
        bottom = QHBoxLayout()
        self.btn_cancel = QPushButton()
        self.btn_cancel.setStyleSheet(Style.BTN_GHOST)
        self.btn_cancel.clicked.connect(self.cancelled.emit)
        bottom.addWidget(self.btn_cancel)
        self.btn_example = QPushButton()
        self.btn_example.setStyleSheet(Style.BTN_GHOST)
        self.btn_example.setVisible(False)
        # One button, two actions: open the shipped workbook, or copy it out.
        self._example_menu = QMenu(self)
        self._act_example_preview = self._example_menu.addAction("")
        self._act_example_preview.triggered.connect(self._preview_example)
        self._act_example_download = self._example_menu.addAction("")
        self._act_example_download.triggered.connect(self._download_example)
        self.btn_example.setMenu(self._example_menu)
        bottom.addWidget(self.btn_example)
        bottom.addStretch(1)
        self.btn_prev = QPushButton()
        self.btn_prev.setStyleSheet(Style.BTN_GHOST)
        self.btn_prev.clicked.connect(self._on_prev)
        bottom.addWidget(self.btn_prev)
        self.btn_next = QPushButton()
        self.btn_next.setStyleSheet(Style.BTN)
        bottom.addWidget(self.btn_next)
        outer.addLayout(bottom)

    # ---------- wizard flow ----------
    def start(self, formula_name: str) -> None:
        f = get_formula(formula_name)
        if not f:
            return
        self.formula = f
        # Excel's own flow: first choose the cell that will hold the formula,
        # then fill in the arguments.  The output cell is a wizard-only step
        # (key "__output__") and is never passed to FormulaBase.build() as an
        # argument.
        self.steps = [self._output_step()] + f.args()
        self.values = {s.key: s.default for s in self.steps}
        self._picked = {}
        self.current = 0
        self._watch_last = ""
        self._prefill_output()
        self._render_step()
        self._render_tips()
        self._sync_example_menu()

    def _prefill_output(self) -> None:
        """Start from the cell Excel already has selected.

        If the user is sitting on a cell when the wizard opens, step 1 shows
        it and Next works immediately.  Re-picking with “Pick cell” simply
        overwrites it.
        """
        bridge = getattr(self.window(), "bridge", None)
        if bridge is None or not bridge.is_connected():
            return
        try:
            snap = bridge.read_selection("cell")
        except Exception:
            return
        if not snap or not snap.get("ref"):
            return
        ref = str(snap["ref"])
        self.values["__output__"] = ref
        if snap.get("workbook"):
            self._picked["__output__"] = {**snap, "text": ref}

    def _output_step(self) -> ArgStep:
        """Step 1 for every formula: where the formula should be written.

        Mirrors Excel's own flow (click the target cell first).  Optional —
        leaving it empty writes into whichever cell Excel has active.
        """
        return ArgStep(
            key="__output__",
            zh_label="① 输出单元格",
            en_label="① Output cell",
            zh_hint="公式将写入这个单元格，点击 Excel 中的目标单元格选择；留空则写入当前活动单元格",
            en_hint=(
                "The formula will be written here — pick the target cell in "
                "Excel; leave empty to use the active cell"
            ),
            default="",
            kind="cell",
        )

    def _render_tips(self) -> None:
        cfg = Config.get()
        lang = cfg.lang
        if not self.formula:
            return
        tips = self.formula.zh_tips if lang == "zh" else self.formula.en_tips
        if tips:
            self.tips_label.setText("📘 " + "\n".join(f"• {t}" for t in tips))
            self.tips_label.setVisible(True)
        else:
            self.tips_label.setVisible(False)

    def _render_step(self) -> None:
        cfg = Config.get()
        lang = cfg.lang
        total = len(self.steps)
        step = self.steps[self.current]

        title_text = tr("wizard_step", lang=lang, cur=self.current + 1, tot=total,
                        title=step.zh_label if lang == "zh" else step.en_label)
        self.step_title.setText(title_text)
        self.zh_label.setText(step.zh_hint)
        self.en_label.setText(step.en_hint)

        value = self.values.get(step.key, step.default)
        self.input_line.setText(value)
        self.input_line.setVisible(step.kind in ("cell", "range", "text", "number"))

        if step.kind == "choice" and step.choices:
            self.input_combo.clear()
            for zh, en in step.choices:
                self.input_combo.addItem(zh if lang == "zh" else en, zh if lang == "zh" else en)
            # try to match current value
            idx = self.input_combo.findData(value)
            if idx >= 0:
                self.input_combo.setCurrentIndex(idx)
            self.input_combo.setVisible(True)
        else:
            self.input_combo.setVisible(False)

        # reset any pending pick state when moving to a new step
        self.cancel_pick()
        self.btn_pick_cell.setVisible(step.kind == "cell")
        self.btn_pick_range.setVisible(step.kind == "range")
        self.hint_label.setText(step.zh_hint if lang == "zh" else step.en_hint)
        self.warn_label.setText(step.zh_warning if lang == "zh" else step.en_warning)

        # prev button only when not on first
        self.btn_prev.setEnabled(self.current > 0)

        # next button label: "下一步" on every step (last step emits
        # next_ready → preview page, Preview has the actual write button)
        self.btn_next.setText(tr("wizard_next", lang=lang))
        if self.current == total - 1:
            self._connect_next(self._on_done)
        else:
            self._connect_next(self._on_next)

        self._refresh_static_texts()

    def _connect_next(self, slot) -> None:
        """Wire btn_next to exactly one slot.

        Note: a bare self.btn_next.disconnect() raises TypeError in PySide6
        (“not enough arguments”) and disconnects NOTHING — doing that on every
        _render_step() piled up one extra _on_next per step, so a single click
        then jumped several steps at once.  Track the slot we wired instead.
        """
        if self._next_slot is not None:
            try:
                self.btn_next.clicked.disconnect(self._next_slot)
            except (TypeError, RuntimeError):
                pass
        self._next_slot = slot
        self.btn_next.clicked.connect(slot)

    def _refresh_static_texts(self) -> None:
        cfg = Config.get()
        lang = cfg.lang
        self.btn_cancel.setText(tr("wizard_cancel", lang=lang))
        # The back button sits left of “Next”; it must always be labelled —
        # it was created and wired but never given text, so it showed blank.
        self.btn_prev.setText(tr("wizard_prev", lang=lang))
        self._sync_example_menu()
        self._update_pick_buttons()

    # ---------- bundled example ----------
    def _example_key(self) -> str:
        return self.formula.name if self.formula else ""

    def _sync_example_menu(self) -> None:
        """Show the example button only for features that ship a workbook."""
        if getattr(self, "btn_example", None) is None:
            return
        lang = Config.get().lang
        key = self._example_key()
        example = get_example(key) if key else None
        self.btn_example.setVisible(example is not None and has_example(key))
        if example is None:
            return
        self.btn_example.setText(tr("example_button", lang=lang))
        self._act_example_preview.setText(tr("example_preview", lang=lang))
        self._act_example_download.setText(tr("example_download", lang=lang))
        self.btn_example.setToolTip(example.zh_summary if lang == "zh" else example.en_summary)

    def _preview_example(self) -> None:
        lang = Config.get().lang
        try:
            preview_example(self._example_key())
        except OSError:
            self.warn_label.setText(tr("example_missing", lang=lang))
        else:
            self.warn_label.setText("")

    def _download_example(self) -> None:
        lang = Config.get().lang
        key = self._example_key()
        if not has_example(key):
            self.warn_label.setText(tr("example_missing", lang=lang))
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
            self.warn_label.setText(tr("example_missing", lang=lang))
            return
        self.warn_label.setText(tr("example_saved", lang=lang, path=str(target)))

    def _current_value(self) -> str:
        step = self.steps[self.current]
        if step.kind == "choice":
            return self.input_combo.currentData() or self.input_combo.currentText()
        return self.input_line.text()

    def _on_prev(self) -> None:
        if self.current > 0:
            self.current -= 1
            self._render_step()

    def _on_next(self) -> None:
        step = self.steps[self.current]
        val = self._current_value()
        err = step.validator(val)
        if err:
            Config.get()
            self.warn_label.setText(err)
            return
        self.values[step.key] = val
        if self.current < len(self.steps) - 1:
            self.current += 1
            self._render_step()

    def _on_done(self) -> None:
        # save last step value too
        step = self.steps[self.current]
        val = self._current_value()
        err = step.validator(val)
        if err:
            self.warn_label.setText(err)
            return
        self.values[step.key] = val
        self.next_ready.emit()

    def _pick_from_excel(self, mode: str) -> None:
        """Live, non-blocking cell pick — one selection in Excel confirms it.

        Flow:
          1. Click “Pick cell / Pick range” → we **minimise the sidecar** so
             Excel is fully in front and clickable, and start a 200 ms poll.
          2. The user may freely switch worksheets first (that counts as
             navigation, not a selection).  Once they click / drag-select the
             target and **release the mouse**, the address is filled in and the
             window pops back by itself — no “confirm” click needed.
          3. The button doubles as a manual “read now” fallback (used when the
             poll times out, e.g. the target cell was already selected).

        Why minimise instead of staying on top: an always-on-top frameless
        window physically sits over Excel and intercepts the click.
        Minimising is safe since v1.2.2 removed the Qt.Tool flag (there is a
        taskbar button, so the window can always be restored).
        """
        cfg = Config.get()
        lang = cfg.lang

        # ---- manual read (second click, or after the poll timed out) ----
        if self._pick_awaiting:
            self._read_pick_result(lang)
            return

        # ---- enter pick mode ----
        bridge = self.window().bridge  # type: ignore[attr-defined]
        if not bridge.is_connected():
            self.warn_label.setText(tr("diag_conn_fail", lang=lang))
            return

        self._pick_awaiting = True
        self._pick_mode = mode
        self._pick_base = bridge.read_selection(mode)
        self._pick_last = None
        self._pick_ticks = 0
        self._pick_pressed = False
        self._pick_click_done = False
        self._pick_ignore_up = False
        self._update_pick_buttons()
        self.warn_label.setText(tr("pick_mode_active", lang=lang))
        # Get the sidecar out of the way so Excel receives the click cleanly.
        self._minimise_for_pick()
        self._pick_timer.start()

    def _minimise_for_pick(self) -> None:
        win = self.window()
        if win is not None and not win.isMinimized():
            self._pick_minimized = True
            win.showMinimized()

    def _restore_window(self) -> None:
        """Bring the sidecar back after pick mode (no-op if we did not minimise)."""
        if not self._pick_minimized:
            return
        self._pick_minimized = False
        win = self.window()
        if win is None:
            return
        win.showNormal()
        win.raise_()
        win.activateWindow()

    def _read_pick_result(self, lang: str) -> None:
        """Read Excel's current selection once and fill it in."""
        bridge = self.window().bridge  # type: ignore[attr-defined]
        snap = bridge.read_selection(self._pick_mode)
        if snap:
            self._apply_pick(snap)
        else:
            self.cancel_pick()
            self.warn_label.setText(tr("diag_conn_fail", lang=lang))

    def _poll_pick(self) -> None:
        """QTimer tick: capture the selection once the user has finished choosing.

        Guards (learned from real use):
          * **button must be up** — dragging from B to D pauses on B:B long enough
            for a poll to fire; confirming there freezes one column and popping
            the window mid-drag aborts the drag altogether.
          * **address stable across two polls** — a click confirms in ~400 ms.
          * **worksheet switch is navigation, never a pick** — clicking another
            tab re-baselines the selection.  Rebasing also resets
            _pick_pressed so a “click done” that originated from the tab-click
            cannot leak into the new sheet and confirm A1 by accident.
          * **click-done confirms** — a full down→up after the sheet is
            stable always means “I want whatever is selected right now”.
            Rebase clears click_done so tab-click down→up on a new sheet
            cannot leak through and confirm Excel's auto-A1.
        """
        lang = Config.get().lang
        if not self.isVisible():
            self.cancel_pick()
            return
        self._pick_ticks += 1
        if self._pick_ticks > 150:  # 150 * 200 ms = 30 s
            self._pick_timer.stop()
            self._restore_window()
            self._pick_awaiting = True
            self._update_pick_buttons()
            self.warn_label.setText(tr("pick_no_change", lang=lang))
            return

        bridge = self.window().bridge  # type: ignore[attr-defined]
        snap = bridge.read_selection(self._pick_mode)

        down = _left_button_down()
        if down:
            self._pick_pressed = True
        else:
            if self._pick_pressed:
                # A real up event — was this press started before a rebase?
                self._pick_pressed = False
                if self._pick_ignore_up:
                    self._pick_ignore_up = False
                    # tab-click up → suppress click_done
                else:
                    self._pick_click_done = True
            else:
                # No up event (pressed was already False).  If a tab down
                # crossed a rebase but its up has already passed without a
                # press being armed, the ignore flag has done its job.
                self._pick_ignore_up = False

        if snap is None:
            return
        sig = snap["ref"]
        base = self._pick_base
        if base is None:
            self._pick_base = snap
            self._pick_last = sig
            return
        if (snap.get("workbook"), snap["sheet"]) != (
            base.get("workbook"),
            base["sheet"],
        ):
            # Worksheet switch → navigation.  Re-baseline AND discard any
            # in-flight press / click-done — otherwise the down→up on the
            # tab itself would confirm whatever cell Excel auto-selected
            # (typically A1) on the new sheet.  When the rebase happens
            # while the button is still held down, the subsequent up must
            # also be suppressed (_pick_ignore_up) — that up belongs to
            # the tab click, not to the user choosing a range on the new
            # sheet.
            self._pick_base = snap
            self._pick_last = sig
            self._pick_pressed = False
            self._pick_click_done = False
            self._pick_ignore_up = bool(down)
            return
        if down:
            self._pick_last = sig  # mid-drag: wait for the button to come up
            return
        if sig != self._pick_last:
            self._pick_last = sig  # changed this tick → require one stable poll
            return

        # Reached here: same sheet, button up, address stable.
        # Both paths confirm:
        #   (a) sig differs from base → user picked a new range
        #   (b) click_done is True   → user actively clicked/repicked the
        #       current selection (even if it equals base — they entered
        #       pick mode already on that range, or switched sheets and
        #       clicked the rebase cell).  Rebase already cleared
        #       click_done so tab-click down→up on the new sheet cannot
        #       leak through.
        if sig != base["ref"] or self._pick_click_done:
            self._apply_pick(snap)

    def _apply_pick(self, snap: dict) -> None:
        addr = str(snap.get("ref") or "")
        if not addr:
            return
        self.cancel_pick()  # stops the timer and restores the window
        self._watch_last = addr
        self.input_line.setText(addr)
        key = self.steps[self.current].key
        self.values[key] = addr
        if snap.get("workbook"):
            self._picked[key] = {**snap, "text": addr}
        else:
            self._picked.pop(key, None)
        self.warn_label.setText("")

    def args_for_target(self, target_workbook: str = "", target_path: str = "") -> dict:
        """Args with picked refs workbook-qualified for the target workbook.

        A pick from another file must become ``'[Book.xlsx]Sheet2'!B:D`` —
        Excel would otherwise look up ``Sheet2`` inside the host workbook.
        Text the user hand-edited is left alone.
        """
        args = dict(self.values)
        for key, meta in self._picked.items():
            if key == "__output__":  # write target, not a formula argument
                continue
            if key not in args or args[key] != meta.get("text"):
                continue
            args[key] = _render_picked_ref(meta, target_workbook, target_path)
        return args

    def cancel_pick(self) -> None:
        """Leave pick mode: stop polling and restore the normal window state."""
        self._pick_timer.stop()
        self._restore_window()
        self._pick_awaiting = False
        self._pick_base = None
        self._pick_last = None
        self._pick_ticks = 0
        self._pick_pressed = False
        self._pick_click_done = False
        self._pick_ignore_up = False
        self._update_pick_buttons()

    def _update_pick_buttons(self) -> None:
        lang = Config.get().lang
        if self._pick_awaiting:
            self.btn_pick_cell.setText(tr("pick_read_now", lang=lang))
            self.btn_pick_range.setText(tr("pick_read_now", lang=lang))
        else:
            self.btn_pick_cell.setText(tr("wizard_pick_cell", lang=lang))
            self.btn_pick_range.setText(tr("wizard_pick_range", lang=lang))

    def apply_style(self) -> None:
        """Re-apply every widget-level stylesheet after a theme change."""
        self.step_title.setStyleSheet(Style.LABEL_STEP)
        self.zh_label.setStyleSheet(Style.LABEL)
        self.en_label.setStyleSheet(Style.LABEL)
        self.input_line.setStyleSheet(Style.INPUT)
        self.input_combo.setStyleSheet(Style.INPUT)
        self.btn_pick_cell.setStyleSheet(Style.BTN_GHOST)
        self.btn_pick_range.setStyleSheet(Style.BTN_GHOST)
        self.hint_label.setStyleSheet(Style.LABEL_TIP)
        self.warn_label.setStyleSheet(Style.LABEL_WARN)
        self.tips_label.setStyleSheet(Style.LABEL_TIP)
        self.btn_cancel.setStyleSheet(Style.BTN_GHOST)
        self.btn_prev.setStyleSheet(Style.BTN_GHOST)
        self.btn_next.setStyleSheet(Style.BTN)

    def refresh_texts(self) -> None:
        self._refresh_static_texts()
        if self.formula:
            self._render_step()
            self._render_tips()


# ==========================================================================
# Preview screen — show generated formula, write to Excel, or copy
# ==========================================================================
def _is_iferror_fallback(suggestion) -> bool:
    """True for the generic '找不到时显示空白' IFERROR wrapper card.

    That card is a last-resort fallback: it hides the error instead of fixing
    the formula, so it must always be the LAST option no matter which formula
    produced the hints.
    """
    fix = getattr(suggestion, "zh_fix", None) or getattr(suggestion, "en_fix", None) or ""
    return fix.strip().lstrip("=").strip().upper().startswith("IFERROR(")


def _order_suggestion_cards(cards: list[tuple[str, Any]]) -> list[tuple[str, Any]]:
    """One-click fixes first, plain info notes after, IFERROR fallback last."""
    return sorted(
        cards,
        key=lambda item: (
            1 if _is_iferror_fallback(item[1]) else 0,
            0
            if (getattr(item[1], "zh_fix", None) or getattr(item[1], "en_fix", None))
            else 1,
            0 if item[0] == "post" else 1,
        ),
    )


class PreviewScreen(QWidget):
    write_requested = Signal()
    copy_requested = Signal()
    go_home = Signal()
    back_requested = Signal()

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.formula: FormulaBase | None = None
        self.generated: str = ""  # body without =
        self.write_target: str = ""  # picked output cell, e.g. Sheet1!R2
        self._applied_fix: str = ""  # non-empty once user clicked 一键套用
        self._build_ui()

    def set_write_target(self, ref: str) -> None:
        self.write_target = ref or ""
        self.refresh_texts()

    def render_diagnostics(self, wizard_args: dict[str, str] | None = None) -> None:
        """Render suggestion cards for the current formula.

        Merges TWO kinds of hints:
          1. suggest()   — pre-write "health check" hints based on formula
             shape alone (approximation-match warning, cross-file ref, ...).
          2. diagnose()  — post-write actual Excel errors, if the cell
             currently has an error value.
        Called whenever the preview body, write result, or language changes.
        """
        cfg = Config.get()
        lang = cfg.lang
        self._clear_diag_cards()

        pre_hints: list[Any] = []
        post_hints: list[Any] = []
        error: str | None = None

        if self.formula and self.generated:
            bridge = getattr(self.window(), "bridge", None)
            # ① Pre-write hints — shape checks + proactive Excel probe (bridge)
            # Skipped once a fix has been applied: the wizard args still describe
            # the pre-fix formula, so re-running would resurrect stale warnings.
            merged_args = dict(wizard_args or {})
            if not self._applied_fix:
                pre_hints = self.formula.suggest(
                    self.generated, bridge=bridge, **merged_args
                )
                absolute = probe.abs_range_fix(self.generated)
                if absolute is not None:
                    fixed, refs = absolute
                    joined = "、".join(refs)
                    pre_hints.append(
                        fbase.Suggestion(
                            zh_title="区域未用 $ 锁定，填充公式时可能错位",
                            en_title="Ranges are not fully absolute and may shift when filled",
                            zh_detail=(
                                f"检测到 {joined} 仍有相对行或列。向下、向右拖动公式时，"
                                "查找表或条件区域会跟着移动，导致后面的结果出错。"
                            ),
                            en_detail=(
                                f"{', '.join(refs)} still contain relative rows or columns. "
                                "Filling the formula down or across can shift the intended range."
                            ),
                            zh_fix=fixed,
                            en_fix=fixed,
                            zh_plan=f"把 {joined} 的行列都加上 $，固定区域；其他内容不变。",
                            en_plan=f"Fully anchor {', '.join(refs)} with $; leave everything else unchanged.",
                        )
                    )

            # ② Post-write errors — only if Excel actually holds the formula
            if bridge and bridge.is_connected():
                addr_to_check = self.write_target
                if not addr_to_check:
                    # no pick — fallback to the active cell
                    try:
                        snap = bridge.read_selection("cell") or {}
                        addr_to_check = str(snap.get("ref") or "")
                    except Exception:
                        addr_to_check = ""
                if addr_to_check:
                    try:
                        error = bridge.get_cell_error(addr_to_check)
                    except Exception:
                        error = None
                    if error:
                        post_hints = self.formula.diagnose(
                            self.generated, error, bridge=bridge, **merged_args
                        )

        # Merge and show — cards that CAN be applied in one click always come
        # first, otherwise they get pushed below the fold by info-only notes
        # and users never discover the 一键套用 button. The generic IFERROR
        # fallback is always the LAST option (it masks the error rather than
        # fixing the formula), for every formula type.
        all_cards: list[tuple[str, Any]] = []  # (section_label, suggestion)
        for s in pre_hints:
            all_cards.append(("pre", s))
        for s in post_hints:
            all_cards.append(("post", s))
        all_cards = _order_suggestion_cards(all_cards)

        if not all_cards:
            # Formula is clean (no pre-hints AND Excel computes fine)
            status_ok = tr("wizard_ok", lang=lang)
            if self.write_target:
                status_ok = tr("preview_ready", lang=lang, addr=self.write_target)
            self.status_label.setText(status_ok)
            self.diag_head.setVisible(False)
            self.diag_scroll.setVisible(False)
            return

        # Determine head and section labels by which side has cards
        head_parts: list[str] = []
        if pre_hints:
            head_parts.append(tr("diag_precheck", lang=lang))
        if post_hints:
            head_parts.append(tr("diag_title", lang=lang) + f"：{error}")
        self.diag_head.setText(" · ".join(head_parts))
        self.diag_head.setVisible(True)

        pre_idx = post_idx = 1
        for section, s in all_cards:
            idx = pre_idx if section == "pre" else post_idx
            card = self._build_suggestion_card(s, idx, lang, section)
            self._diag_layout.addWidget(card)
            if section == "pre":
                pre_idx += 1
            else:
                post_idx += 1
        self._diag_layout.addStretch(1)
        self.diag_scroll.setVisible(True)

        # Status reflects the most urgent side — AND matches how many fix
        # buttons actually exist (no "click Apply" lie if there's nothing to click)
        has_fix = any(
            (getattr(s, "zh_fix", None) or getattr(s, "en_fix", None))
            for _, s in all_cards
        )
        if post_hints:
            self.status_label.setText(
                tr("diag_fix_prompt" if has_fix else "diag_post_no_fix", lang=lang)
            )
        elif pre_hints:
            self.status_label.setText(
                tr("diag_precheck_prompt" if has_fix else "diag_info_only", lang=lang)
            )
        else:
            self.status_label.setText(tr("wizard_ok", lang=lang))

    def _build_ui(self) -> None:
        v = QVBoxLayout(self)
        v.setContentsMargins(10, 6, 10, 7)
        v.setSpacing(5)

        self.title = QLabel()
        self.title.setStyleSheet(Style.LABEL_TITLE)
        v.addWidget(self.title)

        self.preview_box = QLabel()
        self.preview_box.setStyleSheet(Style.PREVIEW_BOX)
        self.preview_box.setWordWrap(True)
        v.addWidget(self.preview_box)

        self.status_label = QLabel()
        self.status_label.setStyleSheet(Style.LABEL)
        v.addWidget(self.status_label)

        # diagnostic section
        self.diag_head = QLabel()
        self.diag_head.setStyleSheet(f"color: {_WARN}; font-weight: bold; padding-top: 6px;")
        self.diag_head.setVisible(False)
        v.addWidget(self.diag_head)

        self.diag_scroll = QScrollArea()
        self.diag_scroll.setWidgetResizable(True)
        self.diag_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.diag_scroll.setStyleSheet(
            f"QScrollBar:vertical {{ background: transparent; width: 8px; }}"
            f"QScrollBar::handle:vertical {{ background: {_WARN}; border-radius: 4px; }}"
        )
        self._diag_host = QWidget()
        self._diag_layout = QVBoxLayout(self._diag_host)
        self._diag_layout.setContentsMargins(0, 0, 0, 0)
        self._diag_layout.setSpacing(8)
        self.diag_scroll.setWidget(self._diag_host)
        self.diag_scroll.setVisible(False)
        v.addWidget(self.diag_scroll, 1)

        v.addStretch(0)  # stop the fix cards from stretching into bottom buttons

        bottom = QHBoxLayout()
        btn_home = QPushButton()
        btn_home.setStyleSheet(Style.BTN_GHOST)
        btn_home.clicked.connect(self.go_home.emit)
        bottom.addWidget(btn_home)
        bottom.addStretch(1)
        btn_copy = QPushButton()
        btn_copy.setStyleSheet(Style.BTN_GHOST)
        btn_copy.clicked.connect(self.copy_requested.emit)
        bottom.addWidget(btn_copy)
        btn_back = QPushButton()
        btn_back.setStyleSheet(Style.BTN_GHOST)
        btn_back.clicked.connect(self.back_requested.emit)
        bottom.addWidget(btn_back)
        self.btn_write = QPushButton()
        self.btn_write.setStyleSheet(Style.BTN)
        self.btn_write.clicked.connect(self.write_requested.emit)
        bottom.addWidget(self.btn_write)
        v.addLayout(bottom)

        self._btn_home_ref = btn_home
        self._btn_copy_ref = btn_copy
        self._btn_back_ref = btn_back

    # ---------- runtime ----------
    def set_formula(self, formula_name: str, generated_body: str, wizard_args: dict[str, str] | None = None) -> None:
        f = get_formula(formula_name)
        if not f:
            return
        self.formula = f
        self.generated = generated_body
        self._applied_fix = ""  # new formula → previous fix no longer applies
        self._wizard_args = dict(wizard_args or {})
        self.refresh_texts()

    def _clear_diag_cards(self) -> None:
        while self._diag_layout.count():
            item = self._diag_layout.takeAt(0)
            w = item.widget()
            if w is not None:
                w.setParent(None)
                w.deleteLater()

    def _build_suggestion_card(
        self, s: Any, idx: int, lang: str, section: str = "pre"
    ) -> QWidget:
        # Pre-write hints = warm gold; post-write errors = redder alert
        if section == "post":
            frame = "#E74C3C"
            bg = "rgba(231, 76, 60, 14)"
            icon = "🚨"
        else:
            frame = _WARN
            bg = "rgba(255, 210, 122, 10)"
            icon = "💡"

        card = QWidget()
        card.setStyleSheet(
            f"QWidget {{ background: {bg}; border: 1px solid {frame}; "
            f"border-radius: 6px; }}"
        )
        cl = QVBoxLayout(card)
        cl.setContentsMargins(10, 8, 10, 8)
        cl.setSpacing(4)

        # --- Section badge (pre vs post) ---
        if section == "post":
            badge_text = tr("diag_section_post", lang=lang)
        else:
            badge_text = tr("diag_section_pre", lang=lang)
        badge = QLabel(badge_text)
        badge.setStyleSheet(
            f"color: {frame}; font-size: 10px; font-weight: bold; "
            f"padding: 1px 6px; border: 1px solid {frame}; border-radius: 8px;"
        )
        badge.setAlignment(Qt.AlignmentFlag.AlignRight)
        cl.addWidget(badge)

        # --- Title (cause) ---
        title = s.zh_title if lang == "zh" else s.en_title
        title_label = QLabel(f"{icon} 方案 {idx} · {title}")
        title_label.setStyleSheet(f"color: {frame}; font-weight: bold;")
        cl.addWidget(title_label)

        # --- Detail (why it's wrong) ---
        detail = s.zh_detail if lang == "zh" else s.en_detail
        if detail:
            detail_label = QLabel(detail)
            detail_label.setStyleSheet(f"color: {_TEXT_DIM};")
            detail_label.setWordWrap(True)
            cl.addWidget(detail_label)

        # --- Plan (plain-language walkthrough of the fixed formula) ---
        plan = s.zh_plan or s.en_plan
        if plan:
            plan_label = QLabel(f"💡 {plan}")
            plan_label.setStyleSheet(
                f"color: {_TEXT}; background: rgba(80, 60, 140, 20); "
                f"border-radius: 4px; padding: 6px;"
            )
            plan_label.setWordWrap(True)
            cl.addWidget(plan_label)

        # --- Fixed formula preview ---
        fix = s.zh_fix or s.en_fix
        if fix:
            fix_box = QLabel(f"={fix}")
            fix_box.setStyleSheet(
                f"color: {_TEXT_DIM}; font-family: Consolas, 'Courier New', monospace; "
                f"font-size: 11px; background: rgba(255, 255, 255, 8); "
                f"border-radius: 3px; padding: 4px;"
            )
            fix_box.setWordWrap(True)
            cl.addWidget(fix_box)

            # --- Apply button ---
            apply_row = QHBoxLayout()
            btn = QPushButton()
            btn.setText(tr("diag_fix_action", lang=lang))
            btn.setStyleSheet(
                f"QPushButton {{ background: {_WARN}; color: #2b1a00; "
                f"border-radius: 4px; padding: 6px 14px; font-weight: bold; }}"
                f"QPushButton:hover {{ background: #FFE09A; }}"
            )
            btn.clicked.connect(lambda _=False, f=fix: self._apply_suggestion(f))
            apply_row.addWidget(btn)
            apply_row.addStretch(1)
            cl.addLayout(apply_row)

        return card

    def _apply_suggestion(self, fix_body: str) -> None:
        """Apply one chosen fix (body WITHOUT leading '='), then re-check."""
        self.generated = fix_body
        self._applied_fix = fix_body
        self.preview_box.setText("=" + self.generated)
        cfg = Config.get()
        self.status_label.setText(tr("diag_applied", lang=cfg.lang))
        # Re-render: pre-hints are skipped for an applied fix (the wizard args
        # still describe the OLD formula, re-running them would keep showing
        # the stale "not found" cards), but post-write errors still surface.
        self.render_diagnostics(self._wizard_args)

    def refresh_texts(self) -> None:
        cfg = Config.get()
        lang = cfg.lang
        if self.formula:
            self.title.setText(
                tr("wizard_done", lang=lang) + " " +
                (self.formula.zh_name if lang == "zh" else self.formula.en_name)
            )
        self.preview_box.setText("=" + self.generated)
        # Always re-render both suggest() and diagnose() — they're
        # language-agnostic so we regenerate whenever UI text needs refresh.
        self.render_diagnostics(getattr(self, "_wizard_args", None))
        if self.write_target:
            self.btn_write.setText(
                tr("preview_write_to", lang=lang, addr=self.write_target)
            )
        else:
            self.btn_write.setText(tr("wizard_write", lang=lang))
        self._btn_copy_ref.setText(tr("wizard_copy", lang=lang))
        self._btn_back_ref.setText(tr("wizard_prev", lang=lang))
        self._btn_home_ref.setText(tr("wizard_goto_home", lang=lang))

    def _refresh_diag_texts(self) -> None:
        # Old single-fix UI was replaced by per-card buttons; language
        # refresh is handled by set_diagnostics() re-rendering all cards.
        pass

    def apply_style(self) -> None:
        """Re-apply every widget-level stylesheet after a theme change."""
        self.title.setStyleSheet(Style.LABEL_TITLE)
        self.preview_box.setStyleSheet(Style.PREVIEW_BOX)
        self.status_label.setStyleSheet(Style.LABEL)
        self.diag_head.setStyleSheet(f"color: {_WARN}; font-weight: bold; padding-top: 6px;")
        self.diag_scroll.setStyleSheet(
            f"QScrollArea {{ border: none; background: transparent; }}"
            f"QScrollBar:vertical {{ background: transparent; width: 8px; }}"
            f"QScrollBar::handle:vertical {{ background: {_WARN}; border-radius: 4px; }}"
        )
        self._btn_home_ref.setStyleSheet(Style.BTN_GHOST)
        self._btn_copy_ref.setStyleSheet(Style.BTN_GHOST)
        self._btn_back_ref.setStyleSheet(Style.BTN_GHOST)
        self.btn_write.setStyleSheet(Style.BTN)


# ==========================================================================
# Main window — borderless, draggable, always on top, with custom title bar
# ==========================================================================
def _status_gradient(x0: float, x1: float) -> QLinearGradient:
    """Three-stop gradient for the status line, tuned per theme brightness.

    The tail colours are deliberately blue-forward (G lower than B) — an icy
    cyan like #8BE9FD turns visibly green where it blends into white or into
    the purple background.
    """
    grad = QLinearGradient(x0, 0.0, x1, 0.0)
    if QColor(_BG).lightness() > 150:  # light theme → deep inks stay readable
        stops = ((0.0, "#B45309"), (0.45, "#111827"), (1.0, "#1D4ED8"))
    else:  # dark theme → warm gold into periwinkle blue
        stops = ((0.0, "#FFD479"), (0.45, "#FFFFFF"), (1.0, "#9DB8FF"))
    for pos, color in stops:
        grad.setColorAt(pos, QColor(color))
    return grad


class StatusLabel(QLabel):
    """Status text filled with a soft gradient instead of one flat colour.

    A QLabel can only paint a solid `color`, so the text is drawn here with a
    gradient pen (gold → white → ice blue on the default dark theme).  Font,
    padding and size still come from the stylesheet.
    """

    def paintEvent(self, event) -> None:  # Qt override
        text = self.text()
        if not text:
            return
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.TextAntialiasing)
        painter.setFont(self.font())
        fm = painter.fontMetrics()
        rect = self.contentsRect()
        shown = fm.elidedText(text, Qt.TextElideMode.ElideRight, rect.width())
        # Fit the gradient to the glyphs, not to the empty space on the right.
        width = max(1, fm.horizontalAdvance(shown))
        grad = _status_gradient(rect.left(), rect.left() + width)
        painter.setPen(QPen(QBrush(grad), 1))
        painter.drawText(rect, self.alignment(), shown)
        painter.end()


class SidecarWindow(QWidget):
    def __init__(self, bridge: ExcelComBridge) -> None:
        super().__init__()
        self.bridge = bridge
        self._vba_undo: tuple[str, str] | None = None
        self._drag_pos = None
        self._resize_edge = ""  # active resize zone, e.g. "r", "tl"
        self._resize_start_geom = None
        self._resize_start_pos = None
        self._status_render = None
        self._build_window()
        self._build_screens()
        self._connect_signals()
        self._refresh_static_texts()
        self._apply_geometry()
        self._shown_conn: tuple[bool, str] = (False, "")
        self._refresh_status()

        # Children must report hover moves; otherwise the resize cursor set on
        # the window stays visible once the mouse moves onto the panel.  The
        # app filter also catches widgets created later (list cards, new texts).
        QApplication.instance().installEventFilter(self)
        self._enable_hover_tracking()

        # Follow the front-most Excel when several are open: re-check the
        # binding every couple of seconds and update the status only when the
        # binding actually changed (so “✓ Written” messages stay readable).
        self._binding_timer = QTimer(self)
        self._binding_timer.setInterval(2000)
        self._binding_timer.timeout.connect(self._sync_binding)
        self._binding_timer.start()

        # Quietly re-attach once Excel shows up.  connect() never launches
        # Excel itself, so this only ever binds to a window the user opened.
        self._attach_timer = QTimer(self)
        self._attach_timer.setInterval(4000)
        self._attach_timer.timeout.connect(self._auto_attach)
        self._attach_timer.start()

    def _auto_attach(self) -> None:
        if not Config.get().auto_connect or self.bridge.is_connected():
            return
        self.bridge.connect()
        self._refresh_status()

    # ---------- window chrome ----------
    def _build_window(self) -> None:
        # NOTE: no Qt.Tool here.  A tool window gets no taskbar button, so
        # showMinimized() (title-bar “—”) would hide the app with no way to
        # bring it back — exactly the “the app just died” report.
        self.setWindowFlags(
            Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.WindowStaysOnTopHint
        )
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        self.setStyleSheet(Style.WINDOW)
        app = QApplication.instance()
        if app is not None:
            # Tooltips and message boxes are top-level windows, so they need
            # the same sheet at application level to pick up the theme.
            app.setStyleSheet(Style.WINDOW)
        self.setMinimumSize(MIN_W, MIN_H)
        # Needed so hovering near an edge updates the resize cursor.
        self.setMouseTracking(True)

        outer = QVBoxLayout(self)
        # Transparent ring around the rounded panel: this is the grab area for
        # edge resizing.  Child widgets cover everything inside, so the window
        # itself would otherwise only "own" zero pixels.
        outer.setContentsMargins(10, 10, 10, 10)
        outer.setSpacing(0)

        self.frame = QWidget()
        self.frame.setObjectName("sidecarFrame")
        self.frame.setStyleSheet(_frame_style())
        _add_shadow(self.frame, blur=18, dy=4, alpha=120)
        v = QVBoxLayout(self.frame)
        v.setContentsMargins(7, 4, 7, 5)
        v.setSpacing(3)

        # title bar
        title_row = QHBoxLayout()
        title_row.setSpacing(2)
        self.title_label = QLabel()
        title_label = self.title_label
        title_label.setStyleSheet(f"color: {_TEXT}; font-weight: bold; font-size: 12px; padding: 0 2px;")
        title_row.addWidget(title_label, stretch=1)
        self.btn_vip = QPushButton()
        self.btn_vip.setStyleSheet(Style.BTN_TITLE)
        self.btn_vip.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_vip.clicked.connect(self._open_vip)
        title_row.addWidget(self.btn_vip)
        self.btn_theme = QPushButton()
        self.btn_theme.setStyleSheet(Style.BTN_TITLE)
        self.btn_theme.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_theme.clicked.connect(self._show_theme_menu)
        title_row.addWidget(self.btn_theme)
        self.btn_settings = QPushButton()
        self.btn_settings.setStyleSheet(Style.BTN_TITLE)
        self.btn_settings.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_settings.clicked.connect(self._open_settings)
        title_row.addWidget(self.btn_settings)
        self.btn_lang = QPushButton()
        self.btn_lang.setStyleSheet(Style.BTN_TITLE)
        self.btn_lang.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_lang.clicked.connect(self._toggle_lang)
        title_row.addWidget(self.btn_lang)
        self.btn_min = QPushButton()
        self.btn_min.setStyleSheet(Style.BTN_TITLE)
        self.btn_min.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_min.clicked.connect(self.showMinimized)
        title_row.addWidget(self.btn_min)
        self.btn_close = QPushButton()
        self.btn_close.setStyleSheet(Style.BTN_TITLE)
        self.btn_close.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_close.clicked.connect(self._on_close)
        title_row.addWidget(self.btn_close)
        v.addLayout(title_row)

        # content (stacked)
        self.stack = QStackedWidget()
        v.addWidget(self.stack, stretch=1)

        # status bar
        self.status = StatusLabel()
        self.status.setStyleSheet(Style.STATUS)
        # Subtle "breathing" pulse so the live status reads as alive without a
        # hard on/off blink.  QLabel has no opacity property, hence the effect.
        self._status_fx = QGraphicsOpacityEffect(self.status)
        self._status_fx.setOpacity(1.0)
        self.status.setGraphicsEffect(self._status_fx)
        self._status_anim = QPropertyAnimation(self._status_fx, b"opacity", self)
        self._status_anim.setDuration(2600)
        self._status_anim.setKeyValueAt(0.0, 1.0)
        self._status_anim.setKeyValueAt(0.5, 0.45)
        self._status_anim.setKeyValueAt(1.0, 1.0)
        self._status_anim.setEasingCurve(QEasingCurve.Type.InOutSine)
        self._status_anim.setLoopCount(-1)
        self._status_anim.start()
        v.addWidget(self.status)

        outer.addWidget(self.frame)

    def _build_screens(self) -> None:
        self.home = HomeScreen()
        self.wizard = WizardScreen()
        self.preview = PreviewScreen()
        self.vba_setup = VbaSetupScreen()
        self.vba_preview = VbaPreviewScreen()
        for screen in (
            self.home,
            self.wizard,
            self.preview,
            self.vba_setup,
            self.vba_preview,
        ):
            self.stack.addWidget(screen)
        self.stack.setCurrentWidget(self.home)

    def _connect_signals(self) -> None:
        self.home.open_wizard.connect(self._open_wizard)
        self.home.open_vba.connect(self._open_vba)
        self.home.smart_requested.connect(self._run_smart)
        self.wizard.next_ready.connect(self._show_preview)
        self.wizard.cancelled.connect(self._go_home)
        self.preview.go_home.connect(self._go_home)
        self.preview.back_requested.connect(self._back_to_wizard)
        self.preview.write_requested.connect(self._write_to_excel)
        self.preview.copy_requested.connect(self._copy_formula)
        self.vba_setup.cancelled.connect(self._go_home)
        self.vba_setup.run_requested.connect(self._run_vba_from_setup)
        self.vba_setup.undo_requested.connect(self._undo_vba)
        self.vba_preview.go_home.connect(self._go_home)
        self.vba_preview.back_requested.connect(self._back_to_vba_setup)
        self.vba_preview.insert_requested.connect(self._insert_vba)
        self.vba_preview.run_requested.connect(self._run_vba_direct)
        self.vba_preview.undo_requested.connect(self._undo_vba)
        self.vba_preview.copy_requested.connect(self._copy_vba)
        self.vba_preview.trust_requested.connect(self._open_vba_trust)
        self.vba_preview.save_as_requested.connect(self._save_as_macro)
        self.vba_preview.recheck_requested.connect(self._recheck_vba_status)

    def _refresh_static_texts(self) -> None:
        cfg = Config.get()
        lang = cfg.lang
        self.title_label.setText(tr("app_title", lang=lang, ver=__version__))
        # _TEXT changes with the theme, so refresh the inline title colour too.
        self.title_label.setStyleSheet(
            f"color: {_TEXT}; font-weight: bold; font-size: 12px; padding: 0 2px;"
        )
        self.btn_lang.setText(tr("btn_lang_zh", lang=lang) + " / " + tr("btn_lang_en", lang=lang))
        lic = License.get()
        self.btn_vip.setText(tr("vip_btn", lang=lang) + (" ✓" if lic.vip else ""))
        self.btn_vip.setToolTip(tr("vip_btn_tip", lang=lang))
        self.btn_theme.setText(tr("btn_theme", lang=lang))
        self.btn_settings.setText(tr("btn_settings", lang=lang))
        self.btn_settings.setToolTip(tr("btn_settings_tip", lang=lang))
        self.btn_min.setText(tr("btn_min", lang=lang))
        self.btn_close.setText(tr("btn_close", lang=lang))
        self._sync_trial_lock()
        self.home.refresh_texts()
        self.wizard.refresh_texts()
        self.preview.refresh_texts()
        self.vba_setup.refresh_texts()
        self.vba_preview.refresh_texts()
        self._render_status()

    # ---------- geometry ----------
    def _apply_geometry(self) -> None:
        cfg = Config.get()
        if cfg.window_geom:
            x, y, w, h = cfg.window_geom
            if (w, h) == _LEGACY_DEFAULT:
                # Never resized by hand → adopt the new compact default.
                w, h = DEFAULT_W, DEFAULT_H
            self.setGeometry(x, y, w, h)
        else:
            # default top-right corner
            screen = QGuiApplication.primaryScreen().availableGeometry()
            self.setGeometry(
                screen.right() - DEFAULT_W - 20, screen.top() + 40, DEFAULT_W, DEFAULT_H
            )

    # ---------- trial ----------
    def _sync_trial_lock(self) -> bool:
        """Gray out 直接运行 while the free runs are gone.  True → locked."""
        locked = not License.get().can_run()
        self.vba_setup.btn_run_now.setEnabled(not locked)
        return locked

    def _trial_over(self) -> bool:
        """Explain the lock, then open the VIP window.  True while still not VIP."""
        self._set_status(lambda lang: tr("vip_locked", lang=lang))
        self._sync_trial_lock()
        self._open_vip()
        return not License.get().can_run()

    def _spend_trial(self) -> bool:
        """Charge one free run for 直接运行."""
        if License.get().consume():
            self._sync_trial_lock()
            return True
        self._trial_over()
        return False

    def _after_trial(self) -> None:
        """The last free run has just been spent: lock up and offer VIP."""
        if self._sync_trial_lock():
            self._trial_over()

    def _trial_blocked(self) -> bool:
        """Entry-point gate: no new work once every free run is used up."""
        if License.get().can_run():
            return False
        return self._trial_over()

    # ---------- VIP ----------
    def _open_vip(self) -> None:
        from mkr.license_gui import show_vip_dialog

        show_vip_dialog(License.get(), self)
        self._refresh_static_texts()

    # ---------- settings ----------
    def _open_settings(self) -> None:
        from mkr.update_gui import SettingsDialog

        SettingsDialog(self).exec()

    # ---------- theme ----------
    def _show_theme_menu(self) -> None:
        cfg = Config.get()
        lang = cfg.lang
        menu = QMenu(self)
        act_purple = menu.addAction(tr("theme_purple", lang=lang))
        act_purple.setCheckable(True)
        act_purple.setChecked(cfg.theme.upper() == DEFAULT_BASE)
        act_auto = menu.addAction(tr("theme_auto", lang=lang))
        act_auto.setCheckable(True)
        act_auto.setChecked(cfg.theme == "auto")
        act_custom = menu.addAction(tr("theme_custom", lang=lang))
        chosen = menu.exec(self.btn_theme.mapToGlobal(self.btn_theme.rect().bottomLeft()))
        if chosen is act_purple:
            cfg.theme = DEFAULT_BASE
            cfg.save()
            self._apply_theme()
        elif chosen is act_auto:
            cfg.theme = "auto"
            cfg.save()
            self._apply_theme()
        elif chosen is act_custom:
            color = QColorDialog.getColor(QColor(_BG), self, tr("theme_pick_title", lang=lang))
            if color.isValid():
                cfg.theme = color.name().upper()
                cfg.save()
                self._apply_theme()
        if chosen is not None:
            self._set_status(lambda lang: tr("theme_applied", lang=lang))

    def _apply_theme(self) -> None:
        """Re-derive every colour from the stored base and repaint the UI."""
        cfg = Config.get()
        set_base_color(None if cfg.theme == "auto" else cfg.theme)
        self.setStyleSheet(Style.WINDOW)
        app = QApplication.instance()
        if app is not None:
            app.setStyleSheet(Style.WINDOW)
        self.frame.setStyleSheet(_frame_style())
        self.home.apply_style()
        self.wizard.apply_style()
        self.preview.apply_style()
        self.vba_setup.apply_style()
        self.vba_preview.apply_style()
        self.status.setStyleSheet(Style.STATUS)
        self._refresh_static_texts()  # rebuilds the formula cards in new colours

    # ---------- language ----------
    def _toggle_lang(self) -> None:
        cfg = Config.get()
        cfg.lang = "en" if cfg.lang == "zh" else "zh"
        cfg.save()
        self._refresh_static_texts()

    # ---------- wizard flow ----------
    def _open_wizard(self, name: str) -> None:
        if self._trial_blocked():
            return
        self.wizard.start(name)
        self.stack.setCurrentWidget(self.wizard)
        Config.get().remember_feature("formula", name)

    def _formula_target(self) -> tuple[str, str]:
        """(workbook, path) the formula will be written into.

        The output cell picked in step 1 pins the file: switching between
        Excels afterwards must not move the formula to another workbook.
        Only when step 1 was left empty do we fall back to the active file.
        """
        meta = self.wizard._picked.get("__output__") or {}
        wb = str(meta.get("workbook") or "")
        if wb:
            return wb, str(meta.get("path") or "")
        if self.bridge.is_connected():
            return self.bridge.workbook_name(), self.bridge.workbook_path()
        return "", ""

    def _show_preview(self) -> None:
        self.wizard.cancel_pick()
        name = self.wizard.formula.name if self.wizard.formula else ""
        body = ""
        wizard_args: dict[str, str] = {}
        if self.wizard.formula:
            target_wb, target_path = self._formula_target()
            wizard_args = self.wizard.args_for_target(target_wb, target_path)
            body = self.wizard.formula.build(**wizard_args)
        Config.get().add_recent(name)
        # set_formula -> refresh_texts -> render_diagnostics
        self.preview.set_formula(name, body, wizard_args=wizard_args)
        self.preview.set_write_target(str(self.wizard.values.get("__output__") or ""))
        self.stack.setCurrentWidget(self.preview)

    def _back_to_wizard(self) -> None:
        """Return to the wizard keeping everything the user already filled in."""
        self.wizard.cancel_pick()
        self.stack.setCurrentWidget(self.wizard)

    def _go_home(self) -> None:
        self.wizard.cancel_pick()
        self.home.search.clear()
        self.home._render_cards("")
        self.stack.setCurrentWidget(self.home)

    # ---------- VBA flow ----------
    def _open_vba(self, name: str) -> None:
        if self._trial_blocked():
            return
        self.vba_setup.start(name)
        self.stack.setCurrentWidget(self.vba_setup)
        Config.get().remember_feature("vba", name)

    def _fill_vba_preview(self) -> bool:
        """Build the code for the current form values into the code screen.

        The code screen is no longer a destination — 直接运行 on the form is the
        only flow — but it still holds the generated module plus the run result.
        """
        template = self.vba_setup.template
        if template is None:
            return False
        code = template.build(**self.vba_setup.values())
        issues = check_code(code)
        status = self.bridge.vba_status() if self.bridge.is_connected() else None
        self.vba_preview.set_content(template, code, issues, status)
        self.vba_preview.set_undo_available(self._vba_undo is not None)
        self.vba_setup.set_undo_available(self._vba_undo is not None)
        return True

    def _show_vba_preview(self) -> None:
        """Build the code and put the code screen on top (tests / debugging)."""
        if self._fill_vba_preview():
            self.stack.setCurrentWidget(self.vba_preview)

    def _run_vba_from_setup(self) -> None:
        """直接运行 straight from the filled-in form, staying on that form."""
        if not self._fill_vba_preview():
            return
        before = self.vba_preview.result_label.text()
        self._run_vba_direct()
        # The result text lives on the code screen; mirror it so nobody misses a
        # failure while the form is still on top.
        if self.vba_preview.result_label.text() != before:
            self._mirror_vba_note()

    def _mirror_vba_note(self) -> None:
        if self.stack.currentWidget() is self.vba_setup:
            self.vba_setup.show_note(
                self.vba_preview.result_label.text(), warn=self.vba_preview.result_warn
            )

    def _back_to_vba_setup(self) -> None:
        self.stack.setCurrentWidget(self.vba_setup)

    def _vba_error_text(self, result: dict, lang: str) -> str:
        error = str(result.get("error", ""))
        detail = str(result.get("detail") or "")
        mapping = {
            "vbom_disabled": "vba_vbom_off",
            "vbom_pending_restart": "vba_vbom_pending",
            "vbom_restart_needed": "vba_restart_needed",
            "macro_workbook_required": "vba_xlsm_required",
            "save_workbook_first": "vba_saved_required",
            "excel_not_connected": "vba_no_excel",
            "excel_busy": "vba_excel_busy",
            "insert_failed": "vba_insert_failed",
            "run_failed": "vba_run_failed",
            "save_failed": "vba_run_failed",
            "backup_failed": "vba_run_failed",
            "backup_missing": "vba_undo_failed",
            "undo_failed": "vba_undo_failed",
            "reopen_failed": "vba_undo_failed",
        }
        key = mapping.get(error)
        text = tr(key, lang=lang) if key else (error or "Unknown")
        # The raw COM message is noise once the UI already explains the toggle.
        if detail and not error.startswith("vbom_"):
            return f"{text}\n{detail}"
        return text

    def _insert_vba(self) -> None:
        cfg = Config.get()
        lang = cfg.lang
        if not self.bridge.is_connected():
            QMessageBox.warning(self, "Error", tr("vba_no_excel", lang=lang))
            return
        if self.vba_preview.has_blockers:
            QMessageBox.warning(self, "Error", tr("vba_blocked", lang=lang))
            return
        answer = QMessageBox.question(
            self,
            tr("vba_insert", lang=lang),
            tr(
                "vba_insert_confirm",
                lang=lang,
                module=self.vba_preview.module_name,
            ),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        result = self.bridge.insert_vba_module(
            self.vba_preview.module_name, self.vba_preview.code
        )
        if result.get("ok"):
            data = result.get("data") or {}
            key = "vba_replaced" if data.get("action") == "replaced" else "vba_inserted"
            message = f"{tr(key, lang=lang)} · {data.get('module', '')}"
            if data.get("backup"):
                message += f"\n{data['backup']}"
            self.vba_preview.show_message(message)
            module = str(data.get("module", ""))
            self._set_status(lambda lang: f"{tr(key, lang=lang)} · {module}")
        else:
            text = self._vba_error_text(result, lang)
            self.vba_preview.show_message(text, warn=True)
            QMessageBox.warning(self, "Error", text)

    def _run_vba_direct(self) -> None:
        cfg = Config.get()
        lang = cfg.lang
        # Folder-level macros build their own output file, so they must run
        # even when Excel has no workbook open at all.
        standalone = not getattr(self.vba_preview.template, "needs_workbook", True)
        if not standalone and not self.bridge.is_connected():
            QMessageBox.warning(self, "Error", tr("vba_no_excel", lang=lang))
            return
        if self.vba_preview.has_blockers:
            QMessageBox.warning(self, "Error", tr("vba_blocked", lang=lang))
            return
        answer = QMessageBox.question(
            self,
            tr("vba_run", lang=lang),
            tr(
                "vba_run_confirm_standalone" if standalone else "vba_run_confirm",
                lang=lang,
                module=self.vba_preview.module_name,
            ),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        if not self._spend_trial():
            return
        running_key = "vba_run_running_standalone" if standalone else "vba_run_running"
        self._set_status(lambda lang: tr(running_key, lang=lang))
        self.vba_preview.show_message(tr(running_key, lang=lang))
        QApplication.processEvents()
        if standalone:
            result = self.bridge.run_vba_module_standalone(
                self.vba_preview.module_name, self.vba_preview.code
            )
        else:
            result = self.bridge.run_vba_module_live(
                self.vba_preview.module_name, self.vba_preview.code
            )
        if standalone and not getattr(self.vba_preview.template, "preview_after_run", True):
            # Batch-style templates have nothing to look at; do not leave an
            # empty Excel window behind (also when the run failed).
            self.bridge.quit_standalone_excel()
        data = result.get("data") or {}
        if result.get("ok"):
            self._vba_undo = (
                (data["backup"], data["original"])
                if data.get("backup") and data.get("original")
                else None
            )
            self.vba_preview.set_undo_available(self._vba_undo is not None)
            self.vba_setup.set_undo_available(self._vba_undo is not None)
            ok_key = "vba_run_ok_standalone" if standalone else "vba_run_ok"
            text = tr(ok_key, lang=lang, sec=data.get("elapsed", ""))
            if data.get("vbom_prepared"):
                text += "\n" + tr("vba_vbom_ready", lang=lang)
            if data.get("saved") is False:
                text += "\n" + tr("vba_run_unsaved", lang=lang)
            self.vba_preview.show_message(text)
            elapsed = str(data.get("elapsed", ""))
            self._set_status(lambda lang: tr(ok_key, lang=lang, sec=elapsed))
        else:
            # A failed run may still have modified the workbook; keep the
            # backup reachable so the user can revert.
            if data.get("backup") and data.get("original"):
                self._vba_undo = (data["backup"], data["original"])
                self.vba_preview.set_undo_available(True)
                self.vba_setup.set_undo_available(True)
            text = self._vba_error_text(result, lang)
            self.vba_preview.show_message(
                f"{tr('vba_run_failed', lang=lang)}\n{text}", warn=True
            )
            self._set_status(lambda lang: tr("vba_run_failed", lang=lang))
        self._after_trial()

    def _undo_vba(self) -> None:
        lang = Config.get().lang
        if not self._vba_undo:
            return
        answer = QMessageBox.question(
            self,
            tr("vba_undo", lang=lang),
            tr("vba_undo_confirm", lang=lang),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        backup, original = self._vba_undo
        result = self.bridge.undo_vba_run(backup, original)
        if result.get("ok"):
            self._vba_undo = None
            self.vba_preview.set_undo_available(False)
            self.vba_setup.set_undo_available(False)
            data = result.get("data") or {}
            key = "vba_undo_ok" if data.get("reopened") else "vba_undo_reopen"
            text = tr(key, lang=lang)
            self.vba_preview.show_message(text)
            self._set_status(lambda lang: tr(key, lang=lang))
            status = self.bridge.vba_status() if self.bridge.is_connected() else None
            self.vba_preview.set_status(status)
        else:
            text = self._vba_error_text(result, lang)
            self.vba_preview.show_message(
                f"{tr('vba_undo_failed', lang=lang)}\n{text}", warn=True
            )
        self._mirror_vba_note()

    def _copy_vba(self) -> None:
        QApplication.clipboard().setText(self.vba_preview.code)
        self._set_status(lambda lang: tr("copied", lang=lang))

    def _open_vba_trust(self) -> None:
        cfg = Config.get()
        lang = cfg.lang
        if not self.bridge.is_connected():
            self.vba_preview.show_message(tr("vba_no_excel", lang=lang), warn=True)
            return
        result = self.bridge.open_vba_trust_center()
        if result.get("ok"):
            self.vba_preview.show_message(tr("vba_trust_opened", lang=lang))
        else:
            self.vba_preview.show_message(tr("vba_trust_failed", lang=lang), warn=True)

    def _save_as_macro(self) -> None:
        cfg = Config.get()
        lang = cfg.lang
        if not self.bridge.is_connected():
            self.vba_preview.show_message(tr("vba_no_excel", lang=lang), warn=True)
            return
        result = self.bridge.prompt_save_as_macro()
        if result.get("ok"):
            self.vba_preview.show_message(tr("vba_save_as_opened", lang=lang))
        else:
            self.vba_preview.show_message(tr("vba_save_as_failed", lang=lang), warn=True)

    def _recheck_vba_status(self) -> None:
        cfg = Config.get()
        lang = cfg.lang
        status = self.bridge.vba_status() if self.bridge.is_connected() else None
        # While the Trust Center dialog is open Excel rejects COM calls; keep
        # the guidance on screen instead of replacing it with a generic error.
        known = {"vbom_disabled", "macro_workbook_required", "no_workbook"}
        if status is None or not (status.get("ok") or status.get("error") in known):
            self.vba_preview.show_message(tr("vba_recheck_busy", lang=lang), warn=True)
            return
        self.vba_preview.set_status(status)
        data = status.get("data") or {}
        if not status.get("ok"):
            self.vba_preview.show_message(tr("vba_trust_still_off", lang=lang), warn=True)
        elif not data.get("macro_enabled"):
            self.vba_preview.show_message(tr("vba_xlsm_required", lang=lang), warn=True)
        else:
            self.vba_preview.show_message(tr("vba_ready", lang=lang))
            self._set_status(lambda lang: tr("vba_ready", lang=lang))

    # ---------- excel write ----------
    def _write_to_excel(self) -> None:
        cfg = Config.get()
        lang = cfg.lang
        body = self.preview.generated
        if not self.bridge.is_connected():
            QMessageBox.warning(self, "Error", tr("diag_conn_fail", lang=lang))
            return
        # Re-qualify picked refs against the workbook we are about to write
        # into — the preview may have been built while another file was
        # active. SKIP this when the user applied a one-click fix: rebuilding
        # from wizard args would silently discard the fix and write the
        # original (broken) formula.
        target_wb, target_path = self._formula_target()
        if self.wizard.formula and not self.preview._applied_fix:
            body = self.wizard.formula.build(
                **self.wizard.args_for_target(target_wb, target_path)
            )
            if body != self.preview.generated:
                self.preview.set_formula(
                    self.wizard.formula.name,
                    body,
                    wizard_args=getattr(self.preview, "_wizard_args", None),
                )
        out_meta = self.wizard._picked.get("__output__") or {}
        out_ref = str(self.wizard.values.get("__output__") or "").strip()
        if out_ref:
            # Step 1 chose the output cell — write exactly there, in exactly
            # that workbook (the user may have switched files since).
            if out_meta:
                addr = str(out_meta.get("address") or "")
                sheet = str(out_meta.get("sheet") or "")
            else:  # hand-typed ref, e.g. "Sheet2!R2"
                head, _, tail = out_ref.rpartition("!")
                addr = (tail or out_ref).replace("$", "")
                sheet = head.strip().strip("'") if head else ""
        else:
            addr_result = self.bridge.get_active_cell_address()
            if not addr_result.get("ok"):
                QMessageBox.warning(self, "Error", str(addr_result.get("error", "unknown")))
                return
            addr = str(addr_result["data"])
            sheet = ""
        write_result = self.bridge.set_formula(
            addr, body, sheet=sheet, workbook=target_wb, path=target_path
        )
        if write_result.get("ok"):
            name = target_wb or self.bridge.workbook_name()
            suffix = f" · {name}" if name else ""
            shown = f"{sheet}!{addr}" if sheet else addr
            message_key = "written_format_fixed" if write_result.get("format_fixed") else "written"
            self._set_status(lambda lang: f"{tr(message_key, lang=lang)} — {shown}{suffix}")
            # set_formula may have updated the body — run both pre-check + post-check
            # together so any errors Excel just produced show up next to hints
            self.preview.render_diagnostics(getattr(self.preview, "_wizard_args", None))
        else:
            QMessageBox.critical(self, "Error", str(write_result.get("error", "Unknown")))

    def _copy_formula(self) -> None:
        cb = QApplication.clipboard()
        cb.setText("=" + self.preview.generated)
        self._set_status(lambda lang: tr("copied", lang=lang))

    # ---------- smart command (v2.0.0) ----------
    def _run_smart(self, query: str) -> None:
        """Execute a plain-language ask against the cell Excel has selected.

        A silent no-op when the sentence is not a command (the card list is
        already the answer) or when Excel is not attached — the search box must
        never fail loudly just because the ask was a keyword.
        """
        if not query or not self.bridge.is_connected():
            return
        outcome = smart_execute(self.bridge, query)
        if outcome is None:
            return
        if not outcome.get("ok"):
            error = str(outcome.get("error") or "")
            self._set_status(lambda lang: tr("smart_failed", lang=lang, err=error))
            return
        target = outcome["plan"]
        cell = target.address
        formula = target.formula
        self._set_status(
            lambda lang: tr("smart_written", lang=lang, cell=cell, formula=formula)
        )
        self.home.show_smart_note(
            tr("smart_note", lang=Config.get().lang, cell=cell, formula=formula)
        )

    # ---------- status line ----------
    def _set_status(self, renderer: Callable[[str], str]) -> None:
        """Show a status message and remember how to redraw it in another language."""
        self._status_render = renderer
        self._render_status()

    def _render_status(self) -> None:
        renderer = self._status_render
        if renderer is not None:
            self.status.setText(renderer(Config.get().lang))

    def _refresh_status(self) -> None:
        ok = self.bridge.refresh_binding()
        name = self.bridge.workbook_name() if ok else ""
        self._shown_conn = (ok, name)
        if ok:
            self._set_status(
                lambda lang: tr("diag_conn_ok", lang=lang) + (f" · {name}" if name else "")
            )
        else:
            self._set_status(lambda lang: tr("diag_conn_fail", lang=lang))

    def _sync_binding(self) -> None:
        """Follow the front-most Excel without clobbering transient messages."""
        ok = self.bridge.refresh_binding()
        name = self.bridge.workbook_name() if ok else ""
        if (ok, name) != self._shown_conn:
            self._refresh_status()

    # ---------- last state (restored on the next launch) ----------
    def _current_feature(self) -> tuple[str, str, dict[str, str], int]:
        """(kind, name, args, step) for the screen in front; name is "" on home."""
        screen = self.stack.currentWidget()
        if screen in (self.wizard, self.preview) and self.wizard.formula is not None:
            wizard = self.wizard
            args = dict(wizard.values)
            if wizard.steps:
                # Include the box on screen, even before “Next” is pressed.
                args[wizard.steps[wizard.current].key] = wizard._current_value()
            return "formula", wizard.formula.name, args, wizard.current
        if screen in (self.vba_setup, self.vba_preview) and self.vba_setup.template is not None:
            return "vba", self.vba_setup.template.name, self.vba_setup.values(), 0
        return "", "", {}, 0

    def _capture_state(self) -> None:
        """Persist where the user is (and what they filled in) for the next launch."""
        cfg = Config.get()
        kind, name, args, step = self._current_feature()
        if not name:
            cfg.remember_home()
            return
        cfg.remember_feature(kind, name, args, step=step)

    def restore_last_state(self) -> None:
        """Reopen the feature and inputs the app was on when it last closed."""
        cfg = Config.get()
        feat = cfg.last_feature
        if cfg.open_page != "feature" or not feat:
            return
        kind, name = str(feat.get("kind") or ""), str(feat.get("name") or "")
        args = feat.get("args") or {}
        step = int(feat.get("step") or 0)
        if kind == "formula":
            if get_formula(name) is None:
                return
            self.wizard.start(name)
            wizard = self.wizard
            for key, value in args.items():
                if key in wizard.values:
                    wizard.values[key] = str(value)
            wizard.current = max(0, min(step, len(wizard.steps) - 1))
            wizard._render_step()
            self.stack.setCurrentWidget(self.wizard)
        elif kind == "vba":
            if get_template(name) is None:
                return
            self.vba_setup.start(name, values=args)
            self.stack.setCurrentWidget(self.vba_setup)

    # ---------- close / save geometry ----------
    def _on_close(self) -> None:
        self._capture_state()
        cfg = Config.get()
        geom = self.geometry()
        cfg.window_geom = (geom.x(), geom.y(), geom.width(), geom.height())
        cfg.save()
        self.close()

    # ---------- drag & resize ----------
    # The frame child covers everything inside the 5px transparent ring, so the
    # grab bands must reach into it; edges use the same forgiving width as the
    # corners, otherwise the pointer has to sit within a few pixels to resize.
    RESIZE_EDGE = 14  # px from the window border that starts an edge resize
    CORNER_EDGE = 14  # px square at each corner that starts a corner resize
    # Real controls keep their own clicks; everything else drags the window.
    INTERACTIVE = (QAbstractButton, QAbstractItemView, QComboBox, QLineEdit, QScrollBar)

    def _resize_zone(self, pos) -> str:
        """Return which edge/corner the point is on: "", "l", "tr", "b"…"""
        x, y = pos.x(), pos.y()
        w, h = self.width(), self.height()
        e = self.RESIZE_EDGE
        c = self.CORNER_EDGE
        # Corners get a larger, forgiving grab area: the frame's rounded corner
        # covers the thin edge ring, so a 6px corner would be almost unhittable.
        if x <= c and y <= c:
            return "tl"
        if x >= w - c and y <= c:
            return "tr"
        if x <= c and y >= h - c:
            return "bl"
        if x >= w - c and y >= h - c:
            return "br"
        if x <= e:
            return "l"
        if x >= w - e:
            return "r"
        if y <= e:
            return "t"
        if y >= h - e:
            return "b"
        return ""

    @staticmethod
    def _zone_cursor(zone: str):
        return {
            "l": Qt.CursorShape.SizeHorCursor,
            "r": Qt.CursorShape.SizeHorCursor,
            "t": Qt.CursorShape.SizeVerCursor,
            "b": Qt.CursorShape.SizeVerCursor,
            "tl": Qt.CursorShape.SizeFDiagCursor,
            "br": Qt.CursorShape.SizeFDiagCursor,
            "tr": Qt.CursorShape.SizeBDiagCursor,
            "bl": Qt.CursorShape.SizeBDiagCursor,
        }.get(zone, Qt.CursorShape.ArrowCursor)

    def mousePressEvent(self, event):  # noqa: N802
        if event.button() == Qt.MouseButton.LeftButton:
            global_pos = event.globalPosition().toPoint()
            if self._begin_resize(global_pos):
                event.accept()
                return
            self._drag_pos = global_pos - self.frameGeometry().topLeft()
            event.accept()

    def mouseMoveEvent(self, event):  # noqa: N802
        global_pos = event.globalPosition().toPoint()
        if self._resize_edge:
            self._apply_resize(global_pos)
            event.accept()
            return
        if self._drag_pos is not None and event.buttons() & Qt.MouseButton.LeftButton:
            self.move(global_pos - self._drag_pos)
            event.accept()
            return
        # Hovering without a button pressed → show the matching resize cursor.
        self._update_hover_cursor(global_pos)

    # ---------- hover cursor ----------
    @staticmethod
    def _track_widget_tree(root: QWidget) -> None:
        for widget in [root, *root.findChildren(QWidget)]:
            widget.setMouseTracking(True)

    def _enable_hover_tracking(self) -> None:
        """Turn on mouse tracking for the whole tree so every move is seen."""
        self._track_widget_tree(self)

    def _update_hover_cursor(self, global_pos) -> None:
        """Show a resize cursor on the border, an arrow everywhere else.

        Must run for moves over child widgets too: the window keeps its cursor
        otherwise and the resize/drag arrow appears to "stick" inside the panel.
        """
        pos = self.mapFromGlobal(global_pos)
        zone = self._resize_zone(pos) if self.rect().contains(pos) else ""
        if zone:
            cursor = self._zone_cursor(zone)
            if self.cursor().shape() != cursor:
                self.setCursor(cursor)
        elif self.cursor().shape() != Qt.CursorShape.ArrowCursor:
            self.unsetCursor()

    def eventFilter(self, obj, event):  # noqa: N802
        if isinstance(obj, QWidget) and (obj is self or self.isAncestorOf(obj)):
            etype = event.type()
            if etype == QEvent.Type.MouseMove:
                gpos = event.globalPosition().toPoint()
                if self._resize_edge:
                    self._apply_resize(gpos)
                    event.accept()
                    return True
                if self._drag_pos is not None and event.buttons() & Qt.MouseButton.LeftButton:
                    self.move(gpos - self._drag_pos)
                    event.accept()
                    return True
                self._update_hover_cursor(gpos)
            elif etype == QEvent.Type.MouseButtonPress:
                if event.button() == Qt.MouseButton.LeftButton:
                    gpos = event.globalPosition().toPoint()
                    if self._begin_resize(gpos) or self._begin_drag(gpos, obj):
                        event.accept()
                        return True
            elif etype == QEvent.Type.MouseButtonRelease:
                if self._resize_edge or self._drag_pos is not None:
                    self._finish_pointer_action()
                    event.accept()
                    return True
            elif etype == QEvent.Type.ChildAdded:
                child = event.child()
                if isinstance(child, QWidget):
                    self._track_widget_tree(child)
        return super().eventFilter(obj, event)

    def _begin_resize(self, global_pos) -> bool:
        """Start a resize when the press lands on an edge or a corner."""
        zone = self._resize_zone(self.mapFromGlobal(global_pos))
        if not zone:
            return False
        self._resize_edge = zone
        self._resize_start_geom = self.geometry()
        self._resize_start_pos = global_pos
        return True

    def _begin_drag(self, global_pos, receiver) -> bool:
        """Move the frameless window from anywhere that is not a real control.

        Relying on press propagation left big dead spots: selectable labels
        (formula previews, fix boxes) and the scroll area swallowed the press,
        so the window could not be dragged from those areas.
        """
        widget = receiver
        while widget is not None and widget is not self:
            if isinstance(widget, self.INTERACTIVE):
                return False
            widget = widget.parentWidget()
        self._drag_pos = global_pos - self.frameGeometry().topLeft()
        return True

    def _finish_pointer_action(self) -> None:
        self._drag_pos = None
        self._resize_edge = ""
        self.unsetCursor()

    def closeEvent(self, event) -> None:  # noqa: N802
        app = QApplication.instance()
        if app is not None:
            app.removeEventFilter(self)
        super().closeEvent(event)

    def _apply_resize(self, global_pos) -> None:
        start = self._resize_start_geom
        delta = global_pos - self._resize_start_pos
        x, y, w, h = start.x(), start.y(), start.width(), start.height()
        if "l" in self._resize_edge:
            new_w = max(MIN_W, w - delta.x())
            x = start.x() + (w - new_w)
            w = new_w
        elif "r" in self._resize_edge:
            w = max(MIN_W, w + delta.x())
        if "t" in self._resize_edge:
            new_h = max(MIN_H, h - delta.y())
            y = start.y() + (h - new_h)
            h = new_h
        elif "b" in self._resize_edge:
            h = max(MIN_H, h + delta.y())
        self.setGeometry(x, y, w, h)

    def mouseReleaseEvent(self, event):  # noqa: N802
        self._finish_pointer_action()


# ==========================================================================
# Entry: creates bridge, connects to Excel if possible, launches the window
# ==========================================================================
def launch() -> int:
    app = QApplication(sys.argv)
    app.setQuitOnLastWindowClosed(True)
    app.setStyle("Fusion")
    icon = Path(__file__).resolve().parent / "assets" / "clara.ico"
    if icon.is_file():  # shipped with the EXE; missing in bare source checkouts
        app.setWindowIcon(QIcon(str(icon)))

    bridge = ExcelComBridge()
    cfg = Config.get()
    set_base_color(None if cfg.theme == "auto" else cfg.theme)  # before widgets are built

    # Licence gate: opening the app is free — the 5 free runs are spent by
    # "Run now" / "Generate code".  Once they are gone this gate keeps the
    # main window shut until the PC is VIP.
    from mkr.license_gui import ensure_licensed

    if not ensure_licensed(License.get()):
        return 0

    window = SidecarWindow(bridge)
    window.restore_last_state()
    window.show()

    # Self-update: a deferred background check so it never delays the window
    # or the Excel hook-up.  Silent when offline or already up to date.
    from mkr.update_gui import auto_check

    QTimer.singleShot(1500, lambda: auto_check(window))

    bridge.co_init()  # one-time COM apartment init on GUI thread
    if cfg.auto_connect:
        result = bridge.connect()
        window._refresh_status()
        if not result.get("ok") and result.get("error") == "excel_busy":
            window._set_status(lambda lang: tr("diag_excel_busy", lang=lang))

    def _cleanup() -> None:
        cfg = Config.get()
        window._capture_state()
        bridge.co_uninit()
        cfg.save()

    app.aboutToQuit.connect(_cleanup)
    return app.exec()
