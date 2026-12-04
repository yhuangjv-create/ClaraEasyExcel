"""VBA setup + preview screens.

Kept in a separate module so the formula screens stay untouched.  The shared
palette lives in mkr.gui, imported lazily to avoid a circular import.
"""
from __future__ import annotations

from PySide6.QtCore import QSize, Signal
from PySide6.QtGui import QFont, QFontMetrics
from PySide6.QtWidgets import (
    QComboBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

from mkr.config import Config
from mkr.i18n import tr
from mkr.vba import get_template


def _ui():
    from mkr import gui as gui_module

    return gui_module


class WrapButton(QPushButton):
    """Push button whose label wraps instead of being clipped when squeezed.

    The preferred width always comes from the full label, so a wrapped button
    never collapses into a narrow column; only when the layout forces it below
    that width does the text break into lines (and the button grow taller).
    """

    _PADDING_X = 24
    _PADDING_Y = 8
    _MIN_WIDTH = 56

    def __init__(self, parent=None):
        super().__init__(parent)
        self._label = ""
        self._wrap_width = -1

    def setText(self, text: str) -> None:
        self._label = text
        self._wrap_width = -1
        self._sync_wrap(force=True)
        self.updateGeometry()

    def text(self) -> str:
        return self._label

    def wrapped_text(self) -> str:
        return super().text()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._sync_wrap()

    def sizeHint(self) -> QSize:
        metrics = QFontMetrics(self.font())
        width = metrics.horizontalAdvance(self._label) + self._PADDING_X
        return QSize(max(width, 1), self._height_for(metrics, self.width() or width))

    def minimumSizeHint(self) -> QSize:
        metrics = QFontMetrics(self.font())
        return QSize(self._MIN_WIDTH, metrics.height() + self._PADDING_Y)

    def hasHeightForWidth(self) -> bool:
        return True

    def heightForWidth(self, width: int) -> int:
        return self._height_for(QFontMetrics(self.font()), width)

    def _sync_wrap(self, force: bool = False) -> None:
        width = self.width()
        if not self._label or width <= 0:
            return
        if not force and width == self._wrap_width:
            return
        self._wrap_width = width
        metrics = QFontMetrics(self.font())
        wrapped = self._wrap(self._label, metrics, max(width - self._PADDING_X, 1))
        if super().text() != wrapped:
            super().setText(wrapped)
            self.updateGeometry()
        # QPushButton has a Fixed vertical size policy, so the layout ignores
        # heightForWidth and would clip the wrapped lines. Pin the height to
        # the wrapped line count so every line stays visible.
        height = metrics.height() * (wrapped.count("\n") + 1) + self._PADDING_Y
        if self.minimumHeight() != height or self.maximumHeight() != height:
            self.setFixedHeight(height)

    def _height_for(self, metrics: QFontMetrics, width: int) -> int:
        wrapped = self._wrap(
            self._label, metrics, max(int(width) - self._PADDING_X, 1)
        )
        return metrics.height() * (wrapped.count("\n") + 1) + self._PADDING_Y

    @staticmethod
    def _wrap(text: str, metrics: QFontMetrics, width: int) -> str:
        """Greedy wrap at character boundaries, preferring the last space."""
        lines: list[str] = []
        current = ""
        for char in text:
            candidate = current + char
            if current and metrics.horizontalAdvance(candidate) > width:
                split = current.rfind(" ")
                if split > 0:
                    lines.append(current[:split])
                    current = current[split + 1:] + char
                else:
                    lines.append(current)
                    current = char
            else:
                current = candidate
        if current:
            lines.append(current)
        return "\n".join(lines)


class VbaSetupScreen(QWidget):
    generated = Signal()
    cancelled = Signal()

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.template = None
        self._fields: dict[str, QWidget] = {}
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

        bottom = QHBoxLayout()
        self.btn_cancel = QPushButton()
        self.btn_cancel.setStyleSheet(style.BTN_GHOST)
        self.btn_cancel.clicked.connect(self.cancelled.emit)
        bottom.addWidget(self.btn_cancel)
        bottom.addStretch(1)
        self.btn_generate = QPushButton()
        self.btn_generate.setStyleSheet(style.BTN)
        self.btn_generate.clicked.connect(self._on_generate)
        bottom.addWidget(self.btn_generate)
        v.addLayout(bottom)

    # ---------- lifecycle ----------
    def start(self, name: str) -> None:
        self.template = get_template(name)
        self.error.setText("")
        self.refresh_texts()

    def refresh_texts(self) -> None:
        lang = Config.get().lang
        self.hint.setText(tr("vba_setup_hint", lang=lang))
        self.btn_cancel.setText(tr("vba_cancel", lang=lang))
        self.btn_generate.setText(tr("vba_generate", lang=lang))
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

    def _rebuild_form(self, lang: str) -> None:
        previous = self.values() if self._fields else {}
        self._clear_form()
        self._fields = {}
        style = _ui().Style
        for arg in self.template.args():
            label_text = arg.zh_label if lang == "zh" else arg.en_label
            if arg.required:
                label_text += " *"
            label = QLabel(label_text)
            label.setStyleSheet(style.LABEL_STEP)
            self.form_layout.addWidget(label)

            if arg.kind == "choice":
                widget = QComboBox()
                widget.setStyleSheet(style.INPUT)
                for value, zh_label, en_label in arg.choices:
                    widget.addItem(zh_label if lang == "zh" else en_label, value)
                index = widget.findData(previous.get(arg.key, arg.default))
                widget.setCurrentIndex(max(0, index))
            else:
                widget = QLineEdit()
                widget.setStyleSheet(style.INPUT)
                widget.setText(previous.get(arg.key, arg.default))
            self.form_layout.addWidget(widget)
            self._fields[arg.key] = widget

            hint_text = arg.zh_hint if lang == "zh" else arg.en_hint
            if hint_text:
                hint = QLabel(hint_text)
                hint.setStyleSheet(style.LABEL_TIP)
                hint.setWordWrap(True)
                self.form_layout.addWidget(hint)

        self.form_layout.addStretch(1)

    def _clear_form(self) -> None:
        while self.form_layout.count():
            item = self.form_layout.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.deleteLater()

    def values(self) -> dict[str, str]:
        result: dict[str, str] = {}
        for key, widget in self._fields.items():
            if isinstance(widget, QComboBox):
                result[key] = str(widget.currentData() or "")
            else:
                result[key] = widget.text()
        return result

    def _on_generate(self) -> None:
        if self.template is None:
            return
        errors = self.template.validate(self.values())
        if errors:
            self.error.setText("\n".join(errors))
            return
        self.error.setText("")
        self.generated.emit()

    def apply_style(self) -> None:
        style = _ui().Style
        self.title.setStyleSheet(style.LABEL_TITLE)
        self.desc.setStyleSheet(style.LABEL)
        self.hint.setStyleSheet(style.LABEL_TIP)
        self.error.setStyleSheet(style.LABEL_WARN)
        self.btn_cancel.setStyleSheet(style.BTN_GHOST)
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

        bottom = QHBoxLayout()
        self.btn_home = WrapButton()
        self.btn_home.setStyleSheet(style.BTN_GHOST)
        self.btn_home.clicked.connect(self.go_home.emit)
        bottom.addWidget(self.btn_home)
        bottom.addStretch(1)
        self.btn_copy = WrapButton()
        self.btn_copy.setStyleSheet(style.BTN_GHOST)
        self.btn_copy.clicked.connect(self.copy_requested.emit)
        bottom.addWidget(self.btn_copy)
        self.btn_back = WrapButton()
        self.btn_back.setStyleSheet(style.BTN_GHOST)
        self.btn_back.clicked.connect(self.back_requested.emit)
        bottom.addWidget(self.btn_back)
        self.btn_run = WrapButton()
        self.btn_run.setStyleSheet(style.BTN_GHOST)
        self.btn_run.clicked.connect(self.run_requested.emit)
        bottom.addWidget(self.btn_run)
        self.btn_undo = WrapButton()
        self.btn_undo.setStyleSheet(style.BTN_GHOST)
        self.btn_undo.clicked.connect(self.undo_requested.emit)
        self.btn_undo.setVisible(False)
        bottom.addWidget(self.btn_undo)
        self.btn_insert = WrapButton()
        self.btn_insert.setStyleSheet(style.BTN)
        self.btn_insert.clicked.connect(self.insert_requested.emit)
        bottom.addWidget(self.btn_insert)
        v.addLayout(bottom)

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
            "macro_workbook_required": "vba_xlsm_required",
            "save_workbook_first": "vba_saved_required",
            "excel_not_connected": "vba_no_excel",
            "insert_failed": "vba_insert_failed",
        }
        key = mapping.get(error)
        text = tr(key, lang=lang) if key else error
        # The raw COM text ("not trusted for the VB project") is noise once the
        # UI already explains the setting; keep it for other failures.
        if detail and error != "vbom_disabled":
            text = f"{text}\n{detail}"
        return text

    def _render_status(self, lang: str) -> None:
        blocking = any(issue.severity == "error" for issue in self._issues)
        vbom_off = bool(
            self._status is not None
            and not self._status.get("ok")
            and self._status.get("error") == "vbom_disabled"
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
        else:
            data = self._status.get("data") or {}
            if not data.get("macro_enabled"):
                text = tr("vba_xlsm_required", lang=lang)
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
