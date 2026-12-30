"""VIP activation window.

Two jobs:
  * ``ensure_licensed()`` — the start-up gate.  Five free runs ("Run now" /
    "Generate code"); once they are gone the app only opens for VIP machines.
  * ``show_vip_dialog()`` — the same window, opened on demand from the title
    bar (or when the last free run is spent) so a trial user can activate
    whenever they want.

Colours and QSS come from :mod:`mkr.gui` (imported lazily: gui imports this
module from ``launch()``).
"""
from __future__ import annotations

import html
from pathlib import Path

from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QGuiApplication, QPixmap
from PySide6.QtWidgets import (
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from mkr.config import Config
from mkr.i18n import SUPPORT_MAIL, tr
from mkr.license import License, parse_token

_ASSETS = Path(__file__).resolve().parent / "assets"
_MONO = '"Cascadia Mono", "Consolas", "Courier New"'
# Same gold as the rest of the UI's highlights, so the link is readable on purple.
_MAIL_COLOR = "#FFD27A"


def _steps_html(text: str, copied: str | None = None) -> str:
    """The step list as rich text, with the support mailbox as a clickable link.

    ``copied`` swaps the link caption for the short confirmation shown after a
    click, so the label itself doubles as the "copied" toast.
    """
    shown = html.escape(copied) if copied else SUPPORT_MAIL
    link = (
        f'<a href="mailto:{SUPPORT_MAIL}" '
        f'style="color:{_MAIL_COLOR}; text-decoration:underline;"><u>{shown}</u></a>'
    )
    return html.escape(text).replace("\n", "<br>").replace(SUPPORT_MAIL, link)


def _ui():
    from mkr import gui as gui_module

    return gui_module


class LicenseDialog(QDialog):
    """Machine code + two payment QRs + activation-code box."""

    def __init__(self, lic: License, expired: bool = False, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.lic = lic
        self.expired = expired
        self.lang = Config.get().lang
        gui = _ui()
        self.setWindowTitle(tr("vip_title", lang=self.lang))
        self.setMinimumWidth(540)
        self.setStyleSheet(gui.Style.WINDOW)
        self._build()
        self._refresh()

    # ---------- layout ----------
    def _build(self) -> None:
        gui = _ui()
        lang = self.lang
        outer = QVBoxLayout(self)
        outer.setContentsMargins(18, 16, 18, 16)
        outer.setSpacing(10)

        title = QLabel(tr("vip_title", lang=lang))
        title.setStyleSheet(gui.Style.LABEL_TITLE)
        outer.addWidget(title)

        price = QLabel(tr("vip_price", lang=lang))
        price.setStyleSheet(gui.Style.LABEL)
        price.setWordWrap(True)
        outer.addWidget(price)

        self.status = QLabel()
        self.status.setWordWrap(True)
        self.status.setStyleSheet(gui.Style.LABEL_WARN)
        outer.addWidget(self.status)

        # ---- machine code ----
        card = QFrame()
        card.setStyleSheet(gui.Style.CARD)
        row = QHBoxLayout(card)
        row.setContentsMargins(8, 4, 8, 4)
        row.setSpacing(8)
        code_label = QLabel(tr("vip_machine_label", lang=lang))
        code_label.setStyleSheet(gui.Style.LABEL_TIP)
        row.addWidget(code_label)
        self.machine_edit = QLineEdit(self.lic.machine)
        self.machine_edit.setReadOnly(True)
        self.machine_edit.setStyleSheet(gui.Style.INPUT + f"QLineEdit {{ font-family: {_MONO}; }}")
        row.addWidget(self.machine_edit, stretch=1)
        self.btn_copy = QPushButton(tr("vip_copy", lang=lang))
        self.btn_copy.setStyleSheet(gui.Style.BTN_GHOST)
        self.btn_copy.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_copy.clicked.connect(self._copy_code)
        row.addWidget(self.btn_copy)
        outer.addWidget(card)

        # ---- the two payment QRs ----
        qr_row = QHBoxLayout()
        qr_row.setSpacing(10)
        for filename, caption in (
            ("qr_wechat.png", "vip_qr_wechat"),
            ("qr_alipay.jpg", "vip_qr_alipay"),
        ):
            qr_row.addWidget(self._qr_card(filename, tr(caption, lang=lang)))
        outer.addLayout(qr_row)

        self.steps = QLabel(_steps_html(tr("vip_steps", lang=lang)))
        self.steps.setStyleSheet(gui.Style.LABEL_TIP)
        self.steps.setWordWrap(True)
        self.steps.setTextFormat(Qt.TextFormat.RichText)
        self.steps.setToolTip(tr("vip_mail_tip", lang=lang))
        self.steps.linkActivated.connect(self._copy_mail)
        outer.addWidget(self.steps)

        # ---- activation code ----
        code_row = QHBoxLayout()
        code_row.setSpacing(8)
        self.code_edit = QPlainTextEdit()
        self.code_edit.setPlaceholderText(tr("vip_code_placeholder", lang=lang))
        self.code_edit.setFixedHeight(78)
        self.code_edit.setStyleSheet(gui.Style.INPUT + f"QPlainTextEdit {{ font-family: {_MONO}; }}")
        code_row.addWidget(self.code_edit, stretch=1)
        side = QVBoxLayout()
        side.setSpacing(6)
        self.btn_import = QPushButton(tr("vip_import", lang=lang))
        self.btn_import.setStyleSheet(gui.Style.BTN_GHOST)
        self.btn_import.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_import.clicked.connect(self._import_file)
        side.addWidget(self.btn_import)
        self.btn_activate = QPushButton(tr("vip_activate", lang=lang))
        self.btn_activate.setStyleSheet(gui.Style.BTN)
        self.btn_activate.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_activate.clicked.connect(self._on_activate)
        side.addWidget(self.btn_activate)
        code_row.addLayout(side)
        outer.addLayout(code_row)

        # ---- footer ----
        footer = QHBoxLayout()
        footer.addStretch(1)
        self.btn_later = QPushButton(tr("vip_quit" if self.expired else "vip_later", lang=lang))
        self.btn_later.setStyleSheet(gui.Style.BTN_GHOST)
        self.btn_later.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_later.clicked.connect(self.reject)
        footer.addWidget(self.btn_later)
        outer.addLayout(footer)

    def _qr_card(self, filename: str, caption: str) -> QFrame:
        gui = _ui()
        card = QFrame()
        card.setStyleSheet(gui.Style.CARD)
        box = QVBoxLayout(card)
        box.setContentsMargins(8, 8, 8, 8)
        box.setSpacing(6)
        image = QLabel()
        image.setAlignment(Qt.AlignmentFlag.AlignCenter)
        pixmap = QPixmap(str(_ASSETS / filename))
        if pixmap.isNull():
            image.setText(tr("vip_qr_missing", lang=self.lang))
            image.setStyleSheet(gui.Style.LABEL_TIP)
        else:
            image.setPixmap(pixmap.scaledToHeight(210, Qt.TransformationMode.SmoothTransformation))
        box.addWidget(image)
        label = QLabel(caption)
        label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        label.setStyleSheet(gui.Style.LABEL)
        box.addWidget(label)
        return card

    # ---------- behaviour ----------
    def _refresh(self) -> None:
        gui = _ui()
        lang = self.lang
        if self.lic.vip:
            self.status.setText(tr("vip_status_vip", lang=lang))
            self.status.setStyleSheet(gui.Style.LABEL_TIP)
            self.code_edit.setEnabled(False)
            self.btn_activate.setEnabled(False)
            self.btn_later.setText(tr("vip_close", lang=lang))
        else:
            self.status.setStyleSheet(gui.Style.LABEL_WARN)
            if self.lic.tampered:
                self.status.setText(tr("vip_status_tampered", lang=lang))
            elif self.lic.remaining > 0:
                self.status.setText(tr("vip_status_trial", lang=lang, n=self.lic.remaining))
            else:
                self.status.setText(tr("vip_status_expired", lang=lang))

    def _copy_code(self) -> None:
        lang = self.lang
        QGuiApplication.clipboard().setText(self.lic.machine)
        self.btn_copy.setText(tr("vip_copied", lang=lang))
        QTimer.singleShot(1600, lambda: self.btn_copy.setText(tr("vip_copy", lang=lang)))

    def _copy_mail(self, _href: str = "") -> None:
        """Clicking the address copies it — few PCs have a mail client wired up."""
        lang = self.lang
        QGuiApplication.clipboard().setText(SUPPORT_MAIL)
        self.steps.setText(_steps_html(tr("vip_steps", lang=lang), copied=tr("vip_copied", lang=lang)))
        QTimer.singleShot(
            1600, lambda: self.steps.setText(_steps_html(tr("vip_steps", lang=lang)))
        )

    def _import_file(self) -> None:
        """Read the .lic file the author sent and activate it straight away."""
        lang = self.lang
        path, _ = QFileDialog.getOpenFileName(
            self,
            tr("vip_import_title", lang=lang),
            str(Path.home()),
            "*.lic *.txt (*.lic *.txt);;All files (*)",
        )
        if not path:
            return
        try:
            text = Path(path).read_text(encoding="utf-8", errors="ignore")
        except OSError:
            text = ""
        if not parse_token(text):
            QMessageBox.warning(self, tr("vip_bad_title", lang=lang), tr("vip_import_bad", lang=lang))
            return
        self.code_edit.setPlainText(text)
        self._on_activate()

    def _on_activate(self) -> None:
        if self.lic.vip:
            return
        lang = self.lang
        if self.lic.activate(self.code_edit.toPlainText()):
            QMessageBox.information(self, tr("vip_ok_title", lang=lang), tr("vip_ok", lang=lang))
            self._refresh()
            self.accept()
        else:
            QMessageBox.warning(self, tr("vip_bad_title", lang=lang), tr("vip_bad", lang=lang))
            self.code_edit.selectAll()
            self.code_edit.setFocus()


def show_vip_dialog(lic: License, parent: QWidget | None = None) -> bool:
    """Open the window from the title bar.  True once the PC is VIP."""
    dialog = LicenseDialog(lic, expired=not lic.can_run(), parent=parent)
    dialog.exec()
    return lic.vip


def ensure_licensed(lic: License | None = None) -> bool:
    """Start-up gate.  False → the caller must not open the main window.

    Opening the app is free; the trial counter is only spent by Run now /
    Generate code (see :meth:`mkr.license.License.consume`).
    """
    lic = lic or License.get()
    if lic.can_run():
        return True
    LicenseDialog(lic, expired=True).exec()
    return lic.vip
