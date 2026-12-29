"""Settings window and the "a new version is available" flow.

Both dialogs borrow their colours from :mod:`mkr.gui` (imported lazily, exactly
like :mod:`mkr.license_gui`, because gui imports this module from ``launch()``).
"""
from __future__ import annotations

import threading
from pathlib import Path

from PySide6.QtCore import QObject, Qt, QTimer, QUrl, Signal
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from mkr import updater
from mkr.config import Config
from mkr.i18n import tr


def _ui():
    from mkr import gui as gui_module

    return gui_module


def _human_size(size: int) -> str:
    """"35.4 MB" for a byte count; "" when unknown."""
    if size <= 0:
        return ""
    value = float(size)
    for unit in ("KB", "MB", "GB"):
        value /= 1024.0
        if value < 1024 or unit == "GB":
            return f"{value:.1f} {unit}"
    return ""


def _links_text(lang: str) -> str:
    """Where to get the installer by hand when GitHub is unreachable."""
    return tr(
        "update_manual_links",
        lang=lang,
        baidu=updater.BAIDU_PAGE,
        pwd=updater.BAIDU_CODE,
        gh=updater.RELEASES_PAGE,
    )


class _CheckWorker(QObject):
    """Runs one GitHub request off the GUI thread."""

    done = Signal(object, str)  # (Release | None, error)

    def start(self) -> None:
        threading.Thread(target=self._run, daemon=True).start()

    def _run(self) -> None:
        try:
            release = updater.fetch_latest()
        except Exception as exc:  # noqa: BLE001 - any failure is just "no update"
            self.done.emit(None, str(exc) or exc.__class__.__name__)
        else:
            self.done.emit(release, "")


class _DownloadWorker(QObject):
    progress = Signal(int, int)
    done = Signal(str)
    failed = Signal(str)

    def __init__(self, release: updater.Release) -> None:
        super().__init__()
        self.release = release

    def start(self) -> None:
        threading.Thread(target=self._run, daemon=True).start()

    def _run(self) -> None:
        dest = updater.update_dir() / self.release.asset_name
        try:
            updater.download(
                self.release.asset_url,
                dest,
                self.release.sha256,
                progress=lambda done, total: self.progress.emit(done, total),
            )
        except Exception as exc:  # noqa: BLE001 - reported in the dialog
            self.failed.emit(str(exc) or exc.__class__.__name__)
        else:
            self.done.emit(str(dest))


def check_in_background(parent: QWidget, on_result) -> None:
    """Ask GitHub for the latest release; `on_result(release, error)` on the GUI thread."""
    worker = _CheckWorker(parent)  # parented, so Qt keeps it alive
    worker.done.connect(on_result)
    parent._update_worker = worker  # type: ignore[attr-defined]
    worker.start()


def auto_check(parent: QWidget) -> None:
    """Start-up check: only speaks up when there is a newer version to offer."""
    if not updater.updates_supported():
        return
    cfg = Config.get()
    if not cfg.auto_check_update:
        return

    def _done(release, error) -> None:
        if error or release is None:
            return  # offline / rate-limited: stay silent, never nag
        if not updater.is_newer(release.version):
            return
        if cfg.skipped_update_version == release.version:
            return
        show_update_dialog(parent, release)

    check_in_background(parent, _done)


def show_update_dialog(parent: QWidget, release: updater.Release) -> None:
    dialog = UpdateDialog(release, parent)
    dialog.exec()
    if dialog.skipped:
        cfg = Config.get()
        cfg.skipped_update_version = release.version
        cfg.save()


class UpdateDialog(QDialog):
    """Version notes + one-click download, checksum and install."""

    def __init__(self, release: updater.Release, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.release = release
        self.skipped = False
        self.lang = Config.get().lang
        self._worker: _DownloadWorker | None = None
        gui = _ui()
        self.setWindowTitle(tr("update_title", lang=self.lang, ver=release.version))
        self.setMinimumWidth(460)
        self.setStyleSheet(gui.Style.WINDOW)
        self._build()
        self._refresh()

    def _build(self) -> None:
        gui = _ui()
        outer = QVBoxLayout(self)
        outer.setContentsMargins(18, 16, 18, 16)
        outer.setSpacing(10)

        self.headline = QLabel()
        self.headline.setStyleSheet(gui.Style.LABEL_TITLE)
        outer.addWidget(self.headline)

        self.meta = QLabel()
        self.meta.setStyleSheet(gui.Style.LABEL_TIP)
        outer.addWidget(self.meta)

        card = QFrame()
        # Style.CARD is a bare `QFrame` rule, and QLabel is a QFrame — without
        # this reset every text line inside would paint its own rounded box.
        card.setStyleSheet(gui.Style.CARD + "QLabel { background: transparent; border: none; }")
        card_box = QVBoxLayout(card)
        card_box.setContentsMargins(10, 8, 10, 8)
        card_box.setSpacing(4)
        notes_label = QLabel(tr("update_notes_label", lang=self.lang))
        notes_label.setStyleSheet(gui.Style.LABEL)
        card_box.addWidget(notes_label)
        self.notes = QPlainTextEdit()
        self.notes.setReadOnly(True)
        self.notes.setFixedHeight(132)
        self.notes.setStyleSheet(gui.Style.INPUT + "QPlainTextEdit { padding: 6px; }")
        card_box.addWidget(self.notes)
        outer.addWidget(card)

        self.bar = QProgressBar()
        self.bar.setTextVisible(False)
        self.bar.setFixedHeight(6)
        self.bar.hide()
        outer.addWidget(self.bar)

        self.status = QLabel()
        self.status.setStyleSheet(gui.Style.LABEL_TIP)
        self.status.setWordWrap(True)
        outer.addWidget(self.status)

        footer = QHBoxLayout()
        footer.setSpacing(8)
        self.btn_page = QPushButton(tr("update_open_page", lang=self.lang))
        self.btn_page.setStyleSheet(gui.Style.BTN_GHOST)
        self.btn_page.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_page.clicked.connect(self._open_page)
        footer.addWidget(self.btn_page)
        footer.addStretch(1)
        self.btn_later = QPushButton(tr("update_later", lang=self.lang))
        self.btn_later.setStyleSheet(gui.Style.BTN_GHOST)
        self.btn_later.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_later.clicked.connect(self._later)
        footer.addWidget(self.btn_later)
        self.btn_now = QPushButton(tr("update_now", lang=self.lang))
        self.btn_now.setStyleSheet(gui.Style.BTN)
        self.btn_now.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_now.clicked.connect(self._start)
        footer.addWidget(self.btn_now)
        outer.addLayout(footer)

    def _refresh(self) -> None:
        release = self.release
        size = _human_size(release.size)
        self.headline.setText(tr("update_title", lang=self.lang, ver=release.version))
        self.meta.setText(
            tr(
                "update_current",
                lang=self.lang,
                cur=updater.current_version(),
                size=size or "—",
            )
        )
        self.notes.setPlainText(release.notes.strip() or tr("update_no_notes", lang=self.lang))

    # ---------- behaviour ----------
    def _open_page(self) -> None:
        QDesktopServices.openUrl(QUrl(updater.RELEASES_PAGE))

    def _later(self) -> None:
        self.skipped = True
        self.reject()

    def _start(self) -> None:
        if not updater.updates_supported():
            QMessageBox.information(
                self, tr("settings_title", lang=self.lang), tr("settings_dev_build", lang=self.lang)
            )
            return
        if not self.release.sha256:
            QMessageBox.warning(
                self,
                tr("update_title", lang=self.lang, ver=self.release.version),
                tr("update_no_checksum", lang=self.lang),
            )
            self._open_page()
            return
        self.btn_now.setEnabled(False)
        self.btn_later.setEnabled(False)
        self.bar.show()
        self.bar.setRange(0, 0)  # busy until the first byte arrives
        self.status.setText(tr("update_downloading", lang=self.lang, done="0 %", total=""))
        worker = _DownloadWorker(self.release)
        worker.progress.connect(self._on_progress)
        worker.done.connect(self._on_done)
        worker.failed.connect(self._on_failed)
        self._worker = worker
        worker.start()

    def _on_progress(self, done: int, total: int) -> None:
        if total > 0:
            self.bar.setRange(0, total)
            self.bar.setValue(done)
            text = f"{done * 100 // total} %"
        else:
            text = _human_size(done)
        self.status.setText(
            tr(
                "update_downloading",
                lang=self.lang,
                done=text,
                total=_human_size(total) or "",
            )
        )

    def _on_done(self, path: str) -> None:
        self.bar.setRange(0, 100)
        self.bar.setValue(100)
        if not updater.install_and_restart(Path(path)):
            self._offer_manual_install(path)
            return
        self.status.setText(tr("update_ready", lang=self.lang, path=path))
        # Keep the window up long enough to read where the file went; the helper
        # waits for this process, so it only installs after the app is gone.
        QTimer.singleShot(2500, self._quit_app)

    def _offer_manual_install(self, path: str) -> None:
        """The silent install could not even be handed over: do it by hand."""
        self.bar.hide()
        self.btn_now.setEnabled(True)
        self.btn_later.setEnabled(True)
        QMessageBox.warning(
            self,
            tr("update_title", lang=self.lang, ver=self.release.version),
            tr("update_install_manual", lang=self.lang, path=path),
        )
        self.status.clear()
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(Path(path).parent)))

    def _quit_app(self) -> None:
        app = QApplication.instance()
        if app is not None:
            app.quit()

    def _on_failed(self, error: str) -> None:
        self.bar.hide()
        self.btn_now.setEnabled(True)
        self.btn_later.setEnabled(True)
        self.status.clear()
        key = "update_cert_failed" if updater.is_cert_error(error) else "update_failed"
        QMessageBox.warning(
            self,
            tr("update_title", lang=self.lang, ver=self.release.version),
            tr(key, lang=self.lang, err=error) + "\n\n" + _links_text(self.lang),
        )


class SettingsDialog(QDialog):
    """The one settings screen: automatic updates + a manual check."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.lang = Config.get().lang
        self._worker: _CheckWorker | None = None
        gui = _ui()
        self.setWindowTitle(tr("settings_title", lang=self.lang))
        self.setMinimumWidth(420)
        self.setStyleSheet(gui.Style.WINDOW)
        self._build()

    def _build(self) -> None:
        gui = _ui()
        outer = QVBoxLayout(self)
        outer.setContentsMargins(18, 16, 18, 16)
        outer.setSpacing(10)

        title = QLabel(tr("settings_title", lang=self.lang))
        title.setStyleSheet(gui.Style.LABEL_TITLE)
        outer.addWidget(title)

        card = QFrame()
        card.setStyleSheet(
            gui.Style.CARD
            + "QLabel { background: transparent; border: none; }"
            + f"""
            QCheckBox {{ background: transparent; color: {gui._TEXT}; font-size: 12px; spacing: 8px; }}
            QCheckBox::indicator {{ width: 18px; height: 18px; border-radius: 10px;
                                    border: 2px solid {gui._BORDER_SOFT}; background: {gui._BG_DEEP}; }}
            QCheckBox::indicator:hover {{ border: 2px solid {gui._WARN}; }}
            QCheckBox::indicator:checked {{ background: {gui._WARN};
                                            border: 2px solid {gui._WARN_RING}; }}
            QCheckBox:disabled {{ color: {gui._TEXT_DIM}; }}
            """
        )
        box = QVBoxLayout(card)
        box.setContentsMargins(10, 8, 10, 8)
        box.setSpacing(4)
        cfg = Config.get()
        self.chk_auto = QCheckBox(tr("settings_auto_update", lang=self.lang))
        self.chk_auto.setChecked(cfg.auto_check_update)
        self.chk_auto.setEnabled(updater.updates_supported())
        self.chk_auto.toggled.connect(self._toggle_auto)
        box.addWidget(self.chk_auto)
        self.tip = QLabel(
            tr("settings_auto_update_tip", lang=self.lang)
            if updater.updates_supported()
            else tr("settings_dev_build", lang=self.lang)
        )
        self.tip.setStyleSheet(gui.Style.LABEL_TIP)
        self.tip.setWordWrap(True)
        box.addWidget(self.tip)
        outer.addWidget(card)

        self.version_label = QLabel(
            tr("settings_version", lang=self.lang, ver=updater.current_version())
        )
        self.version_label.setStyleSheet(gui.Style.LABEL)
        outer.addWidget(self.version_label)

        self.status = QLabel()
        self.status.setStyleSheet(gui.Style.LABEL_TIP)
        self.status.setWordWrap(True)
        outer.addWidget(self.status)

        footer = QHBoxLayout()
        footer.setSpacing(8)
        self.btn_check = QPushButton(tr("settings_check_now", lang=self.lang))
        self.btn_check.setStyleSheet(gui.Style.BTN)
        self.btn_check.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_check.clicked.connect(self._check)
        footer.addWidget(self.btn_check)
        # Escape hatch for a blocked TLS connection: the browser can still open
        # the release page, so the customer can update by hand.
        self.btn_page = QPushButton(tr("update_open_page", lang=self.lang))
        self.btn_page.setStyleSheet(gui.Style.BTN_GHOST)
        self.btn_page.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_page.clicked.connect(self._open_page)
        self.btn_page.hide()
        footer.addWidget(self.btn_page)
        # Mirrors the installer for customers who cannot open GitHub at all.
        self.btn_baidu = QPushButton(tr("update_open_baidu", lang=self.lang))
        self.btn_baidu.setStyleSheet(gui.Style.BTN_GHOST)
        self.btn_baidu.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_baidu.clicked.connect(self._open_baidu)
        self.btn_baidu.hide()
        footer.addWidget(self.btn_baidu)
        footer.addStretch(1)
        btn_close = QPushButton(tr("vip_close", lang=self.lang))
        btn_close.setStyleSheet(gui.Style.BTN_GHOST)
        btn_close.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_close.clicked.connect(self.accept)
        footer.addWidget(btn_close)
        outer.addLayout(footer)

    # ---------- behaviour ----------
    def _open_page(self) -> None:
        QDesktopServices.openUrl(QUrl(updater.RELEASES_PAGE))

    def _open_baidu(self) -> None:
        QDesktopServices.openUrl(QUrl(updater.BAIDU_PAGE))

    def _toggle_auto(self, checked: bool) -> None:
        cfg = Config.get()
        cfg.auto_check_update = bool(checked)
        cfg.save()

    def _check(self) -> None:
        self.btn_check.setEnabled(False)
        self.btn_check.setText(tr("settings_checking", lang=self.lang))
        self.status.clear()
        self.btn_page.hide()
        self.btn_baidu.hide()

        def _done(release, error) -> None:
            self.btn_check.setEnabled(True)
            self.btn_check.setText(tr("settings_check_now", lang=self.lang))
            if error or release is None:
                key = "update_cert_failed" if updater.is_cert_error(error) else "settings_check_failed"
                self.status.setText(
                    tr(key, lang=self.lang, err=error) + "\n\n" + _links_text(self.lang)
                )
                self.status.setTextInteractionFlags(
                    Qt.TextInteractionFlag.TextSelectableByMouse
                )
                self.btn_page.show()
                self.btn_baidu.show()
                return
            if not updater.is_newer(release.version):
                self.status.setText(
                    tr("settings_up_to_date", lang=self.lang, ver=updater.current_version())
                )
                return
            self.status.clear()
            show_update_dialog(self, release)

        check_in_background(self, _done)
