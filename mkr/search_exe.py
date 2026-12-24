"""跨表查找 · 独立小工具（打包成 EXE 的入口）。

只依赖 Python 运行时（已随 EXE 打包）、PySide6 与本机已安装的 Microsoft Office：
打开 Excel 并打开要查的工作簿，填好内容点「直接运行」即可，结果写进新工作表。
"""

from __future__ import annotations

import json
import os
import sys
import tempfile
import time
import traceback
from pathlib import Path

from PySide6.QtCore import QTimer
from PySide6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QVBoxLayout,
    QWidget,
)

from mkr.excel_bridge import ExcelComBridge
from mkr.vba import get_template

BG = "#2E1A47"
CARD = "#3B2458"
FIELD = "#4A2F6B"
LINE = "#6B3FA0"
GOLD = "#FFD27A"
INK = "#F3ECFF"
MUTED = "#C9B6E4"
EXCEL_SUFFIXES = (".xlsx", ".xlsm", ".xlsb", ".xls", ".xltx", ".xltm")


def _excel_path(mime) -> str:
    if not mime.hasUrls():
        return ""
    for url in mime.urls():
        path = url.toLocalFile()
        if path and path.lower().endswith(EXCEL_SUFFIXES):
            return path
    return ""


class BookEdit(QLineEdit):
    """工作簿输入框：把 Excel 文件拖进来即填入路径。"""

    def __init__(self) -> None:
        super().__init__()
        self.setAcceptDrops(True)
        self.setPlaceholderText("把 Excel 文件拖到这里；留空 = 当前活动的 Excel")

    def dragEnterEvent(self, event) -> None:  # noqa: N802 (Qt naming)
        if _excel_path(event.mimeData()):
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dragMoveEvent(self, event) -> None:  # noqa: N802
        if _excel_path(event.mimeData()):
            event.acceptProposedAction()
        else:
            super().dragMoveEvent(event)

    def dropEvent(self, event) -> None:  # noqa: N802
        path = _excel_path(event.mimeData())
        if path:
            self.setText(path)
            event.acceptProposedAction()
        else:
            super().dropEvent(event)


STYLE = f"""
QWidget {{ background: {BG}; color: {INK}; font-family: "Microsoft YaHei UI", "Segoe UI"; }}
QLabel#title {{ font-size: 20px; font-weight: 700; color: {GOLD}; }}
QLabel#sub {{ color: {MUTED}; font-size: 12px; }}
QLabel#note {{ color: {MUTED}; font-size: 12px; }}
QLineEdit {{
    background: {FIELD}; border: 1px solid {LINE}; border-radius: 8px;
    padding: 6px 8px; selection-background-color: {LINE};
}}
QLineEdit:focus {{ border: 1px solid {GOLD}; }}
QRadioButton {{ padding: 2px 6px; }}
QPushButton {{
    background: {CARD}; border: 1px solid {LINE}; border-radius: 8px; padding: 7px 14px;
}}
QPushButton:hover {{ border: 1px solid {GOLD}; }}
QPushButton#primary {{
    background: {GOLD}; color: {BG}; font-weight: 700; border: none;
}}
QPushButton#primary:disabled {{ background: {LINE}; color: {MUTED}; }}
"""


class SearchWindow(QWidget):
    def __init__(self, *, connect_excel: bool = True) -> None:
        super().__init__()
        self.template = get_template("SearchRows")
        self.bridge = ExcelComBridge()
        self._undo: tuple[str, str] | None = None
        self.setWindowTitle("跨表查找")
        self.setMinimumWidth(560)
        self.setAcceptDrops(True)
        self.setStyleSheet(STYLE)
        self._build()
        self._timer = QTimer(self)
        self._timer.timeout.connect(self._refresh_connection)
        if connect_excel:
            self._timer.start(2000)
            self._refresh_connection()
        else:
            self.conn.setText("")

    # ---------- ui ----------
    def _build(self) -> None:
        v = QVBoxLayout(self)
        v.setContentsMargins(18, 16, 18, 14)
        v.setSpacing(10)

        title = QLabel("跨表查找")
        title.setObjectName("title")
        v.addWidget(title)
        sub = QLabel(
            "先打开 Excel 和要查的工作簿；命中的行会连同表头抄到新工作表，原表不动。"
        )
        sub.setObjectName("sub")
        sub.setWordWrap(True)
        v.addWidget(sub)

        self.conn = QLabel("")
        self.conn.setObjectName("sub")
        v.addWidget(self.conn)

        v.addWidget(self._label("使用的工作簿"))
        self.ed_book = BookEdit()
        v.addWidget(self.ed_book)

        grid = QGridLayout()
        grid.setHorizontalSpacing(12)
        grid.setVerticalSpacing(8)
        self.ed_keyword = QLineEdit()
        self.ed_keyword.setPlaceholderText("例如学号 2023301174")
        self.ed_column = QLineEdit()
        self.ed_column.setPlaceholderText("留空 = 所有列都找；填 A 这种更准")
        self.ed_skip = QLineEdit()
        self.ed_skip.setPlaceholderText("例如 说明,汇总（用逗号隔开）")
        self.ed_header = QLineEdit("1")
        self.ed_copy = QLineEdit("1")
        self.ed_target = QLineEdit("查找结果")
        self.rb_contains = QRadioButton("包含即可")
        self.rb_exact = QRadioButton("完全一致")
        self.rb_contains.setChecked(True)
        self._match = QButtonGroup(self)
        self._match.addButton(self.rb_contains)
        self._match.addButton(self.rb_exact)

        pairs = [
            ("查找内容 *", self.ed_keyword),
            ("匹配方式", self._match_row()),
            ("只在哪一列找", self.ed_column),
            ("跳过的工作表", self.ed_skip),
            ("表头行数", self.ed_header),
            ("表头抄几行", self.ed_copy),
            ("结果工作表名", self.ed_target),
        ]
        for i, (label, widget) in enumerate(pairs):
            row, col = divmod(i, 2)
            grid.addWidget(self._label(label), row * 2, col)
            grid.addWidget(widget, row * 2 + 1, col)
        grid.setColumnStretch(0, 1)
        grid.setColumnStretch(1, 1)
        v.addLayout(grid)

        self.note = QLabel("")
        self.note.setObjectName("note")
        self.note.setWordWrap(True)
        v.addWidget(self.note)

        v.addStretch(1)
        row = QHBoxLayout()
        self.btn_undo = QPushButton("撤销运行")
        self.btn_undo.setVisible(False)
        self.btn_undo.clicked.connect(self._undo_run)
        row.addWidget(self.btn_undo)
        row.addStretch(1)
        self.btn_close = QPushButton("退出")
        self.btn_close.clicked.connect(self.close)
        row.addWidget(self.btn_close)
        self.btn_run = QPushButton("直接运行")
        self.btn_run.setObjectName("primary")
        self.btn_run.clicked.connect(self._run)
        row.addWidget(self.btn_run)
        v.addLayout(row)

    def _label(self, text: str) -> QLabel:
        label = QLabel(text)
        label.setStyleSheet(f"color: {MUTED}; font-size: 12px;")
        return label

    def _match_row(self) -> QWidget:
        host = QWidget()
        row = QHBoxLayout(host)
        row.setContentsMargins(0, 0, 0, 0)
        row.addWidget(self.rb_contains)
        row.addWidget(self.rb_exact)
        row.addStretch(1)
        return host

    # 窗口任意位置都能接住拖进来的 Excel 文件
    def dragEnterEvent(self, event) -> None:  # noqa: N802
        if _excel_path(event.mimeData()):
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dropEvent(self, event) -> None:  # noqa: N802
        path = _excel_path(event.mimeData())
        if path:
            self.ed_book.setText(path)
            event.acceptProposedAction()
        else:
            super().dropEvent(event)

    # ---------- excel ----------
    def _try_connect(self) -> bool:
        for _ in range(2):
            if self.bridge.is_connected():
                return True
            self.bridge.connect()
        return self.bridge.is_connected()

    def _ensure_excel(self, book: str) -> bool:
        """接上 Excel；只给了文件时，必要时替用户双击打开它。"""
        if self._try_connect():
            return True
        if not book:
            return False
        try:
            os.startfile(book)  # noqa: S606 (Windows shell open)
        except OSError:
            return False
        for _ in range(25):
            time.sleep(0.4)
            if self._try_connect():
                return True
        return False
    def _refresh_connection(self) -> None:
        try:
            if not self._try_connect():
                self.conn.setText("未连接 Excel —— 请先打开 Excel 和要查的工作簿。")
                return
        except Exception:
            self.conn.setText("未连接 Excel —— 请先打开 Excel 和要查的工作簿。")
            return
        try:
            name = self.bridge.workbook_name() if self.bridge.is_connected() else ""
        except Exception:
            name = ""
        book = self.ed_book.text().strip()
        if name:
            if book and os.path.basename(book) and os.path.basename(book) not in name:
                self.conn.setText(
                    f"当前活动：{name}（已指定 {os.path.basename(book)}，运行时切过去）"
                )
            else:
                self.conn.setText(f"已连接：{name}")
        else:
            self.conn.setText("未连接 Excel —— 请先打开 Excel 和要查的工作簿。")

    def values(self) -> dict[str, str]:
        return {
            "keyword": self.ed_keyword.text().strip(),
            "match": "exact" if self.rb_exact.isChecked() else "contains",
            "column": self.ed_column.text().strip(),
            "skip": self.ed_skip.text().strip(),
            "header_rows": self.ed_header.text().strip() or "0",
            "copy_rows": self.ed_copy.text().strip() or "1",
            "target": self.ed_target.text().strip() or "查找结果",
        }

    def _set_note(self, text: str) -> None:
        self.note.setText(text)

    def _run(self) -> None:
        values = self.values()
        errors = self.template.validate(values)
        if errors:
            self._set_note("\n".join(errors))
            return
        book = self.ed_book.text().strip()
        if book and not os.path.isfile(book):
            self._set_note(f"找不到这个文件：{book}")
            return
        self._set_note("正在连接 Excel……")
        self.btn_run.setEnabled(False)
        QApplication.processEvents()
        if not self._ensure_excel(book):
            self.btn_run.setEnabled(True)
            self._set_note("没有找到 Excel：请先打开 Excel 并打开要查的工作簿。")
            return
        if book:
            focus = self.bridge.focus_workbook(book)
            if not focus.get("ok"):
                self.btn_run.setEnabled(True)
                self._set_note(self._error_text(focus))
                return
            self.conn.setText(f"已连接：{os.path.basename(book)}")
        self._set_note("正在运行……")
        QApplication.processEvents()
        try:
            code = self.template.build(**values)
            result = self.bridge.run_vba_module_live(self.template.module_name, code)
        except Exception as exc:  # COM 层意外错误也要让用户看到
            self.btn_run.setEnabled(True)
            self._set_note(f"运行失败：{exc}")
            return
        self.btn_run.setEnabled(True)
        data = result.get("data") or {}
        if not result.get("ok"):
            self._set_note(self._error_text(result))
            return
        if data.get("backup") and data.get("original"):
            self._undo = (data["backup"], data["original"])
            self.btn_undo.setVisible(True)
        text = f"运行完成，用时 {data.get('elapsed', 0)} 秒。"
        timings = data.get("timings") or {}
        parts = [
            f"{name} {timings[key]}s"
            for key, name in (
                ("macro", "查找"),
                ("insert", "写宏"),
                ("backup", "备份"),
                ("save", "保存"),
            )
            if timings.get(key)
        ]
        if parts:
            text += "\n其中：" + " / ".join(parts)
        if data.get("saved") is False:
            text += "\n结果未能自动保存，请在 Excel 里按 Ctrl+S。"
        self._set_note(text)
        try:
            self.bridge.present_active_workbook()
        except Exception:
            pass

    def _undo_run(self) -> None:
        if not self._undo:
            return
        if (
            QMessageBox.question(
                self,
                "撤销运行",
                "恢复到运行前的文件，并重新打开？",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            != QMessageBox.StandardButton.Yes
        ):
            return
        backup, original = self._undo
        result = self.bridge.undo_vba_run(backup, original)
        if result.get("ok"):
            self._undo = None
            self.btn_undo.setVisible(False)
            self._set_note("已恢复运行前的文件。")
        else:
            self._set_note(self._error_text(result))

    def _error_text(self, result: dict) -> str:
        code = str(result.get("error") or "")
        hints = {
            "excel_not_connected": "没有找到 Excel：请先打开 Excel 和要查的工作簿。",
            "no_workbook": "Excel 里没有打开的工作簿。",
            "save_workbook_first": "请先把工作簿保存成文件，再来运行。",
            "file_not_found": "找不到这个文件，请重新拖一次。",
            "open_failed": "这个工作簿打不开，请先在 Excel 里打开它。",
            "vbom_disabled": (
                "没能自动完成 Excel 的 VBA 信任设置（可能被公司策略锁定）："
                "请打开 文件 → 选项 → 信任中心 → 宏设置，勾选"
                "「信任对 VBA 工程对象模型的访问」后重试。"
            ),
            "vbom_restart_needed": (
                "VBA 信任设置已自动开启，但需要重启一次 Excel 才能生效："
                "请先保存或关闭未命名的工作簿，再运行一次。"
            ),
            "invalid_module_name": "模块名不合法。",
            "empty_code": "生成的代码为空。",
        }
        text = hints.get(code, "")
        detail = str(result.get("detail") or result.get("message") or "")
        if not text:
            text = f"运行失败：{code}"
        return f"{text}\n{detail}".strip()


def _selftest(path: str) -> None:
    """无界面自检：打包后的 EXE 用它确认依赖齐全。"""
    report = {"ok": False}
    try:
        template = get_template("SearchRows")
        code = template.build(
            keyword="2023301174",
            match="contains",
            column="",
            skip="",
            header_rows="1",
            copy_rows="1",
            target="对账结果",
        )
        bridge = ExcelComBridge()
        report = {
            "ok": bool(code) and template.module_name == "Clara_SearchRows",
            "module": template.module_name,
            "code_lines": len(code.splitlines()),
            "bridge": type(bridge).__name__,
            "python": sys.version,
        }
        # 确认 Qt 平台插件齐全：用 offscreen 建一次真窗口，不需要桌面。
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        app = QApplication.instance() or QApplication([])
        window = SearchWindow(connect_excel=False)
        report["qt"] = app.applicationName() or "qt"
        report["window"] = [window.width(), window.height()]
        report["ok"] = report["ok"] and window.width() > 0
        window.close()
    except Exception:
        report = {"ok": False, "error": traceback.format_exc()}
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(report, fh, ensure_ascii=False, indent=2)


def main() -> int:
    if "--selftest" in sys.argv:
        target = os.path.join(tempfile.gettempdir(), "clara_search_selftest.json")
        _selftest(target)
        return 0
    app = QApplication(sys.argv)
    app.setApplicationName("跨表查找")
    icon = Path(__file__).resolve().parent / "assets" / "clara.ico"
    if icon.is_file():
        from PySide6.QtGui import QIcon

        app.setWindowIcon(QIcon(str(icon)))
    window = SearchWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
