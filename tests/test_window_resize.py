"""v1.6.5: the frameless panel must be resizable from every edge/corner."""

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PySide6.QtCore import QPoint, QRect
from PySide6.QtWidgets import QApplication, QSizeGrip

from mkr.gui import MIN_H, MIN_W, SidecarWindow


class FakeBridge:
    def is_connected(self) -> bool:
        return False

    def refresh_binding(self) -> bool:
        return False

    def workbook_name(self) -> str:
        return ""


@pytest.fixture(scope="module")
def app():
    return QApplication.instance() or QApplication([])


@pytest.fixture()
def win(app):
    w = SidecarWindow(FakeBridge())
    w.resize(400, 500)
    yield w
    w.close()
    w.deleteLater()


def test_resize_zone_detects_every_border(win):
    w, h = win.width(), win.height()
    assert win._resize_zone(QPoint(1, h // 2)) == "l"
    assert win._resize_zone(QPoint(w - 1, h // 2)) == "r"
    assert win._resize_zone(QPoint(w // 2, 1)) == "t"
    assert win._resize_zone(QPoint(w // 2, h - 1)) == "b"
    assert win._resize_zone(QPoint(1, 1)) == "lt"
    assert win._resize_zone(QPoint(w - 1, h - 1)) == "rb"
    assert win._resize_zone(QPoint(w // 2, h // 2)) == ""


def test_resize_grows_from_right_bottom(win):
    start = QRect(100, 100, 400, 500)
    win.setGeometry(start)
    win._resize_edge = "rb"
    win._resize_start_geom = start
    win._resize_start_pos = QPoint(1000, 1000)
    win._apply_resize(QPoint(1030, 1040))

    assert win.width() == 430
    assert win.height() == 540


def test_resize_clamps_to_minimum(win):
    start = QRect(100, 100, 400, 500)
    win.setGeometry(start)
    win._resize_edge = "l"
    win._resize_start_geom = start
    win._resize_start_pos = QPoint(100, 100)
    win._apply_resize(QPoint(2000, 100))  # drag far right → too small

    assert win.width() == MIN_W
    # left edge must move so the right edge stays put
    assert win.geometry().right() == start.right()


def test_minimum_height_respected(win):
    start = QRect(100, 100, 400, 500)
    win.setGeometry(start)
    win._resize_edge = "t"
    win._resize_start_geom = start
    win._resize_start_pos = QPoint(100, 100)
    win._apply_resize(QPoint(100, 2000))

    assert win.height() == MIN_H


def test_size_grip_is_present_and_cornered(win):
    grips = win.findChildren(QSizeGrip)
    assert grips, "a visible corner grip should exist"
    grip = grips[0]
    win.resize(420, 520)
    win._place_size_grip()  # hidden widgets get no resizeEvent in tests
    assert grip.x() + grip.width() >= win.width() - 2
    assert grip.y() + grip.height() >= win.height() - 2


def test_resize_state_resets_on_release(win):
    from PySide6.QtCore import QEvent, Qt
    from PySide6.QtGui import QMouseEvent

    win._resize_edge = "r"
    event = QMouseEvent(
        QEvent.Type.MouseButtonRelease,
        QPoint(10, 10),
        Qt.MouseButton.LeftButton,
        Qt.MouseButton.NoButton,
        Qt.KeyboardModifier.NoModifier,
    )
    win.mouseReleaseEvent(event)
    assert win._resize_edge == ""


def test_hover_cursor_resets_inside_panel(win):
    """Moving from the border into the panel must drop the resize cursor."""
    from PySide6.QtCore import Qt

    win.setGeometry(100, 100, 400, 500)
    win._update_hover_cursor(QPoint(101, 350))  # left border
    assert win.cursor().shape() == Qt.CursorShape.SizeHorCursor
    win._update_hover_cursor(QPoint(300, 350))  # panel interior
    assert win.cursor().shape() == Qt.CursorShape.ArrowCursor


def test_hover_tracking_enabled_for_children(win):
    """Children need mouse tracking; otherwise their moves never reach us."""
    assert win.hasMouseTracking()
    assert all(w.hasMouseTracking() for w in win.findChildren(type(win.frame)))
