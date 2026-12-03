"""v1.6.5: the frameless panel must be resizable from every edge/corner."""

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PySide6.QtCore import QPoint, QRect
from PySide6.QtWidgets import QApplication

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
    assert win._resize_zone(QPoint(1, 1)) == "tl"
    assert win._resize_zone(QPoint(w - 1, h - 1)) == "br"
    assert win._resize_zone(QPoint(w // 2, h // 2)) == ""


def test_edge_zones_are_as_forgiving_as_corners(win):
    """Edges must be grab-able from 12px inside, not just the 6px window ring."""
    w, h = win.width(), win.height()
    assert win._resize_zone(QPoint(12, h // 2)) == "l"
    assert win._resize_zone(QPoint(w - 12, h // 2)) == "r"
    assert win._resize_zone(QPoint(w // 2, 12)) == "t"
    assert win._resize_zone(QPoint(w // 2, h - 12)) == "b"
    assert win._resize_zone(QPoint(20, h // 2)) == ""
    assert win._resize_zone(QPoint(w // 2, 20)) == ""


def test_corner_zones_are_forgiving_and_diagonal(win):
    """The rounded frame covers the thin edge ring, so corners grab deeper."""
    from PySide6.QtCore import Qt

    w, h = win.width(), win.height()
    corners = {
        QPoint(12, 12): ("tl", Qt.CursorShape.SizeFDiagCursor),
        QPoint(w - 12, 12): ("tr", Qt.CursorShape.SizeBDiagCursor),
        QPoint(12, h - 12): ("bl", Qt.CursorShape.SizeBDiagCursor),
        QPoint(w - 12, h - 12): ("br", Qt.CursorShape.SizeFDiagCursor),
    }
    for point, (zone, cursor) in corners.items():
        assert win._resize_zone(point) == zone
        assert win._zone_cursor(zone) == cursor


def test_press_on_any_corner_starts_resize(win):
    """Pressing the curved corner lands on the frame widget, not the window."""
    from PySide6.QtCore import QEvent, QPointF, Qt
    from PySide6.QtGui import QMouseEvent

    win.setGeometry(100, 100, 400, 500)
    frame = win.frame
    w, h = win.width(), win.height()
    corners = {
        QPoint(8, 8): "tl",
        QPoint(w - 8, 8): "tr",
        QPoint(8, h - 8): "bl",
        QPoint(w - 8, h - 8): "br",
    }
    for point, zone in corners.items():
        win._finish_pointer_action()
        gpos = win.mapToGlobal(point)
        event = QMouseEvent(
            QEvent.Type.MouseButtonPress,
            QPointF(frame.mapFromGlobal(gpos)),
            QPointF(gpos),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
        assert win.eventFilter(frame, event) is True
        assert win._resize_edge == zone


def test_resize_grows_from_right_bottom(win):
    start = QRect(100, 100, 400, 500)
    win.setGeometry(start)
    win._resize_edge = "br"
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


def test_no_size_grip_covers_the_rounded_corner(win):
    """The corner handle was a solid square on top of the rounded corner."""
    from PySide6.QtWidgets import QSizeGrip

    assert not win.findChildren(QSizeGrip)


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


def test_press_on_preview_content_starts_window_drag(win):
    """The last step used to be undraggable from its text/formula boxes."""
    from PySide6.QtCore import QEvent, QPointF, Qt
    from PySide6.QtGui import QMouseEvent

    win.setGeometry(100, 100, 400, 600)
    win.stack.setCurrentWidget(win.preview)
    win.preview.set_formula("VLOOKUP", "=VLOOKUP(A1,B:C,2,FALSE)")
    label = win.preview.preview_box
    gpos = win.mapToGlobal(QPoint(200, 100))
    event = QMouseEvent(
        QEvent.Type.MouseButtonPress,
        QPointF(label.mapFromGlobal(gpos)),
        QPointF(gpos),
        Qt.MouseButton.LeftButton,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
    )
    win._drag_pos = None
    assert win.eventFilter(label, event) is True
    assert win._drag_pos is not None


def test_press_on_controls_keeps_their_own_clicks(win):
    """Buttons and inputs must still receive their press normally."""
    from PySide6.QtCore import QEvent, QPointF, Qt
    from PySide6.QtGui import QMouseEvent

    win.setGeometry(100, 100, 400, 600)
    centre = win.mapToGlobal(QPoint(win.width() // 2, win.height() // 2))
    for widget in (win.preview.btn_write, win.home.search):
        event = QMouseEvent(
            QEvent.Type.MouseButtonPress,
            QPointF(5, 5),
            QPointF(centre),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
        win._drag_pos = None
        assert win.eventFilter(widget, event) is False
        assert win._drag_pos is None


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
