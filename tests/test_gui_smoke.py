"""Smoke and geometry-containment tests for the PySide6 heart GUI."""

from __future__ import annotations

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QPointF
from PySide6.QtWidgets import QApplication

from gentopaimon.gui import GenToPaimonWindow


def _assert_rect_inside_heart(window: GenToPaimonWindow, widget_name: str, rect) -> None:
    corners = [
        QPointF(rect.left(), rect.top()),
        QPointF(rect.right(), rect.top()),
        QPointF(rect.left(), rect.bottom()),
        QPointF(rect.right(), rect.bottom()),
    ]
    for pt in corners:
        assert window.heart_path.contains(pt), (
            f"{widget_name} corner ({pt.x()}, {pt.y()}) lies outside heart_path"
        )


def test_pyside_heart_gui_tabs_metadata_and_containment() -> None:
    app = QApplication.instance() or QApplication([])
    window = GenToPaimonWindow()
    try:
        window.show()
        app.processEvents()

        assert window.tabs.count() == 2
        assert [window.tabs.tabText(i) for i in range(2)] == ["HoYo -> Paimon", "Merge"]
        assert window.server_combo.currentText() == "Auto"
        assert window.merge_server_combo.currentText() == "Auto"
        assert "Postacie:" in window.metadata_label.text()

        for tab_idx in (0, 1):
            window.tabs.setCurrentIndex(tab_idx)
            app.processEvents()
            _assert_rect_inside_heart(window, f"main_panel[tab={tab_idx}]", window.main_panel.geometry())
            _assert_rect_inside_heart(window, f"meta_panel[tab={tab_idx}]", window.meta_panel.geometry())
            _assert_rect_inside_heart(window, f"log_box[tab={tab_idx}]", window.log_box.geometry())
    finally:
        window.close()
        app.processEvents()
