"""PySide6 old-school pastel-pink heart GUI for GenToPaimon."""

from __future__ import annotations

import sys
from pathlib import Path

from PySide6.QtCore import QPoint, Qt, QThread, Signal
from PySide6.QtGui import QCloseEvent, QMouseEvent, QPainter, QPaintEvent
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSizePolicy,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from . import __version__
from .cli import format_summary
from .converter import convert_hoyo_to_paimon_xlsx, merge_wish_xlsx
from .metadata import GameMetadata, fetch_and_save_metadata, load_metadata
from .theme import (
    APP_STYLESHEET,
    RetroComboBox,
    build_heart_icon,
    build_heart_path,
    paint_heart_shell,
)

_SERVER_CHOICES = ("Auto", "Europe", "America", "Asia", "China")
_WINDOW_WIDTH = 840
_WINDOW_HEIGHT = 760


class _MetadataUpdateWorker(QThread):
    finished_ok = Signal(object)
    finished_err = Signal(str)

    def run(self) -> None:
        try:
            updated = fetch_and_save_metadata()
        except Exception as exc:  # noqa: BLE001
            self.finished_err.emit(str(exc))
            return
        self.finished_ok.emit(updated)


class GenToPaimonWindow(QWidget):
    """Frameless pastel-pink heart window styled after Win98 / Media Player Classic."""

    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle(f"GenToPaimon {__version__}")
        self.setWindowIcon(build_heart_icon(32))
        self.setFixedSize(_WINDOW_WIDTH, _WINDOW_HEIGHT)
        self.setWindowFlags(Qt.WindowType.FramelessWindowHint | Qt.WindowType.Window)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        self.setStyleSheet(APP_STYLESHEET)

        self.heart_path = build_heart_path(float(_WINDOW_WIDTH), float(_WINDOW_HEIGHT))
        self.metadata: GameMetadata = load_metadata()
        self._paimon_out_autofilled = ""
        self._merge_out_autofilled = ""
        self._drag_offset: QPoint | None = None
        self._update_worker: _MetadataUpdateWorker | None = None

        self._build_ui()
        self._refresh_metadata_status()

    def _build_ui(self) -> None:
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 128, 0, 24)
        outer.setSpacing(8)
        outer.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignHCenter)

        # 1. Main Win98 panel
        self.main_panel = QFrame(self)
        self.main_panel.setObjectName("WinPanel")
        self.main_panel.setFixedWidth(548)
        self.main_panel.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Maximum)
        panel_layout = QVBoxLayout(self.main_panel)
        panel_layout.setContentsMargins(2, 2, 2, 4)
        panel_layout.setSpacing(4)

        # MPC-style gradient title bar
        self.title_bar = QFrame(self.main_panel)
        self.title_bar.setObjectName("TitleBar")
        self.title_bar.setFixedHeight(26)
        title_layout = QHBoxLayout(self.title_bar)
        title_layout.setContentsMargins(6, 2, 4, 2)
        title_layout.setSpacing(6)

        title_icon = QLabel(self.title_bar)
        title_icon.setObjectName("TitleIcon")
        title_icon.setPixmap(build_heart_icon(16).pixmap(16, 16))
        title_layout.addWidget(title_icon)

        title_lbl = QLabel(f"GenToPaimon {__version__}", self.title_bar)
        title_lbl.setObjectName("TitleLabel")
        title_layout.addWidget(title_lbl)
        title_layout.addStretch()

        self.min_btn = QPushButton("_", self.title_bar)
        self.min_btn.setObjectName("TitleBtn")
        self.min_btn.setToolTip("Minimalizuj")
        self.min_btn.clicked.connect(self.showMinimized)
        title_layout.addWidget(self.min_btn)

        self.close_btn = QPushButton("X", self.title_bar)
        self.close_btn.setObjectName("TitleBtn")
        self.close_btn.setToolTip("Zamknij")
        self.close_btn.clicked.connect(self.close)
        title_layout.addWidget(self.close_btn)

        panel_layout.addWidget(self.title_bar)

        # Tabs container
        body = QWidget(self.main_panel)
        body_layout = QVBoxLayout(body)
        body_layout.setContentsMargins(6, 2, 6, 2)
        body_layout.setSpacing(0)

        self.tabs = QTabWidget(body)
        self.tabs.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Maximum)
        self.tab_h2p = QWidget()
        self.tab_merge = QWidget()
        self.tabs.addTab(self.tab_h2p, "HoYo -> Paimon")
        self.tabs.addTab(self.tab_merge, "Merge")
        self._build_hoyo_to_paimon_tab()
        self._build_merge_tab()

        body_layout.addWidget(self.tabs)
        panel_layout.addWidget(body)
        outer.addWidget(self.main_panel, 0, Qt.AlignmentFlag.AlignHCenter)

        # 2. Metadata bar
        self.meta_panel = QFrame(self)
        self.meta_panel.setObjectName("MetaPanel")
        self.meta_panel.setFixedWidth(440)
        meta_layout = QHBoxLayout(self.meta_panel)
        meta_layout.setContentsMargins(8, 4, 8, 4)
        meta_layout.setSpacing(8)

        self.metadata_label = QLabel(self.meta_panel)
        meta_layout.addWidget(self.metadata_label, 1)

        self.update_btn = QPushButton("Aktualizuj", self.meta_panel)
        self.update_btn.clicked.connect(self._start_metadata_update)
        meta_layout.addWidget(self.update_btn)
        outer.addWidget(self.meta_panel, 0, Qt.AlignmentFlag.AlignHCenter)

        # 3. MPC dark LCD log screen
        self.log_box = QPlainTextEdit(self)
        self.log_box.setObjectName("LcdLog")
        self.log_box.setFixedSize(310, 84)
        self.log_box.setReadOnly(True)
        outer.addWidget(self.log_box, 0, Qt.AlignmentFlag.AlignHCenter)
        outer.addStretch(1)
        self._append_log("Gotowe.")

    def _build_hoyo_to_paimon_tab(self) -> None:
        grid = QGridLayout(self.tab_h2p)
        grid.setContentsMargins(10, 8, 10, 6)
        grid.setSpacing(5)
        grid.setColumnStretch(1, 1)

        grid.addWidget(QLabel("Plik HoYo (.xlsx):"), 0, 0)
        self.hoyo_in_edit = QLineEdit()
        grid.addWidget(self.hoyo_in_edit, 0, 1)
        btn_in = QPushButton("Wybierz")
        btn_in.clicked.connect(self._browse_hoyo_in)
        grid.addWidget(btn_in, 0, 2)

        grid.addWidget(QLabel("Serwer:"), 1, 0)
        self.server_combo = RetroComboBox()
        self.server_combo.addItems(_SERVER_CHOICES)
        self.server_combo.setFixedWidth(130)
        grid.addWidget(self.server_combo, 1, 1, Qt.AlignmentFlag.AlignLeft)

        grid.addWidget(QLabel("Zapisz jako:"), 2, 0)
        self.paimon_out_edit = QLineEdit()
        grid.addWidget(self.paimon_out_edit, 2, 1)
        btn_out = QPushButton("Wybierz")
        btn_out.clicked.connect(self._browse_paimon_out)
        grid.addWidget(btn_out, 2, 2)

        hint = QLabel("Paimon.moe: Wish Counter -> Settings -> Import Excel")
        hint.setObjectName("HintLabel")
        grid.addWidget(hint, 3, 0, 1, 3)

        self.btn_h2p = QPushButton("Konwertuj")
        self.btn_h2p.setObjectName("PrimaryBtn")
        self.btn_h2p.clicked.connect(self._run_hoyo_to_paimon)
        grid.addWidget(self.btn_h2p, 4, 0, 1, 3, Qt.AlignmentFlag.AlignCenter)
        grid.setRowStretch(5, 1)

    def _build_merge_tab(self) -> None:
        grid = QGridLayout(self.tab_merge)
        grid.setContentsMargins(10, 8, 10, 6)
        grid.setSpacing(5)
        grid.setColumnStretch(1, 1)

        grid.addWidget(QLabel("Plik 1 (.xlsx):"), 0, 0)
        self.merge_file1_edit = QLineEdit()
        grid.addWidget(self.merge_file1_edit, 0, 1)
        btn_f1 = QPushButton("Wybierz")
        btn_f1.clicked.connect(self._browse_merge_file1)
        grid.addWidget(btn_f1, 0, 2)

        grid.addWidget(QLabel("Plik 2 (.xlsx):"), 1, 0)
        self.merge_file2_edit = QLineEdit()
        grid.addWidget(self.merge_file2_edit, 1, 1)
        btn_f2 = QPushButton("Wybierz")
        btn_f2.clicked.connect(self._browse_merge_file2)
        grid.addWidget(btn_f2, 1, 2)

        grid.addWidget(QLabel("Serwer:"), 2, 0)
        self.merge_server_combo = RetroComboBox()
        self.merge_server_combo.addItems(_SERVER_CHOICES)
        self.merge_server_combo.setFixedWidth(130)
        grid.addWidget(self.merge_server_combo, 2, 1, Qt.AlignmentFlag.AlignLeft)

        grid.addWidget(QLabel("Zapisz jako:"), 3, 0)
        self.merge_out_edit = QLineEdit()
        grid.addWidget(self.merge_out_edit, 3, 1)
        btn_out = QPushButton("Wybierz")
        btn_out.clicked.connect(self._browse_merge_out)
        grid.addWidget(btn_out, 3, 2)

        hint = QLabel("Dowolne 2 pliki HoYo/Paimon. Duplikaty usuwane.")
        hint.setObjectName("HintLabel")
        grid.addWidget(hint, 4, 0, 1, 3)

        self.btn_merge = QPushButton("Scal")
        self.btn_merge.setObjectName("PrimaryBtn")
        self.btn_merge.clicked.connect(self._run_merge)
        grid.addWidget(self.btn_merge, 5, 0, 1, 3, Qt.AlignmentFlag.AlignCenter)
        grid.setRowStretch(6, 1)

    def paintEvent(self, event: QPaintEvent) -> None:  # noqa: N802
        painter = QPainter(self)
        paint_heart_shell(painter, self.width(), self.height())
        painter.end()

    def mousePressEvent(self, event: QMouseEvent) -> None:  # noqa: N802
        if event.button() == Qt.MouseButton.LeftButton and self.heart_path.contains(
            event.position()
        ):
            self._drag_offset = event.globalPosition().toPoint() - self.frameGeometry().topLeft()
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event: QMouseEvent) -> None:  # noqa: N802
        if self._drag_offset is not None and (event.buttons() & Qt.MouseButton.LeftButton):
            self.move(event.globalPosition().toPoint() - self._drag_offset)
            event.accept()
            return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:  # noqa: N802
        if event.button() == Qt.MouseButton.LeftButton:
            self._drag_offset = None
        super().mouseReleaseEvent(event)

    def closeEvent(self, event: QCloseEvent) -> None:  # noqa: N802
        if self._update_worker is not None and self._update_worker.isRunning():
            self._update_worker.wait(2000)
        super().closeEvent(event)

    def _refresh_metadata_status(self) -> None:
        total_banners = sum(len(v) for v in self.metadata.banners.values())
        self.metadata_label.setText(
            f"Postacie: {len(self.metadata.characters)} | "
            f"Bronie: {len(self.metadata.weapons)} | "
            f"Bannery: {total_banners} | "
            f"{self.metadata.updated_at[:10]}"
        )

    def _append_log(self, message: str) -> None:
        self.log_box.appendPlainText(message.rstrip())
        scrollbar = self.log_box.verticalScrollBar()
        scrollbar.setValue(scrollbar.maximum())

    def _browse_hoyo_in(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self, "Wybierz plik .xlsx", "", "Excel (*.xlsx);;Wszystkie (*.*)"
        )
        if not chosen:
            return
        self.hoyo_in_edit.setText(chosen)
        current_out = self.paimon_out_edit.text().strip()
        if not current_out or current_out == self._paimon_out_autofilled:
            suggested = str(Path(chosen).with_name(f"{Path(chosen).stem}_paimonmoe.xlsx"))
            self.paimon_out_edit.setText(suggested)
            self._paimon_out_autofilled = suggested

    def _browse_paimon_out(self) -> None:
        initial = self.paimon_out_edit.text().strip() or "paimonmoe_wish_history.xlsx"
        chosen, _ = QFileDialog.getSaveFileName(
            self, "Zapisz plik .xlsx", initial, "Excel (*.xlsx);;Wszystkie (*.*)"
        )
        if chosen:
            self.paimon_out_edit.setText(chosen)

    def _browse_merge_file1(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self, "Wybierz plik .xlsx", "", "Excel (*.xlsx);;Wszystkie (*.*)"
        )
        if not chosen:
            return
        self.merge_file1_edit.setText(chosen)
        current_out = self.merge_out_edit.text().strip()
        if not current_out or current_out == self._merge_out_autofilled:
            suggested = str(Path(chosen).with_name(f"{Path(chosen).stem}_merged_paimonmoe.xlsx"))
            self.merge_out_edit.setText(suggested)
            self._merge_out_autofilled = suggested

    def _browse_merge_file2(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self, "Wybierz plik .xlsx", "", "Excel (*.xlsx);;Wszystkie (*.*)"
        )
        if chosen:
            self.merge_file2_edit.setText(chosen)

    def _browse_merge_out(self) -> None:
        initial = self.merge_out_edit.text().strip() or "merged_paimonmoe.xlsx"
        chosen, _ = QFileDialog.getSaveFileName(
            self, "Zapisz plik .xlsx", initial, "Excel (*.xlsx);;Wszystkie (*.*)"
        )
        if chosen:
            self.merge_out_edit.setText(chosen)

    def _run_hoyo_to_paimon(self) -> None:
        in_path = self.hoyo_in_edit.text().strip()
        if not in_path:
            QMessageBox.critical(self, "Błąd", "Wybierz plik .xlsx.")
            return
        out_path = self.paimon_out_edit.text().strip()
        if not out_path:
            out_path = str(Path(in_path).with_name(f"{Path(in_path).stem}_paimonmoe.xlsx"))
            self.paimon_out_edit.setText(out_path)

        server_choice = self.server_combo.currentText()
        server_override = None if server_choice == "Auto" else server_choice

        try:
            summary = convert_hoyo_to_paimon_xlsx(
                hoyo_xlsx_path=Path(in_path),
                output_paimon_xlsx_path=Path(out_path),
                metadata=self.metadata,
                server_override=server_override,
            )
        except Exception as exc:  # noqa: BLE001
            self._append_log(f"[BŁĄD] {exc}")
            QMessageBox.critical(self, "Błąd", str(exc))
            return

        self._append_log(format_summary(summary))
        QMessageBox.information(self, "OK", f"Zapisano:\n{summary.output_path}")

    def _run_merge(self) -> None:
        file1_raw = self.merge_file1_edit.text().strip()
        file2_raw = self.merge_file2_edit.text().strip()
        if not file1_raw or not file2_raw:
            QMessageBox.critical(self, "Błąd", "Wybierz oba pliki .xlsx.")
            return

        out_path = self.merge_out_edit.text().strip()
        if not out_path:
            out_path = str(
                Path(file1_raw).with_name(f"{Path(file1_raw).stem}_merged_paimonmoe.xlsx")
            )
            self.merge_out_edit.setText(out_path)

        server_choice = self.merge_server_combo.currentText()
        server_override = None if server_choice == "Auto" else server_choice

        try:
            summary = merge_wish_xlsx(
                file1_path=Path(file1_raw),
                file2_path=Path(file2_raw),
                output_paimon_xlsx_path=Path(out_path),
                metadata=self.metadata,
                server_override=server_override,
            )
        except Exception as exc:  # noqa: BLE001
            self._append_log(f"[BŁĄD] {exc}")
            QMessageBox.critical(self, "Błąd", str(exc))
            return

        self._append_log(format_summary(summary))
        QMessageBox.information(
            self,
            "OK",
            f"Zapisano:\n{summary.output_path}\n"
            f"Pulle: {summary.total_output_pulls} (duplikaty: {summary.deduplicated_pulls})",
        )

    def _start_metadata_update(self) -> None:
        if self._update_worker is not None and self._update_worker.isRunning():
            return
        self.update_btn.setEnabled(False)
        self._append_log("Pobieranie danych...")

        worker = _MetadataUpdateWorker(self)
        worker.finished_ok.connect(self._on_metadata_updated)
        worker.finished_err.connect(self._on_metadata_error)
        self._update_worker = worker
        worker.start()

    def _on_metadata_updated(self, updated: GameMetadata) -> None:
        self.update_btn.setEnabled(True)
        self.metadata = updated
        self._refresh_metadata_status()
        self._append_log(f"[OK] Dane zaktualizowane ({updated.updated_at[:10]}).")
        QMessageBox.information(self, "OK", "Dane zaktualizowane.")

    def _on_metadata_error(self, err_msg: str) -> None:
        self.update_btn.setEnabled(True)
        self._append_log(f"[BŁĄD] {err_msg}")
        QMessageBox.critical(self, "Błąd", err_msg)


def run_gui() -> None:
    """Launch the GenToPaimon PySide6 heart GUI."""
    app = QApplication.instance() or QApplication(sys.argv)
    window = GenToPaimonWindow()
    window.show()
    app.exec()
