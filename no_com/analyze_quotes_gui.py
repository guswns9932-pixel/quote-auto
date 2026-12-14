"""
analyze_quotes_gui.py
=====================
견적서 폴더 분석(analyze_quotes) 화면. 폴더·통합양식·기간을 고르고 [분석 시작] 을 누르면
집계 엑셀을 만든다. 분석은 백그라운드에서 돌아 창이 멈추지 않는다.

    python analyze_quotes_gui.py         (또는 인자 없이 python analyze_quotes.py)
"""

from __future__ import annotations

import os
import sys
import traceback
from datetime import datetime
from typing import Optional

from PySide6.QtCore import QDate, QThread, QUrl, Qt, Signal
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QApplication, QButtonGroup, QDateEdit, QFileDialog, QGridLayout, QHBoxLayout, QLabel,
    QLineEdit, QMessageBox, QProgressBar, QPushButton, QRadioButton, QSpinBox, QVBoxLayout,
    QWidget,
)

import analyze_quotes as aq
import app_settings
import quote_config
from core import exe_dir

KEY_FOLDER = "analyze/folder"           # PC 별로 기억
KEY_TEMPLATE = "analyze/template"
KEY_OUT_DIR = "analyze/out_dir"


class _Worker(QThread):
    progress = Signal(int, int)
    done = Signal(str)
    failed = Signal(str, str)           # (사용자에게 보일 말, 자세한 내용)

    def __init__(self, root: str, out: str, template: str,
                 start: Optional[datetime], end: Optional[datetime], parent=None) -> None:
        super().__init__(parent)
        self._args = (root, out, template, start, end)

    def run(self) -> None:
        root, out, template, start, end = self._args
        try:
            aq.analyze(root, out, template, start, end, progress=self.progress.emit)
            self.done.emit(out)
        except PermissionError:
            self.failed.emit("결과 파일을 저장하지 못했습니다.\n같은 이름의 파일이 엑셀에 열려 있으면 닫고 "
                             "다시 시도하세요.", traceback.format_exc())
        except Exception as e:                       # 양식이 깨졌거나 예상 못 한 문제
            self.failed.emit(f"분석 중 문제가 생겼습니다.\n{type(e).__name__}: {e}", traceback.format_exc())


class AnalyzeWindow(QWidget):
    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"견적서 분석 — {app_settings.APP_TITLE_FULL}")
        self.resize(640, 0)
        self._worker: Optional[_Worker] = None
        self._last_out = ""

        title = QLabel("견적서 분석 (단가조정용)")
        title.setStyleSheet("font-size: 16pt; font-weight: bold;")
        intro = QLabel("견적서 폴더의 견적서를 읽어 품목별 판매·단가 변동·PUMP 모델 등을 엑셀로 정리합니다.\n"
                       "견적서 파일은 읽기만 하고 고치지 않습니다.")
        intro.setStyleSheet("color: #5A6170;")

        # ── 입력 ──
        self.ed_folder = QLineEdit()
        self.ed_folder.setPlaceholderText("견적서작성이 만든 '견적서' 폴더")
        self.ed_template = QLineEdit()
        self.ed_template.setPlaceholderText("선택 — 넣으면 현재 단가와 비교하고 안 팔린 품목을 찾습니다")
        self.ed_out = QLineEdit()
        self.ed_out.setPlaceholderText("비우면 견적서 폴더 옆에 저장")
        grid = QGridLayout()
        for r, (label, edit, pick) in enumerate((
                ("견적서 폴더", self.ed_folder, self._pick_folder),
                ("통합양식", self.ed_template, self._pick_template),
                ("저장 위치", self.ed_out, self._pick_out))):
            grid.addWidget(QLabel(label), r, 0)
            grid.addWidget(edit, r, 1)
            btn = QPushButton("찾아보기…")
            btn.clicked.connect(pick)
            grid.addWidget(btn, r, 2)

        # ── 기간 ──
        year = datetime.now().year
        self.rb_all = QRadioButton("전체")
        self.rb_year = QRadioButton("연도")
        self.rb_range = QRadioButton("기간")
        self._period = QButtonGroup(self)
        for i, rb in enumerate((self.rb_all, self.rb_year, self.rb_range)):
            self._period.addButton(rb, i)
        self.sp_year = QSpinBox()
        self.sp_year.setRange(2000, 2100)
        self.sp_year.setValue(year)
        self.sp_year.setSuffix(" 년")
        self.de_from, self.de_to = QDateEdit(QDate(year, 1, 1)), QDateEdit(QDate.currentDate())
        for de in (self.de_from, self.de_to):
            de.setCalendarPopup(True)
            de.setDisplayFormat("yyyy-MM-dd")
        self.rb_year.setChecked(True)
        self._period.idToggled.connect(lambda *_: self._sync_period())
        period = QHBoxLayout()
        period.addWidget(self.rb_all)
        period.addSpacing(12)
        period.addWidget(self.rb_year)
        period.addWidget(self.sp_year)
        period.addSpacing(12)
        period.addWidget(self.rb_range)
        period.addWidget(self.de_from)
        period.addWidget(QLabel("~"))
        period.addWidget(self.de_to)
        period.addStretch(1)
        grid.addWidget(QLabel("기간"), 3, 0)
        grid.addLayout(period, 3, 1, 1, 2)

        # ── 실행 ──
        self.btn_run = QPushButton("분석 시작")
        self.btn_run.setMinimumHeight(36)
        self.btn_run.setStyleSheet("font-weight: bold;")
        self.btn_run.clicked.connect(self._run)
        self.bar = QProgressBar()
        self.bar.setTextVisible(True)
        self.bar.setValue(0)
        self.lbl_status = QLabel("")
        self.lbl_status.setWordWrap(True)
        self.lbl_status.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.btn_open = QPushButton("결과 열기")
        self.btn_open_dir = QPushButton("폴더 열기")
        for b in (self.btn_open, self.btn_open_dir):
            b.setEnabled(False)
        self.btn_open.clicked.connect(lambda: self._open(self._last_out))
        self.btn_open_dir.clicked.connect(lambda: self._open(os.path.dirname(self._last_out)))
        after = QHBoxLayout()
        after.addWidget(self.lbl_status, 1)
        after.addWidget(self.btn_open)
        after.addWidget(self.btn_open_dir)

        lay = QVBoxLayout(self)
        lay.addWidget(title)
        lay.addWidget(intro)
        lay.addSpacing(8)
        lay.addLayout(grid)
        lay.addSpacing(8)
        lay.addWidget(self.btn_run)
        lay.addWidget(self.bar)
        lay.addLayout(after)

        self._load_defaults()
        self._sync_period()

    # ── 기본값 · 기억 ───────────────────────────────
    def _load_defaults(self) -> None:
        folder = app_settings.get_pc_path(KEY_FOLDER)
        if not folder:
            guess = os.path.join(exe_dir(), quote_config.QuoteConfig()["name.out_dir"])
            folder = guess if os.path.isdir(guess) else ""
        self.ed_folder.setText(folder)
        self.ed_template.setText(app_settings.get_pc_path(KEY_TEMPLATE) or aq._remembered_template())
        self.ed_out.setText(app_settings.get_pc_path(KEY_OUT_DIR))

    def _remember(self, folder: str, template: str, out_dir: str) -> None:
        app_settings.set_pc_str(KEY_FOLDER, folder)
        app_settings.set_pc_str(KEY_TEMPLATE, template)
        app_settings.set_pc_str(KEY_OUT_DIR, out_dir)

    def _sync_period(self) -> None:
        self.sp_year.setEnabled(self.rb_year.isChecked())
        for de in (self.de_from, self.de_to):
            de.setEnabled(self.rb_range.isChecked())

    # ── 고르기 ─────────────────────────────────────
    def _pick_folder(self) -> None:
        d = QFileDialog.getExistingDirectory(self, "견적서 폴더 선택", self.ed_folder.text() or exe_dir())
        if d:
            self.ed_folder.setText(os.path.normpath(d))

    def _pick_template(self) -> None:
        start = os.path.dirname(self.ed_template.text()) if self.ed_template.text() else exe_dir()
        f, _ = QFileDialog.getOpenFileName(self, "통합양식 선택", start, "Excel (*.xlsx)")
        if f:
            self.ed_template.setText(os.path.normpath(f))

    def _pick_out(self) -> None:
        d = QFileDialog.getExistingDirectory(self, "결과를 저장할 폴더", self.ed_out.text()
                                             or os.path.dirname(self.ed_folder.text()) or exe_dir())
        if d:
            self.ed_out.setText(os.path.normpath(d))

    # ── 실행 ───────────────────────────────────────
    def period(self):
        if self.rb_year.isChecked():
            y = self.sp_year.value()
            return datetime(y, 1, 1), datetime(y, 12, 31, 23, 59, 59), f"{y}"
        if self.rb_range.isChecked():
            a, b = self.de_from.date().toPython(), self.de_to.date().toPython()
            if a > b:
                a, b = b, a
            return (datetime(a.year, a.month, a.day), datetime(b.year, b.month, b.day, 23, 59, 59),
                    f"{a:%y%m%d}-{b:%y%m%d}")
        return None, None, "전체"

    def _run(self) -> None:
        root = self.ed_folder.text().strip().strip('"')
        template = self.ed_template.text().strip().strip('"')
        out_dir = self.ed_out.text().strip().strip('"')
        if not root or not os.path.isdir(root):
            QMessageBox.warning(self, "견적서 분석", "견적서 폴더를 골라 주세요.")
            return
        if template and not os.path.isfile(template):
            QMessageBox.warning(self, "견적서 분석", f"통합양식 파일이 없습니다.\n{template}")
            return
        if out_dir and not os.path.isdir(out_dir):
            QMessageBox.warning(self, "견적서 분석", f"저장 위치 폴더가 없습니다.\n{out_dir}")
            return
        start, end, tag = self.period()
        folder_out = out_dir or os.path.dirname(os.path.abspath(root))
        out = os.path.join(folder_out, f"견적분석_{tag}_{datetime.now():%y%m%d_%H%M}.xlsx")
        self._remember(root, template, out_dir)

        self._set_busy(True)
        self.bar.setRange(0, 0)                      # 파일 수를 세는 동안
        self.lbl_status.setText("파일을 찾는 중…")
        self._worker = _Worker(root, out, template, start, end, self)
        self._worker.progress.connect(self._on_progress)
        self._worker.done.connect(self._on_done)
        self._worker.failed.connect(self._on_failed)
        self._worker.start()

    def _set_busy(self, busy: bool) -> None:
        self.btn_run.setEnabled(not busy)
        self.btn_run.setText("분석 중…" if busy else "분석 시작")
        for b in (self.btn_open, self.btn_open_dir):
            b.setEnabled(not busy and bool(self._last_out))

    def _on_progress(self, i: int, n: int) -> None:
        self.bar.setRange(0, n)
        self.bar.setValue(i)
        self.lbl_status.setText(f"견적서 읽는 중 {i} / {n}" + ("  — 엑셀로 정리하는 중…" if i == n else ""))

    def _on_done(self, out: str) -> None:
        self._last_out = out
        self.bar.setRange(0, 1)
        self.bar.setValue(1)
        self.lbl_status.setText(f"완료: {os.path.basename(out)}")
        self.lbl_status.setToolTip(out)
        self._set_busy(False)
        self._open(out)

    def _on_failed(self, msg: str, detail: str) -> None:
        self.bar.setRange(0, 1)
        self.bar.setValue(0)
        self.lbl_status.setText("실패했습니다.")
        self._set_busy(False)
        box = QMessageBox(QMessageBox.Critical, "견적서 분석", msg, QMessageBox.Ok, self)
        box.setDetailedText(detail)
        box.exec()

    @staticmethod
    def _open(path: str) -> None:
        if path and os.path.exists(path):
            QDesktopServices.openUrl(QUrl.fromLocalFile(path))

    def closeEvent(self, event) -> None:
        if self._worker is not None and self._worker.isRunning():
            if QMessageBox.question(self, "견적서 분석", "분석이 아직 끝나지 않았습니다. 그래도 닫을까요?") \
                    != QMessageBox.Yes:
                event.ignore()
                return
            self._worker.wait(3000)
        super().closeEvent(event)


def main() -> int:
    app = QApplication.instance() or QApplication(sys.argv)
    f = app.font()
    f.setFamily("Malgun Gothic")
    app.setFont(f)
    win = AnalyzeWindow()
    win.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
