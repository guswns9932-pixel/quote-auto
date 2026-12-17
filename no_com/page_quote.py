"""
page_quote.py
=============
견적서 작성 페이지와 관련 스레드/다이얼로그.
"""
from __future__ import annotations

import logging
import os
import sys
import traceback
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

from PySide6.QtCore import Qt, QDate, QEvent, QItemSelectionModel, QPoint, QStringListModel, QThread, QTimer, Signal
from PySide6.QtGui import QBrush, QColor, QKeySequence, QPalette, QPen, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView, QApplication, QCheckBox, QComboBox, QCompleter, QDateEdit, QDialog,
    QDialogButtonBox, QDoubleSpinBox, QFileDialog,
    QFormLayout, QFrame, QGridLayout, QHBoxLayout,
    QHeaderView, QInputDialog, QLabel, QLineEdit,
    QListWidget, QListWidgetItem, QMenu, QMessageBox,
    QProgressDialog, QPushButton, QSizePolicy, QSpinBox, QSplitter, QStyle,
    QStyledItemDelegate, QStyleOptionViewItem, QTabBar, QTabWidget,
    QTableWidget, QTableWidgetItem, QTextEdit, QToolTip,
    QVBoxLayout, QWidget,
)

import app_settings
import quote_config
import quote_review
import review_rules

from quote_panels import AmountPanel, CheckPanel, DiagramPanel, StepBar
from core import (
    COMM_MODULES, QuoteState, comm_module_text,
    exe_dir, fmt_krw, fmt_qty,
    normalize_token, parse_invest_info, s, to_float, unique_path,
)
from widgets import (
    DraggableItemsTable, DroppableQuoteTable, FoldableWindow, InfoPopup,
    bold_label, centered_checkbox, done_with_folder, folder_target,
    get_checkbox_from_cell, info_label, labeled_frame, open_in_explorer, tint_button,
)
from page_common import _friendly_error_msg, _make_plain_table, _ScrollableErrorDialog

logger = logging.getLogger("QuoteApp")


PROCESS_CHOICES = ["", "CVD", "DIFF", "IMP", "ETCH", "METAL", "CLEAN", "GCS"]
VENDOR_CHOICES  = [
    "", "AMAT", "ASM", "AXCELIS", "EUGENETECH", "WONIK_IPS",
    "KOKUSAI", "LAM", "SEMES", "TEL", "TES", "ULVAC", "GCS",
]


# ──────────────────────────────────────────────
# 백그라운드 Excel → PDF 변환 스레드
# ──────────────────────────────────────────────
class _TemplateLoaderThread(QThread):
    """STEP1용: 통합양식 Excel을 백그라운드에서 파싱."""
    done    = Signal(object)   # (rows, by_class, price_by_spec, order, cmap) 또는 Exception
    def __init__(self, path: str, parent=None) -> None:
        super().__init__(parent)
        self.path = path
    def run(self) -> None:
        try:
            import excel_io
            from openpyxl import load_workbook
            # read_only=True: parse_items_sheet/parse_code_map_sheet 는
            # iter_rows() 로만 순회한다 — cell(r,c) 임의 접근을 read_only 모드에
            # 섞으면 O(n²) 로 저하되므로 절대 함께 쓰지 않는다.
            wb = load_workbook(self.path, read_only=True, data_only=False)
            cfg = quote_config.from_workbook(wb)      # 시트 이름·열 위치는 양식의 설정을 따른다
            rows, by_class, price_by_spec, order = excel_io.parse_items_sheet(
                wb[cfg["sheet.items"]], cfg)
            cmap = excel_io.parse_code_map_sheet(wb[cfg["sheet.code_map"]], cfg)
            wb.close()
            self.done.emit((rows, by_class, price_by_spec, order, cmap))
        except Exception as e:
            self.done.emit(e)


class _RequestLoaderThread(QThread):
    """STEP2용: 의뢰파일 Excel을 백그라운드에서 파싱 (메인 스레드 동결 방지)."""
    done = Signal(object)  # (sheet_name, rows) tuple 또는 Exception
    def __init__(self, path: str, parent=None, template_path: Optional[str] = None) -> None:
        super().__init__(parent)
        self.path = path
        self.template_path = template_path
    def run(self) -> None:
        try:
            import excel_io
            sheet_name, rows = excel_io.parse_request_xlsx(
                self.path, quote_config.load(self.template_path))
            self.done.emit((sheet_name, rows))
        except Exception as e:
            self.done.emit(e)


class _GenQuoteThread(QThread):
    """견적서 생성을 백그라운드에서 실행."""
    progress = Signal(str)          # 로그 메시지
    # List[(rd, path, error)] 또는 Exception
    #   성공: error="" / 실패: path="" 이고 error 에 사유
    #   ※ 단건 경로와 멀티 경로가 반드시 같은 모양을 내보내야 한다.
    done     = Signal(object)

    def __init__(self, state, qtype: str, items, rds: list, parent=None) -> None:
        super().__init__(parent)
        self.state = state; self.qtype = qtype
        self.items = items; self.rds   = rds

    def run(self) -> None:
        try:
            import excel_io
            if self.qtype == "국내" and len(self.rds) >= 2:
                def _cb(done, total, name):
                    self.progress.emit(f"[{done}/{total}] 저장: {name}")
                results = excel_io.generate_quote_multi(
                    self.state, self.items, self.rds, progress_cb=_cb)
            else:
                rd   = self.rds[0] if self.rds else {}
                path = excel_io.generate_quote(self.state, self.qtype, self.items, rd)
                self.progress.emit(f"저장: {os.path.basename(path)}")
                results = [(rd, path, "")]
            self.done.emit(results)
        except Exception as e:
            self.done.emit(e)


class _GenCoverThread(QThread):
    """갑지 생성을 백그라운드에서 실행."""
    progress = Signal(str)        # 로그 메시지
    step     = Signal(int, int)   # (done, total) — 진행률 다이얼로그용
    done     = Signal(object)     # (저장 경로, 누락 목록) 튜플 또는 Exception

    def __init__(self, template_path: str, folder: str, paths: list,
                 investor_name: str, warranty_years: int = 2, parent=None) -> None:
        super().__init__(parent)
        self.template_path = template_path; self.folder = folder
        self.paths = paths; self.investor_name = investor_name
        self.warranty_years = warranty_years

    def run(self) -> None:
        try:
            import excel_io
            def _cb(done, total, name):
                self.progress.emit(f"[{done}/{total}] 읽는 중: {name}")
                self.step.emit(done, total)
            out = excel_io.generate_cover(
                self.template_path, self.folder, self.paths,
                investor_name=self.investor_name, progress_cb=_cb,
                warranty_years=self.warranty_years)
            self.done.emit(out)
        except Exception as e:
            self.done.emit(e)


# ══════════════════════════════════════════════
# ══════════════════════════════════════════════
# 중국 옵션 다이얼로그
# ══════════════════════════════════════════════

class ChinaOptionsDialog(QDialog):
    def __init__(self, parent, state: QuoteState) -> None:
        super().__init__(parent)
        self.setWindowTitle("중국 옵션 입력")
        self.state = state
        self.setModal(True)
        self.setFixedWidth(380)

        cn = state.cn_info or {}
        root = QVBoxLayout(self)
        form = QFormLayout()
        self._maker   = QLineEdit(cn.get("maker", ""))
        self._process = QLineEdit(cn.get("process", ""))
        self._tool    = QLineEdit(cn.get("tool", ""))
        self._line    = QLineEdit(cn.get("line", ""))
        self._quote_no = QLineEdit(cn.get("quote_no", ""))
        self._to       = QLineEdit(cn.get("to", ""))
        for w in (self._quote_no, self._to):
            w.setPlaceholderText("비우면 양식에 적힌 그대로")
        # Delivery date 는 날짜로 받는다. 체크를 끄면 '입력 안 함' — 양식의 빨간 '입력필요' 가 남는다.
        saved = QDate.fromString(str(cn.get("delivery", "")), "yyyy-MM-dd")
        self._delivery_on = QCheckBox("입력")
        self._delivery_on.setChecked(saved.isValid())
        self._delivery = QDateEdit(saved if saved.isValid() else QDate.currentDate())
        self._delivery.setCalendarPopup(True)
        self._delivery.setDisplayFormat("yyyy-MM-dd")
        self._delivery.setEnabled(saved.isValid())
        self._delivery_on.toggled.connect(self._delivery.setEnabled)
        date_row = QWidget()
        dh = QHBoxLayout(date_row); dh.setContentsMargins(0, 0, 0, 0)
        dh.addWidget(self._delivery_on); dh.addWidget(self._delivery, 1)
        form.addRow("Maker",    self._maker)
        form.addRow("Process",  self._process)
        form.addRow("설비호기", self._tool)
        form.addRow("라인",     self._line)
        form.addRow("Quote number",  self._quote_no)
        form.addRow("Delivery date", date_row)
        form.addRow("받는 사람(To)", self._to)
        root.addLayout(form)

        # 아래 줄: [중국갑지] ......... [OK] [Cancel] 순서를 직접 잡는다
        # (버튼 상자에 맡기면 운영체제마다 순서가 달라진다)
        self.on_cover = None                    # 중국갑지 버튼을 눌렀을 때 부를 함수
        self.btn_cover = QPushButton("중국갑지")
        self.btn_cover.setToolTip("중국 견적서 파일들을 골라 '중국 견적서 갑지' 한 장으로 모읍니다.")
        self.btn_cover.setAutoDefault(False)
        self.btn_cover.clicked.connect(self._on_cover_clicked)
        self.btn_ok = QPushButton("OK"); self.btn_ok.setDefault(True)
        self.btn_cancel = QPushButton("Cancel"); self.btn_cancel.setAutoDefault(False)
        self.btn_ok.clicked.connect(self.accept); self.btn_cancel.clicked.connect(self.reject)
        row = QHBoxLayout()
        row.addStretch(1)
        row.addWidget(self.btn_cover); row.addWidget(self.btn_ok); row.addWidget(self.btn_cancel)
        root.addLayout(row)

    def _on_cover_clicked(self) -> None:
        if self.on_cover is not None:
            self.on_cover(self)

    def apply(self) -> None:
        self.state.cn_info = {
            "maker": self._maker.text().strip(), "process": self._process.text().strip(),
            "tool":  self._tool.text().strip(),  "line":    self._line.text().strip(),
            "quote_no": self._quote_no.text().strip(),
            "delivery": self._delivery.date().toString("yyyy-MM-dd") if self._delivery_on.isChecked() else "",
            "to": self._to.text().strip(),
        }


# ══════════════════════════════════════════════
# 미국 옵션 다이얼로그
# ══════════════════════════════════════════════

class USOptionsDialog(QDialog):
    def __init__(self, parent, state: QuoteState) -> None:
        super().__init__(parent)
        self.setWindowTitle("미국 옵션 입력")
        self.state = state
        self.setModal(True)
        self.setFixedWidth(420)

        us = state.us_info or {}
        root = QVBoxLayout(self)
        form = QFormLayout()
        self._maker   = QLineEdit(us.get("maker", ""))
        self._process = QLineEdit(us.get("process", ""))
        self._tool    = QLineEdit(us.get("tool", ""))
        self._exchange = QDoubleSpinBox()
        self._exchange.setRange(0, 1e9); self._exchange.setDecimals(2)
        self._exchange.setValue(float(us.get("exchange", 0) or 0))
        now = datetime.now()
        y, m = us.get("base_ym", (now.year, now.month))
        self._year  = QSpinBox(); self._year.setRange(2000, 2100); self._year.setValue(int(y))
        self._month = QSpinBox(); self._month.setRange(1, 12);      self._month.setValue(int(m))
        self._site  = QComboBox(); self._site.addItems(["Taylor", "Austin"])
        site = us.get("site", "Taylor")
        self._site.setCurrentText(site if site in ("Taylor", "Austin") else "Taylor")
        ym_row = QWidget()
        ym_h = QHBoxLayout(ym_row); ym_h.setContentsMargins(0,0,0,0)
        ym_h.addWidget(self._year); ym_h.addWidget(QLabel("년"))
        ym_h.addWidget(self._month); ym_h.addWidget(QLabel("월"))
        ym_h.addStretch(1)
        form.addRow("Maker",         self._maker)
        form.addRow("Process",       self._process)
        form.addRow("설비호기",      self._tool)
        form.addRow("환율",          self._exchange)
        form.addRow("기준일(년/월)", ym_row)
        form.addRow("Site",          self._site)
        self._quote_no = QLineEdit(us.get("quote_no", ""))
        self._pr       = QLineEdit(us.get("pr", ""))
        for w in (self._quote_no, self._pr):
            w.setPlaceholderText("비우면 양식에 적힌 그대로")
        form.addRow("Quote number",  self._quote_no)
        form.addRow("PR",            self._pr)
        root.addLayout(form)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept); bb.rejected.connect(self.reject)
        root.addWidget(bb)

    def apply(self) -> None:
        self.state.us_info = {
            "maker": self._maker.text().strip(), "process": self._process.text().strip(),
            "tool":  self._tool.text().strip(),  "exchange": float(self._exchange.value()),
            "base_ym": (int(self._year.value()), int(self._month.value())),
            "site": self._site.currentText(),
            "quote_no": self._quote_no.text().strip(), "pr": self._pr.text().strip(),
        }


# ══════════════════════════════════════════════
# STEP5 테이블 관리 믹스인
# ══════════════════════════════════════════════

class Step5Manager:
    """
    STEP5 테이블의 행 CRUD + TOTAL/CREDIT 행 관리.
    QuoteBuilderPage 가 다중 상속하여 사용한다.

    하위 클래스가 반드시 제공해야 하는 속성:
        self.step5_table      : DroppableQuoteTable
        self.chk_step5_all    : QCheckBox
        self.state            : QuoteState
        self._step4_highlight : set
    하위 클래스가 구현해야 하는 메서드:
        self._render_items_table(scroll_top: bool)
    """

    # ── 행 종류 판별 ────────────────────────────
    def _row_role(self, row: int) -> str:
        it = self.step5_table.item(row, 1)
        return s(it.data(Qt.UserRole)) if it else ""

    def _is_total(self, row: int)  -> bool: return self._row_role(row) == "TOTAL"
    def _is_credit(self, row: int) -> bool: return self._row_role(row) == "CREDIT"
    def _is_item(self, row: int)   -> bool: return self._row_role(row) == "ITEM"

    # ── 셀 setter ───────────────────────────────
    def _set_qty(self, row: int, qty: float, blank: bool = False) -> None:
        it = QTableWidgetItem("" if blank else fmt_qty(qty))
        it.setData(Qt.UserRole, qty); it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
        self.step5_table.setItem(row, 3, it)

    def _set_price(self, row: int, price: float, blank: bool = False) -> None:
        it = QTableWidgetItem("" if blank else fmt_krw(price))
        it.setData(Qt.UserRole, price); it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
        self.step5_table.setItem(row, 4, it)

    def _set_amt(self, row: int, amt: float) -> None:
        it = QTableWidgetItem(fmt_krw(amt))
        it.setData(Qt.UserRole, amt); it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
        self.step5_table.setItem(row, 5, it)

    def _get_float(self, row: int, col: int) -> float:
        it = self.step5_table.item(row, col)
        return float(it.data(Qt.UserRole) or 0.0) if it else 0.0

    # ── TOTAL 행 보장 ────────────────────────────
    def _ensure_total(self) -> None:
        n = self.step5_table.rowCount()
        if n == 0 or not self._is_total(n - 1):
            self._append_total()

    def _append_total(self) -> None:
        r = self.step5_table.rowCount()
        self.step5_table.insertRow(r)
        it_cat = QTableWidgetItem("TOTAL")
        it_cat.setData(Qt.UserRole, "TOTAL"); it_cat.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
        self.step5_table.setItem(r, 1, it_cat)
        it_spec = QTableWidgetItem("총 합계")
        it_spec.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
        self.step5_table.setItem(r, 2, it_spec)
        self._set_qty(r, 0, blank=True); self._set_price(r, 0, blank=True); self._set_amt(r, 0)

    # ── 합계 재계산 ──────────────────────────────
    def _recalc_totals(self) -> None:
        self._ensure_total()
        total_qty = total_amt = 0.0
        last = self.step5_table.rowCount() - 1
        for r in range(last):
            if self._is_total(r): continue
            total_amt += self._get_float(r, 5)
            if not self._is_credit(r):
                total_qty += self._get_float(r, 3)
        self._set_qty(last, total_qty, blank=True)
        self._set_amt(last, total_amt)

    def _recalc_row(self, row: int) -> None:
        self._set_amt(row, self._get_float(row, 3) * self._get_float(row, 4))

    # ── 행 추가 ─────────────────────────────────
    def _has_spec(self, spec: str) -> bool:
        """STEP5 에 이미 같은 spec 행이 있는지 확인 (TOTAL/CREDIT 행 제외)."""
        last = self.step5_table.rowCount() - 1
        for r in range(last):
            if self._is_total(r) or self._is_credit(r): continue
            it = self.step5_table.item(r, 2)
            if it and it.text().strip() == spec.strip():
                return True
        return False

    def _add_row(self, category: str, spec: str, qty: float, unit_price: float) -> None:
        """같은 spec 이면 수량 누적, 없으면 TOTAL 행 위에 새 행 삽입."""
        self._ensure_total()
        last = self.step5_table.rowCount() - 1
        for r in range(last):
            if self._is_total(r) or self._is_credit(r): continue
            it = self.step5_table.item(r, 2)
            if it and it.text().strip() == spec.strip():
                self._set_qty(r, self._get_float(r, 3) + qty)
                self._recalc_row(r); self._recalc_totals(); return

        ins = last
        self.step5_table.insertRow(ins)
        cb = QCheckBox()
        cb.stateChanged.connect(self._on_step5_check_changed)
        self.step5_table.setCellWidget(ins, 0, cb)
        it_cat = QTableWidgetItem(category)
        it_cat.setData(Qt.UserRole, "ITEM"); it_cat.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
        self.step5_table.setItem(ins, 1, it_cat)
        it_spec = QTableWidgetItem(spec)
        it_spec.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
        self.step5_table.setItem(ins, 2, it_spec)
        self._set_qty(ins, qty); self._set_price(ins, unit_price)
        self._set_amt(ins, qty * unit_price); self._recalc_totals()
        self._sort_step5_items()

    # ── Credit 행 ────────────────────────────────
    def _clear_credit_rows(self) -> None:
        for r in range(self.step5_table.rowCount() - 1, -1, -1):
            if self._is_credit(r): self.step5_table.removeRow(r)
        self._ensure_total()

    def _add_credit_row(self, label: str, amount: float) -> None:
        self._ensure_total()
        ins = self.step5_table.rowCount() - 1
        self.step5_table.insertRow(ins)
        red = QBrush(QColor(200, 0, 0))
        it_cat = QTableWidgetItem("CREDIT")
        it_cat.setData(Qt.UserRole, "CREDIT"); it_cat.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
        self.step5_table.setItem(ins, 1, it_cat)
        it_spec = QTableWidgetItem(label)
        it_spec.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable); it_spec.setForeground(red)
        self.step5_table.setItem(ins, 2, it_spec)
        self.step5_table.setItem(ins, 3, QTableWidgetItem(""))
        self.step5_table.setItem(ins, 4, QTableWidgetItem(""))
        it_amt = QTableWidgetItem(fmt_krw(amount))
        it_amt.setData(Qt.UserRole, float(amount)); it_amt.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
        it_amt.setForeground(red); self.step5_table.setItem(ins, 5, it_amt)

    def _refresh_credits(self) -> None:
        self._clear_credit_rows()
        if self.state.pump_credit: self._add_credit_row("Pump Credit", -abs(self.state.pump_credit))
        if self.state.rack_credit: self._add_credit_row("Rack Credit", -abs(self.state.rack_credit))
        self._refresh_options_display()

    # ── STEP5 정렬 (STEP4 품목 순서 기준) ────────
    def _sort_step5_items(self) -> None:
        """ITEM 행을 self._spec_order 순서에 따라 제자리 정렬."""
        spec_order: Dict[str, int] = getattr(self, "_spec_order", {})
        if not spec_order:
            return
        item_rows = [r for r in range(self.step5_table.rowCount()) if self._is_item(r)]
        if len(item_rows) <= 1:
            return
        # 각 행 데이터 스냅샷
        snaps = []
        for r in item_rows:
            cb = self.step5_table.cellWidget(r, 0)
            cat_it  = self.step5_table.item(r, 1)
            spec_it = self.step5_table.item(r, 2)
            snaps.append({
                "checked": cb.isChecked() if isinstance(cb, QCheckBox) else False,
                "cat":     s(cat_it.text())  if cat_it  else "",
                "spec":    s(spec_it.text()) if spec_it else "",
                "qty":     self._get_float(r, 3),
                "price":   self._get_float(r, 4),
                "amt":     self._get_float(r, 5),
            })
        snaps.sort(key=lambda x: (0 if x["cat"] == "PUMP" else 1, spec_order.get(x["spec"], 10**9)))
        # 정렬된 데이터를 같은 위치에 재기입 (행 삽입/삭제 없이)
        self.step5_table.blockSignals(True)
        for r, d in zip(item_rows, snaps):
            cb = self.step5_table.cellWidget(r, 0)
            if isinstance(cb, QCheckBox):
                cb.blockSignals(True); cb.setChecked(d["checked"]); cb.blockSignals(False)
            cat_it  = self.step5_table.item(r, 1)
            spec_it = self.step5_table.item(r, 2)
            if cat_it:  cat_it.setText(d["cat"])
            if spec_it: spec_it.setText(d["spec"])
            self._set_qty(r, d["qty"])
            self._set_price(r, d["price"])
            self._set_amt(r, d["amt"])
        self.step5_table.blockSignals(False)

    # ── STEP5 스냅샷 ─────────────────────────────
    def _snapshot_items(self) -> List[Dict[str, Any]]:
        rows = []
        for r in range(self.step5_table.rowCount()):
            if self._is_total(r): continue
            cat_it  = self.step5_table.item(r, 1)
            spec_it = self.step5_table.item(r, 2)
            rows.append({
                "role":  s(cat_it.data(Qt.UserRole)) if cat_it else "",
                "cat":   s(cat_it.text())             if cat_it else "",
                "spec":  s(spec_it.text())            if spec_it else "",
                "qty":   self._get_float(r, 3),
                "price": self._get_float(r, 4),
                "amt":   self._get_float(r, 5),
            })
        return rows

    # ── 전체선택 동기화 ──────────────────────────
    def _sync_step5_all_chk(self) -> None:
        selectable = checked = 0
        last = self.step5_table.rowCount() - 1
        for r in range(last + 1):
            if self._is_total(r) or self._is_credit(r): continue
            cb = self.step5_table.cellWidget(r, 0)
            if isinstance(cb, QCheckBox):
                selectable += 1
                if cb.isChecked(): checked += 1
        self.chk_step5_all.blockSignals(True)
        if   selectable == 0 or checked == 0: self.chk_step5_all.setCheckState(Qt.Unchecked)
        elif checked == selectable:            self.chk_step5_all.setCheckState(Qt.Checked)
        else:                                  self.chk_step5_all.setCheckState(Qt.PartiallyChecked)
        self.chk_step5_all.blockSignals(False)

    def _on_step5_check_changed(self, _state: int) -> None:
        """개별 체크박스 변경 → 전체선택 상태 동기화."""
        self._sync_step5_all_chk()

    def _on_step5_select_all(self, checked: bool) -> None:
        """전체선택 체크박스 핸들러."""
        last = self.step5_table.rowCount() - 1
        for r in range(last + 1):
            if self._is_total(r) or self._is_credit(r): continue
            cb = self.step5_table.cellWidget(r, 0)
            if isinstance(cb, QCheckBox):
                cb.blockSignals(True); cb.setChecked(checked); cb.blockSignals(False)
        self._sync_step5_all_chk()

    # ── STEP4 하이라이트 동기화 ──────────────────
    def _sync_step4_highlight(self, scroll_top: bool = True) -> None:
        transferred: set = set()
        for r in range(self.step5_table.rowCount()):
            if self._is_total(r) or self._is_credit(r): continue
            it = self.step5_table.item(r, 2)
            if it and it.text().strip():
                transferred.add(it.text().strip())
        self._step4_highlight = transferred
        self._render_items_table(scroll_top=scroll_top)

    def _render_items_table(self, scroll_top: bool = True) -> None:
        """하위 클래스(QuoteBuilderPage)에서 구현."""
        raise NotImplementedError("_render_items_table must be implemented by subclass")


# ══════════════════════════════════════════════
# 견적서 LIST 독립 창
# ══════════════════════════════════════════════

def _delete_like_explorer(paths: List[str], parent: Optional[QWidget] = None) -> List[str]:
    """탐색기에서 파일을 고르고 Delete 를 누른 것과 똑같이 지운다(Windows 셸에 맡긴다).
    휴지통이 있는 곳이면 휴지통으로, 휴지통이 없는 곳(클라우드·네트워크 폴더 등)이면
    탐색기처럼 '영구 삭제할까요?' 를 묻는다. 엑셀에서 열려 있으면 셸이 '사용 중' 을 알린다.
    반환: 실제로 사라진 파일들."""
    paths = [os.path.normpath(p) for p in paths if p and os.path.exists(p)]
    if not paths:
        return []
    if sys.platform == "win32":
        from win32com.shell import shell, shellcon
        hwnd = int(parent.window().winId()) if parent is not None else 0
        flags = (shellcon.FOF_ALLOWUNDO | shellcon.FOF_NOCONFIRMATION
                 | getattr(shellcon, "FOF_WANTNUKEWARNING", 0x4000))
        shell.SHFileOperation((hwnd, shellcon.FO_DELETE, "\0".join(paths), None, flags, None, None))
    else:                                   # 개발 환경(Windows 아님)
        from PySide6.QtCore import QFile
        for p in paths:
            if not QFile.moveToTrash(p):
                os.remove(p)
    return [p for p in paths if not os.path.exists(p)]


class _ClickTipLabel(QLabel):
    """누르면(왼쪽·오른쪽 모두) 툴팁을 기다리지 않고 바로 띄우는 라벨. 마우스를 올려도 그대로 뜬다."""

    def mousePressEvent(self, event) -> None:
        QToolTip.showText(event.globalPosition().toPoint(), self.toolTip(), self)
        event.accept()


_DETAIL_ROLE = Qt.UserRole + 1            # 견적서 LIST 항목 오른쪽의 회색 글씨 (PUMP · 만든 시각)


def _list_detail(path: str) -> Tuple[str, str]:
    """(PUMP 모델, 만든 시각). PUMP 는 견적서에 적어 둔 값 — 기록이 없는 예전 파일·갑지는 ''.
    시각은 오늘이면 '14:32', 아니면 '12/05 14:32'."""
    from datetime import datetime as _dt
    try:
        import quote_fingerprint
        pump = (quote_fingerprint.read_props(path).get("pump") or "").replace("_", " / ")
    except Exception:
        pump = ""
    try:
        t = _dt.fromtimestamp(os.path.getmtime(path))
        when = t.strftime("%H:%M") if t.date() == _dt.now().date() else t.strftime("%m/%d %H:%M")
    except OSError:
        when = ""
    return pump, when


class _ListDetailDelegate(QStyledItemDelegate):
    """견적서 LIST 항목: 왼쪽에 이름, 오른쪽에 회색으로 PUMP · 만든 시각."""

    def paint(self, painter, option, index) -> None:
        super().paint(painter, option, index)
        detail = index.data(_DETAIL_ROLE)
        if not detail:
            return
        painter.save()
        selected = bool(option.state & QStyle.State_Selected)
        painter.setPen(option.palette.highlightedText().color() if selected else QColor("#7A8190"))
        r = option.rect.adjusted(0, 0, -8, 0)
        painter.drawText(r, Qt.AlignRight | Qt.AlignVCenter, detail)
        painter.restore()


_LIST_HINT = "더블클릭: 열기 · 우클릭: 폴더 열기 / 목록에서 빼기 / 삭제 · Delete: 삭제"


class _QuoteListWindow(FoldableWindow):
    """견적서 LIST를 보여주는 독립(플로팅) 창. 최소화하면 본 창 왼쪽 아래로 접힌다."""

    # 목록에서 빠진 파일들, 디스크에서도 지웠는지 — 본 화면이 자기 목록·완료 표시를 맞춘다
    removed = Signal(list, bool)

    def __init__(self, parent=None):
        super().__init__(parent, "견적서 LIST")
        self.resize(480, 620)
        # (tool, label, full_path) — 추가 시점에 한 번만 파싱해 캐시
        self._session_entries: List[Tuple[str, str, str]] = []
        self._details: Dict[str, Tuple[str, str]] = {}      # 경로 → (PUMP, 시각) — 한 번만 읽는다
        self._build()

    def _build(self) -> None:
        v = QVBoxLayout(self.body)
        v.setContentsMargins(12, 12, 12, 12); v.setSpacing(6)

        title_row = QHBoxLayout()
        lbl = QLabel("견적서 LIST")
        f = lbl.font(); f.setPointSize(12); f.setBold(True); lbl.setFont(f)
        title_row.addWidget(lbl)
        v.addLayout(title_row)

        filter_row = QHBoxLayout(); filter_row.setSpacing(6)
        lbl_f = QLabel("찾기:"); lbl_f.setFixedWidth(36)
        self.edit_filter = QLineEdit()
        self.edit_filter.setPlaceholderText("설비호기 또는 PUMP 입력 → 실시간 필터")
        self.edit_filter.setFixedHeight(24)
        self.edit_filter.setClearButtonEnabled(True)
        self.edit_filter.textChanged.connect(self._apply_filter)
        filter_row.addWidget(lbl_f); filter_row.addWidget(self.edit_filter)
        v.addLayout(filter_row)

        self.list_widget = QListWidget()
        self.list_widget.setSelectionMode(QAbstractItemView.ExtendedSelection)   # Ctrl/Shift 로 여러 개
        self.list_widget.setItemDelegate(_ListDetailDelegate(self.list_widget))
        self.list_widget.itemDoubleClicked.connect(self._open_item)
        self.list_widget.setContextMenuPolicy(Qt.CustomContextMenu)
        self.list_widget.customContextMenuRequested.connect(self._show_item_menu)
        v.addWidget(self.list_widget, 1)
        sc = QShortcut(QKeySequence.Delete, self.list_widget)
        sc.setContext(Qt.WidgetShortcut)        # 이 목록에 초점이 있을 때만 (본 화면의 Delete 와 따로)
        sc.activated.connect(self._delete_selected)

        hint = QLabel(_LIST_HINT)
        hint.setWordWrap(True)
        hint.setStyleSheet("color: #888; font-size: 10px;")
        v.addWidget(hint)

    def add_item(self, path: str) -> None:
        entry = QuoteBuilderPage._parse_quote_entry(path)
        if entry is not None:
            self._session_entries.insert(0, entry)
        self._apply_filter()

    def add_submit_item(self, path: str) -> None:
        """제출용 엑셀 항목을 '(제출용) 레이블' 형식으로 추가."""
        _, label = QuoteBuilderPage._parse_quote_label(path)
        display_label = f"(제출용) {label}" if label else f"(제출용) {os.path.basename(path)}"
        self._session_entries.insert(0, ("__submit__", display_label, path))
        self._apply_filter()

    def refresh_session(self, files: List[str],
                        submit_paths: frozenset = frozenset()) -> None:
        self._session_entries = []
        for f in files:
            if f in submit_paths:
                _, label = QuoteBuilderPage._parse_quote_label(f)
                display_label = f"(제출용) {label}" if label else f"(제출용) {os.path.basename(f)}"
                self._session_entries.append(("__submit__", display_label, f))
            else:
                e = QuoteBuilderPage._parse_quote_entry(f)
                if e is not None:
                    self._session_entries.append(e)
        self._apply_filter()

    def _apply_filter(self) -> None:
        keyword = self.edit_filter.text().strip().lower()
        self.list_widget.clear()

        def detail(full: str) -> Tuple[str, str]:
            if full not in self._details:
                self._details[full] = _list_detail(full)
            return self._details[full]

        filtered = [
            (tool, label, full)
            for tool, label, full in self._session_entries
            if not keyword or keyword in label.lower() or keyword in detail(full)[0].lower()
        ]

        # 중복 레이블 카운트: 두 번째부터 (2), (3) … 표시
        label_counts: Dict[str, int] = {}
        for _, label, _ in filtered:
            label_counts[label] = label_counts.get(label, 0) + 1
        label_seen: Dict[str, int] = {}

        for tool, label, full in filtered:
            if label_counts[label] > 1:
                label_seen[label] = label_seen.get(label, 0) + 1
                n = label_seen[label]
                display = label if n == 1 else f"{label} ({n})"
            else:
                display = label
            item = QListWidgetItem(display)
            item.setData(Qt.UserRole, full)
            pump, when = detail(full)
            item.setData(_DETAIL_ROLE, "  ·  ".join(x for x in (pump, when) if x))
            item.setToolTip(f"{full}\n\n{_LIST_HINT}")
            if tool == "":
                item.setBackground(QBrush(QColor(255, 153, 153)))   # 갑지: 연빨강
            elif tool == "__submit__":
                item.setBackground(QBrush(QColor(255, 243, 160)))   # 제출용: 연노랑
            self.list_widget.addItem(item)

    def _open_item(self, item: QListWidgetItem) -> None:
        path = item.data(Qt.UserRole)
        if path:
            try: os.startfile(path)
            except Exception as e: QMessageBox.critical(self, "오류", str(e))

    def _show_item_menu(self, pos) -> None:
        """오른쪽 클릭: 파일 열기 / 폴더 열기 / 목록에서 빼기 / 삭제."""
        item = self.list_widget.itemAt(pos)
        if item is None:
            return
        if not item.isSelected():               # 고르지 않은 항목을 눌렀으면 그 항목만
            self.list_widget.clearSelection()
            item.setSelected(True)
        menu = self._item_menu(item)
        menu.exec(self.list_widget.viewport().mapToGlobal(pos))
        menu.deleteLater()

    def _selected_paths(self) -> List[str]:
        return [it.data(Qt.UserRole) for it in self.list_widget.selectedItems() if it.data(Qt.UserRole)]

    def _item_menu(self, item: QListWidgetItem) -> QMenu:
        paths = self._selected_paths() or [item.data(Qt.UserRole)]
        n = len(paths)
        menu = QMenu(self.list_widget)
        a_open = menu.addAction("파일 열기", lambda: self._open_item(item))
        a_open.setEnabled(n == 1)
        menu.addAction("폴더 열기", lambda: self._open_folder(folder_target(paths)))
        menu.addSeparator()
        menu.addAction("목록에서 빼기" + (f" ({n}개)" if n > 1 else ""), lambda: self._remove(paths, False))
        menu.addAction("삭제" + (f" ({n}개)" if n > 1 else "") + "\tDel", lambda: self._delete(paths))
        return menu

    def _delete_selected(self) -> None:
        self._delete(self._selected_paths())

    def _delete(self, paths: List[str]) -> None:
        """탐색기에서 Delete 를 누른 것처럼 지우고, 지워진 것은 목록에서도 뺀다."""
        if not paths:
            return
        try:
            gone = _delete_like_explorer(paths, self)
        except Exception as e:
            logger.warning("견적서 LIST 삭제 실패", exc_info=True)
            QMessageBox.critical(self, "삭제 실패", f"파일을 지우지 못했습니다.\n{e}")
            return
        missing = [p for p in paths if not os.path.exists(p) and os.path.normpath(p) not in gone]
        self._remove([p for p in paths if os.path.normpath(p) in gone] + missing, True)

    def _remove(self, paths: List[str], deleted: bool) -> None:
        if not paths:
            return
        drop = {os.path.normpath(p) for p in paths}
        self._session_entries = [e for e in self._session_entries if os.path.normpath(e[2]) not in drop]
        self._apply_filter()
        self.removed.emit(list(paths), deleted)

    def _open_folder(self, path: str) -> None:
        if not open_in_explorer(path):
            QMessageBox.critical(self, "오류", f"폴더를 열 수 없습니다.\n{path}")

    def show_and_raise(self) -> None:
        self.open()          # 접혀 있거나 최소화돼 있어도 원래 크기로 나온다
        if self.list_widget.count() > 0:
            self.list_widget.scrollToTop()


class _ReqRowDelegate(QStyledItemDelegate):
    """의뢰 목록의 칸 그리기. 생성 완료된 행은 선택하거나 마우스를 올려도 완료 색을
    그대로 둔다 — 선택 색이 덮으면 어느 것이 끝난 것인지 눌러 보는 순간 안 보인다.
    대신 선택된 행에는 위아래로 진한 선을 그어 지금 고른 행임을 알린다."""

    DONE_ROLE = Qt.UserRole + 7
    GROUP_START_ROLE = Qt.UserRole + 8      # 묶음 탭에서 묶음이 시작되는 행 — 위에 구분선
    GROUP_COLOR_ROLE = Qt.UserRole + 9      # 묶음 칸의 바탕색
    DONE_COLOR = QColor(160, 220, 160)

    def paint(self, painter, option, index) -> None:
        group_color = index.data(self.GROUP_COLOR_ROLE)
        fill = QColor(group_color) if group_color else (
            self.DONE_COLOR if index.data(self.DONE_ROLE) else None)
        if fill is None:
            super().paint(painter, option, index)
        else:
            # 색을 직접 칠한다 — 테마의 선택 색이 덮으면 완료·묶음 표시가 눌러 보는 순간 안 보인다
            opt = QStyleOptionViewItem(option)
            selected = bool(opt.state & QStyle.State_Selected)
            opt.state &= ~(QStyle.State_Selected | QStyle.State_MouseOver)
            painter.fillRect(opt.rect, fill)
            opt.palette.setColor(QPalette.Text, QColor("#1F2533"))
            super().paint(painter, opt, index)
            if selected:
                painter.save()
                painter.setPen(QPen(QColor("#1F3864"), 2))
                r = opt.rect
                painter.drawLine(r.left(), r.top() + 1, r.right(), r.top() + 1)
                painter.drawLine(r.left(), r.bottom(), r.right(), r.bottom())
                painter.restore()
        if index.data(self.GROUP_START_ROLE):
            painter.save()
            painter.setPen(QPen(QColor("#8A93A3"), 1))
            r = option.rect
            painter.drawLine(r.left(), r.top(), r.right(), r.top())
            painter.restore()


# ══════════════════════════════════════════════
# 견적서 작성 페이지
# ══════════════════════════════════════════════

class QuoteBuilderPage(Step5Manager, QWidget):

    def __init__(self) -> None:
        QWidget.__init__(self)
        self.state = QuoteState()

        self._step4_highlight     : set                     = set()
        self._filtered_items      : List[Tuple[str, float]] = []
        self._spec_order          : Dict[str, int]          = {}
        self._done_req_indices    : set                     = set()   # 견적 완료된 의뢰행 인덱스
        self._req_of_path         : Dict[str, int]          = {}      # 만든 견적서 → 그 의뢰행 (삭제하면 완료 표시를 지운다)
        self._items_from_row      : Optional[int]           = None    # 품목을 불러온(더블클릭한) 의뢰행
        # 의뢰 목록: 표의 줄 순서는 탭(업로드/묶음)에 따라 바뀐다. 상태는 모두 의뢰행 번호로 기억하고
        # 표와 주고받을 때만 _req_order(줄 → 의뢰행) / _req_row_of(의뢰행 → 줄)로 바꾼다.
        self._req_rows            : List[Dict[str, Any]]    = []
        self._req_order           : List[int]               = []
        self._req_row_of          : Dict[int, int]          = {}
        self._req_groups          : List[List[int]]         = []      # 묶음별 의뢰행 (2건 이상만)
        self._req_group_of        : Dict[int, int]          = {}      # 의뢰행 → 묶음 번호
        self._req_grouped_view    : bool                    = False
        self._pending_req_indices : List[int]               = []      # 현재 생성 중인 의뢰행 인덱스
        self._uncheck_done = False                                     # 일괄 생성이면 만든 행의 체크를 푼다

        self._filter_timer  : QTimer                          = QTimer(self)
        self._filter_timer.setSingleShot(True)
        self._filter_timer.timeout.connect(self._do_filter)
        self._tpl_thread    : Optional[_TemplateLoaderThread]  = None
        self._req_thread    : Optional[_RequestLoaderThread]   = None
        self._gen_qt_thread : Optional[_GenQuoteThread]        = None
        self._gen_cv_thread  : Optional[_GenCoverThread]        = None
        self._cover_progress : Optional[QProgressDialog]      = None
        self._list_all_files : List[str]                       = []
        self._submit_paths   : set                             = set()
        self._quote_list_window: Optional[_QuoteListWindow]    = None

        self._notices         : List[str]                      = []      # 양식 알림 → 점검 목록의 '참고'
        self._dup_price_specs : set                            = set()   # 품목 시트에 단가가 둘 이상인 규격
        self._class_of        : Dict[str, str]                 = {}      # 규격 → 품목 시트의 분류
        self._review          : Optional[quote_review.Review]  = None
        self._review_timer    : QTimer                         = QTimer(self)
        self._review_timer.setSingleShot(True)
        self._review_timer.setInterval(60)
        self._review_timer.timeout.connect(self._refresh_review)

        self._build_ui()
        self._ensure_total()
        self._log("준비: 통합양식 LOAD → 의뢰파일 LOAD → 품목 담기 → 생성")
        # STEP5 가 어떻게 바뀌든(추가·삭제·수량·Credit·정렬) 검토 화면을 다시 계산한다
        m = self.step5_table.model()
        for sig in (m.rowsInserted, m.rowsRemoved, m.dataChanged, m.modelReset):
            sig.connect(self._schedule_review)
        self.req_table.currentCellChanged.connect(self._schedule_review)
        self.req_table.currentCellChanged.connect(lambda *_: self._update_quote_info())
        self._refresh_review()

        sc = QShortcut(QKeySequence.Delete, self)
        sc.activated.connect(self._delete_checked_rows)

        self._restore_settings()

    # ══════════════════════════════════════════
    # 설정 복원 / 저장
    # ══════════════════════════════════════════
    def _restore_settings(self) -> None:
        """이전 실행에서 저장한 설정을 복원한다.

        옵션(Credit/보증기간/투자자/설비수량/실반입라인/Exh Size)은 통합양식과
        달리 매 실행마다 초기화 상태로 시작한다 — 의도적으로 복원하지 않는다.
        """
        self.state.last_output_dir = (
            app_settings.get_dir(app_settings.Key.OUTPUT_DIR) or None)

        # 마지막 통합양식이 그대로 있으면 자동으로 다시 읽는다.
        # (백그라운드 스레드이므로 창 표시를 막지 않는다)
        # PC 마다 통합양식 위치가 다를 수 있어 PC 별로 따로 기억한다.
        tpl = app_settings.get_pc_path(app_settings.Key.TEMPLATE_PATH)
        if tpl:
            self._log(f"이전 통합양식 자동 로드: {os.path.basename(tpl)}")
            QTimer.singleShot(0, lambda: self._start_template_load(tpl, silent=True))
        else:
            # 파일이 옮겨졌거나(버전 업) 네트워크 드라이브가 아직 안 붙은 경우.
            # 설정은 지우지 않는다 — 다음 실행에 드라이브가 붙으면 다시 쓴다.
            prev = app_settings.get_pc_str(app_settings.Key.TEMPLATE_PATH)
            if prev:
                self._log(f"이전 통합양식을 찾을 수 없어 자동 로드 건너뜀: {prev}")

    # ══════════════════════════════════════════
    # UI 구성
    # ══════════════════════════════════════════

    def _build_ui(self) -> None:
        """배치: [의뢰 목록(좁게)] | [작업 영역: 요약·조건·도식·STEP5] | [금액·점검 / 옵션 탭]

        계속 보는 것(도식·표·금액·점검)에 화면 대부분을 준다. 가끔만 쓰는 것은
        자리를 줄였다 — 의뢰 목록은 호기·수량만 보이고 나머지는 툴팁으로,
        품목 목록(STEP4)은 별도 창으로, 옵션은 오른쪽 탭으로.
        """
        outer = QVBoxLayout(self)
        outer.setContentsMargins(14, 10, 14, 12)
        outer.setSpacing(8)

        # ── 단계 표시 (어디까지 왔고 다음에 무엇을 하는지) ───────────
        self.step_bar = StepBar()
        outer.addWidget(self.step_bar)

        # ── 툴바 (STEP1·2 LOAD + 생성버튼 + LIST 버튼) ──────────────
        outer.addWidget(self._build_toolbar())

        content = QWidget()
        ch = QHBoxLayout(content)
        ch.setContentsMargins(0, 0, 0, 0); ch.setSpacing(10)

        # 왼쪽: 의뢰 목록 (좁게)
        rail = self._build_req_panel()
        rail.setFixedWidth(250)
        ch.addWidget(rail)

        # 가운데: 요약 한 줄 + 조건 입력 한 줄 + 구성 도식 + STEP5 표
        center = QWidget()
        cv = QVBoxLayout(center); cv.setContentsMargins(0, 0, 0, 0); cv.setSpacing(8)
        cv.addWidget(self._build_quote_info_panel())
        self._step3_frame = self._build_step3()
        self._step3_frame.setEnabled(False)
        cv.addWidget(self._step3_frame)
        self.diagram = DiagramPanel()
        self.diagram.pickSpec.connect(self._select_step5_spec)
        self.diagram.addSuggest.connect(self._add_suggested)
        cv.addWidget(self.diagram)
        cv.addWidget(self._build_step5_panel(), 1)
        ch.addWidget(center, 1)

        # 오른쪽: 금액·점검 / 옵션 탭
        self.side_tabs = QTabWidget()
        self.side_tabs.setFixedWidth(350)
        review_tab = QWidget()
        rv_l = QVBoxLayout(review_tab); rv_l.setContentsMargins(6, 8, 6, 6); rv_l.setSpacing(8)
        self.amount_panel = AmountPanel()
        self.check_panel = CheckPanel()
        self.check_panel.pickSpec.connect(self._select_step5_spec)
        self.check_panel.addSuggest.connect(self._add_suggested)
        self.check_panel.runAction.connect(self._run_check_action)
        rv_l.addWidget(self.amount_panel)
        rv_l.addWidget(self.check_panel, 1)
        self.side_tabs.addTab(review_tab, "금액·점검")
        opt_tab = QWidget()
        op_l = QVBoxLayout(opt_tab); op_l.setContentsMargins(6, 8, 6, 6); op_l.setSpacing(8)
        op_l.addWidget(self._build_options_panel())
        op_l.addStretch(1)
        self.side_tabs.addTab(opt_tab, "옵션")
        ch.addWidget(self.side_tabs)

        outer.addWidget(content, 1)

        # 품목 목록(STEP4)은 별도 창 — '+ 품목 추가' 로 연다
        self._picker = FoldableWindow(self, "품목 추가")
        pk = QVBoxLayout(self._picker.body); pk.setContentsMargins(8, 8, 8, 8)
        pk.addWidget(self._build_step4_panel())
        self._picker.resize(520, 760)
        self._picker_placed = False

    def _open_item_picker(self) -> None:
        """품목 목록 창을 연다(이미 열려 있으면 앞으로). 처음에는 본 창 오른쪽 위에 붙인다."""
        if not self._picker_placed:
            top = self.window().frameGeometry()
            self._picker.move(max(0, top.right() - self._picker.width() - 380), top.top() + 120)
            self._picker_placed = True
        self._picker.open()          # 접혀 있거나 최소화돼 있어도 원래 크기로 나온다
        self.ed_filter.setFocus(); self.ed_filter.selectAll()

    @staticmethod
    def _action_btn(label: str, slot) -> QPushButton:
        btn = QPushButton(label); btn.setFixedHeight(52)
        f = btn.font(); f.setPointSize(10); f.setBold(True); btn.setFont(f)
        btn.clicked.connect(slot); return btn

    # 단축키: (키, 이름, 누를 버튼 속성). 버튼이 꺼져 있으면(단계가 안 됐으면) 아무 일도 없다.
    _SHORTCUTS = (
        ("Ctrl+1", "통합양식 LOAD", "btn_step1"),
        ("Ctrl+2", "의뢰파일 LOAD", "btn_step2"),
        ("Ctrl+G", "견적서 생성", "btn_gen_quote"),
        ("Ctrl+Shift+G", "갑지 생성", "btn_gen_cover"),
        ("Ctrl+E", "제출용 엑셀 생성", "btn_submit_xls"),
        ("Ctrl+L", "견적서 LIST", "btn_list"),
    )

    def _bind_shortcuts(self) -> None:
        """툴바 버튼에 단축키를 달고, 버튼 툴팁에 단축키를 함께 적는다."""
        self._shortcuts = []
        for key, name, attr in self._SHORTCUTS:
            btn = getattr(self, attr)
            sc = QShortcut(QKeySequence(key), self)
            # 창 전체에서 — 화면 안에만 두면 포커스가 화면 밖(툴바 초기화 버튼 등)에 있을 때 먹지 않는다
            sc.setContext(Qt.WindowShortcut)
            sc.activated.connect(btn.click)                 # 꺼진 버튼은 click() 해도 아무 일 없다
            self._shortcuts.append(sc)
            tip = btn.toolTip()
            btn.setToolTip(f"{name} ({key})" + (f"\n{tip}" if tip else ""))

    # ── 툴바 ──────────────────────────────────
    def _build_toolbar(self) -> QWidget:
        bar = QWidget(); bar.setFixedHeight(58)
        h = QHBoxLayout(bar); h.setContentsMargins(0, 0, 0, 0); h.setSpacing(6)

        self.btn_step1 = self._action_btn("통합양식 LOAD", self._load_template)
        self.btn_step2 = self._action_btn("의뢰파일 LOAD", self._load_request)
        tint_button(self.btn_step1, "#C8E6C9")
        tint_button(self.btn_step2, "#BBDEFB")
        self.btn_step2.setEnabled(False)

        self.btn_gen_quote  = self._action_btn("견적서 생성",    self._generate_quote)
        self.btn_gen_cover  = self._action_btn("갑지 생성",      self._generate_cover)
        self.btn_submit_xls = self._action_btn("제출용 엑셀 생성", self._export_submit_excel)
        tint_button(self.btn_gen_quote,  "#B3E5FC")
        tint_button(self.btn_gen_cover,  "#F8BBD0")
        tint_button(self.btn_submit_xls, "#FFF9C4")

        btn_list = QPushButton("견적서 LIST"); btn_list.setFixedHeight(52)
        f = btn_list.font(); f.setPointSize(10); f.setBold(True); btn_list.setFont(f)
        tint_button(btn_list, "#E8EAF6")
        btn_list.clicked.connect(self._open_quote_list_window)
        self.btn_list = btn_list

        sep = QFrame(); sep.setFrameShape(QFrame.VLine); sep.setFrameShadow(QFrame.Sunken)

        h.addWidget(self.btn_step1)
        h.addWidget(self.btn_step2)
        h.addWidget(sep)
        h.addWidget(self.btn_gen_quote)
        h.addWidget(self.btn_gen_cover)
        h.addWidget(self.btn_submit_xls)
        h.addWidget(btn_list)
        self._bind_shortcuts()
        keys = _ClickTipLabel("단축키 안내")     # 누르거나 마우스를 올리면 전체 목록
        keys.setStyleSheet("color: #5C6475; padding: 0 4px; text-decoration: underline dotted;")
        keys.setCursor(Qt.PointingHandCursor)
        keys.setContextMenuPolicy(Qt.PreventContextMenu)   # 오른쪽 클릭도 목록을 띄운다
        self.lbl_shortcuts = keys
        keys.setToolTip("단축키\n" + "\n".join(f"  {k:<14}{name}" for k, name, _b in self._SHORTCUTS))
        h.addWidget(keys)
        self.lbl_last = QLabel("")          # 방금 한 일 (작업로그 창을 대신한다)
        self.lbl_last.setStyleSheet("color: #5C6475;")
        self.lbl_last.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        h.addWidget(self.lbl_last, 1)
        btn_cfg = QPushButton("설정 시트 만들기"); btn_cfg.setFixedHeight(34)
        btn_cfg.setToolTip("양식의 시트 이름·칸 위치·문구·파일 이름 규칙을 적은 '설정' 시트를 만듭니다.\n"
                           "통합양식에 이 시트를 복사해 넣고 값을 고치면 프로그램이 그대로 따릅니다.")
        btn_cfg.clicked.connect(self._export_settings_sheet)
        h.addWidget(btn_cfg)
        return bar

    def _export_settings_sheet(self) -> None:
        cfg = quote_config.load(self.state.template_path)
        start = os.path.join(self.state.last_output_dir or exe_dir(), "견적서작성_설정.xlsx")
        path, _ = QFileDialog.getSaveFileName(self, "설정 시트 저장", start, "Excel Files (*.xlsx)")
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        try:
            quote_config.export_settings_sheet(path, cfg, review_rules.load(self.state.template_path))
        except Exception as e:
            QMessageBox.critical(self, "오류", f"설정 시트를 만들지 못했습니다.\n{e}"); return
        self._log(f"설정 시트 생성: {path}")
        QMessageBox.information(
            self, "완료",
            f"설정 시트를 만들었습니다.\n{path}\n\n"
            f"이 파일의 '{quote_config.SETTINGS_SHEET}' 시트를 통합양식에 복사해 넣고,\n"
            "바꿀 항목의 '값'만 고치면 됩니다. (비워 두거나 지운 항목은 기본값)")

    # ── STEP3 ─────────────────────────────────
    def _build_step3(self) -> QFrame:
        """조건 입력 — 한 줄. 의뢰 행을 더블클릭하면 자동으로 채워지는 값이라 자리를 크게 쓰지 않는다."""
        frame = QFrame(); frame.setFrameShape(QFrame.Box); frame.setLineWidth(2)
        row = QHBoxLayout(frame); row.setContentsMargins(10, 6, 10, 6); row.setSpacing(8)
        self.cb_process = QComboBox(); self.cb_process.addItems(PROCESS_CHOICES)
        self.cb_vendor  = QComboBox(); self.cb_vendor.addItems(VENDOR_CHOICES)
        self.ed_code = QLineEdit(); self.ed_code.setPlaceholderText("5D")
        # 자동완성: 지금 고른 공정·설비사로 코드매핑에 등록된 5D 중, 친 글자가 들어 있는 것.
        # 등록된 값 그대로 고르게 해서 "코드매핑 없음"(오타·대소문자 차이)을 줄인다.
        self._5d_model = QStringListModel(self)
        comp = QCompleter(self._5d_model, self.ed_code)
        comp.setCaseSensitivity(Qt.CaseInsensitive)
        comp.setFilterMode(Qt.MatchContains)
        comp.setCompletionMode(QCompleter.PopupCompletion)
        comp.setMaxVisibleItems(12)
        self.ed_code.setCompleter(comp)
        self.btn_apply_map = QPushButton("코드매핑 적용"); self.btn_apply_map.setEnabled(False)
        self.btn_apply_map.setToolTip("이 공정·설비사·5D 에 등록된 RACK 품목을 견적작성 대상에 담습니다.")
        tint_button(self.btn_apply_map, "#FFE0B2")  # 연주황
        self.btn_gen_5d_obj = QPushButton("5D Object 생성")
        tint_button(self.btn_gen_5d_obj, "#C5CAE9")  # 연남색
        for b in (self.btn_apply_map, self.btn_gen_5d_obj):
            b.setFixedHeight(30)
        row.addWidget(bold_label("조건", size=10))
        row.addWidget(QLabel("공정")); row.addWidget(self.cb_process, 2)
        row.addWidget(QLabel("설비사")); row.addWidget(self.cb_vendor, 2)
        row.addWidget(QLabel("5D")); row.addWidget(self.ed_code, 3)
        row.addWidget(self.btn_apply_map); row.addWidget(self.btn_gen_5d_obj)
        self.cb_process.currentTextChanged.connect(self._on_step3_changed)
        self.cb_vendor.currentTextChanged.connect(self._on_step3_changed)
        self.cb_process.currentTextChanged.connect(self._refresh_5d_completer)
        self.cb_vendor.currentTextChanged.connect(self._refresh_5d_completer)
        self.ed_code.textChanged.connect(self._on_step3_changed)
        self.btn_apply_map.clicked.connect(self._apply_code_map)
        self.btn_gen_5d_obj.clicked.connect(self._gen_5d_object)
        return frame

    # ── 의뢰파일 패널 ─────────────────────────
    _REQ_HIDDEN_COLS = (2, 4, 5, 6, 7)      # 투자정보·Rack·Maker·설비·5D → 툴팁으로
    _REQ_COL_GROUP = 8                      # 묶음 (A, B, …)
    _GROUP_COLORS = ("#FFE0B2", "#C8E6FF", "#E1D5F5", "#FFD6E0", "#D4F0C0", "#FFF3B0", "#CDEFEF", "#E8DCC8")
    _GROUP_FIELDS = (("F", "Q-Code"), ("N", "세부공정"), ("V", "5D"), ("X", "Maker"), ("Y", "설비"))

    def _build_req_panel(self) -> QFrame:
        frame = QFrame(); frame.setFrameShape(QFrame.Box); frame.setLineWidth(2)
        frame.setMinimumHeight(180)
        v = QVBoxLayout(frame); v.setContentsMargins(8,8,8,8); v.setSpacing(6)
        v.addWidget(bold_label("의뢰 목록", size=11))
        top = QHBoxLayout()
        self.chk_req_all = QCheckBox("전체선택"); self.chk_req_all.clicked.connect(self._on_req_select_all)
        top.addWidget(self.chk_req_all); top.addStretch(1); v.addLayout(top)
        self.req_tabs = QTabBar()
        self.req_tabs.addTab("업로드")
        self.req_tabs.addTab("묶음")
        self.req_tabs.setTabToolTip(0, "의뢰파일 순서 그대로")
        self.req_tabs.setTabToolTip(1, "Q-Code·세부공정·5D·Maker·설비가 모두 같은 행끼리 모아 보기")
        self.req_tabs.setTabEnabled(1, False)
        self.req_tabs.setExpanding(False)
        self.req_tabs.currentChanged.connect(self._on_req_tab_changed)
        v.addWidget(self.req_tabs)
        self.req_table = _make_plain_table(
            9, ["", "설비호기", "투자정보", "수량", "Rack", "Maker", "설비", "5D", "묶음"])
        self.req_table.setColumnWidth(0, 36)
        _rh = self.req_table.horizontalHeader()
        _rh.setSectionResizeMode(0, QHeaderView.Fixed)
        for _ci in range(1, 9):
            _rh.setSectionResizeMode(_ci, QHeaderView.Interactive)
        _rh.setSectionResizeMode(self._REQ_COL_GROUP, QHeaderView.Fixed)
        self.req_table.setColumnWidth(self._REQ_COL_GROUP, 44)
        self.req_table.cellClicked.connect(self._on_req_cell_clicked)
        self.req_table.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.req_table.cellDoubleClicked.connect(self._on_req_double_click)
        self.req_table.setItemDelegate(_ReqRowDelegate(self.req_table))
        self.req_table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.req_table.customContextMenuRequested.connect(self._show_req_info)
        self._req_popup: Optional[InfoPopup] = None
        self._style_req_table()
        # 좁은 목록에는 호기와 수량만 — 나머지는 행에 마우스를 올리면 툴팁으로 보인다
        for _ci in self._REQ_HIDDEN_COLS:
            self.req_table.setColumnHidden(_ci, True)
        _rh.setSectionResizeMode(1, QHeaderView.Stretch)
        v.addWidget(self.req_table, 1)
        tip = QLabel("우클릭(또는 마우스를 올리면) 전체 정보가 보입니다.\n더블클릭하면 그 의뢰로 채워집니다. "
                     "묶음 칸을 누르면 같은 묶음을 한 번에 체크합니다.")
        tip.setStyleSheet("color: #5C6475; font-size: 11px;"); tip.setWordWrap(True)
        v.addWidget(tip)
        return frame

    # ── STEP4 패널 ────────────────────────────
    def _build_step4_panel(self) -> QFrame:
        frame = QFrame(); frame.setFrameShape(QFrame.Box); frame.setLineWidth(2); frame.setMinimumHeight(150)
        v = QVBoxLayout(frame); v.setContentsMargins(12,12,12,12); v.setSpacing(8)
        v.addWidget(bold_label("품목 목록  —  더블클릭하거나 '견적 품목' 표로 끌어 놓으세요", size=10))
        self.ed_filter = QLineEdit(); self.ed_filter.setPlaceholderText("규격 필터(실시간) - 포함 검색")
        self.ed_filter.textChanged.connect(self._apply_filter)
        self.items_table = DraggableItemsTable(0, 2)
        self.items_table.setHorizontalHeaderLabels(["규격", "단가(원)"])
        self.items_table.verticalHeader().setVisible(False)
        self.items_table.setAlternatingRowColors(True)
        self.items_table.setEditTriggers(DraggableItemsTable.NoEditTriggers)
        self.items_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.items_table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.items_table.setDragEnabled(True); self.items_table.setWordWrap(False)
        self.items_table.setStyleSheet("QTableWidget::item:selected{color:black;}")
        h = self.items_table.horizontalHeader()
        h.setSectionResizeMode(0, QHeaderView.Stretch); h.setSectionResizeMode(1, QHeaderView.Fixed)
        self.items_table.setColumnWidth(1, 80)
        self.items_table.cellDoubleClicked.connect(self._on_item_double_click)
        v.addWidget(self.ed_filter); v.addWidget(self.items_table, 1)
        return frame

    # ══════════════════════════════════════════
    # 검토 (구성 도식 · 금액 · 생성 전 점검)
    # ══════════════════════════════════════════
    def _schedule_review(self, *_args) -> None:
        """잠깐 모았다가 한 번만 다시 계산한다(행 하나 추가에도 신호가 여러 번 온다)."""
        self._review_timer.start()

    def _make_review(self) -> quote_review.Review:
        st = self.state
        suggested = st.code_map.get((st.process, st.vendor, st.code_5d), []) if st.code_map else []
        rd = self._pick_rd() if st.request_rows else {}
        review = quote_review.analyze(
            self._snapshot_items(), st.quote_type or "국내", rd.get("H"),
            cfg=quote_config.load(st.template_path),
            class_of=self._class_of,
            known_specs=set(st.price_by_spec) if st.template_path else None,
            dup_price_specs=self._dup_price_specs,
            suggested=suggested,
            rack_concept=rd.get("R"),
            d5=st.code_5d,
            rules=review_rules.load(st.template_path))
        review.checks.extend(quote_review.Check(quote_review.INFO, n) for n in self._notices)
        if any(sl.specs for sl in review.flow + review.base + review.others):   # 품목을 담기 시작했을 때만
            review.checks.extend(
                quote_review.Check(quote_review.YELLOW, f"{name} 미입력 — 견적서에 '입력필요'로 나갑니다 (옵션)",
                                   action=f"opt:{name}")
                for name in self._missing_dom_options())
        review.checks.extend(self._batch_checks())
        return review

    # ── 일괄 생성: 체크한 행끼리 Q-Code·수량이 같은지 ──────────────
    _BATCH_TAG = "일괄 생성"

    def _req_qcode(self, idx: int) -> str:
        return s(self.state.request_rows[idx].get("F"))

    def _req_ch(self, idx: int) -> float:
        return to_float(self.state.request_rows[idx].get("H"))

    def _batch_mismatch(self) -> Optional[Tuple[int, List[int], List[int], List[int]]]:
        """국내 일괄 생성(2행 이상 체크)에서 담은 품목의 기준 행과 Q-Code·수량을 대조한다.
        반환: (기준 행, 같은 행, Q-Code 다른 행, 수량만 다른 행). 일괄 생성이 아니면 None.
        기준 행 = 품목을 불러온 행, 없으면 체크한 첫 행. Q-Code 가 빈 행은 다르다고 본다."""
        if (self.state.quote_type or "국내") != "국내":
            return None
        n = len(self.state.request_rows)
        targets = [i for i in self._checked_req_rows() if i < n]
        if len(targets) < 2:
            return None
        src = self._items_from_row
        base = src if (src is not None and 0 <= src < n and self._snapshot_items()) else targets[0]
        bq, bh = self._req_qcode(base), self._req_ch(base)
        same, qdiff, hdiff = [], [], []
        for i in targets:
            q = self._req_qcode(i)
            if not q or q != bq:
                qdiff.append(i)
            elif self._req_ch(i) != bh:
                hdiff.append(i)
            else:
                same.append(i)
        return base, same, qdiff, hdiff

    def _batch_base_text(self, base: int) -> str:
        how = "에서 불러옴" if base == self._items_from_row else " 기준"
        return (f"{self._req_qcode(base) or '(Q-Code 없음)'} · {fmt_qty(self._req_ch(base))}CH "
                f"({self._req_name(base)}{how})")

    def _batch_checks(self) -> List[quote_review.Check]:
        mm = self._batch_mismatch()
        if not mm:
            return []
        base, _same, qdiff, hdiff = mm
        out = []
        if qdiff:
            rows = ", ".join(f"{self._req_name(i)}({self._req_qcode(i) or '없음'})" for i in qdiff)
            out.append(quote_review.Check(quote_review.RED, f"{self._BATCH_TAG}: Q-Code 가 다른 행 — {rows} "
                                          f"/ 품목 기준 {self._batch_base_text(base)}",
                                          action="req:" + ",".join(map(str, qdiff))))
        if hdiff:
            rows = ", ".join(f"{self._req_name(i)}({fmt_qty(self._req_ch(i))}CH)" for i in hdiff)
            out.append(quote_review.Check(quote_review.RED, f"{self._BATCH_TAG}: 수량이 다른 행 — {rows} "
                                          f"/ 품목 기준 {self._batch_base_text(base)}",
                                          action="req:" + ",".join(map(str, hdiff))))
        return out

    def _confirm_batch_rows(self) -> Optional[List[int]]:
        """일괄 생성할 행. Q-Code·수량이 다른 행이 있으면 묻는다.
        반환: 만들 행 목록 / 일괄 생성이 아니면 [] / 취소면 None.
        Q-Code 가 다르면 PUMP 와 모델명이 서로 다른 견적서가 나가므로 그대로 만들 수 없다.
        수량만 다르면 CH당 단가가 틀어지지만 [그대로 생성] 을 고를 수 있다."""
        mm = self._batch_mismatch()
        if not mm:
            return []
        base, same, qdiff, hdiff = mm
        if not qdiff and not hdiff:
            return same
        lines = [f"품목 기준: {self._batch_base_text(base)}"]
        if same:
            lines.append("  ✔ 같음: " + ", ".join(self._req_name(i) for i in same))
        if qdiff:
            lines.append("  ✖ Q-Code 다름: " + ", ".join(
                f"{self._req_name(i)} ({self._req_qcode(i) or 'Q-Code 없음'})" for i in qdiff))
        if hdiff:
            lines.append("  ✖ 수량 다름: " + ", ".join(
                f"{self._req_name(i)} ({fmt_qty(self._req_ch(i))}CH)" for i in hdiff))
        notes = []
        if qdiff:
            notes.append("Q-Code 가 다른 행은 담은 PUMP 와 견적서의 모델명이 달라져 만들 수 없습니다.")
        if hdiff:
            notes.append("수량이 다른 행은 담은 품목 금액을 그 행의 수량으로 나눠 CH당 단가가 달라집니다.")
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Warning)
        box.setWindowTitle("일괄 생성 확인")
        n = len(same) + len(qdiff) + len(hdiff)
        box.setText(f"체크한 {n}건 중 Q-Code 나 수량이 다른 행이 있습니다.\n\n" + "\n".join(lines)
                    + "\n\n" + "\n".join(notes))
        btn_same = box.addButton(f"같은 것만 생성 ({len(same)}건)", QMessageBox.AcceptRole) if same else None
        btn_asis = None
        if hdiff:
            label = "그대로 생성" if not qdiff else "수량 다른 행 포함 생성"
            btn_asis = box.addButton(f"{label} ({len(same) + len(hdiff)}건)", QMessageBox.YesRole)
        box.addButton("취소", QMessageBox.RejectRole)
        if btn_same:
            box.setDefaultButton(btn_same)
        box.exec()
        clicked = box.clickedButton()
        if btn_same is not None and clicked is btn_same:
            return same
        if btn_asis is not None and clicked is btn_asis:
            return sorted(same + hdiff)
        return None

    def _missing_dom_options(self) -> List[str]:
        """국내 견적서에 꼭 넣어야 하는데 비어 있는 옵션. 비우면 양식의 '입력필요' 가 그대로 나간다."""
        st = self.state
        if (st.quote_type or "국내") != "국내":
            return []
        return [name for name, filled in (("설비수량", st.equip_qty), ("실반입라인", st.actual_line))
                if not filled]

    def _confirm_dom_options(self) -> bool:
        """설비수량·실반입라인이 비어 있으면 생성 전에 묻는다. 계속하면 True."""
        while True:
            missing = self._missing_dom_options()
            if not missing:
                return True
            box = QMessageBox(self)
            box.setIcon(QMessageBox.Warning)
            box.setWindowTitle("옵션 미입력")
            box.setText(f"{'·'.join(missing)}이(가) 비어 있습니다.\n"
                        "이대로 만들면 견적서에 '입력필요'로 나갑니다.")
            b_input = box.addButton("옵션에서 입력", QMessageBox.AcceptRole)
            b_go = box.addButton("그대로 생성", QMessageBox.DestructiveRole)
            box.addButton("취소", QMessageBox.RejectRole)
            box.setDefaultButton(b_input)
            box.exec()
            clicked = box.clickedButton()
            if clicked is b_go:
                return True
            if clicked is not b_input:
                return False
            if "설비수량" in missing:
                self._change_equip_qty()
            if "실반입라인" in missing:
                self._change_actual_line()
            if self._missing_dom_options() == missing:      # 입력 창을 그냥 닫았다 → 다시 묻는다
                continue

    def _refresh_review(self) -> None:
        try:
            review = self._make_review()
        except Exception:
            logger.warning("검토 화면 계산 실패", exc_info=True)
            return
        self._review = review
        self._refresh_opt_summary()
        self.diagram.show_review(review)
        self.amount_panel.show_review(review)
        self.check_panel.show_review(review)
        self._refresh_step_bar(review)

    def _refresh_step_bar(self, review: quote_review.Review) -> None:
        st = self.state
        has_items = any(s.specs for s in review.flow + review.base + review.others)
        done = [bool(st.template_path), bool(st.request_rows),
                has_items and not review.red, bool(self._list_all_files)]
        if not done[0]:
            hint = "통합양식 LOAD 로 양식을 불러오세요"
        elif not done[1]:
            hint = "의뢰파일 LOAD 로 의뢰를 불러오고, 의뢰 행을 더블클릭하세요"
        elif not has_items:
            hint = "품목을 담으세요 — 의뢰 행 더블클릭, 코드매핑 적용, 또는 '+ 품목 추가'"
        elif review.red:
            hint = f"판단이 필요한 항목이 {len(review.red)}건 있습니다 — 오른쪽 점검 목록을 확인하세요"
        elif not done[3]:
            hint = "견적서 생성을 누르세요" + (f"  (확인 권장 {len(review.yellow)}건)" if review.yellow else "")
        else:
            hint = "생성 완료 — 다음 의뢰 행을 고르거나 갑지를 생성하세요"
        self.step_bar.set_progress(done, hint)

    def _select_step5_spec(self, spec: str) -> None:
        """도식·점검 목록에서 고른 규격의 행을 STEP5 표에서 선택해 보여준다."""
        for r in range(self.step5_table.rowCount()):
            it = self.step5_table.item(r, 2)
            if it and it.text().strip() == spec.strip() and self._is_item(r):
                self.step5_table.selectRow(r)
                self.step5_table.scrollToItem(it)
                self.step5_table.setFocus()
                return

    _OPTION_INPUTS = {"설비수량": "_change_equip_qty", "실반입라인": "_change_actual_line"}

    def _run_check_action(self, action: str) -> None:
        """생성 전 점검 항목을 눌렀을 때: 옵션 입력창을 열거나 고칠 곳으로 이동한다."""
        kind, _, arg = action.partition(":")
        if kind == "opt":
            fn = self._OPTION_INPUTS.get(arg)
            if fn:
                getattr(self, fn)()
        elif kind == "req":
            self._show_req_rows([int(x) for x in arg.split(",") if x.strip().isdigit()])
        elif kind == "pump":
            self.ed_filter.setFocus(); self.ed_filter.selectAll()
            self._log("PUMP 없음: 품목 목록에서 PUMP 를 찾아 담거나, "
                      "견적 품목 표의 구분 칸을 더블클릭해 PUMP 로 바꾸세요")
        elif kind == "step5":
            last = max((r for r in range(self.step5_table.rowCount()) if self._is_item(r)), default=-1)
            if last >= 0:
                self.step5_table.selectRow(last)
                self.step5_table.scrollToItem(self.step5_table.item(last, 2) or self.step5_table.item(last, 1))
            self.step5_table.setFocus()

    def _show_req_rows(self, rows: List[int]) -> None:
        """의뢰 목록에서 그 행들을 선택해 보여준다. 현재 행은 바꾸지 않는다(점검 기준이 바뀌지 않게)."""
        sel = self.req_table.selectionModel()
        sel.clearSelection()
        first = None
        for idx in rows:
            trow = self._table_row_of(idx)
            if trow < 0:
                continue
            sel.select(self.req_table.model().index(trow, 1),
                       QItemSelectionModel.Select | QItemSelectionModel.Rows)
            if first is None:
                first = trow
        if first is not None:
            self.req_table.scrollTo(self.req_table.model().index(first, 1))
            self.req_table.setFocus()

    def _add_suggested(self, spec: str, qty: float) -> None:
        """코드매핑이 제안했지만 담기지 않은 품목을 담는다."""
        price = float(self.state.price_by_spec.get(spec, 0))
        self._add_row("RACK", spec, qty, price)
        self._sync_step4_highlight(scroll_top=False)
        self._log(f"코드매핑 품목 담음: {spec} × {quote_review._fmt_qty(qty)}")
        self._select_step5_spec(spec)

    def _build_step5_panel(self) -> QFrame:
        step5 = labeled_frame("견적 품목", min_h=150)
        step5.layout().itemAt(0).widget().setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        step5.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        sl = step5.layout()
        top5 = QHBoxLayout()
        self.chk_step5_all = QCheckBox("전체선택")
        self.chk_step5_all.clicked.connect(self._on_step5_select_all)
        top5.addWidget(self.chk_step5_all); top5.addStretch(1)
        self.btn_add_item = QPushButton("+ 품목 추가"); self.btn_add_item.setFixedHeight(30)
        self.btn_add_item.setToolTip("품목 목록 창을 엽니다. 더블클릭하거나 이 표로 끌어 놓아 담습니다.")
        tint_button(self.btn_add_item, "#DCE6F7")
        self.btn_add_item.clicked.connect(self._open_item_picker)
        top5.addWidget(self.btn_add_item)
        sl.addLayout(top5)

        self.step5_table = DroppableQuoteTable()
        self.step5_table.setColumnCount(6)
        self.step5_table.setHorizontalHeaderLabels(["선택","분류","품목","수량","단가(원)","금액(원)"])
        self.step5_table.verticalHeader().setVisible(False)
        self.step5_table.setAlternatingRowColors(True)
        # 선택한 행: Windows 강조색(진한 바탕)에 검은 글씨가 얹혀 안 보였다 → 연한 바탕 + 검은 글씨
        # 마우스를 올린 행도 같은 이유로 안 보였다 — 더 연한 바탕으로 따로 지정한다.
        self.step5_table.setStyleSheet(
            "QTableWidget::item:hover { background: #E8F0FB; color: black; }"
            "QTableWidget::item:selected { background: #CFE0F5; color: black; }"
            "QTableWidget::item:selected:hover { background: #BFD5F1; color: black; }")
        self.step5_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.step5_table.setEditTriggers(DroppableQuoteTable.NoEditTriggers)
        self.step5_table.cellDoubleClicked.connect(self._on_step5_double_click)
        self.step5_table.drop_callback = self._on_drop_to_step5
        h5 = self.step5_table.horizontalHeader()
        h5.setSectionResizeMode(0, QHeaderView.Fixed)
        for i in [1, 3, 4, 5]:
            h5.setSectionResizeMode(i, QHeaderView.Fixed)
        h5.setSectionResizeMode(2, QHeaderView.Interactive)
        h5.setStretchLastSection(False)
        self.step5_table.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.step5_table.setColumnWidth(0, 46)
        for c in [1, 3, 4, 5]:
            self.step5_table.resizeColumnToContents(c)
        h5.sectionResized.connect(self._on_step5_col2_resized)
        self.step5_table.viewport().installEventFilter(self)
        QTimer.singleShot(0, self._step5_fit_col2)
        sl.addWidget(self.step5_table, 1)
        return step5

    @staticmethod
    def _vline() -> QFrame:
        ln = QFrame(); ln.setFrameShape(QFrame.VLine); ln.setFrameShadow(QFrame.Sunken)
        return ln

    def _build_options_panel(self) -> QFrame:
        """
        한 줄에 하나씩: 왼쪽 조작(버튼) · 오른쪽 현재 값.
        Credit / 보증기간 / 투자자 / 견적서 타입 / 설비수량 / 실반입라인 / Exh Size
        """
        frame = QFrame()
        frame.setLayout(QVBoxLayout()); frame.layout().setContentsMargins(4, 4, 4, 4)
        row = QVBoxLayout(); row.setSpacing(10)

        def _col(action: QWidget, status: QWidget) -> QHBoxLayout:
            """한 줄: 왼쪽에 조작(버튼), 오른쪽에 지금 값."""
            h = QHBoxLayout(); h.setSpacing(8)
            action.setFixedWidth(120)
            h.addWidget(action); h.addWidget(status, 1)
            return h

        # ── Credit ──────────────────────────────
        self.btn_credit = QPushButton("Credit"); self.btn_credit.setMinimumHeight(30)
        self.btn_credit.clicked.connect(self._open_credit_dialog)
        tint_button(self.btn_credit, "#FFF9C4")   # 연노랑
        self.lbl_credit_status = QLabel(); self.lbl_credit_status.setAlignment(Qt.AlignCenter)
        self.lbl_credit_status.setMinimumHeight(28); self.lbl_credit_status.setWordWrap(True)
        row.addLayout(_col(self.btn_credit, self.lbl_credit_status), 1)

        # ── 보증기간 ────────────────────────────
        self.btn_warranty = QPushButton("보증기간 변경"); self.btn_warranty.setMinimumHeight(30)
        self.btn_warranty.clicked.connect(self._change_warranty)
        tint_button(self.btn_warranty, "#E0F2F1")   # 연민트
        self.lbl_warranty_disp = info_label(""); self.lbl_warranty_disp.setAlignment(Qt.AlignCenter)
        row.addLayout(_col(self.btn_warranty, self.lbl_warranty_disp), 1)

        # ── 투자자 ──────────────────────────────
        self.btn_investor = QPushButton("투자자 변경"); self.btn_investor.setMinimumHeight(30)
        self.btn_investor.clicked.connect(self._change_investor)
        tint_button(self.btn_investor, "#E8EAF6")   # 연라벤더
        self.lbl_investor_disp = info_label(""); self.lbl_investor_disp.setAlignment(Qt.AlignCenter)
        row.addLayout(_col(self.btn_investor, self.lbl_investor_disp), 1)

        # ── 견적서 타입 ─────────────────────────
        lbl_qtype_hdr = bold_label("견적서 타입", size=9)
        lbl_qtype_hdr.setAlignment(Qt.AlignCenter)
        qtype_row = QHBoxLayout(); qtype_row.setSpacing(6); qtype_row.addStretch(1)
        self.chk_qt_kr = QCheckBox("국내"); self.chk_qt_cn = QCheckBox("중국"); self.chk_qt_us = QCheckBox("미국")
        self.chk_qt_kr.setChecked(True)
        for chk, qt in [(self.chk_qt_kr,"국내"),(self.chk_qt_cn,"중국"),(self.chk_qt_us,"미국")]:
            chk.clicked.connect(lambda checked, t=qt: self._on_qt_checked(t, checked))
            qtype_row.addWidget(chk)
        qtype_row.addStretch(1)
        qtype_host = QWidget(); qtype_host.setLayout(qtype_row)
        row.addLayout(_col(lbl_qtype_hdr, qtype_host), 1)

        # ── 설비수량 (국내 사양서!A43) ───────────
        self.btn_equip_qty = QPushButton("설비수량"); self.btn_equip_qty.setMinimumHeight(30)
        self.btn_equip_qty.clicked.connect(self._change_equip_qty)
        tint_button(self.btn_equip_qty, "#FFE0B2")   # 연주황
        self.lbl_equip_qty_disp = info_label(""); self.lbl_equip_qty_disp.setAlignment(Qt.AlignCenter)
        row.addLayout(_col(self.btn_equip_qty, self.lbl_equip_qty_disp), 1)

        # ── 실반입라인 (국내 현업 사인용 사양서!B6) ──
        self.btn_actual_line = QPushButton("실반입라인"); self.btn_actual_line.setMinimumHeight(30)
        self.btn_actual_line.clicked.connect(self._change_actual_line)
        tint_button(self.btn_actual_line, "#D1C4E9")   # 연보라
        self.lbl_actual_line_disp = info_label(""); self.lbl_actual_line_disp.setAlignment(Qt.AlignCenter)
        row.addLayout(_col(self.btn_actual_line, self.lbl_actual_line_disp), 1)

        # ── Exh Size (국내 입고검수확인서!D27) ───
        self.btn_exh_size = QPushButton("Exh Size"); self.btn_exh_size.setMinimumHeight(30)
        self.btn_exh_size.clicked.connect(self._change_exh_size)
        tint_button(self.btn_exh_size, "#B2DFDB")   # 연청록
        self.lbl_exh_size_disp = info_label(""); self.lbl_exh_size_disp.setAlignment(Qt.AlignCenter)
        row.addLayout(_col(self.btn_exh_size, self.lbl_exh_size_disp), 1)

        # ── 통신모듈 (국내 입고검수확인서!D35) ───
        self.btn_comm_module = QPushButton("통신모듈"); self.btn_comm_module.setMinimumHeight(30)
        self.btn_comm_module.setToolTip("국내 견적서의 입고검수확인서에 적습니다. 고르지 않으면 지금처럼 자동으로 채워집니다.")
        self.btn_comm_module.clicked.connect(self._change_comm_module)
        tint_button(self.btn_comm_module, "#F0F4C3")   # 연라임
        self.lbl_comm_module_disp = info_label(""); self.lbl_comm_module_disp.setAlignment(Qt.AlignCenter)
        row.addLayout(_col(self.btn_comm_module, self.lbl_comm_module_disp), 1)

        frame.layout().addLayout(row)
        self._refresh_options_display()
        return frame

    def _change_equip_qty(self) -> None:
        n, ok = QInputDialog.getInt(
            self, "설비수량 변경", "설비수량:",
            self.state.equip_qty, 0, 999999,
        )
        if ok:
            self.state.equip_qty = n
            self._log(f"설비수량: {n}")
            self._refresh_options_display()

    def _change_actual_line(self) -> None:
        text, ok = QInputDialog.getText(
            self, "실반입라인 변경", "실반입라인:",
            text=self.state.actual_line,
        )
        if ok:
            self.state.actual_line = text.strip()
            self._log(f"실반입라인: {self.state.actual_line or '-'}")
            self._refresh_options_display()

    def _change_exh_size(self) -> None:
        n, ok = QInputDialog.getInt(
            self, "Exh Size 변경", "Exh Size:",
            self.state.exh_size, 0, 999999,
        )
        if ok:
            self.state.exh_size = n
            self._log(f"Exh Size: {n}")
            self._refresh_options_display()

    def _change_comm_module(self) -> None:
        """통신모듈: D/A · LEP · IMS 중 여러 개를 체크로 고른다. 아무것도 안 고르면 미기입."""
        dlg = QDialog(self)
        dlg.setWindowTitle("통신모듈")
        dlg.setFixedWidth(280)
        v = QVBoxLayout(dlg); v.setSpacing(8)
        v.addWidget(QLabel("입고검수확인서에 적을 통신모듈을 고르세요.\n(국내 견적서만 · 안 고르면 지금처럼 자동)"))
        checks = {}
        for name in COMM_MODULES:
            chk = QCheckBox(name)
            chk.setChecked(name in self.state.comm_modules)
            v.addWidget(chk)
            checks[name] = chk
        preview = QLabel(); preview.setStyleSheet("color: #555; font-size: 11px;")

        def _update():
            text = comm_module_text([n for n, c in checks.items() if c.isChecked()])
            preview.setText(f"적힐 값: {text}" if text else "적힐 값: (자동)")
        for c in checks.values():
            c.toggled.connect(_update)
        _update()
        v.addWidget(preview)
        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        v.addWidget(btns)
        self._comm_dialog = dlg                     # 테스트에서 고르기 위해 잡아 둔다
        if dlg.exec() == QDialog.Accepted:
            self.state.comm_modules = [n for n in COMM_MODULES if checks[n].isChecked()]
            self._log(f"통신모듈: {comm_module_text(self.state.comm_modules) or '자동'}")
            self._refresh_options_display()

    def _refresh_options_display(self) -> None:
        """옵션 패널 2번째 줄(현재 상태 표기)을 state 값에 맞춰 갱신한다."""
        self.lbl_warranty_disp.setText(f"{self.state.warranty_years} Year after delivery")
        self.lbl_investor_disp.setText(self.state.investor_name or "-")
        self.lbl_equip_qty_disp.setText(str(self.state.equip_qty) if self.state.equip_qty else "-")
        self.lbl_actual_line_disp.setText(self.state.actual_line or "-")
        self.lbl_exh_size_disp.setText(str(self.state.exh_size) if self.state.exh_size else "-")
        self.lbl_comm_module_disp.setText(comm_module_text(self.state.comm_modules) or "-")
        if hasattr(self, "_review_timer"):
            self._schedule_review()                 # 설비수량·실반입라인 미입력 점검을 바로 갱신

        applied = bool(self.state.pump_credit or self.state.rack_credit)
        if applied:
            parts = []
            if self.state.pump_credit:
                parts.append(f"Pump {fmt_krw(self.state.pump_credit)}")
            if self.state.rack_credit:
                parts.append(f"Rack {fmt_krw(self.state.rack_credit)}")
            self.lbl_credit_status.setText("✓ Credit 적용됨\n" + " / ".join(parts))
            self.lbl_credit_status.setStyleSheet(
                "background:#E8F5E9; border:1px solid #A5D6A7; border-radius:4px; padding:2px;")
        else:
            self.lbl_credit_status.setText("Credit 미적용")
            self.lbl_credit_status.setStyleSheet(
                "background:#F5F5F5; border:1px solid #DDD; border-radius:4px; padding:2px;")
        self._refresh_opt_summary()

    def _build_quote_info_panel(self) -> QFrame:
        """가운데 맨 위 한 줄: 고른 의뢰의 정보 + 지금 옵션 요약(누르면 옵션 탭)."""
        frame = QFrame(); frame.setFrameShape(QFrame.Box); frame.setLineWidth(2)
        h = QHBoxLayout(frame); h.setContentsMargins(10, 4, 10, 4); h.setSpacing(14)
        self.lbl_pr = info_label("PR: -"); self.lbl_item = info_label("항번: -")
        self.lbl_line = info_label("라인공정: -"); self.lbl_investor = info_label("투자자: -")
        self.lbl_more = info_label("")
        for lbl in (self.lbl_pr, self.lbl_item, self.lbl_line, self.lbl_investor, self.lbl_more):
            lbl.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
            h.addWidget(lbl)
        h.addStretch(1)
        self.btn_opt_summary = QPushButton("옵션")
        self.btn_opt_summary.setFixedHeight(28)
        self.btn_opt_summary.setToolTip("지금 적용된 옵션입니다. 누르면 옵션 탭이 열립니다.")
        self.btn_opt_summary.setStyleSheet(
            "QPushButton { background: #F0F1F4; border: 1px solid #C3C9D4; border-radius: 14px; padding: 0 12px; }"
            "QPushButton:hover { border-color: #1F3864; }")
        self.btn_opt_summary.clicked.connect(lambda: self.side_tabs.setCurrentIndex(1))
        h.addWidget(self.btn_opt_summary)
        return frame

    def _refresh_opt_summary(self) -> None:
        if not hasattr(self, "btn_opt_summary"):
            return
        st = self.state
        credit = "Credit 적용" if (st.pump_credit or st.rack_credit) else "Credit 미적용"
        self.btn_opt_summary.setText(
            f"{st.quote_type or '국내'}  ·  {credit}  ·  보증 {st.warranty_years}년  ·  "
            f"{st.investor_name or '-'}   ▸ 옵션")

    def _style_req_table(self) -> None:
        self.req_table.setAlternatingRowColors(False)
        # item background 는 지정하지 않아야 _mark_req_done 의 setBackground 가 반영된다
        self.req_table.setStyleSheet(
            "QTableWidget{background:transparent;border:none;}"
            "QTableWidget::item:selected{color:black;background:rgba(180,200,230,140);}")

    # ══════════════════════════════════════════
    # STEP1
    # ══════════════════════════════════════════

    def _load_template(self) -> None:
        start = app_settings.get_pc_path(app_settings.Key.TEMPLATE_PATH) or ""
        path, _ = QFileDialog.getOpenFileName(
            self, "통합양식 선택", start, "Excel Files (*.xlsx)")
        if not path:
            return
        self._start_template_load(path)

    def _start_template_load(self, path: str, silent: bool = False) -> None:
        """통합양식을 백그라운드로 읽는다. silent=True 면 자동 복원 경로."""
        if self._tpl_thread and self._tpl_thread.isRunning():
            return
        self._notices = []          # 양식 알림은 양식을 새로 읽을 때마다 다시 모은다
        # 시트명 사전 검증 (빠름 — 메타만 읽음)
        try:
            from openpyxl import load_workbook
            wb_meta = load_workbook(path, read_only=True, data_only=False)
            cfg = quote_config.from_workbook(wb_meta)
            sheetnames = list(wb_meta.sheetnames)
            wb_meta.close()
            missing = [n for n in cfg.required_sheets if n not in sheetnames]
            # 설정 시트의 잘못된 값, 없는 시트 등 — 생성 도중이 아니라 지금 알려준다
            for w in cfg.check(sheetnames):
                self._log(f"[설정 확인] {w}")
            for w in review_rules.load(path).problems:
                self._log(f"[설정 확인] {w}")
            if cfg.overridden:
                self._log(f"양식의 '{quote_config.SETTINGS_SHEET}' 시트에서 설정 {len(cfg.overridden)}개를 읽었습니다")
        except Exception as e:
            if not silent:
                QMessageBox.critical(self, "오류", f"파일을 열 수 없습니다.\n{e}")
            else:
                self._log(f"통합양식 자동 로드 실패: {e}")
            return
        if missing:
            if not silent:
                QMessageBox.warning(self, "통합양식 오류",
                                    "필수 시트 없음:\n" + "\n".join(missing))
            else:
                self._log("통합양식 자동 로드 실패: 필수 시트 없음")
            return

        # 통합양식 사전 점검 — 생성물에서 조용히 어긋나는 것을 미리 알린다
        try:
            import excel_io
            losses = excel_io.inspect_template_losses(path)
            price_gaps = excel_io.check_pump_price_consistency(path)
        except Exception:
            losses, price_gaps = [], []

        for w in losses:
            self._log(f"[통합양식 경고] {w}")
        for w in price_gaps:
            self._log(f"[단가 불일치] {w}")

        if (losses or price_gaps) and not silent:
            msg = ""
            if losses:
                msg += ("생성된 견적서에서 사라지는 요소:\n"
                        + "\n".join(f"  • {w}" for w in losses)
                        + "\n\n엑셀 라이브러리(openpyxl)가 보존하지 못하는 형식입니다.\n"
                          "벡터 이미지는 엑셀에서 PNG 그림으로 교체하면 해결됩니다.\n")
            if price_gaps:
                if msg:
                    msg += "\n" + "─" * 40 + "\n\n"
                msg += ("PUMP 단가가 사양서와 앱에서 다릅니다:\n"
                        + "\n".join(f"  • {w}" for w in price_gaps)
                        + "\n\n해당 Q-Code 로 견적을 만들면 인쇄되는 사양서 금액과\n"
                          "갑지 금액이 서로 달라집니다. 통합양식의 품목/Pump 단가표를\n"
                          "확인해 주세요.\n")
            msg += "\n생성은 그대로 진행됩니다."
            QMessageBox.warning(self, "통합양식 주의", msg)

        self.btn_step1.setEnabled(False)
        self.btn_step1.setText("로딩 중…")
        self._tpl_thread = _TemplateLoaderThread(path, self)
        self._tpl_thread.done.connect(
            lambda result: self._on_template_loaded(path, result, silent))
        self._tpl_thread.start()

    def _on_template_loaded(self, path: str, result, silent: bool = False) -> None:
        self.btn_step1.setEnabled(True)
        self.btn_step1.setText("통합양식 LOAD")
        if isinstance(result, Exception):
            logger.error("통합양식 파싱 오류", exc_info=result)
            if silent:
                self._log(f"통합양식 자동 로드 실패: {result}")
            else:
                QMessageBox.critical(self, "파싱 오류", str(result))
            return
        rows, by_class, price_by_spec, order, cmap = result
        self.state.template_path = path
        self.state.items_rows = rows
        self.state.items_by_class = by_class
        self.state.price_by_spec = price_by_spec
        self.state.code_map = cmap
        self._spec_order = order
        self._class_of = {r["B"]: r["A"] for r in rows if r["B"] and r["A"]}
        _prices: Dict[str, set] = {}
        for r in rows:
            if r["B"]:
                _prices.setdefault(r["B"], set()).add(r["C"])
        self._dup_price_specs = {sp for sp, ps in _prices.items() if len(ps) > 1}
        self._schedule_review()
        self._apply_filter()
        self.btn_step2.setEnabled(True)
        self._step3_frame.setEnabled(True)
        self._refresh_5d_completer()
        app_settings.set_pc_str(app_settings.Key.TEMPLATE_PATH, path)
        self._log(f"통합양식 LOAD 완료: {os.path.basename(path)}  (품목 {len(rows)}건, 코드매핑 키 {len(cmap)}개)")
        if not silent:
            QMessageBox.information(self, "완료", "통합양식 LOAD 완료")

    # ══════════════════════════════════════════
    # STEP2
    # ══════════════════════════════════════════

    def _load_request(self) -> None:
        if not self.state.template_path:
            QMessageBox.warning(self, "순서 오류", "통합양식을 먼저 LOAD 하세요."); return
        if self._req_thread and self._req_thread.isRunning():
            return
        start = os.path.dirname(
            app_settings.get_path(app_settings.Key.REQUEST_PATH)) or ""
        path, _ = QFileDialog.getOpenFileName(
            self, "의뢰파일 선택", start, "Excel Files (*.xlsx)")
        if not path: return
        self._req_thread = _RequestLoaderThread(path, self, self.state.template_path)
        self._req_thread.done.connect(lambda result: self._on_request_loaded(path, result))
        self._req_thread.start()

    def _on_request_loaded(self, path: str, result) -> None:
        if isinstance(result, Exception):
            logger.error("의뢰파일 파싱 오류", exc_info=result)
            QMessageBox.critical(self, "오류", f"파일을 읽을 수 없습니다.\n{result}"); return
        sheet_name, rows = result
        if not rows:
            QMessageBox.warning(self, "의뢰파일", "읽을 데이터가 없습니다."); return
        self.state.request_path = path; self.state.request_sheet_name = sheet_name
        app_settings.set_str(app_settings.Key.REQUEST_PATH, path)
        self.state.request_rows = rows
        self._fill_req_table(rows); self._step3_frame.setEnabled(True)
        self._log(f"의뢰파일 LOAD 완료: {os.path.basename(path)}  ({len(rows)}건, 시트={sheet_name})")
        QMessageBox.information(self, "완료", "의뢰파일 LOAD 완료")

    # ── 묶음: Q-Code·세부공정·5D·Maker·설비가 모두 같은 의뢰행 ──
    @classmethod
    def _req_group_key(cls, rd: Dict[str, Any]) -> Optional[tuple]:
        """묶음 기준값. 앞뒤 공백·대소문자는 무시하고, 하나라도 비어 있으면 묶지 않는다(None)."""
        vals = tuple(s(rd.get(col)).strip().casefold() for col, _name in cls._GROUP_FIELDS)
        return vals if all(vals) else None

    @staticmethod
    def _group_label(n: int) -> str:
        """0 → A, 25 → Z, 26 → AA …"""
        label, n = "", n + 1
        while n:
            n, r = divmod(n - 1, 26)
            label = chr(65 + r) + label
        return label

    def _compute_req_groups(self) -> None:
        members: Dict[tuple, List[int]] = {}
        for i, rd in enumerate(self._req_rows):
            key = self._req_group_key(rd)
            if key:
                members.setdefault(key, []).append(i)
        self._req_groups = [idxs for idxs in members.values() if len(idxs) >= 2]   # 처음 나온 순서
        self._req_group_of = {i: g for g, idxs in enumerate(self._req_groups) for i in idxs}

    def _req_display_order(self) -> List[int]:
        """표에 보일 의뢰행 순서. 묶음 탭이면 묶음을 그 첫 행 자리에 모으고, 나머지는 제자리."""
        n = len(self._req_rows)
        if not self._req_grouped_view:
            return list(range(n))
        out: List[int] = []
        seen: set = set()
        for i in range(n):
            if i in seen:
                continue
            g = self._req_group_of.get(i)
            idxs = self._req_groups[g] if g is not None else [i]
            out += idxs
            seen.update(idxs)
        return out

    def _rd_of_table_row(self, row: int) -> int:
        return self._req_order[row] if 0 <= row < len(self._req_order) else -1

    def _table_row_of(self, idx: int) -> int:
        return self._req_row_of.get(idx, -1)

    def _group_tooltip(self, g: int) -> str:
        idxs = self._req_groups[g]
        rd = self._req_rows[idxs[0]]
        names = ", ".join(self._req_row_name(i) for i in idxs)
        lines = [f"묶음 {self._group_label(g)} · {len(idxs)}건: {names}"]
        lines += [f"{name}: {s(rd.get(col))}" for col, name in self._GROUP_FIELDS]
        qty = {i: to_float(self._req_rows[i].get("H")) for i in idxs}
        if len(set(qty.values())) > 1:
            lines.append("⚠ 수량이 다른 행: " + ", ".join(
                f"{self._req_row_name(i)}({fmt_qty(q)}CH)" for i, q in qty.items()))
        lines.append("누르면 묶음 전체를 체크하거나 풉니다")
        return "\n".join(lines)

    def _req_row_name(self, idx: int) -> str:
        rd = self._req_rows[idx] if 0 <= idx < len(self._req_rows) else {}
        return s(rd.get("Z")) or f"{idx + 1}번째 행"

    def _on_req_tab_changed(self, tab: int) -> None:
        self._req_grouped_view = tab == 1
        self._render_req_rows(keep=True)

    def _on_req_cell_clicked(self, row: int, col: int) -> None:
        """묶음 칸을 누르면 그 묶음을 한 번에 체크(모두 체크돼 있으면 해제)."""
        if col != self._REQ_COL_GROUP:
            return
        g = self._req_group_of.get(self._rd_of_table_row(row))
        if g is None:
            return
        idxs = self._req_groups[g]
        on = not all(self._is_req_checked(i) for i in idxs)
        for i in idxs:
            self._set_req_checked(i, on)

    def _fill_req_table(self, rows: List[Dict[str, Any]]) -> None:
        self._done_req_indices = set()   # 새 의뢰파일 로드 시 완료 이력 초기화
        self._req_of_path = {}
        self._items_from_row = None
        self._req_rows = list(rows)
        self._compute_req_groups()
        n_groups = len(self._req_groups)
        self.req_tabs.setTabText(1, f"묶음 ({n_groups})")
        self.req_tabs.setTabEnabled(1, n_groups > 0)
        if not n_groups and self.req_tabs.currentIndex() == 1:
            self.req_tabs.setCurrentIndex(0)            # → _render_req_rows 가 한 번 돈다
        self._render_req_rows(keep=False)

    def _render_req_rows(self, keep: bool) -> None:
        """표를 지금 탭의 순서로 다시 그린다. keep=True 면 체크·고른 행을 그대로 옮긴다."""
        checked = set(self._checked_req_rows()) if keep else set()
        cur = self._rd_of_table_row(self.req_table.currentRow()) if keep else -1
        self._req_order = self._req_display_order()
        self._req_row_of = {idx: r for r, idx in enumerate(self._req_order)}
        self.req_table.setRowCount(0)
        self.chk_req_all.blockSignals(True); self.chk_req_all.setCheckState(Qt.Unchecked); self.chk_req_all.blockSignals(False)
        prev_group: Optional[int] = None
        for i, idx in enumerate(self._req_order):
            rd = self._req_rows[idx]
            self.req_table.insertRow(i)
            host = centered_checkbox(lambda _s: self._on_req_check())
            self.req_table.setCellWidget(i, 0, host)
            if idx in checked:
                cb = get_checkbox_from_cell(host)
                cb.blockSignals(True); cb.setChecked(True); cb.blockSignals(False)
            invest_info = parse_invest_info(rd.get("G"))
            h_val = rd.get("H")
            qty_str = fmt_qty(to_float(h_val)) if h_val is not None else ""
            # 목록에는 호기·수량만 보이므로 나머지는 행 툴팁으로 전부 보여준다
            tooltip = "\n".join(f"{name}: {val or '-'}" for name, val in [
                ("설비호기", s(rd.get("Z"))), ("투자정보", invest_info), ("수량", qty_str),
                ("Rack", s(rd.get("R"))), ("Maker", s(rd.get("X"))), ("설비", s(rd.get("Y"))),
                ("5D", s(rd.get("V"))), ("Q-Code", s(rd.get("F"))), ("세부공정", s(rd.get("N"))),
                ("PR", s(rd.get("D"))), ("항번", s(rd.get("E"))),
                ("라인", s(rd.get("K"))), ("의뢰자", s(rd.get("J"))),
            ])
            g = self._req_group_of.get(idx)
            for col, val in [
                (1, s(rd.get("Z"))),
                (2, invest_info),
                (3, qty_str),
                (4, s(rd.get("R"))),   # Rack (R열=col18)
                (5, s(rd.get("X"))),   # Maker (X열=col24)
                (6, s(rd.get("Y"))),   # 설비 (Y열=col25)
                (7, s(rd.get("V"))),   # 5D (V열=col22)
            ]:
                it = QTableWidgetItem(val)
                it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                it.setToolTip(tooltip)
                self.req_table.setItem(i, col, it)
            gi = QTableWidgetItem(self._group_label(g) if g is not None else "")
            gi.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            gi.setTextAlignment(Qt.AlignCenter)
            if g is not None:
                gi.setData(_ReqRowDelegate.GROUP_COLOR_ROLE, self._GROUP_COLORS[g % len(self._GROUP_COLORS)])
                gi.setToolTip(self._group_tooltip(g))
                f = gi.font(); f.setBold(True); gi.setFont(f)
            else:
                gi.setToolTip(tooltip)
            self.req_table.setItem(i, self._REQ_COL_GROUP, gi)
            # 묶음 탭: 묶음이 시작·끝나는 곳에 구분선
            if self._req_grouped_view and i > 0 and (g is not None or prev_group is not None) and g != prev_group:
                for col in range(1, self.req_table.columnCount()):
                    cell = self.req_table.item(i, col)
                    if cell:
                        cell.setData(_ReqRowDelegate.GROUP_START_ROLE, True)
            prev_group = g
            if idx in self._done_req_indices:
                self._mark_req_done(idx)
        self.req_table.setColumnWidth(0, 36)
        self.req_table.setColumnWidth(3, 48)
        if cur >= 0 and cur in self._req_row_of:
            self.req_table.setCurrentCell(self._req_row_of[cur], 1)
        self._style_req_table()
        self._on_req_check()                 # 전체선택 표시·요약·점검을 새 표에 맞춘다

    def _is_req_checked(self, idx: int) -> bool:
        """의뢰행 idx 가 체크돼 있는가 (표의 줄 번호가 아니라 의뢰행 번호)."""
        cb = get_checkbox_from_cell(self.req_table.cellWidget(self._table_row_of(idx), 0))
        return bool(cb and cb.isChecked())

    def _checked_req_rows(self) -> List[int]:
        """체크한 의뢰행 번호들 — 의뢰파일 순서. 묶음 탭에서 줄 순서가 바뀌어도 같다."""
        return [i for i in range(len(self._req_order)) if self._is_req_checked(i)]

    def _on_req_check(self) -> None:
        n = sum(1 for r in range(self.req_table.rowCount()) if self._is_req_checked(r))
        total = self.req_table.rowCount()
        self.chk_req_all.blockSignals(True)
        if   n == 0:     self.chk_req_all.setCheckState(Qt.Unchecked)
        elif n == total: self.chk_req_all.setCheckState(Qt.Checked)
        else:            self.chk_req_all.setCheckState(Qt.PartiallyChecked)
        self.chk_req_all.blockSignals(False); self._update_quote_info()
        self._schedule_review()             # 일괄 생성 Q-Code·수량 점검

    def _set_req_checked(self, idx: int, on: bool) -> None:
        cb = get_checkbox_from_cell(self.req_table.cellWidget(self._table_row_of(idx), 0))
        if cb and cb.isChecked() != on:
            cb.setChecked(on)

    def _on_req_select_all(self, checked: bool) -> None:
        for r in range(self.req_table.rowCount()):
            cb = get_checkbox_from_cell(self.req_table.cellWidget(r, 0))
            if cb: cb.blockSignals(True); cb.setChecked(checked); cb.blockSignals(False)
        self._on_req_check()

    def _update_quote_info(self) -> None:
        checked = self._target_req_rows()               # 체크 → 클릭 → 첫 행 (생성 대상과 같다)
        if not checked or not self.state.request_rows:
            self.lbl_pr.setText("PR: -"); self.lbl_item.setText("항번: -")
            self.lbl_line.setText("라인공정: -"); self.lbl_investor.setText("투자자: -")
            self.lbl_more.setText(""); return
        first = self.state.request_rows[checked[0]]
        self.lbl_pr.setText(f"PR: {s(first.get('D')) or '-'}")
        self.lbl_item.setText(f"항번: {s(first.get('E')) or '-'}")
        self.lbl_line.setText(f"라인공정: {s(first.get('K')) or '-'}")
        self.lbl_investor.setText(f"투자자: {s(first.get('J')) or '-'}")
        self.lbl_more.setText(f"외 {len(checked)-1}건" if len(checked) > 1 else "")

    def _on_req_double_click(self, table_row: int, col: int) -> None:
        if col == self._REQ_COL_GROUP:
            return                      # 묶음 칸은 누르면 체크 — 두 번 눌러도 품목을 불러오지 않는다
        row = self._rd_of_table_row(table_row)
        if not (0 <= row < len(self.state.request_rows)): return
        rd = self.state.request_rows[row]
        self._items_from_row = row

        def _match(text: str, choices: List[str]) -> Optional[str]:
            t = normalize_token(text)
            if not t: return None
            for c in sorted((x for x in choices if x), key=len, reverse=True):
                if normalize_token(c) in t: return c
            return None

        p = _match(s(rd.get("K")), PROCESS_CHOICES)
        if p:
            idx = self.cb_process.findText(p)
            if idx >= 0: self.cb_process.setCurrentIndex(idx)
        v = _match(s(rd.get("X")), VENDOR_CHOICES)
        if v:
            idx = self.cb_vendor.findText(v)
            if idx >= 0: self.cb_vendor.setCurrentIndex(idx)
        vcode = s(rd.get("V"))
        if vcode: self.ed_code.setText(vcode)

        f_class = s(rd.get("F")); qty = to_float(rd.get("H"))
        if f_class:
            matches = self.state.items_by_class.get(f_class, [])
            added, skipped = 0, 0
            for row_data in matches:
                spec = s(row_data.get("B")); price = float(row_data.get("C", 0))
                if not spec:
                    continue
                # _add_row 는 "같은 spec 이면 수량 누적"이 기본 동작이다(STEP5에서
                # 사용자가 수동으로 수량을 늘릴 때 쓰라고 만든 기능). 그런데 이
                # 더블클릭 자동 추가는 같은 의뢰행을 두 번 클릭하거나, 같은
                # Q-Code(=같은 PUMP 모델)를 쓰는 다른 의뢰행을 확인차 또 클릭해도
                # 그대로 호출되므로, 누적을 그대로 적용하면 PUMP 수량이 조용히
                # 배가되어 실제로 견적금액이 2배로 나간 사고가 있었다. 자동
                # 추가는 이미 있는 spec 이면 새로 더하지 않고 건너뛴다.
                if self._has_spec(spec):
                    skipped += 1
                    continue
                self._add_row("PUMP", spec, qty, price)
                added += 1
            if added:
                self._log(f"PUMP 자동: 분류={f_class}, {added}개, 수량={fmt_qty(qty)}")
                self._sync_step4_highlight()
            if skipped:
                self._log(f"PUMP 자동 건너뜀: 분류={f_class}, 이미 담긴 품목 {skipped}개 "
                           f"— 같은 항목을 두 번 담지 않도록 수량 누적을 막았습니다")
        self._log(f"더블클릭 → 공정={self.cb_process.currentText()} / 설비사={self.cb_vendor.currentText()} / 5D={self.ed_code.text()}")
        self._offer_group_check(row)

    def _offer_group_check(self, idx: int) -> None:
        """품목을 불러온 행이 묶음에 속하면, 같은 묶음도 체크할지 묻는다(일괄 생성 준비)."""
        g = self._req_group_of.get(idx)
        if g is None:
            return
        idxs = self._req_groups[g]
        if all(self._is_req_checked(i) for i in idxs):
            return
        others = [i for i in idxs if i != idx]
        names = ", ".join(self._req_row_name(i) for i in others)
        if QMessageBox.question(
                self, "같은 묶음",
                f"{self._req_row_name(idx)}와(과) 같은 묶음 {self._group_label(g)}의 {len(others)}건"
                f"({names})도 체크할까요?\n체크하면 담은 품목으로 한 번에 만들 수 있습니다."
        ) == QMessageBox.Yes:
            for i in idxs:
                self._set_req_checked(i, True)

    # ══════════════════════════════════════════
    # STEP3
    # ══════════════════════════════════════════

    def _on_step3_changed(self) -> None:
        self.state.process = s(self.cb_process.currentText()) or None
        self.state.vendor  = s(self.cb_vendor.currentText())  or None
        self.state.code_5d = s(self.ed_code.text())           or None
        ready = bool(self.state.process and self.state.vendor and self.state.code_5d)
        self.btn_apply_map.setEnabled(ready and bool(self.state.code_map))
        self._schedule_review()

    def _refresh_5d_completer(self) -> None:
        """5D 자동완성 후보 = 지금 고른 공정·설비사로 코드매핑에 등록된 5D."""
        proc = s(self.cb_process.currentText())
        vendor = s(self.cb_vendor.currentText())
        codes = sorted({k[2] for k in (self.state.code_map or {})
                        if k[0] == proc and k[1] == vendor}, key=str.lower)
        self._5d_model.setStringList(codes)

    def _apply_code_map(self) -> None:
        key = (self.state.process, self.state.vendor, self.state.code_5d)
        entries = self.state.code_map.get(key)
        if not entries:
            near = sum(1 for k in self.state.code_map if k[:2] == key[:2])
            QMessageBox.warning(self, "코드매핑 없음", f"키: {key}\n동일 공정/설비사 키 수: {near}"); return
        missing = []
        for acc, qty in entries:
            if acc not in self.state.price_by_spec:
                missing.append(acc)
            price = float(self.state.price_by_spec.get(acc, 0))
            self._add_row("RACK", acc, qty, price)
        self._log(f"코드매핑 적용 {key} → {len(entries)}개"); self._sync_step4_highlight()
        if missing:
            # 품목 시트에 없는 이름은 단가를 찾지 못해 0원으로 담긴다.
            # 모르고 지나가면 그 품목이 빠진 금액으로 견적이 나간다.
            self._log(f"코드매핑 품목 중 품목 시트에 없는 것 {len(missing)}개 → 단가 0원: "
                      + ", ".join(missing))
            QMessageBox.warning(
                self, "단가 확인 필요",
                "아래 품목은 품목 시트에 없어 단가 0원으로 담겼습니다.\n"
                "단가를 직접 입력하거나 품목 시트/코드매핑의 이름을 맞춰주세요.\n\n"
                + "\n".join(missing))

    def _gen_5d_object(self) -> None:
        """현재 STEP5의 RACK 품목/수량을 공정·설비사·5D 키로 코드매핑 시트에 저장한다."""
        if not self.state.template_path:
            QMessageBox.warning(self, "오류", "통합양식을 먼저 LOAD 하세요."); return
        process, vendor = self.state.process, self.state.vendor
        if not process or not vendor:
            QMessageBox.warning(self, "오류", "조건 줄에서 공정/설비사를 먼저 선택하세요."); return

        # 코드매핑은 STEP5(RACK)에만 적용되는 개념이라 RACK 품목만 대상으로 한다.
        # (코드매핑 적용 버튼도 항상 RACK으로만 STEP5에 되돌려 넣는다.)
        rack_items = [
            (it["spec"], it["qty"]) for it in self._snapshot_items()
            if it["role"] == "ITEM" and it["cat"] == "RACK" and it["spec"] and it["qty"]
        ]
        if not rack_items:
            QMessageBox.warning(
                self, "오류",
                "견적 품목에 RACK 품목이 없습니다. (코드매핑은 RACK 품목/수량만 저장됩니다)")
            return

        code5d, ok = QInputDialog.getText(
            self, "5D Object 생성", "5D를 입력하세요:", text=self.state.code_5d or "")
        if not ok:
            return
        code5d = code5d.strip()
        if not code5d:
            QMessageBox.warning(self, "오류", "5D 값을 입력하세요."); return

        try:
            import excel_io
            added, skipped = excel_io.append_code_map_rows(
                self.state.template_path, process, vendor, code5d, rack_items)
        except Exception as e:
            logger.error("5D Object 생성 실패", exc_info=e)
            tb = traceback.format_exc()
            user_msg, hint = _friendly_error_msg(e)
            _ScrollableErrorDialog(self, tb, user_msg=user_msg, hint=hint).exec()
            return

        if not added:
            QMessageBox.warning(
                self, "중복된 값",
                f"이미 완전히 동일한 코드매핑이 있어 저장하지 않았습니다.\n"
                f"공정/설비사/5D: {process}/{vendor}/{code5d}  (품목 {len(skipped)}건 모두 중복)")
            return

        key = (process, vendor, code5d)
        self.state.code_map.setdefault(key, []).extend(added)
        self._refresh_5d_completer()
        # STEP3의 5D 입력칸을 방금 만든 값으로 맞춰, "코드매핑 적용" 버튼으로
        # 바로 이어서 쓸 수 있게 한다 (_on_step3_changed 가 활성화 여부도 갱신).
        self.ed_code.setText(code5d)

        msg = f"코드매핑에 {len(added)}건을 추가했습니다."
        if skipped:
            msg += f" (중복 {len(skipped)}건은 건너뜀)"
        QMessageBox.information(self, "완료", msg)
        self._log(f"5D Object 생성 {key} → {len(added)}건 추가"
                   + (f", 중복 {len(skipped)}건 제외" if skipped else ""))

    # ══════════════════════════════════════════
    # STEP4
    # ══════════════════════════════════════════

    def _apply_filter(self) -> None:
        self._filter_timer.start(200)

    def _do_filter(self) -> None:
        key = s(self.ed_filter.text()).lower()
        self._filtered_items = [
            (s(r.get("B")), float(r.get("C", 0)))
            for r in self.state.items_rows
            if s(r.get("B")) and key in s(r.get("B")).lower()
        ]
        self._render_items_table(scroll_top=False)

    def _render_items_table(self, scroll_top: bool = True) -> None:
        """Step5Manager 추상 메서드 구현: STEP4 테이블 재렌더링."""
        highlighted = self._step4_highlight

        def order(spec: str) -> int:
            return self._spec_order.get(spec, 10**9)

        sorted_rows = sorted(
            self._filtered_items,
            key=lambda x: (0 if x[0] in highlighted else 1, order(x[0])))

        self.items_table.blockSignals(True)
        self.items_table.setRowCount(len(sorted_rows))
        for i, (spec, price) in enumerate(sorted_rows):
            for col, val in [(0, spec), (1, fmt_krw(price))]:
                it = QTableWidgetItem(val); it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                if spec in highlighted: it.setBackground(QBrush(QColor(220, 220, 220)))
                self.items_table.setItem(i, col, it)
        self.items_table.blockSignals(False)
        self.items_table.setColumnWidth(1, 80)
        if scroll_top: self.items_table.scrollToTop()

    def _on_item_double_click(self, row: int, _col: int) -> None:
        spec_it  = self.items_table.item(row, 0); price_it = self.items_table.item(row, 1)
        if not spec_it: return
        self._ask_qty_add(spec_it.text().strip(), to_float(price_it.text() if price_it else "0"))

    def _on_drop_to_step5(self, spec: str, price: float) -> None:
        self._ask_qty_add(spec, price)

    def _ask_qty_add(self, spec: str, unit_price: float) -> None:
        qty, ok = QInputDialog.getDouble(self, "수량 입력", f"수량 ({spec})", 1.0, 0, 1_000_000, 3)
        if ok: self._add_row("RACK", spec, qty, unit_price); self._sync_step4_highlight()

    # ══════════════════════════════════════════
    # STEP5 이벤트
    # ══════════════════════════════════════════

    def _on_step5_double_click(self, row: int, col: int) -> None:
        if self._is_total(row) or self._is_credit(row): return
        if col == 1:
            it = self.step5_table.item(row, 1)
            if it:
                it.setText("RACK" if it.text().strip() == "PUMP" else "PUMP")
                self._sort_step5_items()
                self._recalc_totals(); self._sync_step4_highlight(scroll_top=False)
        elif col == 3:
            cur = self._get_float(row, 3)
            val, ok = QInputDialog.getDouble(self, "수량 수정", "수량:", cur, 0, 1_000_000, 3)
            if ok: self._set_qty(row, val); self._recalc_row(row); self._recalc_totals(); self._sync_step4_highlight()

    def _delete_checked_rows(self) -> None:
        to_del = [
            r for r in range(self.step5_table.rowCount() - 1)
            if not self._is_total(r) and not self._is_credit(r)
            and isinstance(self.step5_table.cellWidget(r, 0), QCheckBox)
            and self.step5_table.cellWidget(r, 0).isChecked()
        ]
        if not to_del:
            sel = self.step5_table.selectionModel().selectedRows()
            if sel:
                r = sel[0].row()
                if not self._is_total(r) and not self._is_credit(r): to_del = [r]
        if not to_del: return
        reply = QMessageBox.question(self, "삭제 확인", f"{len(to_del)}개 품목을 삭제할까요?",
                                     QMessageBox.Yes | QMessageBox.No)
        if reply != QMessageBox.Yes: return
        for r in sorted(to_del, reverse=True): self.step5_table.removeRow(r)
        self._ensure_total(); self._refresh_credits(); self._sort_step5_items(); self._recalc_totals()
        self.chk_step5_all.blockSignals(True); self.chk_step5_all.setCheckState(Qt.Unchecked); self.chk_step5_all.blockSignals(False)
        self._sync_step4_highlight()

    # ══════════════════════════════════════════
    # 옵션
    # ══════════════════════════════════════════

    def _on_qt_checked(self, selected: str, checked: bool) -> None:
        chk_map = {"국내": self.chk_qt_kr, "중국": self.chk_qt_cn, "미국": self.chk_qt_us}
        if not checked:
            # 이미 선택된 항목 재클릭 → 체크 복원 후 옵션창
            chk = chk_map[selected]; chk.blockSignals(True); chk.setChecked(True); chk.blockSignals(False)
            if selected in ("중국", "미국"):
                self._open_options(focus={"중국": "cn", "미국": "us"}[selected])
            return
        for name, chk in chk_map.items():
            chk.blockSignals(True); chk.setChecked(name == selected); chk.blockSignals(False)
        self.state.quote_type = selected; self._log(f"견적서 타입 = {selected}")
        self._schedule_review()
        if selected in ("중국", "미국"): self._open_options(focus={"중국": "cn", "미국": "us"}[selected])

    def _open_options(self, focus: str = "credit") -> None:
        if focus == "cn":
            dlg = ChinaOptionsDialog(self, self.state)
            dlg.on_cover = self._generate_cn_cover
        elif focus == "us":
            dlg = USOptionsDialog(self, self.state)
        else:
            return
        if dlg.exec() == QDialog.Accepted:
            dlg.apply(); self._refresh_credits(); self._recalc_totals()
            self._sync_step4_highlight(scroll_top=False); self._log("[옵션] 입력값 반영")

    # ── STEP5 컬럼 너비 관리 ─────────────────────────────────────────
    _S5_ADJ = [1, 3, 4, 5]   # 품목 변경 시 비례 조정되는 컬럼들
    _S5_ADJ_MIN = 28          # 비례 컬럼 최소 너비(px)
    _S5_COL2_MIN = 60         # 품목 최소 너비(px)

    def _step5_fit_col2(self) -> None:
        """초기화 시 품목(col 2) 너비를 364px로 설정하고 나머지 칼럼들을 비례 배분."""
        total     = self.step5_table.viewport().width()
        # 품목 열에 표 너비의 절반을 준다(이름이 길다). 나머지를 분류·수량·단가·금액이 나눈다.
        target    = max(200, int(total * 0.5))
        col0_w    = self.step5_table.columnWidth(0)
        min_adj   = len(self._S5_ADJ) * self._S5_ADJ_MIN
        col2      = max(self._S5_COL2_MIN, min(target, total - col0_w - min_adj))
        remaining = total - col0_w - col2
        old_ws    = [self.step5_table.columnWidth(c) for c in self._S5_ADJ]
        s         = sum(old_ws) or 1
        new_ws    = [max(self._S5_ADJ_MIN, round(w / s * remaining)) for w in old_ws]
        new_ws[-1] = max(self._S5_ADJ_MIN, remaining - sum(new_ws[:-1]))
        h5 = self.step5_table.horizontalHeader()
        h5.blockSignals(True)
        for c, w in zip(self._S5_ADJ, new_ws):
            self.step5_table.setColumnWidth(c, w)
        self.step5_table.setColumnWidth(2, col2)
        h5.blockSignals(False)

    def _on_step5_col2_resized(self, logical: int, _old: int, new_size: int) -> None:
        """품목(col 2) 드래그 시 나머지 컬럼들을 현재 비율 그대로 비례 조정."""
        if logical != 2:
            return
        total    = self.step5_table.viewport().width()
        col0_w   = self.step5_table.columnWidth(0)
        min_adj  = self._S5_ADJ_MIN
        # 품목 너비 범위 제한
        max_col2 = total - col0_w - len(self._S5_ADJ) * min_adj
        clamped  = max(self._S5_COL2_MIN, min(new_size, max_col2))
        remaining = total - col0_w - clamped

        old_ws = [self.step5_table.columnWidth(c) for c in self._S5_ADJ]
        s = sum(old_ws) or 1
        new_ws = [max(min_adj, round(w / s * remaining)) for w in old_ws]
        # 마지막 컬럼이 반올림 오차 흡수
        new_ws[-1] = max(min_adj, remaining - sum(new_ws[:-1]))

        h5 = self.step5_table.horizontalHeader()
        h5.blockSignals(True)
        for c, w in zip(self._S5_ADJ, new_ws):
            self.step5_table.setColumnWidth(c, w)
        if clamped != new_size:
            self.step5_table.setColumnWidth(2, clamped)
        h5.blockSignals(False)

    def eventFilter(self, obj, event) -> bool:
        if (hasattr(self, 'step5_table')
                and obj is self.step5_table.viewport()
                and event.type() == QEvent.Resize):
            self._step5_fit_col2()
        return super().eventFilter(obj, event)

    def _change_warranty(self) -> None:
        dlg = QDialog(self)
        dlg.setWindowTitle("보증기간 변경")
        dlg.setFixedWidth(300)
        v = QVBoxLayout(dlg)
        v.setSpacing(10)

        form = QFormLayout()
        spin = QSpinBox()
        spin.setRange(1, 10)
        spin.setValue(self.state.warranty_years)
        spin.setSuffix(" Year after delivery")
        form.addRow("보증기간:", spin)
        v.addLayout(form)

        preview = QLabel(f"{self.state.warranty_years} Year after delivery")
        preview.setStyleSheet("color: #555; font-size: 11px;")
        spin.valueChanged.connect(lambda n: preview.setText(f"{n} Year after delivery"))
        v.addWidget(preview)

        btns = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        btns.accepted.connect(dlg.accept)
        btns.rejected.connect(dlg.reject)
        v.addWidget(btns)

        if dlg.exec() == QDialog.Accepted:
            self.state.warranty_years = spin.value()
            self._log(f"보증기간: {self.state.warranty_years} Year after delivery")
            self._refresh_options_display()

    def _change_investor(self) -> None:
        name, ok = QInputDialog.getText(
            self, "투자자 변경", "투자자 이름:",
            text=self.state.investor_name or "채승철",
        )
        if ok:
            self.state.investor_name = name.strip() or "채승철"
            self._log(f"투자자: {self.state.investor_name}")
            self._refresh_options_display()

    def _open_credit_dialog(self) -> None:
        try:
            self._open_credit_dialog_impl()
        except Exception:
            QMessageBox.critical(self, "Credit 오류", traceback.format_exc())

    def _open_credit_dialog_impl(self) -> None:
        dlg = QDialog(self); dlg.setWindowTitle("Credit 입력"); dlg.setFixedWidth(500)
        v = QVBoxLayout(dlg); v.setSpacing(10)

        h_val = to_float(self._pick_rd().get("H")) if self.state.request_rows else 0.0

        # ── 카테고리별 품목 합계 ──────────────────────────────────
        def _cat_sum(is_pump: bool) -> float:
            total = 0.0
            for r in range(self.step5_table.rowCount()):
                if self._is_item(r):
                    cat_it = self.step5_table.item(r, 1)
                    if cat_it and (s(cat_it.text()) == "PUMP") == is_pump:
                        total += self._get_float(r, 5)
            return total

        pump_sum = _cat_sum(True)
        rack_sum = _cat_sum(False)

        # ── 섹션 빌더 ────────────────────────────────────────────
        # 반환: (ed_credit, ed_target, ed_ch)
        def _make_section(label: str, item_sum: float, init_credit: float):
            frame = QFrame(); frame.setFrameShape(QFrame.StyledPanel)
            fv    = QVBoxLayout(frame); fv.setContentsMargins(8, 6, 8, 6); fv.setSpacing(6)
            hdr = QLabel(f"<b>{label}</b>  (품목 합계: {fmt_krw(item_sum)} 원)")
            fv.addWidget(hdr)

            form = QFormLayout(); form.setVerticalSpacing(6)
            fv.addLayout(form)

            ed_credit = QLineEdit(); ed_credit.setPlaceholderText("0")
            ed_target = QLineEdit(); ed_target.setPlaceholderText(fmt_krw(item_sum))
            ed_ch     = QLineEdit(); ed_ch.setPlaceholderText(
                fmt_krw(item_sum / h_val) if h_val > 0 else "CH 값 없음"
            )
            ed_ch.setEnabled(h_val > 0)

            form.addRow("Credit 금액(원):", ed_credit)
            form.addRow("목표가(원):",      ed_target)
            form.addRow("CH당 단가(원/CH):", ed_ch)

            if init_credit:
                ed_credit.setText(fmt_krw(init_credit))

            updating = [False]

            def _from_credit():
                if updating[0]: return
                updating[0] = True
                try:
                    c = to_float(ed_credit.text())
                    t = item_sum - c
                    ed_target.setText(fmt_krw(max(0.0, t)))
                    if h_val > 0:
                        ed_ch.setText(fmt_krw(max(0.0, t) / h_val))
                finally:
                    updating[0] = False

            def _from_target():
                if updating[0]: return
                updating[0] = True
                try:
                    t = to_float(ed_target.text())
                    c = max(0.0, item_sum - t)
                    ed_credit.setText(fmt_krw(c))
                    if h_val > 0:
                        ed_ch.setText(fmt_krw(t / h_val))
                finally:
                    updating[0] = False

            def _from_ch():
                if updating[0]: return
                if h_val <= 0: return
                updating[0] = True
                try:
                    ch = to_float(ed_ch.text())
                    t  = ch * h_val
                    c  = max(0.0, item_sum - t)
                    ed_credit.setText(fmt_krw(c))
                    ed_target.setText(fmt_krw(max(0.0, t)))
                finally:
                    updating[0] = False

            ed_credit.textEdited.connect(_from_credit)
            ed_target.textEdited.connect(_from_target)
            ed_ch.textEdited.connect(_from_ch)

            return frame, ed_credit, ed_target, ed_ch

        grp_pump, ed_pump_c, ed_pump_t, ed_pump_ch = _make_section(
            "PUMP", pump_sum, self.state.pump_credit)
        grp_rack, ed_rack_c, ed_rack_t, ed_rack_ch = _make_section(
            "RACK", rack_sum, self.state.rack_credit)

        v.addWidget(grp_pump)
        v.addWidget(grp_rack)

        # ── 결과 요약 ─────────────────────────────────────────────
        sep = QFrame(); sep.setFrameShape(QFrame.HLine); sep.setFrameShadow(QFrame.Sunken)
        v.addWidget(sep)
        lbl_summary = QLabel(); lbl_summary.setStyleSheet("font-weight:bold;")
        lbl_ch_total = QLabel()
        v.addWidget(lbl_summary); v.addWidget(lbl_ch_total)

        def _refresh_summary() -> None:
            pc    = to_float(ed_pump_c.text())
            rc    = to_float(ed_rack_c.text())
            after = pump_sum + rack_sum - pc - rc
            lbl_summary.setText(
                f"Credit 반영 후 총액: {fmt_krw(after)} 원"
                f"  (감액 Pump {fmt_krw(pc)} + Rack {fmt_krw(rc)} = {fmt_krw(pc + rc)} 원)"
            )
            if h_val > 0:
                lbl_ch_total.setText(
                    f"전체 CH당 단가: {fmt_krw(after / h_val)} 원/CH  (H: {fmt_qty(h_val)} CH)"
                )
            else:
                lbl_ch_total.setText("전체 CH당 단가: H열 값 없음")

        for ed in (ed_pump_c, ed_pump_t, ed_pump_ch, ed_rack_c, ed_rack_t, ed_rack_ch):
            ed.textEdited.connect(_refresh_summary)

        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel); v.addWidget(bb)

        def _ok() -> None:
            self.state.pump_credit = to_float(ed_pump_c.text())
            self.state.rack_credit = to_float(ed_rack_c.text())
            self._refresh_credits(); self._recalc_totals(); dlg.accept()

        bb.accepted.connect(_ok); bb.rejected.connect(dlg.reject)
        _refresh_summary(); dlg.exec()

    # ══════════════════════════════════════════
    # STEP6 – 생성
    # ══════════════════════════════════════════

    def _set_gen_buttons(self, enabled: bool) -> None:
        self.btn_gen_quote.setEnabled(enabled)
        self.btn_gen_cover.setEnabled(enabled)
        self.btn_submit_xls.setEnabled(enabled)

    def _generate_quote(self) -> None:
        if not self.state.template_path:
            QMessageBox.warning(self, "오류", "통합양식을 먼저 LOAD 하세요."); return
        if self._gen_qt_thread and self._gen_qt_thread.isRunning():
            QMessageBox.warning(self, "진행 중", "이미 생성 작업이 진행 중입니다."); return
        self._refresh_credits(); self._recalc_totals()
        items = self._snapshot_items(); qtype = self.state.quote_type or "국내"
        if qtype == "중국" and not self.state.cn_info.get("tool"):
            self._open_options("cn")
            if not self.state.cn_info.get("tool"): return
        if qtype == "미국" and not self.state.us_info.get("tool"):
            self._open_options("us")
            if not self.state.us_info.get("tool"): return
        if not self._confirm_target_row(qtype):
            return
        batch = self._confirm_batch_rows()
        if batch is None:
            return
        if qtype == "국내" and not self._confirm_dom_options():
            return
        # 생성 전 점검 — 판단이 필요한 항목이 남아 있으면 한 번 더 묻는다
        review = self._make_review()
        red = [c for c in review.red if not c.text.startswith(self._BATCH_TAG)]   # 위에서 이미 물었다
        if red:
            lines = "\n".join("  • " + c.text for c in red[:10])
            more = f"\n  … 외 {len(red) - 10}건" if len(red) > 10 else ""
            if QMessageBox.question(
                    self, "생성 전 확인",
                    f"판단이 필요한 항목이 {len(red)}건 있습니다.\n\n{lines}{more}\n\n그래도 생성할까요?"
            ) != QMessageBox.Yes:
                return
        self._uncheck_done = bool(batch)
        if batch:
            rds = [self.state.request_rows[i] for i in batch]
            self._pending_req_indices = list(batch)
        else:
            idx = self._pick_rd_index()
            rds = [self.state.request_rows[idx]] if (idx >= 0 and self.state.request_rows) else [{}]
            self._pending_req_indices = [idx] if idx >= 0 else []

        # 호기와 내용이 완전히 같은 견적서가 이미 있으면 막는다 — '그래도 만들기' 를 고를 수 있다
        rds, self._pending_req_indices = self._ask_about_duplicates(
            qtype, items, rds, self._pending_req_indices)
        if not rds:
            return
        self._log(f"견적서 생성 시작 ({qtype}, {len(rds)}건) …")
        self._set_gen_buttons(False)
        self._gen_qt_thread = _GenQuoteThread(self.state, qtype, items, rds, self)
        self._gen_qt_thread.progress.connect(self._log)
        self._gen_qt_thread.done.connect(self._on_gen_quote_done)
        self._gen_qt_thread.start()

    def _on_gen_quote_done(self, result) -> None:
        self._set_gen_buttons(True)
        if isinstance(result, Exception):
            logger.error("견적서 생성 실패", exc_info=result)
            tb = "".join(traceback.format_exception(type(result), result, result.__traceback__))
            user_msg, hint = _friendly_error_msg(result)
            _ScrollableErrorDialog(self, tb, user_msg=user_msg, hint=hint).exec()
            return
        failures = []
        for i, (rd, path, err) in enumerate(result):
            if path:
                self._add_done(path)
                self.state.last_output_dir = os.path.dirname(path)
                app_settings.set_str(app_settings.Key.OUTPUT_DIR,
                                     self.state.last_output_dir)
                if i < len(self._pending_req_indices):
                    idx = self._pending_req_indices[i]
                    self._done_req_indices.add(idx)
                    self._req_of_path[os.path.normpath(path)] = idx
                    self._mark_req_done(idx)
                    if self._uncheck_done:
                        self._set_req_checked(idx, False)   # 일괄로 만든 행은 체크 해제 — 남은 행만 이어서
            else:
                failures.append((s(rd.get("Z")) or f"{i + 1}번째 행", err))
        ok = len(result) - len(failures)
        self._log(f"견적서 생성 완료: {ok}/{len(result)}건")
        target = folder_target([path for _rd, path, _err in result if path])

        if failures:
            # 실패를 '완료'로 알리면 사용자가 누락을 알아챌 방법이 없다.
            detail = "\n".join(f"  • {name}: {err}" for name, err in failures[:15])
            if len(failures) > 15:
                detail += f"\n  … 외 {len(failures) - 15}건"
            done_with_folder(
                self, "일부 실패",
                f"견적서 {ok}/{len(result)}건 생성 완료\n"
                f"{len(failures)}건 실패:\n\n{detail}",
                target, warning=True,
            )
        else:
            done_with_folder(self, "완료", f"견적서 {ok}건 생성 완료", target)
        self._open_quote_list_window()

    def _generate_cover(self) -> None:
        if not self.state.template_path:
            QMessageBox.warning(self, "오류", "통합양식을 먼저 LOAD 하세요."); return
        if self._gen_cv_thread and self._gen_cv_thread.isRunning():
            QMessageBox.warning(self, "진행 중", "이미 갑지 생성 작업이 진행 중입니다."); return
        start = self.state.last_output_dir or exe_dir()
        paths, _ = QFileDialog.getOpenFileNames(self, "갑지 생성 대상 엑셀파일 (다중)", start, "Excel Files (*.xlsx)")
        if not paths: return
        folder = os.path.commonpath(paths)
        if os.path.isfile(folder): folder = os.path.dirname(folder)
        warranty = self._cover_warranty(paths)
        if warranty is None:
            return
        self._log(f"갑지 생성 시작 ({len(paths)}건, 보증기간 {warranty}년) …")
        self._set_gen_buttons(False)
        self._gen_cv_thread = _GenCoverThread(
            self.state.template_path, folder, paths, self.state.investor_name,
            warranty, self)
        self._gen_cv_thread.progress.connect(self._log)
        self._gen_cv_thread.done.connect(self._on_gen_cover_done)

        self._cover_progress = QProgressDialog("갑지 생성 중…", None, 0, len(paths), self)
        self._cover_progress.setWindowTitle("갑지 생성")
        self._cover_progress.setWindowModality(Qt.WindowModal)
        self._cover_progress.setMinimumDuration(500)
        self._cover_progress.setValue(0)
        self._gen_cv_thread.step.connect(
            lambda d, t: self._cover_progress.setValue(d) if self._cover_progress else None
        )

        self._gen_cv_thread.start()

    def _on_gen_cover_done(self, result) -> None:
        if self._cover_progress:
            self._cover_progress.close()
            self._cover_progress = None
        self._set_gen_buttons(True)
        if isinstance(result, Exception):
            logger.error("갑지 생성 실패", exc_info=result)
            tb = "".join(traceback.format_exception(type(result), result, result.__traceback__))
            user_msg, hint = _friendly_error_msg(result)
            _ScrollableErrorDialog(self, tb, user_msg=user_msg, hint=hint).exec()
            return
        out, failed = result
        self.state.last_output_dir = os.path.dirname(out)
        app_settings.set_str(app_settings.Key.OUTPUT_DIR, self.state.last_output_dir)
        self._add_done_cover(out)
        self._log(f"갑지 생성 완료: {out} (누락 {len(failed)}건)")

        if failed:
            # 읽기에 실패한 원본은 갑지에서 빠진다. 조용히 넘어가면
            # 갑지가 한 건 모자란 채 정상으로 보인다.
            detail = "\n".join(f"  • {name}: {why}" for name, why in failed[:15])
            if len(failed) > 15:
                detail += f"\n  … 외 {len(failed) - 15}건"
            done_with_folder(
                self, "일부 누락",
                f"갑지 생성 완료\n{os.path.basename(out)}\n\n"
                f"다음 {len(failed)}건은 읽지 못해 갑지에서 제외되었습니다:\n\n{detail}",
                out, warning=True,
            )
        else:
            done_with_folder(self, "완료", f"갑지 생성 완료\n{os.path.basename(out)}", out)

    def _cover_warranty(self, paths: List[str]) -> Optional[int]:
        """갑지에 적을 보증기간. 견적서를 만들 때 적어 둔 값을 따른다.
        기록이 없으면(예전 견적서) 지금 옵션 값, 견적서마다 다르면 묻는다. 취소하면 None."""
        import excel_io
        found = excel_io.source_warranties(paths)
        if not found:
            return self.state.warranty_years
        if len(found) == 1:
            return next(iter(found))
        years = sorted(found)
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Question)
        box.setWindowTitle("보증기간 확인")
        box.setText("고른 견적서들의 보증기간이 서로 다릅니다.\n\n"
                    + "\n".join(f"  • {y} Year after delivery: {found[y]}건" for y in years)
                    + "\n\n갑지에 몇 년으로 적을까요?")
        buttons = {box.addButton(f"{y}년", QMessageBox.AcceptRole): y for y in years}
        box.addButton("취소", QMessageBox.RejectRole)
        box.exec()
        return buttons.get(box.clickedButton())

    def _ask_about_duplicates(self, qtype: str, items, rds: list, indices: list):
        """이미 같은 견적서가 있는 의뢰를 골라 묻는다. 반환: (만들 의뢰들, 그 의뢰들의 행 번호).
        아무것도 만들지 않기로 하면 ([], [])."""
        import excel_io
        try:
            dups = [excel_io.find_duplicates(self.state, qtype, items, rd) for rd in rds]
        except Exception:
            logger.warning("중복 견적 확인 실패 — 확인 없이 진행", exc_info=True)
            return rds, indices
        if not any(dups):
            return rds, indices
        root = os.path.join(exe_dir(), quote_config.load(self.state.template_path)["name.out_dir"])

        def where(path: str) -> str:
            try:
                return os.path.relpath(path, root)
            except ValueError:
                return path

        if len(rds) == 1:
            box = QMessageBox(self)
            box.setIcon(QMessageBox.Warning)
            box.setWindowTitle("같은 견적서가 있습니다")
            box.setText("호기와 내용이 완전히 같은 견적서가 이미 있습니다.\n\n"
                        + "\n".join("  • " + where(p) for p in dups[0][:5]))
            make = box.addButton("그래도 만들기", QMessageBox.AcceptRole)
            box.addButton("취소", QMessageBox.RejectRole)
            box.setDefaultButton(box.buttons()[-1])
            box.exec()
            return (rds, indices) if box.clickedButton() is make else ([], [])

        n_dup = sum(1 for d in dups if d)
        lines = [f"  • {s(rd.get('Z')) or '-'}  →  {where(d[0])}" for rd, d in zip(rds, dups) if d]
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Warning)
        box.setWindowTitle("같은 견적서가 있습니다")
        box.setText(f"{len(rds)}건 중 {n_dup}건은 호기와 내용이 완전히 같은 견적서가 이미 있습니다.\n\n"
                    + "\n".join(lines[:12]) + (f"\n  … 외 {len(lines) - 12}건" if len(lines) > 12 else ""))
        skip = box.addButton("중복은 건너뛰기", QMessageBox.AcceptRole)
        make_all = box.addButton("중복도 모두 만들기", QMessageBox.DestructiveRole)
        box.addButton("취소", QMessageBox.RejectRole)
        box.setDefaultButton(skip)
        box.exec()
        if box.clickedButton() is make_all:
            return rds, indices
        if box.clickedButton() is skip:
            keep = [i for i, d in enumerate(dups) if not d]
            if not keep:
                QMessageBox.information(self, "안내", "모두 이미 있는 견적서라 만들 것이 없습니다.")
            self._log(f"중복 견적 {n_dup}건 건너뜀")
            return [rds[i] for i in keep], [indices[i] for i in keep if i < len(indices)]
        return [], []

    def _generate_cn_cover(self, parent: Optional[QWidget] = None) -> None:
        """중국 갑지: 중국 견적서 파일들을 골라 '중국 견적서 갑지' 한 장으로 모은다."""
        parent = parent or self
        if not self.state.template_path:
            QMessageBox.warning(parent, "오류", "통합양식을 먼저 LOAD 하세요."); return
        start = self.state.last_output_dir or exe_dir()
        paths, _ = QFileDialog.getOpenFileNames(
            parent, "중국 갑지에 넣을 중국 견적서 (다중)", start, "Excel Files (*.xlsx)")
        if not paths:
            return
        folder = os.path.commonpath(paths)
        if os.path.isfile(folder):
            folder = os.path.dirname(folder)
        self._log(f"중국 갑지 생성 시작 ({len(paths)}건) …")
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            import excel_io
            out, failed = excel_io.generate_cn_cover(self.state.template_path, folder, paths)
        except Exception as e:
            logger.error("중국 갑지 생성 실패", exc_info=True)
            QApplication.restoreOverrideCursor()
            QMessageBox.critical(parent, "오류", f"중국 갑지 생성 실패:\n{e}")
            return
        QApplication.restoreOverrideCursor()
        self.state.last_output_dir = os.path.dirname(out)
        app_settings.set_str(app_settings.Key.OUTPUT_DIR, self.state.last_output_dir)
        self._add_done_cover(out)
        self._log(f"중국 갑지 생성 완료: {out} (누락 {len(failed)}건)")
        if failed:
            # 읽지 못한 견적서는 갑지에서 빠진다 — 조용히 넘어가면 한 건 모자란 갑지가 정상으로 보인다
            detail = "\n".join(f"  • {name}: {why}" for name, why in failed[:15])
            if len(failed) > 15:
                detail += f"\n  … 외 {len(failed) - 15}건"
            done_with_folder(
                parent, "일부 누락",
                f"중국 갑지 생성 완료\n{os.path.basename(out)}\n\n"
                f"다음 {len(failed)}건은 읽지 못해 갑지에서 제외되었습니다:\n\n{detail}",
                out, warning=True)
        else:
            done_with_folder(parent, "완료", f"중국 갑지 생성 완료\n{os.path.basename(out)}", out)

    def _export_submit_excel(self) -> None:
        """갑지DATA 시트만 추출해 제출용 엑셀 파일로 저장."""
        import re as _re
        path, _ = QFileDialog.getOpenFileName(
            self, "갑지를 선택하세요", self.state.last_output_dir or exe_dir(),
            "Excel Files (*.xlsx)")
        if not path:
            return
        stem = os.path.splitext(os.path.basename(path))[0]
        if not _re.search(r"_갑지(?:_\d+)?$", stem):
            QMessageBox.warning(self, "갑지가 아닙니다",
                                "선택한 파일의 이름에 '_갑지'가 없습니다.\n갑지 파일을 선택해 주세요.")
            return
        try:
            import excel_io
            out = excel_io.export_cover_data_sheet(path, self.state.template_path)
        except Exception as e:
            logger.error("제출용 엑셀 생성 실패", exc_info=True)
            QMessageBox.critical(self, "오류", f"제출용 엑셀 생성 실패:\n{e}")
            return
        self._add_done_submit(out)
        self._log(f"제출용 엑셀 생성 완료: {out}")
        done_with_folder(self, "완료", f"제출용 엑셀 생성 완료\n{os.path.basename(out)}", out)

    def _target_req_rows(self) -> List[int]:
        """견적서를 만들 의뢰행들 — 체크한 행 → (없으면) 클릭한 행 → (없으면) 첫 행.
        생성·화면 위 요약·점검 목록이 모두 이 기준을 따른다."""
        n = len(self.state.request_rows)
        checked = [i for i in self._checked_req_rows() if i < n]
        if checked:
            return checked
        cur = self._rd_of_table_row(self.req_table.currentRow())
        if 0 <= cur < n:
            return [cur]
        return [0] if n else []

    def _pick_rd_index(self) -> int:
        """한 건만 만들 때의 의뢰행 (_target_req_rows 의 첫 행). 없으면 -1."""
        rows = self._target_req_rows()
        return rows[0] if rows else -1

    def _req_name(self, idx: int) -> str:
        rd = self.state.request_rows[idx] if 0 <= idx < len(self.state.request_rows) else {}
        return s(rd.get("Z")) or f"{idx + 1}번째 행"

    def _confirm_target_row(self, qtype: str) -> bool:
        """체크한 행이 품목을 불러온 행과 다르거나, 중국·미국인데 여러 행을 체크했으면 묻는다."""
        targets = self._target_req_rows()
        if not targets:
            return True
        if qtype != "국내" and len(targets) > 1:
            if QMessageBox.question(
                    self, "한 건만 만듭니다",
                    f"{qtype} 견적서는 한 번에 한 건만 만듭니다.\n"
                    f"체크한 {len(targets)}개 중 첫 번째인 {self._req_name(targets[0])}(으)로 만들까요?"
            ) != QMessageBox.Yes:
                return False
        if qtype == "국내" and len(targets) > 1:
            return True                     # 일괄 생성 — 담은 품목을 체크한 행 모두에 쓴다(지금까지와 같다)
        src, idx = self._items_from_row, targets[0]
        if src is None or src == idx or not self._snapshot_items():
            return True
        box = QMessageBox(self)
        box.setIcon(QMessageBox.Warning)
        box.setWindowTitle("생성 대상 확인")
        box.setText(f"품목은 {self._req_name(src)}에서 불러왔는데,\n"
                    f"견적서는 {self._req_name(idx)}(으)로 만듭니다.")
        go = box.addButton(f"{self._req_name(idx)}(으)로 생성", QMessageBox.AcceptRole)
        box.addButton("취소", QMessageBox.RejectRole)
        box.setDefaultButton(go)
        box.exec()
        return box.clickedButton() is go

    def _pick_rd(self) -> Dict[str, Any]:
        idx = self._pick_rd_index()
        if idx >= 0 and idx < len(self.state.request_rows):
            return self.state.request_rows[idx]
        return {}

    def _mark_req_done(self, row: int) -> None:
        """견적 완료된 의뢰행을 연두색으로 하이라이트. 선택해도 이 색이 유지된다
        (_ReqRowDelegate 가 완료 표시를 보고 그린다)."""
        color = QBrush(_ReqRowDelegate.DONE_COLOR)
        trow = self._table_row_of(row)
        for col in range(1, self._REQ_COL_GROUP):          # 묶음 칸은 묶음 색 그대로
            it = self.req_table.item(trow, col)
            if it:
                it.setBackground(color)
                it.setData(_ReqRowDelegate.DONE_ROLE, True)

    def _unmark_req_done(self, row: int) -> None:
        """완료 표시를 지운다 — 그 의뢰의 견적서를 지웠을 때."""
        self._done_req_indices.discard(row)
        trow = self._table_row_of(row)
        for col in range(1, self._REQ_COL_GROUP):
            it = self.req_table.item(trow, col)
            if it:
                it.setBackground(QBrush())
                it.setData(_ReqRowDelegate.DONE_ROLE, False)
        self.req_table.viewport().update()

    def _on_list_removed(self, paths: List[str], deleted: bool) -> None:
        """견적서 LIST 에서 빠진 파일들. 디스크에서 지웠으면 그 의뢰행의 완료 표시도 지운다
        (같은 의뢰로 만든 다른 견적서가 아직 있으면 남긴다)."""
        drop = {os.path.normpath(p) for p in paths}
        self._list_all_files = [p for p in self._list_all_files if os.path.normpath(p) not in drop]
        self._submit_paths = {p for p in self._submit_paths if os.path.normpath(p) not in drop}
        if deleted:
            rows = {self._req_of_path.pop(p) for p in drop if p in self._req_of_path}
            still = {r for p, r in self._req_of_path.items() if os.path.exists(p)}
            for row in rows - still:
                self._unmark_req_done(row)
        self._log(f"견적서 LIST: {len(paths)}개 {'삭제' if deleted else '목록에서 뺌'}")
        self._schedule_review()

    def _show_req_info(self, pos) -> None:
        """의뢰 행 우클릭 → 그 행의 전체 정보를 바로 띄운다(툴팁은 뜨기까지 기다려야 한다)."""
        row = self.req_table.rowAt(pos.y())
        it = self.req_table.item(row, 1) if row >= 0 else None
        if it is None:
            if self._req_popup is not None:
                self._req_popup.hide()
            return
        if self._req_popup is None:
            self._req_popup = InfoPopup(self)     # 아무 곳이나 누르면 닫히고, 그 클릭은 그대로 동작한다
        self._req_popup.show_at(it.toolTip(), self.req_table.viewport().mapToGlobal(pos) + QPoint(12, 8))

    def _add_done(self, path: str) -> None:
        self._list_all_files.insert(0, path)
        if self._quote_list_window:
            self._quote_list_window.add_item(path)

    def _add_done_cover(self, path: str) -> None:
        self._list_all_files.insert(0, path)
        if self._quote_list_window:
            self._quote_list_window.add_item(path)

    def _add_done_submit(self, path: str) -> None:
        self._submit_paths.add(path)
        self._list_all_files.insert(0, path)
        if self._quote_list_window:
            self._quote_list_window.add_submit_item(path)

    @staticmethod
    def _parse_quote_label(full_path: str) -> Tuple[Optional[str], str]:
        """파일 경로에서 (설비호기, 표시레이블) 추출.

        반환값:
        - (None, '')    : 패턴 불일치 → 목록에서 제외
        - ('', label)   : 갑지 파일  → label 끝이 '_갑지', 붉은색으로 표시
        - (tool, label) : 일반 견적서 → 라인_공정_설비호기 형식
        """
        import re as _re
        fn = os.path.basename(full_path)
        if not fn.endswith('.xlsx'):
            return None, ""
        stem   = fn[:-5]
        folder = os.path.basename(os.path.dirname(full_path))
        # 이 프로그램이 만든 파일에는 호기가 파일 속성에 적혀 있다(파일 이름 끝에 PUMP 모델이
        # 붙으면서 '마지막 _ 뒤 = 호기' 로는 읽을 수 없게 됐다). 예전 파일은 이름에서 읽는다.
        try:
            import quote_fingerprint
            props = quote_fingerprint.read_props(full_path)
        except Exception:
            props = {}

        # ── 갑지: tool='' 로 반환해 붉은색 음영 처리 신호 ───────────
        if _re.search(r'_갑지(?:_\d+)?$', stem):
            m_dom = _re.match(r'^\d{6}_LOT베큠_(.+)$', folder)
            if m_dom:
                return "", f"{m_dom.group(1)}_갑지"
            m_cn = _re.match(r'^\d{6}_중국_SCS_(.+)$', folder)
            if m_cn:
                return "", f"중국_{m_cn.group(1)}_갑지"
            return "", "갑지"

        # ── 미국 Quotation: ..._{tool}[_{PUMP}]_Quotation ─────────────
        m_us = _re.search(r'_([^_]+)_Quotation$', stem)
        if m_us:
            tool = props.get("tool") or m_us.group(1)
            mf   = _re.match(r'^\d{6}_미국_(.+)$', folder)
            return tool, f"미국_{mf.group(1) if mf else '미국'}_{tool}"

        # ── 국내·중국: 파일 속성의 호기, 없으면(예전 파일) 마지막 _ 뒤 ──
        parts = stem.split('_')
        tool  = props.get("tool") or (parts[-1] if parts else "")
        if not tool:
            return None, ""

        m_dom = _re.match(r'^\d{6}_LOT베큠_(.+)$', folder)
        if m_dom:
            lp_parts = m_dom.group(1).split('_')
            lineproc = '_'.join(lp_parts[:-1]) if len(lp_parts) >= 2 else m_dom.group(1)
            return tool, f"{lineproc}_{tool}"

        m_cn = _re.match(r'^\d{6}_중국_SCS_(.+)$', folder)
        if m_cn:
            return tool, f"중국_{m_cn.group(1)}_{tool}"

        return tool, tool

    @staticmethod
    def _parse_quote_entry(full_path: str) -> Optional[Tuple[str, str, str]]:
        """_parse_quote_label 을 호출하고 (tool, label, full_path) 튜플로 감싼다.
        패턴 불일치(tool is None)이면 None 반환."""
        tool, label = QuoteBuilderPage._parse_quote_label(full_path)
        if tool is None:
            return None
        return tool, label, full_path

    def _open_quote_list_window(self) -> None:
        """견적서 LIST 독립 창을 열거나 앞으로 가져온다."""
        if self._quote_list_window is None:
            self._quote_list_window = _QuoteListWindow(self)
            self._quote_list_window.removed.connect(self._on_list_removed)
            self._quote_list_window.refresh_session(
                self._list_all_files, frozenset(self._submit_paths))
        self._quote_list_window.show_and_raise()

    _NOTICE_PREFIXES = ("[설정 확인]", "[통합양식 경고]", "[단가 불일치]")

    def _log(self, text: str) -> None:
        """작업 기록. 화면의 로그 창은 없앴다 — 방금 한 일은 위쪽 한 줄에 잠깐 보이고,
        양식에 대한 알림은 '생성 전 점검'에 참고 항목으로 남는다."""
        logger.info(text)
        if text.startswith(self._NOTICE_PREFIXES):
            if text not in self._notices:
                self._notices.append(text)
                self._schedule_review()
            return
        if hasattr(self, "lbl_last"):
            self.lbl_last.setText(text if len(text) <= 70 else text[:69] + "…")
            self.lbl_last.setToolTip(text)
