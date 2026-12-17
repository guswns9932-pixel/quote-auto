"""생성 전 점검 — 항목을 누르면 고칠 곳으로 간다 / 단축키가 실제 키 입력으로 먹는다."""
import gc

import pytest

pytest.importorskip("PySide6.QtWidgets")

from PySide6.QtCore import Qt, QSettings
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QMessageBox, QPushButton

from test_list_options_shortcuts import page, _check  # noqa: F401  (page 는 픽스처)
from test_batch_qcode import _rows

import quote_review as rv
from quote_panels import CheckPanel


# ── 점검 패널 ───────────────────────────────────────────────
def test_panel_hints_and_click_targets():
    QApplication.instance() or QApplication([])
    p = CheckPanel()
    review = rv.Review(qtype="국내", ch=3)
    review.checks = [rv.Check(rv.YELLOW, "설비수량 미입력", action="opt:설비수량"),
                     rv.Check(rv.RED, "단가 0원: X", spec="X"),
                     rv.Check(rv.RED, "일괄 생성: …", action="req:1,2"),
                     rv.Check(rv.RED, "PUMP 가 담기지 않았습니다", action="pump"),
                     rv.Check(rv.INFO, "그냥 안내")]
    p.show_review(review)
    texts = [p.list.item(i).text() for i in range(p.list.count())]
    assert texts[0].endswith("[눌러서 입력]") and texts[1].endswith("[품목 보기]")
    assert texts[2].endswith("[의뢰 목록에서 보기]") and texts[3].endswith("[품목 목록에서 찾기]")
    assert texts[4].endswith("그냥 안내")                       # 누를 곳이 없으면 안내도 없다
    assert not p.list.item(4).flags() & Qt.ItemIsEnabled
    got = []
    p.runAction.connect(lambda a: got.append(("action", a)))
    p.pickSpec.connect(lambda s: got.append(("spec", s)))
    for i in range(4):
        p._on_click(p.list.item(i))
    assert got == [("action", "opt:설비수량"), ("spec", "X"), ("action", "req:1,2"), ("action", "pump")]
    p.close()


def test_review_targets():
    items = [{"role": "ITEM", "cat": "RACK", "spec": "Rack System-3", "qty": 1, "price": 10, "amt": 10}]
    review = rv.analyze(items, "국내", 3)
    pump = next(c for c in review.checks if c.text.startswith("PUMP 가 담기지"))
    assert pump.action == "pump"


# ── 견적서작성 화면 ─────────────────────────────────────────
def test_missing_option_opens_its_input(page, monkeypatch):
    page._add_row("PUMP", "P", 1, 1000)
    acts = {c.text.split()[0]: c.action for c in page._make_review().checks if "미입력" in c.text}
    assert acts == {"설비수량": "opt:설비수량", "실반입라인": "opt:실반입라인"}
    opened = []
    monkeypatch.setattr(page, "_change_equip_qty", lambda: opened.append("qty"))
    monkeypatch.setattr(page, "_change_actual_line", lambda: opened.append("line"))
    page._run_check_action("opt:설비수량")
    page._run_check_action("opt:실반입라인")
    assert opened == ["qty", "line"]


def test_batch_check_selects_rows_without_moving_current(page):
    _rows(page, ("Q100", 3), ("Q100", 3), ("Q200", 3))
    page._items_from_row = 0
    page._add_row("PUMP", "P", 3, 1000)
    _check(page, 0, 1, 2)
    page.req_table.setCurrentCell(0, 1)
    batch = next(c for c in page._make_review().checks if c.text.startswith("일괄 생성"))
    assert batch.action == "req:2"
    page._run_check_action(batch.action)
    rows = sorted({i.row() for i in page.req_table.selectionModel().selectedRows()})
    assert rows == [page._table_row_of(2)]
    assert page.req_table.currentRow() == 0                    # 점검 기준 행은 그대로


def test_step5_and_pump_targets(page):
    page._add_row("RACK", "A", 1, 10)
    page._add_row("RACK", "B", 1, 10)
    page._run_check_action("step5")
    sel = {i.row() for i in page.step5_table.selectionModel().selectedRows()}
    assert sel and all(page._is_item(r) for r in sel)
    page.ed_filter.setText("abc")
    page._run_check_action("pump")                             # 품목 목록 검색칸으로 (오류 없이)
    assert page.ed_filter.selectedText() == "abc"


# ── 단축키: 창을 막 열었을 때 실제 키 입력 ───────────────────────
@pytest.fixture()
def window(tmp_path, monkeypatch):
    QSettings.setPath(QSettings.IniFormat, QSettings.UserScope, str(tmp_path / "settings"))
    app = QApplication.instance() or QApplication([])
    monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: QMessageBox.Ok)
    import app_runner
    w = app_runner._PageWindow("견적서작성", "page_quote", "QuoteBuilderPage")
    w.show(); w.activateWindow()
    QTest.qWaitForWindowActive(w)
    app.processEvents()
    yield w
    pg = w._page
    if pg._quote_list_window is not None:
        pg._quote_list_window.close()
    w.close(); w.deleteLater(); app.processEvents()
    gc.collect()


def test_shortcut_works_right_after_opening(window):
    focus = QApplication.focusWidget()
    assert not (isinstance(focus, QPushButton) and "초기화" in focus.text())  # 초기화 버튼은 포커스를 받지 않는다
    assert window._page._quote_list_window is None
    QTest.keyClick(window, Qt.Key_L, Qt.ControlModifier)
    assert window._page._quote_list_window is not None
