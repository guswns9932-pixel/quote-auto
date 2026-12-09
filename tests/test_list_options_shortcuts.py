"""견적서작성 — 설비수량·실반입라인 미입력 경고, 견적서 LIST 빼기·삭제, 단축키."""
import gc
import os
import sys
import types

import pytest

pytest.importorskip("PySide6.QtWidgets")
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QSettings
from PySide6.QtWidgets import QApplication, QInputDialog, QMessageBox

import quote_review


@pytest.fixture()
def page(tmp_path, monkeypatch):
    QSettings.setPath(QSettings.IniFormat, QSettings.UserScope, str(tmp_path / "settings"))
    app = QApplication.instance() or QApplication([])
    monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: QMessageBox.Ok)
    import page_quote
    p = page_quote.QuoteBuilderPage()
    yield p
    if p._quote_list_window is not None:
        p._quote_list_window.close()
    p.close(); p.deleteLater(); app.processEvents()
    del p
    gc.collect()


def _press(monkeypatch, *texts):
    """QMessageBox 를 띄우지 않고 texts 의 버튼을 차례로 누른 것으로 한다."""
    order = list(texts)
    seen = []

    def fake_exec(box):
        seen.append(box.text())
        want = order.pop(0)
        box._clicked = next(b for b in box.buttons() if b.text() == want)
        return 0
    monkeypatch.setattr(QMessageBox, "exec", fake_exec)
    monkeypatch.setattr(QMessageBox, "clickedButton", lambda box: box._clicked)
    return seen


# ── 1. 설비수량·실반입라인 미입력 ─────────────────────────────────
def test_missing_options_show_in_check_list(page):
    assert page._missing_dom_options() == ["설비수량", "실반입라인"]
    assert not any("미입력" in c.text for c in page._make_review().checks)   # 빈 화면에서는 아직 안 띄운다
    page._add_row("PUMP", "P", 1, 1000)
    yellow = [c.text for c in page._make_review().checks if c.level == quote_review.YELLOW]
    assert any(t.startswith("설비수량 미입력") for t in yellow)
    assert any(t.startswith("실반입라인 미입력") for t in yellow)
    page.state.equip_qty, page.state.actual_line = 2, "P3"
    assert page._missing_dom_options() == []
    page.state.equip_qty, page.state.actual_line = 0, ""
    page.state.quote_type = "중국"                              # 중국·미국 견적서에는 그 칸이 없다
    assert page._missing_dom_options() == []


def test_confirm_go_or_cancel(page, monkeypatch):
    _press(monkeypatch, "그대로 생성")
    assert page._confirm_dom_options() is True
    _press(monkeypatch, "취소")
    assert page._confirm_dom_options() is False
    page.state.equip_qty, page.state.actual_line = 1, "L1"
    assert page._confirm_dom_options() is True                  # 다 있으면 묻지 않는다


def test_confirm_opens_the_inputs(page, monkeypatch):
    seen = _press(monkeypatch, "옵션에서 입력")
    monkeypatch.setattr(QInputDialog, "getInt", lambda *a, **k: (4, True))
    monkeypatch.setattr(QInputDialog, "getText", lambda *a, **k: ("P3-L2", True))
    assert page._confirm_dom_options() is True
    assert (page.state.equip_qty, page.state.actual_line) == (4, "P3-L2")
    assert "설비수량·실반입라인" in seen[0] and "입력필요" in seen[0]


def test_confirm_asks_again_when_input_is_closed(page, monkeypatch):
    _press(monkeypatch, "옵션에서 입력", "취소")
    monkeypatch.setattr(QInputDialog, "getInt", lambda *a, **k: (0, False))
    monkeypatch.setattr(QInputDialog, "getText", lambda *a, **k: ("", False))
    assert page._confirm_dom_options() is False


def test_generate_stops_when_cancelled(page, monkeypatch):
    page.state.template_path = "x.xlsx"
    asked = []
    monkeypatch.setattr(page, "_confirm_dom_options", lambda: asked.append(1) or False)
    page._generate_quote()
    assert asked and page._gen_qt_thread is None


# ── 2. 견적서 LIST 빼기·삭제 ───────────────────────────────────
REQ = {"row_idx": 2, "D": "PR1", "E": 10, "F": "", "G": "", "H": 3, "J": "의뢰",
       "K": "L1", "N": "", "R": "", "V": "", "X": "", "Y": "", "Z": "H001", "AA": None}


def _with_done_quote(page, tmp_path, name="대외비_251207_LOT베큠_L1_의뢰_H001.xlsx"):
    page._fill_req_table([dict(REQ)])
    f = tmp_path / name
    f.write_bytes(b"x")
    page._add_done(str(f))
    page._done_req_indices.add(0); page._mark_req_done(0)
    page._req_of_path[os.path.normpath(str(f))] = 0
    page._open_quote_list_window()
    return str(f), page._quote_list_window


def _done(page, row=0):
    import page_quote
    return bool(page.req_table.item(row, 1).data(page_quote._ReqRowDelegate.DONE_ROLE))


def test_remove_from_list_keeps_file_and_mark(page, tmp_path):
    f, win = _with_done_quote(page, tmp_path)
    assert win.list_widget.count() == 1
    win._remove([f], False)
    assert win.list_widget.count() == 0 and page._list_all_files == []
    assert os.path.exists(f) and _done(page)


def test_delete_removes_file_list_and_done_mark(page, tmp_path, monkeypatch):
    import page_quote
    f, win = _with_done_quote(page, tmp_path)
    monkeypatch.setattr(page_quote, "_delete_like_explorer",
                        lambda paths, parent=None: [os.remove(p) or os.path.normpath(p) for p in paths])
    win.list_widget.item(0).setSelected(True)
    win._delete_selected()                                       # Delete 키와 같은 동작
    assert not os.path.exists(f)
    assert win.list_widget.count() == 0 and page._list_all_files == []
    assert not _done(page) and 0 not in page._done_req_indices


def test_delete_cancelled_in_windows_dialog_changes_nothing(page, tmp_path, monkeypatch):
    import page_quote
    f, win = _with_done_quote(page, tmp_path)
    monkeypatch.setattr(page_quote, "_delete_like_explorer", lambda paths, parent=None: [])
    win._delete([f])
    assert os.path.exists(f) and win.list_widget.count() == 1 and _done(page)


def test_mark_stays_while_another_quote_of_that_request_exists(page, tmp_path, monkeypatch):
    import page_quote
    f, win = _with_done_quote(page, tmp_path)
    g = tmp_path / "대외비_251207_LOT베큠_L1_의뢰_H001_2.xlsx"     # 같은 의뢰로 '그래도 만들기'
    g.write_bytes(b"x")
    page._add_done(str(g)); page._req_of_path[os.path.normpath(str(g))] = 0
    monkeypatch.setattr(page_quote, "_delete_like_explorer",
                        lambda paths, parent=None: [os.remove(p) or os.path.normpath(p) for p in paths])
    win._delete([f])
    assert _done(page)
    win._delete([str(g)])
    assert not _done(page)


def test_list_hint_and_tooltip(page, tmp_path):
    import page_quote
    _f, win = _with_done_quote(page, tmp_path)
    assert page_quote._LIST_HINT in win.list_widget.item(0).toolTip()
    from PySide6.QtWidgets import QLabel
    assert any(l.text() == page_quote._LIST_HINT for l in win.findChildren(QLabel))


def test_delete_uses_the_windows_shell_like_explorer(tmp_path, monkeypatch):
    """Windows: 탐색기의 Delete 와 같은 셸 동작 — 되돌리기 가능(휴지통), 확인창 없음,
    휴지통이 없는 곳이면 '영구 삭제' 경고."""
    import page_quote
    a, b = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    a.write_bytes(b""); b.write_bytes(b"")
    calls = []
    shellcon = types.SimpleNamespace(FO_DELETE=3, FOF_ALLOWUNDO=0x40, FOF_NOCONFIRMATION=0x10,
                                     FOF_WANTNUKEWARNING=0x4000)

    def SHFileOperation(op):
        calls.append(op)
        for p in op[2].split("\0"):
            os.remove(p)
        return 0, False
    shell_mod = types.ModuleType("win32com.shell")
    shell_mod.shell = types.SimpleNamespace(SHFileOperation=SHFileOperation)
    shell_mod.shellcon = shellcon
    monkeypatch.setitem(sys.modules, "win32com", types.ModuleType("win32com"))
    monkeypatch.setitem(sys.modules, "win32com.shell", shell_mod)
    monkeypatch.setattr(page_quote.sys, "platform", "win32")
    gone = page_quote._delete_like_explorer([str(a), str(b), str(tmp_path / "없음.xlsx")])
    assert sorted(gone) == sorted([os.path.normpath(str(a)), os.path.normpath(str(b))])
    (_hwnd, func, src, dst, flags, *_rest), = calls
    assert func == 3 and dst is None and src.split("\0") == [os.path.normpath(str(a)), os.path.normpath(str(b))]
    assert flags == 0x40 | 0x10 | 0x4000


# ── 3. 단축키 ─────────────────────────────────────────────────
def test_shortcuts_and_tooltips(page):
    keys = {sc.key().toString(): sc for sc in page._shortcuts}
    assert set(keys) == {"Ctrl+1", "Ctrl+2", "Ctrl+G", "Ctrl+Shift+G", "Ctrl+E", "Ctrl+L"}
    assert page.btn_gen_quote.toolTip().startswith("견적서 생성 (Ctrl+G)")
    assert page.btn_list.toolTip().startswith("견적서 LIST (Ctrl+L)")
    assert page._quote_list_window is None
    keys["Ctrl+L"].activated.emit()
    assert page._quote_list_window is not None                   # 견적서 LIST 가 열린다
    page.btn_step2.setEnabled(False)
    opened = []
    page.btn_step2.clicked.connect(lambda: opened.append(1))
    keys["Ctrl+2"].activated.emit()
    assert opened == []                                          # 꺼진 단계의 버튼은 눌리지 않는다


# ── 생성 대상: 체크 우선 ─────────────────────────────────────────
def _rows(page, n=3):
    page._fill_req_table([dict(REQ, row_idx=i + 2, Z=f"H00{i + 1}") for i in range(n)])
    page.state.request_rows = [dict(REQ, row_idx=i + 2, Z=f"H00{i + 1}") for i in range(n)]


def _check(page, *rows):
    from widgets import get_checkbox_from_cell
    for r in range(page.req_table.rowCount()):
        get_checkbox_from_cell(page.req_table.cellWidget(r, 0)).setChecked(r in rows)


def test_checked_row_wins_over_clicked_row(page):
    _rows(page)
    page.req_table.setCurrentCell(0, 1)                      # H001 을 클릭해 둔 채
    _check(page, 1)                                           # H002 만 체크
    assert page._pick_rd_index() == 1 and page._pick_rd()["Z"] == "H002"
    assert page.lbl_pr.text() == "PR: PR1"                    # 화면 위 요약도 같은 행
    _check(page)                                              # 체크를 다 풀면 클릭한 행
    assert page._pick_rd_index() == 0


def test_asks_when_items_came_from_another_row(page, monkeypatch):
    _rows(page)
    page._items_from_row = 0                                  # H001 을 더블클릭해 품목을 불러왔다
    page._add_row("PUMP", "P", 1, 1000)
    _check(page, 2)
    seen = _press(monkeypatch, "취소")
    assert page._confirm_target_row("국내") is False
    assert "H001" in seen[0] and "H003" in seen[0]
    _press(monkeypatch, "H003(으)로 생성")
    assert page._confirm_target_row("국내") is True
    _check(page, 0)                                           # 같은 행이면 묻지 않는다
    assert page._confirm_target_row("국내") is True
    _check(page, 1, 2)                                        # 국내 일괄 생성은 지금처럼
    assert page._confirm_target_row("국내") is True


def test_china_with_several_checked_rows_asks(page, monkeypatch):
    _rows(page)
    _check(page, 1, 2)
    asked = []
    monkeypatch.setattr(QMessageBox, "question", lambda *a, **k: asked.append(a[2]) or QMessageBox.No)
    assert page._confirm_target_row("중국") is False
    assert "한 건만" in asked[0] and "H002" in asked[0]


# ── 단축키 안내: 누르면 바로 ──────────────────────────────────────
def test_shortcut_hint_shows_on_click(page, monkeypatch):
    from PySide6.QtCore import QPoint, QPointF, Qt
    from PySide6.QtGui import QMouseEvent
    from PySide6.QtWidgets import QToolTip
    shown = []
    monkeypatch.setattr(QToolTip, "showText", lambda pos, text, w=None, *a: shown.append(text))
    lbl = page.lbl_shortcuts
    for button in (Qt.LeftButton, Qt.RightButton):
        ev = QMouseEvent(QMouseEvent.MouseButtonPress, QPointF(3, 3), QPointF(3, 3),
                         button, button, Qt.NoModifier)
        lbl.mousePressEvent(ev)
    assert len(shown) == 2 and "Ctrl+G" in shown[0] and lbl.contextMenuPolicy() == Qt.PreventContextMenu


# ── 견적서 LIST: PUMP · 시각, PUMP 로 찾기 ─────────────────────────
def test_list_shows_pump_and_time_and_filters_by_pump(page, tmp_path):
    import page_quote
    import quote_fingerprint
    from openpyxl import Workbook

    def quote(name, pump):
        wb = Workbook()
        quote_fingerprint.write(wb, "x", tool=name.split("_")[-1][:-5], pump=pump)
        p = tmp_path / name
        wb.save(p)
        return str(p)

    a = quote("대외비_251208_LOT베큠_L1_김_H001.xlsx", "LD105_LD120")
    b = quote("대외비_251208_LOT베큠_L1_김_H002.xlsx", "A100")
    page._add_done(a); page._add_done(b)
    page._open_quote_list_window()
    win = page._quote_list_window
    details = {win.list_widget.item(i).data(page_quote._DETAIL_ROLE) for i in range(win.list_widget.count())}
    assert any(d.startswith("LD105 / LD120  ·  ") for d in details)
    assert any(d.startswith("A100  ·  ") for d in details)
    win.edit_filter.setText("ld120")                          # PUMP 로도 찾는다
    assert win.list_widget.count() == 1 and win.list_widget.item(0).data(Qt_UserRole()) == a
    win.edit_filter.setText("H002")
    assert win.list_widget.count() == 1


def Qt_UserRole():
    from PySide6.QtCore import Qt
    return Qt.UserRole
