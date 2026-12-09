"""견적서작성 — 5D 자동완성, 생성물 폴더 열기."""
import gc
import os

import pytest

pytest.importorskip("PySide6.QtWidgets")
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QSettings
from PySide6.QtWidgets import QApplication, QMessageBox

import widgets


@pytest.fixture()
def page(tmp_path, monkeypatch):
    QSettings.setPath(QSettings.IniFormat, QSettings.UserScope, str(tmp_path / "settings"))
    app = QApplication.instance() or QApplication([])
    monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: QMessageBox.Ok)
    import page_quote
    p = page_quote.QuoteBuilderPage()
    yield p
    p.close(); p.deleteLater(); app.processEvents()
    del p
    gc.collect()


# ── 5D 자동완성 ───────────────────────────────────────────────
CODE_MAP = {
    ("CVD", "AMAT", "PRODUCER-GT"): [("R1", 1)],
    ("CVD", "AMAT", "Producer-SE"): [("R2", 1)],
    ("CVD", "AMAT", "CENTURA"): [("R3", 1)],
    ("CVD", "LAM", "VECTOR"): [("R4", 1)],
    ("ETCH", "AMAT", "PRODUCER-ETCH"): [("R5", 1)],
}


def _choose(page, proc, vendor):
    page.cb_process.setCurrentText(proc)
    page.cb_vendor.setCurrentText(vendor)


def _suggest(page, typed):
    comp = page.ed_code.completer()
    comp.setCompletionPrefix(typed)
    m = comp.completionModel()
    return [m.index(i, 0).data() for i in range(m.rowCount())]


def test_5d_candidates_follow_process_and_vendor(page):
    page.state.code_map = dict(CODE_MAP)
    _choose(page, "CVD", "AMAT")
    assert page._5d_model.stringList() == ["CENTURA", "PRODUCER-GT", "Producer-SE"]
    _choose(page, "CVD", "LAM")
    assert page._5d_model.stringList() == ["VECTOR"]
    _choose(page, "", "LAM")
    assert page._5d_model.stringList() == []


def test_5d_matches_anywhere_ignoring_case(page):
    page.state.code_map = dict(CODE_MAP)
    _choose(page, "CVD", "AMAT")
    assert _suggest(page, "prod") == ["PRODUCER-GT", "Producer-SE"]
    assert _suggest(page, "gt") == ["PRODUCER-GT"]          # 중간에 있어도
    assert _suggest(page, "tur") == ["CENTURA"]
    assert _suggest(page, "ETCH") == []                       # 다른 공정의 5D 는 나오지 않는다


def test_5d_object_creation_adds_the_new_code(page, monkeypatch):
    import excel_io
    from PySide6.QtWidgets import QInputDialog
    page.state.code_map = dict(CODE_MAP)
    page.state.template_path = "x.xlsx"
    _choose(page, "CVD", "AMAT")
    page._add_row("RACK", "R9", 1, 0)
    monkeypatch.setattr(QInputDialog, "getText", lambda *a, **k: ("NEW-5D", True))
    monkeypatch.setattr(excel_io, "append_code_map_rows",
                        lambda path, p, v, c, items: ([("R9", 1)], []))
    page._gen_5d_object()
    assert ("CVD", "AMAT", "NEW-5D") in page.state.code_map
    assert "NEW-5D" in page._5d_model.stringList()


# ── 생성물 폴더 열기 ──────────────────────────────────────────
def test_folder_target(tmp_path):
    a = tmp_path / "견적서" / "d1" / "a.xlsx"
    b = tmp_path / "견적서" / "d1" / "b.xlsx"
    c = tmp_path / "견적서" / "d2" / "c.xlsx"
    assert widgets.folder_target([]) == ""
    assert widgets.folder_target([str(a)]) == str(a)                      # 하나면 그 파일
    assert widgets.folder_target([str(a), str(b)]) == str(a.parent)       # 한 폴더면 그 폴더
    assert widgets.folder_target([str(a), str(c)]) == str(tmp_path / "견적서")  # 나뉘면 상위 폴더


def _fake_box(monkeypatch, press):
    """QMessageBox 를 띄우지 않고, press 라는 이름의 버튼을 누른 것으로 한다."""
    seen = {}

    def fake_exec(box):
        seen["buttons"] = [b.text() for b in box.buttons()]
        seen["text"] = box.text()
        box._clicked = next((b for b in box.buttons() if b.text() == press), None)
        return 0
    monkeypatch.setattr(QMessageBox, "exec", fake_exec)
    monkeypatch.setattr(QMessageBox, "clickedButton", lambda box: box._clicked)
    return seen


def test_done_box_opens_folder_only_when_asked(monkeypatch):
    QApplication.instance() or QApplication([])
    opened = []
    monkeypatch.setattr(widgets, "open_in_explorer", lambda t: opened.append(t) or True)

    seen = _fake_box(monkeypatch, "폴더 열기")
    widgets.done_with_folder(None, "완료", "견적서 1건 생성 완료", "C:/out/a.xlsx")
    assert "폴더 열기" in seen["buttons"] and opened == ["C:/out/a.xlsx"]

    _fake_box(monkeypatch, "OK")
    widgets.done_with_folder(None, "완료", "견적서 1건 생성 완료", "C:/out/a.xlsx")
    assert opened == ["C:/out/a.xlsx"]                    # 확인만 누르면 열지 않는다

    seen = _fake_box(monkeypatch, "OK")
    widgets.done_with_folder(None, "완료", "x", "")
    assert "폴더 열기" not in seen["buttons"]               # 열 곳이 없으면 버튼도 없다


def test_quote_done_offers_the_folder(page, tmp_path, monkeypatch):
    import page_quote
    got = []
    monkeypatch.setattr(page_quote, "done_with_folder", lambda *a, **k: got.append((a, k)))
    monkeypatch.setattr(page, "_open_quote_list_window", lambda: None)
    d = tmp_path / "견적서" / "251201_LOT베큠_L1_홍"
    d.mkdir(parents=True)
    a, b = d / "대외비_A1.xlsx", d / "대외비_A2.xlsx"
    a.write_bytes(b""); b.write_bytes(b"")
    page._pending_req_indices = []
    page._on_gen_quote_done([({"Z": "A1"}, str(a), ""), ({"Z": "A2"}, str(b), "")])
    (_parent, title, text, target), kw = got[-1]
    assert title == "완료" and "2건" in text and target == str(d)


def test_list_right_click_opens_file_or_folder(page, tmp_path, monkeypatch):
    import page_quote
    f = tmp_path / "대외비_251201_LOT베큠_X_A1.xlsx"
    f.write_bytes(b"")
    opened = []
    monkeypatch.setattr(page_quote, "open_in_explorer", lambda t: opened.append(t) or True)
    win = page_quote._QuoteListWindow()
    win.refresh_session([str(f)])
    if win.list_widget.count() == 0:
        win._session_entries = [("A1", "A1", str(f))]; win._apply_filter()
    item = win.list_widget.item(0)
    menu = win._item_menu(item)
    acts = {a.text(): a for a in menu.actions() if not a.isSeparator()}
    assert set(acts) == {"파일 열기", "폴더 열기", "목록에서 빼기", "삭제\tDel"}
    acts["폴더 열기"].trigger()
    assert opened == [str(f)]
    win.close(); win.deleteLater()
