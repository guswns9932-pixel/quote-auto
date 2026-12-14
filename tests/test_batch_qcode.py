"""견적서작성 — 일괄 생성 때 체크한 행끼리 Q-Code·수량이 다르면 경고."""
import pytest

pytest.importorskip("PySide6.QtWidgets")

from PySide6.QtWidgets import QMessageBox

from test_list_options_shortcuts import page, _press, _check  # noqa: F401  (page 는 픽스처)

import quote_review

BASE = {"D": "PR1", "E": "10", "F": "Q100", "H": 3, "J": "의뢰", "K": "L1", "X": "AMAT", "Z": ""}


def _rows(page, *specs):
    """specs: (Q-Code, 수량) 들 — 호기는 H001, H002 … 순서."""
    rows = [dict(BASE, row_idx=i + 2, F=q, H=h, Z=f"H00{i + 1}") for i, (q, h) in enumerate(specs)]
    page._fill_req_table([dict(r) for r in rows])
    page.state.request_rows = rows


def _batch_texts(page):
    return [c.text for c in page._make_review().red if c.text.startswith("일괄 생성")]


def test_all_same_needs_no_question(page, monkeypatch):
    _rows(page, ("Q100", 3), ("Q100", 3), ("Q100", 3))
    _check(page, 0, 1, 2)
    monkeypatch.setattr(QMessageBox, "exec", lambda box: pytest.fail("묻지 않아야 한다"))
    assert page._confirm_batch_rows() == [0, 1, 2]
    assert _batch_texts(page) == []


def test_single_or_unchecked_is_not_batch(page):
    _rows(page, ("Q100", 3), ("Q200", 2))
    _check(page, 1)
    assert page._confirm_batch_rows() == [] and _batch_texts(page) == []


def test_different_qcode_has_no_as_is_button(page, monkeypatch):
    _rows(page, ("Q100", 3), ("Q100", 3), ("Q200", 3))
    page._items_from_row = 0
    page._add_row("PUMP", "P", 3, 1000)
    _check(page, 0, 1, 2)
    texts = _batch_texts(page)
    assert len(texts) == 1 and "Q-Code" in texts[0] and "H003(Q200)" in texts[0]
    seen = []

    def fake_exec(box):
        seen.append([b.text() for b in box.buttons()])
        seen.append(box.text())
        box._clicked = next(b for b in box.buttons() if b.text().startswith("같은 것만"))
        return 0
    monkeypatch.setattr(QMessageBox, "exec", fake_exec)
    monkeypatch.setattr(QMessageBox, "clickedButton", lambda box: box._clicked)
    assert page._confirm_batch_rows() == [0, 1]
    buttons, text = seen
    assert sorted(buttons) == sorted(["같은 것만 생성 (2건)", "취소"])          # 그대로 생성은 없다
    assert "Q100 · 3CH (H001에서 불러옴)" in text and "H003 (Q200)" in text


def test_different_qty_offers_as_is(page, monkeypatch):
    _rows(page, ("Q100", 3), ("Q100", 2), ("Q100", 3))
    _check(page, 0, 1, 2)
    texts = _batch_texts(page)
    assert len(texts) == 1 and "수량" in texts[0] and "H002(2CH)" in texts[0]
    _press(monkeypatch, "그대로 생성 (3건)")
    assert page._confirm_batch_rows() == [0, 1, 2]
    _press(monkeypatch, "같은 것만 생성 (2건)")
    assert page._confirm_batch_rows() == [0, 2]
    _press(monkeypatch, "취소")
    assert page._confirm_batch_rows() is None


def test_both_kinds_of_difference(page, monkeypatch):
    _rows(page, ("Q100", 3), ("Q100", 2), ("Q200", 3), ("", 3))
    _check(page, 0, 1, 2, 3)
    texts = _batch_texts(page)
    assert len(texts) == 2 and "H004(없음)" in texts[0]                       # Q-Code 가 빈 행도 다름
    _press(monkeypatch, "수량 다른 행 포함 생성 (2건)")                         # Q-Code 다른 행은 빠진다
    assert page._confirm_batch_rows() == [0, 1]


def test_generate_uses_chosen_rows_and_unchecks_them(page, monkeypatch):
    _rows(page, ("Q100", 3), ("Q100", 3), ("Q200", 3))
    page._add_row("PUMP", "P", 3, 1000)
    page.state.template_path = "양식.xlsx"
    page.state.equip_qty, page.state.actual_line = 1, "L1"
    _check(page, 0, 1, 2)
    _press(monkeypatch, "같은 것만 생성 (2건)")
    started = {}

    class FakeThread:
        def __init__(self, state, qtype, items, rds, parent):
            started["rds"] = [r["Z"] for r in rds]
            self.progress = self.done = type("S", (), {"connect": lambda *a: None})()
        def start(self): pass
        def isRunning(self): return False
    import page_quote
    monkeypatch.setattr(page_quote, "_GenQuoteThread", FakeThread)
    monkeypatch.setattr(page, "_ask_about_duplicates", lambda q, i, rds, idx: (rds, idx))
    monkeypatch.setattr(QMessageBox, "question", lambda *a, **k: pytest.fail("점검 빨간 항목으로 또 묻지 않는다"))
    monkeypatch.setattr(page, "_make_review", lambda: quote_review.Review(qtype="국내", ch=3))
    page._generate_quote()
    assert started["rds"] == ["H001", "H002"]
    monkeypatch.setattr(page, "_open_quote_list_window", lambda: None)
    import page_quote as pq
    monkeypatch.setattr(pq, "done_with_folder", lambda *a, **k: None)
    page._on_gen_quote_done([({"Z": "H001"}, "a.xlsx", ""), ({"Z": "H002"}, "b.xlsx", "")])
    assert page._checked_req_rows() == [2]                                   # 남은 행만 체크된 채로
