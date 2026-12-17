"""견적서작성 — 의뢰 목록 묶음(Q-Code·세부공정·5D·Maker·설비가 같은 행)과 업로드/묶음 탭."""
import pytest

pytest.importorskip("PySide6.QtWidgets")

from PySide6.QtWidgets import QMessageBox

from test_list_options_shortcuts import page, _check  # noqa: F401  (page 는 픽스처)

G1 = {"F": "Q100", "N": "ETCH", "V": "5D-A", "X": "AMAT", "Y": "M1"}
G2 = {"F": "Q200", "N": "CVD", "V": "5D-B", "X": "TEL", "Y": "M2"}


def _rows(page, *kinds, over=None):
    """kinds: 각 행의 묶음값 dict. 호기는 H001, H002 … 순서."""
    rows = [dict({"D": "PR", "E": "10", "H": 3, "J": "의뢰", "K": "L1", "row_idx": i + 2, "Z": f"H00{i + 1}"},
                 **k) for i, k in enumerate(kinds)]
    for i, extra in (over or {}).items():
        rows[int(i[1:])].update(extra)
    page.state.request_rows = rows
    page._fill_req_table([dict(r) for r in rows])
    return rows


def _shown(page):
    return [page.req_table.item(r, 1).text() for r in range(page.req_table.rowCount())]


def _labels(page):
    return [page.req_table.item(r, page._REQ_COL_GROUP).text() for r in range(page.req_table.rowCount())]


def test_group_key_ignores_case_and_spaces_but_not_blanks(page):
    key = page._req_group_key
    assert key(G1) == key({k: f"  {v.lower()} " for k, v in G1.items()})
    assert key(dict(G1, V="")) is None                        # 하나라도 비면 묶지 않는다
    assert key(G1) != key(dict(G1, Y="M9"))


def test_labels_and_tab_order(page):
    # H001(G1) H002(G2) H003(혼자) H004(G1) H005(G2) H006(G1, 5D 빈칸 → 혼자)
    _rows(page, G1, G2, dict(G1, F="Q999"), G1, G2, dict(G1, V=""))
    assert _labels(page) == ["A", "B", "", "A", "B", ""]
    assert _shown(page) == ["H001", "H002", "H003", "H004", "H005", "H006"]        # 업로드: 파일 순서
    assert page.req_tabs.tabText(1) == "묶음 (2)" and page.req_tabs.isTabEnabled(1)
    page.req_tabs.setCurrentIndex(1)
    assert _shown(page) == ["H001", "H004", "H002", "H005", "H003", "H006"]        # 묶음을 첫 행 자리에 모은다
    assert _labels(page) == ["A", "A", "B", "B", "", ""]
    page.req_tabs.setCurrentIndex(0)
    assert _shown(page) == ["H001", "H002", "H003", "H004", "H005", "H006"]


def test_no_groups_disables_tab(page):
    _rows(page, G1, G2)
    assert page.req_tabs.tabText(1) == "묶음 (0)" and not page.req_tabs.isTabEnabled(1)


def test_checks_done_and_current_row_survive_tab_switch(page):
    _rows(page, G1, G2, G1)
    _check(page, 2)                                           # 표의 3번째 줄 = H003
    page._done_req_indices.add(1); page._mark_req_done(1)     # H002 완료
    page.req_table.setCurrentCell(1, 1)                       # H002 를 고른 상태
    page.req_tabs.setCurrentIndex(1)                          # 줄 순서: H001 H003 H002
    assert _shown(page) == ["H001", "H003", "H002"]
    assert page._checked_req_rows() == [2]                    # 여전히 의뢰행 H003
    from widgets import get_checkbox_from_cell
    assert get_checkbox_from_cell(page.req_table.cellWidget(1, 0)).isChecked()     # 화면에서도 H003 줄
    import page_quote
    assert page.req_table.item(2, 1).data(page_quote._ReqRowDelegate.DONE_ROLE)   # 완료 표시는 H002 줄
    assert page._rd_of_table_row(page.req_table.currentRow()) == 1                # 고른 행도 H002
    assert page._pick_rd()["Z"] == "H003"                     # 생성 대상(체크 우선)도 의뢰행 기준


def test_group_cell_click_checks_whole_group(page):
    _rows(page, G1, G2, G1, G1)
    page._on_req_cell_clicked(0, page._REQ_COL_GROUP)
    assert page._checked_req_rows() == [0, 2, 3]
    page._on_req_cell_clicked(2, page._REQ_COL_GROUP)         # 모두 체크돼 있으면 푼다
    assert page._checked_req_rows() == []
    page._on_req_cell_clicked(1, page._REQ_COL_GROUP)         # 혼자인 행은 아무 일 없음
    page._on_req_cell_clicked(0, 1)                           # 다른 칸도 아무 일 없음
    assert page._checked_req_rows() == []


def test_double_click_in_group_tab_uses_the_right_row_and_offers_group(page, monkeypatch):
    _rows(page, G1, G2, G1)
    page.req_tabs.setCurrentIndex(1)                          # 줄 순서: H001 H003 H002
    asked = []
    monkeypatch.setattr(QMessageBox, "question",
                        lambda *a, **k: asked.append(a[2]) or QMessageBox.Yes)
    page._on_req_double_click(1, 1)                           # 화면 2번째 줄 = H003
    assert page._items_from_row == 2
    assert "H003" in asked[0] and "H001" in asked[0] and "묶음 A" in asked[0]
    assert page._checked_req_rows() == [0, 2]
    page._on_req_double_click(1, 1)                           # 이미 묶음이 다 체크돼 있으면 묻지 않는다
    assert len(asked) == 1
    page._on_req_double_click(2, 1)                           # 혼자인 H002 도 묻지 않는다
    assert len(asked) == 1 and page._items_from_row == 1
    page._on_req_double_click(0, page._REQ_COL_GROUP)          # 묶음 칸 더블클릭은 품목을 불러오지 않는다
    assert page._items_from_row == 1


def test_group_tooltip_shows_values_and_qty_difference(page):
    _rows(page, G1, G1, over={"r1": {"H": 2}})
    tip = page.req_table.item(0, page._REQ_COL_GROUP).toolTip()
    for part in ("묶음 A · 2건: H001, H002", "Q-Code: Q100", "세부공정: ETCH", "5D: 5D-A",
                 "Maker: AMAT", "설비: M1", "수량이 다른 행: H001(3CH), H002(2CH)"):
        assert part in tip
    assert "Q-Code: Q100" in page.req_table.item(0, 1).toolTip()   # 행 정보에도 Q-Code·세부공정


def test_reloading_keeps_group_tab_choice(page):
    _rows(page, G1, G2, G1)
    page.req_tabs.setCurrentIndex(1)
    _rows(page, G2, G1, G2)
    assert _shown(page) == ["H001", "H003", "H002"]
    _rows(page, G1, G2)                                       # 묶음이 없으면 업로드 탭으로
    assert page.req_tabs.currentIndex() == 0 and _shown(page) == ["H001", "H002"]
