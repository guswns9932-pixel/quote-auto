"""견적서 폴더 분석(analyze_quotes): 실제로 만든 견적서·갑지를 읽어 집계하는지."""
import os

import pytest
from openpyxl import Workbook, load_workbook

from test_quote_golden import env, _item, _credits  # noqa: F401  (env 는 픽스처)

import analyze_quotes as aq


def _table(path, sheet):
    ws = load_workbook(path, data_only=True)[sheet]
    rows = [r for r in ws.iter_rows(values_only=True)]
    head_at = 1 if ws["A1"].value in (None, "") and rows[1][0] else 0
    head = rows[head_at]
    return [dict(zip(head, r)) for r in rows[head_at + 1:]]


@pytest.fixture()
def made(env, tmp_path):
    """국내 3건(그중 T001 은 두 번 생성) + 갑지(T001 만) + 중국 1건 + 미국 1건."""
    io, st = env["io"], env["state"]
    # 견적의뢰복사본은 의뢰파일 행을 옮겨 적으므로 의뢰파일을 만든다 (양식의 예시 행을 바탕으로)
    tpl = load_workbook(st.template_path, read_only=True, data_only=True)["견적의뢰복사본"]
    head, sample = [list(r) for r in tpl.iter_rows(min_row=1, max_row=2, values_only=True)]
    req = Workbook()
    req.active.append(head)
    for pr, tool in (("PR-1", "T001"), ("PR-2", "T002")):
        row = list(sample)
        row[3], row[25] = pr, tool                                        # D: PR, Z: 설비호기
        req.active.append(row)
    st.request_path = str(tmp_path / "의뢰.xlsx")
    req.save(st.request_path)
    rd = env["rd"]
    t1 = dict(rd, row_idx=2, D="PR-1", Z="T001")
    old = io.generate_quote(st, "국내", env["items"], t1)
    new = io.generate_quote(st, "국내", env["items"] + _credits(), t1)   # 다시 만든 판
    os.utime(old, (1_000_000_000, 1_000_000_000))
    other_pr = io.generate_quote(st, "국내", env["items"], dict(rd, row_idx=3, D="PR-2", Z="T002"))
    io.generate_cover(st.template_path, os.path.dirname(new), [new])
    st.cn_info = {"line": "X2", "tool": "C001", "maker": "MAKER", "process": "CVD"}
    cn = io.generate_quote(st, "중국", env["items"], {})
    st.us_info = {"site": "SITE", "tool": "U001", "maker": "MAKER", "process": "CVD",
                  "exchange": 1400, "base_ym": (2026, 11)}
    us = io.generate_quote(st, "미국", env["items"], {})
    root = os.path.join(str(tmp_path), "견적서")
    out = aq.analyze(root, str(tmp_path / "분석.xlsx"), st.template_path)
    return {"env": env, "out": out, "old": old, "new": new, "other": other_pr, "cn": cn, "us": us,
            "root": root}


def test_reads_every_quote_once_and_marks_submitted(made):
    quotes = _table(made["out"], "견적목록")
    files = {q["파일"]: q for q in quotes}
    rel = lambda p: os.path.relpath(p, made["root"])                     # noqa: E731
    assert set(files) == {rel(made["new"]), rel(made["other"]), rel(made["cn"]), rel(made["us"])}
    assert files[rel(made["new"])]["제출"] == "O"                          # 갑지에 실렸다
    assert files[rel(made["other"])]["제출"] in (None, "")                 # 갑지에 없다
    assert files[rel(made["us"])]["제출"] == "O"                           # 미국은 갑지가 없어 제출로 본다
    assert files[rel(made["cn"])]["구분"] == "중국"
    dropped = _table(made["out"], "제외·오류")
    assert [d["파일"] for d in dropped] == [rel(made["old"])]


def test_item_totals_match_the_quotes(made):
    env = made["env"]
    rows = {r["규격"]: r for r in _table(made["out"], "품목별 판매") if r["규격"]}
    rack = env["items"][1]
    # 국내 2건 + 중국 + 미국 = 4건, 수량 3씩
    assert rows[rack["spec"]]["견적 건수"] == 4
    assert rows[rack["spec"]]["수량"] == 12
    assert rows[rack["spec"]]["금액"] == pytest.approx(12 * rack["price"])
    assert rows[rack["spec"]]["제출 건수"] == 2                            # 국내 T001 + 미국
    assert rows[rack["spec"]]["현재 단가"] == pytest.approx(rack["price"])
    assert rows[rack["spec"]]["분류"]                                        # 중국·미국 줄도 같은 분류로 묶였다


def test_pump_model_and_credit_sheets(made):
    env = made["env"]
    pump = env["items"][0]
    pumps = {r["PUMP 모델"]: r for r in _table(made["out"], "PUMP 모델")}
    dom = pumps[pump["spec"]]
    assert dom["견적 건수"] >= 2 and dom["CH 수량"] >= 6
    # 국내 PUMP 단가는 Pump Credit 을 빼기 전 단가로 센다
    lines = [r for r in _table(made["out"], "품목데이터") if r["종류"] == "PUMP" and r["구분"] == "국내"]
    assert {r["단가"] for r in lines} == {pump["price"]}
    credits = {r["규격"]: r for r in _table(made["out"], "Credit")}
    assert credits["Pump Credit"]["총 금액"] == pytest.approx(-1000000, abs=10)   # CH 당으로 나눠 적은 값이라 원 단위 오차
    assert credits["Rack Credit"]["총 금액"] == pytest.approx(-500000)


def test_unused_items_and_period(made, tmp_path):
    used = {r["규격"] for r in _table(made["out"], "품목데이터")}
    unused = {r["규격"] for r in _table(made["out"], "미사용 품목")}
    assert unused and not (unused & used)
    from datetime import datetime
    out = aq.analyze(made["root"], str(tmp_path / "기간.xlsx"), "",
                     start=datetime(2000, 1, 1), end=datetime(2000, 12, 31))
    assert [r for r in _table(out, "견적목록") if r["파일"]] == []
    assert "미사용 품목" not in load_workbook(out).sheetnames             # 양식 없으면 비교 안 함


def test_skips_broken_files(tmp_path):
    root = tmp_path / "견적서"
    root.mkdir()
    (root / "깨진.xlsx").write_bytes(b"not a zip")
    out = aq.analyze(str(root), str(tmp_path / "분석.xlsx"))
    assert [r["파일"] for r in _table(out, "제외·오류")] == ["깨진.xlsx"]


# ── 화면 ─────────────────────────────────────────────────
@pytest.fixture()
def gui(tmp_path, monkeypatch):
    from PySide6.QtCore import QSettings
    QSettings.setPath(QSettings.IniFormat, QSettings.UserScope, str(tmp_path / "ini"))
    from PySide6.QtWidgets import QApplication
    QApplication.instance() or QApplication([])
    import analyze_quotes_gui as g
    monkeypatch.setattr(g.AnalyzeWindow, "_open", staticmethod(lambda p: None))
    monkeypatch.setattr(g.aq, "_remembered_template", lambda: "")
    return g


def _wait(win):
    from PySide6.QtWidgets import QApplication
    import time
    t = time.time()
    while (win._worker is None or win._worker.isRunning() or not win.btn_run.isEnabled()) \
            and time.time() - t < 60:
        QApplication.processEvents()
        time.sleep(0.01)
    QApplication.processEvents()


def test_gui_runs_analysis_and_remembers_paths(gui, tmp_path):
    root = tmp_path / "견적서"
    root.mkdir()
    (root / "깨진.xlsx").write_bytes(b"not a zip")
    win = gui.AnalyzeWindow()
    win.ed_folder.setText(str(root))
    win.rb_all.setChecked(True)
    win._run()
    _wait(win)
    assert win._last_out and os.path.isfile(win._last_out)
    assert os.path.dirname(win._last_out) == str(tmp_path)               # 견적서 폴더 옆
    assert "견적분석_전체_" in os.path.basename(win._last_out)
    assert win.btn_open.isEnabled() and win.lbl_status.text().startswith("완료")
    again = gui.AnalyzeWindow()                                         # 다음에 열면 기억한 폴더
    assert again.ed_folder.text() == str(root)


def test_gui_period_choices(gui):
    from PySide6.QtCore import QDate
    win = gui.AnalyzeWindow()
    win.rb_year.setChecked(True)
    win.sp_year.setValue(2025)
    start, end, tag = win.period()
    assert (start.year, start.month, start.day, end.month, end.day, tag) == (2025, 1, 1, 12, 31, "2025")
    win.rb_range.setChecked(True)
    assert win.de_from.isEnabled() and not win.sp_year.isEnabled()
    win.de_from.setDate(QDate(2026, 3, 1))
    win.de_to.setDate(QDate(2026, 2, 1))                                # 거꾸로 골라도
    start, end, tag = win.period()
    assert (start.month, end.month, tag) == (2, 3, "260201-260301")


def test_gui_asks_for_folder(gui, monkeypatch):
    shown = []
    monkeypatch.setattr(gui.QMessageBox, "warning", lambda *a: shown.append(a[2]))
    win = gui.AnalyzeWindow()
    win.ed_folder.setText("")
    win._run()
    assert shown and win._worker is None
