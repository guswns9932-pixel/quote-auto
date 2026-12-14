"""견적서작성: 보증기간이 사양서·갑지에 반영되는지, 옵션 '통신모듈' 이 입고검수확인서에 들어가는지."""
import os

import pytest
from openpyxl import load_workbook
from openpyxl.worksheet.formula import ArrayFormula

from test_quote_golden import env, _item  # noqa: F401  (env 는 픽스처)

import core
import quote_fingerprint


def _cell(path, sheet, ref):
    return load_workbook(path)[sheet][ref].value


# ── 보증기간 ─────────────────────────────────────────────────
def test_domestic_writes_warranty_to_spec_sheet(env):
    io, st = env["io"], env["state"]
    st.warranty_years = 3
    path = io.generate_quote(st, "국내", env["items"], env["rd"])
    assert _cell(path, "사양서", "G8") == "3 Year after delivery"
    assert quote_fingerprint.read_props(path)["warranty"] == "3"


def test_default_warranty_keeps_spec_sheet_as_before(env, quote_template):
    io, st = env["io"], env["state"]
    path = io.generate_quote(st, "국내", env["items"], env["rd"])          # 기본 2년
    assert _cell(path, "사양서", "G8") == _cell(quote_template, "사양서", "G8") == "2 Year after delivery"


def test_batch_writes_warranty_to_every_quote(env):
    io, st = env["io"], env["state"]
    st.warranty_years = 5
    res = io.generate_quote_multi(st, env["items"], [dict(env["rd"], Z="A1"), dict(env["rd"], Z="A2")])
    assert [_cell(p, "사양서", "G8") for _rd, p, _e in res] == ["5 Year after delivery"] * 2


def test_cover_uses_the_warranty_written_in_the_quotes(env, tmp_path):
    io, st = env["io"], env["state"]
    st.warranty_years = 3
    a = io.generate_quote(st, "국내", env["items"], dict(env["rd"], Z="A1"))
    b = io.generate_quote(st, "국내", env["items"], dict(env["rd"], Z="A2"))
    assert io.source_warranties([a, b]) == {3: 2}
    st.warranty_years = 2                                   # 프로그램을 다시 켜서 옵션이 초기화된 상황
    page_warranty = next(iter(io.source_warranties([a, b])))
    out, failed = io.generate_cover(st.template_path, os.path.dirname(a), [a, b],
                                    warranty_years=page_warranty)
    assert failed == [] and _cell(out, "견적서 갑지", "I12") == "3 Year after delivery"


def test_source_warranties_skips_old_files_and_counts(env, tmp_path):
    io, st = env["io"], env["state"]
    st.warranty_years = 2
    a = io.generate_quote(st, "국내", env["items"], dict(env["rd"], Z="A1"))
    st.warranty_years = 4
    b = io.generate_quote(st, "국내", env["items"], dict(env["rd"], Z="A2"))
    old = tmp_path / "예전.xlsx"
    load_workbook(st.template_path).save(old)                # 기록이 없는 파일
    assert io.source_warranties([a, b, str(old)]) == {2: 1, 4: 1}


# ── 통신모듈 ─────────────────────────────────────────────────
def test_comm_module_text_order_and_separator():
    assert core.comm_module_text([]) == ""
    assert core.comm_module_text(["IMS", "D/A"]) == "D/A, IMS"              # 고른 순서와 상관없이
    assert core.comm_module_text(["LEP", "IMS", "D/A"]) == "D/A, LEP, IMS"


def test_comm_module_written_to_incoming_sheet(env):
    io, st = env["io"], env["state"]
    st.comm_modules = ["IMS", "D/A"]
    path = io.generate_quote(st, "국내", env["items"], env["rd"])
    assert _cell(path, "입고검수확인서", "D35") == "D/A, IMS"
    ws = load_workbook(path)["입고검수확인서"]
    assert not ws.row_dimensions[35].hidden


def test_no_comm_module_keeps_the_automatic_formula(env, quote_template):
    io, st = env["io"], env["state"]
    path = io.generate_quote(st, "국내", env["items"], env["rd"])
    got, want = _cell(path, "입고검수확인서", "D35"), _cell(quote_template, "입고검수확인서", "D35")
    assert isinstance(want, ArrayFormula) and isinstance(got, ArrayFormula) and got.text == want.text


def test_pump_only_hides_comm_module_row(env):
    io, st = env["io"], env["state"]
    st.comm_modules = ["LEP"]
    pump = [i for i in env["items"] if i["cat"] == "PUMP"]
    ws = load_workbook(io.generate_quote(st, "국내", pump, env["rd"]))["입고검수확인서"]
    assert ws.row_dimensions[35].hidden


def test_comm_module_counts_for_duplicate_check_only_when_chosen(env):
    st, rd, items = env["state"], env["rd"], env["items"]
    plain = quote_fingerprint.make("국내", rd, items, st)
    st.comm_modules = []
    assert quote_fingerprint.make("국내", rd, items, st) == plain           # 안 고르면 예전 지문 그대로
    st.comm_modules = ["D/A"]
    assert quote_fingerprint.make("국내", rd, items, st) != plain


# ── 화면 ─────────────────────────────────────────────────────
@pytest.fixture()
def page(tmp_path, monkeypatch):
    pytest.importorskip("PySide6.QtWidgets")
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtCore import QSettings
    from PySide6.QtWidgets import QApplication, QMessageBox
    QSettings.setPath(QSettings.IniFormat, QSettings.UserScope, str(tmp_path / "settings"))
    app = QApplication.instance() or QApplication([])
    monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: QMessageBox.Ok)
    import page_quote
    p = page_quote.QuoteBuilderPage()
    yield p
    p.close(); p.deleteLater(); app.processEvents()


def test_comm_module_dialog(page, monkeypatch):
    from PySide6.QtWidgets import QCheckBox, QDialog
    pick = {"names": ["IMS", "LEP"], "accept": True}

    def fake_exec(dlg):
        for chk in dlg.findChildren(QCheckBox):
            chk.setChecked(chk.text() in pick["names"])
        return QDialog.Accepted if pick["accept"] else QDialog.Rejected
    monkeypatch.setattr(QDialog, "exec", fake_exec)

    page._change_comm_module()
    assert page.state.comm_modules == ["LEP", "IMS"]
    assert page.lbl_comm_module_disp.text() == "LEP, IMS"
    assert [c.text() for c in page._comm_dialog.findChildren(QCheckBox)] == ["D/A", "LEP", "IMS"]

    pick.update(names=[], accept=False)                     # 취소하면 그대로
    page._change_comm_module()
    assert page.state.comm_modules == ["LEP", "IMS"]

    pick.update(names=[], accept=True)                      # 전부 끄면 자동(미기입)
    page._change_comm_module()
    assert page.state.comm_modules == [] and page.lbl_comm_module_disp.text() == "-"


def test_cover_warranty_choice(page, monkeypatch):
    import excel_io
    from PySide6.QtWidgets import QMessageBox
    page.state.warranty_years = 2
    found = {}
    monkeypatch.setattr(excel_io, "source_warranties", lambda paths: dict(found))
    assert page._cover_warranty(["a"]) == 2                 # 기록 없음 → 지금 옵션 값
    found.update({3: 2})
    assert page._cover_warranty(["a"]) == 3                 # 하나로 같음 → 그 값

    found.update({5: 1})                                    # 서로 다름 → 묻는다
    press = {"text": "5년"}

    def fake_exec(box):
        box._clicked = next(b for b in box.buttons() if b.text() == press["text"])
        return 0
    monkeypatch.setattr(QMessageBox, "exec", fake_exec)
    monkeypatch.setattr(QMessageBox, "clickedButton", lambda box: box._clicked)
    assert page._cover_warranty(["a"]) == 5
    press["text"] = "취소"
    assert page._cover_warranty(["a"]) is None
