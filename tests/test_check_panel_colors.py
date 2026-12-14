"""생성 전 점검 목록 — Windows 테마(선택 색·다크 모드)와 상관없이 글자가 보여야 한다."""
import os

import pytest

pytest.importorskip("PySide6.QtWidgets")
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QPoint, Qt
from PySide6.QtGui import QColor, QPalette
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

import quote_review as rv


@pytest.fixture()
def panel():
    app = QApplication.instance() or QApplication([])
    old = app.palette()
    # Windows 11 + 다크 모드처럼: 선택 바탕·글자가 모두 흰색, 창 바탕은 검정
    pal = QPalette(old)
    for role, color in ((QPalette.Highlight, "#FFFFFF"), (QPalette.HighlightedText, "#FFFFFF"),
                        (QPalette.Window, "#202020"), (QPalette.Base, "#202020"),
                        (QPalette.Text, "#FFFFFF"), (QPalette.WindowText, "#FFFFFF")):
        pal.setColor(role, QColor(color))
    app.setPalette(pal)
    from quote_panels import CheckPanel
    p = CheckPanel()
    p.resize(320, 400)
    review = rv.Review(qtype="국내", ch=3)
    review.checks = [rv.Check(rv.YELLOW, "Gate Valve 수량 6 ≠ 3CH", spec="Gate Valve"),
                     rv.Check(rv.RED, "일괄 생성: Q-Code 가 다른 행 — 아주 긴 문장이 여러 줄로 줄바꿈되어도 "
                                      "높이가 맞게 잡혀야 합니다 " * 2)]
    p.show_review(review)
    p.show()
    app.processEvents()
    yield p
    p.close()
    app.setPalette(old)


def _dark_pixels(panel, row):
    img = panel.list.viewport().grab(panel.list.visualItemRect(panel.list.item(row))).toImage()
    return sum(1 for x in range(img.width()) for y in range(img.height())
               if QColor(img.pixel(x, y)).lightness() < 120)


def test_text_stays_visible_after_click(panel):
    picked = []
    panel.pickSpec.connect(picked.append)
    before = _dark_pixels(panel, 0)
    rect = panel.list.visualItemRect(panel.list.item(0))
    QTest.mouseClick(panel.list.viewport(), Qt.LeftButton, pos=rect.center())
    QApplication.processEvents()
    assert picked == ["Gate Valve"]                       # 누르면 그대로 이동한다
    assert panel.list.selectedItems() == []               # 선택 색(테마)을 쓰지 않는다
    assert before > 30 and _dark_pixels(panel, 0) > 30    # 글자가 그대로 보인다


def test_tone_background_is_painted_and_wrapped_height_fits(panel):
    item = panel.list.item(0)
    img = panel.list.viewport().grab(panel.list.visualItemRect(item)).toImage()
    assert QColor(img.pixel(2, img.height() // 2)).name() in ("#fff4cf", "#fcf0cb")   # 노랑 바탕(마우스 올림 포함)
    long_rect = panel.list.visualItemRect(panel.list.item(1))
    assert long_rect.height() > panel.list.visualItemRect(item).height() * 2   # 여러 줄이면 높이도 커진다
