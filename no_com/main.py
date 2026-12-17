"""
main.py
=======
런처 — 앱별 버튼만 가진 얇은 창.

각 앱(견적서작성·전자서명)은 별도 exe
(`<런처이름>_quote.exe` 등)로 떠서 자기에게 필요한 모듈만 임포트한다.
런처는 PySide6 와 업데이트 안내만 쓰므로 openpyxl·fitz·PIL·selenium 을 싣지
않고, 그래서 첫 실행이 빠르다. 개발 환경(비 frozen)에서는 run_*.py 를 직접 실행한다.
"""

from __future__ import annotations

import logging
import os
import subprocess
import sys
from typing import Optional

from PySide6.QtCore import Qt, QEvent, QRect
from PySide6.QtGui import QColor, QFont, QPainter, QPixmap
from PySide6.QtWidgets import (
    QApplication, QDialog, QHBoxLayout, QLabel, QMainWindow, QMessageBox,
    QPushButton, QScrollArea, QScrollBar, QSizePolicy, QSplashScreen,
    QTabBar, QTabWidget, QVBoxLayout, QWidget,
)

import app_settings
from app_boot import _setup_exception_hook, _setup_logging
from widgets import tint_button

logger = logging.getLogger("QuoteApp")


# ──────────────────────────────────────────────
# 앱 실행 (앱마다 별도 프로세스 / 별도 exe)
# ──────────────────────────────────────────────
# 키: 런처 버튼 → (라벨, exe 접미사, 개발 환경 스크립트)
# frozen 일 때:
#   · 기본 빌드(exe 하나에 전부)면 자기 자신을 "--<접미사>" 인자로 다시 실행한다.
#   · 앱별 exe 빌드면 같은 폴더의 "<런처이름>_<접미사>.exe", 없으면 옆 폴더
#     "../<런처이름>_<접미사>/<런처이름>_<접미사>.exe" 를 실행한다.
_APPS = {
    "quote":  ("견적서작성",        "quote",  "run_quote.py"),
    "esign":  ("전자서명",          "esign",  "run_esign.py"),
}

# subprocess.Popen 은 자식이 창을 띄울 때까지 기다리지 않고 즉시 반환한다.
# 창이 뜨기 전에 버튼을 여러 번 누르면 프로세스가 계속 늘어나므로, 마지막으로
# 띄운 프로세스가 아직 살아 있으면(poll() is None) 새로 띄우지 않는다.
_launched_procs: dict = {}

# exe 하나에 런처와 앱 전부가 든 빌드에서만 True. 그 빌드의 진입점이 런처를 띄우기
# 직전에 켠다. 앱별 exe 빌드에서는 런처가 main.py 로 바로 시작하므로 False 로 남는다.
ALL_IN_ONE = False


def _app_command(key: str) -> tuple:
    """(실행 명령, 존재해야 하는 파일 경로).

    exe 하나에 전부 든 빌드면 자기 자신을 "--<접미사>" 로 다시 실행하고,
    앱별 exe 빌드면 같은 폴더(--split) 또는 옆 폴더(--app)의 exe 를 쓴다."""
    _label, suffix, script = _APPS[key]
    if getattr(sys, "frozen", False):
        exe = os.path.abspath(sys.executable)
        if ALL_IN_ONE:                     # 이 exe 가 앱 전부를 품고 있다
            return [exe, f"--{suffix}"], exe
        stem = os.path.splitext(os.path.basename(exe))[0]
        name = f"{stem}_{suffix}"
        here = os.path.dirname(exe)
        sibling = os.path.join(here, name + ".exe")
        if os.path.exists(sibling):
            return [sibling], sibling
        apart = os.path.join(os.path.dirname(here), name, name + ".exe")
        if os.path.exists(apart):
            return [apart], apart
        return [sibling], sibling          # 없으면 호출한 쪽이 '실행 파일 없음' 을 알린다
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), script)
    return [sys.executable, path], path


def _launch_app(key: str, parent: Optional[QWidget] = None) -> None:
    label = _APPS[key][0]
    proc = _launched_procs.get(key)
    if proc is not None and proc.poll() is None:
        logger.info("%s가 이미 실행 중이라 재실행을 건너뜀", label)
        return
    cmd, must_exist = _app_command(key)
    if not os.path.exists(must_exist):
        logger.error("%s 실행 파일 없음: %s", label, must_exist)
        QMessageBox.critical(parent, f"{label} 오류",
                             f"실행 파일을 찾을 수 없습니다.\n{must_exist}")
        return
    try:
        _launched_procs[key] = subprocess.Popen(cmd)
    except Exception as e:
        logger.error("%s 실행 실패", label, exc_info=True)
        QMessageBox.critical(parent, f"{label} 오류", f"실행할 수 없습니다.\n{e}")


# ──────────────────────────────────────────────
# 업데이트 안내 — 굵직한 변경사항만, 실행할 때마다
# ──────────────────────────────────────────────
# id 앞 10자(YYYY-MM-DD)를 날짜로 그대로 쓴다. 자잘한 버그 수정·성능
# 개선·내부 리팩터링은 이 목록에 올리지 않는다 — 사용자가 체감할 만한
# 기능 추가/변경만 적는다.
#
# desc 는 한 문장, 60자 이내. 어떻게 구현했는지·조건이 무엇인지는 쓰지
# 않고 사용자가 뭘 할 수 있게 됐는지만 적는다. 한 번에 여러 개를 바꿨어도
# 나열하지 말고 가장 체감되는 것 하나로 줄인다.
# app: 어느 런처 버튼(앱)의 소식인지. 업데이트 안내 창에서 앱별 탭으로
# 나눠 보여주는 데 쓴다. "launcher"는 특정 앱 하나가 아니라 런처 자체
# 또는 여러 앱에 걸친 변경사항.
WHATS_NEW = [
    {
        "id": "2026-08-05-window-split",
        "app": "quote",
        "title": "창 분리 + 컬럼 확장",
        "desc": "견적서작성 창을 독립 창으로 분리하고 Rack/Maker/설비/5D 컬럼을 추가했습니다.",
    },
    {
        "id": "2026-08-26-submit-excel",
        "app": "quote",
        "title": "제출용 엑셀 생성 기능 추가",
        "desc": "갑지에서 갑지DATA 시트만 추출해 제출용 파일을 바로 만들 수 있습니다.",
    },
    {
        "id": "2026-09-01-autoload-template",
        "app": "quote",
        "title": "통합양식 자동 로드",
        "desc": "마지막에 쓴 통합양식·출력 폴더를 다음 실행 때 자동으로 불러옵니다.",
    },
    {
        "id": "2026-09-01-credit-fix",
        "app": "quote",
        "title": "Credit 계산 정확도 개선",
        "desc": "Pump/Rack Credit이 사양서·갑지 금액에 정확히 반영되도록 계산 방식을 바로잡았습니다.",
    },
    {
        "id": "2026-09-02-esign-speed",
        "app": "esign",
        "title": "전자서명 속도·편의성 개선",
        "desc": "PDF 저장 중에도 창이 멈추지 않고, 비밀번호는 한 번만 입력하면 됩니다.",
    },
    {
        "id": "2026-09-02-options-panel-redesign",
        "app": "quote",
        "title": "옵션 패널 2단 구조로 재정리",
        "desc": "Credit·보증기간·투자자·견적서 타입을 항목별로 나누고 적용 상태를 바로 보여줍니다.",
    },
    {
        "id": "2026-09-02-spec-hardcode-options",
        "app": "quote",
        "title": "사양서 입력 옵션 추가",
        "desc": "설비수량·실반입라인·Exh Size를 입력하면 국내 견적서에 자동으로 채워집니다.",
    },
    {
        "id": "2026-09-04-5d-object-gen",
        "app": "quote",
        "title": "5D Object 생성 버튼 추가",
        "desc": "STEP5에 담은 RACK 품목을 통합양식 코드매핑 시트에 바로 저장합니다.",
    },
    {
        "id": "2026-09-07-launcher-dedup",
        "app": "launcher",
        "title": "런처 버튼 중복 실행 방지",
        "desc": "런처 버튼을 여러 번 눌러도 창이 하나만 뜹니다.",
    },
    {
        "id": "2026-09-15-quote-output-slim",
        "app": "quote",
        "title": "견적서 파일 용량 감소",
        "desc": "견적서 파일에서 내부 단가표 등을 빼 용량이 1MB에서 80KB로 줄었습니다.",
    },
    {
        "id": "2026-09-16-esign-load-speed",
        "app": "esign",
        "title": "문서 로드 속도 개선",
        "desc": "엑셀을 불러와 미리보기가 뜨기까지 걸리는 시간이 절반으로 줄었습니다.",
    },
    {
        "id": "2026-09-16-pump-dup-fix",
        "app": "quote",
        "title": "PUMP 중복 담김 방지",
        "desc": "같은 PUMP 품목을 두 번 담아 견적금액이 배로 나가는 문제를 막았습니다.",
    },
    {
        "id": "2026-10-18-split-apps",
        "app": "launcher",
        "title": "앱별 분리로 빠른 실행",
        "desc": "각 앱이 따로 실행되어 첫 실행이 빨라졌습니다.",
    },
    {
        "id": "2026-11-13-cover-speed",
        "app": "quote",
        "title": "갑지 생성 속도 개선",
        "desc": "갑지를 만들 때 Excel을 띄우지 않아 훨씬 빨리 끝납니다.",
    },
    {
        "id": "2026-11-13-esign-rebuild",
        "app": "esign",
        "title": "전자서명 새 단장",
        "desc": "서명한 PDF가 선명해지고, 쪽 미리보기에서 서명 여부를 한눈에 봅니다.",
    },    {
        "id": "2026-11-14-quote-overseas-header",
        "app": "quote",
        "title": "미국·중국 견적서 입력 확대",
        "desc": "옵션창에서 Quote number·PR 등을 넣고, 투자자·보증기간도 반영됩니다.",
    },    {
        "id": "2026-11-15-quote-review-panels",
        "app": "quote",
        "title": "견적 구성 한눈에 보기",
        "desc": "담은 품목을 도식과 금액으로 미리 보고, 빠진 것을 생성 전에 확인합니다.",
    },    {
        "id": "2026-11-17-quote-cn-cover",
        "app": "quote",
        "title": "중국 갑지 생성",
        "desc": "중국 옵션창의 '중국갑지'로 중국 견적서들을 갑지 한 장에 모읍니다.",
    },    {
        "id": "2026-11-23-quote-review-rules",
        "app": "quote",
        "title": "견적 검토 강화",
        "desc": "PUMP·Rack 수량이 어긋나거나 같은 견적서를 다시 만들면 미리 알려줍니다.",
    },
    {
        "id": "2026-11-24-quote-template-per-pc",
        "app": "quote",
        "title": "PC별 통합양식 기억",
        "desc": "PC마다 마지막에 쓴 통합양식을 따로 기억해 자동으로 불러옵니다.",
    },
    {
        "id": "2026-12-01-quote-open-folder",
        "app": "quote",
        "title": "생성 폴더 바로 열기",
        "desc": "견적서·갑지를 만든 뒤 저장된 폴더를 바로 열 수 있습니다.",
    },
    {
        "id": "2026-12-07-esign-security-block",
        "app": "esign",
        "title": "보안 프로그램 차단 개선",
        "desc": "견적서를 여러 개 불러와도 보안 프로그램에 막히지 않도록 고쳤습니다.",
    },
    {
        "id": "2026-12-07-quote-comm-module",
        "app": "quote",
        "title": "통신모듈 옵션 추가",
        "desc": "옵션에서 통신모듈(D/A·LEP·IMS)을 골라 입고검수확인서에 넣을 수 있습니다.",
    },
    {
        "id": "2026-12-07-quote-list-delete",
        "app": "quote",
        "title": "견적서 LIST에서 삭제",
        "desc": "견적서 LIST에서 우클릭이나 Delete 키로 파일을 바로 지울 수 있습니다.",
    },
    {
        "id": "2026-12-08-quote-list-pump",
        "app": "quote",
        "title": "견적서 LIST에 PUMP 표시",
        "desc": "견적서 LIST에서 PUMP 모델과 만든 시각을 보고 PUMP로 찾을 수 있습니다.",
    },
    {
        "id": "2026-12-14-batch-qcode-check",
        "app": "quote",
        "title": "일괄 생성 Q-Code 확인",
        "desc": "여러 건을 한 번에 만들 때 Q-Code·수량이 다른 행을 미리 알려줍니다.",
    },
    {
        "id": "2026-12-17-request-groups",
        "app": "quote",
        "title": "같은 견적 묶어 보기",
        "desc": "의뢰 목록에서 같은 견적일 행을 묶어 보고 한 번에 체크할 수 있습니다.",
    },
    {
        "id": "2026-12-17-check-jump",
        "app": "quote",
        "title": "점검 항목 눌러서 수정",
        "desc": "생성 전 점검 항목을 누르면 해당 품목이나 입력창으로 바로 갑니다.",
    },
]


def _entry_date(entry: dict) -> str:
    """id 앞 10자를 날짜(YYYY-MM-DD)로 뽑아낸다."""
    return entry["id"][:10]


# 앱별 탭 표시 이름. 런처 버튼과 같은 이름을 써서 어느 버튼 소식인지
# 바로 알아볼 수 있게 한다. "launcher"는 버튼이 따로 없는 공용 탭.
_APP_TAB_LABELS = {
    "quote": "견적서작성",
    "esign": "전자서명",
    "launcher": "런처",
}


class _WhatsNewDialog(QDialog):
    """굵직한 업데이트 안내 — 앱별 탭으로 나눠 보여준다.
    탭/스크롤바가 아닌 곳을 클릭하거나 X를 누르면 바로 닫힌다."""

    def __init__(self, entries: list, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("업데이트 소식")
        self.setFixedSize(460, 480)
        self.setWindowModality(Qt.ApplicationModal)

        # 앱별로 묶고, 각 그룹 안에서는 최신순(내림차순) 정렬.
        by_app: dict[str, list] = {}
        for e in entries:
            by_app.setdefault(e.get("app", "launcher"), []).append(e)
        for group in by_app.values():
            group.sort(key=_entry_date, reverse=True)

        # 탭 순서: 가장 최근에 업데이트된 앱이 맨 앞(기본 선택 탭)에 오게.
        app_keys = sorted(by_app.keys(), key=lambda a: _entry_date(by_app[a][0]),
                          reverse=True)
        latest_date = max(_entry_date(e) for e in entries) if entries else ""

        v = QVBoxLayout(self)
        v.setContentsMargins(20, 18, 20, 14)
        v.setSpacing(10)

        head = QLabel(f"새로워진 점  <span style='color:#888; font-weight:normal; "
                      f"font-size:11px;'>(최근 업데이트: {latest_date})</span>")
        head.setTextFormat(Qt.RichText)
        hf = head.font(); hf.setPointSize(13); hf.setBold(True); head.setFont(hf)
        v.addWidget(head)

        tabs = QTabWidget()
        v.addWidget(tabs, 1)
        for app_key in app_keys:
            tabs.addTab(self._build_tab(by_app[app_key]),
                       _APP_TAB_LABELS.get(app_key, app_key))

        hint = QLabel("탭을 눌러 다른 앱 소식도 볼 수 있습니다 · 그 외 클릭하면 닫힙니다")
        hint.setStyleSheet("color: #999; font-size: 10px;")
        hint.setAlignment(Qt.AlignRight)
        v.addWidget(hint)

        # 배경이든 라벨 위든 어디를 클릭해도 닫히게 한다 — 단, 탭 헤더나
        # 스크롤바를 클릭한 거라면 그 조작(탭 전환/스크롤)이 되게 둔다.
        # Qt 마우스 이벤트는 부모로 자동 전파되지 않으므로, 다이얼로그와
        # 모든 자식 위젯에 이벤트 필터를 직접 걸어 가로챈다.
        # (창의 X 버튼은 창 관리자 기본 동작으로 이미 닫힘 — 별도 처리 불필요)
        self.installEventFilter(self)
        for w in self.findChildren(QWidget):
            w.installEventFilter(self)

    @staticmethod
    def _build_tab(group_entries: list) -> QWidget:
        """앱 한 개 분량의 항목 목록을 스크롤 가능한 탭 페이지로 만든다."""
        content = QWidget()
        cv = QVBoxLayout(content)
        cv.setContentsMargins(4, 8, 4, 8)
        cv.setSpacing(12)
        for e in group_entries:
            item = QLabel(
                f"<b>• [{_entry_date(e)}] {e['title']}</b><br>"
                f"<span style='color:#555;'>{e['desc']}</span>"
            )
            item.setTextFormat(Qt.RichText)
            item.setWordWrap(True)
            cv.addWidget(item)
        cv.addStretch(1)

        scroll = QScrollArea()
        scroll.setWidget(content)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QScrollArea.NoFrame)
        return scroll

    def eventFilter(self, obj, event) -> bool:
        if event.type() == QEvent.MouseButtonPress:
            if isinstance(obj, (QTabBar, QScrollBar)):
                return super().eventFilter(obj, event)
            self.accept()
            return True
        return super().eventFilter(obj, event)


def _show_whats_new(parent: QWidget) -> None:
    """굵직한 업데이트 안내. 실행할 때마다 전체 목록을 보여준다."""
    if not WHATS_NEW:
        return
    _WhatsNewDialog(WHATS_NEW, parent).exec()
    # 가장 최근에 본 업데이트 일자를 기록(참고용 — 노출 여부와는 무관).
    latest_id = max(e["id"] for e in WHATS_NEW)
    app_settings.set_str(app_settings.Key.LAST_SEEN_UPDATE, latest_id)


# ──────────────────────────────────────────────
# 스플래시 스크린
# ──────────────────────────────────────────────
def _make_splash_pix() -> QPixmap:
    pix = QPixmap(520, 200)
    pix.fill(QColor("#1565C0"))
    p = QPainter(pix)

    p.setPen(QColor("#FFFFFF"))
    f = QFont("Malgun Gothic", 20)
    f.setBold(True)
    p.setFont(f)
    p.drawText(QRect(0, 55, 520, 65), Qt.AlignCenter, app_settings.APP_TITLE)

    p.setPen(QColor("#BBDEFB"))
    f2 = QFont("Malgun Gothic", 11)
    p.setFont(f2)
    p.drawText(QRect(0, 130, 520, 40), Qt.AlignCenter, "초기화 중…")
    p.drawText(QRect(0, 165, 505, 28), Qt.AlignRight | Qt.AlignVCenter,
               f"ver.{app_settings.APP_VERSION}")

    p.end()
    return pix


# ──────────────────────────────────────────────
# 런처 윈도우 (메인)
# ──────────────────────────────────────────────
class MainWindow(QMainWindow):
    """앱별 버튼으로 각 앱을 별도 프로세스로 띄우는 런처."""

    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle(app_settings.APP_TITLE_FULL)
        self.setFixedSize(340, 198)
        app_settings.restore_geometry("MainWindow", self)

        central = QWidget()
        self.setCentralWidget(central)
        v = QVBoxLayout(central)
        v.setContentsMargins(30, 30, 30, 30)
        v.setSpacing(18)

        for key, color in [("quote", "#BBDEFB"), ("esign", "#C8E6C9")]:
            btn = QPushButton(_APPS[key][0])
            btn.setMinimumHeight(60)
            f = btn.font(); f.setPointSize(14); f.setBold(True); btn.setFont(f)
            tint_button(btn, color)
            v.addWidget(btn)
            btn.clicked.connect(lambda _=False, k=key: _launch_app(k, self))

    def closeEvent(self, event) -> None:
        # 각 앱은 독립 프로세스라 런처를 닫아도 계속 실행된다.
        app_settings.save_geometry("MainWindow", self)
        super().closeEvent(event)


# ──────────────────────────────────────────────
# 진입점
# ──────────────────────────────────────────────
def main() -> None:
    _setup_logging()
    _setup_exception_hook()
    logger.info("런처 시작")

    app = QApplication(sys.argv)
    f = app.font()
    f.setFamily("Malgun Gothic")
    app.setFont(f)

    # 스플래시: 창이 보이기 전에 즉시 표시
    splash = QSplashScreen(_make_splash_pix(), Qt.WindowStaysOnTopHint)
    splash.show()
    app.processEvents()

    window = MainWindow()
    splash.finish(window)
    window.show()
    _show_whats_new(window)
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
