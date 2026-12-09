"""
widgets.py
==========
재사용 가능한 커스텀 Qt 위젯 모음.
비즈니스 로직 없음 – 순수 UI 컴포넌트.
"""

from __future__ import annotations

import logging
import os
import subprocess
import sys
from typing import Callable, List, Optional, Sequence, Tuple

from PySide6.QtCore import Qt, QTimer, QPointF, QMimeData, QUrl
from PySide6.QtGui import (
    QAction, QBrush, QColor, QDesktopServices, QDrag, QKeySequence, QPixmap, QShortcut,
)
from PySide6.QtWidgets import (
    QAbstractItemView, QApplication, QCheckBox, QDialog,
    QDialogButtonBox, QGraphicsPixmapItem, QGraphicsScene,
    QGraphicsView, QHBoxLayout, QLabel, QLineEdit, QMenu,
    QMessageBox, QPushButton, QScrollBar,
    QSizePolicy, QTableWidget, QTableWidgetItem, QVBoxLayout,
    QWidget, QFrame,
)

from core import fmt_krw, s, to_float

logger = logging.getLogger("QuoteApp")


# ══════════════════════════════════════════════
# 생성물 폴더 열기
# ══════════════════════════════════════════════

def folder_target(paths: Sequence[str]) -> str:
    """생성물들을 보여 줄 곳. 파일 하나면 그 파일, 한 폴더에 여럿이면 그 폴더,
    여러 폴더로 나뉘었으면 그 폴더들을 모두 담은 상위 폴더."""
    paths = [p for p in paths if p]
    if not paths:
        return ""
    if len(paths) == 1:
        return paths[0]
    dirs = {os.path.dirname(os.path.abspath(p)) for p in paths}
    if len(dirs) == 1:
        return dirs.pop()
    try:
        return os.path.commonpath(sorted(dirs))
    except ValueError:              # 드라이브가 서로 다르다
        return sorted(dirs)[0]


def open_in_explorer(target: str) -> bool:
    """탐색기로 연다. 파일이면 그 파일이 선택된 채로 폴더를, 폴더면 그 폴더를 연다."""
    if not target:
        return False
    target = os.path.normpath(target)
    try:
        if os.path.isfile(target):
            if sys.platform == "win32":
                subprocess.Popen(["explorer", "/select,", target])
                return True
            target = os.path.dirname(target)
        if not os.path.isdir(target):
            return False
        if sys.platform == "win32":
            os.startfile(target)
            return True
        return QDesktopServices.openUrl(QUrl.fromLocalFile(target))
    except Exception:
        logger.warning("폴더 열기 실패: %s", target, exc_info=True)
        return False


def done_with_folder(parent: Optional[QWidget], title: str, text: str,
                     target: str, warning: bool = False) -> None:
    """완료 안내창 — [확인] 옆에 [폴더 열기] 를 둔다. 누르면 생성물이 있는 폴더를 연다."""
    box = QMessageBox(QMessageBox.Warning if warning else QMessageBox.Information,
                      title, text, QMessageBox.Ok, parent)
    btn = box.addButton("폴더 열기", QMessageBox.ActionRole) if target else None
    box.setDefaultButton(QMessageBox.Ok)
    box.exec()
    if btn is not None and box.clickedButton() is btn:
        if not open_in_explorer(target):
            QMessageBox.warning(parent, "폴더 열기", f"폴더를 열 수 없습니다.\n{target}")


# ══════════════════════════════════════════════
# 공통 팩토리
# ══════════════════════════════════════════════

def labeled_frame(title: str, min_h: int = 80) -> QFrame:
    """
    제목 레이블이 달린 Box-테두리 QFrame을 만들어 반환.
    내부 layout: QVBoxLayout (title이 첫 번째 위젯).
    """
    frame = QFrame()
    frame.setFrameShape(QFrame.Box)
    frame.setLineWidth(2)
    frame.setMinimumHeight(min_h)

    layout = QVBoxLayout(frame)
    layout.setContentsMargins(12, 12, 12, 12)
    layout.setSpacing(8)

    lbl = QLabel(title)
    lbl.setAlignment(Qt.AlignHCenter | Qt.AlignTop)
    font = lbl.font()
    font.setPointSize(12)
    font.setBold(True)
    lbl.setFont(font)
    lbl.setFixedHeight(32)
    lbl.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
    layout.addWidget(lbl, 0, Qt.AlignTop)
    return frame


def bold_label(text: str, size: int = 12) -> QLabel:
    lbl = QLabel(text)
    f = lbl.font()
    f.setPointSize(size)
    f.setBold(True)
    lbl.setFont(f)
    return lbl


def tint_button(btn: QPushButton, bg: str) -> None:
    """버튼에 파스텔 배경색 + hover 어둡게 + disabled 회색 적용."""
    r = max(0, int(bg[1:3], 16) - 28)
    g = max(0, int(bg[3:5], 16) - 28)
    b = max(0, int(bg[5:7], 16) - 28)
    hover = f"#{r:02X}{g:02X}{b:02X}"
    btn.setStyleSheet(
        f"QPushButton {{ background-color: {bg}; border: 1px solid #bbb; border-radius: 4px; padding: 2px 6px; }}"
        f"QPushButton:hover {{ background-color: {hover}; }}"
        f"QPushButton:disabled {{ background-color: #E0E0E0; color: #999; }}"
    )


def info_label(text: str) -> QLabel:
    lbl = QLabel(text)
    lbl.setTextFormat(Qt.PlainText)
    lbl.setWordWrap(False)
    lbl.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
    lbl.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
    lbl.setMinimumHeight(20)
    f = lbl.font()
    f.setFamily("Malgun Gothic")
    f.setPointSize(9)
    lbl.setFont(f)
    return lbl


# ══════════════════════════════════════════════
# 드래그 지원 품목 테이블 (STEP4)
# ══════════════════════════════════════════════

class DraggableItemsTable(QTableWidget):
    """
    규격/단가 2컬럼 테이블.
    행을 드래그하면 "규격\t단가" 텍스트를 mime 데이터로 전달.
    """

    def startDrag(self, _supported) -> None:
        rows = self.selectionModel().selectedRows()
        if not rows:
            return
        r = rows[0].row()
        spec_it  = self.item(r, 0)
        price_it = self.item(r, 1)
        if not spec_it:
            return
        mime = QMimeData()
        mime.setText(f"{spec_it.text().strip()}\t{price_it.text().strip() if price_it else '0'}")
        drag = QDrag(self)
        drag.setMimeData(mime)
        drag.exec(Qt.CopyAction)


# ══════════════════════════════════════════════
# 드롭 지원 견적 테이블 (STEP5)
# ══════════════════════════════════════════════

class DroppableQuoteTable(QTableWidget):
    """
    드래그앤드롭으로 품목을 받아 콜백을 호출하는 테이블.
    drop_callback(spec: str, unit_price: float)
    """

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.drop_callback: Optional[Callable[[str, float], None]] = None
        self.setAcceptDrops(True)
        self.setDragDropMode(QAbstractItemView.DropOnly)

    def dragEnterEvent(self, e):
        e.acceptProposedAction() if e.mimeData().hasText() else e.ignore()

    def dragMoveEvent(self, e):
        e.acceptProposedAction() if e.mimeData().hasText() else e.ignore()

    def dropEvent(self, e):
        if not e.mimeData().hasText():
            e.ignore()
            return
        parts = e.mimeData().text().split("\t")
        spec  = parts[0].strip()
        price = to_float(parts[1], 0.0) if len(parts) >= 2 else 0.0
        if self.drop_callback and spec:
            self.drop_callback(spec, price)
            e.acceptProposedAction()
        else:
            e.ignore()


# ══════════════════════════════════════════════
# 센터 정렬 체크박스 셀 위젯
# ══════════════════════════════════════════════

def centered_checkbox(on_changed: Callable[[int], None]) -> QWidget:
    """체크박스를 가운데 정렬한 셀 위젯 반환."""
    host = QWidget()
    lay  = QHBoxLayout(host)
    lay.setContentsMargins(0, 0, 0, 0)
    lay.setAlignment(Qt.AlignCenter)
    cb = QCheckBox()
    cb.stateChanged.connect(on_changed)
    lay.addWidget(cb)
    return host


def get_checkbox_from_cell(widget: Optional[QWidget]) -> Optional[QCheckBox]:
    if not widget:
        return None
    return widget.findChild(QCheckBox)


# ══════════════════════════════════════════════
# 패스워드 확인 다이얼로그
# ══════════════════════════════════════════════

class PasswordDialog(QDialog):
    def __init__(self, parent, expected: str, prefill: str = "") -> None:
        super().__init__(parent)
        self.setWindowTitle("패스워드")
        self._expected = expected or ""
        self.verified  = False

        v = QVBoxLayout(self)
        v.addWidget(QLabel("패스워드를 입력하세요"))
        self._edit = QLineEdit()
        self._edit.setEchoMode(QLineEdit.Password)
        if prefill:
            self._edit.setText(prefill)
        v.addWidget(self._edit)

        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self._check)
        bb.rejected.connect(self.reject)
        v.addWidget(bb)

        QTimer.singleShot(0, self._edit.setFocus)
        if prefill:
            # 값이 채워진 채로 뜨되, 바로 지우고 다시 입력하기 쉽게 전체 선택.
            # Enter 한 번(또는 OK 클릭)으로 바로 확인되는 것도 그대로 유지된다.
            QTimer.singleShot(0, self._edit.selectAll)

    def _check(self):
        if self._edit.text() == self._expected:
            self.verified = True
            self.accept()
        else:
            QMessageBox.warning(self, "오류", "패스워드가 일치하지 않습니다.")
            self._edit.selectAll()
            self._edit.setFocus()


# ══════════════════════════════════════════════
# 서명 아이템 (QGraphicsPixmapItem 확장)
# ══════════════════════════════════════════════

class SignatureItem(QGraphicsPixmapItem):
    """
    씬 위에 올라가는 서명 이미지.
    드래그 이동 + 우클릭 삭제 지원.
    """

    def __init__(self, pixmap: QPixmap, page_index: int,
                 on_delete=None) -> None:
        super().__init__(pixmap)
        self.page_index = page_index
        # 삭제 시 소유자(ESignPage)의 목록에서도 제거하기 위한 콜백.
        # 이게 없으면 씬에서만 사라지고 _sign_items 에 남아
        # 페이지 전환 시 되살아나거나 PDF 에 그대로 찍힌다.
        self._on_delete = on_delete
        self.setFlags(
            QGraphicsPixmapItem.ItemIsMovable |
            QGraphicsPixmapItem.ItemIsSelectable
        )
        self.setAcceptedMouseButtons(Qt.LeftButton | Qt.RightButton)

    def contextMenuEvent(self, event) -> None:
        menu = QMenu()
        act  = QAction("서명 삭제", menu)
        menu.addAction(act)
        if menu.exec(event.screenPos()) == act:
            scene = self.scene()
            if scene:
                scene.removeItem(self)
            if self._on_delete:
                try:
                    self._on_delete(self)
                except Exception:
                    logger.exception("서명 삭제 콜백 실패")
        event.accept()


# ══════════════════════════════════════════════
# PDF 뷰어 (PgUp/PgDn + 휠 페이지 전환)
# ══════════════════════════════════════════════

class PdfView(QGraphicsView):
    """
    커스텀 QGraphicsView.
    - 더블클릭: on_double_click(QPointF) 콜백
    - PgUp/PgDn: on_prev / on_next 콜백
    - 휠: 페이지 끝에서 on_prev / on_next 호출
    """

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.on_prev         : Optional[Callable] = None
        self.on_next         : Optional[Callable] = None
        self.on_double_click : Optional[Callable[[QPointF], None]] = None

        self._locked = False
        self._unlock_timer = QTimer(self)
        self._unlock_timer.setSingleShot(True)
        self._unlock_timer.timeout.connect(self._unlock)

        self.setDragMode(QGraphicsView.NoDrag)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)

    # ── 잠금 ────────────────────────────────────
    def _lock(self) -> None:
        self._locked = True
        self._unlock_timer.start(120)

    def _unlock(self) -> None:
        self._locked = False

    # ── 이벤트 ──────────────────────────────────
    def mouseDoubleClickEvent(self, event) -> None:
        if event.button() == Qt.LeftButton and self.on_double_click:
            self.on_double_click(self.mapToScene(event.pos()))
            event.accept()
            return
        super().mouseDoubleClickEvent(event)

    def keyPressEvent(self, event) -> None:
        if event.isAutoRepeat():
            event.ignore()
            return
        if event.key() == Qt.Key_PageDown and not self._locked:
            self._lock()
            if self.on_next:
                self.on_next()
            event.accept()
            return
        if event.key() == Qt.Key_PageUp and not self._locked:
            self._lock()
            if self.on_prev:
                self.on_prev()
            event.accept()
            return
        super().keyPressEvent(event)

    def wheelEvent(self, event) -> None:
        if self._locked:
            event.accept()
            return
        dy   = event.angleDelta().y()
        vbar = self.verticalScrollBar()
        if dy < 0 and vbar.value() < vbar.maximum():
            super().wheelEvent(event)
            return
        if dy > 0 and vbar.value() > vbar.minimum():
            super().wheelEvent(event)
            return
        self._lock()
        if dy < 0 and self.on_next:
            self.on_next()
        elif dy > 0 and self.on_prev:
            self.on_prev()
        event.accept()


# ══════════════════════════════════════════════
# 접히는 보조 창
# ══════════════════════════════════════════════

class FoldableWindow(QWidget):
    """본 창 옆에 띄우는 보조 창. 최소화하면 사라지는 대신 '접혀서' 본 창의
    왼쪽 아래에 작은 막대로 남고, 막대를 누르거나 다시 열면 원래 크기로 돌아온다.

    [왜 진짜 최소화를 쓰지 않는가]
    Windows 는 최소화된 보조 창을 화면 왼쪽 아래 구석에 작은 제목줄로 보내는데,
    그 위치를 프로그램이 정할 수 없고 눈에 잘 띄지도 않는다. 게다가 최소화된
    창은 show() 만으로는 다시 뜨지 않아, 여는 버튼을 눌러도 아무 일도 없는
    것처럼 보였다. 그래서 최소화를 가로채 접힌 상태로 바꾼다.

    내용은 self.body 에 배치한다.
    """

    FOLD_W, FOLD_H = 260, 34

    def __init__(self, parent: Optional[QWidget], title: str) -> None:
        super().__init__(parent, Qt.Window)
        self.setWindowTitle(title)
        self._title = title
        self._folded = False
        self._saved_geo = None
        # 기준이 되는 본 창은 접는 순간에 찾는다. 이 창을 만드는 시점에는 부모가
        # 아직 본 창에 올라가지 않았을 수 있어서(그러면 부모 자신이 '창'으로 잡혀
        # 좌표가 어긋나고, 접힌 막대가 모니터 왼쪽 끝으로 갔다).
        self._anchor = None
        outer = QVBoxLayout(self); outer.setContentsMargins(0, 0, 0, 0); outer.setSpacing(0)
        self.fold_bar = QPushButton(f"▸ {title} — 눌러서 펼치기")
        self.fold_bar.setFixedHeight(self.FOLD_H)
        self.fold_bar.setStyleSheet(
            "QPushButton { background: #1F3864; color: white; border: none; font-weight: bold; }"
            "QPushButton:hover { background: #2E4A7D; }")
        self.fold_bar.clicked.connect(self.unfold)
        self.fold_bar.hide()
        self.body = QWidget()
        outer.addWidget(self.fold_bar)
        outer.addWidget(self.body, 1)

    def _find_anchor(self) -> Optional[QWidget]:
        """지금의 본 창. 바뀌었으면 움직임을 지켜볼 대상도 바꾼다."""
        p = self.parentWidget()
        top = p.window() if p is not None else None
        if top is not self._anchor:
            if self._anchor is not None:
                self._anchor.removeEventFilter(self)
            self._anchor = top
            if top is not None:
                top.installEventFilter(self)           # 본 창이 움직이면 막대도 따라간다
        return top

    # ── 상태 ────────────────────────────────────
    @property
    def folded(self) -> bool:
        return self._folded

    def open(self) -> None:
        """창을 연다 — 접혀 있거나 최소화돼 있어도 원래 크기로 앞에 나온다."""
        if self._folded:
            self.unfold()
        if self.isMinimized():
            self.setWindowState(self.windowState() & ~Qt.WindowMinimized)
        self.show(); self.raise_(); self.activateWindow()

    def fold(self) -> None:
        if self._folded:
            return
        self._saved_geo = self.normalGeometry() if self.isMinimized() else self.geometry()
        self._folded = True
        self.setWindowState(self.windowState() & ~Qt.WindowMinimized)
        self.body.hide()
        self.fold_bar.show()
        self.setFixedSize(self.FOLD_W, self.FOLD_H)
        self.show()
        self._place_folded()

    def unfold(self) -> None:
        if not self._folded:
            return
        self._folded = False
        self.setMinimumSize(0, 0); self.setMaximumSize(16777215, 16777215)
        self.fold_bar.hide()
        self.body.show()
        if self._saved_geo is not None:
            self.setGeometry(self._saved_geo)
        self.show(); self.raise_(); self.activateWindow()

    def _place_folded(self) -> None:
        """본 창의 왼쪽 아래 안쪽에 붙인다."""
        anchor = self._find_anchor()
        if anchor is None:
            return
        geo = anchor.geometry()
        self.move(geo.left() + 8, geo.bottom() - self.frameGeometry().height() - 8)

    # ── 이벤트 ──────────────────────────────────
    def changeEvent(self, event) -> None:
        super().changeEvent(event)
        if event.type() == event.Type.WindowStateChange and self.isMinimized() and not self._folded:
            QTimer.singleShot(0, self.fold)      # 상태 변경 도중에 창을 건드리지 않도록 한 박자 늦춘다

    def eventFilter(self, obj, event) -> bool:
        if obj is self._anchor and self._folded and event.type() in (
                event.Type.Move, event.Type.Resize):
            self._place_folded()
        return super().eventFilter(obj, event)


# ══════════════════════════════════════════════
# 정보 말풍선 (우클릭으로 띄우는 안내)
# ══════════════════════════════════════════════

class InfoPopup(QLabel):
    """글만 보여주는 말풍선. 아무 곳이나 누르거나, 휠을 굴리거나, 키를 누르거나,
    다른 창으로 가면 스스로 닫힌다 — 그리고 그 클릭·키는 원래 가던 곳으로 그대로 간다.

    Qt.Popup 으로 만들면 마우스 입력을 독점해서, 닫으려고 누른 첫 클릭이 먹히고
    프로그램이 멈춘 것처럼 보였다. 그래서 입력을 잡지 않는 창(ToolTip)으로 띄우고
    닫는 시점은 직접 지켜본다.
    """

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent, Qt.ToolTip | Qt.FramelessWindowHint)
        self.setStyleSheet(
            "QLabel { background: #1D2433; color: white; padding: 10px 14px; border: 1px solid #1D2433; }")
        self._watching = False

    def show_at(self, text: str, global_pos) -> None:
        self.setText(text)
        self.adjustSize()
        self.move(global_pos)
        self.show()
        if not self._watching:
            QApplication.instance().installEventFilter(self)
            self._watching = True

    def hideEvent(self, event) -> None:
        if self._watching:
            QApplication.instance().removeEventFilter(self)
            self._watching = False
        super().hideEvent(event)

    def eventFilter(self, obj, event) -> bool:
        if event.type() in (event.Type.MouseButtonPress, event.Type.Wheel, event.Type.KeyPress,
                            event.Type.WindowDeactivate, event.Type.ApplicationDeactivate):
            self.hide()
        return False                     # 입력을 가로채지 않는다
