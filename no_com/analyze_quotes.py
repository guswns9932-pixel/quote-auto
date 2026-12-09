"""
analyze_quotes.py
=================
견적서 폴더(견적서작성이 만든 견적서를 모아 둔 '견적서' 폴더)를 훑어
내년 단가조정에 쓸 집계 엑셀을 만든다. 견적서작성 프로그램과 따로 돌리는 도구다.

    python analyze_quotes.py                       # 화면(analyze_quotes_gui)으로 실행
    python analyze_quotes.py D:\\견적서 --from 2026-01-01 --to 2026-12-31
    python analyze_quotes.py --template 통합양식.xlsx --out 견적분석.xlsx

- 견적서 파일은 읽기만 한다(고치거나 이름을 바꾸지 않는다). Excel 도 쓰지 않는다.
- 통합양식(--template, 없으면 이 PC 의 견적서작성이 기억한 양식)이 있으면
  현재 단가와 비교하고, 한 번도 견적에 나가지 않은 품목을 찾는다.

집계 기준
- 같은 PR 에 PUMP 메인모델까지 같은 견적서가 여러 개면 가장 최근 것 하나만 센다.
  (PR 이 없는 중국·미국 견적서는 내용이 완전히 같은 것만 하나로 본다)
- '전체' = 집계 대상 견적서 전부, '제출' = 갑지에 실린 견적서
  (국내: 갑지DATA 의 PR·항번·호기, 중국: 중국갑지의 설비호기, 미국: 갑지가 없어 전부 제출로 본다)
"""

from __future__ import annotations

import argparse
import os
import re
import sys
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter

import quote_config
import quote_fingerprint
from core import exe_dir

KIND_DOM, KIND_CN, KIND_US = "국내", "중국", "미국"
LINE_PUMP, LINE_ITEM, LINE_CREDIT = "PUMP", "품목", "Credit"


# ──────────────────────────────────────────────
# 읽은 데이터
# ──────────────────────────────────────────────
@dataclass
class Line:
    kind: str                 # PUMP / 품목 / Credit
    cls: str                  # 분류 (PUMP 는 "PUMP", Credit 은 Pump/Rack Credit)
    spec: str
    qty: float
    price: float
    amount: float


@dataclass
class Quote:
    path: str
    kind: str                 # 국내 / 중국 / 미국
    date: datetime
    mtime: float
    pr: str = ""
    item_no: str = ""
    tool: str = ""
    line: str = ""
    requester: str = ""
    maker: str = ""
    equip_model: str = ""
    process: str = ""
    note: str = ""            # 비고(5D)
    pump_model: str = ""
    ch: float = 0.0
    unit: float = 0.0         # 견적단가(CH 당)
    amount: float = 0.0       # 견적금액
    fingerprint: str = ""
    lines: List[Line] = field(default_factory=list)
    submitted: bool = False
    submit_why: str = ""

    @property
    def folder(self) -> str:
        return os.path.dirname(self.path)


@dataclass
class Scan:
    quotes: List[Quote] = field(default_factory=list)
    dom_covers: Dict[str, set] = field(default_factory=dict)    # 폴더 → {(PR, 항번, 호기)}
    cn_covers: Dict[str, set] = field(default_factory=dict)     # 폴더 → {호기}
    skipped: List[Tuple[str, str]] = field(default_factory=list)  # (파일, 사유)
    others: int = 0           # 견적서·갑지가 아닌 엑셀(제출용 등)


# ──────────────────────────────────────────────
# 작은 도우미
# ──────────────────────────────────────────────
def _s(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def _f(v: Any) -> float:
    if v is None or v == "":
        return 0.0
    try:
        return float(str(v).replace(",", "")) if not isinstance(v, (int, float)) else float(v)
    except ValueError:
        return 0.0


def _blank(v: Any) -> bool:
    return v is None or _s(v) == ""


def _rows(ws, first: int, last: int, last_col: int) -> Dict[int, tuple]:
    """first~last 행을 {행: 값 튜플} 로 (read_only 시트는 셀을 하나씩 읽으면 느리다)."""
    out = {}
    for i, row in enumerate(ws.iter_rows(min_row=first, max_row=last, max_col=last_col,
                                         values_only=True)):
        out[first + i] = tuple(row) + (None,) * (last_col - len(row))
    return out


def _cell(rows: Dict[int, tuple], ref: str) -> Any:
    m = re.fullmatch(r"([A-Z]+)(\d+)", ref.upper())
    row = rows.get(int(m.group(2)), ())
    c = column_index_from_string(m.group(1)) - 1
    return row[c] if c < len(row) else None


def _quote_date(path: str, mtime: float) -> datetime:
    """견적일: 폴더 이름 앞의 yymmdd → 파일 이름 속 _yymmdd_ → 수정한 날."""
    for text in (os.path.basename(os.path.dirname(path)), os.path.basename(path)):
        for m in re.finditer(r"(?:^|_)(\d{6})(?=_)", text):
            try:
                return datetime.strptime(m.group(1), "%y%m%d")
            except ValueError:
                continue
    return datetime.fromtimestamp(mtime)


def _after_colon(text: str) -> str:
    """'PR : 1234' → '1234'. 양식의 '입력필요' 표시는 빈 값으로."""
    t = _s(text)
    t = t.split(":", 1)[1].strip() if ":" in t else t
    return "" if "입력" in t else t


# ──────────────────────────────────────────────
# 파일 읽기
# ──────────────────────────────────────────────
def _read_domestic(q: Quote, wb, cfg: quote_config.QuoteConfig) -> None:
    ws = wb[cfg["sheet.req_copy"]]
    r = cfg["copy.row"]
    row = _rows(ws, r, r, column_index_from_string("AA"))[r]

    def c(letter: str) -> Any:
        return row[column_index_from_string(letter) - 1]

    q.pr, q.item_no, q.tool = _s(c("D")), _s(c("E")), _s(c("Z"))
    q.requester, q.line, q.process = _s(c("J")), _s(c("K")), _s(c("N"))
    q.note, q.maker, q.equip_model = _s(c("V")), _s(c("X")), _s(c("Y"))
    q.pump_model = _s(c(cfg["copy.col_pump_model"]))
    q.ch = _f(c("H")) or 1.0
    q.unit, q.amount = _f(c(cfg["copy.col_unit"])), _f(c(cfg["copy.col_amount"]))
    p_unit = _f(c(cfg["copy.col_pump_price"]))          # Pump Credit 이 빠진 CH 당 단가

    spec_ws = wb[cfg["sheet.spec"]]
    first, last = cfg["dom.spec_start"], cfg["dom.spec_end"]
    cols = {k: column_index_from_string(cfg["dom." + k]) - 1
            for k in ("col_class", "col_spec", "col_qty", "col_price", "col_amt")}
    rows = _rows(spec_ws, first, last, max(cols.values()) + 1)
    pump_kw = cfg["credit.pump_keyword"]
    pump_credit_unit = 0.0
    for rr in range(first, last + 1):
        v = rows[rr]
        spec = _s(v[cols["col_spec"]])
        if not spec:
            continue
        qty, price, amt = v[cols["col_qty"]], _f(v[cols["col_price"]]), _f(v[cols["col_amt"]])
        if _blank(qty):                                  # 수량 없는 줄 = Credit
            if not amt and price:                        # Pump Credit 표시행: CH 당 금액만 있다
                pump_credit_unit += price
                amt = price * q.ch
            q.lines.append(Line(LINE_CREDIT, "Pump Credit" if pump_kw in spec else "Rack Credit",
                                spec, 0, 0, amt))
        else:
            q.lines.append(Line(LINE_ITEM, _s(v[cols["col_class"]]), spec, _f(qty), price, amt))
    if q.pump_model:
        gross = p_unit - pump_credit_unit                 # Credit 전 PUMP 단가
        q.lines.insert(0, Line(LINE_PUMP, "PUMP", q.pump_model, q.ch, gross, gross * q.ch))


def _read_foreign(q: Quote, wb, cfg: quote_config.QuoteConfig, props: Dict[str, str]) -> None:
    p = "cn" if q.kind == KIND_CN else "us"
    ws = wb[cfg["sheet.quote_cn" if p == "cn" else "sheet.quote_us"]]
    rows = _rows(ws, 1, 60, column_index_from_string("I"))
    q.maker, q.process = _s(_cell(rows, cfg[p + ".cell_maker"])), _s(_cell(rows, cfg[p + ".cell_process"]))
    q.tool = props.get("tool") or _s(_cell(rows, cfg[p + ".cell_tool"]))
    q.line = props.get("line", "")
    if p == "us":
        q.pr = _after_colon(_cell(rows, cfg["us.cell_pr"]))
        pump_rows = [cfg["us.pump_row"]]
    else:
        pump_rows = list(range(cfg["cn.pump_start"], cfg["cn.pump_end"] + 1))
    rack_rows = list(range(cfg[p + ".rack_start"], cfg[p + ".rack_end"] + 1))
    cs, cp, cq = (column_index_from_string(cfg[f"{p}.col_{k}"]) - 1 for k in ("spec", "price", "qty"))
    pump_kw = cfg["credit.pump_keyword"]
    for rr in pump_rows + rack_rows:
        v = rows.get(rr, ())
        spec = _s(v[cs]) if cs < len(v) else ""
        if not spec:
            continue
        price, qty = _f(v[cp]), v[cq]
        if _blank(qty):
            q.lines.append(Line(LINE_CREDIT, "Pump Credit" if pump_kw in spec else "Rack Credit",
                                spec, 0, 0, price))
        elif rr in pump_rows:
            q.lines.append(Line(LINE_PUMP, "PUMP", spec, _f(qty), price, price * _f(qty)))
        else:
            q.lines.append(Line(LINE_ITEM, "", spec, _f(qty), price, price * _f(qty)))
    pumps = [ln for ln in q.lines if ln.kind == LINE_PUMP]
    q.pump_model = (props.get("pump", "").replace("_", " / ")
                    or " / ".join(ln.spec for ln in pumps))
    q.ch = pumps[0].qty if pumps else 1.0
    q.amount = sum(ln.amount for ln in q.lines)
    q.unit = q.amount / q.ch if q.ch else q.amount


def _read_dom_cover(wb, cfg: quote_config.QuoteConfig) -> set:
    ws = wb[cfg["sheet.cover_data"]]
    keys = set()
    for row in ws.iter_rows(min_row=cfg["cover.data_row_start"], max_col=26, values_only=True):
        row = tuple(row) + (None,) * (26 - len(row))
        pr, no, tool = _s(row[3]), _s(row[4]), _s(row[25])
        if pr or tool:
            keys.add((pr, no, tool))
    return keys


def _read_cn_cover(wb, cfg: quote_config.QuoteConfig) -> set:
    ws = wb[cfg["sheet.cover_cn"]]
    c = column_index_from_string(cfg["cncover.col_tool"]) - 1
    tools = set()
    for row in ws.iter_rows(min_row=cfg["cncover.row_start"], max_row=cfg["cncover.row_end"],
                            max_col=c + 1, values_only=True):
        if len(row) > c and _s(row[c]):
            tools.add(_s(row[c]))
    return tools


def _xlsx_files(root: str) -> Iterable[str]:
    for folder, _dirs, files in os.walk(root):
        for name in sorted(files):
            if name.lower().endswith(".xlsx") and not name.startswith("~$"):
                yield os.path.join(folder, name)


def scan(root: str, cfg: Optional[quote_config.QuoteConfig] = None,
         progress: Optional[Callable[[int, int], None]] = None) -> Scan:
    """progress(읽은 수, 전체 수) — 파일마다 불린다."""
    cfg = cfg or quote_config.QuoteConfig()
    out = Scan()
    files = list(_xlsx_files(root))
    for i, path in enumerate(files, 1):
        if progress:
            progress(i, len(files))
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
        except Exception as e:                       # 깨진 파일, 암호 걸린 파일 등
            out.skipped.append((path, f"열 수 없음: {type(e).__name__}"))
            continue
        try:
            sheets = set(wb.sheetnames)
            folder = os.path.dirname(path)
            if cfg["sheet.cover_data"] in sheets:
                out.dom_covers.setdefault(folder, set()).update(_read_dom_cover(wb, cfg))
                continue
            if cfg["sheet.cover_cn"] in sheets and cfg["sheet.quote_cn"] not in sheets:
                out.cn_covers.setdefault(folder, set()).update(_read_cn_cover(wb, cfg))
                continue
            if {cfg["sheet.spec"], cfg["sheet.req_copy"]} <= sheets:
                kind = KIND_DOM
            elif cfg["sheet.quote_cn"] in sheets:
                kind = KIND_CN
            elif cfg["sheet.quote_us"] in sheets:
                kind = KIND_US
            else:
                out.others += 1
                continue
            mtime = os.path.getmtime(path)
            props = quote_fingerprint.read_props(path)
            q = Quote(path=path, kind=kind, date=_quote_date(path, mtime), mtime=mtime,
                      fingerprint=props.get(quote_fingerprint.PROP_NAME[len(quote_fingerprint.META_PREFIX):], ""))
            if kind == KIND_DOM:
                _read_domestic(q, wb, cfg)
            else:
                _read_foreign(q, wb, cfg, props)
            out.quotes.append(q)
        except Exception as e:
            out.skipped.append((path, f"읽기 실패: {type(e).__name__}: {e}"))
        finally:
            wb.close()
    return out


# ──────────────────────────────────────────────
# 제출 표시 · 중복 정리 · 기간
# ──────────────────────────────────────────────
def mark_submitted(sc: Scan) -> None:
    for q in sc.quotes:
        if q.kind == KIND_DOM:
            keys = sc.dom_covers.get(q.folder, set())
            q.submitted = (q.pr, q.item_no, q.tool) in keys
            q.submit_why = "갑지에 있음" if q.submitted else ("갑지에 없음" if keys else "갑지 없음")
        elif q.kind == KIND_CN:
            tools = sc.cn_covers.get(q.folder, set())
            q.submitted = q.tool in tools
            q.submit_why = "중국갑지에 있음" if q.submitted else ("중국갑지에 없음" if tools else "중국갑지 없음")
        else:
            q.submitted, q.submit_why = True, "미국(갑지 없음 → 제출로 봄)"


def dedupe(quotes: List[Quote]) -> Tuple[List[Quote], List[Tuple[Quote, Quote]]]:
    """같은 PR·PUMP 메인모델이면 최신 하나만. 반환: (남긴 것, [(뺀 것, 대신 남은 것)])."""
    groups: Dict[tuple, List[Quote]] = defaultdict(list)
    for q in quotes:
        if q.pr:
            key = ("PR", q.pr, q.pump_model)
        elif q.fingerprint:
            key = ("FP", q.kind, q.fingerprint)
        else:
            key = ("FILE", q.path)
        groups[key].append(q)
    kept, dropped = [], []
    for qs in groups.values():
        qs.sort(key=lambda q: (q.date, q.mtime, q.path))
        latest = qs[-1]
        if not latest.submitted and any(q.submitted for q in qs):
            latest.submitted, latest.submit_why = True, "이전 판이 갑지에 있음"
        kept.append(latest)
        dropped += [(q, latest) for q in qs[:-1]]
    kept.sort(key=lambda q: (q.date, q.path))
    return kept, dropped


def fill_classes(quotes: List[Quote], cur: Optional["Current"]) -> None:
    """중국·미국 견적서에는 분류 칸이 없다 — 통합양식 품목 시트, 없으면 국내 견적서에서
    같은 규격의 분류를 가져온다(같은 품목이 분류 차이로 따로 집계되지 않도록)."""
    known: Dict[str, str] = {}
    for q in quotes:
        for ln in q.lines:
            if ln.kind == LINE_ITEM and ln.cls:
                known.setdefault(ln.spec, ln.cls)
    if cur:
        known.update({spec: cls for cls, spec, _p in cur.items if cls})
    for q in quotes:
        for ln in q.lines:
            if ln.kind == LINE_ITEM and not ln.cls:
                ln.cls = known.get(ln.spec, "")


def in_period(q: Quote, start: Optional[datetime], end: Optional[datetime]) -> bool:
    return (start is None or q.date >= start) and (end is None or q.date <= end)


# ──────────────────────────────────────────────
# 현재 단가 (통합양식)
# ──────────────────────────────────────────────
@dataclass
class Current:
    items: List[Tuple[str, str, float]] = field(default_factory=list)   # (분류, 규격, 단가)
    price: Dict[str, float] = field(default_factory=dict)              # 규격 → 단가
    pump_price: Dict[str, float] = field(default_factory=dict)         # PUMP 모델 → 단가


def load_current(template: str) -> Current:
    import excel_io                                   # 양식 읽기는 견적서작성과 같은 코드로
    cur = Current()
    wb = load_workbook(template, read_only=True, data_only=True)
    try:
        cfg = quote_config.from_workbook(wb)
        rows, _by, price, _order = excel_io.parse_items_sheet(wb[cfg["sheet.items"]], cfg)
        cur.items = [(r["A"], r["B"], r["C"]) for r in rows if r["B"]]
        cur.price = dict(price)
    finally:
        wb.close()
    wb = load_workbook(template, data_only=True)
    try:
        cur.pump_price = dict(excel_io._build_price_lookups(wb)["model_price"])
    finally:
        wb.close()
    return cur


# ──────────────────────────────────────────────
# 엑셀 보고서
# ──────────────────────────────────────────────
_HEAD_FILL = PatternFill("solid", fgColor="DDE4F0")
_GROUP_FILL = PatternFill("solid", fgColor="F2F4F8")
_MONEY = "#,##0"
_QTY = "#,##0.##"
_PCT = "0.0%"


def _sheet(wb: Workbook, title: str, headers: Sequence[str], rows: Iterable[Sequence[Any]],
           fmt: Optional[Dict[str, str]] = None, widths: Optional[Dict[str, int]] = None,
           group: Optional[Sequence[Tuple[str, int, int]]] = None) -> None:
    """머리글 한 줄(+ 선택: 그 위에 묶음 머리글) 짜리 표 시트."""
    ws = wb.create_sheet(title)
    top = 1
    if group:
        for text, c1, c2 in group:
            ws.cell(1, c1, text).font = Font(bold=True)
            ws.cell(1, c1).alignment = Alignment(horizontal="center")
            for c in range(c1, c2 + 1):
                ws.cell(1, c).fill = _GROUP_FILL
            if c2 > c1:
                ws.merge_cells(start_row=1, start_column=c1, end_row=1, end_column=c2)
        top = 2
    for c, h in enumerate(headers, 1):
        cell = ws.cell(top, c, h)
        cell.font, cell.fill = Font(bold=True), _HEAD_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    n = top
    for n, row in enumerate(rows, top + 1):
        for c, v in enumerate(row, 1):
            ws.cell(n, c, v)
    fmt, widths = fmt or {}, widths or {}
    for c, h in enumerate(headers, 1):
        letter = get_column_letter(c)
        if h in fmt:
            for r in range(top + 1, n + 1):
                ws.cell(r, c).number_format = fmt[h]
        ws.column_dimensions[letter].width = widths.get(h, max(10, min(40, len(h) * 2 + 4)))
    ws.freeze_panes = ws.cell(top + 1, 1)
    if n > top:
        ws.auto_filter.ref = f"A{top}:{get_column_letter(len(headers))}{n}"


def _ym(d: datetime) -> str:
    return d.strftime("%Y-%m")


def _day(d: datetime) -> str:
    return d.strftime("%Y-%m-%d")


def _avg(total: float, n: float) -> float:
    return total / n if n else 0.0


def build_report(out_path: str, root: str, quotes: List[Quote], dropped: List[Tuple[Quote, Quote]],
                 skipped: List[Tuple[str, str]], cur: Optional[Current],
                 start: Optional[datetime], end: Optional[datetime], others: int = 0,
                 outside: int = 0) -> str:
    wb = Workbook()
    wb.remove(wb.active)
    sub = [q for q in quotes if q.submitted]
    rel = lambda p: os.path.relpath(p, root)                       # noqa: E731

    # ── 요약 ──
    ws = wb.create_sheet("요약")
    period = f"{_day(start) if start else '처음'} ~ {_day(end) if end else '끝'}"
    if quotes:
        period += f"  (실제 견적일 {_day(quotes[0].date)} ~ {_day(quotes[-1].date)})"
    info = [
        ("견적서 분석", ""),
        ("만든 시각", datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("분석 폴더", root),
        ("기간", period),
        ("", ""),
        ("집계한 견적서", len(quotes)),
        ("  └ 갑지에 실린 견적서(제출)", len(sub)),
        ("  └ 구분별", ", ".join(f"{k} {v}건" for k, v in Counter(q.kind for q in quotes).items())),
        ("다시 만든 이전 판 (빼고 셈)", len(dropped)),
        ("기간 밖이라 뺀 견적서", outside),
        ("읽지 못한 파일", len(skipped)),
        ("견적서·갑지가 아닌 엑셀 (제출용 등, 건너뜀)", others),
        ("현재 단가 비교", "통합양식 단가와 비교함" if cur else "통합양식이 없어 비교 안 함"),
        ("", ""),
        ("집계 기준", ""),
        ("· 중복", "PR 과 PUMP 메인모델이 같은 견적서는 가장 최근 것 하나만 셉니다. "
                 "PR 이 없으면 내용이 완전히 같은 것만 하나로 봅니다."),
        ("· 전체 / 제출", "전체 = 집계한 견적서 모두, 제출 = 갑지에 실린 견적서 "
                      "(국내: 갑지DATA 의 PR·항번·호기, 중국: 중국갑지의 설비호기, 미국: 모두 제출)."),
        ("· 금액", "원(KRW). PUMP 는 Credit 빼기 전 CH 당 단가 × CH 수량, 품목은 견적서의 금액 그대로."),
        ("· 제외 내역", "'제외·오류' 시트에 파일마다 이유를 적었습니다."),
    ]
    for r, (k, v) in enumerate(info, 1):
        ws.cell(r, 1, k)
        ws.cell(r, 2, v)
    ws["A1"].font = Font(bold=True, size=14)
    for r in (15,):
        ws.cell(r, 1).font = Font(bold=True)
    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 110

    # ── 품목별 판매 (PUMP 포함, Credit 제외) ──
    stats: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for q in quotes:
        for ln in q.lines:
            if ln.kind == LINE_CREDIT:
                continue
            st = stats.setdefault((ln.cls, ln.spec), {
                "n": set(), "qty": 0.0, "amt": 0.0, "prices": [], "last": None,
                "sn": set(), "sqty": 0.0, "samt": 0.0})
            st["n"].add(q.path)
            st["qty"] += ln.qty
            st["amt"] += ln.amount
            st["prices"].append(ln.price)
            if st["last"] is None or q.date >= st["last"][0]:
                st["last"] = (q.date, ln.price)
            if q.submitted:
                st["sn"].add(q.path)
                st["sqty"] += ln.qty
                st["samt"] += ln.amount

    def cur_price(cls: str, spec: str) -> Optional[float]:
        if not cur:
            return None
        if cls == "PUMP" and spec in cur.pump_price:
            return cur.pump_price[spec]
        return cur.price.get(spec)

    rows = []
    for (cls, spec), st in sorted(stats.items(), key=lambda kv: -kv[1]["amt"]):
        last_d, last_p = st["last"]
        now = cur_price(cls, spec)
        diff = (last_p - now) if now is not None else None
        rows.append([cls, spec, len(st["n"]), st["qty"], st["amt"], _avg(st["amt"], st["qty"]),
                     min(st["prices"]), max(st["prices"]), last_p, _day(last_d),
                     len(st["sn"]), st["sqty"], st["samt"],
                     now, diff, (diff / now) if (now and diff is not None) else None])
    heads = ["분류", "규격", "견적 건수", "수량", "금액", "평균 단가", "최저 단가", "최고 단가",
             "최근 단가", "최근 견적일", "제출 건수", "제출 수량", "제출 금액",
             "현재 단가", "최근-현재", "차이율"]
    money = {h: _MONEY for h in ("금액", "평균 단가", "최저 단가", "최고 단가", "최근 단가",
                                 "제출 금액", "현재 단가", "최근-현재")}
    _sheet(wb, "품목별 판매", heads, rows,
           fmt={**money, "수량": _QTY, "제출 수량": _QTY, "차이율": _PCT},
           widths={"분류": 18, "규격": 36, "최근 견적일": 12},
           group=[("", 1, 2), ("전체 견적", 3, 10), ("제출(갑지)", 11, 13), ("현재 양식 대비", 14, 16)])

    # ── 단가 변동 (같은 규격에 단가가 여러 개) ──
    hist: Dict[Tuple[str, str], Dict[float, List[datetime]]] = defaultdict(lambda: defaultdict(list))
    for q in quotes:
        for ln in q.lines:
            if ln.kind != LINE_CREDIT:
                hist[(ln.cls, ln.spec)][ln.price].append(q.date)
    rows = []
    for (cls, spec), by_price in sorted(hist.items(), key=lambda kv: (kv[0][0], kv[0][1])):
        if len(by_price) < 2:
            continue
        now = cur_price(cls, spec)
        for price, ds in sorted(by_price.items(), key=lambda kv: min(kv[1])):
            rows.append([cls, spec, price, len(ds), _day(min(ds)), _day(max(ds)), now])
    _sheet(wb, "단가 변동", ["분류", "규격", "단가", "견적 건수", "처음 견적일", "마지막 견적일", "현재 단가"],
           rows, fmt={"단가": _MONEY, "현재 단가": _MONEY},
           widths={"분류": 18, "규격": 36, "처음 견적일": 12, "마지막 견적일": 12})

    # ── PUMP 모델 ──
    pumps: Dict[str, Dict[str, float]] = defaultdict(lambda: defaultdict(float))
    for q in quotes:
        p = pumps[q.pump_model or "(PUMP 없음)"]
        p["n"] += 1
        p["ch"] += q.ch if q.pump_model else 0
        p["amt"] += sum(ln.amount for ln in q.lines if ln.kind == LINE_PUMP)
        if q.submitted:
            p["sn"] += 1
            p["sch"] += q.ch if q.pump_model else 0
    total_ch = sum(p["ch"] for p in pumps.values())
    rows = [[m, int(p["n"]), p["ch"], _avg(p["ch"], total_ch), p["amt"], _avg(p["amt"], p["ch"]),
             int(p["sn"]), p["sch"], (cur.pump_price.get(m) if cur else None)]
            for m, p in sorted(pumps.items(), key=lambda kv: -kv[1]["ch"])]
    _sheet(wb, "PUMP 모델", ["PUMP 모델", "견적 건수", "CH 수량", "CH 점유율", "PUMP 금액",
                           "평균 CH 단가", "제출 건수", "제출 CH", "현재 단가"],
           rows, fmt={"CH 수량": _QTY, "제출 CH": _QTY, "CH 점유율": _PCT, "PUMP 금액": _MONEY,
                      "평균 CH 단가": _MONEY, "현재 단가": _MONEY}, widths={"PUMP 모델": 28})

    # ── 설비 구성 ──
    combo: Dict[Tuple[str, str, str], List[Quote]] = defaultdict(list)
    for q in quotes:
        combo[(q.maker, q.equip_model, q.process)].append(q)
    rows = []
    for (maker, model, proc), qs in sorted(combo.items(), key=lambda kv: -len(kv[1])):
        pump = Counter(q.pump_model for q in qs if q.pump_model).most_common(1)
        items = Counter(ln.spec for q in qs for ln in {it.spec: it for it in q.lines
                                                       if it.kind == LINE_ITEM}.values())
        top = ", ".join(f"{spec}({n})" for spec, n in items.most_common(5))
        rows.append([maker, model, proc, len(qs), sum(q.submitted for q in qs),
                     f"{pump[0][0]}({pump[0][1]})" if pump else "", top,
                     _avg(sum(q.unit for q in qs), len(qs))])
    _sheet(wb, "설비 구성", ["설비Maker", "설비Model", "세부공정", "견적 건수", "제출 건수",
                          "주로 쓴 PUMP", "자주 들어간 품목 (견적 건수)", "평균 견적단가"],
           rows, fmt={"평균 견적단가": _MONEY},
           widths={"설비Model": 20, "세부공정": 22, "주로 쓴 PUMP": 24, "자주 들어간 품목 (견적 건수)": 80})

    # ── 월별 추이 ──
    months: Dict[str, Dict[str, float]] = defaultdict(lambda: defaultdict(float))
    for q in quotes:
        m = months[_ym(q.date)]
        m["n"] += 1
        m["amt"] += q.amount
        m["ch"] += q.ch if q.pump_model else 0
        if q.submitted:
            m["sn"] += 1
            m["samt"] += q.amount
    rows = [[k, int(m["n"]), int(m["sn"]), m["amt"], m["samt"], m["ch"]] for k, m in sorted(months.items())]
    _sheet(wb, "월별 추이", ["월", "견적 건수", "제출 건수", "견적 금액", "제출 금액", "PUMP CH"],
           rows, fmt={"견적 금액": _MONEY, "제출 금액": _MONEY, "PUMP CH": _QTY})

    # ── 라인·의뢰자 ──
    rows = []
    for label, key in (("라인", lambda q: q.line), ("의뢰자", lambda q: q.requester)):
        agg: Dict[str, List[Quote]] = defaultdict(list)
        for q in quotes:
            agg[key(q) or "(비어 있음)"].append(q)
        for name, qs in sorted(agg.items(), key=lambda kv: -len(kv[1])):
            rows.append([label, name, len(qs), sum(q.submitted for q in qs), sum(q.amount for q in qs)])
    _sheet(wb, "라인·의뢰자", ["구분", "이름", "견적 건수", "제출 건수", "견적 금액"], rows,
           fmt={"견적 금액": _MONEY}, widths={"이름": 24})

    # ── Credit ──
    credits: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for q in quotes:
        for ln in q.lines:
            if ln.kind == LINE_CREDIT:
                c = credits.setdefault((ln.cls, ln.spec), {"n": set(), "amt": 0.0, "sn": set()})
                c["n"].add(q.path)
                c["amt"] += ln.amount
                if q.submitted:
                    c["sn"].add(q.path)
    rows = [[cls, spec, len(c["n"]), _avg(len(c["n"]), len(quotes)), c["amt"], _avg(c["amt"], len(c["n"])),
             len(c["sn"])] for (cls, spec), c in sorted(credits.items(), key=lambda kv: kv[1]["amt"])]
    _sheet(wb, "Credit", ["종류", "규격", "사용 견적 수", "사용 비율", "총 금액", "건당 평균", "제출 건수"],
           rows, fmt={"사용 비율": _PCT, "총 금액": _MONEY, "건당 평균": _MONEY},
           widths={"종류": 14, "규격": 36})

    # ── 미사용 품목 ──
    if cur:
        used = {ln.spec for q in quotes for ln in q.lines}
        rows = [[cls, spec, price] for cls, spec, price in cur.items if spec not in used]
        _sheet(wb, "미사용 품목", ["분류", "규격", "현재 단가"], rows,
               fmt={"현재 단가": _MONEY}, widths={"분류": 18, "규격": 40})

    # ── 원본 데이터 ──
    _sheet(wb, "견적목록",
           ["견적일", "구분", "PR", "항번", "설비호기", "라인", "의뢰자", "설비Maker", "설비Model",
            "세부공정", "비고(5D)", "PUMP 모델", "CH 수량", "견적단가", "견적금액", "제출", "제출 판단", "파일"],
           ([_day(q.date), q.kind, q.pr, q.item_no, q.tool, q.line, q.requester, q.maker, q.equip_model,
             q.process, q.note, q.pump_model, q.ch, q.unit, q.amount, "O" if q.submitted else "",
             q.submit_why, rel(q.path)] for q in quotes),
           fmt={"CH 수량": _QTY, "견적단가": _MONEY, "견적금액": _MONEY},
           widths={"견적일": 12, "PUMP 모델": 20, "제출 판단": 18, "파일": 70})
    _sheet(wb, "품목데이터",
           ["견적일", "구분", "PR", "설비호기", "PUMP 모델", "종류", "분류", "규격", "수량", "단가",
            "금액", "제출", "파일"],
           ([_day(q.date), q.kind, q.pr, q.tool, q.pump_model, ln.kind, ln.cls, ln.spec, ln.qty,
             ln.price, ln.amount, "O" if q.submitted else "", rel(q.path)]
            for q in quotes for ln in q.lines),
           fmt={"수량": _QTY, "단가": _MONEY, "금액": _MONEY},
           widths={"견적일": 12, "PUMP 모델": 20, "분류": 18, "규격": 36, "파일": 70})
    _sheet(wb, "제외·오류", ["파일", "사유"],
           [[rel(q.path), f"같은 PR·PUMP 모델의 최신 견적서로 대신함 → {rel(newer.path)}"]
            for q, newer in dropped] + [[rel(p), why] for p, why in skipped],
           widths={"파일": 80, "사유": 100})

    wb.save(out_path)
    return out_path


# ──────────────────────────────────────────────
# 실행
# ──────────────────────────────────────────────
def analyze(root: str, out_path: str, template: str = "",
            start: Optional[datetime] = None, end: Optional[datetime] = None,
            progress: Optional[Callable[[int, int], None]] = None) -> str:
    cfg = quote_config.load(template) if template else quote_config.QuoteConfig()
    sc = scan(root, cfg, progress=progress)
    mark_submitted(sc)
    kept, dropped = dedupe(sc.quotes)
    quotes = [q for q in kept if in_period(q, start, end)]
    cur = load_current(template) if template else None
    fill_classes(quotes, cur)
    return build_report(out_path, root, quotes, dropped, sc.skipped, cur, start, end,
                        others=sc.others, outside=len(kept) - len(quotes))


def _remembered_template() -> str:
    """이 PC 의 견적서작성이 기억한 통합양식 경로 (없거나 못 읽으면 '')."""
    try:
        import app_settings
        path = app_settings.get_pc_path(app_settings.Key.TEMPLATE_PATH)
        return path if path and os.path.isfile(path) else ""
    except Exception:
        return ""


def _date(text: str) -> datetime:
    for fmt in ("%Y-%m-%d", "%Y%m%d", "%Y-%m", "%Y%m", "%Y"):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    raise argparse.ArgumentTypeError(f"날짜 형식이 아닙니다: {text} (예: 2026-01-01)")


def main(argv: Optional[List[str]] = None) -> int:
    if argv is None and len(sys.argv) == 1:          # 인자 없이 실행(더블클릭 등) → 화면
        import analyze_quotes_gui
        return analyze_quotes_gui.main()
    ap = argparse.ArgumentParser(description="견적서 폴더를 분석해 단가조정용 집계 엑셀을 만듭니다.")
    ap.add_argument("folder", nargs="?", help="견적서 폴더 (기본: 프로그램 폴더의 '견적서')")
    ap.add_argument("--template", default=None, help="통합양식 (현재 단가 비교용, 기본: 이 PC 가 기억한 양식)")
    ap.add_argument("--from", dest="start", type=_date, help="이 날부터 (예: 2026-01-01)")
    ap.add_argument("--to", dest="end", type=_date, help="이 날까지 (예: 2026-12-31)")
    ap.add_argument("--year", type=int, help="이 해 전체 (--from/--to 대신)")
    ap.add_argument("--out", help="결과 엑셀 경로 (기본: 견적서 폴더 옆 견적분석_날짜.xlsx)")
    ap.add_argument("--no-open", action="store_true", help="다 만든 뒤 엑셀을 열지 않음")
    a = ap.parse_args(argv)

    root = os.path.abspath(a.folder or os.path.join(exe_dir(), quote_config.QuoteConfig()["name.out_dir"]))
    if not os.path.isdir(root):
        print(f"견적서 폴더가 없습니다: {root}", file=sys.stderr)
        return 2
    start, end = a.start, a.end
    if a.year:
        start, end = datetime(a.year, 1, 1), datetime(a.year, 12, 31)
    elif end is not None and (end.hour, end.minute) == (0, 0):
        end = end.replace(hour=23, minute=59, second=59)
    template = a.template if a.template is not None else _remembered_template()
    if template and not os.path.isfile(template):
        print(f"통합양식을 찾을 수 없습니다: {template}", file=sys.stderr)
        return 2
    out = a.out or os.path.join(os.path.dirname(root), f"견적분석_{datetime.now():%y%m%d_%H%M}.xlsx")

    print(f"견적서 폴더: {root}")
    print(f"통합양식: {template or '(없음 — 현재 단가 비교 안 함)'}")
    def _print(i: int, n: int) -> None:
        if i % 50 == 0 or i == n:
            print(f"  읽는 중 {i}/{n}", flush=True)

    analyze(root, out, template, start, end, progress=_print)
    print(f"완료: {out}")
    if not a.no_open and hasattr(os, "startfile"):
        os.startfile(out)                            # noqa: S606 (Windows 에서 결과 열기)
    return 0


if __name__ == "__main__":
    sys.exit(main())
