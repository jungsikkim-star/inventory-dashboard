"""
쿠팡 VF & 평택(본창고) 통합 마스터 발주 · 매출 대시보드  (v4)

화면 구성
  🏠 홈            : 이번 달 매출·목표 진행률, 공장 발주 할 일, 입고·납품 점검, 7일 내 쿠팡 PO
  💰 매출 · 쿠팡 PO : 상품군별/품목별 월 매출(실적·확정·예측), 재고부족 손실, 월별 추이, SKU 상세
  📦 재고 · 공장 발주: 발주 데드라인 마스터 표, 개별 SKU 재고 곡선
  🏭 발주 시뮬레이터: 발주 수량·입고일을 넣어 결품·회복 매출 비교
  🛠️ 데이터 설정    : 입고 일정 보정, PO 품명 매칭, 상품군 규칙, 월 목표, 데이터 점검
  사이드바          : 엑셀 업로드, 기준일, VAT·재고 제약·수요 보정, 엑셀 리포트 다운로드, 고급 설정

선택 시트 '목표': [상품군 | 2026-10 | 2026-11 ...] 형태, 단위 만원 ('전체' 행 가능)

업로드 엑셀 구조
  - '쿠팡PO' 탭(맨 앞): 날짜 / 품명 / VF_매입(BOX) / 수량(PLT) / 단가 / 매출합계 / 구분(센터)
      → 헤더에 '날짜'와 '단가'가 있는 시트는 자동으로 PO 이력 시트로 인식합니다.
  - 월별 시트('9월', '10월' ...)
      상단 헤더 3행: [구분/품명/일자] [요일] [합계, MMDD 날짜]
      일자별 출고 → 납품 MOQ → VF재고 → 평택재고 → 평택 안전재고(45일분) → 발주필요
      그 오른쪽: '발주일 : ○월○일 / 입고일 : ○월○일' 형태의 공장 입고 스케줄 컬럼들

핵심 가정 (사이드바에서 조정 가능)
  - 구분이 '밀크런'인 품목은 VF재고가 없고, 일자별 출고 = 평택에서 쿠팡으로 직접 나간 물량.
  - 그 외(벤플/글로브 등)는 VF재고가 고객 출고로 줄고, VF가 트리거 밑으로 내려가면
    쿠팡 PO가 발생해 평택 재고가 MOQ × 배수만큼 VF로 이동.
  - 공장 발주 데드라인 = (안전재고 도달일 또는 평택 결품일) - 리드타임.

쿠팡 PO 예측 (v3 추가)
  - PO 1회 수량 = 최근 N회 PO(일자별 합) 수량의 중앙값
  - 출고율   = VF형: 시트의 최근 7일 출고 평균 / 밀크런: 최근 28일 PO 실적 ÷ 28
  - PO 간격  = PO 1회 수량 ÷ 출고율
  - 차기 PO  = VF형은 '마지막 PO 이후 실제 출고량'이 PO 1회 수량을 채우는 날,
               밀크런은 마지막 PO(이미 잡힌 미래 PO 포함) + PO 간격
  - 예상 매출 = PO 수량 × 최근 단가 (재고 제약 반영 시 평택 재고+발주완료 입고분 안에서만 납품)
"""
import calendar
import dataclasses
import difflib
import hashlib
import html
import math
import re
import statistics
import threading
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone

import pandas as pd
import plotly.graph_objects as go
import streamlit as _st_real

# ── 화면 없이 계산만 하는 모드 (거래처 화면용)
# 거래처 화면도 같은 계산 코드를 돌리되, 그동안의 st.* 출력은 브라우저로 한 글자도 보내지 않는다.
# 세션마다 스레드가 따로라서 thread-local 플래그로 그 세션만 조용히 만든다 (다른 사용자 화면에는 영향 없음).
_SILENT = threading.local()


class _Null:
    """조용한 모드에서 st.* 출력 대신 쓰는 빈 객체. 위젯은 기본값을 돌려준다."""
    def __getattr__(self, n):
        return _silent_attr(n)

    def __call__(self, *a, **k):
        return _Null()

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False

    def __iter__(self):
        return iter(())

    def __bool__(self):
        return False


def _w_number(label, min_value=None, max_value=None, value="min", *a, **k):
    return (min_value or 0) if value == "min" else value


def _w_value(default):
    def f(label=None, value=default, *a, **k):
        return value
    return f


def _w_select(label, options, index=0, *a, **k):
    options = list(options)
    return options[index] if options and index is not None else None


def _silent_attr(n):
    w = {"number_input": _w_number,
         "slider": lambda label, min_value=None, max_value=None, value=None, *a, **k: value if value is not None else min_value,
         "checkbox": _w_value(False), "toggle": _w_value(False), "text_input": _w_value(""),
         "date_input": _w_value(None), "selectbox": _w_select, "radio": _w_select,
         "multiselect": lambda label, options, default=None, *a, **k: list(default or []),
         "data_editor": lambda data, *a, **k: data, "button": lambda *a, **k: False,
         "download_button": lambda *a, **k: False, "file_uploader": lambda *a, **k: None,
         "columns": lambda spec, *a, **k: [_Null() for _ in range(spec if isinstance(spec, int) else len(spec))],
         "tabs": lambda names, *a, **k: [_Null() for _ in names]}
    return w.get(n) or _Null()


_PASS = {"session_state", "secrets", "cache_data", "cache_resource", "column_config", "set_page_config"}


class _StProxy:
    def __getattr__(self, n):
        if getattr(_SILENT, "on", False) and n not in _PASS:
            return _silent_attr(n)
        return getattr(_st_real, n)


st = _StProxy()


class silent_ui:
    def __enter__(self):
        _SILENT.on = True

    def __exit__(self, *a):
        _SILENT.on = False
        return False

KST = timezone(timedelta(hours=9))
HORIZON = 180          # 시뮬레이션 기간(일). 리드타임(최대 120일) 이후까지 볼 수 있어야 함
CHART_DAYS = 90
DEFAULT_MOQ = 100      # MOQ 미기재 시 임시값
PERIOD_DAY = {"초": 10, "중": 20, "말": None}   # '11월초/12월 중순/9월말' → 보수적으로 순의 끝날, 말=말일
FORECAST_MONTHS = 6    # PO/매출 예측 범위: 기준월 포함 6개월
NO_MATCH = "(매칭 안 함)"
# 쿠팡 PO 데이터에는 없지만 목표는 관리하는 상품군 (목표 표 맨 위에 표시, '기타매출' 시트 기본 상품군)
EXTRA_TARGET_GROUPS = ["네이버 두부모래"]


# ─────────────────────────────── 공통 유틸 ───────────────────────────────
def today_kst() -> date:
    return datetime.now(KST).date()


def clean_txt(v) -> str:
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return ""
    return re.sub(r"\s+", "", str(v))


def to_num(v):
    """숫자면 float, 빈칸/문자(전량, O, X 등)면 None."""
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip())
    except ValueError:
        return None


def to_date(v):
    """datetime / date / 엑셀 날짜 일련번호(46212 등) / 'YYYY-MM-DD' 문자열 → date."""
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        if pd.isna(v) or not 20000 < v < 80000:
            return None
        return date(1899, 12, 30) + timedelta(days=int(v))
    m = re.match(r"\s*(\d{4})[-./](\d{1,2})[-./](\d{1,2})", str(v))
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def md_of(text: str):
    """'0901' / '901' → (9, 1). 날짜처럼 안 보이면 None."""
    if not text.isdigit() or not 3 <= len(text) <= 4:
        return None
    s = text.zfill(4)
    mo, dy = int(s[:2]), int(s[2:])
    return (mo, dy) if 1 <= mo <= 12 and 1 <= dy <= 31 else None


def add_months(y: int, m: int, k: int):
    t = y * 12 + (m - 1) + k
    return t // 12, t % 12 + 1


def month_end(y: int, m: int) -> date:
    return date(y, m, calendar.monthrange(y, m)[1])


_MD = re.compile(r"(\d{1,2})월(\d{1,2})일")
_SL = re.compile(r"(\d{1,2})[/.](\d{1,2})")
_MP = re.compile(r"(\d{1,2})월(초순|초|중순|중|하순|말)")


def parse_kr_date(text: str, anchor: date, not_before: date = None):
    """'9월4일' '10월 10일' '11월초' '12월 중순' '9월말' → (date, 추정여부). 연도는 anchor 근처로 추정."""
    t = clean_txt(text)
    est, dy = False, None
    m = _MD.search(t) or _SL.search(t)
    if m:
        mo, dy = int(m.group(1)), int(m.group(2))
    else:
        m = _MP.search(t)
        if not m:
            return None, False
        mo, kw, est = int(m.group(1)), m.group(2), True
        key = "초" if kw.startswith("초") else "중" if kw.startswith("중") else "말"
        dy = PERIOD_DAY[key]
    if not 1 <= mo <= 12:
        return None, False
    cands = []
    for y in (anchor.year - 1, anchor.year, anchor.year + 1):
        last = calendar.monthrange(y, mo)[1]
        cands.append(date(y, mo, min(dy or last, last)))
    if not_before:
        later = [d for d in cands if d >= not_before]
        return (min(later) if later else max(cands)), est
    return min(cands, key=lambda d: abs((d - anchor).days)), est


# ─────────────────────────────── 엑셀 파싱 ───────────────────────────────
def match_columns(headers):
    idx = {}
    for i, h in enumerate(headers):
        H = h.upper()
        if "품명" in h:
            idx.setdefault("name", i)
        elif "SKU" in H:
            idx.setdefault("sku", i)
        elif "구분" in h or "유형" in h:
            idx.setdefault("cat", i)
        elif "MOQ" in H or "납품" in h:
            idx.setdefault("moq", i)
        elif "안전재고" in h:
            idx.setdefault("safety", i)
        elif "VF" in H and ("재고" in h or "수량" in h):
            idx.setdefault("vf", i)
        elif ("평택" in h or "본창고" in h or "본물류" in h) and "재고" in h:
            idx.setdefault("main", i)
    return idx


def parse_sheet(raw: pd.DataFrame, sheet_name: str, fallback_year: int) -> dict:
    n_rows, n_cols = raw.shape
    sku_row, best = None, (0, None)
    for r in range(min(8, n_rows)):
        vals = [clean_txt(x) for x in raw.iloc[r].tolist()]
        if sku_row is None and "품명" in vals:
            sku_row = r
        cnt = sum(1 for v in vals if md_of(v))
        if cnt > best[0]:
            best = (cnt, r)
    date_row = best[1] if best[0] >= 5 else None
    data_start = max(1 if sku_row is None else sku_row, 2 if date_row is None else date_row) + 1

    # 시트 제목('26년 9월')에서 연/월
    title = " ".join(clean_txt(raw.iat[r, c]) for r in range(min(3, n_rows)) for c in range(min(4, n_cols)))
    tm = re.search(r"(\d{2,4})년(\d{1,2})월", title)
    nm = re.search(r"(\d{1,2})월", sheet_name)
    title_mismatch = ""
    if tm:
        year = int(tm.group(1)) + (2000 if int(tm.group(1)) < 100 else 0)
        month = int(tm.group(2))
        if nm and int(nm.group(1)) != month:      # 시트를 복사해 만들고 제목('26년 10월')을 안 고친 경우 → 시트 이름을 따름
            title_mismatch = f"제목은 {month}월, 시트 이름은 {int(nm.group(1))}월"
            new_m = int(nm.group(1))
            year += 1 if new_m < month and month - new_m > 6 else 0
            month = new_m
    else:
        year, month = fallback_year, int(nm.group(1)) if nm else 0

    headers = []
    for c in range(n_cols):
        pieces = []
        for r in range(data_start):
            t = clean_txt(raw.iat[r, c])
            if t and t not in pieces:
                pieces.append(t)
        headers.append("_".join(pieces))
    cols = match_columns(headers)
    if "name" not in cols:
        raise ValueError(f"시트 '{sheet_name}'에서 '품명' 컬럼을 찾지 못했습니다.")

    # 기준일(헤더의 =TODAY() 캐시값)
    snapshot = None
    for key in ("vf", "main"):
        if key in cols:
            for r in range(data_start):
                v = raw.iat[r, cols[key]]
                if isinstance(v, date):
                    snapshot = v.date() if isinstance(v, datetime) else v
                    break
        if snapshot:
            break

    # 일자 컬럼
    date_cols = {}
    if date_row is not None:
        for c in range(n_cols):
            md = md_of(clean_txt(raw.iat[date_row, c]))
            if md:
                try:
                    date_cols[date(year, md[0], md[1])] = c
                except ValueError:      # 예: 9월 31일
                    pass

    # 입고 스케줄 컬럼 ('발주일 : ○ / 입고일 : ○')
    anchor = date(year, month or 1, 15)
    inbound_cols, unparsed = [], []
    for c in range(n_cols):
        pieces = [raw.iat[r, c] for r in range(data_start)]
        joined = "|".join(clean_txt(p) for p in pieces)
        a_m = re.search(r"(입고일|입항일|도착일|입고예정일?)[:：]?([^|]*)", joined)     # '입고일'·'입항일' 둘 다
        if not a_m:
            continue
        a_txt, port = a_m.group(2), a_m.group(1) == "입항일"
        o_m = re.search(r"발주일[:：]?([^|]*)", joined)
        order, o_est = (parse_kr_date(o_m.group(1), anchor) if o_m else (None, False))
        arrival, a_est = parse_kr_date(a_txt, anchor, not_before=order)
        group = next((re.sub(r"\s+", " ", str(p)).strip() for p in pieces
                      if clean_txt(p) and "발주일" not in clean_txt(p)
                      and not re.search(r"입고일|입항일|도착일|입고예정", clean_txt(p))), "미분류")
        if arrival is None:
            unparsed.append(f"{group} / {a_txt}")
            continue
        inbound_cols.append(dict(col=c, group=group, order=order, arrival=arrival, est=bool(o_est or a_est), arr_est=a_est,
                                 raw_order=(o_m.group(1) if o_m else ""), raw_arrival=a_txt, port=port))

    # 품목 행
    rows, valid_idx = [], []
    for r in range(data_start, n_rows):
        nm = raw.iat[r, cols["name"]]
        key = clean_txt(nm)
        if not key or key.lower() == "nan" or "합계" in key or key in ("평균", "비고"):
            continue
        cat_raw = raw.iat[r, cols["cat"]] if "cat" in cols else None
        if "합계" in clean_txt(cat_raw):
            continue
        valid_idx.append(r)

    entered = set()
    for d, c in date_cols.items():
        if any(pd.notna(raw.iat[r, c]) for r in valid_idx):
            entered.add(d)          # 한 품목이라도 값이 있으면 '입력된 날'

    for r in valid_idx:
        moq_raw = raw.iat[r, cols["moq"]] if "moq" in cols else None
        vf = to_num(raw.iat[r, cols["vf"]]) if "vf" in cols else None
        cat_raw = raw.iat[r, cols["cat"]] if "cat" in cols else None
        inbound = []
        for ic in inbound_cols:
            q = to_num(raw.iat[r, ic["col"]])
            if q and q > 0:
                inbound.append((ic["arrival"], q, ic["arr_est"], ic["group"], ic["order"], ic["col"]))
        sku_v = raw.iat[r, cols["sku"]] if "sku" in cols else None
        sku_n = to_num(sku_v)
        rows.append(dict(
            key=clean_txt(raw.iat[r, cols["name"]]),
            name=str(raw.iat[r, cols["name"]]).strip(),
            sku=(str(int(sku_n)) if sku_n else clean_txt(sku_v)) if sku_v is not None and clean_txt(sku_v) else "",
            cat=str(cat_raw).strip() if clean_txt(cat_raw) else "기타",
            moq=to_num(moq_raw), moq_all=clean_txt(moq_raw) == "전량",
            vf=vf,
            main=(to_num(raw.iat[r, cols["main"]]) or 0.0) if "main" in cols else 0.0,
            has_stock=any(to_num(raw.iat[r, cols[k]]) is not None for k in ("main", "vf") if k in cols),
            safety=(to_num(raw.iat[r, cols["safety"]]) or 0.0) if "safety" in cols else 0.0,
            sales={d: (to_num(raw.iat[r, c]) or 0.0) for d, c in date_cols.items() if d in entered},
            inbound=inbound,
        ))

    missing = [k for k in ("moq", "vf", "main") if k not in cols]
    return dict(name=sheet_name, year=year, month=month, snapshot=snapshot, rows=rows,
                entered=sorted(entered), inbound_cols=inbound_cols, unparsed=unparsed, missing=missing,
                has_data=bool(entered) or any(r["has_stock"] for r in rows), title_mismatch=title_mismatch)


def is_po_sheet(raw: pd.DataFrame) -> bool:
    """헤더(앞 8행)에 '단가'와 '날짜/일자'가 같이 있으면 쿠팡 PO 이력 시트로 본다."""
    for r in range(min(8, raw.shape[0])):
        vals = {clean_txt(x) for x in raw.iloc[r].tolist()}
        if "단가" in vals and ("날짜" in vals or "일자" in vals):
            return True
    return False


def parse_po_sheet(raw: pd.DataFrame, sheet_name: str) -> dict:
    n_rows = raw.shape[0]
    hr = next(r for r in range(min(8, n_rows)) if "단가" in {clean_txt(x) for x in raw.iloc[r].tolist()})
    hdr = [clean_txt(x) for x in raw.iloc[hr].tolist()]

    def find(pred):
        return next((i for i, h in enumerate(hdr) if h and pred(h)), None)

    c_date = find(lambda h: h in ("날짜", "일자", "PO일자", "발주일"))
    c_name = find(lambda h: "품명" in h or "상품명" in h)
    c_qty = find(lambda h: "매입" in h or "BOX" in h.upper() or "확정수량" in h)
    if c_qty is None:
        c_qty = find(lambda h: "수량" in h and "PLT" not in h.upper())
    c_price = find(lambda h: "단가" in h)
    c_ctr = find(lambda h: h in ("구분", "센터", "입고센터", "물류센터"))
    miss = [k for k, v in (("날짜", c_date), ("품명", c_name), ("수량", c_qty), ("단가", c_price)) if v is None]
    if miss:
        raise ValueError(f"PO 시트에서 {', '.join(miss)} 컬럼을 찾지 못했습니다.")

    recs, bad_date = [], 0
    for r in range(hr + 1, n_rows):
        nm = raw.iat[r, c_name]
        if not clean_txt(nm):
            continue
        d = to_date(raw.iat[r, c_date])
        if d is None:
            bad_date += 1
            continue
        ctr = raw.iat[r, c_ctr] if c_ctr is not None else None
        recs.append(dict(date=d, name=re.sub(r"\s+", " ", str(nm)).strip(),
                         qty=to_num(raw.iat[r, c_qty]) or 0.0, price=to_num(raw.iat[r, c_price]) or 0.0,
                         center=re.sub(r"\s+", " ", str(ctr)).strip() if clean_txt(ctr) else ""))
    return dict(name=sheet_name, rows=recs, bad_date=bad_date)


def parse_month_label(v, ref_year: int):
    if isinstance(v, (datetime, date)):
        return v.year, v.month
    t = clean_txt(v)
    for pat, f in ((r"^(\d{4})[-./년](\d{1,2})", lambda m: (int(m.group(1)), int(m.group(2)))),
                   (r"^(\d{2})년(\d{1,2})월", lambda m: (2000 + int(m.group(1)), int(m.group(2)))),
                   (r"^(\d{1,2})월$", lambda m: (ref_year, int(m.group(1))))):
        m = re.match(pat, t)
        if m and 1 <= f(m)[1] <= 12:
            return f(m)
    return None


def parse_target_sheet(raw: pd.DataFrame, ref_year: int) -> dict:
    """'목표' 시트: [상품군 | 2026-10 | 2026-11 ...] 형태, 단위 만원. → {(연, 월): {상품군: 만원}}"""
    n = raw.shape[0]
    hr = next((r for r in range(min(10, n)) if "상품군" in {clean_txt(x) for x in raw.iloc[r].tolist()}), None)
    if hr is None:
        raise ValueError("목표 시트에서 '상품군' 헤더를 찾지 못했습니다.")
    hdr = raw.iloc[hr].tolist()
    gcol = next(i for i, h in enumerate(hdr) if clean_txt(h) == "상품군")
    mcols = {c: parse_month_label(h, ref_year) for c, h in enumerate(hdr) if c != gcol}
    mcols = {c: ym for c, ym in mcols.items() if ym}
    out = {}
    for r in range(hr + 1, n):
        g = raw.iat[r, gcol]
        if not clean_txt(g):
            continue
        for c, ym in mcols.items():
            v = to_num(raw.iat[r, c])
            if v:
                out.setdefault(ym, {})[str(g).strip()] = v / 1e4 if v >= 1e6 else v   # 100만 이상이면 '원'으로 적은 것으로 보고 환산
    return out


def parse_manual_sales(raw: pd.DataFrame, ref_year: int) -> list:
    """'기타매출' 시트: [날짜 | 상품군 | (매입금액) | 매출금액 | (메모)]. 날짜 대신 '2026-10' 같은 월만 적으면 그 달 1일로 봅니다."""
    n = raw.shape[0]
    hr = next((r for r in range(min(10, n))
               if any("매출" in clean_txt(x) or "금액" in clean_txt(x) for x in raw.iloc[r].tolist())
               and any(clean_txt(x) in ("날짜", "일자", "월", "기간") for x in raw.iloc[r].tolist())), None)
    if hr is None:
        raise ValueError("기타매출 시트에서 '날짜'와 '매출금액' 헤더를 찾지 못했습니다.")
    hdr = [clean_txt(x) for x in raw.iloc[hr].tolist()]
    c_d = next(i for i, h in enumerate(hdr) if h in ("날짜", "일자", "월", "기간"))
    c_a = next((i for i, h in enumerate(hdr) if "매출" in h), None)                      # 매출금액
    if c_a is None:
        c_a = next(i for i, h in enumerate(hdr) if "금액" in h and "매입" not in h)
    c_b = next((i for i, h in enumerate(hdr) if "매입" in h), None)                      # 매입금액 (선택)
    c_g = next((i for i, h in enumerate(hdr) if h in ("상품군", "품명", "채널", "구분")), None)
    out = []
    for r in range(hr + 1, n):
        v = raw.iat[r, c_d]
        d = to_date(v)
        if d is None:
            ym = parse_month_label(v, ref_year)
            d = date(ym[0], ym[1], 1) if ym else None
        amt = to_num(raw.iat[r, c_a])
        buy = to_num(raw.iat[r, c_b]) if c_b is not None else None
        if d is None or not (amt or buy):
            continue
        g = raw.iat[r, c_g] if c_g is not None else None
        out.append(dict(date=d, amount=amt or 0.0, buy=buy, group=str(g).strip() if clean_txt(g) else EXTRA_TARGET_GROUPS[0]))
    return out


def parse_purchase_sheet(raw: pd.DataFrame, sheet_name: str) -> dict:
    """'매입' 시트: [입고일 | 품명 | 수량 | 매입단가 | 매입금액 | (공장/비고)]. 단가와 금액 중 하나만 있어도 됨. 금액은 VAT 별도(공급가)."""
    n = raw.shape[0]
    hr = next((r for r in range(min(10, n)) if "품명" in {clean_txt(x) for x in raw.iloc[r].tolist()}), None)
    if hr is None:
        raise ValueError("매입 시트에서 '품명' 헤더를 찾지 못했습니다.")
    hdr = [clean_txt(x) for x in raw.iloc[hr].tolist()]
    find = lambda pred: next((i for i, h in enumerate(hdr) if h and pred(h)), None)
    c_d = find(lambda h: h in ("입고일", "날짜", "일자", "매입일", "입고일자"))
    c_n = find(lambda h: "품명" in h)
    c_k = next((i for i, h in enumerate(hdr) if "품명" in h and i != c_n), None)     # '2026-07-06_품명' 같은 조합 키 칸
    c_q = find(lambda h: "입고" in h and "일" not in h)                                  # 평택입고(BOX)
    if c_q is None:
        c_q = find(lambda h: "BOX" in h.upper())
    if c_q is None:
        c_q = find(lambda h: "수량" in h and "PLT" not in h.upper())
    c_u = find(lambda h: "단가" in h)
    c_a = find(lambda h: ("금액" in h or "합계" in h) and "단가" not in h)
    c_s = find(lambda h: h in ("공장", "매입처", "거래처", "공급처", "구분"))
    miss = [k for k, v in (("입고일", c_d), ("품명", c_n), ("수량", c_q)) if v is None]
    if miss or (c_u is None and c_a is None):
        raise ValueError(f"매입 시트에서 {', '.join(miss) or '매입단가/매입금액'} 칸을 찾지 못했습니다.")
    recs, bad, mism = [], 0, []
    for r in range(hr + 1, n):
        nm = raw.iat[r, c_n]
        if not clean_txt(nm):
            continue
        dv = raw.iat[r, c_d]
        d = to_date(dv)
        if d is None and c_k is not None:                       # 날짜가 '07월 06일' 글자면 조합 키의 연도까지 있는 날짜 사용
            d = to_date(str(raw.iat[r, c_k])[:10])
        if d is None and clean_txt(dv):
            d = parse_kr_date(str(dv), today_kst())[0]
        q = to_num(raw.iat[r, c_q])
        if q == 0:                                              # 수량 0인 줄은 입고 없음 → 조용히 건너뜀
            continue
        u = to_num(raw.iat[r, c_u]) if c_u is not None else None
        a = to_num(raw.iat[r, c_a]) if c_a is not None else None
        if d is None or not q:
            bad += 1
            continue
        if a is None and u is not None:
            a = u * q
        if u is None and a is not None:
            u = a / q
        if u is not None and a is not None and abs(a - u * q) > max(1.0, abs(u * q) * 0.005):   # 합계 오타 → 수량 × 단가 사용
            mism.append(f"{d:%m/%d} {str(nm).strip()}: {q:,.0f} × {u:,.0f} = {u * q:,.0f}인데 합계 {a:,.0f}")
            a = u * q
        if a is None:
            bad += 1
            continue
        sup = raw.iat[r, c_s] if c_s is not None else None
        recs.append(dict(date=d, name=re.sub(r"\s+", " ", str(nm)).strip(), qty=q, unit=u, amount=a,
                         supplier=str(sup).strip() if clean_txt(sup) else ""))
    return dict(name=sheet_name, rows=recs, bad=bad, mismatch=mism)


def is_purchase_sheet(raw: pd.DataFrame, sheet_name: str) -> bool:
    """매입(평택 입고) 시트: 헤더에 '평택입고'나 '매입합계'가 있거나, 시트 이름에 '매입'이 있는데 쿠팡 PO 시트가 아닌 것."""
    for r in range(min(8, raw.shape[0])):
        vals = {clean_txt(x) for x in raw.iloc[r].tolist()}
        if any("평택입고" in v or "매입합계" in v or "매입금액" in v for v in vals):
            return True
    return "매입" in sheet_name and "PO" not in sheet_name.upper()


# ─────────────────────────────── 수입원가 · 환율 ───────────────────────────────
def _cur_code(v):
    t = str(v or "").strip().upper()
    if any(k in t for k in ("USD", "$", "달러", "DOLLAR")):
        return "USD"
    if any(k in t for k in ("CNY", "CNH", "RMB", "위안", "元", "¥", "YUAN")):
        return "CNY"
    return None


def is_import_sheet(raw: pd.DataFrame, sheet_name: str) -> bool:
    if "수입원가" in sheet_name.replace(" ", ""):
        return True
    for r in range(min(10, raw.shape[0])):
        vals = [clean_txt(x).upper() for x in raw.iloc[r].tolist()]
        if any("FOB" in v for v in vals) and any("통화" in v for v in vals):
            return True
    return False


def parse_import_sheet(raw: pd.DataFrame, sheet_name: str) -> dict:
    """'수입원가' 시트: [품명 | 통화(USD/CNY) | FOB 단가 | 개당 운임(원) | 공급가]. 상품당 한 줄, 한 번 등록해 두면 됨."""
    hr = next((r for r in range(min(15, raw.shape[0]))
               if any("FOB" in clean_txt(x).upper() for x in raw.iloc[r].tolist())
               and any("통화" in clean_txt(x) for x in raw.iloc[r].tolist())), None)
    if hr is None:
        raise ValueError("'통화'와 'FOB 단가' 머리글을 찾지 못했어요")
    hdr = [clean_txt(x) for x in raw.iloc[hr].tolist()]

    def col(*keys):
        return next((i for i, h in enumerate(hdr) if h and any(k in h.upper() for k in keys)), None)
    c_nm, c_cur, c_fob = col("품명", "상품명"), col("통화"), col("FOB")
    c_fr, c_pr = col("운임", "부대"), col("공급가", "판매가")
    rows, bad = [], []
    for r in range(hr + 1, raw.shape[0]):
        v = raw.iloc[r].tolist()
        nm = v[c_nm] if c_nm is not None else None
        if not clean_txt(nm):
            continue
        cur, fob = _cur_code(v[c_cur]) if c_cur is not None else None, to_num(v[c_fob]) if c_fob is not None else None
        if not cur or not fob:
            bad.append(re.sub(r"\s+", " ", str(nm)).strip())
            continue
        rows.append(dict(name=re.sub(r"\s+", " ", str(nm)).strip(), cur=cur, fob=float(fob),
                         freight=float(to_num(v[c_fr]) or 0.0) if c_fr is not None else 0.0,
                         price=(to_num(v[c_pr]) or None) if c_pr is not None else None))
    return dict(name=sheet_name, rows=rows, bad=bad)


EXIM_URLS = ("https://oapi.koreaexim.go.kr/site/program/financial/exchangeJSON",
             "https://www.koreaexim.go.kr/site/program/financial/exchangeJSON")
EXIM_CODES = {"USD": ("USD",), "CNY": ("CNH", "CNY")}
FX_LABEL = {"USD": "원/달러", "CNY": "원/위안"}
FX_DEFAULT = {"USD": 1400.0, "CNY": 195.0}


class FxError(Exception):
    def __init__(self, msg, fatal=False):
        super().__init__(msg)
        self.fatal = fatal                # 인증키 오류·한도 초과 = 더 조회해도 소용없음


def _exim_day(key: str, d: date) -> dict:
    """수출입은행 고시 매매기준율 하루치 → {'USD': 1405.5, 'CNY': 195.2}. 주말·공휴일·고시 전(11시 전)이면 {}."""
    import requests
    last = None
    for u in EXIM_URLS:
        try:
            with requests.Session() as s:
                r = s.get(u, params=dict(authkey=key, searchdate=f"{d:%Y%m%d}", data="AP01"), timeout=(6, 30),
                          headers={"User-Agent": "Mozilla/5.0"})
                r.raise_for_status()
                js = r.json() if r.text.strip() else []
        except Exception as e:          # 새 도메인 실패 시 예전 도메인으로 한 번 더
            last = e
            continue
        out = {}
        for x in js or []:
            res = x.get("result")
            if res == 3:
                raise FxError("수출입은행 인증키가 맞지 않아요", fatal=True)
            if res == 4:
                raise FxError("오늘 수출입은행 조회 한도(1,000회)를 다 썼어요", fatal=True)
            cu = str(x.get("cur_unit", "")).strip().upper()
            for k, codes in EXIM_CODES.items():
                if cu in codes:
                    val = to_num(str(x.get("deal_bas_r", "")).replace(",", ""))
                    if val:
                        out[k] = float(val)
        return out
    raise FxError(f"수출입은행 서버에 연결하지 못했어요 ({type(last).__name__})")


@st.cache_data(ttl=3 * 3600, show_spinner="수출입은행 고시 환율 불러오는 중… (처음 한 번만 1~2분)")
def fetch_fx_history(key: str, today_iso: str, days: int = 366):
    """최근 days일 일별 매매기준율. 받은 날짜는 서버 파일에 저장해 두고 새 날짜만 조회 (하루 한도 1,000회 보호)."""
    import json
    import os
    import tempfile
    from concurrent.futures import ThreadPoolExecutor
    path = os.path.join(tempfile.gettempdir(), f"exim_fx_{hashlib.md5(key.encode()).hexdigest()[:8]}.json")
    today = date.fromisoformat(today_iso)
    try:
        with open(path, encoding="utf-8") as fh:
            cache = json.load(fh)
    except Exception:
        cache = {}
    need = []
    for i in range(days):
        d = today - timedelta(days=i)
        k = d.isoformat()
        if d.weekday() >= 5 or (k in cache and (d < today or cache[k])):
            continue                     # 주말 건너뜀 · 지난 날짜는 한 번 받으면 끝(공휴일 빈 값 포함) · 오늘은 고시될 때까지 다시
        need.append(d)
    errs, failed = [], 0
    if need:
        rest = need[1:]
        try:                             # 첫 건으로 인증키·한도부터 확인 (응답 지연은 계속 진행)
            v0 = _exim_day(key, need[0])
            if need[0] < today or v0:
                cache[need[0].isoformat()] = v0
        except FxError as e:
            if e.fatal:
                errs.append(str(e))
                rest = []
            else:
                failed += 1

        def job(d):
            try:
                return d, _exim_day(key, d), None
            except FxError as e:
                return d, None, e
        with ThreadPoolExecutor(max_workers=3) as ex:
            for d, v, e in ex.map(job, rest):
                if e is not None:
                    if e.fatal:
                        errs.append(str(e))
                    else:
                        failed += 1
                elif d < today or v:
                    cache[d.isoformat()] = v
        try:
            with open(path, "w", encoding="utf-8") as fh:
                json.dump(cache, fh)
        except Exception:
            pass
    if failed:
        errs.append(f"수출입은행 응답이 늦어 {failed}일치를 아직 못 받았어요. 빈 날은 직전 영업일 값으로 채웠고, "
                    "몇 시간 뒤 다시 열면 못 받은 날만 자동으로 다시 받아요.")
    recs = [dict(date=date.fromisoformat(k), asof=pd.Timestamp(k), **v) for k, v in cache.items()
            if v and today - timedelta(days=days) < date.fromisoformat(k) <= today]
    if not recs:
        return pd.DataFrame(columns=["USD", "CNY"]), sorted(set(errs))
    df = pd.DataFrame(recs).set_index("date").sort_index()
    df.index = pd.to_datetime(df.index)
    df = df.reindex(pd.date_range(df.index.min(), pd.Timestamp(today)), method="ffill")   # 주말·공휴일은 직전 영업일 값
    return df[[c for c in ("USD", "CNY", "asof") if c in df.columns]], sorted(set(errs))


@st.cache_data(ttl=3 * 3600, show_spinner="환율 불러오는 중…")
def fetch_fx_ecb(today_iso: str, days: int = 366):
    """유럽중앙은행 기준환율(Frankfurter 무료 API, 키 필요 없음). KRW/USD, KRW/CNY = KRW ÷ CNY. 수출입은행 연결이 안 될 때 대신 사용."""
    import requests
    today = date.fromisoformat(today_iso)
    start = today - timedelta(days=days - 1)
    last = None
    for host in ("https://api.frankfurter.dev/v1", "https://api.frankfurter.app"):
        try:
            r = requests.get(f"{host}/{start:%Y-%m-%d}..{today:%Y-%m-%d}", params=dict(base="USD", symbols="KRW,CNY"),
                             timeout=(6, 30), headers={"User-Agent": "Mozilla/5.0"})
            r.raise_for_status()
            rates = r.json().get("rates", {})
            recs = [dict(date=pd.Timestamp(d), asof=pd.Timestamp(d), USD=v["KRW"], CNY=v["KRW"] / v["CNY"])
                    for d, v in rates.items() if v.get("KRW") and v.get("CNY")]
            if not recs:
                return pd.DataFrame(columns=["USD", "CNY"]), ["유럽중앙은행 환율 데이터가 비어 있어요"]
            df = pd.DataFrame(recs).set_index("date").sort_index()
            df = df.reindex(pd.date_range(df.index.min(), pd.Timestamp(today)), method="ffill")
            return df[["USD", "CNY", "asof"]], []
        except Exception as e:
            last = e
    return pd.DataFrame(columns=["USD", "CNY"]), [f"유럽중앙은행 환율도 불러오지 못했어요 ({type(last).__name__})"]


def load_fx(key: str):
    """수출입은행 고시 환율 우선. 키가 없거나 서버 연결이 안 되면 유럽중앙은행 기준환율로 대신. → (df, 경고, 출처)"""
    today = today_kst().isoformat()
    msgs = []
    if key:
        df, errs = fetch_fx_history(key, today)
        if not df.empty:
            return df, errs, "한국수출입은행 고시 매매기준율"
        msgs += errs
    df, errs = fetch_fx_ecb(today)
    if not df.empty:
        why = "수출입은행 서버에 연결이 안 돼서" if key else "수출입은행 인증키가 없어서"
        msgs.append(f"{why} 유럽중앙은행 기준환율로 대신 보여드려요. 국내 고시 환율과 몇 원 차이가 날 수 있어요.")
        return df, msgs, "유럽중앙은행 기준환율 (대체)"
    return df, msgs + errs, ""



# 1회 PO 기본 수량 (쿠팡이 이 단위·배수로 PO를 냄). 품명에 키 문자열이 들어 있으면 적용.
# 엑셀에 'PO단위' 시트 [품명 | 1회 PO 수량]를 만들면 그 값이 우선합니다.
DEFAULT_PO_UNIT = {"장작, 10kg": 518, "장작, 20kg": 360}


def parse_po_unit_sheet(raw: pd.DataFrame) -> dict:
    hr = next((r for r in range(min(10, raw.shape[0]))
               if any("품명" in clean_txt(x) for x in raw.iloc[r].tolist())), 0)
    hdr = [clean_txt(x) for x in raw.iloc[hr].tolist()]
    c_nm = next((i for i, h in enumerate(hdr) if "품명" in h), 0)
    c_q = next((i for i, h in enumerate(hdr) if any(k in h for k in ("수량", "단위", "PO"))), 1)
    out = {}
    for r in range(hr + 1, raw.shape[0]):
        nm, q = raw.iloc[r, c_nm], to_num(raw.iloc[r, c_q]) if c_q < raw.shape[1] else None
        if clean_txt(nm) and q and q > 0:
            out[re.sub(r"\s+", " ", str(nm)).strip()] = float(q)
    return out



def fifo_costing(fcs, pur, items):
    """선입선출 원가. 품목별로 평택입고(매입) 건을 입고일 순으로 쌓고, 쿠팡 PO(실적·확정) 출고가 오래된 것부터 꺼내 쓴다.
    → ({id(PO이벤트): 개당 원가}, {품목: 평택 재고 금액(남은 최근 입고분부터)})
    - 매입 기록보다 앞선 출고(기록 시작 전 기초재고)는 첫 매입단가로 보고 쌓인 물량을 쓰지 않음
    - 그 날까지 들어온 물량이 모자라면 부족분은 가장 최근 매입단가로 계산"""
    lots = {}
    for r in sorted((r for r in pur if r.get("item") and r["qty"] > 0), key=lambda r: r["date"]):
        lots.setdefault(r["item"], []).append([r["date"], float(r["qty"]), r["amount"] / r["qty"]])
    ev_cost, by_item = {}, {}
    for f in fcs:
        if f.get("item") is not None and f["item"].name in lots and not f.get("manual"):
            by_item.setdefault(f["item"].name, []).extend(e for e in f["events"] if e["kind"] != "예측" and e["deliv"] > 0)
    for nm, evs in by_item.items():
        L = [list(x) for x in lots[nm]]
        p = 0
        for e in sorted(evs, key=lambda e: e["date"]):
            need, acc = float(e["deliv"]), 0.0
            if e["date"] < L[0][0]:                      # 매입 기록 시작 전 출고 = 기초재고
                ev_cost[id(e)] = L[0][2]
                continue
            while need > 1e-9 and p < len(L) and L[p][0] <= e["date"]:
                t = min(need, L[p][1])
                acc += t * L[p][2]
                L[p][1] -= t
                need -= t
                if L[p][1] <= 1e-9:
                    p += 1
            if need > 1e-9:                              # 들어온 물량보다 더 나감 → 직전 매입단가로
                avail = [x for x in L if x[0] <= e["date"]]
                acc += need * (avail[-1][2] if avail else L[0][2])
            ev_cost[id(e)] = acc / e["deliv"]
    stock_val = {}
    for it in items:                                     # 평택 재고 = 가장 최근 입고분부터 남아 있다고 봄
        if it.name not in lots or it.main <= 0:
            continue
        left, v = float(it.main), 0.0
        for d, q, u in reversed(lots[it.name]):
            t = min(left, q)
            v += t * u
            left -= t
            if left <= 1e-9:
                break
        if left > 1e-9:
            v += left * lots[it.name][0][2]
        stock_val[it.name] = v
    return ev_cost, stock_val


PORT_WAIT_MAX_DAYS = 45      # 입항일이 지난 입고 칸을 '평택 입고 대기'로 볼 최대 일수 (이보다 오래되면 이미 입고된 걸로 봄)
MTO_ORDER_DAYS = 14          # 주방용품(PO 맞춤 생산): 평택 결품이 이 일수 안이면 '발주 필요'

PARSER_VERSION = 17     # 파싱 결과 구조를 바꿀 때마다 올리면 Streamlit이 예전 캐시를 버리고 다시 파싱함


@st.cache_data(show_spinner="엑셀 분석 중...")
def load_workbook(file_bytes: bytes, parser_version: int = PARSER_VERSION) -> dict:
    """월별 재고 시트와 쿠팡 PO 이력 시트를 나눠 읽는다. 형식이 맞지 않는 시트는 건너뛰고 이유를 남긴다."""
    import io
    xl = pd.ExcelFile(io.BytesIO(file_bytes))
    sheets, po, skipped, targets, manual, purchases, imports, ignored, po_unit = [], [], [], {}, [], [], [], [], {}
    try:                                # 숨김 시트(참고·백업용)는 읽지 않음
        import openpyxl
        _wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True)
        hidden = {ws.title for ws in _wb.worksheets if ws.sheet_state != "visible"}
        _wb.close()
    except Exception:
        hidden = set()
    for s in xl.sheet_names:
        if s in hidden:
            ignored.append(f"{s} (숨김)")
            continue
        raw = xl.parse(s, header=None)
        try:
            if is_import_sheet(raw, s):
                imports.append(parse_import_sheet(raw, s))
            elif "PO단위" in s.replace(" ", "") or "1회PO" in s.replace(" ", ""):
                po_unit.update(parse_po_unit_sheet(raw))
            elif "기타매출" in s or "매출입력" in s:
                manual += parse_manual_sales(raw, today_kst().year)
            elif is_purchase_sheet(raw, s):
                purchases.append(parse_purchase_sheet(raw, s))
            elif "목표" in s:
                targets.update(parse_target_sheet(raw, today_kst().year))
            elif is_po_sheet(raw):
                po.append(parse_po_sheet(raw, s))
            else:
                sh = parse_sheet(raw, s, today_kst().year)
                # 재고 컬럼(MOQ·VF·본창고)이 하나도 없고 시트 이름도 'N월'이 아니면 참고용 시트로 보고 넘어감
                if len(sh["missing"]) >= 3 and not re.search(r"\d+\s*월", s):
                    ignored.append(f"{s} (재고 시트 형식 아님)")
                    continue
                sheets.append(sh)
        except Exception as e:          # 메모 탭 등 형식이 다른 시트 때문에 전체가 멈추지 않도록
            skipped.append(f"{s}: {e}")
    return dict(sheets=sheets, po=po, skipped=skipped, targets=targets, manual=manual, purchases=purchases, imports=imports,
                ignored=ignored, po_unit=po_unit)


def as_date(v):
    if v is None or (not isinstance(v, (date, datetime)) and pd.isna(v)):
        return None
    return v.date() if isinstance(v, datetime) else (v if isinstance(v, date) else None)


def shift_port_arrivals(sheets: list, days: int) -> list:
    """'입항일'로 적힌 입고 컬럼은 항구 도착일이라, 통관·운송 일수만큼 평택 입고일을 뒤로 민다."""
    if not days:
        return sheets
    out = []
    for sh in sheets:
        ports = {c["col"] for c in sh["inbound_cols"] if c.get("port")}
        if not ports:
            out.append(sh)
            continue
        cols = [dict(c, arrival=c["arrival"] + timedelta(days=days)) if c["col"] in ports else c for c in sh["inbound_cols"]]
        rows = [dict(r, inbound=[(a + timedelta(days=days) if col in ports else a, q, e, g, o, col)
                                 for (a, q, e, g, o, col) in r["inbound"]]) for r in sh["rows"]]
        out.append(dict(sh, inbound_cols=cols, rows=rows))
    return out


def apply_inbound_overrides(sheets: list, sheet_name: str, overrides: dict) -> list:
    """overrides = {컬럼번호: (발주일 또는 None, 입고일)}. 화면에서 직접 고친 날짜는 '확정'으로 취급한다."""
    if not overrides:
        return sheets
    out = []
    for sh in sheets:
        if sh["name"] != sheet_name:
            out.append(sh)
            continue
        cols = []
        for c in sh["inbound_cols"]:
            o = overrides.get(c["col"])
            cols.append(dict(c, order=o[0], arrival=o[1], est=False, arr_est=False) if o else c)
        rows = []
        for r in sh["rows"]:
            ib = []
            for (arr, q, est, g, od, col) in r["inbound"]:
                o = overrides.get(col)
                ib.append((o[1], q, False, g, o[0], col) if o else (arr, q, est, g, od, col))
            rows.append(dict(r, inbound=ib))
        out.append(dict(sh, inbound_cols=cols, rows=rows))
    return out


# ─────────────────────────────── 품목 구성 ───────────────────────────────
@dataclass
class Item:
    name: str
    cat: str
    is_milkrun: bool
    moq: float
    moq_all: bool
    moq_missing: bool
    vf: float
    main: float
    safety: float
    adu: float
    adu_days: int
    lt: int
    lt_src: str
    inbound: list          # [(도착일, 수량, 추정여부)]  ← 발주일이 기준일 이전인 '발주 완료' 건만 (재고 계산에 반영)
    inbound_detail: list   # 기준일 이후 도착하는 전체 입고 건 [{arrival, qty, est, group, order, ordered}]
    in_latest: bool
    sheet: str
    plan: dict             # {날짜: 수량} 기준일 이후 시트에 미리 입력된 출고(쿠팡 PO 예정)
    plan_until: object     # 예정 출고가 입력된 마지막 날짜 (없으면 None)
    sales: dict            # {날짜: 출고} 전 월 시트 합본 (PO 예측에 사용)
    policy: str = ""       # 공급 방식: "" 일반 발주 / "supply" 공장 공급 시 수령 / "mto" PO 맞춤 생산
    po_fixed: dict = None  # VF형: {날짜: 수량} 쿠팡PO 탭의 확정 PO + 이력 예측 PO — 그 날짜에 평택→VF 입고 (PO 날짜 = VF 입고일)
    po_conf: frozenset = frozenset()   # po_fixed 중 '확정' PO 날짜
    po_sched: dict = None  # 밀크런: {날짜: 수량} 쿠팡PO 탭의 확정 PO + 이력 예측 PO (매일 평균 대신 이 날짜에 묶어서 출고)
    sku: str = ""          # 쿠팡 SKU ID (월 시트 'sku id' 칸, 있으면 화면 품목명 앞에 표시)


def calc_adu(sales: dict, entered: list, base: date, window: int):
    """기준일 이전에 '입력된 날' 중 최근 window일의 평균 (빈 칸은 0, 미입력일은 제외)."""
    days = [d for d in entered if d < base][-window:]
    if not days:
        return 0.0, 0
    return sum(sales.get(d, 0.0) for d in days) / len(days), len(days)


def estimate_lead_times(sheets: list) -> dict:
    pairs = {}
    for sh in sheets:
        for c in sh["inbound_cols"]:
            if c["order"]:
                pairs.setdefault(c["group"], {})[(c["order"], c["arrival"])] = c["est"]
    out = {}
    for g, d in pairs.items():
        exact = [(a - o).days for (o, a), est in d.items() if not est]
        use = exact or [(a - o).days for (o, a) in d]
        out[g] = dict(median=int(statistics.median(use)), n=len(use), n_exact=len(exact))
    return out


def data_sheets(sheets) -> list:
    """재고·출고가 하나도 안 적힌 시트(다음 달 준비용으로 미리 만든 시트 등)는 빼고, 월 순서로 정렬."""
    ok = [s for s in sheets if s.get("has_data", True)] or list(sheets)
    return sorted(ok, key=lambda s: (s["year"], s["month"]))


def stock_sheet(sheets, base):
    """재고·입고 스케줄을 읽을 시트 = 기준일까지 VF 출고가 마지막으로 입력된 달의 시트.
    재고는 '전날 마감'이라 1/1에 12/31 출고까지 넣었다면 12월 시트, 1월 출고를 넣기 시작하면 1월 시트를 읽음.
    미리 만들어 둔 다음 달 시트의 재고는 쓰지 않음."""
    ok = data_sheets(sheets)
    if not ok:
        return None
    days = [d for s in ok for r in s["rows"] if not any(k in r["cat"] for k in ("밀크런", "글로브")) for d, q in r["sales"].items() if d <= base and q > 0]
    ref = max(days) if days else base
    cand = [s for s in ok if (s["year"], s["month"]) <= (ref.year, ref.month)]
    return cand[-1] if cand else ok[0]


def build_items(sheets, base, win_std, win_mr, default_lt, use_hist_lt, mr_keyword, include_stale, use_plan=True):
    sheets = data_sheets(sheets)
    cur = stock_sheet(sheets, base)
    latest = cur["name"]
    entered = sorted({d for s in sheets for d in s["entered"]})
    lt_est = estimate_lead_times(sheets)
    acc = {}
    for sh in sheets:                                   # 재고/MOQ/입고 스케줄은 해당 월 시트까지만, 출고(미래 계획 포함)는 모든 시트에서
        for r in sh["rows"]:
            a = acc.setdefault(r["key"], dict(sales={}, groups=set()))
            a["sales"].update(r["sales"])
            a["groups"] |= {g for (_, _, _, g, _, _) in r["inbound"]}
            if (sh["year"], sh["month"]) <= (cur["year"], cur["month"]):
                a["row"], a["sheet"] = r, sh["name"]
    items = []
    for a in acc.values():
        if "row" not in a:                              # 다음 달 시트에만 있는 품목
            continue
        r, in_latest = a["row"], a["sheet"] == latest
        if not in_latest and not include_stale:
            continue
        is_mr = mr_keyword in r["cat"]
        adu, n = calc_adu(a["sales"], entered, base, win_mr if is_mr else win_std)
        lt, src = int(default_lt), "기본값"
        if use_hist_lt:
            c = [(lt_est[g]["median"], g, lt_est[g]["n"]) for g in a["groups"] if g in lt_est]
            if c:
                v, g, cnt = max(c)
                lt, src = v, f"실적 {g} (n={cnt})"
        moq_missing = not r["moq_all"] and not (r["moq"] and r["moq"] > 0)
        plan = {d: q for d, q in a["sales"].items() if d >= base and q > 0} if use_plan else {}
        detail = []
        for (d_arr, q_in, est_in, grp, d_ord, _col) in r["inbound"]:
            if d_arr < base:
                # 입항일이 지났는데 월 시트에 아직 남아 있는 건 = 항구에서 프리타임 대기 중 (평택 재고엔 아직 없음)
                # → 오늘 평택에 들어오는 걸로 봄. 너무 오래된 칸(45일 넘게 지남)은 이미 입고된 걸로 보고 제외
                if (base - d_arr).days > PORT_WAIT_MAX_DAYS:
                    continue
                d_arr, grp = base, f"{grp} · 입항 {d_arr:%m/%d} 완료, 평택 입고 대기"
            ordered = d_ord is None or d_ord <= base        # 발주일이 기준일 이전이거나 당일이면 발주 완료 (미기재는 완료로 간주)
            detail.append(dict(arrival=d_arr, qty=q_in, est=est_in, group=grp, order=d_ord, ordered=ordered))
        detail.sort(key=lambda x: (x["arrival"], x["order"] or date.min))
        items.append(Item(
            name=r["name"], cat=r["cat"], is_milkrun=is_mr, sku=r.get("sku") or a.get("sku", ""),
            moq=float(r["moq"]) if r["moq"] and r["moq"] > 0 else float(DEFAULT_MOQ),
            moq_all=r["moq_all"], moq_missing=moq_missing,
            vf=0.0 if is_mr else float(r["vf"] or 0.0), main=float(r["main"]), safety=float(r["safety"]),
            adu=adu, adu_days=n, lt=lt, lt_src=src,
            inbound=[(x["arrival"], x["qty"], x["est"]) for x in detail if x["ordered"]],
            inbound_detail=detail,
            in_latest=in_latest, sheet=a["sheet"],
            plan=plan, plan_until=max(plan) if plan else None,
            sales=dict(a["sales"]),
        ))
    return items, latest, entered, lt_est


# ─────────────────────────────── 시뮬레이션 ───────────────────────────────
def simulate(item: Item, base: date, adu: float, trig_mode: str, trig_value: float,
             po_mult: int, transfer_days: int, horizon: int = HORIZON, log: bool = False) -> dict:
    """
    무발주(신규 공장 발주 없음) 기준으로 평택/VF 재고를 일 단위로 굴린다.
      밀크런형: 평택이 일평균 출고만큼 직접 감소
      VF형    : VF가 출고로 감소 → VF(+이동중) < 트리거 이면 쿠팡 PO(MOQ×배수)만큼 평택→VF 이동
    """
    main, vf = item.main, item.vf
    adu_scale = (adu / item.adu) if item.adu > 0 else 1.0
    sched_end = max(item.po_sched) if item.po_sched else None       # 예측 범위가 끝난 뒤는 일평균으로
    fixed_end = max(item.po_fixed) if item.po_fixed else None
    inbound = {}
    for d, q, _ in item.inbound:
        if d >= base:
            inbound[d] = inbound.get(d, 0.0) + q
    unit = None if item.moq_all else item.moq * po_mult
    trig = trig_value * adu if trig_mode == "days" else float(trig_value)
    pipe, events = [], []
    res = dict(first_po=None, stockout=None, short_days=[], n_po=0)
    main_s, vf_s, lost_s, lost = [], [], [], 0.0
    out_s, prev_out = [], False

    for i in range(horizon):
        day = base + timedelta(days=i)
        short_now = False
        q = inbound.get(day, 0.0)
        if q:
            main += q
            if log:
                events.append((day, f"🚚 [평택 입고] +{q:,.0f}개", main, vf))
        if pipe:
            arr = sum(x for t, x in pipe if t <= i)
            if arr:
                vf += arr
                pipe = [(t, x) for t, x in pipe if t > i]
                if log:
                    events.append((day, f"📥 [VF 도착] +{arr:,.0f}개 (쿠팡 PO 이동분)", main, vf))
        fixed_today = (item.po_fixed or {}).get(day, 0.0) if not item.is_milkrun else 0.0
        if fixed_today > 0:                                  # 확정 PO: PO 날짜에 바로 VF 입고 (같은 날 평택 입고분도 사용)
            qty = min(fixed_today, main)
            main -= qty
            vf += qty
            res["n_po"] += 1
            res["first_po"] = res["first_po"] or day
            kd = "확정" if day in item.po_conf else "예측"
            if log:
                events.append((day, f"📦 {kd} 쿠팡 PO: 평택 -{qty:,.0f}개 → VF 당일 입고"
                               + (f" (요청 {fixed_today:,.0f}개 중 {fixed_today - qty:,.0f}개 부족)" if qty < fixed_today - 1e-9 else ""), main, vf))
            if qty < fixed_today - 1e-9:
                short_now = True
                res["short_days"].append(i)
                if res["stockout"] is None:
                    res["stockout"] = i
                    if log:
                        events.append((day, f"🚨 [평택 결품] {kd} 쿠팡 PO를 채울 재고 부족", main, vf))
        demand = adu
        if item.plan_until and day <= item.plan_until:      # 예정 출고가 입력된 기간은 그 값을 그대로 사용
            demand = item.plan.get(day, 0.0)
            if log and demand > 0 and item.is_milkrun:
                events.append((day, f"📤 [쿠팡 밀크런 출고 예정] -{demand:,.0f}개", max(main - demand, 0.0), vf))
        elif item.is_milkrun and item.po_sched and day <= sched_end:  # 밀크런은 PO 단위로 몰아서 나가므로 PO 일정대로 출고
            demand = item.po_sched.get(day, 0.0) * adu_scale
            if log and demand > 0:
                events.append((day, f"📤 [쿠팡 PO 출고 (확정/예측)] -{demand:,.0f}개", max(main - demand, 0.0), vf))
        if demand > 0:
            if item.is_milkrun:
                if main >= demand:
                    main -= demand
                else:
                    lost += demand - main
                    main = 0.0
                    short_now = True
                    res["short_days"].append(i)
                    if res["stockout"] is None:
                        res["stockout"] = i
                        if log:
                            events.append((day, "🚨 [평택 결품] 밀크런 출고 물량 부족", main, vf))
            else:
                if vf >= demand:
                    vf -= demand
                else:
                    lost += demand - vf
                    vf = 0.0
                transit = sum(x for _, x in pipe)
                # 쿠팡 PO 일정(확정+예측)이 있는 기간은 그 날짜대로만 보충 → 트리거 가정 PO·결품 판정 안 함 (일정이 끝난 뒤부터 트리거)
                pend = bool(item.po_fixed) and day <= fixed_end
                short_today = False
                for _ in range(20):
                    if pend or vf + transit >= trig or main <= 1e-9:
                        break
                    qty = main if item.moq_all else min(unit, main)
                    if not item.moq_all and main < unit:
                        short_today = True
                    main -= qty
                    if transfer_days > 0:
                        pipe.append((i + transfer_days, qty))
                        transit += qty
                    else:
                        vf += qty
                    res["n_po"] += 1
                    res["first_po"] = res["first_po"] or day
                    if log:
                        tag = "" if item.moq_all or qty >= unit else " (MOQ 미달, 잔량 전부)"
                        events.append((day, f"📦 쿠팡 PO: 평택 -{qty:,.0f}개 → VF{tag}", main, vf))
                    if item.moq_all:
                        break
                if not pend and vf + transit < trig and main <= 1e-9:
                    short_today = True
                if short_today:
                    short_now = True
                    res["short_days"].append(i)
                    if res["stockout"] is None:
                        res["stockout"] = i
                        if log:
                            events.append((day, "🚨 [평택 결품] 쿠팡 PO를 채울 재고 부족", main, vf))
        # 밀크런·PO 일정형 VF는 평택이 0인 동안(PO 없는 날 포함) 계속 '결품 상태'로 본다
        prev_out = short_now or ((item.is_milkrun or (bool(item.po_fixed) and day <= fixed_end)) and prev_out and main <= 1e-9)
        out_s.append(prev_out)
        main_s.append(main)
        vf_s.append(vf)
        lost_s.append(lost)
    res.update(main=main_s, vf=vf_s, lost=lost_s, out=out_s, events=events)
    return res


def _runs(flags):
    """True 가 이어지는 구간들 → [(시작, 끝)]"""
    runs, i, n = [], 0, len(flags)
    while i < n:
        if flags[i]:
            j = i
            while j + 1 < n and flags[j + 1]:
                j += 1
            runs.append((i, j))
            i = j + 1
        else:
            i += 1
    return runs


def evaluate(item: Item, sim: dict, base: date, adu: float, safety: float, lt: int, target_days: int,
             over_days: int = 60) -> dict:
    """
    시뮬레이션 결과 → 데드라인 / 상태 / 권장 발주량.

    핵심 원칙: 이미 발주한(발주완료) 입고분을 반영한 뒤에도 '끝까지 회복되지 않는' 부족만 신규 발주 대상으로 본다.
      · 영구 부족  : 시뮬레이션 끝(HORIZON)까지 계속 안전재고 이하이거나 결품인 구간 → 신규 발주 데드라인 = 시작일 − 리드타임
      · 일시 부족  : 이후 발주완료 입고분으로 회복되는 구간 → 신규 발주 대상이 아니라 '입고 전 부족'으로 따로 표시
                     (단, 일시 결품이 리드타임 이후까지 이어지면 신규 발주로 단축 가능하므로 발주 대상에 포함)
    """
    ms, n = sim["main"], len(sim["main"])
    out = sim.get("out") or [False] * n
    has_demand = adu > 0 or bool(item.plan)
    if item.policy == "mto":                      # PO 맞춤 생산: 평택 결품이 2주 안이면 '발주 필요', 아니면 과재고만 본다
        cover = (item.main + item.vf) / adu if adu > 0 else None
        so = sim.get("stockout")
        if has_demand and so is not None and so <= MTO_ORDER_DAYS:
            # 권장 수량: 앞으로 2주(MTO_ORDER_DAYS) PO(확정+예상) − 지금 평택 재고(+입고 예정)
            need_ = (sum(q for d, q in (item.po_fixed or {}).items() if base <= d <= base + timedelta(days=MTO_ORDER_DAYS))
                     or adu * MTO_ORDER_DAYS)
            rq = max(0.0, need_ - item.main - sum(q for _, q, *_ in item.inbound))
            empty = next((i for i, m in enumerate(ms) if m <= 1e-9), None)         # 평택 재고가 0이 되는 날
            today_po = (item.po_fixed or {}).get(base, 0.0)
            note = ""
            if empty is not None and empty < so:
                note = (f" · 오늘 PO {today_po:,.0f}개로 평택 재고 소진" if empty == 0 and today_po
                        else f" · 평택 재고 {fmt_md(base, empty)} 소진")
            return dict(tier=2, status=f"🟠 발주 필요 · 평택 결품 {fmt_md(base, so)} (D-{so})" + (" · 오늘 결품" if so == 0 else "") + note,
                        d_pol=so, d_stock=so, safety_day=None, reason="평택 결품", gap="", dip="",
                        deadline=base + timedelta(days=so), rec_qty=round(rq), rec_date=None, policy="mto")
        if not has_demand:
            tier, status = (4.5, f"🟣 과재고 · 출고 없는데 재고 {item.main + item.vf:,.0f}개") if item.main + item.vf > 0 else (5, "💤 출고없음")
        elif cover is not None and cover > over_days:
            tier, status = 4.5, f"🟣 과재고 · 재고 {cover:,.0f}일분 (기준 {over_days}일) · 초과 {item.main + item.vf - adu * over_days:,.0f}개"
        else:
            tier, status = 4, f"🟢 PO 맞춤 생산 · 재고 {cover:,.0f}일분" if cover is not None else "🟢 PO 맞춤 생산"
        return dict(tier=tier, status=status, d_pol=None, d_stock=None, safety_day=None, reason="", gap="", dip="",
                    deadline=None, rec_qty=0, rec_date=None, policy="mto")
    pre = "입고 반영 후 " if item.inbound else ""
    md = lambda i: fmt_md(base, i)

    hard = _runs(out)
    soft = _runs([m <= safety for m in ms]) if safety > 0 else []
    pers_h = hard[-1] if hard and hard[-1][1] == n - 1 else None
    pers_s = soft[-1] if soft and soft[-1][1] == n - 1 else None
    trans_h = [r for r in hard if r != pers_h]
    trans_s = [r for r in soft if r != pers_s]

    # 상태(색)는 '결품' 데드라인으로만 정하고, 안전재고 기준 날짜는 '권장 발주일'로 따로 둔다
    hc = []                                      # (결품 기준 발주 데드라인(일), 사유)
    unavoid = pers_h if (pers_h and pers_h[0] < lt) else None
    if pers_h:
        hc.append((max(pers_h[0], lt) - lt, f"{pre}{md(pers_h[0])} 결품"))
    for a, b in trans_h:
        if b >= lt:
            hc.append((max(a, lt) - lt, f"{md(a)} 결품"))
    hc.sort()
    d_hard, r_hard = (hc[0] if hc else (None, ""))
    d_soft, r_soft = None, ""
    if pers_s:
        a = pers_s[0]
        d_soft, r_soft = max(a, lt) - lt, (f"{pre}안전재고 회복 불가" if a == 0 else f"{pre}{md(a)} 안전재고 이탈")
    d_pol, reason = d_hard, r_hard
    d_q = min(x for x in (d_hard, d_soft) if x is not None) if (d_hard is not None or d_soft is not None) else None
    soft_note = (f" · 안전재고 기준 권장 {md(d_soft)}" if d_soft is not None and d_soft > 0 and (d_hard is None or d_soft < d_hard)
                 else "")

    gap_txt = dip_txt = ""
    if trans_h:
        a0, b0 = trans_h[0]
        tot = sum(b - a + 1 for a, b in trans_h)
        lost_ = sim.get("lost") or [0.0] * n
        short = lost_[b0] - (lost_[a0 - 1] if a0 > 0 else 0.0)        # 이 구간에 못 내보내는 수량
        gap_txt = (f"입고 전 결품 {b0 - a0 + 1}일 ({md(a0)}~{md(b0)}" + (f", {md(b0 + 1)} 입고" if b0 + 1 < n else "") + ")"
                   + (f" · {short:,.0f}개 부족" if short >= 0.5 else "")
                   + (f" 외 {len(trans_h) - 1}회 (총 {tot}일)" if len(trans_h) > 1 else ""))
    elif trans_s:
        a0, b0 = trans_s[0]
        tot = sum(b - a + 1 for a, b in trans_s)
        dip_txt = (f"입고 전 안전재고 이탈 {b0 - a0 + 1}일 ({md(a0)}~{md(b0)}" + (f", {md(b0 + 1)} 입고" if b0 + 1 < n else "") + ")"
                   + (f" 외 {len(trans_s) - 1}회 (총 {tot}일)" if len(trans_s) > 1 else ""))

    if not has_demand:
        tier, status = 5, "💤 출고없음"
    elif unavoid:
        a = unavoid[0]
        tier, status = 0, f"🚨 결품 불가피 {lt - a}일 ({md(a)}~{md(lt - 1)}) · 오늘 발주해도 신규분 입고({md(lt)}) 전 부족"
    elif d_hard is not None and d_hard <= 0:
        tier, status = 1, f"🚨 오늘 발주 ({r_hard})"
    elif d_hard is not None and d_hard <= 7:
        tier, status = 2, f"⚠️ 긴급 D-{d_hard} ({r_hard})"
    elif d_hard is not None and d_hard <= 14:
        tier, status = 3, f"🔔 준비 D-{d_hard} ({r_hard})"
    elif d_soft is not None and d_soft <= 7:     # 결품까지는 여유가 있지만 안전재고 기준 권장일이 지났거나 7일 안
        tier = 3
        status = (f"🔔 준비 · 안전재고 기준 권장 발주일 {'지남' if d_soft <= 0 else f'D-{d_soft}'} ({r_soft})"
                  + (f" · 결품 기준 데드라인 {md(d_hard)}" if d_hard is not None else ""))
    elif d_hard is not None:
        tier, status = 4, f"✅ 여유 D-{d_hard} (결품 기준){soft_note}"
    elif d_soft is not None:
        tier, status = 4, f"✅ 여유{soft_note} (결품 예상 없음)"
    else:
        tier, status = 4, f"✅ 안정 ({n}일 내 이상 없음)"

    if has_demand and not unavoid:
        if gap_txt:
            if tier >= 4 and trans_h[0][0] < lt:         # 신규 발주로는 못 막는 임박한 일시 결품 → 발주 대기가 아니라 입고/출고 일정 점검 대상
                tier = 1.5
                status = "🟠 " + gap_txt + ("" if d_q is None else f" · 신규 발주는 D-{d_q}")
            else:
                status += " · " + gap_txt
        elif dip_txt and tier >= 4:
            status += " · " + dip_txt

    # 권장 발주량: 신규 발주분이 도착하는 시점부터 target_days 동안 평택 재고가 기준선(안전재고, 없으면 0) 아래로 내려가는 최대 부족분
    qty = 0.0
    if has_demand and d_q is not None and d_q + lt < n:
        A = d_q + lt
        floor = safety if safety > 0 else 0.0
        base_lost = sim["lost"][A - 1] if A >= 1 else 0.0
        end = min(n, A + target_days + 1)
        qty = max(0.0, max(floor - ms[i] + (sim["lost"][i] - base_lost) for i in range(A, end)))
        if not item.moq_all and item.moq > 0:
            qty = math.ceil(qty / item.moq - 1e-9) * item.moq
    if item.policy == "supply":                   # 리드타임 없음: '발주' 대신 '공급 요청'
        status = (status.replace("🚨 오늘 발주", "🚨 지금 공급 요청").replace("⚠️ 긴급", "⚠️ 공급 요청 임박")
                  .replace("🔔 준비", "🔔 공급 요청 준비").replace("(결품 기준)", "(결품 예상일 기준)"))
    return dict(policy=item.policy, tier=tier, status=status, d_pol=d_pol, d_stock=None,
                safety_day=(soft[0][0] if soft else None), reason=reason, gap=gap_txt, dip=dip_txt,
                deadline=(base + timedelta(days=d_pol)) if d_pol is not None else None, rec_qty=int(round(qty)),
                rec_date=(base + timedelta(days=d_soft)) if d_soft is not None else None)


def fmt_md(base: date, offset):
    return "-" if offset is None else (base + timedelta(days=offset)).strftime("%m/%d")


# ─────────────────────────────── 쿠팡 PO 예측 ───────────────────────────────
def norm_name(s) -> str:
    return re.sub(r"[\s,.\[\]()（）_+\-/·]", "", str(s)).lower()


_SPEC_PATS = [("size", r"초소형|특대형|(?<!초)소형|중형|(?<!특)대형"), ("sex", r"남아|여아"),
              ("code", r"A\d{3}"), ("color", r"크림화이트|딥블랙|로즈골드|올리브그린|베이지|그레이|(?<!크림)화이트|(?<!딥)블랙")]
_SPEC_UNIT = re.compile(r"(\d+(?:\.\d+)?)(매|kg|cm|인치|p|개|종|L|ml)")


def spec_tokens(name: str) -> dict:
    """사이즈·성별·용량·색상처럼 품목을 가르는 말 {종류: 값}."""
    t = re.sub(r"\s+", "", str(name)).replace("남아용", "남아").replace("여아용", "여아")
    out = {}
    for k, p in _SPEC_PATS:
        m = re.findall(p, t)
        if m:
            out[k] = frozenset(m)
    for num, unit in _SPEC_UNIT.findall(t):
        out.setdefault("u:" + unit, set()).add(num)
    return {k: frozenset(v) for k, v in out.items()}


def spec_conflict(a: str, b: str) -> bool:
    """두 이름에 같은 종류(사이즈, 성별, 용량…)가 둘 다 있는데 값이 다르면 다른 품목."""
    sa, sb = spec_tokens(a), spec_tokens(b)
    return any(sa[k] != sb[k] for k in sa.keys() & sb.keys())


def auto_match(po_names, item_names, exclusive=True) -> dict:
    """PO 품명 → (재고시트 품명 또는 None, 매칭 방식). 공백·기호를 뺀 이름이 같으면 일치, 아니면 유사도 60% 이상 1순위.
    유사 매칭은 사이즈·성별·용량·색상(spec_tokens)이 같은 품목끼리만. exclusive=False면 이미 일치로 쓰인 품목에도 연결(매입처럼 여러 이름 → 한 품목)."""
    by_norm = {}
    for n in item_names:
        by_norm.setdefault(norm_name(n), n)
    out, used = {}, set()
    for p in po_names:
        n = by_norm.get(norm_name(p))
        if n:
            out[p] = (n, "일치")
            used.add(n)
    rest = [n for n in item_names if n not in used] if exclusive else list(item_names)
    for p in po_names:
        if p in out:
            continue
        k = norm_name(p)
        scored = sorted(((difflib.SequenceMatcher(None, k, norm_name(n)).ratio(), n) for n in rest
                         if not spec_conflict(p, n)), reverse=True)
        if scored and scored[0][0] >= 0.6 and (len(scored) == 1 or scored[0][0] - scored[1][0] >= 0.05):
            out[p] = (scored[0][1], f"유사 {scored[0][0]:.0%}")
        else:
            out[p] = (None, "없음")
    return out


def _skip_weekend(d: date) -> date:
    wd = d.weekday()
    return d + timedelta(days=7 - wd) if wd >= 5 else d       # 토·일 → 다음 월요일


def forecast_po(name: str, recs: list, base: date, end: date, item, cfg: dict) -> dict:
    """
    PO 이력(한 품명) → 차기 PO 예측 + 이벤트 목록(실적/확정/예측).
      Q (PO 1회 수량) = 최근 N회 PO(일자별 합, 납품>0)의 중앙값
      r (일 출고율)   = VF형: 시트 최근 출고 평균 / 밀크런·미매칭: 최근 W일 PO 실적 ÷ W
      간격            = Q ÷ r
    """
    recs = sorted(recs, key=lambda x: x["date"])
    daily = {}
    for x in recs:
        daily[x["date"]] = daily.get(x["date"], 0.0) + x["qty"]
    pos = sorted((d, q) for d, q in daily.items() if q > 0)
    past = [(d, q) for d, q in pos if d <= base]
    fut = [(d, q) for d, q in pos if d > base]
    price = next((x["price"] for x in reversed(recs) if x["price"] > 0), 0.0)
    W = cfg["win_po"]
    r_po = sum(q for d, q in past if (base - d).days < W) / W
    zero60 = sum(1 for x in recs if x["qty"] <= 0 and 0 <= (base - x["date"]).days < 60)

    res = dict(name=name, item=item, price=price, Q=None, rate=0.0, r_po=r_po, r_sheet=None, rate_src="",
               gap=None, next=None, overdue=False, last=(past[-1][0] if past else None),
               fut_last=(fut[-1][0] if fut else None), zero60=zero60, note="", events=[],
               recs=recs, q_hist=[], consumed=None, start_stock=None)

    # 실적·확정 이벤트 (원래 행 단위, 단가는 행의 단가 우선)
    for x in recs:
        if x["qty"] <= 0:
            continue
        kind = "실적" if x["date"] <= base else "확정"
        res["events"].append(dict(date=x["date"], kind=kind, demand=x["qty"], deliv=x["qty"],
                                  price=x["price"] if x["price"] > 0 else price))
    if not pos:
        res["note"] = "납품 수량이 있는 PO 없음"
        return res

    q_hist = [q for _, q in (past or pos)][-cfg["q_n"]:]
    Q = float(statistics.median(q_hist))
    unit = (cfg.get("po_unit") or {}).get(item.name) if item is not None else None
    if unit:                                         # 1회 PO 기본 수량이 정해진 품목 (많이 팔릴 땐 쿠팡이 배수로 냄 → 간격이 짧아지는 걸로 반영)
        Q = float(unit)
        res["unit"] = unit
    res["Q"], res["q_hist"] = Q, q_hist

    use_sheet = cfg["mode"] == "sheet" and item is not None and not item.is_milkrun
    r_sheet = None
    if item is not None:
        days = [d for d in cfg["entered"] if d < base][-cfg["win_sheet"]:]
        r_sheet = sum(item.sales.get(d, 0.0) for d in days) / len(days) if days else 0.0
        res["r_sheet"] = r_sheet
    if use_sheet and r_sheet and r_sheet > 0:
        r, src = r_sheet, f"시트 출고 최근 {cfg['win_sheet']}일"
    elif use_sheet and r_po > 0:
        use_sheet = False
        r, src = r_po, f"PO 실적 {W}일 (최근 출고 0 → 대체)"
    else:
        use_sheet = False
        r, src = r_po, f"PO 실적 {W}일" + (" (밀크런)" if item is not None and item.is_milkrun else "")
    r *= cfg["mult"]
    res["rate"], res["rate_src"] = r, src
    if not use_sheet and len(pos) < 2:
        res["note"] = "PO 이력 1회뿐 → 간격 추정 불가, 예측 안 함"
        res["rate"] = 0.0
        return res
    if r <= 0:
        res["note"] = f"최근 {W}일 PO·출고 없음 → 예측 안 함"
        return res
    n_out = sum(1 for d, q in (item.sales.items() if item is not None else []) if base - timedelta(days=28) <= d < base and q > 0)
    n_po60 = sum(1 for d, _ in past if (base - d).days <= 60)
    if item is not None and not fut and not item.plan and 1 <= n_out <= 2 and n_po60 <= 2:
        res["note"] = f"간헐 출고 (최근 4주 {n_out}회) → 평균으로 예측하지 않음"
        res["rate"] = 0.0
        return res

    gap = Q / r
    res["gap"] = gap
    if fut:                                         # 이미 잡힌 미래 PO가 있으면 그 다음부터
        raw = (fut[-1][0] - base).days + gap
    elif use_sheet and past:                        # 마지막 PO 이후 실제 출고가 Q를 채우는 시점
        last = past[-1][0]
        consumed = sum(item.sales.get(d, 0.0) for d in cfg["entered"] if last < d < base)
        res["consumed"] = consumed
        raw = (Q - consumed * cfg["mult"]) / r
    else:
        raw = (past[-1][0] - base).days + gap
    # VF 품목: VF에 재고가 많이 남아 있으면 쿠팡이 바로 PO를 내지 않음
    # → 'VF 재고(+확정 PO 입고분)가 1회 PO 수량 정도로 줄어드는 날'보다 앞당기지 않음
    if item is not None and not item.is_milkrun and r > 0:
        raw_vf = (item.vf + sum(q for _, q in fut) - Q) / r
        if raw_vf > raw:
            raw = raw_vf
            res["vf_wait"] = True
    res["overdue"] = raw < 0 and not fut
    t = max(1.0, raw)                               # 기준일 당일 PO는 이미 입력된 것으로 보고 다음 날부터 예측

    preds = []
    while len(preds) < 500:
        d = base + timedelta(days=int(round(t)))
        if cfg["weekend"]:
            d = _skip_weekend(d)
        if d > end:
            break
        preds.append(d)
        t += gap
    for d in preds:
        res["events"].append(dict(date=d, kind="예측", demand=Q, deliv=Q, price=price))
    res["next"] = preds[0] if preds else None

    # 재고 제약: 평택 재고 + 발주완료 입고분 안에서만 납품 가능 (확정·예측 PO를 날짜순으로 차감)
    if cfg["cap"] and item is not None and item.policy != "mto":     # PO 맞춤 생산 품목은 재고 제약 없음
        stock = item.main
        res["start_stock"] = stock
        inb = sorted((d, q) for d, q, _ in item.inbound)
        ii = 0
        for e in sorted((e for e in res["events"] if e["kind"] != "실적" or e["date"] == base),
                        key=lambda e: (e["date"], e["kind"] == "예측")):
            while ii < len(inb) and inb[ii][0] <= e["date"]:
                stock += inb[ii][1]
                ii += 1
            avail = max(stock, 0.0)
            if e["kind"] == "실적":          # 기준일 당일 PO: 재고(전날 마감)에서 오늘 빠져나감
                stock -= e["demand"]
                continue
            if e["kind"] == "확정":         # 이미 받은 PO는 매출에 그대로 넣고, 재고가 모자라면 '납품 위험'으로만 표시
                e["risk"] = max(0.0, e["demand"] - avail)
                stock -= e["demand"]        # 모자란 만큼은 이후 입고분에서 먼저 메워야 하는 것으로 봄
            else:
                e["deliv"] = min(e["demand"], avail)
                stock -= e["deliv"]
            e["stock_after"] = stock
    res["events"].sort(key=lambda e: e["date"])
    return res


def manual_entries(rows, base) -> list:
    """'기타매출' 시트의 금액을 상품군별 가상 품목으로 만든다 (수량=금액, 단가=1). 예측은 하지 않는다."""
    by = {}
    for r in rows:
        by.setdefault(r["group"], []).append(r)
    out = []
    for g, rs in by.items():
        rs = sorted(rs, key=lambda x: x["date"])
        past = [x["date"] for x in rs if x["date"] <= base]
        out.append(dict(
            name=f"{g} (직접입력)", item=None, exempt=g in TAX_EXEMPT_GROUPS, price=0.0, Q=None, rate=0.0, r_po=0.0, r_sheet=None, rate_src="",
            gap=None, next=None, overdue=False, last=(past[-1] if past else None), fut_last=None, zero60=0,
            note="'기타매출' 시트 직접 입력 (예측 없음)", q_hist=[], consumed=None, start_stock=None, group=g, manual=True,
            recs=[dict(date=x["date"], name=g, qty=x["amount"], price=1.0, center="직접입력") for x in rs],
            events=[dict(date=x["date"], kind="실적" if x["date"] <= base else "확정",
                         demand=x["amount"], deliv=x["amount"], price=1.0, cost=x.get("buy"),
                         exempt=g in TAX_EXEMPT_GROUPS)          # 매출·매입 금액 모두 VAT 포함으로 보고, 과세 품목은 ÷1.1
                    for x in rs if x["amount"]]))
    return out


def forecast_all(po_recs, items, mapping, base, end, cfg):
    by_name = {}
    for r in po_recs:
        by_name.setdefault(r["name"], []).append(r)
    item_by = {i.name: i for i in items}
    return [forecast_po(nm, recs, base, end, item_by.get(mapping.get(nm)), cfg) for nm, recs in by_name.items()]


# 부가세가 없는 면세(비과세) 상품군: 쿠팡 단가에 VAT가 없으므로 ÷1.1 하지 않는다
TAX_EXEMPT_GROUPS = {"장작"}


def vk(e, vat_incl: bool) -> float:
    """매출 금액에 곱할 계수: VAT 포함으로 보거나 면세 품목이면 1, 아니면 공급가로 ÷1.1"""
    return 1.0 if (vat_incl or e.get("exempt")) else 1 / 1.1


def ev_rev(e, vat_incl: bool, demand: bool = False) -> float:
    return (e["demand"] if demand else e["deliv"]) * e["price"] * vk(e, vat_incl)


# ─────────────────────────────── UI ───────────────────────────────
_ST_VER = tuple(int(x) for x in re.findall(r"\d+", st.__version__)[:2])
_HAS_SELECT = _ST_VER >= (1, 35)       # st.dataframe(on_select=...) 지원 버전
SKU_KEY = "sku_sel"


class _Fmt:
    """표 칸 서식 표시용. st.dataframe에 넘기기 전에 wide()가 글자로 바꿔 준다 (Streamlit 버전과 무관하게 같은 모양)."""
    def __init__(self, kind, label):
        self.kind, self.label = kind, label


_MONEY_WORDS = ("매출", "매입", "이익", "손실", "금액", "목표", "실적", "확정", "예측", "전월", "전년", "위험", "회복", "증가")


def _fmt_value(kind, label, v):
    if v is None or (isinstance(v, float) and math.isnan(v)) or (not isinstance(v, (str, date)) and pd.isna(v)):
        return "-"
    if kind == "date":
        return v.strftime("%m/%d") if isinstance(v, (date, datetime, pd.Timestamp)) else str(v)
    if not isinstance(v, (int, float)):
        return str(v)
    if "단가" in label:
        return f"{v:,.0f}원"
    if any(w in label for w in _MONEY_WORDS) and "수량" not in label:
        return won_s(v) if abs(v) >= 0.5 else "0"
    return f"{v:,.0f}"


def _prep_table(df, ccfg):
    """숫자·날짜 칸을 보기 좋은 글자로 바꾸고, 빈 칸(None)은 '-'로. 품명·품목 칸이 있으면 바로 앞에 'SKU ID' 칸."""
    df = df.copy()
    skm = st.session_state.get("_sku") or {}
    if skm and "SKU ID" not in df.columns:
        cand = [c for c in df.columns if c in ("품명", "품목") and not ((ccfg or {}).get(c, 1) is None)]   # 화면에 보이는 이름 칸
        nc = cand[0] if cand else None
        if nc is not None:
            vals = [skm.get(v, "") if isinstance(v, str) else "" for v in df[nc]]
            if any(vals):
                df.insert(list(df.columns).index(nc), "SKU ID", [v or "-" for v in vals])
    out = {}
    for col, cfg in (ccfg or {}).items():
        if isinstance(cfg, _Fmt):
            if col in df.columns:
                df[col] = [_fmt_value(cfg.kind, cfg.label, v) for v in df[col]]
            out[col] = st.column_config.TextColumn(cfg.label)
        else:
            out[col] = cfg
    for col in df.columns:
        if col not in out and (pd.api.types.is_object_dtype(df[col]) or pd.api.types.is_string_dtype(df[col])):
            vals = [_fmt_value("date", col, v) if isinstance(v, date)
                    else ("-" if v is None or (not isinstance(v, str) and pd.isna(v)) else v) for v in df[col]]
            df[col] = pd.Series(vals, index=df.index, dtype=object)
        elif col not in out and pd.api.types.is_float_dtype(df[col]) and df[col].isna().any():
            df[col] = ["-" if pd.isna(v) else (f"{v:,.0f}" if float(v).is_integer() else f"{v:,.1f}") for v in df[col]]
    return df, out


def wide(fn, *args, **kw):
    """Streamlit 버전별 '가로 꽉 채우기' 인자 차이 흡수. 표는 칸 서식을 먼저 적용."""
    if fn is st.dataframe and args and isinstance(args[0], pd.DataFrame):
        df, cc = _prep_table(args[0], kw.get("column_config"))
        if kw.pop("total_row", False) and len(df):      # 마지막 행(합계)을 색·굵기로 구분
            last = df.index[-1]
            df = df.style.apply(lambda r: ["background-color: #DCE6F2; color: #1F4E79; font-weight: 700"
                                           if r.name == last else "" for _ in r], axis=1)
        args = (df,) + args[1:]
        kw["column_config"] = cc
    order = ({"width": "stretch"}, {"use_container_width": True}) if _ST_VER >= (1, 50) \
        else ({"use_container_width": True}, {"width": "stretch"})
    for extra in order:
        try:
            return fn(*args, **kw, **extra)
        except Exception:
            continue
    return fn(*args, **kw)


def num_col(label):
    """숫자 칸: 금액은 '1.01억/5,639만', 수량은 '1,036' 형태 글자로 표시 (wide()에서 변환)."""
    return _Fmt("num", label)


def won(v: float) -> str:
    if v is None:
        return "-"
    if abs(v) >= 1e8:
        return f"{v / 1e8:,.2f}억"
    return f"{v / 1e4:,.0f}만원"


# ─────────────────────────────── 테마 · 공통 UI ───────────────────────────────
C = dict(act="#1f4e79", conf="#2a9d8f", pred="#9ecae1", loss="#e76f51", rec="#f4a261", ly="#8a8f98",
         main="#1f4e79", vf="#f4a261", safe="#e9b949", inb="#2a9d8f", after="#2a9d8f", before="#b0b7c3")
GROUP_COLORS = ["#1f4e79", "#2a9d8f", "#e9b949", "#e76f51", "#8e6bbf", "#5aa9e6", "#9c6644", "#6c757d"]

CSS = """
<style>
.block-container {padding-top: 3.6rem; padding-bottom: 3rem; max-width: 1500px;}
[data-testid="stMetric"] {background: rgba(127,127,127,0.06); border: 1px solid rgba(127,127,127,0.18);
  border-radius: 12px; padding: 12px 16px;}
[data-testid="stMetricLabel"] p {font-size: 0.82rem; opacity: 0.78;}
[data-testid="stMetricValue"] {font-size: 1.4rem; font-weight: 700;}
[data-testid="stSidebar"] h3 {font-size: 1rem; margin-top: .6rem;}
.stTabs [data-baseweb="tab-list"] {gap: 4px;}
.stTabs [data-baseweb="tab"] {padding: 8px 14px; border-radius: 8px 8px 0 0; font-weight: 600;}
.kicker {font-size: .8rem; letter-spacing: .03em; opacity: .62; margin-bottom: .1rem;}
.sec {font-size: 1.05rem; font-weight: 700; margin: .4rem 0 .3rem 0;}
.muted {opacity: .65; font-size: .85rem;}
.app-title {font-size: 1.35rem; font-weight: 800; letter-spacing: -0.01em; margin: 0 0 2px 0;}
.app-title .brand {letter-spacing: 0.06em; font-weight: 600;}
.app-title .brand b {font-weight: 900; color: #1f4e79;}
.app-title .tag {font-size: 0.85rem; font-weight: 500; color: #8a93a3; margin-left: 10px; letter-spacing: 0;}
.kpi-grid {display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 10px; margin-bottom: 4px;}
.kpi {border: 1px solid rgba(127,127,127,0.2); border-radius: 12px; padding: 12px 16px; background: rgba(127,127,127,0.05);}
.kpi .l {font-size: .8rem; opacity: .7;} .kpi .v {font-size: 1.55rem; font-weight: 800; line-height: 1.25; margin: 2px 0;}
.kpi .s {font-size: .8rem; opacity: .72;} .kpi .s.bad {color: #b2482d; opacity: 1;} .kpi .s.good {color: #1f7a6f; opacity: 1;}
.chips {display: flex; flex-wrap: wrap; gap: 6px; margin: 2px 0 8px 0;}
.chip {font-size: .76rem; padding: 2px 9px; border-radius: 12px; background: rgba(127,127,127,.12); white-space: nowrap;}
.chip.r {background: rgba(231,111,81,.15); color: #b2482d;} .chip.o {background: rgba(244,162,97,.18); color: #9a5a1c;}
.chip.y {background: rgba(233,185,73,.2); color: #8a6a10;}
.hl {max-height: 330px; overflow-y: auto; padding-right: 4px;}
.hl-row {display: flex; gap: 9px; align-items: flex-start; padding: 7px 0; border-bottom: 1px solid rgba(127,127,127,.12);}
.hl-row:last-child {border-bottom: none;}
.hl-dot {width: 9px; height: 9px; border-radius: 50%; margin-top: 6px; flex: none;}
.hl-main {flex: 1; min-width: 0;} .hl-name {font-size: .88rem; font-weight: 600; line-height: 1.35;}
.hl-sub {font-size: .76rem; opacity: .68; line-height: 1.35;}
.hl-r {text-align: right; font-size: .8rem; white-space: nowrap; line-height: 1.35;} .hl-r small {display: block; opacity: .65;}
.hl-date {font-size: .74rem; font-weight: 700; opacity: .6; margin: 8px 0 0 0;}
.hm-wrap {overflow-x: auto; border: 1px solid rgba(127,127,127,0.2); border-radius: 10px; margin-top: 6px; font-size: .82rem;}
.hm-in {min-width: 1170px;}
.hm-ytd {font-weight: 700; border-left: 2px solid rgba(127,127,127,.25);}
.hm-z {opacity: .3;}
.hm-r {display: grid; grid-template-columns: 150px repeat(12, minmax(64px, 1fr)) 64px 88px; align-items: stretch;
  border-bottom: 1px solid rgba(127,127,127,.12);}
.hm-r > div {padding: 7px 8px; text-align: right; white-space: nowrap;}
.hm-r > div:first-child {text-align: left; font-weight: 600; padding-left: 12px; overflow: hidden; text-overflow: ellipsis;}
.hm-h > div {font-weight: 600; font-size: .78rem; opacity: .75; line-height: 1.2;} .hm-h small {font-weight: 400;}
.hm-r .cur {box-shadow: inset 2px 0 0 #1f4e79, inset -2px 0 0 #1f4e79;}
.hm-h .cur {opacity: 1; color: #1f4e79;}
.hm-tot > div {font-weight: 800; border-top: 2px solid rgba(127,127,127,.3);}
.hm-y {font-weight: 600; opacity: .8;}
.hm details > summary {list-style: none; cursor: pointer;} .hm details > summary::-webkit-details-marker {display: none;}
.hm details > summary > div:first-child::before {content: "▸ "; opacity: .55; font-size: .75rem;}
.hm details[open] > summary > div:first-child::before {content: "▾ ";}
.hm details > summary:hover {background: rgba(31,78,121,.04);}
.hm-sub > div {font-size: .78rem;} .hm-sub > div:first-child {font-weight: 500; padding-left: 30px; opacity: .85;}
.hm-sub {background: rgba(127,127,127,.035);}
.sim-grid {display: grid; grid-template-columns: repeat(auto-fill, minmax(270px, 1fr)); gap: 10px; margin-top: 6px;}
.sim-card {border: 1px solid rgba(127,127,127,0.2); border-radius: 12px; padding: 12px 14px; background: rgba(127,127,127,0.04);}
.sim-card.good {border-left: 5px solid #2a9d8f;} .sim-card.part {border-left: 5px solid #e9b949;} .sim-card.bad {border-left: 5px solid #e76f51;}
.sim-h {font-weight: 700; font-size: .95rem; line-height: 1.3;}
.sim-q {font-size: .78rem; opacity: .7; margin: 2px 0 8px 0;}
.sim-st {display: flex; align-items: center; gap: 6px; font-size: .82rem; margin-bottom: 8px; flex-wrap: wrap;}
.sim-st .ar {opacity: .45;} .sim-st span.b {padding: 2px 8px; border-radius: 10px; background: rgba(127,127,127,.1); white-space: nowrap;}
.sim-row {display: flex; justify-content: space-between; gap: 8px; font-size: .82rem; padding: 3px 0; border-top: 1px dashed rgba(127,127,127,.18);}
.sim-row .k {opacity: .68;} .sim-row .v {font-weight: 600; text-align: right;} .sim-row .v small {font-weight: 400; opacity: .75;}
.pos {color: #1f7a6f;} .neg {color: #b2482d;}
.sim-warn {font-size: .74rem; color: #9a5a1c; background: rgba(244,162,97,.15); border-radius: 6px; padding: 3px 7px; margin-top: 6px;}
.ref-row {display: flex; justify-content: space-between; gap: 8px; font-size: .8rem; padding: 5px 0; border-bottom: 1px solid rgba(127,127,127,.12);}
.ref-row .n {font-weight: 600;} .ref-row .m {opacity: .7; white-space: nowrap; text-align: right;}
.tg-grid {display: grid; grid-template-columns: repeat(auto-fit, minmax(160px, 1fr)); gap: 10px; margin: 6px 0 4px 0;}
.tg-card {border: 1px solid rgba(127,127,127,0.2); border-left: 5px solid #b0b7c3; border-radius: 10px;
  padding: 10px 12px 9px 12px; background: rgba(127,127,127,0.04);}
.tg-card.ok {border-left-color: #2a9d8f;} .tg-card.mid {border-left-color: #e9b949;} .tg-card.low {border-left-color: #e76f51;}
.tg-card.total {background: rgba(31,78,121,0.07);}
.tg-top {display: flex; justify-content: space-between; align-items: center; gap: 6px; margin-top: 3px;}
.tg-name {font-weight: 700; font-size: .92rem; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;}
.tg-tag {font-size: .72rem; padding: 1px 7px; border-radius: 10px; white-space: nowrap;}
.ok .tg-tag {background: rgba(42,157,143,.15); color: #1f7a6f;} .mid .tg-tag {background: rgba(233,185,73,.2); color: #8a6a10;}
.low .tg-tag {background: rgba(231,111,81,.15); color: #b2482d;} .none .tg-tag {background: rgba(127,127,127,.12); color: #777;}
.tg-val {font-size: 1.3rem; font-weight: 800; line-height: 1.2; white-space: nowrap;}
.tg-val small {font-size: .8rem; font-weight: 600; opacity: .7; margin-left: 4px;}
.tg-bar {position: relative; height: 9px; border-radius: 5px; background: rgba(127,127,127,0.15); margin: 8px 0 6px 0; overflow: visible;}
.tg-bar span {position: absolute; top: 0; height: 9px;}
.tg-bar .a {background: #1f4e79; border-radius: 5px 0 0 5px;} .tg-bar .c {background: #2a9d8f;} .tg-bar .p {background: #9ecae1;}
.tg-bar i {position: absolute; top: -4px; width: 2px; height: 17px; background: #222;}
.tg-sub {font-size: .78rem; opacity: .75; line-height: 1.45;}
.tg-legend {font-size: .74rem; opacity: .7; margin-top: 2px;}
.tg-legend b {display: inline-block; width: 9px; height: 9px; border-radius: 2px; margin: 0 3px 0 8px; vertical-align: -1px;}
</style>
"""

TIER_BADGE = {0: "🔴 결품 불가피", 1: "🔴 오늘 발주", 1.5: "🟠 입고 전 결품", 2: "🟠 긴급", 3: "🟡 준비",
              4: "🟢 여유", 4.5: "🟣 과재고", 5: "⚪ 출고없음"}
SUPPLY_BADGE = {1: "🔴 공급 요청", 2: "🟠 공급 요청 임박", 3: "🟡 공급 요청 준비"}

def toggle(*a, **k):
    return getattr(st, "toggle", st.checkbox)(*a, **k)


def badge(ev) -> str:
    if ev.get("policy") == "supply" and ev["tier"] in SUPPLY_BADGE:
        return SUPPLY_BADGE[ev["tier"]]
    if ev.get("policy") == "mto" and ev["tier"] == 4:
        return "🟢 PO 맞춤"
    if ev.get("policy") == "mto" and ev["tier"] == 2:
        return "🟠 발주 필요"
    if ev.get("sporadic"):
        return "⚪ 간헐 출고"
    if ev["tier"] == 4 and ev["d_pol"] is None and ev.get("rec_date") is None:
        return "🟢 안정"
    return TIER_BADGE.get(ev["tier"], "")


def box():
    """테두리 있는 카드 컨테이너 (구버전 Streamlit은 일반 컨테이너)."""
    try:
        return st.container(border=True)
    except TypeError:
        return st.container()


def sec(title: str, sub: str = ""):
    st.markdown(f"<div class='sec'>{title}</div>" + (f"<div class='muted'>{sub}</div>" if sub else ""),
                unsafe_allow_html=True)


def style_fig(fig, height=None, legend=True, title=None):
    lay = dict(font=dict(family="Pretendard, 'Noto Sans KR', 'Malgun Gothic', sans-serif", size=12),
               margin=dict(l=10, r=10, t=44 if title else 16, b=10), hoverlabel=dict(font_size=12),
               showlegend=legend, paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)")
    if legend:
        lay["legend"] = dict(orientation="h", y=-0.2, x=0)
    if title:
        lay["title"] = dict(text=title, font=dict(size=14))
    if height:
        lay["height"] = height
    fig.update_layout(**lay)
    fig.update_xaxes(gridcolor="rgba(128,128,128,0.15)")
    def _xs(tr):                 # x가 배열(날짜 등)이어도 안전하게
        x_ = getattr(tr, "x", None)
        return [] if x_ is None else list(x_)
    if any(isinstance(x, str) and re.match(r"^\d+년 \d+월$", x) for tr in fig.data for x in _xs(tr)):
        fig.update_xaxes(type="category")
    fig.update_yaxes(gridcolor="rgba(128,128,128,0.15)", zerolinecolor="rgba(128,128,128,0.3)")
    return fig


def show_progress(value: float, target: float, label: str):
    if not target:
        return
    ratio = value / target
    txt = f"{label} {won(value)} / 목표 {won(target)} · {ratio:.0%}"
    try:
        st.progress(min(max(ratio, 0.0), 1.0), text=txt)
    except TypeError:
        st.progress(min(max(ratio, 0.0), 1.0))
        st.caption(txt)


def pct_col(label, mx=150, fmt="%.0f%%"):
    try:
        return st.column_config.ProgressColumn(label, min_value=0, max_value=mx, format=fmt)
    except Exception:
        return st.column_config.NumberColumn(label, format=fmt)


def date_col(label):
    return _Fmt("date", label)


# ─────────────────────────────── 화면용 짧은 품명 ───────────────────────────────
BRANDS = ("코멧", "탐사", "홈플래닛", "벤플")
_SHORT_SUBS = [(r"\(([^)]*)\)", r" \1"), ("入", "입"), (r"3중\s*방습\s*국산\s*", ""), (r"IH\s*인덕션", "인덕션"),
               (r"(반려동물|반려견)\s*", ""), (r"남아용", "남아"), (r"여아용", "여아"), (r"키친\s*", ""),
               (r"^차량용\s*", ""), (r"\s*1개$", "")]


def short_name(name: str) -> str:
    """'Box_코멧 키친 세라믹 냄비 3종 세트 베이지, 양수 냄비 16cm + …' → '세라믹 냄비 3종 세트 베이지'"""
    s = re.sub(r"^Box_", "", str(name).strip())
    for b in BRANDS:
        s = re.sub(rf"^{b}\s+", "", s)

    def bracket(m):            # [DIEB BLACK]처럼 영문이거나 이미 앞에 있는 말이면 지우고, 아니면 괄호만 벗김
        t = m.group(1).strip()
        return "" if not re.search(r"[가-힣]", t) or t in s.replace(m.group(0), "") else " " + t
    s = re.sub(r"\[([^\]]*)\]", bracket, s)
    parts = [p.strip() for p in s.split(",")]
    s = " ".join(p for i, p in enumerate(parts) if i == 0 or not ("+" in p and len(p) > 14))   # 세트 구성 설명 제거
    for pat, r in _SHORT_SUBS:
        s = re.sub(pat, r, s)
    s = re.sub(r"\s*\+\s*", "+", s)
    return re.sub(r"\s+", " ", s).strip() or str(name)


def set_short_names(names):
    """짧은 이름이 서로 겹치면(다른 품목인데) 원래 이름을 쓴다."""
    sh, owner = {}, {}
    for n in names:
        k = short_name(n)
        owner.setdefault(k, set()).add(clean_txt(n))
        sh[n] = k
    st.session_state["_short"] = {n: (k if len(owner[k]) == 1 else n) for n, k in sh.items()}


def disp(name) -> str:
    return (st.session_state.get("_short") or {}).get(name) or str(name)


# ─────────────────────────────── 상품군 · 목표 ───────────────────────────────
# (키워드, 상품군). 상품군이 처음 나오는 순서가 화면에 보이는 순서입니다.
DEFAULT_GROUP_RULES = [("장작", "장작"), ("필터", "차량용 공기필터"), ("두부모래", "네이버 두부모래"),
                       ("필름", "모니터보호필름"), ("기저귀", "강아지 기저귀"),
                       ("냄비", "주방용품"), ("팬", "주방용품"), ("웍", "주방용품")]


# 상품군별 공급 방식
#   supply : 리드타임 의미 없음. 공장에서 줄 수 있을 때 받음 → 발주 데드라인 대신 '결품 예상일 전에 공급 요청'
#   mto    : 쿠팡 PO에 맞춰 공장이 생산해 보냄 → 결품·발주 관리 안 함, 과재고만 관리 (매출 예측에 재고 제약 없음)
#   lt     : 고정 리드타임(일). 발주→입고 이력 추정값보다 우선
GROUP_POLICY = {
    "장작": dict(mode="supply", note="공장 공급 가능 시 수령 (리드타임 없음)"),
    "주방용품": dict(mode="mto", note="쿠팡 PO 맞춤 생산 → 과재고만 관리"),
    "모니터보호필름": dict(lt=35, note="생산 3주 + 배송 2주"),
}


def apply_policies(items, rules):
    out = []
    for it in items:
        p = GROUP_POLICY.get(group_of(it.name, rules), {})
        kw = {}
        if p.get("mode"):
            kw["policy"] = p["mode"]
        if p.get("mode") == "supply":
            kw.update(lt=0, lt_src=f"정책: {p['note']}")
        elif "lt" in p:
            kw.update(lt=int(p["lt"]), lt_src=f"정책: {p['note']} = {p['lt']}일")
        elif p.get("mode") == "mto":
            kw.update(lt_src=f"정책: {p['note']}")
        out.append(dataclasses.replace(it, **kw) if kw else it)
    return out


def gsort(groups) -> list:
    """상품군을 규칙에 적은 순서대로 정렬 (규칙에 없는 상품군·'기타'는 뒤로, 가나다순)."""
    order = st.session_state.get("_group_order") or list(dict.fromkeys(g for _, g in DEFAULT_GROUP_RULES))
    rank = {g: i for i, g in enumerate(order)}
    return sorted(set(groups), key=lambda g: (g == "기타", rank.get(g, len(rank)), str(g)))


def group_of(name: str, rules) -> str:
    k = clean_txt(name)
    for kw, g in rules:
        if clean_txt(kw) and clean_txt(kw) in k:
            return g
    return "기타"


def total_target(targets: dict, month, groups=None) -> float:
    t = targets.get(month, {})
    if groups:
        return sum(t.get(g, 0.0) for g in groups)
    return t.get("전체") or sum(v for g, v in t.items() if g != "전체")


def months_span(fcs, base, horizon_end):
    ds = [e["date"] for f in fcs for e in f["events"]]
    first = min(ds) if ds else base
    out, (y, m) = [], (first.year, first.month)
    while (y, m) <= (horizon_end.year, horizon_end.month):
        out.append((y, m))
        y, m = add_months(y, m, 1)
    return out


def mkey(d):
    return d.year, d.month


def month_tot(fs, month, vat, kind=None, demand=False):
    return sum(ev_rev(e, vat, demand) for f in fs for e in f["events"]
               if mkey(e["date"]) == month and (kind is None or e["kind"] == kind))


def f_cat(f):
    return f["item"].cat if f["item"] else "미매칭"


def mtick(y, m) -> str:
    """차트용 월 라벨. '26.10'처럼 쓰면 plotly가 숫자로 읽어 축이 깨지므로 글자로 만든다."""
    return f"{y % 100}년 {m}월"


def mlabel(t):
    return f"{t[0]}년 {t[1]}월"


# ─────────────────────────────── 매출 탭 ───────────────────────────────
def render_po_tab(ctx):
    fcs, base, horizon_end, vat_incl, cfg = ctx["fcs"], ctx["base"], ctx["horizon_end"], ctx["vat_incl"], ctx["po_cfg"]
    vat_txt = "VAT 포함" if vat_incl else "VAT 제외(공급가)"
    if not fcs:
        st.info("엑셀에 쿠팡 PO 이력 탭이 없습니다. 헤더에 '날짜'와 '단가'가 있는 탭을 넣으면 자동으로 인식합니다.")
        return
    months = ctx["months"]
    cur = (base.year, base.month)

    c1, c2, c3 = st.columns([1, 2, 2])
    with c1:
        sel = st.selectbox("📅 월", months, index=months.index(cur) if cur in months else len(months) - 1,
                           format_func=mlabel, key="rev_month")
    with c2:
        sel_g = st.multiselect("상품군 (비우면 전체)", gsort(f["group"] for f in fcs), key="rev_groups")
    with c3:
        sel_c = st.multiselect("구분 (비우면 전체)", sorted({f_cat(f) for f in fcs}), key="rev_cats")
    view = [f for f in fcs if (not sel_g or f["group"] in sel_g) and (not sel_c or f_cat(f) in sel_c)]
    if not view:
        st.info("조건에 맞는 품목이 없습니다.")
        return
    sy, sm = sel
    ly = (sy - 1, sm)

    # ── KPI
    r_act, r_conf, r_pred = (month_tot(view, sel, vat_incl, k) for k in ("실적", "확정", "예측"))
    r_all = r_act + r_conf + r_pred
    r_dem = month_tot(view, sel, vat_incl, demand=True)
    r_ly = month_tot(view, ly, vat_incl, "실적")
    tgt = total_target(ctx["targets"], sel, sel_g or None)
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric(f"💰 {sm}월 예상 매출", won(r_all),
              delta=(f"전년 동월 대비 {(r_all / r_ly - 1) * 100:+.0f}%" if r_ly > 0 else None))
    k2.metric("✅ 확보 (실적+확정)", won(r_act + r_conf), help=f"실적 {won(r_act)} · 확정 {won(r_conf)}")
    k3.metric("🔮 예측 PO", won(r_pred))
    k4.metric("⛔ 재고부족 손실", won(r_dem - r_all), help="재고가 있었다면 더 받을 수 있었던 예측 PO 금액")
    k5.metric("🎯 목표 달성(예상)", f"{r_all / tgt:.0%}" if tgt else "목표 미입력",
              help="목표는 '데이터 설정' 탭 또는 엑셀 '목표' 시트에서 입력합니다.")
    if tgt:
        show_progress(r_act + r_conf, tgt, "확보")
        show_progress(r_all, tgt, "예상")
    st.caption(f"{vat_txt} · 기준일 {base:%Y-%m-%d} · 실적 = 기준일까지 PO, 확정 = 엑셀에 입력된 기준일 이후 PO, 예측 = 이력 기반 추정"
               + ("" if cfg["cap"] else " · 재고 제약 미반영(수요 기준)"))

    st.divider()
    render_group_section(view, sel, ctx, with_targets=not sel_g and not sel_c)

    # ── 품목별 표
    st.divider()
    sec(f"📋 품목별 {sm}월 예상 매출 · 차기 PO", "행을 선택하면 아래 'SKU 상세'가 그 품목으로 바뀝니다.")
    rows = []
    for f in view:
        it = f["item"]
        ev = [e for e in f["events"] if mkey(e["date"]) == sel]
        part = lambda k: [e for e in ev if e["kind"] == k]
        rev = lambda es, d=False: sum(ev_rev(e, vat_incl, d) for e in es)
        nxt = f["next"]
        rows.append({
            "상품군": f["group"], "품명(PO)": f["name"],
            "차기 PO": nxt, "D-": (nxt - base).days if nxt else None,
            "지연": "⏰" if f["overdue"] else "",
            "예상 매출": int(rev(ev)), "실적": int(rev(part("실적"))), "확정": int(rev(part("확정"))),
            "예측": int(rev(part("예측"))), "재고부족 손실": int(rev(ev, True) - rev(ev)),
            "전년 동월": int(sum(ev_rev(e, vat_incl) for e in f["events"] if e["kind"] == "실적" and mkey(e["date"]) == ly)),
            "구분": f_cat(f), "유형": ("밀크런" if it.is_milkrun else "VF") if it else "-",
            "단가": int(f["price"]), "PO 1회 수량": int(f["Q"]) if f["Q"] else None,
            "일 출고율": round(f["rate"], 1) if f["rate"] else None,
            "PO 간격(일)": round(f["gap"], 1) if f["gap"] else None,
            "출고율 근거": f["rate_src"] or f["note"],
            "마지막 PO": f["last"], "확정 PO ~": f["fut_last"],
            "PO 건수": len(ev), "수량": int(sum(e["deliv"] for e in ev)),
            "0납품 PO(60일)": f["zero60"] or None,
        })
    df = pd.DataFrame(rows).sort_values(["예상 매출", "D-"], ascending=[False, True]).reset_index(drop=True)
    show_all = toggle("예측 근거 컬럼까지 보기", False, key="po_all_cols")
    core = ["상품군", "품명(PO)", "차기 PO", "D-", "지연", "예상 매출", "실적", "확정", "예측", "재고부족 손실", "전년 동월"]
    show = df if show_all else df[core]
    money = ["예상 매출", "실적", "확정", "예측", "재고부족 손실", "전년 동월", "단가"]
    ccfg = {c: num_col(c) for c in money + ["PO 1회 수량", "수량"]}
    ccfg.update({c: date_col(c) for c in ("차기 PO", "마지막 PO", "확정 PO ~")})
    names = list(df["품명(PO)"])
    if st.session_state.get("po_pick") not in names:
        st.session_state["po_pick"] = names[0]
    g_tot = pd.Series(index=gsort(df["상품군"]), dtype=float)

    def po_header(g, sub):
        tot, a, c = sub["예상 매출"].sum(), sub["실적"].sum(), sub["확정"].sum()
        loss = sub["재고부족 손실"].sum()
        t = ctx["targets"].get(sel, {}).get(g)
        late = int((sub["지연"] == "⏰").sum())
        return (f"**{g}** · {len(sub)}개 · 예상 {won_s(tot)}"
                + (f" / 목표 {won_s(t)} ({tot / t:.0%})" if t else "")
                + f" · 확보 {won_s(a + c)}"
                + (f" · ⛔ 손실 {won_s(loss)}" if loss else "")
                + (f" · ⏰ 지연 {late}" if late else ""))

    grouped_tables(show, "상품군", "품명(PO)", "po_tbl", "po_pick", ccfg, list(g_tot.index), po_header, "po_grouped")
    st.caption("차기 PO: VF형은 마지막 PO 이후 실제 출고 누적이 'PO 1회 수량'을 채우는 날, 밀크런은 마지막(확정 포함) PO + PO 간격. "
               "⏰ = 예상일이 지났는데 PO가 없음 (재고 부족·쿠팡 발주 보류 등 확인 필요)."
               + (" 토·일 예측분은 월요일로 옮깁니다." if cfg["weekend"] else ""))

    render_loss(view, base, sel, horizon_end, vat_incl, cfg, ctx["deadlines"])

    # ── 월별 추이
    st.divider()
    sec("📈 월별 매출 추이")
    mode = st.radio("구성", ["실적·확정·예측", "상품군별"], horizontal=True, key="trend_mode")
    y0, m0 = add_months(cur[0], cur[1], -12)
    cm = [mm for mm in months if mm >= (y0, m0)]
    labels = [mtick(a, b) for a, b in cm]
    fig = go.Figure()
    if mode.startswith("실적"):
        for k in ("실적", "확정", "예측"):
            fig.add_trace(go.Bar(x=labels, y=[month_tot(view, mm, vat_incl, k) for mm in cm],
                                 name=k if k != "예측" or not cfg["cap"] else "예측(재고 반영)",
                                 marker_color=C[{"실적": "act", "확정": "conf", "예측": "pred"}[k]],
                                 hovertemplate="%{y:,.0f}원"))
        if cfg["cap"]:
            fig.add_trace(go.Scatter(x=labels, y=[month_tot(view, mm, vat_incl, demand=True) for mm in cm],
                                     name="수요 기준(재고 무제한)", mode="lines+markers",
                                     line=dict(color=C["loss"], dash="dash"), hovertemplate="%{y:,.0f}원"))
    else:
        for i, g in enumerate(gsort(f["group"] for f in view)):
            fs = [f for f in view if f["group"] == g]
            fig.add_trace(go.Bar(x=labels, y=[month_tot(fs, mm, vat_incl) for mm in cm], name=g,
                                 marker_color=GROUP_COLORS[i % len(GROUP_COLORS)], hovertemplate="%{y:,.0f}원"))
    fig.add_trace(go.Scatter(x=labels, y=[month_tot(view, (mm[0] - 1, mm[1]), vat_incl, "실적") for mm in cm],
                             name="전년 동월 실적", mode="lines+markers", line=dict(color=C["ly"], dash="dot"),
                             hovertemplate="%{y:,.0f}원"))
    tg = [total_target(ctx["targets"], mm, sel_g or None) for mm in cm]
    if any(tg):
        fig.add_trace(go.Scatter(x=labels, y=[t or None for t in tg], name="목표", mode="markers",
                                 marker=dict(symbol="line-ew-open", size=26, color="#222", line=dict(width=3)),
                                 hovertemplate="목표 %{y:,.0f}원"))
    fig.update_layout(barmode="stack", hovermode="x unified", yaxis_title=f"매출 (원, {vat_txt})")
    wide(st.plotly_chart, style_fig(fig, height=380))

    # ── SKU 상세
    st.divider()
    sec("🔍 SKU 상세 · 예상 매출 · PO 일정 · 예측 근거")
    pick = st.selectbox("품목 선택:", names, key="po_pick", format_func=disp)
    with box():
        render_po_detail(next(x for x in view if x["name"] == pick), base, sel, months, vat_incl, cfg)


def group_rows(view, sel, ctx, with_targets=True):
    vat = ctx["vat_incl"]
    prev, ly = add_months(sel[0], sel[1], -1), (sel[0] - 1, sel[1])
    rows = []
    gs = {f["group"] for f in view}
    if with_targets:      # 매출 데이터는 없어도 목표가 있는 상품군(예: 네이버 두부모래)도 표에 보이게
        gs |= {g for g, v in ctx["targets"].get(sel, {}).items() if g != "전체" and v}
    for g in gsort(gs):
        fs = [f for f in view if f["group"] == g]
        a, c, p = (month_tot(fs, sel, vat, k) for k in ("실적", "확정", "예측"))
        tot = a + c + p
        dem = month_tot(fs, sel, vat, demand=True)
        t = ctx["targets"].get(sel, {}).get(g, 0.0)
        pv, lyv = month_tot(fs, prev, vat), month_tot(fs, ly, vat, "실적")
        rows.append({"상품군": g, "예상 매출": int(tot), "실적": int(a), "확정": int(c), "예측": int(p),
                     "목표": int(t) if t else None,
                     "달성률(예상)": round(tot / t * 100) if t else None, "확보율": round((a + c) / t * 100) if t else None,
                     "전월": int(pv), "전월비(%)": round((tot / pv - 1) * 100) if pv else None,
                     "전년 동월": int(lyv), "전년비(%)": round((tot / lyv - 1) * 100) if lyv else None,
                     "재고부족 손실": int(dem - tot), "SKU": len(fs)})
    df = pd.DataFrame(rows)
    df["데이터"] = ["" if n else "매출 데이터 없음 ('기타매출' 시트에 입력)" for n in df["SKU"]]
    return df.reset_index(drop=True)


def won_s(v) -> str:
    """표 안에 넣을 짧은 금액 문자열 (값이 없으면 '-')."""
    if v is None or (isinstance(v, float) and math.isnan(v)) or abs(v) < 0.5:
        return "-"
    if abs(v) >= 1e8:
        return f"{v / 1e8:,.2f}억"
    return f"{v / 1e4:,.0f}만"


def pct_s(v, sign=False) -> str:
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return "-"
    return f"{v:+.0f}%" if sign else f"{v:.0f}%"


def selectable_table(df, name_col, key, pick_key, ccfg, height=None):
    """행 선택 가능한 표. 새로 고른 행의 품명을 session_state[pick_key]에 넣는다."""
    if name_col in df.columns:
        df = df.copy()
        df.insert(list(df.columns).index(name_col), "품목", df[name_col].map(disp))
        ccfg = {**ccfg, name_col: None, "품목": st.column_config.TextColumn("품목", width="medium")}
    kw = dict(hide_index=True, column_config=ccfg)
    if height:
        kw["height"] = height
    if not _HAS_SELECT:
        wide(st.dataframe, df, **kw)
        return
    event = wide(st.dataframe, df, on_select="rerun", selection_mode="single-row", key=key, **kw)
    rows_sel = list(event.selection.rows) if event is not None and event.selection is not None else []
    picked = str(df.iloc[rows_sel[0]][name_col]) if rows_sel else None
    last = f"_last_{key}"
    if picked and picked != st.session_state.get(last):
        st.session_state[last] = picked
        st.session_state[pick_key] = picked
    elif not picked:
        st.session_state[last] = None


def grouped_tables(df, group_col, name_col, key, pick_key, ccfg, groups, header_fn, toggle_key):
    """상품군별로 묶어 보기: 그룹마다 접고 펼 수 있는 표 + 그룹 소계를 제목에 표시. 끄면 한 장의 표."""
    if not toggle("상품군별로 묶어 보기", True, key=toggle_key):
        selectable_table(df, name_col, key, pick_key, ccfg)
        return
    sub_cfg = {k: v for k, v in ccfg.items() if k != group_col}
    for g in groups:
        sub = df[df[group_col] == g].drop(columns=[group_col]).reset_index(drop=True)
        if not len(sub):
            continue
        with st.expander(header_fn(g, sub), expanded=True):
            gk = hashlib.md5(str(g).encode()).hexdigest()[:6]
            selectable_table(sub, name_col, f"{key}_{gk}", pick_key, sub_cfg, height=min(36 * len(sub) + 40, 460))


def render_group_section(view, sel, ctx, with_targets=True):
    sec(f"📦 상품군별 {sel[1]}월 매출", "확보 = 실적 + 확정 · 상품군 기준은 '데이터 설정' 탭에서 바꿀 수 있습니다.")
    df = group_rows(view, sel, ctx, with_targets)
    nz = lambda v: None if v is None or (isinstance(v, float) and math.isnan(v)) else v
    show = pd.DataFrame({
        "상품군": df["상품군"],
        "예상 매출": df["예상 매출"].map(won_s),
        "목표": df["목표"].map(lambda v: won_s(nz(v))),
        "달성률": df["달성률(예상)"],
        "확보 매출": (df["실적"] + df["확정"]).map(won_s),
        "확보율": df["확보율"],
        "실적": df["실적"].map(won_s), "확정": df["확정"].map(won_s), "예측": df["예측"].map(won_s),
        "전월": df["전월"].map(won_s), "전월비": df["전월비(%)"].map(lambda v: pct_s(nz(v), True)),
        "전년 동월": df["전년 동월"].map(won_s), "전년비": df["전년비(%)"].map(lambda v: pct_s(nz(v), True)),
        "재고부족 손실": df["재고부족 손실"].map(lambda v: won_s(v) if v else "-"),
        "SKU": df["SKU"], "비고": df["데이터"],
    })
    ccfg = {"달성률": pct_col("달성률"), "확보율": pct_col("확보율")}
    try:
        ccfg["상품군"] = st.column_config.TextColumn("상품군", pinned=True)
    except TypeError:
        pass
    wide(st.dataframe, show, hide_index=True, column_config=ccfg)

    tot = df["실적"] + df["확정"] + df["예측"]
    tgt = df["목표"].map(nz)
    fig = go.Figure()
    y = list(df["상품군"])[::-1]
    for k in ("실적", "확정", "예측"):
        fig.add_trace(go.Bar(y=y, x=list(df[k])[::-1], orientation="h", name=k,
                             marker_color=C[{"실적": "act", "확정": "conf", "예측": "pred"}[k]],
                             hovertemplate=k + " %{x:,.0f}원<extra></extra>"))
    if tgt.notna().any():
        fig.add_trace(go.Scatter(y=y, x=list(tgt)[::-1], mode="markers", name="목표",
                                 marker=dict(symbol="line-ns-open", size=22, color="#222", line=dict(width=3)),
                                 hovertemplate="목표 %{x:,.0f}원<extra></extra>"))
    labels = [won_s(t) + (f" / 목표 {won_s(g)} ({t / g:.0%})" if g else "") for t, g in zip(tot, tgt)]
    xs = [max(t, g or 0) for t, g in zip(tot, tgt)]
    fig.add_trace(go.Scatter(y=y, x=xs[::-1], mode="text", text=labels[::-1], textposition="middle right",
                             textfont=dict(size=12), showlegend=False, hoverinfo="skip"))
    fig.update_layout(barmode="stack", xaxis=dict(range=[0, max(xs + [1]) * 1.45]))
    wide(st.plotly_chart, style_fig(fig, height=max(220, 44 * len(df) + 90)))


def render_loss(view, base, sel, horizon_end, vat_incl, cfg, deadlines):
    """재고 부족으로 납품 못 할 PO(확정·예측)를 품목별로 집계: 얼마나, 언제부터, 신규 발주로 막을 수 있는지."""
    st.divider()
    st.subheader("⛔ 재고 부족으로 빠지는 매출 (품목별)")
    if not cfg["cap"]:
        st.info("사이드바에서 '재고 제약 반영'을 켜면 재고 부족으로 빠지는 매출을 볼 수 있습니다.")
        return
    sy, sm = sel
    scope = st.radio("집계 범위", [f"{sy}년 {sm}월", f"예측 기간 전체 (~{horizon_end:%Y-%m})"], horizontal=True, key="loss_scope")
    in_scope = (lambda d: (d.year, d.month) == sel) if scope.startswith(f"{sy}년") else (lambda d: d > base)
    k = 1.0 if vat_incl else 1 / 1.1
    rows = []
    for f in view:
        it = f["item"]
        sh = [e for e in f["events"] if e["kind"] != "실적" and in_scope(e["date"]) and e["demand"] - e["deliv"] > 1e-9]
        rk = [e for e in f["events"] if e["kind"] == "확정" and in_scope(e["date"]) and e.get("risk", 0) > 1e-9]
        if not sh and not rk:
            continue
        lost = lambda es: sum((e["demand"] - e["deliv"]) * e["price"] * vk(e, vat_incl) for e in es)
        first = min(e["date"] for e in sh + rk)
        lt = it.lt if it else None
        cut = base + timedelta(days=lt) if lt else None          # 오늘 공장 발주해도 이 날 전에는 입고 불가
        unrec = [e for e in sh if cut is None or e["date"] < cut]
        rec = [e for e in sh if cut is not None and e["date"] >= cut]
        ev = deadlines.get(it.name) if it else None
        inb = ", ".join(f"{d:%m/%d} {q:,.0f}" for d, q, _ in it.inbound) if it and it.inbound else "-"
        rows.append({
            "구분": it.cat if it else "미매칭", "품명(PO)": f["name"],
            "빠지는 매출": int(lost(sh)), "빠지는 수량": int(sum(e["demand"] - e["deliv"] for e in sh)),
            "미납 PO 건수": len(sh), "첫 미납일": first.strftime("%m/%d" if first.year == base.year else "%y/%m/%d"),
            "평택 재고": int(it.main) if it else None, "발주완료 입고": inb,
            "└ 리드타임 내(못 막음)": int(lost(unrec)), "└ 신규 발주로 회복 가능": int(lost(rec)),
            "확정 PO 납품 위험": int(sum(e["risk"] * e["price"] * vk(e, vat_incl) for e in rk)),
            "리드타임": lt,
            "공장발주 데드라인": (ev["deadline"].strftime("%m/%d") if ev and ev["deadline"] else "-"),
        })
    if not rows:
        st.success("이 범위에서는 재고 부족으로 빠지는 매출이 없습니다.")
        return
    df = pd.DataFrame(rows)
    df = df.assign(_s=df["빠지는 매출"] + df["확정 PO 납품 위험"]).sort_values("_s", ascending=False).drop(columns="_s").reset_index(drop=True)
    t, u, r = df["빠지는 매출"].sum(), df["└ 리드타임 내(못 막음)"].sum(), df["└ 신규 발주로 회복 가능"].sum()
    rr = df["확정 PO 납품 위험"].sum()
    a, b, c, d4 = st.columns(4)
    a.metric("빠지는 매출 합계", won(t), help=f"{len(df)}개 품목")
    b.metric("리드타임 안이라 못 막는 금액", won(u), help="오늘 공장 발주해도 리드타임 전에는 입고가 안 되는 기간의 손실")
    c.metric("지금 발주하면 회복 가능한 금액", won(r))
    d4.metric("확정 PO 중 재고 없는 금액", won(rr),
              help="이미 받은 확정 PO인데 평택 재고·발주완료 입고분으로는 수량이 안 나오는 금액. 예상 매출에는 그대로 포함돼 있으니 납품 가능 여부를 확인하세요.")

    fig = go.Figure()
    lab = [disp(n) for n in df["품명(PO)"]][::-1]
    fig.add_trace(go.Bar(y=lab, x=list(df["└ 리드타임 내(못 막음)"])[::-1], orientation="h", name="리드타임 내(못 막음)",
                         marker_color="#e76f51", hovertemplate="%{x:,.0f}원"))
    fig.add_trace(go.Bar(y=lab, x=list(df["└ 신규 발주로 회복 가능"])[::-1], orientation="h", name="신규 발주로 회복 가능",
                         marker_color="#f4a261", hovertemplate="%{x:,.0f}원"))
    fig.update_layout(barmode="stack", height=max(260, 34 * len(df) + 80), margin=dict(l=20, r=20, t=20, b=20),
                      xaxis_title=f"원 ({'VAT 포함' if vat_incl else 'VAT 제외'})", legend=dict(orientation="h", y=-0.15))
    wide(st.plotly_chart, style_fig(fig, height=fig.layout.height))

    ccfg = {c_: num_col(c_) for c_ in ("빠지는 매출", "빠지는 수량", "평택 재고", "└ 리드타임 내(못 막음)", "└ 신규 발주로 회복 가능", "확정 PO 납품 위험")}
    selectable_table(df, "품명(PO)", "loss_tbl", "po_pick", ccfg)
    st.caption("빠지는 매출 = 확정·예측 PO 중 평택 재고(+발주완료 입고분)가 모자라 납품 못 할 수량 × 단가. "
               "첫 미납일 = 재고가 처음 모자라는 PO 날짜. 리드타임 내 = 오늘 공장 발주해도 '기준일+리드타임' 전이라 막을 수 없는 손실, "
               "그 이후 손실은 지금 발주하면 회복 가능. 확정 PO 납품 위험 = 이미 받은 PO라 매출에는 넣었지만 재고상 수량이 안 나오는 금액. 공장발주 데드라인은 '재고·공장 발주' 탭 기준입니다. "
               "행을 선택하면 아래 SKU 상세에서 PO별 미납 수량을 볼 수 있습니다.")


def render_po_detail(f, base, sel, months, vat_incl, cfg):
    if f.get("manual"):
        ev = [e for e in f["events"] if (e["date"].year, e["date"].month) == sel]
        st.markdown(f"**{f['name']}** · 엑셀 '기타매출' 시트에 직접 입력한 매출 (쿠팡 PO 아님, 예측 없음)")
        st.metric(f"{sel[1]}월 매출", won(sum(ev_rev(e, vat_incl) for e in ev)))
        wide(st.dataframe, pd.DataFrame([{"일자": x["date"], "매출": int(ev_rev(x, vat_incl))} for x in f["events"]][::-1]),
             hide_index=True, column_config={"일자": date_col("일자"), "매출": num_col("매출")})
        return
    it = f["item"]
    sy, sm = sel
    mk = lambda d: (d.year, d.month)
    rev = lambda es, d=False: sum(ev_rev(e, vat_incl, d) for e in es)
    ev = [e for e in f["events"] if mk(e["date"]) == sel]
    part = lambda k: [e for e in ev if e["kind"] == k]
    ly_rev = rev([e for e in f["events"] if e["kind"] == "실적" and mk(e["date"]) == (sy - 1, sm)])
    total = rev(ev)
    nxt = f["next"]

    st.markdown(f"**{f['name']}** · "
                + (f"{it.cat} / {'밀크런' if it.is_milkrun else 'VF형'} · 재고시트: {it.name}" if it else "재고시트 매칭 없음")
                + f" · 단가 {f['price']:,.0f}원")
    a, b, c, d, e5 = st.columns(5)
    a.metric(f"{sm}월 예상 매출", won(total),
             delta=(f"전년 동월 대비 {(total / ly_rev - 1) * 100:+.0f}%" if ly_rev > 0 else None))
    b.metric("실적 / 확정", f"{won(rev(part('실적')))} / {won(rev(part('확정')))}")
    c.metric("예측", won(rev(part("예측"))), help=f"예측 PO {len(part('예측'))}건")
    d.metric("재고 부족 차감", won(rev(ev, True) - total))
    e5.metric("차기 PO 예상", (nxt.strftime("%m/%d") + (" ⏰지연" if f["overdue"] else f" (D-{(nxt - base).days})")) if nxt else "-")

    # 예측 근거
    lines = []
    if f["Q"]:
        lines.append(f"PO 1회 수량 **{f['Q']:,.0f}개** = 최근 {len(f['q_hist'])}회 PO 수량 "
                     f"({', '.join(f'{q:,.0f}' for q in f['q_hist'])})의 중앙값")
    if f["rate"]:
        lines.append(f"일 출고율 **{f['rate']:,.1f}개/일** ({f['rate_src']}"
                     + (f", 수요 보정 {cfg['mult'] * 100:.0f}% 적용" if cfg["mult"] != 1 else "") + ")"
                     + f" · 참고: PO 실적 {f['r_po']:,.1f}개/일"
                     + (f", 시트 출고 {f['r_sheet']:,.1f}개/일" if f["r_sheet"] is not None else ""))
    if f["gap"]:
        lines.append(f"PO 간격 **{f['gap']:,.1f}일** = {f['Q']:,.0f} ÷ {f['rate']:,.1f}")
    if f["fut_last"]:
        lines.append(f"엑셀에 이미 잡힌 확정 PO가 {f['fut_last']:%m/%d}까지 있어 그 다음부터 예측")
    elif f["consumed"] is not None and f["last"]:
        lines.append(f"마지막 PO {f['last']:%m/%d} 이후 시트 출고 누적 **{f['consumed']:,.0f}개** / PO 1회 {f['Q']:,.0f}개"
                     + (" → 이미 채워졌는데 PO가 없어 ⏰지연" if f["overdue"] else " → 남은 만큼 출고되는 날을 차기 PO로"))
    elif f["last"] and f["gap"]:
        lines.append(f"마지막 PO {f['last']:%m/%d} + 간격 {f['gap']:,.1f}일")
    if it is not None and cfg["cap"]:
        inb = [(dd, q) for dd, q, _ in it.inbound]
        lines.append(f"납품 가능 재고: 평택 {it.main:,.0f}개"
                     + (" + 발주완료 입고 " + ", ".join(f"{dd:%m/%d} {q:,.0f}개" for dd, q in inb) if inb else " (발주완료 입고 예정 없음)"))
    elif it is None:
        lines.append("재고시트와 매칭되지 않아 재고 제약 없이 PO 실적만으로 계산")
    if f["note"]:
        lines.append(f"⚠️ {f['note']}")
    if f["zero60"]:
        lines.append(f"최근 60일 0개 납품 PO {f['zero60']}건 (재고 부족 등으로 못 받은 PO)")
    st.markdown("\n".join(f"- {x}" for x in lines))

    g1, g2 = st.columns(2)
    with g1:   # PO 타임라인 (최근 90일 ~ 예측 범위)
        lo = base - timedelta(days=90)
        evs = [e for e in f["events"] if e["date"] >= lo]
        fig2 = go.Figure()
        for k, col in (("실적", "#1f4e79"), ("확정", "#2a9d8f"), ("예측", "#9ecae1")):
            es = [e for e in evs if e["kind"] == k]
            if es:
                fig2.add_trace(go.Bar(x=[e["date"] for e in es], y=[e["deliv"] for e in es], name=k, marker_color=col))
        short = [e for e in evs if e["demand"] - e["deliv"] > 1e-9]
        if short:
            fig2.add_trace(go.Bar(x=[e["date"] for e in short], y=[e["demand"] - e["deliv"] for e in short],
                                  name="재고 부족(미납 예상)", marker_color="#e76f51", opacity=0.6))
        fig2.add_vline(x=base.isoformat(), line_dash="dash", line_color="#999")
        fig2.update_layout(title="PO 타임라인 (수량)", barmode="stack", margin=dict(l=20, r=20, t=40, b=20),
                           legend=dict(orientation="h", y=-0.2))
        wide(st.plotly_chart, style_fig(fig2, height=320, title="PO 타임라인 (수량)"))
    with g2:   # 이 SKU의 월별 매출
        y0, m0 = add_months(base.year, base.month, -12)
        cm = [mm for mm in months if mm >= (y0, m0)]
        labels = [mtick(a_, b_) for a_, b_ in cm]
        fig3 = go.Figure()
        for k, col in (("실적", "#1f4e79"), ("확정", "#2a9d8f"), ("예측", "#9ecae1")):
            fig3.add_trace(go.Bar(x=labels, marker_color=col, name=k, hovertemplate="%{y:,.0f}원",
                                  y=[rev([e for e in f["events"] if e["kind"] == k and mk(e["date"]) == mm]) for mm in cm]))
        fig3.add_trace(go.Scatter(x=labels, name="전년 동월", mode="lines+markers", line=dict(color="#888", dash="dot"),
                                  hovertemplate="%{y:,.0f}원",
                                  y=[rev([e for e in f["events"] if e["kind"] == "실적" and mk(e["date"]) == (mm[0] - 1, mm[1])]) for mm in cm]))
        fig3.update_layout(title="월별 매출", barmode="stack", hovermode="x unified", margin=dict(l=20, r=20, t=40, b=20),
                           legend=dict(orientation="h", y=-0.2))
        wide(st.plotly_chart, style_fig(fig3, height=320, title="월별 매출"))

    # 선택월 PO 일정
    st.markdown(f"**{sy}년 {sm}월 PO 일정**")
    if ev:
        wd = "월화수목금토일"
        tbl = pd.DataFrame([{
            "일자": e["date"].strftime("%m/%d") + f"({wd[e['date'].weekday()]})", "구분": e["kind"],
            "PO 수량": int(e["demand"]), "납품(예상)": int(e["deliv"]), "단가": int(e["price"]),
            "매출": int(ev_rev(e, vat_incl)),
            "평택 잔여": int(e["stock_after"]) if "stock_after" in e else None,
            "비고": (f"재고 부족 {e['demand'] - e['deliv']:,.0f}개 미납" if e["demand"] - e["deliv"] > 1e-9
                     else f"⚠️ 재고 {e['risk']:,.0f}개 모자람 (확정 PO, 매출엔 포함)" if e.get("risk", 0) > 1e-9 else ""),
        } for e in ev])
        wide(st.dataframe, tbl, hide_index=True,
             column_config={k: num_col(k) for k in ("PO 수량", "납품(예상)", "단가", "매출", "평택 잔여")})
    else:
        st.write("이 달에는 실적·확정·예측 PO가 없습니다.")

    with st.expander("📜 PO 원본 이력 (최근 60건, 0개 납품 포함)"):
        wd = "월화수목금토일"
        hist = [x for x in f["recs"]][-60:][::-1]
        wide(st.dataframe, pd.DataFrame([{
            "일자": x["date"].strftime("%Y-%m-%d") + f"({wd[x['date'].weekday()]})", "수량": int(x["qty"]),
            "단가": int(x["price"]), "매출": int(x["qty"] * x["price"] * (1.0 if vat_incl or f.get("exempt") else 1 / 1.1)),
            "센터": x["center"], "상태": "확정(미래)" if x["date"] > base else ("0개 납품" if x["qty"] <= 0 else "")}
            for x in hist]), hide_index=True,
             column_config={k: num_col(k) for k in ("수량", "단가", "매출")})


# ─────────────────────────────── 재고 · 공장 발주 탭 ───────────────────────────────
def inventory_table(ctx) -> pd.DataFrame:
    base, rows = ctx["base"], []
    for it in ctx["items"]:
        sim, ev = ctx["calc"][it.name]
        total = it.main + it.vf
        d = ev["deadline"]
        off = lambda i: (base + timedelta(days=i)) if i is not None else None
        rows.append({
            "_tier": ev["tier"], "_dpol": ev["d_pol"] if ev["d_pol"] is not None else 9999,
            "상태": badge(ev), "품명": it.name, "상품군": ctx["item_group"][it.name], "구분": it.cat,
            "유형": "밀크런" if it.is_milkrun else "VF",
            "평택재고": int(it.main), "VF재고": None if it.is_milkrun else int(it.vf),
            "안전재고": int(it.safety) if it.safety > 0 else None,
            "안전재고 대비": round(it.main / it.safety * 100) if it.safety > 0 else None,
            "일평균출고": round(it.adu, 1), "재고커버(일)": round(total / it.adu) if it.adu > 0 else None,
            "발주 데드라인": d, "D-": (d - base).days if d else None,
            "권장 발주일": ev["rec_date"],
            "권장 발주량": ev["rec_qty"] if it.adu > 0 and ev["rec_qty"] else None,
            "평택 결품일": off(sim["stockout"]), "안전재고 이탈일": off(ev["safety_day"]),
            "입고예정(발주완료)": int(sum(q for _, q, _ in it.inbound)) or None,
            "입고계획(미발주)": int(sum(x["qty"] for x in it.inbound_detail if not x["ordered"])) or None,
            "다음 쿠팡 PO": ctx["next_po"].get(it.name),
            "차기 쿠팡PO(시뮬)": sim["first_po"],
            "출고예정(합)": int(sum(it.plan.values())) or None,
            "적용L/T(일)": it.lt, "L/T 근거": it.lt_src,
            "상세": ev["status"],
        })
    return pd.DataFrame(rows).sort_values(["_tier", "_dpol"]).reset_index(drop=True)


INV_CORE = ["상태", "품명", "상품군", "평택재고", "안전재고 대비", "재고커버(일)", "발주 데드라인", "D-", "권장 발주일", "권장 발주량",
            "평택 결품일", "입고예정(발주완료)", "다음 쿠팡 PO", "상세"]


def inv_colcfg():
    ccfg = {c: num_col(c) for c in ("평택재고", "VF재고", "안전재고", "권장 발주량", "입고예정(발주완료)",
                                     "입고계획(미발주)", "출고예정(합)")}
    ccfg.update({c: date_col(c) for c in ("발주 데드라인", "권장 발주일", "평택 결품일", "안전재고 이탈일", "다음 쿠팡 PO", "차기 쿠팡PO(시뮬)")})
    ccfg["안전재고 대비"] = pct_col("안전재고 대비", 200)
    ccfg["상세"] = st.column_config.TextColumn("상세", width="large")
    return ccfg


def render_inventory(ctx):
    base, items, df = ctx["base"], ctx["items"], ctx["inv_df"]
    c1, c2, c3 = st.columns([2, 2, 1])
    with c1:
        g_sel = st.multiselect("상품군 (비우면 전체)", gsort(df["상품군"]), key="inv_groups")
    with c2:
        c_sel = st.multiselect("구분 (비우면 전체)", sorted(df["구분"].unique()), key="inv_cats")
    with c3:
        only = toggle("조치 필요만", False, key="inv_only", help="오늘 발주·긴급·준비·입고 전 결품 품목만 표시")
    view = df
    if g_sel:
        view = view[view["상품군"].isin(g_sel)]
    if c_sel:
        view = view[view["구분"].isin(c_sel)]
    if only:
        view = view[view["_tier"] <= 3]
    view = view.reset_index(drop=True)

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("🔴 오늘 발주 / 결품 불가피", f"{int((view['_tier'] <= 1).sum())}개")
    k2.metric("🟠 입고 전 결품", f"{int((view['_tier'] == 1.5).sum())}개", help="발주완료 입고분이 오기 전 잠깐 비는 품목 (입고·출고 일정 점검)")
    k3.metric("🟠🟡 14일 내 발주", f"{int(view['_tier'].isin([2, 3]).sum())}개")
    k4.metric("🟢 여유·안정", f"{int((view['_tier'] == 4).sum())}개")

    sec("📋 공장 발주 데드라인", "행을 선택하면 아래 '개별 SKU'가 그 품목으로 바뀝니다.")
    show_all = toggle("모든 컬럼 보기", False, key="inv_all_cols")
    show = view.drop(columns=["_tier", "_dpol"]) if show_all else view[INV_CORE]
    names = list(view["품명"])
    if not names:
        st.info("조건에 맞는 품목이 없습니다.")
        return
    if st.session_state.get(SKU_KEY) not in names:
        st.session_state[SKU_KEY] = names[0]
    g_order = gsort(view["상품군"])

    def inv_header(g, sub):
        t = view[view["상품군"] == g]["_tier"]
        cnt = [("🔴", int((t <= 1).sum())), ("🟠", int(t.isin([1.5, 2]).sum())), ("🟡", int((t == 3).sum())),
               ("🟢", int((t == 4).sum())), ("🟣", int((t == 4.5).sum())), ("⚪", int((t == 5).sum()))]
        rec = sub["권장 발주량"].fillna(0)[t.reset_index(drop=True) <= 3].sum() if "권장 발주량" in sub else 0
        dl = sub["발주 데드라인"].dropna() if "발주 데드라인" in sub else []
        return (f"**{g}** · {len(sub)}개 · " + " ".join(f"{e} {n}" for e, n in cnt if n)
                + (f" · 가장 급한 데드라인 {min(dl):%m/%d}" if len(dl) else "")
                + (f" · 권장 발주 합 {rec:,.0f}개" if rec else ""))

    grouped_tables(show, "상품군", "품명", "master_tbl", SKU_KEY, inv_colcfg(), g_order, inv_header, "inv_grouped")
    with st.expander("ℹ️ 상태·데드라인 계산 기준"):
        st.markdown(
            "- **발주 데드라인** = (발주완료 입고분을 반영하고도 회복되지 않는 **결품일**) − 리드타임. 상태 색은 이 날짜로 정합니다\n"
            "- **권장 발주일** = (안전재고 45일분 아래로 내려가는 날) − 리드타임. 안전재고를 지키려면 이날까지 발주. "
            "결품까지 14일 넘게 남았어도 이 날짜가 지났거나 7일 안이면 🟡 준비로 표시\n"
            "- **🟠 입고 전 결품**: 발주완료 입고분으로 곧 회복되지만 그 전에 잠깐 비는 경우. 신규 발주가 아니라 입고 앞당기기·출고 조정 대상\n"
            "- **권장 발주량**: 신규분이 도착한 뒤 산정 기간 동안 안전재고(미기재 품목은 결품 방지) 기준 최대 부족분을 납품 MOQ 배수로 올림\n"
            "- **다음 쿠팡 PO**: 쿠팡PO 탭에 이미 잡힌 확정 PO가 있으면 그 날짜, 없으면 이력 기반 예측일. **차기 쿠팡PO(시뮬)**은 사이드바 트리거 가정 기반")

    # ── 개별 SKU
    st.divider()
    sec("🔍 개별 SKU · 쿠팡 PO 차감 타임라인 & 재고 곡선")
    if st.session_state.get(SKU_KEY) not in names:
        st.session_state[SKU_KEY] = names[0]
    sku = st.selectbox("품목 선택:", names, key=SKU_KEY, format_func=disp)
    it = next(i for i in items if i.name == sku)
    h = hashlib.md5(sku.encode()).hexdigest()[:6]
    trig_mode, trig_value = ctx["trig_mode"], ctx["trig_value"]
    with st.expander("이 품목만 가정 바꿔보기", expanded=False):
        c1, c2, c3, c4, c5, c6 = st.columns(6)
        with c1:
            if trig_mode == "days":
                p_trig = st.number_input("PO 트리거 (VF 잔여일)", 1, 60, int(trig_value), key=f"tg_{h}")
            else:
                p_trig = st.number_input("PO 트리거 (VF 잔여 수량)", 0, 100000, int(trig_value), step=10, key=f"tg_{h}")
        with c2:
            p_mult = st.selectbox("쿠팡 PO 배수", [1, 2, 3], index=[1, 2, 3].index(ctx["po_mult"]), key=f"mu_{h}",
                                  format_func=lambda x: "전량" if it.moq_all else f"{x}배수 ({it.moq * x:,.0f}개)")
        with c3:
            p_adu = st.number_input("일일 출고량", 0.0, 1e6, float(round(it.adu, 2)), step=1.0, key=f"adu_{h}")
        with c4:
            p_safe = st.number_input("안전재고 (0=결품 기준)", 0, 10_000_000, int(it.safety), step=100, key=f"sf_{h}")
        with c5:
            p_lt = st.number_input("리드타임 (일)", 0, 120, int(it.lt), key=f"lt_{h}")
        with c6:
            p_tr = st.number_input("평택→VF 이동일", 0, 14, int(ctx["transfer_days"]), key=f"tr_{h}") if not it.is_milkrun else 0
        st.caption(f"L/T 근거: {it.lt_src} · 출고평균 {it.adu_days}일 기준"
                   + (f" · {it.plan_until:%m/%d}까지는 시트 입력 예정 출고 사용" if it.plan_until else ""))

    sim = simulate(it, base, p_adu, trig_mode, p_trig, p_mult, p_tr, log=True)
    ev = evaluate(it, sim, base, p_adu, p_safe, p_lt, ctx["target_days"], ctx["over_days"])
    with box():
        st.markdown(f"**{badge(ev)}** · {ev['status']}")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("평택 재고", f"{it.main:,.0f}개", help=f"VF {it.vf:,.0f}개" if not it.is_milkrun else None)
        m2.metric("공장발주 데드라인", f"{ev['deadline']:%m/%d} (D-{(ev['deadline'] - base).days})" if ev["deadline"] else "-")
        m3.metric("평택 결품 예상일", fmt_md(base, sim["stockout"]))
        m4.metric("권장 발주량", f"{ev['rec_qty']:,}개" if p_adu > 0 else "-")

        days = [base + timedelta(days=i) for i in range(CHART_DAYS)]
        fig = go.Figure()
        fig.add_trace(go.Scatter(x=days, y=sim["main"][:CHART_DAYS], mode="lines", name="평택 본창고",
                                 line=dict(color=C["main"], width=3), fill="tozeroy", fillcolor="rgba(31,78,121,0.08)"))
        if not it.is_milkrun:
            fig.add_trace(go.Scatter(x=days, y=sim["vf"][:CHART_DAYS], mode="lines", name="VF 잔여",
                                     line=dict(color=C["vf"], width=2, dash="dash")))
        arr = [(d, q) for d, q, _ in it.inbound if base <= d < days[-1]]
        if arr:
            fig.add_trace(go.Scatter(x=[d for d, _ in arr], y=[sim["main"][(d - base).days] for d, _ in arr],
                                     mode="markers", name="공장 입고 (발주완료)", text=[f"+{q:,.0f}개" for _, q in arr],
                                     hovertemplate="%{x|%m/%d} 입고 %{text}",
                                     marker=dict(symbol="triangle-up", size=13, color=C["inb"])))
        plan_arr = [x for x in it.inbound_detail if not x["ordered"] and base <= x["arrival"] < days[-1]]
        if plan_arr:
            fig.add_trace(go.Scatter(x=[x["arrival"] for x in plan_arr],
                                     y=[sim["main"][(x["arrival"] - base).days] for x in plan_arr],
                                     mode="markers", name="입고 계획 (미발주·미반영)",
                                     marker=dict(symbol="triangle-up-open", size=13, color="#888")))
        if p_safe > 0:
            fig.add_hline(y=p_safe, line_dash="dashdot", line_color=C["safe"], annotation_text=f"안전재고 {p_safe:,}")
        if ev["deadline"] and base <= ev["deadline"] < days[-1]:
            fig.add_vline(x=ev["deadline"].isoformat(), line_dash="dot", line_color=C["loss"])
        fig.update_layout(hovermode="x unified", yaxis_title="수량 (개)")
        wide(st.plotly_chart, style_fig(fig, height=360, title=f"향후 {CHART_DAYS}일 재고 흐름 (리드타임 {p_lt}일)"))

    with st.expander("📅 일자별 이벤트 로그 / 입고 스케줄"):
        if sim["events"]:
            wide(st.dataframe, pd.DataFrame(sim["events"], columns=["일자", "내용", "평택 잔여", "VF 잔여"]).round(0),
                 hide_index=True)
        else:
            st.write("기간 내 이벤트가 없습니다.")
        if it.inbound_detail:
            st.write("**공장 입고 스케줄** (발주일이 기준일 당일 또는 이전이면 발주완료로 반영)")
            wide(st.dataframe, pd.DataFrame([{
                "품목군": x["group"], "발주일": x["order"], "입고일": x["arrival"], "수량": int(x["qty"]),
                "날짜": "추정" if x["est"] else "확정",
                "상태": "✅ 발주완료 (반영)" if x["ordered"] else "🕓 미발주 계획 (미반영)"} for x in it.inbound_detail]),
                hide_index=True)


# ─────────────────────────────── 홈 ───────────────────────────────
def _tg_card(name, a, c, p, tgt, total=False) -> str:
    """상품군 하나의 목표 카드 HTML. a=실적, c=확정, p=예측(원), tgt=목표(원)."""
    sec_ = a + c
    exp = sec_ + p
    ws = lambda v: won_s(v) if abs(v) >= 0.5 else "0원"
    if tgt:
        r_sec, r_exp = sec_ / tgt, exp / tgt
        cls, tag = (("ok", "달성") if r_sec >= 1 else ("ok", "달성 예상") if r_exp >= 1
                    else ("mid", "근접") if r_exp >= 0.9 else ("low", "미달 예상"))
        gap = tgt - exp
        foot = (f"목표 <b>{won_s(tgt)}</b> · 예상 {ws(exp)}<br>"
                + f"예상 {r_exp:.0%} · " + (f"{won_s(gap)} 부족" if gap > 0 else f"+{won_s(-gap)} 초과"))
        rate = f"<small>{r_sec:.0%}</small>"
    else:
        cls, tag, rate = "none", "목표 없음", ""
        foot = f"예상 {ws(exp)}<br>목표 미입력"
    scale = max(tgt or 0, exp, 1) * 1.04
    w = lambda v: f"{max(v, 0) / scale * 100:.2f}%"
    bar = (f"<span class='a' style='left:0;width:{w(a)}'></span>"
           f"<span class='c' style='left:{w(a)};width:{w(c)}'></span>"
           f"<span class='p' style='left:{w(sec_)};width:{w(p)}'></span>"
           + (f"<i style='left:{w(tgt)}'></i>" if tgt else ""))
    return (f"<div class='tg-card {cls}{' total' if total else ''}'>"
            f"<div class='tg-name' title='{html.escape(name)}'>{html.escape(name)}</div>"
            f"<div class='tg-top'><span class='tg-val'>{ws(sec_)}{rate}</span><span class='tg-tag'>{tag}</span></div>"
            f"<div class='tg-bar'>{bar}</div><div class='tg-sub'>{foot}</div></div>")


def target_cards(fcs, month, ctx):
    """상품군별 목표 · 달성액(확보 = 실적+확정) · 달성률 카드. 맨 앞은 전체."""
    vat, tg = ctx["vat_incl"], ctx["targets"].get(month, {})
    parts = lambda fs: tuple(month_tot(fs, month, vat, k) for k in ("실적", "확정", "예측"))
    groups = gsort({f["group"] for f in fcs} | {g for g, v in tg.items() if g != "전체" and v})
    cards = [_tg_card("전체", *parts(fcs), total_target(ctx["targets"], month), total=True)]
    for g in groups:
        fs = [f for f in fcs if f["group"] == g]
        a, c, p = parts(fs)
        if a + c + p > 0 or tg.get(g):
            cards.append(_tg_card(g, a, c, p, tg.get(g)))
    sec(f"🎯 {month[1]}월 상품군별 목표 달성", "큰 숫자 = 달성액(실적+확정)과 목표 대비 % · 검은 선 = 목표")
    st.markdown("<div class='tg-grid'>" + "".join(cards) + "</div>"
                "<div class='tg-legend'><b style='background:#1f4e79'></b>실적<b style='background:#2a9d8f'></b>확정"
                "<b style='background:#9ecae1'></b>예측<b style='background:#222;width:2px'></b> 목표</div>",
                unsafe_allow_html=True)
    if not tg:
        st.caption("목표가 없습니다. '🛠️ 데이터 설정' 탭에서 입력하거나 엑셀 '목표' 시트에 넣어 두세요.")


def render_home(ctx):
    base, fcs, vat, inv = ctx["base"], ctx["fcs"], ctx["vat_incl"], ctx["inv_df"]
    cur = (base.year, base.month)
    k = 1.0 if vat else 1 / 1.1
    if ctx["stale_days"] >= 2:
        st.warning(f"엑셀 재고 기준일이 {base:%m/%d}로 오늘보다 {ctx['stale_days']}일 전입니다. "
                   "최신 재고·PO가 반영된 파일인지 확인하세요.")
    for msg in ctx["home_alerts"]:
        st.info(msg)

    r_act, r_conf, r_pred = (month_tot(fcs, cur, vat, kk) for kk in ("실적", "확정", "예측"))
    r_all = r_act + r_conf + r_pred
    r_dem = month_tot(fcs, cur, vat, demand=True)
    tgt = total_target(ctx["targets"], cur)
    r_ly = month_tot(fcs, (cur[0] - 1, cur[1]), vat, "실적")
    risk = sum(e.get("risk", 0) * e["price"] * vk(e, vat) for f in fcs for e in f["events"] if e["kind"] == "확정")
    n_now = int((inv["_tier"] <= 1).sum())
    n_soon = int(inv["_tier"].isin([2, 3]).sum())

    exp_sub = (f"목표 {won_s(tgt)} 대비 {r_all / tgt:.0%}" if tgt
               else f"전년 동월 {won_s(r_ly)} 대비 {(r_all / r_ly - 1) * 100:+.0f}%" if r_ly else "목표 미입력")
    kpis = [
        (f"{cur[1]}월 예상 매출", won_s(r_all) if fcs else "-", exp_sub,
         "good" if tgt and r_all >= tgt else "bad" if tgt and r_all < tgt * 0.9 else ""),
        ("확보 매출 (실적+확정)", won_s(r_act + r_conf) if fcs else "-",
         f"실적 {won_s(r_act)} · 확정 {won_s(r_conf)}", ""),
        ("지금 공장 발주", f"{n_now}개 SKU", f"14일 안에 {n_soon}개 더" if n_soon else "14일 안 추가 없음", "bad" if n_now else ""),
        ("재고부족 손실 (이번 달)", won_s(r_dem - r_all) if fcs and r_dem - r_all >= 0.5 else "0원",
         f"확정 PO 중 재고 없음 {won_s(risk)}" if risk else "확정 PO는 모두 재고 있음", "bad" if risk else ""),
    ]
    st.markdown("<div class='kpi-grid'>" + "".join(
        f"<div class='kpi'><div class='l'>{l_}</div><div class='v'>{v_}</div><div class='s {c_}'>{s_}</div></div>"
        for l_, v_, s_, c_ in kpis) + "</div>", unsafe_allow_html=True)
    st.write("")
    target_cards(fcs, cur, ctx)

    st.write("")
    esc = html.escape
    dot = {0: "#e76f51", 1: "#e76f51", 1.5: "#f4a261", 2: "#f4a261", 2.5: "#f4a261", 3: "#e9b949"}
    # ── 1) 공장 발주
    todo = inv[inv["_tier"].isin([0, 1, 2, 3])].copy()
    # 주방용품(PO 맞춤) '발주 필요'는 7일 긴급과 따로 묶음
    todo["_grp"] = [2.5 if (t_ == 2 and str(sd).startswith("🟠 발주 필요")) else t_ for t_, sd in zip(todo["_tier"], todo["상세"])]
    heads = {0: "결품 불가피 · 오늘 발주해도 입고 전 부족", 1: "오늘 발주 (결품 기준)", 2: "긴급 (7일 안)",
             2.5: "발주 필요 · PO 맞춤 생산 (평택 결품 14일 안)",
             3: "준비 (결품 14일 안 · 또는 안전재고 권장일 임박)"}
    f_rows = []
    for t_, sub in todo.groupby("_grp", sort=True):
        f_rows.append(f"<div class='hl-date' style='color:{dot[t_]};opacity:1'>{heads[t_]} · {len(sub)}개</div>")
        for _, r in sub.iterrows():
            d, rd = r["발주 데드라인"], r["권장 발주일"]
            ok_d, ok_r = (d is not None and not pd.isna(d)), (rd is not None and not pd.isna(rd))
            when = ("지금" if t_ == 0 or (ok_d and d <= base) else f"{d:%m/%d} (D-{(d - base).days})" if ok_d else "결품 없음")
            qty = f"{r['권장 발주량']:,.0f}개" if pd.notna(r["권장 발주량"]) else "-"
            hint = (f" · 안전재고 기준 권장 {'지남' if rd <= base else f'{rd:%m/%d}'}"
                    if ok_r and (not ok_d or rd < d) and t_ != 0 else "")
            f_rows.append(f"<div class='hl-row'><span class='hl-dot' style='background:{dot[t_]}'></span>"
                          f"<div class='hl-main'><div class='hl-name'>{esc(disp(r['품명']))}</div>"
                          f"<div class='hl-sub'>{esc(r['상품군'])}{hint}</div></div>"
                          f"<div class='hl-r'>{qty}<small>{when}</small></div></div>")
    n_red, n_or, n_ye = int((todo["_tier"] <= 1).sum()), int((todo["_tier"] == 2).sum()), int((todo["_tier"] == 3).sum())
    f_label = ("🏭 **공장 발주** · " + " ".join(x for x in (f"🔴 {n_red}" if n_red else "", f"🟠 {n_or}" if n_or else "",
                                                       f"🟡 {n_ye}" if n_ye else "") if x)) if len(todo) else "🏭 **공장 발주** · 없음"

    # ── 2) 입고 · 납품 점검
    c_rows = []
    for _, r in inv[inv["_tier"] == 1.5].iterrows():
        c_rows.append(("#f4a261", disp(r["품명"]), "입고 전 결품", r["상세"].replace("🟠 ", "").replace("입고 전 결품 ", "")))
    for f in fcs:
        es = [e for e in f["events"] if e["kind"] == "확정" and e.get("risk", 0) > 1e-9]
        if es:
            amt = sum(e["risk"] * e["price"] * vk(e, vat) for e in es)
            c_rows.append(("#e76f51", disp(f["name"]), "확정 PO 재고 없음",
                           f"{es[0]['date']:%m/%d}부터 {sum(e['risk'] for e in es):,.0f}개 모자람 ({won_s(amt)})"))
    for _, r in inv[inv["_tier"] == 4.5].iterrows():
        c_rows.append(("#8e6bbf", disp(r["품명"]), "과재고", r["상세"].replace("🟣 과재고 · ", "")))
    c_label = f"🚚 **입고 · 재고 점검** · {len(c_rows)}건" if c_rows else "🚚 **입고 · 재고 점검** · 없음"

    # ── 3) 쿠팡 PO 일정
    late = [f for f in fcs if f["overdue"]]
    ev7 = {}
    for f in fcs:
        if f.get("manual"):
            continue
        for e in f["events"]:
            if base < e["date"] <= base + timedelta(days=7) and e["kind"] != "실적":
                key_ = (e["date"], f["name"], e["kind"])
                ev7[key_] = ev7.get(key_, 0.0) + ev_rev(e, vat)
    ev7 = {k_: v_ for k_, v_ in ev7.items() if v_ > 0}          # 재고가 없어 0원인 예측 PO는 숨김
    p_rows = []
    if late:
        p_rows.append("<div class='hl-date'>⏰ 지연 (예상일이 지났는데 PO 없음)</div>")
        p_rows += [f"<div class='hl-row'><span class='hl-dot' style='background:#e76f51'></span><div class='hl-main'>"
                   f"<div class='hl-name'>{esc(disp(f['name']))}</div></div>"
                   f"<div class='hl-r'>{f['next']:%m/%d}<small>예상일</small></div></div>" for f in late]
    wd = "월화수목금토일"
    for d_ in sorted({k_[0] for k_ in ev7}):
        day = sorted(((n_, kd, v_) for (dd, n_, kd), v_ in ev7.items() if dd == d_), key=lambda x: -x[2])
        p_rows.append(f"<div class='hl-date'>{d_:%m/%d} ({wd[d_.weekday()]}) · {won_s(sum(x[2] for x in day))}</div>")
        p_rows += [f"<div class='hl-row'><span class='hl-dot' style='background:{C['conf'] if kd == '확정' else C['pred']}'></span>"
                   f"<div class='hl-main'><div class='hl-name'>{esc(disp(n_))}</div></div>"
                   f"<div class='hl-r'>{won_s(v_)}<small>{kd}</small></div></div>" for n_, kd, v_ in day]
    p_label = ("🛒 **쿠팡 PO 일정** · " + (f"⏰ 지연 {len(late)} · " if late else "")
               + f"7일 {len(ev7)}건 {won_s(sum(ev7.values()))}" if (late or ev7) else "🛒 **쿠팡 PO 일정** · 없음")

    # 제목에 요약이 보이고, 클릭하면 펼쳐짐
    a, b, cc = st.columns(3)
    with a:
        with st.expander(f_label, expanded=False):
            if f_rows:
                st.caption("급한 순 · 오른쪽 = 권장 발주량 / 결품 기준 데드라인")
                st.markdown("<div class='hl'>" + "".join(f_rows) + "</div>", unsafe_allow_html=True)
            else:
                st.success("14일 안에 발주할 품목이 없습니다.")
    with b:
        with st.expander(c_label, expanded=False):
            if c_rows:
                st.caption("신규 발주가 아니라 입고·출고 일정 조정이나 재고 정리가 필요한 것")
                st.markdown("<div class='hl'>" + "".join(
                    f"<div class='hl-row'><span class='hl-dot' style='background:{c_}'></span><div class='hl-main'>"
                    f"<div class='hl-name'>{esc(n_)}</div><div class='hl-sub'><b>{esc(t_)}</b> · {esc(d_)}</div></div></div>"
                    for c_, n_, t_, d_ in c_rows) + "</div>", unsafe_allow_html=True)
            else:
                st.success("점검할 항목이 없습니다.")
    with cc:
        with st.expander(p_label, expanded=False):
            if p_rows:
                st.caption("지연 PO + 앞으로 7일 (날짜별 합계)")
                st.markdown("<div class='hl'>" + "".join(p_rows) + "</div>", unsafe_allow_html=True)
            else:
                st.write("예정된 PO가 없습니다.")

    if fcs:
        st.write("")
        month_heatmap(fcs, cur, ctx)


# 월 매출표에서 클릭하면 브랜드별로 펼쳐 볼 상품군
BRAND_SPLIT_GROUPS = ["강아지 기저귀"]


def brand_of(name: str) -> str:
    """품명 맨 앞 브랜드 (코멧/탐사/홈플래닛...). 없으면 '기타'."""
    t = re.sub(r"^Box_", "", str(name).strip())
    first = t.split()[0] if t.split() else ""
    return first if first in BRANDS else "기타"


def month_heatmap(fcs, cur, ctx, n=12):
    """상품군 × 최근 12개월 매출표. 칸 색이 진할수록 그 행 안에서 매출이 큰 달 (시즌 패턴 확인용).
    브랜드가 2개 이상인 상품군은 클릭하면 브랜드별(코멧/탐사 등) 행이 펼쳐진다."""
    vat = ctx["vat_incl"]
    months = [add_months(cur[0], cur[1], i) for i in range(-(n - 1), 1)]
    mt = lambda fs: [month_tot(fs, mm, vat) for mm in months]
    groups = [g for g in gsort(f["group"] for f in fcs)]
    data = {g: [f for f in fcs if f["group"] == g] for g in groups}
    data = {g: fs for g, fs in data.items() if any(mt(fs))}
    if not data:
        return
    ly_m = (cur[0] - 1, cur[1])

    def cells(name, vals, ly_v, cls=""):
        mx = max(vals) or 1
        out = [f"<div title='{html.escape(name)}'>{html.escape(name)}</div>"]
        for k_, v in enumerate(vals):
            a_ = 0.06 + 0.6 * (v / mx) if v else 0
            fg = "#fff" if v / mx > 0.62 else "inherit"
            cur_ = " class='cur'" if k_ == len(vals) - 1 else ""
            txt = won_s(v) if v >= 0.5 else "<span class='hm-z'>-</span>"
            out.append(f"<div{cur_} style='background:rgba(31,78,121,{a_:.2f});color:{fg}'>{txt}</div>")
        out.append(f"<div class='hm-y'>{(vals[-1] / ly_v - 1) * 100:+.0f}%</div>" if ly_v else "<div class='hm-y'>-</div>")
        ytd = sum(v for mm, v in zip(months, vals) if mm[0] == cur[0])      # 올해 1월 ~ 이번 달(예상 포함)
        out.append(f"<div class='hm-ytd'>{won_s(ytd) if ytd >= 0.5 else '-'}</div>")
        return f"<div class='hm-r {cls}'>{''.join(out)}</div>", "".join(out)

    head = ["<div></div>"] + [
        f"<div class='{'cur' if k_ == len(months) - 1 else ''}'>{mm[1]}월"
        + ("<br><small>(예상)</small>" if k_ == len(months) - 1 else (f"<br><small>{mm[0] % 100}년</small>" if mm[1] == 1 or k_ == 0 else ""))
        + "</div>" for k_, mm in enumerate(months)] + ["<div>전년비</div>", f"<div class='hm-ytd'>{cur[0] % 100}년 누적<br><small>1~{cur[1]}월</small></div>"]
    rows = [f"<div class='hm-r hm-h'>{''.join(head)}</div>"]
    for g, fs in data.items():
        row_html, inner = cells(g, mt(fs), month_tot(fs, ly_m, vat, "실적"))
        brands = gsort_brands({brand_of(f["name"]) for f in fs if not f.get("manual")})
        if g in BRAND_SPLIT_GROUPS and len(brands) >= 2:
            subs = []
            for b in brands:
                bf = [f for f in fs if not f.get("manual") and brand_of(f["name"]) == b]
                v = mt(bf)
                if any(v):
                    subs.append(cells(f"{b} ({len(bf)})", v, month_tot(bf, ly_m, vat, "실적"), "hm-sub")[0])
            rows.append(f"<details><summary class='hm-r'>{inner}</summary>{''.join(subs)}</details>")
        else:
            rows.append(row_html)
    total = [sum(x) for x in zip(*(mt(fs) for fs in data.values()))]
    rows.append(cells("합계", total, sum(month_tot(fs, ly_m, vat, "실적") for fs in data.values()), "hm-tot")[0])
    sec(f"📅 상품군별 월 매출 (최근 {n}개월)",
        "▸ 강아지 기저귀는 클릭하면 브랜드별(코멧/탐사)로 펼쳐집니다 · 색이 진할수록 그 행 안에서 매출이 큰 달 · 이번 달은 실적+확정+예측 · 맨 오른쪽 = 올해 1월부터 누적")
    st.markdown(f"<div class='hm-wrap'><div class='hm hm-in'>{''.join(rows)}</div></div>",
                unsafe_allow_html=True)


def gsort_brands(bs) -> list:
    order = {b: i for i, b in enumerate(BRANDS)}
    return sorted(bs, key=lambda b: (b == "기타", order.get(b, 99), b))


# ─────────────────────────────── 매입 · 마진 ───────────────────────────────
def render_purchase_tab(ctx):
    base, fcs, items, pur, ucost = ctx["base"], ctx["fcs"], ctx["items"], ctx["purchases"], ctx["unit_cost"]
    vat = ctx["vat_incl"]
    fcost, fstock = fifo_costing(fcs, pur, items)        # 선입선출 원가·재고금액
    if not pur:
        st.info("엑셀에 '매입' 시트가 없어요. 공장에서 평택으로 들어온 내역을 [입고일 | 품명 | 수량 | 매입단가 또는 매입금액]으로 "
                "'매입' 시트에 적어 올리면, 여기서 매출과 비교해요. 템플릿은 '🛠️ 데이터 설정' 탭에 있어요.")
        return
    cur = (base.year, base.month)
    months = sorted({mkey(r["date"]) for r in pur} | {mkey(e["date"]) for f in fcs for e in f["events"]} | {cur})
    months = [m for m in months if m <= cur]
    c1, c2 = st.columns([1, 3])
    with c1:
        sel = st.selectbox("📅 월", months, index=len(months) - 1, format_func=mlabel, key="buy_month")
    with c2:
        ex_ = ", ".join(sorted(TAX_EXEMPT_GROUPS))
        st.caption(("사이드바 **VAT 포함** 기준 · 엑셀에 적힌 금액 그대로예요. " if vat else
                    f"사이드바 **VAT 제외** 기준 · 매출·매입 모두 ÷1.1 (비과세 {ex_}은 그대로). ")
                   + "매출원가 = 선입선출 (먼저 들어온 매입분부터 팔린 걸로 계산) · 평택 재고 금액 = 남은 최근 입고분 기준.")

    def sales_rows(fs, month):
        """month 매출(공급가)과 매출원가. 원가를 모르는 품목 매출은 따로. 예측 PO는 빼고 실적+확정만."""
        rev = cogs = unknown = qty = 0.0
        for f in fs:
            it_name = f["item"].name if f["item"] is not None else None
            c = ucost.get(it_name)
            for e in f["events"]:
                if mkey(e["date"]) != month or e["kind"] == "예측":
                    continue
                v = ev_rev(e, vat)
                rev += v
                if f.get("manual"):
                    if e.get("cost") is not None:           # 기타매출 시트에 같은 줄 매입금액이 있으면 그걸 원가로 (VAT 포함 → 공급가)
                        cogs += e["cost"] * vk(e, vat)
                    else:
                        unknown += v
                elif c is not None:
                    cogs += e["deliv"] * fcost.get(id(e), c)
                    qty += e["deliv"]
                else:
                    unknown += v
        return rev, cogs, unknown, qty

    stock_val = lambda its: sum(fstock.get(i.name, 0.0) for i in its)      # 평택 재고만 · 선입선출(최근 입고분부터 남음)
    item_grp = ctx["item_group"]

    # ── KPI
    p_m = [r for r in pur if mkey(r["date"]) == sel]
    buy = sum(r["amount"] for r in p_m)
    rev, cogs, unknown, _ = sales_rows(fcs, sel)
    known = rev - unknown
    gp = known - cogs
    sv = stock_val(items)
    tag = " (실적+확정)" if sel == cur else ""
    kpis = [
        (f"{sel[1]}월 매입액", won_s(buy) if buy else "0", f"{len(p_m)}건" + (f" · {sum(r['qty'] for r in p_m):,.0f}개 입고" if any(r['qty'] for r in p_m) else ""), ""),
        (f"{sel[1]}월 매출액{tag}", won_s(rev) if rev else "0",
         f"매입 대비 {rev / buy:.1f}배" if buy else "이 달 매입 없음", ""),
        ("매출총이익 (원가 아는 품목)", won_s(gp) if known else "-",
         f"마진율 {gp / known:.0%} · 원가 미확인 매출 {won_s(unknown)}" if known else "매입 단가가 있는 품목의 매출이 없어요",
         "good" if known and gp > 0 else ("bad" if known else "")),
        ("평택 재고 금액", won_s(sv) if sv else "-", "선입선출 · 남은 최근 입고분 단가 기준 · 돈이 묶여 있는 규모", ""),
    ]
    st.markdown("<div class='kpi-grid'>" + "".join(
        f"<div class='kpi'><div class='l'>{l_}</div><div class='v'>{v_}</div><div class='s {c_}'>{s_}</div></div>"
        for l_, v_, s_, c_ in kpis) + "</div>", unsafe_allow_html=True)

    # ── 월별 추이
    st.write("")
    sec("📈 월별 매입 vs 매출", "막대 = 매입액·매출액, 선 = 매출총이익 (원가 아는 품목 기준)")
    cm = [m for m in months][-12:]
    labels = [mtick(*m) for m in cm]
    b_s = [sum(r["amount"] for r in pur if mkey(r["date"]) == m) for m in cm]
    sr = [sales_rows(fcs, m) for m in cm]
    fig = go.Figure()
    fig.add_trace(go.Bar(x=labels, y=b_s, name="매입액", marker_color="#8e6bbf", hovertemplate="매입 %{y:,.0f}원<extra></extra>"))
    fig.add_trace(go.Bar(x=labels, y=[x[0] for x in sr], name="매출액", marker_color=C["act"], hovertemplate="매출 %{y:,.0f}원<extra></extra>"))
    fig.add_trace(go.Scatter(x=labels, y=[x[0] - x[2] - x[1] for x in sr], name="매출총이익", mode="lines+markers",
                             line=dict(color=C["conf"], width=3), hovertemplate="이익 %{y:,.0f}원<extra></extra>"))
    fig.update_layout(barmode="group", hovermode="x unified")
    wide(st.plotly_chart, style_fig(fig, height=340))

    # ── 상품군별
    prev = add_months(sel[0], sel[1], -1)
    sec(f"📦 상품군별 {sel[1]}월 매입 · 매출 · 마진",
        f"매출액 = 실적 + 확정 PO (예측 제외) · 전월 = {prev[1]}월 같은 기준 · 전월비 = 마진율 차이 (%p)")
    p_prev = [r for r in pur if mkey(r["date"]) == prev]

    def _mr(fs_, m_):
        rv_, cg_, un_, _ = sales_rows(fs_, m_)
        kn_ = rv_ - un_
        return ((kn_ - cg_) / kn_ * 100) if kn_ else None, kn_, cg_

    def _dp(a_, b_):
        if a_ is None or b_ is None:
            return "-"
        d_ = round(a_ - b_, 1)
        return "0.0%p" if d_ == 0 else f"{d_:+.1f}%p"
    rows = []
    for g in gsort({r["group"] for r in pur} | {f["group"] for f in fcs}):
        fs = [f for f in fcs if f["group"] == g]
        pg = [r for r in p_m if r["group"] == g]
        rv, cg, un, _ = sales_rows(fs, sel)
        kn = rv - un
        its = [i for i in items if item_grp.get(i.name) == g]
        if not (rv or pg or stock_val(its)):
            continue
        mr_ = ((kn - cg) / kn * 100) if kn else None
        pmr, pkn, pcg = _mr(fs, prev)
        rows.append({"상품군": g, "매입수량": sum(r["qty"] for r in pg) or None, "매입액": sum(r["amount"] for r in pg),
                     "매출액": rv, "매출원가": cg if kn else None, "매출총이익": (kn - cg) if kn else None,
                     "마진율": round(mr_, 1) if mr_ is not None else None,
                     "전월 마진율": round(pmr, 1) if pmr is not None else None, "전월비": _dp(mr_, pmr),
                     "원가 미확인 매출": un or None,
                     "평택 재고 금액": stock_val(its) or None, "_kn": kn, "_pkn": pkn, "_pcg": pcg})
    if rows:
        def _sum(k):
            v = sum(r_[k] or 0 for r_ in rows)
            return v or None
        tk, tc = _sum("_kn") or 0, _sum("매출원가") or 0
        ptk, ptc = _sum("_pkn") or 0, _sum("_pcg") or 0
        tmr = ((tk - tc) / tk * 100) if tk else None
        tpm = ((ptk - ptc) / ptk * 100) if ptk else None
        rows.append({"상품군": "합계", "매입수량": None,       # 상품군마다 단위(BOX·개)가 달라 수량은 합산 안 함
                     "매입액": _sum("매입액") or 0, "매출액": _sum("매출액") or 0,
                     "매출원가": tc or None, "매출총이익": (tk - tc) if tk else None,
                     "마진율": round(tmr, 1) if tmr is not None else None,
                     "전월 마진율": round(tpm, 1) if tpm is not None else None, "전월비": _dp(tmr, tpm),
                     "원가 미확인 매출": _sum("원가 미확인 매출"), "평택 재고 금액": _sum("평택 재고 금액"), "_kn": tk})
        for r_ in rows:
            for k_ in ("_kn", "_pkn", "_pcg"):
                r_.pop(k_, None)
        wide(st.dataframe, pd.DataFrame(rows), hide_index=True, total_row=True,
             column_config={**{c_: num_col(c_) for c_ in ("매입수량", "매입액", "매출액", "매출원가", "매출총이익",
                                                          "원가 미확인 매출", "평택 재고 금액")},
                            "마진율": pct_col("마진율", 100, "%.1f%%"), "전월 마진율": pct_col("전월 마진율", 100, "%.1f%%")})

    # ── 품목별
    st.write("")
    sec("🔍 품목별 단가 · 마진", ("쿠팡 단가 = 최근 PO 단가 (VAT 포함)" if vat else "쿠팡 단가 = 최근 PO 단가 ÷ 1.1 (비과세 품목은 그대로)")
        + " · 개당 마진 = 쿠팡 단가 − 평균 매입단가")
    po_price = {}
    for f in fcs:
        if f["item"] is not None and f["price"]:
            po_price[f["item"].name] = f["price"] * vk(f, vat)
    irows = []
    for it in items:
        rs = [r for r in pur if r["item"] == it.name]
        if not rs and it.name not in po_price:
            continue
        c, pp = ucost.get(it.name), po_price.get(it.name)
        fs = [f for f in fcs if f["item"] is not None and f["item"].name == it.name]
        rv, cg, un, q = sales_rows(fs, sel)
        sold = sum(e["deliv"] for f in fs for e in f["events"] if mkey(e["date"]) == sel)
        irows.append({"상품군": item_grp.get(it.name, "기타"), "품명": it.name,
                      "평균 매입단가": c, "쿠팡 단가": pp,
                      "개당 마진": (pp - c) if (c is not None and pp) else None,
                      "마진율": round((pp - c) / pp * 100) if (c is not None and pp) else None,
                      f"{sel[1]}월 판매수량": sold or None,
                      f"{sel[1]}월 매입수량": sum(r["qty"] for r in rs if mkey(r["date"]) == sel) or None,
                      "평택 재고": it.main, "평택 재고 금액": it.main * c if c is not None else None,
                      "최근 입고": max(r["date"] for r in rs) if rs else None})
    if irows:
        idf = pd.DataFrame(irows)
        ccfg = {c_: num_col(c_) for c_ in ("평균 매입단가", "쿠팡 단가", "개당 마진", f"{sel[1]}월 판매수량",
                                            f"{sel[1]}월 매입수량", "평택 재고", "평택 재고 금액")}
        ccfg["평균 매입단가"] = _Fmt("num", "평균 매입단가(원)")
        ccfg["쿠팡 단가"] = _Fmt("num", "쿠팡 단가(원)")
        ccfg["개당 마진"] = _Fmt("num", "개당 마진(원)")
        ccfg.update({"마진율": pct_col("마진율", 100), "최근 입고": date_col("최근 입고")})

        def hdr(g, sub):
            v = pd.to_numeric(sub["평택 재고 금액"], errors="coerce").sum()
            no_cost = int(sub["평균 매입단가"].isna().sum())
            return (f"**{g}** · {len(sub)}개" + (f" · 평택 재고 금액 {won_s(v)}" if v else "")
                    + (f" · 매입단가 없음 {no_cost}개" if no_cost else ""))
        grouped_tables(idf, "상품군", "품명", "buy_tbl", "_buy_pick", ccfg, gsort(idf["상품군"]), hdr, "buy_grouped")


    with st.expander(f"📜 매입 내역 ({len(pur)}건)"):
        wide(st.dataframe, pd.DataFrame([{"입고일": r["date"], "품명(매입)": r["name"], "연결 품목": disp(r["item"]) if r["item"] else ("(기타매출 직접 입력)" if r.get("manual") else "❌ 연결 안 됨"),
                                         "상품군": r["group"], "수량": r["qty"], "매입단가": r["unit"], "매입금액": r["amount"],
                                         } for r in sorted(pur, key=lambda x: x["date"], reverse=True)]),
             hide_index=True, column_config={"입고일": date_col("입고일"), "수량": num_col("수량"),
                                             "매입단가": _Fmt("num", "매입단가(원)"), "매입금액": num_col("매입금액")})


# ─────────────────────────────── 공장 발주 시뮬레이터 ───────────────────────────────
def scenario_metrics(fs, base, vat, month, first_arrival=None, until=None):
    """until: 이 날짜 전까지만 집계 (다음 발주분이 들어올 수 있는 날까지 = 이번 발주의 책임 구간)"""
    k = 1.0 if vat else 1 / 1.1
    fut = [e for f in fs for e in f["events"] if e["date"] > base and (until is None or e["date"] < until)]
    lost = lambda es: sum((e["demand"] - e["deliv"]) * e["price"] * vk(e, vat) for e in es)
    return dict(
        loss_pre=lost([e for e in fut if first_arrival and e["date"] < first_arrival]),
        rev=sum(ev_rev(e, vat) for e in fut),
        rev_m=sum(ev_rev(e, vat) for e in fut if mkey(e["date"]) == month),
        loss=sum((e["demand"] - e["deliv"]) * e["price"] * vk(e, vat) for e in fut),
        risk=sum(e.get("risk", 0) * e["price"] * vk(e, vat) for e in fut if e["kind"] == "확정"))


def _sim_card(nm, lst, it, sim0, sim1, ev0, ev1, m0, m1, has_po, base, cur, warn, w_end) -> str:
    esc = html.escape
    n0, n1 = sum(sim0["out"][:w_end]), sum(sim1["out"][:w_end])
    runs1 = _runs(sim1["out"][:w_end])
    md = lambda i: (base + timedelta(days=i)).strftime("%m/%d")
    rec, rec_m = m1["rev"] - m0["rev"], m1["rev_m"] - m0["rev_m"]
    risk_fix, left, pre = m0["risk"] - m1["risk"], m1["loss"], m1["loss_pre"]
    arr_i = (min(a for a, _, _ in lst) - base).days
    pre_runs = [(a_, min(b_, arr_i - 1)) for a_, b_ in runs1 if a_ < arr_i]
    post_runs = [(max(a_, arr_i), b_) for a_, b_ in runs1 if b_ >= arr_i]
    post_n = sum(b_ - a_ + 1 for a_, b_ in post_runs)
    cls = "good" if (post_n == 0 and left - pre < 0.5) else ("part" if n1 < n0 or rec >= 0.5 else "bad")
    qty = ", ".join(f"{q:,.0f}개 · {a:%m/%d} 입고" for a, q, _ in sorted(lst))
    span = lambda rs: f"{md(rs[0][0])}~{md(rs[0][1])}" + (f" 외 {len(rs) - 1}회" if len(rs) > 1 else "")
    rows = [("결품 일수", f"{n0}일 → <b>{n1}일</b>", "pos" if n1 < n0 else ("" if n1 == 0 else "neg"))]
    if pre_runs:
        rows.append(("입고 전 결품 (발주로 못 막음)", span(pre_runs), ""))
    rows += [("입고 후 결품", "없음" if not post_runs else f"{span(post_runs)} ({post_n}일)", "pos" if not post_runs else "neg"),
            ("다음 발주 데드라인", f"{ev1['deadline']:%m/%d}" if ev1["deadline"] else "당분간 없음", "")]
    if has_po:
        rows.append(("회복 매출", f"+{won_s(rec)}" if rec >= 0.5 else "0", "pos" if rec >= 0.5 else ""))
        if rec_m >= 0.5:
            rows.append((f"{cur[1]}월 매출 증가", f"+{won_s(rec_m)}", "pos"))
        if risk_fix >= 0.5:
            rows.append(("확정 PO 납품 위험 해소", f"+{won_s(risk_fix)}", "pos"))
        rows.append(("그래도 남는 손실", (won_s(left) + (f" <small>(입고 전 {won_s(pre)})</small>" if pre >= 0.5 else ""))
                     if left >= 0.5 else "없음", "neg" if left - pre >= 0.5 else ("" if left >= 0.5 else "pos")))
    else:
        rows.append(("매출 변화", "쿠팡PO 매칭 없음", ""))
    body = "".join(f"<div class='sim-row'><span class='k'>{k_}</span><span class='v {c_}'>{v_}</span></div>" for k_, v_, c_ in rows)
    qty += f" · {md(w_end)} 전까지 기준" if w_end < len(sim0["out"]) else ""
    return (f"<div class='sim-card {cls}'><div class='sim-h'>{esc(disp(nm))}</div><div class='sim-q'>{esc(qty)}</div>"
            f"<div class='sim-st'><span class='b'>{esc(badge(ev0))}</span><span class='ar'>→</span><span class='b'>{esc(badge(ev1))}</span></div>"
            f"{body}" + "".join(f"<div class='sim-warn'>{esc(w)}</div>" for w in warn) + "</div>")


def import_template(rows) -> bytes:
    """'수입원가' 시트 템플릿. rows = [(품명, 통화, FOB, 운임, 공급가)]"""
    import io
    df = pd.DataFrame([{"품명": n, "통화": c, "FOB 단가": f, "개당 운임(원)": fr, "공급가": p} for n, c, f, fr, p in rows],
                      columns=["품명", "통화", "FOB 단가", "개당 운임(원)", "공급가"])
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="수입원가", index=False)
        ws = xw.sheets["수입원가"]
        for col, w in zip("ABCDEFG", (46, 8, 11, 14, 10, 4, 70)):
            ws.column_dimensions[col].width = w
        notes = ["상품당 한 줄. 한 번 등록해 두고 공장 단가·운임이 바뀔 때만 고치세요.",
                 "통화: USD 또는 CNY (달러/위안이라고 적어도 됨)",
                 "FOB 단가: 개당 외화 단가 (예: 2.92)",
                 "개당 운임(원): 운임·통관·트럭 등 도착지 비용 ÷ 수량 (예: 121)",
                 "공급가: 쿠팡 공급가. 비워 두면 쿠팡PO 탭의 최근 단가를 씁니다.",
                 "품명은 쿠팡PO 탭 품명과 같게 적으면 자동 연결됩니다."]
        for i, t in enumerate(notes):
            ws.cell(row=2 + i, column=7, value=t)
    return buf.getvalue()


def _fx_key():
    try:
        k = st.secrets.get("KOREAEXIM_KEY", "")
    except Exception:
        k = ""
    return str(k or "").strip()


def render_fx_tab(ctx):
    base = ctx["base"]
    imp = [r for p in ctx["wb"].get("imports", []) for r in p["rows"]]
    sec("💱 환율 · 수입 마진", "공장 단가(FOB)는 달러·위안 그대로 두고 환율만 바꿔서 원가·마진을 다시 계산합니다. "
        "환율은 한국수출입은행 고시 매매기준율(매일 오전 11시쯤 고시) · 공급가와 원가 모두 VAT 없이 비교합니다.")
    if not imp:
        st.info("엑셀에 '수입원가' 시트를 만들어 [품명 | 통화 | FOB 단가 | 개당 운임(원) | 공급가]를 상품당 한 줄씩 적으면 "
                "여기서 환율별 마진을 볼 수 있어요. 아래 템플릿에 기저귀·모니터필름 품명을 미리 넣어 뒀어요.")
        names = [i.name for i in ctx["items"] if ctx["item_group"].get(i.name) in ("강아지 기저귀", "모니터보호필름")]
        st.download_button("⬇️ 수입원가 시트 템플릿 (.xlsx)",
                           import_template([(n, "USD" if "실속형" in n and "남아용 50매 중형" in n else "",
                                             2.92 if "실속형" in n and "남아용 50매 중형" in n else None,
                                             121 if "실속형" in n and "남아용 50매 중형" in n else None, None)
                                            for n in names] or [("품명", "USD", 2.92, 121, 5070)]),
                           file_name="수입원가_템플릿.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        return

    # ── 공급가: 시트 값 우선, 없으면 쿠팡 PO 최근 단가
    po_last = {}
    for r in sorted(ctx["po_recs"], key=lambda r: r["date"]):
        if r.get("price"):
            po_last[r["name"]] = (r["price"], r["date"])
    pm = auto_match([r["name"] for r in imp], list(po_last), exclusive=False) if po_last else {}
    rows = []
    for r in imp:
        po_nm = (pm.get(r["name"]) or (None,))[0]
        price, src = r["price"], "시트"
        if not price and po_nm:
            price, src = po_last[po_nm][0], f"쿠팡 PO {po_last[po_nm][1]:%m/%d}"
        rows.append(dict(r, price=price, src=src if price else "공급가 없음", po=po_nm))
    curs = [c for c in ("USD", "CNY") if any(r["cur"] == c for r in rows)]

    # ── 환율 불러오기
    key = _fx_key()
    if not key:
        key = st.session_state.get("fx_key_tmp", "")
        with st.expander("🔑 수출입은행 인증키 설정 (처음 한 번)", expanded=not key):
            st.markdown("1. 한국수출입은행 '환율 Open API' 페이지에서 인증키를 무료로 발급받으세요.\n"
                        "2. Streamlit 앱 관리 화면 → ⋮ → **Settings → Secrets**에 아래 한 줄을 넣고 저장하면 팀 전체에 적용돼요.\n"
                        "```\nKOREAEXIM_KEY = \"발급받은키\"\n```\n"
                        "급하면 아래 칸에 넣어서 지금 화면에서만 써 볼 수도 있어요.")
            k_ = st.text_input("인증키 (이 화면에서만 사용)", value=key, type="password", key="fx_key_input")
            if k_ != key:
                st.session_state["fx_key_tmp"] = k_.strip()
                key = k_.strip()
    hist, errs, fx_src = load_fx(key)
    for e in errs:
        st.warning(f"환율 조회: {e}")
    if fx_src:
        st.caption(f"환율 출처: {fx_src}")
    if key and hist.empty and not errs:
        st.warning("받아 온 환율이 없어요. 잠시 뒤 새로고침해 보세요.")

    # ── KPI: 최신 환율
    latest = {c: (float(hist[c].dropna().iloc[-1]) if c in hist and hist[c].notna().any() else None) for c in ("USD", "CNY")}
    kp = []
    for c in curs:
        s_ = hist[c].dropna() if c in hist else pd.Series(dtype=float)
        if len(s_):
            m1 = s_[s_.index <= s_.index[-1] - pd.Timedelta(days=30)]
            ch = (s_.iloc[-1] - m1.iloc[-1]) if len(m1) else None
            _asof = hist["asof"].iloc[-1] if "asof" in hist else s_.index[-1]
            kp.append((f"{FX_LABEL[c]} ({_asof:%m/%d} 고시)", f"{s_.iloc[-1]:,.2f}",
                       (f"1개월 전보다 {ch:+,.2f}" if ch is not None else "") + f" · 1년 {s_.min():,.0f}~{s_.max():,.0f}",
                       "bad" if ch and ch > 0 else ("good" if ch and ch < 0 else "")))
        else:
            kp.append((FX_LABEL[c], "-", "인증키를 넣으면 고시 환율이 나와요", ""))
    if kp:
        st.markdown("<div class='kpi-grid'>" + "".join(
            f"<div class='kpi'><div class='l'>{l_}</div><div class='v'>{v_}</div><div class='s {c_}'>{s_}</div></div>"
            for l_, v_, s_, c_ in kp) + "</div>", unsafe_allow_html=True)

    # ── 환율 넣어 보기
    st.write("")
    sec("🧮 환율을 넣어 보면", "기본값은 최신 고시 환율. 숫자를 바꾸면 아래 표가 바로 다시 계산돼요.")
    rate = {}
    cols_ = st.columns(len(curs) + 1)
    for i, c in enumerate(curs):
        with cols_[i]:
            rate[c] = st.number_input(FX_LABEL[c], min_value=1.0, value=round(latest[c] or FX_DEFAULT[c], 2),
                                      step=10.0 if c == "USD" else 1.0, format="%.2f", key=f"fx_rate_{c}")

    def calc(r, rt):
        cost = r["fob"] * rt + r["freight"]
        if not r["price"]:
            return cost, None, None
        return cost, r["price"] - cost, (r["price"] - cost) / r["price"] * 100

    tbl = []
    for r in rows:
        cost, mg, mr = calc(r, rate[r["cur"]])
        be = (r["price"] - r["freight"]) / r["fob"] if r["price"] else None
        tbl.append({"품명": disp(r["name"]), "통화": r["cur"], "FOB 단가": r["fob"], "개당 운임": r["freight"],
                    "원가": cost, "공급가": r["price"], "개당 마진": mg, "마진율": mr,
                    "손익분기 환율": be, "지금보다 여유": (be - rate[r["cur"]]) if be else None, "공급가 기준": r["src"]})
    df = pd.DataFrame(tbl).sort_values(["통화", "마진율"], na_position="last")
    wide(st.dataframe, df, hide_index=True,
         column_config={"FOB 단가": st.column_config.NumberColumn("FOB 단가", format="%.2f"),
                        "개당 운임": num_col("개당 운임"), "원가": num_col("원가"), "공급가": num_col("공급가"),
                        "개당 마진": num_col("개당 마진"),
                        "마진율": st.column_config.NumberColumn("마진율", format="%.1f%%"),
                        "손익분기 환율": st.column_config.NumberColumn("손익분기 환율", format="%.0f",
                                                                    help="이 환율을 넘으면 개당 마진이 0 아래로 내려가요"),
                        "지금보다 여유": st.column_config.NumberColumn("지금보다 여유", format="%+.0f",
                                                                    help="손익분기 환율 − 위 입력 환율. 작을수록 환율 상승에 약해요")})
    if any(not r["price"] for r in rows):
        st.caption("공급가 없음: 시트에 공급가가 비어 있고 쿠팡 PO에서도 같은 품명을 못 찾은 품목이에요.")

    # ── 환율 구간별 마진율
    st.write("")
    sec("📊 환율 구간별 마진율", "칸 = 그 환율일 때 마진율. 빨강 = 적자, 주황 = 5% 미만.")
    for c in curs:
        step = 50 if c == "USD" else 5
        mid = round(rate[c] / step) * step
        grid = [mid + step * k for k in range(-3, 4)]
        g_rows = []
        for r in [r for r in rows if r["cur"] == c and r["price"]]:
            g_rows.append({"품명": disp(r["name"]), **{f"{g:,.0f}": calc(r, g)[2] for g in grid}})
        if not g_rows:
            continue
        gdf = pd.DataFrame(g_rows)

        def _bg(v):
            if v is None or pd.isna(v):
                return ""
            return ("background-color: #f8d7d3; color: #9c2a1c" if v < 0 else
                    "background-color: #fde8cf; color: #8a4b08" if v < 5 else "")
        sty = gdf.style.format({k: "{:.1f}%" for k in gdf.columns if k != "품명"})
        sty = sty.map(_bg, subset=[k for k in gdf.columns if k != "품명"]) if hasattr(sty, "map") else \
            sty.applymap(_bg, subset=[k for k in gdf.columns if k != "품명"])
        st.markdown(f"**{FX_LABEL[c]}**")
        wide(st.dataframe, sty, hide_index=True)

    # ── 최근 1년 추이
    st.write("")
    sec("📈 최근 1년 환율과 마진율 추이", "등록한 FOB 단가로 그날 고시 환율에 샀다고 가정한 마진율이에요 (실제 송금 환율·우대율과는 조금 달라요).")
    if hist.empty:
        st.caption("인증키를 넣으면 최근 1년 고시 환율로 그래프가 그려져요.")
        return
    opts = [r["name"] for r in rows if r["price"] and r["cur"] in hist]
    pick = st.multiselect("볼 상품", opts, default=opts[:8], format_func=disp, key="fx_pick")
    from plotly.subplots import make_subplots
    fig = make_subplots(rows=2, cols=1, shared_xaxes=True, row_heights=[0.62, 0.38], vertical_spacing=0.06,
                        specs=[[{}], [{"secondary_y": True}]])
    for i, nm in enumerate(pick):
        r = next(x for x in rows if x["name"] == nm)
        s_ = hist[r["cur"]]
        mr = (r["price"] - (r["fob"] * s_ + r["freight"])) / r["price"] * 100
        fig.add_trace(go.Scatter(x=s_.index, y=mr, name=disp(nm), mode="lines",
                                 line=dict(width=1.8, color=GROUP_COLORS[i % len(GROUP_COLORS)]),
                                 customdata=s_.values,
                                 hovertemplate=f"{html.escape(disp(nm))}<br>%{{x|%Y-%m-%d}} · 환율 %{{customdata:,.2f}}<br>"
                                               "마진율 %{y:.1f}%<extra></extra>"), row=1, col=1)
    fig.add_hline(y=0, line=dict(color=C["loss"], width=1, dash="dot"), row=1, col=1)
    for c, sec_y, colr in (("USD", False, C["act"]), ("CNY", True, C["rec"])):
        if c in hist and c in curs:
            fig.add_trace(go.Scatter(x=hist.index, y=hist[c], name=FX_LABEL[c], mode="lines",
                                     line=dict(width=1.6, color=colr),
                                     hovertemplate=f"{FX_LABEL[c]} %{{y:,.2f}}<extra></extra>"),
                          row=2, col=1, secondary_y=sec_y)
    fig.update_yaxes(title_text="마진율 (%)", ticksuffix="%", row=1, col=1)
    fig.update_yaxes(title_text="원/달러", row=2, col=1, secondary_y=False)
    fig.update_yaxes(title_text="원/위안", row=2, col=1, secondary_y=True, showgrid=False)
    wide(st.plotly_chart, style_fig(fig, height=560))

    # ── 1년 중 환율별 요약
    s_rows = []
    for r in [r for r in rows if r["price"] and r["cur"] in hist]:
        s_ = hist[r["cur"]].dropna()
        pts = {"최저 환율일": s_.min(), "1년 평균": s_.mean(), "최고 환율일": s_.max(), "최신 고시": s_.iloc[-1]}
        s_rows.append({"품명": disp(r["name"]), "통화": r["cur"], **{k: calc(r, v)[2] for k, v in pts.items()}})
    if s_rows:
        st.markdown("**최근 1년 환율별 마진율**")
        wide(st.dataframe, pd.DataFrame(s_rows), hide_index=True,
             column_config={k: st.column_config.NumberColumn(k, format="%.1f%%")
                            for k in ("최저 환율일", "1년 평균", "최고 환율일", "최신 고시")})


def render_simulator(ctx):
    base, items, inv = ctx["base"], ctx["items"], ctx["inv_df"]
    byname = {i.name: i for i in items}
    by_disp = {disp(n): n for n in byname}
    vat, cfg = ctx["vat_incl"], ctx["po_cfg"]
    cur = (base.year, base.month)
    esc = html.escape
    sec("🏭 공장 발주 시뮬레이터", "발주 수량과 입고일을 넣어 보면, 결품이 해소되는지와 매출이 얼마나 살아나는지 바로 비교합니다.")

    # ── ① 입력
    need = inv[inv["_tier"].isin([0, 1, 2, 3])]
    with box():
        left, right = st.columns([3, 2])
        with left:
            st.markdown("**① 발주 입력**")
            def _q(r):
                for v in (r["권장 발주량"], byname[r["품명"]].moq):
                    try:
                        if v and not pd.isna(v) and float(v) > 0:
                            return int(v)
                    except (TypeError, ValueError):
                        pass
                return 0
            seed = [{"품목": disp(r["품명"]), "수량": _q(r), "발주일": base, "입고일": None}
                    for _, r in need.head(5).iterrows()]
            if not seed:
                seed = [{"품목": disp(items[0].name), "수량": int(items[0].moq), "발주일": base, "입고일": None}]
            edited = st.data_editor(
                pd.DataFrame(seed), num_rows="dynamic", hide_index=True, key=f"sim_{ctx['sig']}_{base}",
                column_config={
                    "품목": st.column_config.SelectboxColumn("품목", options=sorted(by_disp), required=True, width="medium"),
                    "수량": st.column_config.NumberColumn("수량(개)", min_value=0, step=1, format="%d"),
                    "발주일": st.column_config.DateColumn("발주일", format="MM/DD"),
                    "입고일": st.column_config.DateColumn("입고일", format="MM/DD", help="비우면 발주일 + 리드타임으로 계산")})
            st.caption("처음에는 지금 발주가 필요한 품목과 권장 발주량이 채워져 있어요. 행 추가·삭제·수정 가능 · 입고일을 비우면 리드타임으로 자동 계산")
        with right:
            st.markdown("**참고: 지금 발주가 필요한 품목**")
            if len(need):
                ref = []
                for _, r in need.iterrows():
                    it = byname[r["품명"]]
                    q = f"{r['권장 발주량']:,.0f}개" if pd.notna(r["권장 발주량"]) else "-"
                    ref.append(f"<div class='ref-row'><span class='n'>{esc(r['상태'][:1])} {esc(disp(r['품명']))}</span>"
                               f"<span class='m'>권장 {q} · {('공급 시 수령' if it.policy == 'supply' else f'L/T {it.lt}일')} · MOQ {('전량' if it.moq_all else f'{it.moq:,.0f}')}</span></div>")
                st.markdown("<div class='hl' style='max-height:260px'>" + "".join(ref) + "</div>", unsafe_allow_html=True)
            else:
                st.caption("14일 안에 발주가 필요한 품목이 없어요.")

    orders, warns = {}, {}
    for _, r in edited.iterrows():
        nm, q = by_disp.get(r.get("품목")), to_num(r.get("수량"))
        if not nm or not q or q <= 0:
            continue
        it = byname[nm]
        od = as_date(r.get("발주일")) or base
        ar = as_date(r.get("입고일")) or od + timedelta(days=it.lt)
        if ar < base:
            st.warning(f"{disp(nm)}: 입고일이 기준일보다 앞이라 제외했어요.")
            continue
        if ar < od + timedelta(days=it.lt):
            warns.setdefault(nm, []).append(f"입고일 {ar:%m/%d}이 리드타임({it.lt}일) 기준 가장 빠른 날({od + timedelta(days=it.lt):%m/%d})보다 빨라요")
        if not it.moq_all and it.moq > 0 and q % it.moq:
            warns.setdefault(nm, []).append(f"수량이 MOQ {it.moq:,.0f}개의 배수가 아니에요")
        orders.setdefault(nm, []).append((ar, q, od))
    if not orders:
        st.info("품목과 수량을 입력하면 결과가 나와요.")
        return

    res, detail, cards = [], {}, []
    tot = dict(rec=0.0, rec_m=0.0, risk=0.0, left=0.0, qty=0.0, pre=0.0, n0=0, n1=0)
    for nm, lst in orders.items():
        it = byname[nm]
        it2 = dataclasses.replace(it, inbound=sorted(it.inbound + [(a, q, False) for a, q, _ in lst]))
        sim0, ev0 = ctx["calc"][nm]
        sim1 = simulate(it2, base, it.adu, ctx["trig_mode"], ctx["trig_value"], ctx["po_mult"], ctx["transfer_days"])
        ev1 = evaluate(it2, sim1, base, it.adu, it.safety, it.lt, ctx["target_days"], ctx["over_days"])
        f0 = [f for f in ctx["fcs"] if f["item"] is not None and f["item"].name == nm]
        f1 = [forecast_po(f["name"], ctx["po_by_name"][f["name"]], base, ctx["horizon_end"], it2, cfg) for f in f0]
        first_arr = min(a for a, _, _ in lst)
        # 비교 구간: 다음 발주분이 들어올 수 있는 날(다음 데드라인 + 리드타임) 전까지. 그 뒤 결품은 '다음 발주를 안 해서' 생기는 것
        w_end = len(sim0["out"])
        if ev1["deadline"]:
            w_end = min(w_end, max((ev1["deadline"] - base).days + it.lt, (max(a for a, _, _ in lst) - base).days + 1))
        until = base + timedelta(days=w_end)
        m0 = scenario_metrics(f0, base, vat, cur, first_arr, until)
        m1 = scenario_metrics(f1, base, vat, cur, first_arr, until)
        cards.append(_sim_card(nm, lst, it, sim0, sim1, ev0, ev1, m0, m1, bool(f0), base, cur, warns.get(nm, []), w_end))
        tot["rec"] += m1["rev"] - m0["rev"]
        tot["rec_m"] += m1["rev_m"] - m0["rev_m"]
        tot["risk"] += m0["risk"] - m1["risk"]
        tot["left"] += m1["loss"]
        tot["pre"] += m1["loss_pre"]
        tot["n0"] += sum(sim0["out"][:w_end])
        tot["n1"] += sum(sim1["out"][:w_end])
        tot["qty"] += sum(q for _, q, _ in lst)
        so = lambda sm: (base + timedelta(days=sm["stockout"])) if sm["stockout"] is not None else None
        res.append({"품목": disp(nm), "추가 입고": ", ".join(f"{a:%m/%d} {q:,.0f}개" for a, q, _ in sorted(lst)),
                    "상태 (전)": badge(ev0), "상태 (후)": badge(ev1), "평택 결품일 (전)": so(sim0), "평택 결품일 (후)": so(sim1),
                    "다음 발주 데드라인": ev1["deadline"], "회복 매출": m1["rev"] - m0["rev"],
                    f"{cur[1]}월 매출 증가": m1["rev_m"] - m0["rev_m"], "확정 PO 위험 해소": m0["risk"] - m1["risk"],
                    "남는 손실": m1["loss"]})
        detail[nm] = (it, sim0, sim1, f0, f1)

    # ── ② 요약
    st.write("")
    st.markdown("**② 결과 요약**")
    if not cfg["cap"]:
        st.info("사이드바 '재고 제약 반영'이 꺼져 있으면 매출 변화가 0으로 나와요. 켜고 보세요.")
    kpis = [("발주 합계", f"{tot['qty']:,.0f}개", f"{len(orders)}개 품목", ""),
            ("회복 매출", f"+{won_s(tot['rec'])}" if tot["rec"] >= 0.5 else "0", "이 발주로 납품 가능해지는 쿠팡 PO", "good" if tot["rec"] >= 0.5 else ""),
            ("결품 일수 합계", f"{tot['n0']:,}일 → {tot['n1']:,}일", "품목별 결품인 날을 더한 값",
             "good" if tot["n1"] < tot["n0"] else ""),
            ("그래도 남는 손실", won_s(tot["left"]) if tot["left"] >= 0.5 else "없음",
             (f"그중 {won_s(tot['pre'])}은 입고 전이라 이 발주로는 못 막는 부분" if tot["pre"] >= 0.5 else "수량을 늘려 보세요")
             if tot["left"] >= 0.5 else "이 발주로 재고 부족 손실이 모두 해소돼요",
             "bad" if tot["left"] - tot["pre"] >= 0.5 else ("" if tot["left"] >= 0.5 else "good"))]
    st.markdown("<div class='kpi-grid'>" + "".join(
        f"<div class='kpi'><div class='l'>{l_}</div><div class='v'>{v_}</div><div class='s {c_}'>{s_}</div></div>"
        for l_, v_, s_, c_ in kpis) + "</div>", unsafe_allow_html=True)

    # ── ③ 품목별
    st.write("")
    st.markdown("**③ 품목별 결과** · 왼쪽 색: 🟢 입고 후 결품 없음 / 🟡 일부 개선 / 🔴 변화 없음")
    st.caption("비교 구간은 품목마다 '다음 발주분이 들어올 수 있는 날' 전까지예요. 그 뒤 결품은 이번 발주가 아니라 다음 발주에서 막아야 하는 부분이라 빼고 계산해요.")
    st.markdown("<div class='sim-grid'>" + "".join(cards) + "</div>", unsafe_allow_html=True)
    with st.expander("표로 보기"):
        rdf = pd.DataFrame(res)
        ccfg = {c_: num_col(c_) for c_ in ("회복 매출", f"{cur[1]}월 매출 증가", "확정 PO 위험 해소", "남는 손실")}
        ccfg.update({c_: date_col(c_) for c_ in ("평택 결품일 (전)", "평택 결품일 (후)", "다음 발주 데드라인")})
        wide(st.dataframe, rdf, hide_index=True, column_config=ccfg)

    # ── ④ 그래프
    st.write("")
    st.markdown("**④ 그래프로 비교**")
    pick = st.selectbox("품목", list(detail), key="sim_pick", format_func=disp, label_visibility="collapsed")
    it, sim0, sim1, f0, f1 = detail[pick]
    l, r = st.columns(2)
    n = 120
    days = [base + timedelta(days=i) for i in range(n)]
    with l:
        fig = go.Figure()
        fig.add_trace(go.Scatter(x=days, y=sim0["main"][:n], name="발주 전", line=dict(color=C["before"], width=2, dash="dash")))
        fig.add_trace(go.Scatter(x=days, y=sim1["main"][:n], name="발주 후", line=dict(color=C["after"], width=3),
                                 fill="tozeroy", fillcolor="rgba(42,157,143,0.08)"))
        for a, q, _ in orders[pick]:
            if a < days[-1]:
                fig.add_vline(x=a.isoformat(), line_dash="dot", line_color=C["after"])
                fig.add_annotation(x=a.isoformat(), y=1, yref="paper", text=f"+{q:,.0f}", showarrow=False,
                                   font=dict(size=11, color=C["after"]), yanchor="bottom")
        if it.safety > 0:
            fig.add_hline(y=it.safety, line_dash="dashdot", line_color=C["safe"], annotation_text="안전재고")
        fig.update_layout(hovermode="x unified", yaxis_title="평택 재고 (개)")
        wide(st.plotly_chart, style_fig(fig, height=340, title="평택 재고 흐름 (발주 전 vs 후)"))
    with r:
        cm = [add_months(cur[0], cur[1], i) for i in range(FORECAST_MONTHS)]
        labels = [mtick(a_, b_) for a_, b_ in cm]
        fut = lambda fs, mm: sum(ev_rev(e, vat) for f in fs for e in f["events"] if e["date"] > base and mkey(e["date"]) == mm)
        fig = go.Figure()
        if f0:
            fig.add_trace(go.Bar(x=labels, y=[fut(f0, mm) for mm in cm], name="발주 전", marker_color=C["before"], hovertemplate="%{y:,.0f}원"))
            fig.add_trace(go.Bar(x=labels, y=[fut(f1, mm) for mm in cm], name="발주 후", marker_color=C["after"], hovertemplate="%{y:,.0f}원"))
        fig.update_layout(barmode="group", hovermode="x unified")
        wide(st.plotly_chart, style_fig(fig, height=340, title="월별 쿠팡 PO 매출 (발주 전 vs 후)" if f0 else "쿠팡PO 매칭이 없어 매출 비교 불가"))


# ─────────────────────────────── 엑셀 리포트 ───────────────────────────────
def build_report(ctx) -> bytes:
    import io
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    base, fcs, vat = ctx["base"], ctx["fcs"], ctx["vat_incl"]
    k = 1.0 if vat else 1 / 1.1
    cur = (base.year, base.month)
    cm = [add_months(cur[0], cur[1], i) for i in range(-3, FORECAST_MONTHS)]
    mlab = lambda t: f"{t[0]}-{t[1]:02d}"
    inv = ctx["inv_df"].drop(columns=["_tier", "_dpol"])
    out = {}

    r_all = month_tot(fcs, cur, vat)
    tgt = total_target(ctx["targets"], cur)
    out["요약"] = pd.DataFrame([
        ("기준일", f"{base:%Y-%m-%d}"), ("작성일", f"{today_kst():%Y-%m-%d}"), ("금액 기준", "VAT 포함" if vat else "VAT 제외"),
        (f"{cur[1]}월 실적", int(month_tot(fcs, cur, vat, "실적"))), (f"{cur[1]}월 확정", int(month_tot(fcs, cur, vat, "확정"))),
        (f"{cur[1]}월 예측", int(month_tot(fcs, cur, vat, "예측"))), (f"{cur[1]}월 예상 합계", int(r_all)),
        (f"{cur[1]}월 목표", int(tgt) if tgt else "-"), ("목표 대비", f"{r_all / tgt:.0%}" if tgt else "-"),
        ("지금 공장 발주 SKU", int((ctx["inv_df"]["_tier"] <= 1).sum())),
        ("14일 내 발주 SKU", int(ctx["inv_df"]["_tier"].isin([2, 3]).sum())),
    ], columns=["항목", "값"])
    out["공장발주_필요"] = inv[ctx["inv_df"]["_tier"] <= 3]
    out["재고_전체"] = inv
    if fcs:
        rows = []
        for f in fcs:
            row = {"상품군": f["group"], "품명": f["name"], "차기 PO": f["next"]}
            for mm in cm:
                row[mlab(mm)] = int(month_tot([f], mm, vat))
            rows.append(row)
        out["월별매출_SKU"] = pd.DataFrame(rows).sort_values(["상품군", mlab(cur)], ascending=[True, False])
        g = []
        for grp in gsort(f["group"] for f in fcs):
            fs = [f for f in fcs if f["group"] == grp]
            row = {"상품군": grp}
            for mm in cm:
                row[mlab(mm)] = int(month_tot(fs, mm, vat))
                t = ctx["targets"].get(mm, {}).get(grp)
                if t:
                    row[mlab(mm) + " 목표"] = int(t)
            g.append(row)
        out["상품군별"] = pd.DataFrame(g)
        loss = []
        for f in fcs:
            fut = [e for e in f["events"] if e["date"] > base]
            ls = sum((e["demand"] - e["deliv"]) * e["price"] * vk(e, vat) for e in fut)
            rk = sum(e.get("risk", 0) * e["price"] * vk(e, vat) for e in fut)
            if ls > 0 or rk > 0:
                loss.append({"상품군": f["group"], "품명": f["name"], "재고부족 손실": int(ls), "확정 PO 납품 위험": int(rk),
                             "첫 미납일": min((e["date"] for e in fut if e["demand"] - e["deliv"] > 1e-9 or e.get("risk", 0) > 1e-9), default=None)})
        out["재고부족_손실"] = pd.DataFrame(loss).sort_values("재고부족 손실", ascending=False) if loss else pd.DataFrame(columns=["품명"])
        ev_rows = [{"일자": e["date"], "구분": e["kind"], "상품군": f["group"], "품명": f["name"], "PO 수량": int(e["demand"]),
                    "납품(예상)": int(e["deliv"]), "단가": int(e["price"]), "매출": int(ev_rev(e, vat)),
                    "재고 모자람": int(e.get("risk", 0)) or None}
                   for f in fcs for e in f["events"] if e["date"] > base]
        out["PO일정"] = pd.DataFrame(ev_rows).sort_values(["일자", "품명"]) if ev_rows else pd.DataFrame(columns=["일자"])

    buf = io.BytesIO()
    head_fill, head_font = PatternFill("solid", fgColor="1F4E79"), Font(bold=True, color="FFFFFF")
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for name, d in out.items():
            d.to_excel(xw, sheet_name=name, index=False)
            ws = xw.sheets[name]
            ws.freeze_panes = "A2"
            for cell in ws[1]:
                cell.fill, cell.font = head_fill, head_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for j, col in enumerate(d.columns, start=1):
                vals = [str(col)] + [str(v) for v in d[col].head(200).tolist()]
                ws.column_dimensions[get_column_letter(j)].width = min(max(len(v) for v in vals) * 1.3 + 2, 60)
                is_num = pd.api.types.is_numeric_dtype(d[col])
                is_dt = d[col].map(lambda v: isinstance(v, date)).any() if len(d) else False
                for cell in ws.iter_rows(min_row=2, min_col=j, max_col=j):
                    c0 = cell[0]
                    if is_num:
                        c0.number_format = "#,##0"
                    elif is_dt:
                        c0.number_format = "yyyy-mm-dd"
    return buf.getvalue()


def purchase_template(item_names) -> bytes:
    import io
    names = list(item_names)[:3] or ["품명"]
    df = pd.DataFrame([{"날짜": today_kst(), "품명": n, "평택입고(BOX)": 1000, "수량(PLT)": None, "단가": 1000,
                        "매입합계": 1000000, "구분": ""} for n in names])
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="매입", index=False)
        ws = xw.sheets["매입"]
        for col, w in zip("ABCDEFG", (12, 46, 14, 10, 10, 14, 12)):
            ws.column_dimensions[col].width = w
        ws.cell(row=len(names) + 3, column=1,
                value="입고될 때마다 한 줄씩. 금액은 면세(VAT 없음) 기준. 단가와 매입합계 중 하나만 적어도 됩니다. "
                      "같은 품목 단가가 달라도 수량 기준 평균으로 계산합니다. 품명은 재고시트 품명과 같게 적으면 자동 연결됩니다.")
    return buf.getvalue()


def manual_template() -> bytes:
    import io
    df = pd.DataFrame([{"날짜": today_kst(), "상품군": EXTRA_TARGET_GROUPS[0], "매입금액": 800000, "매출금액": 1000000,
                        "메모": "예시 행 (지우고 쓰세요)"}])
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="기타매출", index=False)
        ws = xw.sheets["기타매출"]
        for col, w in zip("ABCDE", (14, 18, 14, 14, 24)):
            ws.column_dimensions[col].width = w
        ws["A2"].number_format = "yyyy-mm-dd"
        ws["C2"].number_format = ws["D2"].number_format = "#,##0"
    return buf.getvalue()


def target_template(groups, months) -> bytes:
    import io
    df = pd.DataFrame({"상품군": ["전체"] + list(groups), **{f"{y}-{m:02d}": [None] * (len(groups) + 1) for y, m in months}})
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="목표", index=False)
        ws = xw.sheets["목표"]
        ws.column_dimensions["A"].width = 18
        ws.cell(row=len(groups) + 4, column=1, value="단위: 만원. '전체'를 비우면 상품군 합계를 전체 목표로 씁니다.")
    return buf.getvalue()


# ─────────────────────────────── 데이터 점검 ───────────────────────────────
def build_notes(ctx):
    base, items, sheets, wb = ctx["base"], ctx["items"], ctx["sheets"], ctx["wb"]
    po_recs, po_names, mapping = ctx["po_recs"], ctx["po_names"], ctx["mapping"]
    notes = []
    _pw = [f"{disp(it.name)} {x['qty']:,.0f}" for it in ctx["items"] for x in it.inbound_detail if "평택 입고 대기" in str(x.get("group"))]
    if _pw:
        notes.append(f"🚢 입항일이 지났지만 월 시트에 남아 있는 입고 = 항구 대기 중으로 보고 오늘 평택 입고로 계산 ({PORT_WAIT_MAX_DAYS}일 넘게 지난 칸은 제외): "
                     + ", ".join(_pw) + " · 평택에 실제로 들어오면 월 시트에서 그 입고 칸을 지워 주세요.")
    if wb.get("ignored"):
        notes.append("읽지 않고 넘어간 시트: " + ", ".join(wb["ignored"]))
    for p in wb.get("imports", []):
        notes.append(f"[{p['name']}] 수입원가 {len(p['rows'])}개 상품 인식"
                     + (f", 통화나 FOB 단가가 비어 빠진 상품 {len(p['bad'])}개: {', '.join(p['bad'][:8])}" if p["bad"] else ""))
    for p in wb.get("purchases", []):
        notes.append(f"[{p['name']}] 매입 {len(p['rows'])}행 인식" + (f", 날짜·수량·금액을 못 읽은 행 {p['bad']}개 제외" if p["bad"] else ""))
        for m_ in p.get("mismatch", []):
            notes.append(f"⚠️ [{p['name']}] 매입합계가 수량 × 단가와 달라서 수량 × 단가로 계산했어요 → {m_}. 엑셀 값을 확인해 주세요.")
        fut = [r for r in p["rows"] if r["date"] >= base]
        if fut:
            notes.append(f"[{p['name']}] 기준일({base:%m/%d}) 당일·이후 날짜 {len(fut)}행은 아직 평택 재고 숫자에 안 들어간 "
                         "입고 확정 수량으로 봅니다 "
                         f"({min(r['date'] for r in fut):%m/%d}~). 매입액·평균단가에 포함됩니다.")
    pc, pdup = ctx.get("pur_conf") or {}, ctx.get("pur_dup") or []
    if pc:
        notes.append("📦 평택입고 확정분을 재고 계산에 추가: " + ", ".join(
            f"{disp(n)} {d:%m/%d} {q:,.0f}" for n, lst in pc.items() for d, q in lst))
    if pdup:
        notes.append("평택입고 확정분 중 월 시트 입고 스케줄과 같은 건은 중복이라 한 번만 반영: " + ", ".join(
            f"{disp(r['item'])} {r['date']:%m/%d} {r['qty']:,.0f}" for r in pdup))
    pm = ctx.get("pmatch") or {}
    if pm:
        un = [k_ for k_, v_ in pm.items() if not v_[0]]
        fz = [f"{k_} → {v_[0]}" for k_, v_ in pm.items() if v_[0] and v_[1] != "일치"]
        if un:
            notes.append(f"재고시트와 연결 안 된 매입 품명 {len(un)}개 (원가 계산에서 빠짐): {', '.join(un)}")
        if fz:
            notes.append(f"매입 품명을 유사 이름으로 연결: {'; '.join(fz)}")
    pol = [f"{g}: {p['note']}" for g, p in GROUP_POLICY.items()]
    notes.append("상품군별 공급 방식 적용 → " + " / ".join(pol))
    empty = [s["name"] for s in sheets if not s.get("has_data", True)]
    if empty:
        notes.append(f"재고·출고가 비어 있는 시트 {', '.join(empty)}는 아직 작성 전으로 보고 건너뛰었습니다. "
                     f"재고는 '{ctx['latest']}' 시트 기준입니다.")
    for s_ in sheets:
        if s_.get("title_mismatch"):
            notes.append(f"[{s_['name']}] 시트 맨 위 제목과 시트 이름의 월이 다릅니다 ({s_['title_mismatch']}). 시트 이름을 따랐습니다.")
    if ctx["overrides"]:
        notes.append(f"입고 일정 {len(ctx['overrides'])}개 컬럼을 화면에서 직접 보정했습니다 (보정한 날짜는 확정으로 계산).")
    not_yet = [(it, x) for it in items for x in it.inbound_detail if not x["ordered"]]
    if not_yet:
        cols_ = {(x["group"], x["order"], x["arrival"]) for _, x in not_yet}
        notes.append(f"발주일이 기준일({base:%m/%d})보다 뒤인 입고 계획 {len(cols_)}개 컬럼(품목 {len({it.name for it, _ in not_yet})}개)은 "
                     "아직 발주 전으로 보고 재고 계산에서 제외했습니다.")
    if any(x["order"] is None and x["arrival"] >= base for it in items for x in it.inbound_detail):
        notes.append("발주일이 적혀 있지 않은 입고 컬럼은 발주 완료로 간주했습니다.")
    est_cnt = sum(1 for it in items for _, _, e in it.inbound if e)
    if est_cnt:
        notes.append(f"입고일이 '11월초/12월 중순' 같은 표현인 {est_cnt}건은 순의 끝날(초=10일, 중순=20일, 말=말일)로 보수적으로 추정했습니다.")
    for sh in sheets:
        if sh["unparsed"]:
            notes.append(f"[{sh['name']}] 날짜를 해석하지 못한 입고 컬럼: {', '.join(sh['unparsed'])}")
    if ctx["excluded"]:
        notes.append(f"최신 시트({ctx['latest']})에 없어 제외한 품목 {len(ctx['excluded'])}개: {', '.join(ctx['excluded'])}")
    planned = [i for i in items if i.plan]
    if planned:
        notes.append(f"기준일 이후 날짜에 이미 입력된 출고 수량({len(planned)}개 품목, ~{max(i.plan_until for i in planned):%m/%d})은 "
                     "쿠팡 PO 예정으로 보고 그대로 사용했습니다.")
    if any(i.moq_all for i in items):
        notes.append("납품 MOQ가 '전량'인 품목은 PO 시 평택 재고 전부를 VF로 보내는 것으로 계산합니다.")
    if any(i.moq_missing for i in items):
        notes.append(f"MOQ가 비어 있는 품목은 임시로 {DEFAULT_MOQ}개로 계산했습니다.")
    for p in wb["po"]:
        ds = [r["date"] for r in p["rows"]]
        if ds:
            notes.append(f"[{p['name']}] 쿠팡 PO {len(ds)}행 인식 ({min(ds):%Y-%m-%d} ~ {max(ds):%Y-%m-%d}), "
                         f"기준일 이후 확정 PO {sum(1 for d in ds if d > base)}행"
                         + (f", 날짜를 못 읽은 행 {p['bad_date']}개 제외" if p["bad_date"] else ""))
    dup = pd.Series([(r["date"], r["name"], r["qty"]) for r in po_recs]).value_counts() if po_recs else pd.Series(dtype=int)
    dup = dup[dup > 1]
    if len(dup):
        notes.append(f"PO 탭에 날짜·품명·수량이 똑같은 행이 {len(dup)}묶음 있습니다(예: {dup.index[0][0]:%m/%d} {dup.index[0][1]}). "
                     "같은 날 PO가 2건이면 정상이고, 중복 입력이면 매출이 이중으로 잡히니 확인하세요.")
    unmatched = [p for p in po_names if p not in mapping]
    if unmatched:
        notes.append(f"재고시트와 매칭되지 않은 PO 품명 {len(unmatched)}개: {', '.join(unmatched)} (PO 실적만으로 예측)")
    no_po = sorted({i.name for i in items} - set(mapping.values()))
    if po_names and no_po:
        notes.append(f"PO 이력이 없는 재고시트 품목 {len(no_po)}개는 매출 예측에서 빠집니다: {', '.join(no_po)}")
    if ctx.get("fuzzy"):
        notes.append(f"이름이 달라 '유사'로 자동 매칭한 PO 품명 {len(ctx['fuzzy'])}개: {', '.join(ctx['fuzzy'])} (위 매칭 표에서 확인)")
    if wb.get("manual"):
        m = wb["manual"]
        notes.append(f"엑셀 '기타매출' 시트에서 {len(m)}행, 매출 합계 {won(sum(x['amount'] for x in m))}"
                     + (f", 매입 합계 {won(sum(x['buy'] or 0 for x in m))}" if any(x.get('buy') for x in m) else "") + "을 읽었습니다 "
                     f"(상품군: {', '.join(sorted({x['group'] for x in m}))}).")
    if wb.get("targets"):
        notes.append(f"엑셀 '목표' 시트에서 {len(wb['targets'])}개월 목표를 읽었습니다.")
    return notes


# ─────────────────────────────── 메인 ───────────────────────────────
# ─────────────────────────────── 접속 권한 · 공용 파일 저장 ───────────────────────────────
# Streamlit 앱 Settings → Secrets 에 아래처럼 넣으면 로그인 화면이 켜집니다. (없으면 예전처럼 누구나 파일 업로드)
#   [access]
#   admin_password = "..."     # 파일 업로드 + 전체 화면 (마스터 PC)
#   staff_password = "..."     # 전체 화면 보기만
#   [[access.partners]]
#   name = "장작 공장"
#   password = "..."
#   groups = ["장작"]          # 이 상품군 재고 수량만 보임 (빼거나 ["전체"]면 전 품목 수량)
#   categories = ["벤플"]      # 재고시트 '구분' (빼면 벤플만, ["전체"]면 밀크런·글로브 포함)
#   [storage]
#   github_token = "github_pat_..."              # 비공개 저장소 하나에만 Contents 읽기/쓰기 권한
#   repo = "jungsikkim-star/inventory-data"      # 반드시 비공개(Private) 저장소
#   path = "latest.xlsx"
def _secret(section):
    try:
        v = st.secrets.get(section)
        return dict(v) if v else {}
    except Exception:
        return {}


LOGIN_CSS = """
<style>
[data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"] {display: none;}
header[data-testid="stHeader"] {background: transparent;}
.stApp {
  background:
    radial-gradient(1200px 520px at 50% -8%, rgba(31,78,121,0.16), transparent 70%),
    radial-gradient(700px 380px at 88% 110%, rgba(42,157,143,0.10), transparent 70%),
    linear-gradient(180deg, #f6f8fc 0%, #ffffff 60%);
}
.block-container {padding-top: 9vh !important; max-width: 1100px;}
.lg-hero {text-align: center; margin-bottom: 22px;}
.lg-logo {width: 60px; height: 60px; margin: 0 auto 18px; border-radius: 18px;
  background: linear-gradient(135deg, #1f4e79 0%, #2f6fa6 100%);
  display: flex; align-items: center; justify-content: center;
  box-shadow: 0 10px 24px rgba(31,78,121,0.28), inset 0 1px 0 rgba(255,255,255,0.25);}
.lg-eyebrow {font-size: 11px; letter-spacing: 0.18em; color: #2a9d8f; font-weight: 700; margin-bottom: 8px;}
.lg-title {font-size: 34px; line-height: 1.15; font-weight: 600; color: #14243a; letter-spacing: 0.06em;}
.lg-title b {font-weight: 900; color: #1f4e79;}
.lg-sub {margin-top: 10px; font-size: 14px; color: #6b7686;}
[data-testid="stForm"] {background: #fff; border: 1px solid #e6eaf1 !important; border-radius: 16px;
  padding: 22px 22px 18px; box-shadow: 0 14px 38px rgba(20,36,58,0.08);}
[data-testid="stForm"] input {height: 46px; font-size: 15px;}
[data-testid="stForm"] button[kind="primaryFormSubmit"], [data-testid="stForm"] button[data-testid="stBaseButton-primaryFormSubmit"] {
  height: 46px; border-radius: 10px; font-weight: 700; font-size: 15px; margin-top: 4px;}
.lg-foot {text-align: center; margin-top: 18px; font-size: 12px; color: #8a93a3; line-height: 1.7;}
.lg-foot span {color: #b0b7c3;}
</style>
"""


def access_cfg() -> dict:
    a = _secret("access")
    parts = []
    for p in a.get("partners", []) or []:
        p = dict(p)
        if p.get("password"):
            gs = [str(g) for g in (p.get("groups") or [])]
            cs = [str(c).strip() for c in (p.get("categories") or ["벤플"])]      # 재고시트 '구분' (기본: 벤플만)
            parts.append(dict(name=str(p.get("name") or "거래처"), password=str(p["password"]),
                              groups=[] if (not gs or "전체" in gs) else gs,      # [] = 전 품목
                              cats=[] if "전체" in cs else cs))
    return dict(admin=str(a.get("admin_password") or ""), staff=str(a.get("staff_password") or ""), partners=parts,
                on=bool(a.get("admin_password") or a.get("staff_password") or parts))


def login_gate(cfg) -> dict | None:
    """로그인 안 됐으면 로그인 화면을 그리고 None. 됐으면 {'role': admin|staff|partner, ...}."""
    import hmac
    import time
    ss = st.session_state
    if ss.get("auth"):
        return ss["auth"]
    st.markdown(LOGIN_CSS, unsafe_allow_html=True)
    c = st.columns([1, 1.05, 1])[1]
    with c:
        lock = ss.get("auth_lock_until", 0) - time.time()
        st.markdown(
            "<div class='lg-hero'>"
            "<div class='lg-logo'><svg viewBox='0 0 24 24' width='30' height='30' fill='none' stroke='#fff' stroke-width='1.8' "
            "stroke-linecap='round' stroke-linejoin='round'><path d='M21 8l-9-5-9 5 9 5 9-5z'/><path d='M3 8v8l9 5 9-5V8'/>"
            "<path d='M12 13v8'/><path d='M7.5 5.5l9 5'/></svg></div>"
            "<div class='lg-title'><b>MP</b> STOCKROOM</div>"
            "<div class='lg-sub'>평택 · VF 재고와 발주 현황</div>"
            "</div>", unsafe_allow_html=True)
        with st.form("login"):
            pw = st.text_input("비밀번호", type="password", placeholder="비밀번호를 입력하세요", label_visibility="collapsed")
            ok = st.form_submit_button("들어가기", type="primary", use_container_width=True)
        st.markdown(f"<div class='lg-foot'>🔒 사내·협력사 전용 · 비밀번호는 담당자에게 문의하세요<br>"
                    f"<span>{today_kst():%Y.%m.%d}</span></div>", unsafe_allow_html=True)
        if lock > 0:
            st.error(f"비밀번호를 여러 번 틀려서 {int(lock) + 1}초 뒤에 다시 시도할 수 있어요.")
            return None
        if ok:
            eq = lambda a, b: bool(a) and hmac.compare_digest(a.encode(), b.encode())
            auth = None
            if eq(cfg["admin"], pw):
                auth = dict(role="admin", name="관리자")
            elif eq(cfg["staff"], pw):
                auth = dict(role="staff", name="직원")
            else:
                p = next((p for p in cfg["partners"] if eq(p["password"], pw)), None)
                if p:
                    auth = dict(role="partner", name=p["name"], groups=p["groups"], cats=p["cats"])
            if auth:
                ss["auth"], ss["auth_fail"] = auth, 0
                st.rerun()
            ss["auth_fail"] = ss.get("auth_fail", 0) + 1
            if ss["auth_fail"] >= 5:
                ss["auth_lock_until"], ss["auth_fail"] = time.time() + 60, 0
            st.error("비밀번호가 맞지 않아요.")
    return None


def _gh(cfg):
    import requests
    h = {"Authorization": f"Bearer {cfg['github_token']}", "X-GitHub-Api-Version": "2022-11-28"}
    base = f"https://api.github.com/repos/{cfg['repo']}"
    return requests, h, base


def storage_cfg() -> dict:
    s = _secret("storage")
    if s.get("github_token") and s.get("repo"):
        return dict(github_token=str(s["github_token"]), repo=str(s["repo"]).strip(),
                    path=str(s.get("path") or "latest.xlsx").strip("/"), branch=str(s.get("branch") or "main"))
    return {}


@st.cache_data(ttl=120, show_spinner=False)
def stored_meta(cfg_key: tuple) -> dict:
    """저장된 파일의 sha·올린 시각·파일명 (2분마다 새로 확인)."""
    cfg = dict(zip(("github_token", "repo", "path", "branch"), cfg_key))
    requests, h, base = _gh(cfg)
    r = requests.get(f"{base}/contents/{cfg['path']}", params={"ref": cfg["branch"]}, headers=h, timeout=20)
    if r.status_code == 404:
        return {}
    r.raise_for_status()
    meta = dict(sha=r.json()["sha"])
    c = requests.get(f"{base}/commits", params={"path": cfg["path"], "per_page": 1, "sha": cfg["branch"]}, headers=h, timeout=20)
    if c.ok and c.json():
        msg = c.json()[0]["commit"]["message"]
        meta["when"] = c.json()[0]["commit"]["committer"]["date"]
        meta["name"] = msg.split("|", 1)[1].strip() if "|" in msg else msg
    return meta


@st.cache_data(max_entries=3, show_spinner="공유된 최신 파일 불러오는 중…")
def stored_bytes(cfg_key: tuple, sha: str) -> bytes:
    cfg = dict(zip(("github_token", "repo", "path", "branch"), cfg_key))
    requests, h, base = _gh(cfg)
    r = requests.get(f"{base}/git/blobs/{sha}", headers={**h, "Accept": "application/vnd.github.raw"}, timeout=60)
    r.raise_for_status()
    return r.content


def store_put(cfg: dict, data: bytes, fname: str) -> None:
    import base64
    requests, h, base = _gh(cfg)
    cur = requests.get(f"{base}/contents/{cfg['path']}", params={"ref": cfg["branch"]}, headers=h, timeout=20)
    body = dict(message=f"업로드 {datetime.now(KST):%Y-%m-%d %H:%M} | {fname}", branch=cfg["branch"],
                content=base64.b64encode(data).decode())
    if cur.status_code == 200:
        body["sha"] = cur.json()["sha"]
    r = requests.put(f"{base}/contents/{cfg['path']}", json=body, headers=h, timeout=120)
    if not r.ok:
        raise RuntimeError(f"GitHub 저장 실패 ({r.status_code}): {r.text[:200]}")
    stored_meta.clear()


def render_partner(ctx, auth, when_txt):
    """거래처 화면: 재고 '수량'만 (groups가 있으면 그 상품군만). 금액·단가·매출은 계산만 하고 화면에 보내지 않음."""
    groups = set(auth.get("groups") or [])
    cats = set(auth.get("cats", ["벤플"]) or [])         # 재고시트 '구분' 필터 (기본 벤플만 · 밀크런·글로브 등 제외)
    base = ctx["base"]
    its = [i for i in ctx["items"] if (not groups or ctx["item_group"].get(i.name) in groups)
           and (not cats or str(i.cat).strip() in cats)]
    order = {g: k for k, g in enumerate(st.session_state.get("_group_order") or [])}
    st.markdown(f"<div class='app-title'><span class='brand'><b>MP</b> STOCKROOM</span>"
                f"<span class='tag'>재고 현황 · {html.escape(auth['name'])}</span></div>", unsafe_allow_html=True)
    st.markdown(f"<div class='kicker'>재고 기준일 {base:%Y-%m-%d}" + (f" · 업데이트 {when_txt}" if when_txt else "")
                + f" · {' · '.join(sorted(groups)) if groups else '전체 품목'}</div>", unsafe_allow_html=True)
    if not its:
        st.info("볼 수 있는 품목이 아직 없어요.")
        return
    its = sorted(its, key=lambda i: (order.get(ctx["item_group"].get(i.name), 99), i.name))
    t_stock, t_out = st.tabs(["📦 재고 현황", "📈 일일 출고"])
    with t_stock:
        _partner_stock(ctx, its)
    with t_out:
        _partner_daily(ctx, its)


def _partner_stock(ctx, its):
    base = ctx["base"]
    nxt = {}                                        # 품목 → 다음 쿠팡 PO (확정 우선 날짜순, 없으면 예측)
    for f in ctx["fcs"]:
        if f.get("item") is None:
            continue
        for e in f["events"]:
            if (e["date"] > base and e["kind"] in ("확정", "예측")) or (e["date"] == base and e["kind"] in ("실적", "확정") and e["demand"] > 0):
                e = dict(e, kind="확정") if e["kind"] == "실적" else e
                cur = nxt.get(f["item"].name)
                if cur is None or e["date"] < cur[0]:
                    nxt[f["item"].name] = (e["date"], e["kind"], e["demand"])
                elif e["date"] == cur[0]:
                    nxt[f["item"].name] = (cur[0], "확정" if "확정" in (cur[1], e["kind"]) else cur[1], cur[2] + e["demand"])
    rows = []
    for it in its:
        sim, ev = ctx["calc"][it.name]
        so = sim["stockout"]
        inb = [x for x in it.inbound_detail if x["ordered"] and x["arrival"] >= base]
        inb_by = {}
        for x in sorted(inb, key=lambda x: x["arrival"]):      # 같은 날 입고는 합쳐서 한 번에
            inb_by[x["arrival"]] = inb_by.get(x["arrival"], 0) + x["qty"]
        tot = it.main + (0 if it.is_milkrun else it.vf)
        cover = tot / it.adu if it.adu > 0 else None
        over = ""
        if ev["tier"] == 4.5 and tot > 0:                # 대시보드 '과재고' 판정과 같은 기준
            over = f"🟣 과재고 ({cover:,.0f}일분)" if cover is not None else "🟣 과재고 (출고 없음)"
        elif ev.get("policy") == "mto" and ev["tier"] == 2:
            over = f"🟠 발주 필요 (평택 결품 {ev['deadline']:%m/%d})"
        rows.append({"상태": over, "상품군": ctx["item_group"].get(it.name, ""), "품목": disp(it.name), "평택 재고": int(it.main),
                     "VF 재고": None if it.is_milkrun else int(it.vf),
                     "다음 PO": (f"{nxt[it.name][0].strftime('%y/%m/%d' if nxt[it.name][0].year != base.year else '%m/%d')}"
                                 f"{'(오늘)' if nxt[it.name][0] == base else ''} {'확정' if nxt[it.name][1] == '확정' else '예상'} "
                                 f"{'' if nxt[it.name][1] == '확정' else '약 '}{nxt[it.name][2]:,.0f}개") if it.name in nxt else "-",
                     "입고 예정": ", ".join(f"{d_:%m/%d} {q_:,.0f}" for d_, q_ in list(inb_by.items())[:4]) or "-",
                     "평택 결품 예정일": (base + timedelta(days=so)) if so is not None else None,
                     "_po": nxt[it.name][0] if it.name in nxt else None,
                     "_st": 0 if over.startswith("🟠") else (1 if over.startswith("🟣") else 2)})
    df = pd.DataFrame(rows)
    tot_main = int(df["평택 재고"].sum())
    soon = df["평택 결품 예정일"].dropna()
    soon = soon[soon <= base + timedelta(days=30)]
    n_over = int(df["상태"].str.contains("과재고").sum())
    st.markdown("<div class='kpi-grid'>" + "".join(
        f"<div class='kpi'><div class='l'>{l_}</div><div class='v'>{v_}</div><div class='s'>{s_}</div></div>"
        for l_, v_, s_ in [("품목 수", f"{len(df)}개", ""), ("평택 재고 합계", f"{tot_main:,}개", "평택 본창고"),
                           ("30일 안에 결품 예정", f"{len(soon)}개 품목", "아래 표의 '평택 결품 예정일' 참고"),
                           ("과재고", f"{n_over}개 품목", "필요한 양보다 재고가 많이 쌓인 품목")]) + "</div>",
        unsafe_allow_html=True)
    st.write("")
    # ── 상품군 필터 · 정렬은 항상 상태순 (발주 필요 → 과재고 → 나머지, 같은 상태 안에서는 상품군 순)
    grps = list(dict.fromkeys(df["상품군"]))
    g_sel = "전체 상품군"
    if len(grps) > 1:
        c1, _ = st.columns([1.3, 3.6])
        with c1:
            g_sel = st.selectbox("상품군", ["전체 상품군"] + grps, key="p_stk_group")
    view = df if g_sel == "전체 상품군" else df[df["상품군"] == g_sel]
    view = view.assign(_so=pd.to_datetime(view["평택 결품 예정일"]).where(view["_st"] == 0)) \
               .sort_values(["_st", "_so"], kind="stable", na_position="last").drop(columns=["_so"])   # 발주 필요는 결품 빠른 순
    view = view.drop(columns=["_po", "_st"]).reset_index(drop=True)
    view["평택 결품 예정일"] = [f"{d:%Y-%m-%d}" if isinstance(d, date) else "-" for d in view["평택 결품 예정일"]]
    wide(st.dataframe, view, hide_index=True,
         column_config={"평택 재고": num_col("평택 재고"), "VF 재고": num_col("VF 재고"),
                                "평택 결품 예정일": st.column_config.TextColumn("평택 결품 예정일")})
    st.caption("다음 PO = 쿠팡에서 받은 확정 PO, 없으면 지난 PO 주기로 계산한 예상 날짜·수량 (예상은 실제와 다를 수 있어요). "
               "평택 결품 예정일 = 지금 재고와 확정된 입고·출고 일정대로 갔을 때 평택 재고가 바닥나는 날 (예상치). "
               "과재고 = 지금 재고가 다음 입고 때까지 + 한 번 발주분 기간보다 훨씬 많은 품목 (N일분 = 지금 재고로 버티는 날 수).")


def _partner_daily(ctx, its):
    """거래처용 일일 출고 (수량만). VF 품목 = VF 출고, 밀크런 품목 = 평택에서 쿠팡으로 나간 수량."""
    import io
    base = ctx["base"]
    # 마지막 날짜 = VF 품목 출고가 입력된 마지막 날 (밀크런은 PO 당일에 미리 입력돼 있어 오늘 칸이 반쯤 빈 채로 보이는 걸 막음)
    vf_its = [it for it in its if not it.is_milkrun] or its
    last = max((d for it in vf_its for d, q in it.sales.items() if d <= base and q), default=None)
    if last is None:
        st.info("출고 기록이 아직 없어요.")
        return
    grps = list(dict.fromkeys(ctx["item_group"].get(it.name, "") for it in its))
    c1, c0, c2 = st.columns([3, 1.6, 1.4])
    with c1:
        per = st.radio("기간", ["최근 7일", "최근 14일", "최근 30일", "이번 달", "지난 달", "직접 선택"], horizontal=True,
                       key="p_out_period", label_visibility="collapsed")
    if len(grps) > 1:
        with c0:
            g_sel = st.selectbox("상품군", ["전체 상품군"] + grps, key="p_out_group", label_visibility="collapsed")
        if g_sel != "전체 상품군":
            its = [it for it in its if ctx["item_group"].get(it.name, "") == g_sel]
    first = min((d for it in its for d, q in it.sales.items() if q), default=last)
    if per == "직접 선택":
        rng = st.date_input("기간 (시작일 ~ 종료일)", value=(max(first, last - timedelta(days=13)), last),
                            min_value=first, max_value=last, key="p_out_range", format="YYYY-MM-DD")
        rng = tuple(rng) if isinstance(rng, (list, tuple)) else (rng,)
        if len(rng) < 2:
            st.caption("달력에서 종료일까지 골라 주세요.")
            return
        start, end = min(rng), max(rng)
    elif per.startswith("최근"):
        n = int(re.findall(r"\d+", per)[0])
        start, end = last - timedelta(days=n - 1), last
    elif per == "이번 달":
        start, end = last.replace(day=1), last
    else:
        end = last.replace(day=1) - timedelta(days=1)
        start = end.replace(day=1)
    days = [start + timedelta(days=k) for k in range((end - start).days + 1)]
    wd = "월화수목금토일"
    col = {d: f"{d:%m/%d}({wd[d.weekday()]})" for d in days}
    rows = []
    for it in its:
        v = {d: it.sales.get(d, 0.0) for d in days}
        tot = sum(v.values())
        rows.append({"상품군": ctx["item_group"].get(it.name, ""), "품목": disp(it.name),
                     "구분": "밀크런" if it.is_milkrun else "VF", "합계": tot, "일평균": round(tot / len(days), 1),
                     **{col[d]: v[d] for d in reversed(days)}})       # 최근 날짜가 왼쪽
    df = pd.DataFrame(rows)
    df = df[df["합계"] > 0].reset_index(drop=True) if st.session_state.get("p_out_hide0", True) else df
    if st.session_state.get("p_out_sort", False):
        df = df.sort_values("합계", ascending=False, kind="stable").reset_index(drop=True)
    with c2:
        toggle("출고 없는 품목 숨기기", True, key="p_out_hide0")
        toggle("출고 많은 순 정렬", False, key="p_out_sort", help="켜면 기간 합계가 큰 품목부터, 끄면 상품군 순서대로")
    st.markdown(f"<div class='kicker'>{start:%Y-%m-%d} ~ {end:%Y-%m-%d} · {len(days)}일 · 마지막 출고 입력일 {last:%m/%d}</div>",
                unsafe_allow_html=True)
    if df.empty:
        st.info("이 기간에는 출고가 없어요.")
        return
    tot_row = {"상품군": "", "품목": "합계", "구분": "", **{c: df[c].sum() for c in df.columns if c not in ("상품군", "품목", "구분")}}
    tot_row["일평균"] = round(tot_row["합계"] / len(days), 1)
    show = pd.concat([df, pd.DataFrame([tot_row])], ignore_index=True)
    num = [c for c in show.columns if c not in ("상품군", "품목", "구분", "일평균")]
    wide(st.dataframe, show, hide_index=True, total_row=True,
         column_config={**{c: num_col(c) for c in num},
                        "일평균": st.column_config.NumberColumn("일평균", format="%.1f")})

    # 추이 그래프
    top = df.sort_values("합계", ascending=False)["품목"].tolist()
    # 기본 = 이 기간 출고 많은 순 상위 5개. 기간·상품군이 바뀌면 다시 상위 5개로 (예전 선택이 목록에 없어서 나는 오류도 방지)
    pick = st.multiselect("그래프로 볼 품목 (기본: 출고 많은 순 상위 5개)", top, default=top[:5],
                          key=f"p_out_pick_{start:%m%d}_{end:%m%d}_{len(top)}_{hashlib.md5('|'.join(top).encode()).hexdigest()[:6]}")
    if pick:
        fig = go.Figure()
        xs = [d for d in days]
        for i, nm in enumerate(pick):
            r = df[df["품목"] == nm].iloc[0]
            fig.add_trace(go.Scatter(x=xs, y=[r[col[d]] for d in xs], name=nm, mode="lines+markers",
                                     line=dict(width=2, color=GROUP_COLORS[i % len(GROUP_COLORS)]),
                                     hovertemplate=f"{html.escape(nm)}<br>%{{x|%m/%d}} %{{y:,.0f}}개<extra></extra>"))
        fig.update_xaxes(tickformat="%m/%d")
        wide(st.plotly_chart, style_fig(fig, height=360))

    buf = io.BytesIO()
    show.to_excel(buf, index=False, sheet_name="일일출고")
    st.download_button("⬇️ 엑셀로 받기", buf.getvalue(), file_name=f"일일출고_{start:%m%d}-{end:%m%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.caption("VF 품목은 쿠팡 VF에서 나간 수량, 밀크런 품목은 평택에서 쿠팡으로 보낸 수량이에요. 재고 엑셀의 일별 출고 기준.")


def main():
    st.set_page_config(layout="wide", page_title="MP STOCKROOM", page_icon="📦")
    st.markdown(CSS, unsafe_allow_html=True)

    acfg = access_cfg()
    auth = None
    if acfg["on"]:
        auth = login_gate(acfg)
        if not auth:
            return
    role = auth["role"] if auth else "open"          # open = 비밀번호 설정 전 (예전처럼 각자 업로드)
    scfg = storage_cfg()
    skey = tuple(scfg.values()) if scfg else None
    raw_bytes, fname, when_txt = None, None, ""

    if role != "partner":
        st.sidebar.markdown("### 📁 데이터")
    if role in ("admin", "open"):
        up = st.sidebar.file_uploader("통합 마스터 엑셀 (.xlsx)", type=["xlsx"], label_visibility="collapsed")
        if up:
            raw_bytes, fname = up.getvalue(), up.name
            if role == "admin" and scfg:
                h_ = hashlib.md5(raw_bytes).hexdigest()
                if st.session_state.get("_saved_sha") != h_:
                    try:
                        store_put(scfg, raw_bytes, up.name)
                        st.session_state["_saved_sha"] = h_
                        st.sidebar.success("저장했어요. 이제 모두에게 이 파일이 보여요.")
                    except Exception as e:
                        st.sidebar.error(f"공유 저장에 실패했어요 (이 화면에서만 보여요): {e}")
                else:
                    st.sidebar.caption("✅ 공유 저장 완료")
            elif role == "admin":
                st.sidebar.warning("[storage] 설정이 없어 이 화면에서만 보여요.")
    if raw_bytes is None and scfg:
        try:
            meta = stored_meta(skey)
            if meta:
                raw_bytes, fname = stored_bytes(skey, meta["sha"]), meta.get("name") or "공유 파일"
                if meta.get("when"):
                    w_ = datetime.fromisoformat(meta["when"].replace("Z", "+00:00")).astimezone(KST)
                    when_txt = f"{w_:%m/%d %H:%M}"
        except Exception as e:
            st.error(f"공유된 파일을 불러오지 못했어요: {e}")
    if auth:
        if role != "partner":
            st.sidebar.caption(f"👤 {auth['name']}" + (f" · 공유 파일 {when_txt} 업데이트" if when_txt else ""))
            if st.sidebar.button("로그아웃", key="logout"):
                st.session_state.pop("auth", None)
                st.rerun()
    if raw_bytes is None:
        st.markdown("<div class='app-title'><span class='brand'><b>MP</b> STOCKROOM</span><span class='tag'>재고 · 발주 · 매출</span></div>", unsafe_allow_html=True)
        st.info("👈 왼쪽 사이드바에서 통합 마스터 엑셀을 업로드해 주세요. "
                "('쿠팡PO' 이력 탭 + 월별 재고 시트, 선택적으로 '목표' 시트)" if role in ("admin", "open")
                else "아직 공유된 파일이 없어요. 관리자가 업로드하면 여기에 보여요.")
        return

    if role == "partner":
        with silent_ui():                # 계산만 하고, 이 동안의 화면 출력은 하나도 보내지 않음
            try:
                ctx = _dashboard(raw_bytes, fname, render=False)
            except Exception:
                ctx = None
        if not ctx:
            st.error("데이터를 불러오지 못했어요. 담당자에게 알려 주세요.")
            return
        render_partner(ctx, auth, when_txt)
        if st.button("로그아웃", key="logout_p"):
            st.session_state.pop("auth", None)
            st.rerun()
        return
    st.markdown("<div class='app-title'><span class='brand'><b>MP</b> STOCKROOM</span><span class='tag'>재고 · 발주 · 매출</span></div>", unsafe_allow_html=True)
    _dashboard(raw_bytes, fname)


def _dashboard(raw_bytes: bytes, fname: str, render: bool = True):
    sig = hashlib.md5(raw_bytes).hexdigest()[:8]
    try:
        wb = load_workbook(raw_bytes, PARSER_VERSION)
    except Exception as e:
        st.error("엑셀을 읽는 중 오류가 발생했습니다.")
        st.exception(e)
        return
    sheets = [s for s in wb["sheets"] if s["rows"]]
    po_recs = [r for p in wb["po"] for r in p["rows"]]
    if wb["skipped"]:
        st.warning("형식을 인식하지 못해 건너뛴 시트 → " + " / ".join(wb["skipped"]))
    if not sheets:
        st.error("품목 행을 찾지 못했습니다. 헤더에 '품명' 컬럼이 있는지 확인해 주세요.")
        return
    snaps = [s["snapshot"] for s in sheets if s["snapshot"]]
    snapshot = max(snaps) if snaps else None

    base = st.sidebar.date_input("재고 기준일", snapshot or today_kst(), key=f"base_{sig}",
                                 help="재고 수량이 입력된 날짜. 기본값은 엑셀 헤더의 기준일(=TODAY() 저장값).")
    _lat = (stock_sheet(sheets, base) or {}).get("name")                          # 재고 컬럼은 해당 월 시트만 중요
    bad = [f"{s['name']}: {', '.join(s['missing'])}" for s in sheets if s["missing"] and s["name"] == _lat]
    if bad:
        st.warning("일부 컬럼을 인식하지 못했습니다 (해당 값은 0으로 처리) → " + " / ".join(bad))
    st.sidebar.markdown("### 💰 매출 보기")
    with st.sidebar:
        vat_incl = toggle("VAT 포함", True, key="vat", help="PO 탭 단가가 VAT 포함 기준입니다. 끄면 ÷1.1 공급가.")
        po_cap = toggle("재고 제약 반영", True, key="cap",
                        help="예측 PO를 평택 재고 + 발주완료 입고분 안에서만 납품하는 것으로 계산합니다.")
    po_mult_pct = st.sidebar.slider("수요 보정 (%)", 50, 200, 100, step=5, key="mult",
                                    help="시즌·행사로 출고가 늘거나 줄 것으로 보면 조정. 예측 PO 간격이 그만큼 짧아/길어집니다.")
    report_slot = st.sidebar.container()

    with st.sidebar.expander("⚙️ 고급 설정 · 재고 시뮬레이션"):
        win_std = st.number_input("출고 평균 기간 – 일반(일)", 1, 60, 7)
        win_mr = st.number_input("출고 평균 기간 – 밀크런(일)", 1, 60, 28,
                                 help="밀크런은 PO 단위로 몰아서 나가서 7일 평균은 0이 되기 쉽습니다.")
        mr_kw = st.text_input("밀크런 구분 키워드", "밀크런")
        default_lt = st.number_input("기본 리드타임 (일)", 1, 120, 35)
        use_hist_lt = st.checkbox("발주→입고 이력으로 리드타임 자동 추정", True)
        trig_mode_label = st.radio("쿠팡 PO 트리거 방식", ["VF 잔여일수 기준", "고정 수량 기준"])
        trig_mode = "days" if trig_mode_label.startswith("VF") else "units"
        if trig_mode == "days":
            trig_value = st.number_input("VF 잔여 며칠분 밑이면 PO?", 1, 60, 10)
        else:
            trig_value = st.number_input("VF 잔여 수량 트리거 (개)", 0, 100000, 200, step=10)
        po_mult = st.selectbox("쿠팡 PO 배수", [1, 2, 3], format_func=lambda x: f"MOQ × {x}")
        transfer_days = st.number_input("평택→VF 이동 소요일", 0, 14, 0)
        target_days = st.number_input("권장 발주량 산정 기간 (일)", 7, 120, 45)
        over_days = st.number_input("과재고 기준 (재고커버 일수, PO 맞춤 생산 품목)", 14, 365, 60)
        port_days = st.number_input("입항일 → 평택 입고까지 (일)", 0, 30, 0,
                                    help="엑셀 입고 스케줄에 '입항일'로 적힌 경우, 통관·운송에 걸리는 날만큼 평택 입고일을 뒤로 미룹니다.")
        use_plan = st.checkbox("시트에 미리 입력된 미래 출고 반영", True)
        include_stale = st.checkbox("최신 월 시트에 없는 품목도 포함", False)
    with st.sidebar.expander("⚙️ 고급 설정 · PO 예측"):
        po_mode_label = st.radio("출고율 기준", ["VF형=시트 최근 출고 / 밀크런=PO 실적", "모두 PO 실적 기준"])
        po_win_sheet = st.number_input("시트 출고 평균 기간 (일)", 1, 60, 7)
        po_win_po = st.number_input("PO 실적 집계 기간 (일)", 7, 120, 28)
        po_q_n = st.number_input("PO 1회 수량 = 최근 N회 중앙값, N", 1, 30, 8)
        po_weekend = st.checkbox("토·일 예측 PO는 월요일로", True)

    stale = (today_kst() - base).days
    st.markdown(f"<div class='kicker'>재고 기준일 {base:%Y-%m-%d} · 파일 {fname} · PO {len(po_recs):,}행"
                + (f" · 마지막 PO {max(r['date'] for r in po_recs):%m/%d}" if po_recs else "") + "</div>",
                unsafe_allow_html=True)

    t_home, t_rev, t_buy, t_fx, t_inv, t_daily, t_sim, t_data = st.tabs(
        ["🏠 홈", "💰 매출 · 쿠팡 PO", "💵 매입 · 마진", "💱 환율 · 수입 마진", "📦 재고 · 공장 발주", "📈 일일 출고",
         "🏭 발주 시뮬레이터", "🛠️ 데이터 설정"])

    # ── 데이터 설정 ①: 입고 일정 보정 (품목 계산 전에 반영)
    latest_sheet = stock_sheet(sheets, base)
    overrides = {}
    with t_data:
        sec("🗓️ 입고 일정 보정", "엑셀에 '11월초'처럼 대략 적힌 날짜를 실제 날짜로 바꾸면 확정 날짜로 계산합니다. "
            "새 파일을 올리면 초기화되니, 계속 쓰려면 엑셀 헤더에도 날짜를 적어 두세요.")
        if latest_sheet["inbound_cols"]:
            n_items = {}
            for r_ in latest_sheet["rows"]:
                for (*_, col_) in r_["inbound"]:
                    n_items[col_] = n_items.get(col_, 0) + 1
            icols = latest_sheet["inbound_cols"]
            tbl = pd.DataFrame(
                [{"품목군": c["group"], "원본 발주일": c.get("raw_order") or "-", "원본 입고일": c.get("raw_arrival", ""),
                  "수량 있는 품목": n_items.get(c["col"], 0), "발주일": c["order"], "입고일": c["arrival"]} for c in icols],
                index=[c["col"] for c in icols])
            edited = st.data_editor(
                tbl, hide_index=True, key=f"inb_edit_{sig}",
                disabled=["품목군", "원본 발주일", "원본 입고일", "수량 있는 품목"],
                column_config={"발주일": st.column_config.DateColumn("발주일", format="YYYY-MM-DD"),
                               "입고일": st.column_config.DateColumn("입고일", format="YYYY-MM-DD")})
            for col_idx, row_ in edited.iterrows():
                o_new, a_new = as_date(row_["발주일"]), as_date(row_["입고일"])
                orig = next(c for c in icols if c["col"] == col_idx)
                if a_new is not None and (o_new, a_new) != (orig["order"], orig["arrival"]):
                    overrides[col_idx] = (o_new, a_new)
        else:
            st.caption("최신 월 시트에 입고 스케줄 컬럼이 없습니다.")
    sheets = apply_inbound_overrides(shift_port_arrivals(sheets, int(port_days)), latest_sheet["name"], overrides)

    items, latest, entered, lt_est = build_items(
        sheets, base, win_std, win_mr, default_lt, use_hist_lt, mr_kw, include_stale, use_plan)
    if not items:
        st.error("표시할 품목이 없습니다.")
        return
    excluded = sorted({r["name"] for s in sheets for r in s["rows"]} - {i.name for i in items})

    # ── 데이터 설정 ②: PO 매칭 · 상품군 · 목표
    po_names = sorted({r["name"] for r in po_recs})
    auto = auto_match(po_names, [i.name for i in items])
    mapping = {p: v[0] for p, v in auto.items() if v[0]}
    with t_data:
        st.divider()
        if po_names:
            sec("🔗 PO 품명 ↔ 재고시트 품명 매칭",
                "매칭돼야 시트 출고율·평택 재고가 PO 예측에 쓰입니다. '유사'로 잡힌 건 맞는지 확인하세요.")
            mtbl = pd.DataFrame([{"PO 품명": p, "자동 매칭": auto[p][1], "재고시트 품명": auto[p][0] or NO_MATCH}
                                 for p in po_names])
            medit = st.data_editor(
                mtbl, hide_index=True, key=f"po_map_{sig}", disabled=["PO 품명", "자동 매칭"],
                column_config={"재고시트 품명": st.column_config.SelectboxColumn(
                    "재고시트 품명", options=[NO_MATCH] + sorted(i.name for i in items), required=True)})
            mapping = {r_["PO 품명"]: r_["재고시트 품명"] for _, r_ in medit.iterrows() if r_["재고시트 품명"] != NO_MATCH}
        st.divider()
        sec("🏷️ 상품군 기준", "품명에 키워드가 들어 있으면 그 상품군으로 묶습니다. 위에서부터 먼저 맞는 규칙을 씁니다.")
        gedit = st.data_editor(pd.DataFrame(DEFAULT_GROUP_RULES, columns=["키워드", "상품군"]),
                               num_rows="dynamic", hide_index=True, key="group_rules")
        rules = [(str(r_["키워드"]).strip(), str(r_["상품군"]).strip()) for _, r_ in gedit.iterrows()
                 if clean_txt(r_["키워드"]) and clean_txt(r_["상품군"])]
    st.session_state["_group_order"] = list(dict.fromkeys(g for _, g in rules))

    items = apply_policies(items, rules)
    # 평택입고(매입) 매칭 + 확정 입고 반영은 PO 예측 전에 (확정 PO 재고 판정에 쓰이도록)
    pur = [dict(r) for p in wb.get("purchases", []) for r in p["rows"]]
    pmatch = auto_match(sorted({r["name"] for r in pur}), [i.name for i in items], exclusive=False) if pur else {}
    for r in pur:
        r["item"] = pmatch[r["name"]][0]
        r["group"] = group_of(r["item"] or r["name"], rules)
        if not vat_incl and r["group"] not in TAX_EXEMPT_GROUPS:     # VAT 포함 끄면 장작 빼고 ÷1.1 (모든 시트 공통)
            r["amount"] /= 1.1
            r["unit"] = r["unit"] / 1.1 if r["unit"] else r["unit"]
    # 평택입고 시트의 기준일 이후 날짜 = 입고 '확정' 수량 → 재고 시뮬레이션에 발주완료 입고로 반영
    # (월 시트 입고 스케줄에 같은 수량이 ±14일 안에 이미 있으면 중복이라 건너뜀)
    pur_conf, pur_dup = {}, []
    for r in pur:
        if r["item"] and r["date"] >= base and r["qty"] > 0:      # 기준일 당일 입고분도 (재고 숫자에 아직 안 들어갔다고 보고) 반영
            it_ = next((i for i in items if i.name == r["item"]), None)
            if it_ is None:
                continue
            if any(abs(x["qty"] - r["qty"]) < 0.5 and abs((x["arrival"] - r["date"]).days) <= 14
                   for x in it_.inbound_detail) or any(
                   abs(q - r["qty"]) < 0.5 and d == r["date"] for d, q in pur_conf.get(it_.name, [])):
                pur_dup.append(r)
                continue
            pur_conf.setdefault(it_.name, []).append((r["date"], r["qty"]))
    if pur_conf:
        new_items = []
        for i in items:
            add = pur_conf.get(i.name)
            if add:
                det = sorted(i.inbound_detail + [dict(arrival=d, qty=q, est=False, group="평택입고 확정", order=None, ordered=True)
                                                 for d, q in add], key=lambda x: (x["arrival"], x["order"] or date.min))
                i = dataclasses.replace(i, inbound=sorted(i.inbound + [(d, q, False) for d, q in add]), inbound_detail=det)
            new_items.append(i)
        items = new_items
    hy, hm = add_months(base.year, base.month, FORECAST_MONTHS - 1)
    horizon_end = month_end(hy, hm)
    po_cfg = dict(mode="sheet" if po_mode_label.startswith("VF") else "po", win_sheet=int(po_win_sheet),
                  win_po=int(po_win_po), q_n=int(po_q_n), mult=po_mult_pct / 100, cap=po_cap,
                  weekend=po_weekend, entered=entered)
    _pu = {}
    for it in items:                                 # 코드 기본값 → 엑셀 'PO단위' 시트 순으로 덮어씀
        for k_, v_ in DEFAULT_PO_UNIT.items():
            if k_ in it.name:
                _pu[it.name] = v_
    if wb.get("po_unit"):
        _m = auto_match(list(wb["po_unit"]), [i.name for i in items], exclusive=False)
        for k_, v_ in wb["po_unit"].items():
            if _m.get(k_, (None,))[0]:
                _pu[_m[k_][0]] = v_
    po_cfg["po_unit"] = _pu
    fcs = forecast_all(po_recs, items, mapping, base, horizon_end, po_cfg) if po_recs else []
    for f in fcs:
        f["group"] = group_of(f["name"], rules)
        if f["group"] in TAX_EXEMPT_GROUPS:
            f["exempt"] = True
            for e in f["events"]:
                e["exempt"] = True
    fcs += manual_entries(wb.get("manual", []), base)
    item_group = {i.name: group_of(i.name, rules) for i in items}
    groups = gsort(set(item_group.values()) | {f["group"] for f in fcs})

    tmonths = [add_months(base.year, base.month, i) for i in range(FORECAST_MONTHS)]
    with t_data:
        st.divider()
        sec("🎯 월 매출 목표 (만원)", "여기서 입력한 값은 이 화면에서만 유지됩니다. 팀이 같이 쓰려면 템플릿을 받아 "
            "마스터 엑셀에 '목표' 시트로 넣어 두세요 (다음 업로드부터 자동으로 채워짐).")
        xt = wb.get("targets", {})
        tdf = pd.DataFrame([{"상품군": g, **{f"{y}-{m:02d}": (xt.get((y, m), {}).get(g)) for y, m in tmonths}}
                            for g in ["전체"] + gsort(set(EXTRA_TARGET_GROUPS + groups)
                                                      | ({g_ for d in xt.values() for g_ in d} - {"전체"}))])
        tedit = st.data_editor(tdf, hide_index=True, key=f"targets_{sig}", disabled=["상품군"],
                               column_config={f"{y}-{m:02d}": st.column_config.NumberColumn(f"{y}-{m:02d}", min_value=0, format="%d")
                                              for y, m in tmonths})
        st.download_button("⬇️ 목표 시트 템플릿 (.xlsx)", target_template(gsort(EXTRA_TARGET_GROUPS + groups), tmonths), file_name="목표_템플릿.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.divider()
        sec("🧾 쿠팡 외 매출 직접 입력 ('기타매출' 시트)",
            "네이버 두부모래처럼 쿠팡 PO가 아닌 매출은 마스터 엑셀에 '기타매출' 시트를 만들어 [날짜 | 상품군 | 매입금액 | 매출금액]을 적으면 "
            "실적으로 합산됩니다. 금액은 VAT 포함, 날짜 대신 '2026-10'처럼 월만 적어도 됩니다. 상품군을 비우면 '네이버 두부모래'로 봅니다.")
        st.download_button("⬇️ 기타매출 시트 템플릿 (.xlsx)", manual_template(), file_name="기타매출_템플릿.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.divider()
        sec("💵 매입 입력 ('매입' 시트)",
            "공장에서 평택으로 실제 입고된 내역을 마스터 엑셀 '매입' 시트에 [입고일 | 품명 | 수량 | 매입단가 또는 매입금액]으로 적으면 "
            "'매입 · 마진' 탭에서 매출과 비교합니다. 금액은 VAT 별도(공급가) 기준입니다.")
        st.download_button("⬇️ 매입 시트 템플릿 (.xlsx)", purchase_template(sorted(i.name for i in items)),
                           file_name="매입_템플릿.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.divider()
        sec("💱 수입원가 입력 ('수입원가' 시트)",
            "해외에서 들여오는 상품을 [품명 | 통화(USD/CNY) | FOB 단가 | 개당 운임(원) | 공급가]로 한 번 등록해 두면 "
            "'💱 환율 · 수입 마진' 탭에서 환율별 마진을 봅니다. 공급가를 비우면 쿠팡 PO 최근 단가를 씁니다.")
        _reg = {r["name"]: r for p in wb.get("imports", []) for r in p["rows"]}
        _nm = [i.name for i in items if group_of(i.name, rules) in ("강아지 기저귀", "모니터보호필름")] or sorted(i.name for i in items)[:3]
        st.download_button("⬇️ 수입원가 시트 템플릿 (.xlsx)",
                           import_template([(n, _reg[n]["cur"], _reg[n]["fob"], _reg[n]["freight"], _reg[n]["price"]) if n in _reg
                                            else (n, None, None, None, None) for n in _nm]),
                           file_name="수입원가_템플릿.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    targets = {}
    for (y, m) in tmonths:
        for _, r_ in tedit.iterrows():
            v = to_num(r_[f"{y}-{m:02d}"])
            if v:
                targets.setdefault((y, m), {})[r_["상품군"]] = v * 1e4
    for ym, d in xt.items():                     # 화면 범위 밖 월은 엑셀 값 그대로
        if ym not in tmonths:
            targets[ym] = {g: v * 1e4 for g, v in d.items()}

    next_po = {}            # 다음 쿠팡 PO: 엑셀에 이미 잡힌 확정 PO가 있으면 그게 먼저, 없으면 예측
    for f in fcs:
        if f["item"] is None:
            continue
        conf = [e["date"] for e in f["events"] if (e["kind"] == "확정" and e["date"] > base)
                or (e["date"] == base and e["kind"] in ("실적", "확정") and e["demand"] > 0)]     # 오늘 PO 포함
        cands = [d for d in ([min(conf)] if conf else []) + ([f["next"]] if f["next"] else [])]
        if cands:
            n0 = next_po.get(f["item"].name)
            nd = min(cands)
            next_po[f["item"].name] = min(n0, nd) if n0 else nd

    sched = {}
    for f in fcs:
        if f["item"] is not None and f["item"].is_milkrun:
            d_ = sched.setdefault(f["item"].name, {})
            for e in f["events"]:
                # 재고 숫자는 '전날 마감' 기준 → 기준일 당일 PO(실적으로 잡힌 것 포함)도 오늘 평택에서 나가는 걸로 계산
                if (e["kind"] in ("확정", "예측") and e["date"] > base) or (e["date"] == base and e["kind"] in ("실적", "확정")):
                    d_[e["date"]] = d_.get(e["date"], 0.0) + e["demand"]
    items = [dataclasses.replace(i, po_sched=sched[i.name]) if i.name in sched else i for i in items]
    fixed, conf_d = {}, {}
    for f in fcs:
        if f["item"] is not None and not f["item"].is_milkrun:
            d_ = fixed.setdefault(f["item"].name, {})
            for e in f["events"]:
                if (e["kind"] in ("확정", "예측") and e["date"] > base) or (e["date"] == base and e["kind"] in ("실적", "확정")):
                    d_[e["date"]] = d_.get(e["date"], 0.0) + e["demand"]
                    if e["kind"] != "예측":
                        conf_d.setdefault(f["item"].name, set()).add(e["date"])
    items = [dataclasses.replace(i, po_fixed=fixed[i.name], po_conf=frozenset(conf_d.get(i.name, ())))
             if fixed.get(i.name) else i for i in items]
    calc = {}
    po_days = {}
    for r in po_recs:
        if mapping.get(r["name"]):
            po_days.setdefault(mapping[r["name"]], set()).add(r["date"])
    for it in items:
        sim = simulate(it, base, it.adu, trig_mode, trig_value, po_mult, transfer_days)
        ev = evaluate(it, sim, base, it.adu, it.safety, it.lt, target_days, over_days)
        # 간헐 출고: 최근 4주 출고가 1~2번뿐이고, 최근 60일 쿠팡 PO도 2번 이하, 앞으로 잡힌 PO·출고 예정도 없음
        # → 일정하게 팔리는 상품이 아니라 평균 판매량으로 결품을 예측하면 엉뚱한 경고가 나서 경고를 끔
        n_out = sum(1 for d_, q_ in it.sales.items() if base - timedelta(days=28) <= d_ < base and q_ > 0)
        pd_ = po_days.get(it.name, set())
        n_po = sum(1 for d_ in pd_ if base - timedelta(days=60) <= d_ <= base)
        if 1 <= n_out <= 2 and n_po <= 2 and not any(d_ > base for d_ in pd_) and not it.plan:
            ev = dict(ev, tier=5, sporadic=True, d_pol=None, deadline=None, rec_date=None, rec_qty=0, gap="", dip="",
                      status=f"⚪ 간헐 출고 (최근 4주 {n_out}회 출고) · 평균 판매로 예측하지 않아 결품·발주 경고 안 함")
        # 과재고 (일반 품목): 지금 재고가 '리드타임 + 발주량 산정 기간'(최소 과재고 기준일) 판매분을 넘으면
        if ev["tier"] == 4 and it.policy != "mto" and it.adu > 0 and not ev.get("sporadic"):
            tot_ = it.main + (0 if it.is_milkrun else it.vf)
            thr_ = max(int(over_days), int(it.lt) + int(target_days))
            if tot_ / it.adu > thr_:
                ev = dict(ev, tier=4.5, status=f"🟣 과재고 · 재고 {tot_ / it.adu:,.0f}일분 (기준 {thr_}일 = 리드타임 {it.lt}일 + "
                                               f"발주량 산정 {int(target_days)}일) · 초과 {tot_ - it.adu * thr_:,.0f}개")
        calc[it.name] = (sim, ev)

    set_short_names({i.name for i in items} | {f["name"] for f in fcs})
    # SKU ID: 표의 품명·품목 칸 바로 앞에 'SKU ID' 칸으로 따로 표시 (쿠팡PO 탭 품명도 연결된 품목의 SKU로)
    _sku = {i.name: i.sku for i in items if i.sku}
    _sku_map = {}
    for n_ in set(_sku) | {f["name"] for f in fcs}:
        it_n = n_ if n_ in _sku else mapping.get(n_)
        if it_n in _sku:
            _sku_map[n_] = _sku[it_n]
            _sku_map[disp(n_)] = _sku[it_n]
    st.session_state["_sku"] = _sku_map
    unit_cost = {}
    for nm_ in {r["item"] for r in pur if r["item"]}:
        rs = [r for r in pur if r["item"] == nm_]
        unit_cost[nm_] = sum(r["amount"] for r in rs) / sum(r["qty"] for r in rs)     # 가중평균 매입단가
    for x in wb.get("manual", []):                      # '기타매출' 시트의 매입금액 (수량 없이 금액만)
        if x.get("buy"):
            pur.append(dict(date=x["date"], name=x["group"], qty=0.0, unit=None, supplier="",
                            amount=x["buy"] * (1.0 if vat_incl or x["group"] in TAX_EXEMPT_GROUPS else 1 / 1.1),
                            item=None, group=x["group"], manual=True))
    po_by_name = {}
    for r in po_recs:
        po_by_name.setdefault(r["name"], []).append(r)
    ctx = dict(base=base, items=items, calc=calc, fcs=fcs, vat_incl=vat_incl, po_cfg=po_cfg, horizon_end=horizon_end,
               targets=targets, item_group=item_group, next_po=next_po, sig=sig, trig_mode=trig_mode,
               trig_value=trig_value, po_mult=po_mult, transfer_days=transfer_days, target_days=target_days, over_days=over_days,
               po_by_name=po_by_name, deadlines={n: c_[1] for n, c_ in calc.items()},
               months=months_span(fcs, base, horizon_end) if fcs else [], stale_days=stale,
               sheets=sheets, wb=wb, po_recs=po_recs, po_names=po_names, mapping=mapping, overrides=overrides,
               excluded=excluded, latest=latest, purchases=pur, pmatch=pmatch, unit_cost=unit_cost,
               pur_conf=pur_conf, pur_dup=pur_dup)
    ctx["inv_df"] = inventory_table(ctx)
    if not render:
        return ctx

    unmatched = [p for p in po_names if p not in mapping]
    fuzzy = [p for p, v in auto.items() if v[1].startswith("유사") and mapping.get(p) == v[0]]
    alerts = []        # 홈 알림은 '조치가 필요한 새 문제'만. 유사 매칭은 데이터 설정 탭 점검 사항으로
    if unmatched:
        alerts.append(f"재고시트와 연결되지 않은 PO 품명 {len(unmatched)}개: {', '.join(unmatched)} → '🛠️ 데이터 설정' 탭에서 매칭하세요.")
    ctx["fuzzy"] = fuzzy
    etc = sorted({n for n, g in item_group.items() if g == "기타"} |
                 {f["name"] for f in fcs if f["group"] == "기타" and not f.get("manual")})
    if etc:
        alerts.append(f"상품군이 정해지지 않은 품목 {len(etc)}개 ('기타'로 집계): {', '.join(etc)} "
                      "→ '🛠️ 데이터 설정' 탭 상품군 규칙에 키워드를 추가하세요.")
    _blank = [r for r in po_recs if not r["qty"] and r["date"] >= base - timedelta(days=7)]
    if _blank:                           # 쿠팡PO 탭에 날짜·품명은 있는데 수량이 빈 행 → 0개로 계산되고 있음
        alerts.append("쿠팡PO 탭에 수량이 비어 있는 PO가 있어요 (0개로 계산 중): "
                      + ", ".join(f"{r['date']:%m/%d} {disp(mapping.get(r['name']) or r['name'])}" for r in _blank[:6])
                      + (f" 외 {len(_blank) - 6}건" if len(_blank) > 6 else ""))
    ctx["home_alerts"] = alerts

    with report_slot:
        try:
            st.download_button("⬇️ 엑셀 리포트 받기", build_report(ctx), file_name=f"발주매출_리포트_{base:%m%d}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               help="공장발주 필요 · 재고 전체 · 월별 매출(SKU/상품군) · 재고부족 손실 · PO 일정", **({"type": "primary"}))
        except Exception as e:
            st.caption(f"리포트 생성 실패: {e}")

    with t_home:
        render_home(ctx)
    with t_rev:
        render_po_tab(ctx)
    with t_inv:
        render_inventory(ctx)
    with t_daily:
        _go = {g: k for k, g in enumerate(st.session_state.get("_group_order") or [])}
        _partner_daily(ctx, sorted(ctx["items"], key=lambda i: (_go.get(ctx["item_group"].get(i.name), 99), i.name)))
    with t_buy:
        render_purchase_tab(ctx)
    with t_fx:
        try:
            render_fx_tab(ctx)
        except Exception as e:           # 환율 탭 오류가 다른 탭을 막지 않도록
            st.error(f"환율 탭을 그리는 중 오류가 났어요: {e}")
    with t_sim:
        render_simulator(ctx)
    with t_data:
        st.divider()
        notes = build_notes(ctx)
        sec(f"🔎 데이터 점검 사항 ({len(notes)})")
        for n in notes:
            st.write("• " + n)
        if lt_est:
            st.write("**발주→입고 실적 리드타임 (품목군별 중앙값)**")
            wide(st.dataframe, pd.DataFrame([{"품목군": g, "중앙값(일)": v["median"], "표본수": v["n"], "정확한 날짜 쌍": v["n_exact"]}
                                             for g, v in lt_est.items()]), hide_index=True)
    return ctx


if __name__ == "__main__":
    main()
