#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
공공조달 통합 낙찰결과 조회 웹앱 (Streamlit)
실행 방법:
    pip install streamlit requests openpyxl pandas
    streamlit run procure_streamlit_app.py
"""
import calendar
import io
import json
import os
import re
import threading
import time
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta
from pathlib import Path
from urllib.parse import unquote

import pandas as pd
import requests
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from requests.adapters import HTTPAdapter

# ───────────── 페이지 설정 ─────────────
st.set_page_config(
    page_title="공공조달 통합 낙찰결과 조회 (나라장터 / 국방전자조달)",
    page_icon="📊",
    layout="wide",
)

# ───────────── 공통 설정 ─────────────
_SESSION = requests.Session()
_SESSION.mount("https://", HTTPAdapter(pool_connections=4, pool_maxsize=16))

# ───────────── 나라장터(G2B) 설정 ─────────────
G2B_BASE_URL = "https://apis.data.go.kr/1230000/as/ScsbidInfoService"
G2B_OPERATION = "getScsbidListSttusThngPPSSrch"
G2B_OPENG_OP = "getOpengResultListInfoThngPPSSrch"
G2B_ROWS = 100
G2B_MAX_PER_MONTH = 3000
G2B_BID_BASE_URL = "https://apis.data.go.kr/1230000/ad/BidPublicInfoService"
G2B_OP_BSIS = "getBidPblancListInfoThngBsisAmount"
G2B_OP_NOTICE = "getBidPblancListInfoThng"
G2B_USR_BASE = "https://apis.data.go.kr/1230000/ao/UsrInfoService02"
G2B_USR_OPS = ("getDminsttInfo02", "getDminsttInfo01")
DIV_CHOICES = {"개찰일시 기준": "2", "공고게시일 기준": "1"}

# ───────────── 국방전자조달(D2B) 설정 ─────────────
D2B_BASE_URL = "https://apis.data.go.kr/1690000/BidResultInfoService"
D2B_LIST_OP = "getDmstcCmpetBidResultList"
D2B_DETAIL_OP = "getDmstcCmpetBidResultDetail"
D2B_PRTCPT_OP = "getDmstcCmpetBidResultMnufList"
D2B_ROWS = 1000

SYSTEMS = {
    "g2b": dict(
        label="나라장터 (조달청)",
        file_prefix="나라장터",
        name_label="수요기관명",
        code_label="수요기관코드",
        hint="검색 범위 안에 낙찰/개찰 이력이 있는 기관만 나옵니다. 코드를 알면 직접 입력하세요.",
        extra_text="기초금액·낙찰하한율·낙찰방법도 가져오기 (공고 1건당 API 2회 호출)",
        months=12,
        years=5,
    ),
    "d2b": dict(
        label="국방전자조달 (방위사업청)",
        file_prefix="D2B",
        name_label="부대명",
        code_label="기관(부대)코드",
        hint="코드(예: MDR)를 알면 검색 없이 직접 입력하세요. 부대명 검색은 호출을 많이 씁니다.",
        extra_text="기초금액(기초예비가격)·예산·낙찰하한율도 가져오기 (낙찰 1건당 API 추가 1회)",
        months=12,
        years=5,
    ),
}

# ───────────── 초당 호출 제한 대응 ─────────────
class PerSecond(Exception):
    pass


class Fatal(Exception):
    pass


class SoftError(Fatal):
    pass


class RangeError(Fatal):
    pass


class TooManyError(RangeError):
    pass


_RATE = {"gap": 0.12, "next": 0.0}
_RATE_LOCK = threading.Lock()


def throttle():
    with _RATE_LOCK:
        now = time.time()
        wait = _RATE["next"] - now
        _RATE["next"] = max(now, _RATE["next"]) + _RATE["gap"]
    if wait > 0:
        time.sleep(wait)


def slow_down():
    with _RATE_LOCK:
        _RATE["gap"] = min(_RATE["gap"] * 2, 1.5)


PER_SECOND_MSG = (
    "초당 호출 제한을 계속 넘어 중단합니다. "
    "왼쪽 사이드바의 '동시 호출' 값을 1~2로 낮추고 잠시 뒤 다시 시도해 주세요."
)
QUOTA_MSG = (
    "오늘 API 호출 한도를 초과했습니다. "
    "공공데이터포털 개발계정은 일일 호출 한도가 있으며 보통 다음 날 초기화됩니다."
)

# ═════════════ 공통 유틸 ═════════════
def norm_text(s):
    return re.sub(r"\s+", "", str(s or "")).lower()


def clean_key(key):
    key = (key or "").strip()
    if "%" in key:
        key = unquote(key)
    return key


def num(v):
    if v is None or str(v).strip() == "":
        return None
    try:
        f = float(str(v).replace(",", ""))
    except ValueError:
        return None
    return int(f) if f.is_integer() else f


def fmt_amt(v):
    return "" if v is None else f"{int(v):,}"


def fmt_price(v):
    if v is None:
        return ""
    return f"{int(v):,}" if float(v).is_integer() else f"{v:,.2f}"


def fmt_rate(v):
    return "" if v is None else f"{v:.3f}"


def fmt_pct(v):
    return "" if v is None else f"{v:+.3f}"


def fmt_dt(v):
    d = re.sub(r"\D", "", v or "")
    if len(d) >= 12:
        return f"{d[:4]}-{d[4:6]}-{d[6:8]} {d[8:10]}:{d[10:12]}"
    if len(d) >= 8:
        return f"{d[:4]}-{d[4:6]}-{d[6:8]}"
    return v or ""


def fmt_biz(v):
    d = re.sub(r"\D", "", v or "")
    return f"{d[:3]}-{d[3:5]}-{d[5:]}" if len(d) == 10 else (v or "")


def month_windows(months):
    now = datetime.now()
    cur = now.year * 12 + now.month - 1
    out = []
    for idx in range(cur - months, cur + 1):
        y, m = divmod(idx, 12)
        m += 1
        last = calendar.monthrange(y, m)[1]
        end = now.strftime("%Y%m%d%H%M") if idx == cur else f"{y}{m:02d}{last}2359"
        out.append((f"{y}{m:02d}010000", end))
    return out[::-1]


def span_windows(days, step):
    now = datetime.now()
    today = now.date()
    out, j = [], 0
    while j * step < days:
        last_day = today - timedelta(days=j * step)
        first_day = last_day - timedelta(days=step - 1)
        end = now.strftime("%Y%m%d%H%M") if j == 0 else f"{last_day:%Y%m%d}2359"
        out.append((f"{first_day:%Y%m%d}0000", end))
        j += 1
    return out


def chunk_windows(months, step=12):
    mw = month_windows(months)
    return [(c[-1][0], c[0][1]) for c in (mw[i : i + step] for i in range(0, len(mw), step))]


def calc_gap(r):
    a, b = r.get("낙찰률(%)"), r.get("낙찰하한율(%)")
    r["GAP(%p)"] = round(a - b, 3) if a is not None and b is not None else None


def calc_plan_price(r):
    amt, rate = r.get("낙찰금액"), r.get("낙찰률(%)")
    if amt and rate:
        v = amt / rate * 100
        r["예정가격"] = round(v, 2) if r.get("단가") else round(v)
    else:
        r["예정가격"] = None


def calc_range(r):
    base, plan = r.get("기초금액"), r.get("예정가격")
    r["범위"] = round((plan / base - 1) * 100, 3) if base and plan else None


def calc_bid_rates(r):
    amt, base, plan = r.get("낙찰금액"), r.get("기초금액"), r.get("예정가격")
    r["투찰률_기초"] = round(amt / base * 100, 3) if amt and base else None
    r["투찰률_예정"] = round(amt / plan * 100, 3) if amt and plan else None


def parse_pct(text):
    t = re.sub(r"[%\s,]", "", (str(text or "")).replace("−", "-").replace("＋", "+"))
    return float(t) if t else None


def _quantile(vals, q):
    v = sorted(vals)
    k = (len(v) - 1) * q
    f = int(k)
    c = min(f + 1, len(v) - 1)
    return v[f] + (v[c] - v[f]) * (k - f)


def past_stats(rows, recent_n=0):
    ok = [r for r in rows if r.get("결과") in ("낙찰", "개찰완료") and not r.get("단가")]
    ok.sort(key=lambda r: r["개찰일시"], reverse=True)
    if recent_n > 0:
        ok = ok[:recent_n]
    rng = [r["범위"] for r in ok if r.get("범위") is not None]
    gap = [r["GAP(%p)"] for r in ok if r.get("GAP(%p)") is not None]
    return ok, rng, gap


def estimate_lines(base, lwlt, ok, rng, gap, man_lo=None, man_hi=None, step=0.25):
    def line(label, x):
        plan = base * (1 + x / 100)
        amt = round(plan * lwlt / 100)
        return (label, x, round(plan), round(lwlt, 3), amt)

    out = []
    if rng:
        out.append(("── 과거 낙찰 시나리오 (기초금액 대비 범위) ──", None, None, None, None))
        mean_r = sum(rng) / len(rng)
        scenarios = [
            ("최소", min(rng)),
            ("하위 25%", _quantile(rng, 0.25)),
            ("중앙값", _quantile(rng, 0.5)),
            ("평균", mean_r),
            ("상위 75%", _quantile(rng, 0.75)),
            ("최대", max(rng)),
        ]
        out += [line(f"과거 범위 {nm}", x) for nm, x in scenarios]
        rb = [r["투찰률_기초"] for r in ok if r.get("투찰률_기초") is not None]
        if rb:
            m = sum(rb) / len(rb)
            out.append(("기초금액 × 평균 기초比", None, None, round(m, 3), round(base * m / 100)))
    if man_lo is not None and man_hi is not None:
        out.append(("── 수기 범위 (기초금액 대비) ──", None, None, None, None))
        step = max(step, 0.001)
        xs = []
        cur = man_lo
        guard = 0
        while cur <= man_hi + 1e-9 and guard < 200:
            xs.append(round(cur, 3))
            cur += step
            guard += 1
        if xs and xs[-1] < round(man_hi, 3) - 1e-9:
            xs.append(round(man_hi, 3))
        for x in xs:
            plan = base * (1 + x / 100)
            out.append((f"기초대비 {x:+.3f}%", x, round(plan), round(lwlt, 3), round(plan * lwlt / 100)))
    return out


def sample_estimates(base, lwlt, ok, rng, gap, count, man_lo=None, man_hi=None, seed=None):
    import random

    n_samples = max(1, min(int(count), 500))
    rng_obj = random.Random(seed) if seed is not None else random.Random()

    def _jittered_pool(vals, default_spread):
        if not vals:
            return None
        if len(vals) == 1:
            return (vals, 0.0)
        s = sorted(vals)
        diffs = [s[i + 1] - s[i] for i in range(len(s) - 1)]
        bw = (sum(diffs) / len(diffs)) * 0.5 if diffs else default_spread
        bw = max(bw, default_spread * 0.25)
        return (s, bw)

    rng_pool = _jittered_pool(rng, 0.25)
    out = [(f"── 과거 기반 예상 샘플 ({n_samples}개) ──", None, None, None, None)]
    for i in range(1, n_samples + 1):
        if rng_pool is not None:
            s, bw = rng_pool
            x = round(rng_obj.choice(s) + rng_obj.gauss(0, bw), 3)
        elif man_lo is not None and man_hi is not None:
            x = round(rng_obj.uniform(man_lo, man_hi), 3)
        else:
            x = 0.0
        plan = base * (1 + x / 100)
        amt = round(plan * lwlt / 100)
        out.append((f"샘플 #{i:02d}", x, round(plan), round(lwlt, 3), amt))
    return out


# ═════════════ 나라장터(G2B) API ═════════════
def g2b_call(op, params, base=G2B_BASE_URL, retries=4):
    for hits in range(1, 9):
        try:
            return _g2b_call_once(op, params, base, retries)
        except PerSecond:
            slow_down()
            time.sleep(1 + hits * 0.5)
    raise Fatal(PER_SECOND_MSG)


def _g2b_call_once(op, params, base, retries):
    last = ""
    for attempt in range(retries):
        try:
            throttle()
            r = _SESSION.get(f"{base}/{op}", params=params, timeout=60)
            head = (r.text or "")[:300]
            up = head.upper()
            if "PER_SECOND" in up:
                raise PerSecond()
            if "LIMITED_NUMBER" in up:
                raise Fatal(QUOTA_MSG + "\n\n" + head)
            if any(k in up for k in ("SERVICE_KEY", "SERVICE KEY", "NOT_REGISTERED", "ACCESS DENIED")):
                svc = "입찰공고정보서비스" if base == G2B_BID_BASE_URL else "낙찰정보서비스"
                raise Fatal(f"'{svc}'가 이 서비스키를 '등록되지 않은 키'라고 응답했습니다. [{op}]")
            try:
                return r.json()
            except ValueError:
                last = f"HTTP {r.status_code}: {head.strip()[:150] or '(빈 응답)'}"
        except Fatal:
            raise
        except requests.RequestException as e:
            last = f"연결 오류: {e}"
        if attempt < retries - 1:
            time.sleep(2 ** (attempt + 1))
    raise SoftError(f"서버가 응답하지 않습니다 ({op}): {last}")


def g2b_parse(data):
    resp = data.get("response") or next(
        (v for v in data.values() if isinstance(v, dict) and "header" in v), data
    )
    header = resp.get("header", {}) or {}
    body = resp.get("body") or {}
    items = body.get("items") or []
    if isinstance(items, dict):
        items = items.get("item", [])
    if isinstance(items, dict):
        items = [items]
    total = int(body.get("totalCount", 0) or 0)
    return str(header.get("resultCode", "")), header.get("resultMsg", ""), items, total


def _g2b_fetch_window(op, key, bgn, end, div, code=None, name=None):
    rows, page = [], 1
    while True:
        params = {
            "ServiceKey": key,
            "type": "json",
            "pageNo": page,
            "numOfRows": G2B_ROWS,
            "inqryDiv": div,
            "inqryBgnDt": bgn,
            "inqryEndDt": end,
        }
        if code:
            params["dminsttCd"] = code
        if name:
            params["dminsttNm"] = name
        rc, msg, items, total = g2b_parse(g2b_call(op, params))
        if rc == "03":
            break
        if rc == "07":
            raise RangeError(f"[07] {msg}")
        if rc != "00":
            raise Fatal(f"[{rc}] {msg} (조회구간 {bgn[:8]}~{end[:8]})")
        if total > G2B_MAX_PER_MONTH:
            raise TooManyError(f"구간({bgn[:8]}~{end[:8]}) 결과가 {total}건")
        rows += items
        if not items or len(rows) >= total:
            break
        page += 1
        time.sleep(0.05)
    if code:
        rows = [r for r in rows if not r.get("dminsttCd") or r.get("dminsttCd") == code]
    return rows


def g2b_fetch_month(op, key, bgn, end, div, code=None, name=None):
    t0 = datetime.strptime(bgn, "%Y%m%d%H%M")
    t1 = datetime.strptime(end, "%Y%m%d%H%M")
    span = (t1 - t0).total_seconds() / 86400

    def split():
        mid = t0 + (t1 - t0) / 2
        a = g2b_fetch_month(op, key, bgn, mid.strftime("%Y%m%d%H%M"), div, code, name)
        b = g2b_fetch_month(
            op, key, (mid + timedelta(minutes=1)).strftime("%Y%m%d%H%M"), end, div, code, name
        )
        return a + b

    try:
        return _g2b_fetch_window(op, key, bgn, end, div, code, name)
    except RangeError as e:
        if span <= 1:
            raise Fatal(str(e))
        return split()


def g2b_pick_ord(items, ord_):
    for it in items:
        if str(it.get("bidNtceOrd", "")) == str(ord_):
            return it
    return items[-1] if items else None


def g2b_fetch_notice_extra(key, no, ord_):
    base = {
        "ServiceKey": key,
        "type": "json",
        "pageNo": 1,
        "numOfRows": 10,
        "inqryDiv": "2",
        "bidNtceNo": no,
    }
    out = {"bssamt": None, "lwlt": None, "mthd": ""}
    rc, msg, items, _ = g2b_parse(g2b_call(G2B_OP_BSIS, dict(base), base=G2B_BID_BASE_URL))
    if rc in ("00", "03"):
        it = g2b_pick_ord(items, ord_)
        if it:
            out["bssamt"] = num(it.get("bssamt"))
    rc, msg, items, _ = g2b_parse(g2b_call(G2B_OP_NOTICE, dict(base), base=G2B_BID_BASE_URL))
    if rc in ("00", "03"):
        it = g2b_pick_ord(items, ord_)
        if it:
            out["lwlt"] = num(it.get("sucsfbidLwltRate"))
            out["mthd"] = it.get("sucsfbidMthdNm") or ""
    return out


def split_notice_no(text):
    t = re.sub(r"\s", "", text or "").upper()
    m = re.fullmatch(r"([A-Z0-9]{8,20})(?:-(\d{1,3}))?", t)
    return (m.group(1), m.group(2) or "") if m else (None, "")


def g2b_find_notice(key, no, ord_):
    params = {
        "ServiceKey": key,
        "type": "json",
        "pageNo": 1,
        "numOfRows": 10,
        "inqryDiv": "2",
        "bidNtceNo": no,
    }
    rc, msg, items, _ = g2b_parse(g2b_call(G2B_OP_NOTICE, params, base=G2B_BID_BASE_URL))
    if rc not in ("00", "03"):
        raise Fatal(f"[{rc}] {msg}")
    it = g2b_pick_ord(items, ord_)
    if not it:
        return None
    extra = g2b_fetch_notice_extra(key, no, it.get("bidNtceOrd", "")) or {}
    return {
        "no": no,
        "title": it.get("bidNtceNm") or "",
        "code": it.get("dminsttCd") or "",
        "name": it.get("dminsttNm") or "",
        "bssamt": extra.get("bssamt"),
        "lwlt": extra.get("lwlt"),
    }


ITEM_GROUPS = {
    "김치": ("김치",),
    "우유": ("우유", "유제품"),
    "쌀·곡류": ("쌀", "양곡", "잡곡", "곡류"),
    "축산": ("축산", "육류", "정육", "돼지고기", "소고기", "쇠고기", "닭고기", "계육"),
    "수산": ("수산", "생선", "어패"),
    "농산": ("농산", "야채", "채소", "청과", "과일"),
    "계란": ("계란", "달걀", "난류"),
    "공산품": ("공산품", "가공식품"),
    "두부": ("두부", "콩나물"),
    "빵·떡·간식": ("제과", "제빵", "떡", "간식"),
    "식자재": ("식자재", "식재료", "부식", "주부식", "식품"),
}
_COMMON_WORDS = (
    "긴급", "재공고", "입찰공고", "입찰", "공고", "구매", "구입", "납품",
    "업체", "선정", "단가", "계약", "소액", "수의", "견적", "상반기", "하반기", "분기", "학년도", "년도",
)


def item_groups(title):
    return {g for g, words in ITEM_GROUPS.items() if any(w in title for w in words)}


def _title_bigrams(title):
    t = title
    for w in _COMMON_WORDS:
        t = t.replace(w, " ")
    t = re.sub(r"\d+\s*(년|월|일|차|분)?|[^가-힣A-Za-z]", "", t)
    return {t[i : i + 2] for i in range(len(t) - 1)}


def similar_title(ref, title):
    a, b = item_groups(ref), item_groups(title)
    if a:
        return bool(a & b)
    x, y = _title_bigrams(ref), _title_bigrams(title)
    return bool(x and y) and len(x & y) / len(x | y) >= 0.35


def g2b_find_institutions(key, name):
    q_norm = norm_text(name)
    for op in G2B_USR_OPS:
        found, page = {}, 1
        try:
            while True:
                params = {
                    "ServiceKey": key,
                    "type": "json",
                    "pageNo": page,
                    "numOfRows": 100,
                    "inqryDiv": "1",
                    "dminsttNm": name,
                }
                rc, msg, items, total = g2b_parse(g2b_call(op, params, base=G2B_USR_BASE, retries=1))
                if rc == "03":
                    break
                if rc != "00":
                    raise Fatal(f"[{rc}] {msg}")
                for it in items:
                    cd, nm = it.get("dminsttCd"), it.get("dminsttNm") or ""
                    if cd and q_norm in norm_text(nm):
                        found[cd] = {"name": nm, "cnt": None}
                if not items or page * 100 >= total or page >= 15:
                    break
                page += 1
            return found
        except (Fatal, SoftError):
            continue
    return None


def g2b_parse_openg_corp(text):
    if not text:
        return {}
    parts = str(text).split("^")
    if len(parts) < 5:
        return {"name": parts[0] if parts else ""}
    return {
        "name": parts[0].strip(),
        "biz": parts[1].strip(),
        "ceo": parts[2].strip(),
        "amt": num(parts[3]),
        "rate": num(parts[4]),
    }


def g2b_normalize_openg(it):
    no, od = it.get("bidNtceNo", ""), it.get("bidNtceOrd", "")
    corp = g2b_parse_openg_corp(it.get("opengCorpInfo"))
    res_nm = (it.get("progrsDivCdNm") or it.get("opengRsltNtcCntnts") or "개찰완료").strip()
    return {
        "개찰일시": it.get("opengDt") or "",
        "공고번호": no,
        "차수": od,
        "공고명": it.get("bidNtceNm") or "",
        "수요기관": it.get("dminsttNm") or "",
        "결과": res_nm,
        "참가업체수": num(it.get("prtcptCnum")),
        "낙찰업체": corp.get("name", ""),
        "사업자번호": fmt_biz(corp.get("biz", "")),
        "대표자": corp.get("ceo", ""),
        "낙찰금액": corp.get("amt"),
        "낙찰률(%)": corp.get("rate"),
        "기초금액": None,
        "예정가격": None,
        "범위": None,
        "투찰률_기초": None,
        "투찰률_예정": None,
        "낙찰하한율(%)": None,
        "GAP(%p)": None,
        "낙찰방법": "",
        "단가": False,
        "예산액": None,
        "최종낙찰일": "",
        "_key": (no, od, corp.get("biz") or corp.get("name") or "", it.get("opengDt") or ""),
    }


def g2b_normalize(it):
    no, od = it.get("bidNtceNo", ""), it.get("bidNtceOrd", "")
    return {
        "개찰일시": it.get("rlOpengDt") or "",
        "공고번호": no,
        "차수": od,
        "공고명": it.get("bidNtceNm") or "",
        "수요기관": it.get("dminsttNm") or "",
        "결과": "낙찰",
        "참가업체수": num(it.get("prtcptCnum")),
        "낙찰업체": it.get("bidwinnrNm") or "",
        "사업자번호": it.get("bidwinnrBizno") or "",
        "대표자": it.get("bidwinnrCeoNm") or "",
        "낙찰금액": num(it.get("sucsfbidAmt")),
        "낙찰률(%)": num(it.get("sucsfbidRate")),
        "기초금액": None,
        "예정가격": None,
        "범위": None,
        "투찰률_기초": None,
        "투찰률_예정": None,
        "낙찰하한율(%)": num(it.get("sucsfbidLwltRate")),
        "GAP(%p)": None,
        "낙찰방법": "",
        "단가": False,
        "예산액": None,
        "최종낙찰일": it.get("fnlSucsfDate") or "",
        "_key": (no, od, it.get("bidwinnrBizno") or it.get("bidwinnrNm") or "", it.get("rlOpengDt") or ""),
    }


# ═════════════ 국방전자조달(D2B) API ═════════════
def d2b_call(params, op, retries=3):
    for hits in range(1, 9):
        try:
            return _d2b_call_once(params, op, retries)
        except PerSecond:
            slow_down()
            time.sleep(1 + hits * 0.5)
    raise Fatal(PER_SECOND_MSG)


def _d2b_call_once(params, op, retries):
    for attempt in range(retries):
        try:
            throttle()
            r = _SESSION.get(f"{D2B_BASE_URL}/{op}", params=params, timeout=30)
            root = ET.fromstring(r.text)
            err_msg = root.findtext(".//errMsg") or root.findtext(".//returnAuthMsg")
            if err_msg:
                if "PER_SECOND" in err_msg.upper():
                    raise PerSecond()
                if "LIMITED_NUMBER" in err_msg:
                    raise Fatal(QUOTA_MSG + "\n\n" + err_msg)
                raise Fatal(f"API 서버 오류:\n{err_msg}")
            return root
        except Fatal:
            raise
        except ET.ParseError:
            raise Fatal(f"XML 파싱 실패: {r.text[:200]}")
        except requests.RequestException as e:
            if attempt == retries - 1:
                raise Fatal(f"네트워크 오류: {e}")
            time.sleep(2 * (attempt + 1))


def d2b_parse(root):
    rc = root.findtext(".//resultCode") or ""
    msg = root.findtext(".//resultMsg") or ""
    total = int(root.findtext(".//totalCount") or "0")
    items = [{child.tag: child.text for child in item} for item in root.findall(".//item")]
    return rc, msg, items, total


def d2b_pick(it, *keys):
    for k in keys:
        if it.get(k):
            return it[k]
    return ""


def d2b_item_inst(it):
    code = it.get("orntCode") or ""
    nm = it.get("ornt") or ""
    if not nm:
        for k, v in it.items():
            kl = k.lower()
            if v and "ornt" in kl and not kl.endswith("code"):
                nm = v
                break
    return code, nm


def d2b_fetch_month(key, bgn, end, code=None):
    rows, page = [], 1
    while True:
        params = {
            "serviceKey": key,
            "pageNo": page,
            "numOfRows": D2B_ROWS,
            "opengDateBegin": bgn[:8],
            "opengDateEnd": end[:8],
        }
        if code:
            params["orntCode"] = code
        rc, msg, items, total = d2b_parse(d2b_call(params, D2B_LIST_OP))
        if rc not in ("", "00", "0", "03"):
            raise Fatal(f"[{rc}] {msg}")
        if rc == "03" or not items:
            break
        rows += items
        if len(rows) >= total:
            break
        page += 1
        time.sleep(0.05)
    if code:
        rows = [r for r in rows if not d2b_item_inst(r)[0] or d2b_item_inst(r)[0] == code]
    return rows


def _d2b_params(it, keys, rows=10):
    p = {"pageNo": 1, "numOfRows": rows}
    for k in keys:
        p[k] = it.get(k) or ""
    return p


def d2b_fetch_prtcpt(key, it):
    params = _d2b_params(it, ("dcsNo", "demandYear", "iemNo", "opengDate", "orntCode"), rows=1000)
    params["serviceKey"] = key
    rc, msg, items, total = d2b_parse(d2b_call(params, D2B_PRTCPT_OP))
    if rc not in ("", "00", "0", "03"):
        raise Fatal(f"[{rc}] {msg}")
    win = next((x for x in items if (x.get("bidxNote") or "").strip() == "낙찰"), None)
    if win is None:
        win = next((x for x in items if (x.get("bidnRank") or "").strip() in ("01", "1")), None)
    out = {"n": total or len(items)}
    if win:
        amt, unit = num(win.get("tbidAmnt")), False
        utpr = num(win.get("tbidUtpr"))
        if not amt and utpr:
            amt, unit = utpr, True
        out.update(
            name=win.get("mfkrName") or "",
            biz=win.get("bznsRgnb") or "",
            ceo=win.get("rptrKore") or "",
            amt=amt,
            rate=win.get("bidnRate"),
            unit=unit,
        )
    return out


def d2b_fetch_detail(key, it):
    params = _d2b_params(
        it, ("demandYear", "orntCode", "dcsNo", "iemNo", "opengDate", "pblancNo", "pblancOdr")
    )
    params["serviceKey"] = key
    rc, msg, items, _ = d2b_parse(d2b_call(params, D2B_DETAIL_OP))
    if rc not in ("", "00", "0", "03"):
        raise Fatal(f"[{rc}] {msg}")
    return items[0] if items else {}


def d2b_normalize(it, p=None, d=None):
    p, d = p or {}, d or {}
    is_unit = bool(p.get("unit")) or d.get("untpcSystemTy") == "단가제" or it.get("bidMth") == "단가제"
    meth = " · ".join(
        x for x in (it.get("cntrctMth"), it.get("sucbidrDecsnMth"), "단가제" if is_unit else "") if x
    )
    return {
        "개찰일시": fmt_dt(d2b_pick(it, "opengDt", "opengDate")),
        "공고번호": it.get("pblancNo") or "",
        "차수": it.get("pblancOdr") or "",
        "공고명": it.get("bidNm") or "",
        "수요기관": d2b_item_inst(it)[1],
        "결과": it.get("bidResult") or "",
        "참가업체수": p.get("n") or None,
        "낙찰업체": p.get("name") or d.get("scsbidEntrpsNm") or "",
        "사업자번호": fmt_biz(p.get("biz") or d.get("scsbidEntrpsBsnmRegistNo")),
        "대표자": p.get("ceo") or "",
        "낙찰금액": num(p.get("amt")) or None,
        "낙찰률(%)": num(p.get("rate")) or None,
        "기초금액": num(d.get("bsisPreparPc")),
        "예정가격": None,
        "범위": None,
        "투찰률_기초": None,
        "투찰률_예정": None,
        "낙찰하한율(%)": num(d.get("scsbidLwltRt")),
        "GAP(%p)": None,
        "낙찰방법": meth,
        "단가": is_unit,
        "예산액": num(d.get("budgetAmount")),
        "최종낙찰일": "",
        "_key": (it.get("pblancNo"), it.get("pblancOdr"), it.get("opengDt"), it.get("dcsNo")),
    }


# ═════════════ 엑셀 메모리 버퍼 생성 ═════════════
EXCEL_COLS = [
    "개찰일시", "공고번호", "차수", "공고명", "수요기관", "결과", "낙찰하한율(%)", "기초금액",
    "예산액", "예정가격", "범위", "낙찰금액", "투찰률_기초", "투찰률_예정", "낙찰업체",
    "사업자번호", "대표자", "참가업체수", "낙찰방법", "최종낙찰일",
]
HEADERS = {
    "낙찰하한율(%)": "하한율",
    "예정가격": "예정가격",
    "범위": "범위(%)",
    "투찰률_기초": "기초比(%)",
    "투찰률_예정": "예정比(%)",
    "예산액": "예산금액",
}
EXCEL_WIDTH = {
    "개찰일시": 19, "공고번호": 16, "차수": 6, "공고명": 50, "수요기관": 24, "결과": 8,
    "낙찰하한율(%)": 13, "기초금액": 16, "예산액": 16, "예정가격": 16, "범위": 9, "낙찰금액": 16,
    "투찰률_기초": 12, "투찰률_예정": 12, "낙찰업체": 24, "사업자번호": 15, "대표자": 12,
    "참가업체수": 10, "낙찰방법": 22, "최종낙찰일": 14,
}
EXCEL_FMT = {
    "낙찰금액": "#,##0", "기초금액": "#,##0", "예산액": "#,##0", "예정가격": "#,##0",
    "범위": "+0.000;-0.000;0.000",
    "낙찰하한율(%)": "0.000", "투찰률_기초": "0.000", "투찰률_예정": "0.000",
}


def build_excel_bytes(rows, system="g2b"):
    cols = [
        c
        for c in EXCEL_COLS
        if not (c == "예산액" and system != "d2b")
        and not (c == "최종낙찰일" and system != "g2b")
    ]
    rows = sorted(rows, key=lambda r: r["개찰일시"], reverse=True)
    wb = Workbook()
    head_font, head_fill = Font(bold=True), PatternFill("solid", fgColor="DDEBF7")

    ws = wb.active
    ws.title = "개찰결과"
    ws.append([HEADERS.get(c, c) for c in cols])
    for r in rows:
        ws.append([r.get(c) for c in cols])
    for i, c in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = EXCEL_WIDTH.get(c, 14)
        if c in EXCEL_FMT:
            for row in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                v = row[0].value
                row[0].number_format = (
                    "#,##0.00"
                    if EXCEL_FMT[c] == "#,##0" and isinstance(v, float) and not v.is_integer()
                    else EXCEL_FMT[c]
                )

    agg = {}
    for r in rows:
        if not r["낙찰업체"]:
            continue
        a = agg.setdefault((r["낙찰업체"], r["사업자번호"]), {"n": 0, "sum": 0, "rb": [], "rp": []})
        a["n"] += 1
        if not r.get("단가"):
            a["sum"] += r["낙찰금액"] or 0
        if r.get("투찰률_기초") is not None:
            a["rb"].append(r["투찰률_기초"])
        if r.get("투찰률_예정") is not None:
            a["rp"].append(r["투찰률_예정"])
    ws2 = wb.create_sheet("업체별요약")
    ws2.append(["낙찰업체", "사업자번호", "낙찰건수", "낙찰금액합계", "평균 기초比(%)", "평균 예정比(%)"])
    avg = lambda v: round(sum(v) / len(v), 3) if v else None
    for (nm, biz), a in sorted(agg.items(), key=lambda kv: (-kv[1]["n"], -kv[1]["sum"])):
        ws2.append([nm, biz, a["n"], a["sum"], avg(a["rb"]), avg(a["rp"])])
    for i, w in enumerate([28, 15, 10, 18, 18, 18], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    for row in ws2.iter_rows(min_row=2):
        row[3].number_format = "#,##0"
        row[4].number_format = "0.000"
        row[5].number_format = "0.000"

    for sheet in (ws, ws2):
        for c in sheet[1]:
            c.font, c.fill = head_font, head_fill
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def build_calc_excel_bytes(base, lwlt, calc_rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "예상투찰금액"
    ws.append(["기초금액", base, "낙찰하한율(%)", lwlt])
    ws.append([])
    ws.append(["구분", "범위(%)", "예정가격", "적용률(%)", "예상 투찰금액"])
    for c in ws[3]:
        c.font, c.fill = Font(bold=True), PatternFill("solid", fgColor="DDEBF7")
    for r in calc_rows:
        ws.append(
            [
                r[0],
                None if r[1] is None else round(r[1], 3),
                r[2],
                None if r[3] is None else round(r[3], 3),
                r[4],
            ]
        )
    for i, wd in enumerate((32, 10, 16, 12, 18), 1):
        ws.column_dimensions[get_column_letter(i)].width = wd
    for row in ws.iter_rows(min_row=4, min_col=3, max_col=5):
        for c in (row[0], row[2]):
            c.number_format = "#,##0"
    ws["B1"].number_format = "#,##0"
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ═════════════ 세션 상태 초기화 ═════════════
def init_state():
    defaults = {
        "all_rows": [],
        "inst_results": [],
        "cur_code": "",
        "cur_name": "",
        "ref_title": "",
        "ref_info": None,
        "calc_base": "",
        "calc_lwlt": "",
        "calc_last": [],
        "extra_cache_g2b": {},
        "d2b_cache": {},
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


init_state()

# ═════════════ 사이드바 (시스템·서비스키·설정) ═════════════
with st.sidebar:
    st.title("⚙️ 조회 설정")
    sys_key = st.radio(
        "조달 시스템 선택",
        options=list(SYSTEMS.keys()),
        format_func=lambda k: SYSTEMS[k]["label"],
    )
    meta = SYSTEMS[sys_key]

    default_env_key = os.environ.get("G2B_SERVICE_KEY", "")
    service_key_input = st.text_input(
        "공공데이터포털 서비스키 (Decoding)",
        value=default_env_key,
        type="password",
        help="환경변수 G2B_SERVICE_KEY가 있으면 자동으로 불러옵니다.",
    )
    conc = st.slider("동시 호출 수", min_value=1, max_value=10, value=4)
    st.caption(f"💡 {meta['hint']}")

# ═════════════ 메인 화면 ═════════════
st.title(f"📊 공공조달 통합 낙찰결과 조회 — {meta['label']}")

tab_search, tab_calc, tab_graph = st.tabs(["① 조회 및 결과 내 검색", "② 예상금액 계산", "③ 범위(%) 그래프"])

# ──────────────────────────────────────────
# TAB 1: 조회 및 결과 내 검색
# ──────────────────────────────────────────
with tab_search:
    with st.expander("기관(부대)명으로 코드 찾기", expanded=False):
        c1, c2, c3 = st.columns([3, 1.5, 1])
        inst_name = c1.text_input(meta["name_label"], placeholder="두 글자 이상 입력")
        search_months = c2.number_input("검색 범위(개월)", min_value=1, max_value=120, value=meta["months"])
        btn_find_inst = c3.button("기관 검색", use_container_width=True)

        if btn_find_inst:
            key = clean_key(service_key_input)
            if not key:
                st.warning("사이드바에 서비스키를 입력해 주세요.")
            elif len(inst_name.strip()) < 2:
                st.warning("이름을 두 글자 이상 입력해 주세요.")
            else:
                found = {}
                with st.spinner(f"'{inst_name}' 검색 중..."):
                    try:
                        if sys_key == "g2b":
                            quick = g2b_find_institutions(key, inst_name.strip())
                            if quick:
                                found = quick
                            else:
                                wins = span_windows(int(search_months) * 30, 7)
                                q_norm = norm_text(inst_name.strip())
                                with ThreadPoolExecutor(max_workers=conc) as ex:
                                    futs = [
                                        ex.submit(
                                            g2b_fetch_month,
                                            G2B_OPERATION,
                                            key,
                                            w[0],
                                            w[1],
                                            "2",
                                            None,
                                            inst_name.strip(),
                                        )
                                        for w in wins
                                    ]
                                    for f in futs:
                                        for r in f.result():
                                            cd, nm = r.get("dminsttCd"), r.get("dminsttNm") or ""
                                            if cd and q_norm in norm_text(nm):
                                                found.setdefault(cd, {"name": nm, "cnt": 0})["cnt"] += 1
                        else:
                            wins = month_windows(int(search_months))
                            q_norm = norm_text(inst_name.strip())
                            with ThreadPoolExecutor(max_workers=conc) as ex:
                                futs = [ex.submit(d2b_fetch_month, key, w[0], w[1], None) for w in wins]
                                for f in futs:
                                    for r in f.result():
                                        cd, nm = d2b_item_inst(r)
                                        if nm and q_norm in norm_text(nm):
                                            found.setdefault(cd or nm, {"name": nm, "cnt": 0})["cnt"] += 1
                        st.session_state["inst_results"] = [
                            {"코드": cd, "기관명": v["name"], "건수": "-" if v["cnt"] is None else v["cnt"]}
                            for cd, v in sorted(found.items(), key=lambda kv: (-(kv[1]["cnt"] or 0), kv[1]["name"]))
                        ]
                        st.success(f"검색 완료: {len(st.session_state['inst_results'])}곳")
                    except Exception as e:
                        st.error(f"검색 오류: {e}")

        if st.session_state["inst_results"]:
            st.dataframe(pd.DataFrame(st.session_state["inst_results"]), use_container_width=True, hide_index=True)

    st.markdown("---")
    col_a, col_b, col_c, col_d = st.columns([2, 1, 1.4, 1.4])
    code_input = col_a.text_input(
        meta["code_label"], value=st.session_state["cur_code"], placeholder="예: Z015076"
    )
    years = col_b.number_input("조회 기간(년)", min_value=1, max_value=20, value=meta["years"])
    div_label = col_c.selectbox("날짜 기준", list(DIV_CHOICES.keys()), disabled=(sys_key != "g2b"))
    want_extra = col_d.checkbox("기초·하한율 추가조회", value=True, help=meta["extra_text"])

    col_n1, col_n2 = st.columns([3, 1])
    notice_input = col_n1.text_input(
        "공고번호로 찾기 (나라장터 물품)", placeholder="예: R26BK01884449-000", disabled=(sys_key != "g2b")
    )
    btn_notice = col_n2.button("공고번호로 과거 내역 조회", use_container_width=True, disabled=(sys_key != "g2b"))
    btn_start = st.button("🚀 낙찰·개찰결과 조회 시작", type="primary")


    def run_fetch(target_code, ref=None):
        key = clean_key(service_key_input)
        if not key:
            st.warning("사이드바에 서비스키를 입력해 주세요.")
            return
        if not re.fullmatch(r"[A-Za-z0-9]{3,12}", target_code):
            st.warning("올바른 기관코드를 입력해 주세요.")
            return

        st.session_state["cur_code"] = target_code
        st.session_state["ref_info"] = ref
        st.session_state["ref_title"] = ref["title"] if ref else ""
        if ref:
            if ref.get("bssamt") is not None:
                st.session_state["calc_base"] = f"{int(ref['bssamt']):,}"
            if ref.get("lwlt") is not None:
                st.session_state["calc_lwlt"] = fmt_rate(ref["lwlt"])

        prog = st.progress(0, text="조회 준비 중...")
        collected = []
        seen = set()

        try:
            if sys_key == "g2b":
                div = DIV_CHOICES[div_label]
                wins = span_windows(int(years) * 365, 7)

                def fetch_both(w):
                    scs = g2b_fetch_month(G2B_OPERATION, key, w[0], w[1], div, code=target_code)
                    scs_norm = [g2b_normalize(it) for it in scs]
                    scs_notices = {(r["공고번호"], r["차수"]) for r in scs_norm if r["공고번호"]}
                    try:
                        opg = g2b_fetch_month(G2B_OPENG_OP, key, w[0], w[1], div, code=target_code)
                        opg_norm = [g2b_normalize_openg(it) for it in opg]
                        opg_only = [r for r in opg_norm if (r["공고번호"], r["차수"]) not in scs_notices]
                    except Exception:
                        opg_only = []
                    return scs_norm + opg_only

                with ThreadPoolExecutor(max_workers=conc) as ex:
                    futs = [ex.submit(fetch_both, w) for w in wins]
                    for i, f in enumerate(futs, 1):
                        for r in f.result():
                            if r["_key"] in seen:
                                continue
                            seen.add(r["_key"])
                            calc_gap(r)
                            calc_plan_price(r)
                            calc_range(r)
                            calc_bid_rates(r)
                            collected.append(r)
                        prog.progress(i / len(wins), text=f"조회 중... ({i}/{len(wins)}구간, 누적 {len(collected)}건)")

                if want_extra and collected:
                    cache = st.session_state["extra_cache_g2b"]
                    todo = list({(r["공고번호"], r["차수"]) for r in collected if f"{r['공고번호']}-{r['차수']}" not in cache})
                    if todo:
                        prog_ex = st.progress(0, text=f"기초금액·하한율 추가 조회 중 (0/{len(todo)}건)...")
                        with ThreadPoolExecutor(max_workers=conc) as ex:
                            futs = {ex.submit(g2b_fetch_notice_extra, key, k[0], k[1]): k for k in todo}
                            done = 0
                            for fut in futs:
                                k = futs[fut]
                                try:
                                    cache[f"{k[0]}-{k[1]}"] = fut.result()
                                except Exception:
                                    pass
                                done += 1
                                prog_ex.progress(done / len(todo), text=f"기초금액·하한율 추가 조회 중 ({done}/{len(todo)}건)...")
                    for r in collected:
                        res = cache.get(f"{r['공고번호']}-{r['차수']}")
                        if res:
                            r["기초금액"] = res.get("bssamt")
                            if res.get("lwlt") is not None:
                                r["낙찰하한율(%)"] = res["lwlt"]
                            r["낙찰방법"] = res.get("mthd") or ""
                            calc_gap(r)
                            calc_range(r)
                            calc_bid_rates(r)
            else:
                wins = chunk_windows(int(years) * 12, 12)
                for i, w in enumerate(wins, 1):
                    raw_rows = d2b_fetch_month(key, w[0], w[1], code=target_code)
                    for it in raw_rows:
                        p, d = {}, {}
                        if it.get("bidResult") == "낙찰":
                            try:
                                p = d2b_fetch_prtcpt(key, it)
                            except Exception:
                                pass
                            if want_extra:
                                try:
                                    d = d2b_fetch_detail(key, it)
                                except Exception:
                                    pass
                        r = d2b_normalize(it, p, d)
                        if r["_key"] in seen:
                            continue
                        seen.add(r["_key"])
                        calc_gap(r)
                        calc_plan_price(r)
                        calc_range(r)
                        calc_bid_rates(r)
                        collected.append(r)
                    prog.progress(i / len(wins), text=f"D2B 조회 중... ({i}/{len(wins)}구간, 누적 {len(collected)}건)")

            collected.sort(key=lambda r: r["개찰일시"], reverse=True)
            st.session_state["all_rows"] = collected
            nm = next((r.get("수요기관") for r in collected if r.get("수요기관")), "")
            st.session_state["cur_name"] = nm
            prog.progress(1.0, text=f"조회 완료 — 총 {len(collected)}건")
        except Exception as e:
            st.error(f"조회 중 오류 발생: {e}")


    if btn_notice:
        no, ord_ = split_notice_no(notice_input)
        key = clean_key(service_key_input)
        if not key:
            st.warning("사이드바에 서비스키를 입력해 주세요.")
        elif not no:
            st.warning("공고번호를 확인해 주세요. (예: R26BK01884449-000)")
        else:
            with st.spinner(f"{no} 공고 확인 중..."):
                try:
                    info = g2b_find_notice(key, no, ord_)
                    if not info or not info["code"]:
                        st.warning(f"{no}: 물품 공고에서 찾지 못했거나 수요기관코드가 없습니다.")
                    else:
                        run_fetch(info["code"], ref=info)
                except Exception as e:
                    st.error(f"공고 확인 실패: {e}")

    if btn_start:
        run_fetch(code_input.strip(), ref=None)

    if st.session_state["ref_info"]:
        ref = st.session_state["ref_info"]
        b_txt = f"{fmt_price(ref['bssamt'])}원" if ref.get("bssamt") is not None else "미공개"
        l_txt = f"{fmt_rate(ref['lwlt'])}%" if ref.get("lwlt") is not None else "-"
        st.info(f"기준 공고: **{ref['title']}** | {ref['name']} | 기초금액 {b_txt} | 하한율 {l_txt}")

    # 결과 내 검색 및 필터
    f_col1, f_col2 = st.columns([3, 1.5])
    kw = f_col1.text_input("결과 내 공고명 검색", placeholder="예: 식자재, 김치")
    only_similar = f_col2.checkbox(
        "같은 품목 공고만 보기", value=bool(st.session_state["ref_title"]), disabled=not st.session_state["ref_title"]
    )

    filtered_rows = []
    for r in st.session_state["all_rows"]:
        title = str(r.get("공고명", ""))
        if kw.strip() and kw.strip().lower() not in title.lower():
            continue
        if st.session_state["ref_title"] and only_similar and not similar_title(st.session_state["ref_title"], title):
            continue
        filtered_rows.append(r)

    if filtered_rows:
        win = sum(1 for r in filtered_rows if r["결과"] in ("낙찰", "개찰완료"))
        fail = sum(1 for r in filtered_rows if r["결과"] == "유찰")
        amt = sum(r["낙찰금액"] or 0 for r in filtered_rows if not r.get("단가"))
        rb_vals = [r["투찰률_기초"] for r in filtered_rows if r.get("투찰률_기초") is not None]
        rp_vals = [r["투찰률_예정"] for r in filtered_rows if r.get("투찰률_예정") is not None]

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("표시 건수", f"{len(filtered_rows):,}건" + (f" (낙찰 {win} / 유찰 {fail})" if fail else ""))
        m2.metric("낙찰금액 합계", f"{int(amt):,}원")
        m3.metric("평균 기초比", f"{sum(rb_vals)/len(rb_vals):.3f}%" if rb_vals else "-")
        m4.metric("평균 예정比", f"{sum(rp_vals)/len(rp_vals):.3f}%" if rp_vals else "-")

        excel_bytes = build_excel_bytes(filtered_rows, sys_key)
        safe_nm = re.sub(r'[\\/:*?"<>|]', "", st.session_state["cur_name"] or "")
        st.download_button(
            label="📥 엑셀로 저장 (.xlsx)",
            data=excel_bytes,
            file_name=f"{meta['file_prefix']}_낙찰결과_{st.session_state['cur_code']}{'_' + safe_nm if safe_nm else ''}_{datetime.now():%Y%m%d}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        display_data = []
        for r in filtered_rows:
            no = f"{r['공고번호']}-{r['차수']}" if r["차수"] != "" else r["공고번호"]
            display_data.append(
                {
                    "개찰일시": r["개찰일시"],
                    "공고번호": no,
                    "공고명": r["공고명"],
                    "결과": r["결과"],
                    "하한율": fmt_rate(r["낙찰하한율(%)"]),
                    "기초금액": fmt_price(r["기초금액"]),
                    "예정가격": fmt_price(r.get("예정가격")),
                    "범위": fmt_pct(r.get("범위")),
                    "낙찰금액": fmt_price(r["낙찰금액"]),
                    "기초比(%)": fmt_rate(r.get("투찰률_기초")),
                    "예정比(%)": fmt_rate(r.get("투찰률_예정")),
                    "낙찰업체": r["낙찰업체"],
                    "참가업체수": r["참가업체수"],
                    "낙찰방법": r["낙찰방법"],
                }
            )
        st.dataframe(pd.DataFrame(display_data), use_container_width=True, hide_index=True)
    elif st.session_state["all_rows"]:
        st.info("검색 조건에 맞는 결과가 없습니다.")
    else:
        st.info("사이드바에 서비스키를 입력하고 기관코드 또는 공고번호로 조회해 주세요.")

# ──────────────────────────────────────────
# TAB 2: 예상금액 계산
# ──────────────────────────────────────────
with tab_calc:
    st.subheader("예상 투찰금액 계산")
    c1, c2 = st.columns(2)
    base_str = c1.text_input("기초금액 (원)", value=st.session_state["calc_base"], placeholder="예: 2,478,300")
    lwlt_str = c2.text_input("낙찰하한율 (%)", value=st.session_state["calc_lwlt"], placeholder="예: 84.245")

    r1, r2, r3, r4 = st.columns(4)
    lo_str = r1.text_input("수기 범위 시작", value="-1.500")
    hi_str = r2.text_input("수기 범위 끝", value="1.500")
    step_str = r3.text_input("간격", value="0.25")
    recent_n = r4.number_input("과거 최근 N건 (0=전부)", min_value=0, max_value=1000, value=0)

    s1, s2, s3 = st.columns([1, 1, 2])
    sample_cnt = s1.number_input("예상 N개 뽑기", min_value=1, max_value=500, value=4)
    manual_pct_str = s2.text_input("수기 직접 입력 (예: 5 / -5)", value="")

    b1, b2, b3 = st.columns(3)
    click_calc = b1.button("📐 시나리오 계산", use_container_width=True)
    click_sample = b2.button("🎲 N개 뽑기", use_container_width=True)
    click_manual = b3.button("✍️ 수기 투찰가 계산", use_container_width=True)

    base_val = num(re.sub(r"[원,\s]", "", base_str))
    try:
        lwlt_val = parse_pct(lwlt_str)
    except ValueError:
        lwlt_val = None

    if click_calc:
        try:
            lo, hi = parse_pct(lo_str), parse_pct(hi_str)
            step = parse_pct(step_str) or 0.25
            if not base_val or lwlt_val is None:
                st.warning("기초금액과 낙찰하한율을 입력해 주세요.")
            elif (lo is None) != (hi is None) or (lo is not None and lo > hi):
                st.warning("수기 범위는 작은 값 ~ 큰 값 두 칸을 모두 입력해 주세요.")
            else:
                ok, rng, gap = past_stats(filtered_rows, int(recent_n))
                st.session_state["calc_last"] = estimate_lines(base_val, lwlt_val, ok, rng, gap, lo, hi, step)
        except ValueError:
            st.warning("숫자 형식을 확인해 주세요.")

    if click_sample:
        try:
            lo, hi = parse_pct(lo_str), parse_pct(hi_str)
            if not base_val or lwlt_val is None:
                st.warning("기초금액과 낙찰하한율을 입력해 주세요.")
            else:
                ok, rng, gap = past_stats(filtered_rows, int(recent_n))
                st.session_state["calc_last"] = sample_estimates(
                    base_val, lwlt_val, ok, rng, gap, int(sample_cnt), man_lo=lo, man_hi=hi
                )
        except ValueError:
            st.warning("숫자 형식을 확인해 주세요.")

    if click_manual:
        try:
            pct = parse_pct(manual_pct_str)
            if not base_val or lwlt_val is None or pct is None:
                st.warning("기초금액·낙찰하한율·수기 직접 입력 값을 확인해 주세요.")
            else:
                plan = base_val * (1 + pct / 100)
                amt = round(plan * lwlt_val / 100)
                st.session_state["calc_last"] = [(f"수기 입력 ({pct:+.3f}%)", pct, round(plan), round(lwlt_val, 3), amt)]
                st.success(f"계산식: {fmt_amt(base_val)} × (1 {pct:+.3f}%) × {lwlt_val:g}% = **{fmt_amt(amt)}원**")
        except ValueError:
            st.warning("숫자 형식을 확인해 주세요.")

    if st.session_state["calc_last"]:
        calc_df = pd.DataFrame(
            [
                {
                    "구분": lb,
                    "범위": fmt_pct(x),
                    "예정가격": fmt_amt(plan),
                    "적용률": fmt_rate(rate),
                    "예상 투찰금액": fmt_amt(amt),
                }
                for lb, x, plan, rate, amt in st.session_state["calc_last"]
            ]
        )
        st.dataframe(calc_df, use_container_width=True, hide_index=True)

        if base_val and lwlt_val is not None:
            st.download_button(
                label="📥 예상금액 엑셀 저장 (.xlsx)",
                data=build_calc_excel_bytes(base_val, lwlt_val, st.session_state["calc_last"]),
                file_name=f"예상투찰금액_{datetime.now():%Y%m%d}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

    st.caption(
        "※ 범위(%)는 기초금액 대비 (+, -) 편차이며, 예정가격 = 기초금액 × (1 + 범위/100), "
        "적용률 = 낙찰하한율, 예상 투찰금액 = 예정가격 × 적용률/100 으로 계산한 참고용입니다."
    )

# ──────────────────────────────────────────
# TAB 3: 범위(%) 그래프
# ──────────────────────────────────────────
with tab_graph:
    st.subheader("낙찰 범위(%) 추이 그래프")
    pts = [r for r in filtered_rows if r.get("범위") is not None]
    if not pts:
        st.info("범위(%)가 계산된 낙찰/개찰결과 데이터가 없습니다. 먼저 ① 탭에서 조회해 주세요.")
    else:
        pts.sort(key=lambda r: r.get("개찰일시", ""))
        xs = [float(r["범위"]) for r in pts]
        avg_v = sum(xs) / len(xs)
        g1, g2, g3, g4 = st.columns(4)
        g1.metric("표시 건수", f"{len(pts)}건")
        g2.metric("평균 범위", f"{avg_v:+.3f}")
        g3.metric("최소 범위", f"{min(xs):+.3f}")
        g4.metric("최대 범위", f"{max(xs):+.3f}")

        chart_df = pd.DataFrame(
            {
                "개찰일시": [r.get("개찰일시", "") for r in pts],
                "범위": xs,
                "평균": [round(avg_v, 3)] * len(pts),
                "0기준선": [0.0] * len(pts),
                "낙찰금액": [fmt_price(r.get("낙찰금액")) for r in pts],
                "낙찰업체": [r.get("낙찰업체", "") for r in pts],
                "공고명": [r.get("공고명", "") for r in pts],
            }
        )
        st.line_chart(chart_df.set_index("개찰일시")[["범위", "평균", "0기준선"]])
        st.dataframe(chart_df[["개찰일시", "범위", "낙찰금액", "낙찰업체", "공고명"]], use_container_width=True, hide_index=True)
