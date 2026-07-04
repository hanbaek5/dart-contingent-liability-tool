# -*- coding: utf-8 -*-
"""
DART 우발채무 조회 웹앱 v6 (Streamlit)
========================================

[v6 = v5 + 배포/데모 대응]
  추가: API 키를 st.secrets(클라우드 배포 시) 또는 환경변수(로컬 실행 시) 순으로
        자동으로 찾아 기본값으로 채움 → 동료가 키를 몰라도 회사명만 넣고
        "조회 실행"만 누르면 바로 써볼 수 있음 (사내 교육과제 "웹앱/도구" 유형 요건 대응)
        키가 전혀 없는 환경(로컬 최초 실행 등)에서는 기존처럼 직접 입력 가능,
        st.secrets 미설정 시 발생하는 예외를 잡아 로컬 실행도 그대로 동작

[v4 = v2 안전장치 + v3 제안 4건 반영·수정]
  반영(v3 제안):
    1. 엑셀 다운로드 — 보고서별 시트 분리 + 발췌텍스트 통합 시트 추가
    2. 통신 Retry — urllib3 Retry(지수 백오프, 429/5xx) HTTPAdapter 마운트
    3. 은닉 태그(display:none) 제거 — 파싱 직후 1회 적용(텍스트/표 발췌 모두 일관 반영)
    4. NaN 렌더링 — 화면 na_rep="", HTML fillna(""), 엑셀은 빈 셀
  수정(v3 결함):
    - 엑셀: writer.book.create_sheet 혼용 제거(판다스 버전 간 시트 중복 버그)
            → 캡션도 to_excel로 기록. 시트명 31자 제한 + 충돌 시 자동 고유화
    - 은닉 태그 제거 시점을 read_dart_xml 직후로 이동(v3는 표 추출에만 적용돼 비일관)
  복원(v3에서 누락된 안전장치):
    - 공시목록 테이블 표시, DART 원문 바로가기 링크, 회사명 유사후보 안내,
      "빈칸=원문 미기재" 캡션, HTML 리포트 원문대조 경고 푸터, 발췌 없음 안내

[실행법]
  pip install streamlit requests beautifulsoup4 lxml pandas openpyxl
  streamlit run dart_web_app_v4.py
"""

import io
import os
import re
import html
import zipfile
import datetime as dt
from pathlib import Path

import numpy as np
import requests
import pandas as pd
import streamlit as st
from bs4 import BeautifulSoup
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

BASE = "https://opendart.fss.or.kr/api"
REPORT_TYPES = {"A001": "사업보고서", "A002": "반기보고서", "A003": "분기보고서"}
DEFAULT_KEYWORDS = ["우발채무", "우발부채", "지급보증", "채무보증", "약정사항", "담보제공", "보증제공"]
# 표 판정용 확장 키워드 — 실측 결과 PF 종합표/세부내역/책임준공/소송 표에는
# 위 기본 키워드가 셀 텍스트에 없어 누락됨 (포스코이앤씨 2026.03 분기보고서 검증)
DEFAULT_TABLE_KEYWORDS = DEFAULT_KEYWORDS + ["책임준공", "채무인수", "자금보충", "신용보강", "소송", "중도금대출", "연대보증", "보증한도"]
WORK_DIR = Path("./dart_work")
WORK_DIR.mkdir(exist_ok=True)

st.set_page_config(page_title="DART 우발채무 조회 v6", layout="wide", page_icon="📑")


def _get_default_api_key() -> str:
    """API 키 자동 탐색: ① Streamlit Secrets(클라우드 배포 시 관리자가 등록) →
    ② 환경변수 DART_API_KEY(로컬 실행 시) → ③ 없으면 빈 문자열(직접 입력 유도).
    st.secrets는 secrets.toml이 없는 로컬 환경에서 접근 시 예외를 던지므로 반드시 감싸야 함
    (출처: Streamlit 공식 문서 — Secrets management)."""
    try:
        if "DART_API_KEY" in st.secrets:
            return st.secrets["DART_API_KEY"]
    except Exception:
        pass
    return os.environ.get("DART_API_KEY", "")


# ──────────────────────────────────────────────────────────────
# 통신 계층 (Retry 적용)
# ──────────────────────────────────────────────────────────────
def _session() -> requests.Session:
    s = requests.Session()
    s.headers.update({"User-Agent": "Mozilla/5.0 (DART contingent-liab viewer v6)"})
    retries = Retry(total=3, backoff_factor=0.5,
                    status_forcelist=[429, 500, 502, 503, 504])
    s.mount("https://", HTTPAdapter(max_retries=retries))
    return s


@st.cache_data(show_spinner="기업 고유번호 목록 로드 중...", ttl=86400)
def load_corp_map(api_key: str) -> dict:
    cache = WORK_DIR / "CORPCODE.xml"
    if not cache.exists():
        r = _session().get(f"{BASE}/corpCode.xml", params={"crtfc_key": api_key}, timeout=60)
        r.raise_for_status()
        if r.content[:2] != b"PK":
            raise RuntimeError(f"corpCode 응답 오류(키 확인 필요): {r.text[:300]}")
        with zipfile.ZipFile(io.BytesIO(r.content)) as z:
            z.extractall(WORK_DIR)
    soup = BeautifulSoup(cache.read_text(encoding="utf-8"), "lxml-xml")
    return {
        it.find("corp_name").text.strip(): it.find("corp_code").text.strip()
        for it in soup.find_all("list")
        if it.find("corp_name") and it.find("corp_code")
    }


@st.cache_data(show_spinner=False, ttl=3600)
def fetch_report_list(api_key: str, corp_code: str, years: int, types: tuple) -> pd.DataFrame:
    end = dt.date.today()
    bgn = end.replace(year=end.year - years)
    rows = []
    for ty in types:
        page = 1
        while True:
            r = _session().get(
                f"{BASE}/list.json",
                params={
                    "crtfc_key": api_key, "corp_code": corp_code,
                    "bgn_de": bgn.strftime("%Y%m%d"), "end_de": end.strftime("%Y%m%d"),
                    "pblntf_detail_ty": ty, "page_no": page, "page_count": 100,
                },
                timeout=30,
            )
            data = r.json()
            if data.get("status") == "013":
                break
            if data.get("status") != "000":
                st.warning(f"list.json 오류 status={data.get('status')} {data.get('message')}")
                break
            rows.extend(data.get("list", []))
            if page >= int(data.get("total_page", 1)):
                break
            page += 1
    if not rows:
        return pd.DataFrame()
    df = pd.DataFrame(rows)
    keep = [c for c in ["corp_name", "report_nm", "rcept_no", "rcept_dt"] if c in df.columns]
    return df[keep].drop_duplicates("rcept_no").sort_values("rcept_dt", ascending=False).reset_index(drop=True)


@st.cache_data(show_spinner=False, ttl=86400)
def download_document(api_key: str, rcept_no: str) -> list[str]:
    out_dir = WORK_DIR / rcept_no
    out_dir.mkdir(exist_ok=True)
    if not list(out_dir.glob("*.xml")):
        r = _session().get(
            f"{BASE}/document.xml",
            params={"crtfc_key": api_key, "rcept_no": rcept_no},
            timeout=120,
        )
        if r.content[:2] != b"PK":
            st.warning(f"{rcept_no}: 원문이 zip이 아님 → {r.text[:150]}")
            return []
        with zipfile.ZipFile(io.BytesIO(r.content)) as z:
            z.extractall(out_dir)
    return [str(p) for p in sorted(out_dir.glob("*.xml"))]


def clean_hidden_tags(soup: BeautifulSoup) -> None:
    """DART 원문 내 display:none 은닉 태그 제거.
    파싱 직후 1회 적용 → 텍스트 발췌/표 추출 모두 동일 기준(화면 표시분)으로 처리."""
    for hidden in soup.find_all(style=re.compile(r"display\s*:\s*none", re.I)):
        hidden.decompose()


def read_dart_xml(path: str) -> BeautifulSoup:
    raw = Path(path).read_bytes()
    for enc in ("utf-8", "euc-kr", "cp949"):
        try:
            soup = BeautifulSoup(raw.decode(enc), "lxml")
            break
        except UnicodeDecodeError:
            continue
    else:
        soup = BeautifulSoup(raw.decode("utf-8", errors="ignore"), "lxml")
    clean_hidden_tags(soup)
    return soup


# ──────────────────────────────────────────────────────────────
# 표 정제 로직
# ──────────────────────────────────────────────────────────────
FOOTNOTE_RE = re.compile(r"\(\s*주\s*\d*\s*\)")
PAREN_NEG_RE = re.compile(r"^\(\s*[\d,.\s]+\s*\)$")
UNIT_RE = re.compile(r"\(\s*단위\s*[::]\s*([^)]+)\)")


def _dedup_columns(cols: list[str]) -> list[str]:
    seen, out = {}, []
    for c in cols:
        if c in seen:
            seen[c] += 1
            out.append(f"{c}.{seen[c]}")
        else:
            seen[c] = 0
            out.append(c)
    return out


def _to_number(x):
    if not isinstance(x, str) or not x.strip():
        return np.nan
    s = FOOTNOTE_RE.sub("", x).strip()
    neg = False
    if s.startswith(("△", "▲")):
        neg, s = True, s[1:].strip()
    if PAREN_NEG_RE.match(s):
        neg, s = True, s.strip("()").strip()
    s = s.replace(",", "")
    try:
        v = float(s)
        return -v if neg else v
    except ValueError:
        return np.nan


def clean_dart_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    df = df.dropna(how="all").dropna(axis=1, how="all")
    if df.empty:
        return df

    # 헤더 승격: pd.read_html이 <th> 없는 표를 만나면 컬럼이 0,1,2...가 됨.
    # 첫 행이 전부 비수치 텍스트면 그 행을 헤더로 승격 (실측: 헤더 '0','1' 노이즈 표 방지)
    if not isinstance(df.columns, pd.MultiIndex) and all(
        isinstance(c, (int, np.integer)) or (isinstance(c, str) and c.isdigit())
        for c in df.columns
    ):
        first = df.iloc[0].astype(str)
        if len(df) > 1 and not first.str.replace(",", "").str.replace(".", "").str.strip().str.isdigit().any():
            df.columns = [str(v).strip() for v in df.iloc[0]]
            df = df.iloc[1:]

    if isinstance(df.columns, pd.MultiIndex):
        new_cols = []
        for col in df.columns:
            levels = [str(l).strip() for l in col if "Unnamed" not in str(l) and pd.notnull(l)]
            uniq = list(dict.fromkeys(levels))
            new_cols.append("_".join(uniq) if uniq else "미정의")
        df.columns = new_cols
    else:
        df.columns = [str(c).strip() for c in df.columns]
    df.columns = _dedup_columns(list(df.columns))

    def sanitize(val):
        if pd.isnull(val):
            return np.nan
        return re.sub(r"\s+", " ", str(val).replace("\n", " ")).strip()

    df = df.map(sanitize) if hasattr(df, "map") else df.applymap(sanitize)

    for col in df.columns:
        probe = df[col].replace({"": np.nan, "-": np.nan, "─": np.nan, "－": np.nan})
        numeric = probe.apply(lambda x: _to_number(x) if isinstance(x, str) else x)
        valid = probe.notnull().sum()
        if valid > 0 and pd.Series(numeric).notnull().sum() / valid > 0.5:
            df[col] = numeric

    return df.reset_index(drop=True)


def filter_summary_rows(df: pd.DataFrame, keywords: list[str]) -> pd.DataFrame:
    if df.empty:
        return df
    joined = df.apply(lambda row: " ".join(row.astype(str)), axis=1)
    mask = joined.apply(lambda t: any(k in t for k in keywords) or "합계" in t or "소계" in t)
    return df[mask].reset_index(drop=True)


def find_table_unit(tbl) -> str:
    node, hops = tbl, 0
    while node and hops < 6:
        node = node.find_previous(string=True)
        hops += 1
        if node:
            m = UNIT_RE.search(str(node))
            if m:
                return m.group(1).strip()
    return ""


# ──────────────────────────────────────────────────────────────
# 추출 로직
# ──────────────────────────────────────────────────────────────
def extract_sections(soup: BeautifulSoup, keywords: list[str], ctx_after: int = 60) -> list[str]:
    """키워드 라인 기준 앞 2줄 ~ 뒤 ctx_after줄 범위를 수집하되,
    겹치거나 인접한 범위는 하나로 병합 → 긴 섹션이 조각·중복되는 문제 해결.
    (v4까지는 25줄 고정 + 겹침 미병합이라 우발부채 섹션이 도입부만 잘려 나왔음)"""
    lines = [ln for ln in soup.get_text("\n", strip=True).split("\n") if ln.strip()]
    ranges = []
    for i, ln in enumerate(lines):
        if any(k in ln for k in keywords):
            ranges.append([max(0, i - 2), min(len(lines), i + ctx_after)])
    if not ranges:
        return []
    # 겹치거나 맞닿는 범위 병합
    merged = [ranges[0]]
    for s, e in ranges[1:]:
        if s <= merged[-1][1] + 3:          # 3줄 이내 간격이면 같은 섹션으로 간주
            merged[-1][1] = max(merged[-1][1], e)
        else:
            merged.append([s, e])
    return ["\n".join(lines[s:e]) for s, e in merged]


def table_context(tbl, hops: int = 10) -> str:
    """표 직전 최대 hops개 텍스트 노드를 모아 문맥으로 사용.
    (v4는 직전 1개 노드만 봐서 '(단위: 천원)' 같은 단위 표기에 가려
     섹션 제목('다. 기타 우발부채' 등)을 못 보고 PF 표를 전부 탈락시켰음)"""
    texts, node = [], tbl
    for _ in range(hops):
        node = node.find_previous(string=True)
        if node is None:
            break
        t = str(node).strip()
        if t:
            texts.append(t)
    return " ".join(texts)


def extract_tables(soup: BeautifulSoup, keywords: list[str], summary_mode: bool) -> list[tuple[str, pd.DataFrame]]:
    results = []
    for tbl in soup.find_all("table"):
        ctx = tbl.get_text(" ", strip=True) + " " + table_context(tbl)
        if not any(k in ctx for k in keywords):
            continue
        unit = find_table_unit(tbl)
        try:
            dfs = pd.read_html(io.StringIO(str(tbl)))
        except Exception:
            rows = [
                [td.get_text(" ", strip=True) for td in tr.find_all(["td", "th", "te"])]
                for tr in tbl.find_all("tr")
            ]
            rows = [r for r in rows if r]
            dfs = [pd.DataFrame(rows[1:], columns=rows[0])] if len(rows) > 1 else []
        for d in dfs:
            if d.shape[0] < 1 or d.shape[1] < 2:
                continue
            cleaned = clean_dart_dataframe(d)
            if summary_mode:
                cleaned = filter_summary_rows(cleaned, keywords)
            if not cleaned.empty:
                results.append((unit, cleaned))
    return results


# ──────────────────────────────────────────────────────────────
# HTML 리포트 (공유용 · API 키 미포함 · 경고 문구 유지)
# ──────────────────────────────────────────────────────────────
def build_html_report(company: str, results: list[dict]) -> str:
    css = """
    body{font-family:'Malgun Gothic','Apple SD Gothic Neo',sans-serif;max-width:1100px;
         margin:24px auto;padding:0 16px;color:#222;line-height:1.55}
    h1{font-size:22px;border-bottom:3px solid #234;padding-bottom:8px}
    h2{font-size:17px;background:#f0f3f7;padding:8px 12px;border-left:4px solid #345;margin-top:32px}
    .meta{color:#666;font-size:13px;margin-bottom:16px}
    .unit{color:#666;font-size:12px}
    details{margin:10px 0;border:1px solid #ddd;border-radius:6px;padding:8px 12px;background:#fafbfc}
    summary{cursor:pointer;font-weight:600;font-size:14px}
    pre{white-space:pre-wrap;font-family:inherit;font-size:13px;background:#fff;
        border:1px solid #eee;padding:10px;border-radius:4px}
    table{border-collapse:collapse;width:100%;font-size:12.5px;margin:8px 0}
    th,td{border:1px solid #ccc;padding:5px 8px;text-align:left}
    th{background:#eef1f5}
    .src{font-size:12px;color:#888;margin-top:4px}
    .footer{margin-top:40px;font-size:12px;color:#999;border-top:1px solid #ddd;padding-top:8px}
    """
    parts = [
        "<!DOCTYPE html><html lang='ko'><head><meta charset='utf-8'>",
        f"<title>{html.escape(company)} 우발채무 정리</title><style>{css}</style></head><body>",
        f"<h1>📑 {html.escape(company)} — 우발채무·지급보증 관련 공시 발췌</h1>",
        f"<div class='meta'>생성일: {dt.datetime.now():%Y-%m-%d %H:%M} · "
        f"출처: 금융감독원 전자공시시스템(DART) 정기보고서 원문 · "
        f"수치 정제 적용(콤마·괄호음수·△표기 변환, 빈칸=원문 미기재/파싱불가) · 원문 확인 후 사용 요망</div>",
    ]
    for r in results:
        dart_url = f"https://dart.fss.or.kr/dsaf001/main.do?rcpNo={r['rcept_no']}"
        parts.append(f"<h2>{html.escape(r['report_nm'])} (접수일 {r['rcept_dt']})</h2>")
        parts.append(f"<div class='src'>원문: <a href='{dart_url}' target='_blank'>{dart_url}</a></div>")
        if not r["sections"] and not r["tables"]:
            parts.append("<p>키워드 발췌 결과 없음</p>")
        for i, sec in enumerate(r["sections"], 1):
            parts.append(f"<details><summary>발췌 텍스트 #{i}</summary><pre>{html.escape(sec)}</pre></details>")
        for i, (unit, df) in enumerate(r["tables"], 1):
            unit_txt = f" <span class='unit'>(단위: {html.escape(unit)})</span>" if unit else ""
            show = df.copy()
            for c in show.columns:
                if pd.api.types.is_numeric_dtype(show[c]):
                    show[c] = show[c].apply(lambda v: f"{v:,.0f}" if pd.notnull(v) else "")
            html_table = show.fillna("").to_html(index=False, border=0)
            parts.append(f"<details open><summary>관련 표 #{i}{unit_txt}</summary>{html_table}</details>")
    parts.append(
        "<div class='footer'>자동 생성 리포트 · 데이터 출처: DART Open API (opendart.fss.or.kr) · "
        "발췌 누락/오추출 가능성 있으므로 의사결정 시 원문 대조 필수</div></body></html>"
    )
    return "".join(parts)


# ──────────────────────────────────────────────────────────────
# Excel 리포트 (분석용)
# ──────────────────────────────────────────────────────────────
def build_excel_report(company_results: list[dict]) -> bytes:
    """보고서별 시트(표 데이터) + 발췌텍스트 통합 시트.
    - 캡션도 to_excel로 기록 → writer.book.create_sheet 혼용으로 인한
      pandas 버전 간 시트 중복 문제 회피
    - 시트명: 특수문자 제거·31자 제한(Excel 사양) + 충돌 시 자동 고유화"""
    output = io.BytesIO()
    used_names: set[str] = set()

    def make_sheet_name(base: str) -> str:
        s = re.sub(r"[\\/*?:\[\]]", "", str(base)).strip()[:28] or "시트"
        cand, n = s, 1
        while cand in used_names:
            n += 1
            cand = f"{s[:25]}_{n}"
        used_names.add(cand)
        return cand

    with pd.ExcelWriter(output, engine="openpyxl") as xw:
        # 1) 발췌텍스트 통합 시트 (원문 근거 보관용)
        text_rows = [
            {"보고서명": r["report_nm"], "접수일": r["rcept_dt"],
             "접수번호": r["rcept_no"], "발췌": sec}
            for r in company_results for sec in r["sections"]
        ]
        used_names.add("발췌텍스트")
        (pd.DataFrame(text_rows) if text_rows
         else pd.DataFrame([{"안내": "발췌 결과 없음"}])
         ).to_excel(xw, sheet_name="발췌텍스트", index=False)

        # 2) 보고서별 표 시트
        for r in company_results:
            sn = make_sheet_name(r["report_nm"])
            if not r["tables"]:
                pd.DataFrame([{"결과": "추출된 표 없음"}]).to_excel(xw, sheet_name=sn, index=False)
                continue
            startrow = 0
            for i, (unit, df) in enumerate(r["tables"], 1):
                caption = (f"표 #{i}" + (f" (단위: {unit})" if unit else "")
                           + f" · rcept_no {r['rcept_no']} · 빈칸=원문 미기재/파싱불가")
                pd.DataFrame([[caption]]).to_excel(
                    xw, sheet_name=sn, startrow=startrow, index=False, header=False
                )
                df.to_excel(xw, sheet_name=sn, startrow=startrow + 1, index=False)
                startrow += len(df) + 4
    return output.getvalue()


# ──────────────────────────────────────────────────────────────
# UI
# ──────────────────────────────────────────────────────────────
st.title("📑 DART 우발채무 조회 도구 v6")
st.caption("정기보고서에서 우발채무·지급보증 관련 섹션과 표를 발췌·정제합니다. "
           "출처: 금융감독원 전자공시시스템(DART) Open API")

with st.sidebar:
    st.header("설정")
    api_key = st.text_input("DART API 키", value=_get_default_api_key(), type="password",
                             help="배포된 데모에서는 자동으로 채워집니다. 비어 있다면 직접 발급받은 키를 입력하세요.")
    company_input = st.text_input("회사명 (쉼표로 복수 입력)", value="포스코이앤씨")
    years = st.slider("조회 기간 (최근 N년)", 1, 5, 2)
    types = st.multiselect(
        "보고서 유형", options=list(REPORT_TYPES.keys()), default=list(REPORT_TYPES.keys()),
        format_func=lambda x: f"{REPORT_TYPES[x]} ({x})",
    )
    keywords = st.multiselect("텍스트 발췌 키워드", options=DEFAULT_KEYWORDS, default=DEFAULT_KEYWORDS)
    table_keywords = st.multiselect(
        "표 추출 키워드 (확장)", options=DEFAULT_TABLE_KEYWORDS, default=DEFAULT_TABLE_KEYWORDS,
        help="PF 종합표·세부내역·책임준공·소송 표는 셀에 기본 키워드가 없어 확장 키워드가 필요합니다. "
             "노이즈가 많으면 '보증한도' 등을 제외하세요.",
    )
    ctx_after = st.slider("발췌 창 크기 (키워드 뒤 줄 수)", 20, 150, 60,
                          help="우발부채처럼 긴 섹션은 크게. 겹치는 발췌는 자동 병합됩니다.")
    summary_mode = st.toggle(
        "요약 모드 (키워드·합계 행만)", value=False,
        help="표 내부 행에 키워드가 없는 경우가 많아 상세 행이 유실될 수 있습니다. "
             "합계 수준 빠른 확인 용도로만 사용하세요.",
    )
    run = st.button("🔍 조회 실행", type="primary", use_container_width=True)

if run:
    if not api_key:
        st.error("API 키를 입력하세요.")
        st.stop()
    if not company_input.strip():
        st.error("회사명을 입력하세요.")
        st.stop()

    corp_map = load_corp_map(api_key)
    companies = [c.strip() for c in company_input.split(",") if c.strip()]

    for name in companies:
        code = corp_map.get(name)
        if not code:
            cand = [n for n in corp_map if name in n][:8]
            st.error(f"'{name}' 정확 매칭 실패. 유사 후보: {cand}")
            continue

        st.subheader(f"🏗️ {name}  `corp_code={code}`")
        reports = fetch_report_list(api_key, code, years, tuple(types))
        if reports.empty:
            st.warning("조회된 정기보고서가 없습니다.")
            continue
        st.dataframe(reports, use_container_width=True, hide_index=True)

        company_results = []
        prog = st.progress(0.0, text="원문 처리 중...")
        for idx, row in reports.iterrows():
            prog.progress((idx + 1) / len(reports), text=f"{row['report_nm']} 처리 중...")
            sections, tables = [], []
            for xml_path in download_document(api_key, row["rcept_no"]):
                soup = read_dart_xml(xml_path)
                sections.extend(extract_sections(soup, keywords, ctx_after))
                tables.extend(extract_tables(soup, table_keywords, summary_mode))
            company_results.append({
                "report_nm": row["report_nm"], "rcept_no": row["rcept_no"],
                "rcept_dt": row["rcept_dt"], "sections": sections, "tables": tables,
            })
        prog.empty()

        for r in company_results:
            dart_url = f"https://dart.fss.or.kr/dsaf001/main.do?rcpNo={r['rcept_no']}"
            with st.expander(
                f"📄 {r['report_nm']} · 접수 {r['rcept_dt']} · "
                f"발췌 {len(r['sections'])}건 / 표 {len(r['tables'])}개"
            ):
                st.markdown(f"[DART 원문 바로가기]({dart_url})")
                for i, sec in enumerate(r["sections"], 1):
                    st.text_area(f"발췌 #{i}", sec, height=150, key=f"{r['rcept_no']}_s{i}")
                for i, (unit, df) in enumerate(r["tables"], 1):
                    st.markdown(f"**관련 표 #{i}**" + (f" — 단위: {unit}" if unit else ""))
                    st.dataframe(df.style.format(na_rep=""), use_container_width=True)
                    st.caption("빈칸 = 원문 미기재/파싱불가 (0이 아님). 의사결정 전 원문 대조 필수.")

        col1, col2 = st.columns(2)
        with col1:
            report_html = build_html_report(name, company_results)
            st.download_button(
                label="🌐 HTML 리포트 (공유용 · API 키 미포함)",
                data=report_html.encode("utf-8"),
                file_name=f"{name}_우발채무_{dt.date.today():%Y%m%d}.html",
                mime="text/html",
                use_container_width=True,
            )
        with col2:
            excel_data = build_excel_report(company_results)
            st.download_button(
                label="📊 Excel 원본 (분석용)",
                data=excel_data,
                file_name=f"{name}_우발채무_{dt.date.today():%Y%m%d}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
else:
    st.info("좌측 사이드바에서 설정 후 **조회 실행**을 누르세요.")
