# -*- coding: utf-8 -*-
"""
PR 리포트 도구 웹앱.
- 탭1: 결과보고서 (보도자료 1건 배포 결과 - 네이버 뉴스 수집 후 엑셀 시트 + PDF 보고서 생성)
- 탭2: 월간 PR리포트 (한 달 기사 수집·자동분류 -> 앱에서 확인·수정 -> PDF, 월별 기록은 PDF에 숨겨 다음 달로 이어감)
- 탭3: 연간 PR리포트 (월간 PDF·PR리포트 엑셀로 1년 치 집계 -> 보도자료·하이라이트·포털·기자명 확인 -> PDF)

네이버 API 키는 Streamlit Cloud의 App settings > Secrets 에
NAVER_CLIENT_ID / NAVER_CLIENT_SECRET 로 등록해두면 자동으로 읽힘.
"""
import io
import os
import re
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime, timedelta, timezone

import openpyxl
import pandas as pd
import streamlit as st

from naver_news import collect_coverage
from report_sheet import (
    EXTRA_PORTALS, MIN_SHARED_CHUNKS, apply_manual_portals, build_sheet, derive_company, derive_keyword,
    domain_of, load_domain_map, report_sort_key, resolve_coverage, title_overlap, write_topics,
)
from report_pdf import ARTICLE_KINDS, article_kind, auto_topic, build_pdf
from report_history import build_comparison, read_history
from records_store import RecordsError, RecordsStore
from article_meta import complete_truncated_titles, fetch_article_meta, fetch_naver_article_meta, load_domain_map, normalize_url
from work_file import dump_work, load_work, restore_choices, restore_kinds
from pr_report_core import fetch_month_articles, classify_row, clean_html
from daily_collect_sheet import build_daily_sheet
# 같은 이름 함수가 결과보고서(report_history)·연간(annual_report)에도 있어서 월간 것은 별칭으로 가져옴
from monthly_pdf import TYPE_ORDER, assign_release, build_monthly_pdf
from monthly_pdf import default_summary as monthly_summary, read_history as read_pdf_history
from monthly_report import (
    COMP_KINDS, KIND_OPTIONS, PORTAL_OPTIONS, article_portal, merge_result_reports, naver_portal, read_result_report, auto_group_mentions, auto_mark_releases, classify_competitor, competitor_summary, compose, guess_releases,
    history_from_secrets, initial_kind, sort_articles, trend_rows_from_xlsx,
    dump_work as dump_month_work, load_work as load_month_work,
)
from annual_report import (
    PORTALS, TOPICS, add_saved_years, check_portal, compose_annual, month_to_record, record_from_monthly, default_highlights, default_summary, default_wrap, fetch_reporter,
    highlight_candidates, load_annual, load_from_releases,
)
from annual_pdf import build_annual_pdf

REPORT_WINDOW_DAYS = 3  # 배포일 이후 며칠까지 검색할지 (고정)

@st.cache_data(show_spinner=False, max_entries=8)
def _pdf_page_images(pdf_bytes: bytes):
    """PDF 각 쪽을 PNG 이미지로 (앱 안 미리보기용)."""
    import pypdfium2 as pdfium

    pages = []
    for page in pdfium.PdfDocument(pdf_bytes):
        img = io.BytesIO()
        page.render(scale=1.6).to_pil().save(img, "PNG")
        pages.append(img.getvalue())
    return pages


st.set_page_config(page_title="오픈피알_PR 보고서", page_icon="📰", layout="wide")


def _load_naver_credentials():
    cid = os.environ.get("NAVER_CLIENT_ID")
    csecret = os.environ.get("NAVER_CLIENT_SECRET")
    if not cid or not csecret:
        try:
            cid = st.secrets["NAVER_CLIENT_ID"]
            csecret = st.secrets["NAVER_CLIENT_SECRET"]
            os.environ["NAVER_CLIENT_ID"] = cid
            os.environ["NAVER_CLIENT_SECRET"] = csecret
        except Exception:
            cid, csecret = None, None
    return cid, csecret


NAVER_CLIENT_ID, NAVER_CLIENT_SECRET = _load_naver_credentials()


def _records_store():
    """보도자료 결과 기록 저장소 (Secrets 에 GITHUB_TOKEN 이 있을 때만). 없으면 None -> 엑셀로만 비교."""
    token = os.environ.get("GITHUB_TOKEN")
    if not token:
        try:
            token = st.secrets["GITHUB_TOKEN"]
        except Exception:
            return None
    return RecordsStore(token)


RECORDS = _records_store()


def _save_month_record(company, year, month, rec):
    """월간 PDF를 받을 때 이 달 기록을 저장소에 저장 (연간 PR리포트가 파일 없이 씀)."""
    try:
        RECORDS.save_months(company, {f"{year}-{month:02d}": rec})
        st.session_state["m_saved_msg"] = ("success", f"{company} {year}년 {month}월 기록을 저장했습니다. 연간 PR리포트에서 바로 쓸 수 있습니다.")
    except RecordsError as e:
        st.session_state["m_saved_msg"] = ("warning", f"PDF는 받았지만 연간 리포트용 기록을 저장하지 못했습니다: {e}")


def _month_history(company, year, month):
    """월간 추이용 지난달까지의 형식별 건수 {형식: [12]}: Secrets 에 넣어 둔 값 위에, 앱에서 PDF를 받을 때 저장된
    달별 기록(이번 달 앞까지)을 덮어씀. 그래서 지난달 PDF를 올리지 않아도 앱으로 만든 달은 이어진다. 없으면 None."""
    rows = history_from_secrets(st.secrets, company, year)
    try:
        recs = RECORDS.monthly(company) if RECORDS else {}
    except RecordsError:
        recs = {}
    for key, rec in recs.items():
        y, m = (int(x) for x in key.split("-"))
        if y == year and m < month and rec.get("types"):
            rows = rows or {k: [0] * 12 for k in TYPE_ORDER}
            for k in TYPE_ORDER:
                rows[k][m - 1] = int(rec["types"].get(k, 0))
    return rows


@st.cache_data(ttl=60, show_spinner=False)
def _stored_companies():
    """연간 탭 고객사 목록: 월간 기록 + 보도자료 결과보고서 기록이 있는 고객사."""
    try:
        return sorted(set(RECORDS.monthly_companies()) | set(RECORDS.release_companies())) if RECORDS else []
    except RecordsError:
        return []


def _apply_media_map(rows, media_map):
    """앱에서 고친 매체명 {도메인: 매체명} 을 적용하고 보고서 순서(포털 > 매체 영향력)로 다시 정렬."""
    if not media_map:
        return rows
    out = []
    for r in rows:
        name = media_map.get(domain_of(r["URL"]))
        out.append(dict(r, 매체명=name) if name else r)
    out.sort(key=report_sort_key)
    return out


st.title("📰 PR 보고서 생성기")

if not NAVER_CLIENT_ID or not NAVER_CLIENT_SECRET:
    st.error(
        "네이버 API 키가 설정되어 있지 않습니다. 관리자에게 문의하거나, "
        "로컬 실행 시 `.streamlit/secrets.toml`에 NAVER_CLIENT_ID / NAVER_CLIENT_SECRET 을 등록하세요."
    )

tab1, tab2, tab_y, tab3 = st.tabs(["📄 보도자료 결과보고서", "📅 월간 PR리포트", "📆 연간 PR리포트", "🔎 네이버 기사 수집"])

# ------------------------------------------------------------------
# 탭 1: 결과보고서
# ------------------------------------------------------------------
with tab1:
    st.caption(
        "보도자료 제목만 넣으면 기업명/검색어는 자동으로 뽑아냅니다. "
        f"배포일 당일부터 {REPORT_WINDOW_DAYS}일 뒤까지 게재된 기사만 모읍니다."
    )

    work_file = st.file_uploader(
        "이전 작업 불러오기 (아래 '💾 작업 저장'으로 받아둔 .json 파일을 올리면 이어서 작업할 수 있습니다)",
        type=["json"],
        key="work_file",
    )
    if work_file is not None and st.session_state.get("work_file_id") != work_file.file_id:
        try:
            saved_work = load_work(work_file.getvalue())
        except ValueError as e:
            st.error(str(e))
        else:
            st.session_state["work_file_id"] = work_file.file_id
            st.session_state["saved_work"] = saved_work
            st.session_state["report_title_input"] = saved_work["title"]
            st.session_state["report_date_input"] = saved_work["distribution_date"]
            st.session_state["report_company_input"] = saved_work.get("company", "")
    if work_file is None and st.session_state.pop("work_file_id", None):  # 올렸던 파일을 뺐으면 불러온 작업도 해제
        st.session_state.pop("saved_work", None)
    if st.session_state.get("saved_work"):
        st.caption(
            "불러온 작업이 아래에 채워졌습니다. **리포트 생성**을 누르면 네이버를 다시 검색하고, "
            "저장해 둔 포함 해제·다음·구글 노출·직접 추가한 기사를 그대로 적용합니다."
        )

    st.session_state.setdefault("report_date_input", date.today())
    with st.form("report_form"):
        title = st.text_input("보도자료 제목", key="report_title_input",
                              placeholder="예: 딥파인, 국방·산업 현장용 스마트글래스 기반 AI 에이전트 개발 나선다")
        distribution_date = st.date_input("배포일", key="report_date_input")
        company_input = st.text_input(
            "기업명 (자동 인식이 틀릴 때만 입력)", key="report_company_input",
            placeholder="비워두면 보도자료 제목에서 자동으로 찾습니다. 이 이름으로 네이버를 검색합니다.",
        )
        existing_file = st.file_uploader(
            "기존 결과보고서 파일 (파일을 추가하면 맨 왼쪽에 새 시트를 추가합니다 / 없으면 새 파일을 생성합니다)",
            type=["xlsx"],
            key="report_existing_wb",
        )
        submitted = st.form_submit_button("리포트 생성", type="primary")

    if submitted:
        if not title:
            st.error("보도자료 제목을 입력하세요.")
        elif not NAVER_CLIENT_ID:
            st.error("네이버 API 키가 없어 진행할 수 없습니다.")
        else:
            company = company_input.strip() or derive_company(title)
            keyword = company_input.strip() or derive_keyword(title)
            dist_str = distribution_date.strftime("%Y-%m-%d")
            with st.spinner(f"네이버에서 '{keyword}' 검색 중..."):
                try:
                    coverage = collect_coverage(
                        keyword, dist_str, window_days=REPORT_WINDOW_DAYS, require_text=company
                    )
                except Exception as e:
                    st.error(f"뉴스 수집 실패: {e}")
                    coverage = None

            if coverage is not None:
                # 이전 보도자료 기록 (최근 보도 성과 비교용): 기록 저장소 + (올렸다면) 기존 결과보고서 엑셀
                excel_history = []
                if existing_file is not None:
                    excel_history = read_history(openpyxl.load_workbook(io.BytesIO(existing_file.getvalue()), data_only=True), company)
                history = excel_history
                if RECORDS is not None:
                    try:
                        if excel_history:  # 엑셀 속 보도자료를 기록으로 옮김 (이미 있는 배포일은 그대로)
                            moved = RECORDS.upsert(company, excel_history, overwrite=False)
                            if moved:
                                st.info(f"올린 엑셀의 보도자료 {moved}건을 '{company}' 기록에 옮겼습니다. 다음부터는 엑셀 없이도 비교됩니다.")
                        history = RECORDS.history(company)
                    except RecordsError as e:
                        st.warning(f"보도자료 기록을 불러오지 못해 올린 엑셀로만 비교합니다. ({e})")
                with st.spinner("고정 목록에 없는 매체는 기사 페이지에서 매체명 자동 인식 중..."):
                    rows, unmapped, auto_detected = resolve_coverage(coverage)
                with st.spinner("네이버에서 잘려서 온 기사 제목을 원문에서 확인 중..."):
                    complete_truncated_titles(rows)
                media_map = {}
                if RECORDS is not None:
                    try:
                        media_map = RECORDS.media_map()
                    except RecordsError:
                        pass
                rows = _apply_media_map(rows, media_map)
                # 다음·구글 수동 입력으로 화면이 다시 그려져도(rerun) 결과가 유지되도록 세션에 보관
                st.session_state["report"] = {
                    "title": title,
                    "company_input": company_input.strip(),
                    "company": company,
                    "keyword": keyword,
                    "dist_date": distribution_date,
                    "rows": rows,
                    "unmapped": unmapped,
                    "auto_detected": auto_detected,
                    "existing": existing_file.getvalue() if existing_file is not None else None,
                    "history": history,
                    "media_map": media_map,  # 앱에서 고친 매체명 {도메인: 매체명}
                }
                run = st.session_state.get("report_run", 0) + 1
                st.session_state["report_run"] = run
                saved_work = st.session_state.get("saved_work")
                if saved_work and saved_work["title"] == title:
                    excluded, portals, manual_saved, known = restore_choices(saved_work, rows)
                    st.session_state["report"]["restore"] = {"excluded": excluded, "portals": portals, "known": known,
                                                             "kinds": restore_kinds(saved_work, rows)}
                    st.session_state["report"]["saved_topics"] = saved_work.get("topics", {})
                    st.session_state[f"fetched_{run}"] = {"matched": {}, "fetched": manual_saved, "n": 0}

    report = st.session_state.get("report")
    if report:
        title, company = report["title"], report["company"]
        dist_date = report["dist_date"]
        dist_str = dist_date.strftime("%Y-%m-%d")
        rows = report["rows"]
        run = st.session_state["report_run"]  # 새로 생성할 때마다 입력표 초기화

        st.caption(f"자동 인식: 기업명 **{company}** / 검색어 **{report['keyword']}**")
        st.success(f"완료! 네이버 기사 {len(rows)}건 수집됨 (시트: {dist_date:%y%m%d}).")
        if report["auto_detected"]:
            lines = "\n".join(f"- {d} → {n}" for d, n in sorted(report["auto_detected"].items()))
            st.info(
                "다음 매체는 고정 목록에 없어서 기사 페이지에서 자동으로 인식했습니다. "
                "틀린 이름은 아래 표의 **매체명** 칸에서 바로 고치세요:\n"
                + lines
            )
        if report["unmapped"]:
            st.warning(
                "매체명을 자동으로도 못 찾은 도메인: " + ", ".join(sorted(report["unmapped"]))
                + " — 아래 표의 **매체명** 칸에서 직접 입력해 주세요."
            )

        st.markdown("##### 기사 확인 및 다음·구글 반영")
        st.caption(
            "**⚠ 확인** 표시는 제목이 보도자료와 많이 달라 인터뷰·다른 소식일 수 있는 기사입니다. "
            "**⚠ 본문 확인 필요** 기사는 처음에 **포함**이 해제돼 있으니, 넣을 기사만 체크하세요. "
            "보고서에서 뺄 기사는 **포함** 체크를 해제하세요. "
            "다음·구글은 자동 수집이 안 되니 직접 확인한 노출을 체크하면 PDF·엑셀에 바로 반영됩니다. "
            "**매체명**이 틀리면 칸을 눌러 고치세요. 고친 이름은 저장돼 다음 보고서부터 같은 매체에 자동으로 쓰입니다. "
            "**유형**은 제목이 [코너명]으로 시작하면 묶음으로 자동 표시되니, 여러 기업을 함께 다룬 기획기사처럼 "
            "틀린 경우만 고치세요."
        )

        def _check_note(r):
            if r.get("확인필요"):
                return "⚠ 본문 확인 필요"
            if title_overlap(title, company, r["제목"]) < MIN_SHARED_CHUNKS:
                return "⚠ 제목이 보도자료와 다름"
            return ""

        notes = [_check_note(r) for r in rows]
        restore = report.get("restore") or {"excluded": set(), "portals": {}, "known": set()}
        saved_kinds = restore.get("kinds", {})  # 작업 파일에서 고쳐 둔 기사 유형 {URL: 단독/묶음}

        def _default_include(r):
            # 작업 파일에서 이미 포함/해제를 정한 기사는 그 선택대로, 처음 보는 기사는 '본문 확인 필요'면 해제 상태로 시작
            if r["URL"] in restore.get("known", set()):
                return r["URL"] not in restore["excluded"]
            return not r.get("확인필요")
        if report.get("restore"):
            st.info("작업 파일의 선택(포함 해제·다음·구글 노출·직접 추가한 기사)을 적용했습니다. 새로 검색된 기사는 그대로 추가됐습니다.")
        order = range(len(rows))  # 보고서와 같은 순서 (포털 > 매체 영향력)
        flags = st.data_editor(
            pd.DataFrame(
                [{"포함": _default_include(rows[i]), "확인": notes[i],
                  "매체명": rows[i]["매체명"], "제목": rows[i]["제목"],
                  "유형": saved_kinds.get(rows[i]["URL"]) or article_kind(rows[i]["제목"]),
                  "게재일": rows[i]["게재일자"].date(),
                  "다음": "다음" in restore["portals"].get(rows[i]["URL"], ()),
                  "구글": "구글" in restore["portals"].get(rows[i]["URL"], ())} for i in order],
                columns=["포함", "확인", "매체명", "제목", "유형", "게재일", "다음", "구글"],
            ),
            disabled=["확인", "제목", "게재일"],
            hide_index=True,
            width="stretch",
            key=f"portal_flags_{run}",
            column_config={
                "포함": st.column_config.CheckboxColumn("포함", width="small"),
                "확인": st.column_config.TextColumn("확인", width="medium"),
                "유형": st.column_config.SelectboxColumn("유형", options=ARTICLE_KINDS, required=True, width="small"),
                "다음": st.column_config.CheckboxColumn("다음에도 노출", width="small"),
                "구글": st.column_config.CheckboxColumn("구글에도 노출", width="small"),
            },
        )
        included, extra, renamed, kinds = [], {}, {}, {}
        for pos, i in enumerate(order):
            name = flags.iloc[pos]["매체명"]
            name = "" if name is None or pd.isna(name) else str(name).strip()
            row = rows[i]
            if name and name != row["매체명"]:  # 표에서 고친 매체명
                renamed[domain_of(row["URL"])] = name
                row = dict(row, 매체명=name)
            kind = flags.iloc[pos]["유형"]
            if kind in ARTICLE_KINDS:  # 표에서 고른 유형 (단독/묶음) 그대로 PDF에
                row = dict(row, 기사유형=kind)
                if kind != article_kind(row["제목"]):
                    kinds[row["URL"]] = kind  # 작업 파일에 남길 '고친' 유형
            if not bool(flags.iloc[pos]["포함"]):
                continue
            included.append(row)
            extra[row["URL"]] = {p for p in EXTRA_PORTALS if bool(flags.iloc[pos][p])}
        known_map = report.setdefault("media_map", {})
        new_names = {d: n for d, n in renamed.items() if known_map.get(d) != n}
        if new_names and RECORDS is not None:  # 다음 보고서부터 같은 매체에 자동 적용되도록 저장
            try:
                RECORDS.update_media_map(new_names)
                known_map.update(new_names)
                st.toast("매체명 저장: " + ", ".join(f"{d} → {n}" for d, n in new_names.items()))
            except RecordsError as e:
                st.warning(f"고친 매체명을 저장하지 못했습니다 (이번 보고서에는 반영됨): {e}")
        n_excluded = len(rows) - len(included)
        if n_excluded:
            st.caption(f"포함 해제: {n_excluded}건은 PDF·엑셀에서 빠집니다.")

        st.markdown("###### 직접 추가하는 기사 (네이버·다음·구글)")
        st.caption(
            "기사 링크를 한 줄에 하나씩 붙여넣고 **기사 정보 불러오기**를 누르면 매체명·제목·게재일을 자동으로 채웁니다. "
            "위 목록에서 빠진 네이버 기사는 **네이버** 칸에 넣으세요. 매체 원문 링크와 네이버 뉴스 링크 모두 됩니다. "
            "위 목록에 이미 있는 기사 링크면 그 기사에 다음·구글 노출로 반영됩니다."
        )
        u0, u1, u2 = st.columns(3)
        naver_text = u0.text_area("네이버에서 찾은 기사 URL", key=f"naver_urls_{run}", height=110,
                                  placeholder="https://n.news.naver.com/...")
        daum_text = u1.text_area("다음에서 찾은 기사 URL", key=f"daum_urls_{run}", height=110,
                                 placeholder="https://www.example.co.kr/news/...")
        google_text = u2.text_area("구글에서 찾은 기사 URL", key=f"google_urls_{run}", height=110,
                                   placeholder="https://www.example.co.kr/news/...")
        fetched_key = f"fetched_{run}"
        if st.button("기사 정보 불러오기", key=f"fetch_btn_{run}"):
            portals_by_url = {}
            for portal, text in (("네이버", naver_text), ("다음", daum_text), ("구글", google_text)):
                for u in re.findall(r"https?://[^\s<>\"']+", text or ""):
                    portals_by_url.setdefault(u.rstrip(".,)"), set()).add(portal)
            naver_by_url = {normalize_url(r["URL"]): r["URL"] for r in rows}
            prev = st.session_state.get(fetched_key, {"matched": {}, "fetched": [], "n": 0})
            # 지금 표에 있는 기사(불러온 작업·이전에 불러온 기사·직접 고친 내용)는 그대로 두고 새 기사만 아래에 추가
            fetched = [dict(m) for m in st.session_state.get(f"manual_table_{run}", prev["fetched"])]
            by_url = {normalize_url(m["URL"]): m for m in fetched if m["URL"]}
            matched = {u: set(ps) for u, ps in prev["matched"].items()}
            with st.spinner(f"기사 {len(portals_by_url)}건 정보 불러오는 중..."):
                domain_map = {**load_domain_map(), **report.get("media_map", {})}
                for u, ps in portals_by_url.items():
                    key, meta = normalize_url(u), None
                    if "네이버" in ps and key not in naver_by_url:
                        meta = fetch_naver_article_meta(u, domain_map)
                        key = normalize_url(meta["URL"])  # 네이버 뉴스 링크는 원문 링크로 바뀜
                    if key in naver_by_url:
                        matched.setdefault(naver_by_url[key], set()).update(ps)
                        continue
                    if key in by_url:  # 이미 표에 있는 기사면 포털만 더함
                        by_url[key]["포털"] = set(by_url[key]["포털"]) | ps
                        if meta:
                            by_url[key]["네이버CP"] = meta["네이버CP"]
                        continue
                    meta = meta or fetch_article_meta(u, domain_map)
                    meta["포털"] = ps
                    fetched.append(meta)
                    by_url[key] = meta
            st.session_state[fetched_key] = {"matched": matched, "fetched": fetched, "n": prev["n"] + 1}
        fetched_state = st.session_state.get(fetched_key, {"matched": {}, "fetched": [], "n": 0})

        for url, ps in fetched_state["matched"].items():
            if url in extra:  # 포함 해제한 기사는 그대로 제외
                extra[url] |= ps & set(EXTRA_PORTALS)
        n_matched = sum(bool(ps & set(EXTRA_PORTALS)) for ps in fetched_state["matched"].values())
        if n_matched:
            st.caption(f"네이버 목록에 있는 기사 {n_matched}건은 다음·구글 노출로 반영했습니다.")
        already = [r for r in rows if "네이버" in fetched_state["matched"].get(r["URL"], ())]
        if already:
            st.caption("위 목록에 이미 있어 새로 추가하지 않은 네이버 기사: " + ", ".join(r["매체명"] for r in already)
                       + " (포함 체크가 풀려 있으면 위 표에서 체크하세요)")

        manual_cols = ["매체명", "제목", "유형", "게재일", "네이버", "네이버CP", "다음", "구글", "URL", "비고"]
        manual_src = pd.DataFrame(
            [{"매체명": m["매체명"], "제목": m["제목"], "유형": m.get("기사유형") or article_kind(m["제목"] or ""),
              "게재일": m["게재일자"].date() if m["게재일자"] else dist_date,
              "네이버": "네이버" in m["포털"], "네이버CP": bool(m.get("네이버CP")),
              "다음": "다음" in m["포털"], "구글": "구글" in m["포털"], "URL": m["URL"],
              "비고": m["note"] + (" → 게재일은 배포일로 넣음" if not m["게재일자"] else "")}
             for m in fetched_state["fetched"]],
            columns=manual_cols,
        ).astype({"매체명": "str", "제목": "str", "네이버": "bool", "네이버CP": "bool", "다음": "bool", "구글": "bool",
                  "URL": "str", "비고": "str"})
        if fetched_state["fetched"]:
            st.caption("불러온 내용이 틀리면 표에서 바로 고치세요. 뺄 기사는 행을 선택해 삭제하면 됩니다.")
        manual_df = st.data_editor(
            manual_src,
            num_rows="dynamic",
            hide_index=True,
            width="stretch",
            disabled=["비고"],
            key=f"manual_articles_{run}_{fetched_state['n']}",
            column_config={
                "유형": st.column_config.SelectboxColumn("유형", options=ARTICLE_KINDS, width="small"),
                "게재일": st.column_config.DateColumn("게재일", default=dist_date, format="YYYY-MM-DD"),
                "네이버": st.column_config.CheckboxColumn("네이버", default=False, width="small"),
                "네이버CP": st.column_config.CheckboxColumn(
                    "네이버CP", default=False, width="small",
                    help="네이버 뉴스 페이지(n.news.naver.com)로 열리는 기사면 체크합니다. 링크로 불러오면 자동으로 채워집니다."),
                "다음": st.column_config.CheckboxColumn("다음", default=False, width="small"),
                "구글": st.column_config.CheckboxColumn("구글", default=True, width="small"),
                "비고": st.column_config.TextColumn("비고", width="medium"),
            },
        )
        manual, skipped, table_now = [], 0, []
        for _, m in manual_df.iterrows():
            media, art_title, url = (
                "" if pd.isna(m.get(k)) else str(m.get(k)).strip() for k in ("매체명", "제목", "URL")
            )
            naver_cp = bool(m.get("네이버CP") == True)  # noqa: E712 (NaN/None 은 False)
            portals = [p for p in ("네이버",) + EXTRA_PORTALS if m.get(p) == True or (p == "네이버" and naver_cp)]  # noqa: E712
            if not (media or art_title or url):
                continue  # 빈 행
            pub = m.get("게재일")
            pub = pub if isinstance(pub, date) and not pd.isna(pub) else dist_date
            note = m.get("비고")
            kind = m.get("유형")
            kind = kind if kind in ARTICLE_KINDS else article_kind(art_title)  # 새로 추가한 행은 제목으로 자동 판단
            table_now.append({
                "매체명": media, "제목": art_title, "URL": url,
                "게재일자": datetime.combine(pub, datetime.min.time()), "포털": set(portals),
                "note": "" if note is None or pd.isna(note) else str(note), "기사유형": kind, "네이버CP": naver_cp,
            })
            if not (media and art_title and url and portals):
                skipped += 1
                continue
            manual.append({
                "매체명": media, "제목": art_title, "URL": url,
                "게재일자": datetime.combine(pub, datetime.min.time()), "포털": portals, "기사유형": kind,
                "네이버CP": naver_cp,
            })
        # 다음에 '기사 정보 불러오기'를 누를 때 지금 표 내용을 그대로 이어가기 위해 보관
        st.session_state[f"manual_table_{run}"] = table_now
        if skipped:
            st.warning(f"매체명·제목·URL·포털(네이버/다음/구글) 중 빈 칸이 있는 {skipped}개 행은 보고서에서 빠졌습니다.")

        final_rows = apply_manual_portals(included, extra, manual)

        # 최근 보도 성과 비교 (기존 결과보고서 엑셀을 올렸을 때만): 수치는 이번 보고서 기준으로 매번 새로 계산
        today_kst = datetime.now(timezone(timedelta(hours=9))).date()
        naver_media = list(dict.fromkeys(r["매체명"] for r in final_rows if "네이버" in r.get("포털", ["네이버"])))
        comparison = build_comparison(report.get("history", []), dist_date, len(final_rows), naver_media, today_kst)
        topics = {}
        deleted_dates = []
        if comparison:
            saved_topics = report.get("saved_topics", {})
            cmp_rows = [{"date": h["date"], "topic": saved_topics.get(h["date"]) or h["topic"] or auto_topic(h["title"], company),
                         "total": h["total"]} for h in comparison["recent"]]
            cmp_rows.append({"date": dist_date, "topic": saved_topics.get(dist_date) or auto_topic(title, company),
                             "total": len(final_rows), "now": True})
            st.markdown("##### 최근 보도 성과 비교 (PDF 마지막 쪽)")
            st.caption(
                "올해 배포한 보도자료와 비교합니다. 주제를 고치거나, 잘못 들어간 보도자료는 행을 선택해 삭제하세요 "
                "(이번 건 줄은 지워도 남습니다). PDF에는 바로 반영되고, 아래 '🗂 이번 보도자료 기록 저장'을 누르면 "
                "기록에도 저장돼 다음 보고서에서 그대로 쓰입니다. 주제가 길면 PDF에서 두 줄로 나옵니다."
            )
            edited = st.data_editor(
                pd.DataFrame([{"배포일": r["date"], "주제": r["topic"], "게재 수": r["total"]} for r in cmp_rows]),
                disabled=["배포일", "게재 수"],
                num_rows="delete",  # 행 삭제만 (추가는 막음)
                hide_index=True,
                width="stretch",
                key=f"cmp_topics_{run}_{len(cmp_rows)}",
                column_config={
                    "배포일": st.column_config.DateColumn("배포일", format="YYYY-MM-DD", width="small"),
                    "주제": st.column_config.TextColumn("주제", width="large"),
                    "게재 수": st.column_config.NumberColumn("게재 수", format="%d건", width="small"),
                },
            )
            edited_topics = {}
            for _, row in edited.iterrows():
                d = row["배포일"].date() if hasattr(row["배포일"], "date") and not isinstance(row["배포일"], date) else row["배포일"]
                t = row["주제"]
                edited_topics[d] = "" if t is None or pd.isna(t) else str(t).strip()
            # 표에서 지운 이전 보도자료 (이번 건은 지워도 유지)
            deleted_dates = [r["date"] for r in cmp_rows if r["date"] not in edited_topics and not r.get("now")]
            cmp_rows = [r for r in cmp_rows if r["date"] in edited_topics or r.get("now")]
            for r in cmp_rows:
                r["topic"] = edited_topics.get(r["date"]) or r["topic"]
                topics[r["date"]] = r["topic"]
            comparison["rows"] = cmp_rows

        if report["existing"] is not None:
            wb = openpyxl.load_workbook(io.BytesIO(report["existing"]))
        else:
            wb = openpyxl.Workbook()
            wb.remove(wb.active)
        build_sheet(wb, dist_date.strftime("%y%m%d"), title, company, dist_str, final_rows)
        if topics:
            write_topics(wb, topics)
        wb.active = 0  # 새로 추가된(맨 왼쪽) 시트가 열리도록
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        pdf_bytes = build_pdf(title, company, dist_str, final_rows, window_days=REPORT_WINDOW_DAYS,
                              generated_on=today_kst, comparison=comparison)

        n_extra = sum(len(v) > 0 for v in extra.values()) + len(manual)
        if n_extra:
            st.caption(f"다음·구글 노출·직접 추가 반영: {n_extra}건 (보고서 총 {len(final_rows)}건)")

        filename = f"결과보고서_{title}_{date.today():%Y%m%d}.xlsx"
        # on_click="ignore": 한쪽을 받아도 화면이 다시 그려지지 않아서 나머지 버튼이 유지됨
        d1, d2, d3, d4 = st.columns(4)
        d1.download_button(
            "📑 PDF 보고서 다운로드",
            data=pdf_bytes,
            file_name=filename.removesuffix(".xlsx") + ".pdf",
            mime="application/pdf",
            type="primary",
            width="stretch",
            on_click="ignore",
        )
        d2.download_button(
            "⬇️ 엑셀 다운로드",
            data=buf,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
            on_click="ignore",
        )
        d3.download_button(
            "💾 작업 저장",
            data=dump_work(title, dist_date, rows, included, extra, manual, company=report.get("company_input", ""), topics=topics,
                           kinds=kinds),
            file_name=f"작업_{company}_{dist_date:%y%m%d}.json",
            mime="application/json",
            width="stretch",
            on_click="ignore",
            help="내일 이어서 하려면 이 파일을 받아두었다가 맨 위 '이전 작업 불러오기'에 올리세요.",
        )
        if RECORDS is not None:
            saved_already = any(h["date"] == dist_date for h in report.get("history", []))
            r1, r2 = st.columns([1, 3])
            if r1.button("🗂 이번 보도자료 기록 저장", width="stretch", key=f"save_record_{run}"):
                current = {"date": dist_date, "title": title, "total": len(final_rows),
                           "topic": topics.get(dist_date) or auto_topic(title, company),
                           "media": {r["매체명"] for r in final_rows}}
                changed = [dict(h, topic=topics[h["date"]]) for h in report.get("history", [])
                           if h["date"] in topics and h["date"] != dist_date and topics[h["date"]] != h["topic"]]
                try:
                    RECORDS.save(company, [current] + changed, deletes=deleted_dates)
                    report["history"] = RECORDS.history(company)
                    st.success(f"'{company}' 기록에 저장했습니다 (게재 {len(final_rows)}건"
                               + (f", 삭제 {len(deleted_dates)}건" if deleted_dates else "") + "). 다음 보고서에 반영됩니다.")
                    saved_already = True
                except RecordsError as e:
                    st.error(f"기록 저장 실패: {e}")
            r2.caption(
                ("이 배포일 기록이 이미 있습니다. 다시 저장하면 지금 내용으로 바뀝니다. " if saved_already else "")
                + "보고서를 다 확인한 뒤 눌러 주세요. 이번 결과와 위 표에서 고친 주제·삭제가 기록에 저장됩니다."
            )

        preview_open = st.session_state.get("pdf_preview_open", False)
        if d4.button("🙈 미리보기 닫기" if preview_open else "👁 PDF 미리보기", width="stretch", key="pdf_preview_btn"):
            st.session_state["pdf_preview_open"] = not preview_open
            st.rerun()
        if preview_open:
            with st.container(border=True):
                with st.spinner("미리보기 만드는 중..."):
                    pages = _pdf_page_images(pdf_bytes)
                st.caption(f"PDF 미리보기 · {len(pages)}쪽 — 위에서 체크·입력을 바꾸면 바로 반영됩니다.")
                _, mid, _ = st.columns([1, 6, 1])
                for img in pages:
                    mid.image(img, width="stretch")

# ------------------------------------------------------------------
# 탭 2: 월간 PR리포트
# ------------------------------------------------------------------
with tab2:
    st.caption(
        "네이버에서 한 달 기사를 모아 앱에서 확인·수정하고, 고객사에 보낼 PDF를 바로 만듭니다. "
        "숫자(형식별·보도자료별·관련 기사 수)는 아래 표에서 자동으로 계산됩니다."
    )

    m_work = st.file_uploader(
        "이전 작업 불러오기 (아래 '💾 작업 저장'으로 받아둔 .json 파일을 올리면 수집한 기사와 수정 내용이 그대로 돌아옵니다)",
        type=["json"],
        key="m_work_file",
    )
    if m_work is not None and st.session_state.get("m_work_id") != m_work.file_id:
        try:
            w = load_month_work(m_work.getvalue())
        except ValueError as e:
            st.error(str(e))
        else:
            st.session_state["m_work_id"] = m_work.file_id
            st.session_state["monthly"] = {
                **w["meta"], "articles": w["articles"], "releases": w["releases"], "meetings": w["meetings"],
                "plans": w["plans"], "summary": w["summary"], "trend_rows": w["trend_rows"],
                "competitors": w["competitors"], "comp_names": ", ".join(c["name"] for c in w["competitors"]),
            }
            st.session_state["m_run"] = st.session_state.get("m_run", 0) + 1
            st.session_state["m_cid"] = st.session_state.get("m_cid", 0) + 1

    m_prev = st.file_uploader(
        "지난달 PDF 리포트 (월별 추이·전월 비교용) · 이 앱으로 만든 PDF에는 월별 건수가 들어 있어서 올리기만 하면 이어집니다. "
        "처음 한 번은 기존 PR리포트 엑셀을 올려도 됩니다",
        type=["pdf", "xlsx"],
        key="m_prev",
    )

    _last_month = date.today().replace(day=1) - timedelta(days=1)
    with st.form("monthly_form"):
        c1, c2, c3 = st.columns([2, 1, 1])
        m_keyword = c1.text_input("키워드 (기업명)", value="딥파인", key="m_keyword")
        m_year = c2.number_input("연도", min_value=2000, max_value=2100, value=_last_month.year, step=1, key="m_year")
        m_month = c3.number_input("월", min_value=1, max_value=12, value=_last_month.month, step=1, key="m_month")
        m_auto = st.checkbox("보도자료 자동 분류 (기사 본문을 확인해서 1~2분 걸립니다)", value=True, key="m_auto")
        m_go = st.form_submit_button("기사 수집", type="primary")

    if m_go:
        if not m_keyword:
            st.error("키워드를 입력하세요.")
        elif not NAVER_CLIENT_ID:
            st.error("네이버 API 키가 없어 진행할 수 없습니다.")
        else:
            with st.spinner(f"네이버에서 '{m_keyword}' {int(m_month)}월 기사 검색 중..."):
                try:
                    items = fetch_month_articles(m_keyword, int(m_year), int(m_month), NAVER_CLIENT_ID, NAVER_CLIENT_SECRET)
                except Exception as e:
                    st.error(f"뉴스 수집 실패: {e}")
                    items = None
            if items is not None:
                # 네이버 검색 API는 긴 제목을 '...'로 잘라 줌 -> 기사 원문에서 전체 제목을 읽어 바꿈 (형식 판단 전에)
                titles = {id(it): clean_html(it["title"]) for it in items}
                cut = [{"제목": titles[id(it)], "URL": it.get("originallink") or it.get("link"), "_id": id(it)}
                       for it in items if titles[id(it)].rstrip().endswith(("...", "…"))]
                if cut:
                    with st.spinner(f"네이버에서 잘려서 온 기사 제목 {len(cut)}건을 원문에서 확인 중..."):
                        dmap = load_domain_map()
                        with ThreadPoolExecutor(max_workers=6) as pool:
                            list(pool.map(lambda r: complete_truncated_titles([r], dmap), cut))
                    for r in cut:
                        titles[r["_id"]] = r["제목"]
                auto = {}
                if m_auto and items:
                    bar = st.progress(0.0, text="보도자료 자동 분류 중...")
                    with ThreadPoolExecutor(max_workers=6) as pool:
                        futs = {pool.submit(classify_row, titles[id(it)], it.get("originallink") or it.get("link"),
                                            m_keyword): it for it in items}
                        for n, fut in enumerate(as_completed(futs), 1):
                            it = futs[fut]
                            try:
                                auto[id(it)] = fut.result()[0]
                            except Exception:
                                auto[id(it)] = None
                            bar.progress(n / len(items), text=f"보도자료 자동 분류 [{n}/{len(items)}]")
                    bar.empty()
                arts = []
                for it in items:
                    t = titles[id(it)]
                    arts.append({
                        "url": it.get("originallink") or it.get("link"), "media": it["_media"], "title": t,
                        "date": it["_dt"].date(), "kind": initial_kind(t, m_keyword, auto.get(id(it))),
                        "include": True, "group": "", "naver": True,  # 경쟁사 비교는 네이버 기사만 셈
                        "portal": naver_portal(it.get("link")),
                    })
                m_rels = guess_releases(arts, m_keyword)
                n_rel = auto_mark_releases(arts, m_rels, m_keyword)  # 제목에 키워드 없는 우리 보도자료 기사
                n_grp = auto_group_mentions(arts)  # 단순언급 중 같은 소식끼리 묶음
                st.session_state["monthly"] = {
                    "company": m_keyword, "keyword": m_keyword, "year": int(m_year), "month": int(m_month),
                    "articles": arts, "releases": m_rels, "meetings": [], "plans": [],
                    "summary": None, "trend_rows": _month_history(m_keyword, int(m_year), int(m_month)),
                    "auto_note": (n_rel, n_grp),
                    "competitors": [], "comp_names": (st.session_state.get("monthly") or {}).get("comp_names", ""),
                }
                if RECORDS is not None:  # 고객사별로 저장해 둔 경쟁사·분류가 있으면 그걸로
                    try:
                        saved = RECORDS.competitors(m_keyword)
                        if saved:
                            st.session_state["monthly"].update(comp_names=", ".join(c["name"] for c in saved),
                                                               comp_cats={c["name"]: c.get("category", "") for c in saved},
                                                               comp_saved=[(c["name"], c.get("category", "")) for c in saved])
                    except RecordsError:
                        pass
                st.session_state["m_run"] = st.session_state.get("m_run", 0) + 1
                st.session_state["m_cid"] = st.session_state.get("m_cid", 0) + 1

    M = st.session_state.get("monthly")
    if M:
        run = st.session_state["m_run"]
        # 지난달 PDF(숨은 월별 기록) 또는 처음 한 번 PR리포트 엑셀(Summary)로 월별 건수 채우기 - 수집·불러오기마다 한 번
        prev_key = (m_prev.file_id, st.session_state.get("m_cid", 0)) if m_prev is not None else None
        if prev_key and st.session_state.get("m_prev_applied") != prev_key:
            st.session_state["m_prev_applied"] = prev_key
            raw = m_prev.getvalue()
            if m_prev.name.lower().endswith(".pdf"):
                h = read_pdf_history(raw)
                year, rows = (h["year"], h["rows"]) if h else (None, None)
                if not h:
                    try:  # 결과보고서 PDF를 이 칸에 올린 경우: 아래 ① 결과보고서 칸에 올린 것처럼 반영
                        read_result_report(raw)
                        st.session_state.setdefault("m_res_pending", []).append(m_prev)
                        msg = ("info", f"'{m_prev.name}'은 보도자료 결과보고서라 ① 보도자료·기사에 반영합니다. "
                                       "결과보고서는 ① 위 '결과보고서 PDF 올리기' 칸에 올려도 됩니다.")
                    except Exception:
                        msg = ("warning", "이 PDF에는 월별 기록이 없습니다 (이 앱으로 만든 PDF가 아님). "
                                          "아래 ⑤ 월별 건수 표에 직접 넣거나 기존 PR리포트 엑셀을 한 번 올려주세요.")
            else:
                year, rows = trend_rows_from_xlsx(raw)
                if not rows:
                    msg = ("warning", "엑셀에서 Summary 시트(월별 커버리지)를 찾지 못했습니다.")
            if rows:
                if year not in (None, M["year"]):
                    msg = ("warning", f"올린 파일은 {year}년 기록이라 {M['year']}년 리포트에는 쓰지 않았습니다.")
                else:
                    M["trend_rows"] = rows
                    st.session_state["m_hist_ver"] = st.session_state.get("m_hist_ver", 0) + 1
                    msg = ("info", f"'{m_prev.name}'에서 월별 건수를 불러왔습니다. 아래 ⑤ 표에서 확인할 수 있습니다.")
            st.session_state["m_prev_msg"] = msg
        if m_prev is None:
            st.session_state.pop("m_prev_msg", None)
        kind_, text_ = st.session_state.get("m_prev_msg", (None, None))
        if kind_:
            getattr(st, kind_)(text_)
        elif M["trend_rows"] and M["trend_rows"] == _month_history(M["company"], M["year"], M["month"]):
            st.info("앱에 저장해 둔 월별 건수(Secrets + 앱에서 받은 지난 월간 PDF 기록)를 불러왔습니다. "
                    "지난달 PDF를 올리면 그 기록으로 바뀝니다.")
        st.success(f"{M['company']} {M['year']}년 {M['month']}월 · 기사 {len(M['articles'])}건")
        n_rel, n_grp = M.get("auto_note") or (0, 0)
        if n_rel or n_grp:
            st.caption(
                "자동 정리: " + " · ".join(x for x in (
                    f"제목에 기업명이 없지만 보도자료 기사와 같은 소식인 {n_rel}건을 보도자료로" if n_rel else "",
                    f"단순언급 중 같은 소식인 {n_grp}건에 같은 묶음 이름을" if n_grp else "",
                ) if x) + " 넣었습니다. 아래 표에서 확인하세요."
            )
        company_name = st.text_input("PDF에 표시할 고객사명", value=M["company"], key=f"m_company_{run}")

        # ① 보도자료
        st.markdown("##### ① 이번 달 배포한 보도자료")
        res_files = st.file_uploader(
            "보도자료 결과보고서 PDF 올리기 (이 앱에서 만든 결과보고서, 여러 개 가능) · 보도자료 제목·배포일과 게재 기사(다음·구글 포함)를 "
            "그대로 가져와 아래 ①·② 에 채웁니다. 결과보고서 뒤에 늦게 실린 같은 소식 기사도 보도자료로 셉니다.",
            type=["pdf"], accept_multiple_files=True, key=f"m_resrep_{st.session_state.get('m_cid', 0)}")
        res_new = [f for f in (res_files or []) + st.session_state.pop("m_res_pending", [])
                   if f.file_id not in st.session_state.setdefault("m_res_applied", set())]
        res_msg = st.session_state.pop("m_res_msg", None)
        if res_msg:
            getattr(st, res_msg[0])(res_msg[1])
        st.caption("보도자료 기사가 몰린 날짜로 미리 채웠습니다. 제목·배포일을 확인하고 고치세요. 빠진 건은 추가, 틀린 건은 삭제하세요. "
                   "형식이 '보도자료'인 기사는 배포일 기준으로 각 보도자료에 자동으로 묶입니다. "
                   "기사가 실렸다가 삭제 요청한 보도자료는 **게재 후 삭제**에 체크하고, 삭제 전 실렸던 기사 수를 **게재 건수**에 넣으세요 "
                   "(네이버에서 기사가 사라져 자동으로 셀 수 없음). PDF 카드에는 회색으로 그 건수가 나오고, 총 보도·배포 건수 집계에서는 빠집니다.")
        # 표(data_editor) 칸에서는 한글 입력이 Enter 때 날아가는 일이 있어서, 보도자료는 줄마다 일반 입력칸으로 받음
        rows_key = f"m_rel_rows_{run}"
        if rows_key not in st.session_state:
            st.session_state[rows_key] = [{"id": i, "title": r["title"], "date": r["date"], "deleted": r.get("deleted", False),
                                           "count": r.get("count", 0)}
                                          for i, r in enumerate(M["releases"])]
        rel_rows = st.session_state[rows_key]
        for r in rel_rows:
            c1, c2, c4, c5, c3 = st.columns([5.5, 2, 1.4, 1.3, 1], vertical_alignment="bottom")
            r["title"] = c1.text_input("보도자료 제목", value=r["title"], key=f"m_rel_t_{run}_{r['id']}")
            r["date"] = c2.date_input("배포일", value=r["date"], format="YYYY-MM-DD", key=f"m_rel_d_{run}_{r['id']}")
            r["deleted"] = c4.checkbox("게재 후 삭제", value=r.get("deleted", False), key=f"m_rel_del_{run}_{r['id']}")
            if r["deleted"]:
                r["count"] = c5.number_input("게재 건수", min_value=0, step=1, value=int(r.get("count") or 0),
                                             key=f"m_rel_n_{run}_{r['id']}")
            if c3.button("삭제", key=f"m_rel_x_{run}_{r['id']}", width="stretch"):
                st.session_state[rows_key] = [x for x in rel_rows if x["id"] != r["id"]]
                st.rerun()
        if st.button("➕ 보도자료 추가", key=f"m_rel_add_{run}"):
            rel_rows.append({"id": max((x["id"] for x in rel_rows), default=-1) + 1, "title": "", "date": None, "deleted": False, "count": 0})
            st.rerun()
        releases = [{"title": r["title"].strip(), "date": r["date"], "deleted": r.get("deleted", False),
                     "count": int(r.get("count") or 0)}
                    for r in rel_rows if r["title"].strip()]
        releases.sort(key=lambda r: r["date"] or date.max)
        if any(r["date"] is None for r in releases):
            st.warning("배포일이 비어 있는 보도자료가 있습니다. 배포일을 넣어야 그 보도자료 기사가 묶여서 게재 수가 셉니다.")

        # ② 기사
        st.markdown("##### ② 기사 확인")
        st.caption(
            "**형식**을 확인하세요. 자동 분류는 보도자료만 잡고(제목이 보도자료 기사와 같은 소식이면 보도자료), "
            "제목에 키워드가 없으면 단순언급으로 넣었습니다. 형식이 빈 기사는 PDF에서 빠집니다. "
            "단순언급은 제목이 비슷한 같은 소식끼리 **묶음** 이름을 자동으로 넣었고, 같은 이름끼리 하나로 묶여 "
            "대표 기사 1건 + '관련 기사 N건'으로 나옵니다. 묶음은 직접 고치거나 지워도 됩니다. "
            "보고서에서 뺄 기사는 **포함**을 해제하세요."
        )
        art_df = st.data_editor(
            pd.DataFrame(
                [{"포함": a["include"], "형식": a["kind"] or None, "묶음": a.get("group") or "",
                  "매체": a["media"], "제목": a["title"], "게재일": a["date"], "포털": article_portal(a), "URL": a["url"]}
                 for a in M["articles"]],
                columns=["포함", "형식", "묶음", "매체", "제목", "게재일", "포털", "URL"],
            ).astype({"묶음": "str", "매체": "str", "제목": "str"}),
            hide_index=True, width="stretch", height=min(38 + 35 * max(len(M["articles"]), 1), 560),
            disabled=["URL"], key=f"m_arts_{run}",
            column_config={
                "포함": st.column_config.CheckboxColumn("포함", width="small"),
                "형식": st.column_config.SelectboxColumn("형식", options=KIND_OPTIONS, width="small"),
                "묶음": st.column_config.TextColumn("묶음 (단순언급)", width="small"),
                "매체": st.column_config.TextColumn("매체", width="small"),
                "제목": st.column_config.TextColumn("제목", width="large"),
                "게재일": st.column_config.DateColumn("게재일", format="MM-DD", width="small"),
                "포털": st.column_config.SelectboxColumn("포털", options=PORTAL_OPTIONS, width="small", required=True),
                "URL": st.column_config.LinkColumn("원문", display_text="열기", width="small"),
            },
        )
        articles = []
        for (_, r), a in zip(art_df.iterrows(), M["articles"]):
            text = lambda k, fb: fb if pd.isna(r[k]) else str(r[k]).strip()
            d = r["게재일"]
            articles.append({
                "url": a["url"], "include": bool(r["포함"]),
                "portal": r["포털"] if r["포털"] in PORTAL_OPTIONS else article_portal(a),
                "naver": (r["포털"] if r["포털"] in PORTAL_OPTIONS else article_portal(a)).startswith("네이버"),
                "kind": "" if pd.isna(r["형식"]) or r["형식"] is None else str(r["형식"]),
                "group": text("묶음", ""), "media": text("매체", a["media"]), "title": text("제목", a["title"]),
                "date": d if isinstance(d, date) and not pd.isna(d) else a["date"],
            })
        # 예전에 수집했거나 작업 파일로 불러온 기사는 제목이 '...'로 잘려 있을 수 있음 -> 고친 내용은 두고 제목만 원문에서 채움
        n_cut = sum(1 for a in articles if a["title"].rstrip().endswith(("...", "…")))
        fix_go = n_cut and st.button(f"✂ 잘린 제목 {n_cut}건 원문에서 전체 제목으로 바꾸기", key=f"m_fix_titles_{run}")

        # ②-1 네이버에 없는 기사 (접지 않고 항상 보이게)
        st.markdown("##### ②-1 네이버에 없는 기사 추가")
        st.caption("다음·구글 등에서 찾은 기사 링크를 한 줄에 하나씩 붙여 넣고 버튼을 누르면 매체·제목·게재일을 읽어 위 표에 추가합니다. "
                   "형식·단순언급 묶음도 같은 기준으로 자동으로 정리됩니다. "
                   "추가한 기사의 **포털**은 '구글'로 들어가니, 다음에서 찾은 기사는 위 표에서 '다음'으로 바꾸세요.")
        add_text = st.text_area("기사 링크 (한 줄에 하나씩)", key=f"m_add_urls_{run}", height=100,
                                placeholder="https://www.example.co.kr/news/...")
        add_go = st.button("➕ 기사 정보 불러와서 추가", key=f"m_add_btn_{run}")

        def _row_inputs(name, init_rows, fields, add_label):
            """줄마다 일반 입력칸 + 삭제 버튼, 아래 추가 버튼 (표 칸은 한글 입력이 저장되지 않는 경우가 있어서).
            fields: [(이름, 너비, 예시)]. 반환: 내용이 있는 줄의 (값, ...) 목록."""
            key = f"{name}_{run}"
            if key not in st.session_state:
                st.session_state[key] = [{"id": i, "v": [str(x) for x in r]} for i, r in enumerate(init_rows)]
            rows = st.session_state[key]
            for n, r in enumerate(rows):
                cols = st.columns([w for _, w, _ in fields] + [1], vertical_alignment="bottom")
                for j, (label, _, hint) in enumerate(fields):
                    r["v"][j] = cols[j].text_input(label, value=r["v"][j], placeholder=hint,
                                                   key=f"{key}_{r['id']}_{j}",
                                                   label_visibility="visible" if n == 0 else "collapsed")
                if cols[-1].button("삭제", key=f"{key}_{r['id']}_x", width="stretch"):
                    st.session_state[key] = [x for x in rows if x["id"] != r["id"]]
                    st.rerun()
            if st.button(add_label, key=f"{key}_add"):
                rows.append({"id": max((x["id"] for x in rows), default=-1) + 1, "v": [""] * len(fields)})
                st.rerun()
            return [tuple(v.strip() for v in r["v"]) for r in rows if any(v.strip() for v in r["v"])]

        # ③ 기자 미팅
        st.markdown("##### ③ 기자 미팅")
        meetings = _row_inputs("m_meet", M["meetings"], [("매체", 2, "바이라인네트워크"), ("기자", 1.5, "홍길동"),
                                                         ("주요 내용", 5, "회사 소개, 인터뷰 피칭")], "➕ 미팅 추가")
        # ④ 다음 달 목표
        nm = M["month"] % 12 + 1
        st.markdown(f"##### ④ {nm}월 PR 목표")
        plans = _row_inputs("m_plan", M["plans"], [("형식", 1.5, "보도자료"), ("내용", 5, "한국관광공사 오픈 이노베이션"),
                                                   ("진행 상황", 2, "10/12 배포 예정")], "➕ 목표 추가")

        # ⑤ 월별 건수 (지난달까지) - 지난달 PDF/엑셀에서 불러온 값, 직접 고칠 수 있음. 이번 달은 기사 표에서 셈
        st.markdown("##### ⑤ 월별 건수 (월별 추이·전월 비교)")
        hist_rows = {k: list((M["trend_rows"] or {}).get(k) or [0] * 12) for k in TYPE_ORDER}
        if M["month"] > 1:
            with st.expander(
                f"1~{M['month'] - 1}월 형식별 건수 보기·고치기"
                + ("" if M["trend_rows"] else " · 지난달 PDF를 올리거나 여기에 직접 넣으면 PDF에 추이·전월 비교가 나옵니다"),
                expanded=not M["trend_rows"],
            ):
                hist_df = st.data_editor(
                    pd.DataFrame([{"월": f"{i + 1}월", **{k: int(hist_rows[k][i]) for k in TYPE_ORDER}}
                                  for i in range(M["month"] - 1)]),
                    hide_index=True, width="stretch", disabled=["월"],
                    key=f"m_hist_{run}_{st.session_state.get('m_hist_ver', 0)}",
                    column_config={k: st.column_config.NumberColumn(k, min_value=0, step=1) for k in TYPE_ORDER},
                )
                st.caption(f"{M['month']}월 숫자는 위 기사 표에서 자동으로 셉니다. "
                           "이 숫자들은 PDF에 함께 저장돼서, 다음 달엔 이번 PDF만 올리면 이어집니다.")
            for i, (_, r) in enumerate(hist_df.iterrows()):
                for k in TYPE_ORDER:
                    hist_rows[k][i] = 0 if pd.isna(r[k]) else int(r[k])
        has_hist = any(hist_rows[k][i] for k in TYPE_ORDER for i in range(M["month"] - 1))
        trend_input = hist_rows if has_hist else None

        # ⑥ 경쟁사 비교 (PDF 09) - 경쟁사도 네이버에서 같은 기준으로 모으고, 담당자는 형식만 확인
        st.markdown("##### ⑥ 경쟁사 비교")
        st.caption("경쟁사 이름을 넣고 수집하면 그달 네이버 기사를 모아 **보도자료 / 기획·인터뷰 / 주가·시황 / 단순언급**으로 자동 분류합니다. "
                   "틀린 형식만 고치세요. 비교 표의 우리 회사 숫자도 네이버 기사만 셉니다(②-1로 직접 넣은 기사 제외). "
                   "이름을 지우면 PDF에서 빠집니다.")
        cc1, cc2 = st.columns([5, 1.4], vertical_alignment="bottom")
        comp_names = cc1.text_input("경쟁사 (쉼표로 구분)", value=M.get("comp_names", ""), placeholder="버넥트, 비트맥스",
                                    key=f"m_comp_names_{run}")
        comp_go = cc2.button("🔎 경쟁사 기사 수집", key=f"m_comp_go_{run}", width="stretch")
        M["comp_names"] = comp_names
        names_now = [n.strip() for n in re.split(r"[,\n]", comp_names) if n.strip()]
        competitors = [c for c in (M.get("competitors") or []) if c["name"] in names_now]
        if RECORDS is not None and "comp_cats" not in M:  # 예전에 모은 작업·작업 파일: 저장해 둔 분류를 한 번 불러옴
            try:
                M["comp_cats"] = {c["name"]: c.get("category", "") for c in RECORDS.competitors(M.get("keyword") or M["company"])}
            except RecordsError:
                M["comp_cats"] = {}
        for c in competitors:  # 분류가 비어 있으면 저장해 둔 분류로
            if not (c.get("category") or "").strip():
                c["category"] = (M.get("comp_cats") or {}).get(c["name"], "")
        for c in competitors:
            with st.expander(f"{c['name']}" + (f" ({c['category']})" if c.get("category") else "") + f" · 기사 {len(c['articles'])}건"):
                c["category"] = st.text_input("분류 (PDF 표 맨 왼쪽 칸, 예: DAO / DAO,DSC / LOGI.FINE)",
                                              value=c.get("category", ""), key=f"m_comp_cat_{run}_{c['name']}")
                if not c["articles"]:
                    st.caption("이 달 네이버에 기업명이 정확히 들어간 기사가 없습니다. 이름이 맞는지 확인하세요.")
                    continue
                c_df = st.data_editor(
                    pd.DataFrame([{"형식": a["kind"], "매체": a["media"], "제목": a["title"], "게재일": a["date"], "URL": a["url"]}
                                  for a in c["articles"]]),
                    hide_index=True, width="stretch", disabled=["매체", "제목", "게재일", "URL"],
                    key=f"m_comp_{run}_{c['name']}",
                    column_config={
                        "형식": st.column_config.SelectboxColumn("형식", options=COMP_KINDS, width="small", required=True),
                        "매체": st.column_config.TextColumn("매체", width="small"),
                        "제목": st.column_config.TextColumn("제목", width="large"),
                        "게재일": st.column_config.DateColumn("게재일", format="MM-DD", width="small"),
                        "URL": st.column_config.LinkColumn("원문", display_text="열기", width="small"),
                    },
                )
                for (_, r), a in zip(c_df.iterrows(), c["articles"]):  # 고친 형식은 바로 저장 (다시 그려도 유지)
                    a["kind"] = r["형식"] if r["형식"] in COMP_KINDS else a["kind"]
                cs = competitor_summary(c["name"], c["articles"])
                st.caption(f"배포 {cs['n_rel']}건 · 보도자료 {cs['rel_articles']} · 기획·인터뷰 {cs['plan']} · "
                           f"주가·시황 {cs['stock']} · 단순언급 {cs['mention']} · 총 {cs['total']}건")
        if RECORDS is not None and competitors:
            # 빈 분류로 저장해 둔 분류를 지우지 않도록, 비어 있으면 저장된 값을 그대로 둠
            now_comp = [(c["name"], (c.get("category") or "").strip() or (M.get("comp_cats") or {}).get(c["name"], ""))
                        for c in competitors]
            if now_comp != M.get("comp_saved"):
                try:
                    RECORDS.save_competitors(M.get("keyword") or M["company"], [{"name": n, "category": k} for n, k in now_comp])
                    M["comp_saved"] = now_comp
                    M["comp_cats"] = dict(now_comp)
                except RecordsError as e:
                    st.caption(f"경쟁사 목록을 앱에 저장하지 못했습니다 (이번 작업에는 그대로 쓰입니다): {e}")
        comp_err = st.session_state.pop("m_comp_err", None)
        if comp_err:
            st.warning("경쟁사 기사를 가져오지 못했습니다: " + " / ".join(comp_err))

        meta = {"company": company_name.strip() or M["company"], "year": M["year"], "month": M["month"]}
        mdata, rel_dates, n_blank = compose(meta, articles, releases, meetings, plans, trend_input, competitors)

        # ⑦ 요약
        st.markdown("##### ⑦ 이달의 요약")
        s_key, auto_key = f"m_summary_{run}", f"m_summary_auto_{run}"
        auto_text = monthly_summary(mdata, rel_dates)
        # 아직 손대지 않았으면(자동 문장 그대로면) 표를 고칠 때마다 자동 문장도 새로 맞춤. 직접 고친 뒤에는 건드리지 않음
        if s_key not in st.session_state:
            st.session_state[s_key] = M["summary"] if M["summary"] is not None else auto_text
        elif st.session_state[s_key] == st.session_state.get(auto_key):
            st.session_state[s_key] = auto_text
        st.session_state[auto_key] = auto_text
        if st.button("↺ 자동 문장으로 다시 채우기", key=f"m_sum_reset_{run}",
                     help="표 내용(보도자료·매체 유형·단순 언급 묶음·전월 대비)으로 만든 문장으로 되돌립니다."):
            st.session_state[s_key] = auto_text
            st.rerun()
        summary_text = st.text_area(
            "PDF 1쪽에 들어갑니다 · 표 내용으로 자동으로 쓴 초안이니 자유롭게 고치세요 (비우면 빠짐)", height=130, key=s_key)

        if fix_go:  # 지금까지 고친 내용(형식·묶음·보도자료·미팅·목표·요약)은 그대로 두고 제목만 바꿔서 다시 그림
            cut = [{"제목": a["title"], "URL": a["url"], "_a": a} for a in articles
                   if a["title"].rstrip().endswith(("...", "…"))]
            with st.spinner(f"잘린 제목 {len(cut)}건을 원문에서 확인 중..."):
                dmap = load_domain_map()
                with ThreadPoolExecutor(max_workers=6) as pool:
                    list(pool.map(lambda r: complete_truncated_titles([r], dmap), cut))
            for r in cut:
                r["_a"]["title"] = r["제목"]
            M.update(articles=articles, releases=releases, meetings=meetings, plans=plans,
                     summary=summary_text, company=meta["company"], trend_rows=trend_input)
            st.session_state["m_run"] = run + 1
            st.rerun()

        if res_new:  # 결과보고서 PDF: 고친 내용은 그대로 두고 보도자료·기사만 채워서 다시 그림
            reports, errs = [], []
            for f in res_new:
                st.session_state["m_res_applied"].add(f.file_id)
                try:
                    reports.append(read_result_report(f.getvalue()))
                except Exception as e:
                    errs.append(f"{f.name}: {e}")
            if reports:
                added, matched, late = merge_result_reports(articles, releases, reports, M["year"], M["month"],
                                                            M.get("keyword") or M["company"])
                auto_group_mentions(articles)
                M.update(articles=sort_articles(articles), releases=releases, meetings=meetings, plans=plans,
                         summary=summary_text, company=meta["company"], trend_rows=trend_input)
                st.session_state["m_res_msg"] = (
                    "warning" if errs else "success",
                    f"결과보고서 {len(reports)}개를 반영했습니다: 보도자료 {', '.join(r['date'].strftime('%m/%d') for r in reports)} · "
                    f"기사 {matched}건 보도자료로 지정, {added}건 추가(다음·구글 등)"
                    + (f", 늦게 실린 같은 소식 {late}건도 보도자료로" if late else "")
                    + (" / 읽지 못한 파일: " + " / ".join(errs) if errs else ""))
                st.session_state["m_run"] = run + 1
                st.rerun()
            else:
                st.error("결과보고서 PDF를 읽지 못했습니다: " + " / ".join(errs))

        if comp_go:  # 고친 내용은 그대로 두고 경쟁사 기사만 새로 모음
            new_c, errs = [], []
            with st.spinner(f"경쟁사 {len(names_now)}곳 {M['month']}월 기사 수집 중..."):
                for nm in names_now:
                    try:
                        items_c = fetch_month_articles(nm, M["year"], M["month"], NAVER_CLIENT_ID, NAVER_CLIENT_SECRET)
                    except Exception as e:
                        errs.append(f"{nm} ({e})")
                        continue
                    old_cat = next((c.get("category", "") for c in (M.get("competitors") or []) if c["name"] == nm),
                                   (M.get("comp_cats") or {}).get(nm, ""))
                    new_c.append({"name": nm, "category": old_cat, "articles": [
                        {"url": it.get("originallink") or it.get("link"), "media": it["_media"], "title": clean_html(it["title"]),
                         "date": it["_dt"].date(), "kind": ""} for it in items_c]})
                cut = [{"제목": a["title"], "URL": a["url"], "_a": a} for c in new_c for a in c["articles"]
                       if a["title"].rstrip().endswith(("...", "…"))]
                if cut:  # 보도자료 목록에 나갈 제목이 잘리지 않게
                    dmap = load_domain_map()
                    with ThreadPoolExecutor(max_workers=6) as pool:
                        list(pool.map(lambda r: complete_truncated_titles([r], dmap), cut))
                    for r in cut:
                        r["_a"]["title"] = r["제목"]
                for c in new_c:
                    classify_competitor(c["name"], c["articles"])
            if errs:
                st.session_state["m_comp_err"] = errs
            M.update(articles=articles, releases=releases, meetings=meetings, plans=plans, summary=summary_text,
                     company=meta["company"], trend_rows=trend_input, competitors=new_c)
            st.session_state["m_run"] = run + 1
            st.rerun()

        if add_go:  # 지금까지 고친 내용을 저장한 뒤 기사를 붙이고 표를 다시 그림
            urls = [u.rstrip(".,)") for u in re.findall(r"https?://[^\s<>\"']+", add_text or "")]
            have = {normalize_url(a["url"]) for a in articles}
            new = []
            with st.spinner(f"기사 {len(urls)}건 정보 불러오는 중..."):
                domain_map = load_domain_map()
                for u in urls:
                    if normalize_url(u) in have:
                        continue
                    meta_a = fetch_article_meta(u, domain_map)
                    pub = meta_a["게재일자"].date() if meta_a["게재일자"] else date(M["year"], M["month"], 1)
                    t_new = meta_a["제목"] or u
                    new.append({"url": meta_a["URL"], "media": meta_a["매체명"], "title": t_new, "date": pub,
                                "kind": initial_kind(t_new, M.get("keyword") or M["company"], None),
                                "include": True, "group": "", "naver": False, "portal": "구글"})
                    have.add(normalize_url(u))
            merged = articles + new
            # 새로 넣은 기사도 같은 기준으로: 우리 보도자료와 같은 소식이면 보도자료, 단순언급은 같은 소식끼리 묶음
            n_rel = auto_mark_releases(merged, releases, M.get("keyword") or M["company"], only={a["url"] for a in new})
            n_grp = auto_group_mentions(merged)
            M.update(articles=sort_articles(merged), releases=releases, meetings=meetings, plans=plans,
                     summary=summary_text, company=meta["company"], trend_rows=trend_input, auto_note=(n_rel, n_grp))
            st.session_state["m_run"] = run + 1
            st.rerun()

        # 집계 미리보기
        t = mdata["types"]
        st.caption(
            "집계: " + " · ".join(f"{k} {t[k]}" for k in t if t[k]) + f" · 합계 **{sum(t.values())}건**"
            + (" | 보도자료별: " + " · ".join(f"{i + 1}) {r['count']}건" for i, r in enumerate(mdata["releases"]))
               if mdata["releases"] else "")
            + f" | 단순 언급 주제 {len(mdata['mentions'])}개"
        )
        if n_blank:
            st.warning(f"형식이 비어 있는 기사 {n_blank}건은 PDF에서 빠집니다. 표에서 형식을 골라주세요.")
        no_release = sum(1 for a in articles if a["include"] and a["kind"] == "보도자료"
                         and assign_release(a, rel_dates) is None)
        if no_release:
            why = "① 보도자료 목록이 비어 있어" if not releases else "배포일보다 먼저 실린 기사라"
            st.warning(f"형식이 보도자료인데 {why} 어느 보도자료에도 묶이지 않은 기사 {no_release}건이 있습니다 "
                       "(PDF에서 '기획·기타'로 나갑니다). 보도자료 목록이나 기사 형식을 확인하세요.")

        try:
            m_pdf = build_monthly_pdf(mdata, rel_dates, summary_text)
        except Exception as e:
            st.error(f"PDF를 만들지 못했습니다: {e}")
            m_pdf = None
        fname = f"{M['year']}년_{M['month']}월_{meta['company']}_PR리포트"
        b1, b2, b3 = st.columns(3)
        if m_pdf:
            b1.download_button("📑 PDF 리포트 다운로드", data=m_pdf, file_name=f"{fname}.pdf", mime="application/pdf",
                               type="primary", width="stretch", key="m_dl_pdf",
                               on_click=_save_month_record if RECORDS else "ignore",
                               args=(meta["company"], M["year"], M["month"], record_from_monthly(mdata)) if RECORDS else None,
                               help="다음 달에 이 PDF를 '지난달 PDF 리포트'에 올리면 월별 추이·전월 비교가 이어집니다. "
                                    "받을 때 이 달 기록이 앱에 저장되어 연간 PR리포트에 쓰입니다.")
        m_saved = st.session_state.pop("m_saved_msg", None)
        if m_saved:
            getattr(st, m_saved[0])(m_saved[1])
        b2.download_button(
            "💾 작업 저장 (중간 저장용)",
            data=dump_month_work(meta, articles, releases, meetings, plans, summary_text, trend_input, competitors),
            file_name=f"월간작업_{meta['company']}_{M['year']}{M['month']:02d}.json", mime="application/json",
            width="stretch", on_click="ignore", key="m_dl_work",
            help="작업을 나중에 이어서 하려면 이 파일을 받아두었다가 맨 위 '이전 작업 불러오기'에 올리세요.",
        )
        m_preview_open = st.session_state.get("m_pdf_preview_open", False)
        if b3.button("🙈 미리보기 닫기" if m_preview_open else "👁 PDF 미리보기", width="stretch",
                     key="m_pdf_preview_btn", disabled=not m_pdf):
            st.session_state["m_pdf_preview_open"] = not m_preview_open
            st.rerun()
        if m_preview_open and m_pdf:
            with st.container(border=True):
                with st.spinner("미리보기 만드는 중..."):
                    m_pages = _pdf_page_images(m_pdf)
                st.caption(f"PDF 미리보기 · {len(m_pages)}쪽 — 위에서 표·입력을 바꾸면 바로 반영됩니다.")
                _, m_mid, _ = st.columns([1, 6, 1])
                for img in m_pages:
                    m_mid.image(img, width="stretch")

# ------------------------------------------------------------------
# 탭: 연간 PR리포트 (월간 PR리포트 엑셀로 1년 치 집계)
# ------------------------------------------------------------------
with tab_y:
    st.caption(
        "월간 PR리포트 탭에서 PDF를 받을 때마다 그 달 기록이 앱에 저장됩니다. **고객사와 연도만 고르면** 저장된 기록으로 연간 PDF를 만듭니다. "
        "앱 이전에 엑셀로 만든 달(올해 가장 최근 달 엑셀, 지난 해 12월 엑셀)이나 기록이 없는 달의 월간 PDF는 아래에서 올리고, "
        "'기록으로 저장'을 한 번 누르면 다음부터는 파일 없이 됩니다. "
        "그 해 월간 기록이 없는 고객사는 **보도자료 결과보고서 기록**으로 만듭니다 (보도자료 기사만 집계)."
    )
    companies = _stored_companies()
    yk1, yk2, yk3 = st.columns([3, 1.2, 1.6], vertical_alignment="bottom")
    if companies:
        y_pick = yk1.selectbox("고객사 (저장된 기록)", companies, key="y_pick")
    else:
        y_pick = yk1.text_input("고객사", key="y_pick_text",
                                help="아직 저장된 기록이 없습니다. 아래에서 파일을 올리고 '기록으로 저장'을 누르세요.")
    y_year = yk2.number_input("연도", min_value=2000, max_value=2100, value=date.today().year, step=1, key="y_year")
    y_go = yk3.button("📂 저장된 기록으로 만들기", type="primary", width="stretch", disabled=not (RECORDS and y_pick))
    with st.expander("파일 올리기 (기록이 없는 달 채우기 · 처음 한 번)", expanded=not companies):
        y_pdfs = st.file_uploader("월간 PDF (이 앱에서 만든 월간 PR리포트, 여러 개)", type=["pdf"],
                                  accept_multiple_files=True, key="y_pdfs")
        yc1, yc2 = st.columns(2)
        y_cur = yc1.file_uploader("그 해 PR리포트 엑셀 (엑셀로 만든 달이 있을 때 · 가장 최근 달 파일)", type=["xlsx"], key="y_cur")
        y_prev = yc2.file_uploader("지난 해 PR리포트 엑셀 (해마다 12월 파일, 여러 개)", type=["xlsx"],
                                   accept_multiple_files=True, key="y_prev")
        y_res = st.file_uploader("보도자료 결과보고서 누적 엑셀 (월간 리포트가 없는 고객사 · 선택) — 올리면 기사별 제목·URL로 포털·기자·하이라이트까지 채웁니다",
                                 type=["xlsx"], key="y_res")
    y_has = bool(y_pdfs) or y_cur is not None or bool(y_prev)
    y_key = (("files", tuple(f.file_id for f in y_pdfs or []), y_cur.file_id if y_cur else None,
              tuple(f.file_id for f in y_prev or [])) if y_has else None)
    if y_res is not None and not y_has and y_pick:
        y_key = ("releases", y_pick, int(y_year), y_res.file_id)
    if y_go:
        y_key = ("stored", y_pick, int(y_year), y_res.file_id if y_res else None, st.session_state.get("y_run", 0))
    if y_key and st.session_state.get("y_key") != y_key:
        st.session_state["y_key"] = y_key
        try:
            with st.spinner("기록 읽는 중..."):
                stored = (lambda c: RECORDS.monthly(c)) if RECORDS else None
                m_recs = RECORDS.monthly(y_pick) if (RECORDS and y_key[0] != "files") else {}
                if y_key[0] != "files" and not any(k.startswith(f"{int(y_year)}-") for k in m_recs):
                    # 그 해 월간 기록이 없음 -> 보도자료 결과보고서 기록(+ 올린 누적 엑셀)으로
                    base_y = load_from_releases(y_pick, int(y_year), RECORDS.history(y_pick) if RECORDS else [],
                                                y_res.getvalue() if y_res else None)
                elif y_key[0] != "files":
                    base_y = load_annual(stored=m_recs, company=y_pick, year=int(y_year))
                else:
                    base_y = load_annual(y_cur.getvalue() if y_cur else None, [f.getvalue() for f in y_prev or []],
                                         [f.getvalue() for f in y_pdfs or []], stored=stored,
                                         company=y_pick or None, year=int(y_year))
                base_y["saved_years"] = [] if base_y.get("release_only") else add_saved_years(base_y, st.secrets)
                st.session_state["annual"] = base_y
        except Exception as e:
            st.session_state["annual"] = None
            st.error(f"연간 리포트를 만들 기록을 읽지 못했습니다: {e}")
        st.session_state["y_run"] = st.session_state.get("y_run", 0) + 1
    Y = st.session_state.get("annual")
    if Y and RECORDS and Y.get("by_year"):
        n_months = sum(len(v) for v in Y["by_year"].values())
        if n_months and st.button(f"💾 올린 파일의 {n_months}개월을 '{Y['company']}' 기록으로 저장 (다음부터 파일 없이)", key="y_save_rec"):
            try:
                RECORDS.save_months(Y["company"], {f"{y}-{m:02d}": month_to_record(md)
                                                   for y, ms in Y["by_year"].items() for m, md in ms.items()})
                _stored_companies.clear()
                st.success("저장했습니다. 다음부터는 고객사와 연도만 고르면 됩니다.")
            except RecordsError as e:
                st.error(f"저장하지 못했습니다: {e}")
    if Y:
        run = st.session_state["y_run"]
        partial = Y["last_month"] < 12
        R_ONLY = bool(Y.get("release_only"))
        st.success(f"{Y['company']} {Y['year']}년 1~{Y['last_month']}월 · {'보도자료 기사' if R_ONLY else '주요 기사'} {len(Y['articles'])}건 · "
                   f"보도자료 {len(Y['releases'])}건" + ("" if R_ONLY else f" · 기자 미팅 {len(Y['meetings'])}회")
                   + (" · 지난 해 " + ", ".join(f"{p['year']}년" + ("(저장된 기록)" if p.get("saved") else "") for p in Y["prev_years"])
                      if Y["prev_years"] else ""))
        for note in Y.get("notes", []):
            st.warning(note)
        if not any(p["year"] == Y["year"] - 1 for p in Y["prev_years"]):
            st.info(f"{Y['year'] - 1}년 기록이 없어 전년 대비 수치와 월별 추이의 전년 점선은 빠집니다. "
                    + (f"{Y['year'] - 1}년 보도자료 결과보고서 기록이 쌓이면 들어갑니다." if R_ONLY else
                       f"{Y['year'] - 1}년 12월 PR리포트 엑셀을 올리고 기록으로 저장하면 들어갑니다."))
        elif partial:
            st.caption(f"올해가 {Y['last_month']}월까지라 전년 대비는 {Y['year'] - 1}년 1~{Y['last_month']}월과 비교합니다.")
        y_company = st.text_input("PDF에 표시할 고객사명", value=Y["company"], key=f"y_company_{run}")

        # ① 보도자료
        st.markdown("##### ① 보도자료 확인")
        if R_ONLY:
            st.caption("보도자료 결과보고서 기록입니다. 이름은 결과보고서에 저장한 짧은 주제(없으면 제목), **주제** 분류는 제목으로 추정했으니 확인하세요.")
        else:
            st.caption("달마다 보도자료 표를 모아 달을 넘겨 이어 실린 건은 하나로 합쳤습니다. **배포일**은 그 달 보도자료 기사가 몰린 날짜로, "
                       "**주제**는 제목으로 추정했으니 확인하세요. 배포일로 요일별 평균과 주요 매체 수를 셉니다.")
        rel_df = st.data_editor(
            pd.DataFrame([{"보도자료": r["title"], "배포일": r["date"], "주제": r["topic"], "게재 수": r["n"]} for r in Y["releases"]],
                         columns=["보도자료", "배포일", "주제", "게재 수"]),
            hide_index=True, width="stretch", num_rows="dynamic", key=f"y_rel_{run}",
            column_config={
                "보도자료": st.column_config.TextColumn("보도자료", width="large"),
                "배포일": st.column_config.DateColumn("배포일", format="YYYY-MM-DD"),
                "주제": st.column_config.SelectboxColumn("주제", options=TOPICS),
                "게재 수": st.column_config.NumberColumn("게재 수", min_value=0, step=1),
            },
        )
        y_releases = []
        for _, r in rel_df.iterrows():
            t = "" if pd.isna(r["보도자료"]) else str(r["보도자료"]).strip()
            if t:
                dd = r["배포일"]
                y_releases.append({"title": t, "date": dd if isinstance(dd, date) and not pd.isna(dd) else None,
                                   "topic": "" if pd.isna(r["주제"]) else str(r["주제"]),
                                   "n": 0 if pd.isna(r["게재 수"]) else int(r["게재 수"])})
        if any(r["date"] is None for r in y_releases):
            st.warning("배포일이 빈 보도자료가 있습니다. 배포일을 넣어야 요일별 평균·주요 매체 수에 들어갑니다.")

        # ② 하이라이트
        st.markdown("##### ② 하이라이트 (최대 6건)")
        st.caption("인터뷰·기획·기고 기사와 보도자료마다 대표 기사(매체 영향력이 가장 큰 기사)입니다. "
                   "가장 많이 실린 보도자료와 인터뷰를 먼저 골라 두었습니다. PDF 카드를 누르면 기사로 이동합니다.")
        _kname = {"release": "보도자료", "plan": "기획", "interview": "인터뷰", "contrib": "기고"}
        cands = highlight_candidates(Y["articles"], y_releases)
        picked = default_highlights(cands, y_releases, fill_releases=R_ONLY)
        hl_df = st.data_editor(
            pd.DataFrame([{"넣기": (a["url"] or a["title"]) in picked, "형식": _kname[a["kind"]], "매체": a["media"],
                           "제목": a["title"], "게재일": a["date"], "URL": a["url"]} for a in cands],
                         columns=["넣기", "형식", "매체", "제목", "게재일", "URL"]),
            hide_index=True, width="stretch", height=min(38 + 35 * max(len(cands), 1), 420),
            disabled=["형식", "매체", "제목", "게재일", "URL"], key=f"y_hl_{run}",
            column_config={
                "넣기": st.column_config.CheckboxColumn("넣기", width="small"),
                "제목": st.column_config.TextColumn("제목", width="large"),
                "게재일": st.column_config.DateColumn("게재일", format="MM-DD", width="small"),
                "URL": st.column_config.LinkColumn("원문", display_text="열기", width="small"),
            },
        )
        y_highlights = [a for (_, r), a in zip(hl_df.iterrows(), cands) if bool(r["넣기"])]
        if len(y_highlights) > 6:
            st.warning(f"{len(y_highlights)}건을 골랐습니다. PDF에는 게재일 순으로 앞 6건만 들어갑니다.")

        # ③ 포털 · 기자명 (엑셀에 없어서 기사마다 확인)
        st.markdown("##### ③ 포털·기자명 확인")
        st.caption("월간 리포트에는 포털(네이버 CP·검색제휴·다음·구글)과 기자명이 없어서 기사마다 확인합니다 (1~2분). "
                   "확인하기 전에는 PDF에서 '포털별 게재 수'와 '기자 TOP 5'가 빠집니다. 기자명은 기사 본문의 'OOO 기자'를 읽은 것이라 아래 표에서 고칠 수 있습니다.")
        checkable = [a for a in Y["articles"] if not a.get("no_detail")]
        if R_ONLY and len(checkable) < len(Y["articles"]):
            st.caption("저장된 결과보고서 기록에는 기사별 제목·URL이 없어 그 보도자료 기사는 확인하지 못합니다. "
                       "위 '파일 올리기'에서 결과보고서 누적 엑셀을 올리면 확인할 수 있습니다.")
        if st.button("🔎 포털·기자명 확인", key=f"y_check_{run}", disabled=not checkable):
            arts = checkable
            bar = st.progress(0.0, text="기사 확인 중...")

            def _check(a):
                portal = check_portal(a, NAVER_CLIENT_ID, NAVER_CLIENT_SECRET) if NAVER_CLIENT_ID and a["title"] else None
                return portal, fetch_reporter(a["url"]) if a["url"] else ""

            with ThreadPoolExecutor(max_workers=6) as pool:
                futs = {pool.submit(_check, a): a for a in arts}
                for n, fut in enumerate(as_completed(futs), 1):
                    a = futs[fut]
                    try:
                        a["portal"], a["reporter"] = fut.result()
                    except Exception:
                        a["portal"], a["reporter"] = None, ""
                    bar.progress(n / len(arts), text=f"기사 확인 [{n}/{len(arts)}]")
            bar.empty()
            st.session_state["y_rep_ver"] = st.session_state.get("y_rep_ver", 0) + 1
        y_articles = Y["articles"]
        if any(a["reporter"] is not None for a in Y["articles"]):
            rep_df = st.data_editor(
                pd.DataFrame([{"매체": a["media"], "제목": a["title"], "기자": a["reporter"] or "", "포털": a["portal"]}
                              for a in Y["articles"]], columns=["매체", "제목", "기자", "포털"]).astype({"기자": "str"}),
                hide_index=True, width="stretch", height=320, disabled=["매체", "제목"],
                key=f"y_rep_{run}_{st.session_state.get('y_rep_ver', 0)}",
                column_config={"제목": st.column_config.TextColumn("제목", width="large"),
                               "포털": st.column_config.SelectboxColumn("포털", options=PORTALS)},
            )
            y_articles = [dict(a, reporter=("" if pd.isna(r["기자"]) else str(r["기자"]).strip()),
                               portal=(None if pd.isna(r["포털"]) else r["포털"]))
                          for (_, r), a in zip(rep_df.iterrows(), Y["articles"])]
            n_named = sum(1 for a in y_articles if a["reporter"])
            st.caption(f"기자명을 찾은 기사 {n_named}/{len(y_articles)}건 · 빈 칸은 기자 TOP 5 집계에서 빠집니다.")
        y_base = dict(Y, articles=y_articles)

        # ④ 요약 · 총 정리 (표 내용으로 쓴 초안, 직접 고치면 그대로 둠)
        draft = compose_annual(y_base, y_company.strip() or Y["company"], y_releases, y_highlights, "", {})
        st.markdown("##### ④ 올해의 요약")
        s_key, s_auto = f"y_summary_{run}", f"y_summary_auto_{run}"
        auto_s = default_summary(draft)
        if s_key not in st.session_state or st.session_state[s_key] == st.session_state.get(s_auto):
            st.session_state[s_key] = auto_s
        st.session_state[s_auto] = auto_s
        y_summary = st.text_area("PDF 1쪽에 들어갑니다 · 자동으로 쓴 초안이니 자유롭게 고치세요 (비우면 빠짐)", height=110, key=s_key)

        st.markdown("##### ⑤ 총 정리")
        st.caption("한 줄이 PDF에서 한 항목이 됩니다. 수치로 쓸 수 있는 줄만 미리 채웠으니 나머지는 직접 써 주세요. 세 칸 모두 비우면 총 정리는 빠집니다.")
        auto_w = default_wrap(draft)
        y_wrap = {}
        wcols = st.columns(3)
        for col, (k, label) in zip(wcols, (("good", "잘 된 점"), ("bad", "아쉬운 점"), ("plan", f"{Y['year'] + 1} 제언"))):
            wk, wa = f"y_wrap_{k}_{run}", f"y_wrap_{k}_auto_{run}"
            text = "\n".join(auto_w[k])
            if wk not in st.session_state or st.session_state[wk] == st.session_state.get(wa):
                st.session_state[wk] = text
            st.session_state[wa] = text
            y_wrap[k] = [x for x in col.text_area(label, height=150, key=wk).splitlines() if x.strip()]

        y_data = compose_annual(y_base, y_company.strip() or Y["company"], y_releases, y_highlights, y_summary, y_wrap)
        try:
            y_pdf = build_annual_pdf(y_data)
        except Exception as e:
            st.error(f"PDF를 만들지 못했습니다: {e}")
            y_pdf = None
        yb1, yb2 = st.columns(2)
        if y_pdf:
            yb1.download_button("📑 연간 PDF 리포트 다운로드", data=y_pdf,
                                file_name=f"{Y['year']}년_{y_data['company']}_연간_PR리포트.pdf", mime="application/pdf",
                                type="primary", width="stretch", on_click="ignore", key="y_dl_pdf")
        y_open = st.session_state.get("y_preview_open", False)
        if yb2.button("🙈 미리보기 닫기" if y_open else "👁 PDF 미리보기", width="stretch", key="y_preview_btn", disabled=not y_pdf):
            st.session_state["y_preview_open"] = not y_open
            st.rerun()
        if y_open and y_pdf:
            with st.container(border=True):
                with st.spinner("미리보기 만드는 중..."):
                    y_pages = _pdf_page_images(y_pdf)
                st.caption(f"PDF 미리보기 · {len(y_pages)}쪽 — 위에서 표·입력을 바꾸면 바로 반영됩니다.")
                _, y_mid, _ = st.columns([1, 6, 1])
                for img in y_pages:
                    y_mid.image(img, width="stretch")

# ------------------------------------------------------------------
# 탭 3: 네이버 기사 수집
# ------------------------------------------------------------------
with tab3:
    st.caption("지정한 기간에 게재된, 키워드가 포함된 네이버 기사를 모두 모아 엑셀로 만듭니다. 리포트 양식 없이 목록만 뽑습니다.")

    with st.form("daily_form"):
        date_range = st.date_input(
            "기간",
            value=(date.today(), date.today()),
            key="daily_date_range",
        )
        keywords_text = st.text_area(
            "키워드 (한 단어로 입력)",
            placeholder="예)딥파인",
            key="daily_keywords",
        )
        submitted3 = st.form_submit_button("기사 수집", type="primary")

    if submitted3:
        keywords = [k.strip() for k in keywords_text.splitlines() if k.strip()]
        if isinstance(date_range, (list, tuple)):
            start_date = date_range[0]
            end_date = date_range[1] if len(date_range) > 1 else date_range[0]
        else:
            start_date = end_date = date_range

        if not keywords:
            st.error("키워드를 최소 1개 입력하세요.")
        elif start_date > end_date:
            st.error("시작일이 종료일보다 늦을 수 없습니다.")
        elif not NAVER_CLIENT_ID:
            st.error("네이버 API 키가 없어 진행할 수 없습니다.")
        else:
            start_str = start_date.strftime("%Y-%m-%d")
            window_days = (end_date - start_date).days
            keyword_coverage = []
            with st.spinner(f"네이버에서 {len(keywords)}개 키워드 검색 중..."):
                for kw in keywords:
                    try:
                        cov = collect_coverage(
                            kw, start_str, window_days=window_days, require_text=kw, verify_relevance=False
                        )
                    except Exception as e:
                        st.error(f"'{kw}' 검색 실패: {e}")
                        cov = []
                    keyword_coverage.append((kw, cov))

            total = sum(len(cov) for _, cov in keyword_coverage)
            wb = openpyxl.Workbook()
            wb.remove(wb.active)
            if start_date == end_date:
                sheet_name = start_date.strftime("%y%m%d")
                date_str = start_date.strftime("%Y%m%d")
            else:
                sheet_name = f"{start_date.strftime('%y%m%d')}-{end_date.strftime('%y%m%d')}"
                date_str = f"{start_date.strftime('%Y%m%d')}-{end_date.strftime('%Y%m%d')}"

            with st.spinner("고정 목록에 없는 매체는 기사 페이지에서 매체명 자동 인식 중..."):
                unmapped, auto_detected = build_daily_sheet(wb, sheet_name, keyword_coverage)

            buf = io.BytesIO()
            wb.save(buf)
            buf.seek(0)
            filename = f"네이버기사수집_{date_str}.xlsx"

            st.success(f"완료! 총 {total}건 수집됨.")
            for kw, cov in keyword_coverage:
                st.caption(f"- {kw}: {len(cov)}건")
            if auto_detected:
                lines = "\n".join(f"- {d} → {n}" for d, n in sorted(auto_detected.items()))
                st.info(
                    "다음 매체는 고정 목록에 없어서 기사 페이지에서 자동으로 인식했습니다 "
                    "(맞는지 확인해보고, domain_to_media.json에 추가해두면 다음부턴 더 빨라져요):\n"
                    + lines
                )
            if unmapped:
                st.warning(
                    "매체명을 자동으로도 못 찾은 도메인: " + ", ".join(sorted(unmapped))
                    + " — 직접 확인해서 domain_to_media.json에 추가해주세요."
                )
            st.download_button(
                "⬇️ 엑셀 다운로드",
                data=buf,
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="daily_download",
            )
