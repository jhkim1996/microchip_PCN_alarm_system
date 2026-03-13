import json
import tempfile
from pathlib import Path

import pandas as pd
import streamlit as st

from email_sender import build_body, build_subject, send_all
from pcn_checker import (
    fetch_recent_pcns,
    find_matching_customers_for_part,
    load_customer_parts,
    match_parts_to_pcns,
    search_pcns_by_part,
)


st.set_page_config(page_title="Microchip PCN 알림 시스템", page_icon="microchip_icon.png", layout="wide")

DEFAULT_EXCEL = "data/Report_260220_EndCustomer_PartNumber_with_Emails.xlsx"
DEFAULT_SENDER_NAME = "infuse"


def save_uploaded_file(uploaded_file) -> str:
    suffix = Path(uploaded_file.name).suffix or ".xlsx"
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp.write(uploaded_file.getbuffer())
        return tmp.name


def flatten_matched(matched: list[dict]) -> pd.DataFrame:
    rows = []
    for company_info in matched:
        company = company_info.get("company", "")
        email = company_info.get("email", "")
        for p in company_info.get("pcns", []):
            rows.append(
                {
                    "선택": False,
                    "업체명": company,
                    "이메일": email,
                    "PCN 번호": p.get("pcn_number", ""),
                    "발행일": p.get("date", ""),
                    "변경 유형": p.get("pcn_type", ""),
                    "영향 파트": p.get("part_number", ""),
                    "설명": p.get("description", ""),
                    "상세 링크": p.get("pcn_url", ""),
                }
            )
    if not rows:
        return pd.DataFrame(
            columns=["선택", "업체명", "이메일", "PCN 번호", "발행일", "변경 유형", "영향 파트", "설명", "상세 링크"]
        )
    return pd.DataFrame(rows)


def rebuild_selected_companies(df: pd.DataFrame) -> list[dict]:
    if df.empty:
        return []

    selected_df = df[df["선택"] == True].copy()
    if selected_df.empty:
        return []

    grouped = {}
    for _, row in selected_df.iterrows():
        key = (str(row["업체명"]), str(row["이메일"]))
        if key not in grouped:
            grouped[key] = {
                "company": str(row["업체명"]),
                "email": str(row["이메일"]),
                "pcns": [],
            }

        grouped[key]["pcns"].append(
            {
                "pcn_number": str(row["PCN 번호"]),
                "date": str(row["발행일"]),
                "description": str(row["설명"]),
                "pcn_type": str(row["변경 유형"]),
                "part_number": str(row.get("영향 파트", "") or ""),
                "pcn_url": str(row.get("상세 링크", "") or ""),
            }
        )

    return list(grouped.values())


def preview_block(company_info: dict, sender_name: str):
    company = company_info["company"]
    email = company_info["email"]
    pcns = company_info["pcns"]
    subject = build_subject(pcns)
    body = build_body(company, pcns, sender_name)

    st.markdown(f"### {company}")
    st.write(f"**수신자:** {email}")
    st.write(f"**제목:** {subject}")
    st.text_area(
        f"본문 미리보기 - {company}",
        value=body,
        height=320,
        key=f"preview_{company}_{email}",
    )


def render_pcn_table(pcns: list[dict], key_prefix: str):
    if not pcns:
        st.info("조회된 PCN이 없습니다.")
        return

    rows = []
    for item in pcns:
        rows.append(
            {
                "발행일": item.get("date", ""),
                "PCN 번호": item.get("pcn_number", ""),
                "설명": item.get("description", ""),
                "유형": item.get("pcn_type", ""),
                "매칭 근거": item.get("match_reason", ""),
                "상세 링크": item.get("pcn_url", item.get("detail_url", "")),
                "영향 CSV": item.get("affected_cpn_csv_url", ""),
                "매칭 라인": " | ".join(item.get("matching_lines", []) or []),
            }
        )

    df = pd.DataFrame(rows)

    st.dataframe(
        df,
        width="stretch",
        hide_index=True,
        column_config={
            "설명": st.column_config.TextColumn(width="large"),
            "상세 링크": st.column_config.LinkColumn(
                "상세 링크",
            ),
            "영향 CSV": st.column_config.LinkColumn(
                "영향 CSV",
            ),
        },
    )

    st.download_button(
        f"{key_prefix} JSON 다운로드",
        data=json.dumps(pcns, ensure_ascii=False, indent=2),
        file_name=f"{key_prefix}.json",
        mime="application/json",
        key=f"download_{key_prefix}",
    )


def render_match_editor(df_key: str, editor_key: str, active_source_label: str):
    result_df = st.session_state.get(df_key, pd.DataFrame())
    if result_df.empty:
        st.info("매칭 결과가 없습니다.")
        return

    version_key = f"{editor_key}_version"
    if version_key not in st.session_state:
        st.session_state[version_key] = 0

    c_btn1, c_btn2, c_btn3 = st.columns([1, 1, 4])
    if c_btn1.button("전체 선택", key=f"select_all_{editor_key}"):
        result_df = result_df.copy()
        result_df["선택"] = True
        st.session_state[df_key] = result_df
        st.session_state[version_key] += 1
        if st.session_state.get("active_source") == active_source_label:
            st.session_state["active_result_df"] = result_df.copy()
        st.rerun()

    if c_btn2.button("전체 해제", key=f"clear_all_{editor_key}"):
        result_df = result_df.copy()
        result_df["선택"] = False
        st.session_state[df_key] = result_df
        st.session_state[version_key] += 1
        if st.session_state.get("active_source") == active_source_label:
            st.session_state["active_result_df"] = result_df.copy()
        st.rerun()

    editor_widget_key = f"{editor_key}_{st.session_state[version_key]}"
    edited_df = st.data_editor(
        st.session_state.get(df_key, result_df),
        width="stretch",
        hide_index=True,
        num_rows="fixed",
        key=editor_widget_key,
        column_config={
            "선택": st.column_config.CheckboxColumn(required=True),
            "설명": st.column_config.TextColumn(width="large"),
            "상세 링크": st.column_config.LinkColumn("상세 링크"),
        },
    )
    st.session_state[df_key] = edited_df
    if st.session_state.get("active_source") == active_source_label:
        st.session_state["active_result_df"] = edited_df.copy()

    selected_count = int((edited_df["선택"] == True).sum())
    selected_companies = rebuild_selected_companies(edited_df)
    c1, c2, c3 = st.columns(3)
    c1.metric("총 매칭 행", len(edited_df))
    c2.metric("선택 행", selected_count)
    c3.metric("선택 업체 수", len(selected_companies))

    if st.button(f"현재 선택 결과를 메일 탭에 반영", key=f"apply_{editor_key}"):
        st.session_state["active_result_df"] = edited_df.copy()
        st.session_state["active_source"] = active_source_label
        st.success("메일 탭에 반영했습니다.")


def render_customer_hits_table(rows: list[dict]):
    if not rows:
        st.info("입력한 파트와 직접 일치하는 업체 파트가 없습니다.")
        return
    df = pd.DataFrame(rows)
    df = df.rename(columns={"company": "업체명", "email": "이메일", "part_number": "보유 파트"})
    st.dataframe(df, width="stretch", hide_index=True)


def init_state():
    defaults = {
        "excel_path": "",
        "recent_pcns": [],
        "recent_matched": [],
        "recent_df": pd.DataFrame(),
        "part_pcns": [],
        "part_matched": [],
        "part_df": pd.DataFrame(),
        "part_customer_hits": [],
        "active_result_df": pd.DataFrame(),
        "active_source": "",
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


init_state()

st.title("Microchip PCN 알림 시스템")
st.caption("MICROCHIP PCN 정보를 조회하여 고객에게 알림 메일을 작성/발송하는 시스템입니다.")

with st.sidebar:
    st.header("설정")
    days_back = st.number_input("최근 N일 PCN 조회", min_value=1, max_value=60, value=7, step=1)
    sender_name = st.text_input("발신자명", value=DEFAULT_SENDER_NAME)
    dry_run = st.checkbox("DRY RUN (실제 발송 안 함)", value=False)
    headless = st.checkbox("브라우저 숨김 실행", value=True)
    inspect_docs = st.checkbox("파트 검색 시 Affected CPN CSV도 확인", value=True)

    st.markdown("---")
    st.subheader("엑셀 파일")
    uploaded_excel = st.file_uploader("고객 Part / Email 엑셀 업로드", type=["xlsx", "xlsm"])
    use_default_excel = st.checkbox("현재 폴더 기본 엑셀 사용", value=True)

    if uploaded_excel is not None:
        saved_path = save_uploaded_file(uploaded_excel)
        st.session_state["excel_path"] = saved_path
        st.success(f"업로드 사용: {uploaded_excel.name}")
    elif use_default_excel and Path(DEFAULT_EXCEL).exists():
        st.session_state["excel_path"] = DEFAULT_EXCEL
        st.info(f"기본 엑셀 사용: {DEFAULT_EXCEL}")
    else:
        st.session_state["excel_path"] = ""

excel_path = st.session_state.get("excel_path", "")

recent_tab, part_tab, preview_tab, send_tab = st.tabs(["최근 PCN 조회", "파트 검색", "메일 미리보기", "발송"])

with recent_tab:
    st.subheader("최근 PCN 조회")
    st.write(f"조회 기간: 최근 **{int(days_back)}일**")
    if st.button("PCN 조회 + 고객 매칭 시작", type="primary", key="btn_recent"):
        with st.spinner("최근 PCN 조회 및 매칭 중입니다..."):
            try:
                pcns = fetch_recent_pcns(days_back=int(days_back), headless=headless)
                st.session_state["recent_pcns"] = pcns

                if excel_path:
                    customer_parts = load_customer_parts(excel_path)
                    matched = match_parts_to_pcns(customer_parts, pcns)
                else:
                    matched = []
                    st.warning("엑셀 파일이 없어 업체 매칭은 건너뛰었습니다.")

                recent_df = flatten_matched(matched)
                st.session_state["recent_matched"] = matched
                st.session_state["recent_df"] = recent_df
                st.session_state["active_result_df"] = recent_df.copy()
                st.session_state["active_source"] = "recent"

                st.success(f"PCN {len(pcns)}건 조회, 매칭 업체 {len(matched)}개 확인")
            except Exception as e:
                st.exception(e)

    st.markdown("### 조회된 PCN")
    render_pcn_table(st.session_state.get("recent_pcns", []), "recent_pcns")

    st.markdown("### 업체 매칭 결과")
    render_match_editor("recent_df", "recent_editor", "recent")

with part_tab:
    st.subheader("파트 검색 → 관련 PCN 확인 → 업체 매칭")
    part_query = st.text_input("검색할 파트 번호", value=st.session_state.get("last_part_query", ""), key="part_query")
    st.caption("검색할 파트 번호를 입력 후 파트 검색 + 고객 매칭 시작을 눌러주시면 검색이 시작됩니다.")

    if st.button("파트 검색 + 고객 매칭 시작", type="primary", key="btn_part_search"):
        if not part_query.strip():
            st.error("파트 번호를 입력해주세요.")
        else:
            st.session_state["last_part_query"] = part_query.strip()
            with st.spinner("파트 검색 중입니다..."):
                try:
                    pcns = search_pcns_by_part(
                        part_query=part_query.strip(),
                        headless=headless,
                        inspect_docs=inspect_docs,
                    )
                    st.session_state["part_pcns"] = pcns

                    if excel_path:
                        customer_parts = load_customer_parts(excel_path)
                        direct_hits = find_matching_customers_for_part(customer_parts, part_query.strip(), None)
                        matched = find_matching_customers_for_part(customer_parts, part_query.strip(), pcns)
                    else:
                        direct_hits = []
                        matched = []
                        st.warning("엑셀 파일이 없어 업체 매칭은 건너뛰었습니다.")

                    part_df = flatten_matched(matched)
                    st.session_state["part_customer_hits"] = direct_hits
                    st.session_state["part_matched"] = matched
                    st.session_state["part_df"] = part_df
                    st.session_state["active_result_df"] = part_df.copy()
                    st.session_state["active_source"] = "part"

                    st.success(f"관련 PCN {len(pcns)}건, 매칭 업체 {len(matched)}개 확인")
                except Exception as e:
                    st.exception(e)

    st.markdown("### 검색된 PCN")
    render_pcn_table(st.session_state.get("part_pcns", []), "part_search_pcns")

    st.markdown("### 입력한 파트를 보유한 업체")
    render_customer_hits_table(st.session_state.get("part_customer_hits", []))

    st.markdown("### 검색 결과 기반 업체 매칭")
    render_match_editor("part_df", "part_editor", "part")

with preview_tab:
    st.subheader("메일 미리보기")
    active_source = st.session_state.get("active_source", "")
    active_df = st.session_state.get("active_result_df", pd.DataFrame())
    if active_df.empty:
        st.info("먼저 최근 조회나 파트 검색을 실행해주세요.")
    else:
        st.write(f"현재 발송 대상 소스: **{active_source or '미정'}**")
        selected_companies = rebuild_selected_companies(active_df)
        if not selected_companies:
            st.warning("발송할 업체를 먼저 선택해주세요.")
        else:
            for company_info in selected_companies[:5]:
                preview_block(company_info, sender_name)

with send_tab:
    st.subheader("발송")
    active_source = st.session_state.get("active_source", "")
    active_df = st.session_state.get("active_result_df", pd.DataFrame())
    if active_df.empty:
        st.info("먼저 최근 조회나 파트 검색을 실행해주세요.")
    else:
        selected_companies = rebuild_selected_companies(active_df)
        st.write(f"현재 발송 대상 소스: **{active_source or '미정'}**")
        if not selected_companies:
            st.warning("발송할 업체를 먼저 선택해주세요.")
        else:
            st.write(f"선택된 업체 수: **{len(selected_companies)}**")
            st.write(f"모드: **{'DRY RUN' if dry_run else '실제 발송'}**")
            if st.button("선택 업체 메일 처리 시작", type="primary", key="btn_send"):
                with st.spinner("메일 작업 진행 중입니다..."):
                    try:
                        results = send_all(
                            selected_companies,
                            sender_name=sender_name,
                            headless=headless,
                            dry_run=dry_run,
                        )
                        st.success("메일 작업이 완료되었습니다.")
                        st.json(results)
                        st.download_button(
                            "발송 결과 JSON 다운로드",
                            data=json.dumps(results, ensure_ascii=False, indent=2),
                            file_name="send_results.json",
                            mime="application/json",
                            key="download_send_results",
                        )
                    except Exception as e:
                        st.exception(e)
