"""엑셀(.xlsx) 두 파일을 표준 컬럼으로 통합하는 Streamlit 앱."""

from datetime import datetime

import pandas as pd
import streamlit as st

from merge import (
    KEY_COLUMN,
    NOT_SELECTED,
    TARGET_COLUMNS,
    apply_mapping,
    fill_total_score,
    list_sheets,
    match_key,
    merge_frames,
    read_xlsx,
    suggest_mapping,
    to_excel_bytes,
)

st.set_page_config(page_title="교육 이수 데이터 통합", layout="wide")
st.title("교육 이수 데이터 통합")
st.caption("엑셀(.xlsx) 파일 2개를 올리면 표준 컬럼에 맞춰 하나로 합칩니다.")

with st.expander("통합 결과 컬럼", expanded=False):
    st.write(" · ".join(TARGET_COLUMNS))


def load_file(label: str, key: str) -> pd.DataFrame | None:
    """파일 업로드 → 시트/헤더 선택 → DataFrame 반환."""
    uploaded = st.file_uploader(label, type=["xlsx"], key=f"upload_{key}")
    if uploaded is None:
        return None
    if not uploaded.name.lower().endswith(".xlsx"):
        st.error(f"{uploaded.name}: .xlsx 파일만 올릴 수 있습니다.")
        return None
    try:
        sheets = list_sheets(uploaded)
        c1, c2 = st.columns([2, 1])
        sheet = c1.selectbox("시트", sheets, key=f"sheet_{key}")
        header_row = c2.number_input(
            "제목 행 번호", min_value=1, value=1, step=1, key=f"header_{key}",
            help="컬럼 이름이 적힌 행 번호입니다. 위에 제목·안내 문구가 있으면 바꿔 주세요.",
        )
        df = read_xlsx(uploaded, sheet_name=sheet, header_row=int(header_row) - 1)
    except Exception as e:  # noqa: BLE001
        st.error(f"{uploaded.name}을(를) 읽지 못했습니다. 파일이 열려 있거나 손상되지 않았는지 확인해 주세요. ({e})")
        return None
    st.caption(f"{uploaded.name} — {len(df):,}행, {len(df.columns)}열")
    st.dataframe(df.head(5), use_container_width=True, hide_index=True)
    return df


def mapping_editor(df: pd.DataFrame, key: str) -> dict[str, str]:
    """표준 컬럼별로 원본 컬럼을 고르는 UI. 자동 제안값이 기본으로 선택된다."""
    suggested = suggest_mapping(list(df.columns))
    options = [NOT_SELECTED, *df.columns]
    matched = sum(v != NOT_SELECTED for v in suggested.values())
    mapping: dict[str, str] = {}
    with st.expander(f"컬럼 매핑 ({matched}/{len(TARGET_COLUMNS)} 자동 연결됨)", expanded=matched < len(TARGET_COLUMNS)):
        cols = st.columns(3)
        for i, target in enumerate(TARGET_COLUMNS):
            default = suggested[target]
            mapping[target] = cols[i % 3].selectbox(
                target, options, index=options.index(default), key=f"map_{key}_{target}"
            )
    return mapping


left, right = st.columns(2)
with left:
    st.subheader("파일 1")
    df1 = load_file("첫 번째 엑셀 파일", "1")
    map1 = mapping_editor(df1, "1") if df1 is not None else None
with right:
    st.subheader("파일 2")
    df2 = load_file("두 번째 엑셀 파일", "2")
    map2 = mapping_editor(df2, "2") if df2 is not None else None

if df1 is None or df2 is None:
    st.info("두 파일을 모두 올리면 통합 옵션이 나타납니다.")
    st.stop()

st.divider()
st.subheader("통합 방식")

mode_label = st.radio(
    "방식",
    ["면허번호 기준으로 합치기", "행 이어 붙이기"],
    horizontal=True,
    help="면허번호 기준: 같은 면허번호는 한 행으로 합칩니다. 이어 붙이기: 두 파일의 행을 그대로 위아래로 붙입니다.",
)
mode = "key" if mode_label.startswith("면허번호") else "concat"

how = "outer"
if mode == "key":
    if map1[KEY_COLUMN] == NOT_SELECTED or map2[KEY_COLUMN] == NOT_SELECTED:
        st.error("면허번호 기준으로 합치려면 두 파일 모두 '면허번호' 컬럼을 연결해 주세요.")
        st.stop()
    how_label = st.radio(
        "포함할 사람",
        ["두 파일 전체", "파일 1에 있는 사람만", "두 파일 모두에 있는 사람만"],
        horizontal=True,
    )
    how = {"두 파일 전체": "outer", "파일 1에 있는 사람만": "left", "두 파일 모두에 있는 사람만": "inner"}[how_label]
    st.caption("같은 사람의 값이 두 파일에 모두 있으면 파일 1 값을 사용합니다.")

c1, c2 = st.columns(2)
calc_total = c1.checkbox("총평점이 비어 있으면 평점 합계로 채우기", value=True)
overwrite_total = c2.checkbox("총평점을 항상 다시 계산하기", value=False, disabled=not calc_total)

std1 = apply_mapping(df1, map1)
std2 = apply_mapping(df2, map2)
result = merge_frames(std1, std2, mode=mode, how=how)
if calc_total:
    result = fill_total_score(result, overwrite=overwrite_total)

st.divider()
st.subheader("통합 결과")

m1, m2, m3, m4 = st.columns(4)
m1.metric("파일 1", f"{len(df1):,}행")
m2.metric("파일 2", f"{len(df2):,}행")
m3.metric("통합 결과", f"{len(result):,}행")
if mode == "key":
    k1 = set(match_key(std1[KEY_COLUMN]).dropna())
    k2 = set(match_key(std2[KEY_COLUMN]).dropna())
    m4.metric("양쪽 공통 면허번호", f"{len(k1 & k2):,}명")

missing_key = int(result[KEY_COLUMN].isna().sum())
if missing_key:
    st.warning(f"면허번호가 비어 있는 행이 {missing_key:,}개 있습니다. 결과 아래쪽에 그대로 포함했습니다.")

st.dataframe(result.astype(object).where(result.notna(), ""), use_container_width=True, hide_index=True)

st.download_button(
    "통합 엑셀 내려받기",
    data=to_excel_bytes(result),
    file_name=f"통합_{datetime.now():%Y%m%d_%H%M}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)
