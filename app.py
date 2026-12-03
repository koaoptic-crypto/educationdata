"""여러 엑셀(.xlsx) 파일을 표준 컬럼으로 통합하는 Streamlit 앱."""

from datetime import datetime

import pandas as pd
import streamlit as st

from merge import (
    KEY_COLUMN,
    NOT_SELECTED,
    TARGET_COLUMNS,
    apply_mapping,
    fill_total_score,
    key_overlap,
    list_sheets,
    merge_frames,
    read_xlsx,
    suggest_mapping,
    to_excel_bytes,
)

st.set_page_config(page_title="교육 이수 데이터 통합", layout="wide")
st.title("교육 이수 데이터 통합")
st.caption("엑셀(.xlsx) 파일을 여러 개 올리면 표준 컬럼에 맞춰 하나로 합칩니다.")

with st.expander("통합 결과 컬럼", expanded=False):
    st.write(" · ".join(TARGET_COLUMNS))


def load_file(uploaded, key: str) -> pd.DataFrame | None:
    """시트/제목 행 선택 → DataFrame 반환. 읽기 실패 시 None."""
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
        st.error(f"{uploaded.name}을(를) 읽지 못했습니다. 파일이 손상되지 않았는지 확인해 주세요. ({e})")
        return None
    st.caption(f"{len(df):,}행, {len(df.columns)}열")
    st.dataframe(df.head(5), use_container_width=True, hide_index=True)
    return df


def mapping_editor(df: pd.DataFrame, key: str) -> dict[str, str]:
    """표준 컬럼별로 원본 컬럼을 고르는 UI. 자동 제안값이 기본으로 선택된다."""
    suggested = suggest_mapping(list(df.columns))
    options = [NOT_SELECTED, *df.columns]
    matched = sum(v != NOT_SELECTED for v in suggested.values())
    st.markdown(f"**컬럼 매핑** ({matched}/{len(TARGET_COLUMNS)} 자동 연결됨)")
    mapping: dict[str, str] = {}
    cols = st.columns(5)
    for i, target in enumerate(TARGET_COLUMNS):
        mapping[target] = cols[i % 5].selectbox(
            target, options, index=options.index(suggested[target]), key=f"map_{key}_{target}"
        )
    return mapping


uploads = st.file_uploader(
    "엑셀 파일 (여러 개 선택 가능)",
    type=["xlsx"],
    accept_multiple_files=True,
    help="파일 선택 창에서 Ctrl(⌘) 또는 Shift를 누른 채 여러 파일을 고르거나, 여러 파일을 한 번에 끌어다 놓으세요.",
)

if not uploads:
    st.info("엑셀 파일을 올리면 파일별 설정과 통합 결과가 나타납니다.")
    st.stop()

bad = [u.name for u in uploads if not u.name.lower().endswith(".xlsx")]
if bad:
    st.error(f".xlsx 파일만 올릴 수 있습니다: {', '.join(bad)}")
uploads = [u for u in uploads if u.name.lower().endswith(".xlsx")]

st.subheader(f"파일별 설정 ({len(uploads)}개)")
st.caption("같은 사람의 값이 여러 파일에 있으면 위에 있는 파일(먼저 올린 파일)의 값을 씁니다.")

loaded: list[tuple[str, pd.DataFrame, dict[str, str]]] = []
for i, up in enumerate(uploads, start=1):
    key = getattr(up, "file_id", f"{i}_{up.name}")
    with st.expander(f"{i}. {up.name}", expanded=False):
        df_file = load_file(up, key)
        if df_file is not None:
            mapping = mapping_editor(df_file, key)
            if mapping[KEY_COLUMN] == NOT_SELECTED:
                st.warning("면허번호 컬럼이 연결되지 않았습니다. 면허번호 기준으로 합치면 이 파일의 행은 결과 맨 아래에 따로 붙습니다.")
            loaded.append((up.name, df_file, mapping))

if not loaded:
    st.stop()

# 매핑 상태 요약 (펼치지 않아도 문제 있는 파일을 바로 볼 수 있게)
summary = pd.DataFrame(
    [
        {
            "파일": name,
            "행 수": len(df),
            "연결된 컬럼": f"{sum(v != NOT_SELECTED for v in m.values())}/{len(TARGET_COLUMNS)}",
            "면허번호 연결": "예" if m[KEY_COLUMN] != NOT_SELECTED else "아니오",
        }
        for name, df, m in loaded
    ]
)
st.dataframe(summary, use_container_width=True, hide_index=True)

st.divider()
st.subheader("통합 방식")

mode_label = st.radio(
    "방식",
    ["면허번호 기준으로 합치기", "행 이어 붙이기"],
    horizontal=True,
    help="면허번호 기준: 같은 면허번호는 한 행으로 합칩니다. 이어 붙이기: 모든 파일의 행을 그대로 위아래로 붙입니다.",
)
mode = "key" if mode_label.startswith("면허번호") else "concat"

how = "outer"
if mode == "key":
    how_options = {
        "모든 파일의 사람 전체": "outer",
        "첫 번째 파일에 있는 사람만": "left",
        "모든 파일에 공통으로 있는 사람만": "inner",
    }
    how = how_options[st.radio("포함할 사람", list(how_options), horizontal=True)]

c1, c2 = st.columns(2)
calc_total = c1.checkbox("총평점이 비어 있으면 평점 합계로 채우기", value=True)
overwrite_total = c2.checkbox("총평점을 항상 다시 계산하기", value=False, disabled=not calc_total)

std_frames = [apply_mapping(df, m) for _, df, m in loaded]
result = merge_frames(std_frames, mode=mode, how=how)
if calc_total:
    result = fill_total_score(result, overwrite=overwrite_total)

st.divider()
st.subheader("통합 결과")

m1, m2, m3, m4 = st.columns(4)
m1.metric("업로드 파일", f"{len(loaded)}개")
m2.metric("원본 행 합계", f"{sum(len(df) for _, df, _ in loaded):,}행")
m3.metric("통합 결과", f"{len(result):,}행")
if mode == "key":
    m4.metric("2개 이상 파일에 있는 면허번호", f"{key_overlap(std_frames):,}명")

missing_key = int(result[KEY_COLUMN].isna().sum())
if missing_key:
    st.warning(f"면허번호가 비어 있는 행이 {missing_key:,}개 있습니다. 결과 아래쪽에 그대로 포함했습니다.")

st.dataframe(result.astype(object).where(result.notna(), "").astype(str), use_container_width=True, hide_index=True)

st.download_button(
    "통합 엑셀 내려받기",
    data=to_excel_bytes(result),
    file_name=f"통합_{datetime.now():%Y%m%d_%H%M}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)
