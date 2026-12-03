"""두 엑셀(.xlsx) 파일의 데이터를 표준 컬럼에 맞춰 통합하는 로직."""

from __future__ import annotations

import io
import re

import pandas as pd

# 통합 결과의 표준 컬럼 (순서 고정)
TARGET_COLUMNS: list[str] = [
    "면허번호",
    "성명",
    "회원구분",
    "대상구분",
    "소속",
    "개설현황",
    "지부",
    "필수이수과목",
    "VOD",
    "중앙회",
    "학술제 및 기타",
    "총평점",
    "회비납부",
    "교육비납부",
    "연락처",
]

KEY_COLUMN = "면허번호"

# 평점 합산 대상 컬럼 (총평점 = 이 컬럼들의 합)
SCORE_COLUMNS: list[str] = ["필수이수과목", "VOD", "중앙회", "학술제 및 기타"]

# 원본 파일에서 다른 이름으로 쓰일 수 있는 컬럼명 (공백 제거 후 비교)
ALIASES: dict[str, list[str]] = {
    "면허번호": ["면허no", "면허", "면허번호(필수)"],
    "성명": ["이름", "회원명", "성함"],
    "회원구분": ["회원유형", "회원종류"],
    "대상구분": ["대상", "대상자구분"],
    "소속": ["소속기관", "근무처", "직장"],
    "개설현황": ["개설여부", "개설구분"],
    "지부": ["소속지부", "지역"],
    "필수이수과목": ["필수", "필수과목", "필수이수"],
    "VOD": ["vod평점", "온라인", "온라인교육"],
    "중앙회": ["중앙회평점", "중앙회교육"],
    "학술제 및 기타": ["학술제", "학술제및기타", "기타"],
    "총평점": ["총점", "합계", "평점합계", "총이수평점"],
    "회비납부": ["회비", "회비납부여부"],
    "교육비납부": ["교육비", "교육비납부여부"],
    "연락처": ["전화번호", "휴대폰", "휴대전화", "핸드폰", "핸드폰번호", "휴대폰번호"],
}

NOT_SELECTED = "(없음)"


def _norm(name: object) -> str:
    """컬럼명 비교용 정규화: 공백/줄바꿈 제거, 소문자화."""
    return re.sub(r"\s+", "", str(name)).lower()


def list_sheets(file) -> list[str]:
    """업로드된 .xlsx 파일의 시트 이름 목록."""
    file.seek(0)
    return pd.ExcelFile(file, engine="openpyxl").sheet_names


def read_xlsx(file, sheet_name: str | int = 0, header_row: int = 0) -> pd.DataFrame:
    """.xlsx 파일을 읽어 DataFrame으로 반환한다.

    모든 값을 문자열로 읽어 연락처 앞자리 0 손실이나 숫자 변환 오류를 막는다.
    """
    file.seek(0)
    df = pd.read_excel(
        file,
        sheet_name=sheet_name,
        header=header_row,
        dtype=str,
        engine="openpyxl",
    )
    # 컬럼명 앞뒤 공백·줄바꿈 정리
    df.columns = [re.sub(r"\s+", " ", str(c)).strip() for c in df.columns]
    # 완전히 빈 행/열 제거
    df = df.dropna(how="all").dropna(axis=1, how="all")
    df = df.loc[:, [not str(c).startswith("Unnamed:") for c in df.columns]]
    # 셀 값 앞뒤 공백 제거, 빈 문자열은 결측 처리
    df = df.apply(lambda s: s.str.strip()).replace("", pd.NA)
    return df.reset_index(drop=True)


def suggest_mapping(source_columns: list[str]) -> dict[str, str]:
    """표준 컬럼 → 원본 컬럼 자동 매핑 제안. 못 찾으면 NOT_SELECTED."""
    normalized = {_norm(c): c for c in source_columns}
    mapping: dict[str, str] = {}
    for target in TARGET_COLUMNS:
        candidates = [target, *ALIASES.get(target, [])]
        match = next(
            (normalized[_norm(c)] for c in candidates if _norm(c) in normalized),
            NOT_SELECTED,
        )
        mapping[target] = match
    return mapping


def apply_mapping(df: pd.DataFrame, mapping: dict[str, str]) -> pd.DataFrame:
    """매핑에 따라 원본 DataFrame을 표준 컬럼 구조로 변환한다."""
    out = pd.DataFrame(index=df.index)
    for target in TARGET_COLUMNS:
        source = mapping.get(target, NOT_SELECTED)
        if source != NOT_SELECTED and source in df.columns:
            out[target] = df[source]
        else:
            out[target] = pd.Series(pd.NA, index=df.index, dtype="object")
    out[KEY_COLUMN] = normalize_key(out[KEY_COLUMN])
    return out


def normalize_key(series: pd.Series) -> pd.Series:
    """면허번호 정리: 공백·하이픈 제거, 엑셀 숫자 변환으로 생긴 '.0' 제거,
    숫자로만 된 면허번호의 앞자리 0 제거 (예: '01234' → '1234')."""
    s = series.astype("string").str.strip()
    s = s.str.replace(r"[\s\-]", "", regex=True)
    s = s.str.replace(r"\.0$", "", regex=True)
    s = s.replace("", pd.NA)
    digits = s.str.fullmatch(r"\d+").fillna(False).astype(bool)
    return s.where(~digits, s.str.lstrip("0").replace("", "0"))


def merge_frames(
    frames: list[pd.DataFrame],
    mode: str = "key",
    how: str = "outer",
) -> pd.DataFrame:
    """표준 컬럼으로 변환된 여러 DataFrame을 통합한다.

    frames       : 업로드 순서대로의 DataFrame 목록 (앞쪽 파일이 우선순위가 높다)
    mode="key"   : 면허번호 기준 병합. 같은 사람은 한 행으로 합치고, 여러 파일에
                   값이 있으면 앞쪽 파일의 값을 쓴다. 비어 있는 칸은 뒤쪽 파일 값으로 채운다.
    mode="concat": 모든 파일의 행을 순서대로 위아래로 이어 붙인다.
    how          : key 모드에서 포함할 사람
                   "outer" — 어느 파일에든 있는 사람 전체
                   "left"  — 첫 번째 파일에 있는 사람만
                   "inner" — 모든 파일에 있는 사람만
    """
    frames = [f[TARGET_COLUMNS] for f in frames]
    if not frames:
        return pd.DataFrame(columns=TARGET_COLUMNS)
    if mode == "concat":
        return pd.concat(frames, ignore_index=True)

    keyed, nokey, key_sets = [], [], []
    for f in frames:
        f = f.copy()
        f[KEY_COLUMN] = normalize_key(f[KEY_COLUMN])
        has_key = f[KEY_COLUMN].notna()
        # 면허번호가 없는 행은 병합하지 않고 결과 뒤에 그대로 붙인다
        nokey.append(f[~has_key])
        # 같은 파일 안에서 면허번호가 중복되면 첫 행만 사용
        f = f[has_key].drop_duplicates(subset=KEY_COLUMN, keep="first")
        keyed.append(f)
        key_sets.append(set(f[KEY_COLUMN]))

    # 앞쪽 파일부터 쌓은 뒤, 면허번호별로 컬럼마다 처음 나오는 값(=우선순위가 높은 값)을 취한다
    stacked = pd.concat(keyed, ignore_index=True).astype(object)
    stacked = stacked.where(stacked.notna(), None)
    merged = stacked.groupby(KEY_COLUMN, sort=False, dropna=True).first().reset_index()
    merged = merged[TARGET_COLUMNS]

    if how == "left":
        merged = merged[merged[KEY_COLUMN].isin(key_sets[0])]
        nokey = nokey[:1]
    elif how == "inner":
        common = set.intersection(*key_sets)
        merged = merged[merged[KEY_COLUMN].isin(common)]
        nokey = []

    extras = [e for e in nokey if not e.empty]
    if extras:
        merged = pd.concat([merged, *extras], ignore_index=True)
    return merged.reset_index(drop=True)


def key_overlap(frames: list[pd.DataFrame]) -> int:
    """두 개 이상의 파일에 등장하는 면허번호 수."""
    counts: dict[str, int] = {}
    for f in frames:
        for k in set(normalize_key(f[KEY_COLUMN]).dropna()):
            counts[k] = counts.get(k, 0) + 1
    return sum(1 for c in counts.values() if c >= 2)


def fill_total_score(df: pd.DataFrame, overwrite: bool = False) -> pd.DataFrame:
    """총평점을 평점 컬럼(필수이수과목, VOD, 중앙회, 학술제 및 기타)의 합으로 채운다.

    overwrite=False 이면 총평점이 비어 있는 행만 계산한다.
    """
    out = df.copy()
    scores = out[SCORE_COLUMNS].apply(pd.to_numeric, errors="coerce")
    has_any = scores.notna().any(axis=1)
    total = scores.sum(axis=1, min_count=1)
    target_rows = has_any if overwrite else (has_any & out["총평점"].isna())
    out["총평점"] = out["총평점"].astype("object")
    out.loc[target_rows, "총평점"] = total[target_rows]
    return out


def _license_to_number(value: object) -> object:
    """숫자로만 된 면허번호를 정수로 바꾼다. 15자리 초과는 엑셀 정밀도 한계로 텍스트 유지."""
    if pd.isna(value):
        return None
    text = str(value)
    if text.isdigit() and len(text) <= 15:
        return int(text)
    return text


def to_excel_bytes(df: pd.DataFrame, sheet_name: str = "통합") -> bytes:
    """DataFrame을 .xlsx 바이트로 변환한다.

    - 면허번호: 숫자로만 된 값은 숫자 서식으로 저장 (문자가 섞인 값은 그대로 텍스트)
    - 평점 컬럼: 숫자로 보이면 숫자로 저장
    - 연락처: 앞자리 0 보존을 위해 텍스트 서식
    """
    out = df.copy()
    out[KEY_COLUMN] = out[KEY_COLUMN].map(_license_to_number).astype(object)
    for col in [*SCORE_COLUMNS, "총평점"]:
        converted = pd.to_numeric(out[col], errors="coerce")
        # 원래 값이 있는데 숫자로 변환 안 되는 경우(예: '이수')는 원본 유지
        if not (out[col].notna() & converted.isna()).any():
            out[col] = converted

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        out.to_excel(writer, index=False, sheet_name=sheet_name)
        ws = writer.sheets[sheet_name]
        # 면허번호: 숫자 서식 "0" (지수 표기 방지), 연락처: 텍스트 서식
        for col_name, fmt in ((KEY_COLUMN, "0"), ("연락처", "@")):
            idx = out.columns.get_loc(col_name) + 1
            for row in ws.iter_rows(min_row=2, min_col=idx, max_col=idx):
                for cell in row:
                    if fmt == "@" or isinstance(cell.value, int):
                        cell.number_format = fmt
        # 열 너비 대략 맞추기
        for i, col in enumerate(out.columns, start=1):
            values = [str(col), *out[col].dropna().astype(str).head(200).tolist()]
            width = max(len(v.encode("utf-8")) * 0.8 for v in values) + 2
            ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = min(width, 40)
    return buffer.getvalue()
