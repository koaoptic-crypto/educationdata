# 교육 이수 데이터 통합

엑셀(.xlsx) 파일을 여러 개 업로드하면 아래 표준 컬럼에 맞춰 하나로 통합하는 Streamlit 앱입니다.

면허번호, 성명, 회원구분, 대상구분, 소속, 개설현황, 지부, 필수이수과목, VOD, 중앙회, 학술제 및 기타, 총평점, 회비납부, 교육비납부, 연락처

## 로컬 실행

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Streamlit Cloud 배포

저장소를 연결하고 Main file path를 `app.py`로 지정하면 됩니다.

## 구성

- `app.py` — 화면 (업로드, 컬럼 매핑, 통합 옵션, 결과 다운로드)
- `merge.py` — 통합 로직 (컬럼 자동 매핑, 면허번호 기준 병합(먼저 올린 파일 값 우선), 총평점 계산, 엑셀 저장)
