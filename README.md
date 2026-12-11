# 재고 점검 (inventory-check)

매주 월요일 재고 점검을 자동으로 한다: 발주 추천, 품절 경고, 유통기한 경고, 단종 재고, 지난주 대비.

| 파일 | 역할 |
|---|---|
| `재고기준.yaml` | 파일별 컬럼 · 연결 키 · 계산 규칙(근거 포함) · 실행 설정 |
| `재고점검.py` | 계산과 결과 파일(`출력/재고점검_<기준일>.xlsx`, `품절안내_<기준일>.md`, `.json`) |
| `app.py` | Streamlit 화면 |
| `.claude/skills/재고점검/SKILL.md` | Claude Code 스킬 `/재고점검 <기준일>` |

## 필요한 데이터 (저장소에는 없음)

```
물류관리.xlsx                      # 품목 · 작업메모 시트
받은파일/<yyyy-mm-dd>/
  WMS_재고현황_로트별_<yyyymmdd>.xlsx
  WMS_수불내역_<시작>_<끝>.csv
  구매_발주잔량_<yyyymmdd>.xlsx
```

## 실행

```
pip install -r requirements.txt
python 재고점검.py 2026-03-09     # 결과 파일 만들기
streamlit run app.py              # 화면
```
