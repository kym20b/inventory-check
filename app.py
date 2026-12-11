"""재고 점검 Streamlit 앱.

실행: streamlit run app.py
계산은 재고점검.py의 점검하기()를 그대로 쓴다. 받은 파일 · 물류관리.xlsx · 재고기준.yaml은 읽기만 한다.
결과 파일(출력/)은 «결과 파일 저장» 버튼을 눌렀을 때만 쓴다.
"""
import datetime as dt
from collections import defaultdict

import pandas as pd
import streamlit as st

import 재고점검 as 점검

st.set_page_config(page_title="재고 점검", page_icon="📦", layout="wide")

BASE = 점검.BASE
받은폴더 = BASE / "받은파일"
출력폴더 = BASE / "출력"
요일 = 점검.요일


# ── 데이터 ────────────────────────────────────
def 기준일_목록():
    목록 = []
    if 받은폴더.exists():
        for p in 받은폴더.iterdir():
            try:
                목록.append(dt.date.fromisoformat(p.name))
            except ValueError:
                pass
    return sorted(목록, reverse=True)


def 받은파일_확인(D):
    폴더 = 받은폴더 / D.isoformat()
    ymd = D.strftime("%Y%m%d")
    return {
        "재고현황": (폴더 / f"WMS_재고현황_로트별_{ymd}.xlsx").exists(),
        "수불내역": any(폴더.glob("WMS_수불내역_*_*.csv")),
        "발주잔량": (폴더 / f"구매_발주잔량_{ymd}.xlsx").exists(),
    }


def 파일_서명():
    """입력이 바뀌면 다시 계산하도록, 관련 파일의 수정 시각을 묶는다."""
    대상 = [BASE / "물류관리.xlsx", BASE / "재고기준.yaml", BASE / "재고점검.py"]
    대상 += sorted(받은폴더.rglob("*")) if 받은폴더.exists() else []
    대상 += sorted(출력폴더.glob("재고점검_*.json")) if 출력폴더.exists() else []
    return tuple((str(p), p.stat().st_mtime_ns) for p in 대상 if p.is_file())


@st.cache_data(show_spinner="점검 중…")
def 점검_결과(D, 서명):
    return 점검.점검하기(D)


# ── 화면 조각 ─────────────────────────────────
def 표(행들, 열이름=None, 높이=None):
    df = pd.DataFrame(행들, columns=열이름) if 열이름 else pd.DataFrame(행들)
    kw = {"hide_index": True, "width": "stretch"}
    if 높이:
        kw["height"] = 높이
    st.dataframe(df, **kw)
    return df


def 날짜(d):
    return d.isoformat() if isinstance(d, (dt.date, dt.datetime)) else (d or "")


def 요약_탭(r):
    D = r["D"]
    st.subheader("이번 주에 할 일")
    for k, s in enumerate(r["할일"], 1):
        st.markdown(f"**{k}.** {s}")

    st.subheader("단종 품목 재고")
    st.caption("발주하지 않음 · 임박 관리만 (메모9). 최근 출고가 없어 유통기한이 있는 로트는 전부 폐기 위험으로 잡힌다.")
    표([{"품목코드": x["품목코드"], "품목명": x["품목명"], "보관": x["보관"], "로트 수": x["로트수"],
         "수량(EA)": x["수량"], "박스 환산": x["박스"], "가장 빠른 유통기한": 날짜(x["가장빠른유통기한"]),
         "출고 불가(EA)": x["출고불가"], "폐기 위험(EA)": x["폐기위험"]} for x in r["단종들"]])


def 발주_탭(r):
    발주들 = r["발주들"]
    합계 = 점검.공급사_합계(발주들)
    왼, 오 = st.columns([1, 2])
    with 왼:
        st.subheader("공급사별 합계")
        행들 = [{"공급사": k, "품목 수": v["품목수"], "추천 박스": v["박스"], "추천 수량(EA)": v["EA"]} for k, v in 합계]
        행들.append({"공급사": "합계", "품목 수": sum(v["품목수"] for _, v in 합계),
                    "추천 박스": sum(v["박스"] for _, v in 합계), "추천 수량(EA)": sum(v["EA"] for _, v in 합계)})
        표(행들)
    with 오:
        st.subheader("품목별 추천")
        고른 = st.multiselect("공급사", [k for k, _ in 합계], placeholder="전체")
        rows = [x for x in 발주들 if not 고른 or x["공급사"] in 고른]
        표([{"공급사": x["공급사"], "품목코드": x["품목코드"], "품목명": x["품목명"], "보관": x["보관"],
             "일평균": round(x["일평균"], 2), "가용 재고": x["가용재고"], "재주문점": round(x["재주문점"], 1),
             "목표 재고": round(x["목표재고"], 1), "입수": x["입수"], "최소발주": x["최소발주"],
             "추천 박스": x["추천박스"], "추천 EA": x["추천EA"], "품절 경고": x["품절경고"], "비고": x["비고"]}
            for x in rows], 높이=520)
    st.caption("가용 재고 = 출고 가능 재고 + 입고 예정 · 재주문점 = 일평균 × (리드타임 + 안전재고일수) · "
               "추천 박스 = 올림((일평균 × (리드타임 + 안전재고일수 + 7) − 가용 재고) ÷ 입수), 최소발주 이상")


def 품절_탭(r):
    품절들 = r["품절들"]
    고른 = st.segmented_control("경고", list(점검.경고순서), selection_mode="multi", default=list(점검.경고순서))
    rows = [x for x in 품절들 if x["경고"] in (고른 or [])]
    표([{"경고": x["경고"], "품목코드": x["품목코드"], "품목명": x["품목명"], "공급사": x["공급사"],
         "일평균": round(x["일평균"], 2), "출고 가능 재고": x["출고가능재고"], "품절 예상일": 날짜(x["품절예상일"]),
         "입고 예정(EA)": x["입고예정EA"], "입고예정일": 날짜(x["입고예정일"]), "리드타임": x["리드타임"],
         "비고": x["비고"]} for x in rows], 높이=520)


def 유통기한_탭(r):
    순서 = {점검.상태_유통지남: 0, 점검.상태_기한지남: 1, 점검.상태_가능: 2}
    ts = [t for t in r["로트들"] if t["상태"] != 점검.상태_가능 or t["폐기위험수량"] > 0]
    ts.sort(key=lambda t: (순서[t["상태"]], t["남은일수"] if t["남은일수"] is not None else 10**6))
    품목 = r["품목"]
    표([{"경고": "폐기 위험" if t["상태"] == 점검.상태_가능 else t["상태"], "품목코드": t["품목코드"],
         "품목명": 품목[t["품목코드"]]["품목명"], "품목 상태": 품목[t["품목코드"]]["상태"], "로트번호": t["로트번호"],
         "유통기한": 날짜(t["유통기한"]), "남은 일수": t["남은일수"], "마지막 출고 가능일": 날짜(t["마지막출고가능일"]),
         "수량(EA)": t["수량"], "폐기 위험(EA)": t["폐기위험수량"]} for t in ts], 높이=520)


def 기준없음_탭(r):
    없음 = r["기준없음"]
    if not 없음:
        st.success("품목 시트에 없는 품목코드가 없습니다.")
        return
    st.warning("아래 품목은 품목 시트에 기준이 없어 발주 · 품절 · 유통기한 점검에서 빠졌습니다. "
               "물류관리.xlsx 품목 시트에 값을 넣은 뒤 다시 점검하세요.")
    표([{"품목코드": c, "품목명": x["품목명"], "나온 파일": ", ".join(x["파일"]), "재고(EA)": x["재고(EA)"],
         "발주잔량(박스)": x["발주잔량(박스)"], "공급사(발주잔량 참고)": x["공급사(발주잔량)"]}
        for c, x in sorted(없음.items())])
    st.caption("품목 시트에 넣을 값: " + " · ".join(점검.품목시트_필요값) + " (보관 · 상태도 함께)")


def 지난대비_탭(r):
    비교 = r["비교"]
    if 비교 is None:
        st.info("비교할 지난 결과가 없습니다 (출력/에 이전 기준일의 json이 없음). 지난 기준일에서 «결과 파일 저장»을 먼저 누르세요.")
        return
    st.markdown(f"**{비교['이전기준일']} → {r['D'].isoformat()}**")
    왼, 오 = st.columns(2)
    with 왼:
        st.subheader("건수")
        표([{"항목": k, "지난번": a, "이번": b, "차이": 차} for 구분, k, a, b, 차 in 비교["건수표"]
            if 구분 == "건수" and 차])
        st.subheader("공급사별 발주(박스)")
        표([{"공급사": k, "지난번": a, "이번": b, "차이": 차} for 구분, k, a, b, 차 in 비교["건수표"]
            if 구분 != "건수" and 차])
    with 오:
        st.subheader("품절 경고 변화")
        묶음 = defaultdict(list)
        for c, a, b in 비교["품절바뀜"]:
            묶음[(a, b)].append(c)
        표([{"지난번 → 이번": f"{a} → {b}", "품목 수": len(cs), "품목코드": ", ".join(cs)}
            for (a, b), cs in sorted(묶음.items(), key=lambda kv: -len(kv[1]))])
        st.markdown(f"발주 추천 — 새로 **{len(비교['새발주품목'])}**개 · 빠짐 **{len(비교['빠진발주품목'])}**개")


def 문안_탭(r):
    문안 = 점검.영업팀_문안(r["D"], r["품절들"], r["설정"])
    st.download_button("문안 내려받기 (.md)", 문안.encode("utf-8"), file_name=f"품절안내_{r['D'].isoformat()}.md",
                       mime="text/markdown")
    st.caption("만들어 두기만 합니다. 보낼지는 직접 정하세요.")
    with st.container(border=True):
        st.markdown(문안)


def 저장(r):
    try:
        점검.결과_내기(r["D"], r["설정"], r["거래"], r["수불파일"], r["수불처음"], r["수불끝"], r["재고파일"],
                     r["발주파일"], r["로트들"], r["품목"], r["일평균"], r["품절들"], r["발주들"], r["단종들"],
                     r["할일"], r["입고"], list(r["경고들"]))
        return None
    except PermissionError as e:
        return f"결과 파일을 쓸 수 없습니다. 엑셀에서 열려 있으면 닫고 다시 누르세요: {e.filename}"


# ── 화면 ──────────────────────────────────────
목록 = 기준일_목록()
with st.sidebar:
    st.header("📦 재고 점검")
    if not 목록:
        st.error("받은파일/ 아래에 기준일 폴더(yyyy-mm-dd)가 없습니다.")
        st.stop()
    D = st.selectbox("기준일", 목록, key="기준일", format_func=lambda d: f"{d.isoformat()} ({요일[d.weekday()]})")
    확인 = 받은파일_확인(D)
    for 이름, 있음 in 확인.items():
        st.markdown(f"{'✅' if 있음 else '❌'} {이름}")
    if D.weekday() != 0:
        st.caption("기준일이 월요일이 아닙니다 (메모5: 발주는 월요일).")
    if st.button("다시 읽기", width="stretch"):
        st.cache_data.clear()

if not all(확인.values()):
    st.error(f"받은파일/{D.isoformat()}/에 없는 파일: " + ", ".join(k for k, v in 확인.items() if not v))
    st.stop()

try:
    r = 점검_결과(D, 파일_서명())
except 점검.점검오류 as e:
    st.error(f"멈춤: {e}")
    st.stop()

with st.sidebar:
    st.divider()
    if st.button("결과 파일 저장 (출력/)", type="primary", width="stretch"):
        오류 = 저장(r)
        if 오류:
            st.error(오류)
        else:
            st.success("저장했습니다.")
    xlsx = 출력폴더 / f"재고점검_{D.isoformat()}.xlsx"
    if xlsx.exists():
        st.download_button("엑셀 내려받기", xlsx.read_bytes(), file_name=xlsx.name, width="stretch",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

st.title(f"재고 점검 — {D.isoformat()}({요일[D.weekday()]})")
for w in r["경고들"]:
    st.warning(w)

품절수 = {k: sum(1 for x in r["품절들"] if x["경고"] == k) for k in 점검.경고순서}
위험 = [t for t in r["로트들"] if t["폐기위험수량"] > 0]
불가 = [t for t in r["로트들"] if t["상태"] != 점검.상태_가능]
지난 = r["비교"]["건수표"] if r["비교"] else []
지난값 = {k: a for 구분, k, a, b, 차 in 지난 if 구분 == "건수"}


def 차이(키, 지금):
    a = 지난값.get(키)
    return None if a is None else 지금 - a


c = st.columns(6)
c[0].metric("발주 추천", f"{len(r['발주들'])}품목", 차이("발주 추천(품목)", len(r["발주들"])), delta_color="off")
박스 = sum(x["추천박스"] for x in r["발주들"])
c[1].metric("추천 박스", f"{박스:,}", 차이("발주 추천(박스)", 박스), delta_color="off")
c[2].metric("품절", 품절수["품절"], 차이("품절(품목)", 품절수["품절"]), delta_color="inverse")
c[3].metric("입고 전 · 발주해도 품절 · 입고 지연",
            f"{품절수['입고 전 품절']} · {품절수['발주해도 품절']} · {품절수['입고 지연']}")
위험EA = sum(t["폐기위험수량"] for t in 위험)
c[4].metric("폐기 위험", f"{위험EA:,} EA", 차이("폐기 위험(EA)", 위험EA), delta_color="inverse",
            help=f"{len(위험)}개 로트")
c[5].metric("출고 불가 로트", f"{len(불가)}개", help=f"{sum(t['수량'] for t in 불가):,} EA (출고 기한 지남 + 유통기한 지남)")
if r["기준없음"]:
    st.error(f"기준 없음 {len(r['기준없음'])}개 품목이 점검에서 빠졌습니다 — «기준 없음» 탭을 보세요.")

탭 = st.tabs(["요약", "발주 추천", "품절 경고", "유통기한", f"기준 없음 ({len(r['기준없음'])})", "지난 대비", "영업팀 문안"])
with 탭[0]:
    요약_탭(r)
with 탭[1]:
    발주_탭(r)
with 탭[2]:
    품절_탭(r)
with 탭[3]:
    유통기한_탭(r)
with 탭[4]:
    기준없음_탭(r)
with 탭[5]:
    지난대비_탭(r)
with 탭[6]:
    문안_탭(r)

st.caption(f"수불 {r['수불처음']} ~ {r['수불끝']} · {r['재고파일']} · {r['발주파일']} · 기준: 재고기준.yaml")
