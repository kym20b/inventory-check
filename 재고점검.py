"""재고점검.py — 재고기준.yaml을 읽어 로트 상태와 유통기한 경고를 낸다.

사용: python 재고점검.py 2026-03-02
결과: 출력/재고점검_2026-03-02.xlsx

이번 범위: 로트 상태 · 일평균 출고 · 폐기 위험 수량 (발주 · 품절은 아직 안 함)
받은 파일은 읽기만 한다.
"""
import csv
import datetime as dt
import json
import math
import re
import sys
from collections import defaultdict
from pathlib import Path

import openpyxl
import yaml
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parent
상태_가능 = "출고 가능"
상태_기한지남 = "출고 기한 지남"
상태_유통지남 = "유통기한 지남"


class 점검오류(Exception):
    pass


# 품목 시트에 없는 품목코드: 기준을 추측하지 않고 점검에서 뺀 뒤 «기준없음»으로 보고
기준없음 = {}
품목시트_필요값 = ["공급사", "리드타임(일)", "입수(EA/박스)", "최소발주(박스)", "유통기한(일)"]


def 기준없음_기록(코드, 파일, **값):
    x = 기준없음.setdefault(코드, {"파일": [], "품목명": None, "공급사(발주잔량)": None,
                                  "재고(EA)": 0, "발주잔량(박스)": 0, "수불출고(EA)": 0})
    if 파일 not in x["파일"]:
        x["파일"].append(파일)
    for k, v in 값.items():
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            x[k] += v
        elif v and not x[k]:
            x[k] = v


def 경고(목록, 문장):
    목록.append(문장)
    print("  [경고] " + 문장)


# ── 기준 ─────────────────────────────────────
def 기준_읽기():
    with open(BASE / "재고기준.yaml", encoding="utf-8") as f:
        기준 = yaml.safe_load(f)
    return 기준, 기준["실행설정"]


def 필요컬럼(기준, 파일이름):
    """재고기준.yaml «파일.<이름>.컬럼»에 적힌 컬럼 = 반드시 있어야 하는 컬럼."""
    return list(기준["파일"][파일이름]["컬럼"].keys())


def 머리_확인(머리, 필요, 어디):
    없음 = [c for c in 필요 if c not in 머리]
    if 없음:
        raise 점검오류(f"{어디}에 컬럼이 없음: {없음}")
    return {c: 머리.index(c) for c in 머리}


# ── 품목 ─────────────────────────────────────
def 품목_읽기(기준, 설정):
    wb = openpyxl.load_workbook(BASE / 설정["품목_파일"], read_only=True, data_only=True)
    행들 = list(wb[설정["품목_시트"]].iter_rows(values_only=True))
    wb.close()
    i = 머리_확인(list(행들[0]), 필요컬럼(기준, "품목"), "품목 시트")
    품목 = {}
    for r in 행들[1:]:
        코드 = str(r[i["품목코드"]] or "").strip()
        if not 코드:
            continue
        if 코드 in 품목:
            raise 점검오류(f"품목 시트에 품목코드 중복: {코드}")
        L = r[i["유통기한(일)"]]
        품목[코드] = {
            "품목명": r[i["품목명"]],
            "보관": r[i["보관"]],
            "상태": r[i["상태"]],
            "입수": r[i["입수(EA/박스)"]],
            "L": int(L) if L not in (None, "") else None,
            "공급사": r[i["공급사"]],
            "LT": int(r[i["리드타임(일)"]]),
            "최소발주": int(r[i["최소발주(박스)"]]),
        }
    return 품목


# ── 수불 (여러 폴더 합치기) ───────────────────
def 수불_파일들(설정, D):
    """기준일 이하 폴더의 수불 csv. 이름의 두 날짜 = 덮는 기간."""
    목록 = []
    for 폴더 in sorted((BASE / 설정["받은파일_폴더"]).iterdir()):
        try:
            폴더일 = dt.date.fromisoformat(폴더.name)
        except ValueError:
            continue
        if 폴더일 > D:
            continue
        for f in 폴더.glob(설정["수불내역_파일"]):
            m = re.search(r"_(\d{8})_(\d{8})\.csv$", f.name)
            if not m:
                raise 점검오류(f"수불 파일 이름에서 기간을 읽지 못함: {f}")
            시작, 끝 = (dt.datetime.strptime(x, "%Y%m%d").date() for x in m.groups())
            목록.append({"폴더일": 폴더일, "시작": 시작, "끝": 끝, "경로": f})
    if not 목록:
        raise 점검오류("수불 csv를 찾지 못함")
    return 목록


def 수불_읽기(기준, 설정, D, 경고들):
    파일들 = 수불_파일들(설정, D)
    # 날짜마다 그 날짜를 덮는 파일 중 가장 늦은 폴더의 것을 쓴다 (겹침 중복 방지)
    담당 = {}
    for p in sorted(파일들, key=lambda x: (x["폴더일"], x["끝"])):
        날 = p["시작"]
        while 날 <= p["끝"]:
            담당[날] = p["경로"]
            날 += dt.timedelta(1)
    필요 = 필요컬럼(기준, "수불내역")
    거래 = []
    for p in 파일들:
        with open(p["경로"], encoding="utf-8-sig", newline="") as f:
            rd = csv.reader(f)
            i = 머리_확인(next(rd), 필요, p["경로"].name)
            for r in rd:
                if not r:
                    continue
                try:
                    날 = dt.date.fromisoformat(r[i["일자"]].strip())
                except ValueError:
                    raise 점검오류(f"{p['경로'].name}: 일자 형식이 yyyy-mm-dd가 아님: {r[i['일자']]!r}")
                if 담당.get(날) != p["경로"]:
                    continue  # 이름의 기간 밖이거나, 더 늦은 파일이 이 날짜를 맡음
                거래.append((날, r[i["품목코드"]].strip(), r[i["구분"]].strip(), int(r[i["수량"]])))
    n = 설정["일평균_기간일"]
    빠진날 = [D - dt.timedelta(k) for k in range(n, 0, -1) if (D - dt.timedelta(k)) not in 담당]
    if 빠진날:
        raise 점검오류(f"수불이 일평균 기간을 다 덮지 못함. 빠진 날 {len(빠진날)}일: {빠진날[0]} ~ {빠진날[-1]}")
    거래있는날 = {t[0] for t in 거래}
    빈날 = [D - dt.timedelta(k) for k in range(n, 0, -1) if (D - dt.timedelta(k)) not in 거래있는날]
    if 빈날:
        경고(경고들, f"일평균 기간 중 거래가 0건인 날 {len(빈날)}일 (파일 이름은 덮지만 내용이 없음): {[str(x) for x in 빈날]}")
    처음 = min(담당)
    if 처음 >= D - dt.timedelta(n):
        경고(경고들, f"수불이 {처음}부터라 «첫 출고가 기간 안»인 품목이 실제 신규인지 가릴 수 없음")
    쓴파일 = sorted({str(v.relative_to(BASE)) for v in 담당.values()})
    return 거래, 쓴파일, (처음, max(담당))


def 일평균_계산(거래, 품목, 설정, D, 경고들):
    n = 설정["일평균_기간일"]
    시작, 끝 = D - dt.timedelta(n), D - dt.timedelta(1)
    첫출고 = {}
    합 = defaultdict(int)
    for 날, 코드, 구분, 수량 in 거래:
        if 구분 != "출고":
            continue
        if 코드 not in 첫출고 or 날 < 첫출고[코드]:
            첫출고[코드] = 날
        if 시작 <= 날 <= 끝:
            합[코드] += 수량
    시작28 = D - dt.timedelta(설정["일평균_기간일"])
    for 날, 코드, 구분, 수량 in 거래:
        if 코드 not in 품목:
            기준없음_기록(코드, "수불", **({"수불출고(EA)": 수량} if 구분 == "출고" and 날 >= 시작28 else {}))
    없는코드 = sorted({코드 for _, 코드, _, _ in 거래} - set(품목))
    if 없는코드:
        경고(경고들, f"수불에 품목 시트에 없는 코드 {len(없는코드)}개 (계산에서 뺌): {없는코드[:10]}")
    결과 = {}
    for 코드 in 품목:
        f = 첫출고.get(코드)
        if f is None or f > 끝:
            결과[코드] = (0.0, 0, f)
        else:
            나눌일 = n if f < 시작 else (끝 - f).days + 1
            결과[코드] = (합[코드] / 나눌일, 나눌일, f)
    return 결과  # 코드 -> (일평균, 나눈 일수, 첫 출고일)


# ── 재고현황 ──────────────────────────────────
def 날짜로(v, 형식들):
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()
    for 형식 in 형식들:
        try:
            return dt.datetime.strptime(s, 형식).date()
        except ValueError:
            pass
    raise 점검오류(f"유통기한을 날짜로 읽지 못함: {v!r}")


def 재고_읽기(기준, 설정, D, 품목, 경고들):
    파일 = BASE / 설정["받은파일_폴더"] / D.isoformat() / 설정["재고현황_파일"].format(yyyymmdd=D.strftime("%Y%m%d"))
    if not 파일.exists():
        raise 점검오류(f"재고현황 파일이 없음: {파일.relative_to(BASE)}")
    wb = openpyxl.load_workbook(파일, read_only=True, data_only=True)
    행들 = list(wb.worksheets[0].iter_rows(values_only=True))
    wb.close()
    i = 머리_확인(list(행들[0]), 필요컬럼(기준, "재고현황"), 파일.name)
    형식들 = 설정["유통기한_텍스트형식"]
    로트 = {}
    없는코드 = set()
    for r in 행들[1:]:
        코드 = str(r[i["품목코드"]] or "").strip()
        if not 코드:
            continue
        if r[i["단위"]] != "EA":
            raise 점검오류(f"재고현황 단위가 EA가 아님: {코드} {r[i['로트번호']]} {r[i['단위']]!r}")
        if 코드 not in 품목:
            없는코드.add(코드)
            기준없음_기록(코드, "재고현황", 품목명=r[i["품목명"]] if "품목명" in i else None,
                         **{"재고(EA)": int(r[i["가용수량"]] or 0)})
            continue
        번호 = str(r[i["로트번호"]]).strip()
        만료 = 날짜로(r[i["유통기한"]], 형식들)
        if 만료 is None and 품목[코드]["L"] is not None:
            raise 점검오류(f"유통기한(일)이 있는 품목인데 로트 유통기한이 비어 있음: {코드} {번호}")
        키 = (코드, 번호)
        if 키 in 로트:
            if 로트[키]["유통기한"] != 만료:
                raise 점검오류(f"같은 로트인데 로케이션마다 유통기한이 다름: {키} {로트[키]['유통기한']} / {만료}")
            로트[키]["수량"] += int(r[i["가용수량"]])
            로트[키]["로케이션수"] += 1
        else:
            로트[키] = {"품목코드": 코드, "로트번호": 번호, "유통기한": 만료,
                        "수량": int(r[i["가용수량"]]), "로케이션수": 1}
    if 없는코드:
        경고(경고들, f"재고현황에 품목 시트에 없는 코드 {len(없는코드)}개 (계산에서 뺌): {sorted(없는코드)[:10]}")
    return list(로트.values()), str(파일.relative_to(BASE))


# ── 발주잔량 ──────────────────────────────────
def 발주잔량_읽기(기준, 설정, D, 품목, 경고들):
    파일 = BASE / 설정["받은파일_폴더"] / D.isoformat() / 설정["발주잔량_파일"].format(yyyymmdd=D.strftime("%Y%m%d"))
    if not 파일.exists():
        raise 점검오류(f"발주잔량 파일이 없음: {파일.relative_to(BASE)}")
    wb = openpyxl.load_workbook(파일, read_only=True, data_only=True)
    행들 = list(wb.worksheets[0].iter_rows(values_only=True))
    wb.close()
    i = 머리_확인(list(행들[0]), 필요컬럼(기준, "발주잔량"), 파일.name)
    입고 = {}  # 코드 -> {"EA", "박스", "예정일", "발주번호"}
    없는코드 = set()
    for r in 행들[1:]:
        코드 = str(r[i["품목코드"]] or "").strip()
        if not 코드:
            continue
        if 코드 not in 품목:
            없는코드.add(코드)
            기준없음_기록(코드, "발주잔량", **{"공급사(발주잔량)": r[i["공급사"]] if "공급사" in i else None,
                                              "발주잔량(박스)": int(r[i["잔량(박스)"]] or 0)})
            continue
        잔량 = int(r[i["잔량(박스)"]] or 0)
        if 잔량 <= 0:
            continue
        예정 = 날짜로(r[i["입고예정일"]], 설정["유통기한_텍스트형식"])
        if 예정 is None:
            raise 점검오류(f"발주잔량에 입고예정일이 비어 있음: {r[i['발주번호']]} {코드}")
        if 품목[코드]["상태"] != "판매":
            경고(경고들, f"판매 중이 아닌 품목에 발주잔량: {r[i['발주번호']]} {코드} ({품목[코드]['상태']})")
        x = 입고.setdefault(코드, {"EA": 0, "박스": 0, "예정일": 예정, "발주번호": []})
        x["박스"] += 잔량
        x["EA"] += 잔량 * 품목[코드]["입수"]
        x["예정일"] = min(x["예정일"], 예정)
        x["발주번호"].append(str(r[i["발주번호"]]))
    if 없는코드:
        경고(경고들, f"발주잔량에 품목 시트에 없는 코드 {len(없는코드)}개 (계산에서 뺌): {sorted(없는코드)}")
    return 입고, str(파일.relative_to(BASE))


# ── 품절 경고 ─────────────────────────────────
경고_품절 = "품절"
경고_입고전 = "입고 전 품절"
경고_발주해도 = "발주해도 품절"
경고_입고지연 = "입고 지연"
경고순서 = {경고_품절: 0, 경고_입고전: 1, 경고_발주해도: 2, 경고_입고지연: 3}


def 품절_계산(로트들, 품목, 일평균, 입고, D):
    """판매 중이고 일평균 > 0인 품목. 경고는 위에서부터 먼저 맞는 하나."""
    가능 = defaultdict(int)
    실물 = defaultdict(int)
    for t in 로트들:
        실물[t["품목코드"]] += t["수량"]
        if t["상태"] == 상태_가능:
            가능[t["품목코드"]] += t["수량"]
    결과 = []
    for 코드, p in 품목.items():
        d = 일평균[코드][0]
        if p["상태"] != "판매" or d <= 0:
            continue
        재고 = 가능[코드]
        버팀 = 재고 / d
        품절일 = D + dt.timedelta(math.floor(버팀))
        x = 입고.get(코드)
        if 재고 == 0:
            경고명 = 경고_품절
        elif x and 품절일 < x["예정일"]:
            경고명 = 경고_입고전
        elif not x and 버팀 < p["LT"]:
            경고명 = 경고_발주해도
        elif x and x["예정일"] < D:
            경고명 = 경고_입고지연  # 위 셋에 안 걸리는 늦은 발주
        else:
            continue
        비고 = []
        if x and x["예정일"] < D:
            비고.append(f"입고예정일 {(D - x['예정일']).days}일 지남")
        if 실물[코드] > 재고:
            비고.append(f"출고 못 하는 재고 {실물[코드] - 재고} EA (유통기한 기준)")
        결과.append({
            "경고": 경고명, "품목코드": 코드, "품목명": p["품목명"], "공급사": p["공급사"],
            "일평균": d, "출고가능재고": 재고, "실물재고": 실물[코드], "품절예상일": 품절일,
            "입고예정EA": x["EA"] if x else 0, "입고예정일": x["예정일"] if x else None,
            "발주번호": ", ".join(x["발주번호"]) if x else "", "리드타임": p["LT"],
            "발주시입고일": D + dt.timedelta(p["LT"]), "비고": " / ".join(비고),
        })
    결과.sort(key=lambda r: (경고순서[r["경고"]], r["품절예상일"], r["품목코드"]))
    return 결과


요일 = "월화수목금토일"


def 날짜글(d):
    return f"{d.month}/{d.day}({요일[d.weekday()]})" if d else "-"


def 영업팀_문안(D, 품절들, 설정):
    n = 설정["일평균_기간일"]
    수 = {k: sum(1 for r in 품절들 if r["경고"] == k) for k in 경고순서}
    줄 = [
        f"# 품절 안내 ({D.year}년 {날짜글(D)} 기준)",
        "",
        "영업팀께,",
        "",
        f"{날짜글(D)} 아침 재고와 최근 {n}일 출고량으로 본 품절(예상) 품목입니다.",
        "고객사 안내와 주문 조정에 참고해 주세요.",
        "",
        f"- 지금 품절: **{수[경고_품절]}개**",
        f"- 입고 전에 품절 예상: **{수[경고_입고전]}개**",
        f"- 발주해도 입고 전에 품절 예상: **{수[경고_발주해도]}개**",
        f"- 입고가 늦어지고 있는 품목: **{수[경고_입고지연]}개**",
        "",
        "품절 예상일은 최근 출고 속도가 그대로 이어진다고 보고 잡은 날짜입니다. 주문이 몰리면 더 빨라질 수 있습니다.",
        "",
    ]

    def 표(제목, 설명, 머리, 행들):
        줄.extend([f"## {제목}", "", 설명, ""])
        if not 행들:
            줄.extend(["해당 품목 없음", ""])
            return
        줄.append("| " + " | ".join(머리) + " |")
        줄.append("|" + "---|" * len(머리))
        for r in 행들:
            줄.append("| " + " | ".join(str(c) for c in r) + " |")
        줄.append("")

    def 다음입고(r):
        if r["입고예정일"] is None:
            return f"미정 (이번 주 발주하면 빠르면 {날짜글(r['발주시입고일'])})"
        if r["입고예정일"] < D:
            return f"{날짜글(r['입고예정일'])} 예정이었으나 아직 안 들어옴"
        if r["입고예정일"] == D:
            return f"{날짜글(r['입고예정일'])} 오늘 입고 예정"
        return 날짜글(r["입고예정일"])

    rs = [r for r in 품절들 if r["경고"] == 경고_품절]
    표("1. 지금 품절", "지금 출고할 수 있는 재고가 없습니다.",
       ["품목", "품목코드", "다음 입고", "참고"],
       [[r["품목명"], r["품목코드"], 다음입고(r),
         "재고는 있으나 납품 유통기한 기준 미달" if r["실물재고"] > 0 else ""] for r in rs])

    rs = [r for r in 품절들 if r["경고"] == 경고_입고전]
    표("2. 입고 전에 품절 예상", "발주한 물량이 들어오기 전에 재고가 떨어질 것으로 보입니다.",
       ["품목", "품목코드", "품절 예상일", "입고 예정일", "비는 기간"],
       [[r["품목명"], r["품목코드"], 날짜글(r["품절예상일"]), 날짜글(r["입고예정일"]),
         f"약 {(r['입고예정일'] - r['품절예상일']).days}일"] for r in rs])

    rs = [r for r in 품절들 if r["경고"] == 경고_발주해도]
    표("3. 발주해도 입고 전에 품절 예상",
       "아직 발주한 물량이 없고, 이번 주에 발주해도 공급사 납기 안에 재고가 떨어질 것으로 보입니다.",
       ["품목", "품목코드", "품절 예상일", "이번 주 발주 시 빠른 입고"],
       [[r["품목명"], r["품목코드"], 날짜글(r["품절예상일"]), 날짜글(r["발주시입고일"])] for r in rs])

    rs = [r for r in 품절들 if r["경고"] == 경고_입고지연]
    표("4. 입고가 늦어지고 있는 품목",
       "입고 예정일이 지났는데 아직 들어오지 않았습니다. 늦게 들어오면 품절 예상일부터 품절될 수 있습니다.",
       ["품목", "품목코드", "원래 입고 예정일", "늦어진 일수", "품절 예상일"],
       [[r["품목명"], r["품목코드"], 날짜글(r["입고예정일"]), f"{(D - r['입고예정일']).days}일",
         날짜글(r["품절예상일"])] for r in rs])

    줄.extend(["문의는 물류팀으로 부탁드립니다.", ""])
    return "\n".join(줄)


# ── 발주 추천 ─────────────────────────────────
def 발주_계산(기준, 로트들, 품목, 일평균, 입고, 품절들):
    """판매 중 · 일평균 > 0 품목. 가용 재고 < 재주문점이면 발주 (메모5·6·7·9)."""
    안전일 = 기준["규칙"]["안전재고"]["안전재고일수"]
    주기 = 7  # 메모5: 다음 발주까지 7일
    가능 = defaultdict(int)
    for t in 로트들:
        if t["상태"] == 상태_가능:
            가능[t["품목코드"]] += t["수량"]
    품절경고 = {r["품목코드"]: r["경고"] for r in 품절들}
    결과 = []
    for 코드, p in 품목.items():
        d = 일평균[코드][0]
        if p["상태"] != "판매" or d <= 0:
            continue
        if p["보관"] not in 안전일:
            raise 점검오류(f"안전재고일수가 정해지지 않은 보관 구분: {코드} {p['보관']!r}")
        s = 안전일[p["보관"]]
        오는 = 입고[코드]["EA"] if 코드 in 입고 else 0
        가용 = 가능[코드] + 오는
        재주문점 = d * (p["LT"] + s)
        if 가용 >= 재주문점:
            continue
        목표 = d * (p["LT"] + s + 주기)
        필요 = 목표 - 가용
        박스 = math.ceil(round(필요 / p["입수"], 6))
        최소적용 = 박스 < p["최소발주"]
        박스 = max(박스, p["최소발주"])
        결과.append({
            "공급사": p["공급사"], "품목코드": 코드, "품목명": p["품목명"], "보관": p["보관"],
            "일평균": d, "출고가능재고": 가능[코드], "입고예정": 오는, "가용재고": 가용,
            "리드타임": p["LT"], "안전재고일수": s, "재주문점": 재주문점, "목표재고": 목표,
            "필요EA": 필요, "입수": p["입수"], "최소발주": p["최소발주"], "추천박스": 박스,
            "추천EA": 박스 * p["입수"], "품절경고": 품절경고.get(코드, ""),
            "비고": "최소발주 적용" if 최소적용 else "",
        })
    결과.sort(key=lambda r: (r["공급사"], r["품목코드"]))
    return 결과


def 공급사_합계(발주들):
    합 = {}
    for r in 발주들:
        x = 합.setdefault(r["공급사"], {"품목수": 0, "박스": 0, "EA": 0})
        x["품목수"] += 1
        x["박스"] += r["추천박스"]
        x["EA"] += r["추천EA"]
    return sorted(합.items(), key=lambda kv: -kv[1]["박스"])


def 단종_재고(로트들, 품목):
    묶음 = defaultdict(list)
    for t in 로트들:
        if 품목[t["품목코드"]]["상태"] == "단종":
            묶음[t["품목코드"]].append(t)
    결과 = []
    for 코드, ts in sorted(묶음.items()):
        p = 품목[코드]
        수량 = sum(t["수량"] for t in ts)
        만료들 = [t["유통기한"] for t in ts if t["유통기한"]]
        결과.append({
            "품목코드": 코드, "품목명": p["품목명"], "보관": p["보관"], "로트수": len(ts), "수량": 수량,
            "박스": round(수량 / p["입수"], 1), "가장빠른유통기한": min(만료들) if 만료들 else None,
            "출고불가": sum(t["수량"] for t in ts if t["상태"] != 상태_가능),
            "폐기위험": sum(t["폐기위험수량"] for t in ts),
        })
    return 결과


def 할일_세문장(D, 발주들, 품절들, 로트들, 품목, 입고):
    합계 = 공급사_합계(발주들)
    박스 = sum(r["추천박스"] for r in 발주들)
    첫 = 합계[0] if 합계 else None
    s1 = (f"발주: 가용 재고(출고 가능 재고 + 입고 예정)가 재주문점보다 적은 {len(발주들)}개 품목을 "
          f"{len(합계)}개 공급사에 모두 {박스:,}박스 발주한다"
          + (f" — 가장 많은 곳은 {첫[0]} {첫[1]['박스']:,}박스({첫[1]['품목수']}개 품목)." if 첫 else "."))
    수 = {k: sum(1 for r in 품절들 if r["경고"] == k) for k in 경고순서}
    늦음 = sum(1 for c, x in 입고.items() if x["예정일"] < D)
    s2 = (f"품절: 지금 품절 {수[경고_품절]}개 · 입고 전 품절 {수[경고_입고전]}개 · 발주해도 품절 {수[경고_발주해도]}개 · "
          f"입고 지연 {수[경고_입고지연]}개 품목을 영업팀에 알리고(품절안내_{D.isoformat()}.md), "
          f"입고예정일이 지났는데 들어오지 않은 {늦음}개 품목은 구매팀에 입고 일정을 확인한다.")
    불가 = [t for t in 로트들 if t["상태"] != 상태_가능]
    기한 = [t for t in 불가 if t["상태"] == 상태_기한지남]
    위험 = [t for t in 로트들 if t["폐기위험수량"] > 0]
    품목위험 = defaultdict(int)
    for t in 위험:
        품목위험[t["품목코드"]] += t["폐기위험수량"]
    큰 = max(품목위험.items(), key=lambda kv: kv[1]) if 품목위험 else None
    s3 = (f"유통기한: 출고할 수 없는 로트 {len(불가)}개({sum(t['수량'] for t in 불가):,} EA — 출고 기한 지남 {len(기한)}개, "
          f"유통기한 지남 {len(불가) - len(기한)}개)는 출고 대상에서 빼고 처리 방법을 정하고, "
          f"기한 안에 다 팔지 못할 폐기 위험 {len(위험)}개 로트({sum(t['폐기위험수량'] for t in 위험):,} EA)는 소진 방안을 정한다"
          + (f" — 가장 큰 품목은 {품목[큰[0]]['품목명']}({큰[0]}) {큰[1]:,} EA." if 큰 else "."))
    return [s1, s2, s3]


# ── 로트 상태 · 폐기 위험 ─────────────────────
def 로트_상태(로트들, 품목, 설정, D):
    분모 = 설정["출고기한_분모"]
    for t in 로트들:
        L = 품목[t["품목코드"]]["L"]
        만료 = t["유통기한"]
        if 만료 is None or L is None:
            t.update(남은일수=None, 마지막출고가능일=None, 상태=상태_가능)
            continue
        남은 = (만료 - D).days
        # 남은일수 >= L/분모 인 마지막 날 = 유통기한 - ceil(L/분모)
        t["남은일수"] = 남은
        t["마지막출고가능일"] = 만료 - dt.timedelta(math.ceil(L / 분모))
        if 만료 < D:
            t["상태"] = 상태_유통지남
        elif 남은 < L / 분모:
            t["상태"] = 상태_기한지남
        else:
            t["상태"] = 상태_가능


def 폐기위험_계산(로트들, 일평균, D):
    """출고 가능 로트를 유통기한 빠른 순(FEFO)으로 일평균만큼 판다고 보고,
    로트마다 마지막 출고 가능일(기준일과 그날 포함)까지 못 파는 수량."""
    묶음 = defaultdict(list)
    for t in 로트들:
        t["폐기위험수량"] = 0
        t["예상판매수량"] = None
        if t["상태"] == 상태_가능 and t["마지막출고가능일"] is not None:
            묶음[t["품목코드"]].append(t)
    for 코드, ts in 묶음.items():
        d = 일평균[코드][0]
        s = 0.0  # 앞 로트들을 다 파는 데 걸리는 일수 (기준일부터)
        for t in sorted(ts, key=lambda x: (x["유통기한"], x["로트번호"])):
            팔수있는날 = (t["마지막출고가능일"] - D).days + 1
            if d <= 0:
                팔림 = 0.0
            else:
                팔림 = min(max(d * (팔수있는날 - s), 0.0), t["수량"])
                s += 팔림 / d
            t["예상판매수량"] = round(팔림, 1)
            t["폐기위험수량"] = math.ceil(round(t["수량"] - 팔림, 6))  # 남는 낱개는 올림 (EA)


# ── 엑셀 출력 ─────────────────────────────────
머리글_글꼴 = Font(bold=True)
머리글_칠 = PatternFill("solid", fgColor="DDE4EE")


def 시트_쓰기(ws, 머리, 행들, 폭=None):
    ws.append(머리)
    for c in ws[1]:
        c.font, c.fill = 머리글_글꼴, 머리글_칠
    for r in 행들:
        ws.append(r)
    ws.freeze_panes = "A2"
    if 행들:
        ws.auto_filter.ref = ws.dimensions
    for k, h in enumerate(머리, 1):
        ws.column_dimensions[get_column_letter(k)].width = (폭 or {}).get(h, max(10, len(str(h)) * 2 + 2))
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if isinstance(c.value, dt.date):
                c.number_format = "yyyy-mm-dd"
            elif isinstance(c.value, float):
                c.number_format = "0.0"


굵게 = Font(bold=True)
제목 = Font(bold=True, size=14)


def 표_쓰기(ws, 시작행, 시작열, 머리, 행들):
    """요약 · 발주추천 옆 합계처럼 시트 한가운데에 작은 표를 쓴다. 다음 빈 행 번호를 돌려준다."""
    for k, h in enumerate(머리):
        c = ws.cell(시작행, 시작열 + k, h)
        c.font, c.fill = 머리글_글꼴, 머리글_칠
    for j, r in enumerate(행들, 1):
        for k, v in enumerate(r):
            c = ws.cell(시작행 + j, 시작열 + k, v)
            if isinstance(v, dt.date):
                c.number_format = "yyyy-mm-dd"
            elif isinstance(v, float):
                c.number_format = "0.0"
            elif isinstance(v, int):
                c.number_format = "#,##0"
    return 시작행 + len(행들) + 2


def 요약_쓰기(ws, D, 할일, 발주들, 품절들, 로트들, 단종들):
    ws["A1"] = f"재고 점검 요약 — 기준일 {D.isoformat()}({요일[D.weekday()]})"
    ws["A1"].font = 제목
    ws["A3"] = "이번 주에 할 일"
    ws["A3"].font = 굵게
    for k, s in enumerate(할일, 1):
        ws.cell(3 + k, 1, f"{k}. {s}")
    행 = 8
    ws.cell(행, 1, "경고별 건수").font = 굵게
    가 = lambda ts: sum(t["수량"] for t in ts)
    건수 = [["발주", "발주 추천", len(발주들), "품목", sum(r["추천박스"] for r in 발주들), "박스", "발주추천"]]
    for k in 경고순서:
        건수.append(["품절", k, sum(1 for r in 품절들 if r["경고"] == k), "품목", None, "", "품절경고"])
    for 상태 in (상태_기한지남, 상태_유통지남):
        ts = [t for t in 로트들 if t["상태"] == 상태]
        건수.append(["유통기한", 상태, len(ts), "로트", 가(ts), "EA", "유통기한"])
    위험 = [t for t in 로트들 if t["폐기위험수량"] > 0]
    건수.append(["유통기한", "폐기 위험", len(위험), "로트", sum(t["폐기위험수량"] for t in 위험), "EA", "유통기한"])
    건수.append(["기준", "기준 없음", len(기준없음), "품목", None, "", "기준없음"])
    행 = 표_쓰기(ws, 행 + 1, 1, ["구분", "경고", "건수", "단위", "수량", "수량 단위", "자세히 볼 시트"], 건수)
    ws.cell(행, 1, "단종 품목 재고 (발주하지 않음 · 임박 관리만, 메모9)").font = 굵게
    단종행 = [[r["품목코드"], r["품목명"], r["보관"], r["로트수"], r["수량"], r["박스"], r["가장빠른유통기한"],
              r["출고불가"], r["폐기위험"]] for r in 단종들]
    단종행.append(["합계", f"{len(단종들)}개 품목", "", sum(r["로트수"] for r in 단종들), sum(r["수량"] for r in 단종들),
                  None, None, sum(r["출고불가"] for r in 단종들), sum(r["폐기위험"] for r in 단종들)])
    끝 = 표_쓰기(ws, 행 + 1, 1, ["품목코드", "품목명", "보관", "로트 수", "수량(EA)", "박스 환산", "가장 빠른 유통기한",
                                "출고 불가(EA)", "폐기 위험(EA)"], 단종행)
    for c in ws[끝 - 2]:
        c.font = 굵게
    ws.cell(끝, 1, "단종 품목은 최근 출고가 없어 일평균이 0이므로, 유통기한이 있는 로트는 출고 가능 수량 전부가 폐기 위험으로 잡힌다.")
    for 열, 폭 in zip("ABCDEFGHI", [14, 30, 16, 10, 12, 12, 18, 14, 14]):
        ws.column_dimensions[열].width = 폭


def 발주추천_쓰기(ws, 발주들):
    머리 = ["공급사", "품목코드", "품목명", "보관", "일평균출고(EA)", "출고가능재고(EA)", "입고예정(EA)", "가용재고(EA)",
            "리드타임(일)", "안전재고일수", "재주문점(EA)", "목표재고(EA)", "필요수량(EA)", "입수(EA/박스)",
            "최소발주(박스)", "추천박스", "추천수량(EA)", "품절경고", "비고"]
    시트_쓰기(ws, 머리,
              [[r["공급사"], r["품목코드"], r["품목명"], r["보관"], round(r["일평균"], 2), r["출고가능재고"],
                r["입고예정"], r["가용재고"], r["리드타임"], r["안전재고일수"], round(r["재주문점"], 1),
                round(r["목표재고"], 1), round(r["필요EA"], 1), r["입수"], r["최소발주"], r["추천박스"],
                r["추천EA"], r["품절경고"], r["비고"]] for r in 발주들],
              {"공급사": 12, "품목명": 30, "품절경고": 14, "비고": 14})
    열 = len(머리) + 2
    ws.cell(1, 열, "공급사별 합계").font = 굵게
    합계 = 공급사_합계(발주들)
    행들 = [[k, v["품목수"], v["박스"], v["EA"]] for k, v in 합계]
    행들.append(["합계", sum(v["품목수"] for _, v in 합계), sum(v["박스"] for _, v in 합계), sum(v["EA"] for _, v in 합계)])
    표_쓰기(ws, 2, 열, ["공급사", "품목 수", "추천 박스", "추천 수량(EA)"], 행들)
    for c in ws[2 + len(행들)][열 - 1:열 + 3]:
        c.font = 굵게
    for k, w in enumerate([12, 10, 12, 14]):
        ws.column_dimensions[get_column_letter(열 + k)].width = w


# ── 지난 기준일 대비 ──────────────────────────
def 스냅샷(D, 발주들, 품절들, 로트들):
    위험 = [t for t in 로트들 if t["폐기위험수량"] > 0]
    건수 = {"발주 추천(품목)": len(발주들), "발주 추천(박스)": sum(r["추천박스"] for r in 발주들)}
    for k in 경고순서:
        건수[f"{k}(품목)"] = sum(1 for r in 품절들 if r["경고"] == k)
    for 상태 in (상태_기한지남, 상태_유통지남):
        ts = [t for t in 로트들 if t["상태"] == 상태]
        건수[f"{상태}(로트)"] = len(ts)
        건수[f"{상태}(EA)"] = sum(t["수량"] for t in ts)
    건수["폐기 위험(로트)"] = len(위험)
    건수["폐기 위험(EA)"] = sum(t["폐기위험수량"] for t in 위험)
    건수["기준 없음(품목)"] = len(기준없음)
    return {
        "기준일": D.isoformat(),
        "건수": 건수,
        "공급사": {k: v["박스"] for k, v in 공급사_합계(발주들)},
        "품절": {r["품목코드"]: r["경고"] for r in 품절들},
        "발주": {r["품목코드"]: r["추천박스"] for r in 발주들},
        "기준없음": sorted(기준없음),
    }


def 지난대비(현재, 출력폴더):
    """출력 폴더에서 기준일보다 앞선 가장 늦은 스냅샷과 비교. 없으면 None."""
    앞 = []
    for f in 출력폴더.glob("재고점검_*.json"):
        try:
            d = dt.date.fromisoformat(f.stem.split("_", 1)[1])
        except ValueError:
            continue
        if d < dt.date.fromisoformat(현재["기준일"]):
            앞.append((d, f))
    if not 앞:
        return None
    _, f = max(앞)
    이전 = json.loads(f.read_text(encoding="utf-8"))
    행 = []
    for k in 현재["건수"]:
        a, b = 이전["건수"].get(k), 현재["건수"][k]
        행.append(["건수", k, a, b, None if a is None else b - a])
    for k in sorted(set(이전["공급사"]) | set(현재["공급사"]), key=lambda k: -현재["공급사"].get(k, 0)):
        a, b = 이전["공급사"].get(k, 0), 현재["공급사"].get(k, 0)
        행.append(["공급사별 발주(박스)", k, a, b, b - a])
    바뀜 = []
    for c in sorted(set(이전["품절"]) | set(현재["품절"])):
        a, b = 이전["품절"].get(c), 현재["품절"].get(c)
        if a != b:
            바뀜.append([c, a or "(경고 없음)", b or "(경고 없음)"])
    return {"이전기준일": 이전["기준일"], "건수표": 행, "품절바뀜": 바뀜,
            "새발주품목": sorted(set(현재["발주"]) - set(이전["발주"])),
            "빠진발주품목": sorted(set(이전["발주"]) - set(현재["발주"])),
            "새기준없음": sorted(set(현재["기준없음"]) - set(이전["기준없음"]))}


def 기준없음_쓰기(ws):
    머리 = ["품목코드", "품목명(재고현황)", "나온 파일", "재고(EA)", "발주잔량(박스)", "수불 출고(EA, 일평균 기간)",
            "공급사(발주잔량 파일 참고)", "품목 시트에 넣을 값"]
    행들 = [[c, x["품목명"], ", ".join(x["파일"]), x["재고(EA)"], x["발주잔량(박스)"], x["수불출고(EA)"],
             x["공급사(발주잔량)"], " · ".join(품목시트_필요값) + " (보관 · 상태도 함께)"]
            for c, x in sorted(기준없음.items())]
    시트_쓰기(ws, 머리, 행들 or [["없음"] + [None] * (len(머리) - 1)],
              {"품목명(재고현황)": 30, "나온 파일": 24, "공급사(발주잔량 파일 참고)": 18, "품목 시트에 넣을 값": 60})


def 지난대비_쓰기(ws, 비교):
    if 비교 is None:
        ws["A1"] = "비교할 지난 기준일 결과가 없음 (출력 폴더에 이전 재고점검_<기준일>.json 없음)"
        return
    ws["A1"] = f"지난 기준일 {비교['이전기준일']} 대비"
    ws["A1"].font = 굵게
    행 = 표_쓰기(ws, 3, 1, ["구분", "항목", 비교["이전기준일"], "이번", "차이"], 비교["건수표"])
    ws.cell(행, 1, "품절 경고가 바뀐 품목").font = 굵게
    행 = 표_쓰기(ws, 행 + 1, 1, ["품목코드", "지난번", "이번"], 비교["품절바뀜"] or [["없음", None, None]])
    ws.cell(행, 1, "발주 추천 품목 변화").font = 굵게
    표_쓰기(ws, 행 + 1, 1, ["구분", "품목 수", "품목코드"],
            [["새로 추천", len(비교["새발주품목"]), ", ".join(비교["새발주품목"])],
             ["추천에서 빠짐", len(비교["빠진발주품목"]), ", ".join(비교["빠진발주품목"])]])
    for 열, 폭 in zip("ABCDE", [20, 22, 14, 14, 10]):
        ws.column_dimensions[열].width = 폭


def 저장(D, 로트들, 품목, 일평균, 품절들, 발주들, 단종들, 할일, 정보, 경고들, 설정, 비교=None):
    out = BASE / 설정["출력_폴더"]
    out.mkdir(exist_ok=True)
    경로 = out / f"재고점검_{D.isoformat()}.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "요약"
    요약_쓰기(ws, D, 할일, 발주들, 품절들, 로트들, 단종들)
    발주추천_쓰기(wb.create_sheet("발주추천"), 발주들)

    시트_쓰기(wb.create_sheet("품절경고"), ["경고", "품목코드", "품목명", "공급사", "일평균출고(EA)", "출고가능재고(EA)", "실물재고(EA)",
                  "품절예상일", "입고예정(EA)", "입고예정일", "발주번호", "리드타임(일)", "비고"],
              [[r["경고"], r["품목코드"], r["품목명"], r["공급사"], round(r["일평균"], 2), r["출고가능재고"],
                r["실물재고"], r["품절예상일"], r["입고예정EA"], r["입고예정일"], r["발주번호"], r["리드타임"],
                r["비고"]] for r in 품절들],
              {"경고": 14, "품목명": 30, "품절예상일": 12, "입고예정일": 12, "발주번호": 16, "비고": 36})

    def 로트행(t):
        p = 품목[t["품목코드"]]
        d, 나눈일, _ = 일평균[t["품목코드"]]
        return [t["품목코드"], p["품목명"], p["보관"], p["상태"], t["로트번호"], t["상태"],
                t["유통기한"], t["남은일수"], p["L"], t["마지막출고가능일"], t["수량"],
                round(d, 2), 나눈일, t["예상판매수량"], t["폐기위험수량"]]

    머리 = ["품목코드", "품목명", "보관", "품목상태", "로트번호", "로트상태",
            "유통기한", "남은일수", "유통기한(일)", "마지막출고가능일", "수량(EA)",
            "일평균출고(EA)", "일평균_나눈일수", "예상판매수량(EA)", "폐기위험수량(EA)"]
    폭 = {"품목명": 30, "로트번호": 16, "로트상태": 14, "유통기한": 12, "마지막출고가능일": 16}

    # 유통기한: 출고 기한 지남 · 유통기한 지남 · 폐기 위험
    순서 = {상태_유통지남: 0, 상태_기한지남: 1, 상태_가능: 2}
    경고로트 = [t for t in 로트들 if t["상태"] != 상태_가능 or t["폐기위험수량"] > 0]
    경고로트.sort(key=lambda t: (순서[t["상태"]], t["남은일수"] if t["남은일수"] is not None else 10**6, t["품목코드"]))
    시트_쓰기(wb.create_sheet("유통기한"), ["경고"] + 머리,
              [[("폐기 위험" if t["상태"] == 상태_가능 else t["상태"])] + 로트행(t) for t in 경고로트],
              {**폭, "경고": 14})

    # 로트: 전체 로트와 상태
    전체 = sorted(로트들, key=lambda t: (t["품목코드"], t["유통기한"] or dt.date.max, t["로트번호"]))
    시트_쓰기(wb.create_sheet("로트"), 머리, [로트행(t) for t in 전체], 폭)

    # 일평균: 품목별 (확인용)
    시트_쓰기(wb.create_sheet("일평균"),
              ["품목코드", "품목명", "품목상태", "첫출고일", "나눈일수", "일평균출고(EA)"],
              [[c, p["품목명"], p["상태"], 일평균[c][2], 일평균[c][1], round(일평균[c][0], 2)]
               for c, p in 품목.items()],
              {"품목명": 30, "첫출고일": 12})

    기준없음_쓰기(wb.create_sheet("기준없음"))
    지난대비_쓰기(wb.create_sheet("지난대비"), 비교)

    # 정보: 기준일 · 쓴 파일 · 경고
    ws = wb.create_sheet("정보")
    ws.append(["항목", "값"])
    for c in ws[1]:
        c.font, c.fill = 머리글_글꼴, 머리글_칠
    for k, v in 정보:
        ws.append([k, v])
    for w in 경고들:
        ws.append(["경고", w])
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 90
    wb.save(경로)
    return 경로


# ── 실행 ──────────────────────────────────────
def 점검하기(D):
    """기준일 D의 점검 결과를 계산만 한다 (파일은 쓰지 않음). 앱과 명령줄이 같이 쓴다."""
    기준없음.clear()
    경고들 = []
    기준, 설정 = 기준_읽기()
    품목 = 품목_읽기(기준, 설정)
    거래, 수불파일, (수불처음, 수불끝) = 수불_읽기(기준, 설정, D, 경고들)
    일평균 = 일평균_계산(거래, 품목, 설정, D, 경고들)
    로트들, 재고파일 = 재고_읽기(기준, 설정, D, 품목, 경고들)
    로트_상태(로트들, 품목, 설정, D)
    폐기위험_계산(로트들, 일평균, D)
    입고, 발주파일 = 발주잔량_읽기(기준, 설정, D, 품목, 경고들)
    품절들 = 품절_계산(로트들, 품목, 일평균, 입고, D)
    발주들 = 발주_계산(기준, 로트들, 품목, 일평균, 입고, 품절들)
    단종들 = 단종_재고(로트들, 품목)
    할일 = 할일_세문장(D, 발주들, 품절들, 로트들, 품목, 입고)
    출력폴더 = BASE / 설정["출력_폴더"]
    현재 = 스냅샷(D, 발주들, 품절들, 로트들)
    return {
        "D": D, "설정": 설정, "거래": 거래, "수불파일": 수불파일, "수불처음": 수불처음, "수불끝": 수불끝,
        "재고파일": 재고파일, "발주파일": 발주파일, "로트들": 로트들, "품목": 품목, "일평균": 일평균,
        "품절들": 품절들, "발주들": 발주들, "단종들": 단종들, "할일": 할일, "입고": 입고, "경고들": 경고들,
        "기준없음": {k: dict(v) for k, v in 기준없음.items()},
        "현재": 현재, "비교": 지난대비(현재, 출력폴더) if 출력폴더.exists() else None,
    }


def main(argv):
    try:
        sys.stdout.reconfigure(errors="replace")
    except AttributeError:
        pass
    if len(argv) != 2:
        print("사용: python 재고점검.py 2026-03-02")
        return 2
    try:
        D = dt.date.fromisoformat(argv[1])
    except ValueError:
        print(f"기준일은 yyyy-mm-dd 형식: {argv[1]}")
        return 2
    try:
        r = 점검하기(D)
    except 점검오류 as e:
        print(f"[멈춤] {e}")
        return 1
    try:
        return 결과_내기(r["D"], r["설정"], r["거래"], r["수불파일"], r["수불처음"], r["수불끝"], r["재고파일"],
                        r["발주파일"], r["로트들"], r["품목"], r["일평균"], r["품절들"], r["발주들"], r["단종들"],
                        r["할일"], r["입고"], r["경고들"])
    except PermissionError as e:
        print(f"[멈춤] 결과 파일을 쓸 수 없음 (엑셀에서 열려 있으면 닫고 다시 실행): {e.filename}")
        return 1


def 결과_내기(D, 설정, 거래, 수불파일, 수불처음, 수불끝, 재고파일, 발주파일, 로트들, 품목, 일평균,
             품절들, 발주들, 단종들, 할일, 입고, 경고들):
    n = 설정["일평균_기간일"]
    정보 = [
        ("기준일", D.isoformat()),
        ("일평균 기간", f"{D - dt.timedelta(n)} ~ {D - dt.timedelta(1)} ({n}일, 첫 출고가 기간 안이면 첫 출고일부터)"),
        ("수불 범위(합친 뒤)", f"{수불처음} ~ {수불끝}, 거래 {len(거래)}건"),
        ("수불 파일", ", ".join(수불파일)),
        ("재고현황 파일", 재고파일),
        ("발주잔량 파일", 발주파일),
        ("품절 경고", "판매 중 · 일평균 > 0 품목. 품절: 출고가능재고 0 / 입고 전 품절: 발주잔량 있고 품절예상일 < 가장 빠른 입고예정일 / "
                      "발주해도 품절: 발주잔량 없고 출고가능재고 ÷ 일평균 < 리드타임 / "
                      "입고 지연: 발주잔량 있고 가장 빠른 입고예정일 < 기준일 (위에서부터 하나만)"),
        ("발주 추천", "판매 중 · 일평균 > 0 품목. 가용 재고 = 출고 가능 재고 + 입고 예정, 재주문점 = 일평균 × (리드타임 + 안전재고일수), "
                      "가용 재고 < 재주문점이면 발주. 추천 박스 = 올림((일평균 × (리드타임 + 안전재고일수 + 7) − 가용 재고) ÷ 입수), 최소발주 이상"),
        ("기준 파일", "재고기준.yaml"),
        ("로트 상태", f"유통기한 지남: 유통기한 < 기준일 / 출고 기한 지남: 남은일수 < 유통기한(일)/{설정['출고기한_분모']} / 그 밖 출고 가능"),
        ("폐기 위험 수량", "출고 가능 로트를 유통기한 빠른 순으로 일평균만큼 판다고 볼 때, 마지막 출고 가능일까지(기준일·그날 포함) 못 파는 수량"),
    ]
    출력폴더 = BASE / 설정["출력_폴더"]
    출력폴더.mkdir(exist_ok=True)
    현재 = 스냅샷(D, 발주들, 품절들, 로트들)
    비교 = 지난대비(현재, 출력폴더)
    경로 = 저장(D, 로트들, 품목, 일평균, 품절들, 발주들, 단종들, 할일, 정보, 경고들, 설정, 비교)
    (출력폴더 / f"재고점검_{D.isoformat()}.json").write_text(json.dumps(현재, ensure_ascii=False, indent=1), encoding="utf-8")
    문안경로 = BASE / 설정["출력_폴더"] / f"품절안내_{D.isoformat()}.md"
    문안경로.write_text(영업팀_문안(D, 품절들, 설정), encoding="utf-8")

    print(f"기준일 {D}  로트 {len(로트들)}개  → {경로.relative_to(BASE)}, {문안경로.relative_to(BASE)}")
    for s in 할일:
        print("  " + s)
    for k, v in 공급사_합계(발주들):
        print(f"  [발주] {k}: {v['품목수']}개 품목, {v['박스']}박스, {v['EA']} EA")
    for k in 경고순서:
        print(f"  [품절] {k}: {sum(1 for r in 품절들 if r['경고'] == k)}개 품목")
    for 상태 in (상태_가능, 상태_기한지남, 상태_유통지남):
        ts = [t for t in 로트들 if t["상태"] == 상태]
        print(f"  {상태}: {len(ts)}개 로트, {sum(t['수량'] for t in ts)} EA")
    위험 = [t for t in 로트들 if t["폐기위험수량"] > 0]
    print(f"  폐기 위험: {len(위험)}개 로트, {sum(t['폐기위험수량'] for t in 위험)} EA")
    print(f"  [기준 없음] {len(기준없음)}개 품목 (점검에서 뺌)")
    for c, x in sorted(기준없음.items()):
        print(f"    {c} {x['품목명'] or ''} | 나온 파일: {', '.join(x['파일'])} | 재고 {x['재고(EA)']} EA, "
              f"발주잔량 {x['발주잔량(박스)']}박스, 공급사(발주잔량) {x['공급사(발주잔량)'] or '-'}")
    if 비교 is None:
        print("  [지난대비] 비교할 이전 결과 없음")
    else:
        print(f"  [지난대비] {비교['이전기준일']} → {D}")
        for 구분, k, a, b, 차 in 비교["건수표"]:
            if 차:
                print(f"    {구분} {k}: {a} → {b} ({차:+})")
        for c, a, b in 비교["품절바뀜"]:
            print(f"    품절 경고 {c}: {a} → {b}")
        print(f"    발주 추천 새로 {len(비교['새발주품목'])}개, 빠짐 {len(비교['빠진발주품목'])}개")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
