# -*- coding: utf-8 -*-
"""eb_tea.py 검증 (python test_eb_tea.py). 모든 항목이 PASS여야 결과를 보고서에 쓴다."""
import math
import os
import tempfile
import warnings

import numpy as np
import pandas as pd

import eb_tea as T

warnings.simplefilter("ignore")
results = []


def check(name, got, want, tol):
    ok = abs(got - want) <= tol
    results.append((name, got, want, tol, "PASS" if ok else "FAIL"))


def vals(**over):
    v = {k: d["value"] for k, d in T.DEFAULTS.items()}
    v.update(over)
    return v


# 1. 단위·기초식
A, L = T.area_counter(1.0, 20, 20, 10, 10, 1000)          # 1 GJ/h, ΔT 10 K, U 1000
check("면적 단위: 1 GJ/h, U 1000, ΔT 10 → 27.778 m²", A, 1e9 / 3600 / 1e4, 1e-9)
check("LMTD(63.5, 48.5)", T.lmtd(63.5, 48.5), 15 / math.log(63.5 / 48.5), 1e-12)
Ah, _ = T.area_hcurve([90, 60], [0, 10], 30, 45, 800)      # 선형 1구간 = LMTD 결과와 같아야 함
Al, _ = T.area_counter(10, 90, 60, 30, 45, 800)
check("HCurves 1구간 적분 = LMTD", Ah, Al, 1e-9)
check("NPV([-100,60,60], 10 %)", T.npv(0.10, [-100, 60, 60]), -100 + 60 / 1.1 + 60 / 1.21, 1e-9)
check("IRR([-100,60,60])", T.irr([-100, 60, 60]), 0.130662386, 1e-6)
check("Seider 설계압력: 7.06 psig → 11.05 psig", T.seider_design_P_psig(7.06), 11.05, 0.02)
check("Seider 설계압력: 3 psig → 10 psig", T.seider_design_P_psig(3), 10.0, 1e-12)
check("O'Connell(4.3, 0.23)", T.oconnell(4.3, 0.23), 0.49334, 1e-4)

# 2. C4 시험값 재현 (11/12 문서)
from ecoana import eqpcomo
c, _ = eqpcomo(model="Turton", equipment="Heat exchanger (shell and tube)", eqptype="Fixed tube",
               material="CS shell/CS tube", area_sqm=4431, P_bar=5.16)
check("C4 E-303 4,431 m² Turton 장치비 → 713 k$", c * 797.9 / 397 / 1e3, 713, 1.0)
v = vals(T301_alpha_top=4.3, T301_alpha_btm=4.3)
eq, sz, pw, _ = T.size_plant(v, {})
t301 = [e for e in eq if e["tag"] == "T-301 trays"][0]
check("C4 T-301 실제 트레이 19장(α 4.3, μ 0.23)", t301["num"], 19, 0)
check("C4 T-301 높이 15.85 m", [e for e in eq if e["tag"] == "T-301"][0]["height_m"], 15.85, 0.01)

# 3. 정합화 GOM 재현: C6(냉각기·추가 펌프 없음) = −28.93 M$/yr (TaskC_정합화_GOM_C3H-C6)
v = vals(E306_Q=0.0, E307_Q=0.0, include_extra_pump_power=False, S1_kgph=55551.5)
eq, sz, pw, xu = T.size_plant(v, {})
items, info = T.operating_items(v, pw, xu)
gom = sum(items.values()) * v["hours"] / 1e6
check("C6 GOM −28.93 M$/yr 재현", gom, -28.93, 0.01)
check("C6 T-301 리보일러 12,922.1 $/h", -items["E-302 MPS"], 12922.1, 0.2)
check("C6 T-301 응축기(냉수 포함) 1,474.0 $/h", -(items["E-303A 냉각수"] + items["E-303B 냉수"]), 1474.0, 0.3)
check("C6 스팀 크레딧 2,148.7 $/h", items["E-301A MPS 판매"] + items["E-301B LPS 판매"], 2148.7, 0.1)
check("C6 H-301 외부 연료 3,228.5 $/h", -items["H-301 외부 연료"], 3228.5, 0.2)
check("C6 T-302 리보일러 657.0 $/h", -items["E-304 HPS"], 657.0, 0.2)
check("냉각수 단가 0.4302 $/GJ", info["CW_perGJ"], 0.4302, 1e-4)

# 4. 기본 실행 + NPV 손계산 대조
tmp = tempfile.mkdtemp()
r = T.run(None, os.path.join(tmp, "d.xlsx"))
e = r["econ"]
check("FCI/TPEC (P&T Fluid) = 4.83", e["FCI"] / r["tpec_by"]["median"], 4.83, 1e-9)
check("FCI/TPEC (Lang Fluid) = 4.74", r["fci"]["Lang"] / r["tpec_by"]["median"], 4.74, 1e-9)
check("FCI/TPEC (Smith Fluid) = 3.6", r["fci"]["Smith"] / r["tpec_by"]["median"], 3.6, 1e-9)
i = 0.10
L = 30                                   # NREL 71949 Table 36: plant life 30 yr
cat_years = [t for t in range(4, L, 4)]  # 4, 8, …, 28 (마지막 해 제외) = 7회
ann = (1 - (1 + i) ** -L) / i
ebitda = e["매출"] - e["OPEX"]
cat = e["촉매초기"]
npv_hand = (-(e["FCI"] + e["운전자본"] + cat) + ebitda * ann
            - cat * sum((1 + i) ** -t for t in cat_years)
            + (e["운전자본"] + e["토지"]) * (1 + i) ** -L)
check("NPV 손계산(적자 → 세금 0, 30년, 촉매 7회 교체) 대조", e["NPV"], npv_hand, 1.0)
check("기본 가정: 수명 30·세율 0.21·WC 5 %·MACRS7·연봉 80,030", (T.DEFAULTS["life"]["value"], T.DEFAULTS["tax"]["value"], T.DEFAULTS["wc_frac"]["value"], T.DEFAULTS["dep_method"]["value"], T.DEFAULTS["operator_salary"]["value"]) == (30, 0.21, 0.05, "MACRS7", 80030.0), True, 0)
check("운전자본 = 5 % FCI", e["운전자본"] / e["FCI"], 0.05, 1e-12)
tpec_sum = r["costs"]["median"].sum()
check("TPEC = 장치별 중앙값 합", r["tpec_by"]["median"], tpec_sum, 1e-6)
ok_cf = abs(r["cf"]["현금흐름"].sum() - (-(e["FCI"] + e["운전자본"] + cat) + ebitda * L - len(cat_years) * cat + e["운전자본"] + e["토지"])) < 1
results.append(("현금흐름 합계 일치", ok_cf, True, 0, "PASS" if ok_cf else "FAIL"))

# 5. 흑자 케이스에서 세금·감가상각 손계산
v2 = vals(price_EB=1.10)
eq, sz, pw, xu = T.size_plant(v2, {})
items2, _ = T.operating_items(v2, pw, xu)
costs, _ = T.cost_equipment(eq, v2["CEPCI"])
tpec = costs["median"].sum()
s2, fx2, cf2 = T.economics(v2, tpec, T.fci_all(tpec), 0.0, items2, 14)
y1 = cf2.iloc[1]
M7 = [0.1429, 0.2449, 0.1749, 0.1249, 0.0893, 0.0892, 0.0893, 0.0446]
check("MACRS 7년 비율 합 = 1", sum(M7), 1.0, 1e-9)
dep = (s2["FCI"] - s2["토지"]) * M7[0]
tax = 0.21 * (s2["매출"] - s2["OPEX"] - dep)
check("흑자 1년차 현금흐름 = EBITDA − 21 %×(EBITDA − MACRS 1년차)", y1["현금흐름"], (s2["매출"] - s2["OPEX"]) - tax, 1.0)
y2 = cf2.iloc[2]
check("2년차 감가상각 = 24.49 % × (FCI − 토지)", -y2["감가상각"], (s2["FCI"] - s2["토지"]) * M7[1], 1.0)
y9 = cf2.iloc[9]
check("9년차(MACRS 끝) 세금 = 21 % × EBITDA", -y9["세금"], 0.21 * (s2["매출"] - s2["OPEX"]), 1.0)

# 5-2. 보조 지표 손계산 (흑자 케이스)
cfv = cf2["현금흐름"].to_numpy()
pv = sum(c / 1.1 ** t for t, c in enumerate(cfv) if t > 0)
check("PI = PV(1년 이후) / 0년 투자", s2["PI"], pv / -cfv[0], 1e-9)
crf = 0.1 * 1.1 ** 30 / (1.1 ** 30 - 1)
check("TAC = CRF × FCI + OPEX", s2["TAC"], crf * s2["FCI"] + s2["OPEX"], 1e-6)
cum = np.cumsum([c / 1.1 ** t for t, c in enumerate(cfv)])
k = int(np.argmax(cum >= 0))
dpb_hand = (k - 1) + (-cum[k - 1]) / (cum[k] - cum[k - 1]) if cum[-1] >= 0 else None
ok_dpb = (dpb_hand is None and s2["할인회수기간"] is None) or (dpb_hand is not None and abs(dpb_hand - s2["할인회수기간"]) < 1e-9)
results.append(("할인 회수기간 손계산", s2["할인회수기간"], dpb_hand, 0, "PASS" if ok_dpb else "FAIL"))
ok_order = s2["할인회수기간"] is None or s2["회수기간"] is None or s2["할인회수기간"] >= s2["회수기간"]
results.append(("할인 회수기간 ≥ 비할인 회수기간", ok_order, True, 0, "PASS" if ok_order else "FAIL"))
check("NPV > 0 ⇔ PI > 1", float((s2["NPV"] > 0) == (s2["PI"] > 1)), 1.0, 0)

# 5-3. 장치 목록 = Aspen 공정도 장치만 (V-304 KO 드럼 없음, 11/23)
eqk, _, _, _ = T.size_plant(vals(), {})
okk = "V-304" not in [x["tag"] for x in eqk] and not any(k.startswith("KO_") or k == "S7_rhoL" for k in T.DEFAULTS)
results.append(("V-304 KO 드럼·관련 입력 없음", okk, True, 0, "PASS" if okk else "FAIL"))
tags_k = [x["tag"] for x in eqk]
okr = not any(t in tags_k for t in ("V-302", "V-303", "P-302", "P-303", "P-304"))
results.append(("RadFrac 내부 환류 드럼·펌프(옛 V-302·V-303·P-302~304) 없음 (11/24)", okr, True, 0, "PASS" if okr else "FAIL"))
itk, _ = T.operating_items(vals(), {"P-301": 433.0}, [])
okp = not any("P-302" in k for k in itk)
results.append(("P-302~304 전력 항목 없음 (11/24)", okp, True, 0, "PASS" if okp else "FAIL"))

# 6. 양식 왕복: 새 값 덮어쓰기·상태
tp = os.path.join(tmp, "in.xlsx")
T.write_template(tp)
df = pd.read_excel(tp, sheet_name="입력", dtype={"새 값": object, "새 값 출처(파일·화면)": object})
df.loc[df["키"] == "T301_D", "새 값"] = 20.5
df.loc[df["키"] == "T301_D", "새 값 출처(파일·화면)"] = "F1 Column Internals"
with pd.ExcelWriter(tp, engine="openpyxl", mode="a", if_sheet_exists="replace") as xw:
    df.to_excel(xw, sheet_name="입력", index=False)
vv, meta, hc, ex = T.load_inputs(tp)
check("양식 새 값 반영(T301_D = 20.5)", vv["T301_D"], 20.5, 0)
st = meta.set_index("키").loc["T301_D", "상태"]
results.append(("새 값 상태 = 확정(새 값)", st, "확정(새 값)", 0, "PASS" if st == "확정(새 값)" else "FAIL"))

# 7. 개선안 기능: E-303 냉수 0(응축기 85 °C) + 추가 장치 + 장치 제외
v3 = vals(E303_Q_CW=1590.33, E303_Q_chilled=0.0, T301_Tcond=85.0, exclude_tags="V-301")
extra = [dict(tag="E-308", 설명="벤트 트림 냉각기", 종류="HX", eqptype="Fixed tube", Q_GJph=7.81752, Th_in=85, Th_out=15,
              Tc_in=4.4, Tc_out=10.0, U=852, 유틸리티="냉수", P_kPa=516),
         dict(tag="V-305", 설명="벤트 트림 드럼", 종류="수직드럼", 액유량_kgph=14723, 밀도=870, P_kPa=150, T_C=15)]
eq3, sz3, pw3, xu3 = T.size_plant(v3, {}, extra)
tags = [x["tag"] for x in eq3]
okx = ("E-303B" not in tags) and ("V-301" not in tags) and ("E-308" in tags) and ("V-305" in tags)
results.append(("개선안: E-303B 제외·V-301 제외·E-308/V-305 추가", okx, True, 0, "PASS" if okx else "FAIL"))
it3, _ = T.operating_items(v3, pw3, xu3)
check("추가 냉수 비용 = 7.81752 × 5 $/h", -it3["E-308 냉수"], 7.81752 * 5, 1e-9)

# 8. HCurves 경로(E-303): 직선 HCurve는 2구간 LMTD 결과와 같아야 함
Tn = np.array([92.76, 45.0, 18.12])
Qn = np.array([0.0, 1542.8, 1704.9])
eq4, sz4, _, _ = T.size_plant(vals(), {"E-303": (Tn, Qn)})
eq5, sz5, _, _ = T.size_plant(vals(), {})
a4 = {x["tag"]: x["area_sqm"] for x in eq4 if "area_sqm" in x and x["equipment"].startswith("Heat")}
a5 = {x["tag"]: x["area_sqm"] for x in eq5 if "area_sqm" in x and x["equipment"].startswith("Heat")}
check("E-303A HCurves(직선) = LMTD", a4["E-303A"], a5["E-303A"], 1e-6)
check("E-303B HCurves(직선) = LMTD", a4["E-303B"], a5["E-303B"], 0.5)

# 9. HCurves 실측(F1 .bkp, T-301 응축기 12점): 45 °C 보간 냉각수 구간 = 1,542.8 GJ/h (정합화 GOM 문서)
Th = np.array([92.761, 92.592, 92.416, 92.196, 91.887, 91.406, 90.544, 88.623, 82.816, 67.091, 43.945, 18.122])
Qh = np.array([0, 154.992, 309.984, 464.977, 619.969, 774.961, 929.953, 1084.945, 1239.937, 1394.93, 1549.922, 1704.914])
vh = vals()
eq9, _, _, _ = T.size_plant(vh, {"E-303": (Th, Qh)})
check("HCurves 45 °C 보간 냉각수 구간 1,542.8 GJ/h", vh["E303_Q_CW"], 1542.8, 0.2)
a9 = {x["tag"]: x["area_sqm"] for x in eq9 if x["equipment"].startswith("Heat")}
ok9 = a9["E-303A"] < a5["E-303A"]
results.append(("HCurves 적분 면적 < 선형 LMTD 면적(응축 곡선이 위로 볼록)", ok9, True, 0, "PASS" if ok9 else "FAIL"))

# 결과
w = max(len(x[0]) for x in results)
fails = 0
for n, g, wv, tl, st in results:
    fails += st == "FAIL"
    print(f"[{st}] {n:<{w}}  계산 {g}  기준 {wv}  허용 {tl}")
print(f"\n{len(results)}개 중 FAIL {fails}개")
