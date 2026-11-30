# -*- coding: utf-8 -*-
"""
Task C (EB process, 9조) — 장치 sizing → ECO-ANA 장치비 → FCI → OPEX → NPV  (v2, 11/19)

사용법
  1) 입력 양식 만들기 : python eb_tea.py --template TaskC_입력_F1.xlsx
  2) 양식의 '새 값' 열에 Aspen 값 입력 (비워 두면 '기본값' 사용)
  3) 계산           : python eb_tea.py TaskC_입력_F1.xlsx TaskC_결과_F1.xlsx
  (양식 없이 기본값으로만 돌리기: python eb_tea.py --defaults TaskC_결과_기본값.xlsx)

원칙
  - 모든 입력값에는 상태(status)가 붙는다. '확정'이 아닌 값은 결과 파일 '확인필요' 시트에 모두 나열된다.
  - Aspen duty는 부호와 상관없이 절댓값으로 쓴다.
  - 장치비는 ECO-ANA eqpcomo()의 6개 상관식(Turton·Seider·Smith·Towler·Peters·Guthrie)으로 동시에 계산하고,
    상관식 유효범위 경고(병렬 대수·외삽·하한 평가)를 전부 기록한다.
"""
import io
import math
import sys
import warnings
import contextlib
from collections import OrderedDict

import numpy as np
import pandas as pd

from ecoana import eqpcomo, capconv
from ecoana.eqpcomo import CE_basis_dict

MODELS = ["Turton", "Seider", "Smith", "Towler", "Peters", "Guthrie"]
G = 9.80665
IN_PER_M = 39.370079
PSI_PER_BAR = 14.503774

# =====================================================================================
# 1. 입력값 정의 (키, 값, 단위, 상태, 설명, Aspen 위치/출처)
#    상태: 과제 = 과제설명문·조 파라미터 / F1기록 = 11/18 F1(=C6) 기록값 / 추정 = 기록값으로 계산한 대용값
#          임시 = 가정·문헌 확인 필요 / 팀결정 = 팀이 정할 값(기본값 제시) / 문헌 = 출처 있는 값
# =====================================================================================
_I = []


def _add(group, key, value, unit, status, desc, where=""):
    _I.append(dict(group=group, key=key, value=value, unit=unit, status=status, desc=desc, where=where))


# ---- 운전·가격 (과제) ----
_add("기본", "hours", 8000, "h/yr", "과제", "연간 운전시간", "과제설명문 1절")
_add("기본", "price_B", 0.80, "$/kg", "과제", "벤젠 가격", "조 파라미터")
_add("기본", "price_E", 0.52, "$/kg", "과제", "에틸렌 가격(S2 전체 질량에 적용 = Task B 방식)", "조 파라미터")
_add("기본", "price_EB", 0.93, "$/kg", "과제", "EB 판매가", "조 파라미터")
_add("기본", "price_DEB", 0.37, "$/kg", "과제", "DEB 판매가(S12 전체 질량)", "조 파라미터")
_add("기본", "fuel_cost", 4.50, "$/GJ", "과제", "연료 구매가(LHV)", "과제 유틸리티 표")
_add("기본", "MPS_price", 0.0153, "$/kg", "과제", "MPS 1,035 kPa", "과제 유틸리티 표")
_add("기본", "LPS_price", 0.0132, "$/kg", "과제", "LPS 345 kPa", "과제 유틸리티 표")
_add("기본", "HPS_price", 0.0176, "$/kg", "과제", "HPS 3,103 kPa", "과제 유틸리티 표")
_add("기본", "steam_sell_frac", 0.90, "-", "과제", "생산 스팀 판매가 = 구매가 × 0.9", "프로젝트 지침")
_add("기본", "elec_price", 0.058, "$/kWh", "과제", "전력", "과제 유틸리티 표")
_add("기본", "CW_price", 0.027, "$/m3", "과제", "냉각수", "과제 유틸리티 표")
_add("기본", "CW_Tin", 30.0, "C", "과제", "냉각수 공급 온도", "과제")
_add("기본", "CW_Tout", 45.0, "C", "과제", "냉각수 복귀 온도(최대 +15 °C)", "과제")
_add("기본", "chilled_price", 5.00, "$/GJ", "과제", "냉수", "과제")
_add("기본", "chilled_Tin", 4.4, "C", "과제", "냉수 공급 온도", "과제")
_add("기본", "chilled_Tout", 19.4, "C", "과제", "냉수 복귀 온도(+15 °C)", "과제")
_add("기본", "BFW_price", 0.56, "$/m3", "과제", "보일러 급수(판매 스팀에만 적용 시)", "과제")
_add("기본", "water_cp", 4.184, "kJ/kg/K", "문헌", "냉각수 비열(Task B와 같은 값 → 0.4302 $/GJ)", "Task B 엑셀")

# ---- 스팀 물성 (Task B 방식 vs IAPWS) ----
_add("스팀", "steam_basis", "TaskB", "-", "팀결정", "TaskB = 정합화 GOM과 같은 값 / IAPWS = U1 증기표 교체", "")
_add("스팀", "Tsat_LPS", 138.36, "C", "문헌", "LPS 포화온도(0.345 MPa abs)", "IAPWS-IF97 계산")
_add("스팀", "Tsat_MPS", 181.39, "C", "문헌", "MPS 포화온도(1.035 MPa abs)", "IAPWS-IF97 계산")
_add("스팀", "Tsat_HPS", 235.74, "C", "문헌", "HPS 포화온도(3.103 MPa abs)", "IAPWS-IF97 계산")
_add("스팀", "hfg_MPS_TaskB", 2006.0, "kJ/kg", "과제", "E-302 MPS 잠열(Task B)", "Task B 엑셀")
_add("스팀", "hfg_HPS_TaskB", 1783.8, "kJ/kg", "과제", "E-304 HPS 잠열(Task B)", "Task B 엑셀")
_add("스팀", "hgen_MPS_TaskB", 2356.59, "kJ/kg", "과제", "E-301 BFW 90 °C → MPS(Task B)", "Task B 엑셀")
_add("스팀", "hgen_LPS_TaskB", 2333.70, "kJ/kg", "과제", "E-301 BFW 90 °C → LPS(Task B)", "Task B 엑셀")
_add("스팀", "hfg_MPS_IAPWS", 2009.1, "kJ/kg", "문헌", "MPS 잠열", "IAPWS-IF97")
_add("스팀", "hfg_HPS_IAPWS", 1786.0, "kJ/kg", "문헌", "HPS 잠열", "IAPWS-IF97")
_add("스팀", "hgen_MPS_IAPWS", 2401.1, "kJ/kg", "문헌", "BFW(90 °C, 549 kPa) → 포화 MPS", "IAPWS-IF97")
_add("스팀", "hgen_LPS_IAPWS", 2354.0, "kJ/kg", "문헌", "BFW(90 °C, 549 kPa) → 포화 LPS", "IAPWS-IF97")

# ---- 스트림 (F1 = C6 + 설계 완성, 11/18 기록) ----
_add("스트림", "S1_kgph", 55552.0, "kg/h", "F1기록", "신선 벤젠", "Stream S1 > Mass Flows")
_add("스트림", "S2_kgph", 21669.0, "kg/h", "F1기록", "신선 에틸렌(+에탄)", "Stream S2")
_add("스트림", "S11_kgph", 72500.0, "kg/h", "F1기록", "EB 제품", "Stream S11")
_add("스트림", "S12_kgph", 2733.0, "kg/h", "F1기록", "DEB 부산물", "Stream S12")
_add("스트림", "S7_kgph", 1987.0, "kg/h", "F1기록", "퍼지가스", "Stream S7")
_add("스트림", "S7_LHV", 45309.2, "kJ/kg", "F1기록", "S7 QVALNET", "Stream S7 > Prop-Set QVALNET")
_add("스트림", "S7_MW", 36.87, "kg/kmol", "F1기록", "S7 분자량", "Stream S7 > MW")
_add("스트림", "S7_T", 45.0, "C", "F1기록", "S7 온도", "Stream S7")
_add("스트림", "S7_P", 200.0, "kPa", "F1기록", "S7 압력", "Stream S7")
_add("스트림", "V301_T", 45.0, "C", "F1기록", "V-301 운전 온도(입구 스트림)", "V-301 입구 스트림(S6) 온도")
_add("스트림", "V301_P", 200.0, "kPa", "F1기록", "V-301 운전 압력(입구 스트림)", "V-301 입구 스트림(S6) 압력")
_add("스트림", "S8_kgph", 647065.0, "kg/h", "추정", "V-301 액상(S1+S2+S9−S7)", "Stream S8 > Mass Flows")
_add("스트림", "S8_rho", 850.0, "kg/m3", "임시", "V-301 액상 밀도", "Stream S8 > Mass density (RHOMX)")
_add("스트림", "S9_kgph", 571831.0, "kg/h", "추정", "벤젠 재순환(7,420.59 kmol/h × 77.06)", "Stream S9")
_add("스트림", "S9_rho", 880.0, "kg/m3", "임시", "S9 밀도(18 °C)", "Stream S9 > RHOMX")
_add("스트림", "T301_reflux_kgph", 2693185.0, "kg/h", "추정", "T-301 환류(34,949.2 kmol/h × 77.06)", "T-301 > Results > Reflux rate(mass)")
_add("스트림", "T301_btm_kgph", 75233.0, "kg/h", "추정", "T-301 탑저 S10(= S11 + S12)", "Stream S10")
_add("스트림", "T301_btm_rho", 760.0, "kg/m3", "임시", "S10 밀도(152 °C)", "Stream S10 > RHOMX")
_add("스트림", "T302_reflux_kgph", 126513.0, "kg/h", "추정", "T-302 환류(R 1.745 × S11)", "T-302 > Results > Reflux rate(mass)")
_add("스트림", "T302_top_rho", 760.0, "kg/m3", "임시", "T-302 환류 밀도(151 °C)", "T-302 > Profiles(1단 액 밀도) 또는 S11")

# ---- R-301 ----
_add("R-301", "R301_L", 20.1034, "m", "F1기록", "RPlug 길이", "R-301 > Results/Setup Length")
_add("R-301", "R301_D", 8.0, "m", "F1기록", "RPlug 지름", "R-301 > Setup > Diameter")
_add("R-301", "R301_P", 2000.0, "kPa", "F1기록", "운전 압력", "R-301 Setup")
_add("R-301", "R301_Tmax", 449.897, "C", "F1기록", "최고 온도(출구, 단열)", "R-301 > Profiles")
_add("R-301", "R301_material", "Carbon steel", "-", "팀결정", "재질(설계 온도 478 °C → Cr-Mo 권장, ECO-ANA 대부분 미지원)", "")
_add("R-301", "cat_rho_bulk", 640.7, "kg/m3", "문헌", "촉매 충전(벌크) 밀도: HZSM-5 압출 촉매 compacted bulk density 40 lb/ft³", "US 10,501,388 B2 (Zeolyst HZSM-5 extrudate, 1.6 mm, binder 20 wt%)")
_add("R-301", "cat_price", 26.57, "$/kg", "문헌", "촉매 단가: ZSM-5계 촉매 19,500 $/ton(2011 $) × CEPCI 797.9/585.7", "NREL/TP-5100-62455 (2015) 3.2.1.2절; 금속 첨가 CFP 촉매라 단순 ZSM-5보다 높은 쪽 → 보수적")
_add("R-301", "cat_life", 4.0, "yr", "가정", "촉매 교체 주기(재생 2회 후 교체로 가정) — 상용 제올라이트 EB 반응기 재생 주기 약 630일 사례", "US 8,420,877 B2 Example 2 (H-beta, 재생 전 약 630일 운전)")
_add("R-301", "cat_fill_frac", 1.0, "-", "팀결정", "반응기 부피 중 촉매층 비율(RPlug 속도식이 반응기 부피 기준 → 1)", "")

# ---- H-301 ----
_add("H-301", "H301_Q", 686.33, "GJ/h", "F1기록", "가열로 흡수 열량", "H-301 > Results > Heat duty")
_add("H-301", "H301_P", 2000.0, "kPa", "F1기록", "관 측 압력", "")
_add("H-301", "H301_eta", 0.85, "-", "과제", "가열로 효율(Task B 가정)", "Task B")

# ---- E-301A/B/C ----
_add("E-301", "E301A_Q", 327.237, "GJ/h", "F1기록", "E-301A duty(MPS 생산)", "E-301A > Results")
_add("E-301", "E301A_Tin", 443.46, "C", "F1기록", "E-301A 입구(VLV1 뒤, JT 반영)", "Stream S5A 온도")
_add("E-301", "E301A_Tout", 198.73, "C", "F1기록", "E-301A 출구", "E-301A spec")
_add("E-301", "E301B_Q", 46.4815, "GJ/h", "F1기록", "E-301B duty(LPS 생산)", "E-301B > Results")
_add("E-301", "E301B_Tout", 155.86, "C", "F1기록", "E-301B 출구", "E-301B spec")
_add("E-301", "E301C_Q", 365.907, "GJ/h", "F1기록", "E-301C duty(냉각수)", "E-301C > Results")
_add("E-301", "E301C_Tout", 45.0, "C", "F1기록", "E-301C 출구(T6)", "E-301C spec")
_add("E-301", "E301C_Tdew", 115.631, "C", "F1기록", "이슬점", "E-301C HCurves(기상분율 1 끝점)")
_add("E-301", "E301C_Qgas", 43.618, "GJ/h", "추정", "이슬점 위 기상 냉각 열량(E-301B Cp로 환산)", "E-301C HCurves: 이슬점까지 누적 duty")
_add("E-301", "E301_P", 200.0, "kPa", "F1기록", "공정 측 압력", "")
_add("E-301", "U_gas", 150.0, "W/m2K", "문헌", "기체→물(gases to water 17–284 중간)", "engineersedge 표(배포 자료)")
_add("E-301", "U_cond_E301C", 568.0, "W/m2K", "문헌", "응축 구간(유기 증기 응축→물 568–1136 하한, 비응축 가스 포함 보수적)", "engineersedge 표")

# ---- T-301 / E-302 / E-303 ----
_add("T-301", "T301_N", 11, "단", "F1기록", "RadFrac 단수(응축기·리보일러 포함)", "T-301 Setup")
_add("T-301", "T301_P", 150.0, "kPa", "F1기록", "운전 압력", "")
_add("T-301", "T301_D", 21.8, "m", "추정", "탑 지름(섹션 중 큰 값) — C4 14.82 m를 √(증기유량비)로 환산", "Column Internals > 섹션 Diameter")
_add("T-301", "T301_alpha_top", 5.50, "-", "F1기록", "α(B/EB) 2단", "Profiles > K-values")
_add("T-301", "T301_alpha_btm", 3.40, "-", "F1기록", "α(B/EB) 10단", "Profiles > K-values")
_add("T-301", "T301_muL", 0.23, "cP", "임시", "원료(4단) 평균 온도 액 점도", "Profiles > 단별 액 점도(Prop-Set MUMX)")
_add("T-301", "T301_Tbtm", 152.153, "C", "F1기록", "탑저(리보일러) 온도", "T-301 Results")
_add("T-301", "T301_Ttop", 92.76, "C", "F1기록", "2단 증기 온도(응축기 입구)", "Profiles")
_add("T-301", "T301_Tcond", 18.12, "C", "F1기록", "응축기 출구 온도", "T-301 Results")
_add("T-301", "E302_Q", 1694.24, "GJ/h", "F1기록", "리보일러 duty", "T-301 Results")
_add("T-301", "E303_Q", 1704.91, "GJ/h", "F1기록", "응축기 duty", "T-301 Results")
_add("T-301", "E303_Q_CW", 1542.8, "GJ/h", "F1기록", "45 °C까지 냉각수 구간(C6 HCurves 보간)", "Condenser HCurves, 45 °C 보간")
_add("T-301", "E303_Q_chilled", 162.1, "GJ/h", "F1기록", "45 °C 아래 냉수 구간", "Condenser HCurves")
_add("T-301", "U_reb", 852.0, "W/m2K", "문헌", "스팀→유기물 증발(568–1136 중간)", "engineersedge 표")
_add("T-301", "U_cond", 852.0, "W/m2K", "문헌", "유기 증기 응축→물(568–1136 중간)", "engineersedge 표")

# ---- T-302 / E-304 / E-305 ----
_add("T-302", "T302_N", 20, "단", "F1기록", "RadFrac 단수", "T-302 Setup")
_add("T-302", "T302_P", 150.0, "kPa", "F1기록", "운전 압력", "")
_add("T-302", "T302_D", 4.79, "m", "추정", "탑 지름 — C4 4.51 m × √((R+1) 비 2.745/2.431)", "Column Internals")
_add("T-302", "T302_alpha_top", 3.37, "-", "F1기록", "α(EB/DEB) 2단", "Profiles")
_add("T-302", "T302_alpha_btm", 2.77, "-", "F1기록", "α(EB/DEB) 19단", "Profiles")
_add("T-302", "T302_muL", 0.22, "cP", "임시", "원료 단 평균 온도 액 점도", "Profiles(MUMX)")
_add("T-302", "T302_Tbtm", 199.0, "C", "추정", "탑저 온도(C4 S12 199 °C)", "T-302 Results")
_add("T-302", "T302_Tcond", 151.0, "C", "추정", "응축 온도(S11 온도)", "T-302 Results / S11")
_add("T-302", "E304_Q", 66.58, "GJ/h", "F1기록", "리보일러 duty", "T-302 Results")
_add("T-302", "E305_Q", 66.51, "GJ/h", "추정", "응축기 duty(GOM 28.6 $/h 역산)", "T-302 Results")

# ---- 제품 냉각기 ----
_add("냉각기", "E306_Q", 16.104, "GJ/h", "F1기록", "EB 냉각기", "E-306 Results")
_add("냉각기", "E306_Tin", 151.0, "C", "추정", "S11 온도", "Stream S11")
_add("냉각기", "E307_Q", 0.934161, "GJ/h", "F1기록", "DEB 냉각기", "E-307 Results")
_add("냉각기", "E307_Tin", 199.0, "C", "추정", "S12 온도", "Stream S12")
_add("냉각기", "cooler_Tout", 40.0, "C", "팀결정", "제품 저장 온도", "")
_add("냉각기", "U_liq", 625.0, "W/m2K", "문헌", "경질유→물 냉각(341–909 중간)", "engineersedge 표")

# ---- 탑·드럼 설계 휴리스틱 ----
_add("설계", "tray_spacing", 0.6096, "m", "F1기록", "단 간격(24 in, tray sizing 설정)", "TaskC_TraySizing")
_add("설계", "tower_top_space", 1.2192, "m", "문헌", "탑정 여유 4 ft", "Seider et al. (2019)")
_add("설계", "tower_btm_space", 3.048, "m", "문헌", "탑저 여유 10 ft", "Seider et al. (2019)")
_add("설계", "drum_holdup_min", 5.0, "min", "문헌", "드럼 액 체류시간", "Turton 휴리스틱")
_add("설계", "drum_fill", 0.5, "-", "문헌", "반 충전", "Turton 휴리스틱")
_add("설계", "drum_LD", 3.0, "-", "문헌", "L/D", "Turton 휴리스틱")
_add("설계", "weld_eff", 0.85, "-", "문헌", "용접 효율(spot X-ray)", "Seider et al. (2019)")
_add("설계", "corr_allow_in", 0.125, "in", "문헌", "부식 여유 1/8 in", "Seider et al. (2019)")
_add("설계", "material", "Carbon steel", "-", "팀결정", "기본 재질", "")
_add("설계", "hx_material", "CS shell/CS tube", "-", "팀결정", "열교환기 재질", "")

# ---- 펌프 ----
_add("펌프", "P301_kW", 432.76, "kW", "추정", "P-301 동력(GOM 25.1 $/h 역산)", "P-301 > Results > Electricity")
_add("펌프", "P301_Pin", 150.0, "kPa", "F1기록", "P-301 흡입", "")
_add("펌프", "P301_Pout", 2000.0, "kPa", "F1기록", "P-301 토출", "")
_add("펌프", "reflux_dP", 150.0, "kPa", "임시", "사용 안 함(11/24 환류 펌프 삭제)", "")
_add("펌프", "P304_dP", 200.0, "kPa", "임시", "사용 안 함(11/24 P-304 삭제)", "")
_add("펌프", "pump_eff", 0.75, "-", "임시", "펌프 효율", "")
_add("펌프", "pump_spares", 1, "대", "팀결정", "펌프별 예비 대수(A/B)", "")

# ---- 경제성 가정 ----
_add("경제", "CEPCI", 797.9, "-", "문헌", "목표 연도 CEPCI = 2023 연평균(공개된 최신 확정 연평균). 2025 연평균은 2024 대비 +1.6 %로만 공개(정확값 유료)", "Chemical Engineering, CEPCI 2023 annual average 797.9; 인건비(BLS May 2023)와 같은 2023 기준")
_add("경제", "tpec_basis", "median", "-", "팀결정", "장치별 상관식 값 중 median/min/max/mean", "")
_add("경제", "fci_method", "Peters and Timmerhaus", "-", "팀결정", "FCI 방법(Peters and Timmerhaus / Lang / Smith)", "ECO-ANA capconv")
_add("경제", "tax", 0.21, "-", "문헌", "법인세율(미국 연방)", "NREL/TP-5100-71949 (Davis et al., 2018) Table 36 p.79 'Discounted Cash Flow Analysis Parameters': Federal tax rate 21 %")
_add("경제", "i_rate", 0.10, "-", "문헌", "할인율(= 목표 IRR)", "NREL/TP-5100-71949 (Davis et al., 2018) Table 36 p.79 'Discounted Cash Flow Analysis Parameters': Discount rate 10 %")
_add("경제", "life", 30, "yr", "문헌", "운전 기간(공장 수명)", "NREL/TP-5100-71949 (Davis et al., 2018) Table 36 p.79 'Discounted Cash Flow Analysis Parameters': Plant life 30 years")
_add("경제", "dep_years", 10, "yr", "팀결정", "정액 감가상각 기간(dep_method = SL일 때만 사용)", "MACRS7이면 무시")
_add("경제", "dep_method", "MACRS7", "-", "문헌", "감가상각 방법: MACRS7(7년, 200 % 정률·반년 규약) 또는 SL(정액)", "NREL/TP-5100-71949 (Davis et al., 2018) Table 36 p.79 'Discounted Cash Flow Analysis Parameters': General plant 200 % DB, 7-year recovery = 미국 IRS MACRS 7년")
_add("경제", "wc_frac", 0.05, "-", "문헌", "운전자본 = FCI × 비율(0년 투입, 마지막 해 회수)", "NREL/TP-5100-71949 (Davis et al., 2018) Table 36 p.79 'Discounted Cash Flow Analysis Parameters': Working capital 5 % of fixed capital investment")
_add("경제", "negative_tax_credit", False, "-", "팀결정", "적자 해 세금 환급 인정 여부(False = 세금 0)", "")
_add("경제", "operator_salary", 80030.0, "$/yr", "문헌", "운전원 연봉(미국, 화학 플랜트·시스템 운전원 중위값)", "U.S. BLS OEWS May 2023, 51-8091 Chemical Plant and System Operators, annual median $80,030")
_add("경제", "operators_per_position", 4.5, "-", "문헌", "교대 인원 계수", "Turton Ch. 8")
_add("경제", "f_supervision", 0.18, "×C_OL", "문헌", "감독·사무", "Turton Table 8.2")
_add("경제", "f_lab", 0.15, "×C_OL", "문헌", "실험실", "Turton Table 8.2")
_add("경제", "f_maint", 0.06, "×FCI", "문헌", "유지보수", "Turton Table 8.2")
_add("경제", "f_supplies", 0.009, "×FCI", "문헌", "운전 소모품", "Turton Table 8.2")
_add("경제", "f_taxins", 0.032, "×FCI", "문헌", "지방세·보험", "Turton Table 8.2")
_add("경제", "f_overhead_OL", 0.708, "×C_OL", "문헌", "공장 간접비(C_OL 몫)", "Turton Table 8.2")
_add("경제", "f_overhead_FCI", 0.036, "×FCI", "문헌", "공장 간접비(FCI 몫)", "Turton Table 8.2")
_add("경제", "f_admin_OL", 0.177, "×C_OL", "문헌", "관리비(C_OL 몫)", "Turton Table 8.2")
_add("경제", "f_admin_FCI", 0.009, "×FCI", "문헌", "관리비(FCI 몫)", "Turton Table 8.2")
_add("경제", "include_selling_RD", False, "-", "팀결정", "Turton 판매 11 %·R&D 5 % COM 포함 여부", "OPEX 항목 추천 문서: 미포함")
_add("경제", "include_BFW_sold_steam", False, "-", "팀결정", "판매 스팀 BFW 비용 포함 여부(시나리오)", "OPEX 문서 2절")
_add("경제", "include_extra_pump_power", False, "-", "팀결정", "사용 안 함(11/24 P-302~P-304 삭제: Aspen 블록 아님)", "")
_add("경제", "freight_EB", 0.0, "$/t", "팀결정", "EB 운임(입지 시나리오)", "OPEX 문서 4절")
_add("경제", "carbon_cost", 0.0, "M$/yr", "팀결정", "탄소 비용(K-ETS 시나리오)", "OPEX 문서 4절")
_add("케이스", "exclude_tags", "", "-", "팀결정", "제외할 장치 tag(쉼표 구분, 예: V-301) — 개선안용", "")
_add("스팀", "hfg_LPS_IAPWS", 2149.2, "kJ/kg", "문헌", "LPS 잠열(추가장치에서 LPS 사용 시)", "IAPWS-IF97")

DEFAULTS = OrderedDict((d["key"], d) for d in _I)


# =====================================================================================
# 2. 입력 읽기/쓰기
# =====================================================================================
def write_template(path):
    rows = []
    for d in DEFAULTS.values():
        rows.append({"그룹": d["group"], "키": d["key"], "설명": d["desc"], "단위": d["unit"],
                     "기본값": d["value"], "상태": d["status"], "Aspen 위치/출처": d["where"],
                     "새 값": None, "새 값 출처(파일·화면)": None})
    df = pd.DataFrame(rows)
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="입력", index=False)
        hc = pd.DataFrame({"설명": [
            "선택: HCurves 표를 붙이면 E-301A/B/C·E-303 면적을 구간 적분으로 계산(없으면 LMTD·2구간 LMTD).",
            "열: 장치(E-301A/E-301B/E-301C/E-303), T_C(공정 온도), Q_GJph(입구부터의 누적 duty, 절댓값), VF(기상분율, 선택). 입구 행(Q=0)부터 출구까지.",
            "VF가 있으면 구간마다 상에 맞는 U 사용: 기상 U_gas / 응축(0<VF<1) U_cond_E301C / 액상 U_liq (11/23 I3 추가).",
        ]})
        hc.to_excel(xw, sheet_name="HCurves_설명", index=False)
        pd.DataFrame(columns=["장치", "T_C", "Q_GJph", "VF"]).to_excel(xw, sheet_name="HCurves", index=False)
        pd.DataFrame(columns=["tag", "설명", "종류", "eqptype", "Q_GJph", "Th_in", "Th_out", "Tc_in", "Tc_out", "U",
                              "유틸리티", "P_kPa", "T_C", "액유량_kgph", "밀도", "D_m", "H_m"]).to_excel(xw, sheet_name="추가장치", index=False)
        pd.DataFrame({"설명": [
            "개선안에서 장치를 추가할 때만 사용(F1 기준 케이스는 비워 둠).",
            "종류: HX(열교환기) / 드럼(수평, 액 체류 5 min) / 수직드럼 / 용기(D_m, H_m 직접).",
            "HX 유틸리티: CW / 냉수 / MPS사용 / HPS사용 / LPS사용 / MPS생산 / LPS생산 / 없음(공정-공정 열교환).",
            "  유틸리티를 고르면 비어 있는 유틸리티 측 온도는 자동(CW 30→45, 냉수 4.4→19.4, 스팀 Tsat). 공정 측 온도는 반드시 입력.",
            "  Th = 고온측, Tc = 저온측. 향류 LMTD, U는 W/m2K. 유틸리티 비용이 GOM에 자동 추가됨.",
            "예) I1 벤트: V-305(Aspen V-302) 트림 냉각기 = HX, Q 7.81752, Th_in 85, Th_out 15, 유틸리티 냉수, U 852 → 단, 냉수 4.4→19.4는 15 °C 출구와 교차하므로 Tc_out을 직접(예: 10) 입력",
            "  + 드럼 = 수직드럼(액유량 V302L 14,723 kg/h, 밀도, P 150, T 15).",
        ]}).to_excel(xw, sheet_name="추가장치_설명", index=False)
        ws = xw.sheets["입력"]
        widths = {"A": 8, "B": 22, "C": 52, "D": 9, "E": 16, "F": 9, "G": 40, "H": 14, "I": 24}
        for col, w in widths.items():
            ws.column_dimensions[col].width = w
        from openpyxl.styles import PatternFill
        fill = {"추정": "FFF2CC", "임시": "FCE4D6", "팀결정": "DDEBF7"}
        for r in range(2, len(df) + 2):
            st = ws[f"F{r}"].value
            if st in fill:
                ws[f"F{r}"].fill = PatternFill("solid", fgColor=fill[st])
            ws[f"H{r}"].fill = PatternFill("solid", fgColor="E2EFDA")
    return path


def _coerce(val, default):
    if isinstance(default, bool):
        if isinstance(val, str):
            return val.strip().lower() in ("true", "1", "yes", "y", "예", "o")
        return bool(val)
    if isinstance(default, (int, float)) and not isinstance(default, bool):
        return float(val)
    return str(val).strip()


def load_inputs(path=None):
    """기본값 + (양식의 '새 값'). 반환: (값 dict, 메타 DataFrame, HCurves dict)"""
    vals, meta = {}, []
    over = {}
    hcurves = {}
    extra = []
    if path:
        df = pd.read_excel(path, sheet_name="입력")
        for _, r in df.iterrows():
            v = r.get("새 값")
            if v is not None and not (isinstance(v, float) and math.isnan(v)) and str(v).strip() != "":
                over[str(r["키"]).strip()] = (v, r.get("새 값 출처(파일·화면)"))
        sheets = pd.ExcelFile(path).sheet_names
        if "HCurves" in sheets:     # 시트가 없을 때만 건너뜀. 곡선 오류는 조용히 버리지 않고 그대로 오류로 낸다
            hc = pd.read_excel(path, sheet_name="HCurves").dropna(how="all")
            hcurves["_VF"] = {}
            for eq, g in hc.groupby("장치"):
                Tn = g["T_C"].astype(float).to_numpy()
                Qn = g["Q_GJph"].astype(float).abs().to_numpy()
                o = np.argsort(Qn)
                Tn, Qn = Tn[o], Qn[o]
                if "VF" in g and g["VF"].notna().all():
                    hcurves["_VF"][str(eq).strip()] = g["VF"].astype(float).to_numpy()[o]
                if np.any(np.diff(Tn) > 1e-9):
                    raise ValueError(f"HCurves {eq}: 누적 duty가 커질수록 온도가 내려가야 합니다(냉각 곡선). 입력을 확인하세요.")
                if abs(Qn[0]) > 1e-6:      # 11/25: 입구 점 Q가 수치 잡음(1e-9 GJ/h 수준)으로 0이 아닌 경우 허용
                    raise ValueError(f"HCurves {eq}: 첫 행은 입구(Q = 0)여야 합니다.")
                hcurves[str(eq).strip()] = (Tn, Qn)
        try:
            xd = pd.read_excel(path, sheet_name="추가장치").dropna(how="all")
            for _, r in xd.iterrows():
                d = {k: (None if (isinstance(val, float) and math.isnan(val)) else val) for k, val in r.items()}
                extra.append(d)
        except ValueError:
            pass
    unknown = [k for k in over if k not in DEFAULTS]
    if unknown:
        raise KeyError(f"양식에 정의되지 않은 키가 있습니다: {unknown}")
    for k, d in DEFAULTS.items():
        if k in over:
            vals[k] = _coerce(over[k][0], d["value"])
            status, src = "확정(새 값)", over[k][1]
        else:
            vals[k] = d["value"]
            status, src = d["status"], d["where"]
        meta.append(dict(그룹=d["group"], 키=k, 설명=d["desc"], 값=vals[k], 단위=d["unit"], 상태=status, 출처=src))
    return vals, pd.DataFrame(meta), hcurves, extra


# =====================================================================================
# 3. 공학 계산 함수
# =====================================================================================
def lmtd(dT1, dT2):
    if dT1 <= 0 or dT2 <= 0:
        raise ValueError(f"온도 교차: ΔT1={dT1:.3f}, ΔT2={dT2:.3f} (향류 기준)")
    if abs(dT1 - dT2) < 1e-9:
        return dT1
    return (dT1 - dT2) / math.log(dT1 / dT2)


def area_counter(Q_GJph, Th_in, Th_out, Tc_in, Tc_out, U):
    """향류, F = 1. Q는 절댓값. 반환 (A m2, LMTD). Q = 0이면 (0, nan)"""
    if not Q_GJph or abs(Q_GJph) < 1e-12:
        return 0.0, float("nan")
    dT1 = Th_in - Tc_out
    dT2 = Th_out - Tc_in
    L = lmtd(dT1, dT2)
    Q_W = abs(Q_GJph) * 1e9 / 3600.0
    return Q_W / (U * L), L


def area_hcurve(T, Q, Tc_in, Tc_out, U):
    """HCurves(공정 고온측 T vs 누적 Q, 입구 Q=0)를 냉각 유틸리티 향류(Q에 선형)와 구간 적분."""
    T = np.asarray(T, float)
    Q = np.asarray(Q, float)
    Qt = Q[-1] - Q[0]
    Tc = Tc_out - (Tc_out - Tc_in) * (Q - Q[0]) / Qt          # 고온 입구에서 냉각수 출구를 만남
    A = 0.0
    for i in range(len(T) - 1):
        dQ = (Q[i + 1] - Q[i]) * 1e9 / 3600.0
        if dQ <= 0:
            continue
        A += dQ / (U * lmtd(T[i] - Tc[i], T[i + 1] - Tc[i + 1]))
    return A, (Qt * 1e9 / 3600.0) / (U * A)


def _phase(vf1, vf2):
    if vf1 >= 0.999999 and vf2 >= 0.999999:
        return "기상"
    if vf1 <= 1e-6 and vf2 <= 1e-6:
        return "액상"
    return "응축"


def area_hcurve_phase(T, Q, VF, Tc_of_Q, U_by_phase):
    """HCurves 구간 적분, 구간마다 상(기상/응축/액상)에 맞는 U.
    Tc_of_Q: 누적 Q(GJ/h) → 저온측 온도 함수(스팀 생산 = Tsat 상수, 냉각수 = 향류 선형).
    반환: (총면적, 구간별 dict{상: [Q GJ/h, A m2]})"""
    T, Q, VF = (np.asarray(x, float) for x in (T, Q, VF))
    zones = OrderedDict((k, [0.0, 0.0]) for k in ("기상", "응축", "액상"))
    for i in range(len(T) - 1):
        dQ = Q[i + 1] - Q[i]
        if dQ <= 0:
            continue
        ph = _phase(VF[i], VF[i + 1])
        L = lmtd(T[i] - Tc_of_Q(Q[i]), T[i + 1] - Tc_of_Q(Q[i + 1]))
        A = dQ * 1e9 / 3600.0 / (U_by_phase[ph] * L)
        zones[ph][0] += dQ
        zones[ph][1] += A
    return sum(z[1] for z in zones.values()), zones


def _zone_txt(zones, U):
    return " / ".join(f"{k} {q:.1f} GJ/h·A {a:,.0f} m²(U {U[k]:.0f})" for k, (q, a) in zones.items() if q > 0)


def oconnell(alpha, mu_cP):
    return 0.492 * (alpha * mu_cP) ** (-0.245)


def seider_design_P_psig(P_op_psig):
    """Seider et al.(2019) 설계 압력: 0~5 psig → 10 psig, 10~1000 psig 상관식, >1000 → 1.1 Po"""
    if P_op_psig <= 5:
        return 10.0
    if P_op_psig > 1000:
        return 1.1 * P_op_psig
    lp = math.log(P_op_psig)
    return max(10.0, math.exp(0.60608 + 0.91615 * lp + 0.0015655 * lp ** 2))


def allowable_stress_psi(T_F, material):
    """ECO-ANA eqp_spec_default.vessel_thick과 같은 표(Seider p.529 인용)"""
    if material == "Carbon steel":
        return 12900 if T_F <= 500 else (11500 if T_F <= 700 else 5900)
    if material == "Stainless steel":
        for lim, s in [(100, 18600), (300, 17800), (500, 17200), (700, 16200)]:
            if T_F <= lim:
                return s
        return 12300
    for lim, s in [(100, 20000), (300, 16500), (500, 14300), (700, 13000)]:
        if T_F <= lim:
            return s
    return 12300


def min_thickness_in(D_m):
    D_ft = D_m * 3.28084
    for lim, t in [(4, 0.25), (6, 0.3125), (8, 0.375), (10, 0.4375), (12, 0.5)]:
        if D_ft <= lim:
            return t
    return 0.5   # 12 ft 초과: 1/2 in 유지(풍하중 상세 검토 생략 — 한계로 명시)


def vessel_thickness(D_m, H_m, P_op_kPa_abs, T_op_C, material, vertical, weld_eff, corr_in):
    """Seider 절차: 설계 P·T → 압력 두께 → 최소 두께 → (수직) 풍하중 → 부식 여유 → 1/16 in 올림"""
    P_op_psig = max(P_op_kPa_abs / 100.0 - 1.01325, 0.0) * PSI_PER_BAR
    Pd = seider_design_P_psig(P_op_psig)
    Td_F = T_op_C * 1.8 + 32 + 50.0
    S = allowable_stress_psi(Td_F, material)
    Di = D_m * IN_PER_M
    tp = Pd * Di / (2 * S * weld_eff - 1.2 * Pd)
    t = max(tp, min_thickness_in(D_m))
    tw = 0.0
    if vertical:
        L = H_m * IN_PER_M
        Do = Di + 2 * t
        tw = 0.22 * (Do + 18) * L ** 2 / (S * Do ** 2)
        t = t + tw / 2.0
    t = t + corr_in
    t = math.ceil(t * 16 - 1e-9) / 16.0
    return dict(t_m=t / IN_PER_M, t_in=t, tp_in=tp, tw_in=tw, Pd_psig=Pd, Td_C=(Td_F - 32) / 1.8, S_psi=S)


# =====================================================================================
# 4. sizing — 장치 목록 만들기
# =====================================================================================
def size_plant(v, hcurves, extra=None):
    eq = []          # 비용 계산용 장치 목록
    notes = []       # sizing 근거 표

    def add_hx(tag, desc, area, P_kPa, T_C, htype, zones_txt):
        if not area or area <= 0:
            notes.append(dict(tag=tag, 항목=desc, 크기="없음(duty 0)", 근거="duty가 0이라 장치 제외"))
            return
        eq.append(dict(tag=tag, desc=desc, equipment="Heat exchanger (shell and tube)", eqptype=htype,
                       material=v["hx_material"], area_sqm=area, P_bar=P_kPa / 100.0, T_K=T_C + 273.15))
        notes.append(dict(tag=tag, 항목=desc, 크기=f"A = {area:,.1f} m²", 근거=zones_txt))

    cw_i, cw_o = v["CW_Tin"], v["CW_Tout"]
    ch_i, ch_o = v["chilled_Tin"], v["chilled_Tout"]

    # ---- R-301 (단열 고정층 → 수직 압력용기로 비용) ----
    Vr = math.pi / 4 * v["R301_D"] ** 2 * v["R301_L"]
    th = vessel_thickness(v["R301_D"], v["R301_L"], v["R301_P"], v["R301_Tmax"], v["R301_material"], True,
                          v["weld_eff"], v["corr_allow_in"])
    eq.append(dict(tag="R-301", desc="반응기(단열 고정층, 수직 용기)", equipment="Vessel/Tower", eqptype="Vertical vessel",
                   material=v["R301_material"], diameter_m=v["R301_D"], height_m=v["R301_L"], vol_cum=Vr,
                   P_bar=v["R301_P"] / 100.0, T_K=v["R301_Tmax"] + 273.15, thickness_m=th["t_m"]))
    notes.append(dict(tag="R-301", 항목="반응기", 크기=f"D {v['R301_D']:.2f} m × L {v['R301_L']:.2f} m, V {Vr:,.1f} m³",
                      근거=f"RPlug 형상. 설계 {th['Pd_psig']:.0f} psig, {th['Td_C']:.0f} °C, S {th['S_psi']:,} psi → t {th['t_in']:.3f} in (압력 {th['tp_in']:.3f})"))

    # ---- H-301 ----
    eq.append(dict(tag="H-301", desc="가열로(비반응)", equipment="Furnace", eqptype="Nonreactive furnace",
                   material=v["material"], power_kW=v["H301_Q"] * 1e6 / 3600.0, P_bar=v["H301_P"] / 100.0, T_K=673.15))
    notes.append(dict(tag="H-301", 항목="가열로", 크기=f"Q {v['H301_Q']:.2f} GJ/h = {v['H301_Q']/3.6:,.1f} MW", 근거="흡수 열량 기준"))

    # ---- E-301A/B (스팀 생산, 비등측 = Tsat 등온, BFW 예열 구간 무시 → 보수적). HCurves + VF가 있으면 상별 U로 적분 ----
    VFd = hcurves.get("_VF", {})
    U_ph = {"기상": v["U_gas"], "응축": v["U_cond_E301C"], "액상": v["U_liq"]}
    for tag, desc, Qk, Tin, Tout, ts, Pmin in [
            ("E-301A", "MPS 생산(폐열 보일러)", "E301A_Q", v["E301A_Tin"], v["E301A_Tout"], v["Tsat_MPS"], 1035.0),
            ("E-301B", "LPS 생산(폐열 보일러)", "E301B_Q", v["E301A_Tout"], v["E301B_Tout"], v["Tsat_LPS"], 345.0)]:
        if tag in hcurves and tag in VFd:
            T, Q = hcurves[tag]
            A, zones = area_hcurve_phase(T, Q, VFd[tag], lambda q, ts=ts: ts, U_ph)
            txt = (f"HCurves {len(T)}점 적분 {T[0]:.2f}→{T[-1]:.2f} °C / 비등 {ts:.2f} °C (BFW 예열 무시): " + _zone_txt(zones, U_ph))
        else:
            A, L = area_counter(v[Qk], Tin, Tout, ts, ts, v["U_gas"])
            txt = f"{Tin:.2f}→{Tout:.2f} °C / 비등 {ts:.2f} °C, LMTD {L:.2f} K, U {v['U_gas']:.0f}"
        add_hx(tag, desc, A, max(v["E301_P"], Pmin), Tin, "Kettle reboiler", txt)

    # ---- E-301C (냉각수). HCurves + VF → 상별 U 적분 / HCurves만 → 이슬점 기준 2 U / 없으면 2구간 LMTD ----
    if "E-301C" in hcurves and "E-301C" in VFd:
        T, Q = hcurves["E-301C"]
        Qt = Q[-1] - Q[0]
        A, zones = area_hcurve_phase(T, Q, VFd["E-301C"], lambda q: cw_o - (cw_o - cw_i) * (q - Q[0]) / Qt, U_ph)
        txt = f"HCurves {len(T)}점 적분, CW {cw_i}→{cw_o} °C 향류: " + _zone_txt(zones, U_ph)
    elif "E-301C" in hcurves:
        T, Q = hcurves["E-301C"]
        Qt = Q[-1] - Q[0]
        Tc = cw_o - (cw_o - cw_i) * (Q - Q[0]) / Qt
        A = 0.0
        for i in range(len(T) - 1):
            Ui = v["U_gas"] if min(T[i], T[i + 1]) >= v["E301C_Tdew"] else v["U_cond_E301C"]
            dQ = (Q[i + 1] - Q[i]) * 1e9 / 3600
            if dQ > 0:
                A += dQ / (Ui * lmtd(T[i] - Tc[i], T[i + 1] - Tc[i + 1]))
        txt = f"HCurves {len(T)}점 적분, CW {cw_i}→{cw_o} °C 향류, U 기상 {v['U_gas']:.0f}/응축 {v['U_cond_E301C']:.0f}"
    else:
        Qg, Qt = v["E301C_Qgas"], v["E301C_Q"]
        Tc_b = cw_o - (cw_o - cw_i) * Qg / Qt
        A1, L1 = area_counter(Qg, v["E301B_Tout"], v["E301C_Tdew"], Tc_b, cw_o, v["U_gas"])
        A2, L2 = area_counter(Qt - Qg, v["E301C_Tdew"], v["E301C_Tout"], cw_i, Tc_b, v["U_cond_E301C"])
        A = A1 + A2
        txt = (f"기상 {Qg:.1f} GJ/h: {v['E301B_Tout']:.2f}→{v['E301C_Tdew']:.2f} °C, LMTD {L1:.2f}, A {A1:,.0f} / "
               f"응축 {Qt-Qg:.1f} GJ/h: →{v['E301C_Tout']:.1f} °C, LMTD {L2:.2f}, A {A2:,.0f} (CW 향류, 경계 {Tc_b:.2f} °C)")
    add_hx("E-301C", "유출물 냉각·응축(냉각수)", A, max(v["E301_P"], 516.0), v["E301B_Tout"], "Fixed tube", txt)

    # ---- E-302 (T-301 리보일러, MPS) ----
    A, L = area_counter(v["E302_Q"], v["Tsat_MPS"], v["Tsat_MPS"], v["T301_Tbtm"], v["T301_Tbtm"], v["U_reb"])
    add_hx("E-302", "T-301 리보일러(MPS)", A, 1035.0, v["Tsat_MPS"], "Kettle reboiler",
           f"MPS {v['Tsat_MPS']:.2f} − 탑저 {v['T301_Tbtm']:.2f} = ΔT {L:.2f} K, U {v['U_reb']:.0f}")

    # ---- E-303 (T-301 응축기: A 냉각수 / B 냉수). 응축기 출구가 45 °C 이상이면 전량 냉각수 ----
    T45 = 45.0
    if "E-303" in hcurves:
        T, Q = hcurves["E-303"]
        if T[-1] >= T45:
            A1, L1 = area_hcurve(T, Q, cw_i, cw_o, v["U_cond"])
            A2, L2, qcw, qch = 0.0, float("nan"), Q[-1], 0.0
        else:
            Qs = float(np.interp(T45, T[::-1], Q[::-1]))
            m1 = Q < Qs
            T1, Q1 = np.append(T[m1], T45), np.append(Q[m1], Qs)
            T2, Q2 = np.insert(T[~m1], 0, T45), np.insert(Q[~m1], 0, Qs) - Qs
            A1, L1 = area_hcurve(T1, Q1, cw_i, cw_o, v["U_cond"])
            A2, L2 = area_hcurve(T2, Q2, ch_i, ch_o, v["U_cond"])
            qcw, qch = Qs, Q[-1] - Qs
        txtA = f"HCurves 적분 {qcw:.1f} GJ/h, 유효 ΔT {L1:.2f} K (유틸리티 비용도 이 분할 사용)"
        txtB = f"HCurves 적분 {qch:.1f} GJ/h, 유효 ΔT {L2:.2f} K"
        v["E303_Q_CW"], v["E303_Q_chilled"] = float(qcw), float(qch)
    else:
        qcw, qch = v["E303_Q_CW"], v["E303_Q_chilled"]
        T_cw_end = max(T45, v["T301_Tcond"])
        A1, L1 = area_counter(qcw, v["T301_Ttop"], T_cw_end, cw_i, cw_o, v["U_cond"])
        A2, L2 = area_counter(qch, T45, v["T301_Tcond"], ch_i, ch_o, v["U_cond"])
        txtA = f"{v['T301_Ttop']:.2f}→{T_cw_end:.2f} °C / CW {cw_i}→{cw_o}, LMTD {L1:.2f} K (선형 가정 → 면적 과대)"
        txtB = f"45→{v['T301_Tcond']:.2f} °C / 냉수 {ch_i}→{ch_o}, LMTD {L2:.2f} K"
    add_hx("E-303A", f"T-301 응축기 냉각수 구간 {qcw:.1f} GJ/h", A1, 516.0, v["T301_Ttop"], "Fixed tube", txtA + f", U {v['U_cond']:.0f}")
    add_hx("E-303B", f"T-301 응축기 냉수 구간 {qch:.1f} GJ/h", A2, 516.0, T45, "Fixed tube", txtB + f", U {v['U_cond']:.0f}")

    # ---- E-304 / E-305 ----
    A, L = area_counter(v["E304_Q"], v["Tsat_HPS"], v["Tsat_HPS"], v["T302_Tbtm"], v["T302_Tbtm"], v["U_reb"])
    add_hx("E-304", "T-302 리보일러(HPS)", A, 3103.0, v["Tsat_HPS"], "Kettle reboiler",
           f"HPS {v['Tsat_HPS']:.2f} − 탑저 {v['T302_Tbtm']:.2f} = ΔT {L:.2f} K, U {v['U_reb']:.0f}")
    A, L = area_counter(v["E305_Q"], v["T302_Tcond"], v["T302_Tcond"], cw_i, cw_o, v["U_cond"])
    add_hx("E-305", "T-302 응축기(냉각수)", A, 516.0, v["T302_Tcond"], "Fixed tube",
           f"응축 {v['T302_Tcond']:.1f} °C 등온 / CW, LMTD {L:.2f} K, U {v['U_cond']:.0f}")

    # ---- E-306 / E-307 ----
    for tag, Qk, Tk, d in [("E-306", "E306_Q", "E306_Tin", "EB 제품 냉각기"), ("E-307", "E307_Q", "E307_Tin", "DEB 제품 냉각기")]:
        A, L = area_counter(v[Qk], v[Tk], v["cooler_Tout"], cw_i, cw_o, v["U_liq"])
        add_hx(tag, d, A, 516.0, v[Tk], "Fixed tube",
               f"{v[Tk]:.1f}→{v['cooler_Tout']:.0f} °C / CW, LMTD {L:.2f} K, U {v['U_liq']:.0f}")

    # ---- 탑 (shell + trays) ----
    for tag, p in [("T-301", "T301"), ("T-302", "T302")]:
        N = int(round(v[f"{p}_N"]))
        n_theo = N - 2                                     # 응축기·리보일러 제외
        a_avg = math.sqrt(v[f"{p}_alpha_top"] * v[f"{p}_alpha_btm"])
        Eo = oconnell(a_avg, v[f"{p}_muL"])
        n_act = math.ceil(n_theo / Eo - 1e-9)
        H = n_act * v["tray_spacing"] + v["tower_top_space"] + v["tower_btm_space"]
        D = v[f"{p}_D"]
        Tdes_basis = v[f"{p}_Tbtm"]
        th = vessel_thickness(D, H, v[f"{p}_P"], Tdes_basis, v["material"], True, v["weld_eff"], v["corr_allow_in"])
        eq.append(dict(tag=tag, desc="증류탑 shell", equipment="Vessel/Tower", eqptype="Vertical vessel",
                       material=v["material"], diameter_m=D, height_m=H, vol_cum=math.pi / 4 * D ** 2 * H,
                       P_bar=v[f"{p}_P"] / 100.0, T_K=Tdes_basis + 273.15, thickness_m=th["t_m"]))
        eq.append(dict(tag=f"{tag} trays", desc=f"sieve tray {n_act}장", equipment="Trays", eqptype="Sieve",
                       material=v["material"], diameter_m=D, area_sqm=math.pi / 4 * D ** 2, num=n_act,
                       P_bar=v[f"{p}_P"] / 100.0, T_K=Tdes_basis + 273.15))
        notes.append(dict(tag=tag, 항목="증류탑", 크기=f"D {D:.2f} m × H {H:.2f} m, 실제 트레이 {n_act}장",
                          근거=(f"이론 트레이 {n_theo}(= N {N} − 2), α 기하평균 {a_avg:.3f}, μ {v[f'{p}_muL']:.3f} cP → "
                              f"O'Connell E_o {Eo:.3f}; H = {n_act}×{v['tray_spacing']} + {v['tower_top_space']} + {v['tower_btm_space']} m; "
                              f"t {th['t_in']:.4f} in (설계 {th['Pd_psig']:.1f} psig, 풍하중 {th['tw_in']:.4f} in)")))

    # ---- 드럼 (액 체류 5 min, 반 충전, L/D 3) ----
    def drum(tag, desc, m_kgph, rho, P_kPa, T_C, horizontal=True):
        Vl = m_kgph / rho * v["drum_holdup_min"] / 60.0
        V = Vl / v["drum_fill"]
        D = (4 * V / (math.pi * v["drum_LD"])) ** (1 / 3)
        L = v["drum_LD"] * D
        th = vessel_thickness(D, L, P_kPa, T_C, v["material"], not horizontal, v["weld_eff"], v["corr_allow_in"])
        eq.append(dict(tag=tag, desc=desc, equipment="Vessel/Tower",
                       eqptype="Horizontal vessel" if horizontal else "Vertical vessel",
                       material=v["material"], diameter_m=D, height_m=L, vol_cum=V, P_bar=P_kPa / 100.0,
                       T_K=T_C + 273.15, thickness_m=th["t_m"]))
        notes.append(dict(tag=tag, 항목=desc, 크기=f"V {V:,.1f} m³ (D {D:.2f} × L {L:.2f} m)",
                          근거=f"액 {m_kgph:,.0f} kg/h ÷ {rho:.0f} kg/m³ × {v['drum_holdup_min']:.0f} min ÷ {v['drum_fill']}; t {th['t_in']:.4f} in"))

    drum("V-301", "기액 분리 드럼", v["S8_kgph"], v["S8_rho"], v["V301_P"], v["V301_T"])   # 11/24: S7(연료가스) 조건 → V-301 입구 조건
    S9_m = v["S9_kgph"]
    # 11/24: T-301·T-302 환류 드럼(옛 코드 V-302·V-303)과 환류·이송 펌프(P-302~P-304)는 Aspen 블록이 아니라(RadFrac 내부) 삭제.
    #        장치 목록 = Aspen 블록과 1:1. Aspen의 V-302는 I1부터 벤트 트림 Flash2(비용 목록 E-308 + V-305)

    # ---- 펌프 ----
    def pump(tag, desc, m_kgph, rho, Pin_kPa, Pout_kPa, T_C, kW=None):
        Qm3h = m_kgph / rho
        dP = (Pout_kPa - Pin_kPa) * 1e3
        hyd = Qm3h / 3600.0 * dP / 1e3
        power = kW if kW is not None else hyd / v["pump_eff"]
        head = dP / (rho * G)
        eq.append(dict(tag=tag, desc=desc, equipment="Pumps", eqptype="Centrifugal", material=v["material"],
                       power_kW=power, volflow_cumph=Qm3h, pumphead_m=head, P_in_bar=Pin_kPa / 100.0,
                       P_bar=Pout_kPa / 100.0, T_K=T_C + 273.15, driver="Electric-totally enclosed",
                       n_units=1 + int(round(v["pump_spares"]))))
        notes.append(dict(tag=tag, 항목=desc, 크기=f"{power:,.1f} kW, {Qm3h:,.0f} m³/h, head {head:,.0f} m",
                          근거=("Aspen 동력" if kW is not None else f"수력 {hyd:,.1f} kW ÷ η {v['pump_eff']}") +
                          f", 예비 {int(round(v['pump_spares']))}대 포함 비용"))
        return power

    pw = {}
    pw["P-301"] = pump("P-301", "벤젠 재순환 펌프", S9_m, v["S9_rho"], v["P301_Pin"], v["P301_Pout"], v["T301_Tcond"], kW=v["P301_kW"])

    # ---- 추가 장치(개선안: 트림 냉각기·드럼 등) ----
    extra_util = []
    for x in (extra or []):
        tag, kind = x["tag"], x["종류"]
        if kind == "HX":
            util = x.get("유틸리티") or "없음"
            Th_i, Th_o, Tc_i, Tc_o = x.get("Th_in"), x.get("Th_out"), x.get("Tc_in"), x.get("Tc_out")
            if util == "CW":
                Tc_i, Tc_o = (Tc_i if Tc_i is not None else cw_i), (Tc_o if Tc_o is not None else cw_o)
            elif util == "냉수":
                Tc_i, Tc_o = (Tc_i if Tc_i is not None else ch_i), (Tc_o if Tc_o is not None else ch_o)
            elif util in ("MPS사용", "HPS사용", "LPS사용"):
                ts = v["Tsat_" + util[:3]]
                Th_i, Th_o = (Th_i if Th_i is not None else ts), (Th_o if Th_o is not None else ts)
            elif util in ("MPS생산", "LPS생산"):
                ts = v["Tsat_" + util[:3]]
                Tc_i, Tc_o = (Tc_i if Tc_i is not None else ts), (Tc_o if Tc_o is not None else ts)
            A, L = area_counter(x["Q_GJph"], Th_i, Th_o, Tc_i, Tc_o, x["U"])
            add_hx(tag, x.get("설명", ""), A, x.get("P_kPa") or 516.0, max(Th_i, Tc_o), x.get("eqptype") or "Fixed tube",
                   f"[추가] {Th_i}→{Th_o} / {Tc_i}→{Tc_o} °C, LMTD {L:.2f} K, U {x['U']}")
            extra_util.append((tag, util, abs(x["Q_GJph"])))
        elif kind in ("드럼", "수직드럼"):
            drum(tag, x.get("설명", ""), x["액유량_kgph"], x["밀도"], x.get("P_kPa") or 101.325, x.get("T_C") or 25.0,
                 horizontal=(kind == "드럼"))
        elif kind == "용기":
            D, H = x["D_m"], x["H_m"]
            th = vessel_thickness(D, H, x.get("P_kPa") or 101.325, x.get("T_C") or 25.0, v["material"], True,
                                  v["weld_eff"], v["corr_allow_in"])
            eq.append(dict(tag=tag, desc=x.get("설명", ""), equipment="Vessel/Tower", eqptype="Vertical vessel",
                           material=v["material"], diameter_m=D, height_m=H, vol_cum=math.pi / 4 * D ** 2 * H,
                           P_bar=(x.get("P_kPa") or 101.325) / 100.0, T_K=(x.get("T_C") or 25.0) + 273.15, thickness_m=th["t_m"]))
            notes.append(dict(tag=tag, 항목=x.get("설명", ""), 크기=f"D {D} × H {H} m", 근거="[추가] 직접 입력"))
        else:
            raise ValueError(f"추가장치 종류는 HX/드럼/수직드럼/용기: {tag} {kind}")

    # ---- 제외 장치 ----
    ex = [t.strip() for t in str(v.get("exclude_tags") or "").split(",") if t.strip()]
    if ex:
        names = {e["tag"] for e in eq}
        bad = [t for t in ex if t not in names and t + " trays" not in names]
        if bad:
            raise KeyError(f"exclude_tags에 없는 장치: {bad}")
        eq = [e for e in eq if e["tag"] not in ex and e["tag"].replace(" trays", "") not in ex]
        notes.append(dict(tag=",".join(ex), 항목="제외", 크기="-", 근거="exclude_tags로 비용에서 제외"))
    return eq, pd.DataFrame(notes), pw, extra_util


def design_checks(v):
    """V5 성격의 자동 점검(결과 파일 '점검' 시트)"""
    c = []

    def add(name, ok, detail):
        c.append(dict(점검=name, 결과="통과" if ok else "확인 필요", 내용=detail))

    tot = v["E303_Q_CW"] + v["E303_Q_chilled"]
    add("E-303 냉각수+냉수 = 응축기 duty", abs(tot - v["E303_Q"]) <= 0.005 * v["E303_Q"],
        f"{v['E303_Q_CW']:.2f} + {v['E303_Q_chilled']:.2f} = {tot:.2f} vs {v['E303_Q']:.2f} GJ/h")
    add("E-301C 기상 구간 < 전체", 0 <= v["E301C_Qgas"] < v["E301C_Q"], f"{v['E301C_Qgas']:.2f} / {v['E301C_Q']:.2f} GJ/h")
    add("E-302: 탑저 + 15 °C ≤ MPS Tsat", v["T301_Tbtm"] + 15 <= v["Tsat_MPS"], f"{v['T301_Tbtm']:.2f} + 15 vs {v['Tsat_MPS']:.2f} °C")
    add("E-304: 탑저 + 15 °C ≤ HPS Tsat", v["T302_Tbtm"] + 15 <= v["Tsat_HPS"], f"{v['T302_Tbtm']:.2f} + 15 vs {v['Tsat_HPS']:.2f} °C")
    add("E-301A 최소 접근 온도 ≥ 17 °C(설계 17.5)", v["E301A_Tout"] - v["Tsat_MPS"] >= 17.0, f"{v['E301A_Tout'] - v['Tsat_MPS']:.2f} K")
    add("E-301B 최소 접근 온도 ≥ 17 °C", v["E301B_Tout"] - v["Tsat_LPS"] >= 17.0, f"{v['E301B_Tout'] - v['Tsat_LPS']:.2f} K")
    add("냉각수 복귀 ≤ 공급 + 15 °C", v["CW_Tout"] - v["CW_Tin"] <= 15.0 + 1e-9, f"{v['CW_Tin']} → {v['CW_Tout']} °C")
    add("냉수 복귀 ≤ 공급 + 15 °C", v["chilled_Tout"] - v["chilled_Tin"] <= 15.0 + 1e-9, f"{v['chilled_Tin']} → {v['chilled_Tout']} °C")
    Vr = math.pi / 4 * v["R301_D"] ** 2 * v["R301_L"]
    add("R-301 형상 L/D", True, f"L/D = {v['R301_L'] / v['R301_D']:.2f}, V = {Vr:,.1f} m³ (참고)")
    add("R-301 설계 온도 vs 탄소강", v["R301_Tmax"] + 27.8 <= 425 or v["R301_material"] != "Carbon steel",
        f"설계 {v['R301_Tmax'] + 27.8:.0f} °C, 재질 {v['R301_material']} (탄소강은 약 425 °C 이상 크리프 → Cr-Mo 권장)")
    for p in ["T301", "T302"]:
        add(f"{p[0]}-{p[1:]} 지름이 상관식 범위 안", v[f"{p}_D"] <= 4.0, f"D = {v[f'{p}_D']:.2f} m (Turton 트레이 면적 상한 12.3 m² ≈ D 3.96 m)")
    return pd.DataFrame(c)


# =====================================================================================
# 5. ECO-ANA 장치비
# =====================================================================================
TYPE_FALLBACK = {   # 상관식에 해당 형식이 없을 때 대체(결과 표에 실제 사용 형식 기록)
    "Fixed tube": ["Fixed tube", "U-tube (shell and tube)", "Floating head"],
    "Kettle reboiler": ["Kettle reboiler", "Floating head", "Fixed tube"],
}


def _call(model, e, eqptype):
    kw = dict(model=model, equipment=e["equipment"], material=e.get("material"), eqptype=eqptype,
              T_K=e.get("T_K", 0), P_bar=e.get("P_bar", 0))
    for k in ["vol_cum", "area_sqm", "height_m", "diameter_m", "thickness_m", "volflow_cumph",
              "power_kW", "num", "pumphead_m"]:
        if k in e:
            kw[k] = e[k]
    if e["equipment"] == "Pumps":
        kw["driver"] = e.get("driver")
        if model == "Guthrie":                 # Guthrie: 흡입 P_bar, 토출 Pout_bar
            kw["P_bar"], kw["Pout_bar"] = e["P_in_bar"], e["P_bar"]
        else:                                  # Turton·Peters 등: 토출 압력 기준(11/12 결정)
            kw["Pout_bar"] = e["P_bar"]
    buf = io.StringIO()
    with warnings.catch_warnings(record=True) as w, contextlib.redirect_stdout(buf):
        warnings.simplefilter("always")
        cost, basis = eqpcomo(**kw)
    msgs = [str(x.message) for x in w] + [s for s in buf.getvalue().splitlines() if s.strip()]
    return cost, basis, msgs


def cost_equipment(eq_list, CEPCI):
    rows, warn_rows = [], []
    for e in eq_list:
        row = OrderedDict(tag=e["tag"], 설명=e["desc"], 장치=e["equipment"])
        for m in MODELS:
            types = TYPE_FALLBACK.get(e["eqptype"], [e["eqptype"]])
            used, cost, msgs = None, None, []
            for t in types:
                c, basis, ms = _call(m, e, t)
                if c is not None:
                    used, cost, msgs = t, float(c), ms
                    break
                msgs += ms
            n = e.get("n_units", 1)
            if cost is not None:
                cost_now = cost * n * CEPCI / CE_basis_dict[m][0]
                row[m] = cost_now
                if used != e["eqptype"]:
                    warn_rows.append(dict(tag=e["tag"], 모델=m, 종류="형식 대체", 내용=f"{e['eqptype']} 없음 → {used} 사용"))
            else:
                row[m] = np.nan
            for s in msgs:
                kind = ("병렬" if "parallel" in s else "외삽" if "extrapolat" in s else
                        "하한 평가" if "lower limit" in s else "오류/미지원" if s.startswith("Error") else "기타")
                if cost is not None and kind == "오류/미지원":
                    continue
                warn_rows.append(dict(tag=e["tag"], 모델=m, 종류=kind, 내용=s[:400]))
        vals = np.array([row[m] for m in MODELS], float)
        ok = vals[~np.isnan(vals)]
        row["n_models"] = len(ok)
        row["min"] = ok.min() if len(ok) else np.nan
        row["median"] = float(np.median(ok)) if len(ok) else np.nan
        row["mean"] = ok.mean() if len(ok) else np.nan
        row["max"] = ok.max() if len(ok) else np.nan
        row["max/min"] = row["max"] / row["min"] if len(ok) and row["min"] > 0 else np.nan
        rows.append(row)
    return pd.DataFrame(rows), pd.DataFrame(warn_rows, columns=["tag", "모델", "종류", "내용"])


# =====================================================================================
# 6. FCI
# =====================================================================================
def fci_all(tpec):
    out = {}
    for m in ["Peters and Timmerhaus", "Lang", "Smith"]:
        out[m] = capconv(model=m, phase_processing="Fluid", cap_in="Equipment cost", cap_out="Fixed capital investment",
                         base_cost=tpec)
    return out


# =====================================================================================
# 7. 매출·원료·유틸리티 ($/h)  — Task B Utility_Dashboard와 같은 식
# =====================================================================================
def operating_items(v, pw, extra_util=()):
    b = v["steam_basis"].upper()
    if b not in ("TASKB", "IAPWS"):
        raise ValueError("steam_basis는 TaskB 또는 IAPWS")
    sfx = "TaskB" if b == "TASKB" else "IAPWS"
    cw_perGJ = v["CW_price"] / (v["water_cp"] * (v["CW_Tout"] - v["CW_Tin"]) / 1000.0)   # $/GJ
    it = OrderedDict()
    it["매출 EB"] = v["S11_kgph"] * v["price_EB"]
    it["매출 DEB"] = v["S12_kgph"] * v["price_DEB"]
    it["원료 벤젠"] = -v["S1_kgph"] * v["price_B"]
    it["원료 에틸렌"] = -v["S2_kgph"] * v["price_E"]
    S7_GJph = v["S7_kgph"] * v["S7_LHV"] / 1e6
    it["H-301 외부 연료"] = -(v["H301_Q"] / v["H301_eta"] - S7_GJph) * v["fuel_cost"]
    mps = v["E301A_Q"] * 1e6 / v[f"hgen_MPS_{sfx}"]
    lps = v["E301B_Q"] * 1e6 / v[f"hgen_LPS_{sfx}"]
    it["E-301A MPS 판매"] = mps * v["MPS_price"] * v["steam_sell_frac"]
    it["E-301B LPS 판매"] = lps * v["LPS_price"] * v["steam_sell_frac"]
    if v["include_BFW_sold_steam"]:
        it["판매 스팀 BFW"] = -(mps + lps) / 1000.0 * v["BFW_price"]
    it["E-301C 냉각수"] = -v["E301C_Q"] * cw_perGJ
    it["E-302 MPS"] = -v["E302_Q"] * 1e6 / v[f"hfg_MPS_{sfx}"] * v["MPS_price"]
    it["E-303A 냉각수"] = -v["E303_Q_CW"] * cw_perGJ
    it["E-303B 냉수"] = -v["E303_Q_chilled"] * v["chilled_price"]
    it["E-304 HPS"] = -v["E304_Q"] * 1e6 / v[f"hfg_HPS_{sfx}"] * v["HPS_price"]
    it["E-305 냉각수"] = -v["E305_Q"] * cw_perGJ
    it["E-306·307 냉각수"] = -(v["E306_Q"] + v["E307_Q"]) * cw_perGJ
    it["P-301 전력"] = -pw["P-301"] * v["elec_price"]
    for tag, util, Q in extra_util:
        if util == "CW":
            it[f"{tag} 냉각수"] = -Q * cw_perGJ
        elif util == "냉수":
            it[f"{tag} 냉수"] = -Q * v["chilled_price"]
        elif util in ("MPS사용", "HPS사용"):
            it[f"{tag} {util[:3]}"] = -Q * 1e6 / v[f"hfg_{util[:3]}_{sfx}"] * v[f"{util[:3]}_price"]
        elif util == "LPS사용":
            it[f"{tag} LPS"] = -Q * 1e6 / v["hfg_LPS_IAPWS"] * v["LPS_price"]
        elif util in ("MPS생산", "LPS생산"):
            it[f"{tag} {util[:3]} 판매"] = Q * 1e6 / v[f"hgen_{util[:3]}_{sfx}"] * v[f"{util[:3]}_price"] * v["steam_sell_frac"]
        elif util == "없음":
            pass
        else:
            raise ValueError(f"유틸리티 종류 오류: {tag} {util}")
    info = dict(S7_GJph=S7_GJph, MPS_tph=mps / 1000, LPS_tph=lps / 1000, CW_perGJ=cw_perGJ)
    return it, info


# =====================================================================================
# 8. 현금흐름·NPV
# =====================================================================================
def npv(rate, cf):
    return sum(c / (1 + rate) ** t for t, c in enumerate(cf))


def irr(cf):
    f = lambda r: npv(r, cf)
    lo, hi = -0.99, 1.0
    if f(lo) * f(hi) > 0:
        return None
    for _ in range(200):
        mid = (lo + hi) / 2
        if f(lo) * f(mid) <= 0:
            hi = mid
        else:
            lo = mid
    return (lo + hi) / 2


def economics(v, tpec, fci_dict, cat_cost, items_ph, n_np):
    fm = v["fci_method"]
    FCI = fci_dict[fm]
    land = 0.06 * tpec if fm == "Peters and Timmerhaus" else 0.0     # P&T land 계수: 감가상각 제외, 마지막 해 회수
    WC = v["wc_frac"] * FCI
    H = v["hours"]
    # 운전 인원 (Turton Eq. 8.3, 입자 공정 없음)
    N_OL_pos = math.sqrt(6.29 + 0.23 * n_np)
    N_op = math.ceil(N_OL_pos * v["operators_per_position"] - 1e-9)
    C_OL = N_op * v["operator_salary"]
    gom = sum(items_ph.values()) * H                                         # Task B 정의 GOM ($/yr)
    fixed = OrderedDict()
    fixed["운전 인건비 C_OL"] = C_OL
    fixed["감독·사무"] = v["f_supervision"] * C_OL
    fixed["실험실"] = v["f_lab"] * C_OL
    fixed["유지보수"] = v["f_maint"] * FCI
    fixed["운전 소모품"] = v["f_supplies"] * FCI
    fixed["지방세·보험"] = v["f_taxins"] * FCI
    fixed["공장 간접비"] = v["f_overhead_OL"] * C_OL + v["f_overhead_FCI"] * FCI
    fixed["관리비"] = v["f_admin_OL"] * C_OL + v["f_admin_FCI"] * FCI
    fixed["EB 운임"] = v["freight_EB"] * v["S11_kgph"] * H / 1000.0
    fixed["탄소 비용"] = v["carbon_cost"] * 1e6
    var_cost = -sum(x for k, x in items_ph.items() if not k.startswith("매출")) * H   # 원료 + 순 유틸리티
    revenue = sum(x for k, x in items_ph.items() if k.startswith("매출")) * H
    base_cost = var_cost + sum(fixed.values())
    if v["include_selling_RD"]:
        COM = base_cost / (1 - 0.16)
        fixed["판매·유통 11 % + R&D 5 % (COM 비례)"] = COM - base_cost
    opex = var_cost + sum(fixed.values())        # 촉매 교체는 해당 연도에만
    life = int(round(v["life"]))
    dep_years = int(round(v["dep_years"]))
    dep_base = FCI - land
    rows = []
    cf = []
    for t in range(0, life + 1):
        r = OrderedDict(year=t)
        if t == 0:
            inv = FCI + WC + cat_cost
            r.update(투자=-inv, 매출=0, OPEX=0, 촉매교체=0, 감가상각=0, 과세소득=0, 세금=0)
            r["현금흐름"] = -inv
        else:
            cat_rep = cat_cost if (v["cat_life"] > 0 and t < life and abs(t / v["cat_life"] - round(t / v["cat_life"])) < 1e-9) else 0.0
            if str(v.get("dep_method", "SL")).upper() == "MACRS7":
                M7 = [0.1429, 0.2449, 0.1749, 0.1249, 0.0893, 0.0892, 0.0893, 0.0446]
                dep = dep_base * M7[t - 1] if t <= len(M7) else 0.0
            else:
                dep = dep_base / dep_years if t <= dep_years else 0.0
            ebitda = revenue - opex - cat_rep
            taxable = ebitda - dep
            tax = v["tax"] * taxable if (taxable > 0 or v["negative_tax_credit"]) else 0.0
            c = ebitda - tax
            rec = WC + land if t == life else 0.0
            r.update(투자=rec, 매출=revenue, OPEX=-opex, 촉매교체=-cat_rep, 감가상각=-dep, 과세소득=taxable, 세금=-tax)
            r["현금흐름"] = c + rec
        cf.append(r["현금흐름"])
        rows.append(r)
    df = pd.DataFrame(rows)
    df["할인 현금흐름"] = [c / (1 + v["i_rate"]) ** t for t, c in enumerate(cf)]
    df["누적 현금흐름"] = np.cumsum(cf)
    df["누적 할인 현금흐름"] = np.cumsum(df["할인 현금흐름"])
    NPV = npv(v["i_rate"], cf)
    IRR = irr(cf)
    pb = None
    cum = df["누적 현금흐름"].to_numpy()
    for t in range(1, len(cum)):
        if cum[t - 1] < 0 <= cum[t]:
            pb = (t - 1) + (-cum[t - 1]) / (cum[t] - cum[t - 1])
            break
    TCI = FCI + WC + cat_cost
    # 순이익 = 매출 − OPEX − 촉매교체 − 감가상각 − 세금 (rows에는 비용이 음수로 저장됨)
    net_profit_avg = float(np.mean([r["매출"] + r["OPEX"] + r["촉매교체"] + r["감가상각"] + r["세금"] for r in rows[1:]]))
    ROI = net_profit_avg / TCI
    # 보조 지표: 할인 회수기간, 수익성 지수(PI), 연간화 총비용(TAC)
    dpb = None
    dc = df["누적 할인 현금흐름"].to_numpy()
    for t in range(1, len(dc)):
        if dc[t - 1] < 0 <= dc[t]:
            dpb = (t - 1) + (-dc[t - 1]) / (dc[t] - dc[t - 1])
            break
    i = v["i_rate"]
    pv_future = float(df["할인 현금흐름"].iloc[1:].sum())
    PI = pv_future / (-cf[0]) if cf[0] < 0 else None
    CRF = i * (1 + i) ** life / ((1 + i) ** life - 1)
    TAC = CRF * FCI + opex
    summ = OrderedDict(FCI=FCI, 토지=land, 운전자본=WC, 촉매초기=cat_cost, TCI=TCI, 매출=revenue, 변동비=var_cost,
                       고정비=sum(fixed.values()), OPEX=opex, GOM_TaskB정의=gom, 운전원수=N_op, N_np=n_np,
                       NPV=NPV, IRR=IRR, 회수기간=pb, 할인회수기간=dpb, ROI=ROI, PI=PI, CRF=CRF, TAC=TAC)
    return summ, fixed, df


def sensitivity(v, tpec_by, fci_fn, cat_cost, items_ph, n_np):
    rows = []
    for tb in ["min", "median", "max"]:
        for fm in ["Peters and Timmerhaus", "Lang", "Smith"]:
            vv = dict(v)
            vv["fci_method"] = fm
            s, _, _ = economics(vv, tpec_by[tb], fci_fn(tpec_by[tb]), cat_cost, items_ph, n_np)
            rows.append(dict(구분="TPEC×FCI", TPEC기준=tb, FCI방법=fm, 할인율=v["i_rate"], 수명=v["life"],
                             TPEC=tpec_by[tb], FCI=s["FCI"], NPV=s["NPV"], IRR=s["IRR"]))
    for i in [0.06, 0.08, 0.10, 0.12, 0.15]:
        for life in [20, 30, 40]:
            vv = dict(v)
            vv["i_rate"], vv["life"] = i, life
            tb = v["tpec_basis"]
            s, _, _ = economics(vv, tpec_by[tb], fci_fn(tpec_by[tb]), cat_cost, items_ph, n_np)
            rows.append(dict(구분="할인율×수명", TPEC기준=tb, FCI방법=v["fci_method"], 할인율=i, 수명=life,
                             TPEC=tpec_by[tb], FCI=s["FCI"], NPV=s["NPV"], IRR=s["IRR"]))
    return pd.DataFrame(rows)


# =====================================================================================
# 9. 실행
# =====================================================================================
def run(input_path=None, out_path="TaskC_결과.xlsx", case_name="F1"):
    v, meta, hc, extra = load_inputs(input_path)
    eq, sizing, pw, extra_util = size_plant(v, hc, extra)
    if "E-303" in hc:       # HCurves로 다시 나눈 냉각수/냉수 열량을 입력 표에도 반영(비용 계산에 실제로 쓴 값)
        for k in ("E303_Q_CW", "E303_Q_chilled"):
            meta.loc[meta["키"] == k, "값"] = v[k]
            meta.loc[meta["키"] == k, "상태"] = "확정(새 값)"
            meta.loc[meta["키"] == k, "출처"] = "T-301 Condenser HCurves 45 °C 보간(eb_tea 계산)"
    costs, warns = cost_equipment(eq, v["CEPCI"])
    tpec_by = {k: float(costs[k].sum()) for k in ["min", "median", "mean", "max"]}
    model_tot = {}
    for m in MODELS:                       # 해당 모델이 없는 장치는 장치별 중앙값으로 채운 합(참고용)
        model_tot[m] = float(costs[m].fillna(costs["median"]).sum())
    tpec = tpec_by[v["tpec_basis"]]
    fci_d = fci_all(tpec)
    Vr = math.pi / 4 * v["R301_D"] ** 2 * v["R301_L"]
    cat_mass = Vr * v["cat_fill_frac"] * v["cat_rho_bulk"]
    cat_cost = cat_mass * v["cat_price"]
    items, info = operating_items(v, pw, extra_util)
    # Turton N_np: 압축기·탑·반응기·가열로·열교환기(펌프·드럼 제외)
    n_np = sum(1 for e in eq if e["equipment"] in ("Heat exchanger (shell and tube)", "Furnace")
               or e["tag"] in ("R-301", "T-301", "T-302"))
    summ, fixed, cfdf = economics(v, tpec, fci_d, cat_cost, items, n_np)
    sens = sensitivity(v, tpec_by, fci_all, cat_cost, items, n_np)
    chk = design_checks(v)

    # ---- 확인 필요 목록 ----
    todo = meta[meta["상태"].isin(["추정", "임시", "팀결정", "가정"])].copy()
    cnt = meta["상태"].value_counts().to_dict()

    # ---- 요약 ----
    S = []
    S.append(("케이스", case_name, ""))
    S.append(("CEPCI", v["CEPCI"], "상태: " + meta.set_index("키").loc["CEPCI", "상태"]))
    S.append(("TPEC 기준", v["tpec_basis"], "장치별 6개 상관식 값의 " + v["tpec_basis"]))
    for k in ["min", "median", "max"]:
        S.append((f"TPEC ({k} 합)", tpec_by[k] / 1e6, "M$"))
    for m in MODELS:
        S.append((f"모델별 TPEC: {m}", model_tot[m] / 1e6, "M$ (없는 장치는 중앙값)"))
    for m, x in fci_d.items():
        S.append((f"FCI ({m})", x / 1e6, "M$" + (" ← 기준" if m == v["fci_method"] else "")))
    S.append(("촉매 초기 충전", cat_cost / 1e6, f"M$ ({cat_mass/1e3:,.1f} t × {v['cat_price']} $/kg)"))
    S.append(("TCI", summ["TCI"] / 1e6, "M$ = FCI + 운전자본 + 촉매"))
    S.append(("매출", summ["매출"] / 1e6, "M$/yr"))
    S.append(("GOM (Task B 정의)", summ["GOM_TaskB정의"] / 1e6, "M$/yr = 매출 − 원료 − 유틸리티"))
    S.append(("고정 운영비", summ["고정비"] / 1e6, f"M$/yr (운전원 {summ['운전원수']}명, N_np {n_np})"))
    S.append(("OPEX (원료+유틸리티+고정비)", summ["OPEX"] / 1e6, "M$/yr (촉매 교체 별도)"))
    S.append((f"NPV (i = {v['i_rate']:.0%}, {int(v['life'])}년)", summ["NPV"] / 1e6, "M$ ← 목적함수"))
    S.append(("IRR", summ["IRR"] if summ["IRR"] is not None else "정의 안 됨(부호 변화 없음)", "보조"))
    S.append(("회수기간", summ["회수기간"] if summ["회수기간"] is not None else "회수 안 됨", "년(비할인) — 보조"))
    S.append(("할인 회수기간", summ["할인회수기간"] if summ["할인회수기간"] is not None else "회수 안 됨", "년(할인율 적용) — 보조"))
    S.append(("ROI", summ["ROI"], "평균 순이익 / TCI — 보조"))
    S.append(("수익성 지수 PI", summ["PI"], "1년차 이후 현금흐름 현재가치 / 0년 투자 (NPV > 0 ⇔ PI > 1) — 보조"))
    S.append(("TAC (연간화 총비용)", summ["TAC"] / 1e6, f"M$/yr = CRF {summ['CRF']:.4f} × FCI + OPEX — 개선안 비교 보조(작을수록 좋음)"))
    S.append(("확인 필요 입력 수(추정·임시·팀결정·가정)", len(todo), "'확인필요' 시트 / 상태별 " + ", ".join(f"{k} {n}" for k, n in cnt.items())))
    S.append(("상관식 경고 수", len(warns), "'경고' 시트"))
    summary = pd.DataFrame(S, columns=["항목", "값", "비고"])

    op = pd.DataFrame([(k, x, x * v["hours"] / 1e6) for k, x in items.items()], columns=["항목", "$/h", "M$/yr"])
    op.loc[len(op)] = ["합계 (= GOM)", op["$/h"].sum(), op["M$/yr"].sum()]
    fx = pd.DataFrame([(k, x / 1e6) for k, x in fixed.items()], columns=["항목", "M$/yr"])
    fx.loc[len(fx)] = ["합계", fx["M$/yr"].sum()]
    fci_tab = pd.DataFrame([(m, tpec / 1e6, x / tpec, x / 1e6) for m, x in fci_d.items()],
                           columns=["방법", "TPEC (M$)", "FCI/TPEC", "FCI (M$)"])
    eqdf = pd.DataFrame([{k: e.get(k) for k in ["tag", "desc", "equipment", "eqptype", "material", "area_sqm",
                                                "diameter_m", "height_m", "vol_cum", "thickness_m", "num", "power_kW",
                                                "volflow_cumph", "pumphead_m", "P_bar", "T_K", "n_units"]} for e in eq])
    costs_k = costs.copy()
    for c in MODELS + ["min", "median", "mean", "max"]:
        costs_k[c] = costs_k[c] / 1e3
    with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
        summary.to_excel(xw, "요약", index=False)
        costs_k.to_excel(xw, "장치비(k$)", index=False)
        sizing.to_excel(xw, "sizing 근거", index=False)
        eqdf.to_excel(xw, "ECO-ANA 입력", index=False)
        fci_tab.to_excel(xw, "FCI", index=False)
        op.to_excel(xw, "매출·원료·유틸리티", index=False)
        fx.to_excel(xw, "고정 운영비", index=False)
        cfdf.to_excel(xw, "현금흐름", index=False)
        sens.to_excel(xw, "민감도", index=False)
        chk.to_excel(xw, "점검", index=False)
        warns.to_excel(xw, "경고", index=False)
        todo.to_excel(xw, "확인필요", index=False)
        meta.to_excel(xw, "입력값 전체", index=False)
        for ws in xw.sheets.values():
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(60, max(10, max(len(str(c.value or "")) for c in col[:40]) + 2))
    return dict(v=v, checks=chk, summary=summary, costs=costs, warns=warns, sizing=sizing, items=op, fixed=fx, cf=cfdf,
                tpec_by=tpec_by, fci=fci_d, econ=summ, todo=todo, eq=eq, pw=pw, info=info, sens=sens)


if __name__ == "__main__":
    a = sys.argv[1:]
    if a[:1] == ["--template"]:
        print("양식 생성:", write_template(a[1] if len(a) > 1 else "TaskC_입력_F1.xlsx"))
    elif a[:1] == ["--defaults"]:
        r = run(None, a[1] if len(a) > 1 else "TaskC_결과_기본값.xlsx")
        print(r["summary"].to_string(index=False))
    elif len(a) >= 1:
        r = run(a[0], a[1] if len(a) > 1 else "TaskC_결과.xlsx", a[2] if len(a) > 2 else "F1")
        print(r["summary"].to_string(index=False))
    else:
        print(__doc__)
