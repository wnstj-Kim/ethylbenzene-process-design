# -*- coding: utf-8 -*-
"""
I4(반응기 전환율) 5점 상세 NPV 일괄 계산 — bkp_to_input.py → eb_tea.py (11/25)

사용법 (eb_tea.py, bkp_to_input.py, .bkp 파일들과 같은 폴더에서)
    python run_I4_sweep.py            # 현재 폴더
    python run_I4_sweep.py D:\\TaskC   # .bkp가 있는 폴더

찾는 파일 (이름에 아래 글자가 들어 있으면 됨)
    I3 기준     : 'I3' 와 'E-301'          → 전환율 목표 0.001
    I4 점       : 'I4' 와 'conv<숫자>'      → 예) Task C_F1_I4(conv0.013)_1125.bkp

결과
    - 점마다 TaskC_입력_I4_conv<x>.xlsx, TaskC_결과_I4_conv<x>.xlsx (eb_tea 결과 13시트)
    - TaskC_I4_전환율스캔_요약.xlsx : 점별 L, GOM, TPEC, R-301·H-301 장치비, 촉매, FCI, NPV, ΔNPV(I3 대비), IRR, TAC
    - TaskC_I4_전환율스캔.png      : 미반응 분율 vs NPV / GOM / 연간화 CAPEX
    - 점마다 .bkp 안의 DS-CONV 목표와 파일 이름의 목표가 같은지 확인(11/25 파일 이름 어긋남 사고 방지)
"""
import glob
import os
import re
import sys

import pandas as pd

import bkp_to_input as B
import eb_tea as T


def ds_target(path):
    txt = re.sub(r"\s+", " ", open(path, encoding="latin-1").read())
    m = re.search(r'SPEC EXPR1 = "E5/E4" EXPR2 = "([^"]+)"', txt)
    return float(m.group(1)) if m else None


def find_cases(folder):
    cases = []
    for p in glob.glob(os.path.join(folder, "*.bkp")):
        n = os.path.basename(p)
        m = re.search(r"conv\s*([0-9]*\.?[0-9]+)", n)
        if "I4" in n and m:
            cases.append((float(m.group(1)), p))
        elif "I3" in n and "E-301" in n:
            cases.append((0.001, p))
    cases.sort()
    if not cases:
        raise SystemExit(f"{folder}에서 I3/I4 .bkp를 찾지 못했습니다.")
    return cases


def main(folder="."):
    os.chdir(folder)
    cases = find_cases(".")
    tmpl = "TaskC_입력양식_I4.xlsx"
    T.write_template(tmpl)
    rows = []
    for target, path in cases:
        inside = ds_target(path)
        if inside is None or abs(inside - target) > 1e-9:
            raise SystemExit(f"[중단] {os.path.basename(path)}: 파일 이름 목표 {target} ≠ 파일 안 DS-CONV 목표 {inside}. "
                             f"Aspen에서 목표 확인 → Run → 저장 후 다시 실행하세요.")
        tag = f"conv{target:g}"
        inp, out = f"TaskC_입력_I4_{tag}.xlsx", f"TaskC_결과_I4_{tag}.xlsx"
        rec, hc, c, ex = B.extract(path)
        B.fill_template(tmpl, inp, rec, hc, os.path.basename(path), ex)
        r = T.run(inp, out, f"I4 {tag}")
        e, v, costs = r["econ"], r["v"], r["costs"].set_index("tag")
        rows.append({
            "목표 E5/E4": target, "전환율": 1 - target, "파일": os.path.basename(path),
            "R-301 L (m)": v["R301_L"], "R-301 V (m3)": 3.141592653589793 / 4 * v["R301_D"] ** 2 * v["R301_L"],
            "S2 (kg/h)": v["S2_kgph"], "S12 (kg/h)": v["S12_kgph"], "연료가스 (kg/h)": v["S7_kgph"],
            "H-301 (GJ/h)": v["H301_Q"], "E-302 (GJ/h)": v["E302_Q"],
            "GOM (M$/yr)": e["GOM_TaskB정의"] / 1e6,
            "TPEC median (M$)": r["tpec_by"]["median"] / 1e6,
            "R-301 장치비 (M$)": costs.loc["R-301", "median"] / 1e6,
            "H-301 장치비 (M$)": costs.loc["H-301", "median"] / 1e6,
            "촉매 초기 (M$)": e["촉매초기"] / 1e6, "FCI (M$)": e["FCI"] / 1e6,
            "OPEX (M$/yr)": e["OPEX"] / 1e6, "TAC (M$/yr)": e["TAC"] / 1e6,
            "NPV (M$)": e["NPV"] / 1e6, "IRR": e["IRR"],
        })
        print(f"{tag:10s} L {v['R301_L']:7.3f} m  GOM {e['GOM_TaskB정의']/1e6:8.3f}  TPEC {r['tpec_by']['median']/1e6:7.3f}  "
              f"NPV {e['NPV']/1e6:9.2f} M$")
    df = pd.DataFrame(rows).sort_values("목표 E5/E4").reset_index(drop=True)
    base = df.loc[df["목표 E5/E4"] == 0.001]
    if len(base):
        b = base.iloc[0]
        for k in ["GOM (M$/yr)", "TPEC median (M$)", "촉매 초기 (M$)", "FCI (M$)", "NPV (M$)"]:
            df["Δ" + k] = df[k] - b[k]
    best = df.loc[df["NPV (M$)"].idxmax()]
    with pd.ExcelWriter("TaskC_I4_전환율스캔_요약.xlsx", engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="점별", index=False)
        pd.DataFrame({"항목": ["NPV 최대 점", "그 NPV (M$)", "비고"],
                      "값": [f"E5/E4 = {best['목표 E5/E4']:g} (L {best['R-301 L (m)']:.3f} m)", round(best["NPV (M$)"], 2),
                            "같은 eb_tea 가정(CEPCI 797.9, P&T, 10 %, 30년, MACRS7, 21 %)"]}).to_excel(xw, sheet_name="결론", index=False)
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        x = df["목표 E5/E4"] * 100
        fig, ax = plt.subplots(1, 2, figsize=(10, 4))
        ax[0].plot(x, df["NPV (M$)"], "o-")
        ax[0].set_xlabel("Unreacted ethylene E5/E4 (%)")
        ax[0].set_ylabel("NPV (M$)")
        ax[0].set_title("NPV vs ethylene conversion target")
        crf = df["TAC (M$/yr)"] - df["OPEX (M$/yr)"]
        ax[1].plot(x, crf, "s-", label="Annualized CAPEX (CRF x FCI)")
        ax[1].plot(x, df["GOM (M$/yr)"].iloc[0] - df["GOM (M$/yr)"], "^-", label="GOM loss vs I3")
        ax[1].plot(x, df["촉매 초기 (M$)"] * 0.1061, "d--", label="Catalyst (initial x CRF)")
        ax[1].set_xlabel("Unreacted ethylene E5/E4 (%)")
        ax[1].set_ylabel("M$/yr")
        ax[1].legend(fontsize=8)
        ax[1].set_title("Trade-off")
        fig.tight_layout()
        fig.savefig("TaskC_I4_전환율스캔.png", dpi=150)
    except ImportError:
        print("matplotlib 없음 → 그래프 생략")
    print(df[["목표 E5/E4", "R-301 L (m)", "GOM (M$/yr)", "TPEC median (M$)", "NPV (M$)"]].to_string(index=False))
    print(f"\nNPV 최대: E5/E4 = {best['목표 E5/E4']:g}, NPV {best['NPV (M$)']:.2f} M$ → TaskC_I4_전환율스캔_요약.xlsx")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else ".")
