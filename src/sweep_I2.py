# -*- coding: utf-8 -*-
"""I2 T-301 단수 스캔 재구성: I2(N20, 원료단 11) .bkp 입력 위에 점별 Aspen 기록값(N, R, 리보일러, 지름)만 바꿔 eb_tea로 다시 계산.
   - E-303(부분 응축기) 열량 = 리보일러 − 65.36 GJ/h (탑 에너지수지 Qr − |Qc| 일정, I2 문서 기록)
   - 환류 질량 = R × (I2 환류 질량 / I2 R)   (몰 기준 R, 탑정 조성 동일)
   - E-303 열곡선은 I2 곡선 모양을 열량 비로 늘이고 줄임, α·μ는 I2 값
"""
import shutil, tempfile, os, sys
import pandas as pd
import eb_tea as T

BASE = "cases/입력_I2.xlsx"
R_I2, REFLUX_I2 = 0.2731, None
def point(N, feed, R, Qr, D, tag):
    df = pd.read_excel(BASE, sheet_name=None)
    inp = df["입력"]
    global REFLUX_I2
    base = dict(zip(inp["키"], inp["새 값"]))
    REFLUX_I2 = float(base["T301_reflux_kgph"])
    Qc_I2 = float(base["E303_Q"]); Qr_I2 = float(base["E302_Q"])
    off = Qr_I2 - Qc_I2
    Qc = Qr - off
    new = {"T301_N": N, "E302_Q": Qr, "E303_Q": Qc, "T301_D": D, "T301_reflux_kgph": REFLUX_I2 * R / R_I2}
    for k, v in new.items():
        inp.loc[inp["키"] == k, "새 값"] = v
        inp.loc[inp["키"] == k, "새 값 출처(파일·화면)"] = f"I2 스캔 재구성 {tag}"
    hc = df["HCurves"]
    m = hc["장치"] == "E-303"
    hc.loc[m, "Q_GJph"] = hc.loc[m, "Q_GJph"] * Qc / Qc_I2
    out = f"cases/sweep/입력_{tag}.xlsx"
    os.makedirs("cases/sweep", exist_ok=True)
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        for k, d in df.items():
            d.to_excel(xw, sheet_name=k, index=False)
    r = T.run(out, f"cases/sweep/결과_{tag}.xlsx", tag)
    e = r["econ"]
    return dict(점=tag, N=N, 원료단=feed, R=R, E302=Qr, E303=Qc, D=D,
                트레이=[x for x in r["eq"] if x["tag"] == "T-301 trays"][0]["num"],
                H=[x for x in r["eq"] if x["tag"] == "T-301"][0]["height_m"],
                GOM=sum(r["items"].loc[r["items"]["항목"] == "합계 (= GOM)", "M$/yr"]),
                TPEC=r["tpec_by"]["median"] / 1e6, FCI=e["FCI"] / 1e6, OPEX=e["OPEX"] / 1e6,
                NPV=e["NPV"] / 1e6, IRR=e["IRR"], TAC=e["TAC"] / 1e6)

if __name__ == "__main__":
    pts = [(11, 4, None, None, None, "N11(I1)"),
           (15, 5, 0.568, 417.80, 10.14, "N15_f5"), (20, 7, 0.350, 367.72, 9.46, "N20_f7"),
           (25, 9, 0.291, 354.23, 9.28, "N25_f9"), (30, 11, 0.266, 348.41, 9.19, "N30_f11"),
           (40, 14, 0.248, 344.36, 9.16, "N40_f14"),
           (20, 11, 0.2731, 350.0420, 9.216018, "N20_f11_check"), (25, 15, 0.2462, 343.86, 9.13, "N25_f15")]
    rows = [point(N, f, R, Q, D, t) for N, f, R, Q, D, t in pts if R is not None]
    out = pd.DataFrame(rows)
    out.to_csv("cases/sweep/I2_스캔.csv", index=False, encoding="utf-8-sig")
    pd.set_option("display.width", 250)
    print(out.round(4).to_string(index=False))
