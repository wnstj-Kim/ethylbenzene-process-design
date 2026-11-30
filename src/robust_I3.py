# -*- coding: utf-8 -*-
"""I3 vs I2 견고성: 같은 가정 변경을 두 케이스 입력에 넣고 eb_tea 재실행 → cases/robust_I3.csv"""
import pandas as pd, eb_tea as T
VAR = [("U_gas", 100.0, "기상 U 100"), ("U_gas", 284.0, "기상 U 284 (문헌 범위 상한)"), ("U_cond_E301C", 1136.0, "응축 U 1,136 (문헌 범위 상한)"),
       ("include_BFW_sold_steam", True, "판매 스팀 보일러 급수(BFW) 비용 포함"), ("steam_basis", "IAPWS", "스팀 엔탈피 IAPWS 증기표")]
rows = []
for key, val, lab in VAR:
    r = {"가정": lab}
    for c in ["I2", "I3"]:
        df = pd.read_excel(f"cases/입력_{c}.xlsx", sheet_name=None)
        inp = df["입력"]; inp["새 값"] = inp["새 값"].astype(object)
        inp.loc[inp["키"] == key, "새 값"] = val
        p = f"/tmp/rob_{c}.xlsx"
        with pd.ExcelWriter(p, engine="openpyxl") as xw:
            for k, d in df.items(): d.to_excel(xw, sheet_name=k, index=False)
        r[c] = T.run(p, f"/tmp/robres_{c}.xlsx", c)["econ"]["NPV"] / 1e6
    rows.append(r)
d = pd.DataFrame(rows); d["ΔNPV"] = d.I3 - d.I2
d.to_csv("cases/robust_I3.csv", index=False, encoding="utf-8-sig"); print(d.round(3).to_string(index=False))
