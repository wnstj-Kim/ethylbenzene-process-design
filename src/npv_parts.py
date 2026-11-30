# -*- coding: utf-8 -*-
"""케이스별 NPV를 현금흐름 성분의 현재가치 합으로 나눔(합 = NPV 정확히). 결과 엑셀의 '현금흐름' 시트 사용."""
import pandas as pd
def parts(case, i=0.10):
    cf = pd.read_excel(f"cases/결과_{case}.xlsx", "현금흐름")
    sm = dict(zip(*pd.read_excel(f"cases/결과_{case}.xlsx", "요약")[["항목", "값"]].T.values))
    gom = float(sm["GOM (Task B 정의)"]) * 1e6; fixed = float(sm["고정 운영비"]) * 1e6
    d = (1 + i) ** -cf["year"]
    yr = cf["year"] > 0
    P = {}
    P["GOM"] = float((d[yr] * gom).sum())
    P["고정 운영비"] = float((d[yr] * -fixed).sum())
    P["0년 투자"] = float(cf.loc[0, "투자"])
    P["촉매 교체"] = float((d * cf["촉매교체"]).sum())
    P["세금"] = float((d * cf["세금"]).sum())
    P["30년차 회수"] = float((d[yr] * cf.loc[yr, "투자"]).sum())
    tot = sum(P.values()); npv = float(sm["NPV (i = 10%, 30년)"]) * 1e6
    assert abs(tot - npv) < 1, (case, tot, npv)
    # GOM−고정비 = 매출+OPEX 확인
    assert abs((cf.loc[yr, "매출"] + cf.loc[yr, "OPEX"]).iloc[0] - (gom - fixed)) < 1
    return {k: x / 1e6 for k, x in P.items()}, npv / 1e6
if __name__ == "__main__":
    C = ["F1", "I1", "I2", "I3"]
    R = {c: parts(c) for c in C}
    df = pd.DataFrame({c: R[c][0] for c in C}); df.loc["NPV"] = [R[c][1] for c in C]
    for a, b in [("F1", "I1"), ("I1", "I2"), ("I2", "I3")]: df[f"{b}−{a}"] = df[b] - df[a]
    print(df.round(3).to_string())
    cf = pd.read_excel("cases/결과_I2.xlsx", "현금흐름"); print("I2 taxable>0 all yrs:", (cf["과세소득"][1:] > 0).all(), " I3:", (pd.read_excel("cases/결과_I3.xlsx", "현금흐름")["과세소득"][1:] > 0).all())
