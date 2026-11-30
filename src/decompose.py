# -*- coding: utf-8 -*-
"""ΔNPV 분해(순차 치환, 합 = 실제 ΔNPV 정확히 일치).
   ① GOM(원료·유틸리티) 효과: B의 GOM 항목 + A의 투자(TPEC·촉매)
   ② 투자 효과: B의 TPEC·촉매(FCI → 운전자본·감가상각·FCI 비례 고정비 포함)"""
import sys, math, eb_tea as T
def parts(case):
    v, meta, hc, ex = T.load_inputs(f"cases/입력_{case}.xlsx")
    eq, sizing, pw, eu = T.size_plant(v, hc, ex)
    costs, _ = T.cost_equipment(eq, v["CEPCI"])
    tpec = float(costs[v["tpec_basis"]].sum())
    Vr = math.pi / 4 * v["R301_D"] ** 2 * v["R301_L"]
    cat = Vr * v["cat_fill_frac"] * v["cat_rho_bulk"] * v["cat_price"]
    items, _ = T.operating_items(v, pw, eu)
    n_np = sum(1 for e in eq if e["equipment"] in ("Heat exchanger (shell and tube)", "Furnace") or e["tag"] in ("R-301", "T-301", "T-302"))
    return v, tpec, cat, items, n_np
def npv(v, tpec, cat, items, n_np):
    s, f, d = T.economics(v, tpec, T.fci_all(tpec), cat, items, n_np); return s["NPV"] / 1e6
def decompose(a, b):
    A, B = parts(a), parts(b)
    vA = A[0]
    n0 = npv(vA, A[1], A[2], A[3], A[4])
    n1 = npv(vA, A[1], A[2], B[3], A[4])        # GOM만 B
    n2 = npv(vA, B[1], B[2], B[3], B[4])        # 투자도 B
    n3 = npv(B[0], B[1], B[2], B[3], B[4])
    return dict(A=a, B=b, NPV_A=n0, GOM효과=n1 - n0, 투자효과=n2 - n1, 기타=n3 - n2, NPV_B=n3, 합=n3 - n0)
if __name__ == "__main__":
    for a, b in [("F1", "I1"), ("I1", "I2"), ("I2", "I3"), ("F1", "I3")]:
        r = decompose(a, b); print({k: (round(x, 3) if isinstance(x, float) else x) for k, x in r.items()})
