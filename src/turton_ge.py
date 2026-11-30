# -*- coding: utf-8 -*-
"""
Task C — Turton 일반비(COM 비례 항목) 반영 재계산
  기존 '경제성 지표 정리' 엑셀 5번 시트의 케이스별 값(FCI·토지·운전자본·촉매·매출·원료·유틸리티·고정비)을 읽고
  eb_tea.py economics()와 같은 현금흐름(30년, 10 %, MACRS 7년, 세율 21 %, 적자 해 세금 0)으로 NPV를 다시 계산한다.
  일반비 비율 f: COM = (원료 + 순 유틸리티 + 고정비) / (1 − f)  (Turton Table 8.2: 로열티 0.03 + 판매·유통 0.11 + R&D 0.05 = 0.19)

  사용: python turton_ge.py "Task C 경제성 지표 정리 (GOM·CAPEX·OPEX·NPV).xlsx"
"""
import sys
import numpy as np
import openpyxl

SRC = "Task C 경제성 지표 정리 (GOM·CAPEX·OPEX·NPV).xlsx"
M7 = [0.1429, 0.2449, 0.1749, 0.1249, 0.0893, 0.0892, 0.0893, 0.0446]
I_RATE, LIFE, TAX, CAT_LIFE = 0.10, 30, 0.21, 4


def read_cases(path=SRC):
    ws = openpyxl.load_workbook(path, data_only=True)["5_CAPEX·OPEX·NPV"]
    rows = {r[0]: r for r in ws.iter_rows(values_only=True) if r[0]}
    names = [c for c in rows["항목"][1:13]]
    pick = {"TPEC": "TPEC: 장치별 중앙값 합 (M$) ← 기준", "FCI": "FCI (M$)", "land": "└ 그중 토지 (M$)",
            "WC": "운전자본 (M$)", "cat": "촉매 초기 충전 (M$)", "rev": "매출 (M$/yr)", "raw": "원료비 (M$/yr)",
            "util": "순 유틸리티 (M$/yr)", "fixed": "고정 운영비 (M$/yr)", "NPV_old": "NPV (M$) ← 목적함수"}
    cases = []
    for j, n in enumerate(names):
        d = {"case": n}
        for k, lab in pick.items():
            d[k] = float(rows[lab][1 + j])
        cases.append(d)
    return cases


def cashflow(c, f=0.0, license_fee=0.0):
    """c: M$ 단위 dict. f: 일반비 비율(COM 대비). license_fee: 0년 일회성 라이선스비(M$, 감가상각 대상)."""
    base = c["raw"] + c["util"] + c["fixed"]          # = 기존 OPEX
    com = base / (1 - f)
    ge = com - base                                   # 일반비(판매·R&D·로열티) M$/yr
    opex = com
    dep_base = c["FCI"] - c["land"] + license_fee
    rows, cf = [], []
    inv0 = c["FCI"] + c["WC"] + c["cat"] + license_fee
    cf.append(-inv0)
    rows.append(dict(year=0, 매출=0, OPEX=0, 촉매교체=0, 감가상각=0, 과세소득=0, 세금=0, 투자=-inv0, CF=-inv0))
    for t in range(1, LIFE + 1):
        cat_rep = c["cat"] if (t % CAT_LIFE == 0 and t < LIFE) else 0.0
        dep = dep_base * M7[t - 1] if t <= len(M7) else 0.0
        ebitda = c["rev"] - opex - cat_rep
        taxable = ebitda - dep
        tax = TAX * taxable if taxable > 0 else 0.0
        rec = c["WC"] + c["land"] if t == LIFE else 0.0
        cf.append(ebitda - tax + rec)
        rows.append(dict(year=t, 매출=c["rev"], OPEX=-opex, 촉매교체=-cat_rep, 감가상각=-dep, 과세소득=taxable,
                         세금=-tax, 투자=rec, CF=ebitda - tax + rec))
    cf = np.array(cf)
    disc = cf / (1 + I_RATE) ** np.arange(len(cf))
    npv = disc.sum()
    cum, dcum = np.cumsum(cf), np.cumsum(disc)

    def crossing(a):
        for t in range(1, len(a)):
            if a[t - 1] < 0 <= a[t]:
                return (t - 1) + (-a[t - 1]) / (a[t] - a[t - 1])
        return None

    def irr():
        g = lambda r: (cf / (1 + r) ** np.arange(len(cf))).sum()
        lo, hi = -0.99, 1.0
        if g(lo) * g(hi) > 0:
            return None
        for _ in range(200):
            m = (lo + hi) / 2
            lo, hi = (lo, m) if g(lo) * g(m) <= 0 else (m, hi)
        return (lo + hi) / 2

    return dict(COM=com, GE=ge, EBIT_pre=c["rev"] - opex, NPV=npv, IRR=irr(), PB=crossing(cum), DPB=crossing(dcum),
                PI=disc[1:].sum() / inv0, rows=rows, cf=cf)


if __name__ == "__main__":
    cs = read_cases(sys.argv[1] if len(sys.argv) > 1 else SRC)
    print(f"{'case':16s} {'NPV_old':>10s} {'f=0':>10s} {'diff':>8s} {'f=.16':>10s} {'f=.19':>10s}")
    for c in cs:
        r0, r16, r19 = (cashflow(c, f) for f in (0, 0.16, 0.19))
        print(f"{c['case']:16s} {c['NPV_old']:10.2f} {r0['NPV']:10.2f} {r0['NPV']-c['NPV_old']:8.3f} "
              f"{r16['NPV']:10.2f} {r19['NPV']:10.2f}")
