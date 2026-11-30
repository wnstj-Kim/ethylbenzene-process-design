# -*- coding: utf-8 -*-
"""
Aspen .bkp(결과 포함 저장) → eb_tea 입력 양식 자동 채우기

  python bkp_to_input.py F1.bkp TaskC_입력양식_F1.xlsx TaskC_입력_F1_bkp.xlsx [--e301b 블록이름]

- .bkp 끝의 $_ADS_FILE(결과 데이터베이스, deflate + base64)을 풀어 블록·스트림·탑 단별 결과를 읽는다.
- 양식 '입력' 시트의 '새 값'과 '새 값 출처'를 채우고, HCurves를 'HCurves' 시트에 넣는다(T-301 응축기 + E-301A/B/C).
- 못 찾은 값은 비워 둔다(→ eb_tea 기본값 사용, 결과 '확인필요' 시트에 남음). '추출기록' 시트에 전부 기록.
- 11/23 I3 수정: 스트림 이름이 케이스마다 바뀌므로 E-301A 입구는 .bkp FLOWSHEET 문장의 블록 연결로 찾는다
  (I2까지 S5A = E-301A 입구, I3에서는 S5A = E-301A 출구). E301_P(공정 측 압력)도 E-301A 입구 스트림에서 읽는다.
  E-301A/B/C HCurves(블록 입구에서 시작, 8점 이상)를 기상분율과 함께 넘기고, E-301C가 전 구간 액상이면 Qgas = 0을 명시한다.
- 11/25 최종 파일 대비 수정
  (1) 벤트 냉각기를 Aspen Heater 블록으로 분리한 경우(E-308A 냉각수 → E-308B 냉수 → V-302 드럼)를 읽는다.
      블록마다 출구 온도로 유틸리티 판정(출구 − 냉각수 공급 30 °C ≥ 10 K → 냉각수, 아니면 냉수).
      분리 전 파일(V-302 Flash2가 냉각까지 함)은 예전처럼 V-302 duty → E-308(냉수) 하나로 처리.
      분리 후 V-302 duty가 남아 있으면(0이 아니면) 추출기록에 경고를 남긴다.
  (2) 벤트 드럼 비용 tag를 V-305 → V-302로 바꿈(장치 목록 = Aspen 블록 이름 1:1, 11/24 결정).
  (3) E-301C 블록이 없거나 duty가 0이면 E301C_Q = 0을 명시(빠뜨리면 eb_tea가 F1 기본값 365.9 GJ/h를 써 버림).
  (4) 탑 지름: 지름이 사용자 입력으로 고정된 섹션(Rating, 또는 Interactive sizing인데 Diameter 값이 남은 경우)만
      같은 증기량에서 80 % 범람이 되는 지름 D × √(범람률/80)으로 환산한 뒤 섹션 최대값을 쓴다.
      Aspen이 계산한 지름(입력부 CA-DIAM$)은 강수관 등 다른 제약까지 반영한 값이라 범람률과 상관없이 그대로 쓴다.
      (I6 T-301: CS-1 Rating 9.216 m·30.3 % → 5.67 m, CS-2 Sizing 7.321 m → T301_D = 7.321 m)
"""
import argparse
import base64
import math
import re
import sys
import zlib

import pandas as pd

K0 = 273.15
DESIGN_FLOOD = 80.0          # tray sizing 설계 범람률(%) — CS-2 Sizing 결과와 같은 값
CW_SUPPLY_C = 30.0           # 냉각수 공급 온도(과제)
CW_MIN_APPROACH = 10.0       # 냉각수로 갈 수 있는 출구 온도 판정: 출구 − 30 °C ≥ 10 K (E-306·307 40 °C와 같은 기준)
U_VENT = 284.0               # 벤트 냉각기 U (engineersedge Water/brine–Organic solvent, 비응축 가스 많음)

KNOWN = {
    "17d557ee-0e3b-4f65-89cf-8988433f57bb": "57",
    "8298a78b-195c-4ee2-ae15-cfe7f3134042": "109",
    "54459db0-a2fa-49c2-93b0-9bf710acacd8": "112",
    "d1dc931e-8f2d-4de0-bc5f-90ab5d4d0c77": "113",
    "dec37de3-5252-46fe-9686-fd3dad25a7e4": "122",
    "5acc73b7-5a19-4d39-9a38-9e1ca067f84e": "123",
    "15514fd8-c0e0-4957-8015-ca3f1b492ffb": "136",
    "fe83efee-d632-4f03-873f-ddc318a7dfd3": "193",
    "325dc019-4f44-487c-8dcb-6f5e2436aedf": "219",
    "15eac755-e496-477a-b18c-86aebd531356": "220",
    "0c3a7388-9e11-44fa-9e88-03aa71436db7": "221",
    "60ab53c9-5723-4fa9-84df-bb7e8f6a06b0": "222",
    "1ef4a839-7b5b-4f38-b654-3657cd39c78a": "223",
    "73a14b3d-546e-42e4-8ff2-cc33f2d83c80": "228",
    "b68d877e-e5db-4d25-baaf-dbca562adc93": "230",
    "2985275a-077d-429b-a735-216492836c01": "253",
    "d30c1ce0-0a1a-4dda-9439-06619369898a": "294",
    "c43ac5fa-0d0d-4795-84ae-47e122458aeb": "314",
    "d0835727-9d32-4cd3-9e69-21bff34aea49": "315",
    "8b9185ba-7f5e-47fe-83b2-6d74ce612691": "316",
    "6abcccbe-f0f6-4206-a018-ac569e4a13e2": "318",
    "ebe609c5-c41b-4f79-88a6-ed3c0abfb958": "320",
    "ba430646-cca5-47e0-b6f0-7051e3417088": "323",
    "36adff82-c12d-4b22-9ac5-1e4bc786ed91": "342",
    "aac6dd64-f01f-4ebf-b4c8-57c4b850a9be": "343",
    "4ed0cdbb-bb83-4e2d-a59d-5adf243aef69": "344",
    "8151f41d-739f-4a81-b8a7-90b9df5df93a": "365",
    "f92f607c-0874-4f5b-90ee-f165edb8e2ab": "366",
    "0e9262d9-2ea9-45ce-b21c-bfd4aba42cf0": "379",
    "483dab07-8728-4529-8c62-00fadab50e4c": "449",
    "80e9fbfb-6a2f-4b74-8acf-c26feba9cb1c": "453",
    "66cf1c78-5736-4306-a190-c4d46f42546d": "455",
    "33acfda4-9822-4c44-b426-8b8ba0729fcb": "2292",
    "28ae3a67-cae0-46ea-9d40-e76cf4a451fa": "2309",
    "e2b42450-2a3e-4996-8e59-d1c62b4ad83f": "2310",
    "6381b9aa-2ef7-409b-bd58-004edb23ac72": "2312",
    "00182f12-341d-4c1b-83eb-693fc09127e8": "2331",
    "46a17462-bfda-4b06-8d89-caa76c57cf7c": "2338",
    "d8b60546-68d5-4b06-a4c9-e8e3a18102b1": "2348",
    "55545ed3-dfa3-4c55-a77a-1cc9981133f6": "2375",
    "34d1483d-28cc-44f3-9f4a-fd5d3b2b2cf7": "2377",
    "77c02a70-7299-4ea4-a03e-c33f95442544": "2664",
    "0fcad3a3-9ab3-4bae-9951-b54ae7682b39": "2665",
    "3c9e8246-83d5-489c-accb-af76b36674af": "2666",
    "c13bdbda-8482-4cf5-865b-eefe06c2cb04": "2667",
    "843cb5bb-1b0e-446f-a064-cd740ca6949d": "2668",
}


def load_ads(path):
    L = open(path, encoding="latin-1").read().split("\n")
    idx = [k for k, l in enumerate(L) if l.strip() == "$_ADS_FILE"]
    if not idx:
        raise ValueError("결과가 포함된 .bkp가 아닙니다($_ADS_FILE 없음). Aspen에서 실행 후 저장하세요.")
    s = L[idx[0] + 1].strip()
    t = zlib.decompress(base64.b64decode(s + "=" * (-len(s) % 4)), -15).decode("latin-1")
    gd = {m.group(2): m.group(1) for m in re.finditer(r'<Guid value="([^"]+)" int="(\d+)"/>', t)}
    tr = lambda n: KNOWN.get(gd.get(n), "g:" + gd.get(n, n))
    R = {}
    for tg, g, b in re.findall(r'<Record typeGuid="(\d+)" guid="(\d+)"[^>]*>(.*?)</Record>', t, re.S):
        b = re.sub(r'<O m="\d" ?/>', "", b)
        vals = {}
        for vg, val in re.findall(r'<Value guid="(\d+)"[^>]*>([^<]*)</Value>', b):
            vals.setdefault(tr(vg), val)
        arrs = {}
        for ag, ab in re.findall(r'<Array guid="(\d+)"[^>]*>(.*?)</Array>', b, re.S):
            arrs[tr(ag)] = re.findall(r'<Element>(?:<Key>([^<]*)</Key>)?<Val>([^<]*)</Val></Element>', ab)
        R[g] = dict(type=tr(tg), v=vals, a=arrs)
    return R


def connectivity(path):
    """.bkp 입력부 FLOWSHEET 문장에서 블록별 입구·출구 스트림 이름을 읽는다 (스트림 이름이 케이스마다 달라도 블록 기준으로 찾기 위함).
    예) BLOCK BLKID = "E-301A" BLKTYPE = "HEATER" MDLTYPE = "Heater" IN = ( S5 M0-1 ) OUT = ( S5A M0-1 )"""
    txt = open(path, encoding="latin-1").read()
    i = txt.find("FLOWSHEET GLOBAL")
    j = txt.find("PROPERTIES MAIN", i)
    seg = re.sub(r"\s+", " ", txt[i:j])
    out = {}
    for m in re.finditer(r'BLOCK BLKID = "?([^"\s]+)"? BLKTYPE.*?IN = \(([^)]*)\) OUT = \(([^)]*)\)', seg):
        ins = [s for s in m.group(2).split() if not re.match(r"M\d", s)]
        outs = [s for s in m.group(3).split() if not re.match(r"M\d", s)]
        out[m.group(1)] = (ins, outs)
    return out


def internals_fixed_diam(path):
    """입력부 RadFrac INTERNALS 문장에서 섹션별로 지름이 사용자 입력(CA-DIAM =)인지, Aspen 계산(CA-DIAM$ =)인지 읽는다.
    반환 {(탑 이름, 섹션 이름): True(고정) / False(계산)}"""
    txt = open(path, encoding="latin-1").read()
    k = txt.find("$_ADS_FILE")
    seg = re.sub(r"\s+", " ", txt[:k] if k > 0 else txt)
    out = {}
    for m in re.finditer(r'BLOCK RADFRAC "?([^"\s]+)"? \?(.*?)(?=\? BLOCK |$)', seg):
        col, body = m.group(1), m.group(2)
        parts = re.split(r'(?=INTERNALS CA-OPTION)', body)
        for part in parts:
            sm = re.search(r'CA-SECNO = "?([^"\s]+)"?', part)
            if not sm:
                continue
            out[(col, sm.group(1))] = bool(re.search(r"CA-DIAM = ", part)) or "CA-SIZING = RATING" in part
    return out


def fl(x):
    try:
        return float(x)
    except (TypeError, ValueError):
        return None


class Case:
    def __init__(self, path):
        self.R = load_ads(path)
        root = [r for r in self.R.values() if "57" in r["a"]]
        self.blocks = dict(root[0]["a"]["57"]) if root else {}
        self.streams = {r["v"]["323"]: g for g, r in self.R.items() if r["type"] == "320" and "323" in r["v"]}
        self.fixed_diam = internals_fixed_diam(path)

    def stream(self, name):
        g = self.streams.get(name)
        if g is None:
            return None
        v = self.R[g]["v"]
        return dict(T=fl(v.get("342")) - K0 if fl(v.get("342")) else None, P=fl(v.get("343")),
                    m=fl(v.get("344")) * 3600 if fl(v.get("344")) is not None else None,
                    MW=fl(v.get("365")), rho=fl(v.get("366")),
                    comp=dict(self.R[g]["a"].get("379", [])))

    def block(self, name):
        g = self.blocks.get(name)
        return (g, self.R[g]) if g else (None, None)

    def heater(self, name):
        g, r = self.block(name)
        if r is None:
            return None
        v = r["v"]
        return dict(T=fl(v.get("109")) - K0, vf=fl(v.get("112")), Q=fl(v.get("113")) * 3.6e-6, guid=g)

    def hcurve_of(self, guid):
        for arr in self.R[guid]["a"].values():
            for _, val in arr:
                r = self.R.get(val)
                if r and r["type"] == "2375":
                    pts = []
                    for _, p in r["a"].get("2377", []):
                        w = self.R[p]["v"]
                        pts.append((fl(w.get("2309", "0")) * 3.6e-6, fl(w["2310"]) - K0, fl(w.get("2312"))))
                    return pts
        return None

    def comp_keys(self):
        def top(s):
            c = self.stream(s)["comp"]
            return max(c, key=lambda k: fl(c[k]))
        keys = dict(B=top("S1"), DEB=top("S12"), EB=top("S11"), E=top("S2"))
        allk = set(self.stream("S9")["comp"].keys())
        rest = list(allk - set(keys.values()))
        if len(rest) == 1:
            keys["EA"] = rest[0]
        return keys

    def column(self, name, lk, hk):
        g, r = self.block(name)
        if r is None:
            return None
        v = r["v"]
        out = dict(R=fl(v.get("221")), Ttop=fl(v.get("222")) - K0, Qc=fl(v.get("223")) * 3.6e-6,
                   Tbot=fl(v.get("228")) - K0, Qr=fl(v.get("230")) * 3.6e-6,
                   reflux_kgph=fl(v.get("294")) * 3600 if fl(v.get("294")) else None)
        props = {int(k): self.R[x]["v"] for k, x in r["a"].get("219", [])}
        out["N"] = len(props)
        out["stage"] = {k: dict(T=fl(w.get("449")) - K0, rhoL=fl(w.get("453")), muL_cP=fl(w.get("455")) * 1e3)
                        for k, w in props.items()}
        feeds = [fl(rr["v"].get("318")) for rr in self.R.values()
                 if rr["type"] == "314" and rr["v"].get("315") == "F(IN)" and rr["v"].get("316") == g and "318" in rr["v"]]
        out["feed"] = int(feeds[0]) if feeds else None
        stages = dict(r["a"].get("253", []))

        def alpha(st):
            s = self.R[stages[str(st)]]["v"]
            recs = [self.R.get(s.get(k)) for k in ("2664", "2665", "2666", "2667", "2668")]
            recs = [x for x in recs if x and x["type"] == "2331" and "2348" in x["a"]]
            vap = [x for x in recs if "2338" in x["v"]]
            liq = [x for x in recs if "2338" not in x["v"]]
            if not vap or not liq:
                return None
            y, xx = dict(vap[0]["a"]["2348"]), dict(liq[0]["a"]["2348"])
            return (fl(y[lk]) / fl(xx[lk])) / (fl(y[hk]) / fl(xx[hk]))
        out["alpha_top"] = alpha(2)
        out["alpha_btm"] = alpha(out["N"] - 1)
        out["D"], out["sections"] = None, []
        for _, ig in r["a"].get("220", []):
            xml = self.R[ig]["v"].get("2292", "")
            xml = xml.replace("&lt;", "<").replace("&gt;", ">")
            for sec in re.findall(r"<SectionSimplifiedResult>(.*?)</SectionSimplifiedResult>", xml, re.S):
                nm = re.search(r"<SectionName>([^<]*)<", sec).group(1)
                d = float(re.search(r'<Diameter[^>]*Value="([^"]+)"', sec).group(1))
                fd = float(re.search(r'<ApproachToFlood[^>]*Value="([^"]+)"', sec).group(1))
                st1 = re.search(r'<StartStage Value="(\d+)"', sec).group(1)
                st2 = re.search(r'<EndStage Value="(\d+)"', sec).group(1)
                # 11/25: 지름을 사용자가 고정한 섹션(Rating, 또는 Interactive sizing인데 Diameter 칸에 값이 남은 경우)만
                #        같은 증기량에서 설계 범람률(80 %)이 되는 지름으로 환산 (범람률 ∝ 1/면적 ∝ 1/D²).
                #        Aspen이 계산한 지름(입력부 CA-DIAM$)은 강수관 등 다른 제약까지 반영한 값이라 그대로 쓴다.
                fixed = self.fixed_diam.get((name, nm), False)
                d_eq = d * math.sqrt(fd / DESIGN_FLOOD) if (fixed and fd > 0) else d
                out["sections"].append((nm, int(st1), int(st2), d, fd, d_eq, fixed))
            if out["sections"]:
                out["D"] = max(x[5] for x in out["sections"])
        out["hcurve_cond"] = self.hcurve_of(g)
        return out


LHV_GJ_KMOL = dict(B=3.136, E=1.323, EA=1.428, EB=4.352, DEB=5.555)
MW = dict(B=78.114, E=28.054, EA=30.070, EB=106.168, DEB=134.222)
FLASH_DUTY = "g:d1aef4f4-2234-4813-8d80-0728229c6088"
FLASH_T = "g:3e33b12f-2a93-4a4c-9d4b-118b696b2de6"


def lhv_mass(c, st, ck):
    inv = {g: n for n, g in ck.items()}
    tot = 0.0
    for g, w in st["comp"].items():
        n = inv.get(g)
        if n is None:
            return None
        tot += float(w) * LHV_GJ_KMOL[n] / MW[n]
    return tot * 1e6


def extract(bkp, e301b_name=None):
    c = Case(bkp)
    rec = []
    extras = []
    hcurves_e301 = []

    def put(key, val, src):
        if val is None or (isinstance(val, float) and math.isnan(val)):
            rec.append((key, None, "못 찾음: " + src))
        else:
            rec.append((key, val, src))

    ck0 = c.comp_keys()
    s9name = "S9M" if "S9M" in c.streams else "S9"
    for key, s in [("S1_kgph", "S1"), ("S2_kgph", "S2"), ("S11_kgph", "S11"), ("S12_kgph", "S12"),
                   ("S8_kgph", "S8"), ("S9_kgph", s9name), ("T301_btm_kgph", "S10")]:
        st = c.stream(s)
        put(key, st["m"] if st else None, f"Stream {s} 질량유량")
    for key, s in [("S8_rho", "S8"), ("S9_rho", "S9"), ("T301_btm_rho", "S10")]:
        st = c.stream(s)
        put(key, st["rho"] if st else None, f"Stream {s} 밀도")
    fuel = [(n, c.stream(n)) for n in ("S7", "V302V") if c.stream(n) and (c.stream(n)["m"] or 0) > 1e-6]
    if fuel:
        m = sum(st["m"] for _, st in fuel)
        lh = [lhv_mass(c, st, ck0) for _, st in fuel]
        names = "+".join(n for n, _ in fuel)
        put("S7_kgph", m, f"연료가스 {names} 질량유량")
        if all(x is not None for x in lh):
            put("S7_LHV", sum(st["m"] * x for (_, st), x in zip(fuel, lh)) / m,
                f"연료가스 {names} LHV(질량분율 × 성분 LHV, GOM 문서 값) — F1 S7 QVALNET 45,309.2와 대조")
        main = max(fuel, key=lambda t: t[1]["m"])[1]
        mw = m / sum(st["m"] / st["MW"] for _, st in fuel)
        put("S7_MW", mw, f"연료가스 {names} 평균 분자량")
        put("S7_T", main["T"], f"연료가스 온도({max(fuel, key=lambda t: t[1]['m'])[0]})")
        put("S7_P", min(st["P"] for _, st in fuel) / 1000, f"연료가스 압력(최저)")
    else:
        put("S7_kgph", None, "연료가스(S7·V302V) 없음")
    conn0 = connectivity(bkp)
    if "V-301" not in c.blocks:
        rec.append(("[주의] V-301", None, "V-301 블록 없음(I5 이후) → eb_tea 입력 exclude_tags = V-301 꼭 지정 "
                                          "(안 하면 기본값 S8 647,065 kg/h 드럼이 비용에 들어감)"))
    v301_in = conn0.get("V-301", ([None], []))[0][0]
    s6 = c.stream(v301_in) if v301_in else None
    put("V301_T", s6["T"] if s6 else None, f"Stream {v301_in} 온도(V-301 입구, 블록 연결로 확인)")
    put("V301_P", s6["P"] / 1000.0 if s6 else None, f"Stream {v301_in} 압력(V-301 입구)")
    put("E306_Tin", c.stream("S11")["T"], "Stream S11 온도")
    put("E307_Tin", c.stream("S12")["T"], "Stream S12 온도")
    # E-301A 입구: 스트림 이름이 아니라 블록 연결로 찾는다
    #   I2까지: R-301 → S5 → VLV1 → S5A → E-301A (S5A = E-301A 입구, 200 kPa)
    #   I3    : R-301 → S5 → E-301A → S5A …     (S5A = E-301A 출구!, E-301은 2000 kPa)
    conn = connectivity(bkp)
    e301a_in = conn.get("E-301A", ([None], []))[0][0]
    sin = c.stream(e301a_in) if e301a_in else None
    put("E301A_Tin", sin["T"] if sin else None, f"Stream {e301a_in} 온도(E-301A 입구, 블록 연결로 확인)")
    put("E301_P", sin["P"] / 1000.0 if sin else None, f"Stream {e301a_in} 압력(E-301A~C 공정 측 압력)")

    h = c.heater("H-301")
    put("H301_Q", h["Q"] if h else None, "H-301 duty")
    a = c.heater("E-301A")
    if a:
        put("E301A_Q", abs(a["Q"]), "E-301A duty")
        put("E301A_Tout", a["T"], "E-301A 출구 온도")
    bname = e301b_name or ("E-301B" if "E-301B" in c.blocks else "E-302B" if "E-302B" in c.blocks else None)
    b = c.heater(bname) if bname else None
    if b:
        put("E301B_Q", abs(b["Q"]), f"{bname} duty (E-301B 역할)")
        put("E301B_Tout", b["T"], f"{bname} 출구 온도")
    cc = c.heater("E-301C")
    if cc is None or abs(cc["Q"]) < 1e-3:
        # 11/25: E-301C를 지웠거나 duty 0(T6 = E-301B 출구)이면 0을 명시 — 비워 두면 eb_tea가 F1 기본값 365.9 GJ/h를 씀
        why = "E-301C 블록 없음" if cc is None else f"E-301C duty {cc['Q']:.4f} GJ/h ≈ 0"
        put("E301C_Q", 0.0, why + " → 0 명시(T6 = E-301B 출구, 장치 없음)")
        put("E301C_Qgas", 0.0, why + " → 기상 구간 0")
        if b:
            put("E301C_Tout", b["T"], why + " → 출구 = E-301B 출구")
            put("E301C_Tdew", b["T"], why + " → 이슬점 자리에 E-301B 출구")
            # eb_tea는 E-301C HCurves가 없으면 2구간 식에서 Qgas/Q(= 0/0)로 나눠 멈춤 → 길이 0인 곡선 두 점을 넣어
            # HCurves 경로(면적 0 → '없음(duty 0)'으로 장치 제외)를 타게 한다. eb_tea '점검'의 E-301C 기상 구간 행은 '확인 필요'로 남음(정상).
            hcurves_e301.extend([("E-301C", b["T"], 0.0, 0.0), ("E-301C", b["T"], 0.0, 0.0)])
        cc = None
    if cc:
        put("E301C_Q", abs(cc["Q"]), "E-301C duty")
        put("E301C_Tout", cc["T"], "E-301C 출구 온도")
        hc = c.hcurve_of(cc["guid"])
        if hc:
            Tin = b["T"] if b else None
            p0 = min(hc, key=lambda p: abs(p[1] - Tin)) if Tin is not None else None
            dew = [p for p in hc if p[2] is not None and p[2] >= 0.999999 and (p0 is None or p[1] <= p0[1] + 1e-9)]
            if p0 and dew:
                pd_ = min(dew, key=lambda p: p[1])
                put("E301C_Tdew", pd_[1], "E-301C HCurves 이슬점")
                put("E301C_Qgas", abs(pd_[0] - p0[0]), "E-301C HCurves 입구→이슬점 누적 duty")
            elif p0 and all((p[2] or 0.0) <= 1e-6 for p in hc):
                # I3: 20 bar에서는 E-301C 입구부터 전부 액상 → 기상 구간 0 (기본값 115.6 °C·43.6 GJ/h가 남지 않게 명시)
                put("E301C_Tdew", Tin, "E-301C 전 구간 액상(HCurves 기상분율 0) → 기상 구간 없음, 이슬점 자리에 입구 온도")
                put("E301C_Qgas", 0.0, "E-301C 전 구간 액상 → 기상 구간 0")
    # E-301A/B/C HCurves: 블록 입구에서 시작하는 곡선만 사용(목록 방식으로 범위 밖 점을 찍은 I2 이전 E-301C 곡선은 제외)
    for nm, blk in [("E-301A", "E-301A"), ("E-301B", bname), ("E-301C", "E-301C" if cc else None)]:
        hb = c.heater(blk) if blk else None
        if not hb:
            continue
        pts = c.hcurve_of(hb["guid"])
        bin_ = conn.get(blk, ([None], []))[0][0]
        st_in = c.stream(bin_) if bin_ else None
        if not pts or st_in is None:
            continue
        # 냉각 방향(누적 Q ≤ 0, 입구 온도 이하) 점만 — 목록 방식으로 입구보다 높은 온도를 찍은 점(가열 방향 Q > 0)은 제외
        pts = [p for p in pts if p[0] <= 1e-6 and p[1] <= st_in["T"] + 1e-6]
        if len(pts) < 8:      # 목록 방식(점 4~5개)은 적분에 너무 성김 → 기존 2구간 방식 유지(I2 이전 E-301C)
            continue
        pts = sorted(pts, key=lambda p: abs(p[0]))
        if abs(pts[0][1] - st_in["T"]) > 0.5 or abs(pts[0][0]) > 1e-3:
            continue
        seen = set()
        for q, t, vf in pts:
            k = round(abs(q), 6)
            if k in seen:
                continue
            seen.add(k)
            hcurves_e301.append((nm, t, abs(q), vf))
    for nm, key in [("E-306", "E306_Q"), ("E-307", "E307_Q")]:
        x = c.heater(nm)
        put(key, abs(x["Q"]) if x else None, f"{nm} duty")
    g, rp = c.block("R-301")
    if rp:
        put("R301_L", fl(rp["v"].get("122")), "R-301 길이")
        put("R301_D", fl(rp["v"].get("123")), "R-301 지름")
        put("R301_Tmax", fl(rp["v"].get("136")) - K0 if fl(rp["v"].get("136")) else None, "R-301 출구 온도(단열 최고)")
    g, pp = c.block("P-301")
    if pp:
        put("P301_kW", fl(pp["v"].get("193")) / 1000 if fl(pp["v"].get("193")) else None, "P-301 전력")

    # ---- 벤트 냉각기·드럼 ----
    # 11/25: 최종 파일은 Heater 블록으로 분리(E-308A 냉각수 → E-308B 냉수 → V-302 드럼). 분리 전 파일은 V-302 Flash2 duty 사용.
    split = [nm for nm in ("E-308", "E-308A", "E-308B", "E-308C") if nm in c.blocks]
    for nm in split:
        hx = c.heater(nm)
        bin_ = conn.get(nm, ([None], []))[0][0]
        st_in = c.stream(bin_) if bin_ else None
        if hx is None or st_in is None or abs(hx["Q"]) < 1e-6:
            rec.append((f"[추가] {nm}", None, "블록은 있으나 duty 0 또는 입구 스트림 못 찾음 → 비용 제외"))
            continue
        util = "CW" if hx["T"] - CW_SUPPLY_C >= CW_MIN_APPROACH - 1e-9 else "냉수"
        extras.append(dict(tag=nm, 설명=f"벤트 냉각기 {nm}({'냉각수' if util == 'CW' else '냉수'}, Aspen Heater)", 종류="HX",
                           eqptype="Fixed tube", Q_GJph=abs(hx["Q"]), Th_in=st_in["T"], Th_out=hx["T"],
                           Tc_in=None, Tc_out=None, U=U_VENT, 유틸리티=util, P_kPa=516.0))
        rec.append((f"[추가] {nm} Q", abs(hx["Q"]), f"Aspen Heater {nm} duty, {st_in['T']:.2f} → {hx['T']:.2f} °C, 유틸리티 {util}"))
    g, fv = c.block("V-302")
    if fv is not None and "VENT" in c.streams:
        q = fl(fv["v"].get(FLASH_DUTY))
        tout = fl(fv["v"].get(FLASH_T))
        vent = c.stream("VENT")
        liq = c.stream("V302L")
        qg = abs(q) * 3.6e-6 if q is not None else None
        if split:
            if qg is not None and qg > 0.05:
                rec.append(("[경고] V-302 duty", qg, "냉각기를 Heater로 분리했는데 V-302 Flash2 duty가 남아 있음 → "
                                                      "V-302를 Duty 0(단열) 또는 입구와 같은 온도로 바꿀 것. 이 duty는 비용에 넣지 않음"))
        elif qg is not None and tout is not None and qg > 1e-6:
            extras.append(dict(tag="E-308", 설명="벤트 트림 냉각기(Aspen V-302 duty, 분리 전 파일)", 종류="HX", eqptype="Fixed tube",
                               Q_GJph=qg, Th_in=vent["T"], Th_out=tout - K0, Tc_in=None, Tc_out=None,
                               U=U_VENT, 유틸리티="냉수", P_kPa=516.0))
            rec.append(("[추가] E-308 Q", qg, "Aspen V-302(Flash2) duty → 트림 냉각기(전량 냉수, 분리 전 파일)"))
            rec.append(("[추가] E-308 U", U_VENT, "engineersedge Water or brine / Organic solvent(상압, 비응축 가스 많음) 20–80 Btu → 114–454 W/m²K 중간"))
        if liq:
            extras.append(dict(tag="V-302", 설명="벤트 드럼(Aspen V-302)", 종류="수직드럼", 액유량_kgph=liq["m"],
                               밀도=liq["rho"], P_kPa=liq["P"] / 1000, T_C=liq["T"]))
            rec.append(("[추가] V-302 액유량", liq["m"], "Stream V302L (드럼 비용 tag = Aspen 이름 V-302, 이전 문서의 V-305와 같은 장치)"))

    ck = c.comp_keys()
    hcurves = []
    for tag, p, lk, hk in [("T-301", "T301", ck["B"], ck["EB"]), ("T-302", "T302", ck["EB"], ck["DEB"])]:
        col = c.column(tag, lk, hk)
        if col is None:
            continue
        put(f"{p}_N", col["N"], f"{tag} 단수")
        put(f"{p}_alpha_top", col["alpha_top"], f"{tag} 2단 α (y/x 비)")
        put(f"{p}_alpha_btm", col["alpha_btm"], f"{tag} {col['N'] - 1}단 α")
        fs = col["feed"]
        put(f"{p}_muL", col["stage"].get(fs, {}).get("muL_cP") if fs else None, f"{tag} 원료단({fs}) 액 점도")
        put(f"{p}_Tbtm", col["Tbot"], f"{tag} 탑저 온도")
        put(f"{p}_Tcond", col["Ttop"], f"{tag} 응축기(1단) 온도")
        put(f"{p}_D", col["D"], f"{tag} Column Internals 섹션 지름 최대값(고정 지름 섹션만 범람 {DESIGN_FLOOD:.0f} % 환산): " +
            (", ".join(f"{s[0]} {s[1]}~{s[2]}단 {s[3]:.3f} m ({s[4]:.1f} %, " + ("지름 고정 → 80 % 환산 " if s[6] else "Aspen 계산 → 그대로 ") + f"{s[5]:.3f} m)" for s in col["sections"])
             if col["sections"] else "(Internals 결과 없음)"))
        if tag == "T-301":
            put("E302_Q", abs(col["Qr"]), "T-301 리보일러 duty")
            put("E303_Q", abs(col["Qc"]), "T-301 응축기 duty")
            put("T301_reflux_kgph", col["reflux_kgph"], "T-301 환류 질량유량")
            hcv = col["hcurve_cond"]
            if hcv:
                put("T301_Ttop", hcv[0][1], "T-301 Condenser HCurves 첫 점(응축기 입구 증기)")
                for q, t, vf in hcv:
                    hcurves.append(("E-303", t, abs(q), vf))
            else:
                put("T301_Ttop", col["stage"][2]["T"], "T-301 2단 온도")
        else:
            put("E304_Q", abs(col["Qr"]), "T-302 리보일러 duty")
            put("E305_Q", abs(col["Qc"]), "T-302 응축기 duty")
            put("T302_reflux_kgph", col["reflux_kgph"], "T-302 환류 질량유량")
            put("T302_top_rho", col["stage"][1]["rhoL"], "T-302 1단 액 밀도")
    return rec, hcurves + hcurves_e301, c, extras


def fill_template(template, out, rec, hcurves, bkpname, extras=()):
    df = pd.read_excel(template, sheet_name="입력", dtype={"새 값": object, "새 값 출처(파일·화면)": object})
    keys = set(df["키"])
    for k, val, src in rec:
        if val is None or k not in keys:
            continue
        df.loc[df["키"] == k, "새 값"] = val
        df.loc[df["키"] == k, "새 값 출처(파일·화면)"] = f"{bkpname}: {src}"
    if any(r[0] == "[주의] V-301" for r in rec) and "exclude_tags" in keys:
        cur = df.loc[df["키"] == "exclude_tags", "새 값"].iloc[0]
        if cur is None or (isinstance(cur, float) and math.isnan(cur)) or str(cur).strip() == "":
            df.loc[df["키"] == "exclude_tags", "새 값"] = "V-301"
            df.loc[df["키"] == "exclude_tags", "새 값 출처(파일·화면)"] = f"{bkpname}: V-301 블록 없음 → 자동 지정(11/25)"
    with pd.ExcelWriter(out, engine="openpyxl", mode="w") as xw:
        df.to_excel(xw, sheet_name="입력", index=False)
        pd.DataFrame(hcurves, columns=["장치", "T_C", "Q_GJph", "VF"]).to_excel(xw, sheet_name="HCurves", index=False)
        cols = ["tag", "설명", "종류", "eqptype", "Q_GJph", "Th_in", "Th_out", "Tc_in", "Tc_out", "U",
                "유틸리티", "P_kPa", "T_C", "액유량_kgph", "밀도", "D_m", "H_m"]
        pd.DataFrame(list(extras), columns=cols).to_excel(xw, sheet_name="추가장치", index=False)
        pd.DataFrame(rec, columns=["키", "값", "출처(ADS)"]).to_excel(xw, sheet_name="추출기록", index=False)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("bkp")
    ap.add_argument("template")
    ap.add_argument("out")
    ap.add_argument("--e301b", default=None)
    a = ap.parse_args()
    rec, hc, c, ex = extract(a.bkp, a.e301b)
    import os
    fill_template(a.template, a.out, rec, hc, os.path.basename(a.bkp), ex)
    for k, val, src in rec:
        print(f"{k:20s} {val if val is None else round(val, 6)!s:>16}  {src}")
    print("HCurves 점:", len(hc), "→", a.out)
