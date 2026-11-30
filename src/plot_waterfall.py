# -*- coding: utf-8 -*-
"""results/stage_npv_turton19.csv → results/figures/npv_waterfall.png (F1 → 최종안 단계별 ΔNPV 폭포 그래프)

  python plot_waterfall.py   (저장소 루트 또는 src 폴더 어디서 실행해도 됨)
"""
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
df = pd.read_csv(os.path.join(ROOT, "results", "stage_npv_turton19.csv"))

labels = {"I1": "I1\nvent", "I2": "I2\nT-301 N 20", "I3": "I3\nE-301 @20 bar", "I4": "I4\nconv. 98.7%",
          "I5": "I5\nno V-301", "I6": "I6\nB/E 6", "I7": "I7\nT-301 feed\n156 °C", "I8": "I8\nvent cooler\nsplit",
          "Final": "tray\nsizing"}
steps = df.iloc[1:]
start = float(df.loc[0, "NPV_MUSD"])
end = float(df.iloc[-1]["NPV_MUSD"])

fig, ax = plt.subplots(figsize=(11, 5.2))
x = 0
ax.bar(x, start, color="#8c8c8c")
ax.text(x, start / 2, f"{start:,.0f}", ha="center", va="center", fontsize=10, color="white", fontweight="bold")
level = start
for _, r in steps.iterrows():
    x += 1
    d = float(r["dNPV_MUSD"])
    ax.bar(x, d, bottom=level, color="#2e7d32" if d >= 0 else "#c62828")
    ax.text(x, level + d + (20 if d >= 0 else -20), f"{d:+,.0f}", ha="center",
            va="bottom" if d >= 0 else "top", fontsize=9)
    level += d
x += 1
ax.bar(x, end, color="#1f3864")
ax.text(x, end / 2, f"{end:,.0f}", ha="center", va="center", fontsize=10, color="white", fontweight="bold")

ax.set_xticks(range(x + 1))
ax.set_xticklabels(["F1\nbase"] + [labels[s] for s in steps["stage"]] + ["Final"], fontsize=8.5)
ax.axhline(0, color="black", lw=0.8)
ax.set_ylim(start * 1.08, 120)
ax.set_ylabel("NPV (M USD, i = 10 %, 30 yr)")
ax.set_title(f"Design improvements: NPV {start:,.0f} → {end:,.0f} M USD  (ΔNPV {end - start:+,.0f})")
ax.spines[["top", "right"]].set_visible(False)
fig.tight_layout()
out = os.path.join(ROOT, "results", "figures", "npv_waterfall.png")
os.makedirs(os.path.dirname(out), exist_ok=True)
fig.savefig(out, dpi=160)
print("saved", out)
