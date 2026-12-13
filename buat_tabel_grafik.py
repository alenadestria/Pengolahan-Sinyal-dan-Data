"""Buat tabel ringkasan + grafik dari out/semua_metrics.csv. Pakai: python buat_tabel_grafik.py semua_metrics.csv"""
import sys, os
import numpy as np, pandas as pd
from scipy.stats import wilcoxon
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt

here = os.path.dirname(os.path.abspath(__file__))
cands = [sys.argv[1]] if len(sys.argv) > 1 else [os.path.join(here, "semua_metrics.csv"), os.path.join(here, "out", "semua_metrics.csv")]
src = next((c for c in cands if os.path.exists(c)), None)
if src is None:
    sys.exit("semua_metrics.csv tidak ditemukan. Taruh skrip ini satu folder dengan folder 'out', atau jalankan: python buat_tabel_grafik.py <path\\semua_metrics.csv>")
out = sys.argv[2] if len(sys.argv) > 2 else os.path.join(os.path.dirname(os.path.abspath(src)), "hasil"); os.makedirs(out, exist_ok=True)
print("Membaca:", src, "-> hasil di:", out)
m = pd.read_csv(src)
SC = ["A_baseline", "B_LMS", "C_NLMS", "D_RLS"]
LAB = {"A_baseline": "A Baseline", "B_LMS": "B LMS", "C_NLMS": "C NLMS", "D_RLS": "D RLS"}
COL = {"A_baseline": "#7f7f7f", "B_LMS": "#1f77b4", "C_NLMS": "#2ca02c", "D_RLS": "#d62728"}
ACT = ["sitting", "working", "driving", "lunch", "transisi", "table soccer", "walking", "cycling", "stairs"]

def ringkas(df):
    a = df[df.level_gerak == "semua"]
    base = a[a.skenario == "A_baseline"].set_index("subjek").MAE
    rows = []
    for s in SC:
        x = a[a.skenario == s].set_index("subjek")
        d = x.MAE.reindex(base.index) - base
        rows.append({"Skenario": LAB[s], "n subjek": len(x),
                     "MAE (rata-rata ± std)": f"{x.MAE.mean():.2f} ± {x.MAE.std():.2f}",
                     "RMSE (rata-rata ± std)": f"{x.RMSE.mean():.2f} ± {x.RMSE.std():.2f}",
                     "r (rata-rata ± std)": f"{x.r.mean():.2f} ± {x.r.std():.2f}",
                     "Selisih MAE vs baseline": round(d.mean(), 2) if s != "A_baseline" else "",
                     "Subjek lebih baik": f"{int((d < 0).sum())}/{len(d)}" if s != "A_baseline" else "",
                     "p Wilcoxon": round(wilcoxon(x.MAE.reindex(base.index), base).pvalue, 4) if s != "A_baseline" else ""})
    return pd.DataFrame(rows)

t_all = ringkas(m); t_no5 = ringkas(m[m.subjek != "S5"])
act = m[m.level_gerak != "semua"]
t_act = act.pivot_table(index="level_gerak", columns="skenario", values="MAE", aggfunc="mean").reindex(ACT)[SC].round(2)
t_act.columns = [LAB[c] for c in SC]; t_act.index.name = "Aktivitas"
t_act["Perbaikan NLMS vs baseline"] = (t_act["C NLMS"] - t_act["A Baseline"]).round(2)
t_sub = m[m.level_gerak == "semua"].pivot_table(index="subjek", columns="skenario", values="MAE")[SC].round(2)
t_sub = t_sub.loc[sorted(t_sub.index, key=lambda s: int(s[1:]))]; t_sub.columns = [LAB[c] for c in SC]
t_n = act.pivot_table(index="subjek", columns="level_gerak", values="n", aggfunc="first").reindex(columns=ACT)
t_n = t_n.loc[sorted(t_n.index, key=lambda s: int(s[1:]))]
with pd.ExcelWriter(f"{out}/tabel_hasil.xlsx", engine="openpyxl") as xw:
    t_all.to_excel(xw, sheet_name="Ringkasan 15 subjek", index=False)
    t_no5.to_excel(xw, sheet_name="Ringkasan tanpa S5", index=False)
    t_act.to_excel(xw, sheet_name="MAE per aktivitas")
    t_sub.to_excel(xw, sheet_name="MAE per subjek")
    t_n.to_excel(xw, sheet_name="Jumlah jendela per aktivitas")
    for ws in xw.book.worksheets:
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = max(12, max(len(str(c.value or "")) for c in col) + 2)

plt.rcParams.update({"font.size": 10, "axes.spines.top": False, "axes.spines.right": False})
# 1) MAE per aktivitas
piv = {s: act[act.skenario == s].pivot_table(index="level_gerak", columns="subjek", values="MAE").reindex(ACT) for s in SC}
fig, ax = plt.subplots(figsize=(11, 4.6)); w = 0.2; x = np.arange(len(ACT))
for i, s in enumerate(SC):
    ax.bar(x + (i - 1.5) * w, piv[s].mean(axis=1), w, yerr=piv[s].std(axis=1), capsize=2, color=COL[s], label=LAB[s],
           error_kw=dict(lw=0.7, alpha=0.6))
ax.set_xticks(x); ax.set_xticklabels(ACT); ax.set_ylabel("MAE (BPM)"); ax.legend(ncol=4, frameon=False)
ax.set_title("MAE per aktivitas (rata-rata antar subjek; batang error = std antar subjek)")
fig.tight_layout(); fig.savefig(f"{out}/fig_mae_per_aktivitas.png", dpi=150); plt.close(fig)
# 2) Perbaikan filter vs baseline per aktivitas
fig, ax = plt.subplots(figsize=(11, 4.2)); w = 0.26
for i, s in enumerate(SC[1:]):
    d = (piv[s].mean(axis=1) - piv["A_baseline"].mean(axis=1))
    ax.bar(x + (i - 1) * w, d, w, color=COL[s], label=LAB[s])
ax.axhline(0, color="k", lw=0.8); ax.set_xticks(x); ax.set_xticklabels(ACT)
ax.set_ylabel("Selisih MAE vs baseline (BPM)\n(negatif = lebih baik)"); ax.legend(ncol=3, frameon=False)
ax.set_title("Di aktivitas mana filter adaptif membantu?")
fig.tight_layout(); fig.savefig(f"{out}/fig_perbaikan_vs_baseline.png", dpi=150); plt.close(fig)
# 3) MAE per subjek
fig, ax = plt.subplots(figsize=(11, 4.2)); x2 = np.arange(len(t_sub)); w = 0.2
for i, s in enumerate(SC):
    ax.bar(x2 + (i - 1.5) * w, t_sub[LAB[s]], w, color=COL[s], label=LAB[s])
ax.set_xticks(x2); ax.set_xticklabels(t_sub.index); ax.set_ylabel("MAE (BPM)"); ax.legend(ncol=4, frameon=False)
ax.set_title("MAE keseluruhan per subjek (S5 jauh lebih buruk dari yang lain)")
fig.tight_layout(); fig.savefig(f"{out}/fig_mae_per_subjek.png", dpi=150); plt.close(fig)
# ================= Grafik versi slide PPT (slide 9 dan 10) =================
plt.rcParams.update({"font.size": 11})
# warna bawaan Office seperti di PPT
BIRU, MERAH, HIJAU, UNGU = "#4F81BD", "#C0504D", "#9BBB59", "#8064A2"


# ---------- Slide 9: MAE keseluruhan per skenario (rata-rata antar 15 subjek) ----------
semua = m[m.level_gerak == "semua"]  # (var baru, tidak mengganggu di atas)
urut = ["A_baseline", "B_LMS", "C_NLMS", "D_RLS"]
nama = ["Baseline", "LMS", "NLMS", "RLS"]
mae = [semua[semua.skenario == s].MAE.mean() for s in urut]

fig, ax = plt.subplots(figsize=(8, 3.6))
bars = ax.bar(nama, mae, width=0.4, color=[BIRU, MERAH, HIJAU, UNGU])
for b, v in zip(bars, mae):
    ax.text(b.get_x() + b.get_width() / 2, v + 0.3, f"{v:.2f}".replace(".", ","), ha="center", va="bottom", fontsize=10)
ax.set_ylim(0, 20); ax.set_yticks(range(0, 21, 2)); ax.yaxis.grid(True, color="k", lw=0.8); ax.set_axisbelow(True)
ax.set_ylabel("MAE (BPM)")
fig.tight_layout(); fig.savefig(f"{out}/grafik_slide9_mae_keseluruhan.png", dpi=200); plt.close(fig)

# ---------- Slide 10: MAE per aktivitas, Baseline vs NLMS (batang horizontal) ----------
ACT = ["sitting", "working", "driving", "lunch", "transisi", "table soccer", "walking", "cycling", "stairs"]
act = m[m.level_gerak != "semua"]
tab = act.pivot_table(index="level_gerak", columns="skenario", values="MAE", aggfunc="mean").reindex(ACT)

fig, ax = plt.subplots(figsize=(8.5, 5.5))
y = range(len(ACT)); h = 0.38
ax.barh([i - h / 2 for i in y], tab["A_baseline"], h, color=BIRU, label="Baseline")
ax.barh([i + h / 2 for i in y], tab["C_NLMS"], h, color=MERAH, label="NLMS")
ax.set_yticks(list(y)); ax.set_yticklabels([a.capitalize() for a in ACT]); ax.invert_yaxis()
ax.set_xlim(0, 40); ax.xaxis.set_ticks_position("top"); ax.xaxis.grid(True, color="k", lw=0.8); ax.set_axisbelow(True)
ax.spines["bottom"].set_visible(False); ax.spines["right"].set_visible(False)
ax.legend(loc="lower center", ncol=2, frameon=False, bbox_to_anchor=(0.5, -0.1))
fig.tight_layout(); fig.savefig(f"{out}/grafik_slide10_mae_per_aktivitas.png", dpi=200); plt.close(fig)


print("Grafik slide PPT: grafik_slide9_mae_keseluruhan.png, grafik_slide10_mae_per_aktivitas.png")
print(t_all.to_string(index=False)); print(); print(t_no5.to_string(index=False)); print(); print(t_act)