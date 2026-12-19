import os
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from sklearn.model_selection import GroupShuffleSplit

DATA_PATH = r"C:\bidsleep_veri\bidsleep_features.csv.gz"
OUT_DIR = r"C:\bidsleep_veri\outputs"
FIG_DIR = r"C:\bidsleep_veri\figures"

STAGE_NAMES = {0: "Wake", 1: "N1", 2: "N2", 3: "N3", 4: "REM"}
STAGE_ORDER = ["Wake", "N1", "N2", "N3", "REM"]
META_COLS = {"subject_id", "night_id", "epoch", "label", "stage", "split"}

df = pd.read_csv(DATA_PATH)
print(f"Ham satır sayısı: {len(df)}")

# 1. Skorlanmamış (5) etiketleri temizle
df = df[df["label"].isin([0, 1, 2, 3, 4])].copy()
df["stage"] = df["label"].map(STAGE_NAMES)

feature_cols = [c for c in df.columns if c not in META_COLS]
print(f"Temizlenmiş satır: {len(df)} | Katılımcı: {df['subject_id'].nunique()} | Gece: {df['night_id'].nunique()} | Özellik Sayısı: {len(feature_cols)}")

# 2. Kişi Bazlı (Subject-Independent) Sızıntısız Train / Val / Test Ayrımı
gss_test = GroupShuffleSplit(n_splits=1, test_size=0.20, random_state=42)
train_val_idx, test_idx = next(gss_test.split(df, df["label"], groups=df["subject_id"]))

df_train_val = df.iloc[train_val_idx].copy()
gss_val = GroupShuffleSplit(n_splits=1, test_size=0.25, random_state=42)
train_idx, val_idx = next(gss_val.split(df_train_val, df_train_val["label"], groups=df_train_val["subject_id"]))

df["split"] = "train"
df.iloc[train_val_idx[val_idx], df.columns.get_loc("split")] = "val"
df.iloc[test_idx, df.columns.get_loc("split")] = "test"

print("\n--- Kişi Bazlı Sızıntısız Veri Bölünmesi ---")
for sp in ["train", "val", "test"]:
    sub_df = df[df["split"] == sp]
    kisiler = sorted(sub_df["subject_id"].unique())
    print(f"{sp.upper():5s} -> Katılımcı ({len(kisiler)}): {kisiler} | Gece: {sub_df['night_id'].nunique()} | Epoch: {len(sub_df)} (%{len(sub_df)/len(df)*100:.1f})")

df.to_csv(r"C:\bidsleep_veri\bidsleep_prepared.csv.gz", index=False, compression="gzip")

# 3. TABLO 1: Uyku Evrelerine Göre Seçili Fizyolojik Özellik Özeti
summary_rows = []
for st_id, st_name in STAGE_NAMES.items():
    sub = df[df["label"] == st_id]
    summary_rows.append({
        "Sleep Stage": st_name,
        "Epochs (n)": len(sub),
        "Share (%)": round(len(sub) / len(df) * 100, 2),
        "ENMO Mean (g)": f"{sub['enmo_mean'].mean():.4f} ± {sub['enmo_mean'].std():.4f}",
        "Still Ratio": f"{sub['still_ratio'].mean():.3f} ± {sub['still_ratio'].std():.3f}",
        "Immobility (ep)": f"{sub['epochs_since_movement'].mean():.1f} ± {sub['epochs_since_movement'].std():.1f}",
        "HR Mean (bpm)": f"{sub['hr_mean'].mean():.1f} ± {sub['hr_mean'].std():.1f}",
        "HR RMSSD (bpm)": f"{sub['hr_rmssd'].mean():.2f} ± {sub['hr_rmssd'].std():.2f}",
    })
table1 = pd.DataFrame(summary_rows)
table1.to_csv(os.path.join(OUT_DIR, "table1_dataset_summary.csv"), index=False)
print("\n--- TABLO 1: Veri Seti ve Fizyolojik Özellik Özeti ---")
print(table1.to_string(index=False))

# 4. ŞEKİL 1: Sınıf Dengesizliği ve Yeni Türetilen Özelliklerin Ayrıştırıcılığı (600 DPI)
plt.rcParams.update({"font.size": 10, "axes.titlesize": 11, "axes.labelsize": 10})
fig, axes = plt.subplots(1, 3, figsize=(15.5, 4.6), dpi=600)
palette = ["#4C72B0", "#DD8452", "#55A868", "#C44E52", "#8172B3"]

split_counts = df.groupby(["stage", "split"]).size().unstack(fill_value=0).reindex(STAGE_ORDER)[["train", "val", "test"]]
split_counts.plot(kind="bar", stacked=True, ax=axes[0], color=["#2b5c8f", "#6baed6", "#bdd7e7"], edgecolor="black", linewidth=0.5)
axes[0].set_title("(a) Sleep Stage Distribution by Split")
axes[0].set_xlabel("Sleep Stage (AASM)")
axes[0].set_ylabel("Number of 30-s Epochs")
axes[0].tick_params(axis="x", rotation=0)
axes[0].legend(title="Split", frameon=True)

sns.boxplot(data=df, x="stage", y="hr_rel_past30m", hue="stage", order=STAGE_ORDER, palette=palette, ax=axes[1], showfliers=False, legend=False)
axes[1].axhline(0, color="black", linestyle="--", linewidth=0.8, alpha=0.6)
axes[1].set_title("(b) Causal Relative Heart Rate (bpm)")
axes[1].set_xlabel("Sleep Stage (AASM)")
axes[1].set_ylabel("HR - Past 30-min Median (bpm)")

sns.boxplot(data=df, x="stage", y="epochs_since_movement", hue="stage", order=STAGE_ORDER, palette=palette, ax=axes[2], showfliers=False, legend=False)
axes[2].set_title("(c) Continuous Immobility Duration")
axes[2].set_xlabel("Sleep Stage (AASM)")
axes[2].set_ylabel("Epochs Since Last Movement (30s)")

plt.tight_layout()
fig_path = os.path.join(FIG_DIR, "fig1_eda_distribution.png")
plt.savefig(fig_path, dpi=600, bbox_inches="tight")
plt.close()
print(f"\nŞekil 1 güncellendi: {fig_path}")
