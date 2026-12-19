import os
import warnings
warnings.filterwarnings("ignore")

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns

from sklearn.pipeline import Pipeline
from sklearn.impute import SimpleImputer
from sklearn.preprocessing import RobustScaler, label_binarize
from sklearn.ensemble import RandomForestClassifier
from sklearn.inspection import permutation_importance
from sklearn.metrics import accuracy_score, f1_score, roc_auc_score, cohen_kappa_score

SEED = 42
np.random.seed(SEED)

DATA_PATH = r"C:\bidsleep_veri\bidsleep_prepared.csv.gz"
OUT_DIR = r"C:\bidsleep_veri\outputs"
FIG_DIR = r"C:\bidsleep_veri\figures"
META_COLS = {"subject_id", "night_id", "epoch", "label", "stage", "split"}

df = pd.read_csv(DATA_PATH)
feature_cols = [c for c in df.columns if c not in META_COLS]

train_df = df[df["split"] == "train"].copy()
test_df  = df[df["split"] == "test"].copy()

X_train, y_train = train_df[feature_cols], train_df["label"].values
X_test,  y_test  = test_df[feature_cols],  test_df["label"].values

def eval_pipe(pipe, X_te, y_te):
    y_pred = pipe.predict(X_te)
    y_prob = pipe.predict_proba(X_te)
    y_bin = label_binarize(y_te, classes=[0, 1, 2, 3, 4])
    return {
        "Accuracy": round(accuracy_score(y_te, y_pred), 4),
        "Macro_F1": round(f1_score(y_te, y_pred, average="macro", zero_division=0), 4),
        "Macro_ROC_AUC": round(roc_auc_score(y_bin, y_prob, average="macro", multi_class="ovr"), 4),
        "Cohens_Kappa": round(cohen_kappa_score(y_te, y_pred), 4)
    }

# ==============================================================================
# 1. SPEARMAN KORELASYON ANALİZİ VE GEREKSİZ ÖZELLİK ELEME (|r| > 0.90)
# ==============================================================================
# Sızıntısız: Korelasyon matrisi yalnızca train kümesinden hesaplanır
corr_matrix = X_train.corr(method="spearman").abs()
upper = corr_matrix.where(np.triu(np.ones(corr_matrix.shape), k=1).astype(bool))
to_drop = [col for col in upper.columns if any(upper[col] > 0.90)]
pruned_cols = [c for c in feature_cols if c not in to_drop]

print(f"Toplam Özellik: {len(feature_cols)} | Yüksek Korelasyonlu Elenen (|r|>0.90): {len(to_drop)} | Kalan: {len(pruned_cols)}")
print("Elenen Özellikler:", to_drop)

pruning_rows = []
for name, cols in [
    (f"All Engineered Features (n={len(feature_cols)})", feature_cols),
    (f"Correlation-Pruned Features (n={len(pruned_cols)})", pruned_cols)
]:
    rf_pipe = Pipeline([
        ("imputer", SimpleImputer(strategy="median")),
        ("scaler", RobustScaler()),
        ("clf", RandomForestClassifier(
            n_estimators=200, max_depth=12, min_samples_leaf=10,
            class_weight="balanced_subsample", random_state=SEED, n_jobs=-1
        ))
    ])
    rf_pipe.fit(X_train[cols].values, y_train)
    metrics = eval_pipe(rf_pipe, X_test[cols].values, y_test)
    metrics["Feature_Subset"] = name
    pruning_rows.append(metrics)
    if len(cols) == len(pruned_cols):
        best_pruned_pipe = rf_pipe

df_pruning = pd.DataFrame(pruning_rows)[["Feature_Subset", "Accuracy", "Macro_F1", "Macro_ROC_AUC", "Cohens_Kappa"]]
df_pruning.to_csv(os.path.join(OUT_DIR, "table_advisor_pruning.csv"), index=False)
print("\n--- KORELASYON ELEME KARŞILAŞTIRMASI (Test Kümesi - Random Forest) ---")
print(df_pruning.to_string(index=False))

# ==============================================================================
# 2. TEST KÜMESİ ÜZERİNDE PERMÜTASYON ÖNEMİ (Permutation Importance)
# ==============================================================================
perm = permutation_importance(
    best_pruned_pipe, X_test[pruned_cols].values, y_test,
    scoring="f1_macro", n_repeats=10, random_state=SEED, n_jobs=-1
)
df_perm = pd.DataFrame({
    "Feature": pruned_cols,
    "Macro_F1_Drop_Mean": np.round(perm.importances_mean, 5),
    "Macro_F1_Drop_Std": np.round(perm.importances_std, 5)
}).sort_values("Macro_F1_Drop_Mean", ascending=False)

df_perm.to_csv(os.path.join(OUT_DIR, "table_advisor_perm_importance.csv"), index=False)
print("\n--- TEST KÜMESİNDE EN KRİTİK İLK 12 ÖZELLİK (Permutation Macro F1 Düşüşü) ---")
print(df_perm.head(12).to_string(index=False))

# ==============================================================================
# 3. DANIŞMAN SUNUM GRAFİĞİ (600 DPI - 3 PANEL)
# ==============================================================================
plt.rcParams.update({"font.size": 9.5, "axes.titlesize": 10.5, "axes.labelsize": 9.5})
fig, axes = plt.subplots(1, 3, figsize=(16.5, 5.0), dpi=600)

# Panel A: Test Kümesi Permütasyon Önemi (Top 12)
top_perm = df_perm.head(12).iloc[::-1]
axes[0].barh(
    top_perm["Feature"], top_perm["Macro_F1_Drop_Mean"],
    xerr=top_perm["Macro_F1_Drop_Std"], color="#2b5c8f", edgecolor="black", linewidth=0.5, capsize=2
)
axes[0].axvline(0, color="black", linewidth=0.8)
axes[0].set_title("(a) Out-of-Sample Permutation Importance\n(Macro F1 Drop on Unseen Test Subjects)")
axes[0].set_xlabel("Mean Decrease in Macro F1-Score")
axes[0].grid(True, axis="x", linestyle="--", alpha=0.4)

# Panel B: Katılımcılar Arası Dinlenik/Uyku Nabız Farklılıkları
subj_order = sorted(df["subject_id"].unique())
sns.boxplot(
    data=df, x="subject_id", y="hr_mean", order=subj_order,
    palette="viridis", ax=axes[1], showfliers=False
)
axes[1].set_title("(b) Inter-Subject Heart Rate Shift\n(Motivation for Causal Normalization)")
axes[1].set_xlabel("Participant ID")
axes[1].set_ylabel("Heart Rate (bpm)")
axes[1].tick_params(axis="x", rotation=35)
axes[1].grid(True, axis="y", linestyle="--", alpha=0.4)

# Panel C: Katılımcılar Arası Gece Hareketlilik Dağılımı
df["log_enmo"] = np.log10(df["enmo_mean"] + 1e-5)
sns.boxplot(
    data=df, x="subject_id", y="log_enmo", order=subj_order,
    palette="magma", ax=axes[2], showfliers=False
)
axes[2].set_title("(c) Inter-Subject Wrist Activity Variance\n(Domain Shift Across Participants)")
axes[2].set_xlabel("Participant ID")
axes[2].set_ylabel("log10(ENMO + 1e-5) [g]")
axes[2].tick_params(axis="x", rotation=35)
axes[2].grid(True, axis="y", linestyle="--", alpha=0.4)

plt.tight_layout()
out_fig = os.path.join(FIG_DIR, "fig_advisor_analysis.png")
plt.savefig(out_fig, dpi=600, bbox_inches="tight")
plt.close()
print(f"\nDanışman sunum grafiği kaydedildi: {out_fig}")
