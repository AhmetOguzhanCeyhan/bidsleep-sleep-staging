import os
import warnings
warnings.filterwarnings("ignore")

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns

import torch
import torch.nn as nn
from torch.utils.data import TensorDataset, DataLoader

from sklearn.pipeline import Pipeline
from sklearn.impute import SimpleImputer
from sklearn.preprocessing import RobustScaler, label_binarize
from sklearn.feature_selection import mutual_info_classif
from sklearn.linear_model import LogisticRegression
from sklearn.neighbors import KNeighborsClassifier
from sklearn.ensemble import RandomForestClassifier
from xgboost import XGBClassifier
from sklearn.utils.class_weight import compute_sample_weight, compute_class_weight
from sklearn.metrics import (
    accuracy_score, f1_score, precision_score, recall_score,
    roc_auc_score, cohen_kappa_score, confusion_matrix,
    classification_report, roc_curve, auc
)

SEED = 42
np.random.seed(SEED)
torch.manual_seed(SEED)
if torch.cuda.is_available():
    torch.cuda.manual_seed_all(SEED)

DEVICE = torch.device("cuda" if torch.cuda.is_available() else "cpu")
print(f"Hesaplama Cihazı: {DEVICE}")

DATA_PATH = r"C:\bidsleep_veri\bidsleep_prepared.csv.gz"
OUT_DIR = r"C:\bidsleep_veri\outputs"
FIG_DIR = r"C:\bidsleep_veri\figures"

STAGE_NAMES = ["Wake", "N1", "N2", "N3", "REM"]
N_CLASSES = 5
META_COLS = {"subject_id", "night_id", "epoch", "label", "stage", "split"}

df = pd.read_csv(DATA_PATH)
feature_cols = [c for c in df.columns if c not in META_COLS]

# Eski 16 temel özellik (Ablation kıyaslaması için)
baseline_cols = [
    c for c in [
        "enmo_mean", "enmo_std", "enmo_max", "enmo_iqr",
        "angle_z_mean", "angle_z_std", "still_ratio", "act_count_sum",
        "hr_mean", "hr_std", "hr_min", "hr_max",
        "hr_diff_prev", "hr_diff_next", "enmo_roll5_mean", "night_progress"
    ] if c in feature_cols
]

train_df = df[df["split"] == "train"].copy()
val_df   = df[df["split"] == "val"].copy()
test_df  = df[df["split"] == "test"].copy()

X_train, y_train = train_df[feature_cols].values, train_df["label"].values
X_val,   y_val   = val_df[feature_cols].values,   val_df["label"].values
X_test,  y_test  = test_df[feature_cols].values,  test_df["label"].values

def evaluate_predictions(y_true, y_pred, y_prob):
    y_true_bin = label_binarize(y_true, classes=[0, 1, 2, 3, 4])
    return {
        "Accuracy": round(accuracy_score(y_true, y_pred), 4),
        "Macro_F1": round(f1_score(y_true, y_pred, average="macro", zero_division=0), 4),
        "Weighted_F1": round(f1_score(y_true, y_pred, average="weighted", zero_division=0), 4),
        "Macro_Precision": round(precision_score(y_true, y_pred, average="macro", zero_division=0), 4),
        "Macro_Recall": round(recall_score(y_true, y_pred, average="macro", zero_division=0), 4),
        "Macro_ROC_AUC": round(roc_auc_score(y_true_bin, y_prob, average="macro", multi_class="ovr"), 4),
        "Cohens_Kappa": round(cohen_kappa_score(y_true, y_pred), 4)
    }

# ==============================================================================
# 0. DANIŞMAN HOCAYA SUNUM: ABLATION STUDY (16 Temel vs. 42 Mühendislik Özelliği)
# ==============================================================================
sample_weights_train = compute_sample_weight(class_weight="balanced", y=y_train)
ablation_rows = []

for label_set, cols in [("Baseline Features (n=16)", baseline_cols), (f"Engineered Features (n={len(feature_cols)})", feature_cols)]:
    pipe_ab = Pipeline([
        ("imputer", SimpleImputer(strategy="median")),
        ("scaler", RobustScaler()),
        ("clf", XGBClassifier(
            n_estimators=200, max_depth=5, learning_rate=0.05,
            subsample=0.8, colsample_bytree=0.8,
            eval_metric="mlogloss", random_state=SEED, n_jobs=-1
        ))
    ])
    pipe_ab.fit(train_df[cols].values, y_train, clf__sample_weight=sample_weights_train)
    p_pred = pipe_ab.predict(test_df[cols].values)
    p_prob = pipe_ab.predict_proba(test_df[cols].values)
    res = evaluate_predictions(y_test, p_pred, p_prob)
    res["Feature_Set"] = label_set
    ablation_rows.append(res)

df_ablation = pd.DataFrame(ablation_rows)[["Feature_Set", "Accuracy", "Macro_F1", "Macro_ROC_AUC", "Cohens_Kappa"]]
df_ablation.to_csv(os.path.join(OUT_DIR, "table_fe_ablation.csv"), index=False)
print("\n--- FEATURE ENGINEERING ABLATION STUDY (Test Kümesi) ---")
print(df_ablation.to_string(index=False))

# Mutual Information (Bilgi Kazancı) Sıralaması
imp_only = SimpleImputer(strategy="median")
X_tr_imp = imp_only.fit_transform(X_train)
mi_scores = mutual_info_classif(X_tr_imp, y_train, random_state=SEED)
df_mi = pd.DataFrame({"Feature": feature_cols, "Mutual_Information": np.round(mi_scores, 4)}).sort_values("Mutual_Information", ascending=False)
df_mi.to_csv(os.path.join(OUT_DIR, "table_fe_ranking.csv"), index=False)
print("\n--- EN YÜKSEK BİLGİ KAZANCINA SAHİP İLK 12 ÖZELLİK ---")
print(df_mi.head(12).to_string(index=False))

# ==============================================================================
# 1. YAPAY SİNİR AĞI (ANN) MİMARİ VE HİPERPARAMETRE DENEYLERİ
# ==============================================================================
ann_prep = Pipeline([
    ("imputer", SimpleImputer(strategy="median")),
    ("scaler", RobustScaler())
])
X_train_sc = ann_prep.fit_transform(X_train)
X_val_sc   = ann_prep.transform(X_val)
X_test_sc  = ann_prep.transform(X_test)

class SleepMLP(nn.Module):
    def __init__(self, in_features, hidden_dims, dropout=0.3, activation="relu"):
        super().__init__()
        layers = []
        prev_dim = in_features
        act_cls = nn.GELU if activation == "gelu" else nn.ReLU
        for h in hidden_dims:
            layers.append(nn.Linear(prev_dim, h))
            layers.append(nn.BatchNorm1d(h))
            layers.append(act_cls())
            layers.append(nn.Dropout(dropout))
            prev_dim = h
        layers.append(nn.Linear(prev_dim, N_CLASSES))
        self.net = nn.Sequential(*layers)

    def forward(self, x):
        return self.net(x)

class_weights = compute_class_weight(class_weight="balanced", classes=np.arange(N_CLASSES), y=y_train)
class_weights_tensor = torch.tensor(class_weights, dtype=torch.float32).to(DEVICE)

def train_ann_config(cfg, epochs=35, batch_size=256):
    torch.manual_seed(SEED)
    model = SleepMLP(
        in_features=X_train_sc.shape[1],
        hidden_dims=cfg["hidden_dims"],
        dropout=cfg["dropout"],
        activation=cfg["activation"]
    ).to(DEVICE)

    criterion = nn.CrossEntropyLoss(weight=class_weights_tensor)
    optimizer = torch.optim.AdamW(model.parameters(), lr=cfg["lr"], weight_decay=cfg["weight_decay"])

    train_loader = DataLoader(
        TensorDataset(torch.tensor(X_train_sc, dtype=torch.float32), torch.tensor(y_train, dtype=torch.long)),
        batch_size=batch_size, shuffle=True
    )
    X_val_t = torch.tensor(X_val_sc, dtype=torch.float32).to(DEVICE)

    history = {"train_loss": [], "val_loss": [], "val_macro_f1": []}
    best_val_f1 = -1.0
    best_state = None

    for ep in range(epochs):
        model.train()
        total_loss = 0.0
        for bx, by in train_loader:
            bx, by = bx.to(DEVICE), by.to(DEVICE)
            optimizer.zero_grad()
            out = model(bx)
            loss = criterion(out, by)
            loss.backward()
            optimizer.step()
            total_loss += loss.item() * len(by)

        model.eval()
        with torch.no_grad():
            val_logits = model(X_val_t)
            val_loss = criterion(val_logits, torch.tensor(y_val, dtype=torch.long).to(DEVICE)).item()
            val_probs = torch.softmax(val_logits, dim=1).cpu().numpy()
            val_preds = val_probs.argmax(axis=1)
            val_f1 = f1_score(y_val, val_preds, average="macro", zero_division=0)

        history["train_loss"].append(total_loss / len(X_train_sc))
        history["val_loss"].append(val_loss)
        history["val_macro_f1"].append(val_f1)

        if val_f1 > best_val_f1:
            best_val_f1 = val_f1
            best_state = {k: v.cpu().clone() for k, v in model.state_dict().items()}

    model.load_state_dict(best_state)
    return model, history, best_val_f1

ann_configs = [
    {"name": "ANN-1 (Shallow 64-32, ReLU)",      "hidden_dims": [64, 32],       "dropout": 0.2, "lr": 1e-3, "weight_decay": 1e-4, "activation": "relu"},
    {"name": "ANN-2 (Medium 128-64-32, ReLU)",   "hidden_dims": [128, 64, 32],  "dropout": 0.3, "lr": 1e-3, "weight_decay": 1e-4, "activation": "relu"},
    {"name": "ANN-3 (Deep 256-128-64, GELU)",    "hidden_dims": [256, 128, 64], "dropout": 0.3, "lr": 5e-4, "weight_decay": 1e-3, "activation": "gelu"},
    {"name": "ANN-4 (High-Reg 128-64, GELU)",    "hidden_dims": [128, 64],      "dropout": 0.4, "lr": 5e-4, "weight_decay": 1e-2, "activation": "gelu"},
]

print("\n--- YSA (ANN) Mimari ve Hiperparametre Deneyleri (Validation Kümesi) ---")
ann_exp_rows = []
ann_histories = {}
best_ann_model = None
best_ann_name = ""
best_overall_val_f1 = -1.0

for cfg in ann_configs:
    model, hist, val_f1 = train_ann_config(cfg)
    ann_histories[cfg["name"]] = hist

    model.eval()
    with torch.no_grad():
        val_probs = torch.softmax(model(torch.tensor(X_val_sc, dtype=torch.float32).to(DEVICE)), dim=1).cpu().numpy()
        val_preds = val_probs.argmax(axis=1)
    metrics = evaluate_predictions(y_val, val_preds, val_probs)

    ann_exp_rows.append({
        "Configuration": cfg["name"],
        "Layers": str(cfg["hidden_dims"]),
        "Activation": cfg["activation"].upper(),
        "Dropout": cfg["dropout"],
        "LR": cfg["lr"],
        "Val_Accuracy": metrics["Accuracy"],
        "Val_Macro_F1": metrics["Macro_F1"],
        "Val_ROC_AUC": metrics["Macro_ROC_AUC"]
    })
    print(f"{cfg['name']:32s} -> Val Acc: {metrics['Accuracy']:.4f} | Val Macro F1: {metrics['Macro_F1']:.4f} | Val AUC: {metrics['Macro_ROC_AUC']:.4f}")

    if metrics["Macro_F1"] > best_overall_val_f1:
        best_overall_val_f1 = metrics["Macro_F1"]
        best_ann_model = model
        best_ann_name = cfg["name"]

pd.DataFrame(ann_exp_rows).to_csv(os.path.join(OUT_DIR, "table2_ann_experiments.csv"), index=False)

# ==============================================================================
# 2. 5 FARKLI ALGORİTMA AİLESİ KARŞILAŞTIRMASI (42 ÖZELLİK)
# ==============================================================================
pipelines = {
    "1. Logistic Regression (Linear)": Pipeline([
        ("imputer", SimpleImputer(strategy="median")),
        ("scaler", RobustScaler()),
        ("clf", LogisticRegression(max_iter=1000, class_weight="balanced", C=1.0, random_state=SEED))
    ]),
    "2. K-Nearest Neighbors (Instance)": Pipeline([
        ("imputer", SimpleImputer(strategy="median")),
        ("scaler", RobustScaler()),
        ("clf", KNeighborsClassifier(n_neighbors=25, weights="distance", n_jobs=-1))
    ]),
    "3. Random Forest (Bagging)": Pipeline([
        ("imputer", SimpleImputer(strategy="median")),
        ("scaler", RobustScaler()),
        ("clf", RandomForestClassifier(
            n_estimators=200, max_depth=12, min_samples_leaf=10,
            class_weight="balanced_subsample", random_state=SEED, n_jobs=-1
        ))
    ]),
    "4. XGBoost (Gradient Boosting)": Pipeline([
        ("imputer", SimpleImputer(strategy="median")),
        ("scaler", RobustScaler()),
        ("clf", XGBClassifier(
            n_estimators=200, max_depth=5, learning_rate=0.05,
            subsample=0.8, colsample_bytree=0.8,
            eval_metric="mlogloss", random_state=SEED, n_jobs=-1
        ))
    ])
}

print("\n--- 5 Farklı Algoritma Ailesi Test Kümesi Performansı (42 Özellik) ---")
comparison_rows = []
test_predictions = {}
test_probabilities = {}

for model_name, pipe in pipelines.items():
    if "XGBoost" in model_name:
        pipe.fit(X_train, y_train, clf__sample_weight=sample_weights_train)
    else:
        pipe.fit(X_train, y_train)

    y_pred = pipe.predict(X_test)
    y_prob = pipe.predict_proba(X_test)

    test_predictions[model_name] = y_pred
    test_probabilities[model_name] = y_prob

    m = evaluate_predictions(y_test, y_pred, y_prob)
    m["Model_Family"] = model_name
    comparison_rows.append(m)
    print(f"{model_name:35s} -> Acc: {m['Accuracy']:.4f} | Macro F1: {m['Macro_F1']:.4f} | AUC: {m['Macro_ROC_AUC']:.4f} | Kappa: {m['Cohens_Kappa']:.4f}")

best_ann_model.eval()
with torch.no_grad():
    ann_test_probs = torch.softmax(
        best_ann_model(torch.tensor(X_test_sc, dtype=torch.float32).to(DEVICE)), dim=1
    ).cpu().numpy()
    ann_test_preds = ann_test_probs.argmax(axis=1)

ann_label = f"5. {best_ann_name} (Neural Net)"
test_predictions[ann_label] = ann_test_preds
test_probabilities[ann_label] = ann_test_probs

m_ann = evaluate_predictions(y_test, ann_test_preds, ann_test_probs)
m_ann["Model_Family"] = ann_label
comparison_rows.append(m_ann)
print(f"{ann_label:35s} -> Acc: {m_ann['Accuracy']:.4f} | Macro F1: {m_ann['Macro_F1']:.4f} | AUC: {m_ann['Macro_ROC_AUC']:.4f} | Kappa: {m_ann['Cohens_Kappa']:.4f}")

cols_order = ["Model_Family", "Accuracy", "Macro_F1", "Weighted_F1", "Macro_Precision", "Macro_Recall", "Macro_ROC_AUC", "Cohens_Kappa"]
table3 = pd.DataFrame(comparison_rows)[cols_order]
table3.to_csv(os.path.join(OUT_DIR, "table3_model_comparison.csv"), index=False)

best_model_name = table3.sort_values("Macro_F1", ascending=False).iloc[0]["Model_Family"]
rep_dict = classification_report(y_test, test_predictions[best_model_name], target_names=STAGE_NAMES, output_dict=True, zero_division=0)
table4 = pd.DataFrame(rep_dict).transpose().round(4)
table4.to_csv(os.path.join(OUT_DIR, "table4_per_class_report.csv"))

# ==============================================================================
# 3. 600 DPI YÜKSEK ÇÖZÜNÜRLÜKLÜ GRAFİKLER (ŞEKİL 2, ŞEKİL 3, ŞEKİL 4)
# ==============================================================================
plt.rcParams.update({"font.size": 10, "axes.titlesize": 11, "axes.labelsize": 10})

# ŞEKİL 2: ANN Öğrenme Eğrileri
fig, axes = plt.subplots(1, 2, figsize=(13, 4.8), dpi=600)
colors = ["#1f77b4", "#ff7f0e", "#2ca02c", "#d62728"]
for (cfg_name, hist), col in zip(ann_histories.items(), colors):
    ep_range = range(1, len(hist["val_loss"]) + 1)
    axes[0].plot(ep_range, hist["val_loss"], label=cfg_name, color=col, linewidth=1.8)
    axes[1].plot(ep_range, hist["val_macro_f1"], label=cfg_name, color=col, linewidth=1.8)

axes[0].set_title("(a) Validation Cross-Entropy Loss Across ANN Architectures")
axes[0].set_xlabel("Epoch")
axes[0].set_ylabel("Weighted Cross-Entropy Loss")
axes[0].grid(True, linestyle="--", alpha=0.4)
axes[0].legend(fontsize=8.5)

axes[1].set_title("(b) Validation Macro F1-Score Trajectory")
axes[1].set_xlabel("Epoch")
axes[1].set_ylabel("Macro F1-Score")
axes[1].grid(True, linestyle="--", alpha=0.4)
axes[1].legend(fontsize=8.5)

plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig2_ann_learning_curves.png"), dpi=600, bbox_inches="tight")
plt.close()

# ŞEKİL 3: Karmaşıklık Matrisleri
fig, axes = plt.subplots(1, 2, figsize=(12, 4.8), dpi=600)
for ax, m_name in zip(axes, ["4. XGBoost (Gradient Boosting)", ann_label]):
    cm = confusion_matrix(y_test, test_predictions[m_name], normalize="true") * 100
    sns.heatmap(cm, annot=True, fmt=".1f", cmap="Blues", cbar=True, xticklabels=STAGE_NAMES, yticklabels=STAGE_NAMES, ax=ax, vmin=0, vmax=100)
    ax.set_title(f"{m_name}\nNormalized Confusion Matrix (%)")
    ax.set_xlabel("Predicted Sleep Stage")
    ax.set_ylabel("True Sleep Stage (Expert EEG)")

plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig3_confusion_matrices.png"), dpi=600, bbox_inches="tight")
plt.close()

# ŞEKİL 4: ROC Eğrileri ve En Önemli İlk 15 Özellik
fig, axes = plt.subplots(1, 2, figsize=(13.5, 5.2), dpi=600)
y_test_bin = label_binarize(y_test, classes=[0, 1, 2, 3, 4])
y_prob_best = test_probabilities[best_model_name]
stage_colors = ["#4C72B0", "#DD8452", "#55A868", "#C44E52", "#8172B3"]

for i, (st_name, col) in enumerate(zip(STAGE_NAMES, stage_colors)):
    fpr, tpr, _ = roc_curve(y_test_bin[:, i], y_prob_best[:, i])
    axes[0].plot(fpr, tpr, color=col, lw=1.8, label=f"{st_name} (AUC = {auc(fpr, tpr):.3f})")

axes[0].plot([0, 1], [0, 1], "k--", lw=1, alpha=0.6)
axes[0].set_title(f"(a) One-vs-Rest ROC Curves ({best_model_name.split('(')[0].strip()})")
axes[0].set_xlabel("False Positive Rate")
axes[0].set_ylabel("True Positive Rate")
axes[0].grid(True, linestyle="--", alpha=0.4)
axes[0].legend(loc="lower right", fontsize=9)

xgb_clf = pipelines["4. XGBoost (Gradient Boosting)"].named_steps["clf"]
importances = pd.Series(xgb_clf.feature_importances_, index=feature_cols).sort_values(ascending=True).tail(15)
importances.plot(kind="barh", ax=axes[1], color="#2b5c8f", edgecolor="black", linewidth=0.5)
axes[1].set_title("(b) Top-15 Engineered Features (XGBoost Gain)")
axes[1].set_xlabel("Relative Importance Score")
axes[1].grid(True, axis="x", linestyle="--", alpha=0.4)

plt.tight_layout()
plt.savefig(os.path.join(FIG_DIR, "fig4_roc_and_importance.png"), dpi=600, bbox_inches="tight")
plt.close()

print("\nTüm tablolar (outputs/) ve 600 DPI grafikler (figures/) 42 özellik ile başarıyla güncellendi!")
