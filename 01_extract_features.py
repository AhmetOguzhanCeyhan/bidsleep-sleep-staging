import os, glob
import numpy as np
import pandas as pd
import scipy.io as sio
from scipy.stats import skew, kurtosis

RAW_DIR = r"C:\bidsleep_veri\raw"
OUT_PATH = r"C:\bidsleep_veri\bidsleep_features.csv.gz"

def get_completed_nights(raw_dir):
    label_files = sorted(glob.glob(os.path.join(raw_dir, "**", "labels.mat"), recursive=True))
    completed = []
    for lf in label_files:
        night_dir = os.path.dirname(lf)
        m_path = os.path.join(night_dir, "motion.csv")
        h_path = os.path.join(night_dir, "hr.csv")
        if (os.path.exists(m_path) and not os.path.exists(m_path + ".aria2") and
            os.path.exists(h_path) and not os.path.exists(h_path + ".aria2") and
            not os.path.exists(lf + ".aria2")):
            completed.append(night_dir)
    return completed

def spectral_entropy(sig):
    if len(sig) < 8:
        return np.nan
    s = sig - np.mean(sig)
    psd = np.abs(np.fft.rfft(s))**2
    psd_sum = np.sum(psd)
    if psd_sum <= 1e-12:
        return 0.0
    p = psd / psd_sum
    p = p[p > 0]
    return float(-np.sum(p * np.log2(p)) / np.log2(len(psd)))

def extract_night_features(night_dir):
    night_id = os.path.basename(night_dir)
    subject_id = os.path.basename(os.path.dirname(night_dir))

    mat = sio.loadmat(os.path.join(night_dir, "labels.mat"))
    labels = mat["expert_label"].flatten().astype(int)
    rec_start_str = str(mat["recStart"].flatten()[0]).strip()
    start_ts = pd.Timestamp(rec_start_str).tz_localize("America/New_York").timestamp()

    n_epochs = len(labels)
    epoch_indices = np.arange(n_epochs)
    end_ts = start_ts + n_epochs * 30.0

    # 1. MOTION (50 Hz İvmeölçer -> Biyomekanik & Aktigrafi)
    df_m = pd.read_csv(os.path.join(night_dir, "motion.csv"))
    df_m = df_m[(df_m["Timestamp"] >= start_ts) & (df_m["Timestamp"] < end_ts)].copy()
    df_m["epoch"] = np.floor((df_m["Timestamp"] - start_ts) / 30.0).astype(int)

    vm = np.sqrt(df_m["x"]**2 + df_m["y"]**2 + df_m["z"]**2)
    df_m["enmo"] = np.maximum(0.0, vm - 1.0)
    df_m["jerk"] = np.abs(df_m["enmo"].diff().fillna(0.0))
    df_m["angle_z"] = np.degrees(np.arcsin(np.clip(df_m["z"] / np.maximum(vm, 1e-6), -1.0, 1.0)))
    df_m["angle_x"] = np.degrees(np.arcsin(np.clip(df_m["x"] / np.maximum(vm, 1e-6), -1.0, 1.0)))
    df_m["is_still"] = (df_m["enmo"] < 0.02).astype(float)
    df_m["act_count"] = (df_m["enmo"] > 0.015).astype(float)

    def agg_motion(g):
        e = g["enmo"].values
        az = g["angle_z"].values
        ax = g["angle_x"].values
        jk = g["jerk"].values
        if len(e) == 0:
            return pd.Series(dtype=float)
        q25, q75 = np.percentile(e, [25, 75])
        return pd.Series({
            "enmo_mean": np.mean(e),
            "enmo_std": np.std(e),
            "enmo_max": np.max(e),
            "enmo_iqr": q75 - q25,
            "enmo_skew": float(skew(e)) if len(e) > 3 and np.std(e) > 1e-8 else 0.0,
            "enmo_kurt": float(kurtosis(e)) if len(e) > 3 and np.std(e) > 1e-8 else 0.0,
            "jerk_mean": np.mean(jk),
            "jerk_max": np.max(jk),
            "act_count_sum": np.sum(g["act_count"].values),
            "still_ratio": np.mean(g["is_still"].values),
            "angle_z_mean": np.mean(az),
            "angle_z_std": np.std(az),
            "angle_x_mean": np.mean(ax),
            "angle_x_std": np.std(ax),
            "spec_entropy": spectral_entropy(e)
        })

    m_agg = df_m.groupby("epoch", group_keys=False).apply(agg_motion)

    # 2. HEART RATE (Nabız -> Otonom Sinir Sistemi & HRV Vekilleri)
    df_h = pd.read_csv(os.path.join(night_dir, "hr.csv"), header=None, names=["Timestamp", "hr"])
    df_h = df_h[(df_h["Timestamp"] >= start_ts) & (df_h["Timestamp"] < end_ts)].copy()
    df_h["epoch"] = np.floor((df_h["Timestamp"] - start_ts) / 30.0).astype(int)

    def agg_hr(g):
        h = g["hr"].values
        if len(h) == 0:
            return pd.Series(dtype=float)
        diffs = np.diff(h) if len(h) > 1 else np.array([0.0])
        slope = np.polyfit(np.arange(len(h)), h, 1)[0] if len(h) > 1 else 0.0
        return pd.Series({
            "hr_mean": np.mean(h),
            "hr_std": np.std(h),
            "hr_min": np.min(h),
            "hr_max": np.max(h),
            "hr_range": np.max(h) - np.min(h),
            "hr_rmssd": float(np.sqrt(np.mean(diffs**2))),
            "hr_sdsd": float(np.std(diffs)),
            "hr_pnn2": float(np.mean(np.abs(diffs) > 2.0)),
            "hr_slope": float(slope)
        })

    h_agg = df_h.groupby("epoch", group_keys=False).apply(agg_hr)

    # 3. ZAMANSAL & SİRKADİYEN ÖZELLİKLER
    df_night = pd.DataFrame({
        "subject_id": subject_id,
        "night_id": f"{subject_id}_{night_id}",
        "epoch": epoch_indices,
        "label": labels
    }).set_index("epoch")

    df_night = df_night.join(m_agg).join(h_agg).reset_index()

    df_night["posture_shift_z"] = df_night["angle_z_mean"].diff(1).abs()
    df_night["posture_shift_x"] = df_night["angle_x_mean"].diff(1).abs()

    moved = (df_night["enmo_max"].fillna(0) > 0.05).astype(int)
    immobility_counter = []
    cnt = 0
    for m in moved:
        cnt = 0 if m == 1 else cnt + 1
        immobility_counter.append(cnt)
    df_night["epochs_since_movement"] = immobility_counter

    past_hr_med = df_night["hr_mean"].rolling(60, min_periods=1).median()
    past_hr_std = df_night["hr_mean"].rolling(60, min_periods=5).std().fillna(df_night["hr_std"])
    df_night["hr_rel_past30m"] = df_night["hr_mean"] - past_hr_med
    df_night["hr_zscore_causal"] = (df_night["hr_mean"] - past_hr_med) / np.maximum(past_hr_std, 1.0)

    for w in [5, 11, 21]:
        df_night[f"enmo_roll{w}_mean"] = df_night["enmo_mean"].rolling(w, center=True, min_periods=1).mean()
        df_night[f"enmo_roll{w}_std"]  = df_night["enmo_mean"].rolling(w, center=True, min_periods=1).std()
        df_night[f"hr_roll{w}_mean"]   = df_night["hr_mean"].rolling(w, center=True, min_periods=1).mean()

    df_night["hr_diff_prev"] = df_night["hr_mean"].diff(1)
    df_night["hr_diff_next"] = df_night["hr_mean"].diff(-1)

    elapsed_hours = (df_night["epoch"] * 30.0) / 3600.0
    df_night["elapsed_hours"] = elapsed_hours
    df_night["night_progress"] = df_night["epoch"] / max(n_epochs, 1)
    df_night["ultradian_sin"] = np.sin(2 * np.pi * elapsed_hours / 1.5)
    df_night["ultradian_cos"] = np.cos(2 * np.pi * elapsed_hours / 1.5)

    return df_night

if __name__ == "__main__":
    nights = get_completed_nights(RAW_DIR)
    kisiler = sorted({os.path.basename(os.path.dirname(nd)) for nd in nights})
    print(f"Tamamlanmış Katılımcı: {len(kisiler)} | Tamamlanmış Gece: {len(nights)}")

    all_dfs = []
    for idx, nd in enumerate(nights, 1):
        df_n = extract_night_features(nd)
        all_dfs.append(df_n)
        print(f"[{idx}/{len(nights)}] {os.path.basename(os.path.dirname(nd))}/{os.path.basename(nd)} -> {len(df_n)} epoch")

    df_all = pd.concat(all_dfs, ignore_index=True)
    df_all.to_csv(OUT_PATH, index=False, compression="gzip")
    print(f"\nKaydedildi: {OUT_PATH} | Toplam Satır: {len(df_all)} | Özellik Sayısı: {df_all.shape[1]-4}")
