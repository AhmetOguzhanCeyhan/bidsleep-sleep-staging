# BIDSleep Kişi Bağımsız Uyku Evresi Sınıflandırma

PhysioNet BIDSleep v1.0.0 veri seti üzerinde sızıntısız (`GroupShuffleSplit`) öznitelik mühendisliği, 5 algoritma ailesi kıyaslaması ve rapor üretim betikleri.

- `01_extract_features.py`: 44 fizyolojik ve zamansal öznitelik çıkarımı
- `02_eda_and_split.py`: EDA, kişi bazlı train/val/test bölünmesi
- `03_train_evaluate.py`: Ablation, ANN mimari deneyleri ve model değerlendirme
- `04_advisor_analysis.py`: Korelasyon budama, permütasyon önemi ve varyans analizi
- `05_generate_reports.py`: Rapor 1 ve Rapor 2 `.docx` üretimi

Veri seti: https://physionet.org/content/bidsleep-dataset/1.0.0/
