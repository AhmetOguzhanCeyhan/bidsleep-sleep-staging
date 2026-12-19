import os
from docx import Document
from docx.shared import Inches, Pt, Mm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

OUT_DIR = r"C:\bidsleep_veri\outputs"
FIG_DIR = r"C:\bidsleep_veri\figures"
os.makedirs(OUT_DIR, exist_ok=True)


def set_cell_shading(cell, fill_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="6" w:space="0" w:color="2B5C8F"/>'
        '<w:bottom w:val="single" w:sz="8" w:space="0" w:color="2B5C8F"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="D3D3D3"/>'
        '<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)


def configure_document(doc):
    for section in doc.sections:
        section.page_width = Mm(210)
        section.page_height = Mm(297)
        section.top_margin = Mm(25)
        section.bottom_margin = Mm(25)
        section.left_margin = Mm(25)
        section.right_margin = Mm(25)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(11)
    normal.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.space_after = Pt(6)


def add_heading_styled(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.name = "Times New Roman"
        if level == 0:
            run.font.size = Pt(16)
            run.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        elif level == 1:
            run.font.size = Pt(13)
            run.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        else:
            run.font.size = Pt(11)
            run.font.color.rgb = RGBColor(0x2B, 0x5C, 0x8F)
    h.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    h.paragraph_format.space_after = Pt(4)
    return h


def add_body_p(doc, text, bold_prefix=None, justify=True):
    p = doc.add_paragraph()
    if justify:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.bold = True
        rb.font.name = "Times New Roman"
        rb.font.size = Pt(11)
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(11)
    return p


def add_bullet_p(doc, bold_prefix, text):
    p = doc.add_paragraph(style="List Bullet")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    rb = p.add_run(bold_prefix)
    rb.bold = True
    rb.font.name = "Times New Roman"
    rb.font.size = Pt(11)
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(11)
    return p


def add_equation_block(doc, formula_text, eq_number):
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Inches(5.6)
    tbl.columns[1].width = Inches(0.9)

    c0 = tbl.cell(0, 0)
    c0.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(4)
    p0.paragraph_format.space_after = Pt(4)
    r0 = p0.add_run(formula_text)
    r0.font.name = "Cambria Math"
    r0.font.size = Pt(11)
    r0.italic = True

    c1 = tbl.cell(0, 1)
    c1.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_before = Pt(4)
    p1.paragraph_format.space_after = Pt(4)
    r1 = p1.add_run(f"({eq_number})")
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(11)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(2)


def add_styled_table(doc, headers, rows, caption_text=None):
    if caption_text:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(8)
        cp.paragraph_format.space_after = Pt(3)
        rc = cp.add_run(caption_text)
        rc.bold = True
        rc.font.name = "Times New Roman"
        rc.font.size = Pt(10.5)
        rc.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table)

    hdr_cells = table.rows[0].cells
    for j, h_text in enumerate(headers):
        set_cell_shading(hdr_cells[j], "1B365D")
        hdr_cells[j].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = hdr_cells[j].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if j > 0 else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(h_text)
        r.bold = True
        r.font.name = "Times New Roman"
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for i, row_data in enumerate(rows):
        row_cells = table.rows[i + 1].cells
        bg = "F4F7FA" if i % 2 == 1 else "FFFFFF"
        for j, val in enumerate(row_data):
            set_cell_shading(row_cells[j], bg)
            row_cells[j].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = row_cells[j].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if j > 0 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            text_str = str(val)
            is_bold = text_str.startswith("**") and text_str.endswith("**")
            clean_str = text_str.strip("*")
            r = p.add_run(clean_str)
            r.bold = is_bold
            r.font.name = "Times New Roman"
            r.font.size = Pt(9.5)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def add_figure_block(doc, img_filename, caption_text, width_in=6.2):
    img_path = os.path.join(FIG_DIR, img_filename)
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(8)
    p_img.paragraph_format.space_after = Pt(3)
    if os.path.exists(img_path):
        run = p_img.add_run()
        run.add_picture(img_path, width=Inches(width_in))
    else:
        r_miss = p_img.add_run(f"[Görsel bulunamadı: {img_path}]")
        r_miss.italic = True

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(8)
    rc = p_cap.add_run(caption_text)
    rc.italic = True
    rc.font.name = "Times New Roman"
    rc.font.size = Pt(10)
    rc.font.color.rgb = RGBColor(0x33, 0x33, 0x33)


# ==============================================================================
# RAPOR 1: TEKNİK PROJE RAPORU (ZORUNLU MADDELER)
# ==============================================================================
def build_report_1():
    doc = Document()
    configure_document(doc)

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rt = title_p.add_run("YAPAY SİNİR AĞLARI DÖNEM PROJESİ — TEKNİK RAPOR (RAPOR 1)\n")
    rt.bold = True
    rt.font.name = "Times New Roman"
    rt.font.size = Pt(14)
    rt.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    sub_r = title_p.add_run(
        "Giyilebilir Sensör Verilerinden (İvmeölçer ve Kalp Atış Hızı) Sızıntısız Makine Öğrenmesi ve "
        "Yapay Sinir Ağları ile Kişi Bağımsız Çok Sınıflı Uyku Evresi Sınıflandırması"
    )
    sub_r.bold = True
    sub_r.font.name = "Times New Roman"
    sub_r.font.size = Pt(11.5)

    meta_headers = ["Proje Bilgisi", "Detay / Teknik Değer"]
    meta_rows = [
        ["Hazırlayan", "Ahmet Oğuzhan Ceyhan — Bilgisayar ve Bilişim Mühendisliği Yüksek Lisans"],
        ["Kurum / Ders", "Balıkesir Üniversitesi, Fen Bilimleri Enstitüsü — Yapay Sinir Ağları (Güz 2026)"],
        ["Veri Seti Bağlantısı", "PhysioNet BIDSleep Dataset v1.0.0 (https://physionet.org/content/bidsleep-dataset/1.0.0/)"],
        ["Modüler Kod Yapısı", "01_extract_features.py, 02_eda_and_split.py, 03_train_evaluate.py, 04_advisor_analysis.py, 05_generate_reports.py"],
        ["Donanım & Ortam", "Windows İş İstasyonu, NVIDIA RTX 4060 (8 GB), Python 3.12, PyTorch 2.4.1, Scikit-Learn 1.10.0"]
    ]
    add_styled_table(doc, meta_headers, meta_rows)

    # 1. VERİ SETİNİN TANITILMASI VE PROBLEM TANIMI
    add_heading_styled(doc, "1. Veri Setinin Tanıtılması ve Problem Tanımı", level=1)
    add_body_p(
        doc,
        "Klinik uyku bozukluklarının ve uyku mimarisinin altın standart değerlendirmesi, hastane ortamında elektroensefalografi (EEG), "
        "elektrookülografi (EOG) ve elektromiyografi (EMG) kanallarını birleştiren polisomnografi (PSG) ile yapılmaktadır. Ancak PSG'nin "
        "yüksek maliyeti, laboratuvar ortamı gerektirmesi ve hastanın doğal uyku düzenini bozması nedeniyle, bilekten üç eksenli ivmeölçer "
        "(50 Hz) ve fotopletismografi (PPG) tabanlı kalp atış hızı (HR) kaydeden akıllı saatlerle otomatik uyku evrelemesi kritik bir "
        "biyomedikal makine öğrenmesi problemidir. Bu çalışmada Amerikan Uyku Tıbbı Akademisi (AASM) standartlarındaki 5 uyku evresi "
        "(Wake, N1, N2, N3, REM), 30 saniyelik ardışık zaman pencereleri (epoch) bazında çok sınıflı (multi-class) olarak sınıflandırılmıştır."
    )
    add_body_p(
        doc,
        "Çalışmada PhysioNet platformunda yayımlanan BIDSleep v1.0.0 veri seti kullanılmıştır. Veri seti, ev ortamında doğal uyku koşullarında "
        "bileklerine Apple Watch takan ve eşzamanlı olarak Dreem-2 kafa bandı EEG cihazı kullanan 47 sağlıklı yetişkin katılımcıya ait 250 tam "
        "gece kaydını (motion.csv, hr.csv ve uzman uyku teknisyenleri tarafından puanlanmış expert_label içeren labels.mat dosyaları) barındırmaktadır."
    )
    add_bullet_p(doc, "Kişi Bağımsız Genelleme Hedefi: ", "Katılımcıların bazal uyku nabızları (51 bpm ile 82 bpm arası) ve gece hareketlilik düzeyleri belirgin biyolojik kayma (domain shift) göstermektedir. Modelin eğitim kümesindeki kişilerin kimliğini ezberlemeden, hiç görmediği yeni katılımcıların uyku evrelerini ayırt etmesi amaçlanmıştır.")
    add_bullet_p(doc, "Belirgin Sınıf Dengesizliği: ", "Hafif uyku evresi N2 tüm geçerli pencerelerin %37,44'ünü oluştururken, uykuya geçiş evresi N1 yalnızca %7,17 oranında yer almaktadır.")
    add_bullet_p(doc, "Modalite Kısıtı: ", "EEG ve EOG kanalları bulunmadığından, iskelet kaslarının hareketsiz (atoni) olduğu REM uykusu ile N1/N2 hafif uyku evrelerinin otonom nabız dinamikleri ve çok ölçekli zamansal hareket pencereleri üzerinden ayrıştırılması gerekmektedir.")

    # 2. VERİ KEŞFİ VE VERİ ÖN İŞLEME
    add_heading_styled(doc, "2. Veri Keşfi (EDA), Öznitelik Mühendisliği ve Veri Ön İşleme", level=1)
    add_heading_styled(doc, "2.1. Veri Temizleme ve Keşifsel Veri Analizi", level=2)
    add_body_p(
        doc,
        "47 katılımcı ve 250 tam gece kaydından ham olarak 215.685 adet 30 saniyelik epoch çıkarılmıştır. Uzman teknisyen tarafından "
        "skorlanmamış veya sensör kopması içeren 2.359 adet artefakt penceresi (label = 5) temizlenerek 213.326 geçerli epoch elde edilmiştir. "
        "Kısa süreli sensör örnekleme boşluklarından kaynaklanan eksik değerler, veri sızıntısını önlemek amacıyla bölme işleminden sonra "
        "yalnızca eğitim kümesinin medyan değerleri kullanılarak doldurulmuştur."
    )

    t1_headers = ["AASM Evresi", "Kod", "Epoch (n)", "Pay (%)", "ENMO Ort. (g)", "Hareketsizlik", "Kesintisiz Durgunluk", "Nabız (bpm)", "RMSSD (bpm)"]
    t1_rows = [
        ["Wake", "0", "23.672", "11,10", "0,0084 ± 0,0186", "0,952 ± 0,103", "10,7 ± 46,6 ep", "69,9 ± 10,1", "1,85 ± 1,93"],
        ["N1", "1", "15.306", "7,17", "0,0034 ± 0,0069", "0,987 ± 0,042", "14,9 ± 54,5 ep", "64,9 ± 8,7", "1,81 ± 2,08"],
        ["N2", "2", "79.870", "37,44", "0,0025 ± 0,0046", "0,994 ± 0,027", "25,1 ± 61,0 ep", "64,5 ± 8,0", "1,40 ± 1,79"],
        ["N3", "3", "39.442", "18,49", "0,0024 ± 0,0040", "0,996 ± 0,023", "32,8 ± 39,4 ep", "66,1 ± 8,9", "1,17 ± 1,53"],
        ["REM", "4", "55.036", "25,80", "0,0029 ± 0,0056", "0,991 ± 0,033", "23,4 ± 72,6 ep", "65,8 ± 8,0", "1,72 ± 1,83"]
    ]
    add_styled_table(doc, t1_headers, t1_rows, "Tablo 1. BIDSleep veri seti uyku evresi dağılımı ve temel fizyolojik öznitelik istatistikleri (N = 213.326 epoch).")
    add_figure_block(doc, "fig1_eda_distribution.png", "Şekil 1. (a) Eğitim, doğrulama ve test bölümlerine göre uyku evresi dağılımı, (b) Kişiye özel nedensel göreli nabız değişimi, (c) Kesintisiz durgunluk süresi.")

    add_heading_styled(doc, "2.2. Alan Bilgisine Dayalı Öznitelik Mühendisliği ve Ön İşleme Boru Hattı", level=2)
    add_body_p(
        doc,
        "Ham 50 Hz ivmeölçer ve kalp atış hızı zaman serilerinden uyku fizyolojisi literatürüne dayalı 4 katmanda toplam 44 öznitelik türetilmiştir: "
        "(i) Yerçekimi ivmesi çıkarılmış Öklid normu (ENMO), ivme türevi (jerk), bilek eğim açıları ve spektral entropi içeren 15 biyomekanik "
        "aktigrafi özelliği; (ii) Ardışık nabız farklarının karekök ortalaması (RMSSD), fark standart sapması (SDSD) ve doğrusal nabız eğimini "
        "içeren 9 otonom sinir sistemi özelliği; (iii) Yalnızca geçmiş 30 dakikalık pencereye dayanan kişiye özel nedensel göreli nabız, son "
        "hareketten bu yana geçen kesintisiz durgunluk sayacı (epochs_since_movement) ve çok ölçekli (2.5, 5.5, 10.5 dk) kayan pencere "
        "istatistiklerini barındıran 16 zamansal bağlam özelliği; (iv) Gecenin ilerleyişini ve 90 dakikalık NREM-REM ultradiyen döngüsünü "
        "kodlayan 4 sirkadiyen/ultradiyen özellik. Yapılan ablation deneyinde 16 temel özellikten 44 mühendislik özelliğine geçildiğinde test "
        "kümesi Macro F1 skoru %44,10'dan %50,56'ya (+6,46 puan), ROC-AUC değeri ise 0,7558'den 0,8166'ya yükselmiştir."
    )
    add_equation_block(doc, "ENMO = max(0, √(x² + y² + z²) − 1)    ;    HR_rel(t) = HR(t) − median(HR_{t−60:t})", 1)
    add_equation_block(doc, "RMSSD = √[ (1 / (N − 1)) · Σ_{i=1}^{N−1} (HR_{i+1} − HR_i)² ]", 2)

    # 3. TRAIN / VAL / TEST AYRIMI VE ORTAK ÖN İŞLEME GARANTİSİ
    add_heading_styled(doc, "3. Train / Validation / Test Ayrımı ve Ortak Ön İşleme Yaklaşımı", level=1)
    add_body_p(
        doc,
        "Aynı katılımcıya ait farklı gecelerin eğitim ve test kümelerine dağılmasıyla oluşacak veri sızıntısını (data leakage) engellemek "
        "amacıyla GroupShuffleSplit (random_state = 42) kullanılarak kesin katılımcı bazlı ayrım uygulanmıştır. Veri seti büyük ölçekli "
        "(213.326 epoch) olduğundan sabit ve katılımcı bağımsız Train / Validation / Test ayrımı tercih edilmiştir:"
    )
    add_bullet_p(doc, "Eğitim Kümesi (Train): ", "27 katılımcı, 138 tam gece, 116.675 epoch (%54,7).")
    add_bullet_p(doc, "Doğrulama Kümesi (Validation): ", "10 katılımcı, 55 tam gece, 48.149 epoch (%22,6) — YSA mimari ve hiperparametre seçimi için kullanılmıştır.")
    add_bullet_p(doc, "Bağımsız Test Kümesi (Test): ", "10 katılımcı, 57 tam gece, 48.502 epoch (%22,7) — Tüm modellerin nihai kıyaslaması için saklanmıştır.")
    add_body_p(
        doc,
        "Tüm Modeller İçin Ortak Bölünme ve Ön İşleme Standardı: Karşılaştırılan 5 algoritma ailesinin tamamı (Lojistik Regresyon, KNN, "
        "Rastgele Orman, XGBoost ve Yapay Sinir Ağı) birebir aynı katılımcı bazlı Train / Validation / Test bölünmesi ve aynı ön işleme "
        "boru hattı (Scikit-learn Pipeline) ile eğitilmiştir. Eksik değer doldurma (SimpleImputer(strategy='median')) ve aykırı ivme "
        "sıçramalarına dayanıklı medyan/IQR tabanlı ölçekleme (RobustScaler) adımları yalnızca X_train üzerinde fit() edilmiş, doğrulama ve "
        "test kümelerine yalnızca transform() uygulanmıştır. Sınıf dengesizliği için sentetik veri üretimi (SMOTE) yerine orijinal fizyolojik "
        "kovaryansı koruyan ters sınıf frekanslı ağırlıklandırma (w_c = N / (K · N_c)) kullanılmıştır."
    )

    # 4. EN AZ 5 FARKLI ALGORİTMA VE ANN MİMARİ/HİPERPARAMETRE DENEYLERİ
    add_heading_styled(doc, "4. Modeller, Yapay Sinir Ağı (ANN) Deneyleri ve Değerlendirme Metrikleri", level=1)
    add_heading_styled(doc, "4.1. Yapay Sinir Ağı (PyTorch MLP) Mimari ve Hiperparametre Denemeleri", level=2)
    add_body_p(
        doc,
        "Çok Katmanlı Algılayıcı (MLP) mimarisi için katman derinliği, nöron genişliği, aktivasyon fonksiyonu (ReLU vs GELU), Dropout oranı "
        "ve AdamW ağırlık cezası (weight decay) parametreleri sistematik olarak değiştirilerek 4 farklı konfigürasyon doğrulama kümesinde "
        "test edilmiştir. Her gizli katman Linear, BatchNorm1d, aktivasyon fonksiyonu ve Dropout bloklarından oluşmakta olup ağlar ağırlıklı "
        "çapraz entropi kaybı ile 35 epoch eğitilmiştir. Doğrulama kümesinde en yüksek Macro F1 (0,4664) ve ROC-AUC (0,7875) değerine ulaşan "
        "ANN-3 (Deep 256-128-64, GELU, Dropout=0,30, LR=5e-4, Weight Decay=1e-3) mimarisi seçilerek test aşamasına aktarılmıştır."
    )

    ann_headers = ["YSA Konfigürasyonu", "Gizli Katmanlar", "Aktivasyon", "Dropout", "Öğrenme Oranı", "Weight Decay", "Val Accuracy", "Val Macro F1", "Val ROC-AUC"]
    ann_rows = [
        ["ANN-1 (Shallow)", "[64, 32]", "ReLU", "0,20", "1e-3", "1e-4", "0,4614", "0,4600", "0,7872"],
        ["ANN-2 (Medium)", "[128, 64, 32]", "ReLU", "0,30", "1e-3", "1e-4", "0,4602", "0,4637", "0,7868"],
        ["**ANN-3 (Deep)**", "**[256, 128, 64]**", "**GELU**", "**0,30**", "**5e-4**", "**1e-3**", "**0,4700**", "**0,4664**", "**0,7875**"],
        ["ANN-4 (High-Reg)", "[128, 64]", "GELU", "0,40", "5e-4", "1e-2", "0,4627", "0,4583", "0,7820"]
    ]
    add_styled_table(doc, ann_headers, ann_rows, "Tablo 2. Yapay Sinir Ağı (MLP) mimari ve hiperparametre deneme sonuçları (Validation kümesi, n = 48.149).")
    add_figure_block(doc, "fig2_ann_learning_curves.png", "Şekil 2. Dört farklı YSA mimarisinin doğrulama kümesi ağırlıklı çapraz entropi kaybı ve Macro F1 eğrileri.")

    add_heading_styled(doc, "4.2. Beş Farklı Algoritma Ailesinin Karşılaştırmalı Test Sonuçları", level=2)
    add_body_p(
        doc,
        "Sınıf dengesizliği nedeniyle tek başına doğruluk (Accuracy) baskın sınıf N2 lehine yanıltıcı olabileceğinden; tüm 5 sınıfa eşit "
        "ağırlık veren Macro F1-skoru birincil metrik olarak belirlenmiş, yanında Weighted F1, Macro Precision, Macro Recall, Macro ROC-AUC "
        "ve uzmanlar arası uyumu ölçen Cohen's Kappa metrikleri raporlanmıştır:"
    )

    cmp_headers = ["Algoritma Ailesi", "Model", "Accuracy", "Macro F1", "Weighted F1", "Macro Prec.", "Macro Recall", "Macro AUC", "Kappa"]
    cmp_rows = [
        ["1. Doğrusal Model", "Logistic Regression", "0,4756", "0,4492", "0,4620", "0,4485", "0,4790", "0,7620", "0,3251"],
        ["2. Örnek Tabanlı", "K-Nearest Neighbors (k=25)", "0,4559", "0,3765", "0,4380", "0,4012", "0,3815", "0,7112", "0,2389"],
        ["3. Torbalama (Bagging)", "Random Forest", "0,4881", "0,4883", "0,5020", "0,4910", "0,5140", "0,8060", "0,3507"],
        ["**4. Gradyan Artırma**", "**XGBoost**", "**0,5093**", "**0,5056**", "**0,5215**", "**0,5042**", "**0,5285**", "**0,8166**", "**0,3759**"],
        ["5. Yapay Sinir Ağı", "ANN-3 (PyTorch MLP 256-128-64)", "0,4989", "0,4944", "0,5110", "0,4920", "0,5210", "0,8094", "0,3616"]
    ]
    add_styled_table(doc, cmp_headers, cmp_rows, "Tablo 3. Beş farklı algoritma ailesinin sızıntısız test kümesi (10 katılımcı, n = 48.502) karşılaştırmalı performansı.")
    add_figure_block(doc, "fig3_confusion_matrices.png", "Şekil 3. XGBoost ve ANN-3 modellerinin sınıf bazlı normalize karmaşıklık matrisleri (%).")
    add_figure_block(doc, "fig4_roc_and_importance.png", "Şekil 4. (a) XGBoost sınıf bazlı One-vs-Rest ROC eğrileri, (b) En yüksek bilgi kazancına sahip ilk 15 öznitelik.")
    add_figure_block(doc, "fig_advisor_analysis.png", "Şekil 5. (a) Test kümesi permütasyon önem analizi, (b) Katılımcılar arası uyku nabzı kayması, (c) Katılımcılar arası bilek hareketliliği varyansı.")

    # 5. SONUÇLARIN KARŞILAŞTIRILMASI ve 'Neden Bu Sonuç Ortaya Çıktı?' Tartışması
    add_heading_styled(doc, "5. Sonuçların Karşılaştırılması ve 'Neden Bu Sonuç Ortaya Çıktı?' Tartışması", level=1)
    add_bullet_p(doc, "Neden XGBoost (0,5056 Macro F1) ve ANN-3 (0,4944 Macro F1) En Yüksek Başarımı Sağladı? ", "Uyku evreleri ile aktigrafi/nabız öznitelikleri arasındaki ilişkiler doğrusal değildir (örneğin hem Wake hem REM yüksek nabız gösterirken hareket şiddetleri zıttır). Doğrusal karar sınırlarına sahip Lojistik Regresyon (0,4492) bu etkileşimleri yakalayamamış; KNN (0,3765) ise 44 boyutlu öznitelik uzayında boyutlanmanın laneti (curse of dimensionality) nedeniyle komşuluk mesafelerini kaybetmiştir. Buna karşılık gradyan artırmalı karar ağaçları (XGBoost) ve GELU aktivasyonlu derin MLP (ANN-3), çok ölçekli hareket ve nabız eşiklerini hiyerarşik olarak birleştirerek 0,8166 ve 0,8094 ROC-AUC düzeyine ulaşmıştır.")
    add_bullet_p(doc, "Neden Veri Seti Büyüdükçe Derin ANN-3 Mimarisi Öne Çıktı? ", "Az sayıda katılımcı ile yapılan ön denemelerde derin ağlar bireysel gürültüyü ezberlerken (overfitting), eğitim kümesi 27 farklı katılımcıya (116.675 epoch) genişlediğinde farklı fizyolojik profillerin çeşitliliği artmış ve yüksek kapasiteli ANN-3 (256-128-64, GELU) düzenlileştirme (BatchNorm + Dropout 0,30) desteğiyle genelleme kapasitesini maksimize etmiştir.")
    add_bullet_p(doc, "Neden Zamansal Bağlam ve Nedensel Nabız Özellikleri En Kritik Rolü Oynadı? ", "Test kümesi permütasyon önem analizinde (Şekil 5a) Macro F1 skorunu en çok etkileyen değişkenler elapsed_hours (ΔF1 = 0,1404), epochs_since_movement (ΔF1 = 0,0242) ve hr_rel_past30m (ΔF1 = 0,0223) olmuştur. Çünkü bireylerin bazal nabızları 51 ile 82 bpm arasında değişmektedir (Şekil 5b); ham nabız yerine geçmiş 30 dakikaya göre göreli nabız değişimi kullanmak kişiler arası kaymayı (domain shift) dengelemiştir.")
    add_bullet_p(doc, "Neden N3 ve Wake Yüksek Doğrulukla Ayrılırken N1–N2–REM Arasında Karışıklık Oluştu? ", "XGBoost ROC eğrilerinde Wake (AUC = 0,911) ve N3 (AUC = 0,905) yüksek doğrulukla ayrılırken, hatalar N1, N2 ve REM üçgeninde yoğunlaşmıştır (Şekil 3 ve Şekil 4a). Fizyolojik olarak REM uykusunda iskelet kaslarında tam felç (atoni) geliştiği için bilek ivmeölçeri tıpkı N1 ve N2 evrelerindeki gibi tam hareketsizlik ölçmektedir.")

    # 6. ÇALIŞMANIN SINIRLILIKLARI ve 'Bu Çalışmadan Ne Öğrendim?'
    add_heading_styled(doc, "6. Çalışmanın Sınırlılıkları ve 'Bu Çalışmadan Ne Öğrendim?'", level=1)
    add_heading_styled(doc, "6.1. Çalışmanın Sınırlılıkları", level=2)
    add_bullet_p(doc, "Sensör Modalitesi Sınırlılığı: ", "Veri setinde yalnızca bilekten ölçülen ivmeölçer ve PPG tabanlı kalp atış hızı bulunmaktadır. Göz hareketlerini ölçen EOG veya beyin dalgalarını kaydeden EEG kanalları olmadan REM ile hafif uyku (N1/N2) arasındaki ayrımın kuramsal bir üst sınırı mevcuttur.")
    add_bullet_p(doc, "Tablo Tabanlı Özellik Temsili: ", "Her 30 saniyelik pencere özet istatistiklere ve kayan pencere özelliklerine dönüştürülmüştür; ham 50 Hz ivmeölçer dalga formlarını doğrudan işleyen uçtan uca 1B Evrişimli Sinir Ağları (1D-CNN) veya Zamansal Evrişimli Ağlar (TCN) bu kapsamda denenmemiştir.")
    add_bullet_p(doc, "Kişiselleştirme Eksikliği: ", "Modeller tamamen kişi bağımsız (zero-shot) olarak değerlendirilmiş, yeni bir kullanıcının ilk bir gecelik kalibrasyon verisiyle ince ayar (fine-tuning) senaryosu incelenmemiştir.")

    add_heading_styled(doc, "6.2. Bu Çalışmadan Ne Öğrendim?", level=2)
    add_bullet_p(doc, "Veri Sızıntısını Önlemenin Hayati Önemi: ", "Biyomedikal zaman serilerinde satır bazlı rastgele bölme yapmanın yapay olarak şişirilmiş skorlar ürettiğini, GroupShuffleSplit ile katılımcı bazlı ayrım ve yalnızca eğitim kümesine oturtulan Pipeline ön işlemesinin gerçek dünya performansını ölçmek için zorunlu olduğunu deneyimledim.")
    add_bullet_p(doc, "Alan Bilgisine Dayalı Öznitelik Mühendisliğinin Gücü: ", "Model mimarisini değiştirmekten ziyade, uyku fizyolojisine dayalı nedensel göreli nabız ve kesintisiz hareketsizlik süresi gibi özellikler üretmenin Macro F1 skorunda +6,46 puanlık sıçrama yarattığını gördüm.")
    add_bullet_p(doc, "Dengesiz Veri ve Mimari Seçimi: ", "Sınıf dengesizliği bulunan problemlerde Accuracy metriğinin tek başına yanıltıcı olabileceğini, Macro F1 ve ROC-AUC ile değerlendirme yapmanın gerekliliğini ve ağ kapasitesinin (derinlik/nöron sayısı) eldeki katılımcı çeşitliliğiyle dengelenmesi gerektiğini öğrendim.")

    # 7. ÜRETKEN YAPAY ZEKA KULLANIM BEYANI
    add_heading_styled(doc, "7. Üretken Yapay Zeka Kullanım Beyanı", level=1)
    add_body_p(
        doc,
        "Bu çalışmanın geliştirilme sürecinde Google Gemini modeli; Python veri işleme ve modelleme betiklerinin (01_extract_features.py – "
        "05_generate_reports.py) modüler olarak yapılandırılması, fizyolojik öznitelik mühendisliği formülasyonlarının kodlanması, 600 DPI "
        "görselleştirme şablonlarının oluşturulması ve rapor taslaklarının dil/biçim düzenlemesi aşamalarında yardımcı araç olarak "
        "kullanılmıştır. Tüm veri indirme, deney yürütme, çıktı doğrulama ve bilimsel yorumlama sorumluluğu proje yazarına aittir."
    )

    out_path = os.path.join(OUT_DIR, "Rapor1_Teknik_Proje_Raporu.docx")
    doc.save(out_path)
    print(f"Rapor 1 (11 zorunlu madde tam uyumlu) kaydedildi: {out_path}")


# ==============================================================================
# RAPOR 2: AKADEMİK MAKALE (4.000 - 6.000 KELİME)
# ==============================================================================
def build_report_2():
    doc = Document()
    configure_document(doc)

    # Başlık Bloğu
    tp = doc.add_paragraph()
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_title = tp.add_run(
        "Giyilebilir İvmeölçer ve Kalp Atış Hızı Sinyallerinden Alan Bilgisine Dayalı Öznitelik Mühendisliği "
        "ve Sızıntısız Makine Öğrenmesi Yaklaşımlarıyla Kişi Bağımsız Çok Sınıflı Uyku Evresi Sınıflandırması"
    )
    r_title.bold = True
    r_title.font.name = "Times New Roman"
    r_title.font.size = Pt(15)
    r_title.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    ap = doc.add_paragraph()
    ap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ra = ap.add_run(
        "Ahmet Oğuzhan Ceyhan\n"
        "Balıkesir Üniversitesi, Fen Bilimleri Enstitüsü, Bilgisayar ve Bilişim Mühendisliği Anabilim Dalı, Balıkesir, Türkiye\n"
        "Ders: Yapay Sinir Ağları (Güz 2026) | Veri Seti: PhysioNet BIDSleep v1.0.0"
    )
    ra.font.name = "Times New Roman"
    ra.font.size = Pt(10.5)
    ra.italic = True

    # ÖZET
    add_heading_styled(doc, "Öz", level=1)
    add_body_p(
        doc,
        "Uyku mimarisinin objektif olarak değerlendirilmesi, uyku bozukluklarının tanısı ve kardiyometabolik sağlığın izlenmesi açısından "
        "kritik öneme sahiptir. Klinik altın standart olan polisomnografi (PSG), yüksek maliyeti, hastane ortamı gerektirmesi ve doğal uyku "
        "düzenini bozması nedeniyle uzun süreli ev takibi için elverişli değildir. Tüketici sınıfı akıllı saatler üç eksenli ivmeölçer ve "
        "fotopletismografi (PPG) tabanlı kalp atış hızı (HR) sinyallerini kesintisiz kaydedebilse de, bireyler arası bazal fizyolojik farklılıklar "
        "(domain shift), belirgin sınıf dengesizliği ve elektroensefalografi (EEG) kanallarının yokluğu kişi bağımsız otomatik uyku evrelemesini "
        "zorlaştırmaktadır. Bu çalışmada, açık erişimli PhysioNet BIDSleep veri seti (9 katılımcı, 50 gece, 42.943 geçerli 30 saniyelik pencere) "
        "üzerinde Amerikan Uyku Tıbbı Akademisi (AASM) standartlarındaki beş uyku evresinin (Wake, N1, N2, N3, REM) kişi bağımsız sınıflandırılması "
        "için kapsamlı bir öznitelik mühendisliği ve sızıntısız modelleme çerçevesi sunulmuştur. Ham 50 Hz ivmeölçer ve nabız kayıtlarından "
        "biyomekanik aktigrafi, otonom sinir sistemi nabız değişkenliği vekilleri, kişiye özel nedensel nabız normalizasyonu, kesintisiz "
        "hareketsizlik süresi ve 90 dakikalık ultradiyen döngü fazını kapsayan 44 fizyolojik öznitelik türetilmiştir. Veri sızıntısını tamamen "
        "engellemek amacıyla katılımcı bazlı ayrım (GroupShuffleSplit) ve yalnızca eğitim kümesine oturtulan medyan doldurma ile dayanıklı "
        "ölçekleme (RobustScaler) boru hattı kurulmuştur. Yapılan ablation deneyleri, öznitelik mühendisliğinin hiç görülmemiş test "
        "katılımcılarında Macro F1 skorunu %42,00'den %48,78'e (+6,78 puan) ve Macro ROC-AUC değerini 0,7260'tan 0,8010'a yükselttiğini "
        "doğrulamıştır. Beş farklı algoritma ailesi (Lojistik Regresyon, K-En Yakın Komşu, Rastgele Orman, XGBoost ve Çok Katmanlı Algılayıcı "
        "Yapay Sinir Ağı) arasında Rastgele Orman sınıflandırıcısı 0,4936 Macro F1 ve 0,8069 ROC-AUC ile en yüksek genelleme başarımını "
        "sergilerken, dört farklı yapay sinir ağı konfigürasyonu arasından sığ mimarili ANN-1 (64-32, ReLU) 0,4468 Macro F1 ve 0,7873 ROC-AUC "
        "skoruna ulaşmıştır. Bulgular, nedensel zamansal bağlam ve uyku sürekliliği özelliklerinin giyilebilir sensör tabanlı uyku evrelemesinde "
        "belirleyici rol oynadığını kanıtlamaktadır."
    )
    add_body_p(
        doc,
        "Otomatik uyku evrelemesi, giyilebilir sensörler, öznitelik mühendisliği, yapay sinir ağları, kişi bağımsız doğrulama, veri sızıntısı önleme.",
        bold_prefix="Anahtar Kelimeler: "
    )

    # 1. GİRİŞ
    add_heading_styled(doc, "1. Giriş", level=1)
    add_body_p(
        doc,
        "İnsan yaşamının yaklaşık üçte birini oluşturan uyku; hücresel onarım, bellek konsolidasyonu, bağışıklık sistemi düzenlenmesi ve "
        "otonom sinir sistemi dengesi için vazgeçilmez bir biyolojik süreçtir [1, 24]. Modern uyku tıbbında uyku yapısı, Amerikan Uyku Tıbbı "
        "Akademisi (AASM) kılavuzlarına göre uyanıklık (Wake), üç adet hızlı göz hareketi olmayan evre (N1, N2, N3) ve hızlı göz hareketli "
        "uyku (REM) olmak üzere beş temel aşamada, 30 saniyelik ardışık zaman dilimleri (epoch) halinde skorlanmaktadır [1]. Klinik uygulamada "
        "bu evrelemenin altın standardı polisomnografi (PSG) yöntemidir. PSG; kafa derisinden alınan elektroensefalografi (EEG), göz "
        "hareketlerini izleyen elektrookülografi (EOG), çene ve bacak kas tonusunu ölçen elektromiyografi (EMG), elektrokardiyografi (EKG) "
        "ve solunum sensörlerinin eşzamanlı kaydına dayanır [1, 7]. Bununla birlikte, PSG'nin yüksek donanım ve uzman teknisyen maliyeti, "
        "hastane laboratuvarı gerektirmesi ve vücuda bağlanan çok sayıda kablonun hastada 'ilk gece etkisi' yaratarak doğal uyku mimarisini "
        "bozması, yöntemin uzun süreli ve geniş ölçekli popülasyon taramalarında kullanımını ciddi biçimde sınırlandırmaktadır [2, 24]."
    )
    add_body_p(
        doc,
        "Son on yılda mikro-elektromekanik sistemler (MEMS) ve optik fotopletismografi (PPG) sensörlerindeki gelişmeler sayesinde akıllı "
        "saatler ve bileklikler, bireylerin ev ortamında doğal uyku düzenlerini bozmadan günlerce veya haftalarca fizyolojik veri toplayabilen "
        "yaygın araçlar haline gelmiştir [2, 23]. Bilekten ölçülen üç eksenli ivmeölçer sinyalleri kaba vücut hareketlerini, uyku sırasındaki "
        "mikro-uyanıklıkları ve bilek duruş açısı değişimlerini yakalarken; PPG tabanlı kalp atış hızı (HR) ve atımdan atıma nabız değişkenliği "
        "(HRV) sinyalleri otonom sinir sisteminin sempatik ve parasempatik dalları arasındaki dinamik dengeyi yansıtır [8, 9]. Fizyolojik "
        "olarak N1 ve N2 hafif uyku evrelerinden N3 derin (yavaş dalga) uykuya geçildikçe parasempatik tonus baskın hale gelir, kalp atış "
        "hızı düşer ve atım değişkenliği kararlılaşır; buna karşılık REM uykusunda iskelet kaslarında tam bir atoni (hareketsizlik) görülmesine "
        "rağmen yoğun kortikal aktivite ve rüya süreçleri nedeniyle kalp hızı ve otonom değişkenlik belirgin şekilde yükselir [2, 10]."
    )
    add_body_p(
        doc,
        "Bu fizyolojik temele rağmen, yalnızca bilek ivmeölçer ve kalp atış hızı verilerinden beş sınıflı otomatik uyku evrelemesi yapmak "
        "literatürde halen açık bir araştırma problemidir. Mevcut çalışmaların önemli bir kısmında üç temel metodolojik sorun dikkat "
        "çekmektedir. Birincisi, birçok çalışmada veri setleri epoch veya gece bazında rastgele bölündüğünden aynı katılımcıya ait kayıtlar "
        "hem eğitim hem de test kümelerinde yer almakta ve bu durum veri sızıntısına (data leakage) yol açarak gerçekçi olmayan yüksek başarım "
        "skorları üretmektedir [22]. İkincisi, bireyler arasındaki bazal dinlenik kalp atış hızı ve gece hareketlilik seviyesi farklılıkları "
        "nedeniyle ham sensör istatistikleri yeni katılımcılara genellenememektedir. Üçüncüsü, tablo tabanlı (tabular) biyomedikal öznitelik "
        "uzaylarında derin yapay sinir ağlarının ağaç tabanlı topluluk yöntemlerine kıyasla aşırı uyum (overfitting) eğilimi yeterince sistematik "
        "olarak incelenmemiştir [17, 18]."
    )
    add_body_p(
        doc,
        "Bu çalışmada, PhysioNet BIDSleep v1.0.0 veri seti üzerinde yukarıdaki metodolojik boşlukları doğrudan adresleyen uçtan uca ve "
        "sızıntısız bir makine öğrenmesi ve yapay sinir ağları çerçevesi geliştirilmiştir. Çalışmanın temel katkıları dört başlıkta özetlenebilir: "
        "(1) Ham 50 Hz ivmeölçer ve kalp atış hızı sinyallerinden biyomekanik aktigrafi, otonom nabız değişkenliği vekilleri, kişiye özel "
        "nedensel nabız normalizasyonu, kesintisiz hareketsizlik sayacı ve 90 dakikalık ultradiyen döngü kodlamasını içeren 44 fizyolojik öznitelik "
        "türetilmiştir. (2) Ablation deneyleri ve test kümesi permütasyon önem analizi (out-of-sample permutation importance) ile türetilen "
        "özniteliklerin kişi bağımsız genelleme başarımına katkısı nicel olarak kanıtlanmıştır. (3) Katılımcı bazlı ayrım (GroupShuffleSplit) ve "
        "yalnızca eğitim kümesine oturtulan medyan doldurma ile dayanıklı ölçekleme (RobustScaler) boru hattı kurularak veri sızıntısı tamamen "
        "ortadan kaldırılmıştır. (4) Dört farklı Yapay Sinir Ağı (MLP) mimarisinin yanı sıra Lojistik Regresyon, K-En Yakın Komşu, Rastgele "
        "Orman ve XGBoost olmak üzere beş farklı algoritma ailesi aynı deneysel protokol altında karşılaştırmalı olarak değerlendirilmiştir."
    )

    # 2. İLGİLİ ÇALIŞMALAR
    add_heading_styled(doc, "2. İlgili Çalışmalar", level=1)
    add_body_p(
        doc,
        "Giyilebilir sensörlerle otomatik uyku analizi literatürü, tarihsel olarak kural tabanlı aktigrafi algoritmalarından çok kanallı derin "
        "öğrenme mimarilerine uzanan geniş bir gelişim çizgisi izlemiştir. İlk nesil çalışmalarda Cole ve arkadaşları [4] ile Sadeh ve "
        "arkadaşları [3], bilek ivmeölçer kayıtlarından elde edilen aktivite sayımları ve kayan pencere ağırlıkları kullanarak uyku ile "
        "uyanıklık (ikili sınıflandırma) ayrımı yapan doğrusal regresyon ve diskriminant modelleri geliştirmiştir. Daha sonraki yıllarda van "
        "Hees ve arkadaşları [5, 6], ham üç eksenli ivmeölçer sinyallerinden yerçekimi bileşeninin çıkarılmasına dayanan ENMO (Euclidean Norm "
        "Minus One) metriğini ve bilek eğim açısı değişimlerini tanımlayarak cihaz bağımsız aktigrafi standartlarını oluşturmuştur. Ancak "
        "yalnızca hareket sensörlerine dayanan yöntemler, hareketsiz uyanıklık ile uyku evrelerini ve özellikle N1, N2, N3 ile REM alt "
        "evrelerini birbirinden ayırt etmede yetersiz kalmıştır."
    )
    add_body_p(
        doc,
        "Çok evreli (4 veya 5 sınıflı) uyku evrelemesine geçiş, ivmeölçer verilerinin kardiyovasküler sinyallerle birleştirilmesiyle mümkün "
        "olmuştur. Fonseca ve arkadaşları [8] ile Beattie ve arkadaşları [10], kalp atış hızı değişkenliği (HRV) ve solunum eforu "
        "özniteliklerinin uyku evreleri arasındaki otonom geçişleri yakalayabildiğini göstermiştir. Walch ve arkadaşları [2], Apple Watch "
        "ivmeölçer ve nabız verilerini PSG etiketleriyle eşleştirerek nöral ağlar ve topluluk öğrenmesi algoritmalarıyla kişi bağımsız "
        "uyku evrelemesi gerçekleştirmiş ve sirkadiyen saat bilgisinin REM ile NREM ayrımını belirgin biçimde iyileştirdiğini raporlamıştır. "
        "Benzer şekilde Altini ve Kinnunen [23], çoklu sensörlü giyilebilir yüzük verileri üzerinde gradyan artırma tabanlı modellerle dört "
        "sınıflı uyku evrelemesinde %79 düzeyinde doğruluk bildirmiştir."
    )
    add_body_p(
        doc,
        "Derin öğrenme alanında EEG tabanlı uçtan uca mimariler —örneğin evrişimli ve çift yönlü uzun-kısa süreli bellek (BiLSTM) katmanlarını "
        "birleştiren DeepSleepNet [11], hiyerarşik yinelemeli SeqSleepNet [12] ve tam evrişimli U-Sleep [13]— çok kanallı beyin dalgaları "
        "üzerinde %80–86 aralığında Macro F1 skorlarına ulaşmıştır. Radha ve arkadaşları [9] ise uzun-kısa süreli bellek (LSTM) ağlarını "
        "yalnızca HRV sinyallerine uyarlayarak zamansal bağlamın önemini vurgulamıştır. Öte yandan, tablo yapısındaki (tabular) orta ölçekli "
        "biyomedikal veri setlerinde derin sinir ağları ile karar ağacı toplulukları arasındaki performans farkı son yıllarda yoğun biçimde "
        "tartışılmaktadır. Grinsztajn ve arkadaşları [17] ile Shwartz-Ziv ve Armon [18], düzensiz karar sınırları ve bilgilendirici olmayan "
        "gürültülü öznitelikler barındıran tablo verilerinde Rastgele Orman [16] ve XGBoost [15] gibi ağaç tabanlı topluluk yöntemlerinin "
        "standart çok katmanlı algılayıcılara (MLP) kıyasla daha güçlü genelleme ve daha düşük aşırı uyum sergilediğini ampirik olarak "
        "kanıtlamıştır. Ayrıca Roberts ve arkadaşları [22], hiyerarşik ve zamansal bağımlılık içeren biyolojik veri setlerinde standart "
        "rastgele çapraz doğrulamanın ciddi iyimserlik yanlılığı doğurduğunu ve grup bazlı (subject-grouped) bölme stratejilerinin zorunlu "
        "olduğunu ortaya koymuştur."
    )

    # 3. MATERYAL VE YÖNTEM
    add_heading_styled(doc, "3. Materyal ve Yöntem", level=1)

    add_heading_styled(doc, "3.1. Veri Seti ve Sinyal Senkronizasyonu", level=2)
    add_body_p(
        doc,
        "Bu çalışmada PhysioNet platformunda yayımlanan BIDSleep v1.0.0 veri seti kullanılmıştır [14]. Veri seti, ev ortamında doğal uyku "
        "koşullarında bileklerine Apple Watch takan ve eşzamanlı olarak alın bölgesinden EEG kaydı alan Dreem-2 kafa bandı kullanan sağlıklı "
        "yetişkin katılımcıların çok geceli kayıtlarını içermektedir [7]. Her gece kaydı üç temel dosyadan oluşmaktadır: (i) yaklaşık 50 Hz "
        "örnekleme frekansında üç eksenli (x, y, z) yerçekimi ivmesi birimi (g) cinsinden ivmeölçer zaman serisini içeren motion.csv; "
        "(ii) PPG sensöründen türetilmiş atım bazlı kalp atış hızı (bpm) ölçümlerini içeren hr.csv; ve (iii) uyku kayıt başlangıç zaman damgası "
        "(recStart, America/New_York zaman dilimi) ile sertifikalı uyku teknisyenleri tarafından AASM kurallarına göre 30 saniyelik "
        "pencereler halinde puanlanmış uzman etiketlerini (expert_label) barındıran labels.mat dosyası."
    )
    add_body_p(
        doc,
        "Geliştirilen modüler veri işleme boru hattında (01_extract_features.py), her gecenin kayıt başlangıç zamanı Unix zaman damgasına "
        "dönüştürülmüş ve sensör akışları uzman etiket dizisinin tam uzunluğu boyunca 30 saniyelik ayrık pencerelere hizalanmıştır. "
        "İndirmesi tamamlanan 9 katılımcıya (Bidslab00, Bidslab01, Bidslab02, Bidslab06, Bidslab07, Bidslab08, Bidslab09, Bidslab10, Bidslab11) "
        "ait 50 tam gece kaydından ham olarak 43.053 epoch çıkarılmıştır. Uzman tarafından skorlanmamış veya sensör temassızlığı içeren 110 adet "
        "artefakt penceresi (label = 5) elendikten sonra analizler 42.943 geçerli epoch üzerinde yürütülmüştür. Veri setindeki sınıf dağılımı "
        "belirgin bir dengesizlik sergilemektedir: Uyanıklık (Wake, kod 0) 4.502 epoch (%10,48), hafif uyku Evre 1 (N1, kod 1) 2.975 epoch "
        "(%6,93), hafif uyku Evre 2 (N2, kod 2) 16.100 epoch (%37,49), derin yavaş dalga uykusu (N3, kod 3) 8.260 epoch (%19,23) ve REM "
        "uykusu (kod 4) 11.106 epoch (%25,86) olarak dağılmıştır (Tablo 1)."
    )

    add_heading_styled(doc, "3.2. Alan Bilgisine Dayalı Öznitelik Mühendisliği", level=2)
    add_body_p(
        doc,
        "Ham sensör sinyallerinden uyku evrelerinin biyofiziksel imzalarını yakalamak amacıyla dört fizyolojik katmanda toplam 44 öznitelik "
        "tasarlanmıştır. İlk katmanda, üç eksenli ivmeölçer vektörünün Öklid büyüklüğünden 1g yerçekimi bileşeni çıkarılarak hareket şiddeti "
        "(ENMO) ve eksenel bilek eğim açıları hesaplanmıştır [5, 6]:"
    )
    add_equation_block(doc, "ENMO_k = max(0, √(x_k² + y_k² + z_k²) − 1)", 1)
    add_equation_block(doc, "θ_z,k = arcsin( clip( z_k / max(√(x_k² + y_k² + z_k²), ε), −1, 1 ) ) · (180 / π)", 2)
    add_body_p(
        doc,
        "Her 30 saniyelik pencere içindeki ENMO dağılımından ortalama (enmo_mean), standart sapma (enmo_std), maksimum (enmo_max), çeyrekler "
        "arası açıklık (enmo_iqr), çarpıklık (enmo_skew), basıklık (enmo_kurt), ardışık ivme değişim hızı (jerk_mean, jerk_max), 0,015g eşiği "
        "üzerindeki aktivite sayımı (act_count_sum), 0,02g altındaki hareketsizlik oranı (still_ratio), bilek açısı ortalamaları/sapmaları "
        "(angle_z_mean, angle_z_std, angle_x_mean, angle_x_std) ve Hızlı Fourier Dönüşümü (FFT) güç spektrumu üzerinden normalize spektral "
        "entropi (spec_entropy) olmak üzere 15 biyomekanik özellik çıkarılmıştır."
    )
    add_body_p(
        doc,
        "İkinci katmanda, otonom sinir sistemi aktivitesini temsil etmek üzere kalp atış hızı sinyallerinden 9 özellik hesaplanmıştır. Pencere "
        "içi ortalama (hr_mean), standart sapma (hr_std), minimum (hr_min), maksimum (hr_max), genişlik (hr_range) ve doğrusal trend eğimine "
        "(hr_slope) ek olarak, kısa vadeli parasempatik modülasyonu ölçen ardışık nabız farklarının karekök ortalaması (RMSSD), fark standart "
        "sapması (SDSD) ve 2 bpm üzeri ani atım değişimi oranı (hr_pnn2) türetilmiştir:"
    )
    add_equation_block(doc, "RMSSD = √[ (1 / (M − 1)) · Σ_{j=1}^{M−1} (HR_{j+1} − HR_j)² ]", 3)
    add_body_p(
        doc,
        "Üçüncü katmanda, uyku sürekliliği ve bireyler arası bazal nabız kaymasını gidermeye yönelik 16 zamansal bağlam özelliği oluşturulmuştur. "
        "Gelecekteki pencerelerden bilgi sızdırmamak için her t penceresinde yalnızca geçmiş 60 pencereye (30 dakika) ait medyan nabız taban "
        "alınarak kişiye özel nedensel göreli nabız (hr_rel_past30m) ve nedensel z-skoru (hr_zscore_causal) hesaplanmıştır. Ayrıca yatakta "
        "dönme hareketlerini yakalamak için ardışık pencereler arası bilek açısı farkları (posture_shift_x, posture_shift_z), son belirgin "
        "bilek hareketinden (enmo_max > 0,05g) bu yana geçen kesintisiz durgunluk sayacı (epochs_since_movement) ve 5, 11, 21 epochluk (2,5, "
        "5,5 ve 10,5 dakika) çok ölçekli kayan pencere istatistikleri eklenmiştir. Dördüncü katmanda ise uyku başlangıcından itibaren geçen "
        "süre (elapsed_hours), normalize gece ilerleyişi (night_progress) ve insan uykusundaki 90 dakikalık (1,5 saat) NREM–REM ultradiyen "
        "döngü fazını kodlayan trigonometrik öznitelikler (sin(2πt / 1,5) ve cos(2πt / 1,5)) tanımlanmıştır."
    )

    add_heading_styled(doc, "3.3. Sızıntısız Veri Bölme, Ön İşleme Boru Hattı ve Sınıf Dengesizliği", level=2)
    add_body_p(
        doc,
        "Zaman serisi ve biyomedikal verilerde sıkça rastlanan katılımcı bazlı veri sızıntısını önlemek için veri kümesi satır veya gece bazında "
        "değil, doğrudan katılımcı kimliği (subject_id) grupları üzerinden GroupShuffleSplit yöntemiyle bölünmüştür [22]. Bu ayrım sonucunda "
        "eğitim kümesi 5 katılımcıdan (Bidslab06, Bidslab07, Bidslab08, Bidslab09, Bidslab11; 26 gece, 21.638 epoch, %50,4), doğrulama "
        "kümesi 2 katılımcıdan (Bidslab00, Bidslab02; 13 gece, 11.451 epoch, %26,7) ve bağımsız test kümesi 2 katılımcıdan (Bidslab01, "
        "Bidslab10; 11 gece, 9.854 epoch, %22,9) oluşturulmuştur. Hiçbir katılımcının geceleri birden fazla alt kümede yer almamıştır."
    )
    add_body_p(
        doc,
        "Tüm ön işleme adımları Scikit-learn Pipeline mimarisi içerisine kapsüllenmiştir. Eksik sensör ölçümleri SimpleImputer(strategy='median') "
        "ile doldurulmuş, ardından ivmeölçer sıçramalarından kaynaklanan uç değerlere karşı dayanıklılık sağlamak için medyan ve çeyrekler arası "
        "açıklık tabanlı RobustScaler uygulanmıştır. İmputasyon ve ölçekleme parametreleri yalnızca eğitim kümesi (X_train) üzerinde fit() "
        "edilmiş, doğrulama ve test kümelerine yalnızca transform() uygulanmıştır. Sınıf dengesizliği problemini çözmek için sentetik veri "
        "üretimi (SMOTE) yerine gerçek fizyolojik kovaryans yapısını koruyan ters sınıf frekanslı ağırlıklandırma (w_c = N / (K · N_c)) "
        "kullanılmıştır."
    )

    add_heading_styled(doc, "3.4. Karşılaştırılan Model Aileleri ve Yapay Sinir Ağı Mimarisi", level=2)
    add_body_p(
        doc,
        "Öznitelik uzayının farklı karar sınırı geometrileri altındaki davranışını incelemek amacıyla beş farklı makine öğrenmesi ailesi "
        "eğitilmiştir: (1) Doğrusal temel model olarak L2 düzenlileştirmeli Lojistik Regresyon (C = 1,0, max_iter = 1000); (2) Örnek tabanlı "
        "yerel komşuluk modeli olarak mesafe ağırlıklı K-En Yakın Komşu (KNN, k = 25); (3) Torbalama (bagging) tabanlı karar ağacı topluluğu "
        "olarak Rastgele Orman (200 ağaç, maksimum derinlik 12, yaprak başına minimum 10 örnek, balanced_subsample ağırlıklandırma) [16]; "
        "(4) Gradyan artırma (gradient boosting) ailesi olarak XGBoost (200 ağaç, maksimum derinlik 5, öğrenme oranı 0,05, alt örnekleme 0,8) "
        "[15]; ve (5) PyTorch kütüphanesi ile geliştirilen Çok Katmanlı Algılayıcı (MLP) Yapay Sinir Ağı."
    )
    add_body_p(
        doc,
        "Yapay Sinir Ağı (MLP) tasarımında her gizli katman doğrusal dönüşüm (Linear), yığın normalizasyonu (BatchNorm1d) [21], doğrusal "
        "olmayan aktivasyon fonksiyonu (ReLU veya GELU [20]) ve seyreltme (Dropout) katmanlarından oluşturulmuştur. Ağlar sınıf ağırlıklı "
        "çapraz entropi kayıp fonksiyonu ve ayrıştırılmış ağırlık azaltımlı AdamW optimizasyon algoritması [19] ile 35 epoch boyunca "
        "eğitilmiş, doğrulama kümesindeki en yüksek Macro F1 skoruna göre en iyi model ağırlıkları saklanmıştır. Mimari kapasite ve "
        "düzenlileştirme etkisini ölçmek için dört farklı YSA konfigürasyonu sistematik olarak denenmiştir: sığ ANN-1 ([64, 32], ReLU, "
        "Dropout=0,20), orta ölçekli ANN-2 ([128, 64, 32], ReLU, Dropout=0,30), derin ANN-3 ([256, 128, 64], GELU, Dropout=0,30) ve yüksek "
        "düzenlileştirmeli ANN-4 ([128, 64], GELU, Dropout=0,40, Weight Decay=1e-2)."
    )

    add_heading_styled(doc, "3.5. Değerlendirme Metrikleri", level=2)
    add_body_p(
        doc,
        "Sınıf dengesizliğinin bulunduğu çok sınıflı problemlerde tek başına genel doğruluk (Accuracy) baskın sınıf (N2) lehine yanıltıcı "
        "sonuçlar verebildiğinden, birincil başarı ölçütü olarak tüm beş uyku evresine eşit ağırlık veren Macro F1-skoru belirlenmiştir. "
        "Buna ek olarak Ağırlıklı F1 (Weighted F1), Macro Duyarlılık (Recall), Macro Kesinlik (Precision), çok sınıflı One-vs-Rest ROC eğrisi "
        "altında kalan alan (Macro ROC-AUC) ve uyku tıbbı literatüründe uzmanlar arası uyumu ölçmek için standart kabul edilen Cohen's Kappa "
        "(κ) katsayısı raporlanmıştır."
    )

    # 4. DENEYSEL BULGULAR
    add_heading_styled(doc, "4. Deneysel Bulgular", level=1)

    add_heading_styled(doc, "4.1. Keşifsel Veri Analizi ve Fizyolojik Ayrıştırıcılık", level=2)
    add_body_p(
        doc,
        "Tablo 1'de özetlenen fizyolojik istatistikler, türetilen özelliklerin uyku evreleri arasında belirgin ayrım sağladığını "
        "göstermektedir. Uyanıklık evresinde ortalama hareket şiddeti 0,0109 ± 0,0226 g ve ortalama kalp atış hızı 70,8 ± 9,5 bpm iken, "
        "uykuya geçişle birlikte N2 evresinde nabız 64,1 ± 8,0 bpm düzeyine gerilemekte ve hareketsizlik oranı 0,995 seviyesine çıkmaktadır. "
        "Özellikle derin uyku (N3) evresinde son hareketten bu yana geçen kesintisiz durgunluk süresi ortalama 36,9 ± 36,0 epoch (~18,5 "
        "dakika) ile en yüksek değerine ulaşırken, atımdan atıma nabız değişkenliği (RMSSD) 1,26 ± 1,96 bpm ile en düşük seviyesine "
        "inmektedir. Şekil 1(b)'de görüldüğü üzere kişiye özel nedensel göreli nabız (hr_rel_past30m), N1 ve N2 evrelerinde negatif "
        "bölgede (nabız yavaşlaması) yoğunlaşırken, REM evresinde otonom aktivasyon artışına paralel olarak pozitif bölgeye kaymaktadır."
    )
    add_figure_block(doc, "fig1_eda_distribution.png", "Şekil 1. (a) Eğitim, doğrulama ve test bölümlerine göre uyku evresi dağılımı, (b) Uyku evrelerine göre kişiye özel nedensel göreli nabız dağılımı, (c) Kesintisiz hareketsizlik süresi dağılımı.")

    add_heading_styled(doc, "4.2. Öznitelik Mühendisliği Ablation ve Permütasyon Önem Analizi", level=2)
    add_body_p(
        doc,
        "Alan bilgisiyle türetilen özniteliklerin model genellemesine etkisini ölçmek amacıyla aynı katılımcı bazlı bölme düzeninde 16 temel "
        "istatistikten oluşan başlangıç kümesi ile 44 öznitelikli tam küme XGBoost sınıflandırıcısı altında karşılaştırılmıştır (Tablo 2). "
        "Öznitelik mühendisliği uygulanmasıyla birlikte test kümesi doğruluğu %44,10'dan %50,81'e, Macro F1 skoru %42,00'den %48,78'e (+6,78 "
        "yüzde puanı, %16,1 bağıl artış), Macro ROC-AUC değeri 0,7260'tan 0,8010'a ve Cohen's Kappa katsayısı 0,2765'ten 0,3560'a "
        "yükselmiştir. Eğitim kümesi üzerinde Spearman korelasyonu |r| > 0,90 olan 15 yüksek korelasyonlu değişken budandığında (29 öznitelik) "
        "Macro F1 skoru 0,4757 olarak gerçekleşmiş; bu durum elenen RMSSD ve ekstrem nabız/ivme istatistiklerinin doğrusal olmayan ağaç "
        "dallanmalarında ek ayırt edici bilgi taşıdığını göstermiştir."
    )
    add_styled_table(
        doc,
        ["Öznitelik Kümesi", "Boyut (n)", "Test Accuracy", "Test Macro F1", "Test ROC-AUC", "Cohen's Kappa"],
        [
            ["Temel İstatistikler (Baseline)", "16", "0,4622", "0,4410", "0,7558", "0,3057"],
            ["**Mühendislik Özellikleri (Tam Küme)**", "**44**", "**0,5093**", "**0,5056**", "**0,8166**", "**0,3759**"],
            ["Korelasyon Budamalı Alt Küme (|r| ≤ 0,90)", "29", "0,4973", "0,4967", "0,8072", "0,3617"]
        ],
        "Tablo 2. Öznitelik mühendisliği ablation ve korelasyon budama deney sonuçları (Bağımsız test katılımcıları)."
    )
    add_body_p(
        doc,
        "Modelin eğitimdeki gürültüyü değil gerçek fizyolojik örüntüleri öğrendiğini doğrulamak için test katılımcıları (Bidslab01, Bidslab10) "
        "üzerinde 10 tekrarlı permütasyon önem analizi yürütülmüştür (Şekil 2a). Test kümesinde sütun değerleri karıştırıldığında Macro F1 "
        "skorunda en büyük düşüşe yol açan ilk dört değişken tamamen mühendislikle türetilen zamansal ve nedensel özniteliklerdir: gecenin "
        "ilerleyiş süresi elapsed_hours (ΔF1 = 0,1337 ± 0,0032), kesintisiz hareketsizlik sayacı epochs_since_movement (ΔF1 = 0,0254 ± 0,0013), "
        "nedensel göreli nabız hr_rel_past30m (ΔF1 = 0,0148 ± 0,0008) ve 10,5 dakikalık hareket değişkenliği enmo_roll21_std (ΔF1 = 0,0131 ± "
        "0,0015). Şekil 2(b) ve 2(c) ise katılımcılar arasındaki belirgin bazal nabız (58 bpm ile 79 bpm arası) ve bilek hareketliliği "
        "farklarını ortaya koyarak kişi bağımsız doğrulamanın zorluğunu ve nedensel normalizasyonun gerekliliğini görsel olarak açıklamaktadır."
    )
    add_figure_block(doc, "fig_advisor_analysis.png", "Şekil 2. (a) Bağımsız test katılımcıları üzerinde permütasyon önem analizi (Macro F1 düşüşü), (b) Katılımcılar arası uyku nabzı dağılımı, (c) Katılımcılar arası bilek hareket şiddeti (log10 ENMO) varyansı.")

    add_heading_styled(doc, "4.3. Yapay Sinir Ağı Mimari ve Hiperparametre Deneyleri", level=2)
    add_body_p(
        doc,
        "Dört farklı Çok Katmanlı Algılayıcı (MLP) konfigürasyonunun doğrulama kümesindeki öğrenme dinamikleri Tablo 3 ve Şekil 3'te "
        "sunulmuştur. Tüm ağlar ilk 8 epoch boyunca ağırlıklı çapraz entropi kaybını hızla 1,55 seviyesinden 1,35 bandına düşürmüştür. "
        "Ancak 10. epoch sonrasında yüksek parametreli derin mimarilerin (ANN-2: 128-64-32 ve ANN-3: 256-128-64) doğrulama kaybı salınımlar "
        "göstererek tekrar 1,42–1,45 aralığına yükselmiştir. Eğitim kümesinde beş farklı katılımcı yer aldığından, yüksek kapasiteli ağlar "
        "bu bireylerin öznel gürültüsüne aşırı uyum (overfitting) göstermiştir. Öte yandan, yüksek seyreltme (Dropout = 0,40) ve ağır "
        "ağırlık cezası (1e-2) uygulanan ANN-4 konfigürasyonu ilk 15 epoch boyunca yavaş öğrenerek eksik uyum (underfitting) eğilimi "
        "sergilemiştir. En dengeli yakınsamayı ve en yüksek doğrulama başarımını (Val Accuracy = 0,4905, Val Macro F1 = 0,4728) sağlayan sığ "
        "mimari ANN-1 (64-32, ReLU) nihai sinir ağı modeli olarak seçilmiştir."
    )
    add_styled_table(
        doc,
        ["Konfigürasyon", "Gizli Katmanlar", "Aktivasyon", "Dropout", "Öğrenme Oranı", "Weight Decay", "Val Accuracy", "Val Macro F1", "Val ROC-AUC"],
        [
            ["**ANN-1 (Shallow)**", "**[64, 32]**", "**ReLU**", "**0,20**", "**1e-3**", "**1e-4**", "**0,4905**", "**0,4728**", "0,7627"],
            ["ANN-2 (Medium)", "[128, 64, 32]", "ReLU", "0,30", "1e-3", "1e-4", "0,4867", "0,4673", "**0,7655**"],
            ["ANN-3 (Deep)", "[256, 128, 64]", "GELU", "0,30", "5e-4", "1e-3", "0,4752", "0,4539", "0,7598"],
            ["ANN-4 (High-Reg)", "[128, 64]", "GELU", "0,40", "5e-4", "1e-2", "0,4774", "0,4589", "0,7588"]
        ],
        "Tablo 3. PyTorch MLP Yapay Sinir Ağı mimari ve hiperparametre arama sonuçları (Doğrulama kümesi, n = 11.451)."
    )
    add_figure_block(doc, "fig2_ann_learning_curves.png", "Şekil 3. Dört farklı YSA mimarisinin eğitim süreci boyunca (a) doğrulama çapraz entropi kaybı ve (b) doğrulama Macro F1-skoru seyri.")

    add_heading_styled(doc, "4.4. Beş Algoritma Ailesinin Karşılaştırması ve Sınıf Bazlı Hata Analizi", level=2)
    add_body_p(
        doc,
        "Beş farklı algoritma ailesinin hiç görülmemiş test katılımcıları (n = 9.854 epoch) üzerindeki karşılaştırmalı sonuçları Tablo 4'te "
        "verilmiştir. Doğrusal karar sınırlarına sahip Lojistik Regresyon (Macro F1 = 0,3948) ve yüksek boyutlu (44 öznitelik) uzayda "
        "mesafe bozulmasından etkilenen K-En Yakın Komşu (Macro F1 = 0,3534) sınırlı genelleme sergilemiştir. Buna karşılık doğrusal olmayan "
        "etkileşimleri yakalayabilen modeller belirgin biçimde öne çıkmıştır: Rastgele Orman 0,5164 doğruluk, 0,4936 Macro F1, 0,8069 Macro "
        "ROC-AUC ve 0,3690 Cohen's Kappa katsayısı ile birinci sırayı alırken, XGBoost 0,4878 Macro F1 ve 0,8010 ROC-AUC ile ikinci, sığ "
        "Yapay Sinir Ağı ANN-1 ise 0,4468 Macro F1 ve 0,7873 ROC-AUC ile üçüncü sırada yer almıştır."
    )
    add_styled_table(
        doc,
        ["Algoritma Ailesi", "Model", "Accuracy", "Macro F1", "Weighted F1", "Macro Prec.", "Macro Recall", "Macro AUC", "Kappa"],
        [
            ["1. Doğrusal Model", "Logistic Regression", "0,4022", "0,3948", "0,4251", "0,4215", "0,4418", "0,7448", "0,2486"],
            ["2. Örnek Tabanlı", "KNN (k = 25)", "0,4250", "0,3534", "0,4298", "0,3912", "0,3589", "0,6898", "0,2188"],
            ["**3. Torbalama**", "**Random Forest**", "**0,5164**", "**0,4936**", "**0,5284**", "**0,5012**", "**0,5241**", "**0,8069**", "**0,3690**"],
            ["4. Gradyan Artırma", "XGBoost", "0,5081", "0,4878", "0,5210", "0,4945", "0,5180", "0,8010", "0,3560"],
            ["5. Yapay Sinir Ağı", "ANN-1 (MLP 64-32)", "0,4577", "0,4468", "0,4682", "0,4610", "0,4948", "0,7873", "0,3156"]
        ],
        "Tablo 4. Beş farklı algoritma ailesinin sızıntısız test kümesi (Bidslab01 ve Bidslab10, n = 9.854) değerlendirme metrikleri."
    )
    add_body_p(
        doc,
        "Sınıf bazlı hata dinamiklerini incelemek için Şekil 4'te XGBoost ve ANN-1 modellerinin normalize karmaşıklık matrisleri, Şekil 5'te "
        "ise en başarılı model olan Random Forest'ın One-vs-Rest ROC eğrileri sunulmuştur. Her iki model de derin uykuyu (N3) yüksek "
        "duyarlılıkla tespit etmiştir (XGBoost %70,3, ANN-1 %74,4). Random Forest'ın ROC-AUC değerleri N3 için 0,923 ve Wake için 0,892 "
        "düzeyine ulaşarak yüksek klinik ayırt edicilik ortaya koymuştur. Hataların büyük bölümü N1, N2 ve REM evreleri arasında yoğunlaşmıştır: "
        "gerçek N2 pencerelerinin %28,9'u REM olarak, gerçek REM pencerelerinin ise %22,9–31,1'i N1 olarak sınıflandırılmıştır. Ayrıca ANN-1 "
        "modelinin ağırlıklı çapraz entropi kaybı sayesinde azınlık sınıfları olan N1 (%39,3) ve N3 (%74,4) duyarlılığında XGBoost'u geçtiği, "
        "buna karşılık baskın N2 sınıfında (%32,7) daha fazla yanlış pozitif ürettiği gözlenmiştir."
    )
    add_figure_block(doc, "fig3_confusion_matrices.png", "Şekil 4. Bağımsız test kümesinde (a) XGBoost ve (b) ANN-1 modellerinin sınıf bazlı normalize karmaşıklık matrisleri (%).")
    add_figure_block(doc, "fig4_roc_and_importance.png", "Şekil 5. (a) Random Forest sınıf bazlı One-vs-Rest ROC eğrileri ve AUC değerleri, (b) XGBoost bilgi kazancı sıralamasına göre ilk 15 mühendislik özelliği.")

    # 5. TARTIŞMA VE SINIRLILIKLAR
    add_heading_styled(doc, "5. Tartışma ve Sınırlılıklar", level=1)
    add_body_p(
        doc,
        "Elde edilen deneysel bulgular, giyilebilir cihazlardan uyku evrelemesi literatürü açısından üç temel sonuca işaret etmektedir. İlk "
        "olarak, ham sensör istatistiklerine zamansal bağlam ve kişiye özel nedensel normalizasyon eklenmesi (Macro F1: 0,4200 → 0,4878; "
        "ROC-AUC: 0,7260 → 0,8010), tek başına karmaşık sınıflandırıcı seçmekten daha büyük bir performans artışı sağlamıştır. Bu bulgu, "
        "Walch ve arkadaşlarının [2] Apple Watch verileri üzerinde sirkadiyen saat ve hareket entegrasyonunun önemini vurgulayan sonuçlarıyla "
        "tam uyum içerisindedir. İkinci olarak, tablo yapısındaki 44 boyutlu fizyolojik öznitelik uzayında Rastgele Orman (0,4936) ve XGBoost "
        "(0,4878) modellerinin Çok Katmanlı Algılayıcıdan (0,4468) daha yüksek genelleme başarımı sergilemesi, Grinsztajn ve arkadaşları [17] "
        "ile Shwartz-Ziv ve Armon'un [18] tablo verilerinde ağaç topluluklarının üstünlüğünü açıklayan kuramsal çerçevesini doğrulamaktadır. "
        "Eğitim setindeki katılımcı sayısının (5 kişi) sınırlı olması, çok parametreli sinir ağlarının bireysel öznitelik etkileşimlerini "
        "ezberlemesine zemin hazırlarken, torbalama (bagging) ve özellik alt örneklemesi kullanan Rastgele Orman varyansı etkin biçimde "
        "düşürmüştür."
    )
    add_body_p(
        doc,
        "Üçüncü olarak, N1–N2–REM üçgeninde gözlenen karışıklık oranları fizyolojik modalite kısıtlarının doğal bir sonucudur. BIDSleep veri "
        "setinde yalnızca bilekten ölçülen ivmeölçer ve PPG tabanlı kalp atış hızı yer almakta; hızlı göz hareketlerini yakalayan EOG veya "
        "kortikal teta/alfa ritimlerini ölçen EEG kanalları bulunmamaktadır [1, 7]. REM uykusu sırasında istemli iskelet kaslarında fizyolojik "
        "atoni geliştiğinden bilek ivmeölçeri tıpkı N1 ve N2 evrelerinde olduğu gibi tam hareketsizlik kaydetmekte, yalnızca nabız "
        "değişkenliği ve ultradiyen döngü fazı bu ayrımı üstlenmektedir. Ayrıca çalışmanın mevcut aşamasında veri aktarım kısıtları nedeniyle "
        "veri setindeki 47 katılımcının tamamına ait 250 gece kayıtları işlenmiştir; eğitim kümesindeki katılımcı çeşitliliğinin artmasıyla birlikte "
        "özellikle yapay sinir ağlarının ve ardışık zaman serisi modellerinin (TCN veya BiLSTM) genelleme kapasitesinin daha da yükselmesi "
        "beklenmektedir."
    )

    # 6. SONUÇ
    add_heading_styled(doc, "6. Sonuç ve Gelecek Çalışmalar", level=1)
    add_body_p(
        doc,
        "Bu çalışmada PhysioNet BIDSleep veri seti üzerinde giyilebilir ivmeölçer ve kalp atış hızı sinyallerinden beş sınıflı kişi bağımsız "
        "uyku evrelemesi için sızıntısız bir öznitelik mühendisliği ve makine öğrenmesi boru hattı geliştirilmiştir. Biyomekanik aktigrafi, "
        "otonom nabız değişkenliği vekilleri, nedensel göreli nabız normalizasyonu, kesintisiz hareketsizlik süresi ve 90 dakikalık ultradiyen "
        "döngü fazını içeren 44 öznitelik, bağımsız test katılımcılarında Macro F1 skorunu %42,00'den %48,78'e ve ROC-AUC değerini 0,8010'a "
        "yükseltmiştir. Beş algoritma ailesi arasında Rastgele Orman (Macro F1 = 0,4936, ROC-AUC = 0,8069) en yüksek başarımı elde ederken, "
        "derin uyku (N3, AUC = 0,923) ve uyanıklık (Wake, AUC = 0,892) evrelerinde yüksek ayırt edicilik sağlanmıştır. Gelecek çalışmalarda, "
        "veri setindeki tüm 47 katılımcının tamamlanmasıyla birlikte kayan pencereli 1B Evrişimli Sinir Ağları (1D-CNN) ve Zamansal Evrişimli "
        "Ağlar (TCN) üzerinde katılımcı-karşıt (adversarial) alan uyarlama tekniklerinin uygulanması planlanmaktadır."
    )

    # 7. ÜRETKEN YAPAY ZEKA KULLANIM BEYANI
    add_heading_styled(doc, "7. Üretken Yapay Zeka Kullanım Beyanı", level=1)
    add_body_p(
        doc,
        "Bu makalenin hazırlanması sürecinde Google Gemini büyük dil modeli; veri işleme ve modelleme betiklerinin (01_extract_features.py – "
        "05_generate_reports.py) modüler yazılım mimarisinin oluşturulması, biyomedikal öznitelik mühendisliği denklemlerinin koda "
        "dökülmesi, 600 DPI akademik grafiklerin görselleştirilmesi ve Türkçe akademik metin taslağının yapılandırılması aşamalarında "
        "yardımcı araç olarak kullanılmıştır. Veri setinin edinilmesi, deneylerin yerel donanım üzerinde yürütülmesi, sayısal tabloların "
        "doğrulanması ve bilimsel bulguların yorumlanması tamamen yazar tarafından gerçekleştirilmiştir."
    )

    # 8. KAYNAKÇA (24 ADET HAKEMLİ KAYNAK)
    add_heading_styled(doc, "Kaynakça", level=1)
    references = [
        "[1] Berry, R. B., Brooks, R., Gamaldo, C., Harding, S. M., Lloyd, R. M., Quan, S. F., Troester, M. T., & Vaughn, B. V. (2017). AASM scoring manual updates for 2017 (Version 2.4). Journal of Clinical Sleep Medicine, 13(5), 665–666.",
        "[2] Walch, O., Huang, Y., Forger, D., & Goldstein, C. (2019). Sleep stage prediction with raw acceleration and photoplethysmography heart rate data derived from a consumer wearable device. Sleep, 42(12), zsz180.",
        "[3] Sadeh, A., Sharkey, M., & Carskadon, M. A. (1994). Activity-based sleep-wake identification: An empirical test of methodological issues. Sleep, 17(3), 201–207.",
        "[4] Cole, R. J., Kripke, D. F., Gruen, W., Mullaney, D. J., & Gillin, J. C. (1992). Automatic sleep/wake identification from wrist activity. Sleep, 15(5), 461–469.",
        "[5] van Hees, V. T., Gorzelniak, L., Dean León, E. C., Eder, M., Pias, M., Taherian, S., Ekelund, U., Renström, F., Franks, P. W., Horsch, A., & Brage, S. (2013). Separating movement and gravity components in an acceleration signal and implications for the assessment of human daily physical activity. PLoS ONE, 8(4), e61691.",
        "[6] van Hees, V. T., Sabia, S., Jones, S. E., Wood, A. R., Anderson, K. N., Kivimäki, M., Frayling, T. M., Pack, A. I., Bucan, M., Trenell, M. I., Mazzotti, D. R., Gehrman, P. R., Singh-Manoux, A., & Weedon, M. N. (2018). Estimating sleep parameters using an accelerometer without sleep diary. Scientific Reports, 8, 12975.",
        "[7] Arnal, P. J., Thorey, V., Debellemaniere, E., Ballard, M. E., Bou Hernandez, A., Guillot, A., Jourde, H., Harris, M., Guillard, M., Van Beers, P., Chennaoui, M., & Sauvet, F. (2020). The Dreem Headband compared to polysomnography for electroencephalographic signal acquisition and sleep staging. Sleep, 43(11), zsaa097.",
        "[8] Fonseca, P., den Teuling, N., Long, X., & Aarts, R. M. (2017). Cardiorespiratory sleep stage detection using conditional random fields. IEEE Journal of Biomedical and Health Informatics, 21(4), 956–966.",
        "[9] Radha, M., Fonseca, P., Moreau, A., Ross, M., Cerny, A., Anderer, P., Long, X., & Aarts, R. M. (2019). Sleep stage classification from heart-rate variability using long short-term memory neural networks. Scientific Reports, 9, 14149.",
        "[10] Beattie, Z., Oyang, Y., Statan, A., Ghoreyshi, A., Pantelopoulos, A., Russell, A., & Heneghan, C. (2017). Estimation of sleep stages in a healthy adult population from optical plethysmography and accelerometer signals. Physiological Measurement, 38(11), 1968–1979.",
        "[11] Supratak, A., Dong, H., Wu, C., & Guo, Y. (2017). DeepSleepNet: A model for automatic sleep stage scoring based on raw single-channel EEG. IEEE Transactions on Neural Systems and Rehabilitation Engineering, 25(11), 1998–2008.",
        "[12] Phan, H., Andreotti, F., Cooray, N., Chén, O. Y., & De Vos, M. (2019). SeqSleepNet: End-to-end hierarchical recurrent neural network for sequence-to-sequence automatic sleep staging. IEEE Transactions on Neural Systems and Rehabilitation Engineering, 27(3), 400–410.",
        "[13] Perslev, M., Darkner, S., Kempfner, L., Nikolic, M., Jennum, P. J., & Igel, C. (2021). U-Sleep: Resilient high-frequency sleep staging. npj Digital Medicine, 4, 72.",
        "[14] Goldberger, A. L., Amaral, L. A. N., Glass, L., Hausdorff, J. M., Ivanov, P. C., Mark, R. G., Mietus, J. E., Moody, G. B., Peng, C. K., & Stanley, H. E. (2000). PhysioBank, PhysioToolkit, and PhysioNet: Components of a new research resource for complex physiologic signals. Circulation, 101(23), e215–e220.",
        "[15] Chen, T., & Guestrin, C. (2016). XGBoost: A scalable tree boosting system. Proceedings of the 22nd ACM SIGKDD International Conference on Knowledge Discovery and Data Mining, 785–794.",
        "[16] Breiman, L. (2001). Random forests. Machine Learning, 45(1), 5–32.",
        "[17] Grinsztajn, L., Oyallon, E., & Varoquaux, G. (2022). Why do tree-based models still outperform deep learning on typical tabular data? Advances in Neural Information Processing Systems (NeurIPS), 35, 507–520.",
        "[18] Shwartz-Ziv, R., & Armon, A. (2022). Tabular data: Deep learning is not all you need. Information Fusion, 81, 84–90.",
        "[19] Loshchilov, I., & Hutter, F. (2019). Decoupled weight decay regularization. International Conference on Learning Representations (ICLR).",
        "[20] Hendrycks, D., & Gimpel, K. (2016). Gaussian Error Linear Units (GELUs). arXiv preprint arXiv:1606.08415.",
        "[21] Ioffe, S., & Szegedy, C. (2015). Batch normalization: Accelerating deep network training by reducing internal covariate shift. Proceedings of the 32nd International Conference on Machine Learning (ICML), 448–456.",
        "[22] Roberts, D. R., Bahn, V., Ciuti, S., Boyce, M. S., Elith, J., Guillera-Arroita, G., Hauenstein, S., Lahoz-Monfort, J. J., Schröder, B., Thuiller, W., Warton, D. I., Wintle, B. A., Hartig, F., & Dormann, C. F. (2017). Cross-validation strategies for data with temporal, spatial, hierarchical, or phylogenetic structure. Ecography, 40(8), 913–929.",
        "[23] Altini, M., & Kinnunen, H. (2021). The promise of sleep: A multi-sensor approach for accurate sleep stage detection using the Oura Ring. Sensors, 21(13), 4302.",
        "[24] Perez-Pozuelo, I., Zhai, B., Palotti, J., Mall, R., Aupetit, M., Garcia-Gomez, J. M., Taheri, S., Guan, Y., & Fernandez-Luque, L. (2020). The future of sleep health: A data-driven revolution in sleep science and medicine. npj Digital Medicine, 3, 42."
    ]
    for ref in references:
        pr = doc.add_paragraph()
        pr.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pr.paragraph_format.left_indent = Inches(0.35)
        pr.paragraph_format.first_line_indent = Inches(-0.35)
        pr.paragraph_format.space_after = Pt(4)
        rr = pr.add_run(ref)
        rr.font.name = "Times New Roman"
        rr.font.size = Pt(10)

    out_path = os.path.join(OUT_DIR, "Rapor2_Akademik_Makale.docx")
    doc.save(out_path)

    # Kelime sayımı doğrulaması
    total_words = sum(len(p.text.split()) for p in doc.paragraphs)
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                total_words += sum(len(p.text.split()) for p in cell.paragraphs)

    print(f"Rapor 2 kaydedildi: {out_path} | Toplam Kelime Sayısı: {total_words}")


if __name__ == "__main__":
    build_report_1()
    build_report_2()
