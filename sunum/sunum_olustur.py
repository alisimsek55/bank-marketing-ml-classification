# -*- coding: utf-8 -*-
"""YZL 455 sunumunu uretir: sunum/YZL455_Sunum.pptx
Tum sayilar ciktilar/ altindaki dosyalardan okunur (kodda sabit sayi yok).
Calistirma: .venv\\Scripts\\python sunum\\sunum_olustur.py
"""
import argparse, datetime, json, math, sys
from importlib.metadata import version
from pathlib import Path
import pandas as pd
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

KOK = Path(__file__).resolve().parent.parent
CIK = KOK / "ciktilar"
SEK = CIK / "sekiller"
CM = CIK / "confusion"

_ap = argparse.ArgumentParser()
_ap.add_argument("--teslim", action="store_true", help="ekip_yerel.json ile tam ekip bilgili surum (teslim_cikti/)")
ARGS = _ap.parse_args()
if ARGS.teslim:
    _yol = KOK / "ekip_yerel.json"
    if not _yol.is_file():
        sys.exit(f"HATA: --teslim icin {_yol} bulunamadi.")
    UYELER = json.loads(_yol.read_text(encoding="utf-8"))["uyeler"]
    CIKTI = KOK / "teslim_cikti" / "YZL455_Sunum.pptx"
else:
    UYELER = [{"ad": "Ali Şimşek", "no": None, "algoritmalar": ["KNN", "Karar Ağacı"]},
              {"ad": "Ekip üyesi 2", "no": None, "algoritmalar": ["Naive Bayes", "Lojistik Regresyon"]},
              {"ad": "Ekip üyesi 3", "no": None, "algoritmalar": ["SVM", "Random Forest"]}]
    CIKTI = Path(__file__).resolve().parent / "YZL455_Sunum.pptx"
CIKTI.parent.mkdir(parents=True, exist_ok=True)
SAHIP = {a: u["ad"] for u in UYELER for a in u["algoritmalar"]}
ADLAR_TUM = ", ".join(u["ad"] for u in UYELER)
YAZAR_ADI = "Ali Şimşek"

NBSP = " "
BASLIK_FONT, METIN_FONT = "Arial Black", "Arial"
LACIVERT = RGBColor(0x1F, 0x3A, 0x5F)
GRI = RGBColor(0x44, 0x44, 0x44)
ACIK = RGBColor(0xEA, 0xF0, 0xF7)
VURGU = RGBColor(0xFF, 0xE8, 0x99)
BEYAZ = RGBColor(0xFF, 0xFF, 0xFF)
W, H = 13.333, 7.5

# ---------------------------------------------------------------- veri
ozet = json.loads((CIK / "ozet.json").read_text(encoding="utf-8"))
SONUC = ozet["en_iyi_sonuclar"]
ALGO = []
for r in SONUC:
    if r["algoritma"] not in ALGO:
        ALGO.append(r["algoritma"])
DOSYA = {"KNN": "KNN", "Karar Ağacı": "KararAgaci", "Naive Bayes": "NaiveBayes",
         "Lojistik Regresyon": "LojistikRegresyon", "SVM": "SVM", "Random Forest": "RandomForest"}
ISI = {"KNN": "05_knn_isi_haritasi.png", "Karar Ağacı": "06_karar_agaci_isi_haritasi.png",
       "SVM": "07_svm_isi_haritasi.png"}


def sy(x, n=3):
    return f"{x:.{n}f}".replace(".", ",")


def tam(n):
    return f"{int(n):,}".replace(",", NBSP)


def yuzde(x, n=1):
    return f"%{x * 100:.{n}f}".replace(".", ",")


def bul(algo, smote):
    return next(r for r in SONUC if r["algoritma"] == algo and r["smote"] == smote)


YOK, VAR, NC = "SMOTE yok", "SMOTE var", "SMOTENC"
KOS = [YOK, VAR, NC]
KOS_ETK = {YOK: "yok", VAR: "var", NC: "SMOTENC"}
n_test = ozet["test_boyut"]
test_no = ozet["test_sinif_sayilari"]["no"]
test_yes = ozet["test_sinif_sayilari"]["yes"]
taban_dogruluk = test_no / n_test
# --- yeniden uretilmis temel sayilar
tum_no, tum_yes = ozet["sinif_sayilari_tum"]["no"], ozet["sinif_sayilari_tum"]["yes"]

# ---------------------------------------------------------------- pptx yardimcilari
prs = Presentation()
prs.slide_width, prs.slide_height = Inches(W), Inches(H)
BOS = prs.slide_layouts[6]
KONTROL = []  # (slayt_no, ad, metin, genislik_in, yukseklik_in, pt)


def yeni(baslik, alt=None):
    s = prs.slides.add_slide(BOS)
    no = len(prs.slides)
    # ust serit
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(W), Inches(0.12))
    sh.fill.solid(); sh.fill.fore_color.rgb = LACIVERT; sh.line.fill.background()
    metin(s, baslik, 0.5, 0.25, 12.3, 0.8, 26, font=BASLIK_FONT, renk=LACIVERT, bold=False, anchor=MSO_ANCHOR.MIDDLE)
    if alt:
        metin(s, alt, 0.5, 1.0, 12.3, 0.4, 16, renk=GRI)
    metin(s, f"YZL 455  |  Ostim Teknik Üniversitesi  |  {no}", 0.5, 7.05, 12.3, 0.35, 12, renk=GRI, hiza=PP_ALIGN.RIGHT)
    return s


def metin(s, text, x, y, w, h, pt=16, font=METIN_FONT, renk=GRI, bold=False, hiza=PP_ALIGN.LEFT,
          anchor=MSO_ANCHOR.TOP, kontrol=True):
    """text: str ya da satir listesi. '- ' ile baslayan satirlar madde isareti alir."""
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = Inches(0.03)
    satirlar = text if isinstance(text, list) else [text]
    tum = []
    for i, ln in enumerate(satirlar):
        b = False
        if isinstance(ln, tuple):
            ln, b = ln
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = hiza
        p.space_after = Pt(4)
        if ln.startswith("- "):
            ln = "• " + ln[2:]
        r = p.add_run(); r.text = ln
        r.font.size = Pt(pt); r.font.name = font; r.font.bold = bold or b
        r.font.color.rgb = renk
        tum.append(ln)
    if kontrol:
        KONTROL.append((len(prs.slides), "metin", tum, w - 0.1, h - 0.06, pt, font))
    return tb


def resim(s, yol, x, y, w, h, hiza="orta"):
    """Orani koruyarak (x,y,w,h) kutusuna sigdirir."""
    iw, ih = Image.open(yol).size
    oran = min(w / iw, h / ih)
    pw, ph = iw * oran, ih * oran
    px = x + (w - pw) / 2
    py = y
    s.shapes.add_picture(str(yol), Inches(px), Inches(py), Inches(pw), Inches(ph))
    return ph


def kutu(s, x, y, w, h, text, pt=14, dolgu=ACIK, renk=LACIVERT, bold=True):
    sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = dolgu
    sh.line.color.rgb = LACIVERT; sh.line.width = Pt(1.25)
    tf = sh.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.05)
    lines = text if isinstance(text, list) else [text]
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = ln
        r.font.size = Pt(pt); r.font.name = METIN_FONT; r.font.bold = bold; r.font.color.rgb = renk
    KONTROL.append((len(prs.slides), "kutu", lines, w - 0.1, h - 0.1, pt, METIN_FONT))
    return sh


def ok(s, x1, y1, x2, y2):
    c = s.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = LACIVERT; c.line.width = Pt(2)
    ln = c.line._get_or_add_ln()
    from lxml import etree
    te = etree.SubElement(ln, "{http://schemas.openxmlformats.org/drawingml/2006/main}tailEnd")
    te.set("type", "triangle")


def tablo(s, veri, x, y, w, kol_w, satir_h=0.34, pt=12, vurgu=None, ilk_kol_sola=True):
    """veri: 2B liste (ilk satir baslik). vurgu: {(r,c)} kume. kol_w: oransal genislikler."""
    nr, nc = len(veri), len(veri[0])
    gs = s.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(w), Inches(satir_h * nr))
    t = gs.table
    toplam = sum(kol_w)
    for j, kw in enumerate(kol_w):
        t.columns[j].width = Inches(w * kw / toplam)
    for i in range(nr):
        t.rows[i].height = Inches(satir_h)
        for j in range(nc):
            c = t.cell(i, j)
            c.margin_left = c.margin_right = Inches(0.05)
            c.margin_top = c.margin_bottom = Inches(0.02)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = c.text_frame; tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if (j == 0 and ilk_kol_sola) else PP_ALIGN.CENTER
            r = p.add_run(); r.text = str(veri[i][j])
            r.font.size = Pt(pt); r.font.name = METIN_FONT
            c.fill.solid()
            if i == 0:
                c.fill.fore_color.rgb = LACIVERT
                r.font.color.rgb = BEYAZ; r.font.bold = True
            else:
                c.fill.fore_color.rgb = VURGU if (vurgu and (i, j) in vurgu) else (ACIK if i % 2 == 0 else BEYAZ)
                r.font.color.rgb = RGBColor(0, 0, 0)
                r.font.bold = bool(vurgu and (i, j) in vurgu)
            KONTROL.append((len(prs.slides), "hucre", [str(veri[i][j])],
                            w * kol_w[j] / toplam - 0.1, satir_h - 0.04, pt, METIN_FONT))
    return gs


# ---------------------------------------------------------------- 1 baslik
s = prs.slides.add_slide(BOS)
bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(W), Inches(H))
bg.fill.solid(); bg.fill.fore_color.rgb = LACIVERT; bg.line.fill.background()
metin(s, "Banka Telefonla Pazarlama Verisinde Vadeli Mevduat Tahmini", 0.8, 1.5, 11.7, 1.4, 34,
      font=BASLIK_FONT, renk=BEYAZ, anchor=MSO_ANCHOR.MIDDLE)
metin(s, "Altı Sınıflandırma Algoritmasının Karşılaştırılması", 0.8, 3.0, 11.7, 0.7, 26,
      font=BASLIK_FONT, renk=VURGU)
metin(s, ["YZL 455 Makine Öğrenmesi Dönem Projesi",
          "Ostim Teknik Üniversitesi, Yazılım Mühendisliği",
          ADLAR_TUM], 0.8, 4.4, 11.7, 1.6, 18, renk=BEYAZ)

# ---------------------------------------------------------------- 2 ekip
s = yeni("Ekip ve Görev Dağılımı")
EKIP = [(u["ad"], u["no"], " + ".join(u["algoritmalar"])) for u in UYELER]
for i, (ad, no, gorev) in enumerate(EKIP):
    x = 0.6 + i * 4.15
    kutu(s, x, 1.9, 3.9, 0.9, ad, 18, dolgu=LACIVERT, renk=BEYAZ)
    if no:
        metin(s, f"Öğrenci no: {no}", x, 3.0, 3.9, 0.45, 16, hiza=PP_ALIGN.CENTER)
    kutu(s, x, 3.6, 3.9, 1.1, gorev, 18)
metin(s, "Her üye kendi algoritmalarının parametre denemelerini, değerlendirmesini ve yorumunu hazırladı; "
         "ortak ön işleme ve karşılaştırma tek bir betikte (main.py) birleştirildi.",
      0.6, 5.3, 12.1, 1.0, 16)

# ---------------------------------------------------------------- 3 genel bakis
s = yeni("Genel Bakış: Problem ve Akış")
metin(s, ["- Problem: Müşteri, bankanın telefon kampanyası sonunda vadeli mevduat açacak mı (y: yes/no)?",
          "- Tür: denetimli, ikili sınıflandırma; ilgilenilen sınıf yes (pozitif sınıf).",
          f"- Zorluk: sınıflar dengesiz, yes oranı yalnızca {yuzde(ozet['yes_orani'])}.",
          "- Amaç: 6 algoritmayı SMOTE yok / SMOTE var / SMOTENC koşullarında karşılaştırmak; ana ölçüt pozitif sınıf F1."],
      0.6, 1.3, 12.1, 2.4, 18)
adimlar = ["Veri\n(UCI Bank\nMarketing)", "Ön işleme\n(kodlama,\nbölme,\nölçekleme)", "SMOTE /\nSMOTENC\n(yalnız\neğitim)",
           "6 model\n(parametre\ndenemesi)", "Değerlendirme\n(F1, AUC,\nkarışıklık\nmatrisi)"]
bw, gap = 2.0, 0.5
for i, a in enumerate(adimlar):
    x = 0.6 + i * (bw + gap)
    kutu(s, x, 4.3, bw, 1.7, a.split("\n"), 15)
    if i < len(adimlar) - 1:
        ok(s, x + bw + 0.03, 5.15, x + bw + gap - 0.03, 5.15)
metin(s, "SMOTE yok yolu da vardır: ön işlemeden doğrudan modele gidilir ve üç koşul karşılaştırılır.",
      0.6, 6.25, 12.1, 0.5, 14)

# ---------------------------------------------------------------- 4 veri seti
s = yeni("Veri Seti: UCI Bank Marketing")
metin(s, ["- Kaynak: Moro, Rita ve Cortez (UCI, 2014); makale: Moro vd. (2014). Lisans CC BY 4.0.",
          f"- {tam(ozet['veri_satir'])} satır, 16 öznitelik + hedef (y).",
          "- Portekizli bir bankanın telefonla pazarlama kampanyaları.",
          f"- Sınıf dağılımı: no {tam(tum_no)} ({yuzde(tum_no / ozet['veri_satir'])}), "
          f"yes {tam(tum_yes)} ({yuzde(tum_yes / ozet['veri_satir'])}).",
          f"- Dengesizlik oranı yaklaşık {sy(tum_no / tum_yes, 1)}:1; hepsine no diyen bir model "
          f"{yuzde(tum_no / ozet['veri_satir'])} doğruluk alır."],
      0.5, 1.3, 6.6, 5.3, 16)
resim(s, SEK / "01_sinif_dagilimi.png", 7.3, 1.4, 5.6, 5.3)

# ---------------------------------------------------------------- 5 ortam
s = yeni("Ortam ve Kütüphaneler")
py = ".".join(map(str, sys.version_info[:3]))
satirlar = [["Bileşen", "Sürüm", "Kullanım"],
            ["Python", py, "Programlama dili"],
            ["pandas", version("pandas"), "Veri okuma, kodlama"],
            ["numpy", version("numpy"), "Sayısal işlemler"],
            ["scikit-learn", version("scikit-learn"), "Modeller, ölçütler, bölme, ölçekleme"],
            ["imbalanced-learn", version("imbalanced-learn"), "SMOTE, SMOTENC"],
            ["matplotlib", version("matplotlib"), "Grafikler"],
            ["seaborn", version("seaborn"), "Isı haritası, grafikler"],
            ["python-pptx", version("python-pptx"), "Bu sunumun üretimi"]]
tablo(s, satirlar, 1.2, 1.5, 10.9, [3, 2, 6], satir_h=0.5, pt=16)
metin(s, "Deney çıktıları tek komutla yeniden üretilir (random_state=1): python main.py", 1.2, 6.3, 10.9, 0.5, 16)

# ---------------------------------------------------------------- 6 on isleme 1
s = yeni("Ön İşleme (1/2): Temizleme, Kodlama, Bölme")
n_ham = ozet["veri_sutun_ham"]
metin(s, [("1. duration sütununu çıkar (veri sızıntısı)", True),
          "   Görüşme süresi arama bitmeden bilinmez; sonucu zaten belirler. Gerçekçi tahmin için çıkarıldı.",
          ("2. Kodlama", True),
          f"   default, housing, loan: yes/no, 0/1. {', '.join(ozet['one_hot_sutunlari'])}: one-hot. "
          f"Sonuç: {ozet['ozniteligi_kodlama_sonrasi']} öznitelik.",
          ("3. Eğitim / test bölmesi: %70 / %30, stratified", True),
          f"   Eğitim {tam(ozet['egitim_boyut'])}, test {tam(ozet['test_boyut'])} satır; "
          f"test kümesinde no {tam(test_no)}, yes {tam(test_yes)}.",
          ("4. Min-Max normalleştirme [0, 1]", True),
          "   Ölçekleyici yalnız eğitim kümesine fit edilir, teste yalnız dönüşüm uygulanır (sızıntı yok)."],
      0.6, 1.3, 12.1, 5.4, 18)

# ---------------------------------------------------------------- 7 on isleme 2 SMOTE
s = yeni("Ön İşleme (2/2): SMOTE (Yalnız Eğitim Kümesine)")
so, ss = ozet["smote_oncesi_egitim"], ozet["smote_sonrasi_egitim"]
tablo(s, [["Eğitim kümesi", "no", "yes"],
          ["SMOTE öncesi", tam(so["no"]), tam(so["yes"])],
          ["SMOTE sonrası", tam(ss["no"]), tam(ss["yes"])]],
      0.5, 1.4, 5.6, [3, 2, 2], satir_h=0.55, pt=16)
metin(s, ["- SMOTE (Chawla vd., 2002): azınlık sınıfı için komşular arasında sentetik örnek üretir.",
          "- Test kümesi dokunulmaz; gerçek dağılım korunur.",
          f"- Sonuç: eğitimde sınıflar eşitlenir ({tam(ss['no'])} / {tam(ss['yes'])}).",
          "- Karşılaştırma: her algoritma SMOTE yok, SMOTE var ve SMOTENC olarak ayrı ayrı eğitilir (sonraki slayt)."],
      0.5, 3.3, 5.6, 3.5, 16)
resim(s, SEK / "04_smote_oncesi_sonrasi.png", 6.3, 1.5, 6.6, 5.0)

# ---------------------------------------------------------------- SMOTE vs SMOTENC
s = yeni("SMOTE ve SMOTENC")
gs, gn = ozet["smote_gecersiz_sentetik_orani"], ozet["smotenc_gecersiz_sentetik_orani"]
metin(s, ["- Standart SMOTE tüm sütunları sürekli sayar: one-hot/ikili sütunlarda ara değer üretir (ör. job_admin = 0,4 ve job_technician = 0,6).",
          "- SMOTENC (Chawla vd., 2002): kategorik sütunlara komşuların en sık kategorisini atar; sayısal sütunlarda ara değer üretir.",
          f"- Kategorik sütunlar one-hot öncesi ham verilir ({', '.join(ozet['smotenc_kategorik_sutunlar'])}); k = 5, random_state = 1.",
          f"- Sınıf sayıları SMOTE ile aynı: {tam(ozet['smotenc_sonrasi_egitim']['no'])} / {tam(ozet['smotenc_sonrasi_egitim']['yes'])}."],
      0.5, 1.2, 6.3, 3.9, 15)
tablo(s, [["Yöntem", "Sentetik satır", "0/1 dışı değer içeren"],
          ["SMOTE", tam(ozet["sentetik_satir_sayisi"]), yuzde(gs)],
          ["SMOTENC", tam(ozet["sentetik_satir_sayisi"]), yuzde(gn)]],
      0.5, 5.3, 6.3, [2, 2.2, 3], satir_h=0.5, pt=14)
f1t = [["Algoritma", "F1 yok", "F1 var", "F1 SMOTENC"]]
vgf = set()
for i, a in enumerate(ALGO, start=1):
    v = [bul(a, k)["f1_yes"] for k in KOS]
    f1t.append([a] + [sy(x) for x in v])
    vgf.add((i, 1 + v.index(max(v))))
tablo(s, f1t, 7.1, 1.3, 5.8, [2.6, 1.2, 1.2, 1.6], satir_h=0.5, pt=14, vurgu=vgf)
nc_gec = [a for a in ALGO if bul(a, NC)["f1_yes"] > bul(a, VAR)["f1_yes"]]
assert not nc_gec
metin(s, ["Sarı: satırdaki en yüksek F1 (yes sınıfı, test).",
          "SMOTENC hiçbir algoritmada standart SMOTE'u geçmedi; geçerli sentetik örnek F1'i artırmadı (tek bölme, tek tohum)."],
      7.1, 4.95, 5.8, 1.9, 14)

# ---------------------------------------------------------------- 8-13 algoritma slaytlari
UYARI = {"SVM": f"SVM, hız için {tam(ozet['svm_egitim_ornek'])} satırlık stratified alt örneklemle eğitildi "
                f"(no {tam(ozet['svm_ornek_sinif']['no'])}, yes {tam(ozet['svm_ornek_sinif']['yes'])}; SMOTE sonrası "
                f"{tam(ozet['svm_ornek_smote_sonrasi']['no'])} / {tam(ozet['svm_ornek_smote_sonrasi']['yes'])}, SMOTENC sonrası da aynı). "
                "Test kümesi tam.",
         "KNN": "k = 3...10 ve 4 uzaklık ölçütü denendi.",
         "Karar Ağacı": "max_depth ve ölçüt (gini / entropy) denendi.",
         "Naive Bayes": "GaussianNB ve BernoulliNB denendi.",
         "Lojistik Regresyon": "Düzenlileştirme gücü C denendi.",
         "Random Forest": "n_estimators ve max_depth denendi."}


def deneme_df(algo):
    d = pd.read_csv(CIK / "denemeler" / f"{DOSYA[algo]}.csv", keep_default_na=False)
    d["f1_yes"] = d["f1_yes"].astype(float)
    return d


def deneme_tablosu(algo):
    d = deneme_df(algo)
    metr = {"smote", "accuracy", "precision_yes", "recall_yes", "f1_yes", "roc_auc", "f1_macro",
            "f1_weighted", "sure_sn"}
    pk = [c for c in d.columns if c not in metr]
    pv = d.pivot_table(index=pk, columns="smote", values="f1_yes", sort=False)
    mx = {k: pv[k].max() for k in KOS}
    satir = [[" / ".join(pk), "F1 yok", "F1 var", "F1 SMOTENC"]]
    vg = set()
    for i, (idx, row) in enumerate(pv.iterrows(), start=1):
        idx = idx if isinstance(idx, tuple) else (idx,)
        satir.append([", ".join((str(v)[:-2] if str(v).endswith(".0") else str(v)).replace(".", ",") for v in idx)] + [sy(row[k]) for k in KOS])
        for j, k in enumerate(KOS, start=1):
            if abs(row[k] - mx[k]) < 1e-12: vg.add((i, j))
    return satir, vg


def deneme_ozeti(algo):
    d = deneme_df(algo)
    out = []
    for k in KOS:
        x = d[d.smote == k].f1_yes
        out.append(f"- {k}: {len(x)} ayar, F1 {sy(x.min())} - {sy(x.max())}")
    return out


for algo in ALGO:
    ar = [bul(algo, k) for k in KOS]
    s = yeni(f"{algo}", None)
    metin(s, f"Sorumlu: {SAHIP[algo]}", 8.0, 0.35, 4.9, 0.6, 16, renk=GRI, hiza=PP_ALIGN.RIGHT,
          anchor=MSO_ANCHOR.MIDDLE)
    # sol ust: deneme ozeti
    if algo in ISI:
        metin(s, [("Parametre denemeleri (F1, yes sınıfı)", True)] + deneme_ozeti(algo)
              + ["Isı haritası bir sonraki slaytta."], 0.5, 1.2, 7.3, 2.9, 15)
    else:
        tb, vg = deneme_tablosu(algo)
        n = len(tb)
        tablo(s, tb, 0.5, 1.25, 7.3, [4, 2, 2, 2.4], satir_h=min(0.4, 2.7 / n), pt=12, vurgu=vg)
    # sol orta: olcut tablosu
    ol = [["", "Doğruluk", "Kesinlik", "Duyarlılık", "F1", "ROC-AUC", "Macro F1"]]
    for r in ar:
        ol.append([r["smote"], sy(r["accuracy"]), sy(r["precision_yes"]), sy(r["recall_yes"]),
                   sy(r["f1_yes"]), sy(r["roc_auc"]), sy(r["f1_macro"])])
    vg = set()
    for j, key in enumerate(["accuracy", "precision_yes", "recall_yes", "f1_yes", "roc_auc", "f1_macro"], start=1):
        vals = [r[key] for r in ar]
        vg.add((1 + vals.index(max(vals)), j))
    tablo(s, ol, 0.5, 4.2, 7.3, [1.9, 1.5, 1.4, 1.6, 1, 1.4, 1.4], satir_h=0.38, pt=12, vurgu=vg)
    metin(s, ["Kes./Duy./F1: yes sınıfı. Sarı: üç koşulun en iyisi. Ayar test F1'ine göre seçildi.",
              f"Süre (s): yok {sy(ar[0]['sure_sn'], 2)}, var {sy(ar[1]['sure_sn'], 2)}, SMOTENC {sy(ar[2]['sure_sn'], 2)} (tek çalıştırma).",
              UYARI[algo]],
          0.5, 5.78, 7.3, 1.2, 11)
    # sag: karisiklik matrisleri
    dk = DOSYA[algo]
    metin(s, "Karışıklık matrisleri (yok / var / SMOTENC)", 8.0, 1.2, 4.95, 0.35, 12, hiza=PP_ALIGN.CENTER, bold=True)
    resim(s, CM / f"{dk}_SMOTE_yok.png", 8.0, 1.6, 2.45, 2.1)
    resim(s, CM / f"{dk}_SMOTE_var.png", 10.5, 1.6, 2.45, 2.1)
    resim(s, CM / f"{dk}_SMOTENC.png", 8.0, 3.85, 2.45, 2.1)
    en = max(ar, key=lambda r: r["f1_yes"])
    metin(s, [("En iyi parametre", True)]
          + [f"- {KOS_ETK[k]}: {r['en_iyi_parametre'].replace('.', ',')}" for k, r in zip(KOS, ar)]
          + [f"- F1'e göre en iyi: {en['smote']} ({sy(en['f1_yes'])})"],
          10.5, 3.85, 2.5, 3.1, 11)
    if algo in ISI:
        s = yeni(f"{algo}: Parametre Denemeleri (F1)", None)
        resim(s, SEK / ISI[algo], 0.4, 1.3, 12.5, 3.3)
        d = deneme_df(algo)
        metr = {"smote", "accuracy", "precision_yes", "recall_yes", "f1_yes", "roc_auc", "f1_macro", "f1_weighted", "sure_sn"}
        pk = [c for c in d.columns if c not in metr]
        satirlar = []
        for k, r in zip(KOS, ar):
            x = d[d.smote == k].f1_yes
            satirlar.append(f"- {k}: en iyi {r['en_iyi_parametre'].replace('.', ',')} (F1 {sy(r['f1_yes'])}); "
                            f"{len(x)} ayarda F1 aralığı {sy(x.min())} - {sy(x.max())}.")
        metin(s, satirlar + [f"Parametreler: {' / '.join(pk)}. Hücre: test kümesinde yes sınıfı F1."], 0.5, 4.8, 12.3, 2.1, 15)

# ---------------------------------------------------------------- 14 toplu tablo (iki slayt)
anahtarlar = ["accuracy", "precision_yes", "recall_yes", "f1_yes", "roc_auc", "f1_macro", "f1_weighted"]
bas = ["Algoritma", "Koşul", "Doğruluk", "Kesinlik", "Duyarlılık", "F1", "ROC-AUC", "Macro F1", "Weighted F1"]
gmax = {k: max(r[k] for r in SONUC) for k in anahtarlar}
for parca in range(2):
    alg = ALGO[parca * 3:parca * 3 + 3]
    s = yeni(f"Toplu Karşılaştırma ({parca + 1}/2)")
    tab = [bas]; vg = set()
    for r in SONUC:
        if r["algoritma"] not in alg:
            continue
        tab.append([r["algoritma"], KOS_ETK[r["smote"]]] + [sy(r[k]) for k in anahtarlar])
        for j, k in enumerate(anahtarlar, start=2):
            if r[k] == gmax[k]: vg.add((len(tab) - 1, j))
    tablo(s, tab, 0.5, 1.2, 12.3, [2.6, 1.5, 1.3, 1.3, 1.5, 1, 1.3, 1.4, 1.6], satir_h=0.5, pt=14, vurgu=vg)
    metin(s, "Kesinlik, Duyarlılık ve F1: yes (pozitif) sınıf; Doğruluk: genel. Sarı: 18 sonucun tamamındaki en iyi değer. "
             "Test kümesi: " + tam(n_test) + " satır.", 0.5, 6.4, 12.3, 0.55, 13)

# ---------------------------------------------------------------- 15 F1 grafigi
s = yeni("F1 Karşılaştırması (yes sınıfı)")
resim(s, SEK / "08_f1_karsilastirma.png", 0.5, 1.2, 8.2, 5.6)
en_f1 = max(SONUC, key=lambda r: r["f1_yes"])
metin(s, [f"- En yüksek F1: {en_f1['algoritma']}, {en_f1['smote']} ({sy(en_f1['f1_yes'])}).",
          "- F1 değerleri birbirine yakın (aralık: "
          f"{sy(min(r['f1_yes'] for r in SONUC))} - {sy(max(r['f1_yes'] for r in SONUC))}); "
          "Random Forest + SMOTE sayısal olarak en yüksek F1'e sahiptir; tek bölme ve tek tohum olduğundan kesin üstünlük söylenemez.",
          "- SMOTE, Naive Bayes dışında F1'i artırdı; SMOTENC hiçbir modelde SMOTE'u geçmedi."],
      8.9, 1.5, 4.0, 5.0, 15)

# ---------------------------------------------------------------- 16 ROC
s = yeni("ROC Eğrileri")
resim(s, SEK / "09_roc_egrileri.png", 0.4, 1.2, 12.5, 3.6)
en_auc = max(SONUC, key=lambda r: r["roc_auc"])
metin(s, [f"- En yüksek ROC-AUC: {en_auc['algoritma']}, {en_auc['smote']} ({sy(en_auc['roc_auc'])}).",
          "- AUC yalnız sıralama gücünü ölçer; SMOTE AUC'yi pek değiştirmez; karar sınırını ve dolayısıyla F1'i etkiler.",
          "- SVM AUC değeri decision_function ile hesaplandı.",
          "- SMOTENC AUC'si yalnız Karar Ağacı'nda SMOTE'tan yüksek; diğer beş algoritmada daha düşük."],
      0.5, 4.95, 12.3, 1.95, 15)
assert [a for a in ALGO if bul(a, NC)["roc_auc"] > bul(a, VAR)["roc_auc"]] == ["Karar Ağacı"]

# ---------------------------------------------------------------- 17 degerlendirme
s = yeni("Değerlendirme ve Sonuç")
art = [(a, bul(a, VAR)["f1_yes"] - bul(a, YOK)["f1_yes"]) for a in ALGO]
artan = [a for a, d in art if d > 0]
azalan = [a for a, d in art if d <= 0]
ort_acc_dus = sum(bul(a, YOK)["accuracy"] - bul(a, VAR)["accuracy"] for a in ALGO) / len(ALGO)
ort_rec_art = sum(bul(a, VAR)["recall_yes"] - bul(a, YOK)["recall_yes"] for a in ALGO) / len(ALGO)
en_var = bul("Random Forest", VAR)
sol = [("En iyi model", True),
       f"- F1'e göre {en_f1['algoritma']} + {en_f1['smote']}: F1 {sy(en_f1['f1_yes'])}, "
       f"duyarlılık {sy(en_f1['recall_yes'])}, kesinlik {sy(en_f1['precision_yes'])}, "
       f"ROC-AUC {sy(en_f1['roc_auc'])}.",
       ("SMOTE'un etkisi", True),
       f"- {len(artan)}/{len(ALGO)} algoritmada F1 arttı"
       + (f" ({', '.join(azalan)} düştü)." if azalan else ".")
       + f" Ortalama duyarlılık +{sy(ort_rec_art)}, ortalama doğruluk -{sy(ort_acc_dus)}.",
       f"- SMOTENC hiçbir modelde SMOTE'u geçmedi (ör. Random Forest {sy(bul('Random Forest', VAR)['f1_yes'])} → {sy(bul('Random Forest', NC)['f1_yes'])}; "
       f"Karar Ağacı ≈ eşit; Naive Bayes'te en düşük). Olası neden: SMOTE'un ara değerleri düzgünleştirme etkisi yapıyor olabilir (kanıtlanmadı).",
       ("Neden yalnız doğruluk yetmez?", True),
       f"- Hepsine no diyen model {yuzde(taban_dogruluk)} doğruluk alır ama yes için F1 = {sy(0.0)}. "
       f"En iyi doğruluk ({sy(max(r['accuracy'] for r in SONUC))}) bu tabana çok yakındır."]
sag = [("Sınırlamalar", True),
       "- Parametreler test F1'ine göre seçildi: hafif iyimser yanlılık (ayrı doğrulama kümesi yok).",
       f"- SVM, {tam(ozet['svm_egitim_ornek'])} satırlık alt örneklemle eğitildi.",
       "- Tek bölme (hold-out), tek rastgele tohum: fark küçük olan sonuçlar kesin değildir.",
       f"- Standart SMOTE sentetik satırların {yuzde(ozet['smote_gecersiz_sentetik_orani'])}'ında 0/1 dışı değer üretti; SMOTENC denendi ({yuzde(ozet['smotenc_gecersiz_sentetik_orani'])}). SMOTENC-SMOTE farkının birden çok tohum / çapraz doğrulama ile doğrulanması gelecek çalışma.",
       ("Sonuç", True),
       f"- Dengesiz veride F1, duyarlılık ve AUC birlikte izlenmeli; SMOTE duyarlılığı artırır, "
       "kesinlik ve doğruluk pahasına.",
       f"- Bu çalışmada en dengeli sonuç {en_f1['algoritma']} + SMOTE."]
metin(s, sol, 0.5, 1.2, 6.2, 5.7, 15)
metin(s, sag, 6.9, 1.2, 6.0, 5.7, 15)

# ---------------------------------------------------------------- 18 tesekkurler
s = yeni("Teşekkürler, Sorular?")
metin(s, [("Kaynaklar", True),
          "[1] S. Moro, P. Cortez ve P. Rita, \"A data-driven approach to predict the success of bank "
          "telemarketing,\" Decision Support Systems, c. 62, ss. 22-31, 2014.",
          "[2] S. Moro, P. Rita ve P. Cortez, \"Bank Marketing,\" UCI Machine Learning Repository, 2014. "
          "doi: 10.24432/C5K306.",
          "[3] N. V. Chawla, K. W. Bowyer, L. O. Hall ve W. P. Kegelmeyer, \"SMOTE: Synthetic minority "
          "over-sampling technique,\" J. Artif. Intell. Res., c. 16, ss. 321-357, 2002."],
      0.6, 1.5, 12.1, 4.2, 16)
metin(s, ADLAR_TUM, 0.6, 6.0, 12.1, 0.5, 18,
      font=BASLIK_FONT, renk=LACIVERT)

# ---------------------------------------------------------------- kaydet + kontrol
_simdi = datetime.datetime.now(datetime.timezone.utc).replace(tzinfo=None)  # OOXML: UTC
cp = prs.core_properties
cp.title = "Banka Telefonla Pazarlama Verisinde Vadeli Mevduat Tahmini: Altı Sınıflandırma Algoritmasının Karşılaştırılması"
cp.subject = "YZL 455 Makine Öğrenmesi dönem projesi sunumu"
cp.author = YAZAR_ADI; cp.last_modified_by = YAZAR_ADI
cp.comments = ""; cp.keywords = "makine öğrenmesi, SMOTE, SMOTENC, sınıflandırma"
cp.created = _simdi; cp.modified = _simdi; cp.revision = 1
prs.save(CIKTI)


def tahmini_yukseklik(satirlar, w_in, pt, font):
    cw = pt / 72 * (0.62 if font == BASLIK_FONT else 0.52)
    kars = max(1, int(w_in / cw))
    n = sum(max(1, math.ceil(len(t) / kars)) for t in satirlar)
    return n * pt / 72 * 1.2 + len(satirlar) * 4 / 72


sorun = 0
for no, tur, satirlar, w_in, h_in, pt, font in KONTROL:
    if tur == "hucre":
        # hucre: genislik tahmini
        gerekli = tahmini_yukseklik(satirlar, w_in, pt, font)
    else:
        gerekli = tahmini_yukseklik(satirlar, w_in, pt, font)
    if gerekli > h_in + 0.02:
        sorun += 1
        print(f"UYARI slayt {no} ({tur}): tahmini yukseklik {gerekli:.2f} > {h_in:.2f} :: {satirlar[0][:50]}")
print(f"Kaydedildi: {CIKTI}  slayt={len(prs.slides)}  taşma uyarısı={sorun}")
