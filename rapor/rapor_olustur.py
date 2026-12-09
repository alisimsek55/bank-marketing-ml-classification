# -*- coding: utf-8 -*-
"""YZL 455 proje raporunu (IEEE konferans bicimi, iki sutun) uretir.
Calistirma:  .venv\\Scripts\\python rapor\\rapor_olustur.py
Tum sayilar ciktilar/ altindaki dosyalardan okunur; sayi elle yazilmaz.
Cikti: rapor/YZL455_Proje_Raporu.docx + .pdf  (+ rapor/_gorsel/ altinda kirpilmis/birlestirilmis sekiller)
Varsayilan uretim anonimdir (yalniz "Ali Şimşek"; ogrenci numarasi yok).
--teslim: proje kokundeki ekip_yerel.json ile tam adlar + numaralar; cikti teslim_cikti/ altina yazilir.
"""
import argparse, datetime, json, os, re, shutil, subprocess, sys
from importlib.metadata import version
import pandas as pd
from PIL import Image
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt

KOK = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CIK = os.path.join(KOK, "ciktilar")
GOR = os.path.join(KOK, "rapor", "_gorsel")
os.makedirs(GOR, exist_ok=True)
FONT = "Times New Roman"

_ap = argparse.ArgumentParser()
_ap.add_argument("--teslim", action="store_true", help="ekip_yerel.json ile tam ekip bilgili surum (teslim_cikti/)")
ARGS = _ap.parse_args()

if ARGS.teslim:
    _yol = os.path.join(KOK, "ekip_yerel.json")
    if not os.path.isfile(_yol):
        sys.exit(f"HATA: --teslim icin {_yol} bulunamadi (bkz. ekip_yerel.json bicimi: {{\"uyeler\":[{{\"ad\",\"no\",\"algoritmalar\"}}]}}).")
    UYELER = json.load(open(_yol, encoding="utf-8"))["uyeler"]
    CIKTI_DIZIN = os.path.join(KOK, "teslim_cikti")
else:
    UYELER = [{"ad": "Ali Şimşek", "no": None, "algoritmalar": ["KNN", "Karar Ağacı"]},
              {"ad": "Ekip üyesi 2", "no": None, "algoritmalar": ["Naive Bayes", "Lojistik Regresyon"]},
              {"ad": "Ekip üyesi 3", "no": None, "algoritmalar": ["SVM", "Random Forest"]}]
    CIKTI_DIZIN = os.path.join(KOK, "rapor")
os.makedirs(CIKTI_DIZIN, exist_ok=True)
SAHIP = {a: u["ad"] for u in UYELER for a in u["algoritmalar"]}
YAZAR_ADI = "Ali Şimşek"

def kisa_ad(ad):
    """Tablo icin: 3+ sozcuklu gercek adlari kisalt."""
    w = ad.split()
    return ad if len(w) < 3 or ad.startswith("Ekip") else " ".join(x[0] + "." for x in w[:-1]) + " " + w[-1]

# ============================================================ VERI
oz = json.load(open(os.path.join(CIK, "ozet.json"), encoding="utf-8"))
K = pd.read_csv(os.path.join(CIK, "karsilastirma.csv"))
DEN = {a: pd.read_csv(os.path.join(CIK, "denemeler", a + ".csv")) for a in
       ["KNN", "KararAgaci", "NaiveBayes", "LojistikRegresyon", "SVM", "RandomForest"]}
ADLAR = {"KNN": "KNN", "KararAgaci": "Karar Ağacı", "NaiveBayes": "Naive Bayes",
         "LojistikRegresyon": "Lojistik Regresyon", "SVM": "SVM", "RandomForest": "Random Forest"}
SIRA = ["KNN", "Karar Ağacı", "Naive Bayes", "Lojistik Regresyon", "SVM", "Random Forest"]

def t(x, d=3):
    """Turkce ondalik: 0.4315 -> 0,432"""
    return f"{x:.{d}f}".replace(".", ",")

def n(x):
    """Binlik ayirac bosluk: 45211 -> 45 211"""
    return f"{int(x):,}".replace(",", " ")

def pct(x, d=1):
    return "%" + t(x * 100, d)

KOS = ["SMOTE yok", "SMOTE var", "SMOTENC"]

def KS(s):
    """Kosul adi: bool (False=yok, True=var) ya da dogrudan metin."""
    return s if isinstance(s, str) else ("SMOTE var" if s else "SMOTE yok")

def R(algo, smote):
    r = K[(K.algoritma == algo) & (K.smote == KS(smote))]
    assert len(r) == 1
    return r.iloc[0]

def en_iyi_satir(dosya, smote):
    d = DEN[dosya]
    d = d[d.smote == KS(smote)]
    return d.loc[d.f1_yes.idxmax()]

def cm(dosya, smote):
    """Karisiklik matrisi (DP, YN, YP, DN): tam hassasiyetli denemeler dosyasindan."""
    r = en_iyi_satir(dosya, smote)
    yes, no = oz["test_sinif_sayilari"]["yes"], oz["test_sinif_sayilari"]["no"]
    dp = round(r.recall_yes * yes); yn = yes - dp
    yp = round(dp / r.precision_yes - dp) if r.precision_yes > 0 else 0
    return dp, yn, yp, no - yp

def ayar_metni(r):
    s = r.en_iyi_parametre
    s = s.replace("uzaklik=", "uzaklık=").replace("minkowski_p3", "Minkowski (p=3)")
    s = s.replace("max_depth=", "derinlik=").replace("criterion=", "ölçüt=").replace("n_estimators=", "n=")
    s = s.replace("model=", "").replace(".", ",")
    return s

for _a in ("KararAgaci", "RandomForest"):
    DEN[_a]["md"] = DEN[_a].max_depth.apply(lambda v: "None" if pd.isna(v) else str(int(v)))

# kontrol: karsilastirma ile denemeler tutarli mi
for a, ad in ADLAR.items():
    for sm in KOS:
        assert abs(en_iyi_satir(a, sm).f1_yes - R(ad, sm).f1_yes) < 1e-3, (a, sm)

VO = {}
_cols = ["age", "balance", "day", "duration", "campaign", "pdays", "previous"]
for _ln in open(os.path.join(CIK, "veri_ozeti.txt"), encoding="utf-8").read().splitlines():
    _pc = _ln.split()
    if len(_pc) == 8 and _pc[0] in ("mean", "std", "min", "25%", "50%", "75%", "max"):
        VO[_pc[0]] = dict(zip(_cols, map(float, _pc[1:])))
assert {"min", "max", "75%"} <= set(VO)

ntest = oz["test_boyut"]; yes_t = oz["test_sinif_sayilari"]["yes"]; no_t = oz["test_sinif_sayilari"]["no"]
hepsi_no_acc = no_t / ntest
ver = {p: version(p) for p in ["scikit-learn", "imbalanced-learn", "pandas", "numpy", "matplotlib", "seaborn", "python-docx", "scipy"]}
pyver = ".".join(map(str, sys.version_info[:3]))

# ============================================================ GORSELLER
def kirp_yigin(src, dst, bolme, ust):
    im = Image.open(src).convert("RGB"); w, h = im.size
    a = im.crop((0, ust, bolme, h)); b = im.crop((bolme, ust, w, h))
    c = Image.new("RGB", (max(a.width, b.width), a.height + b.height), "white")
    c.paste(a, (0, 0)); c.paste(b, (0, a.height)); c.save(dst)

def kirp_yigin3(src, dst, sinirlar, ust):
    """Yan yana 3 panelli sekli dikey yigina cevirir (sinirlar: [x0, x1, x2, x3])."""
    im = Image.open(src).convert("RGB"); w, h = im.size
    pn = [im.crop((sinirlar[i], ust, sinirlar[i + 1], h)) for i in range(3)]
    c = Image.new("RGB", (max(p.width for p in pn), sum(p.height for p in pn)), "white")
    y = 0
    for p in pn:
        c.paste(p, (0, y)); y += p.height
    c.save(dst)

def izgara4(adlar, dst):
    ims = [Image.open(os.path.join(CIK, "confusion", a + ".png")).convert("RGB") for a in adlar]
    w, h = ims[0].size
    c = Image.new("RGB", (2 * w, 2 * h), "white")
    for i, im in enumerate(ims):
        c.paste(im, ((i % 2) * w, (i // 2) * h))
    c.save(dst)

S = os.path.join(CIK, "sekiller")
G = {k: os.path.join(GOR, k + ".png") for k in ["knn", "dt", "roc", "cm", "cm2", "cm3", "svm"]}
HS = [0, 900, 1790, 2700]
kirp_yigin3(os.path.join(S, "07_svm_isi_haritasi.png"), G["svm"], HS, 60)
kirp_yigin3(os.path.join(S, "05_knn_isi_haritasi.png"), G["knn"], HS, 60)
kirp_yigin3(os.path.join(S, "06_karar_agaci_isi_haritasi.png"), G["dt"], HS, 60)
kirp_yigin3(os.path.join(S, "09_roc_egrileri.png"), G["roc"], [0, 995, 1915, 2850], 70)
CM_ADLARI = ["RandomForest_SMOTE_var", "RandomForest_SMOTE_yok", "LojistikRegresyon_SMOTE_yok", "KNN_SMOTE_var"]
izgara4(CM_ADLARI, G["cm"])
CM_ADLARI2 = ["NaiveBayes_SMOTE_yok", "NaiveBayes_SMOTE_var", "SVM_SMOTE_yok", "SVM_SMOTE_var"]
izgara4(CM_ADLARI2, G["cm2"])
CM_ADLARI3 = ["RandomForest_SMOTENC", "LojistikRegresyon_SMOTENC", "NaiveBayes_SMOTENC", "KNN_SMOTENC"]
izgara4(CM_ADLARI3, G["cm3"])

# ============================================================ DOCX YARDIMCILARI
doc = Document()

def font_ayarla(rpr_parent, size=None, bold=None, italic=None):
    rpr = rpr_parent.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.insert(0, rf)
    for k in list(rf.attrib):
        del rf.attrib[k]
    for k in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(k), FONT)
    lang = rpr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang"); rpr.append(lang)
    lang.set(qn("w:val"), "tr-TR")

def stil_ayarla(stil, size, bold=False, italic=False, align=None, before=0, after=0, caps=False, keep=False):
    stil.font.name = FONT; stil.font.size = Pt(size); stil.font.bold = bold; stil.font.italic = italic
    stil.font.small_caps = caps
    stil.font.color.rgb = None
    font_ayarla(stil.element)
    pf = stil.paragraph_format
    pf.space_before = Pt(before); pf.space_after = Pt(after); pf.line_spacing = 1.0
    if align is not None:
        pf.alignment = align
    pf.keep_with_next = keep

normal = doc.styles["Normal"]
stil_ayarla(normal, 10, align=WD_ALIGN_PARAGRAPH.JUSTIFY, after=3)
normal.paragraph_format.first_line_indent = Inches(0.17)
h1 = doc.styles["Heading 1"]; stil_ayarla(h1, 10, align=WD_ALIGN_PARAGRAPH.CENTER, before=8, after=4, caps=False, keep=True)
h1.paragraph_format.first_line_indent = Inches(0)
h2 = doc.styles["Heading 2"]; stil_ayarla(h2, 10, italic=True, align=WD_ALIGN_PARAGRAPH.LEFT, before=5, after=2, keep=True)
h2.paragraph_format.first_line_indent = Inches(0)
for s in (h1, h2):
    s.font.bold = False
    s.font.color.rgb = None
    # tema renklerini temizle
    c = s.element.rPr.find(qn("w:color"))
    if c is not None:
        s.element.rPr.remove(c)

# sayfa: A4, IEEE'ye yakin kenar boslugu
SAYFA_G = 8.27; SOL = SAG = 0.65; SUTUN_ARA = 0.2
SUTUN_G = (SAYFA_G - SOL - SAG - SUTUN_ARA) / 2   # ~3.38 in

def sayfa_ayarla(sec):
    sec.page_width = Inches(SAYFA_G); sec.page_height = Inches(11.69)
    sec.left_margin = Inches(SOL); sec.right_margin = Inches(SAG)
    sec.top_margin = Inches(0.8); sec.bottom_margin = Inches(1.0)

def sutun_ayarla(sec, adet):
    sp = sec._sectPr
    for c in sp.findall(qn("w:cols")):
        sp.remove(c)
    cols = OxmlElement("w:cols"); cols.set(qn("w:num"), str(adet))
    cols.set(qn("w:space"), str(int(SUTUN_ARA * 1440)))
    sp.append(cols)

sayfa_ayarla(doc.sections[0])

def par(text="", style=None, align=None, size=None, bold=None, italic=None, indent=None, after=None, before=None, keep=None):
    p = doc.add_paragraph(style=style)
    if text:
        calistir(p, text, size=size, bold=bold, italic=italic)
    if align is not None: p.alignment = align
    if indent is not None: p.paragraph_format.first_line_indent = Inches(indent)
    if after is not None: p.paragraph_format.space_after = Pt(after)
    if before is not None: p.paragraph_format.space_before = Pt(before)
    if keep: p.paragraph_format.keep_with_next = True
    return p

def calistir(p, text, size=None, bold=None, italic=None, sup=False):
    """Metinde **kalin** ve _italik_ isaretleri desteklenir."""
    parcalar = re.split(r"(\*\*.+?\*\*|__.+?__)", text)
    for pc in parcalar:
        if not pc:
            continue
        b, i = bold, italic
        if pc.startswith("**"): pc, b = pc[2:-2], True
        elif pc.startswith("__"): pc, i = pc[2:-2], True
        r = p.add_run(pc); r.font.name = FONT
        font_ayarla(r._r)
        if size: r.font.size = Pt(size)
        if b is not None: r.bold = b
        if i is not None: r.italic = i
    return p

def baslik1(text): return doc.add_paragraph(text, style="Heading 1")
def baslik2(text): return doc.add_paragraph(text, style="Heading 2")
def govde(text): return par(text)

ROMA = ["", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII"]
sayac = {"tablo": 0, "sekil": 0, "denk": 0}

def denklem(formul):
    sayac["denk"] += 1
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Inches(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(SUTUN_G / 2), WD_TAB_ALIGNMENT.CENTER)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(SUTUN_G), WD_TAB_ALIGNMENT.RIGHT)
    calistir(p, "\t" + formul + f"\t({sayac['denk']})")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    return p

def sekil(yol, aciklama, genislik=3.38):
    sayac["sekil"] += 1
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Inches(0); p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(3); p.paragraph_format.space_after = Pt(1)
    p.add_run().add_picture(yol, width=Inches(genislik))
    c = par(f"Şekil {sayac['sekil']}. {aciklama}", align=WD_ALIGN_PARAGRAPH.CENTER, size=8, indent=0, after=6)
    return sayac["sekil"]

def kenarlik(tbl):
    tblPr = tbl._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for ad, deger in (("top", "single"), ("bottom", "single"), ("insideH", "single"),
                      ("left", "nil"), ("right", "nil"), ("insideV", "nil")):
        e = OxmlElement(f"w:{ad}"); e.set(qn("w:val"), deger)
        if deger == "single":
            e.set(qn("w:sz"), "4"); e.set(qn("w:color"), "000000")
        b.append(e)
    tblPr.append(b)
    mar = OxmlElement("w:tblCellMar")
    for ad, w in (("top", 10), ("left", 40), ("bottom", 10), ("right", 40)):
        e = OxmlElement(f"w:{ad}"); e.set(qn("w:w"), str(w)); e.set(qn("w:type"), "dxa"); mar.append(e)
    tblPr.append(mar)

def tablo(baslik, satirlar, genislikler, punto=7.5, sol_hizali=(0,), toplam_genislik=None, kalin_satir=()):
    """satirlar[0] baslik satiri. genislikler: inc."""
    sayac["tablo"] += 1
    p1 = par(f"TABLO {ROMA[sayac['tablo']]}", align=WD_ALIGN_PARAGRAPH.CENTER, size=8, indent=0, after=0, keep=True, before=4)
    p2 = par(baslik.upper() if False else baslik, align=WD_ALIGN_PARAGRAPH.CENTER, size=8, indent=0, after=2, keep=True)
    tb = doc.add_table(rows=len(satirlar), cols=len(satirlar[0]))
    tb.alignment = WD_TABLE_ALIGNMENT.CENTER; tb.autofit = False
    kenarlik(tb)
    for i, sat in enumerate(satirlar):
        for j, v in enumerate(sat):
            c = tb.cell(i, j); c.width = Inches(genislikler[j])
            cp = c.paragraphs[0]; cp.paragraph_format.first_line_indent = Inches(0)
            cp.paragraph_format.space_after = Pt(0); cp.paragraph_format.space_before = Pt(0)
            cp.alignment = WD_ALIGN_PARAGRAPH.LEFT if j in sol_hizali else WD_ALIGN_PARAGRAPH.CENTER
            calistir(cp, str(v), size=punto, bold=(i == 0 or i in kalin_satir) or None)
            if i < len(satirlar) - 1:
                cp.paragraph_format.keep_with_next = True
    # tablodan sonra bosluk
    sp = par("", indent=0, after=2); sp.paragraph_format.space_before = Pt(0)
    for r in sp.runs: r.font.size = Pt(4)
    return sayac["tablo"]

# ============================================================ BASLIK + YAZARLAR (tek sutun)
baslik = par("Bankacılıkta Telemarketing Sonucunun Tahmini: Dengesiz Veride SMOTE ile Altı Sınıflandırma Algoritmasının Karşılaştırılması",
             align=WD_ALIGN_PARAGRAPH.CENTER, size=24, indent=0, before=0, after=8)
for r in baslik.runs: r.font.name = FONT

yaz = [(u["ad"], u["no"], ", ".join(u["algoritmalar"])) for u in UYELER]
yt = doc.add_table(rows=1, cols=3); yt.alignment = WD_TABLE_ALIGNMENT.CENTER; yt.autofit = False
for j, (ad, no, _) in enumerate(yaz):
    c = yt.cell(0, j); c.width = Inches((SAYFA_G - SOL - SAG) / 3)
    p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.first_line_indent = Inches(0)
    p.paragraph_format.space_after = Pt(0)
    calistir(p, ad, size=11)
    for ln, it in (((f"Öğrenci No: {no}", False),) if no else ()) + (("Yazılım Mühendisliği Bölümü", True), ("Ostim Teknik Üniversitesi", True), ("Ankara, Türkiye", True)):
        q = c.add_paragraph(); q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        q.paragraph_format.first_line_indent = Inches(0); q.paragraph_format.space_after = Pt(0)
        calistir(q, ln, size=9.5, italic=it or None)
par("YZL 455 Makine Öğrenmesi dersi dönem projesi", align=WD_ALIGN_PARAGRAPH.CENTER, size=9.5, italic=True, indent=0, before=6, after=6)

# --- iki sutunlu bolum
doc.add_section(WD_SECTION.CONTINUOUS)
sayfa_ayarla(doc.sections[-1])
sutun_ayarla(doc.sections[0], 1)
sutun_ayarla(doc.sections[-1], 2)

# ============================================================ OZET
best = {ad: max([R(ad, k) for k in KOS], key=lambda r: r.f1_yes) for ad in SIRA}
assert all(R(ad, "SMOTENC").f1_yes < R(ad, True).f1_yes + 1e-12 for ad in SIRA)   # metin "hicbir modelde SMOTE'u gecmedi" der
nc_alti_var = [ad for ad in SIRA if R(ad, "SMOTENC").f1_yes > R(ad, False).f1_yes]
nc_alti_yok = [ad for ad in SIRA if R(ad, "SMOTENC").f1_yes <= R(ad, False).f1_yes]
SM_GECERSIZ = pct(oz["smote_gecersiz_sentetik_orani"]); NC_GECERSIZ = pct(oz["smotenc_gecersiz_sentetik_orani"])
genel = max(best.values(), key=lambda r: r.f1_yes)
rf_v, rf_y = R("Random Forest", True), R("Random Forest", False)
ozet_metni = (
    f"Bu çalışmada UCI Bank Marketing veri setindeki ({n(oz['veri_satir'])} müşteri kaydı) bir müşterinin vadeli mevduat teklifini kabul edip "
    f"etmeyeceği (y = yes/no) tahmin edilmiştir. Veri dengesizdir: kabul oranı yalnızca {pct(oz['yes_orani'])}. Görüşme süresi (duration) "
    f"sızıntı nedeniyle çıkarılmış, kategorik öznitelikler one-hot kodlanmış, veri %70/%30 stratified bölünmüş, min-max normalleştirme ve SMOTE "
    f"yalnızca eğitim kümesine uygulanmıştır. KNN, Karar Ağacı, Naive Bayes, Lojistik Regresyon, SVM ve Random Forest algoritmaları "
    f"SMOTE yok, standart SMOTE ve kategorik sütunları ayrıca ele alan SMOTENC olmak üzere üç koşulda, her biri için parametre denemeleriyle karşılaştırılmıştır. Doğruluk dengesiz veride yanıltıcı "
    f"olduğundan asıl ölçüt pozitif sınıfın F1-Score değeridir. En yüksek F1-Score {genel.algoritma} + {genel.smote} ile "
    f"({t(genel.f1_yes)}; duyarlılık {t(genel.recall_yes)}, kesinlik {t(genel.precision_yes)}, AUC {t(genel.roc_auc)}) elde edilmiştir. "
    f"SMOTE, altı algoritmanın beşinde F1-Score değerini artırmış, yalnızca Naive Bayes'te azaltmıştır; bunun bedeli doğruluktaki ve kesinlikteki düşüştür. "
    f"Standart SMOTE'un sentetik satırlarının {SM_GECERSIZ} kadarında one-hot/ikili sütunlar 0/1 dışı değer aldığından SMOTENC de denenmiş, "
    f"geçerli sentetik örnek üretmesine rağmen hiçbir algoritmada standart SMOTE'tan yüksek F1-Score vermemiştir."
)
p = par("", indent=0, after=3)
calistir(p, "Özet—", bold=True, italic=True, size=9.5)
calistir(p, ozet_metni, bold=True, size=9.5)
p = par("", indent=0, after=4)
calistir(p, "Anahtar Kelimeler—", bold=True, italic=True, size=9.5)
calistir(p, "makine öğrenmesi, sınıflandırma, dengesiz veri, SMOTE, SMOTENC, F1-Score, ROC/AUC, banka telemarketing", italic=True, size=9.5)

# ============================================================ I. GIRIS
baslik1("I. GİRİŞ")
govde("Bankalar, vadeli mevduat gibi ürünleri telefonla pazarlarken her müşteriyi aramanın bir maliyeti vardır. Hangi müşterilerin teklifi kabul "
      "edeceğini önceden öngörebilen bir model, aranacak kişi listesini daraltarak hem maliyeti hem de müşteriyi rahatsız etme riskini azaltır [1]. "
      "Bu proje, YZL 455 Makine Öğrenmesi dersi kapsamında bu problemi denetimli öğrenmeyle ikili sınıflandırma (kabul eder / etmez) olarak ele alır; "
      "veri olarak UCI deposundaki Bank Marketing veri seti kullanılmıştır [2].")
govde(f"Problemin temel zorluğu **sınıf dengesizliğidir**: kayıtların {pct(1 - oz['yes_orani'])} kadarı \"no\", yalnızca {pct(oz['yes_orani'])} kadarı \"yes\" sınıfındadır. "
      f"Test kümesinde ({n(ntest)} kayıt) her müşteriye \"no\" diyen bir model {pct(hepsi_no_acc)} doğruluk elde eder, ancak hiçbir kabul eden müşteriyi "
      f"bulamaz (duyarlılık = 0, F1-Score = 0). Bu nedenle doğruluk tek başına yeterli bir ölçüt değildir; çalışmada asıl hedef olan \"yes\" sınıfı için "
      f"kesinlik ve duyarlılığın harmonik ortalaması olan F1-Score temel alınmıştır. Dengesizliği azaltmak için azınlık sınıfından sentetik örnek üreten "
      f"SMOTE yöntemi [3] eğitim kümesine uygulanmış ve her algoritma SMOTE'suz, SMOTE'lu ve kategorik sütunlar için uyarlanmış SMOTENC'li olmak üzere ayrı ayrı değerlendirilmiştir.")
govde("**Katkılar.** (i) Sızıntıya yol açan duration özniteliği çıkarılmış, normalleştirme ve SMOTE işlemleri yalnızca eğitim kümesine uygulanmıştır. "
      "(ii) Ders kapsamında işlenen KNN, Karar Ağacı, Naive Bayes ve Lojistik Regresyon ile birlikte SVM ve Random Forest, her biri parametre izgarasıyla "
      "tek bir hat (pipeline) üzerinde karşılaştırılmıştır. (iii) Sonuçlar doğruluk, kesinlik, duyarlılık, F1-Score, ROC eğrisi ve AUC ile "
      "raporlanmış, SMOTE'un etkisi algoritma bazında yorumlanmıştır. (iv) Standart SMOTE'un one-hot/ikili sütunlarda ürettiği geçersiz (0/1 dışı) değerler ölçülmüş ve SMOTENC ile karşılaştırılmıştır. Deney çıktıları tek komutla yeniden üretilebilir; rapor ve sunum ayrı betiklerle oluşturulur.")

# ============================================================ II. LITERATUR
baslik1("II. LİTERATÜR")
govde("Moro vd. [1], bir Portekiz bankasının 2008-2013 dönemine ait telemarketing kayıtlarıyla (52 944 kayıt) başarılı aramaları öngörmüştür. "
      "150 kadar adaydan 22 öznitelik seçilmiş; Lojistik Regresyon, Karar Ağacı, Yapay Sinir Ağı (NN) ve SVM karşılaştırılmış, en iyi sonucu "
      "NN AUC = 0,80 ile vermiştir. Yazarlar ayrıca arama süresi (duration) gibi öznitelikler arama bitmeden bilinemediği için gerçek bir "
      "öngörüde kullanılamayacağını, bu özniteliklerle elde edilen yüksek başarıların gerçekçi olmadığını belirtmektedir; bu çalışmada duration'ın "
      "çıkarılması bu uyarıya dayanır. UCI sürümü [2] Moro vd. [1] makalesindeki veriden farklı bir sürümdür, bu yüzden sayılar doğrudan karşılaştırılamaz.")
govde("Dengesiz verilerde azınlık sınıfı için yeni örnekler üretmek amacıyla Chawla vd. SMOTE yöntemini önermiştir [3]: azınlık sınıfından bir örnek ile "
      "komşularından biri arasındaki doğru parçası üzerinde rastgele bir sentetik örnek üretilir. Yöntem yalnızca eğitim kümesine uygulanmalıdır. Aynı çalışma, nominal (kategorik) özniteliklerin de bulunduğu veri için SMOTE-NC uyarlamasını tanımlar [3]; "
      "bu uyarlamada sentetik örneğin kategorik özniteliği, en yakın komşuların en sık görülen kategorisi olarak atanır. "
      "Kullanılan algoritmalar için temel kaynaklar: KNN için Cover ve Hart [8], SVM için Cortes ve Vapnik [7], Random Forest için Breiman [6]. "
      "Uygulamalarda scikit-learn [4] ve imbalanced-learn [5] kütüphaneleri kullanılmıştır.")

# ============================================================ III. YONTEMLER
baslik1("III. KULLANILAN YÖNTEMLER")
baslik2("A. Veri Seti")
govde(f"Veri seti, UCI Machine Learning Repository'deki Bank Marketing (bank-full) veri setidir [2]; bir bankanın doğrudan pazarlama (telefon) "
      f"kampanyalarına aittir ve CC BY 4.0 lisansıyla yayımlanmıştır. {n(oz['veri_satir'])} satır, 16 öznitelik ve 1 hedef sütun (y: müşteri vadeli mevduatı kabul etti mi) "
      f"içerir ({oz['veri_sutun_ham']} sütun). Sınıf dağılımı: no = {n(oz['sinif_sayilari_tum']['no'])} ({pct(1 - oz['yes_orani'])}), "
      f"yes = {n(oz['sinif_sayilari_tum']['yes'])} ({pct(oz['yes_orani'])}). Öznitelikler Tablo I'de özetlenmiştir.")
oznitelik = [["Öznitelik", "Tür", "Açıklama"],
             ["age", "sayısal", "Yaş"],
             ["job", "kategorik", "Meslek (12 değer)"],
             ["marital", "kategorik", "Medeni durum"],
             ["education", "kategorik", "Eğitim düzeyi"],
             ["default", "ikili", "Kredi temerrüdü var mı"],
             ["balance", "sayısal", "Yıllık ortalama bakiye (€)"],
             ["housing", "ikili", "Konut kredisi var mı"],
             ["loan", "ikili", "Bireysel kredi var mı"],
             ["contact", "kategorik", "İletişim türü (cep/sabit/bilinmiyor)"],
             ["day, month", "sayısal, kat.", "Son görüşmenin günü ve ayı"],
             ["duration", "sayısal", "Son görüşme süresi (sn); çıkarıldı"],
             ["campaign", "sayısal", "Bu kampanyada yapılan arama sayısı"],
             ["pdays", "sayısal", "Önceki kampanyadan beri geçen gün (-1: yok)"],
             ["previous", "sayısal", "Önceki kampanyalardaki arama sayısı"],
             ["poutcome", "kategorik", "Önceki kampanyanın sonucu"],
             ["y", "hedef", "Vadeli mevduat kabulü (yes/no)"]]
tablo("Bank Marketing Öznitelikleri [2]", oznitelik, [0.8, 0.75, 1.83], punto=7.5, sol_hizali=(0, 2))

govde(f"Sayısal özniteliklerin ölçekleri çok farklıdır: yaş {t(VO['min']['age'], 0)}-{t(VO['max']['age'], 0)} arasındayken yıllık bakiye {n(VO['min']['balance'])} ile {n(VO['max']['balance'])} € "
      f"arasındadır (ortalama {t(VO['mean']['balance'], 0)}, standart sapma {t(VO['std']['balance'], 0)}). pdays özniteliğinin %75'lik dilimi bile {t(VO['75%']['pdays'], 0)} değerindedir, yani müşterilerin büyük kısmı "
      f"önceki kampanyada hiç aranmamıştır; campaign ve previous dağılımları sağa çarpıktır (campaign en fazla {t(VO['max']['campaign'], 0)}, previous en fazla {t(VO['max']['previous'], 0)}; Şekil 1). "
      f"Bu ölçek farkları, uzaklık tabanlı (KNN, SVM) ve gradyan tabanlı (Lojistik Regresyon) yöntemler için normalleştirmeyi gerekli kılar.")
sekil(os.path.join(S, "02_sayisal_dagilimlar.png"), "Sayısal özniteliklerin dağılımları (balance, campaign, pdays ve previous için dikey eksen logaritmik).")
baslik2("B. Ön İşleme")
govde(f"İşlemler sırasıyla şöyledir. (1) **Okuma ve inceleme:** bank-full.csv noktalı virgülle okunmuştur; info() çıktısına göre 17 sütunun hepsinde "
      f"{n(oz['veri_satir'])} dolu değer vardır (eksik değer yoktur; bazı kategorik sütunlarda \"unknown\" ayrı bir kategori olarak bırakılmıştır). "
      f"(2) **duration çıkarma:** görüşme süresi görüşme bitince bilinir ve sonucu doğrudan belirler; arama yapılmadan önce öngörü yapan gerçekçi bir modelde "
      f"kullanılamaz (veri sızıntısı) [1]. Bu yüzden sütun silinmiştir. (3) **Kodlama:** hedef yes = 1, no = 0 yapılmış; default, housing, loan 0/1'e çevrilmiş; "
      f"{', '.join(oz['one_hot_sutunlari'])} sütunları one-hot kodlanmıştır. Sonuçta öznitelik sayısı 16 iken {oz['ozniteligi_kodlama_sonrasi']} olmuştur "
      f"(6 sayısal + 3 ikili + 38 one-hot). (4) **Bölme:** veri stratified (sınıf oranını koruyarak) %70 eğitim ({n(oz['egitim_boyut'])}) ve %30 test "
      f"({n(oz['test_boyut'])}) olarak ayrılmıştır (random_state = 1). (5) **Min-max normalleştirme:** x' = (x − x_min)/(x_max − x_min) ile öznitelikler "
      f"eğitim kümesinde [0, 1] aralığına ölçeklenmiştir; ölçekleyici yalnızca eğitim kümesine fit edilip teste uygulanmıştır, böylece test bilgisi sızmaz (bu yüzden test kümesinde değerler bu aralığın biraz dışına çıkabilir). "
      f"(6) **SMOTE:** yalnızca eğitim kümesine uygulanmıştır [3], [5]; test kümesi değişmez. Eğitim kümesi SMOTE öncesinde no = {n(oz['smote_oncesi_egitim']['no'])}, "
      f"yes = {n(oz['smote_oncesi_egitim']['yes'])}; sonrasında no = {n(oz['smote_sonrasi_egitim']['no'])}, yes = {n(oz['smote_sonrasi_egitim']['yes'])} olmuştur (Şekil 2). "
      f"Test kümesi no = {n(no_t)}, yes = {n(yes_t)} içerir.")
sekil(os.path.join(S, "04_smote_oncesi_sonrasi.png"), "Eğitim kümesinde sınıf dağılımı: SMOTE öncesi ve sonrası (SMOTENC sonrası sayılar SMOTE ile aynıdır).")
govde(f"**SMOTENC.** Standart SMOTE tüm sütunları sürekli sayar; one-hot ve ikili sütunlarda iki komşu örnek arasındaki doğru parçasında ara değer üretir "
      f"(ör. job_admin = 0,4 ve job_technician = 0,6 gibi, bir müşterinin aynı anda iki mesleğe kısmen ait olması anlamsızdır). Bu çalışmada standart SMOTE'un ürettiği "
      f"{n(oz['sentetik_satir_sayisi'])} sentetik satırın {SM_GECERSIZ} kadarında en az bir one-hot/ikili sütun 0/1 dışı bir değer almıştır; SMOTENC'te bu oran {NC_GECERSIZ} olmuştur. "
      f"SMOTE-NC, Chawla vd. [3] tarafından tanımlanan, kategorik sütunlar için uyarlanmış sürümdür; imbalanced-learn'deki SMOTENC [5] ile uygulanmıştır (k_neighbors = 5, random_state = 1). "
      f"Kategorik sütunlar ({', '.join(oz['smotenc_kategorik_sutunlar'])}) one-hot kodlamadan önceki ham hâlleriyle verilir; sayısal sütunlarda yine komşular arasında ara değer üretilir, "
      f"kategorik sütunlarda ise komşuların en sık görülen kategorisi atanır. İşlem sırası şöyledir: sayısal sütunlar eğitime fit edilmiş min-max ölçekleyiciyle önceden ölçeklenip SMOTENC'e verilir; SMOTENC'ten sonra yalnızca one-hot kodlama ve sütunların özgün düzene getirilmesi yapılır; böylece sentetik satırlarda "
      f"tüm one-hot/ikili sütunlar {{0, 1}} değerindedir. Komşular bulunurken kategorik sütunlardaki her uyuşmazlık, sayısal sütunların standart sapmalarının medyanı kadar uzaklık cezası olarak hesaba katılır (Chawla vd. [3]; imbalanced-learn SMOTENC [5]). Yalnızca eğitim kümesine uygulanır; sınıf sayıları SMOTE ile aynıdır (no = {n(oz['smotenc_sonrasi_egitim']['no'])}, "
      f"yes = {n(oz['smotenc_sonrasi_egitim']['yes'])}). SVM'de yine {n(oz['svm_egitim_ornek'])} satırlık alt örneklem üzerinde uygulanmış ve "
      f"{n(oz['svm_ornek_smotenc_sonrasi']['no'])}/{n(oz['svm_ornek_smotenc_sonrasi']['yes'])} elde edilmiştir.")

baslik2("C. Algoritmalar")
govde("Altı algoritma, takım üyeleri arasında Tablo II'deki gibi paylaşılmıştır. Her algoritma için denenen parametre izgarası aynı tabloda verilmiştir; "
      "her ayar SMOTE yok, SMOTE var ve SMOTENC koşullarında ayrı ayrı eğitilmiştir.")
izg_tablo = [["Algoritma", "Sorumlu", "Denenen parametreler"],
             ["KNN", kisa_ad(SAHIP["KNN"]), "k = 3…10; uzaklık: Öklid, Manhattan, Chebyshev, Minkowski (p = 3)"],
             ["Karar Ağacı", kisa_ad(SAHIP["Karar Ağacı"]), "derinlik: 3, 5, 7, 10, 15, sınırsız; ölçüt: gini, entropi"],
             ["Naive Bayes", kisa_ad(SAHIP["Naive Bayes"]), "Gaussian ve Bernoulli"],
             ["Lojistik Reg.", kisa_ad(SAHIP["Lojistik Regresyon"]), "C = 0,01; 0,1; 1; 10"],
             ["SVM", kisa_ad(SAHIP["SVM"]), "çekirdek: doğrusal, rbf; C = 0,1; 1; 10"],
             ["Random Forest", kisa_ad(SAHIP["Random Forest"]), "ağaç sayısı: 50, 100, 200; derinlik: 10, sınırsız"]]
tablo("Algoritma Dağılımı ve Parametre İzgaraları", izg_tablo, [0.8, 0.85, 1.73], punto=7.5, sol_hizali=(0, 1, 2))

govde("**K-En Yakın Komşu (KNN).** Cover ve Hart [8] tarafından önerilen, ayrı bir eğitim aşaması olmayan örnek tabanlı bir yöntemdir. Yeni örnek ile tüm eğitim "
      "örnekleri arasındaki uzaklık hesaplanır, en yakın k komşunun çoğunluk oyu sınıfı belirler. Kullanılan uzaklıklar: Öklid "
      "d = √Σ(p_i − q_i)², Manhattan d = Σ|p_i − q_i|, Chebyshev d = max|p_i − q_i| ve Minkowski d = (Σ|p_i − q_i|^r)^(1/r) (r = 1 Manhattan, r = 2 Öklid; burada r = 3). "
      "Uzaklık tabanlı olduğu için normalleştirme gerekir. Hız için her uzaklık ve koşul için 10 komşu bir kez bulunmuş, k = 3…10 sonuçları bu listenin ilk k elemanından "
      "türetilmiştir (KNeighborsClassifier ile aynı sonuç; eşitlikte sınıf 0 seçilir).")
govde("**Karar Ağacı.** Veri, her düğümde bir özniteliğin eşik değerine göre dallara ayrılır. ID3/C4.5 entropiye dayanır: H(T) = −Σ p_i log₂ p_i; ID3'te bilgi kazancı "
      "Kazanç(T, X) = H(T) − H(T|X) = H(T) − Σ_v (|T_v|/|T|)·H(T_v) en büyük olan öznitelik seçilir. C4.5 ise bu kazancı bölünme bilgisine bölen kazanç oranını (gain ratio) kullanır. CART ise Gini safsızlığını kullanır: Gini = 1 − Σ p_i² [4]. Derinlik sınırsız bırakıldığında ağaç eğitim "
      "verisini ezberler (aşırı uyum, overfitting); bu yüzden derinlik sınırı denenmiştir.")
govde("**Naive Bayes.** Bayes teoremi ve öznitelikler sınıf verildiğinde bağımsızdır varsayımıyla P(y|x) ∝ P(y) Π P(x_i|y) hesaplanır. Gaussian sürümü sürekli "
      "öznitelikleri normal dağılım, Bernoulli sürümü ikili öznitelikleri Bernoulli dağılımı varsayar [4]. Denenecek hiperparametresi yoktur; iki sürüm karşılaştırılmıştır.")
govde("**Lojistik Regresyon.** Doğrusal regresyonun sınıflandırma için genişletilmiş hâlidir; doğrusal skor z = b₀ + Σ b_i x_i sigmoid fonksiyonla olasılığa "
      "çevrilir: P(y = 1|x) = 1/(1 + e^(−z)). Kayıp fonksiyonu çapraz entropidir. scikit-learn'de varsayılan L2 düzenlileştirme kullanılır; C, düzenlileştirmenin tersidir "
      "(küçük C = güçlü düzenlileştirme) [4]. Eşik 0,5'tir.")
govde(f"**SVM.** Cortes ve Vapnik [7], iki sınıfı en geniş marjla ayıran hiperdüzlemi arar; rbf çekirdeği K(x, x') = exp(−γ‖x − x'‖²) ile doğrusal olmayan sınırlar "
      f"öğrenir. C, marj genişliği ile hata cezası arasındaki dengeyi belirler. SVM eğitimi örnek sayısıyla hızla yavaşladığı için **SVM yalnızca {n(oz['svm_egitim_ornek'])} satırlık "
      f"stratified bir alt örneklemle eğitilmiştir** (no = {n(oz['svm_ornek_sinif']['no'])}, yes = {n(oz['svm_ornek_sinif']['yes'])}; SMOTE'lu koşulda bu alt örneklem üzerinde SMOTE uygulanıp "
      f"{n(oz['svm_ornek_smote_sonrasi']['no'])}/{n(oz['svm_ornek_smote_sonrasi']['yes'])} yapılmıştır). Değerlendirme yine tam test kümesindedir; AUC decision_function skoruyla hesaplanmıştır. "
      f"Bu nedenle SVM sonuçları diğer algoritmalarla birebir aynı koşulda değildir.")
govde("**Random Forest.** Breiman [6], bootstrap örneklerle eğitilmiş ve her bölünmede rastgele öznitelik alt kümesi kullanan çok sayıda karar ağacının oylamasını alır. "
      "Torbalama (bagging) varyansı düşürdüğü için tek ağaca göre aşırı uyuma daha dayanıklıdır. Karar Ağacı, SVM ve Random Forest'ta random_state = 1 kullanılmıştır.")

baslik2("D. Ölçütler")
govde("Karışıklık (confusion) matrisinde satırlar gerçek, sütunlar öngörülen sınıftır; \"yes\" pozitif sınıf alınmıştır: Doğru Pozitif (DP), Yanlış Negatif (YN), "
      "Yanlış Pozitif (YP), Doğru Negatif (DN). Ölçütler:")
denklem("Doğruluk = (DP + DN) / (DP + DN + YP + YN)")
denklem("Kesinlik = DP / (DP + YP)")
denklem("Duyarlılık = DP / (DP + YN)")
denklem("F1 = 2 · Kesinlik · Duyarlılık / (Kesinlik + Duyarlılık)")
govde("Kesinlik, \"yes\" denen müşterilerin gerçekten kabul eden oranıdır; duyarlılık, kabul edenlerin ne kadarının bulunduğudur; ikisi arasında ters orantı vardır ve F1-Score "
      "bunların harmonik ortalamasıdır. **ROC eğrisi**, öngörü eşiği değiştirilirken Yanlış Pozitif Oranı (YP/(YP + DN)) karşısında Doğru Pozitif Oranı'nı (duyarlılık) çizer; "
      "**eğri altında kalan alan (AUC)** eşikten bağımsız bir sıralama başarısı ölçüsüdür (0,5 = rastgele; 0,5-0,7 zayıf; 0,7-0,8 kabul edilebilir; 0,8-0,9 mükemmel). "
      "Tablolarda genel doğruluk ile \"yes\" sınıfı için kesinlik, duyarlılık ve F1-Score, ayrıca iki ortalamalı F1 verilmiştir: **makro F1** iki sınıfın F1 değerinin düz ortalaması, "
      "**ağırlıklı F1** ise sınıfların destek (örnek sayısı) ağırlıklı ortalamasıdır [4]; dengesiz veride ağırlıklı F1 çoğunluk sınıfından, makro F1 ise her iki sınıftan eşit pay alır. "
      "En iyi ayar, parametre izgarası içinde \"yes\" sınıfı F1-Score değeri en yüksek olan ayar olarak seçilmiştir.")

baslik2("E. Ortam ve Kütüphaneler")
govde(f"Tüm deneyler proje içindeki sanal ortamda Python {pyver} ile çalıştırılmıştır (toplam çalışma süresi yaklaşık {t(oz['sure_sn'], 0)} sn). Kütüphaneler: "
      f"scikit-learn {ver['scikit-learn']} [4], imbalanced-learn {ver['imbalanced-learn']} [5], pandas {ver['pandas']}, NumPy {ver['numpy']}, SciPy {ver['scipy']}, "
      f"matplotlib {ver['matplotlib']} ve seaborn {ver['seaborn']}. Rapor python-docx {ver['python-docx']} ile üretilmiştir. Tüm rastgelelik random_state = 1 ile sabitlenmiştir.")

# ============================================================ IV. DENEYSEL CALISMA
baslik1("IV. DENEYSEL ÇALIŞMA")
toplam_ayar = sum(len(DEN[a][DEN[a].smote == "SMOTE yok"]) for a in DEN)
govde(f"Altı algoritma için toplam {toplam_ayar} parametre ayarı, her biri SMOTE yok, SMOTE var ve SMOTENC olmak üzere, yani {3 * toplam_ayar} model eğitilmiş ve değerlendirilmiştir "
      f"(KNN {len(DEN['KNN'][DEN['KNN'].smote == 'SMOTE yok'])}, Karar Ağacı {len(DEN['KararAgaci'][DEN['KararAgaci'].smote == 'SMOTE yok'])}, Naive Bayes {len(DEN['NaiveBayes'][DEN['NaiveBayes'].smote == 'SMOTE yok'])}, "
      f"Lojistik Regresyon {len(DEN['LojistikRegresyon'][DEN['LojistikRegresyon'].smote == 'SMOTE yok'])}, SVM {len(DEN['SVM'][DEN['SVM'].smote == 'SMOTE yok'])}, Random Forest {len(DEN['RandomForest'][DEN['RandomForest'].smote == 'SMOTE yok'])} ayar). "
      f"Tüm modeller aynı test kümesinde ({n(oz['test_boyut'])} satır) değerlendirilir; SVM eğitimi hız nedeniyle {n(oz['svm_egitim_ornek'])} satırlık stratified alt örneklemle yapılmıştır. Her ayar için doğruluk, kesinlik, duyarlılık, F1-Score, AUC, makro F1 ve ağırlıklı F1 hesaplanmış, "
      f"\"yes\" sınıfı F1-Score değeri en yüksek ayar o algoritmanın en iyi ayarı sayılmıştır. Aşağıda önce algoritma bazında parametre denemeleri, sonra toplu karşılaştırma verilmiştir. "
      f"Tüm F1 değerleri test kümesinde \"yes\" sınıfı içindir; \"yok\", \"var\" ve \"NC\" sırasıyla SMOTE yok, SMOTE var ve SMOTENC koşullarını gösterir.")

# ---- KNN
baslik2("A. KNN")
d = DEN["KNN"]
def f1_knn(sm, k, u): return d[(d.smote == KS(sm)) & (d.k == k) & (d.uzaklik == u)].f1_yes.iloc[0]
cheb_yok = d[(d.smote == "SMOTE yok") & (d.uzaklik == "chebyshev")].f1_yes
oz_yok = d[(d.smote == "SMOTE yok") & (d.uzaklik != "chebyshev")].groupby("k").f1_yes.mean()
rk, rkv, rkn = R("KNN", False), R("KNN", True), R("KNN", "SMOTENC")
govde(f"Şekil 3, k ve uzaklık ölçütüne göre F1-Score değerlerini gösterir. Chebyshev uzaklığı her k için belirgin biçimde en kötüsüdür (SMOTE'suz {t(cheb_yok.min())}-{t(cheb_yok.max())}); "
      f"çünkü yalnızca tek bir özniteliğin en büyük farkına bakar ve 47 öznitelikli, çoğu one-hot veride bilgiyi atar. Öklid, Manhattan ve Minkowski (p = 3) birbirine yakındır. "
      f"SMOTE'suz koşulda çift k değerlerinde (4, 6, 8, 10) F1-Score tek komşulara göre düşer (ör. k = 5: {t(f1_knn(False, 5, 'euclidean'))}, k = 4: {t(f1_knn(False, 4, 'euclidean'))}, Öklid); "
      f"bunun nedeni eşit oyda sınıf 0 seçilmesi ve çoğunluk sınıfı lehine yanlılıktır. En iyi ayarlar: SMOTE yok için {ayar_metni(rk)} (F1 = {t(rk.f1_yes)}), "
      f"SMOTE var için {ayar_metni(rkv)} (F1 = {t(rkv.f1_yes)}), SMOTENC için {ayar_metni(rkn)} (F1 = {t(rkn.f1_yes)}). "
      f"SMOTENC'te çift/tek k dalgalanması belirgin değildir ve sonuç SMOTE'tan düşüktür; SMOTE yok koşulundan ise yüksektir.")
sekil(G["knn"], "KNN: k ve uzaklık ölçütüne göre F1-Score (üstten alta: SMOTE yok, SMOTE var, SMOTENC).")

# ---- Karar Agaci
baslik2("B. Karar Ağacı")
d = DEN["KararAgaci"]
def f1_dt(sm, m, c): return d[(d.smote == KS(sm)) & (d.md == str(m)) & (d.criterion == c)].f1_yes.iloc[0]
def auc_dt(sm, m, c): return d[(d.smote == KS(sm)) & (d.md == str(m)) & (d.criterion == c)].roc_auc.iloc[0]
rd, rdv, rdn = R("Karar Ağacı", False), R("Karar Ağacı", True), R("Karar Ağacı", "SMOTENC")
govde(f"Şekil 4'e göre en iyi ayarlar SMOTE yok için {ayar_metni(rd)} (F1 = {t(rd.f1_yes)}), SMOTE var için {ayar_metni(rdv)} (F1 = {t(rdv.f1_yes)}), SMOTENC için {ayar_metni(rdn)} (F1 = {t(rdn.f1_yes)}) olmuştur; "
      f"SMOTENC ile SMOTE neredeyse eşittir. "
      f"Çok sığ ağaçlar (derinlik 3) SMOTE'lu koşulda düşük doğruluk verir ({t(d[(d.smote == 'SMOTE var') & (d.md == '3') & (d.criterion == 'gini')].accuracy.iloc[0])}); "
      f"derinlik sınırsız bırakıldığında ise AUC {t(auc_dt(False, 'None', 'gini'))} değerine kadar düşer (derinlik 10: {t(auc_dt(False, '10', 'gini'))}), "
      f"bu da ezberleme belirtisidir. Gini ve entropi ölçütleri benzer sonuç verir (derinlik 10, SMOTE var: {t(f1_dt(True, 10, 'gini'))} ve {t(f1_dt(True, 10, 'entropy'))}).")
sekil(G["dt"], "Karar Ağacı: derinlik ve ölçüte göre F1-Score (üstten alta: SMOTE yok, SMOTE var, SMOTENC).")

# ---- NB ve LR
baslik2("C. Naive Bayes ve Lojistik Regresyon")
dn, dl = DEN["NaiveBayes"], DEN["LojistikRegresyon"]
BAS6 = ["F1 yok", "F1 var", "F1 NC", "AUC yok", "AUC var", "AUC NC"]
W6 = [0.98, 0.4, 0.4, 0.4, 0.4, 0.4, 0.4]

def satir6(df, ad, mask):
    v = [df[(df.smote == k) & mask(df)].iloc[0] for k in KOS]
    return [ad] + [t(x.f1_yes) for x in v] + [t(x.roc_auc) for x in v]

sat = [["Ayar"] + BAS6]
for m in ["GaussianNB", "BernoulliNB"]:
    sat.append(satir6(dn, m.replace("NB", " NB"), lambda df, m=m: df.model == m))
for c in [0.01, 0.1, 1, 10]:
    sat.append(satir6(dl, f"Lojistik, C = {str(c).replace('.', ',')}", lambda df, c=c: df.C == c))
TN_NBLR = tablo("Naive Bayes ve Lojistik Regresyon Parametre Denemeleri (NC: SMOTENC)", sat, W6, punto=7)
rn, rnv = R("Naive Bayes", False), R("Naive Bayes", True)
rl, rlv = R("Lojistik Regresyon", False), R("Lojistik Regresyon", True)
rnn, rln = R("Naive Bayes", "SMOTENC"), R("Lojistik Regresyon", "SMOTENC")
_g = dn[(dn.smote == "SMOTENC") & (dn.model == "GaussianNB")].iloc[0]
govde(f"Naive Bayes'te (Tablo {ROMA[TN_NBLR]}) Gaussian sürümü SMOTE yok ve SMOTE var koşullarında da Bernoulli'den iyidir (SMOTE yok: {t(rn.f1_yes)}). Lojistik Regresyon'da C değeri sonucu çok az değiştirir; "
      f"SMOTE yokken C = 10 ({t(rl.f1_yes)}), SMOTE varken C = 0,1 ({t(rlv.f1_yes)}) en iyisidir. SMOTE'suz lojistik regresyon yüksek doğruluk ({t(rl.accuracy)}) ve kesinlik "
      f"({t(rl.precision_yes)}) verir, fakat duyarlılığı yalnızca {t(rl.recall_yes)} düzeyindedir (Tablo {ROMA[TN_NBLR]}). "
      f"SMOTENC'te Naive Bayes için Bernoulli sürümü seçilmiştir (F1 = {t(rnn.f1_yes)}; Gaussian: {t(_g.f1_yes)}), bu değer üç koşulun en düşüğüdür; "
      f"Lojistik Regresyon'da en iyi ayar C = 0,01 (F1 = {t(rln.f1_yes)}) olup SMOTE'lu değerin ({t(rlv.f1_yes)}) altında, SMOTE'suz değerin ({t(rl.f1_yes)}) üstündedir.")

# ---- SVM ve RF
baslik2("D. SVM ve Random Forest")
ds, dr = DEN["SVM"], DEN["RandomForest"]
sat = [["Çekirdek, C"] + BAS6]
for k in ["linear", "rbf"]:
    for c in [0.1, 1, 10]:
        sat.append(satir6(ds, f"{'doğrusal' if k == 'linear' else 'rbf'}, C = {str(c).replace('.', ',')}", lambda df, k=k, c=c: (df.kernel == k) & (df.C == c)))
TN_SVM = tablo(f"SVM Parametre Denemeleri ({n(oz['svm_egitim_ornek'])} Satırlık Alt Örneklem; NC: SMOTENC)", sat, W6, punto=7)
sat = [["Ağaç sayısı, derinlik"] + BAS6]
for ne in [50, 100, 200]:
    for md in [10, None]:
        sat.append(satir6(dr, f"{ne}, {'10' if md else 'sınırsız'}", lambda df, ne=ne, md=md: (df.n_estimators == ne) & (df.md == str(md))))
TN_RF = tablo("Random Forest Parametre Denemeleri (NC: SMOTENC)", sat, W6, punto=7)
rs, rsv, rsn = R("SVM", False), R("SVM", True), R("SVM", "SMOTENC")
rfn = R("Random Forest", "SMOTENC")
lin_yok = ds[(ds.smote == "SMOTE yok") & (ds.kernel == "linear")].f1_yes
lin_var = ds[(ds.smote == "SMOTE var") & (ds.kernel == "linear") & (ds.C == 10)].iloc[0]
sekil(G["svm"], "SVM: çekirdek ve C'ye göre F1-Score (üstten alta: SMOTE yok, SMOTE var, SMOTENC; 8 000 satırlık alt örneklem).")
govde(f"SVM'de (Şekil 5, Tablo {ROMA[TN_SVM]}) SMOTE'suz koşulda doğrusal çekirdek C'den bağımsız olarak aynı F1 değerini ({t(lin_yok.iloc[0])}) verir; en iyisi {ayar_metni(rs)} ({t(rs.f1_yes)}). "
      f"SMOTE'lu koşulda en iyisi {ayar_metni(rsv)} ({t(rsv.f1_yes)}), doğrusal çekirdek ise yüksek duyarlılık ({t(lin_var.recall_yes)}) ve düşük doğruluk ({t(lin_var.accuracy)}) verir (C = 10). SMOTE'lu SVM'in AUC değeri "
      f"({t(rsv.roc_auc)}) SMOTE'suz değerden ({t(rs.roc_auc)}) belirgin biçimde yüksektir. SMOTENC'te en iyisi {ayar_metni(rsn)} (F1 = {t(rsn.f1_yes)}, AUC = {t(rsn.roc_auc)}); "
      f"F1 SMOTE'suz değerle ({t(rs.f1_yes)}) hemen hemen aynı, AUC ise SMOTE'lu değerin belirgin altındadır. Random Forest'ta (Tablo {ROMA[TN_RF]}) en iyi ayarlar SMOTE yokken {ayar_metni(rf_y)} "
      f"(F1 = {t(rf_y.f1_yes)}), SMOTE varken {ayar_metni(rf_v)} (F1 = {t(rf_v.f1_yes)}), SMOTENC için {ayar_metni(rfn)} (F1 = {t(rfn.f1_yes)}) olmuştur. Ağaç sayısı sonucu çok az etkilemiş; SMOTE'lu koşulda derinlik 10 sınırı sınırsız derinliğe göre "
      f"belirgin biçimde daha iyi F1 vermiştir (aşırı uyumu azaltır).")

# ---- Toplu karsilastirma
baslik2("E. Toplu Karşılaştırma")
KISA = {"Lojistik Regresyon": "Lojistik R.", "Random Forest": "Rand. Forest", "Karar Ağacı": "Karar Ağacı"}
ETK = {"SMOTE yok": "yok", "SMOTE var": "var", "SMOTENC": "NC"}
sat = [["Model", "Doğr.", "Kes.", "Duy.", "F1", "AUC", "F1 mak.", "F1 ağ."]]
kal = []
for ad in SIRA:
    for sm in KOS:
        r = R(ad, sm)
        sat.append([f"{KISA.get(ad, ad)} ({ETK[sm]})", t(r.accuracy), t(r.precision_yes), t(r.recall_yes), t(r.f1_yes), t(r.roc_auc), t(r.f1_macro), t(r.f1_weighted)])
        if r.f1_yes >= K.f1_yes.max() - 1e-9: kal.append(len(sat) - 1)
TN_TOPLU = tablo("Tüm Algoritmaların En İyi Ayarlarda Test Sonuçları (SMOTE yok/var/SMOTENC = yok/var/NC; Kes.: Kesinlik, Duy.: Duyarlılık; Kes., Duy., F1, AUC \"yes\" sınıfı içindir; mak.: makro, ağ.: ağırlıklı)", sat,
      [1.0, 0.34, 0.33, 0.33, 0.33, 0.33, 0.37, 0.35], punto=7, kalin_satir=kal)
sat = [["Algoritma", "SMOTE yok ayarı", "SMOTE var ayarı", "SMOTENC ayarı"]]
for ad in SIRA:
    sat.append([KISA.get(ad, ad)] + [ayar_metni(R(ad, k)) for k in KOS])
TN_AYAR = tablo("Seçilen En İyi Ayarlar", sat, [0.62, 0.92, 0.92, 0.92], punto=6.5, sol_hizali=(0, 1, 2, 3))
sat = [["Algoritma", "SMOTE yok", "SMOTE var", "SMOTENC"]]
for ad in SIRA:
    sat.append([KISA.get(ad, ad)] + ["—*" if ad == "KNN" else t(R(ad, k).sure_sn, 2) for k in KOS])
TN_SURE = tablo("Seçilen Ayarlarda Eğitim Süresi (sn). *KNN süresi önbellekteki komşulardan türetildiği için karşılaştırılamaz", sat, [1.1, 0.76, 0.76, 0.76], punto=7)
govde(f"Seçilen ayarlar Tablo {ROMA[TN_AYAR]}'de, eğitim süreleri Tablo {ROMA[TN_SURE]}'dedir. Süreler tek bir çalıştırmaya (ciktilar/) aittir; makineye ve çalıştırmaya göre birkaç yüzde değişebilir, başarım ölçütleri ise random_state=1 ile birebir tekrarlanır.")

# ---- Classification report
rap = open(os.path.join(CIK, "raporlar", "RandomForest_SMOTE_var.txt"), encoding="utf-8").read()
sat = [["Sınıf", "Kesinlik", "Duyarlılık", "F1", "Destek"]]
for ln in rap.splitlines():
    pc = ln.split()
    if len(pc) == 5 and pc[0] in ("no", "yes"):
        sat.append([pc[0], t(float(pc[1])), t(float(pc[2])), t(float(pc[3])), n(pc[4])])
    elif ln.strip().startswith("accuracy"):
        pc = ln.split(); sat.append(["doğruluk", "", "", t(float(pc[1])), n(pc[2])])
    elif ln.strip().startswith(("macro avg", "weighted avg")):
        pc = ln.split(); ad = "makro ort." if pc[0] == "macro" else "ağırlıklı ort."
        sat.append([ad, t(float(pc[2])), t(float(pc[3])), t(float(pc[4])), n(pc[5])])
TN_REP = tablo(f"En İyi Modelin (Random Forest, SMOTE var, {ayar_metni(rf_v)}) classification_report Çıktısı", sat, [0.95, 0.6, 0.65, 0.6, 0.58], punto=7.5)
yes_r = next(x for x in sat if x[0] == "yes")
govde(f"En iyi modelin sınıf bazlı sonuçları Tablo {ROMA[TN_REP]}'dedir: \"yes\" sınıfı için kesinlik {yes_r[1]}, duyarlılık {yes_r[2]}, F1 {yes_r[3]}.")
DOSYA = {"KNN": "KNN", "Karar Ağacı": "KararAgaci", "Naive Bayes": "NaiveBayes", "Lojistik Regresyon": "LojistikRegresyon", "SVM": "SVM", "Random Forest": "RandomForest"}
sat = [["Model", "DP", "YN", "YP", "DN"]]
for ad in SIRA:
    for sm in KOS:
        c = cm(DOSYA[ad], sm)
        assert sum(c) == ntest
        sat.append([f"{KISA.get(ad, ad)} ({ETK[sm]})"] + [n(v) for v in c])
TN_CM = tablo(f"Test Kümesinde Karışıklık Matrisi Değerleri (\"yes\" pozitif sınıf; toplam {n(ntest)}; NC: SMOTENC)", sat, [1.38, 0.5, 0.5, 0.5, 0.5], punto=7.5)
dp, yn, yp, dn = cm("RandomForest", True)
govde(f"Tüm modellerin karışıklık matrisi değerleri Tablo {ROMA[TN_CM]}'dadır. En iyi modelin matrisi Şekil 6'nın sol üst kutusundadır: DP = {n(dp)}, YN = {n(yn)}, YP = {n(yp)}, DN = {n(dn)}. Yani \"yes\" diyen {n(dp + yp)} müşteriden {n(dp)} tanesi "
      f"gerçekten kabul etmiş (kesinlik {t(dp / (dp + yp))}), kabul eden {n(dp + yn)} müşteriden {n(dp)} tanesi bulunmuştur (duyarlılık {t(dp / (dp + yn))}). "
      f"Şekil 6-8'deki diğer kutular SMOTE ve SMOTENC'in etkisini gösterir: aynı algoritma SMOTE'suz iken kabul edenlerin çoğunu kaçırır, "
      f"Lojistik Regresyon (SMOTE'suz) kabul edenlerin yalnızca {pct(rl.recall_yes, 0)} kadarını bulur.")
sekil(G["cm"], "Karışıklık matrisleri (satır: gerçek, sütun: öngörülen). Sol üst: Random Forest, SMOTE var; sağ üst: Random Forest, SMOTE yok; sol alt: Lojistik Regresyon, SMOTE yok; sağ alt: KNN, SMOTE var.")
sekil(G["cm2"], "Karışıklık matrisleri (devam). Sol üst: Naive Bayes, SMOTE yok; sağ üst: Naive Bayes, SMOTE var; sol alt: SVM, SMOTE yok; sağ alt: SVM, SMOTE var.")
sekil(G["cm3"], "Karışıklık matrisleri (SMOTENC). Sol üst: Random Forest; sağ üst: Lojistik Regresyon; sol alt: Naive Bayes; sağ alt: KNN.")
SK_F1 = sekil(os.path.join(S, "08_f1_karsilastirma.png"), "Algoritmalara göre \"yes\" sınıfı F1-Score değeri: SMOTE yok, SMOTE var ve SMOTENC koşulları.")
ra, rb = R("Random Forest", False), R("Random Forest", True)
govde(f"Şekil {SK_F1} ve Tablo {ROMA[TN_TOPLU]}, F1-Score'un en yüksek olduğu modelin Random Forest + SMOTE olduğunu gösterir. AUC değerlerine göre sıralama farklıdır (Şekil {SK_F1 + 1}): "
      f"SMOTE'suz koşulda Random Forest ({t(ra.roc_auc)}) ve Lojistik Regresyon ({t(rl.roc_auc)}) en yüksek AUC'ye sahiptir; SMOTE'suz KNN, Karar Ağacı ve SVM'in AUC değerleri 0,7'nin altındadır (zayıf). "
      f"SMOTE'lu koşulda en iyi AUC yine Random Forest'ındır ({t(rb.roc_auc)}); SMOTENC'te de aynıdır ({t(rfn.roc_auc)}). "
      f"SMOTENC AUC değeri yalnızca Karar Ağacı'nda SMOTE'unkinden yüksektir ({t(rdn.roc_auc)} / {t(rdv.roc_auc)}); diğer beş algoritmada SMOTE'un altındadır.")
assert [ad for ad in SIRA if R(ad, "SMOTENC").roc_auc > R(ad, True).roc_auc] == ["Karar Ağacı"]
sekil(G["roc"], "ROC eğrileri (üstten alta: SMOTE yok, SMOTE var, SMOTENC); kesikli çizgi rastgele sınıflandırıcıdır.")

# ============================================================ V. DEGERLENDIRME
baslik1("V. GENEL DEĞERLENDİRME VE SONUÇ")
tum = K.sort_values("f1_yes", ascending=False)
ETK2 = {"SMOTE var": "+ SMOTE", "SMOTE yok": "(SMOTE yok)", "SMOTENC": "+ SMOTENC"}
ilk = ", ".join(f"{r.algoritma} {ETK2[r.smote]} ({t(r.f1_yes)})" for _, r in tum.head(5).iterrows())
son = tum.iloc[-1]
govde(f"**Sıralama.** F1-Score'a göre en iyi beş sonuç: {ilk}. En düşüğü {son.algoritma} ({son.smote}) {t(son.f1_yes)} ile alır. "
      f"Altı algoritmanın en iyi koşuldaki sırası: " +
      ", ".join(f"{ad} ({t(best[ad].f1_yes)})" for ad in sorted(SIRA, key=lambda a: -best[a].f1_yes)) + ". "
      f"Farklar küçüktür (Random Forest dışındaki beş algoritmanın en iyi F1 değerleri {t(min(best[a].f1_yes for a in SIRA if a != 'Random Forest'))} ile "
      f"{t(max(best[a].f1_yes for a in SIRA if a != 'Random Forest'))} arasındadır); tek bölünme ve tek tohumla bu farkların anlamlı olup olmadığı söylenemez. "
      f"Sıralama ölçüte göre değişir: en yüksek doğruluk SMOTE'suz Random Forest'a ({t(ra.accuracy)}), en yüksek AUC yine Random Forest'a aittir.")
fark = {ad: R(ad, True).f1_yes - R(ad, False).f1_yes for ad in SIRA}
artan = [ad for ad in SIRA if fark[ad] > 0]; azalan = [ad for ad in SIRA if fark[ad] < 0]
en_cok = max(fark, key=fark.get)
sat = [["Algoritma", "ΔKesinlik", "ΔDuyarlılık", "ΔF1", "ΔAUC", "ΔDoğruluk"]]
for ad in SIRA:
    a, b = R(ad, False), R(ad, True)
    sat.append([KISA.get(ad, ad)] + [("+" if v >= 0 else "−") + t(abs(v)) for v in (b.precision_yes - a.precision_yes, b.recall_yes - a.recall_yes, b.f1_yes - a.f1_yes, b.roc_auc - a.roc_auc, b.accuracy - a.accuracy)])
TN_DELTA = tablo("SMOTE'un Etkisi (SMOTE var − SMOTE yok, her koşulun en iyi ayarı)", sat, [0.82, 0.5, 0.58, 0.42, 0.42, 0.64], punto=7.5)
sat = [["Algoritma", "ΔF1 (NC−yok)", "ΔF1 (NC−var)", "ΔAUC (NC−var)", "ΔDuy. (NC−var)", "ΔKes. (NC−var)"]]
for ad in SIRA:
    a, b, c = R(ad, False), R(ad, True), R(ad, "SMOTENC")
    sat.append([KISA.get(ad, ad)] + [("+" if v >= 0 else "−") + t(abs(v)) for v in (c.f1_yes - a.f1_yes, c.f1_yes - b.f1_yes, c.roc_auc - b.roc_auc, c.recall_yes - b.recall_yes, c.precision_yes - b.precision_yes)])
TN_DELTA2 = tablo("SMOTENC'in Etkisi (NC: SMOTENC; her koşulun en iyi ayarı)", sat, [0.78, 0.52, 0.52, 0.52, 0.52, 0.52], punto=7)
govde(f"**SMOTE'un etkisi.** Tablo {ROMA[TN_DELTA]}'a göre SMOTE, {len(artan)} algoritmada F1-Score değerini artırmıştır ({', '.join(f'{ad} +{t(fark[ad])}' for ad in artan)}); en büyük artış {en_cok}'dadır "
      f"({t(R(en_cok, False).f1_yes)} → {t(R(en_cok, True).f1_yes)}). Etkinin yönü her yerde aynıdır: duyarlılık yükselir (ör. Lojistik Regresyon "
      f"{t(rl.recall_yes)} → {t(rlv.recall_yes)}), kesinlik ve doğruluk düşer (Lojistik Regresyon doğruluğu {t(rl.accuracy)} → {t(rlv.accuracy)}). Model azınlık sınıfını daha sık \"yes\" "
      f"diye öngörür; daha çok kabul eden müşteri bulunur ama daha çok gereksiz arama yapılır. Hangi dengenin istendiği bankanın arama maliyetine bağlıdır. "
      f"{', '.join(azalan)}'te SMOTE F1-Score değerini azaltmıştır ({t(R('Naive Bayes', False).f1_yes)} → {t(R('Naive Bayes', True).f1_yes)}). "
      f"Bu düşüş için olası bir açıklama (kanıtlanmamış bir yorumdur): SMOTE sınıf önselini dengeleyerek GaussianNB'nin \"yes\" öngörü sayısını artırmış olabilir; "
      f"gözlenen değişim de buna uygundur: duyarlılık {t(rn.recall_yes)} → {t(rnv.recall_yes)} artmış, kesinlik {t(rn.precision_yes)} → {t(rnv.precision_yes)} düşmüş, sonuçta F1 azalmıştır. "
      f"AUC ise eşikten bağımsızdır ve SMOTE ile çok değişmemiştir "
      f"(ör. Random Forest {t(ra.roc_auc)} → {t(rb.roc_auc)}); karar eşiği 0,5'te sabit olduğundan SMOTE, eğitim dağılımını değiştirerek modelin skorlarını ve karar sınırını etkiler. "
f"SVM bunun tek istisnasıdır ({t(rs.roc_auc)} → {t(rsv.roc_auc)}); bunda SMOTE'un 8 000 satırlık alt örneklemin azınlık sınıfını güçlendirmesinin payı olabilir.")
nc_fark = {ad: R(ad, "SMOTENC").f1_yes - R(ad, True).f1_yes for ad in SIRA}
govde(f"**SMOTENC bulgusu.** Tablo {ROMA[TN_DELTA2]}'ye göre SMOTENC hiçbir algoritmada standart SMOTE'u F1-Score bakımından geçmemiştir; fark en küçük Karar Ağacı'ndadır ({t(rdv.f1_yes)} / {t(rdn.f1_yes)}), "
      f"en büyük Lojistik Regresyon'dadır ({t(rlv.f1_yes)} → {t(rln.f1_yes)}). Random Forest'ta {t(rb.f1_yes)} → {t(rfn.f1_yes)}, KNN'de {t(rkv.f1_yes)} → {t(rkn.f1_yes)}, SVM'de {t(rsv.f1_yes)} → {t(rsn.f1_yes)} düşmüştür; "
      f"Naive Bayes'te SMOTENC üç koşulun en düşüğünü vermiştir ({t(rnn.f1_yes)}; Bernoulli seçilmiştir). SMOTE'suz koşula göre ise {', '.join(nc_alti_var)} algoritmalarında SMOTENC daha yüksek F1 vermiştir "
      f"({', '.join(nc_alti_yok)} için değil). Yani geçerli (gerçekçi) sentetik örnek üretmek, bu veride ve bu modellerde test F1-Score'unu standart SMOTE'a göre artırmamıştır. "
      f"Bunun nedeni bu çalışmada sınanmamıştır; olası açıklamalar şunlardır (kanıtlanmış değildir): standart SMOTE'un kategorik sütunlardaki kesirli değerleri bir tür düzgünleştirme veya gürültü etkisi yaratıp karar sınırını yumuşatıyor olabilir; "
      f"SMOTENC ise kategorik değerleri kopyaladığı için sentetik örnekler mevcut azınlık örneklerine daha benzer kalır ve modele yeni bilgi az katıyor olabilir. "
      f"Geçerlilik ile başarım ayrı şeylerdir; ayrıca tek bölünme ve tek tohum nedeniyle bu farkların (özellikle Karar Ağacı ve SVM'deki çok küçük farkların) kesin bir üstünlük kanıtı olarak okunmaması gerekir. "
      f"Ana sonuç değişmemiştir: en iyi model Random Forest + standart SMOTE'tur.")
lift = rb.precision_yes / oz["yes_orani"]
govde(f"**İş açısından yorum.** Rastgele aranan müşterilerin %{t(oz['yes_orani'] * 100, 1)} kadarı teklifi kabul eder. En iyi modelin \"yes\" dediği müşterilerde bu oran {pct(rb.precision_yes)} olur "
      f"(yaklaşık {t(lift, 1)} kat artış), yani aynı sayıda arama çok daha verimli olur. Karşılığında kabul eden müşterilerin {pct(1 - rb.recall_yes)} kadarı listenin dışında kalır. "
      f"Bu ödünleşim, SMOTE'un duyarlılık artırıp kesinlik düşürmesinin bir yansımasıdır.")
en_acc = K.loc[K.accuracy.idxmax()]
govde(f"**Neden yalnız doğruluk yetmez.** Test kümesinde her müşteriye \"no\" diyen model {pct(hepsi_no_acc)} doğruluğa ulaşır ama F1-Score = 0'dır. Bunun yanında SMOTE'suz Random Forest "
      f"(doğruluk {t(ra.accuracy)}) ile SMOTE'lu Random Forest (doğruluk {t(rb.accuracy)}) karşılaştırıldığında doğruluk düşerken F1-Score {t(ra.f1_yes)} değerinden {t(rb.f1_yes)} değerine çıkar. "
      f"Yalnızca doğruluğa bakmak düşük duyarlılıklı modelleri ödüllendirir: her şeye \"no\" diyen taban model {pct(hepsi_no_acc)} doğruluğa sahiptir ama F1 = 0'dır; "
      f"en yüksek doğruluklu model ({en_acc.algoritma}, {en_acc.smote}; doğruluk {t(en_acc.accuracy)}) kabul eden müşterilerin yalnızca {pct(en_acc.recall_yes)} kadarını bulur (Tablo {ROMA[TN_TOPLU]}).")
auc = K.roc_auc
zayif = int((auc < 0.7).sum()); kabul = int(((auc >= 0.7) & (auc < 0.8)).sum()); muk = int((auc >= 0.8).sum())
sure_en = K[K.algoritma != "KNN"].sort_values("sure_sn")
govde(f"**AUC ve maliyet.** Ders notlarındaki AUC aralıklarına göre {len(K)} modelin dağılımı şöyledir: {zayif} zayıf (AUC < 0,7), {kabul} kabul edilebilir (0,7 ≤ AUC < 0,8), {muk} mükemmel (AUC ≥ 0,8); "
      f"hiçbir model üstün (≥ 0,9) değildir. Bu, duration olmadan tahminin zor olduğunu gösterir. Eğitim süresi bakımından Lojistik Regresyon ve Naive Bayes en hızlılardır "
      f"(en iyi ayarlarda {t(R('Lojistik Regresyon', False).sure_sn, 2)} sn ve {t(R('Naive Bayes', False).sure_sn, 2)} sn); SVM, yalnızca {n(oz['svm_egitim_ornek'])} örnekle bile "
      f"{t(R('SVM', False).sure_sn, 1)}-{t(R('SVM', True).sure_sn, 1)} sn ile en yavaş olandır ve eğitim süresi örnek sayısıyla hızla arttığından tam eğitim kümesinde (SMOTE'lu {n(oz['smote_sonrasi_egitim']['no'] * 2)} örnek) çok daha uzun sürerdi. "
      f"Random Forest {t(R('Random Forest', True).sure_sn, 2)} sn gibi makul bir sürede en iyi F1 ve AUC değerlerini verdiği için bu veri için en dengeli seçimdir.")
govde(f"**Sınırlamalar.** (i) En iyi parametreler doğrudan test kümesindeki F1-Score'a göre seçilmiştir; bu, raporlanan değerlere iyimser yanlılık katar. Doğru yöntem ayrı bir doğrulama kümesi "
      f"veya çapraz doğrulama (cross validation) ile seçim yapıp testi yalnızca bir kez kullanmaktır. (ii) Tek bir eğitim/test bölünmesi (random_state = 1) kullanıldığı için sonuçların "
      f"değişkenliği ölçülmemiştir. (iii) SVM yalnızca {n(oz['svm_egitim_ornek'])} örnekle eğitilmiştir. (iv) Parametre izgaraları küçüktür; Naive Bayes dışındaki bazı algoritmalarda yalnızca birkaç "
      f"ayar denenmiştir ve eşik değeri 0,5'te sabit bırakılmıştır. (v) Moro vd. [1] aynı problemde NN ile AUC = 0,80 elde etmiştir; veri sürümleri farklı olduğu için doğrudan karşılaştırma "
      f"yapılamaz, ancak bizim en yüksek AUC değerimiz ({t(K.roc_auc.max())}) kabul edilebilir aralıktadır. "
      f"(vi) Standart SMOTE, one-hot kodlanmış ikili sütunlara da uygulandığından sentetik satırların {SM_GECERSIZ} kadarında bu sütunlar 0/1 dışı değer almıştır; "
      f"kategorik öznitelikler için uygun olan SMOTENC [3] denenmiş ve bu oran {NC_GECERSIZ} olmuştur, ancak SMOTENC ile SMOTE arasındaki farklar da tek bölünme ve tek tohumla ölçülmüştür.")
govde("**Gelecek çalışma.** Çapraz doğrulama ve ayrı doğrulama kümesi ile parametre seçimi, tekrarlı bölünmelerle güven aralığı, eşik değerinin F1 veya maliyet ölçütüne göre ayarlanması, "
      "sınıf ağırlıklandırma ve diğer yeniden örnekleme yöntemleriyle (ör. ADASYN, aşağı örnekleme), SMOTENC–SMOTE karşılaştırmasının (bu çalışmada tek tohumla denenmiştir) birden çok tohum veya çapraz doğrulama ile doğrulanması ve gradyan artırma gibi topluluk yöntemleri denenebilir. "
      "Sonuç olarak, bu veride en iyi dengeyi SMOTE'lu Random Forest sağlamıştır; ancak tüm modellerde pozitif sınıf F1 değeri 0,5'in altında kalmış, öznitelikler yalnızca "
      "arama öncesi bilgilerle sınırlandığında problem zordur.")

# ============================================================ KAYNAKCA
baslik1("KAYNAKÇA")
kaynak = [
    "S. Moro, P. Cortez, and P. Rita, \"A data-driven approach to predict the success of bank telemarketing,\" __Decision Support Systems__, vol. 62, pp. 22–31, 2014, doi: 10.1016/j.dss.2014.03.001.",
    "S. Moro, P. Rita, and P. Cortez, \"Bank Marketing,\" UCI Machine Learning Repository, 2014, doi: 10.24432/C5K306.",
    "N. V. Chawla, K. W. Bowyer, L. O. Hall, and W. P. Kegelmeyer, \"SMOTE: Synthetic minority over-sampling technique,\" __Journal of Artificial Intelligence Research__, vol. 16, pp. 321–357, 2002, doi: 10.1613/jair.953.",
    "F. Pedregosa et al., \"Scikit-learn: Machine learning in Python,\" __Journal of Machine Learning Research__, vol. 12, pp. 2825–2830, 2011.",
    "G. Lemaître, F. Nogueira, and C. K. Aridas, \"Imbalanced-learn: A Python toolbox to tackle the curse of imbalanced datasets in machine learning,\" __Journal of Machine Learning Research__, vol. 18, no. 17, pp. 1–5, 2017.",
    "L. Breiman, \"Random forests,\" __Machine Learning__, vol. 45, no. 1, pp. 5–32, 2001, doi: 10.1023/A:1010933404324.",
    "C. Cortes and V. Vapnik, \"Support-vector networks,\" __Machine Learning__, vol. 20, no. 3, pp. 273–297, 1995, doi: 10.1007/BF00994018.",
    "T. Cover and P. Hart, \"Nearest neighbor pattern classification,\" __IEEE Transactions on Information Theory__, vol. 13, no. 1, pp. 21–27, Jan. 1967, doi: 10.1109/TIT.1967.1053964.",
]
for i, k in enumerate(kaynak, 1):
    p = par("", indent=0, after=2)
    p.paragraph_format.left_indent = Inches(0.3); p.paragraph_format.first_line_indent = Inches(-0.3)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    calistir(p, f"[{i}]\t" + k, size=8)
    p.paragraph_format.tab_stops.add_tab_stop(Inches(0.3))

# sayfa numarasi
fp = doc.sections[-1].footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = fp.add_run(); r.font.size = Pt(8); r.font.name = FONT
for tip, txt in (("begin", None), (None, " PAGE "), ("end", None)):
    if tip:
        e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), tip)
    else:
        e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = txt
    r._r.append(e)

_simdi = datetime.datetime.now(datetime.timezone.utc).replace(tzinfo=None)  # OOXML: UTC
cp = doc.core_properties
cp.title = "Bankacılıkta Telemarketing Sonucunun Tahmini: Altı Sınıflandırma Algoritmasının Karşılaştırması"
cp.subject = "YZL 455 Makine Öğrenmesi dönem projesi"
cp.author = YAZAR_ADI; cp.last_modified_by = YAZAR_ADI
cp.comments = ""; cp.keywords = "makine öğrenmesi, SMOTE, SMOTENC, sınıflandırma"
cp.created = _simdi; cp.modified = _simdi; cp.revision = 1
cikti = os.path.join(CIKTI_DIZIN, "YZL455_Proje_Raporu.docx")
doc.save(cikti)
print("Kaydedildi:", cikti)

# ============================================================ PDF
PS_WORD = r"""
param([string]$Girdi, [string]$Cikti)
$ErrorActionPreference = 'Stop'
$w = $null; $d = $null
try {
  $w = New-Object -ComObject Word.Application
  $w.Visible = $false; $w.DisplayAlerts = 0
  $d = $w.Documents.Open($Girdi, $false, $true)
  $d.SaveAs2($Cikti, 17)
} finally {
  if ($d) { try { $d.Close() } catch {} }
  if ($d) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($d) } catch {} }
  if ($w) {
    try { $w.Quit() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($w) } catch {}
  }
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
"""

def pdf_uret(docx_yol):
    pdf_yol = os.path.splitext(docx_yol)[0] + ".pdf"
    if os.path.exists(pdf_yol):
        os.remove(pdf_yol)
    if shutil.which("powershell.exe"):
        ps1 = os.path.join(GOR, "_word_pdf.ps1")
        open(ps1, "w", encoding="utf-8-sig").write(PS_WORD)
        try:
            r = subprocess.run(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1, docx_yol, pdf_yol],
                               capture_output=True, text=True, timeout=180)
            if r.returncode != 0:
                print("UYARI: Word ile PDF uretilemedi:", (r.stderr or r.stdout).strip()[:300])
        except subprocess.TimeoutExpired:
            print("UYARI: Word PDF donusumu zaman asimina ugradi (180 sn); Word acik kalmis olabilir, kontrol edin.")
        finally:
            try: os.remove(ps1)
            except OSError: pass
    if not os.path.exists(pdf_yol):
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if soffice:
            try:
                subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", os.path.dirname(docx_yol), docx_yol],
                               capture_output=True, timeout=180)
            except subprocess.TimeoutExpired:
                print("UYARI: soffice zaman asimina ugradi.")
    if os.path.exists(pdf_yol):
        print("Kaydedildi:", pdf_yol)
    else:
        print("UYARI: PDF uretilemedi (Word/soffice yok ya da hata); yalniz DOCX yazildi.")

pdf_uret(cikti)
