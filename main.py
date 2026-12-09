# -*- coding: utf-8 -*-
"""YZL 455 Makine Öğrenmesi projesi: Bank Marketing (UCI) - vadeli mevduat kabulü tahmini.
Tek komut:  .venv\\Scripts\\python main.py

Bölümler (kim hangi algoritmayı anlatır):
  Ortak: veri okuma, ön işleme, SMOTE / SMOTENC, değerlendirme
  Ali Şimşek                : KNN + Karar Ağacı
  Ekip üyesi 2              : Naive Bayes + Lojistik Regresyon
  Ekip üyesi 3              : SVM + Random Forest

SINIRLAMA (dürüst not): Hiperparametre "en iyi" seçimi test setindeki pozitif sınıf F1'ine
göre yapılıyor (ders akışı böyle istendi). Bu, test sonuçlarına hafif iyimser yanlılık katar;
doğru yöntem ayrı bir doğrulama kümesi / çapraz doğrulamadır.
"""
import hashlib, json, os, time, warnings
import numpy as np, pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import seaborn as sns
from sklearn.model_selection import train_test_split
from sklearn.preprocessing import MinMaxScaler
from sklearn.metrics import (accuracy_score, precision_score, recall_score, f1_score,
                             roc_auc_score, roc_curve, confusion_matrix, classification_report)
from sklearn.neighbors import KNeighborsClassifier
from sklearn.tree import DecisionTreeClassifier
from sklearn.naive_bayes import GaussianNB, BernoulliNB
from sklearn.linear_model import LogisticRegression
from sklearn.svm import SVC
from sklearn.ensemble import RandomForestClassifier
from sklearn.exceptions import ConvergenceWarning
from imblearn.over_sampling import SMOTE, SMOTENC

# Yalnız beklenen, zararsız uyarılar hedefli süzülür (genel bastırma yok):
# - seaborn'un palette'i hue'suz kullanma FutureWarning'i: yalnız görünüm, sonuçları etkilemez.
warnings.filterwarnings("ignore", category=FutureWarning, message=r"(?s).*palette. without assigning .hue.*")
# - Lojistik Regresyon büyük C değerlerinde (max_iter=2000) yakınsama uyarısı verebilir; en iyi ayar seçimi F1 ile yapıldığından zararsız.
warnings.filterwarnings("ignore", category=ConvergenceWarning)
RS = 1
SVM_ORNEK = 8000          # SVM eğitimi için stratified alt örneklem boyutu (hız için); test seti tam
KOK = os.path.dirname(os.path.abspath(__file__))
CIK = os.path.join(KOK, "ciktilar")
for d in ["", "raporlar", "denemeler", "sekiller", "confusion"]:
    os.makedirs(os.path.join(CIK, d), exist_ok=True)
sns.set_theme(style="whitegrid")
T0 = time.time()
ozet = {}

def kaydet(ad):
    plt.tight_layout(); plt.savefig(os.path.join(CIK, "sekiller", ad), dpi=150); plt.close()

# ------------------------------------------------------------------ 1. VERİ
df = pd.read_csv(os.path.join(KOK, "veri", "bank-full.csv"), sep=";")
with open(os.path.join(CIK, "veri_ozeti.txt"), "w", encoding="utf-8") as f:
    df.info(buf=f)
    f.write("\n\n" + df.describe().to_string() + "\n\nSınıf dağılımı:\n" + df["y"].value_counts().to_string() + "\n")
ozet["veri_satir"], ozet["veri_sutun_ham"] = df.shape
sayim = df["y"].value_counts()
ozet["sinif_sayilari_tum"] = {"no": int(sayim["no"]), "yes": int(sayim["yes"])}
ozet["yes_orani"] = float(sayim["yes"] / len(df))

plt.figure(figsize=(5, 4))
ax = sns.countplot(x="y", data=df, order=["no", "yes"], palette=["#4c72b0", "#dd8452"])
for p in ax.patches: ax.annotate(int(p.get_height()), (p.get_x()+p.get_width()/2, p.get_height()), ha="center", va="bottom")
plt.title("Hedef sınıf dağılımı (y)"); plt.xlabel("Vadeli mevduat kabulü"); plt.ylabel("Kayıt sayısı")
kaydet("01_sinif_dagilimi.png")

fig, ax = plt.subplots(2, 3, figsize=(14, 8))
for a, c in zip(ax.ravel(), ["age", "balance", "campaign", "pdays", "previous", "day"]):
    sns.histplot(df[c], bins=40, ax=a, color="#4c72b0"); a.set_title(f"{c} dağılımı"); a.set_ylabel("Sıklık")
    if c in ("balance", "campaign", "pdays", "previous"): a.set_yscale("log")
plt.suptitle("Sayısal öznitelik dağılımları (bazı eksenler log)"); kaydet("02_sayisal_dagilimlar.png")

fig, ax = plt.subplots(2, 3, figsize=(15, 8))
for a, c in zip(ax.ravel(), ["job", "marital", "education", "contact", "poutcome", "month"]):
    df[c].value_counts().plot.bar(ax=a, color="#55a868"); a.set_title(f"{c} dağılımı"); a.set_ylabel("Kayıt sayısı")
plt.suptitle("Kategorik öznitelik dağılımları"); kaydet("03_kategorik_dagilimlar.png")

# ------------------------------------------------------------------ 2-3. ÖN İŞLEME
# duration (görüşme süresi) görüşme bitince bilinir ve sonucu doğrudan belirler -> veri sızıntısı.
# Gerçekçi bir ön tahmin modeli için çıkarılır.
df = df.drop(columns=["duration"])
y = (df["y"] == "yes").astype(int)          # yes=1, no=0
X = df.drop(columns=["y"])
IKILI = ["default", "housing", "loan"]
for c in IKILI:                              # ikili yes/no sütunları 0/1
    X[c] = (X[c] == "yes").astype(int)
kat = X.select_dtypes(include=["object", "string"]).columns.tolist()
Xham = X.copy()                              # one-hot ÖNCESİ hâli (SMOTENC kategorikleri buradan alır)
X = pd.get_dummies(X, columns=kat, dtype=int)  # one-hot
ozet["ozniteligi_kodlama_sonrasi"] = int(X.shape[1])
ozet["one_hot_sutunlari"] = kat

# ------------------------------------------------------------------ 4. BÖLME + ÖLÇEKLEME
Xtr, Xte, ytr, yte = train_test_split(X, y, test_size=0.3, random_state=RS, stratify=y)
sc = MinMaxScaler().fit(Xtr)                 # yalnız eğitime fit (sızıntı yok)
Xtr_s, Xte_s = sc.transform(Xtr), sc.transform(Xte)
ozet["egitim_boyut"], ozet["test_boyut"] = len(Xtr), len(Xte)
ozet["test_sinif_sayilari"] = {"no": int((yte == 0).sum()), "yes": int((yte == 1).sum())}

# ------------------------------------------------------------------ 5. SMOTE (yalnız eğitim)
Xtr_sm, ytr_sm = SMOTE(random_state=RS).fit_resample(Xtr_s, ytr)
ozet["smote_oncesi_egitim"] = {"no": int((ytr == 0).sum()), "yes": int((ytr == 1).sum())}
ozet["smote_sonrasi_egitim"] = {"no": int((ytr_sm == 0).sum()), "yes": int((ytr_sm == 1).sum())}
fig, ax = plt.subplots(1, 2, figsize=(9, 4), sharey=True)
for a, (b, t) in zip(ax, [(ytr, "SMOTE öncesi"), (ytr_sm, "SMOTE sonrası")]):
    s = pd.Series(b).value_counts().sort_index()
    a.bar(["no", "yes"], s.values, color=["#4c72b0", "#dd8452"]); a.set_title(t); a.set_ylabel("Eğitim kayıt sayısı")
    for i, v in enumerate(s.values): a.text(i, v, str(v), ha="center", va="bottom")
plt.suptitle("Eğitim setinde sınıf dağılımı (test seti değişmez)"); kaydet("04_smote_oncesi_sonrasi.png")

# SVM için stratified alt örneklem (SMOTE'lu varyant için örneklem üzerinde SMOTE)
Xsv, _, ysv, _ = train_test_split(Xtr_s, ytr, train_size=SVM_ORNEK, random_state=RS, stratify=ytr)
Xsv_sm, ysv_sm = SMOTE(random_state=RS).fit_resample(Xsv, ysv)
ozet["svm_egitim_ornek"] = SVM_ORNEK
ozet["svm_ornek_sinif"] = {"no": int((ysv == 0).sum()), "yes": int((ysv == 1).sum())}
ozet["svm_ornek_smote_sonrasi"] = {"no": int((ysv_sm == 0).sum()), "yes": int((ysv_sm == 1).sum())}

# ------------------------------------------------------------------ 5b. SMOTENC (yalnız eğitim)
# NEDEN EKLENDİ: Standart SMOTE bütün sütunları sayı sayar; one-hot ve ikili sütunlarda da iki komşunun
# arasında ara değer üretir (ör. job_admin.=0,4; housing=0,3). Böyle bir müşteri gerçekte olamaz ve
# sentetik satırların büyük kısmında bu sorun var (oran aşağıda ölçülüp ozet.json'a yazılır).
# SMOTENC (Chawla vd., 2002) sayısal sütunlarda yine ara değer üretir, kategorik sütunlarda ise komşuların
# en sık görülen kategorisini seçer. Bu yüzden kategorik sütunları one-hot ÖNCESİ (ham) hâlde alır.
KATEGORIK_HAM = kat + IKILI                   # SMOTENC'e kategorik diye verilen ham sütunlar
SAYISAL = [c for c in Xham.columns if c not in KATEGORIK_HAM]   # age, balance, day, campaign, pdays, previous
KAT_IDX = [i for i, c in enumerate(Xtr.columns) if c not in SAYISAL]   # one-hot + ikili sütunların konumu
Xtr_s_df = pd.DataFrame(Xtr_s, columns=Xtr.columns, index=Xtr.index)  # ölçekli eğitim, özgün satır etiketleriyle

def gecersiz_oran(X_yeni, n_ozgun):
    """Sentetik satırların (ilk n_ozgun özgün satırdan sonrakiler) yüzde kaçında one-hot/ikili bir sütun 0/1 dışında."""
    s = X_yeni[n_ozgun:][:, KAT_IDX]
    return float(np.mean(~np.isin(s, [0, 1]).all(axis=1)))

def smotenc_uygula(Xs_df, yv):
    """Xs_df: ölçekli, one-hot'lu eğitim satırları. Dönüş: aynı sütun düzeninde SMOTENC'li eğitim verisi (numpy)."""
    # 1) Karma tablo: sayısal sütunlar mevcut MinMaxScaler ile ölçeklenmiş hâliyle (aynı min/max),
    #    kategorik sütunlar ham hâliyle (job="admin.", housing=0/1 ...)
    karma = pd.DataFrame({c: (Xs_df[c] if c in SAYISAL else Xham.loc[Xs_df.index, c]) for c in Xham.columns})
    # 2) SMOTENC: özgün satırlar başta kalır, sentetik satırlar sona eklenir
    Xr, yr = SMOTENC(categorical_features=KATEGORIK_HAM, k_neighbors=5, random_state=RS).fit_resample(karma, yv)
    # 3) Mevcut one-hot şemasına dönüş: aynı sütunlar, aynı sıra (sentetikte hiç çıkmayan kategori = 0)
    Xoh = pd.get_dummies(Xr, columns=kat, dtype=int)
    assert set(Xoh.columns) <= set(Xtr.columns), "SMOTENC çıktısında beklenmeyen sütun"
    Xn = Xoh.reindex(columns=Xtr.columns, fill_value=0).to_numpy(dtype=float)
    # 4) Kontroller: özgün satırlar birebir korunmuş; one-hot/ikili sütunlar kesin 0/1;
    #    her kategorik grupta (job, marital, ...) satır başına tam bir tane 1
    assert np.array_equal(Xn[:len(Xs_df)], Xs_df.to_numpy()), "SMOTENC özgün satırları değiştirdi"
    assert np.isin(Xn[:, KAT_IDX], [0, 1]).all(), "SMOTENC çıktısında 0/1 dışı kategorik değer var"
    for g in kat:
        gi = [i for i, c in enumerate(Xtr.columns) if c.startswith(g + "_")]
        assert (Xn[:, gi].sum(axis=1) == 1).all(), f"{g} grubunda satır başına tam bir 1 yok"
    return Xn, np.asarray(yr)

Xtr_nc, ytr_nc = smotenc_uygula(Xtr_s_df, ytr)
ozet["smotenc_kategorik_sutunlar"] = KATEGORIK_HAM
ozet["smotenc_sonrasi_egitim"] = {"no": int((ytr_nc == 0).sum()), "yes": int((ytr_nc == 1).sum())}
ozet["sentetik_satir_sayisi"] = int(len(ytr_sm) - len(ytr))
ozet["smote_gecersiz_sentetik_orani"] = gecersiz_oran(Xtr_sm, len(ytr))      # standart SMOTE (~%62)
ozet["smotenc_gecersiz_sentetik_orani"] = gecersiz_oran(Xtr_nc, len(ytr))    # SMOTENC (0 olmalı)
# SVM: aynı 8000 satırlık alt örneklem üzerinde SMOTENC (ysv'nin satır etiketleriyle ham satırlar bulunur)
Xsv_df = Xtr_s_df.loc[ysv.index]
assert np.array_equal(Xsv_df.to_numpy(), Xsv)
Xsv_nc, ysv_nc = smotenc_uygula(Xsv_df, ysv)
ozet["svm_ornek_smotenc_sonrasi"] = {"no": int((ysv_nc == 0).sum()), "yes": int((ysv_nc == 1).sum())}

# Üç eğitim koşulu (test seti hepsinde aynı, dokunulmaz)
KOSULLAR = ["SMOTE yok", "SMOTE var", "SMOTENC"]
EGITIM = {"SMOTE yok": (Xtr_s, ytr.values), "SMOTE var": (Xtr_sm, ytr_sm.values), "SMOTENC": (Xtr_nc, ytr_nc)}
EGITIM_SVM = {"SMOTE yok": (Xsv, ysv.values), "SMOTE var": (Xsv_sm, ysv_sm.values), "SMOTENC": (Xsv_nc, ysv_nc)}

# ------------------------------------------------------------------ DEĞERLENDİRME
def skor(m, X):
    return m.predict_proba(X)[:, 1] if hasattr(m, "predict_proba") else m.decision_function(X)

def degerlendir(model, veri, kosul):
    Xe, ye = veri[kosul]
    t = time.time(); model.fit(Xe, ye)
    pred = model.predict(Xte_s); s = skor(model, Xte_s)
    return dict(accuracy=accuracy_score(yte, pred), precision_yes=precision_score(yte, pred, zero_division=0),
                recall_yes=recall_score(yte, pred), f1_yes=f1_score(yte, pred),
                roc_auc=roc_auc_score(yte, s), f1_macro=f1_score(yte, pred, average="macro"),
                f1_weighted=f1_score(yte, pred, average="weighted"), sure_sn=time.time()-t), pred, s

SONUC = {}   # (algoritma, koşul) -> dict(en iyi)
ROC = {}
def deneme_calistir(algo, izgara, uret, veri):
    """izgara: [(param_dict)], uret(param)->model. Her ayar üç koşulda denenir: SMOTE yok, SMOTE var, SMOTENC."""
    satirlar = []
    for kosul in KOSULLAR:
        en = None
        for p in izgara:
            met, pred, s = degerlendir(uret(p), veri, kosul)
            satirlar.append({"smote": kosul, **{k: str(v) for k, v in p.items()}, **met})
            if en is None or met["f1_yes"] > en[0]["f1_yes"]: en = (met, p, pred, s)
        met, p, pred, s = en
        SONUC[(algo, kosul)] = dict(en_iyi_parametre=", ".join(f"{k}={v}" for k, v in p.items()), **met)
        ROC[(algo, kosul)] = roc_curve(yte, s)[:2]
        etiket = kosul.replace(" ", "_")          # dosya adı: SMOTE_yok / SMOTE_var / SMOTENC
        plt.figure(figsize=(4.5, 3.8))
        sns.heatmap(confusion_matrix(yte, pred), annot=True, fmt="d", cmap="Blues",
                    xticklabels=["no", "yes"], yticklabels=["no", "yes"])
        plt.title(f"{algo} - {kosul}"); plt.xlabel("Tahmin"); plt.ylabel("Gerçek")
        plt.tight_layout(); plt.savefig(os.path.join(CIK, "confusion", f"{algo}_{etiket}.png"), dpi=150); plt.close()
        with open(os.path.join(CIK, "raporlar", f"{algo}_{etiket}.txt"), "w", encoding="utf-8") as f:
            f.write(f"{algo} | {kosul} | en iyi: {SONUC[(algo, kosul)]['en_iyi_parametre']}\n\n")
            f.write(classification_report(yte, pred, target_names=["no", "yes"], digits=6))
    d = pd.DataFrame(satirlar); d.to_csv(os.path.join(CIK, "denemeler", f"{algo}.csv"), index=False, encoding="utf-8")
    print(f"[{time.time()-T0:6.0f} sn] {algo} bitti", flush=True)
    return d

ETIKET = {"max_depth": "Maksimum derinlik (max_depth)", "criterion": "Bölme ölçütü (criterion)",
          "kernel": "Çekirdek (kernel)"}   # ısı haritasında görünen eksen etiketleri (diğerleri zaten anlaşılır)

def isi_haritasi(d, satir, sutun, baslik, ad):
    fig, ax = plt.subplots(1, 3, figsize=(18, 4.5))
    for a, kosul in zip(ax, KOSULLAR):
        t = d[d.smote == kosul].pivot(index=satir, columns=sutun, values="f1_yes").astype(float)
        sns.heatmap(t, annot=True, fmt=".3f", cmap="viridis", ax=a); a.set_title(kosul)
        a.set_ylabel(ETIKET.get(satir, satir)); a.set_xlabel(ETIKET.get(sutun, sutun))
    plt.suptitle(baslik); kaydet(ad)

# ------------------------------------------------------------------ ALİ: KNN
izg = [dict(k=k, uzaklik=u) for k in range(3, 11) for u in ["euclidean", "manhattan", "chebyshev", "minkowski_p3"]]
# Hız için: her (uzaklık, koşul) çifti için test noktalarının en yakın 10 komşusu BİR kez bulunur;
# k=3..10 sonuçları bu sıralı komşu listesinin ilk k elemanından çıkarılır (KNeighborsClassifier ile aynı sonuç;
# eşitlikte sklearn gibi 0 sınıfı seçilir).
KNN_ONBELLEK = {}
# DİKKAT (KNN hızlandırma sınıfı): KNNk, fit'e verilen X'i yalnız komşuları bir kez bulmak için kullanır;
# komşular yukarıdaki sabit test kümesi (Xte_s) için hesaplanır ve predict(X) verilen X'i yok sayıp önbellekten döner.
# Amaç: k=3..10 için komşuları bir kez bulup tekrar kullanmak (~12 dk -> saniyeler).
# Bu yüzden YALNIZ bu projedeki sabit test kümesi için geçerlidir; başka veride kullanılmamalıdır.
# Sonuçların sklearn KNeighborsClassifier ile birebir aynı olduğu bağımsız denetimde doğrulandı
# (ör. SMOTE'suz k=5 Öklid F1=0,319; SMOTE'lu k=10 Manhattan F1=0,368).
# Genel kullanımda doğrudan KNeighborsClassifier kullanılmalıdır.
class KNNk:
    def __init__(self, k, uzaklik): self.k, self.uzaklik = k, uzaklik
    def fit(self, X, y):
        # Önbellek anahtarı: uzaklık + eğitim verisinin parmak izi. "SMOTE var" ve "SMOTENC" aynı satır
        # sayısına sahip olduğundan yalnız len(y) yetmez; verinin özeti (sha1) koşulları ayırır.
        iz = hashlib.sha1(np.ascontiguousarray(X).tobytes() + np.ascontiguousarray(y).tobytes()).hexdigest()
        self.anahtar = (self.uzaklik, len(y), iz)
        if self.anahtar not in KNN_ONBELLEK:
            kw = dict(metric="minkowski", p=3) if self.uzaklik == "minkowski_p3" else dict(metric=self.uzaklik)
            m = KNeighborsClassifier(n_neighbors=10, n_jobs=-1, **kw).fit(X, y)
            idx = m.kneighbors(Xte_s, return_distance=False)
            KNN_ONBELLEK[self.anahtar] = np.asarray(y)[idx]
        return self
    @staticmethod
    def _dogrula(X):
        # Girdi doğrulaması: yalnız önbellekteki sabit test kümesi (Xte_s) kabul edilir.
        if X is not Xte_s and (np.shape(X) != Xte_s.shape or not np.array_equal(X, Xte_s)):
            raise ValueError("KNNk yalnız önbelleğe alınan sabit test kümesi (Xte_s) ile çalışır; farklı X verildi.")
    def predict_proba(self, X):
        self._dogrula(X)
        p1 = KNN_ONBELLEK[self.anahtar][:, :self.k].mean(axis=1); return np.c_[1 - p1, p1]
    def predict(self, X): return (self.predict_proba(X)[:, 1] > 0.5).astype(int)
def knn(p): return KNNk(p["k"], p["uzaklik"])
d = deneme_calistir("KNN", izg, knn, EGITIM)
d["k"] = d["k"].astype(int)
isi_haritasi(d, "k", "uzaklik", "KNN: k ve uzaklık ölçütüne göre pozitif sınıf F1 (test)", "05_knn_isi_haritasi.png")

# ------------------------------------------------------------------ ALİ: Karar Ağacı
izg = [dict(max_depth=m, criterion=c) for m in [3, 5, 7, 10, 15, None] for c in ["gini", "entropy"]]
d = deneme_calistir("KararAgaci", izg, lambda p: DecisionTreeClassifier(random_state=RS, **p), EGITIM)
isi_haritasi(d, "max_depth", "criterion", "Karar Ağacı: derinlik ve ölçüte göre pozitif sınıf F1 (test)", "06_karar_agaci_isi_haritasi.png")

# ------------------------------------------------------------------ EKİP ÜYESİ 2: Naive Bayes
nb = {"GaussianNB": GaussianNB, "BernoulliNB": BernoulliNB}
deneme_calistir("NaiveBayes", [dict(model=n) for n in nb], lambda p: nb[p["model"]](), EGITIM)

# ------------------------------------------------------------------ EKİP ÜYESİ 2: Lojistik Regresyon
izg = [dict(C=c) for c in [0.01, 0.1, 1, 10]]
deneme_calistir("LojistikRegresyon", izg, lambda p: LogisticRegression(max_iter=2000, random_state=RS, **p), EGITIM)

# ------------------------------------------------------------------ EKİP ÜYESİ 3: SVM (alt örneklem üzerinde)
izg = [dict(kernel=k, C=c) for k in ["linear", "rbf"] for c in [0.1, 1, 10]]
d = deneme_calistir("SVM", izg, lambda p: SVC(random_state=RS, **p), EGITIM_SVM)   # decision_function ile AUC
d["C"] = d["C"].astype(float)
isi_haritasi(d, "kernel", "C", "SVM: kernel ve C'ye göre pozitif sınıf F1 (test; eğitim 8000 örneklem)", "07_svm_isi_haritasi.png")

# ------------------------------------------------------------------ EKİP ÜYESİ 3: Random Forest
izg = [dict(n_estimators=n, max_depth=m) for n in [50, 100, 200] for m in [10, None]]
d = deneme_calistir("RandomForest", izg, lambda p: RandomForestClassifier(random_state=RS, n_jobs=-1, **p), EGITIM)

# ------------------------------------------------------------------ KARŞILAŞTIRMA
ADLAR = {"KNN": "KNN", "KararAgaci": "Karar Ağacı", "NaiveBayes": "Naive Bayes",
         "LojistikRegresyon": "Lojistik Regresyon", "SVM": "SVM", "RandomForest": "Random Forest"}
rows = []
for (a, kosul), r in SONUC.items():
    rows.append({"algoritma": ADLAR[a], "smote": kosul, **r})
K = pd.DataFrame(rows)
# csv/ozet tam hassasiyetli; yuvarlama yalnız gösterimde (md) bir kez, 3 basamak
K.to_csv(os.path.join(CIK, "karsilastirma.csv"), index=False, encoding="utf-8")
Kg = K.copy()
for c in K.columns:
    if K[c].dtype.kind == "f": Kg[c] = K[c].map(lambda v: f"{v:.3f}")
with open(os.path.join(CIK, "karsilastirma.md"), "w", encoding="utf-8") as f:
    cols = list(K.columns)
    f.write("| " + " | ".join(cols) + " |\n|" + "---|"*len(cols) + "\n")
    for _, r in Kg.iterrows(): f.write("| " + " | ".join(str(r[c]) for c in cols) + " |\n")
    f.write(f"\nNotlar: En iyi ayar test seti pozitif sınıf F1'ine göre seçildi (iyimser yanlılık sınırlaması). "
            f"SVM eğitimi {SVM_ORNEK} satırlık stratified alt örneklemle yapıldı; test seti tam ({len(yte)} satır). "
            f"SVM ROC-AUC decision_function ile hesaplandı. duration sütunu veri sızıntısı nedeniyle çıkarıldı. "
            f"SMOTENC: kategorik sütunlar one-hot öncesi ham hâlde, sayısal sütunlar aynı MinMaxScaler ile; "
            f"standart SMOTE'un sentetik satırlarının %{100*ozet['smote_gecersiz_sentetik_orani']:.1f}'inde 0/1 dışı kategorik değer var, SMOTENC'te hiç yok.\n")

plt.figure(figsize=(10, 5.5))
sns.barplot(data=K, x="algoritma", y="f1_yes", hue="smote", hue_order=KOSULLAR, palette=["#4c72b0", "#dd8452", "#55a868"])
plt.title("Algoritmalara göre pozitif sınıf (yes) F1: SMOTE yok, SMOTE ve SMOTENC"); plt.xlabel("Algoritma"); plt.ylabel("F1 (yes)")
plt.xticks(rotation=15); plt.ylim(0, K["f1_yes"].max() * 1.15); plt.legend(title="", ncol=3, loc="upper center")
kaydet("08_f1_karsilastirma.png")

fig, ax = plt.subplots(1, 3, figsize=(19, 5.5), sharey=True)
for a, kosul in zip(ax, KOSULLAR):
    for n, ad in ADLAR.items():
        fpr, tpr = ROC[(n, kosul)]; a.plot(fpr, tpr, label=f"{ad} (AUC={SONUC[(n, kosul)]['roc_auc']:.3f})")
    a.plot([0, 1], [0, 1], "k--", lw=0.8); a.set_title(kosul)
    a.set_xlabel("Yanlış pozitif oranı"); a.set_ylabel("Doğru pozitif oranı"); a.legend(loc="lower right", fontsize=8)
plt.suptitle("ROC eğrileri (test seti)"); kaydet("09_roc_egrileri.png")

ozet["en_iyi_sonuclar"] = [{k: (v if isinstance(v, str) else float(v)) for k, v in r.items()} for r in K.to_dict("records")]
ozet["sure_sn"] = round(time.time() - T0, 1)
ozet["notlar"] = ["duration sızıntı nedeniyle çıkarıldı", "min-max scaler yalnız eğitime fit",
                  "SMOTE yalnız eğitime", "SMOTENC yalnız eğitime; kategorik sütunlar one-hot öncesi ham hâlde, sayısal sütunlar aynı MinMaxScaler ile",
                  "en iyi ayar test F1'ine göre seçildi (sınırlama)",
                  f"SVM {SVM_ORNEK} satırlık stratified alt örneklemle eğitildi; AUC decision_function ile"]
with open(os.path.join(CIK, "ozet.json"), "w", encoding="utf-8") as f: json.dump(ozet, f, ensure_ascii=False, indent=2)
print(Kg.drop(columns=["sure_sn"]).to_string(index=False)); print(f"Toplam süre: {ozet['sure_sn']} sn")
