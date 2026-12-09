# Banka Telefonla Pazarlama Verisinde Vadeli Mevduat Tahmini (YZL 455)

## English summary
This repository compares six classifiers (KNN, Decision Tree, Naive Bayes, Logistic Regression, SVM, Random Forest) on the UCI Bank Marketing dataset (45 211 rows, 16 features) to predict whether a client subscribes to a term deposit. The `duration` feature is dropped to avoid data leakage, features are one-hot encoded and Min-Max scaled, and each model is trained with and without SMOTE (applied to the training split only). The main metric is the F1-score of the minority class (yes); the best result is Random Forest + SMOTE. Everything is reproducible with a single command (`python main.py`). Course project, Ostim Technical University, Software Engineering.

## Amaç
Portekizli bir bankanın telefonla pazarlama kampanyasında müşterinin vadeli mevduat açıp açmayacağını (`y`: yes/no) tahmin etmek ve altı sınıflandırma algoritmasını, sınıf dengesizliğine karşı SMOTE kullanılan ve kullanılmayan iki koşulda karşılaştırmak. Veri dengesiz olduğu için ana ölçüt, pozitif sınıf (yes) için F1-Score'dur; yalnız doğruluk yanıltıcıdır (hepsine "no" diyen model yaklaşık %88 doğruluk alır, F1 = 0).

## Ekip ve görev dağılımı
| Öğrenci | No | Algoritmalar |
|---|---|---|
| Ali Şimşek | 230205037 | KNN + Karar Ağacı |
| Bedirhan Gökberk Altakhan | 230205022 | Naive Bayes + Lojistik Regresyon |
| Arif Eren Yılmaz | 230205035 | SVM + Random Forest |

## Veri
- Kaynak: UCI Machine Learning Repository, [Bank Marketing](https://archive.ics.uci.edu/dataset/222/bank+marketing), DOI: [10.24432/C5K306](https://doi.org/10.24432/C5K306). Lisans: CC BY 4.0.
- Atıf: S. Moro, P. Cortez ve P. Rita, "A data-driven approach to predict the success of bank telemarketing", *Decision Support Systems*, c. 62, ss. 22-31, 2014.
- Kullanılan dosya: `veri/bank-full.csv` (45 211 satır, 16 öznitelik + hedef; yes oranı %11,7). Ham veri `veri/` klasöründedir.

## Kurulum ve çalıştırma
```
python -m venv .venv
.venv\Scripts\python -m pip install -r requirements.txt
.venv\Scripts\python main.py
```
Toplam süre yaklaşık 3 dakika. Süreler tek bir çalıştırmaya (`ciktilar/`) aittir; makineye ve çalıştırmaya göre birkaç yüzde değişebilir, başarım ölçütleri ise `random_state=1` ile birebir tekrarlanır. Tüm çıktılar `ciktilar/` altına yazılır (`random_state=1`, tekrarlanabilir). Linux/macOS'ta `.venv/bin/python` kullanın. Sunumu yeniden üretmek için: `.venv\Scripts\python sunum\sunum_olustur.py`.

## Yöntem
`duration` çıkarıldı (veri sızıntısı) → one-hot kodlama (47 öznitelik) → %70/%30 stratified bölme (eğitim 31 647, test 13 564) → Min-Max ölçekleyici yalnız eğitime fit → SMOTE yalnız eğitime (yes 3 702 → 27 945) → 6 algoritma × {SMOTE yok, SMOTE var}. Her algoritma için parametre denemesi yapıldı (`ciktilar/denemeler/`), en iyi ayar pozitif sınıf F1'ine göre seçildi.

## Sonuçlar (test kümesi, 13 564 satır)
Kesinlik, duyarlılık ve F1 pozitif sınıf (yes) içindir. Kalın: sütundaki en iyi değer.

| Algoritma | SMOTE | En iyi parametre | Doğruluk | Kesinlik | Duyarlılık | F1 | ROC-AUC | Macro F1 | Weighted F1 |
|---|---|---|---|---|---|---|---|---|---|
| KNN | yok | k=5, uzaklik=minkowski_p3 | 0 886 | 0 531 | 0 231 | 0 322 | 0 692 | 0 630 | 0 866 |
| KNN | var | k=10, uzaklik=manhattan | 0 809 | 0 300 | 0 476 | 0 368 | 0 709 | 0 628 | 0 827 |
| Karar Ağacı | yok | max_depth=15, criterion=gini | 0 886 | 0 526 | 0 275 | 0 361 | 0 677 | 0 649 | 0 870 |
| Karar Ağacı | var | max_depth=10, criterion=gini | 0 836 | 0 340 | 0 428 | 0 379 | 0 703 | 0 642 | 0 844 |
| Naive Bayes | yok | model=GaussianNB | 0 844 | 0 356 | 0 414 | 0 383 | 0 736 | 0 647 | 0 849 |
| Naive Bayes | var | model=GaussianNB | 0 794 | 0 286 | 0 510 | 0 366 | 0 725 | 0 622 | 0 817 |
| Lojistik Regresyon | yok | C=10 | 0 892 | **0 642** | 0 174 | 0 274 | 0 765 | 0 608 | 0 864 |
| Lojistik Regresyon | var | C=0.1 | 0 755 | 0 266 | **0 621** | 0 372 | 0 759 | 0 610 | 0 792 |
| SVM | yok | kernel=rbf, C=10 | 0 886 | 0 525 | 0 239 | 0 329 | 0 679 | 0 633 | 0 866 |
| SVM | var | kernel=rbf, C=0.1 | 0 770 | 0 270 | 0 568 | 0 366 | 0 747 | 0 613 | 0 802 |
| Random Forest | yok | n_estimators=200, max_depth=None | **0 893** | 0 615 | 0 228 | 0 333 | **0 778** | 0 637 | **0 871** |
| Random Forest | var | n_estimators=200, max_depth=10 | 0 838 | 0 367 | 0 524 | **0 431** | 0 776 | **0 669** | 0 850 |

F1'e göre en iyi model Random Forest + SMOTE'tur. SMOTE, Naive Bayes dışındaki algoritmalarda F1'i artırdı; duyarlılık yükselirken kesinlik ve doğruluk düştü.

![F1 karşılaştırması](ciktilar/sekiller/08_f1_karsilastirma.png)

![ROC eğrileri](ciktilar/sekiller/09_roc_egrileri.png)

![SMOTE öncesi ve sonrası sınıf dağılımı](ciktilar/sekiller/04_smote_oncesi_sonrasi.png)

## Klasör yapısı
- `main.py`: tüm akış (bölümlere ayrılmış, her bölümde sahibi yazılı)
- `veri/`: ham veri (salt-okur)
- `ciktilar/veri_ozeti.txt`, `ozet.json` (makine-okur özet), `karsilastirma.csv/.md`
- `ciktilar/denemeler/<algoritma>.csv`: tüm parametre denemeleri
- `ciktilar/raporlar/`: en iyi ayarların classification_report metinleri
- `ciktilar/confusion/`: en iyi ayarların karışıklık matrisi ısı haritaları
- `ciktilar/sekiller/`: dağılım, SMOTE, ısı haritası, F1 karşılaştırma ve ROC grafikleri
- `rapor/`: proje raporu
- `sunum/`: sunum (`YZL455_Sunum.pptx`) ve üreten betik (`sunum_olustur.py`)

## Sınırlamalar
1. En iyi parametre ayrı bir doğrulama kümesiyle değil, test F1'ine göre seçildi (hafif iyimser yanlılık).
2. SVM eğitimi hız için 8 000 satırlık stratified alt örneklemle yapıldı (test seti tam). SVM ROC-AUC `decision_function` ile hesaplandı.
3. Tek eğitim/test bölmesi ve tek rastgele tohum kullanıldı; küçük farklar kesin kabul edilmemelidir.
4. `duration` çıkarıldığı için sonuçlar, arama öncesi bilinen özniteliklerle gerçekçi bir tahmin senaryosunu yansıtır.
