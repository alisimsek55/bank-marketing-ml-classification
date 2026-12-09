| algoritma | smote | en_iyi_parametre | accuracy | precision_yes | recall_yes | f1_yes | roc_auc | f1_macro | f1_weighted | sure_sn |
|---|---|---|---|---|---|---|---|---|---|---|
| KNN | SMOTE yok | k=5, uzaklik=minkowski_p3 | 0.8862 | 0.5312 | 0.2306 | 0.3216 | 0.692 | 0.6297 | 0.8658 | 0.0142 |
| KNN | SMOTE var | k=10, uzaklik=manhattan | 0.8087 | 0.3 | 0.4764 | 0.3682 | 0.7091 | 0.6277 | 0.8265 | 0.0128 |
| Karar Ağacı | SMOTE yok | max_depth=15, criterion=gini | 0.8862 | 0.5259 | 0.2754 | 0.3615 | 0.677 | 0.6495 | 0.8701 | 0.1457 |
| Karar Ağacı | SMOTE var | max_depth=10, criterion=gini | 0.8358 | 0.3398 | 0.4279 | 0.3788 | 0.7031 | 0.6421 | 0.8438 | 0.2401 |
| Naive Bayes | SMOTE yok | model=GaussianNB | 0.8438 | 0.3559 | 0.414 | 0.3828 | 0.7357 | 0.6467 | 0.8488 | 0.0441 |
| Naive Bayes | SMOTE var | model=GaussianNB | 0.7938 | 0.2861 | 0.5098 | 0.3665 | 0.7247 | 0.6217 | 0.8171 | 0.0543 |
| Lojistik Regresyon | SMOTE yok | C=10 | 0.892 | 0.6419 | 0.1739 | 0.2737 | 0.7651 | 0.6077 | 0.8635 | 0.0627 |
| Lojistik Regresyon | SMOTE var | C=0.1 | 0.7547 | 0.2656 | 0.6213 | 0.3721 | 0.7591 | 0.6099 | 0.792 | 0.0902 |
| SVM | SMOTE yok | kernel=rbf, C=10 | 0.8857 | 0.5249 | 0.2394 | 0.3289 | 0.6791 | 0.6332 | 0.8663 | 4.6114 |
| SVM | SMOTE var | kernel=rbf, C=0.1 | 0.7699 | 0.2702 | 0.5684 | 0.3663 | 0.747 | 0.6129 | 0.8017 | 18.245 |
| Random Forest | SMOTE yok | n_estimators=200, max_depth=None | 0.893 | 0.6146 | 0.2281 | 0.3327 | 0.7778 | 0.6373 | 0.8705 | 0.7485 |
| Random Forest | SMOTE var | n_estimators=200, max_depth=10 | 0.8384 | 0.3667 | 0.5243 | 0.4315 | 0.7765 | 0.6687 | 0.8503 | 0.8754 |

Notlar: En iyi ayar test seti pozitif sınıf F1'ine göre seçildi (iyimser yanlılık sınırlaması). SVM eğitimi 8000 satırlık stratified alt örneklemle yapıldı; test seti tam (13564 satır). SVM ROC-AUC decision_function ile hesaplandı. duration sütunu veri sızıntısı nedeniyle çıkarıldı.
