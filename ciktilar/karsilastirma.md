| algoritma | smote | en_iyi_parametre | accuracy | precision_yes | recall_yes | f1_yes | roc_auc | f1_macro | f1_weighted | sure_sn |
|---|---|---|---|---|---|---|---|---|---|---|
| KNN | SMOTE yok | k=5, uzaklik=minkowski_p3 | 0.886 | 0.531 | 0.231 | 0.322 | 0.692 | 0.630 | 0.866 | 0.028 |
| KNN | SMOTE var | k=10, uzaklik=manhattan | 0.809 | 0.300 | 0.476 | 0.368 | 0.709 | 0.628 | 0.827 | 0.032 |
| KNN | SMOTENC | k=10, uzaklik=manhattan | 0.766 | 0.249 | 0.495 | 0.332 | 0.702 | 0.595 | 0.797 | 0.035 |
| Karar Ağacı | SMOTE yok | max_depth=15, criterion=gini | 0.886 | 0.526 | 0.275 | 0.361 | 0.677 | 0.649 | 0.870 | 0.153 |
| Karar Ağacı | SMOTE var | max_depth=10, criterion=gini | 0.836 | 0.340 | 0.428 | 0.379 | 0.703 | 0.642 | 0.844 | 0.242 |
| Karar Ağacı | SMOTENC | max_depth=10, criterion=gini | 0.853 | 0.374 | 0.382 | 0.378 | 0.708 | 0.647 | 0.854 | 0.219 |
| Naive Bayes | SMOTE yok | model=GaussianNB | 0.844 | 0.356 | 0.414 | 0.383 | 0.736 | 0.647 | 0.849 | 0.047 |
| Naive Bayes | SMOTE var | model=GaussianNB | 0.794 | 0.286 | 0.510 | 0.366 | 0.725 | 0.622 | 0.817 | 0.058 |
| Naive Bayes | SMOTENC | model=BernoulliNB | 0.690 | 0.211 | 0.603 | 0.313 | 0.720 | 0.556 | 0.743 | 0.051 |
| Lojistik Regresyon | SMOTE yok | C=10 | 0.892 | 0.642 | 0.174 | 0.274 | 0.765 | 0.608 | 0.864 | 0.074 |
| Lojistik Regresyon | SMOTE var | C=0.1 | 0.755 | 0.266 | 0.621 | 0.372 | 0.759 | 0.610 | 0.792 | 0.110 |
| Lojistik Regresyon | SMOTENC | C=0.01 | 0.715 | 0.224 | 0.583 | 0.323 | 0.722 | 0.571 | 0.761 | 0.088 |
| SVM | SMOTE yok | kernel=rbf, C=10 | 0.886 | 0.525 | 0.239 | 0.329 | 0.679 | 0.633 | 0.866 | 4.895 |
| SVM | SMOTE var | kernel=rbf, C=0.1 | 0.770 | 0.270 | 0.568 | 0.366 | 0.747 | 0.613 | 0.802 | 18.978 |
| SVM | SMOTENC | kernel=rbf, C=1 | 0.765 | 0.249 | 0.500 | 0.332 | 0.702 | 0.595 | 0.796 | 14.507 |
| Random Forest | SMOTE yok | n_estimators=200, max_depth=None | 0.893 | 0.615 | 0.228 | 0.333 | 0.778 | 0.637 | 0.871 | 0.975 |
| Random Forest | SMOTE var | n_estimators=200, max_depth=10 | 0.838 | 0.367 | 0.524 | 0.432 | 0.777 | 0.669 | 0.850 | 1.093 |
| Random Forest | SMOTENC | n_estimators=100, max_depth=10 | 0.804 | 0.309 | 0.543 | 0.393 | 0.762 | 0.638 | 0.826 | 0.544 |

Notlar: En iyi ayar test seti pozitif sınıf F1'ine göre seçildi (iyimser yanlılık sınırlaması). SVM eğitimi 8000 satırlık stratified alt örneklemle yapıldı; test seti tam (13564 satır). SVM ROC-AUC decision_function ile hesaplandı. duration sütunu veri sızıntısı nedeniyle çıkarıldı. SMOTENC: kategorik sütunlar one-hot öncesi ham hâlde, sayısal sütunlar aynı MinMaxScaler ile; standart SMOTE'un sentetik satırlarının %62.3'inde 0/1 dışı kategorik değer var, SMOTENC'te hiç yok.
