================================================================================
DO AN MON HOC: NHAP MON HOC MAY VA KHAI PHA DU LIEU (IT3190) - SOICT, HUST
De tai: He thong Phan tich Cam xuc Phan hoi Sinh vien Tieng Viet (UIT-VSFC)
================================================================================

1. GIOI THIEU
   - Bai toan: Phan loai cam xuc cau phan hoi sinh vien thanh 3 lop
     {0: Negative (Tieu cuc), 1: Neutral (Trung tinh), 2: Positive (Tich cuc)}
     ket hop khai pha luat ket hop FP-Growth, truc quan hoa cum K-Means/t-SNE
     va giai thich tu khoa LIME.
   - Bo du lieu: UIT-VSFC (16,175 cau: Train 11,426 | Validation 1,583 | Test 3,166).

2. MOI TRUONG VA CAC GOI PHAN MEM SU DUNG
   - Ngon ngu: Python 3.11+
   - Thu vien chinh (xem chi tiet trong requirements.txt):
     * scikit-learn >= 1.4.0  (TF-IDF, TruncatedSVD, KMeans, t-SNE, SelectKBest,
                               MultinomialNB, LogisticRegression, LinearSVC,
                               CalibratedClassifierCV, DecisionTree, RandomForest,
                               MLPClassifier)
     * xgboost >= 2.0.3       (XGBClassifier)
     * mlxtend >= 0.23.0      (TransactionEncoder, fpgrowth, association_rules)
     * imbalanced-learn >= 0.12.0 (SMOTE, RandomOverSampler)
     * gensim >= 4.3.2        (Word2Vec cho thu nghiem doi chung)
     * pyvi >= 0.1.1          (Tach tu ghep tieng Viet ViTokenizer)
     * lime >= 0.2.0.1        (LimeTextExplainer giai thich du doan)
     * datasets >= 2.19.0     (Tai bo du lieu UIT-VSFC tu HuggingFace)
     * pandas, numpy, scipy, pyarrow, joblib, matplotlib, seaborn
     * streamlit >= 1.35.0    (Giao dien Web Demo 3 Tab)
     * python-docx, python-pptx (Ket xuat bao cao Word/PDF va Slide PPTX)

3. HUONG DAN CAI DAT MOI TRUONG
   Mo PowerShell / Terminal tai thu muc goc du an va chay:
     python -m venv .venv
     .\.venv\Scripts\activate
     pip install -r requirements.txt

4. HUONG DAN CHAY CHUONG TRINH
   Buoc 1 - Tai va tien xu ly du lieu UIT-VSFC (luu tai data/processed/):
     python -m src.data_loader

   Buoc 2 - Chay lan luot 5 Notebooks thuc nghiem (trong thu muc notebooks/):
     01_eda_va_tien_xu_ly_tv2.ipynb         (TV2: EDA & Thu-sai Tien xu ly)
     02_khai_pha_du_lieu_tv3.ipynb          (TV3: FP-Growth mlxtend & K-Means/t-SNE)
     03_mo_hinh_xac_suat_tuyen_tinh_tv4.ipynb (TV4: BoW/TF-IDF, NB, LR, LinearSVM)
     04_mo_hinh_cay_va_ensemble_tv5.ipynb   (TV5: DecisionTree, RF, XGBoost)
     05_mang_noron_mlp_va_tong_hop_tv1.ipynb (TV1: sklearn MLP, Tong sap 6 mo hinh, LIME, Loi)
     (Co the chay bang lenh:
      jupyter nbconvert --to notebook --execute --inplace notebooks/<ten_file>.ipynb)

   Buoc 3 - Chay du doan nhanh qua dong lenh (CLI):
     python -m src.predict --model all "Thay giang rat nhiet tinh nhung phong may hoi nong colonsad"
     python -m src.predict --model XGBoost "Mon hoc rat bo ich colonsmile"

   Buoc 4 - Khoi chay Giao dien Web Demo (Streamlit):
     streamlit run app/streamlit_app.py

   Buoc 5 - Kiem tra nhanh he thong (Smoke Test):
     pytest tests/test_smoke.py -v

   Buoc 6 - Xuat lai Bao cao (.docx, .pdf, .md) va Slide (.pptx):
     python scripts/build_deliverables_l0.py

5. CAU TRUC THU MUC CHINH
   - app/streamlit_app.py   : Giao dien Web Demo 3 Tab
   - data/external/         : Tu dien emoticon, teencode, stopwords giu phu dinh
   - data/raw/ & processed/ : Du lieu goc va du lieu da lam sach 2 nhanh
   - models/                : Goi 6 mo hinh da huan luyen (models_bundle.joblib)
   - notebooks/             : 5 Notebooks thuc nghiem tung buoc (TV1 - TV5)
   - reports/               : Bao cao .docx/.pdf, Slide .pptx, cac file JSON & bieu do
   - results/               : Ket qua cham diem JSON cua 6 mo hinh (val/test)
   - scripts/               : Script ket xuat bao cao va slide tu dong
   - src/                   : 6 module ma nguon chinh (config, data_loader, preprocess,
                              mining, evaluate, predict)
   - tests/test_smoke.py    : Kiem tra tinh dung dan nhanh toan du an
================================================================================
