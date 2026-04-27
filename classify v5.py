"""
=============================================================================
CLASSIFICATION v5 FINAL — Multilingual Sentence Transformers + KNN
Includes: all 71 manual corrections + 3 new categories discovered from review
New categories added:
  - PromoSport / Paris Sportifs         (رهان رياضي بالاعلامية)
  - Services d'Intermédiation Sportive  (وكيل لاعبين)
  - Traitement et Analyse de Données Sportives (معالجة وتحليل المعطيات الرياضية)
  - Autre (Sport)                       (genuinely unclassifiable sport records)

Run: python "Classify v5 final.py"
Requires: pip install sentence-transformers scikit-learn openpyxl pandas
=============================================================================
"""

import pandas as pd
import numpy as np
import re
from datetime import datetime
from sklearn.neighbors import KNeighborsClassifier
from sklearn.model_selection import StratifiedKFold, cross_val_score
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

MERGED_FILE          = "merged_sport_dataset.xlsx"
OUTPUT_EXCEL         = "classified_final.xlsx"
OUTPUT_LOG           = "classification_log_final.txt"
CONFIDENCE_THRESHOLD = 0.55
KNN_K                = 7
MODEL_NAME           = "paraphrase-multilingual-MiniLM-L12-v2"

# ─── MANUAL CORRECTIONS (from Flagged_Review review) ─────────────────────────
MANUAL_CORRECTIONS = {
    "0614433K": "Espace Loisirs / Bien-être",
    "0645014P_1": "Fabrication / Production Sportive",
    "0519755R": "Fabrication / Production Sportive",
    "0645014P": "Fabrication / Production Sportive",
    "0886955S": "Conseil / Coaching Sportif",
    "1027254W": "Centre de Formation / Académie",
    "01043053": "Fabrication / Production Sportive",
    "1106995V": "Centre de Formation / Académie",
    "1150050C": "Centre de Formation / Académie",
    "1225365G": "Commerce Sportif",
    "1325244E": "Services d'Intermédiation Sportive",
    "1487303W": "Espace Loisirs / Bien-être",
    "1319655H": "Construction / Infrastructure Sportive",
    "1676300W": "Services d'Intermédiation Sportive",
    "1655282X": "Commerce Sportif",
    "0754465X": "Fabrication / Production Sportive",
    "1118026Q": "Construction / Infrastructure Sportive",
    "1503697A": "Association Sportive",
    "01048406": "Espace Loisirs / Bien-être",
    "1738471J": "Centre de Formation / Académie",
    "0312201R": "Fabrication / Production Sportive",
    "0960962L": "Construction / Infrastructure Sportive",
    "0749279N": "Espace Loisirs / Bien-être",
    "1427749R": "Association Sportive",
    "1549521Y": "PromoSport / Paris Sportifs",
    "1584045Q": "Événementiel / Promotion Sportive",
    "1562921R": "Fabrication / Production Sportive",
    "1622363S": "Services d'Intermédiation Sportive",
    "1621894M": "Espace Loisirs / Bien-être",
    "1671001Q": "Centre de Formation / Académie",
    "1638535B": "Traitement et Analyse de Données Sportives",
    "1629255V": "Centre de Formation / Académie",
    "1616259F": "Traitement et Analyse de Données Sportives",
    "1634127W": "Fabrication / Production Sportive",
    "1651229Z": "PromoSport / Paris Sportifs",
    "1610917R": "Non Sportif",
    "1669303G": "Association Sportive",
    "1687443W": "PromoSport / Paris Sportifs",
    "1708802R": "Espace Loisirs / Bien-être",
    "1721687N": "Fabrication / Production Sportive",
    "1731117M": "Espace Loisirs / Bien-être",
    "1752631R": "Construction / Infrastructure Sportive",
    "1769964X": "Espace Loisirs / Bien-être",
    "1730991V": "Fabrication / Production Sportive",
    "1760185M": "Traitement et Analyse de Données Sportives",
    "1756430B": "Autre (Sport)",
    "1481560L": "Autre (Sport)",
    "1766646X": "Autre (Sport)",
    "1828441D": "Centre de Formation / Académie",
    "1917908Q": "Centre de Formation / Académie",
    "1851222E": "Commerce Sportif",
    "1872171B": "Fabrication / Production Sportive",
    "1913060Y": "Événementiel / Promotion Sportive",
    "1907102C": "Centre de Formation / Académie",
    "1909536K": "Non Sportif",
    "1925418Y": "Événementiel / Promotion Sportive",
    "1921056Z": "Événementiel / Promotion Sportive",
    "0962099E": "Espace Loisirs / Bien-être",
    "0855492L": "Centre de Formation / Académie",
    "0896156Y": "Espace Loisirs / Bien-être",
    "0453235K": "Non Sportif",
    "1145742R": "Espace Loisirs / Bien-être",
    "0116238K": "Espace Loisirs / Bien-être",
    "1427213M": "Construction / Infrastructure Sportive",
    "0046130H": "Espace Loisirs / Bien-être",
    "1024747A": "Centre de Formation / Académie",
    "0907422J": "Centre de Formation / Académie",
    "1847778J": "Traitement et Analyse de Données Sportives",
    "1925389L": "Non Sportif",
    "1135399R": "Construction / Infrastructure Sportive",
    "1950689Q": "Espace Loisirs / Bien-être",
}

RUN_DATE = datetime.now().strftime("%Y-%m-%d %H:%M")
print("=" * 65)
print("  CLASSIFICATION v5 FINAL")
print(f"  {RUN_DATE}")
print("=" * 65)

TAXONOMY = {
    "Cité Olympique / Infrastructure Nationale": {
        "priority": 1,
        "ar_keywords": ["الحي الوطني الرياضي","المدينة الرياضية","المركب الرياضي الوطني","المركب الأولمبي"],
        "fr_keywords": ["cite olympique","complexe sportif national"],
    },
    "Fabrication / Production Sportive": {
        "priority": 2,
        "ar_keywords": [
            "صنع جميع أنواع الأحذية","صناعة الملابس الرياضية","صنع الملابس الرياضية",
            "صناعة وبيع الملابس الرياضية","صناعة الأحذية الرياضية",
            "صناعة الأحذية الرياضية وما شابهها","صناعة وتوزيع جميع الملابس",
            "صناعة ادوات الرياضة","صناعة ادوات الرياضة والترفيه",
            "كل ما يتعلق برياضة النعوص","انتاج وبيع جميع اللوازم الرياضية",
            "انتاج الملابس","انتاج-تسويق الملابس",
            "بيع وشراء وصناعة الأدوات الرياضية","ملابس جاهزة بالتفصيل",
            "صناعة لوازم رياضية","صناعة آلات الرياضة","صناعة آلالات الرياضة",
            "صنع تجهيزات الالعاب الرياضية","صنع تجهيزات الالعاب والرياضة",
            "صنع أدوات الرياضة","صناعة المراكب الشراعية",
            "صنع جميع أنواع الألواح الشراعية","صناعة الجوارب والملابس الرياضية",
            "صناعة مكونات الكترونية و رياضية",
        ],
        "fr_keywords": [
            "confection des articles de golf","confection sportive",
            "fabrication articles de sport","fabrication article de sport",
            "production vetements sport","confection vetements sport","confection articles",
        ],
    },
    "Construction / Infrastructure Sportive": {
        "priority": 3,
        "ar_keywords": [
            "بناء الملاعب الرياضية","انجاز ملاعب","انجاز ملعب","بناء ملاعب",
            "إنشاء الملاعب","تهيئة الملاعب","انجاز ملاعب التنس","بناء وتجهيز الملاعب",
            "تركيب الملاعب","تجهيز وتهيئة المسابح","تجهيز المسابح",
            "إنجاز وتجهيز المسابح","صيانة وتسيير المنشآت الرياضية",
            "صيانة المنشآت الرياضية","تهيئة و تعشيب الملاعب الرياضية",
            "تهيئة وتعشيب الملاعب","تغليف و تعشيب الفضاءات الرياضية",
            "صيانة وصلاح المعدات الرياضية","استغلال وتصرف منشآت رياضية",
            "التصرف في الفضاءات والمعدات الرياضية لتنشيط الشباب",
            "مقاولات أشغال بناء","التجهيز الاصلاح الصيانة والحفاظ علي العشب",
        ],
        "fr_keywords": [
            "construction terrains","amenagement terrains sportifs",
            "construction stades","construction piscines","entretien et installation de gazon",
        ],
    },
    "Salle de Sport / Centre Sportif": {
        "priority": 4,
        "ar_keywords": [
            "قاعة رياضة","قاعة رياضية","قاعة خاصة للرياضة","استغلال قاعة",
            "قاعة وتدريب","قاعة  رياضة","( قاعة رياضة )","(قاعة رياضة)",
            "مركز رياضي","مركز تدريب رياضي","مركز تكوين رياضي",
            "قاعة رياضة وتدريب","قاعة رياضة خاصة",
        ],
        "fr_keywords": [
            "salle de sport","salle/centre sport","salle sport","centre sport",
            "centre sportif","salle d'entrainement","salle entrainement",
            "salle/centre sport ou entrainement","salle sport et/ou entrai",
        ],
    },
    "Commerce Sportif": {
        "priority": 5,
        "ar_keywords": [
            "التصرف في القاعات الرياضية وإدارتها","إدارة القاعات الرياضية",
            "بيع الملابس الرياضية","بيع ملابس رياضية","بيع لوازم الرياضة",
            "بيع اللوازم الرياضية","بيع لوازم رياضية","بيع المعدات الرياضية",
            "بيع معدات الرياضة","بيع معدات رياضية","بيع مستلزمات الرياضة",
            "بيع جميع اللوازم الرياضية","بيع تجهيزات المسابح بالجملة",
            "بيع تجهيزات رياضية","تجارة اللعب ومستلزمات الرياضة",
            "تجارة الاحذية والملابس الرياضية","تجارة الملابس الرياضية",
            "تجارة المعدات الرياضية","شراء وبيع لوازم الرياضة",
            "تجارة الملابس الجاهزة","بيع الملابس الجاهزة","تجارة الاحذية",
            "بيع الدراجات","تجارة الدراجات","بيع الملابس الرياضية بالتفصيل",
            "تجارة بالجملة","تجارة وتوزيع المواد الرياضية",
            "تجارة المواد الموجهة للقطاع الرياضي",
            "بيع لوازم الرياضة والملابس الجاهزة","تجهيزات رياضية",
            "تجارة التجهيزات الرياضية",
            "تجارة وبيع الأحذية وكل مستلزمات الجلد والرياضة",
            "التوريد والتصدير","تجارة الملابس والادوات الرياضية","لوازم الرياضة",
        ],
        "fr_keywords": [
            "vente articles de sport","vte art de sport","commerce articles de sport",
            "vente equipements sportifs","vente vetements sport",
            "articles de sport et camping","vente materiel sportif",
            "commerce en gros artiles des sport","commerce en gros articles des sport",
        ],
    },
    "Association Sportive": {
        "priority": 6,
        "ar_keywords": [
            "جمعية رياضية","الجمعية الرياضية","جمعية للرياضة",
            "جمعية رياضة","أنشطة رياضية أخرى","نشاط رياضي",
        ],
        "fr_keywords": ["association sportive","association de sport","autres activites sportives"],
    },
    "Événementiel / Promotion Sportive": {
        "priority": 7,
        "ar_keywords": [
            "تنظيم التظاهرات الرياضية","اشهار واستشهار التظاهرات الرياضية",
            "اشهار و استشهار التظاهرات الرياضية","تنشيط رياضي","تنظيم رياضي",
            "التظاهرات الرياضية","تعهد حفلات وتوجيه الرياضيين",
            "تنظيم مسابقات الرهان الرياضي","تنظيم انشطة رياضية",
            "تنظيم الملتقيات السياحية والثقافية","الترويج الرياضي","تسويق رياضي",
        ],
        "fr_keywords": [
            "organisation manifestations sportives","evenementiel sportif",
            "animation sportive","promotion sportive","marketing sportif",
            "organisation d'evenements sportifs","organisation des evenements touristiques",
        ],
    },
    "Conseil / Coaching Sportif": {
        "priority": 8,
        "ar_keywords": [
            "مستشار رياضي","تدريب رياضي","تأهيل رياضي","مدرب رياضي",
            "إرشاد رياضي","خدمات رياضية","استشارات رياضية",
            "تأطير رياضي وثقافي","تأطير رياضي","التدريب الرياضي",
        ],
        "fr_keywords": [
            "entraineur sportif","coach sportif","conseil sportif",
            "consulting sportif","coaching sportif",
        ],
    },
    "Centre de Formation / Académie": {
        "priority": 9,
        "ar_keywords": [
            "مركز تكوين","تكوين رياضي","أكاديمية","أكاديمية رياضية","مدرسة رياضية",
            "مركز تربصات","بعث واستغلال مراكز تربصات",
            "استغلال مراكز تربصات وتكوين الرياضيين",
            "رصد وتكوين المواهب","تنمية رياضة النخبة وتأطير الأبطال",
            "أكادمية رياضة كرة قدم",
        ],
        "fr_keywords": [
            "centre de formation","academie sportive","ecole de sport",
            "formation sportive","enseignement de disciplines sportives",
        ],
    },
    "Espace Loisirs / Bien-être": {
        "priority": 10,
        "ar_keywords": [
            "فضاء ترفيهي","تنشيط سياحي وقاعة رياضة","ترفيه ورياضة","مغامرات",
            "فضاء ترفيهي ورياضي","سياحة رياضية","الرياضة والترفيه",
            "التنشيط الرياضي بالشواطئ","التنشيط بالشواطئ","رياضة وترفيه",
            "رفاه","صحة ورياضة","يوغا","تأمل","فضاء رياضي وترفيهي",
            "فضاء رياضي للشباب","استغلال منتزه رياضي وترفيهي",
            "ادارة فضاء رياضي وترفيهي","قاعدة ترفيهية مائية","الرياضة المائية",
            "متنزه رياضي وترفيهي","ترفيهية رياضية سياحية","تنشيط سياحي",
        ],
        "fr_keywords": [
            "espace loisirs","tourisme sportif","loisirs sportifs","animation plage",
            "bien-etre","bien être","yoga","meditation","wellness",
            "espace de loisirs et de sports","esp. loisir","base nautique",
            "activite de divertissement service sport","centre de loisirs",
        ],
    },
    "PromoSport / Paris Sportifs": {
        "priority": 11,
        "ar_keywords": [
            "رهان رياضي بالاعلامية","رهان رياضي",
            "مسابقات الحظ والرهان الرياضي",
            "العاب مسابقات الحظ والرهانات الرياضية",
        ],
        "fr_keywords": ["paris sportifs","pari sportif","pronostics sportifs","betting sportif"],
    },
    "Services d'Intermédiation Sportive": {
        "priority": 12,
        "ar_keywords": [
            "وكيل لاعبين","وكيل لاعبين وساطة",
            "وكيل لاعبين و الوساطة والتسويق الرياضي",
            "وساطة للرياضة والرياضيين",
        ],
        "fr_keywords": ["agent sportif","intermediaire sportif","representation sportive"],
    },
    "Traitement et Analyse de Données Sportives": {
        "priority": 13,
        "ar_keywords": [
            "معالجة وتحليل المعطيات الرياضية",
            "تحليل البيانات الرياضية","تقنية المعلومات الرياضية",
        ],
        "fr_keywords": [
            "traitement donnees sportives","analyse donnees sportives",
            "data sport","sport analytics",
        ],
    },
    "E-sport / Jeux Électroniques": {
        "priority": 14,
        "ar_keywords": ["رياضة إلكترونية","الرياضات الإلكترونية","ألعاب إلكترونية رياضية"],
        "fr_keywords": ["esport","e-sport","jeux electroniques sportifs","sport electronique"],
    },
    "Discipline Sportive Spécifique": {
        "priority": 15,
        "ar_keywords": [
            "الفروسية","كرة القدم","كرة الطاولة","كرة الطائرة","السباحة","المسابح",
            "الجودو","الكاراتيه","الملاكمة","التنس","الغولف","الرماية","الجمباز",
            "الدراجات","شطرنج","كرة اليد","الأثقال","رفع الأثقال","فنون قتالية",
            "الكيك بوكسينغ","المصارعة","ألعاب القوى","كرة السلة","نادي رياضة",
        ],
        "fr_keywords": [
            "equitation","natation","tennis","football","judo","karate",
            "boxe","golf","cyclisme","escrime","basket","volleyball",
        ],
    },
}

EXCLUSION_AR = ["مقهي","مقهى","بيتزاريا","مطعم","صيدلية","بنك","نقابة","تنظيف بالشائح","ورشة ميكانيك"]
EXCLUSION_FR = ["cafe","restaurant","pharmacie","banque","coiffure"]

# ─── LOAD ─────────────────────────────────────────────────────────────────────
print("\n[1/6] Loading dataset...")
df = pd.read_excel(MERGED_FILE, sheet_name="Merged Dataset", dtype=str).fillna("")
print(f"      → {len(df)} records")

ar_fields = [f for f in ["DETAIL_ACTIVITE_ARABE","objetActivitePrincipaleAr","OBJECT_ASSOCIATION"] if f in df.columns]
fr_fields = [f for f in ["DETAIL_ACTIVITE_FR","objetActivitePrincipaleFr","DENOMINATION"] if f in df.columns]
df["_ar"]   = df[ar_fields].apply(lambda r: " ".join(str(v) for v in r if str(v).strip()), axis=1)
df["_fr"]   = df[fr_fields].apply(lambda r: " ".join(str(v) for v in r if str(v).strip()), axis=1)
df["_text"] = df["_ar"] + " " + df["_fr"]
df["CATEGORIE"] = ""; df["METHODE"] = ""; df["CONFIANCE"] = 0.0; df["FLAG_REVISION"] = ""

# ─── LAYER 0 ──────────────────────────────────────────────────────────────────
print("\n[2/6] Layer 0 — Exclusion...")
excl = pd.Series(False, index=df.index)
for kw in EXCLUSION_AR: excl |= df["_ar"].str.contains(re.escape(kw), na=False)
for kw in EXCLUSION_FR: excl |= df["_fr"].str.lower().str.contains(re.escape(kw.lower()), na=False)
df.loc[excl, ["CATEGORIE","METHODE","CONFIANCE"]] = ["Non Sportif","EXCLUSION",1.0]
print(f"      → Excluded: {excl.sum()}")

# ─── LAYER 1 ──────────────────────────────────────────────────────────────────
print("\n[3/6] Layer 1 — Keywords...")
for cat, cfg in sorted(TAXONOMY.items(), key=lambda x: x[1]["priority"]):
    remaining = df["CATEGORIE"] == ""
    mask = pd.Series(False, index=df.index)
    for kw in cfg.get("ar_keywords",[]): mask |= df["_ar"].str.contains(re.escape(kw), case=False, na=False)
    for kw in cfg.get("fr_keywords",[]): mask |= df["_fr"].str.lower().str.contains(re.escape(kw.lower()), na=False)
    apply_mask = mask & remaining
    df.loc[apply_mask, "CATEGORIE"] = cat
    df.loc[apply_mask, "METHODE"]   = "KEYWORD"
    df.loc[apply_mask, "CONFIANCE"] = 1.0
    if apply_mask.sum() > 0:
        print(f"      P{cfg['priority']:02d}  {cat:<52} {apply_mask.sum():>5}")

labeled_n   = (df["METHODE"] == "KEYWORD").sum()
unlabeled_n = (df["CATEGORIE"] == "").sum()
print(f"\n      → Labeled: {labeled_n}  |  Unlabeled: {unlabeled_n}")

# ─── LAYER 2 ──────────────────────────────────────────────────────────────────
print(f"\n[4/6] Layer 2 — NLP (Sentence Transformers + KNN)...")
NLP_USED = False; CV_F1 = CV_STD = None; knn_ok = knn_low = 0

try:
    from sentence_transformers import SentenceTransformer
    model = SentenceTransformer(MODEL_NAME)
    print(f"      ✓ Model loaded — encoding all {len(df)} records...")

    embeddings = model.encode(df["_text"].tolist(), batch_size=128,
                               show_progress_bar=True, convert_to_numpy=True)

    labeled_mask = df["METHODE"] == "KEYWORD"
    X_train = embeddings[labeled_mask.values]
    y_train = df.loc[labeled_mask, "CATEGORIE"].values

    from sklearn.preprocessing import LabelEncoder
    le  = LabelEncoder()
    y_e = le.fit_transform(y_train)
    knn_cv = KNeighborsClassifier(n_neighbors=KNN_K, metric="cosine", weights="distance")
    skf    = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)
    scores = cross_val_score(knn_cv, X_train, y_e, cv=skf, scoring="f1_weighted")
    CV_F1  = float(scores.mean()); CV_STD = float(scores.std())
    print(f"      ✓ CV F1 (weighted): {CV_F1:.3f} ± {CV_STD:.3f}")

    knn = KNeighborsClassifier(n_neighbors=KNN_K, metric="cosine", weights="distance")
    knn.fit(X_train, y_train)

    unlabeled_mask = df["CATEGORIE"] == ""
    if unlabeled_mask.sum() > 0:
        X_pred = embeddings[unlabeled_mask.values]
        preds  = knn.predict(X_pred)
        _, n_idx = knn.kneighbors(X_pred)
        neighbor_labels = np.array([y_train[i] for i in n_idx])
        for i, idx in enumerate(df[unlabeled_mask].index):
            conf = float(np.sum(neighbor_labels[i] == preds[i]) / KNN_K)
            df.at[idx, "CATEGORIE"] = preds[i]; df.at[idx, "CONFIANCE"] = round(conf, 3)
            if conf >= CONFIDENCE_THRESHOLD: df.at[idx,"METHODE"] = "KNN"; knn_ok += 1
            else: df.at[idx,"METHODE"] = "KNN_LOW"; df.at[idx,"FLAG_REVISION"] = "⚠️ À RÉVISER"; knn_low += 1
    print(f"      → KNN auto: {knn_ok}  |  KNN flagged: {knn_low}")
    NLP_USED = True

except ImportError:
    print("      ⚠️  pip install sentence-transformers — using TF-IDF fallback")
    from sklearn.feature_extraction.text import TfidfVectorizer
    from sklearn.metrics.pairwise import cosine_similarity
    labeled_mask = df["METHODE"] == "KEYWORD"
    cat_texts = {c: " ".join(df.loc[labeled_mask & (df["CATEGORIE"]==c), "_text"].tolist())
                 for c in df.loc[labeled_mask,"CATEGORIE"].unique()}
    corpus = list(df["_text"].values) + list(cat_texts.values())
    vec = TfidfVectorizer(analyzer="char_wb", ngram_range=(2,4), max_features=12000, sublinear_tf=True)
    X   = vec.fit_transform(corpus); n = len(df)
    sim = cosine_similarity(X[:n], X[n:]); cat_list = list(cat_texts.keys())
    for idx in df[df["CATEGORIE"]==""].index:
        i = df.index.get_loc(idx); best = int(sim[i].argmax()); conf = float(sim[i].max())
        df.at[idx,"CATEGORIE"] = cat_list[best]; df.at[idx,"CONFIANCE"] = round(conf,3)
        if conf >= 0.25: df.at[idx,"METHODE"] = "TFIDF_COSINE"; knn_ok += 1
        else: df.at[idx,"METHODE"] = "TFIDF_LOW"; df.at[idx,"FLAG_REVISION"] = "⚠️ À RÉVISER"; knn_low += 1

# ─── LAYER 3 ──────────────────────────────────────────────────────────────────
print(f"\n[5/6] Layer 3 — Manual corrections ({len(MANUAL_CORRECTIONS)})...")
df["IDENTIFIANT_UNIQUE"] = df["IDENTIFIANT_UNIQUE"].astype(str).str.strip()
applied = 0
for id_val, cat in MANUAL_CORRECTIONS.items():
    mask = df["IDENTIFIANT_UNIQUE"] == str(id_val).strip()
    if mask.any():
        df.loc[mask, ["CATEGORIE","METHODE","CONFIANCE","FLAG_REVISION"]] = [cat,"MANUAL",1.0,""]
        applied += 1
print(f"      → Applied: {applied} / {len(MANUAL_CORRECTIONS)}")

# ─── SUMMARY ──────────────────────────────────────────────────────────────────
print(f"\n[6/6] Final results...")
dist    = df["CATEGORIE"].value_counts()
method  = df["METHODE"].value_counts()
total   = len(df)
flagged = (df["FLAG_REVISION"] != "").sum()

print(f"\n      {'CATEGORY':<54} {'N':>5}  {'%':>5}")
for cat, cnt in dist.items():
    print(f"      {cat:<54} {cnt:>5}  {cnt/total*100:>4.1f}%")
print(f"\n      METHOD: {dict(method)}")
print(f"      Flagged: {flagged}")
if CV_F1: print(f"      NLP CV F1: {CV_F1:.3f} ± {CV_STD:.3f}")

# ─── EXPORT ───────────────────────────────────────────────────────────────────
print(f"\n💾 Exporting {OUTPUT_EXCEL}...")
priority_cols = ["IDENTIFIANT_UNIQUE","DENOMINATION","CATEGORIE","METHODE",
                 "CONFIANCE","FLAG_REVISION","DETAIL_ACTIVITE_ARABE",
                 "DETAIL_ACTIVITE_FR","gouvernorat","bureau_fr","RNE_MATCH"]
other_cols = [c for c in df.columns if c not in priority_cols and not c.startswith("_")]
export_df  = df[[c for c in priority_cols if c in df.columns] + other_cols]
export_df.to_excel(OUTPUT_EXCEL, index=False, sheet_name="Classified")

CAT_COLORS = {
    "Cité Olympique / Infrastructure Nationale":      "FFD700",
    "Salle de Sport / Centre Sportif":                "DDEBF7",
    "Commerce Sportif":                               "FCE4D6",
    "Association Sportive":                           "E2EFDA",
    "Événementiel / Promotion Sportive":              "FFF2CC",
    "Construction / Infrastructure Sportive":         "EDEDED",
    "Centre de Formation / Académie":                 "D9E1F2",
    "Conseil / Coaching Sportif":                     "EAD1DC",
    "Espace Loisirs / Bien-être":                     "F2DCDB",
    "PromoSport / Paris Sportifs":                    "FFE0B2",
    "Services d'Intermédiation Sportive":             "E1BEE7",
    "Traitement et Analyse de Données Sportives":     "B2EBF2",
    "E-sport / Jeux Électroniques":                   "D9EAD3",
    "Discipline Sportive Spécifique":                 "C6EFCE",
    "Fabrication / Production Sportive":              "FFE699",
    "Non Sportif":                                    "F4CCCC",
    "Autre (Sport)":                                  "D9D9D9",
}

wb  = load_workbook(OUTPUT_EXCEL); ws = wb.active
hdrs    = [c.value for c in ws[1]]
cat_idx = hdrs.index("CATEGORIE")+1     if "CATEGORIE"     in hdrs else None
flg_idx = hdrs.index("FLAG_REVISION")+1 if "FLAG_REVISION" in hdrs else None
met_idx = hdrs.index("METHODE")+1       if "METHODE"       in hdrs else None
METHOD_BADGE = {"KNN":"C9DAF8","KNN_LOW":"FCE4D6","MANUAL":"D5E8D4","TFIDF_COSINE":"D9EAD3","TFIDF_LOW":"FCE4D6"}

for cell in ws[1]:
    cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    cell.fill = PatternFill("solid", start_color="1F4E79")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 28

for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    cat_val = row[cat_idx-1].value if cat_idx else ""
    met_val = row[met_idx-1].value if met_idx else ""
    for cell in row:
        cell.font = Font(name="Arial",size=9); cell.alignment = Alignment(vertical="center")
    if cat_idx: row[cat_idx-1].fill = PatternFill("solid", start_color=CAT_COLORS.get(str(cat_val),"FFFFFF"))
    if met_idx and met_val in METHOD_BADGE: row[met_idx-1].fill = PatternFill("solid", start_color=METHOD_BADGE[met_val])
    if flg_idx and "RÉVISER" in str(row[flg_idx-1].value): row[flg_idx-1].fill = PatternFill("solid", start_color="FCE4D6")

for col in ws.columns:
    w = max((len(str(c.value)) if c.value else 0) for c in col)
    ws.column_dimensions[get_column_letter(col[0].column)].width = min(w+3,45)
ws.freeze_panes = "A2"

# Flagged sheet
flagged_df = df[df["FLAG_REVISION"]!=""][["IDENTIFIANT_UNIQUE","DENOMINATION","DETAIL_ACTIVITE_ARABE","DETAIL_ACTIVITE_FR","CATEGORIE","CONFIANCE"]].copy()
flagged_df["CORRECTION"] = ""
ws_flag = wb.create_sheet("Flagged_Review")
ws_flag.append(list(flagged_df.columns))
for _,r in flagged_df.iterrows(): ws_flag.append([str(v) if pd.notna(v) else "" for v in r])
for cell in ws_flag[1]:
    cell.font = Font(name="Arial",bold=True,color="FFFFFF",size=10)
    cell.fill = PatternFill("solid",start_color="C00000")
    cell.alignment = Alignment(horizontal="center",vertical="center")
corr_col = list(flagged_df.columns).index("CORRECTION")+1
for row in ws_flag.iter_rows(min_row=2, max_row=ws_flag.max_row):
    for cell in row: cell.font=Font(name="Arial",size=9); cell.alignment=Alignment(vertical="center")
    row[corr_col-1].fill = PatternFill("solid",start_color="FFF2CC")
for col in ws_flag.columns:
    w = max((len(str(c.value)) if c.value else 0) for c in col)
    ws_flag.column_dimensions[get_column_letter(col[0].column)].width = min(w+3,50)
ws_flag.freeze_panes = "A2"

# Summary
ws2 = wb.create_sheet("Summary")
srows = [
    ("Classification FINAL",None,True),("Run date",RUN_DATE,False),
    ("Total records",total,False),("NLP model",MODEL_NAME if NLP_USED else "TF-IDF fallback",False),
    ("CV F1 (weighted)",f"{CV_F1:.3f} ± {CV_STD:.3f}" if CV_F1 else "N/A",False),
    ("Manual corrections",applied,False),("Still flagged",int(flagged),False),
    ("","",False),("── CATEGORIES ──",None,True),
] + [(c,int(n),False) for c,n in dist.items()] + [
    ("","",False),("── METHODS ──",None,True),
] + [(m,int(n),False) for m,n in method.items()]
for i,(a,b,bold) in enumerate(srows,1):
    ws2[f"A{i}"]=a; ws2[f"B{i}"]=b
    ws2[f"A{i}"].font=Font(name="Arial",bold=bold,size=10)
    ws2[f"B{i}"].font=Font(name="Arial",size=10)
ws2.column_dimensions["A"].width=56; ws2.column_dimensions["B"].width=20
wb.save(OUTPUT_EXCEL)

# ─── LOG ──────────────────────────────────────────────────────────────────────
log = [
    "="*70,"  CLASSIFICATION LOG — FINAL","",
    f"  Run: {RUN_DATE}  |  Records: {total}","="*70,"",
    "TAXONOMY: 16 categories (data-driven from DETAIL_ACTIVITE_ARABE)",
    "3 new categories discovered during manual review of flagged records:",
    "  - PromoSport / Paris Sportifs",
    "  - Services d'Intermédiation Sportive",
    "  - Traitement et Analyse de Données Sportives","",
    "PIPELINE",
    f"  Layer 0  Exclusion   : {int((df['METHODE']=='EXCLUSION').sum())}",
    f"  Layer 1  Keywords    : {int((df['METHODE']=='KEYWORD').sum())}",
    f"  Layer 2  NLP KNN     : {knn_ok} auto + {knn_low} low-conf",
    f"  Layer 3  Manual      : {applied}",
    f"  Flagged remaining    : {flagged}","",
    f"NLP: {MODEL_NAME}",
    f"CV F1 (5-fold weighted): {CV_F1:.3f} ± {CV_STD:.3f}" if CV_F1 else "CV F1: N/A","",
    "FINAL DISTRIBUTION",
] + [f"  {c:<54} {int(n):>5}  ({n/total*100:.1f}%)" for c,n in dist.items()]

with open(OUTPUT_LOG,"w",encoding="utf-8") as f: f.write("\n".join(log))
print(f"      → Log: {OUTPUT_LOG}")
print(f"\n✅ CLASSIFICATION COMPLETE — {OUTPUT_EXCEL}")
print(f"\n   NEXT: gouvernorat join from entreprises_sport.xlsx")