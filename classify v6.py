"""
=============================================================================
CLASSIFICATION v6 — FINAL
Changes from v5:
  - All 96 manual corrections from Flagged_Review hardcoded
  - 4 new categories added:
      PromoSport / Paris Sportifs
      Services d'Intermédiation Sportive
      Analyse de Données Sportives
      Autre / Non Classifié
  - New keywords extracted from manual review patterns
  - Sentence Transformer + KNN (same NLP backbone as v5)
=============================================================================
"""

import pandas as pd
import numpy as np
import re
from datetime import datetime
from sklearn.neighbors import KNeighborsClassifier
from sklearn.metrics import classification_report
from sklearn.model_selection import StratifiedKFold, cross_val_score
from sklearn.preprocessing import LabelEncoder
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ─── CONFIG ───────────────────────────────────────────────────────────────────
MERGED_FILE          = "merged_sport_dataset.xlsx"
OUTPUT_EXCEL         = "classified_final.xlsx"
OUTPUT_LOG           = "classification_log_final.txt"
CONFIDENCE_THRESHOLD = 0.55
KNN_K                = 7
MODEL_NAME           = "paraphrase-multilingual-MiniLM-L12-v2"
# ──────────────────────────────────────────────────────────────────────────────

# ─── MANUAL CORRECTIONS (from Flagged_Review sheet review) ───────────────────
MANUAL_CORRECTIONS = {
    '0544517Y': 'Commerce Sportif',
    '0614433K': 'Espace Loisirs / Bien-être',
    '0433918W': 'Construction / Infrastructure Sportive',
    '0645014P_1': 'Fabrication / Production Sportive',
    '0510279V': 'Salle de Sport / Centre Sportif',
    '0519755R': 'Fabrication / Production Sportive',
    '0645014P': 'Fabrication / Production Sportive',
    '0886955S': 'Conseil / Coaching Sportif',
    '0956288V': 'Commerce Sportif',
    '1027254W': 'Centre de Formation / Académie',
    '01043053': 'Fabrication / Production Sportive',
    '1106995V': 'Centre de Formation / Académie',
    '1150050C': 'Centre de Formation / Académie',
    '1225365G': 'Commerce Sportif',
    '1243295M': 'Espace Loisirs / Bien-être',
    '1325244E': "Services d'Intermédiation Sportive",
    '1488121W': 'Centre de Formation / Académie',
    '1487303W': 'Espace Loisirs / Bien-être',
    '1319655H': 'Construction / Infrastructure Sportive',
    '1953528L': 'Construction / Infrastructure Sportive',
    '1676300W': "Services d'Intermédiation Sportive",
    '1655282X': 'Commerce Sportif',
    '0754465X': 'Fabrication / Production Sportive',
    '1118026Q': 'Construction / Infrastructure Sportive',
    '1503697A': 'Association Sportive',
    '01048406': 'Commerce Sportif',
    '1738471J': 'Centre de Formation / Académie',
    '0312201R': 'Fabrication / Production Sportive',
    '0960962L': 'Construction / Infrastructure Sportive',
    '0749279N': 'Espace Loisirs / Bien-être',
    '1427749R': 'Association Sportive',
    '1171244B': 'Construction / Infrastructure Sportive',
    '1536267K': 'Centre de Formation / Académie',
    '1549433Z': 'Commerce Sportif',
    '1549521Y': 'PromoSport / Paris Sportifs',
    '1584045Q': 'Événementiel / Promotion Sportive',
    '1595692C': 'Centre de Formation / Académie',
    '1562921R': 'Fabrication / Production Sportive',
    '1622363S': "Services d'Intermédiation Sportive",
    '1621894M': 'Espace Loisirs / Bien-être',
    '1671001Q': 'Centre de Formation / Académie',
    '1638535B': 'Analyse de Données Sportives',
    '1629255V': 'Centre de Formation / Académie',
    '1616259F': 'Analyse de Données Sportives',
    '1634127W': 'Fabrication / Production Sportive',
    '1651229Z': 'PromoSport / Paris Sportifs',
    '1610917R': 'Non Sportif',
    '1669303G': 'Association Sportive',
    '1687443W': 'PromoSport / Paris Sportifs',
    '1708802R': 'Espace Loisirs / Bien-être',
    '1721687N': 'Fabrication / Production Sportive',
    '1907473D': 'Espace Loisirs / Bien-être',
    '1731117M': 'Espace Loisirs / Bien-être',
    '1910281X': 'Centre de Formation / Académie',
    '1752631R': 'Construction / Infrastructure Sportive',
    '1769964X': 'Espace Loisirs / Bien-être',
    '1730991V': 'Fabrication / Production Sportive',
    '1350462H': 'Association Sportive',
    '1760185M': 'Analyse de Données Sportives',
    '1756430B': 'Autre / Non Classifié',
    '1481560L': 'Autre / Non Classifié',
    '1766646X': 'Autre / Non Classifié',
    '1828441D': 'Centre de Formation / Académie',
    '1917908Q': 'Centre de Formation / Académie',
    '1858323P': 'Conseil / Coaching Sportif',
    '1851222E': 'Commerce Sportif',
    '1890247G': 'Centre de Formation / Académie',
    '1872171B': 'Fabrication / Production Sportive',
    '1913060Y': 'Événementiel / Promotion Sportive',
    '1903163Z': 'Association Sportive',
    '1907102C': 'Centre de Formation / Académie',
    '1915123E': 'Espace Loisirs / Bien-être',
    '1909536K': 'Non Sportif',
    '1925418Y': 'Événementiel / Promotion Sportive',
    '1921056Z': 'Événementiel / Promotion Sportive',
    '1929709Z': 'Conseil / Coaching Sportif',
    '0962099E': 'Espace Loisirs / Bien-être',
    '0855492L': 'Centre de Formation / Académie',
    '0896156Y': 'Espace Loisirs / Bien-être',
    '0359183K': 'Association Sportive',
    '0185779V': 'Commerce Sportif',
    '0453235K': 'Non Sportif',
    '1145742R': 'Espace Loisirs / Bien-être',
    '0116238K': 'Espace Loisirs / Bien-être',
    '1231694K': 'Espace Loisirs / Bien-être',
    '1427213M': 'Construction / Infrastructure Sportive',
    '1529028D': 'Espace Loisirs / Bien-être',
    '0046130H': 'Autre / Non Classifié',
    '0038086A_1': 'Espace Loisirs / Bien-être',
    '1024747A': 'Centre de Formation / Académie',
    '0907422J': 'Centre de Formation / Académie',
    '1847778J': 'Analyse de Données Sportives',
    '1925389L': 'Non Sportif',
    '1135399R': 'Construction / Infrastructure Sportive',
    '1950689Q': 'Espace Loisirs / Bien-être',
    '0444269V': 'Commerce Sportif',
}
# ──────────────────────────────────────────────────────────────────────────────

RUN_DATE = datetime.now().strftime("%Y-%m-%d %H:%M")
print("=" * 65)
print("  CLASSIFICATION v6 — FINAL")
print(f"  {RUN_DATE}")
print("=" * 65)

# ─── TAXONOMY v6 (new keywords from manual review patterns) ───────────────────
TAXONOMY = {
    "Cité Olympique / Infrastructure Nationale": {
        "priority": 1,
        "ar_keywords": [
            "الحي الوطني الرياضي", "المدينة الرياضية",
            "المركب الرياضي الوطني", "المركب الأولمبي",
        ],
        "fr_keywords": ["cite olympique", "complexe sportif national"],
        "denomination_ar": [],
        "denomination_fr": [],
    },
    "Fabrication / Production Sportive": {
        "priority": 2,
        "ar_keywords": [
            # صنع / صناعة patterns — checked before بيع
            "صنع جميع أنواع الأحذية", "صناعة الملابس الرياضية",
            "صنع الملابس الرياضية", "صناعة وبيع الملابس الرياضية",
            "صناعة الأحذية الرياضية", "صناعة الأحذية الرياضية وما شابهها",
            "صناعة وتوزيع جميع الملابس", "صناعة ادوات الرياضة",
            "صناعة ادوات الرياضة والترفيه",
            "كل ما يتعلق برياضة النعوص",
            "انتاج وبيع جميع اللوازم الرياضية",
            "انتاج الملابس", "انتاج-تسويق الملابس",
            "بيع وشراء وصناعة الأدوات الرياضية",
            "ملابس جاهزة بالتفصيل",
            # New from manual review:
            "صناعة المراكب الشراعية", "صناعة المراكب الشراعيه",
            "صناعة الجوارب والملابس الرياضية",
            "صنع تجهيزات الالعاب والرياضة",
            "صنع تجهيزات الالعاب الرياضية",
            "صناعة لوازم رياضية",
            "صنع أدوات الرياضة",
            "صناعة آلالات الرياضة",
            "صناعة مكونات الكترونية و رياضية",
            "صنع جميع أنواع الألوحة الشراعية",
        ],
        "fr_keywords": [
            "confection des articles de golf", "confection sportive",
            "fabrication articles de sport", "fabrication article de sport",
            "production vetements sport", "confection vetements sport",
            "confection articles",
        ],
        "denomination_ar": [],
        "denomination_fr": [],
    },
    "Construction / Infrastructure Sportive": {
        "priority": 3,
        "ar_keywords": [
            "بناء الملاعب الرياضية", "انجاز ملاعب", "انجاز ملعب",
            "بناء ملاعب", "إنشاء الملاعب", "تهيئة الملاعب",
            "انجاز ملاعب التنس", "بناء وتجهيز الملاعب",
            "تركيب الملاعب", "تجهيز وتهيئة المسابح",
            "تجهيز المسابح", "إنجاز وتجهيز المسابح",
            "صيانة وتسيير المنشآت الرياضية",
            "صيانة المنشآت الرياضية",
            # New from manual review:
            "التجهيز الاصلاح الصيانة والحفاظ علي العشب الرياضي",
            "تهيئة و تعشيب الملاعب الرياضية",
            "تهيئة و تغليف و تعشيب الفضاءات الرياضية",
            "أنشطة متعلقة بالرياضة و تهيئة و تعشيب الملاعب",
            "استغلال وتصرف منشآت رياضية",
            "صيانة وصلاح المعدات الرياضية",
            "مقاولات أشغال بناء",
        ],
        "fr_keywords": [
            "construction terrains", "amenagement terrains sportifs",
            "construction stades", "construction piscines",
        ],
        "denomination_ar": [],
        "denomination_fr": [],
    },
    "PromoSport / Paris Sportifs": {
        "priority": 4,  # NEW — check before general categories
        "ar_keywords": [
            "رهان رياضي بالاعلامية",
            "رهان رياضي",
            "مسابقات الحظ والرهان الرياضي",
            "الرهانات الرياضية",
            "نقطة بيع التكهنات الرياضية",
            "تطوير وتصميم منصات معلوماتية وادراج العاب ومسابقات الحظ",
        ],
        "fr_keywords": [
            "paris sportifs", "promosport", "pari sportif",
            "betting sportif", "pronostics sportifs",
        ],
        "denomination_ar": [],
        "denomination_fr": [],
    },
    "Services d'Intermédiation Sportive": {
        "priority": 5,  # NEW
        "ar_keywords": [
            "وكيل لاعبين", "وكيل لاعبين وساطة",
            "وكيل لاعبين و الوساطة و التسويق الرياضي",
            "وساطة للرياضة والرياضيين",
        ],
        "fr_keywords": [
            "agent sportif", "intermediaire sportif",
            "mediation sportive", "agent joueurs",
        ],
        "denomination_ar": [],
        "denomination_fr": [],
    },
    "Analyse de Données Sportives": {
        "priority": 6,  # NEW
        "ar_keywords": [
            "معالجة وتحليل المعطيات الرياضية",
            "تحليل البيانات الرياضية",
            "معالجة البيانات الرياضية",
        ],
        "fr_keywords": [
            "traitement analyse donnees sportives",
            "data analysis sport", "analyse donnees sport",
            "sport analytics",
        ],
        "denomination_ar": [],
        "denomination_fr": [],
    },
    "Salle de Sport / Centre Sportif": {
        "priority": 7,
        "ar_keywords": [
            "قاعة رياضة", "قاعة رياضية", "قاعة خاصة للرياضة",
            "استغلال قاعة", "قاعة وتدريب", "قاعة  رياضة",
            "( قاعة رياضة )", "(قاعة رياضة)", "مركز رياضي",
            "قاعة رياضة وتدريب", "قاعة رياضة خاصة",
        ],
        "fr_keywords": [
            "salle de sport", "salle/centre sport", "salle sport",
            "centre sport", "centre sportif", "salle d'entrainement",
            "salle entrainement", "salle/centre sport ou entrainement",
            "salle sport et/ou entrai",
        ],
        # DENOMINATION patterns — strong signals
        "denomination_ar": ["جيم", "فيتنس", "gym", "قاعة"],
        "denomination_fr": ["gym", "fitness", "salle de sport"],
    },
    "Commerce Sportif": {
        "priority": 8,
        "ar_keywords": [
            "التصرف في القاعات الرياضية وإدارتها",
            "إدارة القاعات الرياضية",
            "بيع الملابس الرياضية", "بيع ملابس رياضية",
            "بيع لوازم الرياضة", "بيع اللوازم الرياضية",
            "بيع لوازم رياضية", "بيع المعدات الرياضية",
            "بيع معدات الرياضة", "بيع معدات رياضية",
            "بيع مستلزمات الرياضة", "بيع جميع اللوازم الرياضية",
            "بيع تجهيزات المسابح بالجملة", "بيع تجهيزات رياضية",
            "تجارة اللعب ومستلزمات الرياضة",
            "تجارة الاحذية والملابس الرياضية",
            "تجارة الملابس الرياضية", "تجارة المعدات الرياضية",
            "شراء وبيع لوازم الرياضة", "تجارة الملابس الجاهزة",
            "بيع الملابس الجاهزة", "تجارة الاحذية",
            "بيع الدراجات", "تجارة الدراجات",
            "بيع الملابس الرياضية بالتفصيل", "تجارة بالجملة",
            "تجارة وتوزيع المواد الرياضية",
            "تجارة المواد الموجهة للقطاع الرياضي",
            "بيع لوازم الرياضة والملابس الجاهزة",
            "تجهيزات رياضية", "تجارة التجهيزات الرياضية",
            "تجارة وبيع الأحذية وكل مستلزمات الجلد والرياضة",
            "التوريد والتصدير",
            "لوازم الرياضة",
            "استغلال مطاعم ومراكز تنشيط رياضة مائية",
            "رياضة تنشيط صيانة ملاعب و بيع بالجملة لوازم رياضية",
            "بيع المعدات والمكملات الغذائية",
            "commerce en gros artiles des sport",
        ],
        "fr_keywords": [
            "vente articles de sport", "vte art de sport",
            "commerce articles de sport", "vente equipements sportifs",
            "vente vetements sport", "articles de sport et camping",
            "vente materiel sportif", "commerce en gros",
        ],
        "denomination_ar": [],
        "denomination_fr": [],
    },
    "Association Sportive": {
        "priority": 9,
        "ar_keywords": [
            "جمعية رياضية", "الجمعية الرياضية",
            "جمعية للرياضة", "جمعية رياضة",
            "أنشطة رياضية أخرى", "نشاط رياضي",
        ],
        "fr_keywords": [
            "association sportive", "association de sport",
            "autres activites sportives",
        ],
        # DENOMINATION: جمعية is a very strong signal
        "denomination_ar": ["جمعية"],
        "denomination_fr": ["association"],
    },
    "Événementiel / Promotion Sportive": {
        "priority": 10,
        "ar_keywords": [
            "تنظيم التظاهرات الرياضية",
            "اشهار واستشهار التظاهرات الرياضية",
            "اشهار و استشهار التظاهرات الرياضية",
            "تنشيط رياضي", "تنظيم رياضي", "التظاهرات الرياضية",
            "تعهد حفلات وتوجيه الرياضيين",
            "تنظيم مسابقات الرهان الرياضي",
            "تنظيم انشطة رياضية",
            "تنظيم الملتقيات السياحية والثقافية والبيئية",
        ],
        "fr_keywords": [
            "organisation manifestations sportives",
            "organisation d'evenements sportifs",
            "organisation des evenements touristiques",
            "evenementiel sportif", "animation sportive",
            "promotion sportive",
        ],
        "denomination_ar": [],
        "denomination_fr": [],
    },
    "Conseil / Coaching Sportif": {
        "priority": 11,
        "ar_keywords": [
            "مستشار رياضي", "تدريب رياضي", "تأهيل رياضي",
            "مدرب رياضي", "إرشاد رياضي",
            "خدمات رياضية", "استشارات رياضية",
            "تأطير رياضي وثقافي",
            "التدريب الرياضي",
            "تنمية رياضة النخبة وتأطير الأبطال",
            "تدريب الحيونات ذات الصلة بالرياضة",
        ],
        "fr_keywords": [
            "entraineur sportif", "coach sportif",
            "conseil sportif", "consulting sportif",
            "coaching sportif",
        ],
        "denomination_ar": [],
        "denomination_fr": [],
    },
    "Centre de Formation / Académie": {
        "priority": 12,
        "ar_keywords": [
            "مركز تكوين", "تكوين رياضي", "أكاديمية",
            "أكاديمية رياضية", "مدرسة رياضية",
            "مركز تربصات وتكوين الرياضيين",
            "مركز تربصات و تكوين الرياضيين",
            "(مركز تربصات و تكوين الرياضيين)",
            "بعث واستغلال مراكز تربصات وتكوين الرياضيين",
            "استغلال مراكز تربصات وتكوين الرياضيين",
            "مركز للتدريب والتكوين الرياضي",
            "مركز للتكوين الرياضي",
            "رصد وتكوين المواهب الكروية",
            "التصرف في المركبات الرياضية",
            "الأنشطة الرياضية",
            "انشطة رياضية",
            "تكوين الشبان",
        ],
        "fr_keywords": [
            "centre de formation", "academie sportive",
            "ecole de sport", "formation sportive",
            "enseignement de disciplines sportives",
        ],
        "denomination_ar": ["أكاديمية", "اكاديمية"],
        "denomination_fr": ["academie", "académie"],
    },
    "Espace Loisirs / Bien-être": {
        "priority": 13,
        "ar_keywords": [
            "فضاء ترفيهي", "تنشيط سياحي وقاعة رياضة",
            "ترفيه ورياضة", "مغامرات", "فضاء ترفيهي ورياضي",
            "سياحة رياضية", "الرياضة والترفيه",
            "التنشيط الرياضي بالشواطئ", "التنشيط بالشواطئ",
            "رياضة وترفيه", "رفاه", "صحة ورياضة",
            "الرياضة-التمسيد والتدليك والتعضيل",
            "فضاء رياضي للشباب والاطفال",
            "ترفيهية رياضية سياحية",
            "ادارة فضاء رياضي و ترفيهي خاص للاطفال والشباب",
            "استغلال منتزه رياضي وترفيهي",
            "مركب رياضي وصحي",
            "متنزه رياضي وترفيهي",
            "الرياضة المائية",
            "قاعدة ترفيهية مائية",
            "تنشيط سياحي",
            "تنشيط سياحي ورياضي",
        ],
        "fr_keywords": [
            "espace loisirs", "tourisme sportif", "loisirs sportifs",
            "animation plage", "bien-etre", "bien être",
            "yoga", "meditation", "wellness",
            "espace de loisirs et de sports pour enfants",
            "esp. loisir p/enf",
            "centre de loisirs pour les familles",
            "activite de divertissement service sport",
        ],
        # DENOMINATION patterns
        "denomination_ar": ["ترفيهي", "ترفيهية", "ترفيه"],
        "denomination_fr": ["loisirs", "loisir", "bien-etre", "bien être"],
    },
    "Discipline Sportive Spécifique": {
        "priority": 14,
        "ar_keywords": [
            "الفروسية", "كرة القدم", "كرة الطاولة", "كرة الطائرة",
            "السباحة", "المسابح", "الجودو", "الكاراتيه", "الملاكمة",
            "التنس", "الغولف", "الرماية", "الجمباز", "الدراجات",
            "شطرنج", "كرة اليد", "الأثقال", "رفع الأثقال",
            "فنون قتالية", "الكيك بوكسينغ", "المصارعة",
            "ألعاب القوى", "كرة السلة", "الغوص",
        ],
        "fr_keywords": [
            "equitation", "natation", "tennis", "football", "judo",
            "karate", "boxe", "golf", "cyclisme", "escrime",
            "basket", "volleyball", "plongee",
        ],
        "denomination_ar": [],
        "denomination_fr": [],
    },
}

EXCLUSION_AR = [
    "مقهي", "مقهى", "بيتزاريا", "مطعم", "صيدلية", "بنك",
    "نقابة", "تنظيف بالشائح", "ورشة ميكانيك",
]
EXCLUSION_FR = ["cafe", "restaurant", "pharmacie", "banque", "coiffure"]

# ─── LOAD ─────────────────────────────────────────────────────────────────────
print("\n[1/6] Loading dataset...")
df = pd.read_excel(MERGED_FILE, sheet_name="Merged Dataset", dtype=str).fillna("")
print(f"      → {len(df)} records")

ar_fields = [f for f in ["DETAIL_ACTIVITE_ARABE","objetActivitePrincipaleAr","OBJECT_ASSOCIATION"] if f in df.columns]
fr_fields = [f for f in ["DETAIL_ACTIVITE_FR","objetActivitePrincipaleFr"] if f in df.columns]
denom_col  = "DENOMINATION" if "DENOMINATION" in df.columns else None

df["_ar"]   = df[ar_fields].apply(lambda r: " ".join(str(v) for v in r if str(v).strip()), axis=1)
df["_fr"]   = df[fr_fields].apply(lambda r: " ".join(str(v) for v in r if str(v).strip()), axis=1)
df["_denom"] = df[denom_col].str.strip() if denom_col else ""
df["_text"]  = df["_ar"] + " " + df["_fr"] + " " + df["_denom"]

df["CATEGORIE"] = ""; df["METHODE"] = ""; df["CONFIANCE"] = 0.0; df["FLAG_REVISION"] = ""

# ─── LAYER 0: EXCLUSION ───────────────────────────────────────────────────────
print("\n[2/6] Layer 0 — Exclusion...")
excl = pd.Series(False, index=df.index)
for kw in EXCLUSION_AR: excl |= df["_ar"].str.contains(re.escape(kw), na=False)
for kw in EXCLUSION_FR: excl |= df["_fr"].str.lower().str.contains(re.escape(kw.lower()), na=False)
df.loc[excl, ["CATEGORIE","METHODE","CONFIANCE"]] = ["Non Sportif","EXCLUSION", 1.0]
print(f"      → Excluded: {excl.sum()}")

# ─── LAYER 1: KEYWORD + DENOMINATION RULES ────────────────────────────────────
print("\n[3/6] Layer 1 — Keywords + Denomination signals...")
for cat, cfg in sorted(TAXONOMY.items(), key=lambda x: x[1]["priority"]):
    remaining = df["CATEGORIE"] == ""
    mask = pd.Series(False, index=df.index)
    # Activity field keywords
    for kw in cfg.get("ar_keywords", []):
        mask |= df["_ar"].str.contains(re.escape(kw), case=False, na=False)
    for kw in cfg.get("fr_keywords", []):
        mask |= df["_fr"].str.lower().str.contains(re.escape(kw.lower()), na=False)
    # Denomination signals (additional boost, not override)
    denom_mask = pd.Series(False, index=df.index)
    for kw in cfg.get("denomination_ar", []):
        denom_mask |= df["_denom"].str.contains(re.escape(kw), case=False, na=False)
    for kw in cfg.get("denomination_fr", []):
        denom_mask |= df["_denom"].str.lower().str.contains(re.escape(kw.lower()), na=False)
    # Denomination alone only classifies if activity field is empty
    empty_activity = (df["_ar"].str.strip() == "") & (df["_fr"].str.strip() == "")
    mask |= (denom_mask & empty_activity)
    apply_mask = mask & remaining
    df.loc[apply_mask, "CATEGORIE"] = cat
    df.loc[apply_mask, "METHODE"]   = "KEYWORD"
    df.loc[apply_mask, "CONFIANCE"] = 1.0
    print(f"      P{cfg['priority']:02d}  {cat:<50} {apply_mask.sum():>5}")

labeled_n   = (df["METHODE"] == "KEYWORD").sum()
unlabeled_n = (df["CATEGORIE"] == "").sum()
print(f"\n      → Labeled:    {labeled_n}")
print(f"      → Unlabeled:  {unlabeled_n}")

# ─── LAYER 2: SENTENCE TRANSFORMER + KNN ──────────────────────────────────────
print(f"\n[4/6] Layer 2 — Sentence Transformer + KNN...")
NLP_USED = False
CV_F1 = CV_STD = None
knn_ok = knn_low = 0

try:
    from sentence_transformers import SentenceTransformer

    model = SentenceTransformer(MODEL_NAME)
    print(f"      ✓ Model loaded (cached)")

    print(f"      Encoding {len(df)} records...")
    embeddings = model.encode(
        df["_text"].tolist(), batch_size=128,
        show_progress_bar=True, convert_to_numpy=True,
    )
    print(f"      ✓ Embeddings: {embeddings.shape}")

    labeled_mask = df["METHODE"] == "KEYWORD"
    X_train = embeddings[labeled_mask.values]
    y_train = df.loc[labeled_mask, "CATEGORIE"].values

    print(f"      Cross-validating on {len(X_train)} labeled records...")
    le = LabelEncoder()
    y_enc = le.fit_transform(y_train)
    knn = KNeighborsClassifier(n_neighbors=KNN_K, metric="cosine", weights="distance")
    skf = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)
    cv_scores = cross_val_score(knn, X_train, y_enc, cv=skf, scoring="f1_weighted")
    print(f"      ✓ CV F1: {cv_scores.mean():.3f} ± {cv_scores.std():.3f}")
    knn.fit(X_train, y_train)

    unlabeled_mask = df["CATEGORIE"] == ""
    if unlabeled_mask.sum() > 0:
        X_pred = embeddings[unlabeled_mask.values]
        preds  = knn.predict(X_pred)
        _, neighbor_idx = knn.kneighbors(X_pred)
        neighbor_labels = np.array([y_train[i] for i in neighbor_idx])

        for i, idx in enumerate(df[unlabeled_mask].index):
            conf = float(np.sum(neighbor_labels[i] == preds[i]) / KNN_K)
            df.at[idx, "CATEGORIE"] = preds[i]
            df.at[idx, "CONFIANCE"] = round(conf, 3)
            if conf >= CONFIDENCE_THRESHOLD:
                df.at[idx, "METHODE"] = "KNN"; knn_ok += 1
            else:
                df.at[idx, "METHODE"]       = "KNN_LOW"
                df.at[idx, "FLAG_REVISION"] = "⚠️ À RÉVISER"
                knn_low += 1

    NLP_USED = True
    CV_F1 = float(cv_scores.mean())
    CV_STD = float(cv_scores.std())
    print(f"      → KNN auto: {knn_ok}  |  KNN flagged: {knn_low}")

except ImportError:
    print("      ⚠️  sentence-transformers not installed — using TF-IDF fallback")
    from sklearn.feature_extraction.text import TfidfVectorizer
    from sklearn.metrics.pairwise import cosine_similarity
    labeled_mask = df["METHODE"] == "KEYWORD"
    cats = df.loc[labeled_mask, "CATEGORIE"].unique()
    cat_texts = {c: " ".join(df.loc[labeled_mask & (df["CATEGORIE"]==c), "_text"].tolist()) for c in cats}
    corpus = list(df["_text"].values) + list(cat_texts.values())
    vec = TfidfVectorizer(analyzer="char_wb", ngram_range=(2,4), max_features=12000, sublinear_tf=True)
    X   = vec.fit_transform(corpus)
    sim = cosine_similarity(X[:len(df)], X[len(df):])
    cat_list = list(cat_texts.keys())
    for idx in df[df["CATEGORIE"] == ""].index:
        i    = df.index.get_loc(idx)
        best = int(sim[i].argmax())
        conf = float(sim[i].max())
        df.at[idx, "CATEGORIE"] = cat_list[best]
        df.at[idx, "CONFIANCE"] = round(conf, 3)
        if conf >= 0.25:
            df.at[idx, "METHODE"] = "TFIDF"; knn_ok += 1
        else:
            df.at[idx, "METHODE"]       = "TFIDF_LOW"
            df.at[idx, "FLAG_REVISION"] = "⚠️ À RÉVISER"
            knn_low += 1

# ─── LAYER 3: MANUAL CORRECTIONS ──────────────────────────────────────────────
print(f"\n[5/6] Manual corrections ({len(MANUAL_CORRECTIONS)})...")
df["IDENTIFIANT_UNIQUE"] = df["IDENTIFIANT_UNIQUE"].astype(str).str.strip()
applied = 0
for id_val, cat in MANUAL_CORRECTIONS.items():
    mask = df["IDENTIFIANT_UNIQUE"] == str(id_val).strip()
    if mask.any():
        df.loc[mask, ["CATEGORIE","METHODE","CONFIANCE","FLAG_REVISION"]] = [cat, "MANUAL", 1.0, ""]
        applied += 1
print(f"      → Applied: {applied} / {len(MANUAL_CORRECTIONS)}")

# ─── SUMMARY ──────────────────────────────────────────────────────────────────
dist    = df["CATEGORIE"].value_counts()
method  = df["METHODE"].value_counts()
total   = len(df)
flagged = (df["FLAG_REVISION"] != "").sum()

print(f"\n[6/6] Final results:")
print(f"\n      {'CATEGORY':<52} {'N':>5}  {'%':>5}")
print(f"      {'─'*52}  {'─'*5}  {'─'*5}")
for cat, cnt in dist.items():
    bar = "█" * int(cnt/total*30)
    print(f"      {cat:<52} {cnt:>5}  {cnt/total*100:>4.1f}%  {bar}")
print(f"\n      METHODS: {dict(method)}")
print(f"      Flagged:  {flagged}")
if CV_F1: print(f"      CV F1:    {CV_F1:.3f} ± {CV_STD:.3f}")

# ─── EXPORT ───────────────────────────────────────────────────────────────────
print(f"\n💾 Saving {OUTPUT_EXCEL}...")
priority_cols = ["IDENTIFIANT_UNIQUE","DENOMINATION","CATEGORIE","METHODE",
                 "CONFIANCE","FLAG_REVISION","DETAIL_ACTIVITE_ARABE",
                 "DETAIL_ACTIVITE_FR","gouvernorat","bureau_fr","RNE_MATCH"]
other_cols = [c for c in df.columns if c not in priority_cols and not c.startswith("_")]
export_df  = df[[c for c in priority_cols if c in df.columns] + other_cols]
export_df.to_excel(OUTPUT_EXCEL, index=False, sheet_name="Classified")

CAT_COLORS = {
    "Cité Olympique / Infrastructure Nationale":  "FFD700",
    "Salle de Sport / Centre Sportif":            "DDEBF7",
    "Commerce Sportif":                           "FCE4D6",
    "Association Sportive":                       "E2EFDA",
    "Événementiel / Promotion Sportive":          "FFF2CC",
    "Construction / Infrastructure Sportive":     "EDEDED",
    "Centre de Formation / Académie":             "D9E1F2",
    "Conseil / Coaching Sportif":                 "EAD1DC",
    "Espace Loisirs / Bien-être":                 "F2DCDB",
    "Discipline Sportive Spécifique":             "C6EFCE",
    "Fabrication / Production Sportive":          "FFE699",
    "PromoSport / Paris Sportifs":                "FF9900",
    "Services d'Intermédiation Sportive":         "E6B8A2",
    "Analyse de Données Sportives":               "B4C7E7",
    "Non Sportif":                                "F4CCCC",
    "Autre / Non Classifié":                      "D9D9D9",
}

wb  = load_workbook(OUTPUT_EXCEL)
ws  = wb.active
hdrs    = [c.value for c in ws[1]]
cat_idx = hdrs.index("CATEGORIE")+1     if "CATEGORIE"     in hdrs else None
flg_idx = hdrs.index("FLAG_REVISION")+1 if "FLAG_REVISION" in hdrs else None
met_idx = hdrs.index("METHODE")+1       if "METHODE"       in hdrs else None

for cell in ws[1]:
    cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    cell.fill = PatternFill("solid", start_color="1F4E79")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 28

METHOD_BADGE = {"KNN":"C9DAF8","KNN_LOW":"FCE4D6","MANUAL":"D5E8D4","TFIDF":"D9EAD3"}
for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    cat_val = row[cat_idx-1].value if cat_idx else ""
    met_val = row[met_idx-1].value if met_idx else ""
    for cell in row:
        cell.font = Font(name="Arial", size=9)
        cell.alignment = Alignment(vertical="center")
    if cat_idx:
        row[cat_idx-1].fill = PatternFill("solid", start_color=CAT_COLORS.get(str(cat_val),"FFFFFF"))
    if met_idx and met_val in METHOD_BADGE:
        row[met_idx-1].fill = PatternFill("solid", start_color=METHOD_BADGE[met_val])
    if flg_idx and "RÉVISER" in str(row[flg_idx-1].value):
        row[flg_idx-1].fill = PatternFill("solid", start_color="FCE4D6")

for col in ws.columns:
    w = max((len(str(c.value)) if c.value else 0) for c in col)
    ws.column_dimensions[get_column_letter(col[0].column)].width = min(w+3, 45)
ws.freeze_panes = "A2"

# Flagged sheet
flagged_df = df[df["FLAG_REVISION"] != ""][[
    "IDENTIFIANT_UNIQUE","DENOMINATION","DETAIL_ACTIVITE_ARABE",
    "DETAIL_ACTIVITE_FR","CATEGORIE","CONFIANCE",
]].copy()
flagged_df["CORRECTION"] = ""

if len(flagged_df) > 0:
    ws_flag = wb.create_sheet("Flagged_Review")
    ws_flag.append(list(flagged_df.columns))
    for _, r in flagged_df.iterrows():
        ws_flag.append([str(v) if pd.notna(v) else "" for v in r])
    for cell in ws_flag[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        cell.fill = PatternFill("solid", start_color="C00000")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    corr_col = list(flagged_df.columns).index("CORRECTION") + 1
    for row in ws_flag.iter_rows(min_row=2, max_row=ws_flag.max_row):
        for cell in row:
            cell.font = Font(name="Arial", size=9)
            cell.alignment = Alignment(vertical="center")
        row[corr_col-1].fill = PatternFill("solid", start_color="FFF2CC")
    for col in ws_flag.columns:
        w = max((len(str(c.value)) if c.value else 0) for c in col)
        ws_flag.column_dimensions[get_column_letter(col[0].column)].width = min(w+3, 50)
    ws_flag.freeze_panes = "A2"

# Summary sheet
ws2 = wb.create_sheet("Summary")
srows = [
    ("Classification Summary — FINAL", None, True),
    ("Run date", RUN_DATE, False),
    ("Total records", total, False),
    ("NLP method", "Sentence Transformer + KNN" if NLP_USED else "TF-IDF Cosine", False),
    ("CV F1 (weighted)", f"{CV_F1:.3f} ± {CV_STD:.3f}" if CV_F1 else "N/A", False),
    ("Manual corrections applied", applied, False),
    ("Flagged for review", int(flagged), False),
    ("","",False),
    ("── CATEGORIES ──", None, True),
] + [(c, int(n), False) for c,n in dist.items()] + [
    ("","",False), ("── METHODS ──", None, True),
] + [(m, int(n), False) for m,n in method.items()]

for i,(a,b,bold) in enumerate(srows, 1):
    ws2[f"A{i}"] = a; ws2[f"B{i}"] = b
    ws2[f"A{i}"].font = Font(name="Arial", bold=bold, size=10)
    ws2[f"B{i}"].font = Font(name="Arial", size=10)
ws2.column_dimensions["A"].width = 55
ws2.column_dimensions["B"].width = 20
wb.save(OUTPUT_EXCEL)
print(f"      → Saved with {len(wb.sheetnames)} sheets")

# ─── THESIS LOG ───────────────────────────────────────────────────────────────
log = [
    "="*70,
    "  CLASSIFICATION LOG — FINAL (v6)",
    f"  Run: {RUN_DATE}  |  Records: {total}",
    "="*70, "",
    "FINAL TAXONOMY (16 categories, data-driven):",
] + [f"  {cat}" for cat in TAXONOMY.keys()] + [
    "  Non Sportif", "  Autre / Non Classifié", "",
    "PIPELINE",
    f"  Layer 0  Exclusion           : {int((df['METHODE']=='EXCLUSION').sum())}",
    f"  Layer 1  Keywords+Denomination: {int((df['METHODE']=='KEYWORD').sum())}",
    f"  Layer 2  KNN (Sentence Trans.): {knn_ok}  flagged: {knn_low}",
    f"  Layer 3  Manual corrections   : {applied}",
    f"  Still flagged                 : {flagged}", "",
    f"  CV F1 (weighted): {CV_F1:.3f} ± {CV_STD:.3f}" if CV_F1 else "  CV F1: N/A",
    "", "FINAL DISTRIBUTION",
] + [f"  {c:<52} {int(n):>5}  ({n/total*100:.1f}%)" for c,n in dist.items()]

with open(OUTPUT_LOG, "w", encoding="utf-8") as f:
    f.write("\n".join(log))
print(f"      → Log: {OUTPUT_LOG}")
print(f"\n✅ DONE — classified_final.xlsx ready")
print(f"   Next step: gouvernorat join from entreprises_sport.xlsx")