"""
=============================================================================
CLASSIFICATION v3 — Fixed taxonomy based on manual review of flagged records
Changes from v2:
  - New category: Cité Olympique / Infrastructure Nationale
  - Fixed: "التصرف في القاعات الرياضية وإدارتها" → Commerce Sportif
  - Fixed: "تجهيز وتهيئة المسابح" → Construction/Infrastructure
  - Fixed: "Confection des articles de golf" → Fabrication
  - Fixed: "بيع تجهيزات المسابح بالجملة" → Commerce Sportif
  - Fixed: "المسابح" keyword moved from Discipline to Construction
  - Added: missing keywords from manual review of 651 flagged records
  - Priority reordering to avoid misclassification
=============================================================================
"""

import pandas as pd
import numpy as np
import re
from datetime import datetime
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ─── CONFIG ───────────────────────────────────────────────────────────────────
MERGED_FILE      = "merged_sport_dataset.xlsx"
OUTPUT_EXCEL     = "classified_v3.xlsx"
OUTPUT_LOG       = "classification_log_v3.txt"
COSINE_THRESHOLD = 0.25
# ──────────────────────────────────────────────────────────────────────────────

RUN_DATE = datetime.now().strftime("%Y-%m-%d %H:%M")
print("=" * 65)
print("  SPORT ENTERPRISE CLASSIFICATION v3")
print(f"  {RUN_DATE}")
print("=" * 65)

# ─── TAXONOMY v3 ──────────────────────────────────────────────────────────────
# KEY FIXES:
# - Fabrication checked BEFORE Commerce (confection/صنع before بيع)
# - Construction checked BEFORE Discipline (تجهيز المسابح before المسابح alone)
# - "التصرف في القاعات" moved to Commerce
# - "الحي الوطني الرياضي" → new Cité Olympique category

TAXONOMY = {

    "Cité Olympique / Infrastructure Nationale": {
        "priority": 1,   # highest — very specific
        "ar_keywords": [
            "الحي الوطني الرياضي",
            "المدينة الرياضية",
            "الملعظ الوطني",
            "المركب الرياضي الوطني",
            "المركب الأولمبي",
        ],
        "fr_keywords": [
            "cite olympique", "complexe sportif national",
            "infrastructure nationale sportive",
        ],
        "prototypes": [
            "الحي الوطني الرياضي", "المدينة الرياضية الوطنية",
        ],
    },

    "Fabrication / Production Sportive": {
        "priority": 2,   # BEFORE Commerce to catch confection/صنع
        "ar_keywords": [
            "صنع جميع أنواع الأحذية الرياضية",
            "صناعة الملابس الرياضية",
            "صنع الملابس الرياضية",
            "صناعة وبيع الملابس الرياضية",
            "صناعة الأحذية الرياضية وما شابهها",
            "كل ما يتعلق برياضة النعوص",
            "صناعة وتوزيع جميع الملابس مواد الرياضة",
            "انتاج الملابس",
            "انتاج-تسويق الملابس بالخارج",
            "انتاج وبيع جميع اللوازم الرياضية",
            "ملابس جاهزة بالتفصيل",
            "بيع وشراء وصناعة الأدوات الرياضية",
        ],
        "fr_keywords": [
            "confection des articles de golf",
            "confection sportive",
            "fabrication articles de sport",
            "production vetements sport",
            "confection vetements sport",
        ],
        "prototypes": [
            "صناعة وبيع الملابس الرياضية",
            "انتاج الملابس بالخارج",
            "confection des articles de golf et sports wear",
        ],
    },

    "Construction / Infrastructure Sportive": {
        "priority": 3,   # BEFORE Discipline to catch تجهيز المسابح
        "ar_keywords": [
            "بناء الملاعب الرياضية",
            "انجاز ملاعب",
            "انجاز ملعب",
            "بناء ملاعب",
            "إنشاء الملاعب",
            "تهيئة الملاعب",
            "انجاز ملاعب التنس",
            "بناء وتجهيز الملاعب",
            "بيع لوازم الرياضة وبناء الملاعب",
            "تركيب الملاعب",
            "تركيب الملاعب الرياضية",
            "تجهيز وتهيئة المسابح",
            "تجهيز المسابح",
            "إنجاز وتجهيز المسابح",
            "صيانة وتسيير المنشآت الرياضية",
            "صيانة المنشآت الرياضية",
            "التوريد والتصدير",          # equipment supply/export context
        ],
        "fr_keywords": [
            "construction terrains", "amenagement terrains sportifs",
            "construction stades", "construction piscines sportives",
        ],
        "prototypes": [
            "بناء الملاعب الرياضية وبيع لوازم الرياضة",
            "انجاز ملاعب التنس",
            "تجهيز وتهيئة المسابح",
        ],
    },

    "Salle de Sport / Centre Sportif": {
        "priority": 4,
        "ar_keywords": [
            "قاعة رياضة",
            "قاعة رياضية",
            "قاعة خاصة للرياضة",
            "استغلال قاعة",
            "قاعة وتدريب",
            "قاعة  رياضة",
            "( قاعة رياضة )",
            "(قاعة رياضة)",
            "مركز رياضي",
            "مركز تدريب رياضي",
            "مركز تكوين رياضي",
            "قاعة رياضة وتدريب",
            "قاعة رياضة خاصة",
        ],
        "fr_keywords": [
            "salle de sport",
            "salle/centre sport",
            "salle sport",
            "centre sport",
            "centre sportif",
            "salle d'entrainement",
            "salle entrainement",
            "salle/centre sport ou entrainement",
            "salle sport et/ou entrai",
        ],
        "prototypes": [
            "قاعة رياضة", "استغلال قاعة رياضة", "مركز رياضي وتدريب",
            "salle de sport", "centre sportif",
        ],
    },

    "Commerce Sportif": {
        "priority": 5,
        "ar_keywords": [
            # Management/admin of halls → commerce not salle
            "التصرف في القاعات الرياضية وإدارتها",
            "إدارة القاعات الرياضية",
            # Clothing & equipment sales
            "بيع الملابس الرياضية",
            "بيع ملابس رياضية",
            "بيع لوازم الرياضة",
            "بيع اللوازم الرياضية",
            "بيع لوازم رياضية",
            "بيع المعدات الرياضية",
            "بيع معدات الرياضة",
            "بيع معدات رياضية",
            "بيع مستلزمات الرياضة",
            "بيع جميع اللوازم الرياضية",
            "بيع تجهيزات المسابح بالجملة",
            "بيع تجهيزات رياضية",
            "تجارة اللعب ومستلزمات الرياضة",
            "تجارة الاحذية والملابس الرياضية",
            "تجارة الملابس الرياضية",
            "تجارة المعدات الرياضية",
            "شراء وبيع لوازم الرياضة",
            "تجارة الملابس الجاهزة",
            "بيع الملابس الجاهزة",
            "تجارة الاحذية",
            "بيع الدراجات",
            "تجارة الدراجات",
            "بيع الملابس الرياضية بالتفصيل",
            # Wholesale
            "بيع بالجملة",
            "تجارة بالجملة",
            # Supply/import/export of equipment
            "تجارة وتوزيع المواد الرياضية للقطاع الرياضي والصناعي",
            "تجارة المواد الموجهة للقطاع الرياضي",
            "تجارة وتوريد الأجهزة الرياضية",
            "تجارة وكيل مستلزمات الجلد والرياضة",
            "الشركة التونسية للصرف والاختصاصات الرياضية",
            "بيع لوازم الرياضة والملابس الجاهزة",
            "تجهيزات رياضية",
            "التجهيزات الرياضية",
            "تجارة التجهيزات الرياضية",
        ],
        "fr_keywords": [
            "vente articles de sport",
            "vte art de sport",
            "commerce articles de sport",
            "vente equipements sportifs",
            "vente vetements sport",
            "articles de sport et camping",
            "vente materiel sportif",
        ],
        "prototypes": [
            "بيع لوازم الرياضة", "تجارة الملابس الرياضية",
            "بيع المعدات الرياضية",
            "التصرف في القاعات الرياضية وإدارتها",
        ],
    },

    "Association Sportive": {
        "priority": 6,
        "ar_keywords": [
            "جمعية رياضية",
            "الجمعية الرياضية",
            "جمعية للرياضة",
            "جمعية رياضة",
            "أنشطة رياضية أخرى",
            "نشاط رياضي",
        ],
        "fr_keywords": [
            "association sportive",
            "association de sport",
            "autres activites sportives",
        ],
        "prototypes": [
            "جمعية رياضية", "أنشطة رياضية أخرى",
        ],
    },

    "Événementiel Sportif": {
        "priority": 7,
        "ar_keywords": [
            "تنظيم التظاهرات الرياضية",
            "اشهار واستشهار التظاهرات الرياضية",
            "تنشيط رياضي",
            "تنظيم رياضي",
            "التظاهرات الرياضية",
            "تعهد حفلات وتوجيه الرياضيين",
            "إدارة التظاهرات",
            "تنظيم مسابقات الرهان الرياضي",
            "تنظيم بالتفاوض الرياضي",
            "التنسيق الدولي",
            "اشهار و استشهار",
        ],
        "fr_keywords": [
            "organisation manifestations sportives",
            "evenementiel sportif",
            "animation sportive",
        ],
        "prototypes": [
            "تنظيم التظاهرات الرياضية",
            "اشهار التظاهرات الرياضية",
        ],
    },

    "Centre de Formation / Académie": {
        "priority": 8,
        "ar_keywords": [
            "مركز تكوين",
            "مركز تدريب",
            "تكوين رياضي",
            "أكاديمية",
            "أكاديمية رياضية",
            "مدرسة رياضية",
            "مستشار رياضي",
            "تدريب رياضي",
            "تأهيل رياضي",
        ],
        "fr_keywords": [
            "centre de formation",
            "academie sportive",
            "ecole de sport",
            "formation sportive",
        ],
        "prototypes": [
            "مركز تكوين رياضي", "أكاديمية رياضية للتدريب",
        ],
    },

    "Espace Loisirs / Tourisme Sportif": {
        "priority": 9,
        "ar_keywords": [
            "فضاء ترفيهي",
            "تنشيط سياحي وقاعة رياضة",
            "ترفيه ورياضة",
            "مغامرات",
            "ركوب الدراجات",
            "فضاء ترفيهي ورياضي",
            "سياحة رياضية",
            "الرياضة والترفيه",
            "التنشيط الرياضي بالشواطئ",
            "التنشيط بالشواطئ",
            "رياضة وترفيه",
        ],
        "fr_keywords": [
            "espace loisirs",
            "tourisme sportif",
            "loisirs sportifs",
            "animation plage",
        ],
        "prototypes": [
            "فضاء ترفيهي", "تنشيط سياحي وقاعة رياضة",
            "التنشيط الرياضي بالشواطئ",
        ],
    },

    "Discipline Sportive Spécifique": {
        "priority": 10,   # LAST — only if nothing more specific matched
        "ar_keywords": [
            "الفروسية",
            "كرة القدم",
            "كرة الطاولة",
            "كرة الطائرة",
            "السباحة",
            "المسابح",
            "الجودو",
            "الكاراتيه",
            "الملاكمة",
            "التنس",
            "الغولف",
            "الرماية",
            "الجمباز",
            "الدراجات",
            "شطرنج",
            "كرة اليد",
            "الأثقال",
            "رفع الأثقال",
            "فنون قتالية",
            "الكيك بوكسينغ",
            "المصارعة",
            "ألعاب القوى",
            "كرة السلة",
        ],
        "fr_keywords": [
            "equitation", "natation", "tennis", "football", "judo",
            "karate", "boxe", "golf", "cyclisme", "escrime",
            "basket", "volleyball",
        ],
        "prototypes": [
            "الفروسية", "السباحة", "كرة القدم",
        ],
    },
}

EXCLUSION_AR = [
    "مقهي", "مقهى", "بيتزاريا", "مطعم", "صيدلية", "بنك",
    "نقابة", "تنظيف بالشائح",
]
EXCLUSION_FR = [
    "cafe", "restaurant", "pharmacie", "banque", "coiffure",
]

# ─── LOAD ─────────────────────────────────────────────────────────────────────
print("\n[1/5] Loading dataset...")
df = pd.read_excel(MERGED_FILE, sheet_name="Merged Dataset", dtype=str).fillna("")
print(f"      → {len(df)} total records")

ar_fields = [f for f in ["DETAIL_ACTIVITE_ARABE","objetActivitePrincipaleAr","OBJECT_ASSOCIATION"] if f in df.columns]
fr_fields = [f for f in ["DETAIL_ACTIVITE_FR","objetActivitePrincipaleFr","DENOMINATION"] if f in df.columns]

df["_ar"]  = df[ar_fields].apply(lambda r: " ".join(str(v) for v in r if str(v).strip()), axis=1)
df["_fr"]  = df[fr_fields].apply(lambda r: " ".join(str(v) for v in r if str(v).strip()), axis=1)
df["_all"] = df["_ar"] + " " + df["_fr"]

df["CATEGORIE"] = ""
df["METHODE"]   = ""
df["CONFIANCE"] = 0.0
df["FLAG_REVISION"] = ""

# ─── LAYER 0: EXCLUSION ───────────────────────────────────────────────────────
print("\n[2/5] Layer 0 — Exclusion...")
excl = pd.Series(False, index=df.index)
for kw in EXCLUSION_AR:
    excl |= df["_ar"].str.contains(re.escape(kw), na=False)
for kw in EXCLUSION_FR:
    excl |= df["_fr"].str.lower().str.contains(re.escape(kw.lower()), na=False)
df.loc[excl, ["CATEGORIE","METHODE","CONFIANCE"]] = ["Non Sportif","EXCLUSION", 1.0]
print(f"      → Excluded: {excl.sum()}")

# ─── LAYER 1: KEYWORD ─────────────────────────────────────────────────────────
print("\n[3/5] Layer 1 — Keyword matching...")
for cat, cfg in sorted(TAXONOMY.items(), key=lambda x: x[1]["priority"]):
    remaining = df["CATEGORIE"] == ""
    mask = pd.Series(False, index=df.index)
    for kw in cfg.get("ar_keywords", []):
        mask |= df["_ar"].str.contains(re.escape(kw), case=False, na=False)
    for kw in cfg.get("fr_keywords", []):
        mask |= df["_fr"].str.lower().str.contains(re.escape(kw.lower()), na=False)
    apply_mask = mask & remaining
    df.loc[apply_mask, "CATEGORIE"] = cat
    df.loc[apply_mask, "METHODE"]   = "KEYWORD"
    df.loc[apply_mask, "CONFIANCE"] = 1.0
    print(f"      {cat:<50} {apply_mask.sum():>5}")

kw_total = (df["METHODE"] == "KEYWORD").sum()
remaining_count = (df["CATEGORIE"] == "").sum()
print(f"\n      → Keyword total: {kw_total}")
print(f"      → Still unclassified: {remaining_count}")

# ─── LAYER 2: COSINE SIMILARITY ───────────────────────────────────────────────
print(f"\n[4/5] Layer 2 — Cosine similarity...")
unclassified_idx = df[df["CATEGORIE"] == ""].index

if len(unclassified_idx) > 0:
    all_prototypes, proto_labels = [], []
    for cat, cfg in TAXONOMY.items():
        for p in cfg["prototypes"]:
            all_prototypes.append(p)
            proto_labels.append(cat)

    corpus = list(df.loc[unclassified_idx, "_all"].values) + all_prototypes
    vec = TfidfVectorizer(analyzer="char_wb", ngram_range=(2,4),
                          max_features=12000, sublinear_tf=True)
    X = vec.fit_transform(corpus)
    n = len(unclassified_idx)
    sim = cosine_similarity(X[:n], X[n:])
    best_idx  = sim.argmax(axis=1)
    best_conf = sim.max(axis=1)
    best_cats = [proto_labels[i] for i in best_idx]

    cosine_ok, cosine_low = 0, 0
    for i, idx in enumerate(unclassified_idx):
        df.at[idx, "CATEGORIE"] = best_cats[i]
        df.at[idx, "CONFIANCE"] = round(float(best_conf[i]), 3)
        if best_conf[i] >= COSINE_THRESHOLD:
            df.at[idx, "METHODE"] = "COSINE"
            cosine_ok += 1
        else:
            df.at[idx, "METHODE"]       = "COSINE_LOW"
            df.at[idx, "FLAG_REVISION"] = "⚠️ À RÉVISER"
            cosine_low += 1
    print(f"      → Cosine OK  (≥{COSINE_THRESHOLD}): {cosine_ok}")
    print(f"      → Cosine LOW (<{COSINE_THRESHOLD}): {cosine_low}")

df.loc[df["METHODE"] == "RULE_EXCLUDE", "CONFIANCE"] = 1.0

# ─── SUMMARY ──────────────────────────────────────────────────────────────────
print(f"\n[5/5] Final distribution...")
dist   = df["CATEGORIE"].value_counts()
method = df["METHODE"].value_counts()
total  = len(df)
flagged = (df["FLAG_REVISION"] != "").sum()

print(f"\n      {'CATEGORY':<50} {'COUNT':>6}  {'%':>6}")
print(f"      {'─'*50}  {'─'*6}  {'─'*6}")
for cat, cnt in dist.items():
    bar = "█" * int(cnt / total * 40)
    print(f"      {cat:<50} {cnt:>6}  ({cnt/total*100:5.1f}%)  {bar}")

print(f"\n      METHOD:")
for m, cnt in method.items():
    print(f"      {m:<20} {cnt:>5}")
print(f"\n      Flagged for review: {flagged}")

# ─── EXPORT EXCEL ─────────────────────────────────────────────────────────────
print(f"\n💾 Exporting...")
priority_cols = ["IDENTIFIANT_UNIQUE","DENOMINATION","CATEGORIE","METHODE",
                 "CONFIANCE","FLAG_REVISION","DETAIL_ACTIVITE_ARABE",
                 "DETAIL_ACTIVITE_FR","gouvernorat","bureau_fr","RNE_MATCH"]
other_cols = [c for c in df.columns if c not in priority_cols and not c.startswith("_")]
export_df = df[[c for c in priority_cols if c in df.columns] + other_cols]

export_df.to_excel(OUTPUT_EXCEL, index=False, sheet_name="Classified")

wb = load_workbook(OUTPUT_EXCEL)
ws = wb.active

CAT_COLORS = {
    "Cité Olympique / Infrastructure Nationale":  "FFD700",
    "Salle de Sport / Centre Sportif":            "DDEBF7",
    "Commerce Sportif":                           "FCE4D6",
    "Association Sportive":                       "E2EFDA",
    "Événementiel Sportif":                       "FFF2CC",
    "Construction / Infrastructure Sportive":     "EDEDED",
    "Centre de Formation / Académie":             "D9E1F2",
    "Espace Loisirs / Tourisme Sportif":          "F2DCDB",
    "Discipline Sportive Spécifique":             "C6EFCE",
    "Fabrication / Production Sportive":          "FFE699",
    "Non Sportif":                                "F4CCCC",
}

hdrs    = [c.value for c in ws[1]]
cat_idx = hdrs.index("CATEGORIE") + 1     if "CATEGORIE"     in hdrs else None
flg_idx = hdrs.index("FLAG_REVISION") + 1 if "FLAG_REVISION" in hdrs else None

for cell in ws[1]:
    cell.font      = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    cell.fill      = PatternFill("solid", start_color="1F4E79")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 28

for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    cat_val = row[cat_idx-1].value if cat_idx else ""
    color   = CAT_COLORS.get(str(cat_val), "FFFFFF")
    for cell in row:
        cell.font      = Font(name="Arial", size=9)
        cell.alignment = Alignment(vertical="center")
    if cat_idx:
        row[cat_idx-1].fill = PatternFill("solid", start_color=color)
    if flg_idx and "RÉVISER" in str(row[flg_idx-1].value):
        row[flg_idx-1].fill = PatternFill("solid", start_color="FCE4D6")

for col in ws.columns:
    w = max((len(str(c.value)) if c.value else 0) for c in col)
    ws.column_dimensions[get_column_letter(col[0].column)].width = min(w+3, 45)
ws.freeze_panes = "A2"

# Summary sheet
ws2 = wb.create_sheet("Summary")
summary_rows = [
    ("Classification Summary v3", None, True),
    ("Run date", RUN_DATE, False),
    ("Total records", total, False),
    ("Flagged for review", int(flagged), False),
    ("", "", False),
    ("── CATEGORY DISTRIBUTION ──", None, True),
] + [(cat, int(cnt), False) for cat, cnt in dist.items()] + [
    ("", "", False),
    ("── METHOD BREAKDOWN ──", None, True),
] + [(m, int(cnt), False) for m, cnt in method.items()]

for i, (a, b, bold) in enumerate(summary_rows, 1):
    ws2[f"A{i}"] = a
    ws2[f"B{i}"] = b
    ws2[f"A{i}"].font = Font(name="Arial", bold=bold, size=10)
    ws2[f"B{i}"].font = Font(name="Arial", size=10)
ws2.column_dimensions["A"].width = 50
ws2.column_dimensions["B"].width = 15
wb.save(OUTPUT_EXCEL)

# ─── THESIS LOG ───────────────────────────────────────────────────────────────
log = []
def L(t=""): log.append(t)

L("=" * 70)
L("  CLASSIFICATION LOG v3 — CORRECTIONS FROM MANUAL REVIEW")
L(f"  Run: {RUN_DATE}  |  Records: {total}")
L("=" * 70)
L("""
CORRECTIONS APPLIED IN v3 (based on manual review of 651 flagged records):

  1. NEW CATEGORY: Cité Olympique / Infrastructure Nationale
     'الحي الوطني الرياضي' was misclassified as Salle de Sport.
     This refers to Tunisia's national sports complex (Cité Sportive),
     not a standard sports hall. Added as highest-priority category.

  2. FIX: 'التصرف في القاعات الرياضية وإدارتها' → Commerce Sportif
     Managing/operating sports halls is a commercial activity,
     not the same as running a sports hall directly.

  3. FIX: 'تجهيز وتهيئة المسابح' → Construction/Infrastructure
     Swimming pool fitting/installation is construction, not a discipline.
     Priority of Construction raised above Discipline Sportive.

  4. FIX: 'Confection des articles de golf' → Fabrication/Production
     Manufacturing golf articles is fabrication, not a sport discipline.
     Fabrication priority raised above Commerce.

  5. FIX: 'بيع تجهيزات المسابح بالجملة' → Commerce Sportif
     Wholesale equipment sales belong to Commerce, not Discipline.

  6. ADDED KEYWORDS from flagged records:
     - Événementiel: 'تنظيم مسابقات الرهان الرياضي', 'التنسيق الدولي'
     - Espace Loisirs: 'التنشيط الرياضي بالشواطئ', 'الرياضة والترفيه'
     - Construction: 'تركيب الملاعب', 'صيانة وتسيير المنشآت الرياضية'
     - Commerce: 'تجارة المواد الموجهة للقطاع الرياضي',
                 'بيع لوازم الرياضة والملابس الجاهزة'
""")

L("FINAL RESULTS")
L(f"  {'Category':<50} {'Count':>6}  {'%':>6}")
L(f"  {'─'*50}  {'─'*6}  {'─'*6}")
for cat, cnt in dist.items():
    L(f"  {cat:<50} {int(cnt):>6}  {cnt/total*100:>5.1f}%")
L(f"\n  Flagged for review: {flagged} ({flagged/total*100:.1f}%)")

with open(OUTPUT_LOG, "w", encoding="utf-8") as f:
    f.write("\n".join(log))

print(f"      → Log: {OUTPUT_LOG}")
print(f"\n✅ DONE — classified_v3.xlsx ready")