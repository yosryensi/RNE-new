"""
=============================================================================
CLASSIFICATION v4 — No API version
Layers:
  0 - Exclusion
  1 - Keyword matching (priority-ordered)
  2 - Cosine similarity fallback
  3 - Manual corrections (paste flagged results back here)

Output:
  classified_v4.xlsx   → 3 sheets: Classified / Flagged_Review / Summary
  classification_log_v4.txt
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
OUTPUT_EXCEL     = "classified_v4.xlsx"
OUTPUT_LOG       = "classification_log_v4.txt"
COSINE_THRESHOLD = 0.25
# ──────────────────────────────────────────────────────────────────────────────

# ─── MANUAL CORRECTIONS ───────────────────────────────────────────────────────
# Format: "IDENTIFIANT_UNIQUE": "Category Name"
# After reviewing Flagged_Review sheet, paste corrections here and re-run.
MANUAL_CORRECTIONS = {
    # "0001234A": "Commerce Sportif",
}
# ──────────────────────────────────────────────────────────────────────────────

RUN_DATE = datetime.now().strftime("%Y-%m-%d %H:%M")
print("=" * 65)
print("  SPORT ENTERPRISE CLASSIFICATION v4 (no API)")
print(f"  {RUN_DATE}")
print("=" * 65)

TAXONOMY = {
    "Cité Olympique / Infrastructure Nationale": {
        "priority": 1,
        "ar_keywords": [
            "الحي الوطني الرياضي", "المدينة الرياضية",
            "المركب الرياضي الوطني", "المركب الأولمبي",
        ],
        "fr_keywords": ["cite olympique", "complexe sportif national"],
        "prototypes":  ["الحي الوطني الرياضي", "المدينة الرياضية الوطنية"],
    },
    "Fabrication / Production Sportive": {
        "priority": 2,  # BEFORE Commerce and Loisirs
        "ar_keywords": [
            "صنع جميع أنواع الأحذية",
            "صناعة الملابس الرياضية",
            "صنع الملابس الرياضية",
            "صناعة وبيع الملابس الرياضية",
            "صناعة الأحذية الرياضية",
            "صناعة الأحذية الرياضية وما شابهها",
            "صناعة وتوزيع جميع الملابس",
            "صناعة ادوات الرياضة",
            "صناعة ادوات الرياضة والترفيه",
            "كل ما يتعلق برياضة النعوص",
            "انتاج وبيع جميع اللوازم الرياضية",
            "انتاج الملابس",
            "انتاج-تسويق الملابس",
            "بيع وشراء وصناعة الأدوات الرياضية",
            "ملابس جاهزة بالتفصيل",
            "صناعة جميع أنواع الأحذية",
        ],
        "fr_keywords": [
            "confection des articles de golf",
            "confection sportive",
            "fabrication articles de sport",
            "production vetements sport",
            "confection vetements sport",
            "confection articles",
        ],
        "prototypes": [
            "صناعة وبيع الملابس الرياضية",
            "انتاج الملابس",
            "confection des articles de golf et sports wear",
            "صناعة ادوات الرياضة والترفيه",
        ],
    },
    "Construction / Infrastructure Sportive": {
        "priority": 3,  # BEFORE Discipline
        "ar_keywords": [
            "بناء الملاعب الرياضية",
            "انجاز ملاعب", "انجاز ملعب",
            "بناء ملاعب", "إنشاء الملاعب",
            "تهيئة الملاعب", "انجاز ملاعب التنس",
            "بناء وتجهيز الملاعب",
            "بيع لوازم الرياضة وبناء الملاعب",
            "تركيب الملاعب",
            "تجهيز وتهيئة المسابح",
            "تجهيز المسابح",
            "إنجاز وتجهيز المسابح",
            "صيانة وتسيير المنشآت الرياضية",
            "صيانة المنشآت الرياضية",
        ],
        "fr_keywords": [
            "construction terrains", "amenagement terrains sportifs",
            "construction stades", "construction piscines",
        ],
        "prototypes": [
            "بناء الملاعب الرياضية",
            "انجاز ملاعب التنس",
            "تجهيز وتهيئة المسابح",
        ],
    },
    "Salle de Sport / Centre Sportif": {
        "priority": 4,
        "ar_keywords": [
            "قاعة رياضة", "قاعة رياضية",
            "قاعة خاصة للرياضة", "استغلال قاعة",
            "قاعة وتدريب", "قاعة  رياضة",
            "( قاعة رياضة )", "(قاعة رياضة)",
            "مركز رياضي", "مركز تدريب رياضي",
            "مركز تكوين رياضي",
            "قاعة رياضة وتدريب", "قاعة رياضة خاصة",
        ],
        "fr_keywords": [
            "salle de sport", "salle/centre sport",
            "salle sport", "centre sport", "centre sportif",
            "salle d'entrainement", "salle entrainement",
            "salle/centre sport ou entrainement",
            "salle sport et/ou entrai",
        ],
        "prototypes": [
            "قاعة رياضة", "استغلال قاعة رياضة",
            "مركز رياضي وتدريب", "salle de sport",
        ],
    },
    "Commerce Sportif": {
        "priority": 5,
        "ar_keywords": [
            "التصرف في القاعات الرياضية وإدارتها",
            "إدارة القاعات الرياضية",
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
            "بيع الدراجات", "تجارة الدراجات",
            "بيع الملابس الرياضية بالتفصيل",
            "تجارة بالجملة",
            "تجارة وتوزيع المواد الرياضية",
            "تجارة المواد الموجهة للقطاع الرياضي",
            "تجارة وتوريد الأجهزة الرياضية",
            "تجارة وكيل مستلزمات الجلد والرياضة",
            "بيع لوازم الرياضة والملابس الجاهزة",
            "تجهيزات رياضية",
            "تجارة التجهيزات الرياضية",
            "تجارة وبيع الأحذية وكل مستلزمات الجلد والرياضة",
            "التوريد والتصدير",
            "توريد وتصدير المعدات الرياضية",
        ],
        "fr_keywords": [
            "vente articles de sport", "vte art de sport",
            "commerce articles de sport",
            "vente equipements sportifs",
            "vente vetements sport",
            "articles de sport et camping",
            "vente materiel sportif",
        ],
        "prototypes": [
            "بيع لوازم الرياضة",
            "تجارة الملابس الرياضية",
            "بيع المعدات الرياضية",
            "التصرف في القاعات الرياضية وإدارتها",
        ],
    },
    "Association Sportive": {
        "priority": 6,
        "ar_keywords": [
            "جمعية رياضية", "الجمعية الرياضية",
            "جمعية للرياضة", "جمعية رياضة",
            "أنشطة رياضية أخرى", "نشاط رياضي",
        ],
        "fr_keywords": [
            "association sportive", "association de sport",
            "autres activites sportives",
        ],
        "prototypes": ["جمعية رياضية", "أنشطة رياضية أخرى"],
    },
    "Événementiel Sportif": {
        "priority": 7,
        "ar_keywords": [
            "تنظيم التظاهرات الرياضية",
            "اشهار واستشهار التظاهرات الرياضية",
            "اشهار و استشهار التظاهرات الرياضية",
            "تنشيط رياضي", "تنظيم رياضي",
            "التظاهرات الرياضية",
            "تعهد حفلات وتوجيه الرياضيين",
            "تنظيم مسابقات الرهان الرياضي",
            "التنسيق الدولي", "إدارة التظاهرات",
        ],
        "fr_keywords": [
            "organisation manifestations sportives",
            "evenementiel sportif", "animation sportive",
        ],
        "prototypes": [
            "تنظيم التظاهرات الرياضية",
            "اشهار التظاهرات الرياضية",
        ],
    },
    "Centre de Formation / Académie": {
        "priority": 8,
        "ar_keywords": [
            "مركز تكوين", "مركز تدريب",
            "تكوين رياضي", "أكاديمية", "أكاديمية رياضية",
            "مدرسة رياضية", "مستشار رياضي",
            "تدريب رياضي", "تأهيل رياضي",
        ],
        "fr_keywords": [
            "centre de formation", "academie sportive",
            "ecole de sport", "formation sportive",
        ],
        "prototypes": ["مركز تكوين رياضي", "أكاديمية رياضية للتدريب"],
    },
    "Espace Loisirs / Tourisme Sportif": {
        "priority": 9,
        "ar_keywords": [
            "فضاء ترفيهي",
            "تنشيط سياحي وقاعة رياضة",
            "ترفيه ورياضة", "مغامرات",
            "فضاء ترفيهي ورياضي", "سياحة رياضية",
            "الرياضة والترفيه",
            "التنشيط الرياضي بالشواطئ",
            "التنشيط بالشواطئ",
            "رياضة وترفيه",
        ],
        "fr_keywords": [
            "espace loisirs", "tourisme sportif",
            "loisirs sportifs", "animation plage",
        ],
        "prototypes": [
            "فضاء ترفيهي",
            "تنشيط سياحي وقاعة رياضة",
            "التنشيط الرياضي بالشواطئ",
        ],
    },
    "Discipline Sportive Spécifique": {
        "priority": 10,
        "ar_keywords": [
            "الفروسية", "كرة القدم", "كرة الطاولة", "كرة الطائرة",
            "السباحة", "المسابح", "الجودو", "الكاراتيه", "الملاكمة",
            "التنس", "الغولف", "الرماية", "الجمباز", "الدراجات",
            "شطرنج", "كرة اليد", "الأثقال", "رفع الأثقال",
            "فنون قتالية", "الكيك بوكسينغ", "المصارعة",
            "ألعاب القوى", "كرة السلة",
        ],
        "fr_keywords": [
            "equitation", "natation", "tennis", "football", "judo",
            "karate", "boxe", "golf", "cyclisme", "escrime",
            "basket", "volleyball",
        ],
        "prototypes": ["الفروسية", "السباحة", "كرة القدم"],
    },
}

EXCLUSION_AR = [
    "مقهي", "مقهى", "بيتزاريا", "مطعم", "صيدلية", "بنك",
    "نقابة", "تنظيف بالشائح",
]
EXCLUSION_FR = ["cafe", "restaurant", "pharmacie", "banque", "coiffure"]

# ─── LOAD ─────────────────────────────────────────────────────────────────────
print("\n[1/5] Loading dataset...")
df = pd.read_excel(MERGED_FILE, sheet_name="Merged Dataset", dtype=str).fillna("")
print(f"      → {len(df)} total records")

ar_fields = [f for f in ["DETAIL_ACTIVITE_ARABE","objetActivitePrincipaleAr","OBJECT_ASSOCIATION"] if f in df.columns]
fr_fields = [f for f in ["DETAIL_ACTIVITE_FR","objetActivitePrincipaleFr","DENOMINATION"] if f in df.columns]
df["_ar"]  = df[ar_fields].apply(lambda r: " ".join(str(v) for v in r if str(v).strip()), axis=1)
df["_fr"]  = df[fr_fields].apply(lambda r: " ".join(str(v) for v in r if str(v).strip()), axis=1)
df["_all"] = df["_ar"] + " " + df["_fr"]
df["CATEGORIE"] = ""; df["METHODE"] = ""; df["CONFIANCE"] = 0.0; df["FLAG_REVISION"] = ""

# ─── LAYER 0 ──────────────────────────────────────────────────────────────────
print("\n[2/5] Layer 0 — Exclusion...")
excl = pd.Series(False, index=df.index)
for kw in EXCLUSION_AR: excl |= df["_ar"].str.contains(re.escape(kw), na=False)
for kw in EXCLUSION_FR: excl |= df["_fr"].str.lower().str.contains(re.escape(kw.lower()), na=False)
df.loc[excl, ["CATEGORIE","METHODE","CONFIANCE"]] = ["Non Sportif","EXCLUSION", 1.0]
print(f"      → Excluded: {excl.sum()}")

# ─── LAYER 1 ──────────────────────────────────────────────────────────────────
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
    print(f"      P{cfg['priority']:02d}  {cat:<50} {apply_mask.sum():>5}")

print(f"\n      → Keyword total:      {(df['METHODE']=='KEYWORD').sum()}")
print(f"      → Still unclassified: {(df['CATEGORIE']=='').sum()}")

# ─── LAYER 2 ──────────────────────────────────────────────────────────────────
print(f"\n[4/5] Layer 2 — Cosine similarity...")
unclassified_idx = df[df["CATEGORIE"] == ""].index
cosine_ok = cosine_low = 0

if len(unclassified_idx) > 0:
    all_prototypes, proto_labels = [], []
    for cat, cfg in TAXONOMY.items():
        for p in cfg["prototypes"]:
            all_prototypes.append(p); proto_labels.append(cat)

    corpus = list(df.loc[unclassified_idx, "_all"].values) + all_prototypes
    vec    = TfidfVectorizer(analyzer="char_wb", ngram_range=(2,4),
                             max_features=12000, sublinear_tf=True)
    X      = vec.fit_transform(corpus)
    n      = len(unclassified_idx)
    sim    = cosine_similarity(X[:n], X[n:])
    best_idx  = sim.argmax(axis=1)
    best_conf = sim.max(axis=1)
    best_cats = [proto_labels[i] for i in best_idx]

    for i, idx in enumerate(unclassified_idx):
        df.at[idx, "CATEGORIE"] = best_cats[i]
        df.at[idx, "CONFIANCE"] = round(float(best_conf[i]), 3)
        if best_conf[i] >= COSINE_THRESHOLD:
            df.at[idx, "METHODE"] = "COSINE"; cosine_ok += 1
        else:
            df.at[idx, "METHODE"]       = "COSINE_LOW"
            df.at[idx, "FLAG_REVISION"] = "⚠️ À RÉVISER"
            cosine_low += 1

    print(f"      → Cosine OK  (≥{COSINE_THRESHOLD}): {cosine_ok}")
    print(f"      → Cosine LOW (<{COSINE_THRESHOLD}): {cosine_low}")

# ─── LAYER 3: MANUAL CORRECTIONS ──────────────────────────────────────────────
print(f"\n[5/5] Layer 3 — Manual corrections...")
df["IDENTIFIANT_UNIQUE"] = df["IDENTIFIANT_UNIQUE"].astype(str).str.strip()
manual_applied = 0
for id_val, category in MANUAL_CORRECTIONS.items():
    mask = df["IDENTIFIANT_UNIQUE"] == str(id_val).strip()
    if mask.any():
        df.loc[mask, ["CATEGORIE","METHODE","CONFIANCE","FLAG_REVISION"]] = [category, "MANUAL", 1.0, ""]
        manual_applied += 1
print(f"      → Applied: {manual_applied} corrections")

# ─── SUMMARY ──────────────────────────────────────────────────────────────────
dist    = df["CATEGORIE"].value_counts()
method  = df["METHODE"].value_counts()
total   = len(df)
flagged = (df["FLAG_REVISION"] != "").sum()

print(f"\n      FINAL DISTRIBUTION:")
for cat, cnt in dist.items():
    bar = "█" * int(cnt/total*35)
    print(f"      {cat:<52} {cnt:>5}  {cnt/total*100:>4.1f}%  {bar}")
print(f"\n      METHOD: {dict(method)}")
print(f"      Flagged for manual review: {flagged}")

# ─── EXPORT ───────────────────────────────────────────────────────────────────
print(f"\n💾 Exporting {OUTPUT_EXCEL}...")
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
    "Événementiel Sportif":                       "FFF2CC",
    "Construction / Infrastructure Sportive":     "EDEDED",
    "Centre de Formation / Académie":             "D9E1F2",
    "Espace Loisirs / Tourisme Sportif":          "F2DCDB",
    "Discipline Sportive Spécifique":             "C6EFCE",
    "Fabrication / Production Sportive":          "FFE699",
    "Non Sportif":                                "F4CCCC",
}

wb  = load_workbook(OUTPUT_EXCEL)
ws  = wb.active
hdrs    = [c.value for c in ws[1]]
cat_idx = hdrs.index("CATEGORIE")+1     if "CATEGORIE"     in hdrs else None
flg_idx = hdrs.index("FLAG_REVISION")+1 if "FLAG_REVISION" in hdrs else None

for cell in ws[1]:
    cell.font      = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    cell.fill      = PatternFill("solid", start_color="1F4E79")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 28

for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    cat_val = row[cat_idx-1].value if cat_idx else ""
    for cell in row:
        cell.font = Font(name="Arial", size=9); cell.alignment = Alignment(vertical="center")
    if cat_idx:
        row[cat_idx-1].fill = PatternFill("solid", start_color=CAT_COLORS.get(str(cat_val), "FFFFFF"))
    if flg_idx and "RÉVISER" in str(row[flg_idx-1].value):
        row[flg_idx-1].fill = PatternFill("solid", start_color="FCE4D6")

for col in ws.columns:
    w = max((len(str(c.value)) if c.value else 0) for c in col)
    ws.column_dimensions[get_column_letter(col[0].column)].width = min(w+3, 45)
ws.freeze_panes = "A2"

# Flagged_Review sheet
flagged_df = df[df["FLAG_REVISION"] != ""][[
    "IDENTIFIANT_UNIQUE","DENOMINATION",
    "DETAIL_ACTIVITE_ARABE","DETAIL_ACTIVITE_FR",
    "CATEGORIE","CONFIANCE",
]].copy()
flagged_df["CORRECTION"] = ""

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
        cell.font = Font(name="Arial", size=9); cell.alignment = Alignment(vertical="center")
    row[corr_col-1].fill = PatternFill("solid", start_color="FFF2CC")

for col in ws_flag.columns:
    w = max((len(str(c.value)) if c.value else 0) for c in col)
    ws_flag.column_dimensions[get_column_letter(col[0].column)].width = min(w+3, 50)
ws_flag.freeze_panes = "A2"

# Summary sheet
ws2 = wb.create_sheet("Summary")
srows = [("Classification Summary v4", None, True), ("Run date", RUN_DATE, False),
         ("Total records", total, False), ("Flagged for review", int(flagged), False),
         ("Manual corrections applied", manual_applied, False), ("","",False),
         ("── CATEGORIES ──", None, True)] + [(c, int(n), False) for c,n in dist.items()] + [
         ("","",False), ("── METHODS ──", None, True)] + [(m, int(n), False) for m,n in method.items()]
for i,(a,b,bold) in enumerate(srows, 1):
    ws2[f"A{i}"] = a; ws2[f"B{i}"] = b
    ws2[f"A{i}"].font = Font(name="Arial", bold=bold, size=10)
    ws2[f"B{i}"].font = Font(name="Arial", size=10)
ws2.column_dimensions["A"].width = 52; ws2.column_dimensions["B"].width = 15
wb.save(OUTPUT_EXCEL)

print(f"      → 3 sheets: Classified | Flagged_Review ({int(flagged)} rows) | Summary")

# ─── LOG ──────────────────────────────────────────────────────────────────────
log = [
    "="*70,
    "  CLASSIFICATION LOG v4 (no API)",
    f"  Run: {RUN_DATE}  |  Records: {total}",
    "="*70,
    "",
    "PIPELINE",
    f"  Layer 0  Exclusion        : {int((df['METHODE']=='EXCLUSION').sum())}",
    f"  Layer 1  Keywords         : {int((df['METHODE']=='KEYWORD').sum())}",
    f"  Layer 2  Cosine OK        : {cosine_ok}",
    f"  Layer 2  Cosine flagged   : {cosine_low}",
    f"  Layer 3  Manual           : {manual_applied}",
    f"  Still flagged             : {flagged}",
    "",
    "BOUNDARY RULES",
    "  Fabrication (P2) = صنع/صناعة/انتاج/confection  [makes product]",
    "  Commerce    (P5) = بيع/تجارة/vente              [sells product]",
    "  Rule: صناعة AND بيع → Fabrication wins (P2 < P5)",
    "",
    "HOW TO ADD MANUAL CORRECTIONS",
    "  1. Open classified_v4.xlsx → Flagged_Review sheet",
    "  2. Fill yellow CORRECTION column with correct category name",
    "  3. Paste as: 'IDENTIFIANT_UNIQUE': 'Category' in MANUAL_CORRECTIONS dict",
    "  4. Re-run script",
    "",
    "FINAL DISTRIBUTION",
] + [f"  {c:<52} {int(n):>5}  ({n/total*100:.1f}%)" for c,n in dist.items()]

with open(OUTPUT_LOG, "w", encoding="utf-8") as f:
    f.write("\n".join(log))
print(f"      → Log: {OUTPUT_LOG}")
print(f"\n✅ DONE")
print(f"\n   NEXT: open Flagged_Review sheet → fill CORRECTION column → share here")