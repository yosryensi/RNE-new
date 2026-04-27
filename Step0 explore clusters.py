"""
=============================================================================
STEP 0 — EXPLORE & CLUSTER DETAIL_ACTIVITE_ARABE
Goal: discover natural categories from the Arabic activity field
      before building any classification model.

Output: exploration_clusters.txt  — human-readable cluster report
        exploration_raw.xlsx      — all unique values + cluster assignment
=============================================================================
"""

import pandas as pd
import numpy as np
import re
from collections import Counter, defaultdict
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity
from sklearn.cluster import AgglomerativeClustering
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ─── CONFIG ───────────────────────────────────────────────────────────────────
MERGED_FILE   = "merged_sport_dataset.xlsx"
OUT_TXT       = "exploration_clusters.txt"
OUT_XLSX      = "exploration_raw.xlsx"
N_CLUSTERS    = 12   # we'll try 12, adjust after seeing results
# ──────────────────────────────────────────────────────────────────────────────

print("=" * 65)
print("  DETAIL_ACTIVITE_ARABE — EXPLORATION & CLUSTERING")
print("=" * 65)

# ─── LOAD ─────────────────────────────────────────────────────────────────────
print("\n📥 Loading dataset...")
df = pd.read_excel(MERGED_FILE, sheet_name="Merged Dataset", dtype=str).fillna("")
print(f"   → {len(df)} total records")

# Combine Arabic activity fields for richer signal
arabic_fields = ["DETAIL_ACTIVITE_ARABE", "objetActivitePrincipaleAr",
                 "OBJECT_ASSOCIATION"]
arabic_fields = [f for f in arabic_fields if f in df.columns]

df["_arabic_combined"] = df[arabic_fields].apply(
    lambda r: " | ".join([v.strip() for v in r if v.strip() and v != "nan"]), axis=1
)

# Also keep French for reference
fr_fields = ["DETAIL_ACTIVITE_FR", "objetActivitePrincipaleFr"]
fr_fields = [f for f in fr_fields if f in df.columns]
df["_fr_combined"] = df[fr_fields].apply(
    lambda r: " | ".join([v.strip() for v in r if v.strip() and v != "nan"]), axis=1
)

# ─── FREQUENCY ANALYSIS ───────────────────────────────────────────────────────
print("\n🔍 Raw frequency of DETAIL_ACTIVITE_ARABE values...")

raw_counts = df["DETAIL_ACTIVITE_ARABE"].str.strip().value_counts()
empty_count = (df["DETAIL_ACTIVITE_ARABE"].str.strip() == "").sum()
filled_count = len(df) - empty_count

print(f"   → Filled:  {filled_count} ({filled_count/len(df)*100:.1f}%)")
print(f"   → Empty:   {empty_count}  ({empty_count/len(df)*100:.1f}%)")
print(f"   → Unique values: {len(raw_counts)}")
print(f"\n   Top 30 most frequent values:")
for val, cnt in raw_counts.head(30).items():
    bar = "█" * min(cnt, 40)
    print(f"      {cnt:>4}x  {val[:60]:<60}  {bar}")

# ─── ARABIC KEYWORD EXTRACTION ────────────────────────────────────────────────
print("\n📖 Extracting Arabic keyword signals...")

# Arabic words only (3+ chars)
all_arabic_text = " ".join(df["_arabic_combined"].tolist())
arabic_words = re.findall(r'[\u0600-\u06FF]{3,}', all_arabic_text)
word_freq = Counter(arabic_words).most_common(60)

print(f"\n   Top 40 Arabic words across all activity descriptions:")
for word, cnt in word_freq[:40]:
    print(f"      {cnt:>5}x  {word}")

# ─── CLUSTER ANALYSIS ─────────────────────────────────────────────────────────
print(f"\n🧩 Clustering unique Arabic activity values (k={N_CLUSTERS})...")

# Work on non-empty values only
active = df[df["_arabic_combined"].str.strip() != ""].copy()
active["_arabic_combined"] = active["_arabic_combined"].str.strip()

# Get unique activity strings weighted by count
unique_activities = active["_arabic_combined"].value_counts().reset_index()
unique_activities.columns = ["activity", "count"]
print(f"   → {len(unique_activities)} unique activity strings to cluster")

# TF-IDF on Arabic text (character n-grams work best for Arabic)
vectorizer = TfidfVectorizer(
    analyzer="char_wb",
    ngram_range=(2, 4),
    max_features=8000,
    sublinear_tf=True,
    min_df=1,
)
X = vectorizer.fit_transform(unique_activities["activity"].tolist())

# Cosine similarity matrix
print("   → Computing cosine similarity matrix...")
cos_sim = cosine_similarity(X)
# Convert to distance for clustering
distance_matrix = np.clip(1 - cos_sim, 0, 2)

# Agglomerative clustering (uses precomputed distances)
print(f"   → Agglomerative clustering into {N_CLUSTERS} clusters...")
clusterer = AgglomerativeClustering(
    n_clusters=N_CLUSTERS,
    metric="precomputed",
    linkage="average",
)
labels = clusterer.fit_predict(distance_matrix)
unique_activities["cluster"] = labels

# ─── PRINT CLUSTERS ───────────────────────────────────────────────────────────
print("\n" + "=" * 65)
print("  CLUSTER CONTENTS — use this to define your taxonomy")
print("=" * 65)

cluster_summaries = []
for c in sorted(unique_activities["cluster"].unique()):
    subset = unique_activities[unique_activities["cluster"] == c].sort_values("count", ascending=False)
    total_in_cluster = subset["count"].sum()
    top_items = subset.head(10)
    
    print(f"\n  ── CLUSTER {c+1:02d} ──  ({total_in_cluster} records, {len(subset)} unique values)")
    for _, row in top_items.iterrows():
        print(f"     {row['count']:>4}x  {row['activity'][:70]}")
    if len(subset) > 10:
        print(f"     ... and {len(subset)-10} more unique values")
    
    cluster_summaries.append({
        "cluster_id": c + 1,
        "total_records": int(total_in_cluster),
        "unique_values": len(subset),
        "top_5": subset.head(5)["activity"].tolist(),
    })

# ─── ALSO SHOW EMPTY ONES ─────────────────────────────────────────────────────
print(f"\n  ── RECORDS WITH NO ARABIC ACTIVITY ──  ({empty_count} records)")
empty_df = df[df["_arabic_combined"].str.strip() == ""][
    ["IDENTIFIANT_UNIQUE", "DENOMINATION", "_fr_combined"]
].head(20)
for _, row in empty_df.iterrows():
    print(f"     {row['DENOMINATION'][:50]:<50}  FR: {row['_fr_combined'][:40]}")

# ─── SAVE TXT REPORT ──────────────────────────────────────────────────────────
lines = []
lines.append("=" * 70)
lines.append("  DETAIL_ACTIVITE_ARABE — CLUSTER EXPLORATION REPORT")
lines.append(f"  Total records: {len(df)}  |  Filled: {filled_count}  |  Empty: {empty_count}")
lines.append("=" * 70)
lines.append("\nINSTRUCTION: Review each cluster below and assign a category name.")
lines.append("This will become your classification taxonomy.\n")

for s in cluster_summaries:
    lines.append(f"\n{'─'*60}")
    lines.append(f"  CLUSTER {s['cluster_id']:02d}  —  {s['total_records']} records  ({s['unique_values']} unique values)")
    lines.append(f"  → YOUR CATEGORY NAME: _______________________________")
    lines.append(f"  Top values:")
    for v in s["top_5"]:
        lines.append(f"     • {v[:70]}")

lines.append(f"\n{'─'*60}")
lines.append(f"  EMPTY ACTIVITY FIELD  —  {empty_count} records")
lines.append(f"  → Strategy: use DENOMINATION + DETAIL_ACTIVITE_FR as fallback")

lines.append("\n\nTOP 40 ARABIC KEYWORDS (for rule design):")
for word, cnt in word_freq[:40]:
    lines.append(f"   {cnt:>5}x  {word}")

with open(OUT_TXT, "w", encoding="utf-8") as f:
    f.write("\n".join(lines))
print(f"\n📄 Cluster report saved: {OUT_TXT}")

# ─── SAVE XLSX ────────────────────────────────────────────────────────────────
# Map cluster back to original df
activity_to_cluster = dict(zip(unique_activities["activity"], unique_activities["cluster"] + 1))
active["_cluster"] = active["_arabic_combined"].map(activity_to_cluster)

export = active[
    ["IDENTIFIANT_UNIQUE", "DENOMINATION", "DETAIL_ACTIVITE_ARABE",
     "DETAIL_ACTIVITE_FR", "_arabic_combined", "_cluster"]
].copy()
export.columns = [
    "IDENTIFIANT_UNIQUE", "DENOMINATION", "DETAIL_ACTIVITE_ARABE",
    "DETAIL_ACTIVITE_FR", "COMBINED_ARABIC", "CLUSTER_ID"
]
export = export.sort_values("CLUSTER_ID")

export.to_excel(OUT_XLSX, index=False, sheet_name="Clusters")

wb = __import__("openpyxl").load_workbook(OUT_XLSX)
ws = wb.active

CLUSTER_COLORS = [
    "DAEEF3","FCE4D6","E2EFDA","FFF2CC","D9E1F2","F2DCDB",
    "EDEDED","C6EFCE","FFEB9C","F8CBAD","B8CCE4","E4DFEC"
]
hdrs = [c.value for c in ws[1]]
cl_idx = hdrs.index("CLUSTER_ID") + 1

for cell in ws[1]:
    cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    cell.fill = PatternFill("solid", start_color="1F4E79")
    cell.alignment = Alignment(horizontal="center", vertical="center")

for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    cl_val = row[cl_idx - 1].value
    try:
        color = CLUSTER_COLORS[(int(cl_val) - 1) % len(CLUSTER_COLORS)]
    except:
        color = "FFFFFF"
    for cell in row:
        cell.font = Font(name="Arial", size=9)
        cell.alignment = Alignment(vertical="center")
    row[cl_idx - 1].fill = PatternFill("solid", start_color=color)

for col in ws.columns:
    max_len = max((len(str(c.value)) if c.value else 0) for c in col)
    ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 3, 50)

ws.freeze_panes = "A2"
wb.save(OUT_XLSX)
print(f"📊 Cluster Excel saved: {OUT_XLSX}")

print(f"""
✅ DONE — Next steps:
   1. Open '{OUT_TXT}' and name each cluster
   2. Share the cluster names here
   3. We rebuild the classification rules based on YOUR taxonomy
   4. Then apply the final model on all 4213 records
""")