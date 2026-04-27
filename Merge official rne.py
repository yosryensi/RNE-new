import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─── CONFIG ───────────────────────────────────────────────────────────────────
OFFICIAL_FILE = "entreprises sport.xlsx"   # <-- change to your actual filename
RNE_CSV_FILE  = "rne_sport_entities_ALL_MERGED.csv"     # <-- change to your actual filename
OUTPUT_FILE   = "merged_sport_dataset.xlsx"
KEY           = "identifiantUnique"        # join key in RNE
OFFICIAL_KEY  = "IDENTIFIANT_UNIQUE"       # join key in official dataset
# ──────────────────────────────────────────────────────────────────────────────

# RNE fields to bring in (drop internal merge metadata columns)
RNE_FIELDS_TO_KEEP = [
    "identifiantUnique",
    "bureau_code", "bureau_fr", "bureau_ar",
    "denomination", "denominationLatin",
    "nomCommercialFr", "nomCommercialAr",
    "categorieRegistre", "typeRegistre",
    "etatRegistreFr", "etatRegistreAr",
    "objetActivitePrincipaleFr", "objetActivitePrincipaleAr",
    "rueAr", "rueFr", "codePostal",
    "villeAr", "villeFr", "gouvernorat",
    "categorie_sport",
    "_field", "_keyword", "_lang",
]

print("📥 Loading official dataset...")
official = pd.read_excel(OFFICIAL_FILE, dtype={OFFICIAL_KEY: str})
official[OFFICIAL_KEY] = official[OFFICIAL_KEY].str.strip()
print(f"   → {len(official)} rows")

print("📥 Loading RNE scraped CSV...")
rne = pd.read_csv(RNE_CSV_FILE, dtype={KEY: str}, low_memory=False)
rne[KEY] = rne[KEY].str.strip()

# Keep only relevant columns that exist
cols_present = [c for c in RNE_FIELDS_TO_KEEP if c in rne.columns]
rne = rne[cols_present].drop_duplicates(subset=[KEY])
print(f"   → {len(rne)} unique records")

print("🔗 Merging on IDENTIFIANT_UNIQUE...")
merged = official.merge(
    rne.rename(columns={KEY: OFFICIAL_KEY}),
    on=OFFICIAL_KEY,
    how="left",
    suffixes=("_official", "_rne")
)

# Flag match status
merged["RNE_MATCH"] = merged["bureau_fr"].notna().map({True: "MATCHED", False: "NOT_FOUND_IN_RNE"})

matched    = (merged["RNE_MATCH"] == "MATCHED").sum()
not_found  = (merged["RNE_MATCH"] == "NOT_FOUND_IN_RNE").sum()
print(f"   ✅ Matched:       {matched}")
print(f"   ❌ Not in RNE:    {not_found}  (likely gov/ministry)")
print(f"   📊 Total output:  {len(merged)}")

# ─── WRITE EXCEL ──────────────────────────────────────────────────────────────
print("💾 Writing Excel output...")
merged.to_excel(OUTPUT_FILE, index=False, sheet_name="Merged Dataset")

wb = load_workbook(OUTPUT_FILE)
ws = wb.active

# Styles
header_font    = Font(name="Arial", bold=True, color="FFFFFF", size=10)
header_fill    = PatternFill("solid", start_color="1F4E79")
matched_fill   = PatternFill("solid", start_color="E2EFDA")   # light green
notfound_fill  = PatternFill("solid", start_color="FCE4D6")   # light orange
center_align   = Alignment(horizontal="center", vertical="center", wrap_text=True)
thin_border    = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin")
)

# Find RNE_MATCH column index
headers = [cell.value for cell in ws[1]]
match_col_idx = headers.index("RNE_MATCH") + 1  # 1-based

# Style header row
for cell in ws[1]:
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = center_align
    cell.border = thin_border

ws.row_dimensions[1].height = 30

# Style data rows
for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    match_val = row[match_col_idx - 1].value
    fill = matched_fill if match_val == "MATCHED" else notfound_fill
    for cell in row:
        cell.font = Font(name="Arial", size=9)
        cell.alignment = Alignment(wrap_text=False, vertical="center")
        cell.border = thin_border
    # Highlight entire row lightly based on match
    row[match_col_idx - 1].fill = fill

# Auto-fit column widths (capped at 40)
for col in ws.columns:
    max_len = max((len(str(c.value)) if c.value else 0) for c in col)
    ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 40)

# Freeze header row
ws.freeze_panes = "A2"

# Add summary sheet
ws_summary = wb.create_sheet("Summary")
ws_summary["A1"] = "Merge Summary"
ws_summary["A1"].font = Font(bold=True, size=12, name="Arial")
ws_summary["A2"] = "Total records (official dataset)"
ws_summary["B2"] = len(official)
ws_summary["A3"] = "Matched with RNE"
ws_summary["B3"] = matched
ws_summary["A4"] = "Not found in RNE (gov/ministry)"
ws_summary["B4"] = not_found
ws_summary["A5"] = "Match rate"
ws_summary["B5"] = f"=B3/B2"
ws_summary["B5"].number_format = "0.0%"

for row in ws_summary.iter_rows(min_row=2, max_row=5, min_col=1, max_col=2):
    for cell in row:
        cell.font = Font(name="Arial", size=10)
ws_summary.column_dimensions["A"].width = 35
ws_summary.column_dimensions["B"].width = 15

wb.save(OUTPUT_FILE)
print(f"\n✅ Done! Output saved to: {OUTPUT_FILE}")
print(f"   → 'Merged Dataset' sheet: full enriched data")
print(f"   → 'Summary' sheet: match statistics")
print(f"\n💡 Tip: Filter RNE_MATCH = 'NOT_FOUND_IN_RNE' to isolate gov/ministry enterprises for separate handling.")