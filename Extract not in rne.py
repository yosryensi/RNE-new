import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

MERGED_FILE = "merged_sport_dataset.xlsx"
OUTPUT_FILE = "not_in_rne_manual_lookup.xlsx"

print("📥 Loading merged dataset...")
df = pd.read_excel(MERGED_FILE, sheet_name="Merged Dataset", dtype=str)

not_found = df[df["RNE_MATCH"] == "NOT_FOUND_IN_RNE"].copy()
print(f"   → {len(not_found)} unmatched records found")

# Keep only official columns + identifiant for manual lookup
official_cols = [
    "IDENTIFIANT_UNIQUE",
    "DENOMINATION",
    "OBJECT_ASSOCIATION",
    "IFS_ASSOCE_ASSOCIYPE_ENTIT",
    "DATE_Creation",
    "DATE_DEBUT_ACTIVITE",
    "STATUS",
    "ACTIF",
    "DETAIL_ACTIVITE_ARABE",
    "DETAIL_ACTIVITE_FR",
]
cols_to_use = [c for c in official_cols if c in not_found.columns]

# Add manual lookup columns
not_found = not_found[cols_to_use].copy()
not_found["GOUVERNORAT_MANUAL"]  = ""
not_found["BUREAU_RNE_MANUAL"]   = ""
not_found["TYPE_ENTITE"]         = ""   # e.g. Gouvernement / Ministère / Fédération
not_found["NOTES"]               = ""
not_found["STATUS_LOOKUP"]       = "À VÉRIFIER"  # default status

print("💾 Writing Excel...")
not_found.to_excel(OUTPUT_FILE, index=False, sheet_name="Not In RNE")

wb = load_workbook(OUTPUT_FILE)
ws = wb.active

# Styles
header_font  = Font(name="Arial", bold=True, color="FFFFFF", size=10)
header_fill  = PatternFill("solid", start_color="C00000")   # red — attention needed
todo_fill    = PatternFill("solid", start_color="FFF2CC")   # yellow for manual cols
done_fill    = PatternFill("solid", start_color="E2EFDA")   # green when filled
thin         = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin")
)

headers = [cell.value for cell in ws[1]]
manual_cols = ["GOUVERNORAT_MANUAL", "BUREAU_RNE_MANUAL", "TYPE_ENTITE", "NOTES", "STATUS_LOOKUP"]
manual_col_indices = [headers.index(c) + 1 for c in manual_cols if c in headers]

# Header row
for cell in ws[1]:
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = thin
ws.row_dimensions[1].height = 30

# Data rows
for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    for cell in row:
        cell.font = Font(name="Arial", size=9)
        cell.alignment = Alignment(vertical="center", wrap_text=False)
        cell.border = thin
        if cell.column in manual_col_indices:
            cell.fill = todo_fill  # highlight manual input columns

# Auto column widths
for col in ws.columns:
    max_len = max((len(str(c.value)) if c.value else 0) for c in col)
    ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 45)

ws.freeze_panes = "A2"

# Instructions sheet
ws_info = wb.create_sheet("Instructions")
instructions = [
    ("HOW TO USE THIS FILE", True),
    ("", False),
    ("This file contains 2026 enterprises from the official dataset that were NOT found in the RNE scrape.", False),
    ("These are likely government bodies, ministries, federations, or national committees.", False),
    ("", False),
    ("STEPS:", True),
    ("1. Search each IDENTIFIANT_UNIQUE on: https://www.registre-entreprises.tn", False),
    ("2. Or search DENOMINATION on the ministry / sport federation websites", False),
    ("3. Fill in GOUVERNORAT_MANUAL and BUREAU_RNE_MANUAL where found", False),
    ("4. Fill TYPE_ENTITE: e.g. Ministère / Fédération / Comité / Club / Autre", False),
    ("5. Add any NOTES (source URL, confidence, etc.)", False),
    ("6. Change STATUS_LOOKUP to: TROUVÉ / INTROUVABLE / DOUBLON", False),
    ("", False),
    ("COLUMN GUIDE:", True),
    ("IDENTIFIANT_UNIQUE     → Use this to search on RNE portal", False),
    ("DENOMINATION           → Arabic name of the enterprise", False),
    ("DETAIL_ACTIVITE_FR     → French activity description (helps identify type)", False),
    ("GOUVERNORAT_MANUAL     → Fill manually after lookup", False),
    ("BUREAU_RNE_MANUAL      → Fill manually after lookup", False),
    ("TYPE_ENTITE            → Ministère / Fédération / Club / Comité / Autre", False),
    ("STATUS_LOOKUP          → À VÉRIFIER / TROUVÉ / INTROUVABLE / DOUBLON", False),
]

for i, (text, bold) in enumerate(instructions, start=1):
    cell = ws_info[f"A{i}"]
    cell.value = text
    cell.font = Font(name="Arial", bold=bold, size=10 if bold else 9)

ws_info.column_dimensions["A"].width = 80

wb.save(OUTPUT_FILE)
print(f"\n✅ Done! Saved to: {OUTPUT_FILE}")
print(f"   → 'Not In RNE' sheet: {len(not_found)} records with manual input columns")
print(f"   → 'Instructions' sheet: how to fill in the data")
print(f"\n💡 Search portal: https://www.registre-entreprises.tn")