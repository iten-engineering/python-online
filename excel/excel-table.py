import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

df = pd.DataFrame(
    {
        "Artikel": ["Sägeblatt", "Zwinge", "Fräser"],
        "Menge": [4, 6, 2],
        "Preis_CHF": [24.50, 38.00, 52.00],
    }
)

file_path = "excel-table-output.xlsx"
sheet_name = "Daten"

# 1. Write DataFrame without the default index column
with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name=sheet_name, index=False)

# 2. Load workbook and define the exact cell range (e.g., A1:C4)
wb = load_workbook(file_path)
ws = wb[sheet_name]

max_col = get_column_letter(ws.max_column)
max_row = ws.max_row
ref = f"A1:{max_col}{max_row}"

# 3. Create and style the Excel Table (displayName must have no spaces)
table = Table(displayName="ArtikelTabelle", ref=ref)
style = TableStyleInfo(
    name="TableStyleMedium9",
    showFirstColumn=False,
    showLastColumn=False,
    showRowStripes=True,
    showColumnStripes=False,
)
table.tableStyleInfo = style

ws.add_table(table)
wb.save(file_path)