import json
import re
from pathlib import Path
import pandas as pd

EXCEL_PATH = Path("data/Note History Ticket Maintanance.xlsx")
HTML_PATH = Path("index.html")

if not EXCEL_PATH.exists():
    raise FileNotFoundError(f"File Excel tidak ditemukan: {EXCEL_PATH}")

if not HTML_PATH.exists():
    raise FileNotFoundError(f"File HTML tidak ditemukan: {HTML_PATH}")

# Baca sheet pertama secara default; sesuaikan header jika baris judul ada di atasnya
xls = pd.ExcelFile(EXCEL_PATH)
sheet_name = xls.sheet_names[0]

df = pd.read_excel(EXCEL_PATH, sheet_name=sheet_name, header=2)
df = df.dropna(how="all")

# Bersihkan spasi berlebih di nama kolom
df.columns = [str(col).strip() for col in df.columns]

records = json.loads(df.to_json(orient="records", date_format="iso"))

html = HTML_PATH.read_text(encoding="utf-8")
pattern = r"(<!-- DATA_START -->)(.*?)(<!-- DATA_END -->)"
replacement = (
    rf"\1\n<script>window.DASHBOARD_DATA = {json.dumps(records, ensure_ascii=False)};</script>\n\3"
)

new_html, count = re.subn(pattern, replacement, html, flags=re.DOTALL)
if count == 0:
    raise RuntimeError(
        "Marker <!-- DATA_START --> dan <!-- DATA_END --> belum ditemukan di index.html"
    )

HTML_PATH.write_text(new_html, encoding="utf-8")
print(f"Sheet '{sheet_name}': berhasil mengupdate {len(records)} baris ke index.html")
