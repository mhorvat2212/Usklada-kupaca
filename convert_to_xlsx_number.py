import xml.etree.ElementTree as ET
import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
import re

# === PUTANJA DO XML DATOTEKE ===
xml_file = "camt053.xml"
output_file = "izvod.xlsx"

# Učitaj XML
tree = ET.parse(xml_file)
root = tree.getroot()

# Funkcija za ignoriranje namespace-a
def strip_ns(tag):
    return tag.split("}")[-1]

data = []

def strip_text_before_number(text):
    if text:
        match = re.search(r'\d.*', text)
        return match.group(0).lstrip('0') if match else ""
    return ""

def extract_common_part(col_a, col_b):
    # Dohvati prvi blok brojeva iz stupca B
    match = re.match(r'\d+', col_b)
    if not match:
        return ""

    part = match.group(0)

    # Provjerite završava li stupac A tim brojem
    if col_a.startswith(part) or col_a.endswith(part):
        return part

    return ""

for ntry in root.iter():
    if strip_ns(ntry.tag) == "Ntry":
        
        iznos = ""
        tip = ""
        naziv = ""
        poziv = ""
        opis = ""
        ref_full = ""
        remittance = ""

        for child in ntry.iter():
            tag = strip_ns(child.tag)

            if tag == "Amt":
                iznos = child.text

            if tag == "CdtDbtInd":
                tip = child.text

            if tag == "Nm":
                # Prvi Nm unutar RltdPties uzimamo kao naziv
                if naziv == "":
                    naziv = child.text

            if tag == "Ref" and ref_full == "":
                ref_full = strip_text_before_number(child.text) or ""

            if tag == "AddtlRmtInf":
                remittance = strip_text_before_number(child.text) or ""

        poziv = extract_common_part(ref_full, remittance)
        opis = remittance

        uplata = ""
        isplata = ""

        if tip == "CRDT":
            uplata = iznos
        elif tip == "DBIT":
            isplata = iznos

        data.append({
            "Naziv primatelja/platitelja": naziv,
            "Poziv na broj platitelja/primatelja": poziv,
            "Opis plaćanja": opis,
            "Isplata": isplata,
            "Uplata": uplata
        })

# Kreiraj DataFrame
df = pd.DataFrame(data)

# Spremi u Excel
df.to_excel(output_file, index=False)

wb = load_workbook("izvod.xlsx")
ws = wb.active

def parse_number(val):
    if not isinstance(val, str):
        return val
    s = val.strip().replace(" ", "")
    if re.match(r"^-?\d{1,3}(\.\d{3})*,\d+$", s):
        s = s.replace(".", "").replace(",", ".")
    elif re.match(r"^-?\d+,\d+$", s):
        s = s.replace(",", ".")
    try:
        return float(s) if "." in s else int(s)
    except:
        return val

for row in ws.iter_rows():
    for cell in row:
        cell.value = parse_number(cell.value)

# ---- STVARANJE EXCEL TABLICE ----

# Dohvati zadnji redak i stupac s podacima
max_row = ws.max_row
max_col = ws.max_column

# Definiraj raspon tablice (pod pretpostavkom da su zaglavlja u prvom retku)
from openpyxl.utils import get_column_letter
table_range = f"A1:{get_column_letter(max_col)}{max_row}"

# Izradi tablicu
table = Table(displayName="Table1", ref=table_range)

# Dodaj stil
style = TableStyleInfo(
    name="TableStyleMedium9",
    showFirstColumn=False,
    showLastColumn=False,
    showRowStripes=True,
    showColumnStripes=False
)

table.tableStyleInfo = style
ws.add_table(table)

wb.save("izvod.xlsx")
