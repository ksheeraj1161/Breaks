import fitz          # PyMuPDF
import re
import pandas as pd

PDF_PATH = "Break_ops.pdf"
OUTPUT_XLSX = "cas_transactions.xlsx"

# ---------------------------
# Regex patterns
# ---------------------------
date_pattern = re.compile(r"^\d{2}-[A-Za-z]{3}-\d{4}")
pan_pattern  = re.compile(r"PAN\s*[:\-]?\s*([A-Z0-9]{10})")

# ---------------------------
# Storage
# ---------------------------
records = []

trust_name = None
trust_pan = None
current_folio = None
current_fund = None
last_main_txn = None

# ---------------------------
# Helper function
# ---------------------------
def safe_float(x):
    x = x.replace(",", "").strip()
    return float(x) if x not in ["", "-", "NA", "N.A."] else None

# ---------------------------
# Read PDF
# ---------------------------
doc = fitz.open(PDF_PATH)

for page_index in range(len(doc)):
    page = doc[page_index]
    text = page.get_text("text")   # raw reading
    lines = [ln.strip() for ln in text.split("\n") if ln.strip()]

    for line in lines:

        # **************************************
        #            PAN extraction
        # **************************************
        if trust_pan is None:
            m = pan_pattern.search(line)
            if m:
                trust_pan = m.group(1)

        # **************************************
        #            Trust Name
        # **************************************
        if "Trustees" in line and "Private" in line:
            trust_name = line

        # **************************************
        #          Folio Number
        # **************************************
        if "Folio No" in line:
            part = line.split("Folio No")[-1]
            part = part.replace(":", "").strip()
            current_folio = part
            last_main_txn = None
            continue

        # **************************************
        #        Fund Name / Scheme Name
        # **************************************
        if "Fund" in line and ("Plan" in line or "Option" in line):
            current_fund = line

        # **************************************
        #        Detect Transaction row
        # **************************************
        if not date_pattern.match(line):
            continue

        # Split into columns using multiple spaces
        cols = re.split(r"\s{2,}", line)

        if len(cols) < 3:
            continue

        tx_date = cols[0].strip()
        tx_desc = cols[1].strip()

        amount = safe_float(cols[2]) if len(cols) >= 3 else None
        units  = safe_float(cols[3]) if len(cols) >= 4 else None
        nav    = safe_float(cols[4]) if len(cols) >= 5 else None

        desc_lower = tx_desc.lower()

        # **************************************
        #     STAMP DUTY (attach to last txn)
        # **************************************
        if "stamp" in desc_lower:
            if last_main_txn and last_main_txn["TransactionType"] == "Purchase":
                last_main_txn["StampDuty"] = amount
            continue

        # **************************************
        #     STT (attach to last txn)
        # **************************************
        if "stt" in desc_lower:
            if last_main_txn and last_main_txn["TransactionType"] == "Redemption":
                last_main_txn["STT"] = amount
            continue

        # **************************************
        # MAIN TRANSACTION ROW
        # **************************************
        if ("purchase" in desc_lower or 
            "sip" in desc_lower or 
            "switch in" in desc_lower):
            tx_type = "Purchase"
        elif ("redemption" in desc_lower or 
              "redeem" in desc_lower or 
              "switch out" in desc_lower):
            tx_type = "Redemption"
        else:
            tx_type = "Other"

        record = {
            "TrustName": trust_name,
            "TrustFolioNumber": current_folio,
            "FundName": current_fund,
            "TransactionDate": tx_date,
            "TransactionType": tx_type,
            "StampDuty": None,
            "STT": None,
            "Amount": amount,
            "Units": units,
            "NAV": nav,
            "TrustPAN": trust_pan,
            "DescriptionRaw": tx_desc,
            "Page": page_index + 1,
        }

        records.append(record)
        last_main_txn = record

doc.close()

# ---------------------------
# Save as Excel
# ---------------------------
df = pd.DataFrame(records)

df = df[
    [
        "TrustName",
        "TrustFolioNumber",
        "FundName",
        "TransactionDate",
        "TransactionType",
        "StampDuty",
        "STT",
        "Amount",
        "Units",
        "NAV",
        "TrustPAN",
        "DescriptionRaw",
        "Page",
    ]
]

df.to_excel(OUTPUT_XLSX, index=False)
print("Done! Extracted", len(df), "rows into", OUTPUT_XLSX)
