import re
import pdfplumber
import pandas as pd

PDF_PATH = "Break_ops.pdf"          # change this path
OUTPUT_XLSX = "cas_transactions.xlsx"

date_pattern = re.compile(r"^\d{2}-[A-Za-z]{3}-\d{4}")  # e.g. 11-Jul-2025
pan_pattern = re.compile(r"PAN\s*:\s*([A-Z0-9]{10})")

records = []

with pdfplumber.open(PDF_PATH) as pdf:
    trust_name = None
    trust_pan = None
    current_folio = None
    current_fund = None
    last_main_txn = None  # used to attach stamp duty / STT

    for page in pdf.pages:
        text = page.extract_text() or ""
        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]

        for line in lines:
            # -----------------------------
            # 1) Trust PAN
            # -----------------------------
            if trust_pan is None:
                m_pan = pan_pattern.search(line)
                if m_pan:
                    trust_pan = m_pan.group(1)

            # -----------------------------
            # 2) Trust Name (very heuristic)
            #    adjust this for your PDF.
            # -----------------------------
            if "Trustees" in line and "Private Limited" in line:
                trust_name = line

            # -----------------------------
            # 3) Folio number
            #    Example: "Folio No: 36349066 / 08"
            # -----------------------------
            if "Folio No" in line:
                # keep whole thing as Trust Folio number
                # or just the numeric part if you prefer
                # e.g. "36349066 / 08"
                parts = line.split("Folio No")
                if len(parts) > 1:
                    folio_part = parts[1]
                else:
                    folio_part = line
                folio_part = folio_part.replace(":", "").strip()
                current_folio = folio_part
                # reset last_main_txn each time folio changes
                last_main_txn = None
                continue

            # -----------------------------
            # 4) Fund name
            #    Often the line right after folio,
            #    containing "Fund" / "Plan".
            # -----------------------------
            if "Fund" in line and ("Plan" in line or "Option" in line):
                current_fund = line

            # -----------------------------
            # 5) Transaction rows
            # -----------------------------
            if not date_pattern.match(line):
                continue  # not starting with date

            # Split on 2+ spaces to separate columns
            cols = re.split(r"\s{2,}", line)
            if len(cols) < 3:
                continue

            tx_date = cols[0].strip()
            tx_desc = cols[1].strip()

            # numeric columns – amount, units, price (NAV)
            amount = None
            units = None
            nav = None

            # we expect something like:
            # [date, description, amount, units, price, unit_balance?]
            if len(cols) >= 3:
                def to_float(x):
                    x = x.replace(",", "").strip()
                    return float(x) if x not in ("", "-", "NA") else None

                if len(cols) >= 3:
                    amount = to_float(cols[2])
                if len(cols) >= 4:
                    units = to_float(cols[3])
                if len(cols) >= 5:
                    nav = to_float(cols[4])

            # -----------------------------
            # 5a) Is this Stamp Duty line?
            # -----------------------------
            if "Stamp Duty" in tx_desc or "Stamp duty" in tx_desc:
                if last_main_txn is not None and last_main_txn["TransactionType"] == "Purchase":
                    last_main_txn["StampDuty"] = amount
                continue

            # -----------------------------
            # 5b) Is this STT line?
            # -----------------------------
            if "STT" in tx_desc:
                if last_main_txn is not None and last_main_txn["TransactionType"] == "Redemption":
                    last_main_txn["STT"] = amount
                continue

            # -----------------------------
            # 5c) Otherwise it's a MAIN transaction
            # -----------------------------
            # classify purchase vs redemption by description
            desc_lower = tx_desc.lower()
            if "purchase" in desc_lower or "sip" in desc_lower or "switch in" in desc_lower:
                tx_type = "Purchase"
            elif "redemption" in desc_lower or "switch out" in desc_lower or "redeem" in desc_lower:
                tx_type = "Redemption"
            else:
                tx_type = "Other"

            record = {
                "TrustName": trust_name,
                "TrustFolioNumber": current_folio,
                "FundName": current_fund,
                "TransactionDate": tx_date,
                "TransactionType": tx_type,
                "StampDuty": None,   # will be filled later if a Stamp Duty line appears
                "STT": None,         # will be filled later if an STT line appears
                "Amount": amount,
                "Units": units,
                "NAV": nav,
                "TrustPAN": trust_pan,
                "DescriptionRaw": tx_desc,   # keep raw description just in case
                "Page": page.page_number,
            }

            records.append(record)
            last_main_txn = record  # for attaching StampDuty / STT later

# ---------------------------------------------
# Create DataFrame and export to Excel
# ---------------------------------------------
df = pd.DataFrame(records)

# Reorder / keep only the required fields if you want:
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
print(f"Extracted {len(df)} transactions into {OUTPUT_XLSX}")

if "Fund" in line and ("Plan" in line or "Option" in line):
    current_fund = line
