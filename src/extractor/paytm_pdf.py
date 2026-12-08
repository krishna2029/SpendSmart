"""
Paytm PDF statement extractor.

Paytm PDF structure:
- Passbook table layout with columns:
  Date & Time | Transaction Details | Notes & Tags | Your Account | Amount
- Uses y-coordinate line grouping for precision.
- Anchors transaction blocks on line containing Date (e.g., "28 Aug") and Amount (e.g., "+ Rs.250").
- Accumulates multi-line details (Time, UPI ID, UPI Ref No, Notes, Account).
"""

from pathlib import Path
import re
import pdfplumber
import pandas as pd
from collections import defaultdict
import warnings
import logging

warnings.filterwarnings("ignore")
logging.getLogger("pdfminer").setLevel(logging.ERROR)


# ============================================================
# CONFIGURATION
# ============================================================

PDF_PATH = Path("data/raw/paytm_main.pdf")
if not PDF_PATH.exists():
    PDF_PATH = Path("data/raw/paytm_main.pdf")

OUTPUT_DIR = Path("data/processed")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

CANONICAL_PATH = OUTPUT_DIR / "paytm_transactions.csv"
AUDIT_PATH = OUTPUT_DIR / "paytm_transactions_audit.csv"


# ============================================================
# HELPERS
# ============================================================

DATE_REGEX = re.compile(r"^\d{1,2}\s+[A-Z][a-z]{2}$") # e.g. "28 Aug", "5 Sep"
TIME_REGEX = re.compile(r"^\d{1,2}:\d{2}\s+[AP]M$", re.IGNORECASE) # e.g. "11:17 AM"
AMOUNT_REGEX = re.compile(r"([+-])?\s*Rs\.?\s*([\d,]+(?:\.\d{1,2})?)")


def parse_paytm_amount(amount_text):
    """
    Extract (type_sign, amount_float) from "+ Rs.14,972" or "- Rs.250" or "Rs.100".
    """
    if not amount_text:
        return "", 0.0

    match = AMOUNT_REGEX.search(amount_text)
    if not match:
        return "", 0.0

    sign = match.group(1) or ""
    amt_str = match.group(2).replace(",", "")
    return sign, float(amt_str)


def extract_name_from_details(details_lines):
    """
    Extract counterparty name from transaction details lines.
    """
    full_text = " ".join(details_lines).strip()

    m = re.search(r"Received\s+from\s+(.*?)(?=\s+UPI\s+ID:|\s+UPI\s+Ref|\s+Txn\s+ID:|$)", full_text, re.IGNORECASE)
    if m:
        return m.group(1).strip()

    m = re.search(r"Paid\s+to\s+(.*?)(?=\s+UPI\s+ID:|\s+UPI\s+Ref|\s+Txn\s+ID:|$)", full_text, re.IGNORECASE)
    if m:
        return m.group(1).strip()

    m = re.search(r"Money\s+added\s+to\s+(.*?)(?=\s+UPI\s+ID:|\s+UPI\s+Ref|\s+Txn\s+ID:|$)", full_text, re.IGNORECASE)
    if m:
        return m.group(1).strip()

    if details_lines:
        first_line = details_lines[0].strip()
        first_line = re.sub(r"^(Received from|Paid to|Money added to)\s+", "", first_line, flags=re.IGNORECASE)
        return first_line

    return ""


# ============================================================
# PARSER
# ============================================================

def parse_paytm_pdf(pdf_path):
    """
    Parse a Paytm PDF statement.
    Returns (canonical_rows, audit_rows) lists of dicts.
    """
    canonical_rows = []
    audit_rows = []
    transaction_counter = 0

    pdf = pdfplumber.open(pdf_path)

    for page_num, page in enumerate(pdf.pages, start=1):
        active_txn = None
        words = page.extract_words()
        if not words:
            continue

        # Group words by line (y coordinate tolerance ~2.5)
        line_map = defaultdict(list)
        for w in words:
            y = round(w["top"], 1)
            line_map[y].append(w)

        sorted_ys = sorted(line_map.keys())
        merged_lines = []
        if sorted_ys:
            curr_y = sorted_ys[0]
            curr_words = list(line_map[curr_y])

            for y in sorted_ys[1:]:
                if y - curr_y <= 2.5:
                    curr_words.extend(line_map[y])
                else:
                    merged_lines.append((curr_y, curr_words))
                    curr_y = y
                    curr_words = list(line_map[curr_y])
            merged_lines.append((curr_y, curr_words))

        # Page-specific top cutoff: page 1 summary is above y=420; continuation pages header is above y=100
        top_cutoff = 420 if page_num == 1 else 100

        for y, line_words in merged_lines:
            # Skip page headers and footers (y > 760)
            if y < top_cutoff or y > 760:
                continue

            line_words = sorted(line_words, key=lambda w: w["x0"])

            # Extract words in column regions:
            # Date & Time: 15 <= x0 < 85
            date_words = [w["text"] for w in line_words if 15 <= w["x0"] < 85]
            # Transaction Details: 85 <= x0 < 280
            details_words = [w["text"] for w in line_words if 85 <= w["x0"] < 280]
            # Notes & Tags: 280 <= x0 < 390
            notes_words = [w["text"] for w in line_words if 280 <= w["x0"] < 390]
            # Your Account: 390 <= x0 < 480
            account_words = [w["text"] for w in line_words if 390 <= w["x0"] < 480]
            # Amount: 480 <= x0 < 600
            amount_words = [w["text"] for w in line_words if 480 <= w["x0"] < 600]

            date_str = " ".join(date_words).strip()
            amount_str = " ".join(amount_words).strip()

            # Skip table column header row ("Date & Time", "Transaction Details", etc.)
            if ("Date" in date_str and "Time" in date_str) or ("Transaction" in " ".join(details_words) and "Details" in " ".join(details_words)):
                continue

            # Check if this line starts a NEW transaction
            is_new_txn = bool(DATE_REGEX.match(date_str) and amount_str and AMOUNT_REGEX.search(amount_str))

            if is_new_txn:
                # Save previous active transaction if any
                if active_txn:
                    transaction_counter += 1
                    save_paytm_transaction(active_txn, transaction_counter, canonical_rows, audit_rows)
                    active_txn = None

                active_txn = {
                    "page_number": page_num,
                    "date": date_str,
                    "time": "",
                    "details_lines": [" ".join(details_words)] if details_words else [],
                    "notes_lines": [" ".join(notes_words)] if notes_words else [],
                    "account_lines": [" ".join(account_words)] if account_words else [],
                    "amount_str": amount_str,
                }
            else:
                # Continuation line of active transaction
                if active_txn:
                    if date_str and TIME_REGEX.match(date_str):
                        active_txn["time"] = date_str

                    if details_words:
                        active_txn["details_lines"].append(" ".join(details_words))
                    if notes_words:
                        active_txn["notes_lines"].append(" ".join(notes_words))
                    if account_words:
                        active_txn["account_lines"].append(" ".join(account_words))

        # Save active transaction at end of page
        if active_txn:
            transaction_counter += 1
            save_paytm_transaction(active_txn, transaction_counter, canonical_rows, audit_rows)
            active_txn = None

    pdf.close()
    return canonical_rows, audit_rows


def save_paytm_transaction(active_txn, txn_idx, canonical_rows, audit_rows):
    date_str = active_txn["date"]
    time_str = active_txn["time"]
    timestamp = f"{date_str} {time_str}".strip() if time_str else date_str

    amount_str = active_txn["amount_str"]
    sign, amount = parse_paytm_amount(amount_str)

    details_full = " ".join(active_txn["details_lines"]).strip()
    notes_full = " ".join(active_txn["notes_lines"]).strip()
    account_full = " ".join(active_txn["account_lines"]).strip()

    # Infer DEBIT / CREDIT
    if sign == "+":
        txn_type = "CREDIT"
    elif sign == "-":
        txn_type = "DEBIT"
    elif "Received from" in details_full or "Money added" in details_full:
        txn_type = "CREDIT"
    elif "Paid to" in details_full:
        txn_type = "DEBIT"
    else:
        txn_type = "UNKNOWN"

    # Extract name
    name = extract_name_from_details(active_txn["details_lines"])

    # Extract UPI ID
    upi_id = ""
    m_upi = re.search(r"UPI\s+ID:\s*(\S+)", details_full, re.IGNORECASE)
    if m_upi:
        upi_id = m_upi.group(1).rstrip(" on").strip()

    # Extract UTR / Txn Ref No
    utr_no = ""
    m_utr = re.search(r"(?:UPI\s+Ref\s+No|Txn\s+ID):\s*(\d+)", details_full, re.IGNORECASE)
    if m_utr:
        utr_no = m_utr.group(1).strip()

    # Extract source label from tags/notes
    source_label = ""
    m_tag = re.search(r"#\s*([A-Za-z0-9\s]+)", notes_full)
    if m_tag:
        source_label = m_tag.group(1).strip()

    issues = []
    if not utr_no:
        issues.append("MISSING_UTR")
    if txn_type == "UNKNOWN":
        issues.append("UNKNOWN_TYPE")

    canonical_rows.append({
        "transaction_id": f"PAYTM_{txn_idx:04d}",
        "timestamp": timestamp,
        "name": name,
        "upi_id": upi_id,
        "utr_no": utr_no,
        "type": txn_type,
        "amount": amount,
        "source_label": source_label,
        "description": details_full,
        "source_platform": "Paytm",
    })

    audit_rows.append({
        "transaction_id": f"PAYTM_{txn_idx:04d}",
        "page_number": active_txn["page_number"],
        "date_raw": date_str,
        "time_raw": time_str,
        "details_raw": details_full,
        "notes_raw": notes_full,
        "account_raw": account_full,
        "amount_raw": amount_str,
        "type_extracted": txn_type,
        "amount_extracted": amount,
        "name_extracted": name,
        "upi_id_extracted": upi_id,
        "utr_no_extracted": utr_no,
        "extraction_method": "y_coord_lines",
        "extraction_status": "REVIEW" if issues else "SUCCESS",
        "extraction_confidence": 0.0 if issues else 1.0,
        "needs_review": len(issues) > 0,
        "review_reasons": "; ".join(issues),
    })


# ============================================================
# RUN & VALIDATE
# ============================================================

if __name__ == "__main__":
    import sys, io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

    if not PDF_PATH.exists():
        raise FileNotFoundError(
            f"PDF not found: {PDF_PATH.resolve()}\n"
            "Place your PDF in data/raw/ or update PDF_PATH."
        )

    print(f"Parsing: {PDF_PATH}")
    canonical_rows, audit_rows = parse_paytm_pdf(PDF_PATH)

    canonical_df = pd.DataFrame(canonical_rows)
    audit_df = pd.DataFrame(audit_rows)

    if "utr_no" in canonical_df.columns:
        canonical_df["utr_no"] = canonical_df["utr_no"].astype("string")

    print("\n--- Extraction Summary ---")
    print(f"Total transactions: {len(canonical_df)}")

    if len(canonical_df) > 0:
        print(f"Date range: {canonical_df['timestamp'].iloc[0]}"
              f" to {canonical_df['timestamp'].iloc[-1]}")
        print(f"DEBITs: {(canonical_df['type'] == 'DEBIT').sum()}")
        print(f"CREDITs: {(canonical_df['type'] == 'CREDIT').sum()}")

        print(f"\nTransactions with name: "
              f"{(canonical_df['name'].str.strip() != '').sum()}")
        print(f"Transactions with UPI ID: "
              f"{(canonical_df['upi_id'].str.strip() != '').sum()}")
        print(f"Transactions with UTR: "
              f"{(canonical_df['utr_no'].str.strip() != '').sum()}")

        total_dr = canonical_df.loc[canonical_df['type']=='DEBIT', 'amount'].sum()
        total_cr = canonical_df.loc[canonical_df['type']=='CREDIT', 'amount'].sum()
        print(f"\nTotal DEBIT amount: {total_dr:,.2f}")
        print(f"Total CREDIT amount: {total_cr:,.2f}")

    canonical_df.to_csv(CANONICAL_PATH, index=False, encoding="utf-8-sig")
    audit_df.to_csv(AUDIT_PATH, index=False, encoding="utf-8-sig")

    print(f"\nCanonical CSV: {CANONICAL_PATH.resolve()}")
    print(f"Audit CSV: {AUDIT_PATH.resolve()}")

    print("\n--- Extraction Status ---")
    if len(audit_df) > 0:
        print(audit_df["extraction_status"].value_counts())

    print("\n--- Canonical Preview (First 10) ---")
    print(canonical_df.head(10).to_string(index=False))
