"""
HDFC Bank PDF Statement Parser.

HDFC PDF layout:
- Standard table with columns:
  Date | Narration | Chq./Ref.No. | ValueDt | WithdrawalAmt. | DepositAmt. | ClosingBalance
- Date format: DD/MM/YY
- Narration can span multiple lines (including across page boundaries).
- WithdrawalAmt (Debit) and DepositAmt (Credit) are separate columns.
- Uses y-coordinate line grouping for precision.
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

PDF_PATH = Path("data/raw/_hdfc_main.pdf")

OUTPUT_DIR = Path("data/processed")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

CANONICAL_PATH = OUTPUT_DIR / "hdfc_transactions.csv"
AUDIT_PATH = OUTPUT_DIR / "hdfc_transactions_audit.csv"


# ============================================================
# HELPERS & ENRICHMENT
# ============================================================

def parse_amount(text):
    """Convert amount string '1,947.22' to float."""
    if not text or not text.strip():
        return None
    try:
        return float(text.strip().replace(",", ""))
    except ValueError:
        return None


def enrich_hdfc_narration(narration, chq_ref):
    """Extract structured fields from HDFC transaction narration."""
    narr_clean = " ".join(narration.split()).strip()
    name = ""
    upi_id = ""
    utr_no = ""

    # UTR fallback from Chq/Ref column if available
    ref_clean = chq_ref.strip() if chq_ref else ""
    if ref_clean and ref_clean != "0000000000000000":
        # Strip the four leading zeros from a padded 16-digit reference.
        if ref_clean.startswith("0000") and len(ref_clean) == 16:
            utr_no = ref_clean[4:]
        else:
            utr_no = ref_clean

    # Check UPI pattern
    if narr_clean.startswith("UPI-"):
        parts = narr_clean.split("-")
        if len(parts) >= 3:
            name = parts[1].strip()
            # Look for part with '@'
            for p in parts[2:]:
                if "@" in p:
                    upi_id = p.strip()
                    break
            # Look for 12-digit numeric UTR in parts
            for p in parts[2:]:
                if re.match(r"^\d{12}$", p.strip()):
                    utr_no = p.strip()
                    break
        elif len(parts) == 2:
            name = parts[1].strip()

    # Check NEFT pattern
    elif narr_clean.startswith("NEFTCR-") or narr_clean.startswith("NEFTDR-"):
        # e.g., NEFTCR-CHAS0INBX01-COGNIZANT BROADBAND COGNIZANTTECHNOLOGYSOLUTION-AYUSH AGRAWAL...
        if "-" in narr_clean:
            subparts = narr_clean.split("-")
            if len(subparts) > 2:
                name = subparts[2].strip()

    # Fallback merchant/pos names (e.g., MYNTRADESIGNSPVTLTD BENGALURU IN)
    elif not name:
        # If no explicit structure, use first part of narration up to location
        name = narr_clean

    return name, upi_id, utr_no


# ============================================================
# PARSER
# ============================================================

def parse_hdfc_pdf(pdf_path):
    """
    Parse HDFC Bank PDF statement.
    """
    canonical_rows = []
    audit_rows = []
    transaction_counter = 0

    pdf = pdfplumber.open(pdf_path)

    active_txn = None

    for page_num, page in enumerate(pdf.pages, start=1):
        words = page.extract_words()
        if not words:
            continue

        # Group words by line (y coordinate tolerance ~2.0)
        line_map = defaultdict(list)
        for w in words:
            # Round y to 1 decimal place to group
            y = round(w["top"], 1)
            line_map[y].append(w)

        # Merge y coordinates that are within 2.5 pts of each other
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
                    curr_words = list(line_map[y])
            merged_lines.append((curr_y, curr_words))

        for y, line_words in merged_lines:
            # Skip page headers (y < 225) and footers (y > 780)
            if y < 225 or y > 780:
                continue

            # Sort words horizontally by x0
            line_words = sorted(line_words, key=lambda w: w["x0"])
            line_text = " ".join([w["text"] for w in line_words])

            # Check for header row
            if "Date" in line_text and "Narration" in line_text and "ClosingBalance" in line_text:
                continue

            # Check if this line has a Date in the Date column (x0 between 20 and 60)
            date_words = [w for w in line_words if 20 <= w["x0"] <= 60 and re.match(r"^\d{2}/\d{2}/\d{2}$", w["text"])]

            if date_words:
                # If we had an active transaction being accumulated, save it first
                if active_txn:
                    transaction_counter += 1
                    save_transaction(active_txn, transaction_counter, canonical_rows, audit_rows)
                    active_txn = None

                txn_date = date_words[0]["text"]

                # Extract column fields based on x-coordinates:
                # Narration: 60 <= x0 < 270
                narr_words = [w["text"] for w in line_words if 60 <= w["x0"] < 270]
                # Chq/Ref: 270 <= x0 < 350
                chq_words = [w["text"] for w in line_words if 270 <= w["x0"] < 350]
                # ValueDt: 350 <= x0 < 390
                val_words = [w["text"] for w in line_words if 350 <= w["x0"] < 390]
                # WithdrawalAmt (Debit): 390 <= x0 < 480
                dr_words = [w["text"] for w in line_words if 390 <= w["x0"] < 480]
                # DepositAmt (Credit): 480 <= x0 < 560
                cr_words = [w["text"] for w in line_words if 480 <= w["x0"] < 560]
                # ClosingBalance: 560 <= x0 < 620
                bal_words = [w["text"] for w in line_words if 560 <= w["x0"] < 620]

                active_txn = {
                    "page_number": page_num,
                    "date": txn_date,
                    "narration_lines": [" ".join(narr_words)] if narr_words else [],
                    "chq_ref": " ".join(chq_words),
                    "value_dt": " ".join(val_words),
                    "dr_str": " ".join(dr_words),
                    "cr_str": " ".join(cr_words),
                    "bal_str": " ".join(bal_words),
                }

            else:
                # This line has NO date at x0 < 60.
                # If we have an active transaction, this is a narration continuation line!
                narr_words = [w["text"] for w in line_words if 60 <= w["x0"] < 270]
                if narr_words and active_txn:
                    active_txn["narration_lines"].append(" ".join(narr_words))

    # Save final active transaction if any
    if active_txn:
        transaction_counter += 1
        save_transaction(active_txn, transaction_counter, canonical_rows, audit_rows)

    pdf.close()
    return canonical_rows, audit_rows


def save_transaction(active_txn, txn_idx, canonical_rows, audit_rows):
    date_str = active_txn["date"]
    full_narration = " ".join(active_txn["narration_lines"]).strip()
    chq_ref = active_txn["chq_ref"]
    dr_amt = parse_amount(active_txn["dr_str"])
    cr_amt = parse_amount(active_txn["cr_str"])
    bal_amt = parse_amount(active_txn["bal_str"])

    if dr_amt is not None and dr_amt > 0:
        txn_type = "DEBIT"
        amount = dr_amt
    elif cr_amt is not None and cr_amt > 0:
        txn_type = "CREDIT"
        amount = cr_amt
    else:
        txn_type = "UNKNOWN"
        amount = 0.0

    name, upi_id, utr_no = enrich_hdfc_narration(full_narration, chq_ref)

    issues = []
    if txn_type == "UNKNOWN":
        issues.append("UNKNOWN_TYPE")
    if not full_narration:
        issues.append("EMPTY_NARRATION")

    canonical_rows.append({
        "transaction_id": f"HDFC_{txn_idx:04d}",
        "timestamp": date_str,
        "name": name,
        "upi_id": upi_id,
        "utr_no": utr_no,
        "type": txn_type,
        "amount": amount,
        "source_label": "",
        "description": full_narration,
        "source_platform": "HDFC Bank",
    })

    audit_rows.append({
        "transaction_id": f"HDFC_{txn_idx:04d}",
        "page_number": active_txn["page_number"],
        "date_raw": date_str,
        "narration_raw": full_narration,
        "chq_ref_raw": chq_ref,
        "dr_raw": active_txn["dr_str"],
        "cr_raw": active_txn["cr_str"],
        "balance_raw": active_txn["bal_str"],
        "type_extracted": txn_type,
        "amount_extracted": amount,
        "balance_extracted": bal_amt,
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
        PDF_PATH = Path("data/raw/hdfc_main.pdf")

    if not PDF_PATH.exists():
        raise FileNotFoundError(
            f"PDF not found: {PDF_PATH.resolve()}\n"
            "Place your PDF in data/raw/ or update PDF_PATH."
        )

    print(f"Parsing: {PDF_PATH}")
    canonical_rows, audit_rows = parse_hdfc_pdf(PDF_PATH)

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
