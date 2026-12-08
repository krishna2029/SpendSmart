
from pathlib import Path
import re
import pdfplumber
import pandas as pd


# ============================================================
# CONFIGURATION
# ============================================================

PDF_PATH = Path("data/raw/union_main.pdf")
if not PDF_PATH.exists():
    PDF_PATH = Path("data/raw/union_main.pdf")


OUTPUT_DIR = Path("data/processed")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

CANONICAL_PATH = OUTPUT_DIR / "union_transactions.csv"
AUDIT_PATH = OUTPUT_DIR / "union_transactions_audit.csv"

# Union Bank transaction line pattern:
# DD-MM-YYYY  TxnId  Remarks  Amount(Dr/Cr)  Balance(Cr)
#
# The remarks can contain spaces, so we anchor on:
#   - date at the start
#   - transaction id (alphanumeric, no spaces)
#   - amount with (Dr) or (Cr) suffix near end
#   - balance with (Cr) suffix at end
LINE_PATTERN = re.compile(
    r"^(\d{2}-\d{2}-\d{4})\s+"       # date
    r"([A-Za-z0-9]+)\s+"              # transaction_id
    r"(.+?)\s+"                       # remarks (non-greedy)
    r"([\d,]+\.\d{2})\(([DC]r)\)\s+"  # amount + direction
    r"([\d,]+\.\d{2})\(Cr\)$"         # balance
)


# ============================================================
# HELPERS
# ============================================================

def parse_amount_str(text):
    """Convert '1,234.50' to float."""
    return float(text.replace(",", ""))


def enrich_union_description(remarks):
    """Extract structured fields from Union Bank transaction narration."""
    remarks = remarks.strip()

    if remarks.startswith(("UPIAR/", "UPIAB/")):
        parts = remarks.split("/")
        # Expected: [UPIAR, ref, DR/CR/REV, name, IFSC, upi_id...]
        if len(parts) >= 6:
            utr_no = parts[1].strip()
            # parts[2] is DR/CR/REV direction — skip
            name = parts[3].strip()
            # UPI ID is everything after the 5th slash
            # (may be truncated by PDF column)
            upi_id = "/".join(parts[5:]).strip()
            return name, upi_id, utr_no

        if len(parts) >= 4:
            utr_no = parts[1].strip()
            name = parts[3].strip() if len(parts) > 3 else ""
            return name, "", utr_no

    # IMPS transactions: IMPSB/, IMPSAB/, IMPSAR/
    # Format: IMPSxx/reference/name/...
    if remarks.startswith(("IMPSB/", "IMPSAB/", "IMPSAR/")):
        parts = remarks.split("/")
        if len(parts) >= 3:
            utr_no = parts[1].strip()
            name = parts[2].strip()
            return name, "", utr_no

    # Non-UPI/IMPS transactions (UPI LITE REFUND, etc.)
    return "", "", ""


# ============================================================
# PARSER
# ============================================================

def parse_union_pdf(pdf_path):
    """
    Parse a Union Bank savings account PDF statement.

    Returns (canonical_rows, audit_rows) lists of dicts.
    """
    canonical_rows = []
    audit_rows = []
    transaction_counter = 0

    pdf = pdfplumber.open(pdf_path)

    for page_number, page in enumerate(pdf.pages, start=1):
        text = page.extract_text()
        if not text:
            continue

        # Check if this page has a transaction table header
        has_table_header = any(
            l.strip().startswith("Date ") and "Transaction Id" in l
            for l in text.split("\n")
        )

        for line in text.split("\n"):
            line = line.strip()

            # Skip headers, footers, empty lines
            if not line or line.startswith(("Savings Account", "Date ", "Page ")):
                continue

            match = LINE_PATTERN.match(line)
            if not match:
                # Only warn on pages that have a transaction table —
                # page 1 may be entirely account/customer details.
                if has_table_header:
                    print(f"  WARNING: Page {page_number}, "
                          f"unmatched line: {repr(line)}")
                continue

            transaction_counter += 1

            date_str = match.group(1)
            txn_id_raw = match.group(2)
            remarks = match.group(3)
            amount_str = match.group(4)
            direction = match.group(5)   # "Dr" or "Cr"
            balance_str = match.group(6)

            amount = parse_amount_str(amount_str)
            balance = parse_amount_str(balance_str)
            txn_type = "DEBIT" if direction == "Dr" else "CREDIT"

            # Enrich UPI fields
            name, upi_id, utr_no = enrich_union_description(remarks)

            # Build issue list for audit
            issues = []
            if not remarks:
                issues.append("EMPTY_REMARKS")

            needs_review = len(issues) > 0

            # Canonical row
            canonical_rows.append({
                "transaction_id": f"UNION_{transaction_counter:04d}",
                "timestamp": date_str,
                "name": name,
                "upi_id": upi_id,
                "utr_no": utr_no,
                "type": txn_type,
                "amount": amount,
                "source_label": "",
                "description": remarks,
                "source_platform": "Union Bank"
            })

            # Audit row
            audit_rows.append({
                "transaction_id": f"UNION_{transaction_counter:04d}",
                "page_number": page_number,
                "date_raw": date_str,
                "txn_id_raw": txn_id_raw,
                "remarks_raw": remarks,
                "amount_raw": f"{amount_str}({direction})",
                "balance_raw": f"{balance_str}(Cr)",
                "type_extracted": txn_type,
                "amount_extracted": amount,
                "balance_extracted": balance,
                "name_extracted": name,
                "upi_id_extracted": upi_id,
                "utr_no_extracted": utr_no,
                "extraction_method": "line_regex",
                "extraction_status": "REVIEW" if needs_review else "SUCCESS",
                "extraction_confidence": 0.0 if needs_review else 1.0,
                "needs_review": needs_review,
                "review_reasons": "; ".join(issues)
            })

    pdf.close()
    return canonical_rows, audit_rows


# ============================================================
# RUN
# ============================================================

if __name__ == "__main__":

    if not PDF_PATH.exists():
        raise FileNotFoundError(
            f"PDF not found: {PDF_PATH.resolve()}\n"
            "Place your PDF in the project root or update PDF_PATH."
        )

    canonical_rows, audit_rows = parse_union_pdf(PDF_PATH)

    canonical_df = pd.DataFrame(canonical_rows)
    audit_df = pd.DataFrame(audit_rows)

    # Keep UTR as string
    if "utr_no" in canonical_df.columns:
        canonical_df["utr_no"] = canonical_df["utr_no"].astype("string")

    # ---- Validation summary ----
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

    # Save
    canonical_df.to_csv(CANONICAL_PATH, index=False, encoding="utf-8-sig")
    audit_df.to_csv(AUDIT_PATH, index=False, encoding="utf-8-sig")

    print(f"\nCanonical CSV: {CANONICAL_PATH.resolve()}")
    print(f"Audit CSV: {AUDIT_PATH.resolve()}")

    print("\n--- Extraction Status ---")
    if len(audit_df) > 0:
        print(audit_df["extraction_status"].value_counts())

        review_df = audit_df.loc[audit_df["needs_review"]]
        if len(review_df) > 0:
            print("\nTransactions requiring review:")
            print(review_df[["transaction_id", "remarks_raw",
                             "review_reasons"]].to_string(index=False))

    print("\n--- Canonical Preview ---")
    print(canonical_df.head(10).to_string(index=False))
