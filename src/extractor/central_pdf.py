"""
Central Bank of India PDF statement extractor.

Central Bank PDF structure:
- pdfplumber.find_tables() extracts a clean table per page.
- Columns: Post Date | Value Date | Branch Code | Cheque Number |
           Transaction Description | Debit | Credit | Balance
- Description is multi-line, joined with newlines by pdfplumber.
- All transactions in this sample are UPI, formatted as:
    UPI/RRN\n<rrn>/<narration_line1>\n<narration_line2>
- Debit and Credit are separate columns; direction is determined
  by which column has the value.
- Balance has a trailing " CR" suffix.
- Header row repeats on every page.
- Descriptions may be truncated by column width.
"""

from pathlib import Path
import re
import pdfplumber
import pandas as pd


# ============================================================
# CONFIGURATION
# ============================================================

PDF_PATH = Path("data/raw/central_main.pdf")

OUTPUT_DIR = Path("data/processed")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

CANONICAL_PATH = OUTPUT_DIR / "central_transactions.csv"
AUDIT_PATH = OUTPUT_DIR / "central_transactions_audit.csv"


# ============================================================
# ENRICHMENT
# ============================================================

def enrich_central_description(description):
    """Extract structured fields from Central Bank transaction narration."""
    if not description:
        return "", "", ""

    # Flatten newlines to spaces for easier regex matching
    flat = " ".join(description.split("\n")).strip()

    # Must start with UPI/RRN
    if not flat.startswith("UPI/RRN "):
        return "", "", ""

    # After "UPI/RRN ", the rest is: <rrn>/<narration>
    remainder = flat[len("UPI/RRN "):]
    slash_pos = remainder.find("/")
    if slash_pos == -1:
        return "", "", ""

    rrn = remainder[:slash_pos].strip()
    narration = remainder[slash_pos + 1:].strip()

    name = ""

    # Pattern: UPI_<name> or UPI_Mr <name>
    m = re.match(r"UPI_Mr\s+(.+)", narration)
    if m:
        name = m.group(1).strip()
        return name, "", rrn

    m = re.match(r"UPI_(.+)", narration)
    if m:
        name = m.group(1).strip()
        return name, "", rrn

    # Pattern: Payment from PhonePe_<name>
    m = re.match(r"Payment\s+from\s+PhonePe_(.+)", narration)
    if m:
        name = m.group(1).strip()
        return name, "", rrn

    # Pattern: <prefix>_<name> (ipo_, room_, customer_, etc.)
    # These are app-specific prefixes where the name follows underscore
    m = re.match(r"[a-z]+_(.+)", narration)
    if m:
        name = m.group(1).strip()
        return name, "", rrn

    # Pattern: return_<name>\n<upi_id_fragment>
    # Already caught by the prefix pattern above

    # Pattern: Payment for nbpay... — no useful name
    # Pattern: Paid via MobiKwik... — no useful name
    # Leave name blank for these

    return name, "", rrn


# ============================================================
# PARSER
# ============================================================

def parse_amount_str(text):
    """Convert '1,234.50' to float."""
    if not text or not text.strip():
        return None
    return float(text.strip().replace(",", ""))


def parse_central_pdf(pdf_path):
    """
    Parse a Central Bank of India PDF statement.

    Uses pdfplumber's table detection which works cleanly for this format.
    Returns (canonical_rows, audit_rows) lists of dicts.
    """
    canonical_rows = []
    audit_rows = []
    transaction_counter = 0

    pdf = pdfplumber.open(pdf_path)

    for page_number, page in enumerate(pdf.pages, start=1):
        tables = page.find_tables()
        if not tables:
            continue

        for table in tables:
            rows = table.extract()
            for row in rows:
                # Skip header rows
                if not row or not row[0] or row[0].strip().startswith("Post"):
                    continue

                # Columns: PostDate, ValueDate, BranchCode, ChequeNumber,
                #          Description, Debit, Credit, Balance
                if len(row) < 8:
                    print(f"  WARNING: Page {page_number}, "
                          f"short row ({len(row)} cols): {row}")
                    continue

                post_date = (row[0] or "").strip()
                # value_date = (row[1] or "").strip()  # not used in canonical
                # branch_code = (row[2] or "").strip()  # not used in canonical
                # cheque_number = (row[3] or "").strip()  # not used in canonical
                description_raw = (row[4] or "").strip()
                debit_str = (row[5] or "").strip()
                credit_str = (row[6] or "").strip()
                balance_str = (row[7] or "").strip()

                # Skip rows without a valid date
                if not re.match(r"\d{2}/\d{2}/\d{4}", post_date):
                    continue

                # Determine type and amount
                debit_amt = parse_amount_str(debit_str)
                credit_amt = parse_amount_str(credit_str)

                if debit_amt is not None and debit_amt > 0:
                    txn_type = "DEBIT"
                    amount = debit_amt
                elif credit_amt is not None and credit_amt > 0:
                    txn_type = "CREDIT"
                    amount = credit_amt
                else:
                    print(f"  WARNING: Page {page_number}, "
                          f"no amount found: {row}")
                    continue

                transaction_counter += 1

                # Enrich
                name, upi_id, utr_no = enrich_central_description(
                    description_raw)

                # Flatten description for canonical output
                description_flat = " ".join(description_raw.split("\n"))

                # Build audit issues
                issues = []
                if not description_raw:
                    issues.append("EMPTY_DESCRIPTION")

                canonical_rows.append({
                    "transaction_id": f"CENTRAL_{transaction_counter:04d}",
                    "timestamp": post_date,
                    "name": name,
                    "upi_id": upi_id,
                    "utr_no": utr_no,
                    "type": txn_type,
                    "amount": amount,
                    "source_label": "",
                    "description": description_flat,
                    "source_platform": "Central Bank",
                })

                audit_rows.append({
                    "transaction_id": f"CENTRAL_{transaction_counter:04d}",
                    "page_number": page_number,
                    "date_raw": post_date,
                    "description_raw": description_raw,
                    "debit_raw": debit_str,
                    "credit_raw": credit_str,
                    "balance_raw": balance_str,
                    "type_extracted": txn_type,
                    "amount_extracted": amount,
                    "name_extracted": name,
                    "upi_id_extracted": upi_id,
                    "utr_no_extracted": utr_no,
                    "extraction_method": "pdfplumber_table",
                    "extraction_status": "REVIEW" if issues else "SUCCESS",
                    "extraction_confidence": 0.0 if issues else 1.0,
                    "needs_review": len(issues) > 0,
                    "review_reasons": "; ".join(issues),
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
            "Place your PDF in data/raw/ or update PDF_PATH."
        )

    canonical_rows, audit_rows = parse_central_pdf(PDF_PATH)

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

        print(f"\nTotal DEBIT amount: "
              f"{canonical_df.loc[canonical_df['type']=='DEBIT', 'amount'].sum():,.2f}")
        print(f"Total CREDIT amount: "
              f"{canonical_df.loc[canonical_df['type']=='CREDIT', 'amount'].sum():,.2f}")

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
            print(review_df[["transaction_id", "description_raw",
                             "review_reasons"]].to_string(index=False))

    print("\n--- Canonical Preview ---")
    print(canonical_df.to_string(index=False))
