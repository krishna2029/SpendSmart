"""
PhonePe PDF statement extractor.

PhonePe PDF structure (text-based, no tables):
- Each transaction is a multi-line block:
    Line 1: <date>  <"Received from"/"Paid to"> <name>  <CREDIT/DEBIT>  ₹<amount>
    Line 2: <time>  Transaction ID <txn_id>
    Line 3:         UTR No. <utr>
    Line 4:         Credited to / Debited from <masked_account>
- Header "Date Transaction Details Type Amount" repeats per page.
- Footer "Page X of Y" and support URL appear per page.
- No balance column in PhonePe statements.
- Amounts use ₹ prefix and comma separators.
- Some names are masked (e.g. ******4288).
"""

from pathlib import Path
import re
import pdfplumber
import pandas as pd
import warnings
import logging

warnings.filterwarnings("ignore")
logging.getLogger("pdfminer").setLevel(logging.ERROR)


# ============================================================
# CONFIGURATION
# ============================================================

PDF_PATH = Path("data/raw/phonepay_main.pdf")

OUTPUT_DIR = Path("data/processed")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

CANONICAL_PATH = OUTPUT_DIR / "phonepe_transactions.csv"
AUDIT_PATH = OUTPUT_DIR / "phonepe_transactions_audit.csv"


# ============================================================
# PATTERNS
# ============================================================

# Line 1: date + description + type + amount
# "Jun 02, 2026 Received from Yogesh CREDIT ₹300"
# "Jun 02, 2026 Paid to MERCHANT NAME DEBIT ₹1,234.56"
HEADER_LINE = re.compile(
    r"^([A-Z][a-z]{2}\s+\d{1,2},\s+\d{4})\s+"   # date: "Jun 02, 2026"
    r"(.+?)\s+"                                    # description (non-greedy)
    r"(CREDIT|DEBIT)\s+"                           # type
    r"₹([\d,]+(?:\.\d{1,2})?)$"                   # amount with ₹
)

# Line 2: time + transaction ID
TIME_TXN_LINE = re.compile(
    r"^(\d{1,2}:\d{2}\s+[ap]m)\s+"                # time: "02:01 pm"
    r"Transaction\s+ID\s+(\S+)$"                   # txn id
)

# Line 3: UTR
UTR_LINE = re.compile(r"^UTR\s+No\.\s+(\S+)$")

# Line 4: account (skip — contains masked PII)
# "Credited to XXXXXXXXXXX3859"
ACCOUNT_LINE = re.compile(r"^(Credited to|Debited from)\s+")


# ============================================================
# PARSER
# ============================================================

def parse_amount_str(text):
    """Convert '1,234.56' or '300' to float."""
    return float(text.replace(",", ""))


def extract_name_from_description(desc):
    """
    Extract counterparty name from PhonePe description.

    Patterns:
        "Received from Yogesh"         → "Yogesh"
        "Paid to MERCHANT NAME"        → "MERCHANT NAME"
        "Received from ******4288"     → "******4288" (masked)
    """
    m = re.match(r"(?:Received from|Paid to)\s+(.+)", desc)
    return m.group(1).strip() if m else desc.strip()


def parse_phonepe_pdf(pdf_path):
    """
    Parse a PhonePe PDF statement.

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

        lines = text.split("\n")

        i = 0
        while i < len(lines):
            line = lines[i].strip()

            # Try to match a transaction header line
            m_header = HEADER_LINE.match(line)
            if not m_header:
                i += 1
                continue

            date_str = m_header.group(1)
            desc_raw = m_header.group(2)
            txn_type = m_header.group(3)
            amount_str = m_header.group(4)

            # Next lines: time+txn_id, UTR, account
            time_str = ""
            txn_id = ""
            utr_no = ""

            # Line 2: time + transaction ID
            if i + 1 < len(lines):
                m_time = TIME_TXN_LINE.match(lines[i + 1].strip())
                if m_time:
                    time_str = m_time.group(1)
                    txn_id = m_time.group(2)

            # Line 3: UTR
            if i + 2 < len(lines):
                m_utr = UTR_LINE.match(lines[i + 2].strip())
                if m_utr:
                    utr_no = m_utr.group(1)

            # Skip past this block (header + up to 3 detail lines)
            i += 1
            while i < len(lines):
                next_line = lines[i].strip()
                if (HEADER_LINE.match(next_line) or
                    next_line.startswith("Date ") or
                    next_line.startswith("Page ") or
                    next_line.startswith("This is a system")):
                    break
                i += 1

            transaction_counter += 1

            # Extract name
            name = extract_name_from_description(desc_raw)
            amount = parse_amount_str(amount_str)

            # Build timestamp: "Jun 02, 2026 02:01 pm"
            timestamp = f"{date_str} {time_str}".strip() if time_str else date_str

            # Audit issues
            issues = []
            if not utr_no:
                issues.append("MISSING_UTR")
            if not time_str:
                issues.append("MISSING_TIME")
            if not txn_id:
                issues.append("MISSING_TXN_ID")

            canonical_rows.append({
                "transaction_id": f"PHONEPE_{transaction_counter:04d}",
                "timestamp": timestamp,
                "name": name,
                "upi_id": "",
                "utr_no": utr_no,
                "type": txn_type,
                "amount": amount,
                "source_label": "",
                "description": desc_raw,
                "source_platform": "PhonePe",
            })

            audit_rows.append({
                "transaction_id": f"PHONEPE_{transaction_counter:04d}",
                "page_number": page_number,
                "date_raw": date_str,
                "time_raw": time_str,
                "description_raw": desc_raw,
                "txn_id_raw": txn_id,
                "utr_raw": utr_no,
                "type_extracted": txn_type,
                "amount_extracted": amount,
                "name_extracted": name,
                "extraction_method": "text_regex",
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
    import sys, io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8',
                                  errors='replace')

    if not PDF_PATH.exists():
        raise FileNotFoundError(
            f"PDF not found: {PDF_PATH.resolve()}\n"
            "Place your PDF in data/raw/ or update PDF_PATH."
        )

    canonical_rows, audit_rows = parse_phonepe_pdf(PDF_PATH)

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
