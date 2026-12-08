"""Extract canonical transactions from Google Pay PDF statements."""

from pathlib import Path
import re
import sys
import io
import warnings
import logging
from typing import List, Dict, Tuple, Any
import pdfplumber
import pandas as pd

warnings.filterwarnings("ignore")
logging.getLogger("pdfminer").setLevel(logging.ERROR)


# ============================================================
# CONFIGURATION
# ============================================================

DEFAULT_PDF_PATH = Path("data/raw/gpay_main.pdf")
if not DEFAULT_PDF_PATH.exists():
    DEFAULT_PDF_PATH = Path("data/raw/gpay_sample.pdf")

OUTPUT_DIR = Path("data/processed")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

CANONICAL_PATH = OUTPUT_DIR / "gpay_transactions.csv"
AUDIT_PATH = OUTPUT_DIR / "gpay_transactions_audit.csv"


# ============================================================
# PATTERNS
# ============================================================

# Line 1: Date + Action + Counterparty Name + Amount
# e.g. "01Apr,2026 PaidtoJEEVANSINGH ₹15"
# e.g. "02Apr,2026 ReceivedfromAnkitChaudhary ₹43"
HEADER_LINE = re.compile(
    r"^(\d{1,2}[A-Za-z]{3},\s*\d{4})\s+"       # date: e.g. "01Apr,2026"
    r"(Paid\s*to|Received\s*from)\s*"          # action: "Paid to" or "Received from"
    r"(.+?)\s+"                                # counterparty name
    r"₹([\d,]+(?:\.\d{1,2})?)$"               # amount with ₹ symbol
)

# Line 2: Time + UPI Transaction ID (UTR)
TIME_UPI_LINE = re.compile(
    r"^(\d{1,2}:\d{2}\s*[AP]M)\s+"             # time: "08:31AM"
    r"UPI\s*Transaction\s*ID\s*:\s*(\w+)$",    # UPI txn ID / UTR
    re.IGNORECASE
)

# Line 3: Account info / payment method
# e.g. "PaidbyUttarPradeshGraminBank8174"
BANK_LINE = re.compile(
    r"^(Paid\s*by|Paid\s*to)\s*(.+)$",
    re.IGNORECASE
)


# ============================================================
# HELPERS
# ============================================================

def parse_amount_str(text: str) -> float:
    """Convert '1,234.56' or '15' to float."""
    return float(text.replace(",", ""))


def clean_party_name(raw_name: str) -> str:
    """
    Clean party name extracted from Google Pay statement.
    Splits CamelCase (e.g. 'AnkitChaudhary' -> 'Ankit Chaudhary',
    'DileepTiwari' -> 'Dileep Tiwari'), separates common attached
    surnames in uppercase names (e.g. 'JEEVANSINGH' -> 'JEEVAN SINGH',
    'VIKASMAURYA' -> 'VIKAS MAURYA'), strips merchant brackets,
    while preserving genuine brand names.
    """
    if not raw_name:
        return ""
    text = raw_name.strip()

    # Split CamelCase concatenations (e.g. 'AnkitChaudhary' -> 'Ankit Chaudhary')
    text = re.sub(r"([a-z])([A-Z])", r"\1 \2", text)

    # Clean leading brackets if merchant tag prefix, e.g. '[Logicserve]Cleartrip' -> 'Cleartrip'
    m_bracket = re.match(r"^\[.*?\]\s*(.+)$", text)
    if m_bracket:
        text = m_bracket.group(1).strip()

    # Separate common attached Indian surnames in uppercase strings (e.g. 'JEEVANSINGH' -> 'JEEVAN SINGH')
    if text.isupper():
        common_surnames = [
            "CHAUDHARY", "TIWARI", "SHARMA", "MAURYA", "PASWAN",
            "GUPTA", "SINGH", "KUMAR", "YADAV", "VERMA", "MISHRA", "SAHU"
        ]
        for sfx in common_surnames:
            if text.endswith(sfx) and len(text) > len(sfx) + 2 and not text.endswith(" " + sfx):
                text = text[:-len(sfx)] + " " + sfx
                break

    return text.strip()


# ============================================================
# PARSER
# ============================================================

def parse_gpay_pdf(pdf_path: Path = DEFAULT_PDF_PATH) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """
    Parse a Google Pay PDF statement into canonical and audit records.
    Returns: (canonical_rows, audit_rows)
    """
    pdf_path = Path(pdf_path)
    if not pdf_path.exists():
        raise FileNotFoundError(f"GPay PDF not found: {pdf_path.resolve()}")

    canonical_rows = []
    audit_rows = []
    transaction_counter = 0

    with pdfplumber.open(pdf_path) as pdf:
        for page_number, page in enumerate(pdf.pages, start=1):
            text = page.extract_text()
            if not text:
                continue

            lines = [l.strip() for l in text.split("\n") if l.strip()]
            i = 0

            while i < len(lines):
                line = lines[i]

                # Match Line 1 anchor
                m_header = HEADER_LINE.match(line)
                if not m_header:
                    i += 1
                    continue

                date_str = m_header.group(1)
                action_raw = m_header.group(2)
                party_raw = m_header.group(3)
                amount_str = m_header.group(4)

                # Next lines: Line 2 (time + UPI ID) and Line 3 (bank)
                time_str = ""
                utr_no = ""
                bank_info = ""

                # Check Line 2
                if i + 1 < len(lines):
                    m_time_upi = TIME_UPI_LINE.match(lines[i + 1])
                    if m_time_upi:
                        time_str = m_time_upi.group(1)
                        utr_no = str(m_time_upi.group(2)).strip()

                # Check Line 3
                if i + 2 < len(lines):
                    m_bank = BANK_LINE.match(lines[i + 2])
                    if m_bank:
                        bank_info = m_bank.group(2).strip()

                transaction_counter += 1

                # Clean fields
                name = clean_party_name(party_raw)
                amount = parse_amount_str(amount_str)
                txn_type = "DEBIT" if "paid" in action_raw.lower() else "CREDIT"
                action_clean = "Paid to" if txn_type == "DEBIT" else "Received from"
                description = f"{action_clean} {party_raw}".strip()
                timestamp = f"{date_str} {time_str}".strip() if time_str else date_str

                # Audit verification checks
                issues = []
                if not utr_no:
                    issues.append("MISSING_UTR")
                if not time_str:
                    issues.append("MISSING_TIME")
                if amount <= 0:
                    issues.append("INVALID_AMOUNT")

                canonical_rows.append({
                    "transaction_id": f"GPAY_{transaction_counter:04d}",
                    "timestamp": timestamp,
                    "name": name,
                    "upi_id": "",
                    "utr_no": utr_no,
                    "type": txn_type,
                    "amount": amount,
                    "source_label": "",
                    "description": description,
                    "source_platform": "Google Pay",
                })

                audit_rows.append({
                    "transaction_id": f"GPAY_{transaction_counter:04d}",
                    "page_number": page_number,
                    "date_raw": date_str,
                    "time_raw": time_str,
                    "action_raw": action_raw,
                    "party_raw": party_raw,
                    "amount_raw": amount_str,
                    "utr_raw": utr_no,
                    "bank_info_raw": bank_info,
                    "type_extracted": txn_type,
                    "amount_extracted": amount,
                    "name_extracted": name,
                    "extraction_method": "text_regex",
                    "extraction_status": "REVIEW" if issues else "SUCCESS",
                    "extraction_confidence": 0.0 if issues else 1.0,
                    "needs_review": len(issues) > 0,
                    "review_reasons": "; ".join(issues),
                })

                # Skip block (3 lines)
                i += 3

    return canonical_rows, audit_rows


def save_to_csv(canonical_rows: List[Dict[str, Any]], audit_rows: List[Dict[str, Any]],
                canonical_path: Path = CANONICAL_PATH, audit_path: Path = AUDIT_PATH) -> None:
    """Save canonical and audit rows to CSV ensuring UTR is preserved as string."""
    df_canonical = pd.DataFrame(canonical_rows)
    df_audit = pd.DataFrame(audit_rows)

    # Ensure utr_no is strictly treated as string
    if not df_canonical.empty and "utr_no" in df_canonical.columns:
        df_canonical["utr_no"] = df_canonical["utr_no"].astype(str)

    df_canonical.to_csv(canonical_path, index=False, encoding="utf-8-sig")
    df_audit.to_csv(audit_path, index=False, encoding="utf-8-sig")


# ============================================================
# CLI RUNNER
# ============================================================

if __name__ == "__main__":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

    input_pdf = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_PDF_PATH

    print(f"==================================================")
    print(f"SpendSmart — Google Pay PDF Extractor")
    print(f"Target PDF: {input_pdf}")
    print(f"==================================================")

    canonical, audit = parse_gpay_pdf(input_pdf)
    save_to_csv(canonical, audit)

    total_debits = [r for r in canonical if r["type"] == "DEBIT"]
    total_credits = [r for r in canonical if r["type"] == "CREDIT"]
    sum_debit = sum(r["amount"] for r in total_debits)
    sum_credit = sum(r["amount"] for r in total_credits)
    review_needed = sum(1 for r in audit if r["needs_review"])

    print(f"Transactions Extracted: {len(canonical)}")
    print(f"  - Debits : {len(total_debits):3d} | Total Amount: INR {sum_debit:,.2f}")
    print(f"  - Credits: {len(total_credits):3d} | Total Amount: INR {sum_credit:,.2f}")
    print(f"Audit Status: {len(canonical) - review_needed} SUCCESS, {review_needed} REVIEW")
    print(f"Saved Canonical CSV : {CANONICAL_PATH}")
    print(f"Saved Audit CSV     : {AUDIT_PATH}")
