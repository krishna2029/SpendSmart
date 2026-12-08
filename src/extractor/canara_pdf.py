
from pathlib import Path
import re
import pdfplumber
import pandas as pd


# ============================================================
# CONFIGURATION
# ============================================================

PDF_PATH = Path("data/raw/canara_main.pdf")

OUTPUT_DIR = Path("data/processed")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

CANONICAL_PATH = OUTPUT_DIR / "canara_transactions.csv"
AUDIT_PATH = OUTPUT_DIR / "canara_transactions_audit.csv"

# Vertical tolerance for grouping words into visual text lines
Y_TOLERANCE = 3

DATE_PATTERN = re.compile(r"^\d{2}-\d{2}-\d{4}$")

# Supports Indian comma grouping and decimal amounts
AMOUNT_PATTERN = re.compile(
    r"^-?(?:\d{1,3}(?:,\d{3})+|\d+)\.\d{2}$"
)

TIME_PATTERN = re.compile(r"\b\d{2}:\d{2}:\d{2}\b")

CHQ_PATTERN = re.compile(r"^\s*Chq\s*:\s*(.*)$", re.IGNORECASE)


# ============================================================
# BASIC HELPERS
# ============================================================

def clean_text(text):
    """Normalize whitespace without removing original narration."""
    return re.sub(r"\s+", " ", str(text or "")).strip()


def parse_amount(text):
    """Convert an amount such as 1,234.50 into a float."""
    text = clean_text(text)

    if not text:
        return None

    if AMOUNT_PATTERN.fullmatch(text):
        return float(text.replace(",", ""))

    return None


def group_words_into_lines(words):
    """
    Group PDF words by their vertical position.

    Words in the same visual line are grouped together.
    This is important because the narration can wrap across
    several lines before the date row.
    """
    words = sorted(words, key=lambda w: (w["top"], w["x0"]))

    lines = []

    for word in words:
        if not lines:
            lines.append({
                "top": word["top"],
                "words": [word]
            })
            continue

        last_line = lines[-1]

        if abs(word["top"] - last_line["top"]) <= Y_TOLERANCE:
            last_line["words"].append(word)

        else:
            lines.append({
                "top": word["top"],
                "words": [word]
            })

    # Sort words horizontally within each line
    for line in lines:
        line["words"].sort(key=lambda w: w["x0"])

        line["text"] = clean_text(
            " ".join(w["text"] for w in line["words"])
        )

    return lines


def get_header_columns(lines):
    """
    Robustly locate the Canara transaction table header.

    The PDF extractor may return the header as:
        Date Particulars Deposits Withdrawals Balance

    or split it across multiple lines. Therefore we search
    the first several lines after extraction rather than requiring
    all header names to exist on one line.
    """

    required_headers = [
        "date",
        "particulars",
        "deposits",
        "withdrawals",
        "balance"
    ]

    # ------------------------------------------------------------
    # First attempt:
    # Find all required headers in the same line.
    # ------------------------------------------------------------

    for i, line in enumerate(lines):

        words = line["words"]

        header_positions = {}

        for word in words:
            value = clean_text(word["text"]).lower()

            for header in required_headers:
                if value == header:
                    header_positions[header] = (
                        word["x0"] + word["x1"]
                    ) / 2

        if all(h in header_positions for h in required_headers):

            return i, build_column_bounds(header_positions)

    # ------------------------------------------------------------
    # Second attempt:
    # Header may be split across 2-3 lines.
    #
    # Look at a small window of consecutive lines and collect
    # header positions from them.
    # ------------------------------------------------------------

    for start in range(len(lines)):

        header_positions = {}

        # Look ahead up to 4 lines.
        for j in range(start, min(start + 4, len(lines))):

            for word in lines[j]["words"]:

                value = clean_text(word["text"]).lower()

                for header in required_headers:

                    if value == header:

                        header_positions[header] = (
                            word["x0"] + word["x1"]
                        ) / 2

        if all(h in header_positions for h in required_headers):

            return start, build_column_bounds(header_positions)

    # ------------------------------------------------------------
    # Third attempt:
    # Sometimes PDF extraction combines words strangely.
    # Search the text representation of a small window.
    # ------------------------------------------------------------

    for start in range(len(lines)):

        window_text = " ".join(
            lines[j]["text"].lower()
            for j in range(
                start,
                min(start + 5, len(lines))
            )
        )

        if all(
            header in window_text
            for header in required_headers
        ):

            # We found the header region, but need actual
            # x positions. Search the same window again.

            header_positions = {}

            for j in range(
                start,
                min(start + 5, len(lines))
            ):

                for word in lines[j]["words"]:

                    value = clean_text(
                        word["text"]
                    ).lower()

                    for header in required_headers:

                        if value == header:

                            header_positions[header] = (
                                word["x0"] + word["x1"]
                            ) / 2

            if all(
                h in header_positions
                for h in required_headers
            ):

                return start, build_column_bounds(
                    header_positions
                )

    raise ValueError(
        "Transaction table header was not found. "
        "The PDF layout may be different from the expected "
        "Canara Bank statement format."
    )


def build_column_bounds(header_positions):
    """
    Build horizontal column boundaries from detected
    header positions.
    """

    particulars_center = header_positions["particulars"]
    deposits_center = header_positions["deposits"]
    withdrawals_center = header_positions["withdrawals"]
    balance_center = header_positions["balance"]

    particulars_end = (
        particulars_center + deposits_center
    ) / 2

    deposits_end = (
        deposits_center + withdrawals_center
    ) / 2

    withdrawals_end = (
        withdrawals_center + balance_center
    ) / 2

    return {
        "particulars_end": particulars_end,
        "deposits_end": deposits_end,
        "withdrawals_end": withdrawals_end
    }


def get_column_words(words, column_name, bounds):
    """
    Select words based on their horizontal center.

    Column assignments:
      Particulars: left of particulars_end
      Deposits: particulars_end to deposits_end
      Withdrawals: deposits_end to withdrawals_end
      Balance: right of withdrawals_end
    """

    selected = []

    for word in words:
        center = (word["x0"] + word["x1"]) / 2

        if column_name == "particulars":
            condition = center < bounds["particulars_end"]

        elif column_name == "deposits":
            condition = (
                bounds["particulars_end"]
                <= center
                < bounds["deposits_end"]
            )

        elif column_name == "withdrawals":
            condition = (
                bounds["deposits_end"]
                <= center
                < bounds["withdrawals_end"]
            )

        elif column_name == "balance":
            condition = center >= bounds["withdrawals_end"]

        else:
            raise ValueError(f"Unknown column: {column_name}")

        if condition:
            selected.append(word)

    return sorted(selected, key=lambda w: (w["top"], w["x0"]))


# ============================================================
# TRANSACTION SEGMENTATION
# ============================================================

def segment_transactions(lines, header_index, bounds):
    """
    Segment the page using Chq: markers.

    In the supplied Canara PDF, the narration begins above the
    date/amount row. Therefore, date-based segmentation is wrong.

    Each transaction starts after the previous Chq marker and
    ends at the next Chq marker.

    Chq: 0 is treated as a valid transaction-ending marker.
    """

    transactions = []
    current_block = []

    for line in lines[header_index + 1:]:

        text = line["text"]

        # Skip obvious repeated table headers
        lower_text = text.lower()

          # Skip repeated table headers on subsequent pages.
        header_words = set(
          word.lower()
          for word in re.findall(r"[A-Za-z]+", lower_text)
        )

        if (
           "particulars" in header_words
           and "deposits" in header_words
           and "withdrawals" in header_words
            and "balance" in header_words
        ):
           continue

        current_block.append(line)

        # Detect Chq marker only in the Particulars column
        particulars_words = get_column_words(
            line["words"],
            "particulars",
            bounds
        )

        particulars_text = clean_text(
            " ".join(w["text"] for w in particulars_words)
        )

        match = CHQ_PATTERN.match(particulars_text)

        if match:

            transactions.append({
                "lines": current_block.copy(),
                "chq_value": clean_text(match.group(1)),
                "closed_by_chq": True
            })

            current_block = []

    # Any trailing unclosed block must not silently be accepted.
    if current_block:
        transactions.append({
            "lines": current_block.copy(),
            "chq_value": "",
            "closed_by_chq": False
        })

    return transactions


# ============================================================
# FIELD EXTRACTION
# ============================================================

def extract_date(block_lines, bounds):
    """Extract the date from the Date column."""

    for line in block_lines:

        # Date is in the table's date field, to the left of deposits.
        # Its x-coordinate is normally between the particulars
        # and deposits column centers.
        for word in line["words"]:

            center = (word["x0"] + word["x1"]) / 2

            if (
                bounds["particulars_end"] <= center
                < bounds["deposits_end"]
            ):

                value = clean_text(word["text"])

                if DATE_PATTERN.fullmatch(value):
                    return value

    return ""


def extract_numeric_column(block_lines, column_name, bounds):
    """Extract a numeric value from a specific amount column."""

    values = []

    for line in block_lines:

        column_words = get_column_words(
            line["words"],
            column_name,
            bounds
        )

        for word in column_words:

            value = parse_amount(word["text"])

            if value is not None:
                values.append(value)

    # In the provided statement, each transaction has at most
    # one amount in each amount column.
    if len(values) == 1:
        return values[0]

    if len(values) == 0:
        return None

    # Multiple amount candidates should be flagged for review.
    return values


def extract_particulars(block_lines, bounds):
    """
    Extract the entire Particulars field, including wrapped lines.

    Remove only the date, amount, balance and Chq fields from
    the transaction block by using their column positions.
    """

    narration_parts = []

    for line in block_lines:

        particulars_words = get_column_words(
            line["words"],
            "particulars",
            bounds
        )

        text = clean_text(
            " ".join(w["text"] for w in particulars_words)
        )

        if not text:
            continue

        # Remove the Chq marker from the narration.
        if CHQ_PATTERN.match(text):
            continue

        # Preserve all remaining narration lines, including
        # wrapped UPI descriptions and bank reference strings.
        narration_parts.append(text)

    return clean_text(" ".join(narration_parts))


def extract_timestamp_from_narration(narration):
    match = re.search(
        r"(\d{2}-\d{2}-\d{4}).*?(\d{2}:\d{2}:\d{2})",
        narration
    )

    return (
        f"{match.group(1)} {match.group(2)}"
        if match else ""
    )

def infer_type(deposit, withdrawal):
    """
    Derive transaction direction from deposit/withdrawal columns and signs.
    A negative withdrawal represents a reversal (funds credited back to account).
    A negative deposit represents a reversal (funds debited from account).
    """

    if isinstance(deposit, list) or isinstance(withdrawal, list):
        return ""

    if deposit is not None and withdrawal is None:
        return "CREDIT" if deposit >= 0 else "DEBIT"

    if withdrawal is not None and deposit is None:
        return "DEBIT" if withdrawal >= 0 else "CREDIT"

    # Both present or both absent requires review.
    return ""


def get_transaction_amount(deposit, withdrawal):
    """Return positive transaction amount."""

    if isinstance(deposit, list) or isinstance(withdrawal, list):
        return None

    if deposit is not None and withdrawal is None:
        return abs(deposit)

    if withdrawal is not None and deposit is None:
        return abs(withdrawal)

    return None


# ============================================================
# ENRICHMENT
# ============================================================

def enrich_description(description):
    desc = clean_text(description)
    if desc.startswith("UPI/"):
        parts = desc.split("/")
        if len(parts) >= 6:
            action = parts[1].strip().upper()
            utr_no = parts[2].strip()
            name = parts[3].strip()
            upi_id = parts[5].strip().replace(" ", "")
            source_label = "REVERSAL" if action == "REV" else ""
            return name, upi_id, utr_no, source_label

    if desc.startswith("DR/REV") or desc.startswith("REV/"):
        parts = desc.split("/")
        if desc.startswith("DR/REV") and len(parts) >= 4:
            utr_no = parts[2].strip()
            name = parts[3].strip()
            upi_id = parts[5].strip().replace(" ", "") if len(parts) >= 6 else ""
            return name, upi_id, utr_no, "REVERSAL"
        elif desc.startswith("REV/") and len(parts) >= 3:
            utr_no = parts[1].strip()
            name = parts[2].strip()
            upi_id = parts[4].strip().replace(" ", "") if len(parts) >= 5 else ""
            return name, upi_id, utr_no, "REVERSAL"

    if re.match(r"^(?:INET|MB|MOB)-IMPS", desc, re.IGNORECASE):
        parts = desc.split("/")
        if len(parts) >= 2:
            name = parts[1].strip()
            return name, "", "", ""

    return "", "", "", ""


# ============================================================
# MAIN PDF PROCESSOR
# ============================================================

def parse_canara_pdf(pdf_path):

    canonical_rows = []
    audit_rows = []

    transaction_counter = 0

    with pdfplumber.open(pdf_path) as pdf:

        for page_number, page in enumerate(pdf.pages, start=1):

            words = page.extract_words(
                x_tolerance=2,
                y_tolerance=3,
                keep_blank_chars=False,
                use_text_flow=False
            )

            lines = group_words_into_lines(words)

            # Find header independently on every page.
            # This skips account/customer details before the table.
            print(f"\n--- PAGE {page_number} ---")

            for i, line in enumerate(lines[:20]):
                 print(i, repr(line["text"]))

            try:
                header_index, page_bounds = get_header_columns(lines)

                bounds = page_bounds

                page_transactions = segment_transactions(
                 lines,
                  header_index,
                  bounds
                )

            except ValueError:

                 # This page may be a final disclaimer/details page
                  # with no transaction table.
                  page_text = " ".join(
                      line["text"].lower()
                      for line in lines
                    )

                  transaction_indicators = [
                    "chq:",
                    "upi/",
                    "neft",
                    "imps",
                    "nach",
                    "rtgs",
                   "withdrawal",
                   "deposit",
                   "balance"
                   ]

                  has_transaction_content = any(
                      indicator in page_text
                      for indicator in transaction_indicators
                    )

                  if not has_transaction_content:

                     print(
                         f"Page {page_number}: "
                         "No transaction table/content found - skipping page."
                        )
                     page_transactions = []

                  else:


                     # If transaction-like content exists but the header
                      # cannot be detected, stop rather than silently producing
                     # potentially incorrect data.
                      raise ValueError(
                         f"Page {page_number}: Transaction-like content was found, "
                          "but the transaction table header could not be detected."
                        )

            for block in page_transactions:
                # Skip blocks that contain no actual transaction information.
                block_lines = block["lines"]

               # Extract the fields first
                date_string = extract_date(block_lines, bounds)

                deposit = extract_numeric_column(
                   block_lines,
                   "deposits",
                    bounds
                )

                withdrawal = extract_numeric_column(
                   block_lines,
                  "withdrawals",
                    bounds
                )

                # If there is no date and no deposit/withdrawal,
                # this isn't a real transaction block.
                if (
                  not date_string
                  and deposit is None
                  and withdrawal is None
                ):
                   continue



                transaction_counter += 1

                block_lines = block["lines"]

                narration = extract_particulars(
                    block_lines,
                    bounds
                )

                date_string = extract_date(
                    block_lines,
                    bounds
                )

                deposit = extract_numeric_column(
                    block_lines,
                    "deposits",
                    bounds
                )

                withdrawal = extract_numeric_column(
                    block_lines,
                    "withdrawals",
                    bounds
                )

                balance = extract_numeric_column(
                    block_lines,
                    "balance",
                    bounds
                )

                chq_value = block["chq_value"]

                # Preserve the original narration.
                # Do not automatically treat Chq as a UTR.
                # Chq is a source reference until verified.

                transaction_type = infer_type(
                    deposit,
                    withdrawal
                )

                amount = get_transaction_amount(
                    deposit,
                    withdrawal
                )

                timestamp = extract_timestamp_from_narration(narration)


                # Build an internal audit status.
                issues = []

                if not block["closed_by_chq"]:
                    issues.append("MISSING_CHQ_END_MARKER")

                if not date_string:
                    issues.append("MISSING_DATE")

                if amount is None:
                    issues.append("MISSING_OR_AMBIGUOUS_AMOUNT")

                if not transaction_type:
                    issues.append("MISSING_OR_AMBIGUOUS_TYPE")

                if not narration:
                    issues.append("EMPTY_NARRATION")

                if isinstance(balance, list):
                    issues.append("AMBIGUOUS_BALANCE")

                if isinstance(deposit, list):
                    issues.append("AMBIGUOUS_DEPOSIT")

                if isinstance(withdrawal, list):
                    issues.append("AMBIGUOUS_WITHDRAWAL")

                needs_review = len(issues) > 0

                # ------------------------------------------------
                # CANONICAL OUTPUT
                # ------------------------------------------------

                # Detect reversal from negative withdrawal/deposit or narration
                source_label = ""
                if (withdrawal is not None and withdrawal < 0) or (deposit is not None and deposit < 0):
                    source_label = "REVERSAL"
                elif narration.startswith(("UPI/REV", "DR/REV", "REV/")) or "/REV/" in narration:
                    source_label = "REVERSAL"

                name, upi_id, utr_no, extra_label = enrich_description(narration)
                if extra_label and not source_label:
                    source_label = extra_label

                canonical_rows.append({
                    "transaction_id": (
                        f"CANARA_{transaction_counter:04d}"
                    ),
                    "timestamp": timestamp,
                    "name": name,
                    "upi_id": upi_id,
                    "utr_no": utr_no,
                    "type": transaction_type,
                    "amount": amount,
                    "source_label": source_label,
                    "description": narration,
                    "source_platform": "Canara Bank"
                })

                # ------------------------------------------------
                # AUDIT OUTPUT
                # ------------------------------------------------

                audit_rows.append({
                    "transaction_id": (
                        f"CANARA_{transaction_counter:04d}"
                    ),
                    "page_number": page_number,
                    "date_raw": date_string,
                    "deposit_raw": deposit,
                    "withdrawal_raw": withdrawal,
                    "balance_raw": balance,
                    "chq_reference": chq_value,
                    "narration_raw": narration,
                    "timestamp_extracted": timestamp,
                    "type_extracted": transaction_type,
                    "amount_extracted": amount,
                    "extraction_method": "pdf_column_and_chq",
                    "extraction_status": (
                        "REVIEW" if needs_review else "SUCCESS"
                    ),
                    "extraction_confidence": (
                        0.0 if needs_review else 1.0
                    ),
                    "needs_review": needs_review,
                    "review_reasons": "; ".join(issues)
                })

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
    canonical_rows, audit_rows = parse_canara_pdf(PDF_PATH)

    canonical_df = pd.DataFrame(canonical_rows)
    audit_df = pd.DataFrame(audit_rows)

    canonical_df["utr_no"] = canonical_df["utr_no"].astype("string")

    print("\n--- Enrichment Validation ---")

    print("Total transactions:", len(canonical_df))

    print(
    "Transactions with UTR:",
    (canonical_df["utr_no"].str.strip() != "").sum()
     )

    print(
    "Transactions with UPI ID:",
    (canonical_df["upi_id"].str.strip() != "").sum()
    )

    print(
    "Transactions with name:",
    (canonical_df["name"].str.strip() != "").sum()
    )

    print("\nUPI enriched transactions:")

    print(
     canonical_df[
        canonical_df["upi_id"].str.strip() != ""
    ][["transaction_id", "name", "upi_id", "utr_no"]]
    .to_string(index=False)
    )

    canonical_df.to_csv(
        CANONICAL_PATH,
        index=False,
        encoding="utf-8-sig"
    )

    audit_df.to_csv(
        AUDIT_PATH,
        index=False,
        encoding="utf-8-sig"
    )

    print("\nExtraction completed.")
    print(f"Transactions extracted: {len(canonical_df)}")
    print(f"Canonical CSV: {CANONICAL_PATH.resolve()}")
    print(f"Audit CSV: {AUDIT_PATH.resolve()}")

    print("\nExtraction status:")
    print(audit_df["extraction_status"].value_counts())

    print("\nTransactions requiring review:")
    print(
        audit_df.loc[
            audit_df["needs_review"],
            [
                "transaction_id",
                "narration_raw",
                "review_reasons"
            ]
        ].to_string(index=False)
    )

    print("\nCanonical preview:")
    print(canonical_df.head(10).to_string(index=False))