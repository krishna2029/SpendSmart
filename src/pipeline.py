"""
SpendSmart — Unified Ingestion, Normalization, Deduplication & Refund Pipeline
Combines extracted transactions across all sources into a normalized canonical dataset,
executes cross-source deduplication and refund detection, and loads records into SQLite.
"""

import json
from pathlib import Path
import re
from typing import List, Dict, Any, Tuple
import pandas as pd

from src.database import save_transactions, log_import, get_summary
from src.categorization import enrich_and_categorize_records

PROCESSED_DIR = Path("data/processed")
CANONICAL_ALL_CSV = PROCESSED_DIR / "canonical_all_transactions.csv"
SUMMARY_JSON = PROCESSED_DIR / "spendsmart_summary.json"

CANONICAL_COLUMNS = [
    "transaction_id",
    "timestamp",
    "name",
    "upi_id",
    "utr_no",
    "type",
    "amount",
    "source_label",
    "description",
    "source_platform",
]

REFUND_KEYWORDS = re.compile(r"\b(REFUND|REVERSAL|REV|RETURN|CASHBACK|FAILED)\b", re.IGNORECASE)


def clean_str(val: Any) -> str:
    """Clean and normalize string values, returning empty string for NaN/None."""
    if pd.isna(val) or val is None:
        return ""
    s = str(val).strip()
    if s.lower() in ("nan", "none", "null", "<na>"):
        return ""
    # Strip accidental float .0 suffix from string representation of UTRs
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s


def normalize_record(record: Dict[str, Any]) -> Dict[str, Any]:
    """
    Validate and normalize a single transaction record against SpendSmart canonical rules.
    """
    # Type validation
    raw_type = clean_str(record.get("type")).upper()
    if raw_type in ("CREDIT", "CR", "DEPOSIT"):
        tx_type = "CREDIT"
    elif raw_type in ("DEBIT", "DR", "WITHDRAWAL"):
        tx_type = "DEBIT"
    else:
        tx_type = "DEBIT"  # default fallback

    # Amount validation (must be non-negative float)
    try:
        amount = abs(float(record.get("amount", 0.0)))
    except (ValueError, TypeError):
        amount = 0.0

    # UTR normalization (must remain string)
    utr_no = clean_str(record.get("utr_no"))

    return {
        "transaction_id": clean_str(record.get("transaction_id")),
        "timestamp": clean_str(record.get("timestamp")),
        "name": clean_str(record.get("name")),
        "upi_id": clean_str(record.get("upi_id")),
        "utr_no": utr_no,
        "type": tx_type,
        "amount": round(amount, 2),
        "source_label": clean_str(record.get("source_label")),
        "description": clean_str(record.get("description")),
        "source_platform": clean_str(record.get("source_platform")) or "Unknown",
        "is_duplicate": int(record.get("is_duplicate", 0)),
        "duplicate_of_id": clean_str(record.get("duplicate_of_id")),
        "is_refund": int(record.get("is_refund", 0)),
        "refund_of_id": clean_str(record.get("refund_of_id")),
        "is_self_transfer": int(record.get("is_self_transfer", 0)),
        "transfer_linked_id": clean_str(record.get("transfer_linked_id")),
    }


def normalize_dataframe(df: pd.DataFrame) -> List[Dict[str, Any]]:
    """Convert a DataFrame to a list of normalized canonical records."""
    records = df.to_dict(orient="records")
    return [normalize_record(r) for r in records if clean_str(r.get("transaction_id"))]


def run_deduplication(records: List[Dict[str, Any]]) -> Tuple[List[Dict[str, Any]], int]:
    """
    Cross-source deduplication.
    Identifies duplicate transactions by UTR + amount + type or identical metadata fallback.
    Returns updated records list and count of duplicates detected.
    """
    utr_map: Dict[Tuple[str, float, str], str] = {}
    fallback_map: Dict[Tuple[str, float, str, str], str] = {}
    desc_map: Dict[Tuple[str, float, str, str], str] = {}
    duplicate_count = 0

    for r in records:
        utr = r["utr_no"]
        amt = r["amount"]
        t_type = r["type"]
        timestamp = r["timestamp"]
        name = r["name"]
        desc = r.get("description", "")

        is_dup = False
        primary_id = ""

        # Strategy 1: UTR + Amount + Type matching
        if utr:
            key = (utr, amt, t_type)
            if key in utr_map:
                is_dup = True
                primary_id = utr_map[key]
            else:
                utr_map[key] = r["transaction_id"]

        # Strategy 2: Fallback (Same day + Amount + Type + Counterparty name) for transactions without UTR
        elif timestamp and name:
            key = (timestamp.split()[0], amt, t_type, name.lower())
            if key in fallback_map:
                is_dup = True
                primary_id = fallback_map[key]
            else:
                fallback_map[key] = r["transaction_id"]

        # Strategy 3: Fallback (Platform + Amount + Type + Narration) for non-counterparty transactions (fees/interest/charges)
        elif desc:
            clean_d = re.sub(r"\s+", " ", str(desc)).strip().lower()[:50]
            desc_key = (r["source_platform"], amt, t_type, clean_d)
            if desc_key in desc_map:
                is_dup = True
                primary_id = desc_map[desc_key]
            else:
                desc_map[desc_key] = r["transaction_id"]

        if is_dup:
            r["is_duplicate"] = 1
            r["duplicate_of_id"] = primary_id
            duplicate_count += 1
        else:
            r["is_duplicate"] = 0
            r["duplicate_of_id"] = ""

    return records, duplicate_count


def run_self_transfer_detection(records: List[Dict[str, Any]]) -> Tuple[List[Dict[str, Any]], int]:
    """
    Self-Transfer Detection across banks / accounts.
    Matches DEBIT and CREDIT transactions with the same non-empty UTR and amount
    originating from DIFFERENT source platforms (e.g. Union Bank -> Canara Bank).
    These are transfers between the user's own accounts, NOT reversals or refunds.
    """
    # Index non-duplicate DEBITs by (utr, amount)
    debits_by_utr_amt: Dict[Tuple[str, float], Dict[str, Any]] = {}
    for r in records:
        if r.get("is_duplicate", 0) == 1:
            continue
        if r["type"] == "DEBIT" and r["utr_no"] and r["amount"] > 0:
            debits_by_utr_amt[(r["utr_no"], r["amount"])] = r

    transfer_count = 0
    # Match against non-duplicate CREDITs with different source_platform
    for r in records:
        if r.get("is_duplicate", 0) == 1:
            continue
        if r["type"] == "CREDIT" and r["utr_no"] and r["amount"] > 0:
            key = (r["utr_no"], r["amount"])
            if key in debits_by_utr_amt:
                debit_r = debits_by_utr_amt[key]
                # Must be different source platforms (e.g. Union Bank and Canara Bank)
                if debit_r["source_platform"].lower() != r["source_platform"].lower():
                    r["is_self_transfer"] = 1
                    r["transfer_linked_id"] = debit_r["transaction_id"]
                    debit_r["is_self_transfer"] = 1
                    debit_r["transfer_linked_id"] = r["transaction_id"]
                    # Ensure self-transfers are not flagged as refunds or duplicates
                    r["is_refund"] = 0
                    r["refund_of_id"] = ""
                    debit_r["is_refund"] = 0
                    debit_r["refund_of_id"] = ""
                    transfer_count += 1

    return records, transfer_count


def run_refund_detection(records: List[Dict[str, Any]]) -> Tuple[List[Dict[str, Any]], int]:
    """
    Refund & Reversal detection.
    Links CREDIT transactions back to original DEBIT transactions based on:
    1. Matching UTR between DEBIT and CREDIT on the SAME platform (or explicit reversal keyword).
    2. Explicit refund keywords in narration + matching counterparty/amount.
    Explicitly ignores self-transfers between different user accounts.
    Returns updated records list and count of detected refunds.
    """
    debits_by_utr: Dict[str, Dict[str, Any]] = {}
    debits_by_counterparty: Dict[Tuple[str, float], str] = {}
    refund_count = 0

    # Index DEBIT transactions first (excluding duplicates and self-transfers)
    for r in records:
        if r.get("is_duplicate", 0) == 1 or r.get("is_self_transfer", 0) == 1:
            continue
        if r["type"] == "DEBIT":
            if r["utr_no"]:
                debits_by_utr[r["utr_no"]] = {
                    "transaction_id": r["transaction_id"],
                    "source_platform": r["source_platform"],
                }
            if r["name"] and r["amount"] > 0:
                debits_by_counterparty[(r["name"].lower(), r["amount"])] = r["transaction_id"]

    # Check CREDIT transactions for refund links
    for r in records:
        if r.get("is_duplicate", 0) == 1 or r.get("is_self_transfer", 0) == 1:
            continue

        if r["type"] == "CREDIT":
            linked_debit_id = ""

            # Check 1: Same UTR reversal on the SAME bank/platform OR with explicit reversal indicators
            if r["utr_no"] and r["utr_no"] in debits_by_utr:
                debit_info = debits_by_utr[r["utr_no"]]
                is_same_platform = debit_info["source_platform"].lower() == r["source_platform"].lower()
                is_explicit_reversal = (
                    r.get("source_label") == "REVERSAL"
                    or bool(REFUND_KEYWORDS.search(r["description"]))
                )
                if is_same_platform or is_explicit_reversal:
                    linked_debit_id = debit_info["transaction_id"]

            # Check 2: Refund keyword or matching counterparty + amount
            elif REFUND_KEYWORDS.search(r["description"]) or REFUND_KEYWORDS.search(r["source_label"]):
                cp_key = (r["name"].lower(), r["amount"]) if r["name"] else None
                if cp_key and cp_key in debits_by_counterparty:
                    linked_debit_id = debits_by_counterparty[cp_key]
                elif REFUND_KEYWORDS.search(r["description"]):
                    # Marked as refund even if original debit is outside statement window
                    r["is_refund"] = 1
                    r["refund_of_id"] = ""
                    refund_count += 1
                    continue

            if linked_debit_id:
                r["is_refund"] = 1
                r["refund_of_id"] = linked_debit_id
                refund_count += 1

    return records, refund_count


def process_all_sources(processed_dir: Path = PROCESSED_DIR) -> Dict[str, Any]:
    """
    Main pipeline execution:
    1. Loads all processed bank/UPI transaction CSVs.
    2. Normalizes records.
    3. Runs cross-source deduplication.
    4. Runs refund detection.
    5. Saves records to SQLite database (`data/spendsmart.db`).
    6. Outputs canonical master CSV & JSON summary.
    """
    csv_files = list(processed_dir.glob("*_transactions.csv"))
    # Exclude master output CSV if it already exists
    csv_files = [f for f in csv_files if f.name not in ("canonical_all_transactions.csv", "canara_transactions_audit.csv")]

    if not csv_files:
        raise FileNotFoundError(f"No processed bank/UPI CSV files found in {processed_dir.resolve()}")

    all_raw_records: List[Dict[str, Any]] = []

    for csv_file in sorted(csv_files):
        try:
            df = pd.read_csv(csv_file, dtype=str)
            norm_records = normalize_dataframe(df)
            all_raw_records.extend(norm_records)

            # Log import to DB
            source_platform = norm_records[0]["source_platform"] if norm_records else csv_file.stem
            log_import(
                source_platform=source_platform,
                file_name=csv_file.name,
                total_extracted=len(norm_records),
                new_records=len(norm_records),
                duplicate_records=0
            )
        except Exception as e:
            print(f"Warning: Failed to load {csv_file.name}: {e}")

    # Run Deduplication across all merged sources
    dedup_records, dup_count = run_deduplication(all_raw_records)

    # Run Self-Transfer Detection across different banks/accounts
    transfer_records, transfer_count = run_self_transfer_detection(dedup_records)

    # Run Refund & Reversal Detection across all merged sources
    refund_records, refund_count = run_refund_detection(transfer_records)

    # Run Merchant Normalization & Rule-Based Categorization
    final_records = enrich_and_categorize_records(refund_records)

    # Save to SQLite Database
    rows_saved = save_transactions(final_records)

    # Write Master Canonical CSV
    master_df = pd.DataFrame(final_records)
    master_df.to_csv(CANONICAL_ALL_CSV, index=False, encoding="utf-8-sig")

    # Generate Pipeline Summary JSON
    db_summary = get_summary()
    uncat_count = sum(1 for r in final_records if r.get("predicted_category") == "Uncategorized")
    cat_count = len(final_records) - uncat_count

    summary_data = {
        "total_sources_processed": len(csv_files),
        "total_records_ingested": len(final_records),
        "total_duplicates_detected": dup_count,
        "total_self_transfers_detected": transfer_count,
        "total_refunds_detected": refund_count,
        "total_categorized": cat_count,
        "total_uncategorized": uncat_count,
        "database_stats": db_summary,
        "master_csv": str(CANONICAL_ALL_CSV.resolve())
    }

    with open(SUMMARY_JSON, "w", encoding="utf-8") as f:
        json.dump(summary_data, f, indent=2)

    return summary_data


if __name__ == "__main__":
    summary = process_all_sources()
    print("==================================================")
    print("SpendSmart Ingestion & Persistence Pipeline Complete")
    print("==================================================")
    print(f"Sources processed: {summary['total_sources_processed']}")
    print(f"Total transactions ingested: {summary['total_records_ingested']}")
    print(f"Duplicates detected: {summary['total_duplicates_detected']}")
    print(f"Self-transfers detected (cross-account): {summary['total_self_transfers_detected']}")
    print(f"Refunds/Reversals detected: {summary['total_refunds_detected']}")
    print(f"Categorized transactions: {summary['total_categorized']}")
    print(f"Uncategorized transactions: {summary['total_uncategorized']}")
    print("\nCategory Distribution:")
    for cat, count in summary['database_stats'].get('by_category', {}).items():
        pct = (count / summary['total_records_ingested']) * 100
        print(f"  - {cat:20s}: {count:4d} ({pct:5.1f}%)")
    print("\nTransactions by Bank/Platform:")
    for platform, count in summary['database_stats']['by_platform'].items():
        print(f"  - {platform}: {count}")
    print("\nNet Volume by Type (non-duplicate, non-transfer):")
    for t_type, stats in summary['database_stats']['by_type'].items():
        print(f"  - {t_type}: {stats['count']} transactions, Total = INR {stats['total_amount']:,.2f}")
    print(f"\nSaved to SQLite: data/spendsmart.db")
    print(f"Saved Master CSV: {CANONICAL_ALL_CSV}")
