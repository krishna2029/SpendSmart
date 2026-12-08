"""
SpendSmart — Unified Batch Statement Import Coordinator

Accepts multiple PDF files, auto-identifies each bank/UPI format,
routes to the correct existing parser, deduplicates at file and
transaction level, persists new records to SQLite, and regenerates
the canonical CSV and summary JSON.

Usage:
    python -m src.importer                          # import all PDFs in data/raw/
    python -m src.importer file1.pdf file2.pdf      # import specific files
    python -m src.importer data/raw/canara_main.pdf # absolute/relative path
"""

import hashlib
import json
import re
import sqlite3
import sys
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import pdfplumber

from src.categorization import enrich_and_categorize_records
from src.database import DB_PATH, get_connection, init_db, get_summary, save_transactions
from src.pipeline import (
    CANONICAL_ALL_CSV,
    SUMMARY_JSON,
    normalize_record,
    clean_str,
    run_deduplication,
    run_self_transfer_detection,
    run_refund_detection,
)

# ── Parser imports ──────────────────────────────────────────────
from src.extractor.canara_pdf import parse_canara_pdf
from src.extractor.union_pdf import parse_union_pdf
from src.extractor.central_pdf import parse_central_pdf
from src.extractor.hdfc_pdf import parse_hdfc_pdf
from src.extractor.paytm_pdf import parse_paytm_pdf
from src.extractor.phonepe_pdf import parse_phonepe_pdf
from src.extractor.gpay_pdf import parse_gpay_pdf


RAW_DIR = Path("data/raw")

# ── Format identification ───────────────────────────────────────
# Each entry: (signature_checker_function, parser_function, source_platform_name)
# The checker receives the first ~3 pages of extracted text and returns True
# if the format matches. Order matters: more specific checks first.

def _check_canara(text: str) -> bool:
    """Canara Bank: 'particulars' + 'chq:' or ('canara' + 'particulars')."""
    t = text.lower()
    return ("particulars" in t and "chq:" in t) or ("canara" in t and "particulars" in t)

def _check_central(text: str) -> bool:
    """Central Bank of India: 'post date' header or 'central bank of india'."""
    t = text.lower()
    return "post date" in t or "central bank of india" in t

def _check_union(text: str) -> bool:
    """Union Bank: 'union bank' or ('savings account' and 'remarks')."""
    t = text.lower()
    return "union bank" in t or ("savings account" in t and "remarks" in t)

def _check_hdfc(text: str) -> bool:
    """HDFC Bank: 'hdfc' and ('narration' or 'value dt' or 'closing balance')."""
    t = text.lower()
    return "hdfc" in t and ("narration" in t or "value dt" in t or "closing balance" in t)

def _check_gpay(text: str) -> bool:
    """Google Pay: distinctive 'transactionstatementperiod' or 'upitransactionid' headers."""
    t = text.lower()
    return "transactionstatementperiod" in t or "upitransactionid" in t

def _check_paytm(text: str) -> bool:
    """Paytm statements contain 'paytm statement' or 'paytm user' header."""
    t = text.lower()
    return "paytm statement" in t or "paytm user" in t

def _check_phonepe(text: str) -> bool:
    """PhonePe: 'transaction id t2' or ('phonepe' and ('paid to' or 'received from'))."""
    t = text.lower()
    return "transaction id t2" in t or ("phonepe" in t and ("paid to" in t or "received from" in t))


FORMAT_CHECKERS = [
    (_check_canara,  parse_canara_pdf,  "Canara Bank"),
    (_check_central, parse_central_pdf, "Central Bank"),
    (_check_union,   parse_union_pdf,   "Union Bank"),
    (_check_hdfc,    parse_hdfc_pdf,    "HDFC Bank"),
    (_check_gpay,    parse_gpay_pdf,    "Google Pay"),
    (_check_paytm,   parse_paytm_pdf,   "Paytm"),
    (_check_phonepe, parse_phonepe_pdf, "PhonePe"),
]


# ── File-level helpers ──────────────────────────────────────────

def sha256_file(path: Path) -> str:
    """Compute SHA-256 hex digest of a file."""
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def extract_id_text(pdf_path: Path, max_pages: int = 3) -> Optional[str]:
    """
    Extract text from the first few pages of a PDF for format identification.
    Returns None if the file is corrupt or not a valid PDF.
    Uses extract_words() to avoid encoding issues with special characters (e.g. ₹).
    """
    try:
        with pdfplumber.open(pdf_path) as pdf:
            texts = []
            for page in pdf.pages[:max_pages]:
                # Use extract_words to avoid charmap encoding errors on Windows
                words = page.extract_words()
                if words:
                    texts.append(" ".join(w["text"] for w in words))
            return "\n".join(texts) if texts else ""
    except Exception:
        return None


def identify_format(id_text: str) -> Optional[Tuple[callable, str]]:
    """
    Identify the statement format from extracted text.
    Returns (parser_function, source_platform_name) or None if unrecognized.
    """
    for checker, parser, platform in FORMAT_CHECKERS:
        if checker(id_text):
            return parser, platform
    return None


# ── Audit schema migration ──────────────────────────────────────

def migrate_audit_table(db_path: Path = DB_PATH) -> None:
    """
    Idempotent migration: add file_hash and status columns to statement_imports
    if they don't already exist. Preserves all existing data.
    """
    init_db(db_path)
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("PRAGMA table_info(statement_imports);")
        existing_cols = {row[1] for row in cursor.fetchall()}

        new_cols = [
            ("file_hash", "TEXT"),
            ("detected_source", "TEXT"),
            ("status", "TEXT DEFAULT 'SUCCESS'"),
            ("rejected_records", "INTEGER DEFAULT 0"),
            ("error_summary", "TEXT"),
        ]
        for col_name, col_type in new_cols:
            if col_name not in existing_cols:
                cursor.execute(f"ALTER TABLE statement_imports ADD COLUMN {col_name} {col_type};")

        # Index on file_hash for fast duplicate lookup
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_imports_file_hash ON statement_imports(file_hash);")
        conn.commit()


def is_file_already_imported(file_hash: str, db_path: Path = DB_PATH) -> bool:
    """Check if a file with this SHA-256 hash was already successfully imported."""
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute(
            "SELECT import_id FROM statement_imports WHERE file_hash = ? AND status = 'SUCCESS' LIMIT 1",
            (file_hash,)
        )
        return cursor.fetchone() is not None


def log_import_v2(
    source_platform: str,
    file_name: str,
    file_hash: str,
    detected_source: str,
    status: str,
    total_extracted: int = 0,
    new_records: int = 0,
    duplicate_records: int = 0,
    rejected_records: int = 0,
    error_summary: str = "",
    db_path: Path = DB_PATH,
) -> int:
    """Enhanced import log entry with file hash and status tracking."""
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute(
            """
            INSERT INTO statement_imports
                (source_platform, file_name, file_hash, detected_source, status,
                 total_extracted, new_records, duplicate_records, rejected_records, error_summary)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (source_platform, file_name, file_hash, detected_source, status,
             total_extracted, new_records, duplicate_records, rejected_records, error_summary),
        )
        conn.commit()
        return cursor.lastrowid


# ── Transaction-level dedup against existing DB ─────────────────

PLATFORM_PREFIXES = {
    "Canara Bank": "CANARA",
    "Union Bank": "UNION",
    "Central Bank": "CENTRAL",
    "HDFC Bank": "HDFC",
    "Google Pay": "GPAY",
    "Paytm": "PAYTM",
    "PhonePe": "PHONEPE",
}


def clean_desc_key(desc: Any) -> str:
    """Normalize narration whitespace and case for deduplication matching."""
    return re.sub(r"\s+", " ", str(desc or "")).strip().lower()[:50]


def get_existing_transaction_keys(db_path: Path = DB_PATH) -> Tuple[set, set, set]:
    """
    Load existing transaction dedup keys from SQLite.
    Returns:
        utr_keys: set of (utr_no, amount, type) tuples
        fallback_name_keys: set of (date, amount, type, name_lower) tuples
        fallback_desc_keys: set of (source_platform, amount, type, clean_desc) tuples
    """
    utr_keys = set()
    fallback_name_keys = set()
    fallback_desc_keys = set()

    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute(
            "SELECT transaction_id, utr_no, amount, type, timestamp, name, description, source_platform FROM transactions"
        )
        for row in cursor.fetchall():
            utr = (row["utr_no"] or "").strip()
            amt = float(row["amount"])
            t_type = row["type"]
            ts = (row["timestamp"] or "").strip()
            name = (row["name"] or "").strip()
            desc = row["description"] or ""
            platform = row["source_platform"] or ""

            if utr:
                utr_keys.add((utr, amt, t_type))
            elif ts and name:
                fallback_name_keys.add((ts.split()[0], amt, t_type, name.lower()))
            elif desc:
                fallback_desc_keys.add((platform, amt, t_type, clean_desc_key(desc)))

    return utr_keys, fallback_name_keys, fallback_desc_keys


def filter_new_transactions(
    records: List[Dict[str, Any]],
    existing_utr_keys: set,
    existing_fallback_keys: set,
    existing_desc_keys: set,
) -> Tuple[List[Dict[str, Any]], int]:
    """
    Filter out records that already exist in the database.
    Uses matching strategies mirroring run_deduplication:
      1. UTR + amount + type
      2. Fallback: date + amount + type + name (for UTR-less counterparty records)
      3. Fallback: platform + amount + type + narration (for non-counterparty charges/fees/interest)
    Returns (new_records, skipped_count).
    """
    new_records = []
    skipped = 0

    for r in records:
        utr = (r.get("utr_no") or "").strip()
        amt = float(r.get("amount", 0.0))
        t_type = r.get("type")
        ts = (r.get("timestamp") or "").strip()
        name = (r.get("name") or "").strip()
        desc = r.get("description") or ""
        platform = r.get("source_platform") or ""

        already_exists = False

        if utr:
            if (utr, amt, t_type) in existing_utr_keys:
                already_exists = True
        elif ts and name:
            key = (ts.split()[0], amt, t_type, name.lower())
            if key in existing_fallback_keys:
                already_exists = True
        elif desc:
            desc_key = (platform, amt, t_type, clean_desc_key(desc))
            if desc_key in existing_desc_keys:
                already_exists = True

        if already_exists:
            skipped += 1
        else:
            new_records.append(r)

    return new_records, skipped


def assign_unique_transaction_ids(
    new_records: List[Dict[str, Any]],
    db_path: Path = DB_PATH,
    counter_state: Optional[Dict[str, int]] = None,
) -> Tuple[List[Dict[str, Any]], Dict[str, int]]:
    """
    Ensure every genuinely new transaction receives a fresh, non-conflicting
    SpendSmart transaction ID (e.g. CANARA_0986, UNION_0492) by querying the
    highest existing ID for that platform prefix in SQLite.
    """
    if counter_state is None:
        counter_state = {}
        with get_connection(db_path) as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT transaction_id FROM transactions")
            for (tid,) in cursor.fetchall():
                m = re.match(r"^([A-Z_]+)_(\d+)$", str(tid or ""))
                if m:
                    pfx, num = m.group(1), int(m.group(2))
                    counter_state[pfx] = max(counter_state.get(pfx, 0), num)

    renumbered = []
    for r in new_records:
        rec = dict(r)
        platform = rec.get("source_platform", "")
        prefix = PLATFORM_PREFIXES.get(platform, "TX")
        counter_state[prefix] = counter_state.get(prefix, 0) + 1
        rec["transaction_id"] = f"{prefix}_{counter_state[prefix]:04d}"
        renumbered.append(rec)

    return renumbered, counter_state


# ── Core batch import ───────────────────────────────────────────

def import_batch(
    pdf_paths: List[Path],
    db_path: Path = DB_PATH,
    raw_dir: Path = RAW_DIR,
) -> Dict[str, Any]:
    """
    Import a batch of PDF statement files.

    For each file:
      1. Compute SHA-256 and check for prior import.
      2. Extract ID text and identify the format.
      3. Route to the correct parser.
      4. Normalize records.
      5. Filter out transactions already in DB.
      6. Run within-batch dedup, self-transfer, refund detection on new records.
      7. Enrich and categorize.
      8. Persist to SQLite.
      9. Log import audit entry.

    After all files: regenerate canonical CSV and summary JSON from full DB.

    Returns a summary dict with per-file results.
    """
    migrate_audit_table(db_path)

    results: List[Dict[str, Any]] = []
    all_new_records: List[Dict[str, Any]] = []

    # Load existing DB keys once for cross-import dedup
    existing_utr_keys, existing_fallback_keys, existing_desc_keys = get_existing_transaction_keys(db_path)
    counter_state: Optional[Dict[str, int]] = None

    for pdf_path in pdf_paths:
        pdf_path = Path(pdf_path)
        file_result = {
            "file": pdf_path.name,
            "path": str(pdf_path),
            "status": "PENDING",
            "detected_source": "",
            "total_extracted": 0,
            "new_records": 0,
            "duplicate_records": 0,
            "rejected_records": 0,
            "error": "",
        }

        # ── Step 1: Validate file ──
        if not pdf_path.exists():
            file_result["status"] = "FAILED"
            file_result["error"] = "File not found"
            results.append(file_result)
            continue

        if not pdf_path.suffix.lower() == ".pdf":
            file_result["status"] = "FAILED"
            file_result["error"] = f"Not a PDF file (extension: {pdf_path.suffix})"
            results.append(file_result)
            continue

        # ── Step 2: File-level duplicate check ──
        file_hash = sha256_file(pdf_path)

        if is_file_already_imported(file_hash, db_path):
            file_result["status"] = "SKIPPED_DUPLICATE_FILE"
            file_result["error"] = "Exact file already imported (SHA-256 match)"
            log_import_v2(
                source_platform="",
                file_name=pdf_path.name,
                file_hash=file_hash,
                detected_source="",
                status="SKIPPED_DUPLICATE_FILE",
                db_path=db_path,
            )
            results.append(file_result)
            continue

        # ── Step 3: Identify format ──
        id_text = extract_id_text(pdf_path)
        if id_text is None:
            file_result["status"] = "FAILED"
            file_result["error"] = "Corrupt or unreadable PDF"
            log_import_v2(
                source_platform="",
                file_name=pdf_path.name,
                file_hash=file_hash,
                detected_source="",
                status="FAILED",
                error_summary="Corrupt or unreadable PDF",
                db_path=db_path,
            )
            results.append(file_result)
            continue

        match = identify_format(id_text)
        if match is None:
            file_result["status"] = "UNSUPPORTED"
            file_result["error"] = "Could not identify statement format"
            log_import_v2(
                source_platform="Unknown",
                file_name=pdf_path.name,
                file_hash=file_hash,
                detected_source="Unknown",
                status="UNSUPPORTED",
                error_summary="Unrecognized statement format",
                db_path=db_path,
            )
            results.append(file_result)
            continue

        parser_fn, source_platform = match
        file_result["detected_source"] = source_platform

        # ── Step 4: Parse ──
        try:
            canonical_rows, audit_rows = parser_fn(pdf_path)
        except Exception as e:
            file_result["status"] = "FAILED"
            file_result["error"] = f"Parser error: {e}"
            log_import_v2(
                source_platform=source_platform,
                file_name=pdf_path.name,
                file_hash=file_hash,
                detected_source=source_platform,
                status="FAILED",
                error_summary=f"Parser error: {e}",
                db_path=db_path,
            )
            results.append(file_result)
            continue

        file_result["total_extracted"] = len(canonical_rows)

        if not canonical_rows:
            file_result["status"] = "FAILED"
            file_result["error"] = "Parser returned 0 transactions"
            log_import_v2(
                source_platform=source_platform,
                file_name=pdf_path.name,
                file_hash=file_hash,
                detected_source=source_platform,
                status="FAILED",
                total_extracted=0,
                error_summary="Parser returned 0 transactions",
                db_path=db_path,
            )
            results.append(file_result)
            continue

        # ── Step 5: Normalize ──
        normalized = [normalize_record(r) for r in canonical_rows if clean_str(r.get("transaction_id"))]

        # ── Step 6: Transaction-level dedup against existing DB ──
        new_records, db_dup_count = filter_new_transactions(
            normalized, existing_utr_keys, existing_fallback_keys, existing_desc_keys
        )

        file_result["duplicate_records"] = db_dup_count
        file_result["new_records"] = len(new_records)

        if not new_records:
            file_result["status"] = "SUCCESS"
            file_result["error"] = "All transactions already in database (overlapping statement)"
            log_import_v2(
                source_platform=source_platform,
                file_name=pdf_path.name,
                file_hash=file_hash,
                detected_source=source_platform,
                status="SUCCESS",
                total_extracted=len(normalized),
                new_records=0,
                duplicate_records=db_dup_count,
                db_path=db_path,
            )
            results.append(file_result)
            continue

        # Assign unique, non-colliding transaction IDs based on database sequence
        new_records, counter_state = assign_unique_transaction_ids(new_records, db_path, counter_state)

        # Accumulate new records for batch-level cross-source processing
        all_new_records.extend(new_records)

        # Update existing keys so subsequent files in the batch also dedup correctly
        for r in new_records:
            utr = (r.get("utr_no") or "").strip()
            if utr:
                existing_utr_keys.add((utr, r["amount"], r["type"]))
            elif r.get("timestamp") and r.get("name"):
                existing_fallback_keys.add(
                    (r["timestamp"].split()[0], r["amount"], r["type"], r["name"].lower())
                )
            elif r.get("description"):
                existing_desc_keys.add(
                    (r["source_platform"], r["amount"], r["type"], clean_desc_key(r["description"]))
                )

        file_result["status"] = "SUCCESS"
        results.append(file_result)

    # ── Batch-level processing: dedup + self-transfer + refund + categorize ──
    if all_new_records:
        # Also load existing records from DB for cross-source detection
        existing_records = _load_existing_records(db_path)
        combined = existing_records + all_new_records

        # Run pipeline detection on the full combined set
        combined, dup_count = run_deduplication(combined)
        combined, transfer_count = run_self_transfer_detection(combined)
        combined, refund_count = run_refund_detection(combined)
        combined = enrich_and_categorize_records(combined)

        # Save ALL records (upsert preserves existing, updates flags)
        save_transactions(combined, db_path)

        # Update per-file new_records counts based on what actually made it
        # (within-batch dedup may have changed counts)
        new_ids = {r["transaction_id"] for r in all_new_records}
        actually_new = [r for r in combined if r["transaction_id"] in new_ids]
        dup_in_batch = sum(1 for r in actually_new if r.get("is_duplicate", 0) == 1)

        # Log each successful file
        for fr in results:
            if fr["status"] == "SUCCESS" and fr["new_records"] > 0:
                log_import_v2(
                    source_platform=fr["detected_source"],
                    file_name=fr["file"],
                    file_hash=sha256_file(Path(fr["path"])),
                    detected_source=fr["detected_source"],
                    status="SUCCESS",
                    total_extracted=fr["total_extracted"],
                    new_records=fr["new_records"],
                    duplicate_records=fr["duplicate_records"],
                    db_path=db_path,
                )

    # ── Regenerate outputs ──
    _regenerate_outputs(db_path)

    # ── Build summary ──
    total_new = sum(r["new_records"] for r in results)
    total_dup = sum(r["duplicate_records"] for r in results)
    total_failed = sum(1 for r in results if r["status"] == "FAILED")
    total_skipped = sum(1 for r in results if r["status"] == "SKIPPED_DUPLICATE_FILE")

    summary = {
        "timestamp": datetime.now().isoformat(),
        "files_processed": len(pdf_paths),
        "files_succeeded": sum(1 for r in results if r["status"] == "SUCCESS"),
        "files_skipped_duplicate": total_skipped,
        "files_failed": total_failed,
        "files_unsupported": sum(1 for r in results if r["status"] == "UNSUPPORTED"),
        "total_new_transactions": total_new,
        "total_duplicate_transactions": total_dup,
        "per_file": results,
    }

    return summary


def _load_existing_records(db_path: Path = DB_PATH) -> List[Dict[str, Any]]:
    """Load all existing transactions from SQLite as dicts for pipeline processing."""
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM transactions")
        columns = [desc[0] for desc in cursor.description]
        rows = cursor.fetchall()
        records = []
        for row in rows:
            r = dict(zip(columns, row))
            # Ensure consistent types for pipeline functions
            r["amount"] = float(r.get("amount", 0.0))
            r["is_duplicate"] = int(r.get("is_duplicate", 0))
            r["is_refund"] = int(r.get("is_refund", 0))
            r["is_self_transfer"] = int(r.get("is_self_transfer", 0))
            r["utr_no"] = str(r.get("utr_no") or "")
            r["name"] = str(r.get("name") or "")
            r["timestamp"] = str(r.get("timestamp") or "")
            r["description"] = str(r.get("description") or "")
            r["source_platform"] = str(r.get("source_platform") or "")
            r["source_label"] = str(r.get("source_label") or "")
            r["upi_id"] = str(r.get("upi_id") or "")
            r["duplicate_of_id"] = str(r.get("duplicate_of_id") or "")
            r["refund_of_id"] = str(r.get("refund_of_id") or "")
            r["transfer_linked_id"] = str(r.get("transfer_linked_id") or "")
            r["normalized_name"] = str(r.get("normalized_name") or "")
            r["predicted_category"] = str(r.get("predicted_category") or "")
            r["category_method"] = str(r.get("category_method") or "")
            r["category_confidence"] = float(r.get("category_confidence") or 0.0)
            records.append(r)
        return records


def _regenerate_outputs(db_path: Path = DB_PATH) -> None:
    """Regenerate canonical CSV and summary JSON from the authoritative database."""
    records = _load_existing_records(db_path)

    if not records:
        return

    # Write canonical CSV
    CANONICAL_ALL_CSV.parent.mkdir(parents=True, exist_ok=True)
    master_df = pd.DataFrame(records)
    # Drop the auto-increment 'id' and 'imported_at' columns from CSV output
    drop_cols = [c for c in ("id", "imported_at") if c in master_df.columns]
    master_df = master_df.drop(columns=drop_cols, errors="ignore")
    master_df.to_csv(CANONICAL_ALL_CSV, index=False, encoding="utf-8-sig")

    # Write summary JSON
    db_summary = get_summary(db_path)
    uncat_count = sum(1 for r in records if r.get("predicted_category") == "Uncategorized")
    cat_count = len(records) - uncat_count

    summary_data = {
        "total_sources_processed": len(set(r["source_platform"] for r in records)),
        "total_records_ingested": len(records),
        "total_duplicates_detected": sum(1 for r in records if r.get("is_duplicate", 0) == 1),
        "total_self_transfers_detected": sum(1 for r in records if r.get("is_self_transfer", 0) == 1),
        "total_refunds_detected": sum(1 for r in records if r.get("is_refund", 0) == 1),
        "total_categorized": cat_count,
        "total_uncategorized": uncat_count,
        "database_stats": db_summary,
        "master_csv": str(CANONICAL_ALL_CSV.resolve()),
    }

    with open(SUMMARY_JSON, "w", encoding="utf-8") as f:
        json.dump(summary_data, f, indent=2)


# ── CLI entry point ─────────────────────────────────────────────

def main():
    """CLI: import PDFs from arguments or scan data/raw/ for all PDFs."""
    if len(sys.argv) > 1:
        pdf_paths = [Path(p) for p in sys.argv[1:]]
    else:
        # Default: scan data/raw/ for all PDF files
        pdf_paths = sorted(RAW_DIR.glob("*.pdf"))
        if not pdf_paths:
            print(f"No PDF files found in {RAW_DIR.resolve()}")
            sys.exit(1)

    print(f"SpendSmart Batch Import -- {len(pdf_paths)} file(s)")
    print("=" * 60)

    summary = import_batch(pdf_paths)

    print("\n" + "=" * 60)
    print("IMPORT COMPLETE")
    print("=" * 60)
    print(f"Files processed:  {summary['files_processed']}")
    print(f"  Succeeded:      {summary['files_succeeded']}")
    print(f"  Skipped (dup):  {summary['files_skipped_duplicate']}")
    print(f"  Failed:         {summary['files_failed']}")
    print(f"  Unsupported:    {summary['files_unsupported']}")
    print(f"New transactions: {summary['total_new_transactions']}")
    print(f"Dup transactions: {summary['total_duplicate_transactions']}")

    print("\nPer-file details:")
    for fr in summary["per_file"]:
        status_icon = {"SUCCESS": "[OK]", "FAILED": "[FAIL]", "SKIPPED_DUPLICATE_FILE": "[SKIP]", "UNSUPPORTED": "[?]"}
        icon = status_icon.get(fr["status"], "[.]")
        print(f"  {icon:6s} {fr['file']:35s}  {fr['status']:25s}  "
              f"extracted={fr['total_extracted']:4d}  new={fr['new_records']:4d}  "
              f"dup={fr['duplicate_records']:4d}")
        if fr["error"]:
            print(f"    -> {fr['error']}")

    # Verify DB integrity
    with get_connection() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT COUNT(*) FROM transactions")
        total = cursor.fetchone()[0]
    print(f"\nDatabase total: {total} transactions")
    print(f"Canonical CSV:  {CANONICAL_ALL_CSV.resolve()}")
    print(f"Summary JSON:   {SUMMARY_JSON.resolve()}")


if __name__ == "__main__":
    main()
