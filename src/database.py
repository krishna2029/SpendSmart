"""
SpendSmart — Database Persistence Layer (SQLite)
Manages canonical transaction persistence, statement import logs, and query helpers.
"""

from pathlib import Path
import sqlite3
from typing import List, Dict, Any, Optional

DB_PATH = Path("data/spendsmart.db")


def get_connection(db_path: Path = DB_PATH) -> sqlite3.Connection:
    """Connect to SQLite database with Row factory enabled."""
    db_path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    return conn


def init_db(db_path: Path = DB_PATH) -> None:
    """Initialize database tables and indices if they do not exist."""
    with get_connection(db_path) as conn:
        cursor = conn.cursor()

        # Statement imports log
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS statement_imports (
                import_id INTEGER PRIMARY KEY AUTOINCREMENT,
                source_platform TEXT NOT NULL,
                file_name TEXT,
                imported_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                total_extracted INTEGER DEFAULT 0,
                new_records INTEGER DEFAULT 0,
                duplicate_records INTEGER DEFAULT 0
            )
        """)

        # Canonical transactions table
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS transactions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                transaction_id TEXT UNIQUE NOT NULL,
                timestamp TEXT,
                name TEXT,
                upi_id TEXT,
                utr_no TEXT,
                type TEXT NOT NULL CHECK(type IN ('CREDIT', 'DEBIT')),
                amount REAL NOT NULL CHECK(amount >= 0),
                source_label TEXT,
                description TEXT,
                source_platform TEXT NOT NULL,
                is_duplicate INTEGER DEFAULT 0,
                duplicate_of_id TEXT,
                is_refund INTEGER DEFAULT 0,
                refund_of_id TEXT,
                is_self_transfer INTEGER DEFAULT 0,
                transfer_linked_id TEXT,
                normalized_name TEXT,
                predicted_category TEXT,
                category_method TEXT,
                category_confidence REAL,
                imported_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)

        # Check and add columns dynamically if database already existed
        cursor.execute("PRAGMA table_info(transactions);")
        existing_cols = {row[1] for row in cursor.fetchall()}
        if "is_self_transfer" not in existing_cols:
            cursor.execute("ALTER TABLE transactions ADD COLUMN is_self_transfer INTEGER DEFAULT 0;")
        if "transfer_linked_id" not in existing_cols:
            cursor.execute("ALTER TABLE transactions ADD COLUMN transfer_linked_id TEXT;")
        if "normalized_name" not in existing_cols:
            cursor.execute("ALTER TABLE transactions ADD COLUMN normalized_name TEXT;")
        if "predicted_category" not in existing_cols:
            cursor.execute("ALTER TABLE transactions ADD COLUMN predicted_category TEXT;")
        if "category_method" not in existing_cols:
            cursor.execute("ALTER TABLE transactions ADD COLUMN category_method TEXT;")
        if "category_confidence" not in existing_cols:
            cursor.execute("ALTER TABLE transactions ADD COLUMN category_confidence REAL;")

        # Performance & Deduplication Indices
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_transactions_utr ON transactions(utr_no) WHERE utr_no IS NOT NULL AND utr_no != '';")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_transactions_platform ON transactions(source_platform);")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_transactions_timestamp ON transactions(timestamp);")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_transactions_dedup ON transactions(amount, type, timestamp);")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_transactions_transfer ON transactions(is_self_transfer);")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_transactions_category ON transactions(predicted_category);")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_transactions_merchant ON transactions(normalized_name);")

        conn.commit()


def save_transactions(records: List[Dict[str, Any]], db_path: Path = DB_PATH) -> int:
    """
    Insert or replace canonical transaction records into SQLite database.
    Returns the number of rows inserted/updated.
    """
    if not records:
        return 0

    init_db(db_path)

    query = """
        INSERT INTO transactions (
            transaction_id, timestamp, name, upi_id, utr_no,
            type, amount, source_label, description, source_platform,
            is_duplicate, duplicate_of_id, is_refund, refund_of_id,
            is_self_transfer, transfer_linked_id,
            normalized_name, predicted_category, category_method, category_confidence
        ) VALUES (
            :transaction_id, :timestamp, :name, :upi_id, :utr_no,
            :type, :amount, :source_label, :description, :source_platform,
            :is_duplicate, :duplicate_of_id, :is_refund, :refund_of_id,
            :is_self_transfer, :transfer_linked_id,
            :normalized_name, :predicted_category, :category_method, :category_confidence
        )
        ON CONFLICT(transaction_id) DO UPDATE SET
            timestamp=COALESCE(NULLIF(excluded.timestamp, ''), transactions.timestamp),
            name=COALESCE(NULLIF(excluded.name, ''), transactions.name),
            upi_id=COALESCE(NULLIF(excluded.upi_id, ''), transactions.upi_id),
            utr_no=COALESCE(NULLIF(excluded.utr_no, ''), transactions.utr_no),
            type=COALESCE(NULLIF(excluded.type, ''), transactions.type),
            amount=COALESCE(excluded.amount, transactions.amount),
            source_label=COALESCE(NULLIF(excluded.source_label, ''), transactions.source_label),
            description=COALESCE(NULLIF(excluded.description, ''), transactions.description),
            source_platform=COALESCE(NULLIF(excluded.source_platform, ''), transactions.source_platform),
            is_duplicate=excluded.is_duplicate,
            duplicate_of_id=excluded.duplicate_of_id,
            is_refund=excluded.is_refund,
            refund_of_id=excluded.refund_of_id,
            is_self_transfer=excluded.is_self_transfer,
            transfer_linked_id=excluded.transfer_linked_id,
            normalized_name=COALESCE(NULLIF(excluded.normalized_name, ''), transactions.normalized_name),
            predicted_category=COALESCE(NULLIF(excluded.predicted_category, ''), transactions.predicted_category),
            category_method=COALESCE(NULLIF(excluded.category_method, ''), transactions.category_method),
            category_confidence=COALESCE(excluded.category_confidence, transactions.category_confidence)
    """

    # Ensure optional keys are populated with defaults if missing in dict
    formatted = []
    for r in records:
        row = {
            "transaction_id": r.get("transaction_id"),
            "timestamp": r.get("timestamp") or None,
            "name": r.get("name") or None,
            "upi_id": r.get("upi_id") or None,
            "utr_no": str(r.get("utr_no")).strip() if r.get("utr_no") else None,
            "type": r.get("type"),
            "amount": float(r.get("amount", 0.0)),
            "source_label": r.get("source_label") or None,
            "description": r.get("description") or None,
            "source_platform": r.get("source_platform"),
            "is_duplicate": int(r.get("is_duplicate", 0)),
            "duplicate_of_id": r.get("duplicate_of_id") or None,
            "is_refund": int(r.get("is_refund", 0)),
            "refund_of_id": r.get("refund_of_id") or None,
            "is_self_transfer": int(r.get("is_self_transfer", 0)),
            "transfer_linked_id": r.get("transfer_linked_id") or None,
            "normalized_name": r.get("normalized_name") or None,
            "predicted_category": r.get("predicted_category") or None,
            "category_method": r.get("category_method") or None,
            "category_confidence": float(r.get("category_confidence", 0.0)) if r.get("category_confidence") is not None else None,
        }
        formatted.append(row)

    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.executemany(query, formatted)
        conn.commit()
        return cursor.rowcount


def log_import(source_platform: str, file_name: str, total_extracted: int, new_records: int, duplicate_records: int, db_path: Path = DB_PATH) -> int:
    """Log statement import operation."""
    init_db(db_path)
    with get_connection(db_path) as conn:
        cursor = conn.cursor()
        cursor.execute(
            """
            INSERT INTO statement_imports (source_platform, file_name, total_extracted, new_records, duplicate_records)
            VALUES (?, ?, ?, ?, ?)
            """,
            (source_platform, file_name, total_extracted, new_records, duplicate_records)
        )
        conn.commit()
        return cursor.lastrowid


def get_summary(db_path: Path = DB_PATH) -> Dict[str, Any]:
    """Get high-level statistics from the database."""
    init_db(db_path)
    with get_connection(db_path) as conn:
        cursor = conn.cursor()

        cursor.execute("SELECT COUNT(*) FROM transactions;")
        total_txns = cursor.fetchone()[0]

        cursor.execute("SELECT COUNT(*) FROM transactions WHERE is_duplicate = 1;")
        duplicate_txns = cursor.fetchone()[0]

        cursor.execute("SELECT COUNT(*) FROM transactions WHERE is_refund = 1;")
        refund_txns = cursor.fetchone()[0]

        cursor.execute("SELECT COUNT(*) FROM transactions WHERE is_self_transfer = 1;")
        self_transfer_txns = cursor.fetchone()[0]

        cursor.execute("""
            SELECT source_platform, COUNT(*) as count
            FROM transactions
            GROUP BY source_platform;
        """)
        by_platform = {row["source_platform"]: row["count"] for row in cursor.fetchall()}

        cursor.execute("""
            SELECT type, COUNT(*) as count, SUM(amount) as total_amount
            FROM transactions
            WHERE is_duplicate = 0 AND is_self_transfer = 0
            GROUP BY type;
        """)
        by_type = {row["type"]: {"count": row["count"], "total_amount": row["total_amount"]} for row in cursor.fetchall()}

        cursor.execute("""
            SELECT COALESCE(predicted_category, 'Uncategorized') as category, COUNT(*) as count
            FROM transactions
            GROUP BY category
            ORDER BY count DESC;
        """)
        by_category = {row["category"]: row["count"] for row in cursor.fetchall()}

        return {
            "total_transactions": total_txns,
            "duplicate_transactions": duplicate_txns,
            "refund_transactions": refund_txns,
            "self_transfer_transactions": self_transfer_txns,
            "by_platform": by_platform,
            "by_type": by_type,
            "by_category": by_category,
        }
