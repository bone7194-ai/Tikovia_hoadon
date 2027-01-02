import json
import os
import sqlite3
import unicodedata
import re
from contextlib import contextmanager
from datetime import datetime

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
DB_PATH = os.path.join(DATA_DIR, "reconcile.db")


def is_valid_bank_account(val: str | None) -> bool:
    """Return True if val looks like a real bank account number (never a date/timestamp like '27/01/2026')."""
    s = (val or "").strip()
    if not s or len(s) < 4:
        return False
    # Reject DD/MM/YYYY, YYYY-MM-DD, DD-MM-YYYY, or datetime strings
    if re.match(r"^\d{1,4}[/\-\.]\d{1,2}[/\-\.]\d{1,4}(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?$", s):
        return False
    # Must contain at least 4 digits
    if sum(1 for ch in s if ch.isdigit()) < 4:
        return False
    return True


def normalize_nfc(text: str | None) -> str:
    """Normalize text to precomposed Unicode NFC and trim outer whitespace."""
    if not text:
        return ""
    return unicodedata.normalize("NFC", str(text)).strip()


def normalize_text(text: str | None) -> str:
    """Normalize Vietnamese text to uppercase ASCII without diacritics or extra spaces."""
    if not text:
        return ""
    s = normalize_nfc(text)
    s = s.replace("đ", "d").replace("Đ", "D")
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = s.upper()
    s = re.sub(r"[^A-Z0-9\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def core_business_name(text: str | None) -> str:
    """Strip common Vietnamese business prefixes and expand abbreviations for reliable name comparison."""
    s = normalize_text(text)
    if not s:
        return ""
    # Expand common Vietnamese bank abbreviations into standard full words
    abbr_pairs = [
        (r"\bXNK\b", "XUAT NHAP KHAU"),
        (r"\bPTTM\b", "PHAT TRIEN THUONG MAI"),
        (r"\bPTDV\b", "PHAT TRIEN DICH VU"),
        (r"\bDTPT\b", "DAU TU PHAT TRIEN"),
        (r"\bSXTM\b", "SAN XUAT THUONG MAI"),
        (r"\bTMDV\b", "THUONG MAI DICH VU"),
        (r"\bDVVT\b", "DICH VU VAN TAI"),
        (r"\bTMXNK\b", "THUONG MAI XUAT NHAP KHAU"),
        (r"\bTM\b", "THUONG MAI"),
        (r"\bDV\b", "DICH VU"),
        (r"\bSX\b", "SAN XUAT"),
        (r"\bXD\b", "XAY DUNG"),
        (r"\bVT\b", "VAN TAI"),
        (r"\bDT\b", "DAU TU"),
        (r"\bDL\b", "DU LICH"),
        (r"\bQT\b", "QUOC TE"),
        (r"\bGN\b", "GIAO NHAN"),
        (r"\bHTX\b", "HOP TAC XA"),
        (r"\bMTV\b", ""),
        (r"\bMOT THANH VIEN\b", ""),
        (r"\bCTCP\b", "CONG TY CO PHAN"),
        (r"\bCP\b", "CO PHAN"),
        (r"\bCT\b", "CONG TY"),
        (r"\bCTY\b", "CONG TY"),
        (r"\bPT\b", "PHAT TRIEN"),
    ]
    for pat, repl in abbr_pairs:
        s = re.sub(pat, repl, s)
    s = re.sub(r"\s+", " ", s).strip()

    prefixes = [
        "VND TGTT ",
        "VND HKD HKD ",
        "VND HKD ",
        "CHI NHANH ",
        "CN ",
        "HO KINH DOANH ",
        "HKD ",
        "HOP TAC XA ",
        "CONG TY TNHH THUONG MAI DICH VU ",
        "CONG TY TNHH THUONG MAI VA DICH VU ",
        "CONG TY TNHH DICH VU VA THUONG MAI ",
        "CONG TY TNHH THUONG MAI VA SAN XUAT ",
        "CONG TY TNHH SAN XUAT THUONG MAI ",
        "CONG TY TNHH SAN XUAT VA THUONG MAI ",
        "CONG TY TNHH DICH VU AN UONG ",
        "CONG TY TNHH THUONG MAI ",
        "CONG TY TNHH DICH VU ",
        "CONG TY TNHH ",
        "CONG TY CO PHAN ",
        "CONG TY ",
        "DOANH NGHIEP TU NHAN ",
        "DNTN ",
        "CO SO SAN XUAT ",
        "CO SO ",
    ]
    changed = True
    while changed:
        changed = False
        for p in prefixes:
            if s.startswith(p):
                s = s[len(p):].strip()
                changed = True
    for old_sfx, new_sfx in (
        (" TAI DN", " TAI DA NANG"),
        (" TAI TP HCM", " TAI HO CHI MINH"),
        (" TAI HCM", " TAI HO CHI MINH"),
        (" TAI HN", " TAI HA NOI"),
    ):
        if s.endswith(old_sfx):
            s = s[: -len(old_sfx)] + new_sfx
    return s


def classify_party_kind(name: str | None, tax_code: str | None = "", direction: str = "sale") -> str:
    """Classify an invoice counterparty as Công ty, Hộ kinh doanh, Cá nhân, or Khách lẻ."""
    raw = (name or "").strip()
    if not raw:
        return "Khách lẻ"
    norm = normalize_text(raw)
    if any(k in norm for k in ("HO KINH DOANH", "HKD")):
        return "Hộ kinh doanh"
    if any(
        k in norm
        for k in (
            "CONG TY", "CTY", "TNHH", "CO PHAN", "DNTN", "CHI NHANH", "DOANH NGHIEP",
            "TRUNG TAM", "TRUONG HOC", "TRUONG MAM NON", "TRUONG TIEU HOC",
            "TRUONG THCS", "TRUONG THPT", "TRUONG DAI HOC", "TRUONG CAO DANG",
        )
    ):
        return "Công ty"
    if direction == "purchase":
        return "Nhà cung cấp"
    return "Cá nhân"


def now_iso() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


VALID_INVOICE_STATUS_SQL = (
    "LOWER(COALESCE(status, '')) NOT LIKE '%hủy%' "
    "AND LOWER(COALESCE(status, '')) NOT LIKE '%huy%' "
    "AND LOWER(COALESCE(status, '')) NOT LIKE '%bị thay thế%' "
    "AND LOWER(COALESCE(status, '')) NOT LIKE '%bi thay the%'"
)

VALID_INV_I_STATUS_SQL = (
    "LOWER(COALESCE(i.status, '')) NOT LIKE '%hủy%' "
    "AND LOWER(COALESCE(i.status, '')) NOT LIKE '%huy%' "
    "AND LOWER(COALESCE(i.status, '')) NOT LIKE '%bị thay thế%' "
    "AND LOWER(COALESCE(i.status, '')) NOT LIKE '%bi thay the%'"
)


def is_excluded_invoice_status(status: str | None) -> bool:
    """Return True if invoice is cancelled (hủy) or superseded (bị thay thế) and must be excluded from ledgers/matching."""
    s = normalize_nfc(status).lower()
    return (
        "hủy" in s
        or "huy" in s
        or "bị thay thế" in s
        or "bi thay the" in s
    )


def _get_backup_dir() -> str:
    db_dir = os.path.dirname(os.path.abspath(DB_PATH))
    return os.path.join(db_dir, "backups")


def _db_has_user_data(db_path: str) -> bool:
    if not os.path.isfile(db_path) or os.path.getsize(db_path) == 0:
        return False
    try:
        with sqlite3.connect(db_path) as conn:
            tbls = {r[0] for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
            for t in ("invoices", "bank_transactions", "customers", "customer_aliases", "manual_payments"):
                if t in tbls:
                    cnt = conn.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]
                    if cnt > 0:
                        return True
    except Exception:
        return False
    return False


def create_db_backup(reason: str = "auto", max_keep: int = 30, force: bool = False) -> str | None:
    """Create a safe online SQLite backup in <db_dir>/backups/ before startup, migration, or deletion."""
    if not os.path.isfile(DB_PATH) or os.path.getsize(DB_PATH) == 0:
        return None
    if not force and not _db_has_user_data(DB_PATH):
        return None

    bdir = _get_backup_dir()
    os.makedirs(bdir, exist_ok=True)
    safe_reason = re.sub(r"[^a-zA-Z0-9_\-]", "_", reason or "auto")

    # Throttle repeated 'pre_init' / 'auto' backups within 60 seconds
    if not force:
        existing = sorted(
            [f for f in os.listdir(bdir) if f.endswith(f"_{safe_reason}.db")],
            reverse=True,
        )
        if existing:
            newest_path = os.path.join(bdir, existing[0])
            try:
                if (datetime.now().timestamp() - os.path.getmtime(newest_path)) < 60:
                    return None
            except OSError:
                pass

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    fname = f"reconcile_{ts}_{safe_reason}.db"
    dst_path = os.path.join(bdir, fname)
    idx = 1
    while os.path.exists(dst_path):
        fname = f"reconcile_{ts}_{idx}_{safe_reason}.db"
        dst_path = os.path.join(bdir, fname)
        idx += 1

    try:
        with sqlite3.connect(DB_PATH, timeout=30.0) as src, sqlite3.connect(dst_path, timeout=30.0) as dst:
            src.backup(dst)
    except Exception:
        if os.path.exists(dst_path):
            try:
                os.remove(dst_path)
            except OSError:
                pass
        return None

    # Prune oldest backups beyond max_keep
    try:
        all_files = sorted(
            [os.path.join(bdir, f) for f in os.listdir(bdir) if f.endswith(".db")],
            key=lambda p: os.path.getmtime(p),
            reverse=True,
        )
        for old_p in all_files[max_keep:]:
            os.remove(old_p)
    except OSError:
        pass

    return dst_path


def list_db_backups() -> list[dict]:
    bdir = _get_backup_dir()
    if not os.path.isdir(bdir):
        return []
    out = []
    for fname in sorted(os.listdir(bdir), reverse=True):
        if not fname.endswith(".db"):
            continue
        fpath = os.path.join(bdir, fname)
        if not os.path.isfile(fpath):
            continue
        st = os.stat(fpath)
        m = re.match(r"^reconcile_\d{8}_\d{6}(?:_\d+)?_(.+)\.db$", fname)
        reason = m.group(1) if m else "auto"
        out.append(
            {
                "filename": fname,
                "reason": reason,
                "size_kb": round(st.st_size / 1024, 1),
                "created_at": datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
            }
        )
    return out


def restore_db_backup(filename: str) -> dict:
    bdir = _get_backup_dir()
    safe_name = os.path.basename(filename or "")
    src_path = os.path.join(bdir, safe_name)
    if not safe_name.endswith(".db") or not os.path.isfile(src_path):
        raise ValueError("Không tìm thấy file sao lưu.")
    # Save a backup of current state before overwriting
    create_db_backup("pre_restore", force=True)
    with sqlite3.connect(src_path, timeout=30.0) as src, sqlite3.connect(DB_PATH, timeout=30.0) as dst:
        src.backup(dst)
    init_db()
    with get_conn() as conn:
        inv_cnt = conn.execute("SELECT COUNT(*) FROM invoices").fetchone()[0]
        bank_cnt = conn.execute("SELECT COUNT(*) FROM bank_transactions").fetchone()[0]
        rec_cnt = conn.execute("SELECT COUNT(*) FROM reconciliations").fetchone()[0]
    return {"restored": safe_name, "invoices": inv_cnt, "bank": bank_cnt, "reconciliations": rec_cnt}


def init_db():
    data_dir = os.path.dirname(os.path.abspath(DB_PATH))
    os.makedirs(data_dir, exist_ok=True)
    create_db_backup("pre_init")
    with sqlite3.connect(DB_PATH, timeout=30.0) as conn:
        conn.execute("PRAGMA journal_mode = WAL;")
        conn.execute("PRAGMA synchronous = NORMAL;")
        conn.execute("PRAGMA busy_timeout = 30000;")
        conn.execute("PRAGMA foreign_keys = ON;")
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS customers (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                canonical_name TEXT NOT NULL,
                normalized_name TEXT NOT NULL,
                customer_type TEXT DEFAULT 'HKD / Công ty',
                party_role TEXT DEFAULT 'customer',
                tax_code TEXT DEFAULT '',
                address TEXT DEFAULT '',
                phone TEXT DEFAULT '',
                note TEXT DEFAULT '',
                created_at TEXT NOT NULL
            );

            CREATE UNIQUE INDEX IF NOT EXISTS idx_customers_tax_nonempty
            ON customers(tax_code) WHERE tax_code != '';

            CREATE INDEX IF NOT EXISTS idx_customers_norm
            ON customers(normalized_name);

            CREATE TABLE IF NOT EXISTS customer_aliases (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                customer_id INTEGER NOT NULL REFERENCES customers(id) ON DELETE CASCADE,
                alias_name TEXT DEFAULT '',
                normalized_alias TEXT DEFAULT '',
                bank_account TEXT DEFAULT '',
                bank_name TEXT DEFAULT '',
                keyword TEXT DEFAULT '',
                note TEXT DEFAULT '',
                created_at TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_alias_norm ON customer_aliases(normalized_alias);
            CREATE INDEX IF NOT EXISTS idx_alias_acc ON customer_aliases(bank_account);

            CREATE TABLE IF NOT EXISTS import_batches (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                filename TEXT NOT NULL,
                import_mode TEXT NOT NULL DEFAULT 'auto',
                invoices_count INTEGER NOT NULL DEFAULT 0,
                bank_count INTEGER NOT NULL DEFAULT 0,
                date_range_info TEXT DEFAULT '',
                data_year TEXT DEFAULT '',
                ledger_status TEXT NOT NULL DEFAULT 'draft',
                posted_at TEXT DEFAULT '',
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS invoices (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                direction TEXT NOT NULL DEFAULT 'sale',
                series TEXT NOT NULL,
                invoice_no TEXT NOT NULL,
                invoice_date TEXT NOT NULL,
                seller_tax_code TEXT DEFAULT '',
                seller_name TEXT DEFAULT '',
                buyer_tax_code TEXT DEFAULT '',
                buyer_name TEXT DEFAULT '',
                buyer_address TEXT DEFAULT '',
                buyer_cccd TEXT DEFAULT '',
                amount_before_tax INTEGER NOT NULL DEFAULT 0,
                tax_amount INTEGER NOT NULL DEFAULT 0,
                discount_amount INTEGER NOT NULL DEFAULT 0,
                total_amount INTEGER NOT NULL DEFAULT 0,
                status TEXT DEFAULT '',
                check_result TEXT DEFAULT '',
                customer_id INTEGER REFERENCES customers(id) ON DELETE SET NULL,
                note TEXT DEFAULT '',
                source_file TEXT DEFAULT '',
                import_batch_id INTEGER REFERENCES import_batches(id) ON DELETE CASCADE,
                ledger_status TEXT NOT NULL DEFAULT 'draft',
                created_at TEXT NOT NULL,
                UNIQUE(direction, series, invoice_no, seller_tax_code)
            );

            CREATE INDEX IF NOT EXISTS idx_invoices_date ON invoices(invoice_date);
            CREATE INDEX IF NOT EXISTS idx_invoices_cust ON invoices(customer_id);

            CREATE TABLE IF NOT EXISTS bank_transactions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                tx_no TEXT NOT NULL UNIQUE,
                tx_datetime TEXT NOT NULL,
                tx_date TEXT NOT NULL,
                accounting_date TEXT DEFAULT '',
                debit_amount INTEGER NOT NULL DEFAULT 0,
                credit_amount INTEGER NOT NULL DEFAULT 0,
                details TEXT DEFAULT '',
                raw_counterparty TEXT DEFAULT '',
                extracted_sender TEXT DEFAULT '',
                counterparty_account TEXT DEFAULT '',
                counterparty_bank TEXT DEFAULT '',
                tx_category TEXT NOT NULL DEFAULT 'sale_inflow',
                customer_id INTEGER REFERENCES customers(id) ON DELETE SET NULL,
                explicit_invoice_ref TEXT DEFAULT '',
                ledger_target TEXT DEFAULT '',
                note TEXT DEFAULT '',
                source_file TEXT DEFAULT '',
                import_batch_id INTEGER REFERENCES import_batches(id) ON DELETE CASCADE,
                ledger_status TEXT NOT NULL DEFAULT 'draft',
                created_at TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_bank_date ON bank_transactions(tx_date);
            CREATE INDEX IF NOT EXISTS idx_bank_cat ON bank_transactions(tx_category);
            CREATE INDEX IF NOT EXISTS idx_bank_cust ON bank_transactions(customer_id);

            CREATE TABLE IF NOT EXISTS reconciliations (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                bank_tx_id INTEGER NOT NULL REFERENCES bank_transactions(id) ON DELETE CASCADE,
                invoice_id INTEGER NOT NULL REFERENCES invoices(id) ON DELETE CASCADE,
                matched_amount INTEGER NOT NULL,
                diff_amount INTEGER NOT NULL DEFAULT 0,
                match_method TEXT NOT NULL,
                confidence TEXT NOT NULL DEFAULT 'high',
                note TEXT DEFAULT '',
                created_at TEXT NOT NULL,
                UNIQUE(bank_tx_id, invoice_id)
            );

            CREATE TABLE IF NOT EXISTS manual_payments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                customer_id INTEGER NOT NULL REFERENCES customers(id) ON DELETE CASCADE,
                direction TEXT NOT NULL DEFAULT 'sale',
                pay_date TEXT NOT NULL,
                amount INTEGER NOT NULL,
                payment_type TEXT NOT NULL DEFAULT 'cash',
                note TEXT DEFAULT '',
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS invoice_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                invoice_id INTEGER NOT NULL REFERENCES invoices(id) ON DELETE CASCADE,
                line_no INTEGER NOT NULL DEFAULT 1,
                item_nature TEXT DEFAULT '',
                item_name TEXT NOT NULL,
                unit TEXT DEFAULT '',
                quantity REAL NOT NULL DEFAULT 0,
                unit_price REAL NOT NULL DEFAULT 0,
                tax_rate TEXT DEFAULT '',
                amount INTEGER NOT NULL DEFAULT 0,
                tax_amount INTEGER NOT NULL DEFAULT 0,
                total_amount INTEGER NOT NULL DEFAULT 0
            );

            CREATE INDEX IF NOT EXISTS idx_inv_items_inv ON invoice_items(invoice_id);
            CREATE INDEX IF NOT EXISTS idx_inv_items_name ON invoice_items(item_name);

            CREATE TABLE IF NOT EXISTS app_settings (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS exclusion_rules (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                rule_type TEXT NOT NULL DEFAULT 'sender',
                pattern TEXT NOT NULL,
                normalized_pattern TEXT NOT NULL,
                note TEXT DEFAULT '',
                created_at TEXT NOT NULL,
                UNIQUE(rule_type, normalized_pattern)
            );

            CREATE TABLE IF NOT EXISTS opening_balances (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                customer_id INTEGER NOT NULL REFERENCES customers(id) ON DELETE CASCADE,
                direction TEXT NOT NULL DEFAULT 'sale',
                fiscal_year INTEGER NOT NULL,
                amount INTEGER NOT NULL DEFAULT 0,
                note TEXT DEFAULT '',
                updated_at TEXT NOT NULL,
                UNIQUE(customer_id, direction, fiscal_year)
            );

            CREATE INDEX IF NOT EXISTS idx_opening_bal_lookup
            ON opening_balances(direction, fiscal_year, customer_id);

            CREATE TABLE IF NOT EXISTS action_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                action_type TEXT NOT NULL,
                title TEXT NOT NULL,
                detail TEXT DEFAULT '',
                undo_kind TEXT DEFAULT '',
                undo_payload TEXT DEFAULT '',
                is_undone INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS idx_action_logs_created ON action_logs(id DESC);
            """
        )
        # Seed default bank interest & self-deposit keyword rules if table is empty
        ex_cnt = conn.execute("SELECT COUNT(*) FROM exclusion_rules").fetchone()[0]
        if ex_cnt == 0:
            defaults = [
                ("keyword", "Tra lai tien gui", "TRA LAI TIEN GUI", "Lãi tiền gửi ngân hàng (không xuất HĐ)"),
                ("keyword", "nop tien vao tk", "NOP TIEN VAO TK", "Tự nộp tiền vào tài khoản (không xuất HĐ)"),
            ]
            for rt, pat, npat, note in defaults:
                conn.execute(
                    "INSERT OR IGNORE INTO exclusion_rules (rule_type, pattern, normalized_pattern, note, created_at) VALUES (?, ?, ?, ?, ?)",
                    (rt, pat, npat, note, now_iso()),
                )
        # Safe migration for existing databases
        cust_cols = {r[1] for r in conn.execute("PRAGMA table_info(customers)").fetchall()}
        if "customer_type" not in cust_cols:
            conn.execute("ALTER TABLE customers ADD COLUMN customer_type TEXT DEFAULT 'HKD / Công ty'")
        if "party_role" not in cust_cols:
            conn.execute("ALTER TABLE customers ADD COLUMN party_role TEXT DEFAULT 'customer'")
        if "zalo_name" not in cust_cols:
            conn.execute("ALTER TABLE customers ADD COLUMN zalo_name TEXT DEFAULT ''")

        inv_cols = {r[1] for r in conn.execute("PRAGMA table_info(invoices)").fetchall()}
        if "import_batch_id" not in inv_cols:
            conn.execute("ALTER TABLE invoices ADD COLUMN import_batch_id INTEGER")
        if "direction" not in inv_cols:
            conn.execute("ALTER TABLE invoices ADD COLUMN direction TEXT NOT NULL DEFAULT 'sale'")
        if "note" not in inv_cols:
            conn.execute("ALTER TABLE invoices ADD COLUMN note TEXT DEFAULT ''")
        if "manual_lock" not in inv_cols:
            conn.execute("ALTER TABLE invoices ADD COLUMN manual_lock INTEGER NOT NULL DEFAULT 0")

        # Upgrade invoices UNIQUE constraint from (series, invoice_no) to (direction, series, invoice_no, seller_tax_code)
        inv_ddl = conn.execute("SELECT sql FROM sqlite_master WHERE type='table' AND name='invoices'").fetchone()
        if inv_ddl and "UNIQUE(series, invoice_no)" in (inv_ddl[0] or ""):
            conn.execute("PRAGMA foreign_keys = OFF;")
            conn.executescript(
                """
                CREATE TABLE invoices_new (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    direction TEXT NOT NULL DEFAULT 'sale',
                    series TEXT NOT NULL,
                    invoice_no TEXT NOT NULL,
                    invoice_date TEXT NOT NULL,
                    seller_tax_code TEXT DEFAULT '',
                    seller_name TEXT DEFAULT '',
                    buyer_tax_code TEXT DEFAULT '',
                    buyer_name TEXT DEFAULT '',
                    buyer_address TEXT DEFAULT '',
                    buyer_cccd TEXT DEFAULT '',
                    amount_before_tax INTEGER NOT NULL DEFAULT 0,
                    tax_amount INTEGER NOT NULL DEFAULT 0,
                    discount_amount INTEGER NOT NULL DEFAULT 0,
                    total_amount INTEGER NOT NULL DEFAULT 0,
                    status TEXT DEFAULT '',
                    check_result TEXT DEFAULT '',
                    customer_id INTEGER REFERENCES customers(id) ON DELETE SET NULL,
                    source_file TEXT DEFAULT '',
                    import_batch_id INTEGER REFERENCES import_batches(id) ON DELETE CASCADE,
                    created_at TEXT NOT NULL,
                    UNIQUE(direction, series, invoice_no, seller_tax_code)
                );
                INSERT INTO invoices_new (
                    id, direction, series, invoice_no, invoice_date, seller_tax_code, seller_name,
                    buyer_tax_code, buyer_name, buyer_address, buyer_cccd,
                    amount_before_tax, tax_amount, discount_amount, total_amount,
                    status, check_result, customer_id, source_file, import_batch_id, created_at
                )
                SELECT
                    id, COALESCE(direction, 'sale'), series, invoice_no, invoice_date, seller_tax_code, seller_name,
                    buyer_tax_code, buyer_name, buyer_address, buyer_cccd,
                    amount_before_tax, tax_amount, discount_amount, total_amount,
                    status, check_result, customer_id, source_file, import_batch_id, created_at
                FROM invoices;
                DROP TABLE invoices;
                ALTER TABLE invoices_new RENAME TO invoices;
                """
            )
            conn.execute("PRAGMA foreign_keys = ON;")

        conn.execute("CREATE INDEX IF NOT EXISTS idx_invoices_date ON invoices(invoice_date)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_invoices_cust ON invoices(customer_id)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_invoices_batch ON invoices(import_batch_id)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_invoices_dir ON invoices(direction)")

        batch_cols = {r[1] for r in conn.execute("PRAGMA table_info(import_batches)").fetchall()}
        if "ledger_status" not in batch_cols:
            conn.execute("ALTER TABLE import_batches ADD COLUMN ledger_status TEXT NOT NULL DEFAULT 'posted'")
        if "data_year" not in batch_cols:
            conn.execute("ALTER TABLE import_batches ADD COLUMN data_year TEXT DEFAULT ''")
        if "posted_at" not in batch_cols:
            conn.execute("ALTER TABLE import_batches ADD COLUMN posted_at TEXT DEFAULT ''")

        inv_cols2 = {r[1] for r in conn.execute("PRAGMA table_info(invoices)").fetchall()}
        if "ledger_status" not in inv_cols2:
            conn.execute("ALTER TABLE invoices ADD COLUMN ledger_status TEXT NOT NULL DEFAULT 'posted'")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_invoices_lstatus ON invoices(ledger_status)")

        mp_cols = {r[1] for r in conn.execute("PRAGMA table_info(manual_payments)").fetchall()}
        if "direction" not in mp_cols:
            conn.execute("ALTER TABLE manual_payments ADD COLUMN direction TEXT NOT NULL DEFAULT 'sale'")

        bank_cols = {r[1] for r in conn.execute("PRAGMA table_info(bank_transactions)").fetchall()}
        if "import_batch_id" not in bank_cols:
            conn.execute("ALTER TABLE bank_transactions ADD COLUMN import_batch_id INTEGER")
        if "explicit_invoice_ref" not in bank_cols:
            conn.execute("ALTER TABLE bank_transactions ADD COLUMN explicit_invoice_ref TEXT DEFAULT ''")
        if "ledger_status" not in bank_cols:
            conn.execute("ALTER TABLE bank_transactions ADD COLUMN ledger_status TEXT NOT NULL DEFAULT 'posted'")
        if "ledger_target" not in bank_cols:
            conn.execute("ALTER TABLE bank_transactions ADD COLUMN ledger_target TEXT DEFAULT ''")
        if "manual_lock" not in bank_cols:
            conn.execute("ALTER TABLE bank_transactions ADD COLUMN manual_lock INTEGER NOT NULL DEFAULT 0")
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS rejected_matches (
                bank_tx_id INTEGER NOT NULL,
                invoice_id INTEGER NOT NULL,
                created_at TEXT NOT NULL,
                PRIMARY KEY (bank_tx_id, invoice_id)
            )
            """
        )

        # Cleanup legacy bug where Excel 'Accounting Date' ('27/01/2026') was auto-mapped to bank account column
        # and saved into customer_aliases.bank_account, causing all transactions on the same date to match one customer.
        bad_alias_ids = [
            r[0]
            for r in conn.execute("SELECT id, bank_account FROM customer_aliases WHERE bank_account != ''").fetchall()
            if not is_valid_bank_account(r[1])
        ]
        if bad_alias_ids:
            ph = ",".join("?" for _ in bad_alias_ids)
            conn.execute(f"UPDATE customer_aliases SET bank_account = '' WHERE id IN ({ph})", bad_alias_ids)
            conn.execute(
                f"DELETE FROM customer_aliases WHERE id IN ({ph}) AND COALESCE(alias_name, '') = '' AND COALESCE(keyword, '') = ''",
                bad_alias_ids,
            )

        bad_tx_ids = [
            r[0]
            for r in conn.execute("SELECT id, counterparty_account FROM bank_transactions WHERE counterparty_account != ''").fetchall()
            if not is_valid_bank_account(r[1])
        ]
        if bad_tx_ids:
            for i in range(0, len(bad_tx_ids), 500):
                chunk = bad_tx_ids[i : i + 500]
                ph = ",".join("?" for _ in chunk)
                conn.execute(
                    f"""
                    UPDATE bank_transactions
                    SET counterparty_account = '',
                        customer_id = CASE
                            WHEN NOT EXISTS (SELECT 1 FROM reconciliations r WHERE r.bank_tx_id = bank_transactions.id)
                            THEN NULL
                            ELSE customer_id
                        END
                    WHERE id IN ({ph})
                    """,
                    chunk,
                )

        # Repair any already-cleared unreconciled bank_transactions whose customer_id was wrongly assigned
        # by the legacy date-as-bank-account bug (e.g. PHAN DINH GIAN / MAI THI THOA assigned to TRAN QUANG VU).
        unrec_rows = conn.execute(
            """
            SELECT b.id, b.customer_id, b.extracted_sender, b.raw_counterparty, b.counterparty_account, b.details
            FROM bank_transactions b
            WHERE b.customer_id IS NOT NULL
              AND COALESCE(b.ledger_target, '') = ''
              AND NOT EXISTS (SELECT 1 FROM reconciliations r WHERE r.bank_tx_id = b.id)
            """
        ).fetchall()
        if unrec_rows:
            cust_names: dict[int, list[str]] = {}
            for cid, cname_raw in conn.execute("SELECT id, canonical_name FROM customers").fetchall():
                cname = str(cname_raw or "")
                parts = [cname] + ([p.strip() for p in cname.split(" & ") if p.strip()] if " & " in cname else [])
                cores = [core_business_name(p) for p in parts]
                cust_names[cid] = [c for c in cores if c]
            cust_aliases: dict[int, tuple[set[str], set[str], list[str]]] = {}
            for cid, na_val, acc_val, kw_val in conn.execute(
                "SELECT customer_id, normalized_alias, bank_account, keyword FROM customer_aliases"
            ).fetchall():
                na_set, acc_set, kw_list = cust_aliases.setdefault(cid, (set(), set(), []))
                if na_val:
                    na = na_val
                    na_set.add(na)
                    for pfx in ("VND TGTT ", "VND HKD HKD ", "VND HKD ", "VND "):
                        if na.startswith(pfx):
                            na_set.add(na[len(pfx):].strip())
                if acc_val and is_valid_bank_account(acc_val):
                    acc_set.add(acc_val.strip())
                if kw_val:
                    nk = normalize_text(kw_val)
                    if nk:
                        kw_list.append(nk)

            reset_ids: list[int] = []
            for br_id, cid, br_sender, br_raw_cp, br_acc, br_details in unrec_rows:
                snd_raw = (br_sender or "").strip()
                raw_cp = (br_raw_cp or "").strip()
                if not snd_raw and not raw_cp:
                    continue
                acc = (br_acc or "").strip()
                na_set, acc_set, kw_list = cust_aliases.get(cid, (set(), set(), []))
                if acc and acc in acc_set:
                    continue
                nd_det = normalize_text(br_details or "")
                if nd_det and any(kw in nd_det for kw in kw_list):
                    continue
                matched_own = False
                for cand in (snd_raw, raw_cp):
                    if not cand:
                        continue
                    nc = normalize_text(cand)
                    if nc and nc in na_set:
                        matched_own = True
                        break
                    sc = core_business_name(cand)
                    if not sc:
                        continue
                    sc_cmp = sc.replace(" ", "")
                    for cb in cust_names.get(cid, []):
                        cb_cmp = cb.replace(" ", "")
                        if (
                            sc == cb
                            or (len(sc_cmp) >= 8 and sc_cmp == cb_cmp)
                            or (len(sc) >= 6 and len(cb) >= 6 and (sc in cb or cb in sc))
                            or (len(sc_cmp) >= 10 and len(cb_cmp) >= 10 and (sc_cmp in cb_cmp or cb_cmp in sc_cmp))
                        ):
                            matched_own = True
                            break
                    if matched_own:
                        break
                if not matched_own and nd_det:
                    padded_det = f" {nd_det} "
                    for cb in cust_names.get(cid, []):
                        if len(cb) >= 8 and f" {cb} " in padded_det:
                            matched_own = True
                            break
                if not matched_own:
                    reset_ids.append(br_id)

            if reset_ids:
                for i in range(0, len(reset_ids), 500):
                    chunk = reset_ids[i : i + 500]
                    ph = ",".join("?" for _ in chunk)
                    conn.execute(f"UPDATE bank_transactions SET customer_id = NULL WHERE id IN ({ph})", chunk)
            if reset_ids or bad_tx_ids:
                conn.row_factory = sqlite3.Row
                from reconciler import resolve_bank_customers
                resolve_bank_customers(conn)
        conn.execute("CREATE INDEX IF NOT EXISTS idx_bank_batch ON bank_transactions(import_batch_id)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_bank_lstatus ON bank_transactions(ledger_status)")

        # Backfill legacy rows (where import_batch_id IS NULL) into import_batches grouped by source_file
        legacy_files = conn.execute(
            """
            SELECT DISTINCT source_file FROM (
                SELECT source_file FROM invoices WHERE import_batch_id IS NULL
                UNION
                SELECT source_file FROM bank_transactions WHERE import_batch_id IS NULL
            )
            """
        ).fetchall()
        for lf in legacy_files:
            fname = lf[0] or "Dữ liệu trước đó"
            inv_stat = conn.execute(
                "SELECT COUNT(*), MIN(invoice_date), MAX(invoice_date), MIN(created_at) FROM invoices WHERE import_batch_id IS NULL AND COALESCE(source_file, '') = ?",
                (lf[0] or "",),
            ).fetchone()
            bank_stat = conn.execute(
                "SELECT COUNT(*), MIN(tx_date), MAX(tx_date), MIN(created_at) FROM bank_transactions WHERE import_batch_id IS NULL AND COALESCE(source_file, '') = ?",
                (lf[0] or "",),
            ).fetchone()
            icnt, bcnt = inv_stat[0] or 0, bank_stat[0] or 0
            if icnt == 0 and bcnt == 0:
                continue
            parts = []
            if icnt > 0:
                parts.append(f"HĐ: {inv_stat[1]} → {inv_stat[2]}")
            if bcnt > 0:
                parts.append(f"NH: {bank_stat[1]} → {bank_stat[2]}")
            created = inv_stat[3] or bank_stat[3] or now_iso()
            cur = conn.execute(
                """
                INSERT INTO import_batches (filename, import_mode, invoices_count, bank_count, date_range_info, created_at)
                VALUES (?, 'legacy', ?, ?, ?, ?)
                """,
                (fname, icnt, bcnt, " | ".join(parts), created),
            )
            bid = cur.lastrowid
            conn.execute(
                "UPDATE invoices SET import_batch_id = ? WHERE import_batch_id IS NULL AND COALESCE(source_file, '') = ?",
                (bid, lf[0] or ""),
            )
            conn.execute(
                "UPDATE bank_transactions SET import_batch_id = ? WHERE import_batch_id IS NULL AND COALESCE(source_file, '') = ?",
                (bid, lf[0] or ""),
            )

        # Repair any legacy decomposed Unicode (NFD / CP1258 combining marks) to standard precomposed NFC
        for tbl, pk, cols in (
            ("customers", "id", ("canonical_name", "address", "note")),
            ("customer_aliases", "id", ("alias_name", "bank_name", "keyword", "note")),
            ("invoices", "id", ("seller_name", "buyer_name", "buyer_address", "status", "check_result", "note")),
            ("invoice_items", "id", ("item_name", "unit")),
            ("bank_transactions", "id", ("raw_counterparty", "extracted_sender", "counterparty_bank", "details", "note")),
            ("manual_payments", "id", ("note",)),
            ("exclusion_rules", "id", ("pattern", "note")),
        ):
            sel_cols = ", ".join(cols)
            for row in conn.execute(f"SELECT {pk}, {sel_cols} FROM {tbl}").fetchall():
                rid = row[0]
                updates = {}
                for idx_c, col_name in enumerate(cols, start=1):
                    val = row[idx_c]
                    if isinstance(val, str) and not unicodedata.is_normalized("NFC", val):
                        updates[col_name] = unicodedata.normalize("NFC", val)
                if updates:
                    set_sql = ", ".join(f"{k} = ?" for k in updates)
                    conn.execute(
                        f"UPDATE {tbl} SET {set_sql} WHERE {pk} = ?",
                        (*updates.values(), rid),
                    )

        conn.commit()


def log_action(
    conn,
    action_type: str,
    title: str,
    detail: str = "",
    undo_kind: str = "",
    undo_payload: dict | None = None,
) -> int:
    payload_str = json.dumps(undo_payload, ensure_ascii=False) if undo_payload else ""
    cur = conn.execute(
        """
        INSERT INTO action_logs (action_type, title, detail, undo_kind, undo_payload, is_undone, created_at)
        VALUES (?, ?, ?, ?, ?, 0, ?)
        """,
        (action_type, title, detail, undo_kind, payload_str, now_iso()),
    )
    return int(cur.lastrowid)


def list_action_logs(limit: int = 100) -> list[dict]:
    with get_conn() as conn:
        rows = conn.execute(
            "SELECT id, action_type, title, detail, undo_kind, is_undone, created_at FROM action_logs ORDER BY id DESC LIMIT ?",
            (int(limit),),
        ).fetchall()
    return [dict(r) for r in rows]


def undo_action_log(log_id: int) -> dict:
    ALLOWED_TABLES = {"reconciliations", "manual_payments", "customer_aliases", "bank_transactions", "invoices", "customers"}
    with get_conn() as conn:
        row = conn.execute("SELECT * FROM action_logs WHERE id = ?", (int(log_id),)).fetchone()
        if not row:
            raise ValueError("Không tìm thấy thao tác cần hoàn tác.")
        if row["is_undone"]:
            raise ValueError("Thao tác này đã được hoàn tác trước đó.")
        ukind = (row["undo_kind"] or "").strip()
        payload = json.loads(row["undo_payload"]) if row["undo_payload"] else {}

        if ukind == "delete_row":
            tbl = payload.get("table", "")
            rid = int(payload.get("id") or 0)
            if tbl not in ALLOWED_TABLES or rid <= 0:
                raise ValueError("Dữ liệu hoàn tác không hợp lệ.")
            conn.execute(f"DELETE FROM {tbl} WHERE id = ?", (rid,))
        elif ukind == "delete_rows":
            tbl = payload.get("table", "")
            rids = [int(x) for x in (payload.get("ids") or []) if int(x) > 0]
            if tbl not in ALLOWED_TABLES or not rids:
                raise ValueError("Dữ liệu hoàn tác không hợp lệ.")
            ph = ",".join("?" for _ in rids)
            conn.execute(f"DELETE FROM {tbl} WHERE id IN ({ph})", rids)
        elif ukind == "delete_reconciliations_by_pair":
            b_id = int(payload.get("bank_tx_id") or 0)
            inv_ids = [int(x) for x in (payload.get("invoice_ids") or [])]
            if b_id > 0 and inv_ids:
                ph = ",".join("?" for _ in inv_ids)
                conn.execute(f"DELETE FROM reconciliations WHERE bank_tx_id = ? AND invoice_id IN ({ph})", [b_id, *inv_ids])
        elif ukind == "restore_row":
            tbl = payload.get("table", "")
            data = payload.get("data") or {}
            if tbl not in ALLOWED_TABLES or not isinstance(data, dict) or not data:
                raise ValueError("Dữ liệu khôi phục không hợp lệ.")
            cols = [k for k in data.keys() if re.match(r"^[a-zA-Z_][a-zA-Z0-9_]*$", k)]
            vals = [data[k] for k in cols]
            ph = ",".join("?" for _ in cols)
            conn.execute(f"INSERT OR REPLACE INTO {tbl} ({','.join(cols)}) VALUES ({ph})", vals)
        elif ukind == "restore_rows":
            tbl = payload.get("table", "")
            rows_data = payload.get("rows") or []
            if tbl not in ALLOWED_TABLES or not isinstance(rows_data, list) or not rows_data:
                raise ValueError("Dữ liệu khôi phục không hợp lệ.")
            for data in rows_data:
                if not isinstance(data, dict) or not data:
                    continue
                cols = [k for k in data.keys() if re.match(r"^[a-zA-Z_][a-zA-Z0-9_]*$", k)]
                vals = [data[k] for k in cols]
                ph = ",".join("?" for _ in cols)
                conn.execute(f"INSERT OR REPLACE INTO {tbl} ({','.join(cols)}) VALUES ({ph})", vals)
        elif ukind == "update_fields":
            tbl = payload.get("table", "")
            rid = int(payload.get("id") or 0)
            fields = payload.get("fields") or {}
            if tbl not in ALLOWED_TABLES or rid <= 0 or not fields:
                raise ValueError("Dữ liệu hoàn tác không hợp lệ.")
            cols = [k for k in fields.keys() if re.match(r"^[a-zA-Z_][a-zA-Z0-9_]*$", k)]
            set_sql = ", ".join(f"{c} = ?" for c in cols)
            conn.execute(f"UPDATE {tbl} SET {set_sql} WHERE id = ?", [fields[c] for c in cols] + [rid])
        elif ukind == "db_backup":
            fname = payload.get("filename", "")
            if not fname:
                raise ValueError("Không có bản sao lưu đính kèm để quay lại.")
            res = restore_db_backup(fname)
            return {"ok": True, "mode": "db_backup", "message": f"Đã quay lại trạng thái trước thao tác: {row['title']}", "restore": res}
        else:
            raise ValueError("Thao tác này không hỗ trợ hoàn tác tự động.")

        conn.execute("UPDATE action_logs SET is_undone = 1 WHERE id = ?", (int(log_id),))
    return {"ok": True, "mode": ukind, "message": f"Đã hoàn tác: {row['title']}"}


@contextmanager
def get_conn():
    conn = sqlite3.connect(DB_PATH, timeout=30.0)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA busy_timeout = 30000;")
    conn.execute("PRAGMA foreign_keys = ON;")
    conn.execute("PRAGMA synchronous = NORMAL;")
    conn.execute("PRAGMA cache_size = -65536;")
    conn.execute("PRAGMA temp_store = MEMORY;")
    conn.execute("PRAGMA mmap_size = 134217728;")
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def get_company_identity(conn: sqlite3.Connection) -> tuple[str, str]:
    """Return (tax_code, company_name) for our own business, inferring from existing sales invoices if unset."""
    row_tax = conn.execute("SELECT value FROM app_settings WHERE key = 'company_tax_code'").fetchone()
    row_name = conn.execute("SELECT value FROM app_settings WHERE key = 'company_name'").fetchone()
    tax = (row_tax["value"] if row_tax else "").strip()
    name = (row_name["value"] if row_name else "").strip()
    if not tax:
        inf = conn.execute(
            "SELECT seller_tax_code, seller_name FROM invoices WHERE direction = 'sale' AND seller_tax_code != '' LIMIT 1"
        ).fetchone()
        if inf:
            tax = (inf["seller_tax_code"] or "").strip()
            name = name or (inf["seller_name"] or "").strip()
    return tax, name


def set_company_identity(tax_code: str, company_name: str = ""):
    with get_conn() as conn:
        conn.execute(
            "INSERT INTO app_settings (key, value) VALUES ('company_tax_code', ?) ON CONFLICT(key) DO UPDATE SET value = excluded.value",
            ((tax_code or "").strip(),),
        )
        if company_name:
            conn.execute(
                "INSERT INTO app_settings (key, value) VALUES ('company_name', ?) ON CONFLICT(key) DO UPDATE SET value = excluded.value",
                (company_name.strip(),),
            )


def find_or_create_customer(
    conn: sqlite3.Connection,
    canonical_name: str,
    tax_code: str = "",
    address: str = "",
    note: str = "",
    customer_type: str = "",
    party_role: str = "customer",
) -> int:
    canonical_name = normalize_nfc(canonical_name)
    tax_code = normalize_nfc(tax_code)
    address = normalize_nfc(address)
    note = normalize_nfc(note)
    norm = normalize_text(canonical_name)

    def _merge_role(existing_id: int):
        if not party_role:
            return
        cur_role = conn.execute("SELECT COALESCE(party_role, 'customer') FROM customers WHERE id = ?", (existing_id,)).fetchone()[0]
        if cur_role != party_role and cur_role != "both":
            new_role = "both" if {cur_role, party_role} == {"customer", "supplier"} else party_role
            conn.execute("UPDATE customers SET party_role = ? WHERE id = ?", (new_role, existing_id))

    if tax_code:
        row = conn.execute(
            "SELECT id FROM customers WHERE tax_code = ?", (tax_code,)
        ).fetchone()
        if row:
            if customer_type:
                conn.execute("UPDATE customers SET customer_type = ? WHERE id = ?", (customer_type, row["id"]))
            _merge_role(row["id"])
            return row["id"]

    if norm:
        row = conn.execute(
            "SELECT id FROM customers WHERE normalized_name = ?", (norm,)
        ).fetchone()
        if row:
            if tax_code:
                conn.execute(
                    "UPDATE customers SET tax_code = ? WHERE id = ? AND tax_code = ''",
                    (tax_code, row["id"]),
                )
            if customer_type:
                conn.execute("UPDATE customers SET customer_type = ? WHERE id = ?", (customer_type, row["id"]))
            _merge_role(row["id"])
            return row["id"]

    # Also match if an existing customer uses '&' combining multiple company names
    if norm:
        combo_rows = conn.execute(
            "SELECT id, canonical_name FROM customers WHERE canonical_name LIKE '%&%'"
        ).fetchall()
        for cr in combo_rows:
            parts = [normalize_text(p) for p in cr["canonical_name"].split("&")]
            if norm in parts:
                _merge_role(cr["id"])
                return cr["id"]

    if customer_type:
        ctype = customer_type
    elif party_role == "supplier":
        ctype = "Nhà cung cấp"
    else:
        ctype = "Cá nhân" if not any(k in norm for k in ("CONG TY", "CTY", "HO KINH DOANH", "HKD", "TNHH")) else "HKD / Công ty"
    cur = conn.execute(
        """
        INSERT INTO customers (canonical_name, normalized_name, customer_type, party_role, tax_code, address, note, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (canonical_name, norm, ctype, party_role or "customer", tax_code, address or "", note or "", now_iso()),
    )
    return cur.lastrowid


def add_or_update_alias(
    conn: sqlite3.Connection,
    customer_id: int,
    alias_name: str = "",
    bank_account: str = "",
    bank_name: str = "",
    keyword: str = "",
    note: str = "",
) -> int:
    alias_name = normalize_nfc(alias_name)
    norm_alias = normalize_text(alias_name)
    bank_account = normalize_nfc(bank_account)
    if bank_account and not is_valid_bank_account(bank_account):
        bank_account = ""
    bank_name = normalize_nfc(bank_name)
    keyword = normalize_nfc(keyword)
    note = normalize_nfc(note)

    if bank_account:
        existing = conn.execute(
            "SELECT id FROM customer_aliases WHERE bank_account = ? AND customer_id = ?",
            (bank_account, customer_id),
        ).fetchone()
        if existing:
            conn.execute(
                """
                UPDATE customer_aliases
                SET alias_name = CASE WHEN ? != '' THEN ? ELSE alias_name END,
                    normalized_alias = CASE WHEN ? != '' THEN ? ELSE normalized_alias END,
                    bank_name = CASE WHEN ? != '' THEN ? ELSE bank_name END,
                    keyword = CASE WHEN ? != '' THEN ? ELSE keyword END,
                    note = CASE WHEN ? != '' THEN ? ELSE note END
                WHERE id = ?
                """,
                (
                    alias_name, alias_name,
                    norm_alias, norm_alias,
                    bank_name, bank_name,
                    keyword, keyword,
                    note, note,
                    existing["id"],
                ),
            )
            return existing["id"]

    if norm_alias:
        existing = conn.execute(
            "SELECT id FROM customer_aliases WHERE normalized_alias = ? AND customer_id = ?",
            (norm_alias, customer_id),
        ).fetchone()
        if existing:
            conn.execute(
                """
                UPDATE customer_aliases
                SET bank_account = CASE WHEN ? != '' THEN ? ELSE bank_account END,
                    bank_name = CASE WHEN ? != '' THEN ? ELSE bank_name END,
                    keyword = CASE WHEN ? != '' THEN ? ELSE keyword END,
                    note = CASE WHEN ? != '' THEN ? ELSE note END
                WHERE id = ?
                """,
                (bank_account, bank_account, bank_name, bank_name, keyword, keyword, note, note, existing["id"]),
            )
            return existing["id"]

    cur = conn.execute(
        """
        INSERT INTO customer_aliases (
            customer_id, alias_name, normalized_alias, bank_account, bank_name, keyword, note, created_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (customer_id, alias_name, norm_alias, bank_account, bank_name or "", keyword, note or "", now_iso()),
    )
    return cur.lastrowid


def list_available_years(conn: sqlite3.Connection) -> list[str]:
    years = {"2025", "2026"}
    for sql in (
        "SELECT DISTINCT substr(invoice_date, 1, 4) AS y FROM invoices WHERE length(invoice_date) >= 4",
        "SELECT DISTINCT substr(tx_date, 1, 4) AS y FROM bank_transactions WHERE length(tx_date) >= 4",
        "SELECT DISTINCT substr(pay_date, 1, 4) AS y FROM manual_payments WHERE length(pay_date) >= 4",
    ):
        for r in conn.execute(sql).fetchall():
            y = (r[0] or "").strip()
            if len(y) == 4 and y.isdigit():
                years.add(y)
    return sorted(years, reverse=True)


def list_import_batches(year: str = "") -> list[dict]:
    with get_conn() as conn:
        rows = conn.execute(
            """
            SELECT b.*,
                   (SELECT COUNT(*) FROM invoices i WHERE i.import_batch_id = b.id) AS current_invoices,
                   (SELECT COUNT(*) FROM bank_transactions t WHERE t.import_batch_id = b.id) AS current_bank,
                   (SELECT COUNT(DISTINCT r.id) FROM reconciliations r
                    LEFT JOIN invoices i ON i.id = r.invoice_id
                    LEFT JOIN bank_transactions t ON t.id = r.bank_tx_id
                    WHERE i.import_batch_id = b.id OR t.import_batch_id = b.id) AS matched_count
            FROM import_batches b
            ORDER BY CASE WHEN COALESCE(b.ledger_status, 'posted') = 'draft' THEN 0 ELSE 1 END, b.id DESC
            """
        ).fetchall()
    out = [dict(r) for r in rows]
    y = (year or "").strip()
    if y and y.isdigit():
        filtered = []
        for b in out:
            dy = (b.get("data_year") or "")
            dr = (b.get("date_range_info") or "")
            if y in dy or y in dr or not dy:
                filtered.append(b)
        return filtered
    return out


def set_batches_ledger_status(batch_ids: list[int], status: str = "posted") -> dict[str, int]:
    """Post ('posted') or unpost ('draft') selected import batches and their invoices/bank transactions."""
    if status not in ("draft", "posted"):
        raise ValueError("Trạng thái không hợp lệ.")
    if not batch_ids:
        return {"batches_updated": 0, "invoices_updated": 0, "bank_updated": 0}
    placeholders = ",".join("?" for _ in batch_ids)
    ts = now_iso() if status == "posted" else ""
    with get_conn() as conn:
        c_b = conn.execute(
            f"UPDATE import_batches SET ledger_status = ?, posted_at = ? WHERE id IN ({placeholders})",
            [status, ts, *batch_ids],
        ).rowcount
        c_i = conn.execute(
            f"UPDATE invoices SET ledger_status = ? WHERE import_batch_id IN ({placeholders})",
            [status, *batch_ids],
        ).rowcount
        c_t = conn.execute(
            f"UPDATE bank_transactions SET ledger_status = ? WHERE import_batch_id IN ({placeholders})",
            [status, *batch_ids],
        ).rowcount
    return {"batches_updated": c_b, "invoices_updated": c_i, "bank_updated": c_t}


def delete_import_batches(batch_ids: list[int], cleanup_orphan_customers: bool = True) -> dict[str, int]:
    if not batch_ids:
        return {"batches_deleted": 0, "invoices_deleted": 0, "bank_deleted": 0}
    create_db_backup("pre_delete", force=True)
    placeholders = ",".join("?" for _ in batch_ids)
    with get_conn() as conn:
        inv_cnt = conn.execute(
            f"SELECT COUNT(*) FROM invoices WHERE import_batch_id IN ({placeholders})", batch_ids
        ).fetchone()[0]
        bank_cnt = conn.execute(
            f"SELECT COUNT(*) FROM bank_transactions WHERE import_batch_id IN ({placeholders})", batch_ids
        ).fetchone()[0]

        conn.execute(f"DELETE FROM invoices WHERE import_batch_id IN ({placeholders})", batch_ids)
        conn.execute(f"DELETE FROM bank_transactions WHERE import_batch_id IN ({placeholders})", batch_ids)
        cur = conn.execute(f"DELETE FROM import_batches WHERE id IN ({placeholders})", batch_ids)

        if cleanup_orphan_customers:
            # Remove auto-created customers that have no invoices, no bank txs, no aliases, and no manual payments
            conn.execute(
                """
                DELETE FROM customers
                WHERE id NOT IN (SELECT DISTINCT customer_id FROM invoices WHERE customer_id IS NOT NULL)
                  AND id NOT IN (SELECT DISTINCT customer_id FROM bank_transactions WHERE customer_id IS NOT NULL)
                  AND id NOT IN (SELECT DISTINCT customer_id FROM customer_aliases)
                  AND id NOT IN (SELECT DISTINCT customer_id FROM manual_payments)
                """
            )

        return {
            "batches_deleted": cur.rowcount,
            "invoices_deleted": inv_cnt,
            "bank_deleted": bank_cnt,
        }


def list_exclusion_rules() -> list[dict]:
    with get_conn() as conn:
        rows = conn.execute("SELECT * FROM exclusion_rules ORDER BY id DESC").fetchall()
    return [dict(r) for r in rows]


def apply_exclusion_rules(conn: sqlite3.Connection) -> int:
    """Mark unmatched sale_inflow bank transactions matching exclusion_rules as 'ignored'."""
    rules = conn.execute("SELECT * FROM exclusion_rules").fetchall()
    if not rules:
        return 0

    txs = conn.execute(
        """
        SELECT b.id, b.extracted_sender, b.raw_counterparty, b.counterparty_account,
               b.details, b.explicit_invoice_ref
        FROM bank_transactions b
        LEFT JOIN (SELECT bank_tx_id, SUM(matched_amount) AS used FROM reconciliations GROUP BY bank_tx_id) r
          ON r.bank_tx_id = b.id
        WHERE b.tx_category = 'sale_inflow'
          AND b.credit_amount > 0
          AND COALESCE(r.used, 0) = 0
        """
    ).fetchall()

    excluded = 0
    for tx in txs:
        # Never auto-exclude if the row already has an explicit invoice number in the HÓA ĐƠN column
        if (tx["explicit_invoice_ref"] or "").strip():
            continue
        nsender = normalize_text(tx["extracted_sender"] or "")
        nraw = normalize_text(tx["raw_counterparty"] or "")
        ndetails = normalize_text(tx["details"] or "")
        acc = (tx["counterparty_account"] or "").strip()

        matched_rule = None
        for r in rules:
            rt = r["rule_type"]
            npat = r["normalized_pattern"]
            pat = (r["pattern"] or "").strip()
            if not npat and not pat:
                continue
            if rt == "sender" and (nsender == npat or nraw == npat):
                matched_rule = r
                break
            elif rt == "account" and acc and acc == pat:
                matched_rule = r
                break
            elif rt == "keyword" and npat and (npat in ndetails or npat in nsender or npat in nraw):
                matched_rule = r
                break

        if matched_rule:
            reason = matched_rule["note"] or f"Loại trừ tự động: {matched_rule['pattern']}"
            conn.execute(
                "UPDATE bank_transactions SET tx_category = 'ignored', note = CASE WHEN note = '' THEN ? ELSE note END WHERE id = ?",
                (reason, tx["id"]),
            )
            excluded += 1
    return excluded


def add_exclusion_rule(rule_type: str, pattern: str, note: str = "") -> dict:
    pattern = (pattern or "").strip()
    if not pattern:
        raise ValueError("Nội dung quy tắc không được trống.")
    npat = normalize_text(pattern) if rule_type != "account" else pattern
    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO exclusion_rules (rule_type, pattern, normalized_pattern, note, created_at)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(rule_type, normalized_pattern) DO UPDATE SET
              note = CASE WHEN excluded.note != '' THEN excluded.note ELSE exclusion_rules.note END
            """,
            (rule_type, pattern, npat, note or "Tự nộp tiền / Nội bộ — Không xuất HĐ", now_iso()),
        )
        applied = apply_exclusion_rules(conn)
    return {"applied_count": applied}


def load_tracked_customer_whitelist() -> set[str]:
    """Load normalized canonical names & aliases from DANH SÁCH KHÁCH HÀNG-GỘP TÊN.xlsx (Sheet CÔNG TY)."""
    wl: set[str] = {
        normalize_text("NGƯỜI MUA KHÔNG CUNG CẤP THÔNG TIN"),
        normalize_text("BÁN CHO NGƯỜI TIÊU DÙNG"),
    }
    target = os.path.join(BASE_DIR, "DANH SÁCH KHÁCH HÀNG-GỘP TÊN.xlsx")
    if not os.path.isfile(target):
        return wl
    try:
        import openpyxl
        wb = openpyxl.load_workbook(target, data_only=True, read_only=True)
        if "CÔNG TY" in wb.sheetnames:
            ws = wb["CÔNG TY"]
            for r in ws.iter_rows(min_row=1, values_only=True):
                if len(r) >= 2 and r[1]:
                    cname = str(r[1]).strip()
                    if cname and cname != "Tên HKD / Công ty chuẩn" and "DANH SÁCH" not in cname.upper() and "CHI TIẾT" not in cname.upper():
                        wl.add(normalize_text(cname))
                        cb = core_business_name(cname)
                        if cb:
                            wl.add(cb)
                if len(r) >= 3 and r[2]:
                    al = str(r[2]).strip()
                    if al and al != "Tên Cá nhân / Tài khoản chuyển khoản thực tế":
                        wl.add(normalize_text(al))
        wb.close()
    except Exception:
        pass
    return {x for x in wl if x}


def consolidate_retail_customers(cutoff_date: str = "2026-07-05") -> dict:
    """
    Consolidate retail individual customers ('Cá nhân') NOT in the tracked whitelist into two buckets:
      - date < cutoff_date  (<= 04/07/2026) -> 'NGƯỜI MUA KHÔNG CUNG CẤP THÔNG TIN'
      - date >= cutoff_date (> 04/07/2026)  -> 'BÁN CHO NGƯỜI TIÊU DÙNG'
    Also re-balances any existing rows between the two retail buckets if the cutoff date changed.
    Keeps all Công ty, Hộ kinh doanh, Nhà cung cấp, customers with tax_code, and whitelisted individuals intact.
    Creates a DB backup and logs an undoable action first.
    """
    bpath = create_db_backup("pre_consolidate_retail", force=True)
    whitelist = load_tracked_customer_whitelist()

    with get_conn() as conn:
        pre_id = find_or_create_customer(
            conn,
            canonical_name="NGƯỜI MUA KHÔNG CUNG CẤP THÔNG TIN",
            customer_type="Khách lẻ",
            party_role="customer",
        )
        post_id = find_or_create_customer(
            conn,
            canonical_name="BÁN CHO NGƯỜI TIÊU DÙNG",
            customer_type="Khách lẻ",
            party_role="customer",
        )
        protected_ids = {pre_id, post_id}

        # Re-balance any rows already in the 2 retail buckets according to cutoff_date
        rebal_inv = (
            conn.execute(
                "UPDATE invoices SET customer_id = ? WHERE customer_id = ? AND COALESCE(direction, 'sale') = 'sale' AND COALESCE(invoice_date, '') < ?",
                (pre_id, post_id, cutoff_date),
            ).rowcount
            + conn.execute(
                "UPDATE invoices SET customer_id = ? WHERE customer_id = ? AND COALESCE(direction, 'sale') = 'sale' AND COALESCE(invoice_date, '') >= ?",
                (post_id, pre_id, cutoff_date),
            ).rowcount
        )
        rebal_bank = (
            conn.execute(
                "UPDATE bank_transactions SET customer_id = ? WHERE customer_id = ? AND COALESCE(tx_date, '') < ?",
                (pre_id, post_id, cutoff_date),
            ).rowcount
            + conn.execute(
                "UPDATE bank_transactions SET customer_id = ? WHERE customer_id = ? AND COALESCE(tx_date, '') >= ?",
                (post_id, pre_id, cutoff_date),
            ).rowcount
        )
        rebal_man = (
            conn.execute(
                "UPDATE manual_payments SET customer_id = ? WHERE customer_id = ? AND COALESCE(pay_date, '') < ?",
                (pre_id, post_id, cutoff_date),
            ).rowcount
            + conn.execute(
                "UPDATE manual_payments SET customer_id = ? WHERE customer_id = ? AND COALESCE(pay_date, '') >= ?",
                (post_id, pre_id, cutoff_date),
            ).rowcount
        )

        # Never touch any party that has purchase invoices or opening_balances
        for r in conn.execute("SELECT DISTINCT customer_id FROM invoices WHERE COALESCE(direction, 'sale') = 'purchase' AND customer_id IS NOT NULL").fetchall():
            protected_ids.add(r[0])
        for r in conn.execute("SELECT DISTINCT customer_id FROM opening_balances WHERE customer_id IS NOT NULL").fetchall():
            protected_ids.add(r[0])

        customers = conn.execute(
            "SELECT id, canonical_name, normalized_name, tax_code, COALESCE(party_role, 'customer') AS party_role FROM customers"
        ).fetchall()

        retail_cids: list[tuple[int, str]] = []
        for c in customers:
            cid = c["id"]
            if cid in protected_ids:
                continue
            if c["party_role"] in ("supplier", "both"):
                continue
            if (c["tax_code"] or "").strip():
                continue
            cname = (c["canonical_name"] or "").strip()
            pkind = classify_party_kind(cname, c["tax_code"], direction="sale")
            if pkind in ("Công ty", "Hộ kinh doanh", "Nhà cung cấp"):
                continue
            nk = normalize_text(cname)
            cb = core_business_name(cname)
            if nk in whitelist or (cb and cb in whitelist):
                continue
            retail_cids.append((cid, cname))

        inv_moved = rebal_inv
        bank_moved = rebal_bank
        man_moved = rebal_man
        alias_moved = 0
        cust_removed = 0

        for cid, cname in retail_cids:
            # 1) Move sales invoices by invoice_date
            c1 = conn.execute(
                "UPDATE invoices SET customer_id = ? WHERE customer_id = ? AND COALESCE(direction, 'sale') = 'sale' AND COALESCE(invoice_date, '') < ?",
                (pre_id, cid, cutoff_date),
            )
            c2 = conn.execute(
                "UPDATE invoices SET customer_id = ? WHERE customer_id = ? AND COALESCE(direction, 'sale') = 'sale' AND COALESCE(invoice_date, '') >= ?",
                (post_id, cid, cutoff_date),
            )
            inv_moved += c1.rowcount + c2.rowcount

            # 2) Move bank transactions by tx_date
            b1 = conn.execute(
                "UPDATE bank_transactions SET customer_id = ? WHERE customer_id = ? AND COALESCE(tx_date, '') < ?",
                (pre_id, cid, cutoff_date),
            )
            b2 = conn.execute(
                "UPDATE bank_transactions SET customer_id = ? WHERE customer_id = ? AND COALESCE(tx_date, '') >= ?",
                (post_id, cid, cutoff_date),
            )
            bank_moved += b1.rowcount + b2.rowcount

            # 3) Move manual payments by pay_date
            m1 = conn.execute(
                "UPDATE manual_payments SET customer_id = ? WHERE customer_id = ? AND COALESCE(pay_date, '') < ?",
                (pre_id, cid, cutoff_date),
            )
            m2 = conn.execute(
                "UPDATE manual_payments SET customer_id = ? WHERE customer_id = ? AND COALESCE(pay_date, '') >= ?",
                (post_id, cid, cutoff_date),
            )
            man_moved += m1.rowcount + m2.rowcount

            # 4) Move aliases to BÁN CHO NGƯỜI TIÊU DÙNG with clear note (matching user's screenshot)
            old_aliases = conn.execute(
                "SELECT id, alias_name, bank_account, bank_name, keyword, note FROM customer_aliases WHERE customer_id = ?",
                (cid,),
            ).fetchall()
            for al in old_aliases:
                al_name = (al["alias_name"] or cname).strip()
                al_note = (al["note"] or "").strip() or f"BÁN CHO NGƯỜI TIÊU DÙNG-{al_name}"
                add_or_update_alias(
                    conn,
                    customer_id=post_id,
                    alias_name=al_name,
                    bank_account=al["bank_account"] or "",
                    bank_name=al["bank_name"] or "",
                    keyword=al["keyword"] or "",
                    note=al_note,
                )
                alias_moved += 1
            conn.execute("DELETE FROM customer_aliases WHERE customer_id = ?", (cid,))

            # 5) Delete now-empty individual customer row
            conn.execute("DELETE FROM customers WHERE id = ?", (cid,))
            cust_removed += 1

        if bpath and cust_removed > 0:
            log_action(
                conn,
                "consolidate_retail",
                f"Gộp {cust_removed} KH cá nhân lẻ (mốc {cutoff_date})",
                f"Chuyển {inv_moved} HĐ, {bank_moved} GD NH, {man_moved} phiếu thu về Người mua không cung cấp TT / Bán cho người tiêu dùng",
                "db_backup",
                {"filename": os.path.basename(bpath)},
            )

    return {
        "customers_consolidated": cust_removed,
        "invoices_moved": inv_moved,
        "bank_tx_moved": bank_moved,
        "manual_payments_moved": man_moved,
        "aliases_moved": alias_moved,
        "cutoff_date": cutoff_date,
    }
