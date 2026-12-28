import io
import re
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from db import (
    VALID_INV_I_STATUS_SQL,
    get_conn,
    normalize_nfc,
    normalize_text,
    now_iso,
)

NON_STOCK_KEYWORDS = (
    "PHAN MEM",
    "CHU KY SO",
    "GOI BAC",
    "TUYEN DUNG",
    "PHI VAN CHUYEN",
    "CUOC VAN CHUYEN",
    "CUOC XE",
    "DICH VU VAN TAI",
    "PHI DICH VU",
    "HOA DON DIEN TU",
    "THUE KHO",
    "TIEN DIEN",
    "TIEN NUOC",
    "INTERNET",
    "VIEN THONG",
    "QUANG CAO",
    "MARKETING",
)


def init_inventory_schema(conn) -> None:
    """Create isolated inventory tables (inv_*) so this module can be extracted standalone later."""
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS inv_products (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sku TEXT DEFAULT '',
            canonical_name TEXT NOT NULL,
            normalized_name TEXT NOT NULL,
            base_unit TEXT DEFAULT '',
            category TEXT DEFAULT 'Hàng hóa',
            track_stock INTEGER NOT NULL DEFAULT 1,
            min_stock REAL NOT NULL DEFAULT 0,
            sale_price REAL NOT NULL DEFAULT 0,
            note TEXT DEFAULT '',
            created_at TEXT NOT NULL
        );

        CREATE INDEX IF NOT EXISTS idx_inv_prod_norm ON inv_products(normalized_name);

        CREATE TABLE IF NOT EXISTS inv_product_aliases (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            product_id INTEGER NOT NULL REFERENCES inv_products(id) ON DELETE CASCADE,
            raw_item_name TEXT NOT NULL,
            normalized_raw TEXT NOT NULL UNIQUE,
            raw_unit TEXT DEFAULT '',
            conversion_factor REAL NOT NULL DEFAULT 1.0,
            note TEXT DEFAULT '',
            created_at TEXT NOT NULL
        );

        CREATE INDEX IF NOT EXISTS idx_inv_alias_prod ON inv_product_aliases(product_id);
        CREATE INDEX IF NOT EXISTS idx_inv_alias_norm ON inv_product_aliases(normalized_raw);

        CREATE TABLE IF NOT EXISTS inv_opening_stock (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            product_id INTEGER NOT NULL REFERENCES inv_products(id) ON DELETE CASCADE,
            fiscal_year TEXT NOT NULL,
            opening_qty REAL NOT NULL DEFAULT 0,
            opening_value INTEGER NOT NULL DEFAULT 0,
            opening_date TEXT DEFAULT '',
            note TEXT DEFAULT '',
            updated_at TEXT NOT NULL,
            UNIQUE(product_id, fiscal_year)
        );

        CREATE TABLE IF NOT EXISTS inv_adjustments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            product_id INTEGER NOT NULL REFERENCES inv_products(id) ON DELETE CASCADE,
            adj_date TEXT NOT NULL,
            adj_type TEXT NOT NULL DEFAULT 'audit',
            qty_delta REAL NOT NULL DEFAULT 0,
            unit_cost REAL NOT NULL DEFAULT 0,
            total_value INTEGER NOT NULL DEFAULT 0,
            note TEXT DEFAULT '',
            created_at TEXT NOT NULL
        );

        CREATE INDEX IF NOT EXISTS idx_inv_adj_prod_date ON inv_adjustments(product_id, adj_date);

        CREATE TABLE IF NOT EXISTS inv_lot_overrides (
            invoice_item_id INTEGER PRIMARY KEY,
            product_id INTEGER NOT NULL,
            target_lot_key INTEGER NOT NULL,
            note TEXT DEFAULT '',
            updated_at TEXT NOT NULL
        );
        """
    )
    cols = {r[1] for r in conn.execute("PRAGMA table_info(inv_products)").fetchall()}
    if "sale_price" not in cols:
        conn.execute("ALTER TABLE inv_products ADD COLUMN sale_price REAL NOT NULL DEFAULT 0")
    if "sub_group" not in cols:
        conn.execute("ALTER TABLE inv_products ADD COLUMN sub_group TEXT DEFAULT ''")
    if "packing" not in cols:
        conn.execute("ALTER TABLE inv_products ADD COLUMN packing TEXT DEFAULT ''")
    if "cost_min" not in cols:
        conn.execute("ALTER TABLE inv_products ADD COLUMN cost_min INTEGER NOT NULL DEFAULT 0")
    if "cost_max" not in cols:
        conn.execute("ALTER TABLE inv_products ADD COLUMN cost_max INTEGER NOT NULL DEFAULT 0")
    if "company_price" not in cols:
        conn.execute("ALTER TABLE inv_products ADD COLUMN company_price REAL NOT NULL DEFAULT 0")
    if "retail_price" not in cols:
        conn.execute("ALTER TABLE inv_products ADD COLUMN retail_price REAL NOT NULL DEFAULT 0")
    if "price_tag" not in cols:
        conn.execute("ALTER TABLE inv_products ADD COLUMN price_tag TEXT DEFAULT ''")


MAIN_CATEGORIES = [
    "Thịt Heo Đông Lạnh",
    "Thịt Gà Đông Lạnh",
    "Thịt Bò - Trâu Đông Lạnh",
    "Cá Nội Địa",
    "Cá Nhập Khẩu",
    "Thực Phẩm Khác",
    "Dịch vụ / Chi phí",
]

_PACKING_RE = re.compile(
    r"(\d+(?:[.,-]\d+)?\s*(?:kg|gr|g)\s*/\s*(?:thùng|thung|th|t|bao|khay|gói|goi)|\d+(?:-\d+)?\s*/\s*(?:TH|T)\b|\b\d+(?:[.,]\d+)?\s*(?:kg|gr|g)\b|\bMC\b)",
    re.IGNORECASE,
)


def _extract_packing(name: str) -> str:
    m = _PACKING_RE.search(name or "")
    if not m:
        return ""
    s = re.sub(r"\s+", "", m.group(1)).upper()
    s = s.replace("THÙNG", "TH").replace("THUNG", "TH").replace("KG/T", "KG/TH")
    return s


def _classify_frozen_product(name: str) -> tuple[str, str, str]:
    """Auto-classify a frozen food product into (category, sub_group, packing) matching AMQ 3-tier taxonomy."""
    raw = normalize_nfc(name).strip()
    norm = normalize_text(raw)
    pack = _extract_packing(raw)
    if _is_likely_service_item(raw):
        return "Dịch vụ / Chi phí", "Dịch vụ / Chi phí", pack

    # 1. Thịt Bò - Trâu Đông Lạnh
    if any(k in norm for k in ("TRAU", "BUFFALO", "ALANA", "ALLANA", "BLACK GOLD", "ALHILAL", "AIF")) or (
        any(k in norm for k in ("BO ", " BO", "BEEF", "LOI CO BO", "LOI NAC VAI BO", "MA BO", "BAP BO", "NAM BO", "GAU BO", "SUON BO", "THIT BO", "XUONG ONG BO"))
        and "BO VIEN" not in norm
        and "CA BO" not in norm
        and "BO XOI" not in norm
    ):
        if "BO VIEN" in norm:
            return "Thực Phẩm Khác", "Bò Viên", pack
        if any(k in norm for k in ("NAM BUNG", "FLANK", "MA 19", "TRAU 19", "1019")):
            return "Thịt Bò - Trâu Đông Lạnh", "Trâu 19 Nạm Bụng", pack
        if any(k in norm for k in ("THIT MA", "MA TRAU", "TRAU 21", "TRAU 34")):
            return "Thịt Bò - Trâu Đông Lạnh", "Trâu 21 Thịt Má", pack
        if any(k in norm for k in ("NAC VAI", "TRAU 65", "CHUCK")):
            return "Thịt Bò - Trâu Đông Lạnh", "Trâu 65 Nạc Vai", pack
        if any(k in norm for k in ("BAP HOA", "SHIN SHANK", "TRAU 60", "M60", "60S")):
            return "Thịt Bò - Trâu Đông Lạnh", "Trâu 60 Bắp Hoa", pack
        if any(k in norm for k in ("BAP CA LOC", "TRAU 64", "M64")):
            return "Thịt Bò - Trâu Đông Lạnh", "Trâu 64 Bắp Cá Lóc", pack
        if any(k in norm for k in ("DUI GO", "KNUCKLE", "M42", "TRAU 42")):
            return "Thịt Bò - Trâu Đông Lạnh", "Trâu 42 Đùi Gọ", pack
        if any(k in norm for k in ("GAN TRAU", "GAN BO", "HOCK TENDON", "TENDON")):
            return "Thịt Bò - Trâu Đông Lạnh", "Gân Trâu / Bò", pack
        if "XUONG ONG" in norm:
            return "Thịt Bò - Trâu Đông Lạnh", "Xương Ống Bò", pack
        if any(k in norm for k in ("BO", "BEEF")) and "TRAU" not in norm:
            return "Thịt Bò - Trâu Đông Lạnh", "Thịt Bò", pack
        return "Thịt Bò - Trâu Đông Lạnh", "Thịt Trâu Khác", pack

    # 2. Thịt Gà Đông Lạnh
    if any(k in norm for k in ("GA ", " GA", "CHICKEN", "DUI GOC TU", "DUI TOI", "MA DUI", "CANH GA", "CHAN GA", "UC FILLET", "UC GA", "TOI GA", "GOC TU")):
        if "GA VIEN" in norm:
            return "Thực Phẩm Khác", "Gà Viên / Xúc Xích", pack
        if "CANH" in norm:
            return "Thịt Gà Đông Lạnh", "Cánh Gà", pack
        if "CHAN" in norm:
            return "Thịt Gà Đông Lạnh", "Chân Gà", pack
        if "GOC TU" in norm:
            return "Thịt Gà Đông Lạnh", "Đùi Góc Tư", pack
        if "TOI" in norm:
            return "Thịt Gà Đông Lạnh", "Đùi Tỏi Gà", pack
        if "MA DUI" in norm:
            return "Thịt Gà Đông Lạnh", "Má Đùi Gà", pack
        if any(k in norm for k in ("UC ", "UC GA", "FILLET")):
            return "Thịt Gà Đông Lạnh", "Ức Gà Fillet", pack
        if any(k in norm for k in ("NGUYEN CON", "GA NC", "GA DAI", "JUNGWOO", "SINGREEN")):
            return "Thịt Gà Đông Lạnh", "Gà Nguyên Con", pack
        if any(k in norm for k in ("ME GA", "TIM GA", "SUN GA", "DA GA", "CO GA")):
            return "Thịt Gà Đông Lạnh", "Phụ Phẩm Gà", pack
        return "Thịt Gà Đông Lạnh", "Thịt Gà Khác", pack

    # 3. Thịt Heo Đông Lạnh
    if any(k in norm for k in (
        "HEO", "LON", "PORK", "BA CHI", "BA ROI", "COT LET", "SUON BE", "SUON VAI",
        "SUON SUN", "SUN UC", "SUN MAT TRANG", "MO HEO", "MO LON", "MO LUNG", "DA HEO",
        "DA LUNG", "LUOI HEO", "TAI HEO", "TIM HEO", "NAC VAI", "NAC DAM", "NAC DUI",
        "KHOANH BAP", "DUNG SAU", "CHAN GIO", "GIO HEO", "XUONG LUNG", "XUONG ONG",
        "XUONG UC", "THIT MA", "BAP GIO", "THIT THAN",
    )):
        if any(k in norm for k in ("BA CHI", "BA ROI", "BELLY")):
            return "Thịt Heo Đông Lạnh", "Ba Chỉ Heo", pack
        if "LUOI" in norm:
            return "Thịt Heo Đông Lạnh", "Lưỡi Heo", pack
        if any(k in norm for k in ("NAC DUI", "DUI HEO", "QUA DUI", "CHAN HEO")):
            return "Thịt Heo Đông Lạnh", "Đùi Heo", pack
        if "NAC VAI" in norm or "QUA VAI" in norm:
            return "Thịt Heo Đông Lạnh", "Nạc Vai Heo", pack
        if "NAC DAM" in norm:
            return "Thịt Heo Đông Lạnh", "Nạc Dăm", pack
        if "SUON BE" in norm:
            return "Thịt Heo Đông Lạnh", "Sườn Bẹ Heo", pack
        if "SUON VAI" in norm:
            return "Thịt Heo Đông Lạnh", "Sườn Vai", pack
        if any(k in norm for k in ("COT LET", "THAN LON", "THAN HEO")):
            return "Thịt Heo Đông Lạnh", "Sườn Cốt Lết", pack
        if any(k in norm for k in ("SUON SUN", "SUN UC", "SUN MAT TRANG", "XUONG UC")):
            return "Thịt Heo Đông Lạnh", "Sườn Sụn Heo", pack
        if "MO " in norm or "MO LUNG" in norm or "MO HEO" in norm or "MO LON" in norm:
            return "Thịt Heo Đông Lạnh", "Mỡ Heo", pack
        if "DA " in norm or "DA HEO" in norm or "DA LUNG" in norm:
            return "Thịt Heo Đông Lạnh", "Da Heo", pack
        if "TAI " in norm or "TAI HEO" in norm:
            return "Thịt Heo Đông Lạnh", "Tai Heo", pack
        if "MA HEO" in norm or "THIT MA" in norm:
            return "Thịt Heo Đông Lạnh", "Thịt Má Heo", pack
        if "TIM " in norm or "TIM HEO" in norm:
            return "Thịt Heo Đông Lạnh", "Tim Heo", pack
        if "XUONG LUNG" in norm:
            return "Thịt Heo Đông Lạnh", "Xương Lưng", pack
        if "XUONG ONG" in norm:
            return "Thịt Heo Đông Lạnh", "Xương Ống", pack
        if "KHOANH BAP" in norm or "BAP GIO" in norm:
            return "Thịt Heo Đông Lạnh", "Khoanh Bắp Heo", pack
        if "DUNG SAU" in norm or "DUNG HEO" in norm or "CHAN GIO" in norm or "GIO HEO" in norm:
            return "Thịt Heo Đông Lạnh", "Dựng / Giò Heo", pack
        return "Thịt Heo Đông Lạnh", "Thịt Heo Khác", pack

    # 4. Cá Nhập Khẩu (Saba, Hồi, Cam, Nhồng, Thu đao, Mực, Đối, Trứng)
    if any(k in norm for k in ("SABA", "SA BA", "SHIRAOI", "NAMURA", "FUKUOKA")):
        return "Cá Nhập Khẩu", "Cá Nục (Saba)", pack
    if "CA HOI" in norm or "SALMON" in norm:
        return "Cá Nhập Khẩu", "Cá Hồi", pack
    if "CA CAM" in norm or "YAMADA" in norm or "HIMI FISH" in norm:
        return "Cá Nhập Khẩu", "Cá Cam", pack
    if "CA NHONG" in norm:
        return "Cá Nhập Khẩu", "Cá Nhồng", pack
    if "THU DAO" in norm or "SASAYA" in norm:
        return "Cá Nhập Khẩu", "Cá Thu Đao", pack
    if "CA TRUNG" in norm or "CAPELIN" in norm or "CONCHE" in norm or "FAROE" in norm:
        return "Cá Nhập Khẩu", "Cá Trứng", pack
    if "CA DOI" in norm or "KANEKI" in norm:
        return "Cá Nhập Khẩu", "Cá Đối", pack
    if any(k in norm for k in ("MUC ", " MUC", "RAU MUC", "MUC ONG", "MUC VONG", "MUC LA", "BACH TUOC")):
        return "Cá Nhập Khẩu", "Mực / Bạch Tuộc", pack

    # 5. Cá Nội Địa
    if any(k in norm for k in ("CA ", "NUC ", "BASA", "DIEU HONG", "BAC MA", "RO PHI")):
        if "BAC MA" in norm:
            return "Cá Nội Địa", "Cá Bạc Má", pack
        if "BASA" in norm or "CA TRA" in norm:
            return "Cá Nội Địa", "Cá Basa (Tra)", pack
        if "DIEU HONG" in norm:
            return "Cá Nội Địa", "Cá Diêu Hồng", pack
        if "NUC" in norm:
            return "Cá Nội Địa", "Cá Nục Hoa / Bông", pack
        if "RO PHI" in norm:
            return "Cá Nội Địa", "Cá Rô Phi", pack
        if "CA LOC" in norm:
            return "Cá Nội Địa", "Cá Lóc", pack
        if "CA HO" in norm and "CA HOI" not in norm:
            return "Cá Nội Địa", "Cá Hố", pack
        if "CA TRAO" in norm:
            return "Cá Nội Địa", "Cá Tráo", pack
        if "CA CHAM" in norm:
            return "Cá Nội Địa", "Cá Chàm (Đồng)", pack
        if "CA SONG" in norm:
            return "Cá Nội Địa", "Cá Sòng", pack
        if "CA CHIM" in norm:
            return "Cá Nội Địa", "Cá Chim", pack
        if "CA TRE" in norm:
            return "Cá Nội Địa", "Cá Trê", pack
        if "CA MO" in norm:
            return "Cá Nội Địa", "Cá Mó", pack
        if "CA NGU" in norm:
            return "Cá Nội Địa", "Cá Ngừ", pack
        if "CA NGAN" in norm:
            return "Cá Nội Địa", "Cá Ngân", pack
        if "CA COM" in norm:
            return "Cá Nội Địa", "Cá Cơm", pack
        if "BONG MOI" in norm:
            return "Cá Nội Địa", "Cá Bống Mối", pack
        if "XUONG XANH" in norm:
            return "Cá Nội Địa", "Cá Xương Xanh", pack
        if "CA THU" in norm:
            return "Cá Nội Địa", "Cá Thu", pack
        return "Cá Nội Địa", "Cá Nội Địa Khác", pack

    # 6. Thực Phẩm Khác
    if "ECH" in norm:
        return "Thực Phẩm Khác", "Ếch Đông Lạnh", pack
    if "KHOAI TAY" in norm:
        return "Thực Phẩm Khác", "Khoai Tây Sợi", pack
    if "CHA CA" in norm:
        return "Thực Phẩm Khác", "Chả Cá Viên", pack
    if "BO VIEN" in norm:
        return "Thực Phẩm Khác", "Bò Viên", pack
    if any(k in norm for k in ("TOM ", " TOM", "CUA ", "NGHEU", "SO ", "OC ", "HAI SAN")):
        return "Thực Phẩm Khác", "Tôm / Hải Sản", pack
    if any(k in norm for k in ("XUC XICH", "NEM", "CHA ", "GIO ", "VIEN")):
        return "Thực Phẩm Khác", "Chả / Viên / Xúc Xích", pack

    return "Thực Phẩm Khác", "Hàng Hóa Khác", pack


def auto_classify_inventory_products(force: bool = False) -> dict[str, Any]:
    """Auto-assign 3-tier category, sub_group, packing, and default ±15% cost price band to products."""
    updated = 0
    priced = 0
    with get_conn() as conn:
        init_inventory_schema(conn)
        prods = conn.execute("SELECT * FROM inv_products").fetchall()
        aliases = conn.execute("SELECT product_id, normalized_raw, conversion_factor FROM inv_product_aliases").fetchall()
        alias_lookup = {a["normalized_raw"]: (a["product_id"], float(a["conversion_factor"] or 1.0)) for a in aliases}

        # Compute average import price (fallback sale price) per product to seed default cost_min / cost_max
        imp_q: dict[int, float] = {}
        imp_v: dict[int, int] = {}
        exp_q: dict[int, float] = {}
        exp_v: dict[int, int] = {}
        for r in conn.execute(
            f"""
            SELECT i.direction, it.item_name, it.quantity, it.amount, it.total_amount
            FROM invoice_items it
            JOIN invoices i ON i.id = it.invoice_id
            WHERE COALESCE(it.item_name, '') != ''
              AND COALESCE(i.ledger_status, 'posted') = 'posted'
              AND {VALID_INV_I_STATUS_SQL}
            """
        ).fetchall():
            hit = alias_lookup.get(normalize_text(r["item_name"]))
            if not hit:
                continue
            pid, fac = hit
            q = float(r["quantity"] or 0.0) * fac
            v = int(r["amount"] or r["total_amount"] or 0)
            if (r["direction"] or "sale") == "purchase":
                imp_q[pid] = imp_q.get(pid, 0.0) + q
                imp_v[pid] = imp_v.get(pid, 0) + v
            else:
                exp_q[pid] = exp_q.get(pid, 0.0) + q
                exp_v[pid] = exp_v.get(pid, 0) + v

        for p in prods:
            pid = p["id"]
            cur_cat = (p["category"] or "").strip()
            cur_sub = (p["sub_group"] or "").strip()
            cur_pack = (p["packing"] or "").strip()
            cat, sub, pack = _classify_frozen_product(p["canonical_name"])

            new_cat = cat if (force or not cur_cat or cur_cat == "Hàng hóa") else cur_cat
            new_sub = sub if (force or not cur_sub) else cur_sub
            new_pack = pack if (force or not cur_pack) else cur_pack

            cmin = int(p["cost_min"] or 0)
            cmax = int(p["cost_max"] or 0)
            if (force or (cmin == 0 and cmax == 0)) and new_cat != "Dịch vụ / Chi phí":
                ref_cost = 0
                if imp_q.get(pid, 0) > 0 and imp_v.get(pid, 0) > 0:
                    ref_cost = round(imp_v[pid] / imp_q[pid])
                elif exp_q.get(pid, 0) > 0 and exp_v.get(pid, 0) > 0:
                    ref_cost = round(exp_v[pid] / exp_q[pid])
                if ref_cost > 0:
                    cmin = max(1000, int(round(ref_cost * 0.85 / 1000.0)) * 1000)
                    cmax = max(cmin + 1000, int(round(ref_cost * 1.15 / 1000.0)) * 1000)
                    priced += 1

            if (new_cat, new_sub, new_pack, cmin, cmax) != (cur_cat, cur_sub, cur_pack, int(p["cost_min"] or 0), int(p["cost_max"] or 0)):
                conn.execute(
                    """
                    UPDATE inv_products
                    SET category = ?, sub_group = ?, packing = ?, cost_min = ?, cost_max = ?
                    WHERE id = ?
                    """,
                    (new_cat, new_sub, new_pack, cmin, cmax, pid),
                )
                updated += 1

    return {"ok": True, "updated": updated, "priced": priced, "total": len(prods)}


def _is_likely_service_item(item_name: str) -> bool:
    norm = normalize_text(item_name)
    return any(k in norm for k in NON_STOCK_KEYWORDS)


def _norm_unit(u: str | None) -> str:
    s = normalize_nfc(u).strip()
    if not s:
        return ""
    low = s.lower()
    if low in ("kg", "kgs", "kilogram"):
        return "Kg"
    if low in ("thung", "thùng"):
        return "Thùng"
    if low in ("goi", "gói"):
        return "Gói"
    if low in ("khay",):
        return "Khay"
    if low in ("tui", "túi"):
        return "Túi"
    if low in ("hop", "hộp"):
        return "Hộp"
    if low in ("con",):
        return "Con"
    if low in ("cai", "cái"):
        return "Cái"
    return s


_UNIT_JOIN_RE = re.compile(
    r"(\d)\s+(KG|KGS|GR|G|ML|L|LIT|T|THUNG|GOI|HOP|KHAY|TUI|CAI|CON|BAO|LON|CHAI|CAY|VI|MIENG|BICH)\b"
)
_SLASH_SPACE_RE = re.compile(r"\s*/\s*")


def _loose_product_key(text: str | None) -> str:
    """Canonical matching key that ignores spacing between numbers & units (e.g. '10 kg' == '10kg') and minor punctuation."""
    s = normalize_text(text)
    if not s:
        return ""
    s = _SLASH_SPACE_RE.sub("/", s)
    s = _UNIT_JOIN_RE.sub(r"\1\2", s)
    s = re.sub(r"[^A-Z0-9/\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def sync_products_from_invoices() -> dict[str, Any]:
    """Scan invoice_items and auto-create inv_products + inv_product_aliases for any unmapped item names."""
    created_products = 0
    created_aliases = 0
    auto_merged = 0
    with get_conn() as conn:
        init_inventory_schema(conn)

        alias_map = {
            r["normalized_raw"]: r["product_id"]
            for r in conn.execute("SELECT normalized_raw, product_id FROM inv_product_aliases").fetchall()
        }
        prod_by_norm: dict[str, int] = {}
        for r in conn.execute("SELECT id, canonical_name, normalized_name FROM inv_products ORDER BY id ASC").fetchall():
            prod_by_norm[r["normalized_name"]] = r["id"]
        next_sku_num = (conn.execute("SELECT COALESCE(MAX(id), 0) FROM inv_products").fetchone()[0] or 0) + 1

        rows = conn.execute(
            f"""
            SELECT it.item_name, it.unit, COUNT(*) AS cnt
            FROM invoice_items it
            JOIN invoices i ON i.id = it.invoice_id
            WHERE COALESCE(it.item_name, '') != ''
              AND {VALID_INV_I_STATUS_SQL}
            GROUP BY it.item_name, it.unit
            ORDER BY cnt DESC
            """
        ).fetchall()

        ts = now_iso()
        for r in rows:
            raw_name = normalize_nfc(r["item_name"]).strip()
            norm_raw = normalize_text(raw_name)
            if not norm_raw or norm_raw in alias_map:
                continue
            unit = _norm_unit(r["unit"])
            pid = prod_by_norm.get(norm_raw)
            if pid is None:
                is_svc = _is_likely_service_item(raw_name)
                sku = f"HH-{next_sku_num:04d}" if not is_svc else f"DV-{next_sku_num:04d}"
                next_sku_num += 1
                cat, sub, pack = _classify_frozen_product(raw_name)
                cur = conn.execute(
                    """
                    INSERT INTO inv_products (sku, canonical_name, normalized_name, base_unit, category, sub_group, packing, track_stock, min_stock, note, created_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, 0, '', ?)
                    """,
                    (
                        sku,
                        raw_name,
                        norm_raw,
                        unit,
                        cat,
                        sub,
                        pack,
                        0 if is_svc else 1,
                        ts,
                    ),
                )
                pid = cur.lastrowid
                prod_by_norm[norm_raw] = pid
                created_products += 1

            conn.execute(
                """
                INSERT OR IGNORE INTO inv_product_aliases (product_id, raw_item_name, normalized_raw, raw_unit, conversion_factor, note, created_at)
                VALUES (?, ?, ?, ?, 1.0, '', ?)
                """,
                (pid, raw_name, norm_raw, unit, ts),
            )
            alias_map[norm_raw] = pid
            created_aliases += 1

    return {
        "created_products": created_products,
        "created_aliases": created_aliases,
        "auto_merged": auto_merged,
        "total_products": len(prod_by_norm),
    }


def _date_where(col: str, year: str, date_from: str, date_to: str) -> tuple[str, list[str]]:
    sql = ""
    params: list[str] = []
    if date_from:
        sql += f" AND {col} >= ?"
        params.append(date_from)
    if date_to:
        sql += f" AND {col} <= ?"
        params.append(date_to)
    if not date_from and not date_to and year and year.isdigit():
        sql += f" AND substr({col}, 1, 4) = ?"
        params.append(year)
    return sql, params


def get_inventory_summary(
    year: str = "",
    date_from: str = "",
    date_to: str = "",
    include_untracked: bool = False,
    include_opening: bool = True,
) -> dict[str, Any]:
    """Compute Nhập - Xuất - Tồn summary across all inventory products."""
    y = str(year or "").strip()
    df = str(date_from or "").strip()
    dt = str(date_to or "").strip()
    opening_cutoff = df if df else (f"{y}-01-01" if (y and y.isdigit()) else "")

    d_inv_sql, d_inv_p = _date_where("i.invoice_date", y, df, dt)
    d_adj_sql, d_adj_p = _date_where("adj_date", y, df, dt)

    with get_conn() as conn:
        init_inventory_schema(conn)
        products = conn.execute(
            "SELECT * FROM inv_products ORDER BY track_stock DESC, canonical_name ASC"
        ).fetchall()
        aliases = conn.execute("SELECT * FROM inv_product_aliases ORDER BY id ASC").fetchall()

        alias_lookup: dict[str, tuple[int, float]] = {}
        aliases_by_pid: dict[int, list[dict[str, Any]]] = {}
        for a in aliases:
            alias_lookup[a["normalized_raw"]] = (a["product_id"], float(a["conversion_factor"] or 1.0))
            aliases_by_pid.setdefault(a["product_id"], []).append(dict(a))

        # Manual opening stock rows
        op_year = y if (y and y.isdigit()) else (df[:4] if len(df) >= 4 else "")
        manual_op: dict[int, tuple[float, int, str]] = {}
        if op_year:
            for r in conn.execute(
                "SELECT product_id, opening_qty, opening_value, opening_date FROM inv_opening_stock WHERE fiscal_year = ?",
                (op_year,),
            ).fetchall():
                manual_op[r["product_id"]] = (float(r["opening_qty"] or 0), int(r["opening_value"] or 0), r["opening_date"] or "")
        else:
            for r in conn.execute(
                "SELECT product_id, opening_qty, opening_value, opening_date FROM inv_opening_stock ORDER BY fiscal_year ASC"
            ).fetchall():
                manual_op.setdefault(r["product_id"], (float(r["opening_qty"] or 0), int(r["opening_value"] or 0), r["opening_date"] or ""))

        # Aggregate current period invoice_items
        imp_qty: dict[int, float] = {}
        imp_val: dict[int, int] = {}
        exp_qty: dict[int, float] = {}
        exp_val: dict[int, int] = {}
        last_imp_date: dict[int, str] = {}
        last_imp_price: dict[int, int] = {}
        last_exp_date: dict[int, str] = {}
        last_exp_price: dict[int, int] = {}
        suppliers_by_pid: dict[int, set[str]] = {}
        all_suppliers: set[str] = set()
        unmapped_count = 0

        item_rows = conn.execute(
            f"""
            SELECT i.direction, i.invoice_date, i.seller_name, it.item_name, it.quantity, it.unit_price, it.amount, it.total_amount
            FROM invoice_items it
            JOIN invoices i ON i.id = it.invoice_id
            WHERE COALESCE(it.item_name, '') != ''
              AND COALESCE(i.ledger_status, 'posted') = 'posted'
              AND {VALID_INV_I_STATUS_SQL}
              {d_inv_sql}
            ORDER BY i.invoice_date ASC, i.id ASC
            """,
            d_inv_p,
        ).fetchall()

        for r in item_rows:
            nr = normalize_text(r["item_name"])
            hit = alias_lookup.get(nr)
            if not hit:
                unmapped_count += 1
                continue
            pid, factor = hit
            qty = float(r["quantity"] or 0.0) * factor
            val = int(r["amount"] or r["total_amount"] or 0)
            up = round(float(r["unit_price"] or 0.0))
            if up <= 0 and qty > 0 and val > 0:
                up = round(val / qty)
            elif up > 0 and factor != 1.0:
                up = round(up / factor)
            inv_d = r["invoice_date"] or ""
            if (r["direction"] or "sale") == "purchase":
                imp_qty[pid] = imp_qty.get(pid, 0.0) + qty
                imp_val[pid] = imp_val.get(pid, 0) + val
                if inv_d >= last_imp_date.get(pid, ""):
                    last_imp_date[pid] = inv_d
                    if up > 0:
                        last_imp_price[pid] = up
                sname = (r["seller_name"] or "").strip()
                if sname:
                    suppliers_by_pid.setdefault(pid, set()).add(sname)
                    all_suppliers.add(sname)
            else:
                exp_qty[pid] = exp_qty.get(pid, 0.0) + qty
                exp_val[pid] = exp_val.get(pid, 0) + val
                if inv_d >= last_exp_date.get(pid, ""):
                    last_exp_date[pid] = inv_d
                    if up > 0:
                        last_exp_price[pid] = up

        # Prior period carryover if include_opening and opening_cutoff
        pre_qty: dict[int, float] = {}
        pre_val: dict[int, int] = {}
        if include_opening and opening_cutoff:
            pre_rows = conn.execute(
                f"""
                SELECT i.direction, it.item_name, it.quantity, it.amount, it.total_amount
                FROM invoice_items it
                JOIN invoices i ON i.id = it.invoice_id
                WHERE COALESCE(it.item_name, '') != ''
                  AND COALESCE(i.ledger_status, 'posted') = 'posted'
                  AND {VALID_INV_I_STATUS_SQL}
                  AND i.invoice_date < ?
                """,
                (opening_cutoff,),
            ).fetchall()
            for r in pre_rows:
                hit = alias_lookup.get(normalize_text(r["item_name"]))
                if not hit:
                    continue
                pid, factor = hit
                qty = float(r["quantity"] or 0.0) * factor
                val = int(r["amount"] or r["total_amount"] or 0)
                if (r["direction"] or "sale") == "purchase":
                    pre_qty[pid] = pre_qty.get(pid, 0.0) + qty
                    pre_val[pid] = pre_val.get(pid, 0) + val
                else:
                    pre_qty[pid] = pre_qty.get(pid, 0.0) - qty
                    pre_val[pid] = pre_val.get(pid, 0) - val

            for r in conn.execute(
                "SELECT product_id, SUM(qty_delta) AS q, SUM(total_value) AS v FROM inv_adjustments WHERE adj_date < ? GROUP BY product_id",
                (opening_cutoff,),
            ).fetchall():
                pre_qty[r["product_id"]] = pre_qty.get(r["product_id"], 0.0) + float(r["q"] or 0.0)
                pre_val[r["product_id"]] = pre_val.get(r["product_id"], 0) + int(r["v"] or 0)

        # Current period adjustments
        adj_qty: dict[int, float] = {}
        adj_val: dict[int, int] = {}
        for r in conn.execute(
            f"SELECT product_id, SUM(qty_delta) AS q, SUM(total_value) AS v FROM inv_adjustments WHERE 1=1 {d_adj_sql} GROUP BY product_id",
            d_adj_p,
        ).fetchall():
            adj_qty[r["product_id"]] = float(r["q"] or 0.0)
            adj_val[r["product_id"]] = int(r["v"] or 0)

        items_out: list[dict[str, Any]] = []
        kpi_tracked = 0
        kpi_negative = 0
        kpi_total_imp_val = 0
        kpi_total_exp_val = 0
        kpi_total_stock_val = 0

        for p in products:
            pid = p["id"]
            if not include_untracked and not p["track_stock"]:
                continue

            if pid in manual_op:
                op_q, op_v, _ = manual_op[pid]
            elif include_opening and opening_cutoff:
                op_q = pre_qty.get(pid, 0.0)
                op_v = max(0, pre_val.get(pid, 0))
            else:
                op_q, op_v = 0.0, 0

            iq = imp_qty.get(pid, 0.0)
            iv = imp_val.get(pid, 0)
            eq = exp_qty.get(pid, 0.0)
            ev = exp_val.get(pid, 0)
            aq = adj_qty.get(pid, 0.0)
            av = adj_val.get(pid, 0)

            closing_q = round(op_q + iq - eq + aq, 3)

            # Weighted average import unit cost (opening + imports)
            cost_qty = (op_q if op_q > 0 else 0.0) + iq
            cost_val = (op_v if op_v > 0 else 0) + iv
            avg_cost = round(cost_val / cost_qty) if cost_qty > 0 else (round(ev / eq) if eq > 0 else 0)
            closing_v = int(round(closing_q * avg_cost)) if closing_q > 0 and avg_cost > 0 else 0
            est_cogs = int(round(eq * avg_cost)) if eq > 0 and avg_cost > 0 else 0
            est_profit = (ev - est_cogs) if eq > 0 else 0

            min_s = float(p["min_stock"] or 0.0)
            if closing_q < -0.001:
                st = "negative"
            elif min_s > 0 and closing_q <= min_s:
                st = "low"
            elif abs(closing_q) <= 0.001:
                st = "zero"
            else:
                st = "ok"

            if p["track_stock"]:
                kpi_tracked += 1
                if st == "negative":
                    kpi_negative += 1
                kpi_total_imp_val += iv
                kpi_total_exp_val += ev
                kpi_total_stock_val += closing_v

            avg_sale_price = round(ev / eq) if eq > 0 else 0
            cfg_sale_price = round(float(p["sale_price"] or 0.0))
            comp_price = round(float(p["company_price"] or 0.0))
            ret_price = round(float(p["retail_price"] or 0.0))
            if comp_price <= 0 and cfg_sale_price > 0:
                comp_price = cfg_sale_price
            if ret_price <= 0 and comp_price > 0:
                ret_price = round(comp_price * 1.05)
            eff_sale_price = comp_price if comp_price > 0 else (cfg_sale_price if cfg_sale_price > 0 else avg_sale_price)

            items_out.append(
                {
                    "id": pid,
                    "sku": p["sku"],
                    "canonical_name": p["canonical_name"],
                    "base_unit": p["base_unit"],
                    "category": p["category"] or "Thực Phẩm Khác",
                    "sub_group": p["sub_group"] or "",
                    "packing": p["packing"] or "",
                    "cost_min": int(p["cost_min"] or 0),
                    "cost_max": int(p["cost_max"] or 0),
                    "company_price": comp_price,
                    "retail_price": ret_price,
                    "price_tag": p["price_tag"] or "",
                    "track_stock": int(p["track_stock"]),
                    "min_stock": min_s,
                    "sale_price": eff_sale_price,
                    "configured_sale_price": cfg_sale_price,
                    "avg_sale_price": avg_sale_price,
                    "suppliers": sorted(suppliers_by_pid.get(pid, set())),
                    "created_at": p["created_at"] or "",
                    "note": p["note"],
                    "alias_count": len(aliases_by_pid.get(pid, [])),
                    "aliases": aliases_by_pid.get(pid, []),
                    "opening_qty": round(op_q, 3),
                    "opening_value": op_v,
                    "import_qty": round(iq, 3),
                    "import_value": iv,
                    "export_qty": round(eq, 3),
                    "export_value": ev,
                    "adj_qty": round(aq, 3),
                    "adj_value": av,
                    "closing_qty": closing_q,
                    "avg_unit_cost": avg_cost,
                    "last_import_date": last_imp_date.get(pid, ""),
                    "last_import_price": last_imp_price.get(pid, 0) or (round(iv / iq) if iq > 0 else 0),
                    "last_export_date": last_exp_date.get(pid, ""),
                    "last_export_price": last_exp_price.get(pid, 0) or avg_sale_price,
                    "closing_value": closing_v,
                    "est_cogs": est_cogs,
                    "est_profit": est_profit,
                    "stock_status": st,
                }
            )

        # Sort: negative stock first, then highest activity/value
        items_out.sort(
            key=lambda x: (
                0 if x["stock_status"] == "negative" else (1 if x["stock_status"] == "low" else 2),
                -(x["import_value"] + x["export_value"] + abs(x["closing_value"])),
            )
        )

    categories_list = sorted({x["category"] for x in items_out if x.get("category")})
    total_closing_qty = round(sum(x["closing_qty"] for x in items_out if x["track_stock"]), 3)
    return {
        "items": items_out,
        "categories": categories_list,
        "suppliers": sorted(all_suppliers),
        "unmapped_item_rows": unmapped_count,
        "kpi": {
            "tracked_products": kpi_tracked,
            "negative_stock_count": kpi_negative,
            "total_closing_qty": total_closing_qty,
            "total_import_value": kpi_total_imp_val,
            "total_export_value": kpi_total_exp_val,
            "total_closing_value": kpi_total_stock_val,
        },
    }


def get_product_stock_card(
    product_id: int,
    year: str = "",
    date_from: str = "",
    date_to: str = "",
    include_opening: bool = True,
) -> dict[str, Any]:
    """Chronological stock card (Thẻ kho) for a single product."""
    y = str(year or "").strip()
    df = str(date_from or "").strip()
    dt = str(date_to or "").strip()
    opening_cutoff = df if df else (f"{y}-01-01" if (y and y.isdigit()) else "")
    d_inv_sql, d_inv_p = _date_where("i.invoice_date", y, df, dt)
    d_adj_sql, d_adj_p = _date_where("adj_date", y, df, dt)

    with get_conn() as conn:
        init_inventory_schema(conn)
        prod = conn.execute("SELECT * FROM inv_products WHERE id = ?", (product_id,)).fetchone()
        if not prod:
            raise ValueError("Không tìm thấy mặt hàng.")

        aliases = conn.execute(
            "SELECT * FROM inv_product_aliases WHERE product_id = ? ORDER BY id ASC",
            (product_id,),
        ).fetchall()
        norm_factors = {a["normalized_raw"]: float(a["conversion_factor"] or 1.0) for a in aliases}

        # Opening stock
        op_year = y if (y and y.isdigit()) else (df[:4] if len(df) >= 4 else "")
        op_row = None
        if op_year:
            op_row = conn.execute(
                "SELECT * FROM inv_opening_stock WHERE product_id = ? AND fiscal_year = ?",
                (product_id, op_year),
            ).fetchone()

        opening_qty = 0.0
        opening_val = 0
        opening_note = ""
        if op_row:
            opening_qty = float(op_row["opening_qty"] or 0.0)
            opening_val = int(op_row["opening_value"] or 0)
            opening_note = op_row["note"] or f"Tồn đầu kỳ năm {op_year}"
        elif include_opening and opening_cutoff:
            for r in conn.execute(
                f"""
                SELECT i.direction, it.item_name, it.quantity, it.amount, it.total_amount
                FROM invoice_items it
                JOIN invoices i ON i.id = it.invoice_id
                WHERE COALESCE(i.ledger_status, 'posted') = 'posted'
                  AND {VALID_INV_I_STATUS_SQL}
                  AND i.invoice_date < ?
                """,
                (opening_cutoff,),
            ).fetchall():
                fac = norm_factors.get(normalize_text(r["item_name"]))
                if fac is None:
                    continue
                q = float(r["quantity"] or 0.0) * fac
                v = int(r["amount"] or r["total_amount"] or 0)
                if (r["direction"] or "sale") == "purchase":
                    opening_qty += q
                    opening_val += v
                else:
                    opening_qty -= q
                    opening_val -= v
            adj_pre = conn.execute(
                "SELECT COALESCE(SUM(qty_delta), 0) AS q, COALESCE(SUM(total_value), 0) AS v FROM inv_adjustments WHERE product_id = ? AND adj_date < ?",
                (product_id, opening_cutoff),
            ).fetchone()
            opening_qty += float(adj_pre["q"] or 0.0)
            opening_val += int(adj_pre["v"] or 0)
            if abs(opening_qty) > 0.001:
                opening_note = f"Chuyển tồn từ trước {opening_cutoff}"

        events: list[dict[str, Any]] = []
        if abs(opening_qty) > 0.001 or opening_val != 0:
            events.append(
                {
                    "sort_key": f"{opening_cutoff or '0000-00-00'} 00:00:00",
                    "date": opening_cutoff,
                    "kind": "opening",
                    "ref": "TỒN ĐẦU",
                    "partner": "",
                    "raw_item_name": prod["canonical_name"],
                    "raw_unit": prod["base_unit"],
                    "qty_in": round(opening_qty, 3) if opening_qty > 0 else 0,
                    "qty_out": round(abs(opening_qty), 3) if opening_qty < 0 else 0,
                    "unit_price": round(opening_val / opening_qty) if opening_qty > 0 else 0,
                    "value": opening_val,
                    "note": opening_note,
                }
            )

        rows = conn.execute(
            f"""
            SELECT i.id AS inv_id, it.id AS item_id, i.direction, i.invoice_date, i.series, i.invoice_no,
                   i.seller_name, i.buyer_name, it.item_name, it.unit, it.quantity, it.unit_price, it.amount, it.total_amount
            FROM invoice_items it
            JOIN invoices i ON i.id = it.invoice_id
            WHERE COALESCE(i.ledger_status, 'posted') = 'posted'
              AND {VALID_INV_I_STATUS_SQL}
              {d_inv_sql}
            ORDER BY i.invoice_date ASC, i.id ASC, it.line_no ASC
            """,
            d_inv_p,
        ).fetchall()

        lot_overrides = {
            r["invoice_item_id"]: int(r["target_lot_key"])
            for r in conn.execute(
                "SELECT invoice_item_id, target_lot_key FROM inv_lot_overrides WHERE product_id = ?",
                (product_id,),
            ).fetchall()
        }

        for r in rows:
            fac = norm_factors.get(normalize_text(r["item_name"]))
            if fac is None:
                continue
            is_pur = (r["direction"] or "sale") == "purchase"
            q = round(float(r["quantity"] or 0.0) * fac, 3)
            val = int(r["amount"] or r["total_amount"] or 0)
            events.append(
                {
                    "sort_key": f"{r['invoice_date']} {'01' if is_pur else '02'}:{r['inv_id']:08d}",
                    "item_id": r["item_id"],
                    "date": r["invoice_date"],
                    "kind": "import" if is_pur else "export",
                    "ref": f"{r['series']}-{r['invoice_no']}",
                    "partner": (r["seller_name"] if is_pur else r["buyer_name"]) or "(Khách lẻ)",
                    "raw_item_name": r["item_name"],
                    "raw_unit": r["unit"] or prod["base_unit"],
                    "conversion_factor": fac,
                    "qty_in": q if is_pur else 0,
                    "qty_out": 0 if is_pur else q,
                    "unit_price": round(float(r["unit_price"] or 0.0)),
                    "value": val,
                    "note": f"Quy đổi ×{fac:g}" if fac != 1.0 else "",
                }
            )

        for a in conn.execute(
            f"SELECT * FROM inv_adjustments WHERE product_id = ? {d_adj_sql} ORDER BY adj_date ASC, id ASC",
            [product_id, *d_adj_p],
        ).fetchall():
            qd = round(float(a["qty_delta"] or 0.0), 3)
            events.append(
                {
                    "sort_key": f"{a['adj_date']} 03:{a['id']:08d}",
                    "date": a["adj_date"],
                    "kind": "adjustment",
                    "adj_id": a["id"],
                    "adj_type": a["adj_type"],
                    "ref": f"ĐC-{a['id']}",
                    "partner": a["adj_type"],
                    "raw_item_name": prod["canonical_name"],
                    "raw_unit": prod["base_unit"],
                    "qty_in": qd if qd > 0 else 0,
                    "qty_out": abs(qd) if qd < 0 else 0,
                    "unit_price": round(float(a["unit_cost"] or 0.0)),
                    "value": int(a["total_value"] or 0),
                    "note": a["note"] or "",
                }
            )

        from datetime import date as _date

        def _parse_iso_d(s: str):
            try:
                return _date.fromisoformat((s or "")[:10])
            except Exception:
                return None

        def _lot_bucket_key(inv_date_str: str, uc_val: int) -> int:
            ym = (inv_date_str or "0000-00")[:7].replace("-", "")
            ym_int = int(ym) if ym.isdigit() else 0
            p_bkt = int(round(uc_val / 500.0) * 500) if uc_val > 0 else 0
            return ym_int * 10_000_000 + min(p_bkt, 9_999_999)

        events.sort(key=lambda e: e["sort_key"])
        running = 0.0
        fifo_lots: list[dict[str, Any]] = []
        last_known_cost = 0
        uncovered_exports: list[dict[str, Any]] = []

        # Pre-register all import lots grouped by (YYYY-MM, unit_cost)
        for ev in events:
            q_in = float(ev["qty_in"] or 0.0)
            if q_in > 0:
                uc = int(ev["unit_price"] or 0)
                if uc <= 0 and ev["value"] > 0:
                    uc = round(ev["value"] / q_in)
                ym_lbl = (ev["date"] or "")[:7]
                fifo_lots.append(
                    {
                        "date": ev["date"],
                        "ym": ym_lbl,
                        "dt": _parse_iso_d(ev["date"]),
                        "ref": ev["ref"],
                        "partner": ev["partner"],
                        "unit_cost": uc,
                        "lot_key": _lot_bucket_key(ev["date"], uc),
                        "qty_in": q_in,
                        "qty_rem": q_in,
                        "import_event": ev,
                        "export_slices": [],
                    }
                )

        for ev in events:
            q_in = float(ev["qty_in"] or 0.0)
            q_out = float(ev["qty_out"] or 0.0)
            running = round(running + q_in - q_out, 3)
            ev["running_qty"] = running
            ev["fifo_unit_cost"] = 0
            ev["fifo_cogs"] = 0
            ev["fifo_profit"] = 0
            ev["below_cost"] = False
            ev["lot_ref"] = ""

            if q_in > 0:
                uc = int(ev["unit_price"] or 0)
                if uc <= 0 and ev["value"] > 0:
                    uc = round(ev["value"] / q_in)
                if uc > 0:
                    last_known_cost = uc
            elif q_out > 0 and ev["kind"] == "export":
                sale_uc = int(ev["unit_price"] or 0)
                if sale_uc <= 0 and ev["value"] > 0:
                    sale_uc = round(ev["value"] / q_out)
                exp_dt = _parse_iso_d(ev["date"])
                exp_ym = (ev["date"] or "")[:7]
                item_id = ev.get("item_id")
                ov_key = lot_overrides.get(item_id) if item_id else None

                rem_need = q_out
                cogs_acc = 0.0
                used_labels: list[str] = []

                if ov_key == -1:
                    # User explicitly removed this export from all lots
                    uncovered_exports.append(
                        {
                            "item_id": item_id,
                            "manual_override": True,
                            "date": ev["date"],
                            "ref": ev["ref"],
                            "partner": ev["partner"],
                            "raw_item_name": ev["raw_item_name"],
                            "raw_unit": ev.get("raw_unit") or prod["base_unit"] or "",
                            "qty": round(q_out, 3),
                            "sale_price": sale_uc,
                            "revenue": int(ev["value"] or 0),
                            "cogs": 0,
                            "profit": 0,
                            "below_cost": False,
                        }
                    )
                    rem_need = 0.0
                elif ov_key is not None and ov_key > 0:
                    # User explicitly assigned this export to a specific price lot
                    target_lots = [lt for lt in fifo_lots if lt["lot_key"] == ov_key]
                    if target_lots:
                        pick = next((lt for lt in target_lots if lt["qty_rem"] > 1e-6), target_lots[-1])
                        pick["qty_rem"] = round(pick["qty_rem"] - q_out, 3)
                        slice_cogs = q_out * pick["unit_cost"]
                        slice_rev = int(ev["value"] or 0)
                        cogs_acc += slice_cogs
                        lbl = f"{pick['ref']} ({pick['unit_cost']:,}đ) [Thủ công]".replace(",", ".")
                        used_labels.append(lbl)
                        pick["export_slices"].append(
                            {
                                "item_id": item_id,
                                "manual_override": True,
                                "date": ev["date"],
                                "ref": ev["ref"],
                                "partner": ev["partner"],
                                "raw_item_name": ev["raw_item_name"],
                                "raw_unit": ev.get("raw_unit") or prod["base_unit"] or "",
                                "qty": round(q_out, 3),
                                "sale_price": sale_uc,
                                "revenue": slice_rev,
                                "cogs": round(slice_cogs),
                                "profit": slice_rev - round(slice_cogs),
                                "below_cost": bool(sale_uc > 0 and pick["unit_cost"] > 0 and sale_uc < pick["unit_cost"]),
                            }
                        )
                        rem_need = 0.0

                if rem_need > 1e-6:
                    # Strict Same-Month / Near-Date + Profitable-Price FIFO:
                    # 1. Never auto-match an export into a lot whose import cost > sale price (giá bán phải >= giá nhập)
                    # 2. Prefer same month (YYYY-MM) first, then within <= 45 days (max 65 days)
                    # 3. Within same time window, prefer ideal margin (0%..25% above cost)
                    eligible: list[tuple[tuple, dict[str, Any]]] = []
                    for i_l, lt in enumerate(fifo_lots):
                        if lt["qty_rem"] <= 1e-6:
                            continue
                        uc_l = lt["unit_cost"]
                        if exp_dt and lt["dt"]:
                            age_days = (exp_dt - lt["dt"]).days
                            if age_days < -5:
                                continue  # lot imported after export
                            if age_days > 65:
                                continue  # too old (> ~2 months) to auto-match
                        else:
                            age_days = 0
                        if sale_uc > 0 and uc_l > 0:
                            if sale_uc < uc_l:
                                continue  # NEVER auto-match below cost!
                            ratio = sale_uc / uc_l
                            if ratio > 1.30:
                                continue  # price too far apart
                            same_month = 0 if (exp_ym and lt["ym"] == exp_ym) else 1
                            score = (same_month, abs(age_days) // 15, abs(ratio - 1.07), abs(age_days), i_l)
                        else:
                            same_month = 0 if (exp_ym and lt["ym"] == exp_ym) else 1
                            score = (same_month + 2, abs(age_days) // 15, 0.0, abs(age_days), i_l)
                        eligible.append((score, lt))

                    eligible.sort(key=lambda x: x[0])
                    for _, lot in eligible:
                        if rem_need <= 1e-6:
                            break
                        if lot["qty_rem"] <= 1e-6:
                            continue
                        take = min(lot["qty_rem"], rem_need)
                        lot["qty_rem"] = round(lot["qty_rem"] - take, 3)
                        rem_need = round(rem_need - take, 3)
                        slice_cogs = take * lot["unit_cost"]
                        slice_rev = round(ev["value"] * (take / q_out)) if q_out > 0 else 0
                        cogs_acc += slice_cogs
                        lbl = f"{lot['ref']} ({lot['unit_cost']:,}đ)".replace(",", ".")
                        if lbl not in used_labels:
                            used_labels.append(lbl)
                        lot["export_slices"].append(
                            {
                                "item_id": item_id,
                                "manual_override": False,
                                "date": ev["date"],
                                "ref": ev["ref"],
                                "partner": ev["partner"],
                                "raw_item_name": ev["raw_item_name"],
                                "raw_unit": ev.get("raw_unit") or prod["base_unit"] or "",
                                "qty": round(take, 3),
                                "sale_price": sale_uc,
                                "revenue": slice_rev,
                                "cogs": round(slice_cogs),
                                "profit": slice_rev - round(slice_cogs),
                                "below_cost": bool(sale_uc > 0 and lot["unit_cost"] > 0 and sale_uc < lot["unit_cost"]),
                            }
                        )

                if rem_need > 1e-6:
                    slice_rev = round(ev["value"] * (rem_need / q_out)) if q_out > 0 else 0
                    uncovered_exports.append(
                        {
                            "item_id": item_id,
                            "manual_override": False,
                            "date": ev["date"],
                            "ref": ev["ref"],
                            "partner": ev["partner"],
                            "raw_item_name": ev["raw_item_name"],
                            "raw_unit": ev.get("raw_unit") or prod["base_unit"] or "",
                            "qty": round(rem_need, 3),
                            "sale_price": sale_uc,
                            "revenue": slice_rev,
                            "cogs": 0,
                            "profit": 0,
                            "below_cost": False,
                        }
                    )
                fifo_uc = round(cogs_acc / q_out) if (q_out > 0 and cogs_acc > 0) else 0
                ev["fifo_unit_cost"] = fifo_uc
                ev["fifo_cogs"] = round(cogs_acc)
                ev["fifo_profit"] = (int(ev["value"] or 0) - round(cogs_acc)) if cogs_acc > 0 else 0
                ev["below_cost"] = bool(sale_uc > 0 and fifo_uc > 0 and sale_uc < fifo_uc)
                ev["lot_ref"] = ", ".join(used_labels[:3])

        # Group FIFO lots by (Month YYYY-MM, import unit_cost) into clean Monthly Price Lots
        price_lots_map: dict[int, dict[str, Any]] = {}
        price_lots_order: list[int] = []
        for lot in fifo_lots:
            key = lot["lot_key"]
            if key not in price_lots_map:
                price_lots_order.append(key)
                ym_s = lot["ym"] or ""
                ym_disp = f"{ym_s[5:7]}/{ym_s[0:4]}" if len(ym_s) == 7 else ""
                price_lots_map[key] = {
                    "lot_key": key,
                    "ym": ym_s,
                    "month_label": ym_disp,
                    "unit_cost": lot["unit_cost"],
                    "date_from": lot["date"],
                    "date_to": lot["date"],
                    "import_count": 0,
                    "import_qty": 0.0,
                    "import_value": 0,
                    "export_count": 0,
                    "export_qty": 0.0,
                    "export_value": 0,
                    "cogs": 0,
                    "profit": 0,
                    "remaining_qty": 0.0,
                    "below_cost_count": 0,
                    "imports": [],
                    "exports": [],
                }
            pl = price_lots_map[key]
            if lot["date"] and (not pl["date_from"] or lot["date"] < pl["date_from"]):
                pl["date_from"] = lot["date"]
            if lot["date"] and lot["date"] > pl["date_to"]:
                pl["date_to"] = lot["date"]
            pl["import_count"] += 1
            pl["import_qty"] = round(pl["import_qty"] + lot["qty_in"], 3)
            pl["import_value"] += int(lot["import_event"]["value"] or 0)
            pl["remaining_qty"] = round(pl["remaining_qty"] + lot["qty_rem"], 3)
            pl["imports"].append(
                {
                    "date": lot["date"],
                    "ref": lot["ref"],
                    "partner": lot["partner"],
                    "raw_item_name": lot["import_event"]["raw_item_name"],
                    "raw_unit": lot["import_event"].get("raw_unit") or prod["base_unit"] or "",
                    "qty": lot["qty_in"],
                    "unit_price": lot["unit_cost"],
                    "value": int(lot["import_event"]["value"] or 0),
                }
            )
            for ex in lot["export_slices"]:
                pl["export_count"] += 1
                pl["export_qty"] = round(pl["export_qty"] + ex["qty"], 3)
                pl["export_value"] += ex["revenue"]
                pl["cogs"] += ex["cogs"]
                pl["profit"] += ex["profit"]
                if ex["below_cost"]:
                    pl["below_cost_count"] += 1
                if ex["date"] and ex["date"] > pl["date_to"]:
                    pl["date_to"] = ex["date"]
                pl["exports"].append(ex)

        price_lots: list[dict[str, Any]] = []
        for k in price_lots_order:
            pl = price_lots_map[k]
            pl["avg_sale_price"] = round(pl["export_value"] / pl["export_qty"]) if pl["export_qty"] > 0 else 0
            price_lots.append(pl)

        if uncovered_exports:
            u_qty = round(sum(x["qty"] for x in uncovered_exports), 3)
            u_rev = sum(x["revenue"] for x in uncovered_exports)
            price_lots.append(
                {
                    "unit_cost": 0,
                    "uncovered": True,
                    "date_from": uncovered_exports[0]["date"],
                    "date_to": uncovered_exports[-1]["date"],
                    "import_count": 0,
                    "import_qty": 0.0,
                    "import_value": 0,
                    "export_count": len(uncovered_exports),
                    "export_qty": u_qty,
                    "export_value": u_rev,
                    "cogs": 0,
                    "profit": 0,
                    "remaining_qty": -u_qty,
                    "avg_sale_price": round(u_rev / u_qty) if u_qty > 0 else 0,
                    "below_cost_count": 0,
                    "imports": [],
                    "exports": uncovered_exports,
                }
            )

    return {
        "product": dict(prod),
        "aliases": [dict(a) for a in aliases],
        "events": events,
        "price_lots": price_lots,
        "closing_qty": round(running, 3),
    }


def set_inventory_lot_override(
    invoice_item_id: int,
    product_id: int,
    target_lot_key: int | None,
) -> dict[str, Any]:
    """Manually assign an export invoice item to a specific price lot, unassign it (-1), or reset to auto (None)."""
    with get_conn() as conn:
        init_inventory_schema(conn)
        if target_lot_key is None:
            conn.execute(
                "DELETE FROM inv_lot_overrides WHERE invoice_item_id = ?",
                (invoice_item_id,),
            )
        else:
            conn.execute(
                """
                INSERT INTO inv_lot_overrides (invoice_item_id, product_id, target_lot_key, note, updated_at)
                VALUES (?, ?, ?, '', ?)
                ON CONFLICT(invoice_item_id) DO UPDATE SET
                  product_id = excluded.product_id,
                  target_lot_key = excluded.target_lot_key,
                  updated_at = excluded.updated_at
                """,
                (invoice_item_id, product_id, int(target_lot_key), now_iso()),
            )
    return {"ok": True, "invoice_item_id": invoice_item_id, "target_lot_key": target_lot_key}


def update_inventory_product(
    product_id: int,
    canonical_name: str,
    sku: str = "",
    base_unit: str = "",
    category: str = "Thực Phẩm Khác",
    sub_group: str = "",
    packing: str = "",
    cost_min: int = 0,
    cost_max: int = 0,
    company_price: float = 0.0,
    retail_price: float = 0.0,
    price_tag: str = "",
    track_stock: int = 1,
    min_stock: float = 0.0,
    sale_price: float = 0.0,
    note: str = "",
) -> dict[str, Any]:
    cname = normalize_nfc(canonical_name).strip()
    if not cname:
        raise ValueError("Tên hàng hóa không được trống.")
    comp_p = float(company_price or sale_price or 0.0)
    ret_p = float(retail_price or 0.0)
    with get_conn() as conn:
        init_inventory_schema(conn)
        conn.execute(
            """
            UPDATE inv_products
            SET sku = ?, canonical_name = ?, normalized_name = ?, base_unit = ?,
                category = ?, sub_group = ?, packing = ?, cost_min = ?, cost_max = ?,
                company_price = ?, retail_price = ?, price_tag = ?,
                track_stock = ?, min_stock = ?, sale_price = ?, note = ?
            WHERE id = ?
            """,
            (
                sku.strip(),
                cname,
                normalize_text(cname),
                _norm_unit(base_unit),
                category.strip() or "Thực Phẩm Khác",
                sub_group.strip(),
                packing.strip(),
                max(0, int(cost_min or 0)),
                max(0, int(cost_max or 0)),
                comp_p,
                ret_p,
                price_tag.strip(),
                1 if track_stock else 0,
                float(min_stock or 0.0),
                float(sale_price or comp_p or 0.0),
                note.strip(),
                product_id,
            ),
        )
    return {"ok": True, "id": product_id}


def create_inventory_product(
    canonical_name: str,
    sku: str = "",
    base_unit: str = "Kg",
    category: str = "Hàng hóa",
    sale_price: float = 0.0,
    min_stock: float = 0.0,
    note: str = "",
) -> dict[str, Any]:
    cname = normalize_nfc(canonical_name).strip()
    if not cname:
        raise ValueError("Tên hàng hóa không được trống.")
    norm = normalize_text(cname)
    unit = _norm_unit(base_unit)
    ts = now_iso()
    with get_conn() as conn:
        init_inventory_schema(conn)
        if not sku.strip():
            cnt = conn.execute("SELECT COUNT(*) FROM inv_products").fetchone()[0] + 1
            sku = f"SP-{cnt:04d}"
        cur = conn.execute(
            """
            INSERT INTO inv_products (sku, canonical_name, normalized_name, base_unit, category, track_stock, min_stock, sale_price, note, created_at)
            VALUES (?, ?, ?, ?, ?, 1, ?, ?, ?, ?)
            """,
            (sku.strip(), cname, norm, unit, category.strip() or "Hàng hóa", float(min_stock or 0.0), float(sale_price or 0.0), note.strip(), ts),
        )
        pid = cur.lastrowid
        conn.execute(
            """
            INSERT OR IGNORE INTO inv_product_aliases (product_id, raw_item_name, normalized_raw, raw_unit, conversion_factor, note, created_at)
            VALUES (?, ?, ?, ?, 1.0, '', ?)
            """,
            (pid, cname, norm, unit, ts),
        )
    return {"ok": True, "id": pid, "sku": sku.strip()}


def list_inventory_receipts(
    direction: str = "purchase",
    year: str = "",
    date_from: str = "",
    date_to: str = "",
) -> list[dict[str, Any]]:
    """List ALL invoice-backed import receipts (purchase) or export receipts (sale), including those missing item details."""
    dir_val = "purchase" if direction == "purchase" else "sale"
    d_sql, d_p = _date_where("i.invoice_date", str(year or "").strip(), str(date_from or "").strip(), str(date_to or "").strip())
    with get_conn() as conn:
        init_inventory_schema(conn)
        rows = conn.execute(
            f"""
            SELECT i.id, i.series, i.invoice_no, i.invoice_date,
                   i.seller_name, i.buyer_name, i.total_amount, i.status,
                   COUNT(it.id) AS item_count,
                   COALESCE(SUM(it.quantity), 0) AS total_qty,
                   COALESCE(GROUP_CONCAT(it.item_name, ' | '), '') AS items_preview
            FROM invoices i
            LEFT JOIN invoice_items it ON it.invoice_id = i.id
            WHERE COALESCE(i.direction, 'sale') = ?
              AND COALESCE(i.ledger_status, 'posted') = 'posted'
              AND {VALID_INV_I_STATUS_SQL}
              {d_sql}
            GROUP BY i.id
            ORDER BY i.invoice_date DESC, i.id DESC
            """,
            [dir_val, *d_p],
        ).fetchall()
        out = []
        for r in rows:
            d = dict(r)
            d["ref"] = f"{d['series']}-{d['invoice_no']}"
            d["partner"] = (d["seller_name"] if dir_val == "purchase" else d["buyer_name"]) or "(Khách lẻ)"
            d["total_qty"] = round(float(d["total_qty"] or 0.0), 3)
            out.append(d)
        return out


def list_inventory_adjustments(
    year: str = "",
    date_from: str = "",
    date_to: str = "",
) -> list[dict[str, Any]]:
    d_sql, d_p = _date_where("a.adj_date", str(year or "").strip(), str(date_from or "").strip(), str(date_to or "").strip())
    with get_conn() as conn:
        init_inventory_schema(conn)
        rows = conn.execute(
            f"""
            SELECT a.*, p.sku, p.canonical_name, p.base_unit
            FROM inv_adjustments a
            JOIN inv_products p ON p.id = a.product_id
            WHERE 1=1 {d_sql}
            ORDER BY a.adj_date DESC, a.id DESC
            """,
            d_p,
        ).fetchall()
        return [dict(r) for r in rows]


def get_supplier_import_history(
    supplier_name: str,
    year: str = "",
    date_from: str = "",
    date_to: str = "",
) -> dict[str, Any]:
    """Return full purchase receipt history (including invoices without item details) and product-level breakdown for a single supplier."""
    sname = (supplier_name or "").strip()
    d_sql, d_p = _date_where("i.invoice_date", str(year or "").strip(), str(date_from or "").strip(), str(date_to or "").strip())
    with get_conn() as conn:
        init_inventory_schema(conn)
        rows = conn.execute(
            f"""
            SELECT i.id AS inv_id, i.series, i.invoice_no, i.invoice_date, i.total_amount,
                   it.id AS item_id, it.item_name, it.unit, it.quantity, it.unit_price, it.tax_rate, it.amount, it.total_amount AS line_total
            FROM invoices i
            LEFT JOIN invoice_items it ON it.invoice_id = i.id
            WHERE COALESCE(i.direction, 'sale') = 'purchase'
              AND COALESCE(i.ledger_status, 'posted') = 'posted'
              AND TRIM(COALESCE(i.seller_name, '')) = ?
              AND {VALID_INV_I_STATUS_SQL}
              {d_sql}
            ORDER BY i.invoice_date DESC, i.id DESC, it.line_no ASC
            """,
            [sname, *d_p],
        ).fetchall()

        receipts_map: dict[int, dict[str, Any]] = {}
        products_map: dict[str, dict[str, Any]] = {}
        missing_items_cnt = 0
        for r in rows:
            inv_id = r["inv_id"]
            if inv_id not in receipts_map:
                receipts_map[inv_id] = {
                    "inv_id": inv_id,
                    "ref": f"{r['series']}-{r['invoice_no']}",
                    "invoice_date": r["invoice_date"],
                    "total_amount": int(r["total_amount"] or 0),
                    "total_qty": 0.0,
                    "items": [],
                }
            if r["item_id"] is None or not (r["item_name"] or "").strip():
                continue
            q = float(r["quantity"] or 0.0)
            lt = int(r["line_total"] or r["amount"] or 0)
            receipts_map[inv_id]["total_qty"] = round(receipts_map[inv_id]["total_qty"] + q, 3)
            receipts_map[inv_id]["items"].append(
                {
                    "item_name": r["item_name"],
                    "unit": _norm_unit(r["unit"]),
                    "quantity": round(q, 3),
                    "unit_price": round(float(r["unit_price"] or 0.0)),
                    "tax_rate": r["tax_rate"] or "",
                    "total_amount": lt,
                }
            )

            pk = normalize_text(r["item_name"])
            if pk not in products_map:
                products_map[pk] = {
                    "item_name": r["item_name"],
                    "unit": _norm_unit(r["unit"]),
                    "receipt_count": 0,
                    "total_qty": 0.0,
                    "total_value": 0,
                    "last_date": r["invoice_date"],
                    "last_price": round(float(r["unit_price"] or 0.0)),
                }
            pm = products_map[pk]
            pm["receipt_count"] += 1
            pm["total_qty"] = round(pm["total_qty"] + q, 3)
            pm["total_value"] += lt

        products_list = sorted(products_map.values(), key=lambda x: -x["total_value"])
        for pm in products_list:
            pm["avg_price"] = round(pm["total_value"] / pm["total_qty"]) if pm["total_qty"] > 0 else pm["last_price"]

        receipts_list = list(receipts_map.values())
        missing_items_cnt = sum(1 for rc in receipts_list if not rc["items"])
        return {
            "supplier_name": sname,
            "receipt_count": len(receipts_list),
            "missing_items_count": missing_items_cnt,
            "total_qty": round(sum(r["total_qty"] for r in receipts_list), 3),
            "total_amount": sum(r["total_amount"] for r in receipts_list),
            "receipts": receipts_list,
            "products": products_list,
        }


def _compute_product_ref_cost(conn, product_id: int) -> int:
    """Compute weighted average import unit cost (falling back to sale price) for a product."""
    aliases = conn.execute(
        "SELECT normalized_raw, conversion_factor FROM inv_product_aliases WHERE product_id = ?",
        (product_id,),
    ).fetchall()
    if not aliases:
        return 0
    fac_map = {a["normalized_raw"]: float(a["conversion_factor"] or 1.0) for a in aliases}
    imp_q = 0.0
    imp_v = 0
    exp_q = 0.0
    exp_v = 0
    for r in conn.execute(
        f"""
        SELECT i.direction, it.item_name, it.quantity, it.amount, it.total_amount
        FROM invoice_items it
        JOIN invoices i ON i.id = it.invoice_id
        WHERE COALESCE(it.item_name, '') != ''
          AND COALESCE(i.ledger_status, 'posted') = 'posted'
          AND {VALID_INV_I_STATUS_SQL}
        """
    ).fetchall():
        fac = fac_map.get(normalize_text(r["item_name"]))
        if fac is None:
            continue
        q = float(r["quantity"] or 0.0) * fac
        v = int(r["amount"] or r["total_amount"] or 0)
        if (r["direction"] or "sale") == "purchase":
            imp_q += q
            imp_v += v
        else:
            exp_q += q
            exp_v += v
    if imp_q > 0 and imp_v > 0:
        return round(imp_v / imp_q)
    if exp_q > 0 and exp_v > 0:
        return round(exp_v / exp_q)
    return 0


def merge_inventory_products(
    source_product_id: int,
    target_product_id: int,
    conversion_factor: float = 1.0,
    force_price_override: bool = False,
) -> dict[str, Any]:
    """Merge source_product into target_product, enforcing cost-price range check unless force_price_override=True."""
    if source_product_id == target_product_id:
        raise ValueError("Không thể gộp cùng 1 mặt hàng.")
    fac = float(conversion_factor or 1.0)
    if fac <= 0:
        raise ValueError("Hệ số quy đổi phải lớn hơn 0.")
    with get_conn() as conn:
        init_inventory_schema(conn)
        src = conn.execute("SELECT * FROM inv_products WHERE id = ?", (source_product_id,)).fetchone()
        tgt = conn.execute("SELECT * FROM inv_products WHERE id = ?", (target_product_id,)).fetchone()
        if not src or not tgt:
            raise ValueError("Không tìm thấy mặt hàng nguồn hoặc đích.")

        src_cost_raw = _compute_product_ref_cost(conn, source_product_id)
        src_cost_adj = round(src_cost_raw / fac) if src_cost_raw > 0 else 0
        tgt_cost = _compute_product_ref_cost(conn, target_product_id)
        cmin = int(tgt["cost_min"] or 0)
        cmax = int(tgt["cost_max"] or 0)
        if cmin <= 0 and cmax <= 0 and tgt_cost > 0:
            cmin = round(tgt_cost * 0.80)
            cmax = round(tgt_cost * 1.20)

        if not force_price_override and src_cost_adj > 0 and (cmin > 0 or cmax > 0):
            out_low = cmin > 0 and src_cost_adj < cmin
            out_high = cmax > 0 and src_cost_adj > cmax
            if out_low or out_high:
                return {
                    "ok": False,
                    "price_mismatch": True,
                    "source_name": src["canonical_name"],
                    "target_name": tgt["canonical_name"],
                    "source_cost": src_cost_adj,
                    "target_cost": tgt_cost,
                    "cost_min": cmin,
                    "cost_max": cmax,
                    "warning": (
                        f"Giá vốn của \"{src['canonical_name']}\" ({src_cost_adj:,} đ) "
                        f"nằm NGOÀI khoảng giá vốn của \"{tgt['canonical_name']}\" "
                        f"({cmin:,} đ – {cmax:,} đ)!"
                    ).replace(",", "."),
                }

        conn.execute(
            "UPDATE inv_product_aliases SET product_id = ?, conversion_factor = conversion_factor * ? WHERE product_id = ?",
            (target_product_id, fac, source_product_id),
        )
        conn.execute(
            "UPDATE inv_adjustments SET product_id = ?, qty_delta = qty_delta * ? WHERE product_id = ?",
            (target_product_id, fac, source_product_id),
        )
        conn.execute("DELETE FROM inv_opening_stock WHERE product_id = ?", (source_product_id,))
        conn.execute("DELETE FROM inv_products WHERE id = ?", (source_product_id,))
    return {"ok": True, "source": src["canonical_name"], "target": tgt["canonical_name"], "conversion_factor": fac}


def unmerge_inventory_alias(alias_id: int) -> dict[str, Any]:
    """Split a merged alias back out into its own standalone inv_products record."""
    with get_conn() as conn:
        init_inventory_schema(conn)
        alias = conn.execute("SELECT * FROM inv_product_aliases WHERE id = ?", (alias_id,)).fetchone()
        if not alias:
            raise ValueError("Không tìm thấy tên hàng cần gỡ gộp.")
        parent_id = alias["product_id"]
        cnt = conn.execute(
            "SELECT COUNT(*) FROM inv_product_aliases WHERE product_id = ?", (parent_id,)
        ).fetchone()[0]
        if cnt <= 1:
            raise ValueError("Mặt hàng này chỉ còn 1 tên duy nhất, không thể gỡ gộp.")
        parent = conn.execute("SELECT * FROM inv_products WHERE id = ?", (parent_id,)).fetchone()
        raw_name = alias["raw_item_name"]
        norm_raw = alias["normalized_raw"]
        is_svc = _is_likely_service_item(raw_name)
        next_sku_num = (conn.execute("SELECT COALESCE(MAX(id), 0) FROM inv_products").fetchone()[0] or 0) + 1
        sku = f"HH-{next_sku_num:04d}" if not is_svc else f"DV-{next_sku_num:04d}"
        unit = alias["raw_unit"] or (parent["base_unit"] if parent else "")
        cur = conn.execute(
            """
            INSERT INTO inv_products (sku, canonical_name, normalized_name, base_unit, category, track_stock, min_stock, note, created_at)
            VALUES (?, ?, ?, ?, ?, ?, 0, '', ?)
            """,
            (
                sku,
                raw_name,
                norm_raw,
                unit,
                "Dịch vụ / Chi phí" if is_svc else (parent["category"] if parent else "Hàng hóa"),
                0 if is_svc else (int(parent["track_stock"]) if parent else 1),
                now_iso(),
            ),
        )
        new_pid = cur.lastrowid
        conn.execute(
            "UPDATE inv_product_aliases SET product_id = ?, conversion_factor = 1.0 WHERE id = ?",
            (new_pid, alias_id),
        )
        # If the parent's canonical_name was the removed alias, rename parent to its first remaining alias
        if parent and normalize_text(parent["canonical_name"]) == norm_raw:
            rem = conn.execute(
                "SELECT raw_item_name, normalized_raw FROM inv_product_aliases WHERE product_id = ? ORDER BY id ASC LIMIT 1",
                (parent_id,),
            ).fetchone()
            if rem:
                conn.execute(
                    "UPDATE inv_products SET canonical_name = ?, normalized_name = ? WHERE id = ?",
                    (rem["raw_item_name"], rem["normalized_raw"], parent_id),
                )
    return {"ok": True, "new_product_id": new_pid, "sku": sku, "raw_item_name": raw_name}


def unmerge_all_inventory_products() -> dict[str, Any]:
    """Split ALL merged product aliases back into individual standalone inv_products so user can re-merge cleanly."""
    split_aliases = 0
    affected_products = 0
    with get_conn() as conn:
        init_inventory_schema(conn)
        prods = conn.execute(
            """
            SELECT p.*, (SELECT COUNT(*) FROM inv_product_aliases a WHERE a.product_id = p.id) AS acnt
            FROM inv_products p
            WHERE (SELECT COUNT(*) FROM inv_product_aliases a WHERE a.product_id = p.id) > 1
            """
        ).fetchall()
        next_sku_num = (conn.execute("SELECT COALESCE(MAX(id), 0) FROM inv_products").fetchone()[0] or 0) + 1
        ts = now_iso()

        for p in prods:
            pid = p["id"]
            aliases = conn.execute(
                "SELECT * FROM inv_product_aliases WHERE product_id = ? ORDER BY id ASC",
                (pid,),
            ).fetchall()
            if len(aliases) <= 1:
                continue
            affected_products += 1
            # Keep the alias matching canonical_name (if present), otherwise the first alias
            p_norm = normalize_text(p["canonical_name"])
            keeper = next((a for a in aliases if a["normalized_raw"] == p_norm), aliases[0])
            conn.execute(
                "UPDATE inv_product_aliases SET conversion_factor = 1.0 WHERE id = ?",
                (keeper["id"],),
            )
            conn.execute(
                "UPDATE inv_products SET canonical_name = ?, normalized_name = ? WHERE id = ?",
                (keeper["raw_item_name"], keeper["normalized_raw"], pid),
            )
            for a in aliases:
                if a["id"] == keeper["id"]:
                    continue
                raw_name = a["raw_item_name"]
                norm_raw = a["normalized_raw"]
                is_svc = _is_likely_service_item(raw_name)
                sku = f"HH-{next_sku_num:04d}" if not is_svc else f"DV-{next_sku_num:04d}"
                next_sku_num += 1
                cat, sub, pack = _classify_frozen_product(raw_name)
                unit = a["raw_unit"] or p["base_unit"] or ""
                cur = conn.execute(
                    """
                    INSERT INTO inv_products (sku, canonical_name, normalized_name, base_unit, category, sub_group, packing, track_stock, min_stock, note, created_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, 0, '', ?)
                    """,
                    (
                        sku,
                        raw_name,
                        norm_raw,
                        unit,
                        cat,
                        sub,
                        pack,
                        0 if is_svc else 1,
                        ts,
                    ),
                )
                new_pid = cur.lastrowid
                conn.execute(
                    "UPDATE inv_product_aliases SET product_id = ?, conversion_factor = 1.0 WHERE id = ?",
                    (new_pid, a["id"]),
                )
                split_aliases += 1

    # Re-seed cost_min / cost_max for newly separated products
    auto_classify_inventory_products(force=False)
    return {
        "ok": True,
        "affected_products": affected_products,
        "split_aliases": split_aliases,
    }


def set_opening_stock(
    product_id: int,
    fiscal_year: str,
    opening_qty: float,
    opening_value: int = 0,
    note: str = "",
) -> dict[str, Any]:
    fy = str(fiscal_year or "2026").strip()
    with get_conn() as conn:
        init_inventory_schema(conn)
        conn.execute(
            """
            INSERT INTO inv_opening_stock (product_id, fiscal_year, opening_qty, opening_value, opening_date, note, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(product_id, fiscal_year) DO UPDATE SET
              opening_qty = excluded.opening_qty,
              opening_value = excluded.opening_value,
              note = excluded.note,
              updated_at = excluded.updated_at
            """,
            (product_id, fy, float(opening_qty or 0.0), int(opening_value or 0), f"{fy}-01-01", note.strip(), now_iso()),
        )
    return {"ok": True}


def add_inventory_adjustment(
    product_id: int,
    adj_date: str,
    adj_type: str,
    qty_delta: float,
    unit_cost: float = 0.0,
    note: str = "",
) -> dict[str, Any]:
    q = float(qty_delta or 0.0)
    uc = float(unit_cost or 0.0)
    tot = int(round(abs(q) * uc)) * (1 if q >= 0 else -1)
    with get_conn() as conn:
        init_inventory_schema(conn)
        cur = conn.execute(
            """
            INSERT INTO inv_adjustments (product_id, adj_date, adj_type, qty_delta, unit_cost, total_value, note, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (product_id, adj_date.strip(), adj_type.strip() or "audit", q, uc, tot, note.strip(), now_iso()),
        )
        return {"ok": True, "id": cur.lastrowid}


def delete_inventory_adjustment(adj_id: int) -> dict[str, Any]:
    with get_conn() as conn:
        init_inventory_schema(conn)
        cur = conn.execute("DELETE FROM inv_adjustments WHERE id = ?", (adj_id,))
        return {"ok": cur.rowcount > 0}


def export_inventory_excel_bytes(
    year: str = "",
    date_from: str = "",
    date_to: str = "",
    include_opening: bool = True,
) -> tuple[bytes, str]:
    data = get_inventory_summary(
        year=year,
        date_from=date_from,
        date_to=date_to,
        include_untracked=False,
        include_opening=include_opening,
    )
    items = data["items"]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tong_Hop_Nhap_Xuat_Ton"

    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="1E3A5F")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    title_font = Font(name="Calibri", size=14, bold=True, color="0F172A")
    data_font = Font(name="Calibri", size=11, color="0F172A")
    neg_font = Font(name="Calibri", size=11, bold=True, color="B91C1C")
    tot_fill = PatternFill("solid", fgColor="EFF6FF")
    tot_font = Font(name="Calibri", size=11, bold=True, color="0F172A")

    period_lbl = f"Từ {date_from} đến {date_to}" if (date_from or date_to) else (f"Năm {year}" if year else "Tất cả thời gian")
    ws["A1"] = f"BÁO CÁO TỔNG HỢP NHẬP – XUẤT – TỒN KHO ({period_lbl})"
    ws["A1"].font = title_font
    ws.merge_cells("A1:L1")
    ws.row_dimensions[1].height = 26

    headers = [
        "STT", "Mã hàng", "Tên hàng hóa chuẩn", "ĐVT",
        "Tồn đầu kỳ (SL)", "Nhập trong kỳ (SL)", "Giá trị Nhập",
        "Xuất trong kỳ (SL)", "Giá trị Xuất", "Điều chỉnh (SL)",
        "Tồn cuối kỳ (SL)", "Giá trị Tồn ước tính",
    ]
    ws.append(headers)
    for ci in range(1, 13):
        c = ws.cell(2, ci)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    ws.row_dimensions[2].height = 28

    for idx, it in enumerate(items, start=1):
        r = idx + 2
        vals = [
            idx, it["sku"], it["canonical_name"], it["base_unit"],
            it["opening_qty"], it["import_qty"], it["import_value"],
            it["export_qty"], it["export_value"], it["adj_qty"],
            it["closing_qty"], it["closing_value"],
        ]
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(r, ci, v)
            c.border = border
            c.font = neg_font if (ci == 11 and it["closing_qty"] < 0) else data_font
            if ci in (5, 6, 8, 10, 11):
                c.number_format = "#,##0.###"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif ci in (7, 9, 12):
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif ci in (1, 2, 4):
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(vertical="center", wrap_text=True)

    tot_r = len(items) + 3
    ws.cell(tot_r, 3, "TỔNG CỘNG")
    for ci in (5, 6, 7, 8, 9, 10, 11, 12):
        col_l = get_column_letter(ci)
        ws.cell(tot_r, ci, f"=SUM({col_l}3:{col_l}{tot_r - 1})" if items else 0)
    for ci in range(1, 13):
        c = ws.cell(tot_r, ci)
        c.fill = tot_fill
        c.font = tot_font
        c.border = border
        if ci in (5, 6, 8, 10, 11):
            c.number_format = "#,##0.###"
            c.alignment = Alignment(horizontal="right", vertical="center")
        elif ci in (7, 9, 12):
            c.number_format = "#,##0"
            c.alignment = Alignment(horizontal="right", vertical="center")

    widths = {1: 7, 2: 12, 3: 44, 4: 10, 5: 15, 6: 16, 7: 18, 8: 16, 9: 18, 10: 15, 11: 16, 12: 20}
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:L{max(2, tot_r - 1)}"

    buf = io.BytesIO()
    wb.save(buf)
    slug = f"Nam_{year}" if year else "Tat_Ca"
    return buf.getvalue(), f"Bao_Cao_Nhap_Xuat_Ton_{slug}.xlsx"


def export_price_list_excel(
    year: str = "",
    category: str = "",
    company_title: str = "BẢNG BÁO GIÁ HÀNG HÓA",
) -> tuple[bytes, str]:
    """Export AMQ-style 3-tier price list Excel grouped by Main Category -> Sub-Group with Company & Retail prices."""
    from datetime import datetime

    summary = get_inventory_summary(year=year, include_untracked=False, include_opening=True)
    items = [it for it in summary["items"] if it.get("category") != "Dịch vụ / Chi phí"]
    if category and category.strip():
        items = [it for it in items if (it.get("category") or "") == category.strip()]

    # Order by MAIN_CATEGORIES then sub_group then canonical_name
    cat_rank = {c: idx for idx, c in enumerate(MAIN_CATEGORIES)}
    items.sort(
        key=lambda x: (
            cat_rank.get(x.get("category") or "", 99),
            (x.get("sub_group") or "ZZZ").lower(),
            (x.get("canonical_name") or "").lower(),
        )
    )

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bang Bao Gia"

    today_str = datetime.now().strftime("%d/%m/%Y")
    thin = Side(style="thin", color="94A3B8")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    navy_fill = PatternFill("solid", fgColor="1E2952")
    cat_fill = PatternFill("solid", fgColor="D1FAE5")
    sub_fill = PatternFill("solid", fgColor="ECFDF5")
    tag_fills = {
        "changed": PatternFill("solid", fgColor="FEF08A"),  # yellow
        "promo": PatternFill("solid", fgColor="F5D0FE"),    # pink/magenta
        "new": PatternFill("solid", fgColor="BAE6FD"),      # light blue
    }

    title_font = Font(name="Calibri", size=14, bold=True, color="0F172A")
    sub_title_font = Font(name="Calibri", size=10, italic=True, color="475569")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    cat_font = Font(name="Calibri", size=11, bold=True, color="064E3B")
    sub_font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    data_font = Font(name="Calibri", size=10, color="0F172A")
    price_font = Font(name="Calibri", size=10, bold=True, color="0F172A")

    ws.merge_cells("A1:I1")
    ws["A1"] = f"{company_title} TẠI NGÀY {today_str}"
    ws["A1"].font = title_font
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:I2")
    ws["A2"] = "Phân loại theo Nhóm hàng → Dòng hàng • Kèm Quy cách đóng gói, Khoảng giá vốn, Giá KH Công ty & Giá KH Cá nhân"
    ws["A2"].font = sub_title_font
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 19

    headers = [
        "DÒNG HÀNG",
        "TÊN HÀNG HÓA",
        "ĐÓNG GÓI",
        "ĐVT",
        "KHOẢNG GIÁ VỐN",
        "GIÁ VỐN BQ",
        "GIÁ KH CÔNG TY",
        "GIÁ KH CÁ NHÂN",
        "TỒN KHO (SL)",
    ]
    ws.append(headers)
    for ci in range(1, 10):
        c = ws.cell(3, ci)
        c.fill = navy_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    ws.row_dimensions[3].height = 26

    row_idx = 4
    # Group by category -> sub_group
    from itertools import groupby
    for cat_name, cat_iter in groupby(items, key=lambda x: x.get("category") or "Thực Phẩm Khác"):
        cat_items = list(cat_iter)
        ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=9)
        cc = ws.cell(row_idx, 1, cat_name.upper())
        cc.fill = cat_fill
        cc.font = cat_font
        cc.alignment = Alignment(horizontal="center", vertical="center")
        for ci in range(1, 10):
            ws.cell(row_idx, ci).border = border
            ws.cell(row_idx, ci).fill = cat_fill
        ws.row_dimensions[row_idx].height = 22
        row_idx += 1

        for sub_name, sub_iter in groupby(cat_items, key=lambda x: x.get("sub_group") or "Khác"):
            sub_items = list(sub_iter)
            start_sub_row = row_idx
            for it in sub_items:
                cmin = int(it.get("cost_min") or 0)
                cmax = int(it.get("cost_max") or 0)
                band_str = f"{cmin:,} – {cmax:,}".replace(",", ".") if (cmin > 0 or cmax > 0) else "—"
                comp_p = round(float(it.get("company_price") or it.get("sale_price") or 0))
                ret_p = round(float(it.get("retail_price") or (round(comp_p * 1.05) if comp_p > 0 else 0)))
                row_vals = [
                    sub_name,
                    it.get("canonical_name") or "",
                    it.get("packing") or "",
                    it.get("base_unit") or "",
                    band_str,
                    int(it.get("avg_unit_cost") or 0),
                    comp_p,
                    ret_p,
                    float(it.get("closing_qty") or 0),
                ]
                tag_fill = tag_fills.get(it.get("price_tag") or "")
                for ci, val in enumerate(row_vals, start=1):
                    cell = ws.cell(row_idx, ci, val)
                    cell.border = border
                    if ci == 1:
                        cell.fill = sub_fill
                        cell.font = sub_font
                        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    else:
                        if tag_fill:
                            cell.fill = tag_fill
                        cell.font = price_font if ci in (7, 8) else data_font
                        if ci in (3, 4, 5):
                            cell.alignment = Alignment(horizontal="center", vertical="center")
                        elif ci in (6, 7, 8):
                            cell.number_format = "#,##0"
                            cell.alignment = Alignment(horizontal="right", vertical="center")
                        elif ci == 9:
                            cell.number_format = "#,##0.###"
                            cell.alignment = Alignment(horizontal="right", vertical="center")
                        else:
                            cell.alignment = Alignment(vertical="center", wrap_text=True)
                ws.row_dimensions[row_idx].height = 20
                row_idx += 1

            end_sub_row = row_idx - 1
            if end_sub_row > start_sub_row:
                ws.merge_cells(start_row=start_sub_row, start_column=1, end_row=end_sub_row, end_column=1)

    widths = {1: 22, 2: 44, 3: 14, 4: 9, 5: 20, 6: 14, 7: 16, 8: 16, 9: 14}
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "A4"

    buf = io.BytesIO()
    wb.save(buf)
    dslug = datetime.now().strftime("%Y%m%d")
    return buf.getvalue(), f"Bang_Bao_Gia_Hang_Hoa_{dslug}.xlsx"
