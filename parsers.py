import csv
import hashlib
import io
import re
from datetime import datetime
from typing import Any
import openpyxl

from db import (
    normalize_nfc,
    normalize_text,
    find_or_create_customer,
    add_or_update_alias,
    apply_exclusion_rules,
    get_company_identity,
    get_conn,
    is_valid_bank_account,
    now_iso,
)


def parse_vn_number(val: Any) -> int:
    if val is None or val == "":
        return 0
    if isinstance(val, (int, float)):
        if val != val:  # NaN
            return 0
        return int(round(val))
    s = str(val).strip().replace(" ", "")
    if not s or s == "-":
        return 0
    # Handle "1.234.567,00" (VN/EU format) vs "1,234,567.00" (US format)
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            # 1.234.567,89
            s = s.replace(".", "").replace(",", ".")
        else:
            # 1,234,567.89
            s = s.replace(",", "")
    elif s.count(".") > 1:
        # 20.097.000
        s = s.replace(".", "")
    elif s.count(",") > 1:
        # 20,097,000
        s = s.replace(",", "")
    elif "," in s:
        # Single comma: if 3 digits after comma -> thousand sep, else decimal
        after = s.split(",")[-1]
        s = s.replace(",", "") if len(after) == 3 else s.replace(",", ".")
    elif "." in s:
        after = s.split(".")[-1]
        if len(after) == 3:
            s = s.replace(".", "")

    try:
        return int(round(float(s)))
    except ValueError:
        digits = re.sub(r"[^\d\-]", "", s)
        return int(digits) if digits else 0


def parse_vn_float(val: Any) -> float:
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        if val != val:
            return 0.0
        return float(val)
    s = str(val).strip().replace(" ", "")
    if not s or s == "-":
        return 0.0
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif s.count(".") > 1:
        s = s.replace(".", "")
    elif s.count(",") > 1:
        s = s.replace(",", "")
    elif "," in s:
        after = s.split(",")[-1]
        s = s.replace(",", "") if len(after) == 3 else s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def format_tax_rate(val: Any) -> str:
    if val is None or val == "":
        return ""
    s = str(val).strip()
    if not s:
        return ""
    if "%" in s or not re.match(r"^\d+(?:[.,]\d+)?$", s):
        return s
    try:
        num = float(s.replace(",", "."))
        if 0 < num < 1:
            pct = round(num * 100, 2)
            return f"{int(pct) if pct == int(pct) else pct}%"
        return f"{int(num) if num == int(num) else num}%"
    except ValueError:
        return s


def parse_vn_date(val: Any) -> str:
    """Convert DD/MM/YYYY or datetime to YYYY-MM-DD."""
    if val is None or val == "":
        return ""
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    s = str(val).strip()
    for fmt in ("%d/%m/%Y", "%d/%m/%Y %H:%M:%S", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d-%m-%Y", "%d-%m-%Y %H:%M:%S"):
        try:
            return datetime.strptime(s[:19], fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    m = re.search(r"(\d{2})[/\-](\d{2})[/\-](\d{4})", s)
    if m:
        return f"{m.group(3)}-{m.group(2)}-{m.group(1)}"
    m2 = re.search(r"(\d{4})[/\-](\d{2})[/\-](\d{2})", s)
    if m2:
        return f"{m2.group(1)}-{m2.group(2)}-{m2.group(3)}"
    return s


def parse_vn_datetime(val: Any) -> str:
    """Convert DD/MM/YYYY HH:MM:SS or datetime to YYYY-MM-DD HH:MM:SS."""
    if val is None or val == "":
        return ""
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d %H:%M:%S")
    s = str(val).strip()
    for fmt in (
        "%d/%m/%Y %H:%M:%S",
        "%d/%m/%Y %H:%M",
        "%d-%m-%Y %H:%M:%S",
        "%d-%m-%Y %H:%M",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%d/%m/%Y",
        "%d-%m-%Y",
    ):
        try:
            return datetime.strptime(s[:19], fmt).strftime("%Y-%m-%d %H:%M:%S")
        except ValueError:
            continue
    d = parse_vn_date(s)
    return (d + " 00:00:00") if d else ""


def clean_counterparty_name(raw_name: str) -> str:
    s = (raw_name or "").strip()
    for prefix in ("VND-TGTT-", "VND-HKD-HKD ", "VND-HKD-HKD-", "VND-HKD-", "VND-"):
        if s.upper().startswith(prefix):
            s = s[len(prefix):].strip()
    return s


def extract_sender_name(raw_counterparty: str, details: str) -> str:
    cp = clean_counterparty_name(raw_counterparty)
    norm_cp = normalize_text(cp)
    details_str = (details or "").strip()

    if "DICH VU DI DONG TRUC TUYEN" in norm_cp or "MOMO" in details_str.upper():
        m = re.search(
            r"(?:\d+\-)?([A-Za-zÀ-ỹ\s]{3,}?)\s+ch\s*uyen\s+tien\s+qua\s+MoMo",
            details_str,
            flags=re.IGNORECASE,
        )
        if m:
            cleaned = re.sub(r"\s+", " ", m.group(1)).strip()
            return cleaned.upper()

    if cp:
        if normalize_text(cp) in ("SACOMBANK", "MB", "VIETCOMBANK", "TECHCOMBANK", "BIDV", "ACB", "AGRIBANK", "VIETINBANK"):
            m_ibft = re.search(
                r"\bIBFT\s+([A-Za-zÀ-ỹ\s]{3,}?)\s+ch\s*uyen\s+tien",
                details_str,
                flags=re.IGNORECASE,
            )
            if m_ibft:
                return re.sub(r"\s+", " ", m_ibft.group(1)).strip().upper()
        return re.sub(r"\s+", " ", cp).strip()

    m = re.search(r"CT\s+tu\s+\d+\s+([A-Z\s]{4,}?)\s+toi\s+\d+", details_str)
    if m:
        return re.sub(r"\s+", " ", m.group(1)).strip()
    return ""


def extract_invoice_refs_from_details(details: str) -> list[str]:
    if not details:
        return []
    refs = []
    for m in re.finditer(r"\b(?:hd|hoadon|hoa\s*don)(?:\s*s[oố])?\s*[:#\-]?\s*(\d{1,8})\b", details, flags=re.IGNORECASE):
        refs.append(m.group(1).lstrip("0") or m.group(1))
    return refs


def is_explicit_no_invoice_note(raw_ref: str) -> bool:
    """Return True if the HÓA ĐƠN column explicitly notes not to issue an invoice (e.g. Marketing)."""
    if not raw_ref:
        return False
    norm = normalize_text(raw_ref)
    if any(k in norm for k in ("KHONG XUAT", "MARKETING", "MKTING", "MAKETING", "TIEN THUA")):
        return True
    if norm in ("MKT", "TM"):
        return True
    return False


def parse_explicit_invoice_tokens(raw_ref: str) -> list[tuple[str, str]]:
    """
    Parse values from an explicit 'HÓA ĐƠN' column in bank statement files.
    Examples:
      '31MTA' -> [('31', 'MTA')]
      '2+3+4MTA' -> [('2', 'MTA'), ('3', 'MTA'), ('4', 'MTA')]
      '3MTK+ 4MTK +489MTA+572MTA' -> [('3', 'MTK'), ('4', 'MTK'), ('489', 'MTA'), ('572', 'MTA')]
      '2677 và 1418 và 2748' -> [('2677', ''), ('1418', ''), ('2748', '')]
      '341+361MTA + 182000 dư hd 15,979,625.0' -> [('341', 'MTA'), ('361', 'MTA')]
      '1404+1511 dư 10.851.013 khách nợ' -> [('1404', ''), ('1511', '')]
      'Tháng 8' -> []
      'Marketing, không xuất hóa đơn' -> []
    """
    if not raw_ref or is_explicit_no_invoice_note(raw_ref):
        return []

    s = str(raw_ref).strip()
    # Strip trailing 'dư ...' or 'khách nợ ...' notes, month mentions, and thousand-formatted money
    s = re.sub(r"\bth[aá]ng\s+\d+\b", " ", s, flags=re.IGNORECASE)
    s = re.sub(r"\bd[uư]\s+\d[\d.,]*.*", " ", s, flags=re.IGNORECASE)
    s = re.sub(r"\b\d{5,}\s*(?:d[uư]|ngh[iì]n|tri[eệ]u)\b.*", " ", s, flags=re.IGNORECASE)
    s = re.sub(r"\b\d{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?\b", " ", s)

    # Split on +, comma, semicolon, newline, backslash, or 'và'/'va'
    parts = re.split(r"[+,;\n\\]+|\bv[aà]\b", s, flags=re.IGNORECASE)
    raw_tokens: list[tuple[str, str]] = []
    for part in parts:
        p = part.strip()
        if not p:
            continue
        norm_p = normalize_text(p)
        if norm_p in ("TM", "CON", "DU", "CON DU", "HD", "MKT"):
            continue
        m = re.search(r"\b0*(\d{1,7})\s*(MTA|MTK|TTK)?\b", p, flags=re.IGNORECASE)
        if m:
            inv_no = m.group(1)
            suffix = (m.group(2) or "").upper()
            raw_tokens.append((inv_no, suffix))

    # Propagate trailing series suffix backwards (e.g. '2+3+4MTA' -> 2:MTA, 3:MTA, 4:MTA)
    last_suffix = ""
    resolved: list[tuple[str, str]] = []
    for inv_no, suffix in reversed(raw_tokens):
        if suffix:
            last_suffix = suffix
            resolved.append((inv_no, suffix))
        elif last_suffix:
            resolved.append((inv_no, last_suffix))
        else:
            resolved.append((inv_no, ""))
    resolved.reverse()
    return resolved


def read_rows_from_bytes(
    filename: str,
    data: bytes,
    sheet_names: list[str] | None = None,
) -> tuple[list[list[str]], list[str]]:
    """Read rows from .xlsx/.xlsm/.xls/.csv safely and fast, supporting explicit sheet selection."""
    ext = (filename or "").lower().rsplit(".", 1)[-1] if "." in (filename or "") else "csv"
    if ext in ("xlsx", "xlsm"):
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
        sheets = list(wb.sheetnames)
        if sheet_names:
            target_sheets = [s for s in sheet_names if s in sheets]
            if not target_sheets:
                target_sheets = [sheets[0]] if sheets else []
        # Smart master-sheet selection to avoid duplicating rows across summary & sub-tabs
        elif "BỎ HĐ BỊ THAY THẾ" in sheets:
            target_sheets = ["BỎ HĐ BỊ THAY THẾ"]
        elif "Cả năm" in sheets:
            target_sheets = ["Cả năm"]
        elif "Thông tin giao dịch" in sheets:
            target_sheets = ["Thông tin giao dịch"]
        else:
            target_sheets = sheets

        rows: list[list[str]] = []
        for sname in target_sheets:
            ws = wb[sname]
            ws.reset_dimensions()
            empty_streak = 0
            has_data = False
            for row in ws.iter_rows(values_only=True):
                cleaned = ["" if c is None else normalize_nfc(c) for c in row]
                if any(cleaned):
                    has_data = True
                    empty_streak = 0
                    rows.append(cleaned)
                else:
                    empty_streak += 1
                    if has_data and empty_streak > 150:
                        break
        wb.close()
        return rows, sheets
    elif ext == "xls":
        import pandas as pd
        try:
            xl = pd.ExcelFile(io.BytesIO(data))
            sheets = list(xl.sheet_names)
            target_sheets = [s for s in (sheet_names or sheets) if s in sheets] or sheets
            rows = []
            for sheet in target_sheets:
                df = xl.parse(sheet, header=None, dtype=str).fillna("")
                rows.extend([[normalize_nfc(c) for c in r] for r in df.values.tolist()])
            return rows, sheets
        except Exception:
            # Fallback if bank exported an HTML table saved with .xls extension
            tables = pd.read_html(io.BytesIO(data))
            rows = []
            for df in tables:
                df = df.fillna("").astype(str)
                rows.append([normalize_nfc(c) for c in df.columns.tolist()])
                rows.extend([[normalize_nfc(c) for c in r] for r in df.values.tolist()])
            return rows, ["HTMLTable"]
    else:
        text = None
        for enc in ("utf-8-sig", "utf-8", "cp1258", "latin-1"):
            try:
                text = data.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            text = data.decode("utf-8", errors="replace")
        # Auto-detect delimiter (, or ; or \t)
        sample = "\n".join(text.splitlines()[:20])
        delim = ";" if sample.count(";") > sample.count(",") else ("\t" if sample.count("\t") > sample.count(",") else ",")
        reader = csv.reader(io.StringIO(text), delimiter=delim)
        return [[normalize_nfc(c) for c in row] for row in reader], ["CSV"]


def _col_map(header: list[str]) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for idx, cell in enumerate(header):
        norm = normalize_text(str(cell).replace("\n", " "))
        if norm and norm not in mapping:
            mapping[norm] = idx
    return mapping


def _find_col(cmap: dict[str, int], *candidates: str) -> int | None:
    for cand in candidates:
        nc = normalize_text(cand)
        if nc in cmap:
            return cmap[nc]
    for cand in candidates:
        nc = normalize_text(cand)
        for k, idx in cmap.items():
            if nc in k:
                return idx
    return None


def _is_invoice_header(row: list[str]) -> bool:
    cells = [normalize_text(str(c).replace("\n", " ")) for c in row]
    joined = " | ".join(cells)
    has_inv_no = any(k in joined for k in ("SO HOA DON", "SO HD", "INVOICE NO", "SO H D"))
    has_amount = any(
        k in joined
        for k in (
            "TONG TIEN THANH TOAN",
            "TONG CONG TIEN THANH TOAN",
            "TONG THANH TOAN",
            "TONG TIEN HANG",
            "TONG TIEN",
            "THANH TIEN",
            "KY HIEU HOA DON",
            "KY HIEU",
        )
    )
    return has_inv_no and has_amount


def _is_bank_header(row: list[str]) -> bool:
    cells = [normalize_text(str(c).replace("\n", " ")) for c in row]
    joined = " | ".join(cells)
    has_date = any(k in joined for k in ("NGAY GIAO DICH", "NGAY HACH TOAN", "NGAY GD", "TRANSACTION DATE", "POSTING DATE", "NGAY"))
    has_credit_or_amt = any(
        k in joined
        for k in ("PHAT SINH CO", "GHI CO", "SO TIEN CO", "TIEN VAO", "CREDIT", "PHAT SINH", "SO TIEN")
    )
    has_details_or_ref = any(
        k in joined
        for k in ("SO BUT TOAN", "TRANSACTION NO", "NOI DUNG", "DIEN GIAI", "DETAILS", "DESCRIPTION", "MA GIAO DICH")
    )
    # Distinguish from invoice header
    if "SO HOA DON" in joined or "KY HIEU HOA DON" in joined:
        return False
    return has_date and has_credit_or_amt and has_details_or_ref


def _is_cust_company_alias_header(row: list[str]) -> bool:
    cells = [normalize_text(str(c).replace("\n", " ")) for c in row]
    joined = " | ".join(cells)
    return ("CONG TY CHUAN" in joined or "TEN CHUAN" in joined) and (
        "CHUYEN KHOAN" in joined or "TAI KHOAN" in joined or "NGAN HANG" in joined
    )


def _is_cust_personal_header(row: list[str]) -> bool:
    cells = [normalize_text(str(c).replace("\n", " ")) for c in row]
    joined = " | ".join(cells)
    return "STT" in cells and "TEN" in cells and "PHAN LOAI" in joined


def _enrich_generic_headers(prev_row: list[str], curr_row: list[str]) -> list[str]:
    """If curr_row has generic subheaders like 'Tên', 'MST', 'Nợ', 'Có', prefix from prev_row if available."""
    generic = {"TEN", "MST", "MA SO THUE", "DIA CHI", "NO", "CO", "SO TIEN"}
    out = []
    last_parent = ""
    for i, c in enumerate(curr_row):
        cs = str(c).strip()
        p = str(prev_row[i]).strip() if i < len(prev_row) else ""
        if p:
            last_parent = p
        if normalize_text(cs) in generic and last_parent and normalize_text(last_parent) != normalize_text(cs):
            out.append(f"{last_parent} {cs}".strip())
        else:
            out.append(cs)
    return out


def _build_inv_cols(header: list[str]) -> dict[str, int | None]:
    cmap = _col_map(header)
    tax_amt_col = _find_col(cmap, "TONG TIEN THUE", "THUE GTGT", "TIEN THUE")
    total_col = _find_col(
        cmap,
        "TONG TIEN THANH TOAN",
        "TONG CONG TIEN THANH TOAN",
        "TONG THANH TOAN",
        "TONG TIEN",
        "THANH TIEN",
    )
    item_amount_col = _find_col(cmap, "THANH TIEN CHUA THUE", "THANH TIEN")
    if item_amount_col == total_col:
        item_amount_col = None
    item_tax_col = _find_col(cmap, "TIEN THUE", "THUE GTGT HANG HOA")
    if item_tax_col == tax_amt_col:
        item_tax_col = None

    return {
        "series": _find_col(cmap, "KY HIEU HOA DON", "KY HIEU HD", "KY HIEU", "SERI"),
        "invoice_no": _find_col(cmap, "SO HOA DON", "SO HD", "INVOICE NO", "SO H D"),
        "invoice_date": _find_col(cmap, "NGAY LAP", "NGAY HOA DON", "NGAY HD", "NGAY XUAT", "NGAY"),
        "seller_tax": _find_col(cmap, "MST NGUOI BAN", "MA SO THUE NGUOI BAN", "MST NCC"),
        "seller_name": _find_col(cmap, "TEN NGUOI BAN", "TEN DON VI BAN", "NHA CUNG CAP", "NCC"),
        "buyer_tax": _find_col(cmap, "MST NGUOI MUA", "MA SO THUE NGUOI MUA", "NGUOI MUA MST", "MA SO THUE", "MST"),
        "buyer_name": _find_col(cmap, "TEN NGUOI MUA", "NGUOI MUA TEN", "TEN DON VI MUA", "TEN KHACH HANG", "KHACH HANG", "NGUOI MUA", "DON VI MUA"),
        "party_name": _find_col(cmap, "TEN NGUOI BAN MUA", "NGUOI BAN MUA"),
        "party_tax": _find_col(cmap, "MST", "MA SO THUE"),
        "buyer_addr": _find_col(cmap, "DIA CHI NGUOI MUA", "DIA CHI"),
        "buyer_cccd": _find_col(cmap, "CAN CUOC CONG DAN", "CCCD"),
        "before_tax": _find_col(cmap, "TONG TIEN CHUA THUE", "TIEN CHUA THUE", "GIA TRI CHUA THUE", "TIEN HANG", "DOANH THU CHUA THUE"),
        "tax_amt": tax_amt_col,
        "discount": _find_col(cmap, "TONG TIEN CHIET KHAU", "CHIET KHAU"),
        "total": total_col,
        "status": _find_col(cmap, "TRANG THAI HOA DON", "TRANG THAI", "TINH TRANG"),
        "check_res": _find_col(cmap, "KET QUA KIEM TRA"),
        "item_nature": _find_col(cmap, "TINH CHAT"),
        "item_name": _find_col(
            cmap,
            "TEN HANG HOA DICH VU",
            "TEN HANG HOA",
            "TEN HANG",
            "MAT HANG",
            "DIEN GIAI HANG HOA",
            "TEN SAN PHAM",
            "SAN PHAM",
            "MO TA HANG HOA",
            "NOI DUNG HANG HOA",
            "HANG HOA",
        ),
        "item_unit": _find_col(cmap, "DON VI TINH", "DVT"),
        "item_qty": _find_col(cmap, "SO LUONG", "SL"),
        "item_price": _find_col(cmap, "DON GIA"),
        "item_tax_rate": _find_col(cmap, "THUE SUAT"),
        "item_amount": item_amount_col,
        "item_tax_amt": item_tax_col,
    }


def _build_bank_cols(header: list[str]) -> dict[str, int | None]:
    cmap = _col_map(header)
    return {
        "tx_dt": _find_col(cmap, "NGAY GIAO DICH", "TRANSACTION DATE", "NGAY GD", "NGAY GIO", "NGAY"),
        "acc_dt": _find_col(cmap, "NGAY HACH TOAN", "ACCOUNTING DATE", "POSTING DATE"),
        "tx_no": _find_col(cmap, "SO BUT TOAN", "TRANSACTION NO", "MA GIAO DICH", "SO GIAO DICH", "SO GD", "SO THAM CHIEU", "REF"),
        "debit": _find_col(cmap, "PHAT SINH NO", "GHI NO", "SO TIEN NO", "TIEN RA", "DEBIT"),
        "credit": _find_col(cmap, "PHAT SINH CO", "GHI CO", "SO TIEN CO", "TIEN VAO", "CREDIT", "SO TIEN"),
        "details": _find_col(cmap, "NOI DUNG", "DIEN GIAI", "DETAILS", "DESCRIPTION", "MO TA"),
        "counterparty": _find_col(
            cmap,
            "DON VI THU HUONG",
            "BENEFICIARY",
            "TEN NGUOI CHUYEN",
            "NGUOI CHUYEN",
            "DOI TAC",
            "TEN TAI KHOAN DOI UNG",
            "APPLICANT",
        ),
        "account": _find_col(cmap, "TAI KHOAN DOI UNG", "SO TAI KHOAN", "TAI KHOAN", "ACCOUNT"),
        "bank": _find_col(cmap, "NGAN HANG DOI TAC", "REMITTER BANK", "NGAN HANG"),
        "explicit_invoice": _find_col(cmap, "HOA DON", "SO HOA DON", "SO HD"),
        "note": _find_col(cmap, "GHI CHU", "NOTE"),
    }


def parse_rows_with_explicit_mapping(
    rows: list[list[str]],
    doc_type: str,
    header_row_idx: int,
    col_map: dict[str, int | None],
) -> dict[str, Any]:
    """Parse rows using a user-confirmed header row index and column mapping."""
    invoices_parsed: list[dict[str, Any]] = []
    inv_group_map: dict[tuple[str, str, str], dict[str, Any]] = {}
    inv_fallback_map: dict[tuple[str, str, str], dict[str, Any]] = {}
    bank_parsed: list[dict[str, Any]] = []
    last_inv: dict[str, Any] | None = None

    auto_inv_cols: dict[str, int | None] = {}
    if doc_type in ("invoice", "invoice_sale", "invoice_purchase") and 0 <= header_row_idx < len(rows):
        hdr_row = rows[header_row_idx]
        prev_hdr = rows[header_row_idx - 1] if header_row_idx > 0 else []
        enriched_hdr = _enrich_generic_headers(prev_hdr, hdr_row) if prev_hdr else hdr_row
        auto_inv_cols = _build_inv_cols(enriched_hdr)

    for row in rows[header_row_idx + 1 :]:
        if not any(str(c).strip() for c in row):
            continue

        def get_cell(key: str) -> str:
            idx = col_map.get(key)
            if idx is None or idx < 0 or idx >= len(row):
                return ""
            return str(row[idx]).strip()

        def get_auto_inv_cell(key: str) -> str:
            idx = col_map.get(key)
            if idx is None:
                idx = auto_inv_cols.get(key)
            if idx is None or idx < 0 or idx >= len(row):
                return ""
            return str(row[idx]).strip()

        joined_norm = normalize_text(" ".join(str(c) for c in row))
        if doc_type in ("invoice", "invoice_sale", "invoice_purchase"):
            if "SO PHU CHI TIET" in joined_norm or "ACCOUNT STATEMENT" in joined_norm or "TONG CONG" in joined_norm[:20]:
                continue

            item_name = get_auto_inv_cell("item_name")
            item_obj = None
            if item_name and "TONG CONG" not in normalize_text(item_name):
                it_amt = parse_vn_number(get_auto_inv_cell("item_amount"))
                it_tax = parse_vn_number(get_auto_inv_cell("item_tax_amt"))
                it_qty = parse_vn_float(get_auto_inv_cell("item_qty"))
                it_price = parse_vn_float(get_auto_inv_cell("item_price"))
                if it_amt == 0 and it_qty > 0 and it_price > 0:
                    it_amt = int(round(it_qty * it_price))
                item_obj = {
                    "item_nature": get_auto_inv_cell("item_nature"),
                    "item_name": item_name,
                    "unit": get_auto_inv_cell("item_unit"),
                    "quantity": it_qty,
                    "unit_price": it_price,
                    "tax_rate": format_tax_rate(get_auto_inv_cell("item_tax_rate")),
                    "amount": it_amt,
                    "tax_amount": it_tax,
                    "total_amount": it_amt + it_tax,
                }

            inv_no_raw = get_cell("invoice_no")
            if not inv_no_raw:
                if (
                    last_inv is not None
                    and item_obj is not None
                    and "TONG CONG" not in joined_norm
                    and "NGUOI LAP BIEU" not in joined_norm
                ):
                    last_inv["items"].append(item_obj)
                continue
            m_no = re.search(r"(\d+)\s*$", inv_no_raw)
            if not m_no:
                m_no = re.search(r"(\d+)", inv_no_raw)
            if not m_no:
                continue
            inv_no = m_no.group(1).lstrip("0") or m_no.group(1)
            series = get_cell("series") or get_auto_inv_cell("series") or "DEFAULT"
            total = parse_vn_number(get_cell("total"))
            before_tax = parse_vn_number(get_auto_inv_cell("before_tax"))
            tax_amt = parse_vn_number(get_auto_inv_cell("tax_amt"))
            discount_amt = parse_vn_number(get_auto_inv_cell("discount"))
            inv_date = parse_vn_date(get_cell("invoice_date"))
            if total == 0 and not inv_date:
                if (
                    last_inv is not None
                    and item_obj is not None
                    and "TONG CONG" not in joined_norm
                    and "NGUOI LAP BIEU" not in joined_norm
                ):
                    last_inv["items"].append(item_obj)
                continue
            s_tax = get_cell("seller_tax") or get_auto_inv_cell("seller_tax")
            s_name = get_cell("seller_name") or get_auto_inv_cell("seller_name")
            b_tax = get_cell("buyer_tax") or get_auto_inv_cell("buyer_tax")
            b_name = get_cell("buyer_name") or get_auto_inv_cell("buyer_name")
            status_val = get_cell("status") or get_auto_inv_cell("status")

            tax_key = s_tax or b_tax
            name_key = normalize_text(s_name or b_name)
            gkey = (series, inv_no, tax_key)
            fkey = (series, inv_no, name_key)
            existing_grp = inv_group_map.get(gkey)
            if existing_grp is None and not tax_key and name_key:
                existing_grp = inv_fallback_map.get(fkey)
            if existing_grp is not None:
                if existing_grp["total_amount"] == 0 and total != 0:
                    existing_grp["total_amount"] = total
                if existing_grp["amount_before_tax"] == 0 and before_tax != 0:
                    existing_grp["amount_before_tax"] = before_tax
                if existing_grp["tax_amount"] == 0 and tax_amt != 0:
                    existing_grp["tax_amount"] = tax_amt
                if existing_grp["discount_amount"] == 0 and discount_amt != 0:
                    existing_grp["discount_amount"] = discount_amt
                if (not existing_grp["status"] or existing_grp["status"] == "Hóa đơn mới") and status_val:
                    existing_grp["status"] = status_val
                if item_obj:
                    existing_grp["items"].append(item_obj)
                last_inv = existing_grp
            else:
                rec_inv = {
                    "series": series,
                    "invoice_no": inv_no,
                    "invoice_date": inv_date,
                    "seller_tax_code": s_tax,
                    "seller_name": s_name,
                    "buyer_tax_code": b_tax,
                    "buyer_name": b_name,
                    "buyer_address": get_auto_inv_cell("buyer_addr"),
                    "buyer_cccd": get_auto_inv_cell("buyer_cccd"),
                    "amount_before_tax": before_tax,
                    "tax_amount": tax_amt,
                    "discount_amount": discount_amt,
                    "total_amount": total,
                    "status": status_val or "Hóa đơn mới",
                    "check_result": get_auto_inv_cell("check_res"),
                    "items": [item_obj] if item_obj else [],
                }
                inv_group_map[gkey] = rec_inv
                if name_key and fkey not in inv_fallback_map:
                    inv_fallback_map[fkey] = rec_inv
                invoices_parsed.append(rec_inv)
                last_inv = rec_inv
        elif doc_type == "bank":
            if "TONG PHAT SINH" in joined_norm or "SO DU CUOI KY" in joined_norm or "CHUNG TU NAY DUOC XUAT TU DONG" in joined_norm:
                continue
            tx_dt_raw = get_cell("tx_dt") or get_cell("acc_dt")
            tx_datetime = parse_vn_datetime(tx_dt_raw)
            if not tx_datetime or not re.match(r"^\d{4}-\d{2}-\d{2}", tx_datetime):
                continue
            debit = parse_vn_number(get_cell("debit"))
            credit = parse_vn_number(get_cell("credit"))
            if debit == 0 and credit == 0:
                continue
            details = get_cell("details")
            raw_cp = get_cell("counterparty")
            acc = get_cell("account")
            if acc and not is_valid_bank_account(acc):
                acc = ""
            bank_name = get_cell("bank")
            tx_no = get_cell("tx_no")
            if not tx_no:
                sig = f"{tx_datetime}|{debit}|{credit}|{details}|{raw_cp}|{acc}"
                tx_no = "AUTO-" + hashlib.md5(sig.encode("utf-8")).hexdigest()[:12].upper()
            tx_date = tx_datetime[:10]
            acc_date = parse_vn_date(get_cell("acc_dt")) or tx_date
            extracted_sender = extract_sender_name(raw_cp, details)
            explicit_ref = get_cell("explicit_invoice")
            row_note = get_cell("note")

            if debit > 0 and credit == 0:
                tx_category = "debit_expense"
            elif (re.match(r"^NT\-", details.strip(), flags=re.IGNORECASE) and not raw_cp) or (
                normalize_text(details).startswith("NOP TIEN VAO TK") and not explicit_ref
            ):
                tx_category = "cash_deposit"
            elif is_explicit_no_invoice_note(explicit_ref):
                tx_category = "ignored"
                if not row_note:
                    row_note = explicit_ref
            else:
                tx_category = "sale_inflow"

            bank_parsed.append(
                {
                    "tx_no": tx_no,
                    "tx_datetime": tx_datetime,
                    "tx_date": tx_date,
                    "accounting_date": acc_date,
                    "debit_amount": debit,
                    "credit_amount": credit,
                    "details": details,
                    "raw_counterparty": raw_cp,
                    "extracted_sender": extracted_sender,
                    "counterparty_account": acc,
                    "counterparty_bank": bank_name,
                    "tx_category": tx_category,
                    "explicit_invoice_ref": explicit_ref,
                    "note": row_note,
                }
            )

    return {"invoices": invoices_parsed, "bank_transactions": bank_parsed}


def parse_uploaded_file(filename: str, data: bytes) -> dict[str, Any]:
    rows, sheets = read_rows_from_bytes(filename, data)
    invoices_parsed: list[dict[str, Any]] = []
    inv_group_map: dict[tuple[str, str, str], dict[str, Any]] = {}
    inv_fallback_map: dict[tuple[str, str, str], dict[str, Any]] = {}
    bank_parsed: list[dict[str, Any]] = []

    mode = None  # None | 'invoice' | 'bank' | 'cust_company' | 'cust_personal'
    inv_cols: dict[str, int | None] = {}
    bank_cols: dict[str, int | None] = {}
    cust_cols: dict[str, int | None] = {}
    customer_mappings_parsed: list[dict[str, str]] = []
    last_inv: dict[str, Any] | None = None

    for idx, row in enumerate(rows):
        if not any(str(c).strip() for c in row):
            continue

        prev_row = rows[idx - 1] if idx > 0 else []
        enriched_row = _enrich_generic_headers(prev_row, row) if prev_row else row

        if _is_invoice_header(row):
            mode = "invoice"
            inv_cols = _build_inv_cols(enriched_row)
            last_inv = None
            continue

        if _is_bank_header(row):
            mode = "bank"
            bank_cols = _build_bank_cols(enriched_row)
            last_inv = None
            continue

        if _is_cust_company_alias_header(row):
            mode = "cust_company"
            cmap = _col_map(row)
            cust_cols = {
                "canonical": _find_col(cmap, "TEN HKD CONG TY CHUAN", "TEN CHUAN", "CONG TY CHUAN"),
                "alias": _find_col(cmap, "TEN CA NHAN TAI KHOAN CHUYEN KHOAN", "CHUYEN KHOAN THUC TE", "TEN NGAN HANG"),
                "note": _find_col(cmap, "GHI CHU", "NOTE"),
            }
            continue

        if _is_cust_personal_header(row):
            mode = "cust_personal"
            cmap = _col_map(row)
            cust_cols = {
                "canonical": _find_col(cmap, "TEN"),
                "category": _find_col(cmap, "PHAN LOAI"),
                "note": _find_col(cmap, "GHI CHU", "NOTE"),
            }
            continue

        def get_cell(cols_map: dict[str, int | None], key: str) -> str:
            cidx = cols_map.get(key)
            if cidx is None or cidx >= len(row):
                return ""
            return str(row[cidx]).strip()

        if mode == "invoice":
            joined_norm = normalize_text(" ".join(str(c) for c in row))
            if "SO PHU CHI TIET" in joined_norm or "ACCOUNT STATEMENT" in joined_norm:
                mode = None
                last_inv = None
                continue

            item_name = get_cell(inv_cols, "item_name")
            item_obj = None
            if item_name and "TONG CONG" not in normalize_text(item_name):
                it_amt = parse_vn_number(get_cell(inv_cols, "item_amount"))
                it_tax = parse_vn_number(get_cell(inv_cols, "item_tax_amt"))
                it_qty = parse_vn_float(get_cell(inv_cols, "item_qty"))
                it_price = parse_vn_float(get_cell(inv_cols, "item_price"))
                if it_amt == 0 and it_qty > 0 and it_price > 0:
                    it_amt = int(round(it_qty * it_price))
                item_obj = {
                    "item_nature": get_cell(inv_cols, "item_nature"),
                    "item_name": item_name,
                    "unit": get_cell(inv_cols, "item_unit"),
                    "quantity": it_qty,
                    "unit_price": it_price,
                    "tax_rate": format_tax_rate(get_cell(inv_cols, "item_tax_rate")),
                    "amount": it_amt,
                    "tax_amount": it_tax,
                    "total_amount": it_amt + it_tax,
                }

            inv_no_raw = get_cell(inv_cols, "invoice_no")
            if not inv_no_raw:
                # Continuation line item where invoice header columns (STT..Trạng thái) are blank -> attach to previous invoice
                if (
                    last_inv is not None
                    and item_obj is not None
                    and "TONG CONG" not in joined_norm
                    and "NGUOI LAP BIEU" not in joined_norm
                ):
                    last_inv["items"].append(item_obj)
                continue
            m_no = re.search(r"^\s*0*(\d+)\s*$", inv_no_raw)
            if not m_no:
                continue
            inv_no = m_no.group(1)
            series = get_cell(inv_cols, "series") or "DEFAULT"
            inv_date = parse_vn_date(get_cell(inv_cols, "invoice_date"))
            total = parse_vn_number(get_cell(inv_cols, "total"))
            before_tax = parse_vn_number(get_cell(inv_cols, "before_tax"))
            tax_amt = parse_vn_number(get_cell(inv_cols, "tax_amt"))
            discount_amt = parse_vn_number(get_cell(inv_cols, "discount"))
            s_tax = get_cell(inv_cols, "seller_tax")
            s_name = get_cell(inv_cols, "seller_name")
            b_tax = get_cell(inv_cols, "buyer_tax")
            b_name = get_cell(inv_cols, "buyer_name")
            p_name = get_cell(inv_cols, "party_name")
            p_tax = get_cell(inv_cols, "party_tax")
            status_val = get_cell(inv_cols, "status")

            tax_key = s_tax or p_tax or b_tax
            name_key = normalize_text(p_name or s_name or b_name)
            gkey = (series, inv_no, tax_key)
            fkey = (series, inv_no, name_key)
            existing_grp = inv_group_map.get(gkey)
            if existing_grp is None and not tax_key and name_key:
                existing_grp = inv_fallback_map.get(fkey)
            if existing_grp is not None:
                if existing_grp["total_amount"] == 0 and total != 0:
                    existing_grp["total_amount"] = total
                if existing_grp["amount_before_tax"] == 0 and before_tax != 0:
                    existing_grp["amount_before_tax"] = before_tax
                if existing_grp["tax_amount"] == 0 and tax_amt != 0:
                    existing_grp["tax_amount"] = tax_amt
                if existing_grp["discount_amount"] == 0 and discount_amt != 0:
                    existing_grp["discount_amount"] = discount_amt
                if (not existing_grp["status"] or existing_grp["status"] == "Hóa đơn mới") and status_val:
                    existing_grp["status"] = status_val
                if item_obj:
                    existing_grp["items"].append(item_obj)
                last_inv = existing_grp
            else:
                rec_inv = {
                    "series": series,
                    "invoice_no": inv_no,
                    "invoice_date": inv_date,
                    "seller_tax_code": s_tax,
                    "seller_name": s_name,
                    "buyer_tax_code": b_tax,
                    "buyer_name": b_name,
                    "party_name": p_name,
                    "party_tax": p_tax,
                    "buyer_address": get_cell(inv_cols, "buyer_addr"),
                    "buyer_cccd": get_cell(inv_cols, "buyer_cccd"),
                    "amount_before_tax": before_tax,
                    "tax_amount": tax_amt,
                    "discount_amount": discount_amt,
                    "total_amount": total,
                    "status": status_val or "Hóa đơn mới",
                    "check_result": get_cell(inv_cols, "check_res"),
                    "items": [item_obj] if item_obj else [],
                }
                inv_group_map[gkey] = rec_inv
                if name_key and fkey not in inv_fallback_map:
                    inv_fallback_map[fkey] = rec_inv
                invoices_parsed.append(rec_inv)
                last_inv = rec_inv

        elif mode == "bank":
            joined_norm = normalize_text(" ".join(str(c) for c in row))
            if (
                "TONG PHAT SINH" in joined_norm
                or "SO DU CUOI KY" in joined_norm
                or "CHUNG TU NAY DUOC XUAT TU DONG" in joined_norm
            ):
                # Keep mode='bank' so stacked monthly statements without repeated headers continue parsing
                continue
            tx_dt_raw = get_cell(bank_cols, "tx_dt") or get_cell(bank_cols, "acc_dt")
            tx_datetime = parse_vn_datetime(tx_dt_raw)
            if not tx_datetime or not re.match(r"^\d{4}-\d{2}-\d{2}", tx_datetime):
                continue
            debit = parse_vn_number(get_cell(bank_cols, "debit"))
            credit = parse_vn_number(get_cell(bank_cols, "credit"))
            if debit == 0 and credit == 0:
                continue
            details = get_cell(bank_cols, "details")
            raw_cp = get_cell(bank_cols, "counterparty")
            acc = get_cell(bank_cols, "account")
            if acc and not is_valid_bank_account(acc):
                acc = ""
            bank_name = get_cell(bank_cols, "bank")
            tx_no = get_cell(bank_cols, "tx_no")
            if not tx_no:
                sig = f"{tx_datetime}|{debit}|{credit}|{details}|{raw_cp}|{acc}"
                tx_no = "AUTO-" + hashlib.md5(sig.encode("utf-8")).hexdigest()[:12].upper()
            tx_date = tx_datetime[:10]
            acc_date = parse_vn_date(get_cell(bank_cols, "acc_dt")) or tx_date
            extracted_sender = extract_sender_name(raw_cp, details)
            explicit_ref = get_cell(bank_cols, "explicit_invoice")
            row_note = get_cell(bank_cols, "note")

            if debit > 0 and credit == 0:
                tx_category = "debit_expense"
            elif (re.match(r"^NT\-", details.strip(), flags=re.IGNORECASE) and not raw_cp) or (
                normalize_text(details).startswith("NOP TIEN VAO TK") and not explicit_ref
            ):
                tx_category = "cash_deposit"
            elif is_explicit_no_invoice_note(explicit_ref):
                tx_category = "ignored"
                if not row_note:
                    row_note = explicit_ref
            else:
                tx_category = "sale_inflow"

            bank_parsed.append(
                {
                    "tx_no": tx_no,
                    "tx_datetime": tx_datetime,
                    "tx_date": tx_date,
                    "accounting_date": acc_date,
                    "debit_amount": debit,
                    "credit_amount": credit,
                    "details": details,
                    "raw_counterparty": raw_cp,
                    "extracted_sender": extracted_sender,
                    "counterparty_account": acc,
                    "counterparty_bank": bank_name,
                    "tx_category": tx_category,
                    "explicit_invoice_ref": explicit_ref,
                    "note": row_note,
                }
            )

        elif mode == "cust_company":
            cname = get_cell(cust_cols, "canonical")
            aname = get_cell(cust_cols, "alias")
            note = get_cell(cust_cols, "note")
            norm_c = normalize_text(cname)
            joined_c = normalize_text(" ".join(str(c) for c in row))
            if "DANH SACH CA NHAN LE" in joined_c or "TEN CA NHAN LE" in joined_c or "GOP TRUOC 01 07" in joined_c:
                mode = None
                continue
            if not cname or "TONG CONG" in norm_c or "CHI TIET TUNG" in norm_c:
                continue
            customer_mappings_parsed.append(
                {
                    "canonical_name": cname,
                    "customer_type": "HKD / Công ty",
                    "alias_name": aname,
                    "note": note,
                }
            )

        elif mode == "cust_personal":
            cname = get_cell(cust_cols, "canonical")
            cat = get_cell(cust_cols, "category") or "Cá nhân"
            note = get_cell(cust_cols, "note")
            norm_c = normalize_text(cname)
            if not cname or norm_c.startswith("TONG CONG") or "DANH SACH KHACH HANG" in norm_c:
                continue
            customer_mappings_parsed.append(
                {
                    "canonical_name": cname,
                    "customer_type": cat,
                    "alias_name": cname,
                    "note": note,
                }
            )

    preview_rows = []
    for ridx, r in enumerate(rows[:35]):
        if any(str(c).strip() for c in r):
            preview_rows.append({"row_index": ridx, "cells": [str(c) for c in r[:20]]})
        if len(preview_rows) >= 20:
            break

    return {
        "invoices": invoices_parsed,
        "bank_transactions": bank_parsed,
        "customer_mappings": customer_mappings_parsed,
        "sheets": sheets,
        "total_rows": len(rows),
        "preview_rows": preview_rows,
    }


def _detect_invoice_direction(inv: dict[str, Any], filename: str, my_tax: str, my_name: str, force_direction: str) -> str:
    if force_direction in ("sale", "purchase"):
        return force_direction
    stax = (inv.get("seller_tax_code") or "").strip().lstrip("0")
    btax = (inv.get("buyer_tax_code") or "").strip().lstrip("0")
    mtax = (my_tax or "").strip().lstrip("0")
    if mtax:
        if stax == mtax:
            return "sale"
        if btax == mtax:
            return "purchase"
        if stax and stax != mtax:
            return "purchase"
    if my_name:
        mn = normalize_text(my_name)
        sn = normalize_text(inv.get("seller_name") or "")
        bn = normalize_text(inv.get("buyer_name") or "")
        if mn and sn and (mn in sn or sn in mn):
            return "sale"
        if mn and bn and (mn in bn or bn in mn):
            return "purchase"
    fn = normalize_text(filename)
    if any(k in fn for k in ("MUA VAO", "DAU VAO", "NHA CUNG CAP", "NCC")):
        return "purchase"
    return "sale"


def save_parsed_records(
    filename: str,
    parsed: dict[str, Any],
    import_mode: str = "auto",
    force_direction: str = "",
    ledger_status: str = "draft",
) -> dict[str, Any]:
    lstatus = "posted" if ledger_status == "posted" else "draft"
    inv_inserted = 0
    inv_updated = 0
    inv_skipped = 0
    bank_inserted = 0
    bank_skipped = 0
    inv_dup_samples: list[str] = []
    bank_dup_samples: list[str] = []
    customers_imported = 0
    aliases_imported = 0
    sale_cnt = 0
    purchase_cnt = 0

    with get_conn() as conn:
        my_tax, my_name = get_company_identity(conn)
        for cm in parsed.get("customer_mappings", []):
            cid = find_or_create_customer(
                conn,
                canonical_name=cm["canonical_name"],
                customer_type=cm.get("customer_type", "HKD / Công ty"),
                note=cm.get("note", ""),
            )
            customers_imported += 1
            if cm.get("alias_name"):
                add_or_update_alias(
                    conn,
                    customer_id=cid,
                    alias_name=cm["alias_name"],
                    note=cm.get("note", ""),
                )
                aliases_imported += 1

        # Pre-resolve direction for date range info
        inv_dirs = [
            _detect_invoice_direction(inv, filename, my_tax, my_name, force_direction)
            for inv in parsed["invoices"]
        ]
        inv_dates = sorted({inv["invoice_date"] for inv in parsed["invoices"] if inv.get("invoice_date")})
        bank_dates = sorted({tx["tx_date"] for tx in parsed["bank_transactions"] if tx.get("tx_date")})
        range_parts = []
        if inv_dates:
            lbl = "HĐ NCC" if (inv_dirs and all(d == "purchase" for d in inv_dirs)) else "HĐ Bán"
            range_parts.append(f"{lbl}: {inv_dates[0]}" if inv_dates[0] == inv_dates[-1] else f"{lbl}: {inv_dates[0]} → {inv_dates[-1]}")
        if bank_dates:
            range_parts.append(f"NH: {bank_dates[0]}" if bank_dates[0] == bank_dates[-1] else f"NH: {bank_dates[0]} → {bank_dates[-1]}")
        date_range_info = " | ".join(range_parts)

        all_years = sorted(
            {d[:4] for d in (inv_dates + bank_dates) if len(d) >= 4 and d[:4].isdigit()}
        )
        data_year = ", ".join(all_years)
        posted_ts = now_iso() if lstatus == "posted" else ""

        batch_id = None
        if parsed["invoices"] or parsed["bank_transactions"]:
            cur_b = conn.execute(
                """
                INSERT INTO import_batches (
                    filename, import_mode, invoices_count, bank_count,
                    date_range_info, data_year, ledger_status, posted_at, created_at
                )
                VALUES (?, ?, 0, 0, ?, ?, ?, ?, ?)
                """,
                (filename, import_mode, date_range_info, data_year, lstatus, posted_ts, now_iso()),
            )
            batch_id = cur_b.lastrowid

        items_inserted = 0
        for inv, direction in zip(parsed["invoices"], inv_dirs):
            # Resolve generic 'Tên người bán/mua' + 'MST' columns based on direction
            p_name = (inv.get("party_name") or "").strip()
            p_tax = (inv.get("party_tax") or "").strip()
            if direction == "purchase":
                if not inv.get("seller_name") and p_name:
                    inv["seller_name"] = p_name
                if not inv.get("seller_tax_code"):
                    inv["seller_tax_code"] = p_tax or inv.get("buyer_tax_code") or ""
                if inv.get("buyer_tax_code") and inv["buyer_tax_code"] == inv["seller_tax_code"]:
                    inv["buyer_tax_code"] = my_tax
            else:
                if not inv.get("buyer_name") and p_name:
                    inv["buyer_name"] = p_name
                if not inv.get("buyer_tax_code") and p_tax:
                    inv["buyer_tax_code"] = p_tax

            if direction == "sale":
                sale_cnt += 1
            else:
                purchase_cnt += 1
            cust_id = None
            if direction == "sale":
                if inv["buyer_name"]:
                    cust_id = find_or_create_customer(
                        conn,
                        canonical_name=inv["buyer_name"],
                        tax_code=inv["buyer_tax_code"],
                        address=inv["buyer_address"],
                        party_role="customer",
                    )
            else:
                if inv["seller_name"]:
                    cust_id = find_or_create_customer(
                        conn,
                        canonical_name=inv["seller_name"],
                        tax_code=inv["seller_tax_code"],
                        customer_type="Nhà cung cấp",
                        party_role="supplier",
                    )

            existing = conn.execute(
                "SELECT id, total_amount, amount_before_tax, tax_amount, status, customer_id, buyer_name, buyer_tax_code, seller_name, seller_tax_code FROM invoices WHERE direction = ? AND series = ? AND invoice_no = ? AND seller_tax_code = ?",
                (direction, inv["series"], inv["invoice_no"], inv["seller_tax_code"]),
            ).fetchone()
            if not existing:
                # Fallback match ignoring leading-zero differences in seller_tax_code or empty seller_tax_code
                stax_clean = (inv["seller_tax_code"] or "").strip().lstrip("0")
                existing = conn.execute(
                    """
                    SELECT id, total_amount, amount_before_tax, tax_amount, status, customer_id, buyer_name, buyer_tax_code, seller_name, seller_tax_code
                    FROM invoices
                    WHERE direction = ? AND series = ? AND invoice_no = ?
                      AND (
                          (? != '' AND LTRIM(COALESCE(seller_tax_code, ''), '0') = ?)
                          OR COALESCE(seller_tax_code, '') = ''
                          OR ? = ''
                      )
                    ORDER BY CASE WHEN invoice_date = ? THEN 0 ELSE 1 END, id ASC
                    LIMIT 1
                    """,
                    (direction, inv["series"], inv["invoice_no"], stax_clean, stax_clean, stax_clean, inv["invoice_date"]),
                ).fetchone()
            if existing:
                inv_id = existing["id"]
                inv_skipped += 1
                ref_lbl = f"{inv['series']}-{inv['invoice_no']}"
                if len(inv_dup_samples) < 8 and ref_lbl not in inv_dup_samples:
                    inv_dup_samples.append(ref_lbl)
                # Bổ sung thông tin còn thiếu (tiền 0đ, tiền chưa thuế/VAT 0đ, thiếu KH/NCC, thiếu tên/MST người mua-bán) hoặc cập nhật trạng thái thay thế/điều chỉnh nếu cần
                ex_tot = int(existing["total_amount"] or 0)
                new_tot = int(inv.get("total_amount") or 0)
                need_pretax = int(existing["amount_before_tax"] or 0) == 0 and int(inv.get("amount_before_tax") or 0) != 0
                need_tax = int(existing["tax_amount"] or 0) == 0 and int(inv.get("tax_amount") or 0) != 0
                new_st = (inv.get("status") or "").strip()
                ex_st = (existing["status"] or "").strip()
                need_bname = not (existing["buyer_name"] or "").strip() and bool((inv.get("buyer_name") or "").strip())
                need_btax = not (existing["buyer_tax_code"] or "").strip() and bool((inv.get("buyer_tax_code") or "").strip())
                need_sname = not (existing["seller_name"] or "").strip() and bool((inv.get("seller_name") or "").strip())
                need_stax = not (existing["seller_tax_code"] or "").strip() and bool((inv.get("seller_tax_code") or "").strip())
                if (
                    (ex_tot == 0 and new_tot != 0)
                    or need_pretax or need_tax
                    or (existing["customer_id"] is None and cust_id is not None)
                    or need_bname or need_btax or need_sname or need_stax
                    or (new_st and new_st != ex_st and ("thay thế" in new_st.lower() or "điều chỉnh" in new_st.lower() or "hủy" in new_st.lower()))
                ):
                    conn.execute(
                        """
                        UPDATE invoices
                        SET total_amount = CASE WHEN total_amount = 0 AND ? != 0 THEN ? ELSE total_amount END,
                            amount_before_tax = CASE WHEN amount_before_tax = 0 AND ? != 0 THEN ? ELSE amount_before_tax END,
                            tax_amount = CASE WHEN tax_amount = 0 AND ? != 0 THEN ? ELSE tax_amount END,
                            status = CASE WHEN ? != '' AND (LOWER(?) LIKE '%thay thế%' OR LOWER(?) LIKE '%điều chỉnh%' OR LOWER(?) LIKE '%hủy%') THEN ? ELSE status END,
                            buyer_name = CASE WHEN COALESCE(buyer_name, '') = '' AND ? != '' THEN ? ELSE buyer_name END,
                            buyer_tax_code = CASE WHEN COALESCE(buyer_tax_code, '') = '' AND ? != '' THEN ? ELSE buyer_tax_code END,
                            seller_name = CASE WHEN COALESCE(seller_name, '') = '' AND ? != '' THEN ? ELSE seller_name END,
                            seller_tax_code = CASE WHEN COALESCE(seller_tax_code, '') = '' AND ? != '' THEN ? ELSE seller_tax_code END,
                            customer_id = COALESCE(customer_id, ?)
                        WHERE id = ?
                        """,
                        (
                            new_tot, new_tot,
                            inv["amount_before_tax"], inv["amount_before_tax"],
                            inv["tax_amount"], inv["tax_amount"],
                            new_st, new_st, new_st, new_st, new_st,
                            inv["buyer_name"], inv["buyer_name"],
                            inv["buyer_tax_code"], inv["buyer_tax_code"],
                            inv["seller_name"], inv["seller_name"],
                            inv["seller_tax_code"], inv["seller_tax_code"],
                            cust_id, inv_id,
                        ),
                    )
                    inv_updated += 1
                # Bổ sung chi tiết hàng hóa nếu hóa đơn cũ chưa có hoặc có ít dòng hơn file chi tiết mới nạp
                inv_items = inv.get("items") or []
                if inv_items:
                    cur_it_cnt = conn.execute("SELECT COUNT(*) FROM invoice_items WHERE invoice_id = ?", (inv_id,)).fetchone()[0]
                    if cur_it_cnt == 0 or len(inv_items) > cur_it_cnt:
                        if cur_it_cnt > 0:
                            conn.execute("DELETE FROM invoice_items WHERE invoice_id = ?", (inv_id,))
                        for lno, it in enumerate(inv_items, start=1):
                            conn.execute(
                                """
                                INSERT INTO invoice_items (
                                    invoice_id, line_no, item_nature, item_name, unit,
                                    quantity, unit_price, tax_rate, amount, tax_amount, total_amount
                                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                                """,
                                (
                                    inv_id, lno, it.get("item_nature", ""), it["item_name"], it.get("unit", ""),
                                    it.get("quantity", 0.0), it.get("unit_price", 0.0), it.get("tax_rate", ""),
                                    it.get("amount", 0), it.get("tax_amount", 0), it.get("total_amount", 0),
                                ),
                            )
                            items_inserted += 1
                continue

            cur_inv = conn.execute(
                """
                INSERT INTO invoices (
                    direction, series, invoice_no, invoice_date, seller_tax_code, seller_name,
                    buyer_tax_code, buyer_name, buyer_address, buyer_cccd,
                    amount_before_tax, tax_amount, discount_amount, total_amount,
                    status, check_result, customer_id, source_file, import_batch_id, ledger_status, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    direction, inv["series"], inv["invoice_no"], inv["invoice_date"],
                    inv["seller_tax_code"], inv["seller_name"], inv["buyer_tax_code"],
                    inv["buyer_name"], inv["buyer_address"], inv["buyer_cccd"],
                    inv["amount_before_tax"], inv["tax_amount"], inv["discount_amount"],
                    inv["total_amount"], inv["status"], inv["check_result"],
                    cust_id, filename, batch_id, lstatus, now_iso(),
                ),
            )
            inv_id = cur_inv.lastrowid
            inv_inserted += 1

            inv_items = inv.get("items") or []
            if inv_items:
                for lno, it in enumerate(inv_items, start=1):
                    conn.execute(
                        """
                        INSERT INTO invoice_items (
                            invoice_id, line_no, item_nature, item_name, unit,
                            quantity, unit_price, tax_rate, amount, tax_amount, total_amount
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            inv_id, lno, it.get("item_nature", ""), it["item_name"], it.get("unit", ""),
                            it.get("quantity", 0.0), it.get("unit_price", 0.0), it.get("tax_rate", ""),
                            it.get("amount", 0), it.get("tax_amount", 0), it.get("total_amount", 0),
                        ),
                    )
                    items_inserted += 1

        # Preload existing bank transaction fingerprints to catch BOTH exact tx_no duplicates
        # AND cross-file duplicates (e.g. raw bank 'FT263...' vs manually-filled 'AUTO-...')!
        def _is_auto_tx(tno: str) -> bool:
            return str(tno or "").upper().startswith("AUTO-")

        existing_by_txno: dict[str, dict] = {}
        existing_by_fp: dict[tuple, list[dict]] = {}
        for er in conn.execute(
            "SELECT id, tx_no, tx_datetime, debit_amount, credit_amount, details, extracted_sender, raw_counterparty, explicit_invoice_ref, note, counterparty_account, counterparty_bank, customer_id FROM bank_transactions"
        ).fetchall():
            ed = dict(er)
            existing_by_txno[ed["tx_no"]] = ed
            fp = (str(ed["tx_datetime"] or "").strip(), int(ed["debit_amount"] or 0), int(ed["credit_amount"] or 0))
            existing_by_fp.setdefault(fp, []).append(ed)

        def _same_party_or_details(a_det: str, a_snd: str, b_det: str, b_snd: str) -> bool:
            # If both rows have counterparty names, they MUST match — never collapse
            # two different companies just because both have generic details like "thanh toan hoa don".
            if a_snd and b_snd:
                ac, bc = a_snd.replace(" ", ""), b_snd.replace(" ", "")
                return ac == bc or (len(ac) >= 6 and len(bc) >= 6 and (ac in bc or bc in ac))
            if a_det and b_det and a_det == b_det:
                return True
            return False

        for tx in parsed["bank_transactions"]:
            tx_no = tx["tx_no"]
            tx_dt = str(tx["tx_datetime"] or "").strip()
            tx_deb = int(tx["debit_amount"] or 0)
            tx_cred = int(tx["credit_amount"] or 0)
            tx_norm_det = normalize_text(tx.get("details") or "")
            tx_norm_snd = normalize_text(tx.get("extracted_sender") or tx.get("raw_counterparty") or "")
            fp = (tx_dt, tx_deb, tx_cred)

            existing = existing_by_txno.get(tx_no)
            if not existing:
                cands = existing_by_fp.get(fp) or []
                has_exact_time = len(tx_dt) >= 19 and not tx_dt.endswith("00:00:00")
                for c in cands:
                    c_norm_det = normalize_text(c.get("details") or "")
                    c_norm_snd = normalize_text(c.get("extracted_sender") or c.get("raw_counterparty") or "")
                    if has_exact_time:
                        # Exact timestamp down to the second + exact debit/credit amount:
                        # MUST also match normalized details OR counterparty sender name (never collapse two different parties sharing a timestamp)
                        if (_is_auto_tx(tx_no) or _is_auto_tx(c["tx_no"]) or (tx_norm_det and tx_norm_det == c_norm_det)) and _same_party_or_details(tx_norm_det, tx_norm_snd, c_norm_det, c_norm_snd):
                            existing = c
                            break
                    else:
                        if (
                            (_is_auto_tx(tx_no) or _is_auto_tx(c["tx_no"]))
                            and tx_norm_det
                            and tx_norm_det == c_norm_det
                            and (not tx_norm_snd or not c_norm_snd or _same_party_or_details(tx_norm_det, tx_norm_snd, c_norm_det, c_norm_snd))
                        ):
                            existing = c
                            break

            if existing:
                updates = []
                up_params = []
                # If existing has AUTO- tx_no and new file has real bank FT... tx_no -> upgrade tx_no
                if _is_auto_tx(existing["tx_no"]) and not _is_auto_tx(tx_no) and tx_no not in existing_by_txno:
                    old_txno = existing["tx_no"]
                    updates.append("tx_no = ?")
                    up_params.append(tx_no)
                    existing["tx_no"] = tx_no
                    existing_by_txno.pop(old_txno, None)
                    existing_by_txno[tx_no] = existing
                if tx.get("explicit_invoice_ref") and not (existing.get("explicit_invoice_ref") or ""):
                    updates.append("explicit_invoice_ref = ?")
                    up_params.append(tx["explicit_invoice_ref"])
                    existing["explicit_invoice_ref"] = tx["explicit_invoice_ref"]
                if tx.get("note") and not (existing.get("note") or ""):
                    updates.append("note = ?")
                    up_params.append(tx["note"])
                    existing["note"] = tx["note"]
                if tx.get("counterparty_account") and not (existing.get("counterparty_account") or ""):
                    updates.append("counterparty_account = ?")
                    up_params.append(tx["counterparty_account"])
                    existing["counterparty_account"] = tx["counterparty_account"]
                if tx.get("counterparty_bank") and not (existing.get("counterparty_bank") or ""):
                    updates.append("counterparty_bank = ?")
                    up_params.append(tx["counterparty_bank"])
                    existing["counterparty_bank"] = tx["counterparty_bank"]
                if tx.get("raw_counterparty") and not (existing.get("raw_counterparty") or ""):
                    updates.append("raw_counterparty = ?")
                    up_params.append(tx["raw_counterparty"])
                    existing["raw_counterparty"] = tx["raw_counterparty"]
                if tx.get("extracted_sender") and not (existing.get("extracted_sender") or ""):
                    updates.append("extracted_sender = ?")
                    up_params.append(tx["extracted_sender"])
                    existing["extracted_sender"] = tx["extracted_sender"]
                if tx.get("details") and not (existing.get("details") or ""):
                    updates.append("details = ?")
                    up_params.append(tx["details"])
                    existing["details"] = tx["details"]
                if updates:
                    up_params.append(existing["id"])
                    conn.execute(f"UPDATE bank_transactions SET {', '.join(updates)} WHERE id = ?", up_params)

                bank_skipped += 1
                if len(bank_dup_samples) < 8 and tx_no not in bank_dup_samples:
                    bank_dup_samples.append(tx_no)
                continue

            cur_tx = conn.execute(
                """
                INSERT INTO bank_transactions (
                    tx_no, tx_datetime, tx_date, accounting_date,
                    debit_amount, credit_amount, details, raw_counterparty,
                    extracted_sender, counterparty_account, counterparty_bank,
                    tx_category, explicit_invoice_ref, note, source_file, import_batch_id, ledger_status, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    tx_no, tx["tx_datetime"], tx["tx_date"], tx["accounting_date"],
                    tx_deb, tx_cred, tx["details"], tx["raw_counterparty"],
                    tx["extracted_sender"], tx["counterparty_account"], tx["counterparty_bank"],
                    tx["tx_category"], tx.get("explicit_invoice_ref", ""), tx.get("note", ""),
                    filename, batch_id, lstatus, now_iso(),
                ),
            )
            new_row = {
                "id": cur_tx.lastrowid,
                "tx_no": tx_no,
                "tx_datetime": tx_dt,
                "debit_amount": tx_deb,
                "credit_amount": tx_cred,
                "details": tx.get("details") or "",
                "raw_counterparty": tx.get("raw_counterparty") or "",
                "extracted_sender": tx.get("extracted_sender") or "",
                "explicit_invoice_ref": tx.get("explicit_invoice_ref") or "",
                "note": tx.get("note") or "",
                "counterparty_account": tx.get("counterparty_account") or "",
                "counterparty_bank": tx.get("counterparty_bank") or "",
                "customer_id": None,
            }
            existing_by_txno[tx_no] = new_row
            existing_by_fp.setdefault(fp, []).append(new_row)
            bank_inserted += 1

        if batch_id is not None:
            if inv_inserted == 0 and bank_inserted == 0:
                conn.execute("DELETE FROM import_batches WHERE id = ?", (batch_id,))
                batch_id = None
            else:
                conn.execute(
                    "UPDATE import_batches SET invoices_count = ?, bank_count = ? WHERE id = ?",
                    (inv_inserted, bank_inserted, batch_id),
                )

        auto_excluded = apply_exclusion_rules(conn) if parsed["bank_transactions"] else 0

    res: dict[str, Any] = {
        "batch_id": batch_id,
        "ledger_status": lstatus,
        "data_year": data_year,
        "invoices_parsed": len(parsed["invoices"]),
        "invoices_inserted": inv_inserted,
        "invoices_updated": inv_updated,
        "invoices_skipped_duplicate": inv_skipped,
        "duplicate_invoice_samples": inv_dup_samples,
        "invoices_sale_count": sale_cnt,
        "invoices_purchase_count": purchase_cnt,
        "items_inserted": items_inserted,
        "bank_parsed": len(parsed["bank_transactions"]),
        "bank_inserted": bank_inserted,
        "bank_skipped_duplicate": bank_skipped,
        "duplicate_bank_samples": bank_dup_samples,
        "has_duplicates": (inv_skipped > 0 or bank_skipped > 0),
        "bank_auto_excluded": auto_excluded,
        "customers_imported": customers_imported,
        "aliases_imported": aliases_imported,
    }
    if len(parsed["invoices"]) == 0 and len(parsed["bank_transactions"]) == 0 and customers_imported == 0:
        res["sheets"] = parsed.get("sheets", [])
        res["total_rows"] = parsed.get("total_rows", 0)
        res["preview_rows"] = parsed.get("preview_rows", [])
    return res


def deduplicate_existing_bank_transactions(conn) -> dict[str, Any]:
    """
    Safely detect and merge existing duplicate bank_transactions caused by importing
    two different Excel formats (e.g. raw bank 'FT263...' vs manually-filled 'AUTO-...').
    Keeps all reconciliations, real tx_no, explicit_invoice_ref, notes, account/bank, and customer_id.
    """
    def _is_auto(tno: str) -> bool:
        return str(tno or "").upper().startswith("AUTO-")

    rows = conn.execute(
        """
        SELECT b.*,
               (SELECT COUNT(*) FROM reconciliations r WHERE r.bank_tx_id = b.id) AS rec_cnt
        FROM bank_transactions b
        ORDER BY b.id ASC
        """
    ).fetchall()

    groups: dict[tuple, list[dict]] = {}
    for r in rows:
        d = dict(r)
        dt = str(d["tx_datetime"] or "").strip()
        fp = (dt, int(d["debit_amount"] or 0), int(d["credit_amount"] or 0))
        groups.setdefault(fp, []).append(d)

    merged_groups = 0
    removed_count = 0
    removed_samples: list[str] = []

    for (dt, deb, cred), items in groups.items():
        if len(items) < 2:
            continue
        has_exact_time = len(dt) >= 19 and not dt.endswith("00:00:00")
        # Group strictly by (tx_datetime, debit, credit) AND matching normalized details/sender so distinct transfers at the same second are never merged
        by_sub: dict[tuple[str, str], list[dict]] = {}
        for it in items:
            nd = normalize_text(it.get("details") or "")
            ns = normalize_text(it.get("extracted_sender") or it.get("raw_counterparty") or "").replace(" ", "")
            if has_exact_time:
                by_sub.setdefault((nd, ns[:14]), []).append(it)
            elif nd:
                by_sub.setdefault((nd, ""), []).append(it)
        subgroups = [g for g in by_sub.values() if len(g) >= 2]

        for sg in subgroups:
            if len(sg) < 2:
                continue
            # Require at least one AUTO- row OR identical normalized details
            has_auto = any(_is_auto(x["tx_no"]) for x in sg)
            norm_dets = {normalize_text(x.get("details") or "") for x in sg}
            if not has_auto and (len(norm_dets) > 1 or "" in norm_dets):
                continue

            # Pick keeper: prefer row with reconciliations > real tx_no > explicit_invoice_ref > account > lowest id
            sg.sort(
                key=lambda x: (
                    1 if (x.get("rec_cnt") or 0) > 0 else 0,
                    0 if _is_auto(x["tx_no"]) else 1,
                    1 if (x.get("explicit_invoice_ref") or "").strip() else 0,
                    1 if (x.get("counterparty_account") or "").strip() else 0,
                    -(x["id"]),
                ),
                reverse=True,
            )
            keeper = sg[0]
            dups = sg[1:]

            best_txno = keeper["tx_no"]
            best_exp = (keeper.get("explicit_invoice_ref") or "").strip()
            best_note = (keeper.get("note") or "").strip()
            best_acc = (keeper.get("counterparty_account") or "").strip()
            best_bank = (keeper.get("counterparty_bank") or "").strip()
            best_cid = keeper.get("customer_id")
            best_sender = (keeper.get("extracted_sender") or "").strip()
            best_status = keeper.get("ledger_status") or "draft"

            for dup in dups:
                if _is_auto(best_txno) and not _is_auto(dup["tx_no"]):
                    best_txno = dup["tx_no"]
                if not best_exp and (dup.get("explicit_invoice_ref") or "").strip():
                    best_exp = dup["explicit_invoice_ref"].strip()
                if not best_note and (dup.get("note") or "").strip():
                    best_note = dup["note"].strip()
                if not best_acc and (dup.get("counterparty_account") or "").strip():
                    best_acc = dup["counterparty_account"].strip()
                if not best_bank and (dup.get("counterparty_bank") or "").strip():
                    best_bank = dup["counterparty_bank"].strip()
                if best_cid is None and dup.get("customer_id") is not None:
                    best_cid = dup["customer_id"]
                if not best_sender and (dup.get("extracted_sender") or "").strip():
                    best_sender = dup["extracted_sender"].strip()
                if dup.get("ledger_status") == "posted":
                    best_status = "posted"

                # Move any reconciliations from dup to keeper before deleting dup
                dup_recs = conn.execute(
                    "SELECT invoice_id, matched_amount, diff_amount, match_method, confidence, note, created_at FROM reconciliations WHERE bank_tx_id = ?",
                    (dup["id"],),
                ).fetchall()
                for dr in dup_recs:
                    conn.execute(
                        """
                        INSERT OR IGNORE INTO reconciliations (
                            bank_tx_id, invoice_id, matched_amount, diff_amount, match_method, confidence, note, created_at
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (keeper["id"], dr["invoice_id"], dr["matched_amount"], dr["diff_amount"], dr["match_method"], dr["confidence"], dr["note"], dr["created_at"]),
                    )
                if len(removed_samples) < 12:
                    removed_samples.append(f"{dup['tx_no']} ({dt}, {deb or cred:,}đ)")
                conn.execute("DELETE FROM bank_transactions WHERE id = ?", (dup["id"],))
                removed_count += 1

            # Now update keeper safely (UNIQUE(tx_no) is already freed)
            conn.execute(
                """
                UPDATE bank_transactions
                SET tx_no = ?, explicit_invoice_ref = ?, note = ?,
                    counterparty_account = ?, counterparty_bank = ?,
                    customer_id = ?, extracted_sender = ?, ledger_status = ?
                WHERE id = ?
                """,
                (best_txno, best_exp, best_note, best_acc, best_bank, best_cid, best_sender, best_status, keeper["id"]),
            )
            merged_groups += 1

    return {"merged_groups": merged_groups, "removed_count": removed_count, "samples": removed_samples}


def preview_uploaded_file(
    filename: str,
    data: bytes,
    selected_sheets: list[str] | None = None,
) -> dict[str, Any]:
    """Return sheets list, preview rows, and detected doc type WITHOUT importing into DB."""
    rows, sheets = read_rows_from_bytes(filename, data, sheet_names=selected_sheets)
    if selected_sheets:
        chosen = [s for s in selected_sheets if s in sheets]
    elif "BỎ HĐ BỊ THAY THẾ" in sheets:
        chosen = ["BỎ HĐ BỊ THAY THẾ"]
    elif "Cả năm" in sheets:
        chosen = ["Cả năm"]
    elif "Thông tin giao dịch" in sheets:
        chosen = ["Thông tin giao dịch"]
    else:
        chosen = [sheets[0]] if sheets else []

    fn_norm = normalize_text(filename)
    if any(k in fn_norm for k in ("NGAN HANG", "SAO KE", "BANK", "GIAO DICH NH", "GIAO DICH NGAN HANG")):
        doc_type = "bank"
    elif any(k in fn_norm for k in ("MUA VAO", "DAU VAO", "NCC", "NHA CUNG CAP")):
        doc_type = "invoice_purchase"
    elif any(k in fn_norm for k in ("BAN RA", "XUAT HD")):
        doc_type = "invoice_sale"
    else:
        doc_type = "invoice"

    preview_rows = [
        {"row_index": i, "cells": [str(c) for c in r[:35]]}
        for i, r in enumerate(rows[:35])
    ]
    return {
        "filename": filename,
        "sheets": sheets,
        "selected_sheets": chosen,
        "total_rows": len(rows),
        "preview_rows": preview_rows,
        "detected_doc_type": doc_type,
    }


def import_parsed_data(
    filename: str,
    data: bytes,
    import_mode: str = "auto",
    force_direction: str = "",
    ledger_status: str = "draft",
) -> dict[str, Any]:
    parsed = parse_uploaded_file(filename, data)
    return save_parsed_records(
        filename,
        parsed,
        import_mode=import_mode,
        force_direction=force_direction,
        ledger_status=ledger_status,
    )
