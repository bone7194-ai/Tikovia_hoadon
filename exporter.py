import io
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from db import get_conn, classify_party_kind, VALID_INV_I_STATUS_SQL, VALID_INVOICE_STATUS_SQL
from ledger import get_customer_ledger_summary, get_customer_ledger_detail

_ISO_DATE_RE = re.compile(r"\b(\d{4})-(\d{2})-(\d{2})\b")


def _fmt_date_vn(val):
    if isinstance(val, str) and "-" in val:
        return _ISO_DATE_RE.sub(r"\3/\2/\1", val)
    return val


HEADER_FILL = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
THIN_BORDER = Border(
    left=Side(style="thin", color="D0D7DE"),
    right=Side(style="thin", color="D0D7DE"),
    top=Side(style="thin", color="D0D7DE"),
    bottom=Side(style="thin", color="D0D7DE"),
)


def _style_sheet(ws, money_cols: set[int]):
    ws.freeze_panes = "A2"
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.row_dimensions[1].height = 28

    for row in ws.iter_rows(min_row=2):
        for idx, cell in enumerate(row, start=1):
            cell.border = THIN_BORDER
            if isinstance(cell.value, str) and "-" in cell.value:
                cell.value = _fmt_date_vn(cell.value)
            if idx in money_cols and isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(vertical="center", wrap_text=False)

    for col_idx in range(1, ws.max_column + 1):
        max_len = 0
        col_letter = get_column_letter(col_idx)
        for row in ws.iter_rows(min_col=col_idx, max_col=col_idx):
            val = str(row[0].value or "")
            if len(val) > max_len:
                max_len = len(val)
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 48)


def export_excel_bytes(year: str = "", include_opening: bool = False) -> bytes:
    y = str(year or "").strip()
    has_year = bool(y and y.isdigit())
    y_bank = "AND substr(b.tx_date, 1, 4) = ?" if has_year else ""
    y_inv = "AND substr(i.invoice_date, 1, 4) = ?" if has_year else ""
    yp = (y,) if has_year else ()

    wb = openpyxl.Workbook()
    # Sheet 1: Giao dịch NH chưa xuất hóa đơn
    ws1 = wb.active
    ws1.title = "Chua_Xuat_Hoa_Don"
    ws1.append([
        "Ngày giờ GD", "Số bút toán", "Số tiền vào (VND)", "Tên người chuyển (đã bóc tách)",
        "Tên gốc trên NH", "Số TK đối ứng", "Ngân hàng", "Phân loại", "Khách hàng quy đổi",
        "Nội dung chuyển khoản", "Ghi chú"
    ])

    with get_conn() as conn:
        unmatched_txs = conn.execute(
            f"""
            SELECT b.*, c.canonical_name
            FROM bank_transactions b
            LEFT JOIN (
                SELECT bank_tx_id, SUM(matched_amount) AS used
                FROM reconciliations
                GROUP BY bank_tx_id
            ) r ON r.bank_tx_id = b.id
            LEFT JOIN customers c ON c.id = b.customer_id
            WHERE b.debit_amount = 0
              AND b.credit_amount > 0
              AND COALESCE(r.used, 0) = 0
              {y_bank}
            ORDER BY b.tx_datetime ASC
            """,
            yp,
        ).fetchall()

        cat_label = {
            "sale_inflow": "Chuyển khoản chưa xuất HĐ",
            "cash_deposit": "Nộp tiền mặt (NT)",
            "ignored": "Đã bỏ qua / Không xuất HĐ",
        }
        for tx in unmatched_txs:
            ws1.append([
                tx["tx_datetime"], tx["tx_no"], tx["credit_amount"],
                tx["extracted_sender"], tx["raw_counterparty"],
                tx["counterparty_account"], tx["counterparty_bank"],
                cat_label.get(tx["tx_category"], tx["tx_category"]),
                tx["canonical_name"] or "", tx["details"], tx["note"] or "",
            ])
        _style_sheet(ws1, {3})

        # Sheet 2: Chi NH chưa có HĐ đầu vào NCC
        ws_debit = wb.create_sheet("Chi_NH_Chua_Co_HD_NCC")
        ws_debit.append([
            "Ngày giờ GD", "Số bút toán", "Số tiền chi (VND)", "Đơn vị thụ hưởng / NCC",
            "Tên gốc trên NH", "Số TK đối ứng", "Ngân hàng", "Phân loại", "NCC quy đổi",
            "Nội dung chuyển khoản", "Ghi chú"
        ])
        unmatched_debits = conn.execute(
            f"""
            SELECT b.*, c.canonical_name
            FROM bank_transactions b
            LEFT JOIN (
                SELECT bank_tx_id, SUM(matched_amount) AS used
                FROM reconciliations
                GROUP BY bank_tx_id
            ) r ON r.bank_tx_id = b.id
            LEFT JOIN customers c ON c.id = b.customer_id
            WHERE b.debit_amount > 0
              AND COALESCE(r.used, 0) = 0
              {y_bank}
            ORDER BY b.tx_datetime ASC
            """,
            yp,
        ).fetchall()
        debit_cat_label = {
            "debit_expense": "Chi NH chưa khớp HĐ NCC",
            "debit_ignored": "Chi khác (Không cần HĐ)",
        }
        for tx in unmatched_debits:
            ws_debit.append([
                tx["tx_datetime"], tx["tx_no"], tx["debit_amount"],
                tx["extracted_sender"], tx["raw_counterparty"],
                tx["counterparty_account"], tx["counterparty_bank"],
                debit_cat_label.get(tx["tx_category"], tx["tx_category"]),
                tx["canonical_name"] or "", tx["details"], tx["note"] or "",
            ])
        _style_sheet(ws_debit, {3})

        # Sheet 3: Kết quả đối chiếu (Bán ra & Đầu vào NCC)
        ws2 = wb.create_sheet("Ket_Qua_Doi_Chieu")
        ws2.append([
            "Loại", "Ngày GD NH", "Số bút toán", "Tên trên NH", "Số TK NH", "Tiền NH (VND)",
            "Ký hiệu HĐ", "Số HĐ", "Ngày HĐ", "Đối tượng trên HĐ (Mua / NCC)", "Loại đối tượng",
            "Tổng tiền HĐ", "Chênh lệch (HĐ - NH)", "KH / NCC chuẩn", "Cách khớp", "Ghi chú"
        ])
        matched_rows = conn.execute(
            f"""
            SELECT r.*, b.tx_datetime, b.tx_no, b.extracted_sender, b.raw_counterparty,
                   b.counterparty_account, b.credit_amount, b.debit_amount,
                   COALESCE(i.direction, 'sale') AS inv_direction,
                   i.series, i.invoice_no, i.invoice_date,
                   i.buyer_name, i.buyer_tax_code, i.seller_name, i.seller_tax_code,
                   i.total_amount,
                   c.canonical_name
            FROM reconciliations r
            JOIN bank_transactions b ON b.id = r.bank_tx_id
            JOIN invoices i ON i.id = r.invoice_id
            LEFT JOIN customers c ON c.id = COALESCE(i.customer_id, b.customer_id)
            WHERE 1=1 {y_inv}
            ORDER BY inv_direction ASC, b.tx_datetime ASC
            """,
            yp,
        ).fetchall()
        for row in matched_rows:
            is_pur = row["inv_direction"] == "purchase"
            party_name = (row["seller_name"] if is_pur else row["buyer_name"]) or "(Khách lẻ trống tên)"
            party_tax = (row["seller_tax_code"] if is_pur else row["buyer_tax_code"]) or ""
            pkind = classify_party_kind(party_name, party_tax, direction=row["inv_direction"])
            bank_amt = row["debit_amount"] if is_pur else row["credit_amount"]
            ws2.append([
                "Đầu vào (NCC)" if is_pur else "Bán ra",
                row["tx_datetime"], row["tx_no"],
                row["extracted_sender"] or row["raw_counterparty"],
                row["counterparty_account"], bank_amt,
                row["series"], row["invoice_no"], row["invoice_date"],
                party_name, pkind, row["total_amount"],
                row["diff_amount"], row["canonical_name"] or "",
                row["match_method"], row["note"] or "",
            ])
        _style_sheet(ws2, {6, 12, 13})

        # Sheet 4: Danh sách Hóa đơn (Đã dùng / Chưa dùng)
        ws_inv = wb.create_sheet("Tat_Ca_Hoa_Don")
        ws_inv.append([
            "Loại HĐ", "Ký hiệu", "Số HĐ", "Ngày lập", "Trạng thái sử dụng", "Loại đối tượng",
            "Tên Người mua / Nhà cung cấp", "MST", "Tiền chưa thuế", "Thuế VAT",
            "Tổng tiền HĐ", "Đã khớp NH", "Còn lại", "Bút toán NH khớp"
        ])
        all_invs = conn.execute(
            f"""
            SELECT i.*, COALESCE(r.settled, 0) AS settled_amount,
                   GROUP_CONCAT(b.tx_no, ', ') AS matched_tx_nos
            FROM invoices i
            LEFT JOIN (
                SELECT invoice_id, SUM(matched_amount + ABS(diff_amount)) AS settled
                FROM reconciliations
                GROUP BY invoice_id
            ) r ON r.invoice_id = i.id
            LEFT JOIN reconciliations rec ON rec.invoice_id = i.id
            LEFT JOIN bank_transactions b ON b.id = rec.bank_tx_id
            WHERE 1=1 {y_inv}
            GROUP BY i.id
            ORDER BY COALESCE(i.direction, 'sale') ASC, i.invoice_date ASC, CAST(i.invoice_no AS INTEGER) ASC
            """,
            yp,
        ).fetchall()
        for inv in all_invs:
            idir = inv["direction"] or "sale"
            is_pur = idir == "purchase"
            pname = (inv["seller_name"] if is_pur else inv["buyer_name"]) or ""
            ptax = (inv["seller_tax_code"] if is_pur else inv["buyer_tax_code"]) or ""
            pkind = classify_party_kind(pname, ptax, direction=idir)
            st_low = (inv["status"] or "").lower()
            if "hủy" in st_low or "huy" in st_low:
                u_lbl = "Đã hủy (Loại)"
            elif "bị thay thế" in st_low or "bi thay the" in st_low:
                u_lbl = "Đã bị thay thế (Loại)"
            elif ("điều chỉnh" in st_low or "dieu chinh" in st_low) and "bị điều chỉnh" not in st_low and (inv["total_amount"] or 0) <= 0:
                u_lbl = "HĐ Điều chỉnh"
            elif inv["settled_amount"] >= inv["total_amount"] - 100 and inv["total_amount"] > 0:
                u_lbl = "Đã dùng (Đã khớp)"
            elif inv["settled_amount"] > 0:
                u_lbl = "Khớp 1 phần"
            else:
                u_lbl = "Chưa dùng (Chưa khớp)"
            rem = max(0, (inv["total_amount"] or 0) - (inv["settled_amount"] or 0))
            ws_inv.append([
                "Đầu vào (NCC)" if is_pur else "Bán ra",
                inv["series"], inv["invoice_no"], inv["invoice_date"], u_lbl, pkind,
                pname or "(Khách lẻ trống tên)", ptax,
                inv["amount_before_tax"] or 0, inv["tax_amount"] or 0,
                inv["total_amount"] or 0, inv["settled_amount"] or 0, rem,
                inv["matched_tx_nos"] or "",
            ])
        _style_sheet(ws_inv, {9, 10, 11, 12, 13})

        # Sheet 5: Công nợ Khách hàng tổng hợp
        ws3 = wb.create_sheet("Cong_No_KH_Tong_Hop")
        ws3.append([
            "Khách hàng chuẩn", "Loại đối tượng", "MST", "Số HĐ", "Số lần CK",
            "Tổng đã xuất HĐ", "Tổng đã thu NH", "Thu tiền mặt / Bù trừ",
            "Chênh lệch làm tròn VAT", "Công nợ phải thu còn lại"
        ])
        summaries = get_customer_ledger_summary(only_with_invoices=False, direction="sale", year=y, include_opening=include_opening)
        for s in summaries:
            ws3.append([
                s["canonical_name"], s["party_kind"], s["tax_code"], s["invoice_count"], s["bank_tx_count"],
                s["total_invoiced"], s["total_bank_received"], s["total_manual_paid"],
                s["rounding_diff"], s["balance"],
            ])
        _style_sheet(ws3, {6, 7, 8, 9, 10})

        # Sheet 6: Công nợ chi tiết từng KH
        ws4 = wb.create_sheet("Cong_No_KH_Chi_Tiet")
        ws4.append([
            "Khách hàng chuẩn", "Ngày", "Loại", "Số chứng từ / Bút toán", "Loại đối tượng HĐ",
            "Tên người mua / Người chuyển NH", "Phải thu (HĐ)", "Đã thu (NH/TM)", "Dư nợ lũy kế", "Ghi chú"
        ])
        for s in summaries:
            detail = get_customer_ledger_detail(s["customer_id"], direction="sale", year=y, include_opening=include_opening)
            for ev in detail["events"]:
                ws4.append([
                    s["canonical_name"], ev["date"],
                    "Hóa đơn" if ev["kind"] == "invoice" else ("Ngân hàng" if ev["kind"] == "bank" else "Thu khác"),
                    ev["ref"], ev.get("party_kind", ""), ev.get("bank_sender") or ev.get("party_name", ""),
                    ev["debit"], ev["credit"], ev["running_balance"], ev["note"],
                ])
        _style_sheet(ws4, {7, 8, 9})

        # Sheet 7: Công nợ Nhà cung cấp tổng hợp
        ws_ap = wb.create_sheet("Cong_No_NCC_Tong_Hop")
        ws_ap.append([
            "Nhà cung cấp", "MST", "Số HĐ đầu vào", "Số lần chi NH",
            "Tổng tiền HĐ NCC", "Tổng đã chi NH", "Chi tiền mặt / Bù trừ",
            "Chênh lệch làm tròn VAT", "Công nợ phải trả còn lại"
        ])
        sup_summaries = get_customer_ledger_summary(only_with_invoices=False, direction="purchase", year=y, include_opening=include_opening)
        for s in sup_summaries:
            ws_ap.append([
                s["canonical_name"], s["tax_code"], s["invoice_count"], s["bank_tx_count"],
                s["total_invoiced"], s["total_bank_received"], s["total_manual_paid"],
                s["rounding_diff"], s["balance"],
            ])
        _style_sheet(ws_ap, {5, 6, 7, 8, 9})

        # Sheet 8: Công nợ Nhà cung cấp chi tiết
        ws_ap_dt = wb.create_sheet("Cong_No_NCC_Chi_Tiet")
        ws_ap_dt.append([
            "Nhà cung cấp", "Ngày", "Loại", "Số chứng từ / Bút toán",
            "Tên NCC trên HĐ / Đơn vị nhận NH", "Hàng hóa / Dịch vụ",
            "Phải trả (HĐ)", "Đã chi (NH/TM)", "Dư nợ NCC lũy kế", "Ghi chú"
        ])
        for s in sup_summaries:
            detail = get_customer_ledger_detail(s["customer_id"], direction="purchase", year=y, include_opening=include_opening)
            for ev in detail["events"]:
                items_txt = "; ".join(
                    f"{it['item_name']} ({it['quantity']:g} {it['unit']})" if it.get("quantity") else it["item_name"]
                    for it in (ev.get("items") or [])
                )
                ws_ap_dt.append([
                    s["canonical_name"], ev["date"],
                    "HĐ Đầu vào" if ev["kind"] == "invoice" else ("Chi Ngân hàng" if ev["kind"] == "bank" else "Chi khác"),
                    ev["ref"], ev.get("bank_sender") or ev.get("party_name", ""), items_txt,
                    ev["debit"], ev["credit"], ev["running_balance"], ev["note"],
                ])
        _style_sheet(ws_ap_dt, {7, 8, 9})

        # Sheet 9: Chi tiết Hàng hóa Nhà cung cấp
        ws_items = wb.create_sheet("Chi_Tiet_Hang_Hoa_NCC")
        ws_items.append([
            "Nhà cung cấp", "MST NCC", "Ngày HĐ", "Ký hiệu - Số HĐ", "STT dòng",
            "Tên hàng hóa, dịch vụ", "ĐVT", "Số lượng", "Đơn giá", "Thuế suất",
            "Thành tiền", "Tiền thuế", "Tổng cộng"
        ])
        item_rows = conn.execute(
            f"""
            SELECT i.seller_name, i.seller_tax_code, i.invoice_date, i.series, i.invoice_no,
                   it.line_no, it.item_name, it.unit, it.quantity, it.unit_price,
                   it.tax_rate, it.amount, it.tax_amount, it.total_amount
            FROM invoice_items it
            JOIN invoices i ON i.id = it.invoice_id
            WHERE i.direction = 'purchase'
              AND {VALID_INV_I_STATUS_SQL}
              {y_inv}
            ORDER BY i.invoice_date ASC, i.seller_name ASC, CAST(i.invoice_no AS INTEGER) ASC, it.line_no ASC
            """,
            yp,
        ).fetchall()
        for r in item_rows:
            ws_items.append([
                r["seller_name"], r["seller_tax_code"], r["invoice_date"],
                f"{r['series']}-{r['invoice_no']}", r["line_no"],
                r["item_name"], r["unit"], r["quantity"], r["unit_price"],
                r["tax_rate"], r["amount"], r["tax_amount"], r["total_amount"],
            ])
        _style_sheet(ws_items, {9, 11, 12, 13})

        # Sheet 9: Từ điển Alias
        ws5 = wb.create_sheet("Tu_Dien_Ten_Alias")
        ws5.append([
            "Tên chuẩn (KH / NCC)", "Vai trò", "MST", "Tên trên Ngân hàng (Alias)",
            "Số TK NH", "Ngân hàng", "Từ khóa nội dung", "Ghi chú quy đổi"
        ])
        aliases = conn.execute(
            """
            SELECT c.canonical_name, COALESCE(c.party_role, 'customer') AS party_role,
                   c.tax_code, a.alias_name, a.bank_account, a.bank_name, a.keyword, a.note
            FROM customer_aliases a
            JOIN customers c ON c.id = a.customer_id
            ORDER BY party_role ASC, c.canonical_name ASC, a.id ASC
            """
        ).fetchall()
        for a in aliases:
            role_lbl = "Nhà cung cấp" if a["party_role"] == "supplier" else ("KH & NCC" if a["party_role"] == "both" else "Khách hàng")
            ws5.append([
                a["canonical_name"], role_lbl, a["tax_code"], a["alias_name"],
                a["bank_account"], a["bank_name"], a["keyword"], a["note"],
            ])
        _style_sheet(ws5, set())

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _safe_filename_slug(name: str, max_len: int = 45) -> str:
    import unicodedata
    s = unicodedata.normalize("NFD", str(name or "").strip())
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = s.replace("đ", "d").replace("Đ", "D")
    s = re.sub(r"[^A-Za-z0-9]+", "_", s).strip("_")
    return (s[:max_len] or "NCC")


def _period_label_vn(year: str = "", date_from: str = "", date_to: str = "") -> str:
    df = _fmt_date_vn(date_from.strip()) if date_from else ""
    dt = _fmt_date_vn(date_to.strip()) if date_to else ""
    if df and dt:
        return f"Từ {df} đến {dt}"
    if df:
        return f"Từ {df}"
    if dt:
        return f"Đến {dt}"
    if year and str(year).isdigit():
        return f"Năm {year}"
    return "Toàn bộ thời gian"


def _build_date_where(col: str, year: str, date_from: str, date_to: str) -> tuple[str, list]:
    clauses: list[str] = []
    params: list = []
    if year and str(year).isdigit():
        clauses.append(f"substr({col}, 1, 4) = ?")
        params.append(str(year))
    if date_from:
        clauses.append(f"substr({col}, 1, 10) >= ?")
        params.append(date_from[:10])
    if date_to:
        clauses.append(f"substr({col}, 1, 10) <= ?")
        params.append(date_to[:10])
    return (" AND " + " AND ".join(clauses)) if clauses else "", params


def _style_titled_sheet(ws, header_row: int, money_cols: set[int], total_row: int | None = None):
    ws.freeze_panes = f"A{header_row + 1}"
    title_font = Font(color="0F172A", bold=True, size=13)
    sub_font = Font(color="475569", italic=True, size=10)
    bold_font = Font(color="0F172A", bold=True, size=11)
    total_fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")

    for r_idx in range(1, header_row):
        for cell in ws[r_idx]:
            if cell.value is not None:
                cell.font = title_font if r_idx == 1 else sub_font
                cell.alignment = Alignment(horizontal="left", vertical="center")

    for cell in ws[header_row]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    ws.row_dimensions[header_row].height = 28

    for r_idx, row in enumerate(ws.iter_rows(min_row=header_row + 1), start=header_row + 1):
        is_tot = (total_row is not None and r_idx == total_row)
        for idx, cell in enumerate(row, start=1):
            cell.border = THIN_BORDER
            if isinstance(cell.value, str) and "-" in cell.value:
                cell.value = _fmt_date_vn(cell.value)
            if is_tot:
                cell.font = bold_font
                cell.fill = total_fill
            if idx in money_cols and isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(vertical="center", wrap_text=True)

    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.row < header_row:
                continue
            val = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, min(len(val), 52))
        ws.column_dimensions[col_letter].width = max(12, max_len + 4)


def export_supplier_all_excel_bytes(
    year: str = "",
    date_from: str = "",
    date_to: str = "",
    include_opening: bool = False,
    only_with_invoices: bool = True,
) -> tuple[bytes, str]:
    """Export formatted Vietnamese accounting Excel workbook for ALL Suppliers (3 sheets, Có/Nợ split, live formulas)."""
    return _export_party_all_excel_bytes(
        direction="purchase",
        year=year,
        date_from=date_from,
        date_to=date_to,
        include_opening=include_opening,
        only_with_invoices=only_with_invoices,
    )


def _resolve_period_meta(
    direction: str,
    year: str = "",
    date_from: str = "",
    date_to: str = "",
) -> tuple[str, str, str]:
    """Return (title_suffix, period_line, file_period_slug) dynamically from filters or actual data dates."""
    df = str(date_from or "").strip()
    dt = str(date_to or "").strip()
    y = str(year or "").strip()
    if df or dt:
        df_vn = _fmt_date_vn(df) if df else "..."
        dt_vn = _fmt_date_vn(dt) if dt else "..."
        title_sfx = f" NĂM {y}" if (y and y.isdigit()) else ""
        period_line = f"Từ {df_vn} đến {dt_vn}"
        slug = f"{df_vn.replace('/', '-')}_den_{dt_vn.replace('/', '-')}"
        return title_sfx, period_line, slug
    if y and y.isdigit():
        return f" NĂM {y}", f"Từ 01/01/{y} đến 31/12/{y}", f"Nam_{y}"

    # Detect actual min/max dates in posted invoices for this direction
    with get_conn() as conn:
        row = conn.execute(
            f"""
            SELECT MIN(invoice_date) AS dmin, MAX(invoice_date) AS dmax
            FROM invoices
            WHERE COALESCE(direction, 'sale') = ?
              AND COALESCE(ledger_status, 'posted') = 'posted'
              AND {VALID_INVOICE_STATUS_SQL}
            """,
            ("purchase" if direction == "purchase" else "sale",),
        ).fetchone()
    dmin = (row["dmin"] or "")[:10] if row else ""
    dmax = (row["dmax"] or "")[:10] if row else ""
    if dmin and dmax and dmin[:4] == dmax[:4] and dmin[:4].isdigit():
        yr = dmin[:4]
        return f" NĂM {yr}", f"Từ 01/01/{yr} đến 31/12/{yr}", f"Nam_{yr}"
    if dmin and dmax:
        d1, d2 = _fmt_date_vn(dmin), _fmt_date_vn(dmax)
        return "", f"Từ {d1} đến {d2}", f"{d1.replace('/', '-')}_den_{d2.replace('/', '-')}"
    return "", "Toàn bộ thời gian", "Toan_Bo"


def export_customer_all_excel_bytes(
    year: str = "",
    date_from: str = "",
    date_to: str = "",
    include_opening: bool = False,
    only_with_invoices: bool = True,
) -> tuple[bytes, str]:
    """Export formatted Vietnamese accounting Excel workbook for ALL Customers (3 sheets, Nợ/Có split, live formulas)."""
    return _export_party_all_excel_bytes(
        direction="sale",
        year=year,
        date_from=date_from,
        date_to=date_to,
        include_opening=include_opening,
        only_with_invoices=only_with_invoices,
    )


def _export_party_all_excel_bytes(
    direction: str = "sale",
    year: str = "",
    date_from: str = "",
    date_to: str = "",
    include_opening: bool = False,
    only_with_invoices: bool = True,
) -> tuple[bytes, str]:
    """Shared Vietnamese accounting Excel exporter for ALL Customers (sale / TK 131) or ALL Suppliers (purchase / TK 331)."""
    is_pur = (direction == "purchase")
    dir_val = "purchase" if is_pur else "sale"
    wb = openpyxl.Workbook()
    title_sfx, period_line, file_slug = _resolve_period_meta(dir_val, year, date_from, date_to)

    cust_summaries = get_customer_ledger_summary(
        only_with_invoices=only_with_invoices,
        direction=dir_val,
        year=year,
        include_opening=include_opening,
        date_from=date_from,
        date_to=date_to,
    )

    # Bảng màu kế toán hiện đại, dịu mắt, hài hòa
    OPENING_GRP_FILL = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")   # Xanh dương pastel (Số dư đầu kỳ)
    OPENING_GRP_FONT = Font(name="Calibri", color="1E3A5F", bold=True, size=11)
    ACTIVITY_GRP_FILL = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")  # Xanh lá pastel (Số phát sinh)
    ACTIVITY_GRP_FONT = Font(name="Calibri", color="14532D", bold=True, size=11)
    CLOSING_GRP_FILL = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")   # Vàng kem dịu (Số dư cuối kỳ)
    CLOSING_GRP_FONT = Font(name="Calibri", color="92400E", bold=True, size=11)
    SUB_HEADER_FILL = PatternFill(start_color="2B4C7E", end_color="2B4C7E", fill_type="solid")    # Xanh navy sáng hơn cho cột con Đã thu
    HEADER_FONT_CLEAN = Font(name="Calibri", color="FFFFFF", bold=True, size=10.5)
    ZEBRA_FILL = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    WHITE_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    DEBT_FILL = PatternFill(start_color="FEF2F2", end_color="FEF2F2", fill_type="solid")          # Đỏ rất nhạt cho Nợ cuối kỳ > 0
    DEBT_FONT = Font(name="Calibri", color="B91C1C", bold=True, size=10.5)
    ADV_FILL = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")           # Xanh ngọc nhạt cho KH ứng trước > 0
    ADV_FONT = Font(name="Calibri", color="047857", bold=True, size=10.5)
    TOTAL_FILL = PatternFill(start_color="E0E7FF", end_color="E0E7FF", fill_type="solid")
    TITLE_FONT = Font(name="Calibri", color="0F172A", bold=True, size=14)
    SUB_FONT = Font(name="Calibri", color="0F172A", bold=True, size=11)
    DATA_FONT = Font(name="Calibri", color="1E293B", size=10.5)
    DATA_BOLD_FONT = Font(name="Calibri", color="0F172A", bold=True, size=10.5)
    TOTAL_FONT = Font(name="Calibri", color="1E3A5F", bold=True, size=11)
    CELL_BORDER = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )
    TOTAL_BORDER = Border(
        left=Side(style="thin", color="94A3B8"),
        right=Side(style="thin", color="94A3B8"),
        top=Side(style="medium", color="1E3A5F"),
        bottom=Side(style="double", color="1E3A5F"),
    )
    # Màu phân biệt dòng trên Sổ chi tiết
    EV_BANK_FILL = PatternFill(start_color="F0F9FF", end_color="F0F9FF", fill_type="solid")
    EV_CASH_FILL = PatternFill(start_color="F0FDF4", end_color="F0FDF4", fill_type="solid")
    EV_REFUND_FILL = PatternFill(start_color="FFF1F2", end_color="FFF1F2", fill_type="solid")
    EV_OPEN_FILL = PatternFill(start_color="FFFBEB", end_color="FFFBEB", fill_type="solid")

    # =========================================================================
    # SHEET 1: Tong_Hop_Cong_No_KH / Tong_Hop_Cong_No_NCC (Header 3 tầng: Row 4, 5, 6 — Freeze A7)
    # =========================================================================
    ws1 = wb.active
    ws1.title = "Tong_Hop_Cong_No_NCC" if is_pur else "Tong_Hop_Cong_No_KH"
    ws1.freeze_panes = "A7"

    ws1["A1"] = (
        f"TỔNG HỢP CÔNG NỢ NHÀ CUNG CẤP{title_sfx}"
        if is_pur
        else f"TỔNG HỢP CÔNG NỢ KHÁCH HÀNG{title_sfx}"
    )
    ws1["A1"].font = TITLE_FONT
    ws1["A2"] = period_line
    ws1["A2"].font = SUB_FONT
    ws1.row_dimensions[1].height = 24
    ws1.row_dimensions[2].height = 20

    # Cột A..F gộp dọc A4:A6 .. F4:F6 cho khối tiêu đề liền mạch, cân đối
    row6_left = (
        ["STT", "Nhà cung cấp", "MST", "Tên NH / Alias quy đổi", "Số HĐ đầu vào", "Số lần chi NH"]
        if is_pur
        else ["STT", "Khách hàng", "MST", "Tên NH / Alias quy đổi", "Số HĐ bán ra", "Số lần CK"]
    )
    for idx_c, txt in enumerate(row6_left, start=1):
        col_l = get_column_letter(idx_c)
        ws1.cell(4, idx_c, txt)
        ws1.merge_cells(f"{col_l}4:{col_l}6")
        for r_h in (4, 5, 6):
            cell = ws1.cell(r_h, idx_c)
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT_CLEAN
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = CELL_BORDER

    # Row 4: Group headers (G4:O4)
    ws1["G4"] = "SỐ DƯ ĐẦU KỲ"
    ws1["I4"] = "SỐ PHÁT SINH"
    ws1["N4"] = "SỐ DƯ CUỐI KỲ"
    ws1.merge_cells("G4:H4")
    ws1.merge_cells("I4:M4")
    ws1.merge_cells("N4:O4")
    for col_i in range(7, 16):
        c = ws1.cell(4, col_i)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = CELL_BORDER
        if col_i in (7, 8):
            c.fill = OPENING_GRP_FILL
            c.font = OPENING_GRP_FONT
        elif col_i in (9, 10, 11, 12, 13):
            c.fill = ACTIVITY_GRP_FILL
            c.font = ACTIVITY_GRP_FONT
        else:
            c.fill = CLOSING_GRP_FILL
            c.font = CLOSING_GRP_FONT
    ws1.row_dimensions[4].height = 24

    # Row 5 & 6: Detail headers (G5:O6) — Chuẩn kế toán VN: Nợ luôn bên trái, Có luôn bên phải
    ACCENT_TOTAL_FILL = PatternFill(start_color="8B2E2E", end_color="8B2E2E", fill_type="solid")
    if is_pur:
        ws1["G5"] = "Nợ \n(Ứng trước NCC)"
        ws1["H5"] = "Có \n(Phải trả NCC)"
        ws1["I5"] = "PS Nợ (Đã chi)"
        ws1["I6"] = "TỔNG CHI"
        ws1["J6"] = "Chi Ngân Hàng"
        ws1["K6"] = "Chi tiền mặt / Bù trừ"
        ws1["L6"] = "Thu hoàn NCC"
        ws1["M5"] = "PS Có \n(Tổng HĐ Đầu vào)"
        ws1["N5"] = "Nợ \n(Ứng trước NCC)"
        ws1["O5"] = "Có \n(Phải trả NCC)"
        merges_56 = ("G5:G6", "H5:H6", "I5:L5", "M5:M6", "N5:N6", "O5:O6")
    else:
        ws1["G5"] = "Nợ \n(Phải thu KH)"
        ws1["H5"] = "Có \n(KH ứng trước)"
        ws1["I5"] = "Tổng xuất HĐ Bán ra"
        ws1["J5"] = "Đã thu"
        ws1["J6"] = "TỔNG THU"
        ws1["K6"] = "Thu Ngân Hàng"
        ws1["L6"] = "Thu tiền mặt / Bù trừ"
        ws1["M5"] = "Chi hoàn KH"
        ws1["N5"] = "Nợ \n(Phải thu KH)"
        ws1["O5"] = "Có \n(KH ứng trước)"
        merges_56 = ("G5:G6", "H5:H6", "I5:I6", "J5:L5", "M5:M6", "N5:N6", "O5:O6")

    for rng in merges_56:
        ws1.merge_cells(rng)
    for r_h in (5, 6):
        for col_i in range(7, 16):
            c = ws1.cell(r_h, col_i)
            if is_pur and r_h == 6 and col_i == 9:
                c.fill = ACCENT_TOTAL_FILL
            elif is_pur and r_h == 6 and col_i in (10, 11, 12):
                c.fill = SUB_HEADER_FILL
            elif (not is_pur) and r_h == 6 and col_i in (10, 11, 12):
                c.fill = SUB_HEADER_FILL
            else:
                c.fill = HEADER_FILL
            c.font = HEADER_FONT_CLEAN
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = CELL_BORDER
    ws1.row_dimensions[5].height = 24
    ws1.row_dimensions[6].height = 28

    # Data rows from row 7
    start_row = 7
    for idx, s in enumerate(cust_summaries, start=1):
        r = start_row + idx - 1
        row_fill = ZEBRA_FILL if (idx % 2 == 0) else WHITE_FILL
        alias_str = "; ".join(
            a.get("alias_name") or a.get("bank_account") or ""
            for a in (s.get("aliases") or [])
            if (a.get("alias_name") or a.get("bank_account"))
        )
        op = s.get("opening_balance", 0) or 0
        op_owe = op if op > 0 else 0
        op_adv = abs(op) if op < 0 else 0
        inv_tot = s["total_invoiced"] or 0
        bank_tot = s["total_bank_received"] or 0
        man_tot = s["total_manual_paid"] or 0
        ref_tot = s.get("total_bank_refund", 0) or 0
        bal = s["balance"] or 0
        bal_owe = bal if bal > 0 else 0
        bal_adv = abs(bal) if bal < 0 else 0

        if is_pur:
            # TK 331 (Nợ trái = Ứng trước / Đã chi, Có phải = Phải trả NCC / HĐ Đầu vào)
            vals = [
                idx, s["canonical_name"], s["tax_code"], alias_str,
                s["invoice_count"], s["bank_tx_count"],
                op_adv, op_owe, f"=J{r}+K{r}-L{r}",
                bank_tot, man_tot, ref_tot, inv_tot, bal_adv, bal_owe,
            ]
        else:
            # TK 131 (Nợ trái = Phải thu KH / HĐ Bán ra, Có phải = KH ứng trước / Đã thu)
            vals = [
                idx, s["canonical_name"], s["tax_code"], alias_str,
                s["invoice_count"], s["bank_tx_count"],
                op_owe, op_adv, inv_tot, f"=K{r}+L{r}-M{r}",
                bank_tot, man_tot, ref_tot, bal_owe, bal_adv,
            ]
        for ci, v in enumerate(vals, start=1):
            cell = ws1.cell(r, ci, v)
            cell.border = CELL_BORDER
            cell.fill = row_fill
            cell.font = DATA_FONT
            if ci in range(7, 16):
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if is_pur:
                    if ci == 9:
                        cell.font = DATA_BOLD_FONT
                    elif ci == 14 and bal_adv > 0:
                        cell.fill = ADV_FILL
                        cell.font = ADV_FONT
                    elif ci == 15 and bal_owe > 0:
                        cell.fill = DEBT_FILL
                        cell.font = DEBT_FONT
                else:
                    if ci == 10:
                        cell.font = DATA_BOLD_FONT
                    elif ci == 14 and bal_owe > 0:
                        cell.fill = DEBT_FILL
                        cell.font = DEBT_FONT
                    elif ci == 15 and bal_adv > 0:
                        cell.fill = ADV_FILL
                        cell.font = ADV_FONT
            elif ci in (1, 5, 6):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                if ci == 2:
                    cell.font = DATA_BOLD_FONT
        ws1.row_dimensions[r].height = 22

    # Total row
    last_data_r = start_row + len(cust_summaries) - 1
    tot_r = last_data_r + 1 if cust_summaries else start_row
    ws1.cell(tot_r, 2, "TỔNG CỘNG")
    if cust_summaries:
        if is_pur:
            for ci, col_l in ((5, "E"), (6, "F"), (7, "G"), (8, "H"), (10, "J"), (11, "K"), (12, "L"), (13, "M"), (14, "N"), (15, "O")):
                ws1.cell(tot_r, ci, f"=SUM({col_l}{start_row}:{col_l}{last_data_r})")
            ws1.cell(tot_r, 9, f"=J{tot_r}+K{tot_r}-L{tot_r}")
        else:
            for ci, col_l in ((5, "E"), (6, "F"), (7, "G"), (8, "H"), (9, "I"), (11, "K"), (12, "L"), (13, "M"), (14, "N"), (15, "O")):
                ws1.cell(tot_r, ci, f"=SUM({col_l}{start_row}:{col_l}{last_data_r})")
            ws1.cell(tot_r, 10, f"=K{tot_r}+L{tot_r}-M{tot_r}")
    for ci in range(1, 16):
        c = ws1.cell(tot_r, ci)
        c.font = TOTAL_FONT
        c.fill = TOTAL_FILL
        c.border = TOTAL_BORDER
        if ci in range(7, 16):
            c.number_format = "#,##0"
            c.alignment = Alignment(horizontal="right", vertical="center")
        elif ci in (5, 6):
            c.alignment = Alignment(horizontal="center", vertical="center")
        else:
            c.alignment = Alignment(vertical="center")
    ws1.row_dimensions[tot_r].height = 26

    col_widths_1 = {1: 6, 2: 40, 3: 16, 4: 34, 5: 12, 6: 11, 7: 15, 8: 15, 9: 18, 10: 17, 11: 17, 12: 18, 13: 15, 14: 17, 15: 17}
    for ci, w in col_widths_1.items():
        ws1.column_dimensions[get_column_letter(ci)].width = w

    # =========================================================================
    # SHEET 2: So_Chi_Tiet_KH / So_Chi_Tiet_NCC (Header 2 tầng: Row 5, 6 — Freeze A7 — AutoFilter)
    # =========================================================================
    ws2 = wb.create_sheet("So_Chi_Tiet_NCC" if is_pur else "So_Chi_Tiet_KH")
    ws2.freeze_panes = "A7"

    ws2["A1"] = (
        f"SỔ CHI TIẾT CÔNG NỢ NHÀ CUNG CẤP{title_sfx}"
        if is_pur
        else f"SỔ CHI TIẾT CÔNG NỢ KHÁCH HÀNG{title_sfx}"
    )
    ws2["A1"].font = TITLE_FONT
    ws2["A2"] = period_line
    ws2["A2"].font = SUB_FONT
    ws2.row_dimensions[1].height = 24
    ws2.row_dimensions[2].height = 20

    # Gộp dọc A5:A6 .. G5:G6 liền mạch giống Sheet 1, vẫn giữ AutoFilter ở hàng 6
    left_headers_2 = (
        [
            "Nhà cung cấp", "MST", "Ngày", "Loại", "Số chứng từ / Bút toán",
            "Diễn giải / Đơn vị thụ hưởng NH", "Chi tiết hàng hóa / dịch vụ",
        ]
        if is_pur
        else [
            "Khách hàng", "MST", "Ngày", "Loại", "Số chứng từ / Bút toán",
            "Diễn giải / Người chuyển NH", "Chi tiết hàng hóa / dịch vụ",
        ]
    )
    for ci, txt in enumerate(left_headers_2, start=1):
        col_l = get_column_letter(ci)
        ws2.cell(5, ci, txt)
        ws2.merge_cells(f"{col_l}5:{col_l}6")
        for r_h in (5, 6):
            c = ws2.cell(r_h, ci)
            c.fill = HEADER_FILL
            c.font = HEADER_FONT_CLEAN
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = CELL_BORDER

    ws2["H5"] = "SỐ DƯ ĐẦU KỲ"
    ws2["J5"] = "PHÁT SINH"
    ws2["L5"] = "SỐ DƯ CUỐI KỲ"
    ws2.merge_cells("H5:I5")
    ws2.merge_cells("J5:K5")
    ws2.merge_cells("L5:M5")
    for ci in range(8, 14):
        c = ws2.cell(5, ci)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = CELL_BORDER
        if ci in (8, 9):
            c.fill = OPENING_GRP_FILL
            c.font = OPENING_GRP_FONT
        elif ci in (10, 11):
            c.fill = ACTIVITY_GRP_FILL
            c.font = ACTIVITY_GRP_FONT
        else:
            c.fill = CLOSING_GRP_FILL
            c.font = CLOSING_GRP_FONT
    ws2.row_dimensions[5].height = 24

    right_headers_2 = (
        [
            "Nợ \n(Ứng trước NCC)", "Có \n(Phải trả NCC)",
            "Nợ \n(Đã chi NH/TM)", "Có \n(Phải trả HĐ)",
            "Nợ \n(Ứng trước NCC)", "Có \n(Phải trả NCC)",
        ]
        if is_pur
        else [
            "Nợ \n(Phải thu)", "Có \n(KH ứng trước)",
            "Nợ \n(Phải thu)", "Có \n(Đã thu NH/TM)",
            "Nợ \n(Phải thu)", "Có \n(KH ứng trước)",
        ]
    )
    for offset, txt in enumerate(right_headers_2):
        ci = 8 + offset
        c = ws2.cell(6, ci, txt)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT_CLEAN
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = CELL_BORDER
    ws2.row_dimensions[6].height = 32
    ws2.auto_filter.ref = "A6:M6"

    SUBTOTAL_FILL = PatternFill(start_color="E0E7FF", end_color="E0E7FF", fill_type="solid")
    SUBTOTAL_BORDER = Border(
        left=Side(style="thin", color="94A3B8"),
        right=Side(style="thin", color="94A3B8"),
        top=Side(style="thin", color="1E3A5F"),
        bottom=Side(style="medium", color="1E3A5F"),
    )

    def _est_lines(txt: str, max_chars: int) -> int:
        if not txt:
            return 1
        total = 0
        for part in str(txt).split("\n"):
            total += max(1, (len(part) + max_chars - 1) // max_chars)
        return total

    r2 = 7
    for s in cust_summaries:
        detail = get_customer_ledger_detail(
            s["customer_id"],
            direction=dir_val,
            year=year,
            include_opening=include_opening,
            date_from=date_from,
            date_to=date_to,
        )
        events = detail.get("events") or []
        if not events:
            continue
        cust_start_r = r2
        last_run_bal = 0
        for ev in events:
            items_txt = "\n".join(
                f"• {it['item_name']} ({it['quantity']:g} {it['unit']} × {round(it['unit_price'] or 0):,}đ = {(it['total_amount'] or it['amount']):,}đ)"
                if it.get("quantity")
                else f"• {it['item_name']}"
                for it in (ev.get("items") or [])
            )
            if ev["kind"] == "opening":
                kind_lbl = "Đầu kỳ"
                desc_txt = ev.get("description") or "Số dư đầu kỳ"
                ev_fill = EV_OPEN_FILL
            elif ev["kind"] == "invoice":
                kind_lbl = "HĐ Đầu vào" if is_pur else "Hóa đơn"
                prefix_act = "MUA HÀNG" if is_pur else "BÁN HÀNG"
                desc_txt = f"{prefix_act} {ev.get('party_name') or s['canonical_name']}"
                ev_fill = WHITE_FILL
            elif ev["kind"] == "bank":
                kind_lbl = "Chi NH" if is_pur else "Ngân hàng"
                sender = ev.get("bank_sender") or ""
                if is_pur:
                    desc_txt = f"Chi tiền ngân hàng — {sender}" if sender else "Chi tiền ngân hàng"
                else:
                    desc_txt = f"Thu tiền ngân hàng — {sender}" if sender else "Thu tiền ngân hàng"
                ev_fill = EV_BANK_FILL
            elif ev["kind"] == "bank_refund":
                kind_lbl = "Thu hoàn NCC" if is_pur else "Chi hoàn KH"
                sender = ev.get("bank_sender") or ""
                if is_pur:
                    desc_txt = f"Thu tiền NH hoàn từ NCC — {sender}" if sender else "Thu tiền NH hoàn từ NCC"
                else:
                    desc_txt = f"Chi hoàn tiền KH — {sender}" if sender else "Chi hoàn tiền KH"
                ev_fill = EV_REFUND_FILL
            else:
                kind_lbl = "Chi tiền mặt" if is_pur else "Thu tiền mặt"
                desc_txt = ev.get("description") or ("Chi tiền mặt" if is_pur else "Thu tiền mặt")
                ev_fill = EV_CASH_FILL

            u_note = (ev.get("user_note") or "").strip()
            if u_note and ev["kind"] != "manual":
                desc_txt = f"{desc_txt}\n📝 {u_note}"

            run_bal = ev.get("running_balance", 0) or 0
            last_run_bal = run_bal
            bal_owe = run_bal if run_bal > 0 else 0
            bal_adv = abs(run_bal) if run_bal < 0 else 0
            is_opening = ev["kind"] == "opening"
            ev_deb = 0 if is_opening else (ev.get("debit") or 0)
            ev_crd = 0 if is_opening else (ev.get("credit") or 0)
            if is_opening:
                # Chỉ điền 2 cột SỐ DƯ ĐẦU KỲ (H, I); để trống Phát sinh (J, K) và Số dư cuối kỳ (L, M)
                op_col_h = (bal_adv if is_pur else bal_owe) or None
                op_col_i = (bal_owe if is_pur else bal_adv) or None
                vals2 = [
                    s["canonical_name"], s["tax_code"], _fmt_date_vn(ev["date"]), kind_lbl, ev["ref"],
                    desc_txt, items_txt,
                    op_col_h, op_col_i,
                    None, None,
                    None, None,
                ]
            elif is_pur:
                # TK 331: H,I=Đầu kỳ, J=Nợ (Đã chi), K=Có (Phải trả HĐ), L=Nợ (Ứng trước NCC), M=Có (Phải trả NCC)
                vals2 = [
                    s["canonical_name"], s["tax_code"], _fmt_date_vn(ev["date"]), kind_lbl, ev["ref"],
                    desc_txt, items_txt,
                    None, None,
                    ev_crd, ev_deb,
                    bal_adv, bal_owe,
                ]
            else:
                # TK 131: H,I=Đầu kỳ, J=Nợ (Phải thu), K=Có (Đã thu), L=Nợ (Phải thu), M=Có (KH ứng trước)
                vals2 = [
                    s["canonical_name"], s["tax_code"], _fmt_date_vn(ev["date"]), kind_lbl, ev["ref"],
                    desc_txt, items_txt,
                    None, None,
                    ev_deb, ev_crd,
                    bal_owe, bal_adv,
                ]
            for ci, v in enumerate(vals2, start=1):
                cell = ws2.cell(r2, ci, v)
                cell.border = CELL_BORDER
                cell.fill = ev_fill
                cell.font = DATA_FONT
                if ci in (8, 9, 10, 11, 12, 13):
                    cell.number_format = "#,##0"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if is_opening:
                        if is_pur:
                            if ci == 8 and bal_adv > 0:
                                cell.font = ADV_FONT
                            elif ci == 9 and bal_owe > 0:
                                cell.font = DEBT_FONT
                        else:
                            if ci == 8 and bal_owe > 0:
                                cell.font = DEBT_FONT
                            elif ci == 9 and bal_adv > 0:
                                cell.font = ADV_FONT
                    else:
                        if is_pur:
                            if ci == 12 and bal_adv > 0:
                                cell.font = ADV_FONT
                            elif ci == 13 and bal_owe > 0:
                                cell.font = DEBT_FONT
                        else:
                            if ci == 12 and bal_owe > 0:
                                cell.font = DEBT_FONT
                            elif ci == 13 and bal_adv > 0:
                                cell.font = ADV_FONT
                elif ci in (3, 4):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(vertical="center", wrap_text=True)

            n_lines = max(
                _est_lines(s["canonical_name"], 32),
                _est_lines(desc_txt, 33),
                _est_lines(items_txt, 46),
            )
            ws2.row_dimensions[r2].height = max(22, min(180, n_lines * 16 + 6))
            r2 += 1

        # Dòng TỔNG CỘNG của riêng từng KH/NCC (vẫn giữ tên & MST để lọc AutoFilter không bị mất dòng tổng)
        cust_end_r = r2 - 1
        end_owe = last_run_bal if last_run_bal > 0 else 0
        end_adv = abs(last_run_bal) if last_run_bal < 0 else 0
        open_bal_val = int(s.get("opening_balance") or 0)
        open_owe = open_bal_val if open_bal_val > 0 else 0
        open_adv = abs(open_bal_val) if open_bal_val < 0 else 0
        sub_vals = [
            s["canonical_name"],
            s["tax_code"],
            "",
            "Tổng NCC" if is_pur else "Tổng KH",
            "",
            f"TỔNG CỘNG — {s['canonical_name']}",
            "",
            f"=SUM(H{cust_start_r}:H{cust_end_r})",
            f"=SUM(I{cust_start_r}:I{cust_end_r})",
            f"=SUM(J{cust_start_r}:J{cust_end_r})",
            f"=SUM(K{cust_start_r}:K{cust_end_r})",
            end_adv if is_pur else end_owe,
            end_owe if is_pur else end_adv,
        ]
        for ci, v in enumerate(sub_vals, start=1):
            c = ws2.cell(r2, ci, v)
            c.fill = SUBTOTAL_FILL
            c.border = SUBTOTAL_BORDER
            c.font = TOTAL_FONT
            if ci in (8, 9, 10, 11, 12, 13):
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="right", vertical="center")
                if is_pur:
                    if ci == 8 and open_adv > 0:
                        c.font = ADV_FONT
                    elif ci == 9 and open_owe > 0:
                        c.font = DEBT_FONT
                    elif ci == 12 and end_adv > 0:
                        c.font = ADV_FONT
                    elif ci == 13 and end_owe > 0:
                        c.font = DEBT_FONT
                else:
                    if ci == 8 and open_owe > 0:
                        c.font = DEBT_FONT
                    elif ci == 9 and open_adv > 0:
                        c.font = ADV_FONT
                    elif ci == 12 and end_owe > 0:
                        c.font = DEBT_FONT
                    elif ci == 13 and end_adv > 0:
                        c.font = ADV_FONT
            elif ci in (3, 4):
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(vertical="center", wrap_text=True)
        ws2.row_dimensions[r2].height = 25
        r2 += 1

    ws2.auto_filter.ref = f"A6:M{max(6, r2 - 1)}"

    col_widths_2 = {1: 36, 2: 15, 3: 13, 4: 14, 5: 19, 6: 38, 7: 50, 8: 16, 9: 18, 10: 16, 11: 18, 12: 16, 13: 19}
    for ci, w in col_widths_2.items():
        ws2.column_dimensions[get_column_letter(ci)].width = w

    # =========================================================================
    # SHEET 3: Chi_Tiet_Hang_Hoa_Ban_Ra / Chi_Tiet_Hang_Hoa_NCC (Row 1 title, Row 2 period, Row 3 header)
    # =========================================================================
    ws_it = wb.create_sheet("Chi_Tiet_Hang_Hoa_NCC" if is_pur else "Chi_Tiet_Hang_Hoa_Ban_Ra")
    ws_it.append([
        f"CHI TIẾT HÀNG HÓA MUA VÀO TỪ NHÀ CUNG CẤP{title_sfx}"
        if is_pur
        else f"CHI TIẾT HÀNG HÓA BÁN RA CHO KHÁCH HÀNG{title_sfx}"
    ])
    ws_it.append([period_line])
    ws_it.append([
        "Nhà cung cấp" if is_pur else "Khách hàng",
        "MST NCC" if is_pur else "MST KH",
        "Ngày HĐ", "Ký hiệu - Số HĐ", "STT dòng",
        "Tên hàng hóa, dịch vụ", "ĐVT", "Số lượng", "Đơn giá", "Thuế suất",
        "Thành tiền", "Tiền thuế", "Tổng cộng"
    ])
    d_sql, d_params = _build_date_where("i.invoice_date", year, date_from, date_to)
    party_name_col = "i.seller_name" if is_pur else "i.buyer_name"
    party_tax_col = "i.seller_tax_code" if is_pur else "i.buyer_tax_code"
    with get_conn() as conn:
        item_rows = conn.execute(
            f"""
            SELECT {party_name_col} AS party_name, {party_tax_col} AS party_tax,
                   i.invoice_date, i.series, i.invoice_no,
                   it.line_no, it.item_name, it.unit, it.quantity, it.unit_price,
                   it.tax_rate, it.amount, it.tax_amount, it.total_amount
            FROM invoice_items it
            JOIN invoices i ON i.id = it.invoice_id
            WHERE COALESCE(i.direction, 'sale') = ?
              AND COALESCE(i.ledger_status, 'posted') = 'posted'
              AND {VALID_INV_I_STATUS_SQL}
              {d_sql}
            ORDER BY {party_name_col} ASC, i.invoice_date ASC, CAST(i.invoice_no AS INTEGER) ASC, it.line_no ASC
            """,
            [dir_val, *d_params],
        ).fetchall()
    for r in item_rows:
        ws_it.append([
            r["party_name"], r["party_tax"], r["invoice_date"],
            f"{r['series']}-{r['invoice_no']}", r["line_no"],
            r["item_name"], r["unit"], r["quantity"], r["unit_price"],
            r["tax_rate"], r["amount"], r["tax_amount"], r["total_amount"],
        ])
    last_it_r = ws_it.max_row
    if item_rows:
        ws_it.append([
            "", "", "", "", "", "TỔNG CỘNG", "", "", "", "",
            f"=SUM(K4:K{last_it_r})", f"=SUM(L4:L{last_it_r})", f"=SUM(M4:M{last_it_r})",
        ])
    else:
        ws_it.append(["", "", "", "", "", "TỔNG CỘNG", "", "", "", "", 0, 0, 0])
    _style_titled_sheet(ws_it, header_row=3, money_cols={9, 11, 12, 13}, total_row=ws_it.max_row)
    # In đậm dòng ngày tháng năm & đồng bộ bảng màu mới cho Sheet 3
    ws_it["A1"].font = TITLE_FONT
    ws_it["A2"].font = SUB_FONT
    ws_it.row_dimensions[1].height = 24
    ws_it.row_dimensions[2].height = 20
    for r_i in range(4, ws_it.max_row):
        zf = ZEBRA_FILL if (r_i % 2 == 1) else WHITE_FILL
        for ci in range(1, 14):
            c = ws_it.cell(r_i, ci)
            c.fill = zf
            c.font = DATA_FONT
            c.border = CELL_BORDER
    for ci in range(1, 14):
        c = ws_it.cell(ws_it.max_row, ci)
        c.fill = TOTAL_FILL
        c.font = TOTAL_FONT
        c.border = TOTAL_BORDER
    ws_it.row_dimensions[ws_it.max_row].height = 25

    buf = io.BytesIO()
    wb.save(buf)
    prefix_fn = "Tong_Hop_Cong_No_NCC" if is_pur else "Tong_Hop_Cong_No_KH"
    return buf.getvalue(), f"{prefix_fn}_{file_slug}.xlsx"


def export_party_detail_excel_bytes(
    customer_id: int,
    direction: str = "purchase",
    year: str = "",
    date_from: str = "",
    date_to: str = "",
    include_opening: bool = False,
) -> tuple[bytes, str]:
    """Export dedicated Excel file for ONE Supplier or Customer (Chronological Ledger + Goods Items)."""
    is_pur = (direction == "purchase")
    detail = get_customer_ledger_detail(
        customer_id,
        direction="purchase" if is_pur else "sale",
        year=year,
        include_opening=include_opening,
        date_from=date_from,
        date_to=date_to,
    )
    cust = detail.get("customer") or {}
    cname = cust.get("canonical_name") or f"ID_{customer_id}"
    ctax = cust.get("tax_code") or ""
    aliases = detail.get("aliases") or []
    alias_str = ", ".join(a.get("alias_name") or a.get("bank_account") or "" for a in aliases if (a.get("alias_name") or a.get("bank_account")))
    period_txt = _period_label_vn(year, date_from, date_to)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "So_Chi_Tiet_Cong_No"
    role_title = "NHÀ CUNG CẤP" if is_pur else "KHÁCH HÀNG"
    ws.append([f"SỔ CHI TIẾT CÔNG NỢ {role_title}: {cname}"])
    ws.append([f"MST: {ctax or '—'}   |   Kỳ báo cáo: {period_txt}   |   Tên NH / Alias: {alias_str or 'Giống tên HĐ'}"])
    ws.append([])
    ws.append([
        "Ngày", "Loại", "Số chứng từ / Bút toán",
        "Diễn giải / Chi tiết Hóa đơn & Ngân hàng",
        "Chi tiết hàng hóa / dịch vụ",
        "Phải trả (HĐ NCC)" if is_pur else "Phải thu (HĐ)",
        "Đã chi (NH/TM)" if is_pur else "Đã thu (NH/TM)",
        "Dư nợ lũy kế", "Ghi chú"
    ])

    tot_debit = tot_credit = 0
    last_bal = 0
    for ev in detail.get("events") or []:
        tot_debit += ev.get("debit") or 0
        tot_credit += ev.get("credit") or 0
        last_bal = ev.get("running_balance") or 0
        items_txt = "\n".join(
            f"• {it['item_name']} ({it['quantity']:g} {it['unit']} × {round(it['unit_price'] or 0):,}đ = {(it['total_amount'] or it['amount']):,}đ)"
            if it.get("quantity")
            else f"• {it['item_name']}"
            for it in (ev.get("items") or [])
        )
        if ev["kind"] == "opening":
            kind_lbl = "Đầu kỳ"
            desc_txt = ev.get("description") or ""
        elif ev["kind"] == "invoice":
            kind_lbl = "HĐ Đầu vào" if is_pur else "Hóa đơn"
            parts = [ev.get("party_name") or cname]
            if ev.get("amount_before_tax") or ev.get("tax_amount"):
                parts.append(f"Tiền hàng: {ev.get('amount_before_tax', 0):,}đ • VAT: {ev.get('tax_amount', 0):,}đ")
            if ev.get("matched_bank_sender"):
                parts.append(f"NH khớp: {ev['matched_bank_sender']} ({ev.get('matched_tx_ref', '')})")
            desc_txt = "\n".join(parts)
        elif ev["kind"] == "bank":
            kind_lbl = "Chi NH" if is_pur else "Ngân hàng"
            desc_txt = f"{ev.get('bank_sender') or ''}\n{ev.get('description') or ''}".strip()
        elif ev["kind"] == "bank_refund":
            kind_lbl = "Thu hoàn NCC" if is_pur else "Chi hoàn KH"
            desc_txt = f"{ev.get('bank_sender') or ''}\n{ev.get('description') or ''}".strip()
        else:
            kind_lbl = "Chi khác" if is_pur else "Thu khác"
            desc_txt = ev.get("description") or ""

        ws.append([
            ev["date"], kind_lbl, ev["ref"], desc_txt, items_txt,
            ev.get("debit") or 0, ev.get("credit") or 0, last_bal, ev.get("note") or "",
        ])

    ws.append([
        "", "", "", "TỔNG PHÁT SINH & DƯ NỢ CUỐI KỲ", "",
        tot_debit, tot_credit, last_bal, "",
    ])
    _style_titled_sheet(ws, header_row=4, money_cols={6, 7, 8}, total_row=ws.max_row)

    # Sheet 2: Chi tiết Hàng hóa của riêng NCC/KH này
    d_sql, d_params = _build_date_where("i.invoice_date", year, date_from, date_to)
    with get_conn() as conn:
        item_rows = conn.execute(
            f"""
            SELECT i.invoice_date, i.series, i.invoice_no,
                   it.line_no, it.item_name, it.unit, it.quantity, it.unit_price,
                   it.tax_rate, it.amount, it.tax_amount, it.total_amount
            FROM invoice_items it
            JOIN invoices i ON i.id = it.invoice_id
            WHERE i.customer_id = ?
              AND COALESCE(i.direction, 'sale') = ?
              AND COALESCE(i.ledger_status, 'posted') = 'posted'
              AND {VALID_INV_I_STATUS_SQL}
              {d_sql}
            ORDER BY i.invoice_date ASC, CAST(i.invoice_no AS INTEGER) ASC, it.line_no ASC
            """,
            [customer_id, "purchase" if is_pur else "sale", *d_params],
        ).fetchall()

    if item_rows or is_pur:
        ws_it = wb.create_sheet("Chi_Tiet_Hang_Hoa")
        ws_it.append([f"CHI TIẾT HÀNG HÓA — {cname}"])
        ws_it.append([f"MST: {ctax or '—'}   |   Kỳ báo cáo: {period_txt}"])
        ws_it.append([])
        ws_it.append([
            "Ngày HĐ", "Ký hiệu - Số HĐ", "STT dòng",
            "Tên hàng hóa, dịch vụ", "ĐVT", "Số lượng", "Đơn giá", "Thuế suất",
            "Thành tiền", "Tiền thuế", "Tổng cộng"
        ])
        s_amt = s_tax = s_tot = 0
        for r in item_rows:
            s_amt += r["amount"] or 0
            s_tax += r["tax_amount"] or 0
            s_tot += r["total_amount"] or 0
            ws_it.append([
                r["invoice_date"], f"{r['series']}-{r['invoice_no']}", r["line_no"],
                r["item_name"], r["unit"], r["quantity"], r["unit_price"],
                r["tax_rate"], r["amount"], r["tax_amount"], r["total_amount"],
            ])
        ws_it.append(["", "", "", "TỔNG CỘNG", "", "", "", "", s_amt, s_tax, s_tot])
        _style_titled_sheet(ws_it, header_row=4, money_cols={7, 9, 10, 11}, total_row=ws_it.max_row)

    buf = io.BytesIO()
    wb.save(buf)
    prefix = "Cong_No_NCC" if is_pur else "Cong_No_KH"
    slug = _safe_filename_slug(cname)
    yr_sfx = f"_{year}" if (year and str(year).isdigit()) else ""
    return buf.getvalue(), f"{prefix}_{slug}{yr_sfx}.xlsx"
