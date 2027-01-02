import base64
import gzip
import hmac
import json
import mimetypes
import os
import socket
import sqlite3
import subprocess
import sys
import tempfile
import threading
import time
from datetime import datetime
import urllib.parse
import urllib.request
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

APP_VERSION = "2027-01-02-v114"

from db import (
    BASE_DIR,
    DB_PATH,
    init_db,
    get_conn,
    normalize_nfc,
    normalize_text,
    classify_party_kind,
    VALID_INVOICE_STATUS_SQL,
    VALID_INV_I_STATUS_SQL,
    get_company_identity,
    set_company_identity,
    find_or_create_customer,
    add_or_update_alias,
    list_available_years,
    list_import_batches,
    set_batches_ledger_status,
    delete_import_batches,
    create_db_backup,
    list_db_backups,
    restore_db_backup,
    log_action,
    list_action_logs,
    undo_action_log,
    list_exclusion_rules,
    add_exclusion_rule,
    apply_exclusion_rules,
    consolidate_retail_customers,
    now_iso,
)
from parsers import (
    import_parsed_data,
    read_rows_from_bytes,
    parse_rows_with_explicit_mapping,
    save_parsed_records,
    deduplicate_existing_bank_transactions,
    preview_uploaded_file,
)
from reconciler import (
    resolve_bank_customers,
    run_auto_reconcile,
    get_suggestions_for_bank_tx,
    manual_match,
    assign_alias_from_reconciliation,
)
from ledger import get_customer_ledger_summary, get_customer_ledger_detail
from exporter import (
    export_excel_bytes,
    export_customer_all_excel_bytes,
    export_supplier_all_excel_bytes,
    export_party_detail_excel_bytes,
)
from inventory import (
    init_inventory_schema,
    sync_products_from_invoices,
    auto_classify_inventory_products,
    get_inventory_summary,
    get_product_stock_card,
    create_inventory_product,
    update_inventory_product,
    merge_inventory_products,
    unmerge_inventory_alias,
    unmerge_all_inventory_products,
    set_inventory_lot_override,
    set_opening_stock,
    add_inventory_adjustment,
    delete_inventory_adjustment,
    list_inventory_receipts,
    list_inventory_adjustments,
    get_supplier_import_history,
    export_inventory_excel_bytes,
    export_price_list_excel,
)

STATIC_DIR = os.path.join(BASE_DIR, "static")
SAMPLE_FILE = os.path.join(BASE_DIR, "sample_data.csv")
IN_DOCKER = os.environ.get("IN_DOCKER", "").strip().lower() in ("1", "true", "yes")
AUTH_USER = os.environ.get("APP_USER", "").strip()
AUTH_PASS = os.environ.get("APP_PASS", "").strip()
AUTH_USERS_RAW = os.environ.get("APP_USERS", "").strip()


def _load_auth_accounts() -> dict[str, str]:
    """Build {username: password} map from APP_USER/APP_PASS and APP_USERS ('user1:pass1,user2:pass2')."""
    accounts: dict[str, str] = {}
    if AUTH_PASS:
        accounts[AUTH_USER or "admin"] = AUTH_PASS
    if AUTH_USERS_RAW:
        for pair in AUTH_USERS_RAW.split(","):
            pair = pair.strip()
            if ":" in pair:
                u, _, p = pair.partition(":")
                u, p = u.strip(), p.strip()
                if u and p:
                    accounts[u] = p
    return accounts


AUTH_ACCOUNTS = _load_auth_accounts()


def _archive_uploaded_file(fname: str, raw: bytes) -> None:
    """Persist uploaded Excel/CSV files in data/uploads/ so future parser upgrades can auto-reparse without re-uploading."""
    try:
        up_dir = os.path.join(os.path.dirname(os.path.abspath(DB_PATH)), "uploads")
        os.makedirs(up_dir, exist_ok=True)
        safe_name = os.path.basename(fname or "upload.xlsx").replace("/", "_").replace("\\", "_")
        if safe_name:
            with open(os.path.join(up_dir, safe_name), "wb") as f:
                f.write(raw)
    except Exception:
        pass


class AppHandler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        # Clean concise server logs
        sys.stderr.write(f"[HTTP] {self.address_string()} - {format % args}\n")

    def _check_auth(self, path: str) -> bool:
        """Enforce HTTP Basic Auth when APP_PASS or APP_USERS is configured (always allows /api/health)."""
        if not AUTH_ACCOUNTS or path == "/api/health":
            return True
        auth_hdr = self.headers.get("Authorization", "")
        if auth_hdr.startswith("Basic "):
            try:
                decoded = base64.b64decode(auth_hdr[6:].strip()).decode("utf-8", errors="ignore")
                user, _, pwd = decoded.partition(":")
                expected_pwd = AUTH_ACCOUNTS.get(user)
                if expected_pwd is not None and hmac.compare_digest(pwd, expected_pwd):
                    return True
            except Exception:
                pass
        body = b"Yeu cau dang nhap."
        self.send_response(401)
        self.send_header("WWW-Authenticate", 'Basic realm="Phan Mem Hoa Don & Cong No"')
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)
        return False

    def do_HEAD(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        if path == "/api/health":
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.end_headers()
            return
        if not self._check_auth(path):
            return
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.end_headers()

    def _should_gzip(self, body: bytes, content_type: str = "application/json") -> bool:
        if len(body) < 1024:
            return False
        ae = (self.headers.get("Accept-Encoding") or "").lower()
        if "gzip" not in ae:
            return False
        ct = (content_type or "").lower()
        return any(t in ct for t in ("application/json", "text/html", "text/css", "javascript", "text/plain", "text/csv", "svg"))

    def _send_json(self, payload: dict | list, status: int = 200):
        body = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        use_gz = self._should_gzip(body, "application/json")
        if use_gz:
            body = gzip.compress(body, compresslevel=5)
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        if use_gz:
            self.send_header("Content-Encoding", "gzip")
            self.send_header("Vary", "Accept-Encoding")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _send_bytes(self, data: bytes, content_type: str, filename: str | None = None, status: int = 200):
        use_gz = (not filename) and self._should_gzip(data, content_type)
        payload = gzip.compress(data, compresslevel=5) if use_gz else data
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        if use_gz:
            self.send_header("Content-Encoding", "gzip")
            self.send_header("Vary", "Accept-Encoding")
        self.send_header("Content-Length", str(len(payload)))
        self.send_header("Cache-Control", "no-store, no-cache, must-revalidate")
        if filename:
            self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.end_headers()
        self.wfile.write(payload)

    def _read_json_body(self) -> dict:
        length = int(self.headers.get("Content-Length", "0"))
        if length <= 0:
            return {}
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8"))

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        qs = urllib.parse.parse_qs(parsed.query)

        if path == "/api/health":
            return self._send_json({"ok": True, "version": APP_VERSION})
        if not self._check_auth(path):
            return

        try:
            if path == "/api/dashboard":
                return self._handle_dashboard(qs)
            if path == "/api/settings":
                with get_conn() as conn:
                    tax_code, comp_name = get_company_identity(conn)
                return self._send_json({"company_tax_code": tax_code, "company_name": comp_name})
            if path == "/api/invoices":
                return self._handle_list_invoices(qs)
            if path.startswith("/api/invoices/") and path.endswith("/items"):
                parts = path.strip("/").split("/")
                if len(parts) == 4 and parts[2].isdigit():
                    inv_id = int(parts[2])
                    with get_conn() as conn:
                        rows = conn.execute(
                            "SELECT * FROM invoice_items WHERE invoice_id = ? ORDER BY line_no ASC, id ASC",
                            (inv_id,),
                        ).fetchall()
                    return self._send_json([dict(r) for r in rows])
            if path == "/api/reconcile/matches":
                return self._handle_list_matches(qs)
            if path == "/api/bank/all":
                return self._handle_list_all_bank(qs)
            if path == "/api/bank/unmatched":
                return self._handle_unmatched_bank(qs)
            if path == "/api/bank/suggestions":
                tx_id = int(qs.get("bank_tx_id", ["0"])[0])
                tol = int(qs.get("tolerance", ["50000"])[0])
                return self._send_json(get_suggestions_for_bank_tx(tx_id, tol))
            if path == "/api/invoices/unmatched":
                return self._handle_unmatched_invoices(qs)
            if path == "/api/customers":
                return self._handle_list_customers()
            if path == "/api/aliases":
                return self._handle_list_aliases()
            if path == "/api/imports":
                yr = qs.get("year", [""])[0]
                return self._send_json(list_import_batches(year=yr))
            if path == "/api/backups":
                return self._send_json(list_db_backups())
            if path == "/api/history":
                return self._send_json(list_action_logs(limit=100))
            if path == "/api/backups/download":
                # Tạo bản snapshot SQLite online an toàn (tự gộp toàn bộ WAL) để tải 1 file .db duy nhất
                ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                tmp_fd, tmp_path = tempfile.mkstemp(suffix=".db")
                os.close(tmp_fd)
                try:
                    with sqlite3.connect(DB_PATH) as src, sqlite3.connect(tmp_path) as dst:
                        src.backup(dst)
                    with open(tmp_path, "rb") as f:
                        db_bytes = f.read()
                finally:
                    try:
                        os.remove(tmp_path)
                    except OSError:
                        pass
                return self._send_bytes(
                    db_bytes,
                    "application/octet-stream",
                    filename=f"reconcile_{ts}.db",
                )
            if path == "/api/exclusions":
                return self._send_json(list_exclusion_rules())
            if path == "/api/ledger/opening-balances":
                direction = qs.get("direction", ["sale"])[0]
                yr = qs.get("year", [""])[0].strip()
                dir_val = "purchase" if direction == "purchase" else "sale"
                with get_conn() as conn:
                    if yr and yr.isdigit():
                        rows = conn.execute(
                            "SELECT * FROM opening_balances WHERE direction = ? AND fiscal_year = ?",
                            (dir_val, int(yr)),
                        ).fetchall()
                    else:
                        rows = conn.execute(
                            "SELECT * FROM opening_balances WHERE direction = ? ORDER BY fiscal_year ASC",
                            (dir_val,),
                        ).fetchall()
                return self._send_json([dict(r) for r in rows])
            if path == "/api/ledger":
                only_inv = qs.get("only_with_invoices", ["true"])[0].lower() != "false"
                direction = qs.get("direction", ["sale"])[0]
                yr = qs.get("year", [""])[0]
                inc_op = qs.get("include_opening", ["false"])[0].lower() == "true"
                inc_draft = qs.get("include_draft", ["false"])[0].lower() == "true"
                d_from = qs.get("date_from", [""])[0]
                d_to = qs.get("date_to", [""])[0]
                return self._send_json(
                    get_customer_ledger_summary(
                        only_with_invoices=only_inv,
                        direction=direction,
                        year=yr,
                        include_opening=inc_op,
                        include_draft=inc_draft,
                        date_from=d_from,
                        date_to=d_to,
                    )
                )
            if path.startswith("/api/ledger/"):
                cid = int(path.split("/")[-1])
                direction = qs.get("direction", ["sale"])[0]
                yr = qs.get("year", [""])[0]
                inc_op = qs.get("include_opening", ["false"])[0].lower() == "true"
                inc_draft = qs.get("include_draft", ["false"])[0].lower() == "true"
                d_from = qs.get("date_from", [""])[0]
                d_to = qs.get("date_to", [""])[0]
                return self._send_json(
                    get_customer_ledger_detail(
                        cid,
                        direction=direction,
                        year=yr,
                        include_opening=inc_op,
                        include_draft=inc_draft,
                        date_from=d_from,
                        date_to=d_to,
                    )
                )
            if path == "/api/export/excel":
                yr = qs.get("year", [""])[0].strip()
                inc_op = qs.get("include_opening", ["false"])[0].lower() == "true"
                data = export_excel_bytes(year=yr, include_opening=inc_op)
                suffix = f"_{yr}" if (yr and yr.isdigit()) else ""
                return self._send_bytes(
                    data,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    filename=f"Bao_Cao_Doi_Chieu_Cong_No{suffix}.xlsx",
                )
            if path == "/api/inventory/summary":
                yr = qs.get("year", [""])[0].strip()
                d_from = qs.get("date_from", [""])[0].strip()
                d_to = qs.get("date_to", [""])[0].strip()
                inc_un = qs.get("include_untracked", ["false"])[0].lower() == "true"
                inc_op = qs.get("include_opening", ["true"])[0].lower() != "false"
                return self._send_json(
                    get_inventory_summary(
                        year=yr,
                        date_from=d_from,
                        date_to=d_to,
                        include_untracked=inc_un,
                        include_opening=inc_op,
                    )
                )
            if path.startswith("/api/inventory/card/"):
                pid = int(path.split("/")[-1])
                yr = qs.get("year", [""])[0].strip()
                d_from = qs.get("date_from", [""])[0].strip()
                d_to = qs.get("date_to", [""])[0].strip()
                inc_op = qs.get("include_opening", ["true"])[0].lower() != "false"
                return self._send_json(
                    get_product_stock_card(
                        pid,
                        year=yr,
                        date_from=d_from,
                        date_to=d_to,
                        include_opening=inc_op,
                    )
                )
            if path == "/api/inventory/export":
                yr = qs.get("year", [""])[0].strip()
                d_from = qs.get("date_from", [""])[0].strip()
                d_to = qs.get("date_to", [""])[0].strip()
                inc_op = qs.get("include_opening", ["true"])[0].lower() != "false"
                data, fname = export_inventory_excel_bytes(
                    year=yr,
                    date_from=d_from,
                    date_to=d_to,
                    include_opening=inc_op,
                )
                return self._send_bytes(
                    data,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    filename=fname,
                )
            if path == "/api/inventory/export-pricelist":
                yr = qs.get("year", [""])[0].strip()
                cat = qs.get("category", [""])[0].strip()
                data, fname = export_price_list_excel(year=yr, category=cat)
                return self._send_bytes(
                    data,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    filename=fname,
                )
            if path == "/api/inventory/receipts":
                direction = qs.get("direction", ["purchase"])[0].strip()
                yr = qs.get("year", [""])[0].strip()
                d_from = qs.get("date_from", [""])[0].strip()
                d_to = qs.get("date_to", [""])[0].strip()
                return self._send_json(
                    list_inventory_receipts(direction=direction, year=yr, date_from=d_from, date_to=d_to)
                )
            if path == "/api/inventory/adjustments":
                yr = qs.get("year", [""])[0].strip()
                d_from = qs.get("date_from", [""])[0].strip()
                d_to = qs.get("date_to", [""])[0].strip()
                return self._send_json(
                    list_inventory_adjustments(year=yr, date_from=d_from, date_to=d_to)
                )
            if path == "/api/inventory/supplier-history":
                sname = qs.get("supplier", [""])[0].strip()
                yr = qs.get("year", [""])[0].strip()
                d_from = qs.get("date_from", [""])[0].strip()
                d_to = qs.get("date_to", [""])[0].strip()
                return self._send_json(
                    get_supplier_import_history(supplier_name=sname, year=yr, date_from=d_from, date_to=d_to)
                )
            if path == "/api/export/customers-excel":
                yr = qs.get("year", [""])[0].strip()
                d_from = qs.get("date_from", [""])[0].strip()
                d_to = qs.get("date_to", [""])[0].strip()
                inc_op = qs.get("include_opening", ["false"])[0].lower() == "true"
                only_inv = qs.get("only_with_invoices", ["true"])[0].lower() != "false"
                data, fname = export_customer_all_excel_bytes(
                    year=yr,
                    date_from=d_from,
                    date_to=d_to,
                    include_opening=inc_op,
                    only_with_invoices=only_inv,
                )
                return self._send_bytes(
                    data,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    filename=fname,
                )
            if path == "/api/export/suppliers-excel":
                yr = qs.get("year", [""])[0].strip()
                d_from = qs.get("date_from", [""])[0].strip()
                d_to = qs.get("date_to", [""])[0].strip()
                inc_op = qs.get("include_opening", ["false"])[0].lower() == "true"
                only_inv = qs.get("only_with_invoices", ["true"])[0].lower() != "false"
                data, fname = export_supplier_all_excel_bytes(
                    year=yr,
                    date_from=d_from,
                    date_to=d_to,
                    include_opening=inc_op,
                    only_with_invoices=only_inv,
                )
                return self._send_bytes(
                    data,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    filename=fname,
                )
            if path.startswith("/api/export/party-excel/"):
                cid = int(path.split("/")[-1])
                direction = qs.get("direction", ["purchase"])[0].strip()
                yr = qs.get("year", [""])[0].strip()
                d_from = qs.get("date_from", [""])[0].strip()
                d_to = qs.get("date_to", [""])[0].strip()
                inc_op = qs.get("include_opening", ["false"])[0].lower() == "true"
                data, fname = export_party_detail_excel_bytes(
                    customer_id=cid,
                    direction=direction,
                    year=yr,
                    date_from=d_from,
                    date_to=d_to,
                    include_opening=inc_op,
                )
                return self._send_bytes(
                    data,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    filename=fname,
                )

            # Static files
            rel = "index.html" if path in ("/", "") else path.lstrip("/")
            safe_path = os.path.normpath(os.path.join(STATIC_DIR, rel))
            if not safe_path.startswith(STATIC_DIR) or not os.path.isfile(safe_path):
                self._send_json({"error": "Not found"}, status=404)
                return
            ctype, _ = mimetypes.guess_type(safe_path)
            with open(safe_path, "rb") as f:
                self._send_bytes(f.read(), ctype or "application/octet-stream")
        except Exception as e:
            self._send_json({"error": str(e)}, status=500)

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        if not self._check_auth(path):
            return

        try:
            if path == "/api/import":
                length = int(self.headers.get("Content-Length", "0"))
                raw = self.rfile.read(length)
                fname = urllib.parse.unquote(self.headers.get("X-Filename", "upload.csv"))
                _archive_uploaded_file(fname, raw)
                force_dir = self.headers.get("X-Force-Direction", "").strip()
                lstatus = self.headers.get("X-Ledger-Status", "draft").strip() or "draft"
                res = import_parsed_data(fname, raw, force_direction=force_dir or None, ledger_status=lstatus)
                with get_conn() as conn:
                    res["aliases_resolved"] = resolve_bank_customers(conn)
                return self._send_json(res)

            if path == "/api/import/preview":
                length = int(self.headers.get("Content-Length", "0"))
                raw = self.rfile.read(length)
                fname = urllib.parse.unquote(self.headers.get("X-Filename", "upload.xlsx"))
                sheets_hdr = self.headers.get("X-Sheets", "").strip()
                sel_sheets = json.loads(urllib.parse.unquote(sheets_hdr)) if sheets_hdr else None
                res = preview_uploaded_file(fname, raw, selected_sheets=sel_sheets)
                return self._send_json(res)

            if path == "/api/import/mapped":
                length = int(self.headers.get("Content-Length", "0"))
                raw = self.rfile.read(length)
                fname = urllib.parse.unquote(self.headers.get("X-Filename", "upload.xlsx"))
                _archive_uploaded_file(fname, raw)
                doc_type = self.headers.get("X-Doc-Type", "invoice")
                header_row = int(self.headers.get("X-Header-Row", "0"))
                col_map = json.loads(urllib.parse.unquote(self.headers.get("X-Col-Map", "{}")))
                sheets_hdr = self.headers.get("X-Sheets", "").strip()
                sel_sheets = json.loads(urllib.parse.unquote(sheets_hdr)) if sheets_hdr else None
                lstatus = self.headers.get("X-Ledger-Status", "draft").strip() or "draft"
                rows, _ = read_rows_from_bytes(fname, raw, sheet_names=sel_sheets)
                parsed = parse_rows_with_explicit_mapping(rows, doc_type, header_row, col_map)
                force_dir = "purchase" if doc_type == "invoice_purchase" else ("sale" if doc_type == "invoice_sale" else None)
                res = save_parsed_records(fname, parsed, import_mode="mapped", force_direction=force_dir, ledger_status=lstatus)
                with get_conn() as conn:
                    res["aliases_resolved"] = resolve_bank_customers(conn)
                return self._send_json(res)

            if path == "/api/settings":
                body = self._read_json_body()
                tax_code = str(body.get("company_tax_code", "")).strip()
                comp_name = str(body.get("company_name", "")).strip()
                if not tax_code:
                    return self._send_json({"error": "Mã số thuế công ty không được trống"}, status=400)
                set_company_identity(tax_code, comp_name)
                return self._send_json({"ok": True, "company_tax_code": tax_code, "company_name": comp_name})

            if path.startswith("/api/history/undo/"):
                log_id = int(path.split("/")[-1])
                return self._send_json(undo_action_log(log_id))

            if path == "/api/imports/delete":
                body = self._read_json_body()
                batch_ids = [int(x) for x in body.get("batch_ids", [])]
                bpath = create_db_backup("pre_delete_batch", force=True)
                res = delete_import_batches(batch_ids)
                if bpath:
                    with get_conn() as conn:
                        log_action(
                            conn, "batch_delete",
                            f"Xóa {res.get('batches_deleted', len(batch_ids))} đợt nạp dữ liệu",
                            f"Đã xóa {res.get('invoices_deleted', 0)} HĐ, {res.get('bank_deleted', 0)} GD NH",
                            "db_backup", {"filename": os.path.basename(bpath)},
                        )
                return self._send_json(res)

            if path == "/api/imports/post":
                body = self._read_json_body()
                batch_ids = [int(x) for x in body.get("batch_ids", [])]
                res = set_batches_ledger_status(batch_ids, "posted")
                with get_conn() as conn:
                    res["aliases_resolved"] = resolve_bank_customers(conn)
                return self._send_json(res)

            if path == "/api/imports/unpost":
                body = self._read_json_body()
                batch_ids = [int(x) for x in body.get("batch_ids", [])]
                res = set_batches_ledger_status(batch_ids, "draft")
                return self._send_json(res)

            if path == "/api/load-sample":
                if not os.path.isfile(SAMPLE_FILE):
                    return self._send_json({"error": "Không tìm thấy sample_data.csv"}, status=404)
                with open(SAMPLE_FILE, "rb") as f:
                    imp = import_parsed_data("sample_data.csv", f.read(), import_mode="sample")
                rec = run_auto_reconcile(tolerance=100, date_window_days=7)
                return self._send_json({"import": imp, "reconcile": rec})

            if path == "/api/shutdown":
                if IN_DOCKER:
                    return self._send_json({"error": "Shutdown disabled in Docker"}, status=403)
                self._send_json({"ok": True, "version": APP_VERSION})
                threading.Thread(target=self.server.shutdown, daemon=True).start()
                return

            if path == "/api/backups/create":
                created = create_db_backup("manual", force=True)
                return self._send_json({"ok": bool(created), "filename": os.path.basename(created) if created else None})

            if path == "/api/backups/restore":
                body = self._read_json_body()
                res = restore_db_backup(str(body.get("filename", "")))
                return self._send_json(res)

            if path == "/api/reset-all":
                create_db_backup("pre_reset", force=True)
                with get_conn() as conn:
                    conn.executescript(
                        """
                        DELETE FROM reconciliations;
                        DELETE FROM manual_payments;
                        DELETE FROM customer_aliases;
                        DELETE FROM invoices;
                        DELETE FROM bank_transactions;
                        DELETE FROM import_batches;
                        DELETE FROM customers;
                        """
                    )
                return self._send_json({"ok": True})

            if path == "/api/reconcile/auto":
                body = self._read_json_body()
                tol = int(body.get("tolerance", 100))
                days = int(body.get("date_window_days", 7))
                scope = str(body.get("scope", "all") or "all")
                yr = str(body.get("year", "") or "")
                bids = [int(x) for x in body.get("batch_ids", [])] if body.get("batch_ids") else None
                bpath = create_db_backup("pre_auto_reconcile", force=True)
                res = run_auto_reconcile(
                    tolerance=tol,
                    date_window_days=days,
                    scope=scope,
                    year=yr,
                    batch_ids=bids,
                )
                if bpath and res.get("total_matched_now", 0) > 0:
                    with get_conn() as conn:
                        log_action(
                            conn, "auto_reconcile",
                            f"Đối chiếu tự động ({scope}{f' • Năm {yr}' if yr else ''})",
                            f"Khớp thêm {res.get('total_matched_now', 0)} cặp, nhận diện {res.get('aliases_resolved', 0)} GD NH",
                            "db_backup", {"filename": os.path.basename(bpath)},
                        )
                return self._send_json(res)

            if path == "/api/reconcile/manual":
                body = self._read_json_body()
                b_id = int(body["bank_tx_id"])
                inv_ids = [int(x) for x in body.get("invoice_ids", [])]
                res = manual_match(
                    bank_tx_id=b_id,
                    invoice_ids=inv_ids,
                    save_alias=bool(body.get("save_alias", False)),
                    alias_note=str(body.get("alias_note", "")),
                    customer_id=int(body["customer_id"]) if body.get("customer_id") else None,
                )
                with get_conn() as conn:
                    log_action(
                        conn, "match_add",
                        f"Ghép thủ công GD NH #{b_id} ↔ {len(inv_ids)} HĐ",
                        f"Mã HĐ IDs: {', '.join(str(x) for x in inv_ids)}",
                        "delete_reconciliations_by_pair", {"bank_tx_id": b_id, "invoice_ids": inv_ids},
                    )
                return self._send_json(res)

            if path == "/api/reconcile/save-alias":
                body = self._read_json_body()
                res = assign_alias_from_reconciliation(
                    reconciliation_id=int(body["reconciliation_id"]),
                    canonical_name=str(body.get("canonical_name", "")),
                    customer_id=int(body["customer_id"]) if body.get("customer_id") else None,
                    note=str(body.get("note", "")),
                )
                return self._send_json(res)

            if path == "/api/bank/category":
                body = self._read_json_body()
                tx_id = int(body["bank_tx_id"])
                category = body.get("tx_category")
                note = body.get("note", "")
                customer_id = body.get("customer_id")
                save_alias = bool(body.get("save_alias", False))
                with get_conn() as conn:
                    tx = conn.execute("SELECT * FROM bank_transactions WHERE id = ?", (tx_id,)).fetchone()
                    if not tx:
                        return self._send_json({"error": "Không tìm thấy giao dịch"}, status=404)
                    if category:
                        conn.execute(
                            "UPDATE bank_transactions SET tx_category = ?, note = ?, manual_lock = 1 WHERE id = ?",
                            (category, note, tx_id),
                        )
                        log_action(
                            conn, "bank_category",
                            f"Đổi phân loại GD NH {tx['tx_no']}",
                            f"{tx['tx_category']} → {category}" + (f" • {note}" if note else ""),
                            "update_fields",
                            {"table": "bank_transactions", "id": tx_id, "fields": {"tx_category": tx["tx_category"], "note": tx["note"]}},
                        )
                    elif not customer_id and "note" in body:
                        conn.execute(
                            "UPDATE bank_transactions SET note = ? WHERE id = ?",
                            (note, tx_id),
                        )
                        log_action(
                            conn, "note_update",
                            f"Sửa ghi chú GD NH {tx['tx_no']}",
                            note or "(Xóa ghi chú)",
                            "update_fields",
                            {"table": "bank_transactions", "id": tx_id, "fields": {"note": tx["note"]}},
                        )
                    if customer_id:
                        cid = int(customer_id)
                        # If user explicitly assigns a customer/supplier to an 'ignored' bank tx, auto-restore it to active!
                        if not category and (tx["tx_category"] or "") in ("ignored", "debit_ignored", "internal_transfer"):
                            is_deb_tx = (tx["debit_amount"] or 0) > 0 and (tx["credit_amount"] or 0) == 0
                            restored_cat = "debit_expense" if is_deb_tx else "sale_inflow"
                            conn.execute("UPDATE bank_transactions SET tx_category = ? WHERE id = ?", (restored_cat, tx_id))
                        conn.execute(
                            "UPDATE bank_transactions SET customer_id = ?, manual_lock = 1, note = CASE WHEN ? != '' THEN ? ELSE note END WHERE id = ?",
                            (cid, note, note, tx_id),
                        )
                        # Remember detached reconciliations so auto-reconcile NEVER re-creates them
                        old_recs = conn.execute(
                            """
                            SELECT bank_tx_id, invoice_id FROM reconciliations
                            WHERE bank_tx_id = ?
                              AND invoice_id IN (
                                  SELECT id FROM invoices WHERE customer_id IS NOT NULL AND customer_id != ?
                              )
                            """,
                            (tx_id, cid),
                        ).fetchall()
                        for orow in old_recs:
                            conn.execute(
                                "INSERT OR IGNORE INTO rejected_matches (bank_tx_id, invoice_id, created_at) VALUES (?, ?, ?)",
                                (orow["bank_tx_id"], orow["invoice_id"], now_iso()),
                            )
                        # Detach any old reconciliation linking this bank tx to a DIFFERENT customer's invoice
                        conn.execute(
                            """
                            DELETE FROM reconciliations
                            WHERE bank_tx_id = ?
                              AND invoice_id IN (
                                  SELECT id FROM invoices WHERE customer_id IS NOT NULL AND customer_id != ?
                              )
                            """,
                            (tx_id, cid),
                        )
                        if save_alias:
                            sender = tx["extracted_sender"] or tx["raw_counterparty"] or ""
                            add_or_update_alias(
                                conn,
                                customer_id=cid,
                                alias_name=sender,
                                bank_account=tx["counterparty_account"] or "",
                                bank_name=tx["counterparty_bank"] or "",
                                note=note or "Gán khách hàng từ giao dịch NH",
                            )
                            resolve_bank_customers(conn)
                return self._send_json({"ok": True})

            if path == "/api/bank/bulk-category":
                body = self._read_json_body()
                ids = [int(x) for x in body.get("bank_tx_ids", [])]
                cat = body.get("tx_category", "ignored")
                note = body.get("note", "")
                if not ids:
                    return self._send_json({"updated": 0})
                ph = ",".join("?" for _ in ids)
                with get_conn() as conn:
                    cur = conn.execute(
                        f"UPDATE bank_transactions SET tx_category = ?, note = CASE WHEN ? != '' THEN ? ELSE note END WHERE id IN ({ph})",
                        [cat, note, note, *ids],
                    )
                return self._send_json({"updated": cur.rowcount})

            if path == "/api/exclusions":
                body = self._read_json_body()
                res = add_exclusion_rule(
                    rule_type=str(body.get("rule_type", "sender")),
                    pattern=str(body.get("pattern", "")),
                    note=str(body.get("note", "")),
                )
                return self._send_json(res)

            if path == "/api/exclusions/apply":
                with get_conn() as conn:
                    cnt = apply_exclusion_rules(conn)
                return self._send_json({"applied_count": cnt})

            if path == "/api/customers":
                body = self._read_json_body()
                cname = (body.get("canonical_name") or "").strip()
                if not cname:
                    return self._send_json({"error": "Tên khách hàng không được trống"}, status=400)
                with get_conn() as conn:
                    cid = find_or_create_customer(
                        conn,
                        canonical_name=cname,
                        tax_code=body.get("tax_code", ""),
                        address=body.get("address", ""),
                        note=body.get("note", ""),
                        customer_type=body.get("customer_type", ""),
                        party_role=body.get("party_role", "customer"),
                    )
                    if body.get("add_self_alias"):
                        add_or_update_alias(conn, cid, alias_name=cname, note=body.get("note", ""))
                return self._send_json({"customer_id": cid})

            if path == "/api/bank/deduplicate":
                bpath = create_db_backup("pre_bank_dedup", force=True)
                with get_conn() as conn:
                    res = deduplicate_existing_bank_transactions(conn)
                    res["aliases_resolved"] = resolve_bank_customers(conn)
                    if bpath and res.get("removed_count", 0) > 0:
                        log_action(
                            conn, "bank_dedup",
                            f"Lọc trùng NH (xóa {res['removed_count']} dòng)",
                            f"Gộp {res['merged_groups']} nhóm, tự gán thêm {res['aliases_resolved']} GD NH",
                            "db_backup", {"filename": os.path.basename(bpath)},
                        )
                return self._send_json(res)

            if path == "/api/bank/resolve-customers":
                with get_conn() as conn:
                    resolved = resolve_bank_customers(conn)
                return self._send_json({"resolved": resolved})

            if path == "/api/bank/unassign":
                body = self._read_json_body()
                tx_id = int(body["bank_tx_id"])
                with get_conn() as conn:
                    tx = conn.execute("SELECT id, tx_no, customer_id, ledger_target FROM bank_transactions WHERE id = ?", (tx_id,)).fetchone()
                    if not tx:
                        return self._send_json({"error": "Không tìm thấy giao dịch ngân hàng"}, status=404)
                    for orow in conn.execute("SELECT bank_tx_id, invoice_id FROM reconciliations WHERE bank_tx_id = ?", (tx_id,)).fetchall():
                        conn.execute(
                            "INSERT OR IGNORE INTO rejected_matches (bank_tx_id, invoice_id, created_at) VALUES (?, ?, ?)",
                            (orow["bank_tx_id"], orow["invoice_id"], now_iso()),
                        )
                    del_rec = conn.execute("DELETE FROM reconciliations WHERE bank_tx_id = ?", (tx_id,)).rowcount
                    conn.execute("UPDATE bank_transactions SET customer_id = NULL, ledger_target = '', manual_lock = 1 WHERE id = ?", (tx_id,))
                    log_action(
                        conn, "bank_unassign",
                        f"Gỡ gán GD NH {tx['tx_no']} khỏi công nợ",
                        f"Bỏ gán customer_id={tx['customer_id']} và gỡ {del_rec} liên kết khớp HĐ (đã khóa chống tự ghi đè)",
                        "none", {},
                    )
                return self._send_json({"ok": True, "bank_tx_id": tx_id, "unmatched_reconciliations": del_rec})

            if path == "/api/invoices/assign":
                body = self._read_json_body()
                inv_id = int(body["invoice_id"])
                cid = int(body["customer_id"])
                with get_conn() as conn:
                    inv = conn.execute("SELECT id, series, invoice_no, customer_id FROM invoices WHERE id = ?", (inv_id,)).fetchone()
                    if not inv:
                        return self._send_json({"error": "Không tìm thấy hóa đơn"}, status=404)
                    cust = conn.execute("SELECT id, canonical_name FROM customers WHERE id = ?", (cid,)).fetchone()
                    if not cust:
                        return self._send_json({"error": "Không tìm thấy khách hàng / nhà cung cấp"}, status=404)
                    conn.execute("UPDATE invoices SET customer_id = ?, manual_lock = 1 WHERE id = ?", (cid, inv_id))
                    for orow in conn.execute(
                        """
                        SELECT bank_tx_id, invoice_id FROM reconciliations
                        WHERE invoice_id = ?
                          AND bank_tx_id IN (
                              SELECT id FROM bank_transactions WHERE customer_id IS NOT NULL AND customer_id != ?
                          )
                        """,
                        (inv_id, cid),
                    ).fetchall():
                        conn.execute(
                            "INSERT OR IGNORE INTO rejected_matches (bank_tx_id, invoice_id, created_at) VALUES (?, ?, ?)",
                            (orow["bank_tx_id"], orow["invoice_id"], now_iso()),
                        )
                    # Detach any reconciliation linking this invoice to a DIFFERENT customer's bank tx
                    del_rec = conn.execute(
                        """
                        DELETE FROM reconciliations
                        WHERE invoice_id = ?
                          AND bank_tx_id IN (
                              SELECT id FROM bank_transactions WHERE customer_id IS NOT NULL AND customer_id != ?
                          )
                        """,
                        (inv_id, cid),
                    ).rowcount
                    log_action(
                        conn, "invoice_assign",
                        f"Gán HĐ {inv['series']}-{inv['invoice_no']} → {cust['canonical_name']}",
                        f"Đổi customer_id {inv['customer_id']} → {cid}" + (f" (gỡ {del_rec} khớp NH cũ)" if del_rec else ""),
                        "update_fields",
                        {"table": "invoices", "id": inv_id, "fields": {"customer_id": inv["customer_id"]}},
                    )
                return self._send_json({"ok": True, "invoice_id": inv_id, "customer_id": cid, "unmatched_reconciliations": del_rec})

            if path == "/api/invoices/unassign":
                body = self._read_json_body()
                inv_id = int(body["invoice_id"])
                with get_conn() as conn:
                    inv = conn.execute("SELECT id, series, invoice_no, customer_id FROM invoices WHERE id = ?", (inv_id,)).fetchone()
                    if not inv:
                        return self._send_json({"error": "Không tìm thấy hóa đơn"}, status=404)
                    for orow in conn.execute("SELECT bank_tx_id, invoice_id FROM reconciliations WHERE invoice_id = ?", (inv_id,)).fetchall():
                        conn.execute(
                            "INSERT OR IGNORE INTO rejected_matches (bank_tx_id, invoice_id, created_at) VALUES (?, ?, ?)",
                            (orow["bank_tx_id"], orow["invoice_id"], now_iso()),
                        )
                    del_rec = conn.execute("DELETE FROM reconciliations WHERE invoice_id = ?", (inv_id,)).rowcount
                    conn.execute("UPDATE invoices SET customer_id = NULL, manual_lock = 1 WHERE id = ?", (inv_id,))
                    log_action(
                        conn, "invoice_unassign",
                        f"Gỡ gán HĐ {inv['series']}-{inv['invoice_no']} khỏi công nợ",
                        f"Bỏ gán customer_id={inv['customer_id']} và gỡ {del_rec} liên kết khớp NH (đã khóa chống tự ghi đè)",
                        "update_fields",
                        {"table": "invoices", "id": inv_id, "fields": {"customer_id": inv["customer_id"]}},
                    )
                return self._send_json({"ok": True, "invoice_id": inv_id, "unmatched_reconciliations": del_rec})

            if path == "/api/bank/ledger-target":
                body = self._read_json_body()
                tx_id = int(body["bank_tx_id"])
                target = str(body.get("ledger_target") or "").strip().lower()
                if target not in ("", "customer", "supplier"):
                    return self._send_json({"error": "ledger_target không hợp lệ"}, status=400)
                with get_conn() as conn:
                    tx = conn.execute("SELECT id, tx_no FROM bank_transactions WHERE id = ?", (tx_id,)).fetchone()
                    if not tx:
                        return self._send_json({"error": "Không tìm thấy giao dịch ngân hàng"}, status=404)
                    conn.execute("UPDATE bank_transactions SET ledger_target = ?, manual_lock = 1 WHERE id = ?", (target, tx_id))
                    lbl = "Công nợ NCC" if target == "supplier" else ("Công nợ KH" if target == "customer" else "Tự động")
                    log_action(
                        conn, "bank_ledger_target",
                        f"Chuyển GD NH {tx['tx_no']} sang {lbl}",
                        f"Đặt ledger_target='{target}'",
                        "none", {},
                    )
                return self._send_json({"ok": True, "bank_tx_id": tx_id, "ledger_target": target})

            if path == "/api/customers/zalo":
                body = self._read_json_body()
                cid = int(body["customer_id"])
                zalo_name = normalize_nfc(body.get("zalo_name") or "").strip()
                with get_conn() as conn:
                    conn.execute("UPDATE customers SET zalo_name = ? WHERE id = ?", (zalo_name, cid))
                return self._send_json({"ok": True, "customer_id": cid, "zalo_name": zalo_name})

            if path == "/api/customers/update":
                body = self._read_json_body()
                cid = int(body["customer_id"])
                cname = normalize_nfc(body.get("canonical_name"))
                if not cname:
                    return self._send_json({"error": "Tên khách hàng không được trống"}, status=400)
                with get_conn() as conn:
                    conn.execute(
                        """
                        UPDATE customers
                        SET canonical_name = ?, normalized_name = ?, customer_type = ?,
                            party_role = COALESCE(?, party_role), tax_code = ?, note = ?
                        WHERE id = ?
                        """,
                        (
                            cname,
                            normalize_text(cname),
                            normalize_nfc(body.get("customer_type", "HKD / Công ty")) or "HKD / Công ty",
                            body.get("party_role"),
                            normalize_nfc(body.get("tax_code", "")),
                            normalize_nfc(body.get("note", "")),
                            cid,
                        ),
                    )
                return self._send_json({"ok": True})

            if path == "/api/ledger/opening-balance":
                body = self._read_json_body()
                cid = int(body.get("customer_id") or 0)
                direction = "purchase" if (body.get("direction") == "purchase") else "sale"
                fyear = int(body.get("fiscal_year") or 2025)
                amount = int(round(float(body.get("amount") or 0)))
                note = (body.get("note") or "").strip()
                if cid <= 0 or fyear < 2000 or fyear > 2100:
                    return self._send_json({"error": "Thiếu đối tượng hoặc năm tài chính không hợp lệ"}, status=400)
                with get_conn() as conn:
                    if amount == 0 and not note:
                        conn.execute(
                            "DELETE FROM opening_balances WHERE customer_id = ? AND direction = ? AND fiscal_year = ?",
                            (cid, direction, fyear),
                        )
                    else:
                        conn.execute(
                            """
                            INSERT INTO opening_balances (customer_id, direction, fiscal_year, amount, note, updated_at)
                            VALUES (?, ?, ?, ?, ?, datetime('now', 'localtime'))
                            ON CONFLICT(customer_id, direction, fiscal_year)
                            DO UPDATE SET amount = excluded.amount, note = excluded.note, updated_at = excluded.updated_at
                            """,
                            (cid, direction, fyear, amount, note),
                        )
                return self._send_json({"ok": True, "customer_id": cid, "direction": direction, "fiscal_year": fyear, "amount": amount})

            if path == "/api/ledger/note":
                body = self._read_json_body()
                etype = (body.get("entity_type") or "").strip().lower()
                eid = int(body.get("entity_id") or 0)
                note = normalize_nfc(body.get("note"))
                table_map = {
                    "customer": "customers",
                    "invoice": "invoices",
                    "bank": "bank_transactions",
                    "manual": "manual_payments",
                }
                tbl = table_map.get(etype)
                if not tbl or eid <= 0:
                    return self._send_json({"error": "Thiếu loại đối tượng hoặc ID hợp lệ"}, status=400)
                with get_conn() as conn:
                    conn.execute(f"UPDATE {tbl} SET note = ? WHERE id = ?", (note, eid))
                return self._send_json({"ok": True, "entity_type": etype, "entity_id": eid, "note": note})

            if path == "/api/customers/bulk-delete":
                body = self._read_json_body()
                ids = [int(x) for x in body.get("customer_ids", [])]
                if not ids:
                    return self._send_json({"deleted": 0})
                ph = ",".join("?" for _ in ids)
                with get_conn() as conn:
                    cur = conn.execute(f"DELETE FROM customers WHERE id IN ({ph})", ids)
                return self._send_json({"deleted": cur.rowcount})

            if path == "/api/aliases":
                body = self._read_json_body()
                cid = body.get("customer_id")
                cname = (body.get("canonical_name") or "").strip()
                ctype = (body.get("customer_type") or "").strip()
                prole = (body.get("party_role") or "customer").strip()
                with get_conn() as conn:
                    if not cid:
                        if not cname:
                            return self._send_json({"error": "Cần chọn hoặc nhập tên Khách hàng / NCC chuẩn"}, status=400)
                        cid = find_or_create_customer(conn, canonical_name=cname, customer_type=ctype, party_role=prole)
                    elif ctype:
                        conn.execute("UPDATE customers SET customer_type = ? WHERE id = ?", (ctype, int(cid)))

                    raw_aliases = [x.strip() for x in str(body.get("alias_name", "")).splitlines() if x.strip()]
                    if not raw_aliases:
                        raw_aliases = [""]
                    last_aid = None
                    for al in raw_aliases:
                        last_aid = add_or_update_alias(
                            conn,
                            customer_id=int(cid),
                            alias_name=al,
                            bank_account=body.get("bank_account", ""),
                            bank_name=body.get("bank_name", ""),
                            keyword=body.get("keyword", ""),
                            note=body.get("note", ""),
                        )
                        # If adding an alias to a real customer, remove any conflicting alias on retail placeholders
                        nal = normalize_text(al)
                        if nal:
                            conn.execute(
                                """
                                DELETE FROM customer_aliases
                                WHERE normalized_alias = ?
                                  AND customer_id != ?
                                  AND customer_id IN (
                                      SELECT id FROM customers
                                      WHERE normalized_name IN ('NGUOI MUA KHONG CUNG CAP THONG TIN', 'BAN CHO NGUOI TIEU DUNG')
                                  )
                                """,
                                (nal, int(cid)),
                            )
                    resolved = resolve_bank_customers(conn)
                return self._send_json({"alias_id": last_aid, "resolved_transactions": resolved})

            if path == "/api/aliases/update":
                body = self._read_json_body()
                aid = int(body["alias_id"])
                cid = int(body["customer_id"]) if body.get("customer_id") else None
                cname = normalize_nfc(body.get("canonical_name"))
                ctype = normalize_nfc(body.get("customer_type"))
                alias_name = normalize_nfc(body.get("alias_name"))
                with get_conn() as conn:
                    if not cid and cname:
                        cid = find_or_create_customer(conn, canonical_name=cname, customer_type=ctype)
                    if cid and ctype:
                        conn.execute("UPDATE customers SET customer_type = ? WHERE id = ?", (ctype, cid))
                    if cid:
                        conn.execute(
                            """
                            UPDATE customer_aliases
                            SET customer_id = ?, alias_name = ?, normalized_alias = ?,
                                bank_account = ?, bank_name = ?, keyword = ?, note = ?
                            WHERE id = ?
                            """,
                            (
                                cid,
                                alias_name,
                                normalize_text(alias_name),
                                normalize_nfc(body.get("bank_account")),
                                normalize_nfc(body.get("bank_name")),
                                normalize_nfc(body.get("keyword")),
                                normalize_nfc(body.get("note")),
                                aid,
                            ),
                        )
                    resolved = resolve_bank_customers(conn)
                return self._send_json({"ok": True, "resolved_transactions": resolved})

            if path == "/api/aliases/bulk-delete":
                body = self._read_json_body()
                ids = [int(x) for x in body.get("alias_ids", [])]
                if not ids:
                    return self._send_json({"deleted": 0})
                ph = ",".join("?" for _ in ids)
                with get_conn() as conn:
                    cur = conn.execute(f"DELETE FROM customer_aliases WHERE id IN ({ph})", ids)
                return self._send_json({"deleted": cur.rowcount})

            if path == "/api/load-customer-excel":
                target = os.path.join(BASE_DIR, "DANH SÁCH KHÁCH HÀNG-GỘP TÊN.xlsx")
                if not os.path.isfile(target):
                    return self._send_json({"error": "Không tìm thấy file DANH SÁCH KHÁCH HÀNG-GỘP TÊN.xlsx"}, status=404)
                with open(target, "rb") as f:
                    imp = import_parsed_data("DANH SÁCH KHÁCH HÀNG-GỘP TÊN.xlsx", f.read(), import_mode="auto")
                with get_conn() as conn:
                    resolved = resolve_bank_customers(conn)
                return self._send_json({"import": imp, "resolved_transactions": resolved})

            if path == "/api/customers/consolidate-retail":
                body = self._read_json_body()
                cutoff = str(body.get("cutoff_date") or "2026-07-05").strip()
                res = consolidate_retail_customers(cutoff_date=cutoff)
                return self._send_json(res)

            if path == "/api/inventory/sync":
                return self._send_json(sync_products_from_invoices())

            if path == "/api/inventory/auto-classify":
                body = self._read_json_body()
                return self._send_json(
                    auto_classify_inventory_products(force=bool(body.get("force")))
                )

            if path == "/api/inventory/product/create":
                body = self._read_json_body()
                return self._send_json(
                    create_inventory_product(
                        canonical_name=str(body.get("canonical_name") or ""),
                        sku=str(body.get("sku") or ""),
                        base_unit=str(body.get("base_unit") or "Kg"),
                        category=str(body.get("category") or "Thực Phẩm Khác"),
                        sale_price=float(body.get("sale_price") or 0),
                        min_stock=float(body.get("min_stock") or 0),
                        note=str(body.get("note") or ""),
                    )
                )

            if path == "/api/inventory/product/update":
                body = self._read_json_body()
                return self._send_json(
                    update_inventory_product(
                        product_id=int(body["product_id"]),
                        canonical_name=str(body.get("canonical_name") or ""),
                        sku=str(body.get("sku") or ""),
                        base_unit=str(body.get("base_unit") or ""),
                        category=str(body.get("category") or "Thực Phẩm Khác"),
                        sub_group=str(body.get("sub_group") or ""),
                        packing=str(body.get("packing") or ""),
                        cost_min=int(body.get("cost_min") or 0),
                        cost_max=int(body.get("cost_max") or 0),
                        company_price=float(body.get("company_price") or body.get("sale_price") or 0),
                        retail_price=float(body.get("retail_price") or 0),
                        price_tag=str(body.get("price_tag") or ""),
                        track_stock=1 if body.get("track_stock", True) else 0,
                        min_stock=float(body.get("min_stock") or 0),
                        sale_price=float(body.get("sale_price") or body.get("company_price") or 0),
                        note=str(body.get("note") or ""),
                    )
                )

            if path == "/api/inventory/product/merge":
                body = self._read_json_body()
                return self._send_json(
                    merge_inventory_products(
                        source_product_id=int(body["source_product_id"]),
                        target_product_id=int(body["target_product_id"]),
                        conversion_factor=float(body.get("conversion_factor") or 1.0),
                        force_price_override=bool(body.get("force_price_override")),
                    )
                )

            if path == "/api/inventory/product/unmerge":
                body = self._read_json_body()
                return self._send_json(
                    unmerge_inventory_alias(alias_id=int(body["alias_id"]))
                )

            if path == "/api/inventory/product/unmerge-all":
                return self._send_json(unmerge_all_inventory_products())

            if path == "/api/inventory/lot-override":
                body = self._read_json_body()
                raw_k = body.get("target_lot_key")
                t_key = None if (raw_k is None or raw_k == "") else int(raw_k)
                return self._send_json(
                    set_inventory_lot_override(
                        invoice_item_id=int(body["invoice_item_id"]),
                        product_id=int(body["product_id"]),
                        target_lot_key=t_key,
                    )
                )

            if path == "/api/inventory/opening":
                body = self._read_json_body()
                return self._send_json(
                    set_opening_stock(
                        product_id=int(body["product_id"]),
                        fiscal_year=str(body.get("fiscal_year") or "2026"),
                        opening_qty=float(body.get("opening_qty") or 0),
                        opening_value=int(body.get("opening_value") or 0),
                        note=str(body.get("note") or ""),
                    )
                )

            if path == "/api/inventory/adjustment":
                body = self._read_json_body()
                return self._send_json(
                    add_inventory_adjustment(
                        product_id=int(body["product_id"]),
                        adj_date=str(body.get("adj_date") or ""),
                        adj_type=str(body.get("adj_type") or "audit"),
                        qty_delta=float(body.get("qty_delta") or 0),
                        unit_cost=float(body.get("unit_cost") or 0),
                        note=str(body.get("note") or ""),
                    )
                )

            if path == "/api/ledger/manual-payment":
                body = self._read_json_body()
                cid = int(body["customer_id"])
                direction = "purchase" if body.get("direction") == "purchase" else "sale"
                opp_dir = "purchase" if direction == "sale" else "sale"
                pay_date = body["pay_date"]
                amt = int(body["amount"])
                ptype = body.get("payment_type", "Tiền mặt")
                note = (body.get("note") or "").strip()
                auto_offset = bool(body.get("auto_offset", False)) and ("bù trừ" in ptype.lower())
                ts_now = now_iso()
                with get_conn() as conn:
                    cur = conn.execute(
                        """
                        INSERT INTO manual_payments (customer_id, direction, pay_date, amount, payment_type, note, created_at)
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                        """,
                        (cid, direction, pay_date, amt, ptype, note, ts_now),
                    )
                    pid = cur.lastrowid
                    mirror_id = None
                    if auto_offset:
                        src_lbl = "Phải thu KH" if direction == "sale" else "Phải trả NCC"
                        mirror_note = f"[Tự cấn trừ từ {src_lbl}] {note}".strip()
                        cur_m = conn.execute(
                            """
                            INSERT INTO manual_payments (customer_id, direction, pay_date, amount, payment_type, note, created_at)
                            VALUES (?, ?, ?, ?, ?, ?, ?)
                            """,
                            (cid, opp_dir, pay_date, amt, ptype, mirror_note, ts_now),
                        )
                        mirror_id = cur_m.lastrowid
                        log_action(
                            conn, "manual_pay_offset",
                            f"Bù trừ 2 chiều KH ↔ NCC: {amt:,}đ",
                            f"Ngày {pay_date} • Tự cấn trừ sang {'Nhà cung cấp' if opp_dir == 'purchase' else 'Khách hàng'} • {note}",
                            "delete_rows", {"table": "manual_payments", "ids": [pid, mirror_id]},
                        )
                    else:
                        log_action(
                            conn, "manual_pay_add",
                            f"Thêm phiếu {'chi' if direction == 'purchase' else 'thu'} {amt:,}đ",
                            f"Ngày {pay_date} • {note}",
                            "delete_row", {"table": "manual_payments", "id": pid},
                        )
                return self._send_json({"ok": True, "id": pid, "mirrored": bool(mirror_id), "mirror_id": mirror_id, "mirror_direction": opp_dir if mirror_id else None})

            self._send_json({"error": "Endpoint not found"}, status=404)
        except Exception as e:
            self._send_json({"error": str(e)}, status=500)

    def do_DELETE(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        if not self._check_auth(path):
            return
        try:
            if path.startswith("/api/reconcile/matches/"):
                rec_id = int(path.split("/")[-1])
                with get_conn() as conn:
                    old = conn.execute("SELECT * FROM reconciliations WHERE id = ?", (rec_id,)).fetchone()
                    if old:
                        conn.execute(
                            "INSERT OR IGNORE INTO rejected_matches (bank_tx_id, invoice_id, created_at) VALUES (?, ?, ?)",
                            (old["bank_tx_id"], old["invoice_id"], now_iso()),
                        )
                        log_action(
                            conn, "match_delete",
                            f"Hủy ghép cặp #{rec_id} (NH #{old['bank_tx_id']} ↔ HĐ #{old['invoice_id']})",
                            f"Số tiền khớp: {int(old['matched_amount'] or 0):,}đ (đã khóa không tự ghép lại cặp này)",
                            "restore_row", {"table": "reconciliations", "data": dict(old)},
                        )
                    conn.execute("DELETE FROM reconciliations WHERE id = ?", (rec_id,))
                return self._send_json({"ok": True})

            if path.startswith("/api/aliases/"):
                aid = int(path.split("/")[-1])
                with get_conn() as conn:
                    conn.execute("DELETE FROM customer_aliases WHERE id = ?", (aid,))
                return self._send_json({"ok": True})

            if path.startswith("/api/customers/"):
                cid = int(path.split("/")[-1])
                with get_conn() as conn:
                    conn.execute("DELETE FROM customers WHERE id = ?", (cid,))
                return self._send_json({"ok": True})

            if path.startswith("/api/inventory/adjustment/"):
                aid = int(path.split("/")[-1])
                return self._send_json(delete_inventory_adjustment(aid))

            if path.startswith("/api/exclusions/"):
                eid = int(path.split("/")[-1])
                with get_conn() as conn:
                    conn.execute("DELETE FROM exclusion_rules WHERE id = ?", (eid,))
                return self._send_json({"ok": True})

            if path.startswith("/api/ledger/manual-payment/"):
                pid = int(path.split("/")[-1])
                deleted_mirror = False
                with get_conn() as conn:
                    old = conn.execute("SELECT * FROM manual_payments WHERE id = ?", (pid,)).fetchone()
                    if old:
                        old_d = dict(old)
                        rows_to_restore = [old_d]
                        opp_dir = "purchase" if (old["direction"] or "sale") == "sale" else "sale"
                        ptype_low = (old["payment_type"] or "").lower()
                        note_str = (old["note"] or "").strip()
                        mirror_row = None
                        if "bù trừ" in ptype_low or "[tự cấn trừ" in note_str.lower():
                            mirror_row = conn.execute(
                                """
                                SELECT * FROM manual_payments
                                WHERE customer_id = ?
                                  AND COALESCE(direction, 'sale') = ?
                                  AND pay_date = ?
                                  AND amount = ?
                                  AND id != ?
                                ORDER BY CASE WHEN created_at = ? THEN 0 ELSE 1 END, id DESC
                                LIMIT 1
                                """,
                                (old["customer_id"], opp_dir, old["pay_date"], old["amount"], pid, old["created_at"]),
                            ).fetchone()
                        if mirror_row:
                            rows_to_restore.append(dict(mirror_row))
                            conn.execute("DELETE FROM manual_payments WHERE id = ?", (mirror_row["id"],))
                            deleted_mirror = True
                            log_action(
                                conn, "manual_pay_delete_offset",
                                f"Xóa bù trừ 2 chiều KH ↔ NCC: {int(old['amount'] or 0):,}đ",
                                f"Ngày {old['pay_date']} • Đã xóa luôn phiếu đối ứng bên {'Nhà cung cấp' if opp_dir == 'purchase' else 'Khách hàng'}",
                                "restore_rows", {"table": "manual_payments", "rows": rows_to_restore},
                            )
                        else:
                            log_action(
                                conn, "manual_pay_delete",
                                f"Xóa phiếu {'chi' if old['direction'] == 'purchase' else 'thu'} {int(old['amount'] or 0):,}đ",
                                f"Ngày {old['pay_date']} • {old['note'] or ''}",
                                "restore_row", {"table": "manual_payments", "data": old_d},
                            )
                    conn.execute("DELETE FROM manual_payments WHERE id = ?", (pid,))
                return self._send_json({"ok": True, "deleted_mirror": deleted_mirror})

            self._send_json({"error": "Not found"}, status=404)
        except Exception as e:
            self._send_json({"error": str(e)}, status=500)

    def _handle_dashboard(self, qs: dict | None = None):
        yr = ((qs or {}).get("year", [""])[0] or "").strip()
        has_y = bool(yr and yr.isdigit())
        inc_op = ((qs or {}).get("include_opening", ["false"])[0] or "false").lower() == "true"
        yi = "AND substr(invoice_date, 1, 4) = ?" if has_y else ""
        yi_pref = "AND substr(i.invoice_date, 1, 4) = ?" if has_y else ""
        yb = "AND substr(tx_date, 1, 4) = ?" if has_y else ""
        yb_pref = "AND substr(b.tx_date, 1, 4) = ?" if has_y else ""
        yp = (yr,) if has_y else ()

        with get_conn() as conn:
            comp_tax, comp_name = get_company_identity(conn)
            avail_years = list_available_years(conn)
            inv_total = conn.execute(
                f"SELECT COUNT(*) AS cnt, COALESCE(SUM(total_amount), 0) AS amt FROM invoices WHERE COALESCE(direction, 'sale') = 'sale' AND {VALID_INVOICE_STATUS_SQL} {yi}",
                yp,
            ).fetchone()
            inv_matched = conn.execute(
                f"""
                SELECT COUNT(DISTINCT r.invoice_id) AS cnt
                FROM reconciliations r
                JOIN invoices i ON i.id = r.invoice_id
                WHERE COALESCE(i.direction, 'sale') = 'sale' AND {VALID_INV_I_STATUS_SQL} {yi_pref}
                """,
                yp,
            ).fetchone()
            pur_inv_total = conn.execute(
                f"SELECT COUNT(*) AS cnt, COALESCE(SUM(total_amount), 0) AS amt FROM invoices WHERE direction = 'purchase' AND {VALID_INVOICE_STATUS_SQL} {yi}",
                yp,
            ).fetchone()
            pur_inv_matched = conn.execute(
                f"""
                SELECT COUNT(DISTINCT r.invoice_id) AS cnt
                FROM reconciliations r
                JOIN invoices i ON i.id = r.invoice_id
                WHERE i.direction = 'purchase' AND {VALID_INV_I_STATUS_SQL} {yi_pref}
                """,
                yp,
            ).fetchone()
            bank_inflow = conn.execute(
                f"SELECT COUNT(*) AS cnt, COALESCE(SUM(credit_amount), 0) AS amt FROM bank_transactions WHERE tx_category = 'sale_inflow' AND credit_amount > 0 {yb}",
                yp,
            ).fetchone()
            bank_cash = conn.execute(
                f"SELECT COUNT(*) AS cnt, COALESCE(SUM(credit_amount), 0) AS amt FROM bank_transactions WHERE tx_category = 'cash_deposit' AND credit_amount > 0 {yb}",
                yp,
            ).fetchone()
            bank_ignored = conn.execute(
                f"SELECT COUNT(*) AS cnt, COALESCE(SUM(credit_amount), 0) AS amt FROM bank_transactions WHERE tx_category = 'ignored' AND credit_amount > 0 {yb}",
                yp,
            ).fetchone()
            bank_unmatched = conn.execute(
                f"""
                SELECT COUNT(*) AS cnt, COALESCE(SUM(b.credit_amount), 0) AS amt
                FROM bank_transactions b
                LEFT JOIN (SELECT bank_tx_id, SUM(matched_amount) AS used FROM reconciliations GROUP BY bank_tx_id) r
                  ON r.bank_tx_id = b.id
                WHERE b.tx_category = 'sale_inflow' AND b.credit_amount > 0 AND COALESCE(r.used, 0) = 0 {yb_pref}
                """,
                yp,
            ).fetchone()
            debit_expense = conn.execute(
                f"SELECT COUNT(*) AS cnt, COALESCE(SUM(debit_amount), 0) AS amt FROM bank_transactions WHERE tx_category = 'debit_expense' AND debit_amount > 0 {yb}",
                yp,
            ).fetchone()
            debit_ignored = conn.execute(
                f"SELECT COUNT(*) AS cnt, COALESCE(SUM(debit_amount), 0) AS amt FROM bank_transactions WHERE tx_category = 'debit_ignored' AND debit_amount > 0 {yb}",
                yp,
            ).fetchone()
            debit_unmatched = conn.execute(
                f"""
                SELECT COUNT(*) AS cnt, COALESCE(SUM(b.debit_amount), 0) AS amt
                FROM bank_transactions b
                LEFT JOIN (SELECT bank_tx_id, SUM(matched_amount) AS used FROM reconciliations GROUP BY bank_tx_id) r
                  ON r.bank_tx_id = b.id
                WHERE b.tx_category = 'debit_expense' AND b.debit_amount > 0 AND COALESCE(r.used, 0) = 0 {yb_pref}
                """,
                yp,
            ).fetchone()
            needs_alias = conn.execute(
                f"""
                SELECT COUNT(*) AS cnt
                FROM reconciliations r
                JOIN invoices i ON i.id = r.invoice_id
                WHERE r.confidence = 'needs_alias' {yi_pref}
                """,
                yp,
            ).fetchone()
            draft_batches = conn.execute(
                "SELECT COUNT(*) AS cnt FROM import_batches WHERE COALESCE(ledger_status, 'posted') = 'draft'"
            ).fetchone()
            draft_invs = conn.execute(
                f"SELECT COUNT(*) AS cnt FROM invoices WHERE COALESCE(ledger_status, 'posted') = 'draft' {yi}",
                yp,
            ).fetchone()
            draft_bank = conn.execute(
                f"SELECT COUNT(*) AS cnt FROM bank_transactions WHERE COALESCE(ledger_status, 'posted') = 'draft' {yb}",
                yp,
            ).fetchone()
            alias_cnt = conn.execute("SELECT COUNT(*) AS cnt FROM customer_aliases").fetchone()
            cust_cnt = conn.execute("SELECT COUNT(*) AS cnt FROM customers").fetchone()

        ledger_ar = get_customer_ledger_summary(only_with_invoices=True, direction="sale", year=yr, include_opening=inc_op)
        total_debt = sum(max(0, c["balance"]) for c in ledger_ar)
        debtors_count = sum(1 for c in ledger_ar if c["balance"] > 0)

        ledger_ap = get_customer_ledger_summary(only_with_invoices=True, direction="purchase", year=yr, include_opening=inc_op)
        total_ap_debt = sum(max(0, c["balance"]) for c in ledger_ap)
        suppliers_debt_count = sum(1 for c in ledger_ap if c["balance"] > 0)

        self._send_json(
            {
                "app_version": APP_VERSION,
                "active_year": yr,
                "available_years": avail_years,
                "company_tax_code": comp_tax,
                "company_name": comp_name,
                "ar_ledger_count": len(ledger_ar),
                "ap_ledger_count": len(ledger_ap),
                "draft_batches_count": draft_batches["cnt"],
                "draft_invoices_count": draft_invs["cnt"],
                "draft_bank_count": draft_bank["cnt"],
                "invoices_count": inv_total["cnt"],
                "invoices_amount": inv_total["amt"],
                "invoices_matched_count": inv_matched["cnt"],
                "invoices_unmatched_count": inv_total["cnt"] - inv_matched["cnt"],
                "purchase_invoices_count": pur_inv_total["cnt"],
                "purchase_invoices_amount": pur_inv_total["amt"],
                "purchase_invoices_matched_count": pur_inv_matched["cnt"],
                "purchase_invoices_unmatched_count": pur_inv_total["cnt"] - pur_inv_matched["cnt"],
                "bank_inflow_count": bank_inflow["cnt"],
                "bank_inflow_amount": bank_inflow["amt"],
                "bank_cash_count": bank_cash["cnt"],
                "bank_cash_amount": bank_cash["amt"],
                "bank_ignored_count": bank_ignored["cnt"],
                "bank_ignored_amount": bank_ignored["amt"],
                "bank_unmatched_count": bank_unmatched["cnt"],
                "bank_unmatched_amount": bank_unmatched["amt"],
                "debit_expense_count": debit_expense["cnt"],
                "debit_expense_amount": debit_expense["amt"],
                "debit_ignored_count": debit_ignored["cnt"],
                "debit_ignored_amount": debit_ignored["amt"],
                "debit_unmatched_count": debit_unmatched["cnt"],
                "debit_unmatched_amount": debit_unmatched["amt"],
                "needs_alias_count": needs_alias["cnt"],
                "aliases_count": alias_cnt["cnt"],
                "customers_count": cust_cnt["cnt"],
                "total_ar_balance": total_debt,
                "debtors_count": debtors_count,
                "total_ap_balance": total_ap_debt,
                "suppliers_debt_count": suppliers_debt_count,
            }
        )

    def _handle_list_invoices(self, qs: dict):
        dir_filter = (qs.get("direction", [""])[0] or "").strip()
        yr = (qs.get("year", [""])[0] or "").strip()
        lstatus = (qs.get("ledger_status", [""])[0] or "").strip()
        batch_id = (qs.get("batch_id", [""])[0] or "").strip()
        clauses = []
        params: list = []
        if dir_filter in ("sale", "purchase"):
            clauses.append("COALESCE(i.direction, 'sale') = ?")
            params.append(dir_filter)
        if yr and yr.isdigit():
            clauses.append("substr(i.invoice_date, 1, 4) = ?")
            params.append(yr)
        if lstatus in ("draft", "posted"):
            clauses.append("COALESCE(i.ledger_status, 'posted') = ?")
            params.append(lstatus)
        if batch_id and batch_id.isdigit():
            clauses.append("i.import_batch_id = ?")
            params.append(int(batch_id))
        where_sql = ("WHERE " + " AND ".join(clauses)) if clauses else ""
        with get_conn() as conn:
            rows = conn.execute(
                f"""
                SELECT i.*, COALESCE(r.settled, 0) AS settled_amount,
                       COALESCE(it.item_count, 0) AS item_count,
                       COALESCE(it.items_summary, '') AS items_summary,
                       c.canonical_name,
                       GROUP_CONCAT(b.tx_no, ', ') AS matched_tx_nos,
                       GROUP_CONCAT(b.tx_date, ', ') AS matched_tx_dates,
                       GROUP_CONCAT(COALESCE(NULLIF(b.extracted_sender, ''), b.raw_counterparty), ' | ') AS matched_bank_senders
                FROM invoices i
                LEFT JOIN (
                    SELECT invoice_id, SUM(matched_amount + ABS(diff_amount)) AS settled
                    FROM reconciliations
                    GROUP BY invoice_id
                ) r ON r.invoice_id = i.id
                LEFT JOIN (
                    SELECT invoice_id, COUNT(*) AS item_count, GROUP_CONCAT(item_name, ' | ') AS items_summary
                    FROM invoice_items
                    GROUP BY invoice_id
                ) it ON it.invoice_id = i.id
                LEFT JOIN customers c ON c.id = i.customer_id
                LEFT JOIN reconciliations rec ON rec.invoice_id = i.id
                LEFT JOIN bank_transactions b ON b.id = rec.bank_tx_id
                {where_sql}
                GROUP BY i.id
                ORDER BY COALESCE(i.direction, 'sale') ASC, i.invoice_date DESC, CAST(i.invoice_no AS INTEGER) DESC, i.id DESC
                """,
                params,
            ).fetchall()
            items_by_inv: dict[int, list[dict]] = {}
            for it in conn.execute(
                "SELECT invoice_id, item_name, unit, quantity, unit_price, tax_rate, amount, total_amount FROM invoice_items ORDER BY invoice_id ASC, line_no ASC, id ASC"
            ).fetchall():
                items_by_inv.setdefault(it["invoice_id"], []).append(dict(it))
        out = []
        for r in rows:
            d = dict(r)
            d["items"] = items_by_inv.get(d["id"], [])
            idir = d.get("direction") or "sale"
            is_pur = idir == "purchase"
            pname = (d.get("seller_name") if is_pur else d.get("buyer_name")) or (d.get("canonical_name") or "")
            ptax = (d.get("seller_tax_code") if is_pur else d.get("buyer_tax_code")) or ""
            d["direction"] = idir
            d["party_name"] = pname
            d["party_tax"] = ptax
            d["party_kind"] = classify_party_kind(pname, ptax, direction=idir)
            st_low = (d.get("status") or "").lower()
            tot = d.get("total_amount") or 0
            settled = d.get("settled_amount") or 0
            if "hủy" in st_low or "huy" in st_low:
                d["usage_status"] = "cancelled"
            elif "bị thay thế" in st_low or "bi thay the" in st_low:
                d["usage_status"] = "replaced"
            elif ("điều chỉnh" in st_low or "dieu chinh" in st_low) and "bị điều chỉnh" not in st_low and tot <= 0:
                d["usage_status"] = "adjusted"
            elif tot > 0 and settled >= tot - 100:
                d["usage_status"] = "used"
            elif settled > 0:
                d["usage_status"] = "partial"
            elif tot <= 0:
                d["usage_status"] = "adjusted"
            else:
                d["usage_status"] = "unused"
            d["remaining_amount"] = 0 if d["usage_status"] in ("cancelled", "replaced", "adjusted") else max(0, tot - settled)
            out.append(d)
        self._send_json(out)

    def _handle_list_matches(self, qs: dict | None = None):
        yr = ((qs or {}).get("year", [""])[0] or "").strip()
        lstatus = ((qs or {}).get("ledger_status", [""])[0] or "").strip()
        batch_id = ((qs or {}).get("batch_id", [""])[0] or "").strip()
        clauses = []
        params: list = []
        if yr and yr.isdigit():
            clauses.append("(substr(i.invoice_date, 1, 4) = ? OR substr(b.tx_date, 1, 4) = ?)")
            params.extend([yr, yr])
        if lstatus in ("draft", "posted"):
            clauses.append("(COALESCE(i.ledger_status, 'posted') = ? OR COALESCE(b.ledger_status, 'posted') = ?)")
            params.extend([lstatus, lstatus])
        if batch_id and batch_id.isdigit():
            clauses.append("(i.import_batch_id = ? OR b.import_batch_id = ?)")
            params.extend([int(batch_id), int(batch_id)])
        where_sql = ("WHERE " + " AND ".join(clauses)) if clauses else ""
        with get_conn() as conn:
            rows = conn.execute(
                f"""
                SELECT r.*,
                       b.tx_datetime, b.tx_no, b.credit_amount, b.debit_amount, b.extracted_sender,
                       b.raw_counterparty, b.counterparty_account, b.counterparty_bank, b.details,
                       COALESCE(b.ledger_status, 'posted') AS bank_ledger_status,
                       COALESCE(i.ledger_status, 'posted') AS inv_ledger_status,
                       COALESCE(i.direction, 'sale') AS inv_direction,
                       i.series, i.invoice_no, i.invoice_date,
                       i.buyer_name, i.buyer_tax_code, i.seller_name, i.seller_tax_code, i.total_amount,
                       c.canonical_name, COALESCE(i.customer_id, b.customer_id) AS resolved_customer_id
                FROM reconciliations r
                JOIN bank_transactions b ON b.id = r.bank_tx_id
                JOIN invoices i ON i.id = r.invoice_id
                LEFT JOIN customers c ON c.id = COALESCE(i.customer_id, b.customer_id)
                {where_sql}
                ORDER BY CASE WHEN r.confidence = 'needs_alias' THEN 0 ELSE 1 END, b.tx_datetime ASC
                """,
                params,
            ).fetchall()
        out = []
        for r in rows:
            d = dict(r)
            idir = d["inv_direction"]
            is_pur = idir == "purchase"
            pname = (d.get("seller_name") if is_pur else d.get("buyer_name")) or (d.get("canonical_name") or "")
            ptax = (d.get("seller_tax_code") if is_pur else d.get("buyer_tax_code")) or ""
            d["party_kind"] = classify_party_kind(pname, ptax, direction=idir)
            d["party_name"] = pname
            d["ledger_status"] = "draft" if (d["inv_ledger_status"] == "draft" or d["bank_ledger_status"] == "draft") else "posted"
            out.append(d)
        self._send_json(out)

    def _handle_unmatched_bank(self, qs: dict | None = None):
        mode = (qs or {}).get("mode", ["sale"])[0]
        yr = ((qs or {}).get("year", [""])[0] or "").strip()
        lstatus = ((qs or {}).get("ledger_status", [""])[0] or "").strip()
        batch_id = ((qs or {}).get("batch_id", [""])[0] or "").strip()

        if mode == "purchase":
            clauses = ["b.debit_amount > 0", "COALESCE(r.used, 0) = 0"]
            order_clause = "ORDER BY CASE b.tx_category WHEN 'debit_expense' THEN 0 ELSE 1 END, b.tx_datetime ASC"
        elif mode == "all":
            clauses = ["(b.credit_amount > 0 OR b.debit_amount > 0)", "COALESCE(r.used, 0) = 0"]
            order_clause = "ORDER BY b.tx_datetime ASC"
        else:
            clauses = ["b.debit_amount = 0", "b.credit_amount > 0", "COALESCE(r.used, 0) = 0"]
            order_clause = "ORDER BY CASE b.tx_category WHEN 'sale_inflow' THEN 0 WHEN 'cash_deposit' THEN 1 ELSE 2 END, b.tx_datetime ASC"

        params: list = []
        if yr and yr.isdigit():
            clauses.append("substr(b.tx_date, 1, 4) = ?")
            params.append(yr)
        if lstatus in ("draft", "posted"):
            clauses.append("COALESCE(b.ledger_status, 'posted') = ?")
            params.append(lstatus)
        if batch_id and batch_id.isdigit():
            clauses.append("b.import_batch_id = ?")
            params.append(int(batch_id))

        where_clause = "WHERE " + " AND ".join(clauses)
        with get_conn() as conn:
            rows = conn.execute(
                f"""
                SELECT b.*, c.canonical_name
                FROM bank_transactions b
                LEFT JOIN (
                    SELECT bank_tx_id, SUM(matched_amount) AS used
                    FROM reconciliations
                    GROUP BY bank_tx_id
                ) r ON r.bank_tx_id = b.id
                LEFT JOIN customers c ON c.id = b.customer_id
                {where_clause}
                {order_clause}
                """,
                params,
            ).fetchall()
        self._send_json([dict(r) for r in rows])

    def _handle_unmatched_invoices(self, qs: dict | None = None):
        yr = ((qs or {}).get("year", [""])[0] or "").strip()
        lstatus = ((qs or {}).get("ledger_status", [""])[0] or "").strip()
        batch_id = ((qs or {}).get("batch_id", [""])[0] or "").strip()
        clauses = [
            "i.total_amount > 0",
            "i.total_amount - COALESCE(r.settled, 0) > 0",
            VALID_INV_I_STATUS_SQL,
        ]
        params: list = []
        if yr and yr.isdigit():
            clauses.append("substr(i.invoice_date, 1, 4) = ?")
            params.append(yr)
        if lstatus in ("draft", "posted"):
            clauses.append("COALESCE(i.ledger_status, 'posted') = ?")
            params.append(lstatus)
        if batch_id and batch_id.isdigit():
            clauses.append("i.import_batch_id = ?")
            params.append(int(batch_id))
        where_sql = "WHERE " + " AND ".join(clauses)
        with get_conn() as conn:
            rows = conn.execute(
                f"""
                SELECT i.*, COALESCE(r.settled, 0) AS settled_amount,
                       c.canonical_name
                FROM invoices i
                LEFT JOIN (
                    SELECT invoice_id, SUM(matched_amount + ABS(diff_amount)) AS settled
                    FROM reconciliations
                    GROUP BY invoice_id
                ) r ON r.invoice_id = i.id
                LEFT JOIN customers c ON c.id = i.customer_id
                {where_sql}
                ORDER BY i.invoice_date ASC, i.series ASC, CAST(i.invoice_no AS INTEGER) ASC
                """,
                params,
            ).fetchall()

            # Đồng bộ tuyệt đối với Sổ Công Nợ: tổng tiền "Còn chưa khớp" của mỗi KH/NCC
            # KHÔNG BAO GIỜ vượt quá công nợ thực tế còn lại (đã trừ đủ NH, Tiền mặt/Bù trừ, làm tròn, CK gối đầu/gắn trùng HĐ)
            bal_by_party: dict[tuple, int] = {}
            for d_val in ("sale", "purchase"):
                for s in get_customer_ledger_summary(
                    only_with_invoices=False,
                    direction=d_val,
                    year=yr,
                    include_opening=False,
                    include_draft=(lstatus != "posted"),
                ):
                    bal_by_party[(s["customer_id"], d_val)] = max(0, int(s.get("balance") or 0))

        # Tính tổng rem thô của từng (customer_id, direction) để quy đổi phần đã thanh toán (extra_pool) theo FIFO
        raw_rem_sum: dict[tuple, int] = {}
        row_dicts = [dict(r) for r in rows]
        for d in row_dicts:
            cid = d.get("customer_id")
            dir_val = d.get("direction") or "sale"
            rem = int(d.get("total_amount") or 0) - int(d.get("settled_amount") or 0)
            if cid and rem > 0:
                key = (cid, dir_val)
                raw_rem_sum[key] = raw_rem_sum.get(key, 0) + rem

        pool_avail: dict[tuple, int] = {}
        for key, rsum in raw_rem_sum.items():
            actual_debt = bal_by_party.get(key, rsum)
            if actual_debt <= 1000:
                pool_avail[key] = rsum  # Đã tất toán (<= 1.000đ làm tròn) -> bỏ khỏi danh sách chưa thu/chi
            else:
                pool_avail[key] = max(0, rsum - actual_debt)

        out = []
        for d in row_dicts:
            cid = d.get("customer_id")
            dir_val = d.get("direction") or "sale"
            rec_settled = int(d.get("settled_amount") or 0)
            tot_amt = int(d.get("total_amount") or 0)
            rem = tot_amt - rec_settled
            if cid and rem > 0:
                key = (cid, dir_val)
                if bal_by_party.get(key, rem) <= 1000:
                    continue
                avail = pool_avail.get(key, 0)
                if avail >= rem:
                    pool_avail[key] = avail - rem
                    continue
                elif avail > 0:
                    d["settled_amount"] = rec_settled + avail
                    pool_avail[key] = 0
            out.append(d)
        self._send_json(out)

    def _handle_list_all_bank(self, qs: dict | None = None):
        yr = ((qs or {}).get("year", [""])[0] or "").strip()
        lstatus = ((qs or {}).get("ledger_status", [""])[0] or "").strip()
        clauses = []
        params: list = []
        if yr and yr.isdigit():
            clauses.append("substr(b.tx_date, 1, 4) = ?")
            params.append(yr)
        if lstatus in ("draft", "posted"):
            clauses.append("COALESCE(b.ledger_status, 'posted') = ?")
            params.append(lstatus)
        where_sql = ("WHERE " + " AND ".join(clauses)) if clauses else ""
        with get_conn() as conn:
            rows = conn.execute(
                f"""
                SELECT b.*,
                       c.canonical_name,
                       COALESCE(c.party_role, '') AS party_role,
                       COALESCE(SUM(r.matched_amount), 0) AS matched_amount,
                       GROUP_CONCAT(DISTINCT (i.series || '-' || i.invoice_no)) AS matched_invoices,
                       GROUP_CONCAT(DISTINCT r.id) AS reconciliation_ids
                FROM bank_transactions b
                LEFT JOIN customers c ON c.id = b.customer_id
                LEFT JOIN reconciliations r ON r.bank_tx_id = b.id
                LEFT JOIN invoices i ON i.id = r.invoice_id
                {where_sql}
                GROUP BY b.id
                ORDER BY b.tx_datetime DESC, b.id DESC
                """,
                params,
            ).fetchall()
        self._send_json([dict(r) for r in rows])

    def _handle_list_customers(self):
        with get_conn() as conn:
            rows = conn.execute(
                """
                SELECT c.*,
                       (SELECT COUNT(*) FROM customer_aliases a WHERE a.customer_id = c.id) AS alias_count,
                       (SELECT COUNT(*) FROM invoices i WHERE i.customer_id = c.id) AS invoice_count
                FROM customers c
                ORDER BY c.canonical_name ASC
                """
            ).fetchall()
        self._send_json([dict(r) for r in rows])

    def _handle_list_aliases(self):
        with get_conn() as conn:
            rows = conn.execute(
                """
                SELECT a.id,
                       c.id AS customer_id,
                       COALESCE(a.alias_name, '') AS alias_name,
                       COALESCE(a.normalized_alias, '') AS normalized_alias,
                       COALESCE(a.bank_account, '') AS bank_account,
                       COALESCE(a.bank_name, '') AS bank_name,
                       COALESCE(a.keyword, '') AS keyword,
                       COALESCE(a.note, '') AS note,
                       COALESCE(a.created_at, c.created_at) AS created_at,
                       c.canonical_name,
                       c.tax_code,
                       COALESCE(c.customer_type, 'HKD / Công ty') AS customer_type,
                       COALESCE(c.party_role, 'customer') AS party_role
                FROM customers c
                LEFT JOIN customer_aliases a ON a.customer_id = c.id
                ORDER BY party_role ASC, c.customer_type ASC, c.canonical_name ASC, a.id DESC
                """
            ).fetchall()
        self._send_json([dict(r) for r in rows])


class ExclusiveHTTPServer(ThreadingHTTPServer):
    allow_reuse_address = IN_DOCKER

    def server_bind(self):
        if sys.platform == "win32" and not IN_DOCKER and hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
            self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        super().server_bind()


def _get_running_server_version(url: str) -> tuple[bool, str]:
    try:
        with urllib.request.urlopen(f"{url}/api/dashboard", timeout=1.0) as r:
            if r.status == 200:
                data = json.loads(r.read().decode("utf-8"))
                return True, str(data.get("app_version") or "")
    except Exception:
        pass
    return False, ""


def _shutdown_old_server(url: str):
    try:
        req = urllib.request.Request(f"{url}/api/shutdown", data=b"{}", method="POST")
        urllib.request.urlopen(req, timeout=1.5).read()
    except Exception:
        pass


def _open_browser(url: str):
    if sys.platform == "win32":
        try:
            subprocess.Popen(
                ["cmd", "/c", "start", "", url],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
            return
        except Exception:
            pass
    try:
        webbrowser.open_new_tab(url)
    except Exception:
        pass


def _run_startup_retail_consolidation():
    """One-time automatic sync of DANH SÁCH KHÁCH HÀNG-GỘP TÊN.xlsx & retail consolidation (<= 04/07/2026 vs > 04/07/2026)."""
    flag_key = "auto_retail_consolidated_20260705_v2"
    with get_conn() as conn:
        row = conn.execute("SELECT value FROM app_settings WHERE key = ?", (flag_key,)).fetchone()
        if row and row["value"] == "1":
            return
    try:
        target = os.path.join(BASE_DIR, "DANH SÁCH KHÁCH HÀNG-GỘP TÊN.xlsx")
        if os.path.isfile(target):
            with open(target, "rb") as f:
                import_parsed_data("DANH SÁCH KHÁCH HÀNG-GỘP TÊN.xlsx", f.read(), import_mode="auto")
            with get_conn() as conn:
                resolve_bank_customers(conn)
        res = consolidate_retail_customers(cutoff_date="2026-07-05")
        print(
            f"[AUTO-RETAIL] Đã tự động gộp {res['customers_consolidated']} KH cá nhân lẻ "
            f"({res['invoices_moved']} HĐ, {res['bank_tx_moved']} GD NH) theo mốc 04/07/2026."
        )
        with get_conn() as conn:
            conn.execute(
                "INSERT INTO app_settings (key, value) VALUES (?, '1') ON CONFLICT(key) DO UPDATE SET value = '1'",
                (flag_key,),
            )
    except Exception as exc:
        print(f"[AUTO-RETAIL] Lỗi tự động gộp KH cá nhân lẻ: {exc}")


def _run_startup_tuyet_2026_migration():
    """One-time migration:
    - Ensure all 2025 records stay under 'Lê Thị Tuyết'
    - Move all 2026+ records & 'LE THI TUYET' alias to 'HỘ KINH DOANH BÉ TUYẾT'
    - Also move 2026 retail invoices ('Người mua không cung cấp thông tin' / 'BÁN CHO NGƯỜI TIÊU DÙNG')
      that are already matched in reconciliations to HKD Bé Tuyết's 2026 bank transfers into HKD Bé Tuyết.
    """
    flag_key = "auto_fix_le_thi_tuyet_2026_v2"
    try:
        with get_conn() as conn:
            row = conn.execute("SELECT value FROM app_settings WHERE key = ?", (flag_key,)).fetchone()
            if row and row["value"] == "1":
                return
            src = conn.execute(
                "SELECT id, canonical_name FROM customers WHERE normalized_name = 'LE THI TUYET' ORDER BY CASE WHEN tax_code = '0401838832' THEN 0 ELSE 1 END, id ASC LIMIT 1"
            ).fetchone()
            dst = conn.execute(
                "SELECT id, canonical_name FROM customers WHERE normalized_name = 'HO KINH DOANH BE TUYET' ORDER BY id ASC LIMIT 1"
            ).fetchone()
            if not src or not dst or src["id"] == dst["id"]:
                return
            src_id, dst_id = src["id"], dst["id"]

            # 1. Safeguard: ensure any 2025 (< 2026-01-01) records on HKD Bé Tuyết go back to Lê Thị Tuyết
            conn.execute(
                "UPDATE bank_transactions SET customer_id = ? WHERE customer_id = ? AND tx_date < '2026-01-01'",
                (src_id, dst_id),
            )
            conn.execute(
                "UPDATE invoices SET customer_id = ? WHERE customer_id = ? AND invoice_date < '2026-01-01'",
                (src_id, dst_id),
            )

            # 2. Move all 2026+ records from Lê Thị Tuyết -> HỘ KINH DOANH BÉ TUYẾT
            b_cur = conn.execute(
                "UPDATE bank_transactions SET customer_id = ? WHERE customer_id = ? AND tx_date >= '2026-01-01'",
                (dst_id, src_id),
            )
            i_cur = conn.execute(
                "UPDATE invoices SET customer_id = ? WHERE customer_id = ? AND invoice_date >= '2026-01-01'",
                (dst_id, src_id),
            )
            mp_moved = 0
            has_mp = conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='manual_payments'").fetchone()
            if has_mp:
                conn.execute(
                    "UPDATE manual_payments SET customer_id = ? WHERE customer_id = ? AND pay_date < '2026-01-01'",
                    (src_id, dst_id),
                )
                mp_cur = conn.execute(
                    "UPDATE manual_payments SET customer_id = ? WHERE customer_id = ? AND pay_date >= '2026-01-01'",
                    (dst_id, src_id),
                )
                mp_moved = mp_cur.rowcount

            # 3. Pull 2026 retail-placeholder invoices already matched to HKD Bé Tuyết's 2026 bank tx into HKD Bé Tuyết
            ret_cur = conn.execute(
                """
                UPDATE invoices
                SET customer_id = ?
                WHERE invoice_date >= '2026-01-01'
                  AND customer_id IN (
                      SELECT id FROM customers
                      WHERE normalized_name IN ('NGUOI MUA KHONG CUNG CAP THONG TIN', 'BAN CHO NGUOI TIEU DUNG')
                  )
                  AND id IN (
                      SELECT DISTINCT m.invoice_id
                      FROM reconciliations m
                      JOIN bank_transactions b ON b.id = m.bank_tx_id
                      WHERE b.customer_id = ? AND b.tx_date >= '2026-01-01'
                  )
                """,
                (dst_id, dst_id),
            )

            # 4. Remove conflicting 'LE THI TUYET' alias from personal 2025 customer; keep on HKD BÉ TUYẾT
            conn.execute(
                "DELETE FROM customer_aliases WHERE customer_id = ? AND normalized_alias = 'LE THI TUYET'",
                (src_id,),
            )
            exists_al = conn.execute(
                "SELECT 1 FROM customer_aliases WHERE customer_id = ? AND normalized_alias = 'LE THI TUYET'",
                (dst_id,),
            ).fetchone()
            if not exists_al:
                conn.execute(
                    """
                    INSERT INTO customer_aliases (customer_id, alias_name, normalized_alias, bank_account, keyword, note, created_at)
                    VALUES (?, 'LE THI TUYET', 'LE THI TUYET', '', '', 'Chuyển từ Lê Thị Tuyết sang HKD Bé Tuyết từ 2026', ?)
                    """,
                    (dst_id, now_iso()),
                )
            conn.execute(
                "INSERT INTO app_settings (key, value) VALUES (?, '1') ON CONFLICT(key) DO UPDATE SET value = '1'",
                (flag_key,),
            )
            print(
                f"[AUTO-TUYET-2026] Đã đồng bộ Lê Thị Tuyết (2025) & HỘ KINH DOANH BÉ TUYẾT (2026): "
                f"{b_cur.rowcount} GD NH, {i_cur.rowcount} HĐ 2026, {ret_cur.rowcount} HĐ bán lẻ đã khớp NH, {mp_moved} phiếu thu."
            )
    except Exception as exc:
        print(f"[AUTO-TUYET-2026] Lỗi chuyển dữ liệu Lê Thị Tuyết 2026: {exc}")


def _run_startup_retail_placeholder_repair():
    """One-time global repair:
    1. Rescue bank transactions wrongly stuck on retail placeholders ('Người mua không cung cấp thông tin' / 'BÁN CHO NGƯỜI TIÊU DÙNG')
       when their extracted_sender matches a real named customer or alias.
    2. Move retail-placeholder sale invoices already matched in reconciliations to a single real customer's bank tx
       into that real customer so Customer AR Ledgers accurately reflect both invoices and bank payments.
    """
    flag_key = "auto_repair_retail_placeholder_links_v1"
    try:
        with get_conn() as conn:
            row = conn.execute("SELECT value FROM app_settings WHERE key = ?", (flag_key,)).fetchone()
            if row and row["value"] == "1":
                return
            retail_ids = {
                r["id"]
                for r in conn.execute(
                    "SELECT id FROM customers WHERE normalized_name IN ('NGUOI MUA KHONG CUNG CAP THONG TIN', 'BAN CHO NGUOI TIEU DUNG')"
                ).fetchall()
            }
            if not retail_ids:
                return
            rids_sql = ",".join(str(x) for x in sorted(retail_ids))

            # Build real customer lookup by normalized_name and normalized_alias
            # Prioritize HKD/Company over personal when both exist (e.g. LE THI TUYET -> HKD BE TUYET for 2026+)
            tuyet_2025_row = conn.execute(
                "SELECT id FROM customers WHERE normalized_name = 'LE THI TUYET' ORDER BY CASE WHEN tax_code = '0401838832' THEN 0 ELSE 1 END, id ASC LIMIT 1"
            ).fetchone()
            be_tuyet_row = conn.execute(
                "SELECT id FROM customers WHERE normalized_name = 'HO KINH DOANH BE TUYET' ORDER BY id ASC LIMIT 1"
            ).fetchone()
            tuyet_2025_id = tuyet_2025_row["id"] if tuyet_2025_row else None
            be_tuyet_id = be_tuyet_row["id"] if be_tuyet_row else None

            real_by_norm: dict[str, int] = {}
            for r in conn.execute(
                "SELECT id, normalized_name, customer_type FROM customers ORDER BY CASE WHEN customer_type = 'Cá nhân' THEN 1 ELSE 0 END, id ASC"
            ).fetchall():
                if r["id"] not in retail_ids and r["normalized_name"]:
                    real_by_norm.setdefault(r["normalized_name"], r["id"])
            for r in conn.execute(
                """
                SELECT a.customer_id, a.normalized_alias, c.customer_type
                FROM customer_aliases a
                JOIN customers c ON c.id = a.customer_id
                ORDER BY CASE WHEN c.customer_type = 'Cá nhân' THEN 1 ELSE 0 END, a.id ASC
                """
            ).fetchall():
                if r["customer_id"] not in retail_ids and r["normalized_alias"]:
                    real_by_norm.setdefault(r["normalized_alias"], r["customer_id"])

            # Step 1: Rescue bank_transactions stuck on retail placeholders
            bank_rescued = 0
            for b in conn.execute(
                f"SELECT id, tx_date, extracted_sender FROM bank_transactions WHERE customer_id IN ({rids_sql}) AND COALESCE(extracted_sender, '') != ''"
            ).fetchall():
                ns = normalize_text(b["extracted_sender"])
                if not ns:
                    continue
                target_cid = None
                if ns == "LE THI TUYET":
                    if (b["tx_date"] or "") >= "2026-01-01" and be_tuyet_id:
                        target_cid = be_tuyet_id
                    elif tuyet_2025_id:
                        target_cid = tuyet_2025_id
                elif ns in real_by_norm:
                    target_cid = real_by_norm[ns]
                if target_cid:
                    conn.execute("UPDATE bank_transactions SET customer_id = ? WHERE id = ?", (target_cid, b["id"]))
                    bank_rescued += 1

            # Step 2: Move retail-placeholder sale invoices matched to a single real customer's bank tx
            inv_moved = 0
            cand_rows = conn.execute(
                f"""
                SELECT i.id AS inv_id, MIN(b.customer_id) AS real_cid, COUNT(DISTINCT b.customer_id) AS cid_cnt
                FROM reconciliations m
                JOIN bank_transactions b ON b.id = m.bank_tx_id
                JOIN invoices i ON i.id = m.invoice_id
                WHERE COALESCE(i.direction, 'sale') = 'sale'
                  AND i.customer_id IN ({rids_sql})
                  AND b.customer_id IS NOT NULL
                  AND b.customer_id NOT IN ({rids_sql})
                GROUP BY i.id
                HAVING cid_cnt = 1
                """
            ).fetchall()
            for cr in cand_rows:
                conn.execute("UPDATE invoices SET customer_id = ? WHERE id = ?", (cr["real_cid"], cr["inv_id"]))
                inv_moved += 1

            conn.execute(
                "INSERT INTO app_settings (key, value) VALUES (?, '1') ON CONFLICT(key) DO UPDATE SET value = '1'",
                (flag_key,),
            )
            print(
                f"[AUTO-RETAIL-REPAIR] Đã khôi phục {bank_rescued} GD ngân hàng bị kẹt ở khách lẻ và chuyển {inv_moved} hóa đơn bán lẻ đã khớp NH về đúng Công nợ Khách hàng."
            )
    except Exception as exc:
        print(f"[AUTO-RETAIL-REPAIR] Lỗi khôi phục liên kết khách lẻ: {exc}")


def _run_startup_ar_bank_consistency_repair():
    """One-time global AR consistency repair:
    1. Sync bank_transactions.customer_id for credit bank tx currently on NULL or retail placeholders
       that are already matched in reconciliations to a single real customer's sale invoice.
    2. Merge duplicate 0-invoice customer shells whose normalized_name matches an alias of a real
       invoiced customer (eliminating split/double-counted ledgers like HKD Thu Huyền vs Hồ Thị Thu Huyền).
    """
    flag_key = "auto_repair_ar_bank_consistency_v1"
    try:
        with get_conn() as conn:
            row = conn.execute("SELECT value FROM app_settings WHERE key = ?", (flag_key,)).fetchone()
            if row and row["value"] == "1":
                return
            retail_ids = {
                r["id"]
                for r in conn.execute(
                    "SELECT id FROM customers WHERE normalized_name IN ('NGUOI MUA KHONG CUNG CAP THONG TIN', 'BAN CHO NGUOI TIEU DUNG')"
                ).fetchall()
            }
            rids_sql = ",".join(str(x) for x in sorted(retail_ids)) if retail_ids else "-1"

            # Step 1: Sync bank_transactions.customer_id from matched real-customer sale invoices
            bank_synced = 0
            cand_banks = conn.execute(
                f"""
                SELECT b.id AS bank_id, MIN(i.customer_id) AS real_cid, COUNT(DISTINCT i.customer_id) AS cid_cnt
                FROM reconciliations m
                JOIN bank_transactions b ON b.id = m.bank_tx_id
                JOIN invoices i ON i.id = m.invoice_id
                WHERE b.credit_amount > 0
                  AND COALESCE(i.direction, 'sale') = 'sale'
                  AND COALESCE(m.confidence, '') != 'needs_alias'
                  AND (b.customer_id IS NULL OR b.customer_id IN ({rids_sql}))
                  AND i.customer_id IS NOT NULL
                  AND i.customer_id NOT IN ({rids_sql})
                GROUP BY b.id
                HAVING cid_cnt = 1
                """
            ).fetchall()
            for cb in cand_banks:
                conn.execute("UPDATE bank_transactions SET customer_id = ? WHERE id = ?", (cb["real_cid"], cb["bank_id"]))
                bank_synced += 1

            # Step 2: Merge 0-invoice duplicate customer shells into their aliased real invoiced customer
            shells_merged = 0
            bank_moved_from_shells = 0
            # Find pairs (c_empty, c_real) linked by customer_aliases in either direction
            alias_pairs = conn.execute(
                f"""
                SELECT c1.id AS id1, c2.id AS id2
                FROM customer_aliases a
                JOIN customers c1 ON c1.normalized_name = a.normalized_alias AND c1.id != a.customer_id
                JOIN customers c2 ON c2.id = a.customer_id
                WHERE c1.id NOT IN ({rids_sql}) AND c2.id NOT IN ({rids_sql})
                """
            ).fetchall()
            merged_away: set[int] = set()
            for pair in alias_pairs:
                id1, id2 = pair["id1"], pair["id2"]
                if id1 in merged_away or id2 in merged_away:
                    continue
                inv1 = conn.execute("SELECT COUNT(*) FROM invoices WHERE customer_id = ?", (id1,)).fetchone()[0]
                inv2 = conn.execute("SELECT COUNT(*) FROM invoices WHERE customer_id = ?", (id2,)).fetchone()[0]
                if inv1 == 0 and inv2 > 0:
                    empty_id, real_id = id1, id2
                elif inv2 == 0 and inv1 > 0:
                    empty_id, real_id = id2, id1
                else:
                    continue
                cur_b = conn.execute("UPDATE bank_transactions SET customer_id = ? WHERE customer_id = ?", (real_id, empty_id))
                bank_moved_from_shells += cur_b.rowcount
                has_mp = conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='manual_payments'").fetchone()
                if has_mp:
                    conn.execute("UPDATE manual_payments SET customer_id = ? WHERE customer_id = ?", (real_id, empty_id))
                conn.execute("UPDATE OR IGNORE customer_aliases SET customer_id = ? WHERE customer_id = ?", (real_id, empty_id))
                conn.execute("DELETE FROM customer_aliases WHERE customer_id = ?", (empty_id,))
                conn.execute("DELETE FROM opening_balances WHERE customer_id = ?", (empty_id,))
                conn.execute("DELETE FROM customers WHERE id = ?", (empty_id,))
                merged_away.add(empty_id)
                shells_merged += 1

            conn.execute(
                "INSERT INTO app_settings (key, value) VALUES (?, '1') ON CONFLICT(key) DO UPDATE SET value = '1'",
                (flag_key,),
            )
            print(
                f"[AUTO-AR-REPAIR] Đã đồng bộ {bank_synced} GD NH đã khớp HĐ về đúng KH & gộp {shells_merged} KH trùng rỗng ({bank_moved_from_shells} GD NH)."
            )
    except Exception as exc:
        print(f"[AUTO-AR-REPAIR] Lỗi đồng bộ công nợ KH: {exc}")


def _run_startup_merge_ngo_viet_bao_to_dong_kinh():
    """One-time merge: move all invoices, bank_transactions, manual_payments & aliases of 'Ngô Viết Bảo' into 'ĐÔNG KINH'."""
    flag_key = "auto_merge_ngo_viet_bao_to_dong_kinh_v1"
    try:
        with get_conn() as conn:
            row = conn.execute("SELECT value FROM app_settings WHERE key = ?", (flag_key,)).fetchone()
            if row and row["value"] == "1":
                return
            src = conn.execute(
                "SELECT id, canonical_name FROM customers WHERE normalized_name = 'NGO VIET BAO' ORDER BY id ASC LIMIT 1"
            ).fetchone()
            dst = conn.execute(
                "SELECT id, canonical_name FROM customers WHERE normalized_name LIKE '%DONG KINH%' ORDER BY id ASC LIMIT 1"
            ).fetchone()
            if not src or not dst or src["id"] == dst["id"]:
                return
            src_id, dst_id = src["id"], dst["id"]
            i_cur = conn.execute("UPDATE invoices SET customer_id = ? WHERE customer_id = ?", (dst_id, src_id))
            b_cur = conn.execute("UPDATE bank_transactions SET customer_id = ? WHERE customer_id = ?", (dst_id, src_id))
            has_mp = conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='manual_payments'").fetchone()
            mp_cnt = 0
            if has_mp:
                mp_cnt = conn.execute("UPDATE manual_payments SET customer_id = ? WHERE customer_id = ?", (dst_id, src_id)).rowcount
            conn.execute("UPDATE OR IGNORE customer_aliases SET customer_id = ? WHERE customer_id = ?", (dst_id, src_id))
            conn.execute("DELETE FROM customer_aliases WHERE customer_id = ?", (src_id,))
            exists_al = conn.execute(
                "SELECT 1 FROM customer_aliases WHERE customer_id = ? AND normalized_alias = 'NGO VIET BAO'",
                (dst_id,),
            ).fetchone()
            if not exists_al:
                conn.execute(
                    """
                    INSERT INTO customer_aliases (customer_id, alias_name, normalized_alias, bank_account, keyword, note, created_at)
                    VALUES (?, 'NGO VIET BAO', 'NGO VIET BAO', '', '', 'Gộp Ngô Viết Bảo về Đông Kinh', ?)
                    """,
                    (dst_id, now_iso()),
                )
            conn.execute("DELETE FROM opening_balances WHERE customer_id = ?", (src_id,))
            conn.execute("DELETE FROM customers WHERE id = ?", (src_id,))
            conn.execute(
                "INSERT INTO app_settings (key, value) VALUES (?, '1') ON CONFLICT(key) DO UPDATE SET value = '1'",
                (flag_key,),
            )
            print(
                f"[AUTO-DONG-KINH] Đã gộp '{src['canonical_name']}' về '{dst['canonical_name']}': "
                f"{i_cur.rowcount} HĐ, {b_cur.rowcount} GD NH, {mp_cnt} phiếu thu."
            )
    except Exception as exc:
        print(f"[AUTO-DONG-KINH] Lỗi gộp Ngô Viết Bảo về Đông Kinh: {exc}")


def _run_startup_fix_false_cross_matches():
    """One-time cleanup of two false cross-customer match bugs:
    1. Cross-year explicit_col invoice-number collisions (e.g. 2025 C25MTA-126 matched to 2026 tx, >45 days apart).
    2. False 'needs_alias' sequence_amount matches where a stranger's bank tx was wrongly attached to a named customer's ledger.
    """
    flag_key = "auto_fix_false_cross_matches_v1"
    try:
        with get_conn() as conn:
            row = conn.execute("SELECT value FROM app_settings WHERE key = ?", (flag_key,)).fetchone()
            if row and row["value"] == "1":
                return

            affected_bank_ids: set[int] = set()

            # 1. Remove cross-year explicit_col collisions (>45 days apart across different years)
            bad_exp = conn.execute(
                """
                SELECT m.id, m.bank_tx_id
                FROM reconciliations m
                JOIN invoices i ON i.id = m.invoice_id
                JOIN bank_transactions b ON b.id = m.bank_tx_id
                WHERE m.match_method = 'explicit_col'
                  AND substr(b.tx_date, 1, 4) != substr(i.invoice_date, 1, 4)
                  AND abs(julianday(b.tx_date) - julianday(i.invoice_date)) > 45
                """
            ).fetchall()
            for r in bad_exp:
                conn.execute("DELETE FROM reconciliations WHERE id = ?", (r["id"],))
                affected_bank_ids.add(r["bank_tx_id"])

            # 2. Remove false 'needs_alias' sequence_amount/unique_amount bank-to-named-customer links
            #    where sender does NOT match the customer's canonical name or any of its aliases
            bad_na = conn.execute(
                """
                SELECT m.id, m.bank_tx_id, b.extracted_sender, b.customer_id AS b_cid,
                       i.customer_id AS i_cid, c.normalized_name AS c_norm
                FROM reconciliations m
                JOIN invoices i ON i.id = m.invoice_id
                JOIN bank_transactions b ON b.id = m.bank_tx_id
                JOIN customers c ON c.id = i.customer_id
                WHERE m.match_method IN ('sequence_amount', 'unique_amount')
                  AND m.confidence = 'needs_alias'
                  AND COALESCE(i.direction, 'sale') = 'sale'
                  AND c.normalized_name NOT IN ('NGUOI MUA KHONG CUNG CAP THONG TIN', 'BAN CHO NGUOI TIEU DUNG')
                  AND COALESCE(b.extracted_sender, '') != ''
                """
            ).fetchall()
            na_removed = 0
            for r in bad_na:
                ns = normalize_text(r["extracted_sender"])
                if not ns:
                    continue
                c_norm = r["c_norm"] or ""
                # Keep if sender is obviously same entity or an explicit alias of that customer
                if ns == c_norm or (len(ns) >= 6 and (ns in c_norm or c_norm in ns)):
                    continue
                has_al = conn.execute(
                    "SELECT 1 FROM customer_aliases WHERE customer_id = ? AND normalized_alias = ?",
                    (r["i_cid"], ns),
                ).fetchone()
                if has_al:
                    continue
                conn.execute("DELETE FROM reconciliations WHERE id = ?", (r["id"],))
                affected_bank_ids.add(r["bank_tx_id"])
                na_removed += 1

            # Reset customer_id on affected bank_transactions and re-resolve cleanly from their real sender/alias
            if affected_bank_ids:
                placeholders = ",".join("?" for _ in affected_bank_ids)
                conn.execute(
                    f"UPDATE bank_transactions SET customer_id = NULL WHERE id IN ({placeholders})",
                    list(affected_bank_ids),
                )
                resolve_bank_customers(conn)

            conn.execute(
                "INSERT INTO app_settings (key, value) VALUES (?, '1') ON CONFLICT(key) DO UPDATE SET value = '1'",
                (flag_key,),
            )
            print(
                f"[AUTO-FIX-CROSS] Đã gỡ {len(bad_exp)} lệnh ghép nhầm khác năm (explicit_col) và "
                f"{na_removed} lệnh ghép nhầm người lạ (needs_alias), khôi phục {len(affected_bank_ids)} GD ngân hàng."
            )
    except Exception as exc:
        print(f"[AUTO-FIX-CROSS] Lỗi dọn ghép nhầm: {exc}")


def _run_startup_restore_matched_ignored_bank():
    """One-time repair: restore tx_category from 'ignored'/'debit_ignored'/'internal_transfer' to active
    for any bank transaction that is ALREADY matched in reconciliations (so it appears in AR/AP ledgers)."""
    flag_key = "auto_restore_matched_ignored_bank_v1"
    try:
        with get_conn() as conn:
            row = conn.execute("SELECT value FROM app_settings WHERE key = ?", (flag_key,)).fetchone()
            if row and row["value"] == "1":
                return
            c1 = conn.execute(
                """
                UPDATE bank_transactions
                SET tx_category = 'sale_inflow'
                WHERE credit_amount > 0
                  AND tx_category IN ('ignored', 'debit_ignored', 'internal_transfer')
                  AND (
                      id IN (SELECT DISTINCT bank_tx_id FROM reconciliations)
                      OR (customer_id IS NOT NULL AND id IN (SELECT id FROM bank_transactions WHERE UPPER(COALESCE(extracted_sender,'')) LIKE '%THE VIEW%'))
                  )
                """
            ).rowcount
            c2 = conn.execute(
                """
                UPDATE bank_transactions
                SET tx_category = 'debit_expense'
                WHERE debit_amount > 0 AND COALESCE(credit_amount, 0) = 0
                  AND tx_category IN ('ignored', 'debit_ignored', 'internal_transfer')
                  AND id IN (SELECT DISTINCT bank_tx_id FROM reconciliations)
                """
            ).rowcount
            conn.execute(
                "INSERT INTO app_settings (key, value) VALUES (?, '1') ON CONFLICT(key) DO UPDATE SET value = '1'",
                (flag_key,),
            )
            print(f"[AUTO-RESTORE-IGNORED] Đã khôi phục {c1} GD thu và {c2} GD chi đã ghép HĐ từ trạng thái Bỏ qua sang Hoạt động.")
    except Exception as exc:
        print(f"[AUTO-RESTORE-IGNORED] Lỗi khôi phục GD bỏ qua: {exc}")


def _run_startup_sync_all_aliases_to_ar():
    """One-time comprehensive sync:
    1. Remove conflicting aliases on retail placeholders when a real customer has the same alias.
    2. Restore any bank_transactions explicitly assigned to a real customer from 'ignored'/'debit_ignored'
       when matched to an invoice or having a customer_id set by user.
    3. Re-run upgraded resolve_bank_customers(conn) so bank_transactions stuck on NULL or retail placeholders
       immediately move to their aliased real customer & appear in Customer AR Ledger.
    """
    flag_key = "auto_sync_all_aliases_to_ar_v1"
    try:
        with get_conn() as conn:
            row = conn.execute("SELECT value FROM app_settings WHERE key = ?", (flag_key,)).fetchone()
            if row and row["value"] == "1":
                return
            retail_ids = {
                r["id"]
                for r in conn.execute(
                    "SELECT id FROM customers WHERE normalized_name IN ('NGUOI MUA KHONG CUNG CAP THONG TIN', 'BAN CHO NGUOI TIEU DUNG')"
                ).fetchall()
            }
            rids_sql = ",".join(str(x) for x in sorted(retail_ids)) if retail_ids else "-1"
            del_al = conn.execute(
                f"""
                DELETE FROM customer_aliases
                WHERE customer_id IN ({rids_sql})
                  AND normalized_alias != ''
                  AND normalized_alias IN (
                      SELECT normalized_alias FROM customer_aliases WHERE customer_id NOT IN ({rids_sql}) AND normalized_alias != ''
                      UNION
                      SELECT normalized_name FROM customers WHERE id NOT IN ({rids_sql}) AND normalized_name != ''
                  )
                """
            ).rowcount
            rest_in = conn.execute(
                f"""
                UPDATE bank_transactions
                SET tx_category = 'sale_inflow'
                WHERE credit_amount > 0
                  AND tx_category IN ('ignored', 'debit_ignored', 'internal_transfer')
                  AND (
                      id IN (SELECT DISTINCT bank_tx_id FROM reconciliations)
                      OR (customer_id IS NOT NULL AND customer_id NOT IN ({rids_sql}))
                  )
                """
            ).rowcount
            rest_out = conn.execute(
                f"""
                UPDATE bank_transactions
                SET tx_category = 'debit_expense'
                WHERE debit_amount > 0 AND COALESCE(credit_amount, 0) = 0
                  AND tx_category IN ('ignored', 'debit_ignored', 'internal_transfer')
                  AND (
                      id IN (SELECT DISTINCT bank_tx_id FROM reconciliations)
                      OR (customer_id IS NOT NULL AND customer_id NOT IN ({rids_sql}))
                  )
                """
            ).rowcount
            resolved = resolve_bank_customers(conn)
            conn.execute(
                "INSERT INTO app_settings (key, value) VALUES (?, '1') ON CONFLICT(key) DO UPDATE SET value = '1'",
                (flag_key,),
            )
            print(
                f"[AUTO-SYNC-ALIAS-AR] Đã xóa {del_al} alias trùng trên khách lẻ, khôi phục {rest_in + rest_out} GD bị ẩn, "
                f"và đồng bộ {resolved} GD ngân hàng vào đúng Công nợ KH/NCC."
            )
    except Exception as exc:
        print(f"[AUTO-SYNC-ALIAS-AR] Lỗi đồng bộ alias vào công nợ: {exc}")


def _run_startup_merge_duplicate_aliased_customers():
    """One-time merge of duplicate customer records where Customer A's normalized_name is explicitly
    registered as an alias of Customer B (e.g. 'HỘ KINH DOANH QUÁN CƠM BỐN LANH (0766767568)' ->
    'HỘ KINH DOANH QUÁN CƠM BỐN LANH', 'Nguyễn Thị Nhất' -> 'HỘ KINH DOANH NGUYỄN THỊ NHẤT',
    'NGUYỄN THỊ MỸ TANG' -> 'HỘ KINH DOANH NGUYỄN THỊ MỸ TANG'), while keeping 'Lê Thị Tuyết' (2025) separate."""
    flag_key = "auto_merge_dup_aliased_customers_v1"
    try:
        with get_conn() as conn:
            row = conn.execute("SELECT value FROM app_settings WHERE key = ?", (flag_key,)).fetchone()
            if row and row["value"] == "1":
                return
            retail_ids = {
                r["id"]
                for r in conn.execute(
                    "SELECT id FROM customers WHERE normalized_name IN ('NGUOI MUA KHONG CUNG CAP THONG TIN', 'BAN CHO NGUOI TIEU DUNG')"
                ).fetchall()
            }
            rids_sql = ",".join(str(x) for x in sorted(retail_ids)) if retail_ids else "-1"
            pairs = conn.execute(
                f"""
                SELECT c1.id AS src_id, c1.canonical_name AS src_name, c1.normalized_name AS src_norm,
                       c2.id AS dst_id, c2.canonical_name AS dst_name, c2.normalized_name AS dst_norm
                FROM customer_aliases a
                JOIN customers c1 ON c1.normalized_name = a.normalized_alias AND c1.id != a.customer_id
                JOIN customers c2 ON c2.id = a.customer_id
                WHERE c1.id NOT IN ({rids_sql}) AND c2.id NOT IN ({rids_sql})
                """
            ).fetchall()
            merged_cnt = 0
            invs_moved = 0
            bank_moved = 0
            merged_ids: set[int] = set()
            has_mp = bool(conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='manual_payments'").fetchone())
            for p in pairs:
                src_id, dst_id = p["src_id"], p["dst_id"]
                if src_id in merged_ids or dst_id in merged_ids:
                    continue
                # Preserve user's explicit 2025/2026 split for Lê Thị Tuyết vs HỘ KINH DOANH BÉ TUYẾT
                if p["src_norm"] == "LE THI TUYET" and p["dst_norm"] == "HO KINH DOANH BE TUYET":
                    continue
                invs_moved += conn.execute("UPDATE invoices SET customer_id = ? WHERE customer_id = ?", (dst_id, src_id)).rowcount
                bank_moved += conn.execute("UPDATE bank_transactions SET customer_id = ? WHERE customer_id = ?", (dst_id, src_id)).rowcount
                if has_mp:
                    conn.execute("UPDATE manual_payments SET customer_id = ? WHERE customer_id = ?", (dst_id, src_id))
                conn.execute("UPDATE OR IGNORE customer_aliases SET customer_id = ? WHERE customer_id = ?", (dst_id, src_id))
                conn.execute("DELETE FROM customer_aliases WHERE customer_id = ?", (src_id,))
                conn.execute("DELETE FROM opening_balances WHERE customer_id = ?", (src_id,))
                conn.execute("DELETE FROM customers WHERE id = ?", (src_id,))
                merged_ids.add(src_id)
                merged_cnt += 1
            conn.execute(
                "INSERT INTO app_settings (key, value) VALUES (?, '1') ON CONFLICT(key) DO UPDATE SET value = '1'",
                (flag_key,),
            )
            print(
                f"[AUTO-MERGE-DUP-CUST] Đã gộp {merged_cnt} khách hàng trùng tên/alias ({invs_moved} HĐ, {bank_moved} GD NH) về đúng sổ chính."
            )
    except Exception as exc:
        print(f"[AUTO-MERGE-DUP-CUST] Lỗi gộp khách hàng trùng: {exc}")


def _run_startup_clean_cross_customer_seq():
    """One-time cleanup: delete any sequence_amount/unique_amount reconciliation where bank tx and invoice
    belong to two DIFFERENT real named customers (e.g. Hồ Thanh Bình wrongly re-matched onto SOHO Đà Nẵng)."""
    flag_key = "auto_clean_cross_customer_seq_v2"
    try:
        with get_conn() as conn:
            row = conn.execute("SELECT value FROM app_settings WHERE key = ?", (flag_key,)).fetchone()
            if row and row["value"] == "1":
                return
            retail_ids = {
                r["id"]
                for r in conn.execute(
                    "SELECT id FROM customers WHERE normalized_name IN ('NGUOI MUA KHONG CUNG CAP THONG TIN', 'BAN CHO NGUOI TIEU DUNG')"
                ).fetchall()
            }
            rids_sql = ",".join(str(x) for x in sorted(retail_ids)) if retail_ids else "-1"
            del_cnt = conn.execute(
                f"""
                DELETE FROM reconciliations
                WHERE match_method IN ('sequence_amount', 'unique_amount')
                  AND id IN (
                      SELECT m.id
                      FROM reconciliations m
                      JOIN bank_transactions b ON b.id = m.bank_tx_id
                      JOIN invoices i ON i.id = m.invoice_id
                      WHERE COALESCE(i.direction, 'sale') = 'sale'
                        AND b.customer_id IS NOT NULL AND i.customer_id IS NOT NULL
                        AND b.customer_id NOT IN ({rids_sql}) AND i.customer_id NOT IN ({rids_sql})
                        AND b.customer_id != i.customer_id
                  )
                """
            ).rowcount
            conn.execute(
                "INSERT INTO app_settings (key, value) VALUES (?, '1') ON CONFLICT(key) DO UPDATE SET value = '1'",
                (flag_key,),
            )
            print(f"[AUTO-CLEAN-SEQ] Đã gỡ {del_cnt} lệnh ghép tự động nhầm giữa 2 khách hàng khác nhau.")
    except Exception as exc:
        print(f"[AUTO-CLEAN-SEQ] Lỗi dọn ghép nhầm: {exc}")


def _run_startup_clean_bad_exact_invoice_ref():
    """One-time cleanup: delete false Pass-1 'exact_invoice_ref' sales matches where bank sender is NOT
    in that customer's Tab 8 alias list (Danh Sách & Gộp Tên) and does not match the customer's canonical name
    (e.g. NGUYEN THANH HIEN wrongly matched to SOHO C26MTK-92)."""
    flag_key = "auto_clean_bad_exact_invoice_ref_v2"
    try:
        with get_conn() as conn:
            row = conn.execute("SELECT value FROM app_settings WHERE key = ?", (flag_key,)).fetchone()
            if row and row["value"] == "1":
                return
            retail_ids = {
                r["id"]
                for r in conn.execute(
                    "SELECT id FROM customers WHERE normalized_name IN ('NGUOI MUA KHONG CUNG CAP THONG TIN', 'BAN CHO NGUOI TIEU DUNG')"
                ).fetchall()
            }
            bad_rows = conn.execute(
                """
                SELECT m.id, m.bank_tx_id, b.credit_amount, b.customer_id AS b_cid, b.extracted_sender,
                       i.total_amount, i.customer_id AS i_cid, c.normalized_name AS i_norm
                FROM reconciliations m
                JOIN bank_transactions b ON b.id = m.bank_tx_id
                JOIN invoices i ON i.id = m.invoice_id
                LEFT JOIN customers c ON c.id = i.customer_id
                WHERE m.match_method = 'exact_invoice_ref'
                  AND COALESCE(i.direction, 'sale') = 'sale'
                  AND i.customer_id IS NOT NULL
                """
            ).fetchall()
            del_cnt = 0
            reset_bank_ids: set[int] = set()
            for r in bad_rows:
                i_cid = r["i_cid"]
                if i_cid in retail_ids:
                    continue
                ns = normalize_text(r["extracted_sender"] or "")
                i_norm = r["i_norm"] or ""
                same_name = bool(ns and i_norm and (ns == i_norm or (len(ns) >= 6 and (ns in i_norm or i_norm in ns))))
                has_al = bool(
                    ns and conn.execute(
                        "SELECT 1 FROM customer_aliases WHERE customer_id = ? AND normalized_alias = ?",
                        (i_cid, ns),
                    ).fetchone()
                )
                if not same_name and not has_al:
                    conn.execute("DELETE FROM reconciliations WHERE id = ?", (r["id"],))
                    del_cnt += 1
                    if r["b_cid"] == i_cid:
                        reset_bank_ids.add(r["bank_tx_id"])
            if reset_bank_ids:
                ph = ",".join("?" for _ in reset_bank_ids)
                conn.execute(f"UPDATE bank_transactions SET customer_id = NULL WHERE id IN ({ph})", list(reset_bank_ids))
                resolve_bank_customers(conn)
            conn.execute(
                "INSERT INTO app_settings (key, value) VALUES (?, '1') ON CONFLICT(key) DO UPDATE SET value = '1'",
                (flag_key,),
            )
            print(f"[AUTO-CLEAN-EXACT-REF] Đã gỡ {del_cnt} lệnh ghép nhầm ngoài danh sách Gộp tên (Tab 8), khôi phục {len(reset_bank_ids)} GD NH.")
    except Exception as exc:
        print(f"[AUTO-CLEAN-EXACT-REF] Lỗi dọn ghép nhầm Pass 1: {exc}")


def main():
    init_db()
    with get_conn() as _conn:
        init_inventory_schema(_conn)
    _run_startup_retail_consolidation()
    _run_startup_tuyet_2026_migration()
    _run_startup_retail_placeholder_repair()
    _run_startup_ar_bank_consistency_repair()
    _run_startup_merge_ngo_viet_bao_to_dong_kinh()
    _run_startup_fix_false_cross_matches()
    _run_startup_restore_matched_ignored_bank()
    _run_startup_sync_all_aliases_to_ar()
    _run_startup_merge_duplicate_aliased_customers()
    _run_startup_clean_cross_customer_seq()
    _run_startup_clean_bad_exact_invoice_ref()
    host = os.environ.get("HOST", "0.0.0.0" if IN_DOCKER else "127.0.0.1").strip() or "127.0.0.1"
    base_port = int(os.environ.get("PORT", "8765"))
    default_url = f"http://127.0.0.1:{base_port}"

    if not IN_DOCKER:
        running, remote_ver = _get_running_server_version(default_url)
        if running:
            if remote_ver == APP_VERSION:
                print(f"Phần mềm đang chạy sẵn (phiên bản {APP_VERSION}) tại: {default_url}")
                if "--no-browser" not in sys.argv:
                    _open_browser(default_url)
                return
            else:
                print(f"Phát hiện phiên bản cũ ({remote_ver or 'legacy'}) đang chạy, đang cập nhật sang {APP_VERSION}...")
                _shutdown_old_server(default_url)
                for _ in range(10):
                    time.sleep(0.25)
                    still_up, _ = _get_running_server_version(default_url)
                    if not still_up:
                        break

    server = None
    port = base_port
    candidates = [base_port] if IN_DOCKER else list(range(base_port, base_port + 10))
    for candidate in candidates:
        try:
            server = ExclusiveHTTPServer((host, candidate), AppHandler)
            port = candidate
            break
        except OSError:
            continue

    if server is None:
        print(f"Không thể mở cổng {base_port}. Vui lòng đóng bớt ứng dụng đang chiếm cổng.")
        return

    url = f"http://{host}:{port}"
    print(f"Phần mềm Đối chiếu Hóa đơn & Công nợ ({APP_VERSION}) đang chạy tại: {url}")
    if AUTH_ACCOUNTS:
        print(f"Bảo mật đăng nhập: ĐANG BẬT (tài khoản: {', '.join(AUTH_ACCOUNTS.keys())})")
    if not IN_DOCKER:
        print(f"Nếu trình duyệt không tự mở, hãy mở Chrome/Edge và vào: {url}")
        print("(Giữ cửa sổ này mở trong suốt lúc sử dụng phần mềm)")

    if not IN_DOCKER and "--no-browser" not in sys.argv:
        threading.Timer(0.6, _open_browser, args=(url,)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nĐã tắt server.")


if __name__ == "__main__":
    main()
