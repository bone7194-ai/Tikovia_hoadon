from datetime import datetime
import itertools
from typing import Any

from db import (
    get_conn,
    normalize_text,
    core_business_name,
    find_or_create_customer,
    add_or_update_alias,
    apply_exclusion_rules,
    is_valid_bank_account,
    VALID_INV_I_STATUS_SQL,
    now_iso,
)
from parsers import extract_invoice_refs_from_details, parse_explicit_invoice_tokens


def _parse_date_only(s: str) -> datetime | None:
    if not s:
        return None
    try:
        return datetime.strptime(s[:10], "%Y-%m-%d")
    except ValueError:
        return None


def _date_diff_days(d1: str, d2: str) -> int:
    dt1 = _parse_date_only(d1)
    dt2 = _parse_date_only(d2)
    if not dt1 or not dt2:
        return 0
    return abs((dt1 - dt2).days)


def _name_matches(sender: str, buyer_name: str) -> bool:
    s_core = core_business_name(sender)
    b_core = core_business_name(buyer_name)
    if not s_core or not b_core:
        return False
    if s_core == b_core:
        return True
    if len(s_core) >= 5 and len(b_core) >= 5 and (s_core in b_core or b_core in s_core):
        return True
    return False


def resolve_bank_customers(conn) -> int:
    """Assign customer_id on bank transactions using saved customer_aliases and customer canonical names."""
    retail_ph_ids = {
        r["id"]
        for r in conn.execute(
            "SELECT id FROM customers WHERE normalized_name IN ('NGUOI MUA KHONG CUNG CAP THONG TIN', 'BAN CHO NGUOI TIEU DUNG')"
        ).fetchall()
    }
    aliases = conn.execute(
        """
        SELECT a.customer_id, a.normalized_alias, a.bank_account, a.keyword,
               CASE WHEN c.normalized_name IN ('NGUOI MUA KHONG CUNG CAP THONG TIN', 'BAN CHO NGUOI TIEU DUNG') THEN 1 ELSE 0 END AS is_retail
        FROM customer_aliases a
        JOIN customers c ON c.id = a.customer_id
        ORDER BY is_retail DESC, a.id ASC
        """
    ).fetchall()
    customers = conn.execute(
        "SELECT id, canonical_name, normalized_name, COALESCE(party_role, 'customer') AS party_role FROM customers"
    ).fetchall()

    acc_map: dict[str, int] = {}
    alias_name_map: dict[str, int] = {}
    keyword_list: list[tuple[str, int]] = []
    # Because aliases are ordered with is_retail DESC (retail first, real customers last),
    # real customer aliases always take precedence over retail placeholder aliases.
    for a in aliases:
        if a["bank_account"] and is_valid_bank_account(a["bank_account"]):
            acc_map[a["bank_account"].strip()] = a["customer_id"]
        if a["normalized_alias"]:
            na = a["normalized_alias"]
            alias_name_map[na] = a["customer_id"]
            for pfx in ("VND TGTT ", "VND HKD HKD ", "VND HKD ", "VND "):
                if na.startswith(pfx):
                    alias_name_map[na[len(pfx):].strip()] = a["customer_id"]
        if a["keyword"]:
            nk = normalize_text(a["keyword"])
            if nk:
                keyword_list.append((nk, a["customer_id"]))
    # Put real-customer keywords ahead of retail keywords
    keyword_list.sort(key=lambda kv: 1 if kv[1] in retail_ph_ids else 0)

    cust_core_map: list[tuple[str, int, str]] = []
    cust_core_padded: list[tuple[str, str, int, str]] = []
    for c in customers:
        if c["id"] in retail_ph_ids:
            continue
        cname_raw = str(c["canonical_name"] or "")
        seen_cb: set[str] = set()
        # Always index the FULL canonical name first so names like "T&T" or "A&B" are never shattered.
        parts = [cname_raw]
        if " & " in cname_raw:
            parts.extend(p.strip() for p in cname_raw.split(" & ") if p.strip())
        for part in parts:
            cb = core_business_name(part)
            if not cb or cb in seen_cb:
                continue
            if part != cname_raw and len(cb) < 6:
                continue
            seen_cb.add(cb)
            cust_core_map.append((cb, c["id"], c["party_role"]))
            if len(cb) >= 8:
                cust_core_padded.append((f" {cb} ", cb, c["id"], c["party_role"]))

    txs = conn.execute(
        "SELECT id, tx_category, extracted_sender, raw_counterparty, counterparty_account, details, customer_id, COALESCE(manual_lock, 0) AS manual_lock FROM bank_transactions WHERE tx_category IN ('sale_inflow', 'debit_expense')"
    ).fetchall()

    updated = 0
    for tx in txs:
        if tx["manual_lock"]:
            continue
        cur_cid = tx["customer_id"]
        is_on_retail = cur_cid in retail_ph_ids
        if cur_cid is not None and not is_on_retail:
            continue
        matched_cid = None
        acc = (tx["counterparty_account"] or "").strip()
        if acc and is_valid_bank_account(acc) and acc in acc_map:
            matched_cid = acc_map[acc]

        if not matched_cid:
            for cand in (tx["extracted_sender"], tx["raw_counterparty"]):
                nc = normalize_text(cand)
                if nc and nc in alias_name_map:
                    matched_cid = alias_name_map[nc]
                    break

        if not matched_cid and tx["details"]:
            nd = normalize_text(tx["details"])
            for kw, cid in keyword_list:
                if kw in nd:
                    matched_cid = cid
                    break

        if not matched_cid and not is_on_retail:
            want_supplier = tx["tx_category"] == "debit_expense"
            # Prefer matching party_role first, then allow 'both' / any.
            # Compare both normalized core AND space-stripped compact core to handle mid-word line wraps (e.g. 'MIN H KHANG' == 'MINH KHANG').
            for cand in (tx["extracted_sender"], tx["raw_counterparty"]):
                sc = core_business_name(cand)
                if not sc:
                    continue
                sc_cmp = sc.replace(" ", "")
                role_cands = []
                for cb, cid, prole in cust_core_map:
                    cb_cmp = cb.replace(" ", "")
                    is_match = (
                        sc == cb
                        or (len(sc_cmp) >= 8 and sc_cmp == cb_cmp)
                        or (len(sc) >= 6 and len(cb) >= 6 and (sc in cb or cb in sc))
                        or (len(sc_cmp) >= 10 and len(cb_cmp) >= 10 and (sc_cmp in cb_cmp or cb_cmp in sc_cmp))
                    )
                    if is_match:
                        role_match = (prole in ("supplier", "both")) if want_supplier else (prole != "supplier")
                        role_cands.append((0 if role_match else 1, 0 if sc_cmp == cb_cmp else 1, -len(cb_cmp), cid))
                if role_cands:
                    role_cands.sort()
                    matched_cid = role_cands[0][3]
                    break

        if not matched_cid and not is_on_retail and tx["details"]:
            # Fast whole-word fallback: match distinctive customer/supplier business names inside transfer details
            # (e.g. when raw_counterparty is blank, truncated, or a bank/gateway name)
            nd_det = normalize_text(tx["details"])
            nd_core = core_business_name(tx["details"])
            padded_det = f" {nd_det} " if nd_det else ""
            padded_core = f" {nd_core} " if nd_core else ""
            want_supplier = tx["tx_category"] == "debit_expense"
            det_cands = []
            for cb_pad, cb, cid, prole in cust_core_padded:
                if (padded_det and cb_pad in padded_det) or (padded_core and cb_pad in padded_core):
                    role_match = (prole in ("supplier", "both")) if want_supplier else (prole != "supplier")
                    det_cands.append((0 if role_match else 1, -len(cb), cid))
            if det_cands:
                det_cands.sort()
                # Only auto-assign when top match is unambiguous (not tied with a different customer_id)
                top_cid = det_cands[0][2]
                tied_other = [c for c in det_cands if c[0] == det_cands[0][0] and c[1] == det_cands[0][1] and c[2] != top_cid]
                if not tied_other:
                    matched_cid = top_cid

        if matched_cid and matched_cid != cur_cid:
            # Never overwrite a retail placeholder with another retail placeholder
            if is_on_retail and matched_cid in retail_ph_ids:
                continue
            conn.execute(
                "UPDATE bank_transactions SET customer_id = ? WHERE id = ?",
                (matched_cid, tx["id"]),
            )
            # If this tx was promoted from retail placeholder to a real customer, also promote any retail-placeholder invoice matched to it
            if is_on_retail and retail_ph_ids:
                rph_sql = ",".join(str(x) for x in sorted(retail_ph_ids))
                conn.execute(
                    f"""
                    UPDATE invoices
                    SET customer_id = ?
                    WHERE customer_id IN ({rph_sql})
                      AND COALESCE(manual_lock, 0) = 0
                      AND COALESCE(direction, 'sale') = 'sale'
                      AND id IN (SELECT invoice_id FROM reconciliations WHERE bank_tx_id = ?)
                    """,
                    (matched_cid, tx["id"]),
                )
            updated += 1
    return updated


def run_auto_reconcile(
    tolerance: int = 100,
    date_window_days: int = 7,
    scope: str = "all",
    year: str = "",
    batch_ids: list[int] | None = None,
) -> dict[str, Any]:
    """
    Multi-pass reconciliation engine:
      0. explicit_col: explicit 'HÓA ĐƠN' column from bank Excel
      1. exact_invoice_ref: invoice number mentioned in bank details (e.g. 'hd 8242')
      2. alias_amount: known customer_id + amount within tolerance
      3. name_amount: matching business/person name + amount within tolerance
      4. sequence_amount: DP chronological alignment for POS invoices (handles blank buyer names & duplicate amounts)
    Supports scope ('draft' | 'posted' | 'all'), year ('2025' | '2026' | ''), and optional batch_ids.
    """
    stats = {
        "excluded_now": 0,
        "aliases_resolved": 0,
        "explicit_col": 0,
        "exact_invoice_ref": 0,
        "alias_amount": 0,
        "name_amount": 0,
        "unique_amount": 0,
        "sequence_amount": 0,
        "supplier_matched_now": 0,
        "total_matched_now": 0,
    }

    inv_extra_sql = ""
    inv_params: list[Any] = []
    tx_extra_sql = ""
    tx_params: list[Any] = []

    if scope in ("draft", "posted"):
        inv_extra_sql += " AND COALESCE(i.ledger_status, 'posted') = ?"
        inv_params.append(scope)
        tx_extra_sql += " AND COALESCE(b.ledger_status, 'posted') = ?"
        tx_params.append(scope)

    y = str(year or "").strip()
    if y and y.isdigit():
        inv_extra_sql += " AND substr(i.invoice_date, 1, 4) = ?"
        inv_params.append(y)
        tx_extra_sql += " AND substr(b.tx_date, 1, 4) = ?"
        tx_params.append(y)

    if batch_ids:
        ph = ",".join("?" for _ in batch_ids)
        inv_extra_sql += f" AND i.import_batch_id IN ({ph})"
        inv_params.extend(batch_ids)
        tx_extra_sql += f" AND b.import_batch_id IN ({ph})"
        tx_params.extend(batch_ids)

    with get_conn() as conn:
        stats["excluded_now"] = apply_exclusion_rules(conn)
        stats["aliases_resolved"] = resolve_bank_customers(conn)

        # Fetch sales invoices that still have remaining unpaid balance
        inv_rows = conn.execute(
            f"""
            SELECT i.*, (i.total_amount - COALESCE(r.settled, 0)) AS remaining_amount
            FROM invoices i
            LEFT JOIN (
                SELECT invoice_id, SUM(matched_amount + ABS(diff_amount)) AS settled
                FROM reconciliations
                GROUP BY invoice_id
            ) r ON r.invoice_id = i.id
            WHERE COALESCE(i.direction, 'sale') = 'sale'
              AND i.total_amount > 0
              AND (i.total_amount - COALESCE(r.settled, 0)) > 0
              AND {VALID_INV_I_STATUS_SQL}
              {inv_extra_sql}
            ORDER BY i.invoice_date ASC, i.series ASC, CAST(i.invoice_no AS INTEGER) ASC
            """,
            inv_params,
        ).fetchall()

        tx_rows = conn.execute(
            f"""
            SELECT b.*, (b.credit_amount - COALESCE(r.used, 0)) AS remaining_credit
            FROM bank_transactions b
            LEFT JOIN (
                SELECT bank_tx_id, SUM(matched_amount) AS used
                FROM reconciliations
                GROUP BY bank_tx_id
            ) r ON r.bank_tx_id = b.id
            WHERE b.tx_category = 'sale_inflow'
              AND (b.credit_amount - COALESCE(r.used, 0)) > 0
              {tx_extra_sql}
            ORDER BY b.tx_datetime ASC, b.id ASC
            """,
            tx_params,
        ).fetchall()

        # Anchors grouped by series for fast lookup
        existing_anchors = conn.execute(
            """
            SELECT b.tx_datetime, i.series, CAST(i.invoice_no AS INTEGER) AS inv_num
            FROM reconciliations r
            JOIN bank_transactions b ON b.id = r.bank_tx_id
            JOIN invoices i ON i.id = r.invoice_id
            WHERE COALESCE(i.direction, 'sale') = 'sale'
            """
        ).fetchall()
        anchors_by_series: dict[str, list[tuple[str, int]]] = {}
        for a in existing_anchors:
            anchors_by_series.setdefault(a["series"], []).append((a["tx_datetime"], int(a["inv_num"])))

        unmatched_invs = {r["id"]: dict(r) for r in inv_rows}
        unmatched_txs = {r["id"]: dict(r) for r in tx_rows}

        # Toàn bộ hóa đơn bán ra hợp lệ (kể cả HĐ đã khớp đủ) để Pass 0 ghép thêm GD thứ 2/3 khi cột HÓA ĐƠN ghi rõ cùng 1 số HĐ
        all_sale_rows = conn.execute(
            f"""
            SELECT i.*, 0 AS remaining_amount
            FROM invoices i
            WHERE COALESCE(i.direction, 'sale') = 'sale'
              AND i.total_amount > 0
              AND {VALID_INV_I_STATUS_SQL}
              {inv_extra_sql}
            ORDER BY i.invoice_date ASC, i.series ASC, CAST(i.invoice_no AS INTEGER) ASC
            """,
            inv_params,
        ).fetchall()
        all_sale_invs = {r["id"]: dict(r) for r in all_sale_rows}
        rejected_pairs = {
            (r[0], r[1])
            for r in conn.execute("SELECT bank_tx_id, invoice_id FROM rejected_matches").fetchall()
        }

        def record_match(
            tx_id: int,
            inv_id: int,
            method: str,
            confidence: str,
            note: str = "",
            alloc_override: int | None = None,
            keep_partial: bool = False,
            allow_settled_inv: bool = False,
        ):
            if (tx_id, inv_id) in rejected_pairs:
                return
            tx = unmatched_txs.get(tx_id)
            inv = unmatched_invs.get(inv_id)
            is_extra_attach = False
            if not inv and allow_settled_inv:
                inv = all_sale_invs.get(inv_id)
                is_extra_attach = inv is not None
            if not tx or not inv:
                return
            rem_tx = tx["remaining_credit"]
            rem_inv = inv["remaining_amount"]
            if is_extra_attach:
                matched_amt = min(alloc_override, rem_tx) if alloc_override is not None else rem_tx
                diff = 0
            elif alloc_override is not None:
                matched_amt = min(alloc_override, rem_tx)
                diff = rem_inv - matched_amt if abs(rem_inv - matched_amt) <= tolerance else 0
            else:
                diff_raw = rem_inv - rem_tx
                if abs(diff_raw) <= tolerance:
                    matched_amt = min(rem_tx, rem_inv)
                    diff = diff_raw
                else:
                    matched_amt = min(rem_tx, rem_inv)
                    diff = 0

            conn.execute(
                """
                INSERT OR IGNORE INTO reconciliations (
                    bank_tx_id, invoice_id, matched_amount, diff_amount, match_method, confidence, note, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (tx_id, inv_id, matched_amt, diff, method, confidence, note, now_iso()),
            )
            retail_ph_ids = {
                r["id"]
                for r in conn.execute(
                    "SELECT id FROM customers WHERE normalized_name IN ('NGUOI MUA KHONG CUNG CAP THONG TIN', 'BAN CHO NGUOI TIEU DUNG')"
                ).fetchall()
            }
            tx_cid = tx.get("customer_id")
            inv_cid = inv.get("customer_id")
            tx_is_real = bool(tx_cid) and tx_cid not in retail_ph_ids
            inv_is_real = bool(inv_cid) and inv_cid not in retail_ph_ids
            if tx_is_real and not inv_is_real and not inv.get("manual_lock") and confidence != "needs_alias":
                conn.execute("UPDATE invoices SET customer_id = ? WHERE id = ?", (tx_cid, inv_id))
                inv["customer_id"] = tx_cid
            elif inv_is_real and not tx_is_real and not tx.get("manual_lock") and confidence != "needs_alias":
                conn.execute("UPDATE bank_transactions SET customer_id = ? WHERE id = ?", (inv_cid, tx_id))
                tx["customer_id"] = inv_cid

            tx["remaining_credit"] = max(0, rem_tx - matched_amt)
            inv["remaining_amount"] = max(0, rem_inv - (matched_amt + abs(diff)))

            if not keep_partial or tx["remaining_credit"] <= 0:
                unmatched_txs.pop(tx_id, None)
            if inv["remaining_amount"] <= 0:
                unmatched_invs.pop(inv_id, None)

            try:
                anchors_by_series.setdefault(inv["series"], []).append((tx["tx_datetime"], int(inv["invoice_no"])))
            except ValueError:
                pass
            stats[method] += 1
            stats["total_matched_now"] += 1

        # Pass 0: Explicit 'HÓA ĐƠN' column from bank statement — ALWAYS runs FIRST before any other rule.
        # Supports 1-1 ('31MTA'), 1-many ('2+3+4MTA', '2677 và 1418 và 2748'), and multi-tx -> same invoice (e.g. 2 days both '131').
        inv_by_no: dict[str, list[dict]] = {}
        for inv in unmatched_invs.values():
            inv_by_no.setdefault(str(inv["invoice_no"]), []).append(inv)
        all_inv_by_no: dict[str, list[dict]] = {}
        for inv in all_sale_invs.values():
            all_inv_by_no.setdefault(str(inv["invoice_no"]), []).append(inv)

        explicit_reserved_tx_ids: set[int] = set()
        for tx_id in list(unmatched_txs.keys()):
            tx = unmatched_txs.get(tx_id)
            if not tx:
                continue
            raw_ref = tx.get("explicit_invoice_ref") or ""
            tokens = parse_explicit_invoice_tokens(raw_ref)
            if not tokens:
                continue

            # Đánh dấu dòng NH đã chỉ định rõ số HĐ ở cột HÓA ĐƠN -> không cho các vòng heuristic sau ghép nhầm sang HĐ khác
            explicit_reserved_tx_ids.add(tx_id)
            tx_yr = (tx.get("tx_date") or "")[:4]
            tx_yr2 = tx_yr[2:4] if len(tx_yr) == 4 and tx_yr.isdigit() else ""

            selected_invs: list[dict] = []
            used_ids: set[int] = set()
            for inv_no, series_hint in tokens:
                # Ưu tiên HĐ chưa khớp đủ trước; nếu không còn (VD 2 giao dịch NH cùng ghi 1 số HĐ như '131') thì ghép thêm vào đúng tờ HĐ đó
                cands = [
                    inv for inv in inv_by_no.get(inv_no, [])
                    if inv["id"] in unmatched_invs and inv["id"] not in used_ids
                ]
                if not cands:
                    cands = [
                        inv for inv in all_inv_by_no.get(inv_no, [])
                        if inv["id"] not in used_ids
                    ]
                if not cands:
                    continue
                if series_hint:
                    hinted = [c for c in cands if series_hint in (c["series"] or "").upper()]
                    if hinted:
                        cands = hinted
                # Chống ghép nhầm khác năm (VD giao dịch 2026 ghi '31MTA' không được ghép nhầm sang C25MTA-31 của năm 2025)
                near_cands = [
                    c for c in cands
                    if (not tx_yr)
                    or (c.get("invoice_date") or "")[:4] == tx_yr
                    or _date_diff_days(tx["tx_date"], c.get("invoice_date") or "") <= 45
                ]
                if near_cands:
                    cands = near_cands
                else:
                    # Nếu tất cả ứng viên đều khác năm và cách > 45 ngày -> bỏ qua để tránh ghép nhầm khác năm
                    continue

                if len(cands) > 1:
                    cands.sort(
                        key=lambda c: (
                            0 if (tx_yr and (c.get("invoice_date") or "")[:4] == tx_yr) else 1,
                            0 if (tx_yr2 and f"C{tx_yr2}" in (c.get("series") or "").upper()) else 1,
                            0 if (tx.get("customer_id") and c.get("customer_id") == tx["customer_id"]) else 1,
                            _date_diff_days(tx["tx_date"], c["invoice_date"]),
                            abs((c.get("remaining_amount") or c.get("total_amount") or 0) - tx["remaining_credit"]),
                        )
                    )
                chosen = cands[0]
                selected_invs.append(chosen)
                used_ids.add(chosen["id"])

            if not selected_invs:
                continue

            # Allocate tx.remaining_credit across selected_invs
            note_txt = f"Cột HÓA ĐƠN: {raw_ref}"
            if len(selected_invs) == 1:
                inv = selected_invs[0]
                record_match(tx_id, inv["id"], "explicit_col", "high", note_txt, keep_partial=False, allow_settled_inv=True)
            else:
                for idx_inv, inv in enumerate(selected_invs):
                    if tx_id not in unmatched_txs:
                        break
                    tx_cur = unmatched_txs[tx_id]
                    rem_tx = tx_cur["remaining_credit"]
                    if rem_tx <= 0:
                        break
                    is_last = idx_inv == len(selected_invs) - 1
                    inv_rem = inv.get("remaining_amount") or 0
                    alloc = rem_tx if is_last else (min(rem_tx, inv_rem) if inv_rem > 0 else max(1, rem_tx // (len(selected_invs) - idx_inv)))
                    record_match(
                        tx_id,
                        inv["id"],
                        "explicit_col",
                        "high",
                        note_txt,
                        alloc_override=alloc,
                        keep_partial=not is_last,
                        allow_settled_inv=True,
                    )

        # Bảo vệ tuyệt đối: mọi GD NH có ghi rõ cột HÓA ĐƠN mà chưa khớp ở Pass 0 sẽ KHÔNG bị các vòng 1-4 ghép nhầm sang HĐ khác
        for r_tx_id in explicit_reserved_tx_ids:
            unmatched_txs.pop(r_tx_id, None)

        # Only run heuristic Passes 1-4 on fully-unmatched invoices (remaining == total_amount)
        # Build fast lookup indexes
        invs_by_no_full: dict[str, list[dict]] = {}
        invs_by_cid: dict[int, list[dict]] = {}
        invs_by_core: dict[str, list[dict]] = {}
        for inv in unmatched_invs.values():
            if inv["remaining_amount"] != inv["total_amount"]:
                continue
            invs_by_no_full.setdefault(str(inv["invoice_no"]), []).append(inv)
            if inv.get("customer_id"):
                invs_by_cid.setdefault(inv["customer_id"], []).append(inv)
            if inv.get("buyer_name"):
                cb = core_business_name(inv["buyer_name"])
                if cb:
                    invs_by_core.setdefault(cb, []).append(inv)

        # Pass 1: Explicit invoice reference in transfer details
        # Match strictly according to Tab 8 (Danh Sách & Gộp Tên):
        # - For any named customer invoice (Công ty / Hộ KD / KH riêng), the bank tx MUST belong to the SAME customer
        #   (via Tab 8 alias/customer_id or matching name). Never match a stranger who isn't in that customer's Tab 8 list.
        # - No artificial day limit when same customer (customers can pay 2-3 months later or in advance).
        retail_ph_ids_p1 = {
            r["id"]
            for r in conn.execute(
                "SELECT id FROM customers WHERE normalized_name IN ('NGUOI MUA KHONG CUNG CAP THONG TIN', 'BAN CHO NGUOI TIEU DUNG')"
            ).fetchall()
        }
        for tx_id in list(unmatched_txs.keys()):
            tx = unmatched_txs.get(tx_id)
            if not tx:
                continue
            refs = extract_invoice_refs_from_details(tx["details"])
            if not refs:
                continue
            tx_cid = tx.get("customer_id")
            sender_s = tx.get("extracted_sender") or tx.get("raw_counterparty") or ""
            cands = []
            for rno in refs:
                for inv in invs_by_no_full.get(rno, []):
                    if inv["id"] not in unmatched_invs:
                        continue
                    inv_cid = inv.get("customer_id")
                    inv_is_named = bool(inv_cid) and inv_cid not in retail_ph_ids_p1
                    same_customer = bool(
                        (tx_cid and inv_cid and tx_cid == inv_cid)
                        or (sender_s and inv.get("buyer_name") and _name_matches(sender_s, inv["buyer_name"]))
                    )
                    if inv_is_named:
                        # Named customer: MUST match via Tab 8 (Danh Sách & Gộp Tên) or canonical name
                        if not same_customer:
                            continue
                        if abs(inv["total_amount"] - tx["credit_amount"]) <= tolerance or tx["credit_amount"] <= inv["total_amount"]:
                            cands.append(inv)
                    else:
                        # Retail/blank invoice: allow exact amount match
                        if abs(inv["total_amount"] - tx["credit_amount"]) <= tolerance:
                            cands.append(inv)
            if len(cands) == 1:
                inv = cands[0]
                record_match(tx_id, inv["id"], "exact_invoice_ref", "high", f"Số HĐ {inv['invoice_no']} trong nội dung CK")

        # Pass 2: Known customer_id (via alias or canonical) + amount within tolerance (indexed O(N))
        for tx_id in list(unmatched_txs.keys()):
            tx = unmatched_txs.get(tx_id)
            if not tx:
                continue
            cid = tx.get("customer_id")
            if not cid:
                continue
            cands = []
            for inv in invs_by_cid.get(cid, []):
                if inv["id"] not in unmatched_invs:
                    continue
                diff = abs(inv["total_amount"] - tx["credit_amount"])
                if diff > tolerance:
                    continue
                ddiff = _date_diff_days(tx["tx_date"], inv["invoice_date"])
                if ddiff <= date_window_days:
                    cands.append((diff, ddiff, inv))
            if cands:
                cands.sort(key=lambda x: (x[0], x[1]))
                record_match(tx_id, cands[0][2]["id"], "alias_amount", "high", "Khớp theo Khách hàng/Alias & số tiền")

        # Pass 3: Name match (extracted_sender vs buyer_name) + amount within tolerance
        for tx_id in list(unmatched_txs.keys()):
            tx = unmatched_txs.get(tx_id)
            if not tx:
                continue
            sender = tx.get("extracted_sender") or tx.get("raw_counterparty") or ""
            s_core = core_business_name(sender)
            if not s_core:
                continue
            cands = []
            # Fast exact core match first, then substring match if needed
            for inv in invs_by_core.get(s_core, []):
                if inv["id"] not in unmatched_invs:
                    continue
                diff = abs(inv["total_amount"] - tx["credit_amount"])
                if diff <= tolerance:
                    ddiff = _date_diff_days(tx["tx_date"], inv["invoice_date"])
                    if ddiff <= date_window_days:
                        cands.append((diff, ddiff, inv))
            if not cands and len(s_core) >= 5:
                for b_core, blist in invs_by_core.items():
                    if len(b_core) >= 5 and (s_core in b_core or b_core in s_core):
                        for inv in blist:
                            if inv["id"] not in unmatched_invs:
                                continue
                            diff = abs(inv["total_amount"] - tx["credit_amount"])
                            if diff <= tolerance:
                                ddiff = _date_diff_days(tx["tx_date"], inv["invoice_date"])
                                if ddiff <= date_window_days:
                                    cands.append((diff, ddiff, inv))
            if cands:
                cands.sort(key=lambda x: (x[0], x[1]))
                record_match(tx_id, cands[0][2]["id"], "name_amount", "high", "Khớp tên & số tiền")

        # Pass 3.5: Unique 1-to-1 amount match ONLY for blank-name retail invoices (khách lẻ trống tên)
        # Never auto-match two DIFFERENT named parties by amount alone (e.g. Đặng Quang Khiêm vs Minh Quang Food).
        bucket_step = max(tolerance, 100)
        inv_buckets: dict[int, list[dict]] = {}
        for inv in unmatched_invs.values():
            if (not (inv.get("buyer_name") or "").strip()) and inv["remaining_amount"] == inv["total_amount"]:
                inv_buckets.setdefault(inv["total_amount"] // bucket_step, []).append(inv)

        tx_cands_map: dict[int, list[dict]] = {}
        inv_cands_map: dict[int, list[dict]] = {}
        for tx_id, tx in unmatched_txs.items():
            b = tx["credit_amount"] // bucket_step
            for kb in (b - 1, b, b + 1):
                for inv in inv_buckets.get(kb, []):
                    if abs(inv["total_amount"] - tx["credit_amount"]) <= tolerance and _date_diff_days(tx["tx_date"], inv["invoice_date"]) <= date_window_days:
                        tx_cands_map.setdefault(tx_id, []).append(inv)
                        inv_cands_map.setdefault(inv["id"], []).append(tx)

        for tx_id in list(unmatched_txs.keys()):
            if tx_id not in unmatched_txs:
                continue
            invs_for_tx = tx_cands_map.get(tx_id, [])
            if len(invs_for_tx) != 1:
                continue
            inv = invs_for_tx[0]
            if inv["id"] not in unmatched_invs or len(inv_cands_map.get(inv["id"], [])) != 1:
                continue
            tx = unmatched_txs[tx_id]
            sender = tx.get("extracted_sender") or tx.get("raw_counterparty") or ""
            note = (
                f"Khác tên: NH '{sender}' vs HĐ '{inv['buyer_name']}' — bấm Lưu Alias nếu cùng 1 khách"
                if sender
                else "Khớp duy nhất theo số tiền"
            )
            record_match(tx_id, inv["id"], "unique_amount", "needs_alias" if sender else "medium", note)

        retail_ph_ids_dp = {
            r["id"]
            for r in conn.execute(
                "SELECT id FROM customers WHERE normalized_name IN ('NGUOI MUA KHONG CUNG CAP THONG TIN', 'BAN CHO NGUOI TIEU DUNG')"
            ).fetchall()
        }

        # Pass 4: DP Sequence Alignment (runs globally for <= 600 items, or per-date slices for large multi-month imports)
        def run_dp_slice(slice_txs: list[dict], slice_invs: list[dict]):
            n, m = len(slice_txs), len(slice_invs)
            if n == 0 or m == 0 or n > 1000 or m > 1000:
                return

            def pair_score(tx: dict, inv: dict) -> float:
                diff = abs(inv["total_amount"] - tx["credit_amount"])
                if diff > tolerance:
                    return -1.0
                if _date_diff_days(tx["tx_date"], inv["invoice_date"]) > date_window_days:
                    return -1.0
                # HARD GUARD: Never auto-match two DIFFERENT real named customers (e.g. Hồ Thanh Bình vs SOHO Đà Nẵng)
                tx_cid = tx.get("customer_id")
                inv_cid = inv.get("customer_id")
                tx_is_real = bool(tx_cid) and tx_cid not in retail_ph_ids_dp
                inv_is_real = bool(inv_cid) and inv_cid not in retail_ph_ids_dp
                if tx_is_real and inv_is_real and tx_cid != inv_cid:
                    return -1.0
                # Also never auto-match a named real customer's invoice to a stranger's bank tx by amount alone
                if inv_is_real and (not tx_is_real):
                    sender_s = tx.get("extracted_sender") or tx.get("raw_counterparty") or ""
                    if sender_s and inv.get("buyer_name") and not _name_matches(sender_s, inv["buyer_name"]):
                        return -1.0
                score = 1000.0 - float(diff)
                try:
                    inv_num = int(inv["invoice_no"])
                    s_anchors = anchors_by_series.get(inv["series"], [])
                    # Sample up to 30 nearest anchors if very large
                    if len(s_anchors) > 30:
                        step = max(1, len(s_anchors) // 30)
                        s_anchors = s_anchors[::step]
                    for anc_dt, anc_num in s_anchors:
                        if (tx["tx_datetime"] < anc_dt and inv_num < anc_num) or (
                            tx["tx_datetime"] > anc_dt and inv_num > anc_num
                        ):
                            score += 400.0
                except ValueError:
                    pass
                if inv.get("buyer_name"):
                    score -= 100.0
                return score

            dp = [[0.0] * (m + 1) for _ in range(n + 1)]
            choice = [[0] * (m + 1) for _ in range(n + 1)]

            for i in range(1, n + 1):
                tx = slice_txs[i - 1]
                for j in range(1, m + 1):
                    inv = slice_invs[j - 1]
                    best = dp[i - 1][j]
                    ch = 1
                    if dp[i][j - 1] > best:
                        best = dp[i][j - 1]
                        ch = 2
                    sc = pair_score(tx, inv)
                    if sc >= 0 and dp[i - 1][j - 1] + sc > best:
                        best = dp[i - 1][j - 1] + sc
                        ch = 3
                    dp[i][j] = best
                    choice[i][j] = ch

            matched_pairs: list[tuple[dict, dict]] = []
            i, j = n, m
            while i > 0 and j > 0:
                if choice[i][j] == 3:
                    matched_pairs.append((slice_txs[i - 1], slice_invs[j - 1]))
                    i -= 1
                    j -= 1
                elif choice[i][j] == 1:
                    i -= 1
                else:
                    j -= 1

            matched_pairs.reverse()
            for tx, inv in matched_pairs:
                if tx["id"] not in unmatched_txs or inv["id"] not in unmatched_invs:
                    continue
                has_named_mismatch = bool(
                    inv.get("buyer_name")
                    and (tx.get("extracted_sender") or tx.get("raw_counterparty"))
                    and not _name_matches(tx.get("extracted_sender") or tx.get("raw_counterparty") or "", inv["buyer_name"])
                )
                conf = "needs_alias" if has_named_mismatch else "medium"
                note = (
                    f"Khác tên: NH '{tx.get('extracted_sender') or tx.get('raw_counterparty')}' vs HĐ '{inv['buyer_name']}' (cần lưu Alias)"
                    if has_named_mismatch
                    else "Khớp theo số tiền & thứ tự thời gian"
                )
                record_match(tx["id"], inv["id"], "sequence_amount", conf, note)

        rem_txs = sorted(unmatched_txs.values(), key=lambda x: (x["tx_datetime"], x["id"]))
        rem_invs = sorted(
            [v for v in unmatched_invs.values() if v["remaining_amount"] == v["total_amount"]],
            key=lambda x: (x["invoice_date"], x["series"], int(x["invoice_no"]) if str(x["invoice_no"]).isdigit() else 0),
        )
        if len(rem_txs) <= 600 and len(rem_invs) <= 600:
            run_dp_slice(rem_txs, rem_invs)
        else:
            # Chunk by transaction date, pairing with remaining invoices on the same date (+/- 1 day)
            tx_dates = sorted({t["tx_date"] for t in rem_txs})
            for d in tx_dates:
                s_txs = [t for t in rem_txs if t["tx_date"] == d and t["id"] in unmatched_txs]
                s_invs = [
                    inv for inv in rem_invs
                    if inv["id"] in unmatched_invs and _date_diff_days(d, inv["invoice_date"]) <= 1
                ]
                run_dp_slice(s_txs, s_invs)

        # Also reconcile purchase (supplier) invoices vs debit_expense bank transactions
        sup_matched = _run_supplier_reconcile_conn(
            conn,
            tolerance=tolerance,
            date_window_days=max(date_window_days, 30),
            stats=stats,
            inv_extra_sql=inv_extra_sql,
            inv_params=inv_params,
            tx_extra_sql=tx_extra_sql,
            tx_params=tx_params,
        )
        stats["supplier_matched_now"] = sup_matched

    return stats


def _run_supplier_reconcile_conn(
    conn,
    tolerance: int = 100,
    date_window_days: int = 30,
    stats: dict[str, int] | None = None,
    inv_extra_sql: str = "",
    inv_params: list[Any] | None = None,
    tx_extra_sql: str = "",
    tx_params: list[Any] | None = None,
) -> int:
    """Match purchase invoices (direction='purchase') with bank debit transactions (tx_category='debit_expense')."""
    if stats is None:
        stats = {}
    inv_rows = conn.execute(
        f"""
        SELECT i.*, (i.total_amount - COALESCE(r.settled, 0)) AS remaining_amount
        FROM invoices i
        LEFT JOIN (
            SELECT invoice_id, SUM(matched_amount + ABS(diff_amount)) AS settled
            FROM reconciliations
            GROUP BY invoice_id
        ) r ON r.invoice_id = i.id
        WHERE i.direction = 'purchase'
          AND i.total_amount > 0
          AND (i.total_amount - COALESCE(r.settled, 0)) > 0
          AND {VALID_INV_I_STATUS_SQL}
          {inv_extra_sql}
        ORDER BY i.invoice_date ASC, i.series ASC, CAST(i.invoice_no AS INTEGER) ASC
        """,
        inv_params or [],
    ).fetchall()
    tx_rows = conn.execute(
        f"""
        SELECT b.*, (b.debit_amount - COALESCE(r.used, 0)) AS remaining_debit
        FROM bank_transactions b
        LEFT JOIN (
            SELECT bank_tx_id, SUM(matched_amount) AS used
            FROM reconciliations
            GROUP BY bank_tx_id
        ) r ON r.bank_tx_id = b.id
        WHERE b.tx_category = 'debit_expense'
          AND b.debit_amount > 0
          AND (b.debit_amount - COALESCE(r.used, 0)) > 0
          {tx_extra_sql}
        ORDER BY b.tx_datetime ASC, b.id ASC
        """,
        tx_params or [],
    ).fetchall()

    if not inv_rows or not tx_rows:
        return 0

    unmatched_invs = {r["id"]: dict(r) for r in inv_rows}
    unmatched_txs = {r["id"]: dict(r) for r in tx_rows}
    matched_count = 0
    # Same-supplier tolerance allows minor bank rounding / fee differences up to 1,000 VND
    sup_tol = max(tolerance, 1000)

    def record_sup_match(
        tx_id: int,
        inv_id: int,
        method: str,
        confidence: str,
        note: str = "",
        alloc_override: int | None = None,
        keep_partial: bool = False,
        tol_override: int | None = None,
    ):
        nonlocal matched_count
        if conn.execute(
            "SELECT 1 FROM rejected_matches WHERE bank_tx_id = ? AND invoice_id = ?",
            (tx_id, inv_id),
        ).fetchone():
            return
        tx = unmatched_txs.get(tx_id)
        inv = unmatched_invs.get(inv_id)
        if not tx or not inv:
            return
        tol_used = sup_tol if tol_override is None else tol_override
        rem_tx = tx["remaining_debit"]
        rem_inv = inv["remaining_amount"]
        if alloc_override is not None:
            matched_amt = min(alloc_override, rem_tx)
            diff = rem_inv - matched_amt if abs(rem_inv - matched_amt) <= tol_used else 0
        else:
            diff_raw = rem_inv - rem_tx
            if abs(diff_raw) <= tol_used:
                matched_amt = min(rem_tx, rem_inv)
                diff = diff_raw
            else:
                matched_amt = min(rem_tx, rem_inv)
                diff = 0

        conn.execute(
            """
            INSERT OR IGNORE INTO reconciliations (
                bank_tx_id, invoice_id, matched_amount, diff_amount, match_method, confidence, note, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (tx_id, inv_id, matched_amt, diff, method, confidence, note, now_iso()),
        )
        if tx.get("customer_id") and not inv.get("customer_id") and not inv.get("manual_lock"):
            conn.execute("UPDATE invoices SET customer_id = ? WHERE id = ?", (tx["customer_id"], inv_id))
            inv["customer_id"] = tx["customer_id"]
        elif inv.get("customer_id") and not tx.get("customer_id") and not tx.get("manual_lock"):
            conn.execute("UPDATE bank_transactions SET customer_id = ? WHERE id = ?", (inv["customer_id"], tx_id))
            tx["customer_id"] = inv["customer_id"]

        tx["remaining_debit"] = max(0, rem_tx - matched_amt)
        inv["remaining_amount"] = max(0, rem_inv - (matched_amt + abs(diff)))
        if not keep_partial or tx["remaining_debit"] <= 0:
            unmatched_txs.pop(tx_id, None)
        if inv["remaining_amount"] <= 0:
            unmatched_invs.pop(inv_id, None)
        stats[method] = stats.get(method, 0) + 1
        stats["total_matched_now"] = stats.get("total_matched_now", 0) + 1
        matched_count += 1

    # Note: Bank statement explicit 'HÓA ĐƠN' column is used for sales invoices only.
    # For supplier purchase invoices, auto-match via details ref, supplier/alias, name, unique amount, and multi-invoice/multi-tx auto-sum.

    # Indexes for full-unmatched supplier invoices
    invs_by_no_full: dict[str, list[dict]] = {}
    invs_by_cid: dict[int, list[dict]] = {}
    invs_by_core: dict[str, list[dict]] = {}
    for inv in unmatched_invs.values():
        if inv["remaining_amount"] != inv["total_amount"]:
            continue
        raw_no = str(inv["invoice_no"] or "").strip()
        if raw_no:
            invs_by_no_full.setdefault(raw_no, []).append(inv)
            stripped = raw_no.lstrip("0")
            if stripped and stripped != raw_no:
                invs_by_no_full.setdefault(stripped, []).append(inv)
        if inv.get("customer_id"):
            invs_by_cid.setdefault(inv["customer_id"], []).append(inv)
        sup_name = inv.get("seller_name") or inv.get("buyer_name") or ""
        if sup_name:
            cb = core_business_name(sup_name)
            if cb:
                invs_by_core.setdefault(cb, []).append(inv)

    # Pass 1: Explicit invoice ref in debit details (e.g. 'thanh toan hoa don so 18', 'hoa don 00006147')
    for tx_id in list(unmatched_txs.keys()):
        tx = unmatched_txs.get(tx_id)
        if not tx:
            continue
        refs = extract_invoice_refs_from_details(tx["details"])
        if not refs:
            continue
        cands_by_id: dict[int, dict] = {}
        for rno in refs:
            for key_no in {rno, rno.lstrip("0")}:
                for inv in invs_by_no_full.get(key_no, []):
                    if inv["id"] in unmatched_invs:
                        cands_by_id[inv["id"]] = inv
        cands = list(cands_by_id.values())
        if len(cands) > 1:
            # Disambiguate by matching amount first
            amt_cands = [
                c for c in cands
                if abs(c["total_amount"] - tx["debit_amount"]) <= sup_tol
            ]
            if len(amt_cands) == 1:
                cands = amt_cands
            else:
                # Or by supplier name match
                sender = tx.get("extracted_sender") or tx.get("raw_counterparty") or tx.get("details") or ""
                name_cands = [
                    c for c in cands
                    if _name_matches(sender, c.get("seller_name") or "")
                ]
                if len(name_cands) == 1:
                    cands = name_cands
        if len(cands) == 1:
            inv = cands[0]
            if abs(inv["total_amount"] - tx["debit_amount"]) <= sup_tol or tx["debit_amount"] <= inv["total_amount"]:
                record_sup_match(tx_id, inv["id"], "exact_invoice_ref", "high", f"Số HĐ NCC {inv['invoice_no']} trong nội dung chi")

    # Pass 2: Known supplier customer_id + amount within sup_tol
    for tx_id in list(unmatched_txs.keys()):
        tx = unmatched_txs.get(tx_id)
        if not tx:
            continue
        cid = tx.get("customer_id")
        if not cid:
            continue
        cands = []
        for inv in invs_by_cid.get(cid, []):
            if inv["id"] not in unmatched_invs:
                continue
            diff = abs(inv["total_amount"] - tx["debit_amount"])
            if diff > sup_tol:
                continue
            ddiff = _date_diff_days(tx["tx_date"], inv["invoice_date"])
            if ddiff <= date_window_days:
                cands.append((diff, ddiff, inv))
        if cands:
            cands.sort(key=lambda x: (x[0], x[1]))
            record_sup_match(tx_id, cands[0][2]["id"], "alias_amount", "high", "Khớp theo NCC/Alias & số tiền")

    # Pass 3: Supplier name match + amount within sup_tol
    for tx_id in list(unmatched_txs.keys()):
        tx = unmatched_txs.get(tx_id)
        if not tx:
            continue
        sender = tx.get("extracted_sender") or tx.get("raw_counterparty") or ""
        s_core = core_business_name(sender)
        details_norm = normalize_text(tx.get("details") or "")
        cands = []
        if s_core:
            for inv in invs_by_core.get(s_core, []):
                if inv["id"] not in unmatched_invs:
                    continue
                diff = abs(inv["total_amount"] - tx["debit_amount"])
                if diff <= sup_tol:
                    ddiff = _date_diff_days(tx["tx_date"], inv["invoice_date"])
                    if ddiff <= date_window_days:
                        cands.append((diff, ddiff, inv))
        if not cands:
            for b_core, blist in invs_by_core.items():
                if len(b_core) < 5:
                    continue
                matched_txt = (s_core and len(s_core) >= 5 and (s_core in b_core or b_core in s_core)) or (b_core in details_norm)
                if not matched_txt:
                    continue
                for inv in blist:
                    if inv["id"] not in unmatched_invs:
                        continue
                    diff = abs(inv["total_amount"] - tx["debit_amount"])
                    if diff <= sup_tol:
                        ddiff = _date_diff_days(tx["tx_date"], inv["invoice_date"])
                        if ddiff <= date_window_days:
                            cands.append((diff, ddiff, inv))
        if cands:
            cands.sort(key=lambda x: (x[0], x[1]))
            record_sup_match(tx_id, cands[0][2]["id"], "name_amount", "high", "Khớp tên NCC & số tiền")

    # Helper for Pass 4, Pass 5, Pass 6: check if a debit tx belongs to the same supplier as a purchase invoice
    def _same_supplier(tx: dict, inv: dict) -> bool:
        if tx.get("customer_id") and inv.get("customer_id"):
            return tx["customer_id"] == inv["customer_id"]
        sender = tx.get("extracted_sender") or tx.get("raw_counterparty") or ""
        sup_name = inv.get("seller_name") or ""
        if sender and sup_name and _name_matches(sender, sup_name):
            return True
        b_core = core_business_name(sup_name)
        if len(b_core) >= 5 and b_core in normalize_text(tx.get("details") or ""):
            return True
        return False

    def _find_subset_sum(items: list[dict], target: int, amt_key: str, max_k: int = 6, tol: int = 1000) -> list[dict] | None:
        if len(items) < 2 or target <= 0:
            return None
        for k in range(2, min(max_k, len(items)) + 1):
            pool = items[:24] if k <= 3 else (items[:18] if k == 4 else (items[:14] if k <= 6 else items[:12]))
            best_combo = None
            best_diff = tol + 1
            for combo in itertools.combinations(pool, k):
                s = sum(x[amt_key] for x in combo)
                diff = abs(s - target)
                if diff <= tol and diff < best_diff:
                    best_diff = diff
                    best_combo = list(combo)
                    if diff == 0:
                        return best_combo
            if best_combo is not None:
                return best_combo
        return None

    # Pass 4: Auto-sum multiple purchase invoices of the same supplier to match 1 bank debit (e.g. 'thanh toan 2/3 hoa don')
    multi_window = max(date_window_days, 60)
    for tx_id in list(unmatched_txs.keys()):
        tx = unmatched_txs.get(tx_id)
        if not tx or tx["remaining_debit"] <= 0:
            continue
        target = tx["remaining_debit"]
        sup_invs = [
            inv for inv in unmatched_invs.values()
            if inv["remaining_amount"] > 0
            and inv["remaining_amount"] < target
            and _same_supplier(tx, inv)
            and _date_diff_days(tx["tx_date"], inv["invoice_date"]) <= multi_window
        ]
        if len(sup_invs) < 2:
            continue
        sup_invs.sort(key=lambda inv: (_date_diff_days(tx["tx_date"], inv["invoice_date"]), inv["invoice_date"], inv["id"]))
        chosen = _find_subset_sum(sup_invs, target, "remaining_amount", max_k=6, tol=sup_tol)
        if not chosen:
            continue
        inv_nos = "+".join(str(x["invoice_no"]) for x in chosen)
        note_txt = f"Tự cộng {len(chosen)} HĐ NCC ({inv_nos}) = {target:,}đ"
        for idx_inv, inv in enumerate(chosen):
            tx_cur = unmatched_txs.get(tx_id)
            if not tx_cur or tx_cur["remaining_debit"] <= 0:
                break
            is_last = idx_inv == len(chosen) - 1
            alloc = tx_cur["remaining_debit"] if is_last else min(tx_cur["remaining_debit"], inv["remaining_amount"])
            record_sup_match(
                tx_id, inv["id"], "supplier_multi_sum", "high", note_txt, alloc_override=alloc, keep_partial=not is_last
            )

    # Pass 5: Auto-sum multiple bank debits (2..8 installments) of the same supplier to match 1 purchase invoice
    for inv_id in list(unmatched_invs.keys()):
        inv = unmatched_invs.get(inv_id)
        if not inv or inv["remaining_amount"] <= 0:
            continue
        target = inv["remaining_amount"]
        sup_txs = [
            tx for tx in unmatched_txs.values()
            if tx["remaining_debit"] > 0
            and tx["remaining_debit"] < target
            and _same_supplier(tx, inv)
            and _date_diff_days(tx["tx_date"], inv["invoice_date"]) <= multi_window
        ]
        if len(sup_txs) < 2:
            continue
        sup_txs.sort(key=lambda tx: (_date_diff_days(tx["tx_date"], inv["invoice_date"]), tx["tx_date"], tx["id"]))
        chosen_txs = _find_subset_sum(sup_txs, target, "remaining_debit", max_k=8, tol=sup_tol)
        if not chosen_txs:
            continue
        note_txt = f"Tự cộng {len(chosen_txs)} lệnh chi NH = HĐ NCC {inv['invoice_no']}"
        for tx_item in chosen_txs:
            if inv_id not in unmatched_invs or tx_item["id"] not in unmatched_txs:
                break
            record_sup_match(
                tx_item["id"], inv_id, "supplier_multi_tx", "high", note_txt, alloc_override=tx_item["remaining_debit"], keep_partial=False
            )

    # Pass 6: Many-to-many batch match for the same supplier (N bank debits = M purchase invoices, e.g. 3 CK = 3 HĐ)
    txs_by_sup: dict[int, list[dict]] = {}
    invs_by_sup: dict[int, list[dict]] = {}
    for tx in unmatched_txs.values():
        if tx["remaining_debit"] > 0 and tx.get("customer_id"):
            txs_by_sup.setdefault(tx["customer_id"], []).append(tx)
    for inv in unmatched_invs.values():
        if inv["remaining_amount"] > 0 and inv.get("customer_id"):
            invs_by_sup.setdefault(inv["customer_id"], []).append(inv)

    for cid, s_txs in txs_by_sup.items():
        s_invs = invs_by_sup.get(cid, [])
        if len(s_txs) < 2 or len(s_invs) < 2:
            continue
        s_txs = sorted(s_txs, key=lambda x: (x["tx_date"], x["id"]))[:10]
        s_invs = sorted(s_invs, key=lambda x: (x["invoice_date"], x["id"]))[:10]
        best_pair = None
        best_key = None
        for k_tx in range(2, min(5, len(s_txs)) + 1):
            for tx_combo in itertools.combinations(s_txs, k_tx):
                sum_tx = sum(t["remaining_debit"] for t in tx_combo)
                for k_inv in range(2, min(5, len(s_invs)) + 1):
                    for inv_combo in itertools.combinations(s_invs, k_inv):
                        sum_inv = sum(i["remaining_amount"] for i in inv_combo)
                        diff = abs(sum_tx - sum_inv)
                        if diff > sup_tol:
                            continue
                        # Verify date proximity between batch spans
                        max_span = max(
                            _date_diff_days(t["tx_date"], i["invoice_date"])
                            for t in tx_combo for i in inv_combo
                        )
                        if max_span > multi_window:
                            continue
                        rank = (diff, k_tx + k_inv, max_span)
                        if best_key is None or rank < best_key:
                            best_key = rank
                            best_pair = (list(tx_combo), list(inv_combo))
        if not best_pair:
            continue
        chosen_txs, chosen_invs = best_pair
        inv_nos = "+".join(str(i["invoice_no"]) for i in chosen_invs)
        note_txt = f"Tự gom {len(chosen_txs)} lệnh chi NH = {len(chosen_invs)} HĐ NCC ({inv_nos})"
        # FIFO allocate chosen_txs across chosen_invs
        ti, ii = 0, 0
        while ti < len(chosen_txs) and ii < len(chosen_invs):
            tx_cur = unmatched_txs.get(chosen_txs[ti]["id"])
            inv_cur = unmatched_invs.get(chosen_invs[ii]["id"])
            if not tx_cur or tx_cur["remaining_debit"] <= 0:
                ti += 1
                continue
            if not inv_cur or inv_cur["remaining_amount"] <= 0:
                ii += 1
                continue
            is_last_pair = (ti == len(chosen_txs) - 1) and (ii == len(chosen_invs) - 1)
            alloc = tx_cur["remaining_debit"] if is_last_pair else min(tx_cur["remaining_debit"], inv_cur["remaining_amount"])
            keep_p = (tx_cur["remaining_debit"] - alloc) > 0 and not is_last_pair
            record_sup_match(
                tx_cur["id"], inv_cur["id"], "supplier_multi_batch", "high", note_txt, alloc_override=alloc, keep_partial=keep_p
            )
            if not keep_p:
                ti += 1
            if inv_cur["id"] not in unmatched_invs:
                ii += 1

    # Pass 7: Unique 1-to-1 amount match (ONLY when supplier is unknown on at least one side — NEVER cross-match two different known suppliers!)
    bucket_step = max(tolerance, 100)
    inv_buckets: dict[int, list[dict]] = {}
    for inv in unmatched_invs.values():
        if inv["remaining_amount"] == inv["total_amount"]:
            inv_buckets.setdefault(inv["total_amount"] // bucket_step, []).append(inv)
    tx_cands_map: dict[int, list[dict]] = {}
    inv_cands_map: dict[int, list[dict]] = {}
    for tx_id, tx in unmatched_txs.items():
        b = tx["debit_amount"] // bucket_step
        for kb in (b - 1, b, b + 1):
            for inv in inv_buckets.get(kb, []):
                if tx.get("customer_id") and inv.get("customer_id") and tx["customer_id"] != inv["customer_id"]:
                    continue
                if abs(inv["total_amount"] - tx["debit_amount"]) <= tolerance and _date_diff_days(tx["tx_date"], inv["invoice_date"]) <= date_window_days:
                    tx_cands_map.setdefault(tx_id, []).append(inv)
                    inv_cands_map.setdefault(inv["id"], []).append(tx)
    for tx_id in list(unmatched_txs.keys()):
        if tx_id not in unmatched_txs:
            continue
        invs_for_tx = tx_cands_map.get(tx_id, [])
        if len(invs_for_tx) != 1:
            continue
        inv = invs_for_tx[0]
        if inv["id"] not in unmatched_invs or len(inv_cands_map.get(inv["id"], [])) != 1:
            continue
        tx = unmatched_txs[tx_id]
        sender = tx.get("extracted_sender") or tx.get("raw_counterparty") or ""
        sup_name = inv.get("seller_name") or ""
        note = (
            f"Khớp duy nhất số tiền NCC: NH '{sender}' vs HĐ '{sup_name}'"
            if sender and sup_name
            else "Khớp duy nhất số tiền chi NCC"
        )
        record_sup_match(
            tx_id,
            inv["id"],
            "unique_amount",
            "needs_alias" if (sender and sup_name and not _name_matches(sender, sup_name)) else "medium",
            note,
            tol_override=tolerance,
        )

    return matched_count


def get_suggestions_for_bank_tx(bank_tx_id: int, tolerance: int = 50000) -> list[dict[str, Any]]:
    """Return top candidate unmatched invoices for a given unmatched bank transaction (sale inflow or purchase debit)."""
    with get_conn() as conn:
        tx = conn.execute("SELECT * FROM bank_transactions WHERE id = ?", (bank_tx_id,)).fetchone()
        if not tx:
            return []
        is_purchase = bool((tx["debit_amount"] or 0) > 0 and (tx["credit_amount"] or 0) == 0)
        target_dir = "purchase" if is_purchase else "sale"
        tx_amount = tx["debit_amount"] if is_purchase else tx["credit_amount"]

        invs = conn.execute(
            f"""
            SELECT i.*, COALESCE(r.settled, 0) AS settled
            FROM invoices i
            LEFT JOIN (
                SELECT invoice_id, SUM(matched_amount + ABS(diff_amount)) AS settled
                FROM reconciliations
                GROUP BY invoice_id
            ) r ON r.invoice_id = i.id
            WHERE COALESCE(i.direction, 'sale') = ?
              AND i.total_amount > 0
              AND COALESCE(r.settled, 0) = 0
              AND {VALID_INV_I_STATUS_SQL}
            ORDER BY i.invoice_date DESC, CAST(i.invoice_no AS INTEGER) DESC
            """,
            (target_dir,),
        ).fetchall()

        refs = extract_invoice_refs_from_details(tx["details"])
        ref_set = {r for r in refs} | {r.lstrip("0") for r in refs if r.lstrip("0")}
        sender = tx["extracted_sender"] or tx["raw_counterparty"] or ""
        scored: list[tuple[float, dict[str, Any]]] = []
        for inv in invs:
            rem = inv["total_amount"] - inv["settled"]
            diff = abs(rem - tx_amount)
            score = 0.0
            reasons = []
            inv_no_str = str(inv["invoice_no"] or "").strip()
            if inv_no_str in ref_set or inv_no_str.lstrip("0") in ref_set:
                score += 1000
                reasons.append("Trùng số HĐ trong nội dung CK")
            if tx["customer_id"] and inv["customer_id"] == tx["customer_id"]:
                score += 500
                reasons.append("Cùng Khách hàng/NCC/Alias")
            party_name = (inv["seller_name"] if is_purchase else inv["buyer_name"]) or ""
            if party_name and sender and _name_matches(sender, party_name):
                score += 400
                reasons.append("Tên tương đồng")
            if diff <= 100:
                score += 300 - diff
                reasons.append(f"Lệch {diff}đ")
            elif diff <= tolerance:
                score += 150 - (diff / max(tolerance, 1)) * 100
                reasons.append(f"Lệch {diff:,}đ")
            elif rem >= tx_amount:
                score += 20
                reasons.append("Thanh toán một phần")

            ddiff = _date_diff_days(tx["tx_date"], inv["invoice_date"])
            score -= ddiff * 5
            if score > 0:
                d = dict(inv)
                d["remaining_amount"] = rem
                d["diff_vs_tx"] = rem - tx_amount
                d["reason"] = ", ".join(reasons) if reasons else f"Cách {ddiff} ngày"
                scored.append((score, d))

        scored.sort(key=lambda x: x[0], reverse=True)
        return [x[1] for x in scored[:12]]


def manual_match(
    bank_tx_id: int,
    invoice_ids: list[int],
    save_alias: bool = False,
    alias_note: str = "",
    customer_id: int | None = None,
) -> dict[str, Any]:
    """Manually match 1 bank transaction to 1 or multiple invoices, optionally saving an alias."""
    with get_conn() as conn:
        tx = conn.execute("SELECT * FROM bank_transactions WHERE id = ?", (bank_tx_id,)).fetchone()
        if not tx:
            raise ValueError("Không tìm thấy giao dịch ngân hàng.")
        if not invoice_ids:
            raise ValueError("Chưa chọn hóa đơn nào.")

        invs = conn.execute(
            f"SELECT * FROM invoices WHERE id IN ({','.join('?' for _ in invoice_ids)})",
            invoice_ids,
        ).fetchall()
        if not invs:
            raise ValueError("Không tìm thấy hóa đơn.")

        # Determine or create customer_id if save_alias is requested
        is_purchase = bool((tx["debit_amount"] or 0) > 0 and (tx["credit_amount"] or 0) == 0) or any(
            (inv["direction"] or "sale") == "purchase" for inv in invs
        )
        party_role = "supplier" if is_purchase else "customer"
        target_cid = customer_id
        if not target_cid:
            for inv in invs:
                if inv["customer_id"]:
                    target_cid = inv["customer_id"]
                    break
        if not target_cid and save_alias:
            if is_purchase:
                cname = next((inv["seller_name"] for inv in invs if inv["seller_name"]), "") or tx["extracted_sender"] or tx["raw_counterparty"] or f"NCC-{tx['tx_no']}"
                ctax = next((inv["seller_tax_code"] for inv in invs if inv["seller_tax_code"]), "")
            else:
                cname = next((inv["buyer_name"] for inv in invs if inv["buyer_name"]), "") or tx["extracted_sender"] or tx["raw_counterparty"] or f"KH-{tx['tx_no']}"
                ctax = next((inv["buyer_tax_code"] for inv in invs if inv["buyer_tax_code"]), "")
            target_cid = find_or_create_customer(conn, canonical_name=cname, tax_code=ctax, party_role=party_role)

        # If this bank tx was previously marked 'ignored'/'debit_ignored'/'internal_transfer',
        # manually matching it to an invoice means it MUST be active in the ledger!
        if (tx["tx_category"] or "") in ("ignored", "debit_ignored", "internal_transfer"):
            new_cat = "debit_expense" if is_purchase else "sale_inflow"
            conn.execute("UPDATE bank_transactions SET tx_category = ? WHERE id = ?", (new_cat, bank_tx_id))

        if target_cid:
            conn.execute("UPDATE bank_transactions SET customer_id = ?, manual_lock = 1 WHERE id = ?", (target_cid, bank_tx_id))
            for inv in invs:
                if not inv["customer_id"]:
                    conn.execute("UPDATE invoices SET customer_id = ?, manual_lock = 1 WHERE id = ?", (target_cid, inv["id"]))
        for inv in invs:
            conn.execute(
                "DELETE FROM rejected_matches WHERE bank_tx_id = ? AND invoice_id = ?",
                (bank_tx_id, inv["id"]),
            )

        if save_alias and target_cid:
            sender_alias = tx["extracted_sender"] or tx["raw_counterparty"] or ""
            add_or_update_alias(
                conn,
                customer_id=target_cid,
                alias_name=sender_alias,
                bank_account=tx["counterparty_account"] or "",
                bank_name=tx["counterparty_bank"] or "",
                note=alias_note or "Quy đổi từ đối chiếu thủ công",
            )

        tx_total = tx["debit_amount"] if is_purchase else tx["credit_amount"]
        tx_used = conn.execute(
            "SELECT COALESCE(SUM(matched_amount), 0) AS u FROM reconciliations WHERE bank_tx_id = ?",
            (bank_tx_id,),
        ).fetchone()["u"]
        remaining_tx = max(0, tx_total - tx_used) or tx_total
        created = 0
        for idx, inv in enumerate(invs):
            existing = conn.execute(
                "SELECT id FROM reconciliations WHERE bank_tx_id = ? AND invoice_id = ?",
                (bank_tx_id, inv["id"]),
            ).fetchone()
            if existing:
                continue
            inv_settled = conn.execute(
                "SELECT COALESCE(SUM(matched_amount + ABS(diff_amount)), 0) AS s FROM reconciliations WHERE invoice_id = ?",
                (inv["id"],),
            ).fetchone()["s"]
            inv_rem = max(0, inv["total_amount"] - inv_settled)
            if idx == len(invs) - 1:
                alloc = remaining_tx
                # Only treat tiny difference (<= 1,000 VND) as rounding diff; keep partial payments as diff=0 so a 2nd tx can match the rest!
                diff = (inv_rem - alloc) if (inv_rem > 0 and abs(inv_rem - alloc) <= 1000) else 0
            else:
                alloc = min(remaining_tx, inv_rem) if inv_rem > 0 else remaining_tx
                diff = (inv_rem - alloc) if (inv_rem > 0 and abs(inv_rem - alloc) <= 1000) else 0
                remaining_tx = max(0, remaining_tx - alloc)

            conn.execute(
                """
                INSERT INTO reconciliations (
                    bank_tx_id, invoice_id, matched_amount, diff_amount, match_method, confidence, note, created_at
                ) VALUES (?, ?, ?, ?, 'manual', 'manual', ?, ?)
                """,
                (bank_tx_id, inv["id"], alloc, diff, alias_note or "Ghép thủ công", now_iso()),
            )
            created += 1

        return {"matched": created, "customer_id": target_cid}


def assign_alias_from_reconciliation(
    reconciliation_id: int,
    canonical_name: str = "",
    customer_id: int | None = None,
    note: str = "",
) -> dict[str, Any]:
    """Create/link a customer and save alias + note from an existing reconciliation pair."""
    with get_conn() as conn:
        rec = conn.execute(
            """
            SELECT r.*, b.extracted_sender, b.raw_counterparty, b.counterparty_account, b.counterparty_bank,
                   b.customer_id AS tx_cid,
                   COALESCE(i.direction, 'sale') AS inv_direction,
                   i.buyer_name, i.buyer_tax_code, i.buyer_address,
                   i.seller_name, i.seller_tax_code, i.seller_address,
                   i.customer_id AS inv_cid
            FROM reconciliations r
            JOIN bank_transactions b ON b.id = r.bank_tx_id
            JOIN invoices i ON i.id = r.invoice_id
            WHERE r.id = ?
            """,
            (reconciliation_id,),
        ).fetchone()
        if not rec:
            raise ValueError("Không tìm thấy cặp đối chiếu.")

        is_purchase = rec["inv_direction"] == "purchase"
        cid = customer_id or rec["inv_cid"] or rec["tx_cid"]
        if not cid:
            inv_party_name = rec["seller_name"] if is_purchase else rec["buyer_name"]
            inv_tax = rec["seller_tax_code"] if is_purchase else rec["buyer_tax_code"]
            inv_addr = rec["seller_address"] if is_purchase else rec["buyer_address"]
            cname = canonical_name.strip() or inv_party_name or rec["extracted_sender"] or rec["raw_counterparty"]
            cid = find_or_create_customer(
                conn,
                canonical_name=cname,
                tax_code=inv_tax or "",
                address=inv_addr or "",
                party_role="supplier" if is_purchase else "customer",
            )

        sender = rec["extracted_sender"] or rec["raw_counterparty"] or ""
        add_or_update_alias(
            conn,
            customer_id=cid,
            alias_name=sender,
            bank_account=rec["counterparty_account"] or "",
            bank_name=rec["counterparty_bank"] or "",
            note=note or f"Quy đổi '{sender}' về cùng {'nhà cung cấp' if is_purchase else 'khách hàng'}",
        )
        conn.execute("UPDATE bank_transactions SET customer_id = ? WHERE id = ?", (cid, rec["bank_tx_id"]))
        conn.execute("UPDATE invoices SET customer_id = ? WHERE id = ?", (cid, rec["invoice_id"]))
        conn.execute(
            "UPDATE reconciliations SET confidence = 'high', note = ? WHERE id = ?",
            (note or "Đã lưu quy đổi tên (Alias)", reconciliation_id),
        )
        return {"customer_id": cid}
