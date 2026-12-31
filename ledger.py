from typing import Any
from db import get_conn, classify_party_kind, VALID_INVOICE_STATUS_SQL, VALID_INV_I_STATUS_SQL, is_excluded_invoice_status


def _refund_sql(prefix: str = "b.") -> str:
    # Match whole-word refund phrases ONLY in bank transfer details (not internal accountant note),
    # so words like "khoản tiền" never falsely match "hoàn tiền".
    det = (
        f"(' ' || REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(LOWER(COALESCE({prefix}details, '')), '-', ' '), '.', ' '), ',', ' '), '/', ' '), ':', ' ') || ' ')"
    )
    kws = (
        "hoàn trả", "hoan tra",
        "hoàn tiền", "hoan tien",
        "trả lại", "tra lai",
        "chuyển lại", "chuyen lai",
        "chuyển dư", "chuyen du",
        "chuyển thừa", "chuyen thua",
        "chuyển nhầm", "chuyen nham",
        "ck nhầm", "ck nham",
        "ck dư", "ck du",
        "ck thừa", "ck thua",
        "hoàn lại", "hoan lai",
        "refund",
    )
    return "(" + " OR ".join(f"{det} LIKE '% {k} %'" for k in kws) + ")"


def _date_filter_sql(col: str, year: str, date_from: str, date_to: str) -> tuple[str, list[str]]:
    parts: list[str] = []
    params: list[str] = []
    y = str(year or "").strip()
    df = str(date_from or "").strip()
    dt = str(date_to or "").strip()
    if y and y.isdigit():
        parts.append(f"AND substr({col}, 1, 4) = ?")
        params.append(y)
    if df:
        parts.append(f"AND {col} >= ?")
        params.append(df)
    if dt:
        parts.append(f"AND {col} <= ?")
        params.append(dt)
    return " ".join(parts), params


def _compute_opening_balance(
    conn,
    cid: int,
    dir_val: str,
    tx_cat: str,
    amt_col: str,
    cutoff_date: str,
    status_sql_i: str,
    status_sql_b: str,
    include_opp_bank: bool = False,
) -> tuple[int, str, str]:
    """
    Return (opening_amount, effective_opening_date, opening_note).
    Supports manual opening_balances per fiscal_year (e.g. 2025) AND automatic carryover into later years (e.g. 2026).
    """
    if not cutoff_date:
        # "Tất cả" mode: pick earliest explicit manual opening balance if any (e.g. 2025)
        ob_row = conn.execute(
            """
            SELECT fiscal_year, amount, note FROM opening_balances
            WHERE customer_id = ? AND direction = ?
            ORDER BY fiscal_year ASC LIMIT 1
            """,
            (cid, dir_val),
        ).fetchone()
        if ob_row and (ob_row["amount"] or 0) != 0:
            yr_s = str(ob_row["fiscal_year"])
            return int(ob_row["amount"]), f"{yr_s}-01-01", (ob_row["note"] or f"Số dư đầu kỳ năm {yr_s}")
        return 0, "", ""

    cutoff_yr = int(cutoff_date[:4]) if len(cutoff_date) >= 4 and cutoff_date[:4].isdigit() else 9999
    ob_row = conn.execute(
        """
        SELECT fiscal_year, amount, note FROM opening_balances
        WHERE customer_id = ? AND direction = ? AND fiscal_year <= ?
        ORDER BY fiscal_year DESC LIMIT 1
        """,
        (cid, dir_val, cutoff_yr),
    ).fetchone()

    base_amt = 0
    anchor_date = ""
    base_note = ""
    if ob_row:
        base_amt = int(ob_row["amount"] or 0)
        anchor_date = f"{ob_row['fiscal_year']}-01-01"
        base_note = (ob_row["note"] or "").strip()
        if anchor_date == cutoff_date:
            return base_amt, cutoff_date, base_note or f"Số dư đầu kỳ năm {ob_row['fiscal_year']}"

    lo_sql_i = "AND invoice_date >= ?" if anchor_date else ""
    lo_sql_b = "AND b.tx_date >= ?" if anchor_date else ""
    lo_sql_m = "AND pay_date >= ?" if anchor_date else ""
    lo_p = [anchor_date] if anchor_date else []

    inv_prev = conn.execute(
        f"""
        SELECT COALESCE(SUM(total_amount), 0)
        FROM invoices
        WHERE customer_id = ?
          AND COALESCE(direction, 'sale') = ?
          AND {VALID_INVOICE_STATUS_SQL}
          {lo_sql_i}
          AND invoice_date < ?
          {status_sql_i}
        """,
        [cid, dir_val, *lo_p, cutoff_date],
    ).fetchone()[0]
    bank_prev = conn.execute(
        f"""
        SELECT COALESCE(SUM(distinct_b.amt), 0)
        FROM (
            SELECT DISTINCT b.id, b.{amt_col} AS amt
            FROM bank_transactions b
            LEFT JOIN reconciliations r ON r.bank_tx_id = b.id
            LEFT JOIN invoices i ON i.id = r.invoice_id AND COALESCE(i.direction, 'sale') = ?
            WHERE b.tx_category = ?
              AND b.{amt_col} > 0
              AND (b.customer_id = ? OR i.customer_id = ?)
              {lo_sql_b}
              AND b.tx_date < ?
              {status_sql_b}
        ) distinct_b
        """,
        [dir_val, tx_cat, cid, cid, *lo_p, cutoff_date],
    ).fetchone()[0]
    opp_prev = 0
    if include_opp_bank:
        opp_cat = "sale_inflow" if dir_val == "purchase" else "debit_expense"
        opp_col = "credit_amount" if dir_val == "purchase" else "debit_amount"
        opp_dir = "sale" if dir_val == "purchase" else "purchase"
        opp_prev = conn.execute(
            f"""
            SELECT COALESCE(SUM(b.{opp_col}), 0)
            FROM bank_transactions b
            WHERE b.tx_category = ?
              AND b.{opp_col} > 0
              AND b.customer_id = ?
              {lo_sql_b}
              AND b.tx_date < ?
              AND NOT EXISTS (
                  SELECT 1 FROM reconciliations r
                  JOIN invoices i ON i.id = r.invoice_id
                  WHERE r.bank_tx_id = b.id AND COALESCE(i.direction, 'sale') = ?
              )
              {status_sql_b}
            """,
            [opp_cat, cid, *lo_p, cutoff_date, opp_dir],
        ).fetchone()[0]
    diff_prev = conn.execute(
        f"""
        SELECT COALESCE(SUM(r.diff_amount), 0)
        FROM reconciliations r
        JOIN invoices i ON i.id = r.invoice_id
        WHERE i.customer_id = ?
          AND COALESCE(i.direction, 'sale') = ?
          AND ABS(r.diff_amount) <= 1000
          {"AND i.invoice_date >= ?" if anchor_date else ""}
          AND i.invoice_date < ?
          {status_sql_i.replace('ledger_status', 'i.ledger_status')}
        """,
        [cid, dir_val, *lo_p, cutoff_date],
    ).fetchone()[0]
    man_prev = conn.execute(
        f"""
        SELECT COALESCE(SUM(amount), 0)
        FROM manual_payments
        WHERE customer_id = ?
          AND COALESCE(direction, 'sale') = ?
          {lo_sql_m}
          AND pay_date < ?
        """,
        [cid, dir_val, *lo_p, cutoff_date],
    ).fetchone()[0]
    total_open = int(base_amt + inv_prev + opp_prev - bank_prev - man_prev - diff_prev)
    cutoff_vn = f"{cutoff_date[8:10]}/{cutoff_date[5:7]}/{cutoff_date[0:4]}" if len(cutoff_date) >= 10 else cutoff_date
    return total_open, cutoff_date, base_note or f"Kết chuyển số dư từ trước {cutoff_vn}"


def get_customer_ledger_summary(
    only_with_invoices: bool = True,
    direction: str = "sale",
    year: str = "",
    include_opening: bool = False,
    include_draft: bool = False,
    date_from: str = "",
    date_to: str = "",
) -> list[dict[str, Any]]:
    """
    Compute Accounts Receivable (direction='sale') or Accounts Payable (direction='purchase') summary.
    By default only includes POSTED ('posted') invoices & bank transactions so unverified drafts stay isolated.
    Supports fiscal year, date_from/date_to range filtering, and optional opening balance carryover.
    """
    dir_val = "purchase" if direction == "purchase" else "sale"
    tx_cat = "debit_expense" if dir_val == "purchase" else "sale_inflow"
    amt_col = "debit_amount" if dir_val == "purchase" else "credit_amount"
    y = str(year or "").strip()
    df = str(date_from or "").strip()
    dt = str(date_to or "").strip()
    opening_cutoff = df if df else (f"{y}-01-01" if (y and y.isdigit()) else "")

    status_sql_i = "" if include_draft else "AND COALESCE(ledger_status, 'posted') = 'posted'"
    status_sql_i_pref = "" if include_draft else "AND COALESCE(i.ledger_status, 'posted') = 'posted'"
    status_sql_b = "" if include_draft else "AND COALESCE(b.ledger_status, 'posted') = 'posted'"

    y_sql_inv, yp_inv = _date_filter_sql("invoice_date", y, df, dt)
    y_sql_inv_i, yp_inv_i = _date_filter_sql("i.invoice_date", y, df, dt)
    y_sql_bank, yp_bank = _date_filter_sql("b.tx_date", y, df, dt)
    y_sql_man, yp_man = _date_filter_sql("pay_date", y, df, dt)

    with get_conn() as conn:
        customers = conn.execute(
            "SELECT * FROM customers ORDER BY canonical_name ASC"
        ).fetchall()

        opp_dir = "sale" if dir_val == "purchase" else "purchase"
        opp_cat = "sale_inflow" if dir_val == "purchase" else "debit_expense"
        opp_col = "credit_amount" if dir_val == "purchase" else "debit_amount"

        # 1) Opposite-direction invoice customer_ids in the SAME period (bulk)
        opp_inv_cids = {
            r[0]
            for r in conn.execute(
                f"""
                SELECT DISTINCT customer_id FROM invoices
                WHERE customer_id IS NOT NULL
                  AND COALESCE(direction, 'sale') = ?
                  AND {VALID_INVOICE_STATUS_SQL}
                  {status_sql_i}
                  {y_sql_inv}
                """,
                [opp_dir, *yp_inv],
            ).fetchall()
        }

        # 2) Invoices aggregated by customer_id (bulk, also catches invoices matched to a bank tx of this customer when i.customer_id is empty/different)
        inv_by_cid = {
            r["cid"]: (r["cnt"], r["total"])
            for r in conn.execute(
                f"""
                SELECT cid, COUNT(DISTINCT iid) AS cnt, COALESCE(SUM(tot), 0) AS total
                FROM (
                    SELECT i.id AS iid, i.customer_id AS cid, i.total_amount AS tot
                    FROM invoices i
                    WHERE i.customer_id IS NOT NULL
                      AND COALESCE(i.direction, 'sale') = ?
                      AND {VALID_INV_I_STATUS_SQL}
                      {status_sql_i_pref}
                      {y_sql_inv_i}
                    UNION
                    SELECT i.id AS iid, b.customer_id AS cid, i.total_amount AS tot
                    FROM invoices i
                    JOIN reconciliations rec ON rec.invoice_id = i.id
                    JOIN bank_transactions b ON b.id = rec.bank_tx_id
                    WHERE i.customer_id IS NULL
                      AND b.customer_id IS NOT NULL
                      AND COALESCE(i.direction, 'sale') = ?
                      AND {VALID_INV_I_STATUS_SQL}
                      {status_sql_i_pref}
                      {y_sql_inv_i}
                ) u
                GROUP BY cid
                """,
                [dir_val, *yp_inv_i, dir_val, *yp_inv_i],
            ).fetchall()
        }

        # 3) Bank transactions aggregated by customer_id (bulk, preserving b.customer_id OR i.customer_id)
        opp_target_lbl = "customer" if dir_val == "purchase" else "supplier"
        bank_by_cid = {
            r["cid"]: (r["cnt"], r["total"])
            for r in conn.execute(
                f"""
                SELECT cid, COUNT(DISTINCT bid) AS cnt, COALESCE(SUM(amt), 0) AS total
                FROM (
                    SELECT b.id AS bid, b.customer_id AS cid, b.{amt_col} AS amt
                    FROM bank_transactions b
                    WHERE b.tx_category = ?
                      AND b.{amt_col} > 0
                      AND b.customer_id IS NOT NULL
                      AND COALESCE(b.ledger_target, '') != ?
                      {status_sql_b}
                      {y_sql_bank}
                    UNION
                    SELECT b.id AS bid, i.customer_id AS cid, b.{amt_col} AS amt
                    FROM bank_transactions b
                    JOIN reconciliations r ON r.bank_tx_id = b.id
                    JOIN invoices i ON i.id = r.invoice_id AND COALESCE(i.direction, 'sale') = ?
                    WHERE b.tx_category = ?
                      AND b.{amt_col} > 0
                      AND i.customer_id IS NOT NULL
                      AND COALESCE(b.ledger_target, '') != ?
                      {status_sql_b}
                      {y_sql_bank}
                ) u
                GROUP BY cid
                """,
                [tx_cat, opp_target_lbl, *yp_bank, dir_val, tx_cat, opp_target_lbl, *yp_bank],
            ).fetchall()
        }

        # 4) Opposite-direction unmatched bank refunds aggregated by customer_id (bulk)
        # Always include refund-worded OR explicitly routed ('supplier'/'customer') unmatched inflows/outflows.
        my_target_lbl = "supplier" if dir_val == "purchase" else "customer"
        opp_bank_by_cid = {
            r["customer_id"]: (r["cnt"], r["total"])
            for r in conn.execute(
                f"""
                SELECT b.customer_id, COUNT(*) AS cnt, COALESCE(SUM(b.{opp_col}), 0) AS total
                FROM bank_transactions b
                WHERE b.tx_category = ?
                  AND b.{opp_col} > 0
                  AND b.customer_id IS NOT NULL
                  AND COALESCE(b.ledger_target, '') != ?
                  AND NOT EXISTS (
                      SELECT 1 FROM reconciliations r
                      JOIN invoices i ON i.id = r.invoice_id
                      WHERE r.bank_tx_id = b.id AND COALESCE(i.direction, 'sale') = ?
                  )
                  {status_sql_b}
                  {y_sql_bank}
                GROUP BY b.customer_id
                """,
                [opp_cat, opp_target_lbl, opp_dir, *yp_bank],
            ).fetchall()
        }
        refund_only_opp_by_cid: dict[int, tuple[int, int]] = {}
        if dir_val == "purchase":
            refund_only_opp_by_cid = {
                r["customer_id"]: (r["cnt"], r["total"])
                for r in conn.execute(
                    f"""
                    SELECT b.customer_id, COUNT(*) AS cnt, COALESCE(SUM(b.credit_amount), 0) AS total
                    FROM bank_transactions b
                    WHERE b.tx_category = 'sale_inflow'
                      AND b.credit_amount > 0
                      AND b.customer_id IS NOT NULL
                      AND (COALESCE(b.ledger_target, '') = 'supplier' OR (COALESCE(b.ledger_target, '') != 'customer' AND {_refund_sql('b.')}))
                      AND NOT EXISTS (
                          SELECT 1 FROM reconciliations r
                          JOIN invoices i ON i.id = r.invoice_id
                          WHERE r.bank_tx_id = b.id AND COALESCE(i.direction, 'sale') = 'sale'
                      )
                      {status_sql_b}
                      {y_sql_bank}
                    GROUP BY b.customer_id
                    """,
                    [*yp_bank],
                ).fetchall()
            }
        else:
            refund_only_opp_by_cid = {
                r["customer_id"]: (r["cnt"], r["total"])
                for r in conn.execute(
                    f"""
                    SELECT b.customer_id, COUNT(*) AS cnt, COALESCE(SUM(b.debit_amount), 0) AS total
                    FROM bank_transactions b
                    WHERE b.tx_category = 'debit_expense'
                      AND b.debit_amount > 0
                      AND b.customer_id IS NOT NULL
                      AND COALESCE(b.ledger_target, '') = 'customer'
                      AND NOT EXISTS (
                          SELECT 1 FROM reconciliations r
                          JOIN invoices i ON i.id = r.invoice_id
                          WHERE r.bank_tx_id = b.id AND COALESCE(i.direction, 'sale') = 'purchase'
                      )
                      {status_sql_b}
                      {y_sql_bank}
                    GROUP BY b.customer_id
                    """,
                    [*yp_bank],
                ).fetchall()
            }

        # 5) VAT rounding diffs aggregated by customer_id (bulk)
        diff_by_cid = {
            r["customer_id"]: r["diff_sum"]
            for r in conn.execute(
                f"""
                SELECT i.customer_id, COALESCE(SUM(r.diff_amount), 0) AS diff_sum
                FROM reconciliations r
                JOIN invoices i ON i.id = r.invoice_id
                WHERE i.customer_id IS NOT NULL
                  AND COALESCE(i.direction, 'sale') = ?
                  AND ABS(r.diff_amount) <= 1000
                  {status_sql_i_pref}
                  {y_sql_inv_i}
                GROUP BY i.customer_id
                """,
                [dir_val, *yp_inv_i],
            ).fetchall()
        }

        # 6) Manual cash/offset payments aggregated by customer_id (bulk)
        man_by_cid = {
            r["customer_id"]: (r["cnt"], r["total"])
            for r in conn.execute(
                f"""
                SELECT customer_id, COUNT(*) AS cnt, COALESCE(SUM(amount), 0) AS total
                FROM manual_payments
                WHERE COALESCE(direction, 'sale') = ?
                  {y_sql_man}
                GROUP BY customer_id
                """,
                [dir_val, *yp_man],
            ).fetchall()
        }

        # 7) Aliases grouped by customer_id (bulk)
        aliases_by_cid: dict[int, list[dict[str, Any]]] = {}
        for a in conn.execute("SELECT customer_id, alias_name, bank_account, note FROM customer_aliases").fetchall():
            aliases_by_cid.setdefault(a["customer_id"], []).append(
                {"alias_name": a["alias_name"], "bank_account": a["bank_account"], "note": a["note"]}
            )

        # 8) Candidate cids that may have an opening balance (avoid N queries when no opening balance exists)
        ob_manual_cids = {
            r[0]
            for r in conn.execute(
                "SELECT DISTINCT customer_id FROM opening_balances WHERE direction = ?",
                (dir_val,),
            ).fetchall()
        }
        pre_cutoff_cids: set[int] = set()
        if include_opening and opening_cutoff:
            for r in conn.execute(
                f"SELECT DISTINCT customer_id FROM invoices WHERE customer_id IS NOT NULL AND COALESCE(direction, 'sale') = ? AND invoice_date < ? {status_sql_i}",
                (dir_val, opening_cutoff),
            ).fetchall():
                pre_cutoff_cids.add(r[0])
            for r in conn.execute(
                f"SELECT DISTINCT customer_id FROM bank_transactions WHERE customer_id IS NOT NULL AND tx_date < ? {status_sql_b.replace('b.', '')}",
                (opening_cutoff,),
            ).fetchall():
                pre_cutoff_cids.add(r[0])
            for r in conn.execute(
                "SELECT DISTINCT customer_id FROM manual_payments WHERE COALESCE(direction, 'sale') = ? AND pay_date < ?",
                (dir_val, opening_cutoff),
            ).fetchall():
                pre_cutoff_cids.add(r[0])

        results: list[dict[str, Any]] = []
        for c in customers:
            cid = c["id"]
            prole = c["party_role"] or "customer"
            include_opp = (cid not in opp_inv_cids)

            inv_cnt, total_inv = inv_by_cid.get(cid, (0, 0))
            bank_cnt, total_bank = bank_by_cid.get(cid, (0, 0))
            opp_bank_cnt, opp_bank_total = opp_bank_by_cid.get(cid, (0, 0)) if include_opp else refund_only_opp_by_cid.get(cid, (0, 0))
            rounding_diff = diff_by_cid.get(cid, 0)
            man_cnt, total_man = man_by_cid.get(cid, (0, 0))

            if (include_opening and opening_cutoff and (cid in pre_cutoff_cids or cid in ob_manual_cids)) or (not opening_cutoff and cid in ob_manual_cids):
                opening_bal, _, _ = _compute_opening_balance(
                    conn, cid, dir_val, tx_cat, amt_col, opening_cutoff, status_sql_i, status_sql_b,
                    include_opp_bank=include_opp,
                )
            else:
                opening_bal = 0

            has_activity = inv_cnt > 0 or bank_cnt > 0 or opp_bank_cnt > 0 or man_cnt > 0 or opening_bal != 0
            if only_with_invoices:
                if not has_activity:
                    continue
                if inv_cnt == 0 and bank_cnt == 0 and man_cnt == 0 and opening_bal == 0:
                    continue
                if dir_val == "sale" and inv_cnt == 0 and bank_cnt == 0 and prole == "supplier":
                    continue
                if dir_val == "purchase" and inv_cnt == 0 and bank_cnt == 0 and prole == "customer":
                    continue
            else:
                if dir_val == "purchase" and not has_activity and prole not in ("supplier", "both"):
                    continue
                if dir_val == "sale" and not has_activity and prole == "supplier":
                    continue

            raw_balance = opening_bal + total_inv + opp_bank_total - total_bank - total_man
            # Do NOT subtract rounding_diff from final debt balance: Summary must match Detail running balance exactly
            # (Tổng HĐ - Đã thu/chi thực tế). Keep rounding_diff strictly as an informational column.
            effective_balance = raw_balance

            results.append(
                {
                    "customer_id": cid,
                    "direction": dir_val,
                    "year": y,
                    "party_role": prole,
                    "party_kind": classify_party_kind(c["canonical_name"], c["tax_code"], direction=dir_val),
                    "canonical_name": c["canonical_name"],
                    "tax_code": c["tax_code"],
                    "zalo_name": (c["zalo_name"] if "zalo_name" in c.keys() else "") or "",
                    "address": c["address"],
                    "note": c["note"],
                    "invoice_count": inv_cnt,
                    "bank_tx_count": bank_cnt + opp_bank_cnt,
                    "opening_balance": opening_bal,
                    "total_invoiced": total_inv,
                    "total_bank_received": total_bank,
                    "total_bank_refund": opp_bank_total,
                    "total_manual_paid": total_man,
                    "rounding_diff": rounding_diff,
                    "raw_balance": raw_balance,
                    "balance": effective_balance,
                    "aliases": aliases_by_cid.get(cid, []),
                }
            )

        # Sort: debtors/unpaid first (balance > 0), then overpaid (balance < 0), then settled
        results.sort(key=lambda x: (-1 if x["balance"] > 0 else (1 if x["balance"] == 0 else 0), -abs(x["balance"])))
        return results


def get_customer_ledger_detail(
    customer_id: int,
    direction: str = "sale",
    year: str = "",
    include_opening: bool = False,
    include_draft: bool = False,
    date_from: str = "",
    date_to: str = "",
) -> dict[str, Any]:
    dir_val = "purchase" if direction == "purchase" else "sale"
    tx_cat = "debit_expense" if dir_val == "purchase" else "sale_inflow"
    amt_col = "debit_amount" if dir_val == "purchase" else "credit_amount"
    y = str(year or "").strip()
    df = str(date_from or "").strip()
    dt = str(date_to or "").strip()
    opening_cutoff = df if df else (f"{y}-01-01" if (y and y.isdigit()) else "")

    status_sql_i = "" if include_draft else "AND COALESCE(ledger_status, 'posted') = 'posted'"
    status_sql_i_pref = "" if include_draft else "AND COALESCE(i.ledger_status, 'posted') = 'posted'"
    status_sql_b = "" if include_draft else "AND COALESCE(b.ledger_status, 'posted') = 'posted'"

    y_sql_inv_i, yp_inv_i = _date_filter_sql("i.invoice_date", y, df, dt)
    y_sql_bank, yp_bank = _date_filter_sql("b.tx_date", y, df, dt)
    y_sql_man, yp_man = _date_filter_sql("pay_date", y, df, dt)

    with get_conn() as conn:
        cust = conn.execute("SELECT * FROM customers WHERE id = ?", (customer_id,)).fetchone()
        if not cust:
            raise ValueError("Không tìm thấy khách hàng / nhà cung cấp.")

        aliases = conn.execute(
            "SELECT * FROM customer_aliases WHERE customer_id = ? ORDER BY id DESC",
            (customer_id,),
        ).fetchall()

        invoices = conn.execute(
            f"""
            SELECT i.*, COALESCE(r.settled, 0) AS settled_amount,
                   GROUP_CONCAT(b.tx_no, ', ') AS matched_tx_nos,
                   GROUP_CONCAT(b.tx_date, ', ') AS matched_tx_dates,
                   GROUP_CONCAT(COALESCE(NULLIF(b.extracted_sender, ''), b.raw_counterparty), ' | ') AS matched_bank_senders
            FROM invoices i
            LEFT JOIN (
                SELECT invoice_id, SUM(matched_amount + ABS(diff_amount)) AS settled
                FROM reconciliations
                GROUP BY invoice_id
            ) r ON r.invoice_id = i.id
            LEFT JOIN reconciliations rec ON rec.invoice_id = i.id
            LEFT JOIN bank_transactions b ON b.id = rec.bank_tx_id
            WHERE (i.customer_id = ? OR (i.customer_id IS NULL AND b.customer_id = ?))
              AND COALESCE(i.direction, 'sale') = ?
              {status_sql_i_pref}
              {y_sql_inv_i}
            GROUP BY i.id
            ORDER BY i.invoice_date ASC, CAST(i.invoice_no AS INTEGER) ASC
            """,
            [customer_id, customer_id, dir_val, *yp_inv_i],
        ).fetchall()

        opp_target_lbl = "customer" if dir_val == "purchase" else "supplier"
        bank_txs = conn.execute(
            f"""
            SELECT DISTINCT b.*,
                   GROUP_CONCAT(
                       i.series || '-' || i.invoice_no ||
                       CASE WHEN COALESCE(i.ledger_status, 'posted') = 'draft' THEN ' [Đang Nháp]' ELSE '' END,
                       ', '
                   ) AS matched_invoices,
                   ca.note AS alias_note
            FROM bank_transactions b
            LEFT JOIN reconciliations r ON r.bank_tx_id = b.id
            LEFT JOIN invoices i ON i.id = r.invoice_id AND COALESCE(i.direction, 'sale') = ?
            LEFT JOIN customer_aliases ca ON ca.customer_id = ?
                AND (
                    (ca.bank_account != '' AND ca.bank_account = b.counterparty_account)
                    OR (ca.alias_name != '' AND UPPER(ca.alias_name) = UPPER(b.extracted_sender))
                )
            WHERE b.tx_category = ?
              AND b.{amt_col} > 0
              AND (b.customer_id = ? OR i.customer_id = ?)
              AND COALESCE(b.ledger_target, '') != ?
              {status_sql_b}
              {y_sql_bank}
            GROUP BY b.id
            ORDER BY b.tx_datetime ASC
            """,
            [dir_val, customer_id, tx_cat, customer_id, customer_id, opp_target_lbl, *yp_bank],
        ).fetchall()

        opp_dir = "sale" if dir_val == "purchase" else "purchase"
        opp_cat = "sale_inflow" if dir_val == "purchase" else "debit_expense"
        opp_col = "credit_amount" if dir_val == "purchase" else "debit_amount"
        opp_inv_cnt = conn.execute(
            f"""
            SELECT COUNT(*) FROM invoices
            WHERE customer_id = ?
              AND COALESCE(direction, 'sale') = ?
              AND {VALID_INVOICE_STATUS_SQL}
              {status_sql_i}
              {y_sql_inv_i.replace('i.', '')}
            """,
            [customer_id, opp_dir, *yp_inv_i],
        ).fetchone()[0]
        include_opp = (opp_inv_cnt == 0)

        opp_bank_txs = []
        if include_opp:
            opp_bank_txs = conn.execute(
                f"""
                SELECT b.*
                FROM bank_transactions b
                WHERE b.tx_category = ?
                  AND b.{opp_col} > 0
                  AND b.customer_id = ?
                  AND COALESCE(b.ledger_target, '') != ?
                  AND NOT EXISTS (
                      SELECT 1 FROM reconciliations r
                      JOIN invoices i ON i.id = r.invoice_id
                      WHERE r.bank_tx_id = b.id AND COALESCE(i.direction, 'sale') = ?
                  )
                  {status_sql_b}
                  {y_sql_bank}
                ORDER BY b.tx_datetime ASC
                """,
                [opp_cat, customer_id, opp_target_lbl, opp_dir, *yp_bank],
            ).fetchall()
        elif dir_val == "purchase":
            opp_bank_txs = conn.execute(
                f"""
                SELECT b.*
                FROM bank_transactions b
                WHERE b.tx_category = 'sale_inflow'
                  AND b.credit_amount > 0
                  AND b.customer_id = ?
                  AND (COALESCE(b.ledger_target, '') = 'supplier' OR (COALESCE(b.ledger_target, '') != 'customer' AND {_refund_sql('b.')}))
                  AND NOT EXISTS (
                      SELECT 1 FROM reconciliations r
                      JOIN invoices i ON i.id = r.invoice_id
                      WHERE r.bank_tx_id = b.id AND COALESCE(i.direction, 'sale') = 'sale'
                  )
                  {status_sql_b}
                  {y_sql_bank}
                ORDER BY b.tx_datetime ASC
                """,
                [customer_id, *yp_bank],
            ).fetchall()
        else:
            opp_bank_txs = conn.execute(
                f"""
                SELECT b.*
                FROM bank_transactions b
                WHERE b.tx_category = 'debit_expense'
                  AND b.debit_amount > 0
                  AND b.customer_id = ?
                  AND COALESCE(b.ledger_target, '') = 'customer'
                  AND NOT EXISTS (
                      SELECT 1 FROM reconciliations r
                      JOIN invoices i ON i.id = r.invoice_id
                      WHERE r.bank_tx_id = b.id AND COALESCE(i.direction, 'sale') = 'purchase'
                  )
                  {status_sql_b}
                  {y_sql_bank}
                ORDER BY b.tx_datetime ASC
                """,
                [customer_id, *yp_bank],
            ).fetchall()

        manual_pays = conn.execute(
            f"""
            SELECT * FROM manual_payments
            WHERE customer_id = ?
              AND COALESCE(direction, 'sale') = ?
              {y_sql_man}
            ORDER BY pay_date ASC, id ASC
            """,
            [customer_id, dir_val, *yp_man],
        ).fetchall()

        if include_opening or not opening_cutoff:
            opening_bal, eff_open_date, eff_open_note = _compute_opening_balance(
                conn, customer_id, dir_val, tx_cat, amt_col, opening_cutoff, status_sql_i, status_sql_b,
                include_opp_bank=include_opp,
            )
        else:
            opening_bal, eff_open_date, eff_open_note = 0, "", ""

        # Fetch invoice_items for all invoices of this party
        inv_ids = [inv["id"] for inv in invoices]
        items_by_inv: dict[int, list[dict[str, Any]]] = {}
        if inv_ids:
            ph = ",".join("?" for _ in inv_ids)
            item_rows = conn.execute(
                f"SELECT * FROM invoice_items WHERE invoice_id IN ({ph}) ORDER BY invoice_id ASC, line_no ASC, id ASC",
                inv_ids,
            ).fetchall()
            for it in item_rows:
                items_by_inv.setdefault(it["invoice_id"], []).append(dict(it))

        # Build unified chronological ledger events with running balance
        events: list[dict[str, Any]] = []
        if opening_bal != 0 and eff_open_date:
            cutoff_vn = f"{eff_open_date[8:10]}/{eff_open_date[5:7]}/{eff_open_date[0:4]}" if len(eff_open_date) >= 10 else eff_open_date
            events.append(
                {
                    "sort_dt": f"{eff_open_date} 00:00:00",
                    "date": eff_open_date,
                    "kind": "opening",
                    "direction": dir_val,
                    "ref": f"ĐK-{cutoff_vn}",
                    "description": f"Số dư đầu kỳ ngày {cutoff_vn}",
                    "party_kind": "Đầu kỳ",
                    "party_name": cust["canonical_name"],
                    "party_tax": cust["tax_code"] or "",
                    "bank_sender": "",
                    "debit": opening_bal if opening_bal > 0 else 0,
                    "credit": abs(opening_bal) if opening_bal < 0 else 0,
                    "note": eff_open_note or f"Chuyển số dư từ trước {cutoff_vn}",
                }
            )
        for inv in invoices:
            if is_excluded_invoice_status(inv["status"]):
                continue
            party_name = (inv["seller_name"] if dir_val == "purchase" else inv["buyer_name"]) or ""
            party_tax = (inv["seller_tax_code"] if dir_val == "purchase" else inv["buyer_tax_code"]) or ""
            party_kind = classify_party_kind(party_name, party_tax, direction=dir_val)
            inv_status = (inv["status"] or "").strip()
            st_low = inv_status.lower()
            if inv["matched_tx_nos"]:
                usage_lbl = "Đã khớp" if inv["settled_amount"] >= inv["total_amount"] - 1000 else "Khớp 1 phần"
                inv_note = f"{usage_lbl} NH: {inv['matched_tx_nos']}"
            elif "điều chỉnh" in st_low and "bị điều chỉnh" not in st_low:
                inv_note = f"Hóa đơn điều chỉnh ({'giảm trừ' if (inv['total_amount'] or 0) < 0 else ('thông tin 0đ' if (inv['total_amount'] or 0) == 0 else 'tăng thêm')})"
            else:
                inv_note = "Chưa chi tiền" if dir_val == "purchase" else "Chưa thu tiền"

            events.append(
                {
                    "sort_dt": f"{inv['invoice_date']} 00:00:00",
                    "date": inv["invoice_date"],
                    "kind": "invoice",
                    "direction": dir_val,
                    "invoice_id": inv["id"],
                    "invoice_status": inv_status,
                    "ref": f"{inv['series']}-{inv['invoice_no']}",
                    "description": (
                        f"HĐ đầu vào {inv['series']}-{inv['invoice_no']}"
                        if dir_val == "purchase"
                        else f"Xuất HĐ {inv['series']}-{inv['invoice_no']}"
                    ) + (f" — {party_name}" if party_name else " — (Khách lẻ trống tên)"),
                    "party_kind": party_kind,
                    "party_name": party_name or "(Khách lẻ trống tên)",
                    "party_tax": party_tax,
                    "amount_before_tax": inv["amount_before_tax"] or 0,
                    "tax_amount": inv["tax_amount"] or 0,
                    "discount_amount": inv["discount_amount"] or 0,
                    "settled_amount": inv["settled_amount"] or 0,
                    "matched_tx_ref": inv["matched_tx_nos"] or "",
                    "matched_bank_sender": inv["matched_bank_senders"] or "",
                    "bank_sender": inv["matched_bank_senders"] or "",
                    "items": items_by_inv.get(inv["id"], []),
                    "debit": inv["total_amount"],  # Phải thu / Phải trả tăng
                    "credit": 0,
                    "note": inv_note,
                    "user_note": (inv["note"] or "").strip() if "note" in inv.keys() else "",
                }
            )

        for tx in bank_txs:
            sender = tx["extracted_sender"] or tx["raw_counterparty"] or "(Không rõ tên)"
            tx_amt = tx[amt_col] or 0
            events.append(
                {
                    "sort_dt": tx["tx_datetime"],
                    "date": tx["tx_date"],
                    "kind": "bank",
                    "bank_tx_id": tx["id"],
                    "direction": dir_val,
                    "ref": tx["tx_no"],
                    "description": (
                        f"Chi NH ({tx['counterparty_bank']}) - TK {tx['counterparty_account']}"
                        if dir_val == "purchase"
                        else f"CK NH ({tx['counterparty_bank']}) - TK {tx['counterparty_account']}"
                    ),
                    "party_kind": "Ngân hàng",
                    "party_name": sender,
                    "party_tax": "",
                    "bank_sender": sender,
                    "debit": 0,
                    "credit": tx_amt,  # Đã thu / Đã chi trả
                    "matched_invoices": tx["matched_invoices"] or "",
                    "note": tx["alias_note"] or (tx["matched_invoices"] and f"Khớp HĐ: {tx['matched_invoices']}") or (tx["details"] or "")[:100],
                    "user_note": (tx["note"] or "").strip(),
                }
            )

        for tx in opp_bank_txs:
            sender = tx["extracted_sender"] or tx["raw_counterparty"] or "(Không rõ tên)"
            tx_amt = tx[opp_col] or 0
            events.append(
                {
                    "sort_dt": tx["tx_datetime"],
                    "date": tx["tx_date"],
                    "kind": "bank_refund",
                    "bank_tx_id": tx["id"],
                    "direction": dir_val,
                    "ref": tx["tx_no"],
                    "description": (
                        f"Thu tiền NH hoàn từ NCC ({tx['counterparty_bank']}) - TK {tx['counterparty_account']}"
                        if dir_val == "purchase"
                        else f"Chi tiền NH hoàn cho KH ({tx['counterparty_bank']}) - TK {tx['counterparty_account']}"
                    ),
                    "party_kind": "Hoàn tiền NH",
                    "party_name": sender,
                    "party_tax": "",
                    "bank_sender": sender,
                    "debit": tx_amt,  # Phát sinh ngược chiều (NCC hoàn tiền dư / Chi hoàn tiền KH)
                    "credit": 0,
                    "note": tx["note"] or (tx["details"] or "")[:120],
                    "user_note": (tx["note"] or "").strip(),
                }
            )

        for mp in manual_pays:
            ptype = (mp["payment_type"] or "Tiền mặt").strip()
            ptype_low = ptype[0].lower() + ptype[1:] if ptype else "tiền mặt"
            events.append(
                {
                    "sort_dt": f"{mp['pay_date']} 23:59:59",
                    "date": mp["pay_date"],
                    "kind": "manual",
                    "manual_payment_id": mp["id"],
                    "direction": dir_val,
                    "ref": f"{'PC' if dir_val == 'purchase' else 'PT'}-{mp['id']}",
                    "description": (
                        f"Chi {ptype_low}"
                        if dir_val == "purchase"
                        else f"Thu {ptype_low}"
                    ),
                    "party_kind": "Tiền mặt / Bù trừ",
                    "party_name": "",
                    "party_tax": "",
                    "bank_sender": "",
                    "debit": 0,
                    "credit": mp["amount"],
                    "note": mp["note"],
                    "user_note": (mp["note"] or "").strip(),
                }
            )

        events.sort(key=lambda e: e["sort_dt"])
        running = 0
        for ev in events:
            running += ev["debit"] - ev["credit"]
            ev["running_balance"] = running

        summary_list = [
            x for x in get_customer_ledger_summary(
                only_with_invoices=False,
                direction=dir_val,
                year=y,
                include_opening=include_opening,
                include_draft=include_draft,
                date_from=df,
                date_to=dt,
            )
            if x["customer_id"] == customer_id
        ]
        summary = summary_list[0] if summary_list else {}

        return {
            "customer": dict(cust),
            "direction": dir_val,
            "summary": summary,
            "aliases": [dict(a) for a in aliases],
            "invoices": [dict(i) for i in invoices],
            "bank_transactions": [dict(b) for b in bank_txs],
            "manual_payments": [dict(m) for m in manual_pays],
            "events": events,
        }
