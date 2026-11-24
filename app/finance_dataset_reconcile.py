"""Deterministic reconciliation for the five cleaned finance CSV datasets.

Mock v2 rules: CREDIT_CARD billing.statement_balance must equal the sum of POSTED
transactions.amount_thb per account and calendar month. Loan accounts have no
transactions, so they are checked for a consistent installment instead.
This module never changes source CSVs.
"""
import csv
import datetime as dt
import io
import re
from collections import Counter, defaultdict
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from itertools import combinations
from pathlib import Path

from google.adk.tools.tool_context import ToolContext
from google.genai import types
from openpyxl import Workbook

CLEAN_DIR = Path(__file__).resolve().parent.parent / "output" / "clean"
CENT = Decimal("0.01")
LOAN_TYPES = {"NANO_LOAN", "PERSONAL_LOAN"}


def _read_csv(name: str) -> list[dict]:
    with (CLEAN_DIR / name).open("r", newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def _key(value) -> str:
    return "" if value is None else str(value).strip().upper()


def _month(value) -> str:
    text = "" if value is None else str(value).strip()
    if re.fullmatch(r"\d{4}-\d{2}", text):
        try:
            dt.date.fromisoformat(text + "-01")
            return text
        except ValueError:
            return ""
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}(?:[ T].*)?", text):
        try:
            return dt.date.fromisoformat(text[:10]).strftime("%Y-%m")
        except ValueError:
            return ""
    return ""


def _money(value):
    text = "" if value is None else str(value).strip()
    if not text:
        return None
    negative = text.startswith("(") and text.endswith(")")
    if negative:
        text = text[1:-1]
    text = re.sub(r"(?i)\b(?:THB|บาท)\b|฿", "", text).replace(",", "").strip()
    try:
        amount = Decimal(text)
        if negative:
            amount = -amount
        return amount.quantize(CENT, rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError):
        return None


def _exception(dataset, row_key, category, detail):
    return {"dataset": dataset, "row_key": row_key,
            "category": category, "detail": detail}


def _reconcile_finance_full() -> dict:
    """Check keys and compare billing with transactions (cards) or installments (loans)."""
    names = {
        "customers": "clean_customers.csv",
        "accounts": "clean_accounts.csv",
        "transactions": "clean_transactions.csv",
        "income_statements": "clean_income_statements.csv",
        "billing": "clean_billing.csv",
    }
    try:
        data = {table: _read_csv(filename) for table, filename in names.items()}
    except FileNotFoundError as exc:
        return {"status": "error",
                "message": f"ไม่พบไฟล์ clean ที่ต้องใช้: {exc.filename}",
                "required_files": list(names.values())}

    customer_ids = {_key(r.get("customer_id")) for r in data["customers"]}
    account_ids = {_key(r.get("account_id")) for r in data["accounts"]}
    exceptions = []

    for table, field, parent_ids, row_id in (
        ("accounts", "customer_id", customer_ids, "account_id"),
        ("transactions", "account_id", account_ids, "txn_id"),
        ("income_statements", "customer_id", customer_ids, "statement_id"),
        ("billing", "account_id", account_ids, "bill_id"),
    ):
        for row in data[table]:
            value = _key(row.get(field))
            if value and value not in parent_ids:
                exceptions.append(_exception(
                    table, row.get(row_id, ""), "ORPHAN_FK",
                    f"{field}={value} ไม่มีในชุดข้อมูล parent"))

    txn_groups = defaultdict(list)
    undated_txns = defaultdict(list)  # POSTED ที่ไม่มีวันที่: account -> [(txn_id, amount)]
    invalid_txn_keys = set()
    for row in data["transactions"]:
        if _key(row.get("status")) != "POSTED":
            continue
        account = _key(row.get("account_id"))
        month = _month(row.get("txn_datetime"))
        amount = _money(row.get("amount_thb"))
        txn_id = row.get("txn_id", "")
        if account not in account_ids:
            continue
        if not month:
            exceptions.append(_exception(
                "transactions", txn_id, "MISSING_OR_INVALID_MONTH",
                f"txn_datetime={row.get('txn_datetime', '')}"))
            if amount is not None:
                undated_txns[account].append((txn_id, amount))
            continue
        group_key = (account, month)
        if amount is None:
            invalid_txn_keys.add(group_key)
            exceptions.append(_exception(
                "transactions", txn_id, "INVALID_AMOUNT_THB",
                f"amount_thb={row.get('amount_thb', '')}"))
            continue
        txn_groups[group_key].append((txn_id, amount))

    bill_groups = defaultdict(list)
    invalid_bill_keys = set()
    for row in data["billing"]:
        account = _key(row.get("account_id"))
        month = _month(row.get("statement_month"))
        bill_id = row.get("bill_id", "")
        if account not in account_ids:
            continue
        if not month:
            exceptions.append(_exception(
                "billing", bill_id, "MISSING_OR_INVALID_MONTH",
                f"statement_month={row.get('statement_month', '')}"))
            continue
        group_key = (account, month)
        balance = _money(row.get("statement_balance"))
        if balance is None:
            invalid_bill_keys.add(group_key)
            exceptions.append(_exception(
                "billing", bill_id, "INVALID_STATEMENT_BALANCE",
                f"statement_balance={row.get('statement_balance', '')}"))
        bill_groups[group_key].append((bill_id, balance))

    # ---- v2: ข้อมูลประเภทบัญชี และค่างวดอ้างอิงของสินเชื่อ ----
    acct_info = {_key(r.get("account_id")): r for r in data["accounts"]}

    def product_of(account):
        return (acct_info.get(account, {}).get("product_type") or "").strip().upper()

    def is_loan(account):
        return product_of(account) in LOAN_TYPES

    def min_installment(account):
        info = acct_info.get(account, {})
        principal = _money(info.get("credit_limit_or_loan_amount"))
        try:
            term = int(float(str(info.get("term_months", "")).strip()))
        except ValueError:
            return None
        if principal is None or term <= 0:
            return None
        return (principal / term).quantize(CENT, rounding=ROUND_HALF_UP)

    loan_balances = defaultdict(list)
    for (account, _m), bills in bill_groups.items():
        if is_loan(account) and len(bills) == 1 and bills[0][1] is not None:
            loan_balances[account].append(bills[0][1])
    loan_ref = {}  # ค่างวดอ้างอิง = ยอดที่เป็นเสียงข้างมาก (ต้องมีอย่างน้อย 3 บิล)
    for account, balances in loan_balances.items():
        value, count = Counter(balances).most_common(1)[0]
        if len(balances) >= 3 and count > len(balances) / 2:
            loan_ref[account] = value

    used_undated = set()  # ธุรกรรมที่ไม่มีวันที่แต่ละรายการอธิบายได้เพียงหนึ่งเดือน

    def find_undated_match(account, difference):
        pool = [(t, a) for t, a in undated_txns.get(account, []) if t not in used_undated][:12]
        for size in (1, 2, 3):
            for combo in combinations(pool, size):
                if sum((a for _, a in combo), Decimal("0.00")).quantize(CENT) == difference:
                    return combo
        return None

    recon_rows = []
    for account, month in sorted(set(txn_groups) | set(bill_groups)):
        key = (account, month)
        bills = bill_groups.get(key, [])
        txns = txn_groups.get(key, [])
        txn_total = sum((amount for _, amount in txns), Decimal("0.00")).quantize(CENT)
        bill_total = bills[0][1] if len(bills) == 1 else None
        difference = None
        status = "REVIEW"
        reason = ""
        rule = "LOAN_INSTALLMENT" if is_loan(account) else "CARD_TXN_SUM"

        if not bills:
            reason = "ไม่พบใบแจ้งหนี้ของบัญชี/เดือนนี้"
            exceptions.append(_exception(
                "reconciliation", f"{account}|{month}", "MISSING_BILLING", reason))
        elif len(bills) > 1:
            reason = f"พบใบแจ้งหนี้ {len(bills)} ใบในบัญชี/เดือนเดียวกัน"
            exceptions.append(_exception(
                "reconciliation", f"{account}|{month}", "MULTIPLE_BILLS", reason))
        elif key in invalid_bill_keys or key in invalid_txn_keys:
            reason = "มีจำนวนเงินที่อ่านไม่ได้ในกลุ่มนี้"
        elif is_loan(account):
            ref = loan_ref.get(account)
            floor = min_installment(account)
            if ref is None:
                reason = "ยอดบิลสินเชื่อของบัญชีนี้มีไม่ถึง 3 เดือนหรือไม่คงที่พอจะหาค่างวดอ้างอิง"
            else:
                difference = (bill_total - ref).quantize(CENT)
                if difference != Decimal("0.00"):
                    status, reason = "FAIL", "ยอดบิลสินเชื่อต่างจากค่างวดที่พบบ่อยที่สุดของบัญชี"
                    exceptions.append(_exception(
                        "reconciliation", f"{account}|{month}", "LOAN_INSTALLMENT_CHANGED",
                        f"billing={bill_total:.2f}; usual_installment={ref:.2f}; diff={difference:.2f}"))
                elif floor is not None and bill_total < floor:
                    status, reason = "FAIL", "ยอดบิลสินเชื่อต่ำกว่าวงเงินหารจำนวนงวด"
                    exceptions.append(_exception(
                        "reconciliation", f"{account}|{month}", "LOAN_BELOW_PRINCIPAL_SHARE",
                        f"billing={bill_total:.2f}; principal_per_term={floor:.2f}"))
                else:
                    status, reason = "PASS", "ยอดบิลสินเชื่อเท่ากับค่างวดปกติของบัญชี"
        else:
            difference = (bill_total - txn_total).quantize(CENT)
            if difference == Decimal("0.00"):
                status, reason = "PASS", "ยอดบิลเท่ากับผลรวมธุรกรรม POSTED"
            else:
                match = find_undated_match(account, difference)
                if match:
                    used_undated.update(t for t, _ in match)
                    ids = ", ".join(t for t, _ in match)
                    status = "REVIEW"
                    reason = (f"ส่วนต่างเท่ากับธุรกรรม POSTED ที่ไม่มีวันที่ ({ids}) "
                              "อาจเป็นธุรกรรมของเดือนนี้ ควรยืนยันวันที่จากต้นทาง")
                    exceptions.append(_exception(
                        "reconciliation", f"{account}|{month}", "POSSIBLE_UNDATED_TXN",
                        f"billing={bill_total:.2f}; posted_txn={txn_total:.2f}; diff={difference:.2f}; undated={ids}"))
                else:
                    status, reason = "FAIL", "ยอดบิลไม่เท่ากับผลรวมธุรกรรม POSTED"
                    exceptions.append(_exception(
                        "reconciliation", f"{account}|{month}", "AMOUNT_DIFF",
                        f"billing={bill_total:.2f}; posted_txn={txn_total:.2f}; diff={difference:.2f}"))

        recon_rows.append({
            "account_id": account,
            "statement_month": month,
            "product_type": product_of(account),
            "rule": rule,
            "bill_ids": ", ".join(bill_id for bill_id, _ in bills),
            "statement_balance": "" if bill_total is None else f"{bill_total:.2f}",
            "posted_transaction_count": len(txns),
            "posted_transactions_thb": f"{txn_total:.2f}",
            "difference": "" if difference is None else f"{difference:.2f}",
            "status": status,
            "note": reason,
        })

    return {
        "status": "success",
        "formula": ("CREDIT_CARD: statement_balance = sum(amount_thb of POSTED transactions) by account_id "
                    "and calendar month. NANO_LOAN/PERSONAL_LOAN: statement_balance must equal the account's "
                    "usual installment (majority value over at least 3 bills) and not be below "
                    "credit_limit_or_loan_amount / term_months. A card difference equal to POSTED transactions "
                    "with missing dates is REVIEW (POSSIBLE_UNDATED_TXN), not FAIL"),
        "mock_version": "v2.1",
        "row_counts": {table: len(rows) for table, rows in data.items()},
        "reconciliation_counts": dict(Counter(r["status"] for r in recon_rows)),
        "exception_counts": dict(Counter(r["category"] for r in exceptions)),
        "reconciliation": recon_rows,
        "exceptions": exceptions,
    }


MAX_ROWS_FOR_LLM = 30
MAX_EXAMPLES_PER_CATEGORY = 5


def reconcile_finance_datasets() -> dict:
    """Check keys and compare billing with transactions (cards) or installments (loans).

    Returns counts plus a capped sample of non-PASS rows and exceptions so the answer stays short.
    The complete detail is in the Excel report from export_finance_reconciliation_report.
    """
    full = _reconcile_finance_full()
    if full.get("status") != "success":
        return full
    not_pass = [r for r in full["reconciliation"] if r["status"] != "PASS"]
    examples = defaultdict(list)
    for e in full["exceptions"]:
        if len(examples[e["category"]]) < MAX_EXAMPLES_PER_CATEGORY:
            examples[e["category"]].append(e)
    truncated = (len(not_pass) > MAX_ROWS_FOR_LLM or
                 any(n > MAX_EXAMPLES_PER_CATEGORY for n in full["exception_counts"].values()))
    return {
        "status": "success",
        "formula": full["formula"],
        "mock_version": full["mock_version"],
        "row_counts": full["row_counts"],
        "reconciliation_counts": full["reconciliation_counts"],
        "exception_counts": full["exception_counts"],
        "non_pass_total": len(not_pass),
        "non_pass_rows": not_pass[:MAX_ROWS_FOR_LLM],
        "exception_examples": dict(examples),
        "truncated": truncated,
        "note": ("ผลลัพธ์นี้ตัดเหลือตัวอย่าง จำนวนจริงดูจากฟิลด์ *_counts และ non_pass_total "
                 "รายละเอียดทั้งหมดอยู่ในรายงาน Excel (export_finance_reconciliation_report)")
                if truncated else "",
    }


async def export_finance_reconciliation_report(tool_context: ToolContext) -> dict:
    """Build an Excel report and save it as a downloadable ADK artifact."""
    result = _reconcile_finance_full()
    if result.get("status") != "success":
        return result

    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    summary.append(["รายการ", "ค่า"])
    summary.append(["สูตร mock", result["formula"]])
    summary.append(["ผลกระทบยอด", str(result["reconciliation_counts"])])
    summary.append(["จำนวนแถว", str(result["row_counts"])])
    summary.append(["ข้อยกเว้น", str(result["exception_counts"])])

    recon = wb.create_sheet("Reconciliation")
    columns = ["account_id", "statement_month", "product_type", "rule", "bill_ids", "statement_balance",
               "posted_transaction_count", "posted_transactions_thb",
               "difference", "status", "note"]
    recon.append(columns)
    for row in result["reconciliation"]:
        recon.append([row.get(col, "") for col in columns])

    issues = wb.create_sheet("Exceptions")
    issue_columns = ["dataset", "row_key", "category", "detail"]
    issues.append(issue_columns)
    for row in result["exceptions"]:
        issues.append([row.get(col, "") for col in issue_columns])

    for sheet in wb.worksheets:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cells in sheet.columns:
            letter = cells[0].column_letter
            width = max((len(str(cell.value or "")) for cell in cells), default=10) + 2
            sheet.column_dimensions[letter].width = min(width, 60)

    buffer = io.BytesIO()
    wb.save(buffer)
    filename = "finance_data_reconciliation.xlsx"
    artifact = types.Part.from_bytes(
        data=buffer.getvalue(),
        mime_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    version = await tool_context.save_artifact(filename=filename, artifact=artifact)
    return {
        "status": "success",
        "message": "สร้างรายงาน Excel แล้ว",
        "artifact": filename,
        "version": version,
        "reconciliation_counts": result["reconciliation_counts"],
        "exception_counts": result["exception_counts"],
    }