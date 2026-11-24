"""ขั้นที่ 5: หาความสัมพันธ์ข้าม 5 ตาราง (จากข้อมูลที่ clean แล้ว) และสร้างรายงาน Excel

อินพุต : output/clean/clean_*.csv และ flags.csv (ได้จาก clean_dataset)
เอาต์พุต: output/relationships/ ไฟล์ findings.csv และ ktc_relationship_report_<วันที่>.xlsx
          และบันทึกเป็น ADK artifact ให้ดาวน์โหลด

กฎที่ตรวจ (ทั้งหมดคำนวณด้วยโค้ด ไม่ใช้ LLM)
  R1 ยอดบิลบัตรเครดิต (billing.statement_balance) ต้องเท่ากับผลรวม transactions POSTED ของเดือนนั้น
     -> ถ้าไม่ตรง พยายามอธิบายสาเหตุ (txn ที่ key ผิด / txn ซ้ำ / txn วันที่ก่อนเปิดบัญชี) ไม่ได้ = UNEXPLAINED
  R2 รายได้ที่ลูกค้าแจ้ง เทียบ median ของรายได้ gross ในเอกสาร (สูง/ต่ำกว่าเกณฑ์ = ต้องตรวจ)
  R3 นายจ้างในเอกสารรายได้ต้องตรงกับ customers
  + integrity ของ FK ทุกเส้น และ coverage (ใครไม่มีบัญชี/เอกสาร/บิล)
  + Customer_360: ฟีเจอร์ต่อลูกค้า 1 แถว
"""
import csv
import datetime as dt
import io
import statistics
from collections import Counter, defaultdict
from itertools import combinations
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

try:
    from . import cleaner
except ImportError:
    import cleaner

try:
    from google.adk.tools.tool_context import ToolContext
except ImportError:  # ให้ทดสอบ logic ได้โดยไม่ต้องติดตั้ง ADK
    class ToolContext:  # type: ignore
        pass

CLEAN_DIR = cleaner.OUT_DIR
REL_DIR = cleaner.OUT_DIR.parent / "relationships"
TOL = 0.05
INCOME_RATIO_HIGH, INCOME_RATIO_LOW = 1.5, 0.5
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _read(name):
    with open(Path(CLEAN_DIR) / name, newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def _f(v):
    try:
        return float(v) if v not in ("", None) else None
    except ValueError:
        return None


def analyze_full():
    need = [f"clean_{n}.csv" for n in ("customers", "accounts", "transactions", "income_statements", "billing")]
    missing = [n for n in need if not (Path(CLEAN_DIR) / n).exists()]
    if missing:
        return {"status": "error", "message": f"ยังไม่มีไฟล์ที่ clean แล้ว: {missing} ให้รัน clean_dataset ก่อน"}
    cust, acc = _read("clean_customers.csv"), _read("clean_accounts.csv")
    txn, inc, bill = _read("clean_transactions.csv"), _read("clean_income_statements.csv"), _read("clean_billing.csv")
    flags = _read("flags.csv") if (Path(CLEAN_DIR) / "flags.csv").exists() else []

    cust_by = {c["customer_id"]: c for c in cust}
    acc_by = {a["account_id"]: a for a in acc}
    findings, r1_rows, r2_rows = [], [], []

    # ---------- R1: ยอดบิล vs ผลรวม txn ----------
    txn_sum, txn_list, orphan_by_p = defaultdict(float), defaultdict(list), defaultdict(list)
    undated = defaultdict(list)  # txn POSTED ที่วันที่ว่าง จึงย้ายเข้าเดือนไหนไม่ได้
    for t in txn:
        if t["status"] != "POSTED":
            continue
        amt = _f(t["amount_thb"])
        if amt is None:
            continue
        if not t["txn_datetime"]:
            if t["account_id"] in acc_by:
                undated[t["account_id"]].append((t["txn_id"], amt))
            continue
        p = t["txn_datetime"][:7]
        if t["account_id"] in acc_by:
            txn_sum[(t["account_id"], p)] += amt
            txn_list[(t["account_id"], p)].append((t["txn_id"], amt))
        else:
            orphan_by_p[p].append((t["txn_id"], amt, t["account_id"]))
    before_open_accts = set()
    txn_acc = {t["txn_id"]: t["account_id"] for t in txn}
    for fl in flags:
        if fl["flag"] == "TXN_BEFORE_ACCOUNT_OPEN" and fl["row_key"] in txn_acc:
            before_open_accts.add(txn_acc[fl["row_key"]])
    orphan_bills = defaultdict(list)
    for b in bill:
        if b["account_id"] not in acc_by:
            orphan_bills[b["statement_month"]].append((b["bill_id"], _f(b["statement_balance"]), b["account_id"]))

    billed = set()
    for b in bill:
        a = acc_by.get(b["account_id"])
        if not a or a["product_type"] != "CREDIT_CARD":
            continue
        p = b["statement_month"]
        billed.add((b["account_id"], p))
        bal = _f(b["statement_balance"])
        s = round(txn_sum.get((b["account_id"], p), 0.0), 2)
        row = {"bill_id": b["bill_id"], "account_id": b["account_id"], "customer_id": a["customer_id"],
               "period": p, "statement_balance": bal, "txn_sum": s,
               "n_txns": len(txn_list.get((b["account_id"], p), [])), "diff": None,
               "result": "NOT_COMPARABLE", "explained_by": ""}
        if bal is not None:
            diff = round(bal - s, 2)
            row["diff"] = diff
            if abs(diff) <= TOL:
                row["result"] = "MATCH"
            else:
                row["result"] = "MISMATCH"
                why = ""
                for oid, oamt, oacc in orphan_by_p.get(p, []):
                    if abs(oamt - diff) <= TOL:
                        why = f"ORPHAN_TXN:{oid} (account_id ที่ใช้ {oacc} ไม่มีใน accounts)"
                        break
                if not why and diff < 0:
                    for tid, tamt in txn_list.get((b["account_id"], p), []):
                        if abs(tamt + diff) <= TOL:
                            why = f"POSSIBLE_DUPLICATE_TXN:{tid}"
                            break
                if not why and bal is not None and bal <= TOL and s < -TOL:
                    why = "CREDIT_BALANCE (ผลรวม txn ติดลบ จากรีฟันด์ บิลตั้งเป็น 0)"
                if not why and diff > 0:
                    ul = undated.get(b["account_id"], [])
                    for n in (1, 2, 3):
                        hit = next((c for c in combinations(ul, n)
                                    if abs(sum(x[1] for x in c) - diff) <= TOL), None)
                        if hit:
                            why = "UNDATED_TXN:" + "+".join(x[0] for x in hit) + " (txn_datetime ว่าง ย้ายเข้าเดือนไม่ได้)"
                            break
                if not why and b["account_id"] in before_open_accts:
                    why = "TXN_DATE_BEFORE_OPEN (วันที่ txn ผิด ทำให้ย้ายเดือน)"
                row["explained_by"] = why or "UNEXPLAINED"
                findings.append({"type": "BALANCE_MISMATCH_VS_TXN", "key": b["bill_id"],
                                 "customer_id": a["customer_id"], "account_id": b["account_id"], "period": p,
                                 "expected": s, "actual": bal, "diff": diff, "explained_by": row["explained_by"],
                                 "detail": f"ยอดบิล {bal:,.2f} vs ผลรวม txn {s:,.2f}"})
        r1_rows.append(row)
    for (accid, p), s in txn_sum.items():
        if s > TOL and (accid, p) not in billed and acc_by[accid]["product_type"] == "CREDIT_CARD":
            why = ""
            for bid, bbal, bacc in orphan_bills.get(p, []):
                if bbal is not None and abs(bbal - s) <= TOL:
                    why = f"ORPHAN_BILL:{bid} (account_id ที่ใช้ {bacc} ไม่มีใน accounts)"
                    break
            open_p = (acc_by[accid].get("open_date") or "")[:7]
            if not why and open_p and p < open_p:
                why = "TXN_DATE_BEFORE_OPEN (txn ลงวันที่ก่อนเปิดบัญชี จึงไม่มีบิลของเดือนนี้)"
            findings.append({"type": "TXN_WITHOUT_BILL", "key": f"{accid}|{p}",
                             "customer_id": acc_by[accid]["customer_id"], "account_id": accid, "period": p,
                             "expected": round(s, 2), "actual": None, "diff": None,
                             "explained_by": why or "UNEXPLAINED", "detail": "มี txn แต่ไม่พบบิลของเดือนนั้น"})

    # ---------- R2 + R3: รายได้ที่แจ้ง / นายจ้าง ----------
    gross_by, emp_by = defaultdict(list), defaultdict(Counter)
    for r in inc:
        g = _f(r["gross_income"])
        if r["customer_id"] in cust_by:
            if g is not None:
                gross_by[r["customer_id"]].append(g)
            if r["employer_name"]:
                emp_by[r["customer_id"]][r["employer_name"]] += 1
    for c in cust:
        cid = c["customer_id"]
        decl, gl = _f(c["declared_monthly_income"]), gross_by.get(cid, [])
        row = {"customer_id": cid, "declared_income": decl,
               "median_gross": round(statistics.median(gl), 2) if gl else None,
               "n_statements": len(gl), "ratio": None, "result": "NOT_COMPARABLE"}
        if decl is not None and gl:
            row["ratio"] = round(decl / row["median_gross"], 2)
            if row["ratio"] > INCOME_RATIO_HIGH or row["ratio"] < INCOME_RATIO_LOW:
                row["result"] = "MISMATCH"
                findings.append({"type": "INCOME_MISMATCH_VS_STATEMENT", "key": cid, "customer_id": cid,
                                 "account_id": "", "period": "", "expected": row["median_gross"], "actual": decl,
                                 "diff": None, "explained_by": "",
                                 "detail": f"รายได้ที่แจ้ง {decl:,.0f} เป็น {row['ratio']} เท่าของ median ในเอกสาร"})
            else:
                row["result"] = "OK"
        r2_rows.append(row)
        if emp_by.get(cid):
            top = emp_by[cid].most_common(1)[0][0]
            if c["employer_name"] and top != c["employer_name"]:
                findings.append({"type": "EMPLOYER_MISMATCH", "key": cid, "customer_id": cid, "account_id": "",
                                 "period": "", "expected": c["employer_name"], "actual": top, "diff": None,
                                 "explained_by": "", "detail": "นายจ้างในเอกสารรายได้ไม่ตรงกับ customers"})

    # ---------- integrity / coverage ----------
    def fk_row(name, child, col, parent_ids):
        orph = [r[col] for r in child if r[col] not in parent_ids]
        return {"relationship": name, "child_rows": len(child), "orphan_rows": len(orph),
                "orphan_pct": round(100 * len(orph) / len(child), 2) if child else 0,
                "distinct_orphan_keys": len(set(orph))}
    cust_ids, acc_ids = set(cust_by), set(acc_by)
    integrity = [fk_row("accounts.customer_id -> customers", acc, "customer_id", cust_ids),
                 fk_row("income_statements.customer_id -> customers", inc, "customer_id", cust_ids),
                 fk_row("transactions.account_id -> accounts", txn, "account_id", acc_ids),
                 fk_row("billing.account_id -> accounts", bill, "account_id", acc_ids)]
    cust_with_acc = {a["customer_id"] for a in acc}
    cards = {a["account_id"] for a in acc if a["product_type"] == "CREDIT_CARD"}
    coverage = [
        {"item": "ลูกค้าที่ไม่มีบัญชีเลย", "count": len(cust_ids - cust_with_acc)},
        {"item": "ลูกค้าที่ไม่มีเอกสารรายได้เลย", "count": len(cust_ids - set(gross_by))},
        {"item": "บัตรเครดิตที่ไม่มี transaction เลย", "count": len(cards - {t["account_id"] for t in txn})},
        {"item": "บัญชีที่ไม่มีบิลเลย", "count": len(acc_ids - {b["account_id"] for b in bill})},
    ]

    # ---------- Customer_360 ----------
    c360 = {cid: {"customer_id": cid, "full_name": c["full_name"], "province": c["province"],
                  "occupation": c["occupation"], "n_accounts": 0, "n_cards": 0, "n_loans": 0,
                  "total_card_limit": 0.0, "total_loan_amount": 0.0, "n_txns_posted": 0, "total_spend_thb": 0.0,
                  "months_with_spend": set(), "n_bills": 0, "total_billed": 0.0, "total_paid": 0.0,
                  "n_late": 0, "n_unpaid": 0, "max_utilization": None}
            for cid, c in cust_by.items()}
    for a in acc:
        r = c360.get(a["customer_id"])
        if not r:
            continue
        r["n_accounts"] += 1
        lim = _f(a["credit_limit_or_loan_amount"]) or 0.0
        if a["product_type"] == "CREDIT_CARD":
            r["n_cards"] += 1
            r["total_card_limit"] += lim
        else:
            r["n_loans"] += 1
            r["total_loan_amount"] += lim
    for t in txn:
        a = acc_by.get(t["account_id"])
        amt = _f(t["amount_thb"])
        if a and a["customer_id"] in c360 and t["status"] == "POSTED" and amt is not None:
            r = c360[a["customer_id"]]
            r["n_txns_posted"] += 1
            r["total_spend_thb"] += amt
            r["months_with_spend"].add(t["txn_datetime"][:7])
    for b in bill:
        a = acc_by.get(b["account_id"])
        if not a or a["customer_id"] not in c360:
            continue
        r = c360[a["customer_id"]]
        bal, pa = _f(b["statement_balance"]), _f(b["payment_amount"])
        r["n_bills"] += 1
        r["total_billed"] += bal or 0.0
        r["total_paid"] += pa or 0.0
        r["n_late"] += b["payment_status"] == "LATE_PAID"
        r["n_unpaid"] += b["payment_status"] == "UNPAID"
        lim = _f(a["credit_limit_or_loan_amount"])
        if a["product_type"] == "CREDIT_CARD" and bal is not None and lim:
            u = round(bal / lim, 3)
            r["max_utilization"] = u if r["max_utilization"] is None else max(r["max_utilization"], u)
    r2_by = {x["customer_id"]: x for x in r2_rows}
    cross_n = Counter(f["customer_id"] for f in findings)
    # ข้อค้นพบที่ต้องตรวจจริง: อธิบายไม่ได้ หรือเป็นชนิดที่ไม่มีคำอธิบาย (รายได้/นายจ้าง)
    real_n = Counter(f["customer_id"] for f in findings if f["explained_by"] in ("", "UNEXPLAINED"))
    c360_rows = []
    for cid, r in c360.items():
        m = len(r.pop("months_with_spend"))
        r["avg_monthly_spend"] = round(r["total_spend_thb"] / m, 2) if m else 0.0
        for k in ("total_card_limit", "total_loan_amount", "total_spend_thb", "total_billed", "total_paid"):
            r[k] = round(r[k], 2)
        x = r2_by.get(cid, {})
        r["declared_income"], r["median_gross_income"] = x.get("declared_income"), x.get("median_gross")
        r["income_ratio"], r["n_income_months"] = x.get("ratio"), x.get("n_statements", 0)
        r["n_cross_findings"] = cross_n.get(cid, 0)
        r["n_unexplained"] = real_n.get(cid, 0)
        c360_rows.append(r)

    fsum = Counter((f["dataset"], f["flag"], f["action"]) for f in flags)
    flag_summary = [{"dataset": k[0], "flag": k[1], "action": k[2], "count": v}
                    for k, v in sorted(fsum.items(), key=lambda x: (x[0][0], -x[1]))]

    r1c = Counter(r["result"] for r in r1_rows)
    r1_expl = Counter(f["explained_by"].split(":")[0].split(" ")[0] for f in findings
                      if f["type"] == "BALANCE_MISMATCH_VS_TXN")
    r2c = Counter(r["result"] for r in r2_rows)
    return {"status": "success", "findings": findings, "r1_rows": r1_rows, "r2_rows": r2_rows,
            "integrity": integrity, "coverage": coverage, "c360": c360_rows, "flag_summary": flag_summary,
            "summary": {"finding_counts": dict(Counter(f["type"] for f in findings)),
                        "R1_balance_vs_txn": {**dict(r1c), "mismatch_explained_by": dict(r1_expl)},
                        "R2_income_vs_declared": dict(r2c),
                        "rows": {"customers": len(cust), "accounts": len(acc), "transactions": len(txn),
                                 "income_statements": len(inc), "billing": len(bill)}}}


# ---------------- tools ----------------
def analyze_relationships() -> dict:
    """วิเคราะห์ความสัมพันธ์ข้าม 5 ตารางจากข้อมูลที่ clean แล้ว (ต้องรัน clean_dataset ก่อน)

    ตรวจ R1 ยอดบิลบัตรเครดิต vs ผลรวม transactions, R2 รายได้ที่แจ้ง vs เอกสารรายได้, R3 นายจ้างตรงกันไหม,
    FK integrity และ coverage แล้วบันทึก findings.csv ที่ output/relationships/
    รายงานเฉพาะสิ่งที่ tool คืนมา ห้ามคำนวณหรือตัดสินเอง
    """
    try:
        res = analyze_full()
    except FileNotFoundError as e:
        return {"status": "error", "message": f"ไม่พบไฟล์: {e.filename}"}
    if res["status"] != "success":
        return res
    REL_DIR.mkdir(parents=True, exist_ok=True)
    cols = ["type", "key", "customer_id", "account_id", "period", "expected", "actual", "diff", "explained_by", "detail"]
    with open(REL_DIR / "findings.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(cols)
        w.writerows([[x.get(c) for c in cols] for x in res["findings"]])
    examples = {}
    for t in res["summary"]["finding_counts"]:
        examples[t] = [x for x in res["findings"] if x["type"] == t][:5]
    return {"status": "success", "summary": res["summary"], "integrity": res["integrity"],
            "coverage": res["coverage"], "examples": examples, "findings_file": str(REL_DIR / "findings.csv")}


def _style(ws):
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(vertical="center")
    ws.freeze_panes = "A2"
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions
    for col in ws.columns:
        w = max(len(str(c.value if c.value is not None else "")) for c in col[:300]) + 2
        ws.column_dimensions[col[0].column_letter].width = min(max(w, 10), 60)


def _sheet(wb, title, rows, cols):
    ws = wb.create_sheet(title)
    ws.append(cols)
    for r in rows:
        ws.append([r.get(c) for c in cols])
    _style(ws)


def build_workbook(res):
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    s = res["summary"]
    ws.append(["รายการ", "ค่า"])
    ws.append(["สร้างเมื่อ", dt.datetime.now().strftime("%Y-%m-%d %H:%M")])
    for k, v in s["rows"].items():
        ws.append([f"จำนวนแถว {k} (หลัง clean)", v])
    ws.append([])
    ws.append(["ผลตรวจข้ามตาราง", "จำนวน"])
    for k, v in s["finding_counts"].items():
        ws.append([k, v])
    ws.append([])
    ws.append(["R1 ยอดบิล vs txn", "จำนวน"])
    for k, v in s["R1_balance_vs_txn"].items():
        ws.append([k, v if not isinstance(v, dict) else str(v)])
    ws.append([])
    ws.append(["R2 รายได้แจ้ง vs เอกสาร", "จำนวน"])
    for k, v in s["R2_income_vs_declared"].items():
        ws.append([k, v])
    _style(ws)
    ws.column_dimensions["A"].width = 45
    _sheet(wb, "Findings", res["findings"],
           ["type", "key", "customer_id", "account_id", "period", "expected", "actual", "diff", "explained_by", "detail"])
    _sheet(wb, "Billing_vs_Txn", res["r1_rows"],
           ["bill_id", "account_id", "customer_id", "period", "statement_balance", "txn_sum", "n_txns", "diff",
            "result", "explained_by"])
    _sheet(wb, "Income_vs_Declared", res["r2_rows"],
           ["customer_id", "declared_income", "median_gross", "n_statements", "ratio", "result"])
    _sheet(wb, "Integrity", res["integrity"],
           ["relationship", "child_rows", "orphan_rows", "orphan_pct", "distinct_orphan_keys"])
    _sheet(wb, "Coverage", res["coverage"], ["item", "count"])
    _sheet(wb, "Customer_360", res["c360"],
           ["customer_id", "full_name", "province", "occupation", "n_accounts", "n_cards", "n_loans",
            "total_card_limit", "total_loan_amount", "n_txns_posted", "total_spend_thb", "avg_monthly_spend",
            "n_bills", "total_billed", "total_paid", "n_late", "n_unpaid", "max_utilization", "declared_income",
            "median_gross_income", "income_ratio", "n_income_months", "n_cross_findings", "n_unexplained"])
    _sheet(wb, "Cleaning_Flags", res["flag_summary"], ["dataset", "flag", "action", "count"])
    return wb


async def export_relationship_report(tool_context: ToolContext) -> dict:
    """สร้างรายงานความสัมพันธ์ข้ามตารางเป็น Excel (Summary, Findings, Billing_vs_Txn, Income_vs_Declared,
    Integrity, Coverage, Customer_360, Cleaning_Flags) บันทึกเป็น ADK artifact ให้ดาวน์โหลด และเซฟลงดิสก์ด้วย

    ต้องรัน clean_dataset มาก่อน ถ้า tool คืน error ให้รายงาน error นั้นโดยไม่อ้างว่าสร้างไฟล์แล้ว
    """
    try:
        res = analyze_full()
    except FileNotFoundError as e:
        return {"status": "error", "message": f"ไม่พบไฟล์: {e.filename}"}
    if res["status"] != "success":
        return res
    wb = build_workbook(res)
    REL_DIR.mkdir(parents=True, exist_ok=True)
    name = f"ktc_relationship_report_{dt.date.today().isoformat()}.xlsx"
    path = REL_DIR / name
    wb.save(path)
    out = {"status": "success", "message": "สร้างรายงานความสัมพันธ์แล้ว", "artifact": name,
           "saved_path": str(path), "finding_counts": res["summary"]["finding_counts"]}
    try:
        from google.genai import types
        buf = io.BytesIO()
        wb.save(buf)
        part = types.Part.from_bytes(data=buf.getvalue(), mime_type=XLSX_MIME)
        out["version"] = await tool_context.save_artifact(filename=name, artifact=part)
    except Exception as e:  # ไม่มี artifact service ฯลฯ ไฟล์บนดิสก์ยังใช้ได้
        out["artifact_note"] = f"บันทึกเป็น artifact ไม่สำเร็จ ({str(e)[:120]}) แต่ไฟล์อยู่ที่ saved_path"
    return out
