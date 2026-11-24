"""กระทบยอดระดับรายการ: Bank_Statement vs Daily_Statement vs Transfer_Slips

- reconcile_statements(filename)  : tool สำหรับ agent (ผลแบบสรุป ไม่รวมรายแถว)
- reconcile_full(filename)        : ผลเต็ม รวมทุกแถว (ใช้สร้างรายงาน Excel)
- build_report_workbook(result)   : สร้าง Workbook 4 ชีต Summary / Row_Match / Exceptions / In_Out

ไม่อ่านชีต Answer_Key
"""
import datetime as dt
from collections import Counter
from itertools import combinations
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

DATA_DIR = Path(__file__).parent / "data"
BANK, LEDGER, SLIPS = "Bank_Statement", "Daily_Statement", "Transfer_Slips"
TOL = 0.005

CATEGORY_TH = {
    "OK": "Bank, Daily (และสลิปถ้าจำเป็น) ตรงกันครบ",
    "AMT_DIFF": "Bank กับ Daily คู่เดียวกัน แต่ยอดไม่ตรง",
    "DATE_DIFF": "ยอดตรง แต่วันที่ Bank กับ Daily ต่างกัน",
    "DUP_LEDGER": "Daily บันทึกซ้ำ ขณะที่ Bank มีรายการเดียว",
    "SPLIT": "Bank แยกหลายรายการ รวมเท่ากับยอดเดียวใน Daily",
    "NO_LEDGER": "มีใน Bank แต่ไม่มีใน Daily",
    "NO_BANK": "มีใน Daily แต่ไม่มีใน Bank",
    "NO_SLIP": "Bank กับ Daily ตรงกัน แต่ไม่มีสลิปโอนออก",
    "SLIP_AMT_DIFF": "ยอดบนสลิปไม่ตรงกับ Bank/Daily",
    "SLIP_NO_BANK": "มีสลิปและ Daily แต่ไม่มีรายการตัดเงินใน Bank",
    "SLIP_UNMATCHED": "สลิปที่จับคู่กับ Bank หรือ Daily ไม่ได้เลย",
}


# ---------- helpers ----------
def _to_number(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        try:
            return float(v.strip().replace(",", ""))
        except ValueError:
            return None
    return None


def _sheet_rows(path, sheet):
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    rows = [r for r in rows if any(c not in (None, "") for c in r)]
    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    return [dict(zip(header, r)) for r in rows[1:]]


def _date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    return None


def _text(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return str(int(v))
    return str(v if v is not None else "").strip()


def _days(a, b):
    return abs((a - b).days) if a and b else 999


def _same(a, b):
    return abs(a - b) < TOL


def _has_party(party, text):
    return party not in ("", "-") and party in text


def _read_reconcile_data(path):
    bank, ledger, slips = [], [], []
    for r in _sheet_rows(path, BANK):
        desc = _text(r.get("รายการ"))
        w, d = _to_number(r.get("ถอน (Withdrawal)")), _to_number(r.get("ฝาก (Deposit)"))
        if "ยอดยกมา" in desc or (not w and not d):
            continue
        ref = _text(r.get("เลขที่อ้างอิง"))
        bank.append({"ref": ref if ref != "-" else "", "date": _date(r.get("วันที่")),
                     "dir": "out" if w else "in", "amount": w if w else d, "desc": desc,
                     "channel": _text(r.get("ช่องทาง"))})
    for r in _sheet_rows(path, LEDGER):
        desc = _text(r.get("รายการ"))
        rc, pay = _to_number(r.get("รับ (Receipt)")), _to_number(r.get("จ่าย (Payment)"))
        if "ยอดยกมา" in desc or (not rc and not pay):
            continue
        ledger.append({"id": _text(r.get("entry_id")), "date": _date(r.get("วันที่บันทึก")),
                       "dir": "out" if pay else "in", "amount": pay if pay else rc,
                       "desc": desc, "party": _text(r.get("คู่ค้า/ผู้เกี่ยวข้อง"))})
    for r in _sheet_rows(path, SLIPS):
        amt = _to_number(r.get("จำนวนเงิน"))
        if amt is None:
            continue
        fee = _to_number(r.get("ค่าธรรมเนียม")) or 0.0
        slips.append({"id": _text(r.get("slip_id")), "date": _date(r.get("วันที่ (ค.ศ.)")),
                      "ref": _text(r.get("เลขที่อ้างอิง")), "amount": amt, "fee": fee,
                      "total": amt + fee, "to": _text(r.get("ผู้รับ"))})
    return bank, ledger, slips


# ---------- core ----------
def _bridge(rows, bank_total, daily_total):
    """แตกผลต่าง Bank - Daily ของทิศทางหนึ่งตามประเภทรายการ ส่วนที่เหลือคือ unexplained (ควรเป็น 0)"""
    bank_only = sum(r["bank_amount"] or 0 for r in rows if r["status"] == "NO_LEDGER")
    daily_only = sum(r["ledger_amount"] or 0 for r in rows
                     if r["status"] in ("NO_BANK", "SLIP_NO_BANK", "DUP_LEDGER"))
    amt_diff = sum((r["bank_amount"] or 0) - (r["ledger_amount"] or 0)
                   for r in rows if r["status"] == "AMT_DIFF")
    diff = bank_total - daily_total
    return {"bank_only": round(bank_only, 2), "daily_only": round(daily_only, 2),
            "amount_diff": round(amt_diff, 2), "diff": round(diff, 2),
            "unexplained": round(diff - (bank_only - daily_only + amt_diff), 2)}


def reconcile_full(filename: str) -> dict:
    """กระทบยอดแบบเต็ม (รวม rows ทุกแถว) สำหรับสร้างรายงาน ไม่ใช่ tool ของ agent"""
    path = (DATA_DIR / filename).resolve()
    if path.parent != DATA_DIR.resolve() or path.suffix.lower() != ".xlsx":
        return {"status": "error", "message": "ใช้ได้เฉพาะไฟล์ .xlsx ในโฟลเดอร์ data"}
    if not path.exists():
        return {"status": "error", "message": f"ไม่พบไฟล์ {filename}"}
    try:
        bank, ledger, slips = _read_reconcile_data(path)
    except KeyError as e:
        return {"status": "error", "message": f"ไม่พบชีตที่ต้องใช้: {e}"}

    ub, ul = list(bank), list(ledger)
    used_slips, findings, dup_originals = set(), [], set()
    rows = []
    covered = {"bank": 0, "daily": 0, "slips": 0}

    def add(cat, b=None, l=None, s=None, note="", slip=None):
        bl = b if isinstance(b, list) else ([b] if b else [])
        sl = s if isinstance(s, list) else ([s] if s else [])
        b0 = bl[0] if bl else None
        b_amt = sum(x["amount"] for x in bl) if bl else None
        s_amt = sum(x["amount"] for x in sl) if sl else None
        s_fee = sum(x["fee"] for x in sl) if sl else None

        # Bank <-> Daily
        if bl and l:
            if not _same(b_amt, l["amount"]):
                bd = "ยอดไม่ตรง"
            elif _days(b0["date"], l["date"]) > 0:
                bd = "ยอดตรง วันที่ต่าง"
            else:
                bd = "ตรง"
        elif bl:
            bd = "ไม่มีใน Daily"
        elif l:
            bd = "ซ้ำ" if cat == "DUP_LEDGER" else "ไม่มีใน Bank"
        else:
            bd = "-"

        # สลิป <-> Bank/Daily
        ref_amt = b_amt if bl else (l or {}).get("amount")
        if sl and ref_amt is None:
            ss = "สลิปไม่มีคู่"
        elif sl:
            ss = "ตรง" if (_same(s_amt, ref_amt) or _same(s_amt + s_fee, ref_amt)) else "ยอดไม่ตรง"
        else:
            ss = slip or "-"

        direction = (b0 or l or {}).get("dir", "out")
        rows.append({
            "status": cat,
            "direction": "เงินเข้า" if direction == "in" else "เงินออก",
            "bank_date": b0["date"] if b0 else None,
            "bank_ref": ", ".join(x["ref"] for x in bl if x["ref"]) or None,
            "bank_desc": " | ".join(x["desc"] for x in bl) or None,
            "bank_amount": b_amt,
            "ledger_id": (l or {}).get("id"),
            "ledger_date": (l or {}).get("date"),
            "ledger_desc": (l or {}).get("desc"),
            "ledger_amount": (l or {}).get("amount"),
            "slip_id": ", ".join(x["id"] for x in sl) or None,
            "slip_date": sl[0]["date"] if sl else None,
            "slip_to": ", ".join(x["to"] for x in sl) or None,
            "slip_amount": s_amt,
            "slip_fee": s_fee,
            "bank_vs_daily": bd,
            "vs_slip": ss,
            "note": note,
        })
        covered["bank"] += len(bl)
        covered["daily"] += 1 if l else 0
        covered["slips"] += len(sl)

        if cat != "OK":
            findings.append({
                "category": cat,
                "bank_ref": ", ".join(x["ref"] for x in b) if isinstance(b, list) else (b or {}).get("ref"),
                "ledger_id": (l or {}).get("id"), "slip_id": ", ".join(x["id"] for x in sl) or None,
                "date": str((b0 or l or (sl[0] if sl else {})).get("date")),
                "bank_amount": b_amt if bl else None,
                "ledger_amount": (l or {}).get("amount"),
                "slip_amount": (s_amt + s_fee) if sl else None, "note": note})

    # 1) จับคู่ยอดตรง: วันเดียวกันก่อน แล้วขยายเป็นต่างกันไม่เกิน 7 วัน
    pairs = []
    for gap in (0, 7):
        for b in sorted(list(ub), key=lambda x: x["date"] or dt.date.min):
            c = [l for l in ul if l["dir"] == b["dir"] and _same(l["amount"], b["amount"])
                 and _days(l["date"], b["date"]) <= gap]
            if c:
                l = min(c, key=lambda x: _days(x["date"], b["date"]))
                pairs.append((b, l)); ub.remove(b); ul.remove(l)

    # ตัวช่วยหาสลิปของรายการ Bank (ใช้ใน SPLIT / AMT_DIFF / ขั้น 5)
    def find_slip(b):
        s = next((s for s in slips if s["ref"] and s["ref"] == b["ref"]), None)
        if s is None:
            s = next((s for s in slips if s["id"] not in used_slips and _days(s["date"], b["date"]) <= 1
                      and _has_party(s["to"], b["desc"])), None)
        return s

    def claim_slips(bank_rows):
        """หาสลิปของ Bank หนึ่งหรือหลายแถว (เฉพาะเงินออก) แล้วจองไว้ไม่ให้ถูกนับเป็นสลิปไร้คู่"""
        got = []
        for x in bank_rows:
            if x["dir"] != "out":
                continue
            s = find_slip(x)
            if s and s not in got:
                got.append(s)
                used_slips.add(s["id"])
        return got

    # 2) รายการใน Daily ที่ซ้ำกับรายการที่จับคู่แล้ว
    for l in list(ul):
        twin = next((m for _, m in pairs if m["dir"] == l["dir"] and m["party"] == l["party"]
                     and _same(m["amount"], l["amount"]) and _days(m["date"], l["date"]) <= 1), None)
        if twin:
            dup_originals.add(twin["id"])
            add("DUP_LEDGER", l=l, note=f"ซ้ำกับ {twin['id']} ขณะที่ Bank มีรายการเดียว")
            ul.remove(l)

    # 3) Bank แยกหลายรายการ แต่ Daily บันทึกยอดรวม
    for l in list(ul):
        near = [b for b in ub if b["dir"] == l["dir"] and _has_party(l["party"], b["desc"])
                and _days(b["date"], l["date"]) <= 3]
        found = next((c for n in (2, 3) for c in combinations(near, n)
                      if _same(sum(x["amount"] for x in c), l["amount"])), None)
        if found:
            add("SPLIT", b=list(found), l=l, s=claim_slips(found),
                note="Bank หลายรายการ รวมเท่ากับยอดเดียวใน Daily")
            for x in found:
                ub.remove(x)
            ul.remove(l)

    # 4) ยอดไม่ตรง แต่คู่ค้าและวันที่ใกล้กัน (ต้องมีผู้สมัครเพียงรายการเดียว)
    for l in list(ul):
        c = [b for b in ub if b["dir"] == l["dir"] and _days(b["date"], l["date"]) <= 3
             and _has_party(l["party"], b["desc"])]
        if len(c) == 1:
            b = c[0]
            add("AMT_DIFF", b=b, l=l, s=claim_slips([b]),
                note=f"ยอดไม่ตรง ส่วนต่าง {abs(l['amount'] - b['amount']):,.2f}")
            ub.remove(b); ul.remove(l)

    # 5) ตรวจสลิปของรายการที่จับคู่ได้ (เฉพาะเงินออก)
    slip_fees = [(s["date"], s["fee"]) for s in slips if s["fee"]]

    def is_fee_line(b):
        if "ธรรมเนียม" in b["desc"]:
            return True
        return any(_same(b["amount"], f) and _days(b["date"], d) <= 1 for d, f in slip_fees)

    def needs_slip(b):
        if b["dir"] != "out":
            return False
        if b["channel"] not in ("", "-"):
            return "โอนออก" in b["channel"] and not is_fee_line(b)
        return not is_fee_line(b)

    ok_count = 0
    for b, l in pairs:
        s = find_slip(b) if b["dir"] == "out" else None
        if s:
            used_slips.add(s["id"])
        skip_slip = "ไม่ต้องใช้สลิป" if (not s and not needs_slip(b)) else None
        if s and not (_same(s["amount"], b["amount"]) or _same(s["total"], b["amount"])):
            add("SLIP_AMT_DIFF", b=b, l=l, s=s, note="ยอดบนสลิปไม่ตรงกับ Bank และ Daily")
        elif not s and needs_slip(b):
            add("NO_SLIP", b=b, l=l, slip="ไม่มีสลิป", note="Bank และ Daily ตรงกัน แต่ไม่มีสลิปแนบ")
        elif _days(b["date"], l["date"]) > 0:
            add("DATE_DIFF", b=b, l=l, s=s, slip=skip_slip,
                note=f"ยอดตรง วันที่ต่างกัน {_days(b['date'], l['date'])} วัน (Bank {b['date']}, Daily {l['date']})")
        else:
            note = "ต้นฉบับของรายการซ้ำใน Daily (ดู DUP_LEDGER)" if l["id"] in dup_originals else ""
            add("OK", b=b, l=l, s=s, slip=skip_slip, note=note)
            ok_count += 1

    # 6) ที่เหลือ: ไม่มีใน Bank หรือไม่มีใน Daily
    bank_refs = {b["ref"] for b in bank if b["ref"]}
    for l in ul:
        s = next((s for s in slips if s["id"] not in used_slips and s["ref"] not in bank_refs
                  and _days(s["date"], l["date"]) <= 3 and l["dir"] == "out"
                  and (_same(s["amount"], l["amount"]) or _same(s["total"], l["amount"]))), None)
        if s:
            used_slips.add(s["id"])
            add("SLIP_NO_BANK", l=l, s=s, note="มีสลิปและ Daily แต่ไม่มีรายการตัดเงินใน Bank")
        else:
            add("NO_BANK", l=l, note="มีใน Daily แต่ไม่มีใน Bank")
    for b in ub:
        got = claim_slips([b])
        add("NO_LEDGER", b=b, s=got,
            note=("มีใน Bank และมีสลิป แต่ไม่มีใน Daily (ยังไม่ได้บันทึกบัญชี)" if got
                  else "มีใน Bank แต่ไม่มีใน Daily (ยังไม่ได้บันทึกบัญชี)"))

    # 7) สลิปที่ไม่ถูกจับคู่กับอะไรเลย (เดิมถูกข้ามเงียบ ๆ)
    for s in slips:
        if s["id"] not in used_slips:
            add("SLIP_UNMATCHED", s=s, note="สลิปไม่มีรายการคู่ใน Bank หรือ Daily")

    counts = Counter(f["category"] for f in findings)
    counts["OK"] = ok_count

    def tot(items, d):
        return round(sum(x["amount"] for x in items if x["dir"] == d), 2)

    dir_th = {"in": "เงินเข้า", "out": "เงินออก"}
    dtot = {
        "in": {"bank": tot(bank, "in"), "daily": tot(ledger, "in")},
        "out": {"bank": tot(bank, "out"), "daily": tot(ledger, "out"),
                "slips_amount": round(sum(s["amount"] for s in slips), 2),
                "slips_fee": round(sum(s["fee"] for s in slips), 2)},
    }
    for k in ("in", "out"):
        dtot[k]["bridge"] = _bridge([r for r in rows if r["direction"] == dir_th[k]],
                                    dtot[k]["bank"], dtot[k]["daily"])

    rows.sort(key=lambda r: (r["bank_date"] or r["ledger_date"] or r["slip_date"] or dt.date.min,
                             r["status"]))
    return {
        "status": "success", "file": filename,
        "totals": {"bank_transactions": len(bank), "ledger_entries": len(ledger), "slips": len(slips)},
        "category_counts": dict(counts),
        "direction_totals": dtot,
        "coverage": {"bank": f"{covered['bank']}/{len(bank)}",
                     "daily": f"{covered['daily']}/{len(ledger)}",
                     "slips": f"{covered['slips']}/{len(slips)}"},
        "exceptions": findings,
        "rows": rows,
    }


def reconcile_statements(filename: str) -> dict:
    """กระทบยอด Bank_Statement กับ Daily_Statement และ Transfer_Slips แล้วจัดประเภทผล

    อ่านเฉพาะ 3 ชีตนี้ (ไม่อ่าน Answer_Key) ประเภทผล: OK, AMT_DIFF, DATE_DIFF,
    NO_LEDGER, NO_BANK, DUP_LEDGER, SLIP_AMT_DIFF, SLIP_NO_BANK, NO_SLIP, SPLIT,
    SLIP_UNMATCHED

    Args:
        filename: ชื่อไฟล์ .xlsx ในโฟลเดอร์ data

    Returns:
        dict: จำนวนแต่ละประเภท, ยอดรวมเงินเข้า/เงินออกของ Bank เทียบ Daily และสลิป,
        coverage (จำนวนแถวที่นับครบ เช่น 36/36) และรายการผิดปกติ
    """
    result = reconcile_full(filename)
    if result.get("status") != "success":
        return result
    return {k: v for k, v in result.items() if k != "rows"}


# ---------- Excel report ----------
_FILL = {
    "OK": "C6EFCE",
}
_HEAD = PatternFill("solid", fgColor="1F4E78")


def _style_header(ws):
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = _HEAD
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _autosize(ws, cap=50):
    for cells in ws.columns:
        w = max(len(str(c.value or "")) for c in cells) + 2
        ws.column_dimensions[cells[0].column_letter].width = min(w, cap)


def build_report_workbook(result: dict) -> Workbook:
    wb = Workbook()

    # --- Summary ---
    ws = wb.active
    ws.title = "Summary"
    t = result["totals"]
    ws.append(["รายการ", "จำนวน", "ความหมาย"])
    ws.append(["ไฟล์ต้นทาง", result["file"]])
    ws.append(["รายการใน Bank", t["bank_transactions"]])
    ws.append(["รายการใน Daily", t["ledger_entries"]])
    ws.append(["สลิปโอนเงิน", t["slips"]])
    ws.append([])
    ws.append(["ประเภท", "จำนวน", "ความหมาย"])
    for cat, n in sorted(result["category_counts"].items()):
        ws.append([cat, n, CATEGORY_TH.get(cat, "")])
    ws.append([])
    ws.append(["ตรวจว่านับครบ", "นับแล้ว/ทั้งหมด", "ต้องเป็น n/n ทุกบรรทัด ถ้าไม่ใช่แปลว่ามีรายการตกหล่น"])
    cov = result["coverage"]
    ws.append(["Bank", cov["bank"]])
    ws.append(["Daily", cov["daily"]])
    ws.append(["สลิป", cov["slips"]])
    _style_header(ws)

    # --- Row_Match ---
    rm = wb.create_sheet("Row_Match")
    heads = [("status", "ผล"), ("direction", "ทิศทาง"),
             ("bank_date", "วันที่ Bank"), ("bank_ref", "เลขอ้างอิง Bank"),
             ("bank_desc", "รายการ Bank"), ("bank_amount", "ยอด Bank"),
             ("ledger_id", "entry_id Daily"), ("ledger_date", "วันที่ Daily"),
             ("ledger_desc", "รายการ Daily"), ("ledger_amount", "ยอด Daily"),
             ("slip_id", "slip_id"), ("slip_date", "วันที่สลิป"), ("slip_to", "ผู้รับ"),
             ("slip_amount", "ยอดสลิป"), ("slip_fee", "ค่าธรรมเนียม"),
             ("bank_vs_daily", "Bank vs Daily"), ("vs_slip", "สลิป"), ("note", "หมายเหตุ")]
    rm.append([h[1] for h in heads])
    for r in result["rows"]:
        rm.append([r[k] for k, _ in heads])
    _style_header(rm)
    idx = {k: i + 1 for i, (k, _) in enumerate(heads)}
    for row in rm.iter_rows(min_row=2):
        ok = row[idx["status"] - 1].value == "OK"
        row[idx["status"] - 1].fill = PatternFill(
            "solid", fgColor=_FILL["OK"] if ok else "FFC7CE")
        for k in ("bank_date", "ledger_date", "slip_date"):
            row[idx[k] - 1].number_format = "yyyy-mm-dd"
        for k in ("bank_amount", "ledger_amount", "slip_amount", "slip_fee"):
            row[idx[k] - 1].number_format = "#,##0.00"
        for k in ("bank_vs_daily", "vs_slip"):
            v = row[idx[k] - 1].value
            if v in ("ยอดไม่ตรง", "ยอดตรง วันที่ต่าง", "ไม่มีใน Bank", "ไม่มีใน Daily",
                     "ไม่มีสลิป", "สลิปไม่มีคู่"):
                row[idx[k] - 1].fill = PatternFill("solid", fgColor="FFEB9C")

    # --- Exceptions ---
    ex = wb.create_sheet("Exceptions")
    cols = ["category", "bank_ref", "ledger_id", "slip_id", "date",
            "bank_amount", "ledger_amount", "slip_amount", "note"]
    ex.append(cols)
    for e in result["exceptions"]:
        ex.append([e.get(c) for c in cols])
    _style_header(ex)

    # --- In_Out ---
    io_ = wb.create_sheet("In_Out")
    d = result["direction_totals"]
    io_.append(["ทิศทาง", "Bank", "Daily", "ผลต่าง (Bank - Daily)"])
    io_.append(["เงินเข้า", d["in"]["bank"], d["in"]["daily"],
                round(d["in"]["bank"] - d["in"]["daily"], 2)])
    io_.append(["เงินออก", d["out"]["bank"], d["out"]["daily"],
                round(d["out"]["bank"] - d["out"]["daily"], 2)])
    io_.append([])
    bi, bo = d["in"]["bridge"], d["out"]["bridge"]
    io_.append(["สะพานยอด (อธิบายผลต่าง Bank - Daily)", "เงินเข้า", "เงินออก"])
    io_.append(["มีแต่ใน Bank (NO_LEDGER) บวก", bi["bank_only"], bo["bank_only"]])
    io_.append(["มีแต่ใน Daily (NO_BANK, SLIP_NO_BANK, DUP_LEDGER) ลบ", -bi["daily_only"], -bo["daily_only"]])
    io_.append(["ยอดไม่ตรง (AMT_DIFF) Bank - Daily", bi["amount_diff"], bo["amount_diff"]])
    io_.append(["ผลต่างจริง (Bank - Daily)", bi["diff"], bo["diff"]])
    io_.append(["ผลต่างที่อธิบายไม่ได้ (ต้องเป็น 0.00)", bi["unexplained"], bo["unexplained"]])
    io_.append([])
    io_.append(["สลิป", "จำนวนเงิน"])
    io_.append(["ยอดโอนรวมตามสลิป", d["out"]["slips_amount"]])
    io_.append(["ค่าธรรมเนียมรวมตามสลิป", d["out"]["slips_fee"]])
    _style_header(io_)
    for rr in (5, 12):
        for c in io_[rr]:
            c.font = Font(bold=True)
    for rr in (9, 10):
        io_.cell(row=rr, column=1).font = Font(bold=True)
    for rr in (10,):
        for c in io_[rr][1:3]:
            c.fill = PatternFill("solid", fgColor="C6EFCE" if c.value == 0 else "FFC7CE")
    for row in io_.iter_rows(min_row=2):
        for c in row[1:]:
            c.number_format = "#,##0.00"

    for sheet in wb.worksheets:
        sheet.freeze_panes = "A2"
        _autosize(sheet)
    rm.auto_filter.ref = rm.dimensions
    ex.auto_filter.ref = ex.dimensions
    return wb
