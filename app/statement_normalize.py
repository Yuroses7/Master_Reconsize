"""แปลงไฟล์ .xlsx รูปแบบใดก็ได้ให้เป็นโครงมาตรฐาน Bank_Statement / Daily_Statement / Transfer_Slips
แล้วจึงกระทบยอดด้วย statement_reconcile เดิม (รายงานจึงออกรูปแบบเดียวกันเสมอ)

หลักการ
- propose_statement_mapping : เสนอการจับคู่ชีต/คอลัมน์ (ไม่เขียนไฟล์ข้อมูล)
- normalize_statement       : แปลงเมื่อผู้ใช้ยืนยันแล้ว (confirm=True) หรือเป็นรูปแบบที่เคยยืนยัน
- ไม่เปิดชีต Answer_Key / agent_scoring ไม่เติมข้อมูลที่ไม่มีในไฟล์ (วันที่/ยอดเงินที่ขาด = หยุด)
- ไฟล์ต้นฉบับไม่ถูกแก้ ผลลัพธ์เป็นไฟล์ใหม่ std_<ชื่อเดิม>.xlsx ในโฟลเดอร์ data
"""
import datetime as dt
import difflib
import json
import re
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

DATA_DIR = Path(__file__).parent / "data"
MAP_DIR = DATA_DIR.parent.parent / "output" / "mappings"
KNOWN_FILE = MAP_DIR / "known_formats.json"
BANK, LEDGER, SLIPS = "Bank_Statement", "Daily_Statement", "Transfer_Slips"
SECRET_SHEETS = {"answer_key", "agent_scoring"}
HEADER_SCAN_ROWS = 25
MIN_SCORE = 0.6

# หัวคอลัมน์มาตรฐาน (ตรงกับที่ reconcile_statements อ่าน)
STD_HEADERS = {
    BANK: ["วันที่", "รายการ", "ถอน (Withdrawal)", "ฝาก (Deposit)", "เลขที่อ้างอิง", "ช่องทาง"],
    LEDGER: ["entry_id", "วันที่บันทึก", "รายการ", "รับ (Receipt)", "จ่าย (Payment)", "คู่ค้า/ผู้เกี่ยวข้อง"],
    SLIPS: ["slip_id", "วันที่ (ค.ศ.)", "เลขที่อ้างอิง", "จำนวนเงิน", "ค่าธรรมเนียม", "ผู้รับ"],
}
# field ภายใน -> หัวคอลัมน์มาตรฐาน
STD_FIELD = {
    BANK: {"date": "วันที่", "desc": "รายการ", "out": "ถอน (Withdrawal)", "in": "ฝาก (Deposit)",
           "ref": "เลขที่อ้างอิง", "channel": "ช่องทาง"},
    LEDGER: {"id": "entry_id", "date": "วันที่บันทึก", "desc": "รายการ", "in": "รับ (Receipt)",
             "out": "จ่าย (Payment)", "party": "คู่ค้า/ผู้เกี่ยวข้อง"},
    SLIPS: {"id": "slip_id", "date": "วันที่ (ค.ศ.)", "ref": "เลขที่อ้างอิง", "amount": "จำนวนเงิน",
            "fee": "ค่าธรรมเนียม", "to": "ผู้รับ"},
}
# ต้องมี: date + (out และ/หรือ in หรือ signed) / slips: date + amount
SYNONYMS = {
    BANK: {
        "date": ["วันที่", "วันที่ทำรายการ", "date", "transaction date", "txn date", "posting date", "value date"],
        "desc": ["รายการ", "รายละเอียด", "description", "details", "particulars", "narrative", "memo", "transaction"],
        "out": ["ถอน", "ถอน (withdrawal)", "withdrawal", "withdrawals", "debit", "dr", "paid out", "money out", "เดบิต"],
        "in": ["ฝาก", "ฝาก (deposit)", "deposit", "deposits", "credit", "cr", "paid in", "money in", "เครดิต"],
        "signed": ["amount", "จำนวนเงิน", "ยอดเงิน", "net amount", "amt"],
        "ref": ["เลขที่อ้างอิง", "อ้างอิง", "reference", "ref", "ref no", "reference no", "ref number"],
        "channel": ["ช่องทาง", "channel", "type", "mode"],
    },
    LEDGER: {
        "id": ["entry_id", "entry id", "id", "เลขที่รายการ", "voucher", "journal no", "doc no"],
        "date": ["วันที่บันทึก", "วันที่", "date", "entry date", "booking date", "posting date"],
        "desc": ["รายการ", "รายละเอียด", "description", "details", "narrative", "memo"],
        "in": ["รับ", "รับ (receipt)", "receipt", "receipts", "debit", "dr", "cash in", "เงินรับ"],
        "out": ["จ่าย", "จ่าย (payment)", "payment", "payments", "credit", "cr", "cash out", "เงินจ่าย"],
        "signed": ["amount", "จำนวนเงิน", "ยอดเงิน", "net amount"],
        "party": ["คู่ค้า/ผู้เกี่ยวข้อง", "คู่ค้า", "ผู้เกี่ยวข้อง", "counterparty", "vendor", "customer", "party", "payee"],
    },
    SLIPS: {
        "id": ["slip_id", "slip id", "เลขที่สลิป", "slip no", "id"],
        "date": ["วันที่ (ค.ศ.)", "วันที่", "date", "transfer date", "slip date"],
        "ref": ["เลขที่อ้างอิง", "อ้างอิง", "reference", "ref", "ref no", "reference no", "transaction ref"],
        "amount": ["จำนวนเงิน", "ยอดเงิน", "amount", "transfer amount", "amt"],
        "fee": ["ค่าธรรมเนียม", "fee", "fees", "charge", "service fee"],
        "to": ["ผู้รับ", "ชื่อผู้รับ", "payee", "beneficiary", "to", "recipient", "receiver"],
    },
}
SHEET_NAME_HINTS = {
    BANK: ["bank", "statement", "ธนาคาร", "สเตทเมนต์", "stmt"],
    LEDGER: ["daily", "ledger", "journal", "books", "บันทึก", "รายวัน", "บัญชี"],
    SLIPS: ["slip", "transfer", "สลิป", "โอน"],
}
REQUIRED = {BANK: ["date", "amount"], LEDGER: ["date", "amount"], SLIPS: ["date", "amount"]}
OPTIONAL_DEFAULT = {"desc": "", "ref": "-", "channel": "", "party": "-", "to": "", "fee": 0.0}


# ---------- helpers ----------
def _norm(s):
    return re.sub(r"[^0-9a-zA-Z฀-๿]+", "", str(s or "").lower())


def _score(header, synonyms):
    h = _norm(header)
    if not h:
        return 0.0
    best = 0.0
    for syn in synonyms:
        s = _norm(syn)
        if h == s:
            best = max(best, 1.0)
        elif len(s) >= 4 and (s in h or h in s) and len(h) >= 4:
            best = max(best, 0.75)
        else:
            r = difflib.SequenceMatcher(None, h, s).ratio()
            if r >= 0.8 and len(h) >= 4:
                best = max(best, r * 0.7)
    return best


def _label(score):
    return "สูง" if score >= 0.9 else ("กลาง" if score >= 0.7 else "ต่ำ-ควรตรวจ")


def _to_number(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if not s or s in ("-", "—"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    s = re.sub(r"[฿$,\s()บาทTHB]|THB", "", s, flags=re.I)
    if s.endswith("-"):
        neg, s = True, s[:-1]
    try:
        x = float(s)
    except ValueError:
        return "BAD"
    return -x if neg else x


_DATE_FORMATS = ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y/%m/%d", "%d/%m/%y", "%d %b %Y", "%d %B %Y")


def _to_date(v):
    """คืน (date|None, be_flag) ; ปีที่ > 2400 ถือเป็น พ.ศ. แล้วแปลงเป็น ค.ศ."""
    if isinstance(v, dt.datetime):
        d = v.date()
    elif isinstance(v, dt.date):
        d = v
    elif isinstance(v, str) and v.strip():
        d = None
        s = v.strip()
        for f in _DATE_FORMATS:
            try:
                d = dt.datetime.strptime(s, f).date()
                break
            except ValueError:
                continue
        if d is None:
            return None, False
    else:
        return None, False
    if d.year > 2400:
        try:
            return d.replace(year=d.year - 543), True
        except ValueError:
            return None, False
    return d, False


def _read_sheet(wb, name):
    ws = wb[name]
    rows = []
    for i, r in enumerate(ws.iter_rows(values_only=True), start=1):
        rows.append((i, list(r)))
        if i > 200000:
            break
    return rows


def _best_header(rows, target):
    """หาแถวหัวตารางที่จับคู่ field ได้มากที่สุดใน HEADER_SCAN_ROWS แถวแรก"""
    best = (0, None, None)
    for idx, (rown, cells) in enumerate(rows[:HEADER_SCAN_ROWS]):
        strs = [(j, str(c).strip()) for j, c in enumerate(cells) if isinstance(c, str) and c.strip()]
        if len(strs) < 2:
            continue
        m = _assign(strs, target)
        total = sum(sc for _, sc in m.values())
        if total > best[0]:
            best = (total, idx, m)
    return best


def _assign(cols, target):
    """cols = [(index, header)] -> {field: (col_index, score)} จับคู่แบบ greedy ตามคะแนน ใช้คอลัมน์/ field ละครั้ง"""
    cands = []
    for j, h in cols:
        for field, syns in SYNONYMS[target].items():
            sc = _score(h, syns)
            if sc >= MIN_SCORE:
                cands.append((sc, j, field))
    cands.sort(key=lambda x: -x[0])
    used_c, used_f, out = set(), set(), {}
    for sc, j, field in cands:
        if j in used_c or field in used_f:
            continue
        used_c.add(j)
        used_f.add(field)
        out[field] = (j, sc)
    return out


def _signature(plan):
    items = []
    for t in sorted(plan):
        p = plan[t]
        items.append([t, p["source_sheet"], p["header_row"], sorted((f, p["headers"][f]) for f in p["map"])])
    return json.dumps(items, ensure_ascii=False)


def _load_known():
    try:
        return json.loads(KNOWN_FILE.read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        return {}


def _save_known(sig, plan):
    try:
        MAP_DIR.mkdir(parents=True, exist_ok=True)
        known = _load_known()
        known[sig] = {"saved": dt.datetime.now().isoformat(timespec="seconds"),
                      "sheets": {t: p["source_sheet"] for t, p in plan.items()}}
        KNOWN_FILE.write_text(json.dumps(known, ensure_ascii=False, indent=1), encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass


def _open(filename):
    path = (DATA_DIR / filename).resolve()
    if path.parent != DATA_DIR.resolve() or path.suffix.lower() != ".xlsx":
        return None, {"status": "error", "message": "ใช้ได้เฉพาะไฟล์ .xlsx ในโฟลเดอร์ data"}
    if not path.exists():
        return None, {"status": "error", "message": f"ไม่พบไฟล์ {filename}"}
    try:
        return load_workbook(path, read_only=True, data_only=True), None
    except Exception as e:  # noqa: BLE001
        return None, {"status": "error", "message": f"เปิดไฟล์ไม่ได้: {str(e)[:150]}"}


def _build_plan(wb, overrides=None):
    """เลือกชีตต้นทางและจับคู่คอลัมน์ให้แต่ละชีตมาตรฐาน"""
    overrides = overrides or {}
    names = [n for n in wb.sheetnames if n.strip().lower() not in SECRET_SHEETS]
    cache = {n: _read_sheet(wb, n) for n in names}
    options = {}  # (target, sheet) -> (score, header_idx, map)
    for t in STD_HEADERS:
        for n in names:
            total, hidx, m = _best_header(cache[n], t)
            if m is None:
                continue
            hint = 1.0 if any(h in n.lower() for h in SHEET_NAME_HINTS[t]) else 0.0
            exact = 2.0 if n == t else 0.0
            options[(t, n)] = (total + hint + exact, hidx, m)
    plan, used = {}, set()
    for t in STD_HEADERS:
        forced = (overrides.get(t) or {}).get("sheet")
        ranked = sorted(((v[0], n) for (tt, n), v in options.items() if tt == t and n not in used), reverse=True)
        if forced and (t, forced) in options:
            ranked = [(options[(t, forced)][0], forced)]
        if not ranked:
            continue
        _, n = ranked[0]
        _, hidx, m = options[(t, n)]
        rows = cache[n]
        rown, hdr = rows[hidx]
        mapping = {f: j for f, (j, _) in m.items()}
        scores = {f: sc for f, (_, sc) in m.items()}
        for f, col in ((overrides.get(t) or {}).get("columns") or {}).items():
            if col in [str(c).strip() for c in hdr if c is not None]:
                mapping[f] = [str(c).strip() if c is not None else "" for c in hdr].index(col)
                scores[f] = 1.0
        headers = {f: str(hdr[j]).strip() for f, j in mapping.items()}
        plan[t] = {"source_sheet": n, "header_row": rown, "map": mapping, "scores": scores,
                   "headers": headers, "rows": rows[hidx + 1:]}
        used.add(n)
    return plan


def _problems(plan):
    probs, warns = [], []
    for t in STD_HEADERS:
        if t not in plan:
            probs.append(f"ไม่พบชีตที่ใช้แทน {t}")
            continue
        m = plan[t]["map"]
        if "date" not in m:
            probs.append(f"{t}: ไม่พบคอลัมน์วันที่")
        if t == SLIPS:
            if "amount" not in m:
                probs.append(f"{t}: ไม่พบคอลัมน์จำนวนเงิน")
        elif not (("in" in m and "out" in m) or "signed" in m or "in" in m or "out" in m):
            probs.append(f"{t}: ไม่พบคอลัมน์ยอดเงิน (รับ/จ่าย หรือยอดเดี่ยว)")
        elif "signed" in m and not ("in" in m and "out" in m):
            warns.append(f"{t}: ใช้คอลัมน์ยอดเดี่ยว '{plan[t]['headers']['signed']}' (ติดลบ = เงินออก, บวก = เงินเข้า) ตรวจทิศทางให้ถูกต้อง")
        elif ("in" in m) != ("out" in m):
            warns.append(f"{t}: มียอดเงินเพียงฝั่งเดียว (ขาด {'ถอน/จ่าย' if 'in' in m else 'ฝาก/รับ'})")
        for f in ("ref",):
            if f in STD_FIELD[t] and f not in m:
                warns.append(f"{t}: ไม่มีเลขที่อ้างอิง การจับคู่สลิป/Bank จะพึ่งยอดและวันที่เท่านั้น")
        if "id" in STD_FIELD[t] and "id" not in m:
            warns.append(f"{t}: ไม่มี ID ระบบจะสร้างเลขแถว (R<แถว>) แทน")
        low = [f"{plan[t]['headers'][f]}→{f}" for f, sc in plan[t]["scores"].items() if sc < 0.7]
        if low:
            warns.append(f"{t}: จับคู่ความมั่นใจต่ำ ควรตรวจ: " + ", ".join(low))
    return probs, warns


def _describe(plan):
    out = {}
    for t, p in plan.items():
        out[t] = {"ชีตต้นทาง": p["source_sheet"], "แถวหัวตาราง": p["header_row"],
                  "การจับคู่": [{"field": STD_FIELD[t].get(f, "ยอดเดี่ยว(ติดลบ=ออก)" if f == "signed" else f),
                                 "คอลัมน์ต้นทาง": p["headers"][f], "ความมั่นใจ": _label(p["scores"][f])}
                                for f in p["map"]],
                  "ไม่พบในไฟล์": [STD_FIELD[t][f] for f in STD_FIELD[t] if f not in p["map"]
                                  and not (f in ("in", "out") and "signed" in p["map"])]}
    return out


# ---------- tools ----------
def propose_statement_mapping(filename: str) -> dict:
    """เสนอการจับคู่ชีตและคอลัมน์ของไฟล์ .xlsx ใด ๆ เข้ากับโครงมาตรฐาน Bank/Daily/Slips (ยังไม่แปลง ยังไม่เขียนไฟล์)

    ไม่เปิดชีต Answer_Key ผลที่ได้เป็นข้อเสนอให้ผู้ใช้ยืนยันก่อนเรียก normalize_statement

    Args:
        filename: ชื่อไฟล์ .xlsx ในโฟลเดอร์ data

    Returns:
        dict: การจับคู่รายชีต/คอลัมน์พร้อมความมั่นใจ, ปัญหาที่ทำให้แปลงไม่ได้ (problems), คำเตือน (warnings),
        known_format (เคยยืนยันรูปแบบนี้แล้วหรือไม่)
    """
    wb, err = _open(filename)
    if err:
        return err
    try:
        plan = _build_plan(wb)
    finally:
        wb.close()
    probs, warns = _problems(plan)
    known = _signature(plan) in _load_known() if plan else False
    return {"status": "success" if not probs else "blocked", "file": filename, "known_format": known,
            "mapping": _describe(plan), "problems": probs, "warnings": warns,
            "next": ("แปลงได้ทันที (รูปแบบนี้เคยยืนยันแล้ว)" if known and not probs else
                     "ให้ผู้ใช้ยืนยันการจับคู่ แล้วเรียก normalize_statement(filename, confirm=True)" if not probs else
                     "แปลงไม่ได้: ขาดข้อมูลจำเป็นในไฟล์ ห้ามเดาหรือเติมเอง ให้แจ้งผู้ใช้")}


def normalize_statement(filename: str, confirm: bool = False, overrides_json: str = "") -> dict:
    """แปลงไฟล์ .xlsx รูปแบบใดก็ได้เป็นโครงมาตรฐานแล้วบันทึกเป็น std_<ชื่อเดิม>.xlsx ในโฟลเดอร์ data

    confirm=True ใช้ก็ต่อเมื่อผู้ใช้ยืนยันการจับคู่แล้วเท่านั้น (รูปแบบที่เคยยืนยันแล้วไม่ต้อง confirm)
    แปลงวันที่ พ.ศ.→ค.ศ., ข้อความตัวเลข ("1,234.50", "(500)"), ยอดเดี่ยวติดลบ/บวก → ถอน/ฝาก
    ไม่แก้ไฟล์ต้นฉบับ ไม่เติมวันที่/ยอดเงินที่ขาด

    Args:
        filename: ชื่อไฟล์ต้นฉบับใน data
        confirm: True เมื่อผู้ใช้ยืนยันการจับคู่แล้ว
        overrides_json: JSON แก้การจับคู่ เช่น {"Bank_Statement":{"columns":{"out":"Debit"}}} (ว่างได้)

    Returns:
        dict: ชื่อไฟล์มาตรฐาน (std_file), จำนวนแถวเข้า/ออกต่อชีต, การแปลงวันที่ พ.ศ., ปัญหาข้อมูลรายแถว
    """
    wb, err = _open(filename)
    if err:
        return err
    try:
        overrides = json.loads(overrides_json) if overrides_json.strip() else {}
    except json.JSONDecodeError:
        wb.close()
        return {"status": "error", "message": "overrides_json ไม่ใช่ JSON ที่ถูกต้อง"}
    try:
        plan = _build_plan(wb, overrides)
    finally:
        wb.close()
    probs, warns = _problems(plan)
    if probs:
        return {"status": "blocked", "problems": probs, "message": "แปลงไม่ได้ ขาดข้อมูลจำเป็นในไฟล์"}
    sig = _signature(plan)
    known = sig in _load_known()
    if not confirm and not known:
        return {"status": "needs_confirmation", "mapping": _describe(plan), "warnings": warns,
                "message": "ยังไม่ได้รับการยืนยัน ให้ผู้ใช้ตรวจการจับคู่ก่อน"}

    notes, issues = [], []
    out_wb = Workbook()
    out_wb.remove(out_wb.active)
    counts = {}
    for t in (BANK, LEDGER, SLIPS):
        p = plan[t]
        ws = out_wb.create_sheet(t)
        ws.append(STD_HEADERS[t])
        n_in = n_out = be = bad_date = bad_num = 0
        m = p["map"]

        def cell(row, f):
            j = m.get(f)
            return row[j] if j is not None and j < len(row) else None

        for rown, row in p["rows"]:
            if not any(c not in (None, "") for c in row):
                continue
            n_in += 1
            d, was_be = _to_date(cell(row, "date"))
            be += was_be
            raw_d = cell(row, "date")
            desc = str(cell(row, "desc") or "").strip()
            if d is None and raw_d not in (None, "") and "ยอดยกมา" not in desc:
                bad_date += 1
                issues.append(f"{t} แถว {rown}: อ่านวันที่ไม่ได้ '{raw_d}'")
            if t == SLIPS:
                amt = _to_number(cell(row, "amount"))
                fee = _to_number(cell(row, "fee")) if "fee" in m else 0.0
                for x, nm in ((amt, "จำนวนเงิน"), (fee, "ค่าธรรมเนียม")):
                    if x == "BAD":
                        bad_num += 1
                        issues.append(f"{t} แถว {rown}: {nm}ไม่ใช่ตัวเลข")
                amt = None if amt == "BAD" else amt
                fee = 0.0 if fee in (None, "BAD") else fee
                if amt is None:
                    continue
                sid = str(cell(row, "id") or "").strip() or f"R{rown}"
                ws.append([sid, d, str(cell(row, "ref") or "-").strip() or "-", abs(amt), fee,
                           str(cell(row, "to") or "").strip()])
            else:
                vin, vout = _to_number(cell(row, "in")), _to_number(cell(row, "out"))
                if "signed" in m and not ("in" in m and "out" in m):
                    s = _to_number(cell(row, "signed"))
                    if s == "BAD":
                        bad_num += 1
                        issues.append(f"{t} แถว {rown}: ยอดเงินไม่ใช่ตัวเลข")
                        continue
                    if s is not None:
                        vin, vout = (s, None) if s > 0 else (None, -s)
                for x in (vin, vout):
                    if x == "BAD":
                        bad_num += 1
                        issues.append(f"{t} แถว {rown}: ยอดเงินไม่ใช่ตัวเลข")
                vin = None if vin == "BAD" else vin
                vout = None if vout == "BAD" else vout
                if t == BANK:
                    ref = str(cell(row, "ref") or "-").strip() or "-"
                    ws.append([d, desc, vout or None, vin or None, ref, str(cell(row, "channel") or "").strip()])
                else:
                    eid = str(cell(row, "id") or "").strip() or f"R{rown}"
                    ws.append([eid, d, desc, vin or None, vout or None, str(cell(row, "party") or "-").strip() or "-"])
            n_out += 1
        for r in ws.iter_rows(min_row=2):
            for c in r:
                if isinstance(c.value, dt.date):
                    c.number_format = "yyyy-mm-dd"
                elif isinstance(c.value, float):
                    c.number_format = "#,##0.00"
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F4E78")
        counts[t] = {"แถวต้นทาง": n_in, "แถวที่ใส่": n_out, "วันที่ พ.ศ.→ค.ศ.": be,
                     "วันที่อ่านไม่ได้": bad_date, "ตัวเลขอ่านไม่ได้": bad_num}
        if be:
            notes.append(f"{t}: แปลงวันที่ พ.ศ.→ค.ศ. {be} แถว")
    std_name = f"std_{Path(filename).stem}.xlsx"
    std_path = DATA_DIR / std_name
    try:
        out_wb.save(std_path)
    except PermissionError:
        std_name = f"std_{Path(filename).stem}_{dt.datetime.now():%H%M%S}.xlsx"
        std_path = DATA_DIR / std_name
        out_wb.save(std_path)
    if confirm:
        _save_known(sig, plan)
    return {"status": "success", "std_file": std_name, "counts": counts, "notes": notes,
            "warnings": warns, "row_issues": issues[:30], "row_issues_total": len(issues),
            "known_format_used": known and not confirm,
            "next": f"กระทบยอดต่อด้วยไฟล์ {std_name} (ถ้ามี row_issues ให้แจ้งผู้ใช้ก่อน)"}