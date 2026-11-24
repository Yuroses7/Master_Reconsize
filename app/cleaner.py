"""ขั้นที่ 3: cleaner แบบ deterministic (โค้ดเป็นคนแก้ข้อมูล ไม่ใช่ LLM)

หลักการ
  - แก้เฉพาะสิ่งที่มีกฎชัดเจน (รูปแบบวันที่/ตัวเลข/FK/สถานะ/ชื่อ) แล้วบันทึกทุกการแก้ใน flags.csv
  - สิ่งที่ไม่แน่ใจ (ชื่อร้าน/จังหวัด/สถานะ/นายจ้างที่ยังไม่มีกฎ) ไม่เดา -> ส่งเป็น unknown_values.json
    เพื่อให้ agent เสนอกฎ (ขั้นที่ 4) แล้วคนอนุมัติเข้า knowledge/rules.json
  - ปัญหาข้ามตาราง (ยอดบิล vs ผลรวม txn, รายได้ที่แจ้ง vs สลิป) เป็นงานของ relationship agent ไม่ใช่ที่นี่

rules.json รูปแบบ (ทุก key เป็น optional เทียบแบบ casefold):
  {"merchant_alias": {"7-11": "7-ELEVEN"}, "province_alias": {"กทม.": "กรุงเทพมหานคร"},
   "status_alias": {"Y": "ACTIVE"}, "employer_alias": {"...": "..."}}

ผลลัพธ์ใน output/clean/: clean_<table>.csv, flags.csv, unknown_values.json
"""
import csv
import datetime as dt
import json
import re
import statistics
from collections import Counter, defaultdict
from pathlib import Path

try:
    from .knowledge_tools import load_rules
except ImportError:  # รันแบบสคริปต์ธรรมดา
    from knowledge_tools import load_rules

BASE = Path(__file__).parent
DATA_DIR = BASE / "data"
OUT_DIR = BASE.parent / "output" / "clean"
DATE_ORDER = "dmy"  # วันที่รูปแบบ a/b/yyyy ตีความเป็น วัน/เดือน/ปี (มาตรฐานไทย)

TH_MON = {"ม.ค.": 1, "ก.พ.": 2, "มี.ค.": 3, "เม.ย.": 4, "พ.ค.": 5, "มิ.ย.": 6,
          "ก.ค.": 7, "ส.ค.": 8, "ก.ย.": 9, "ต.ค.": 10, "พ.ย.": 11, "ธ.ค.": 12}
EN_MON = {m: i for i, m in enumerate(["jan", "feb", "mar", "apr", "may", "jun",
                                       "jul", "aug", "sep", "oct", "nov", "dec"], 1)}

# merchant master: ชื่อมาตรฐาน -> MCC (ข้อมูลอ้างอิงขององค์กร ไม่ใช่เฉลย)
MERCHANT_MASTER = {
    "7-ELEVEN": "5411", "LOTUS'S": "5411", "BIG C": "5411", "PTT STATION": "5541", "STARBUCKS": "5814",
    "MK RESTAURANT": "5812", "FOODPANDA": "5812", "GRAB": "4121", "BTS SKYTRAIN": "4111", "SHOPEE": "5311",
    "LAZADA": "5311", "CENTRAL DEPARTMENT STORE": "5311", "HOMEPRO": "5200", "AIS": "4814",
    "NETFLIX.COM": "4899", "AGODA": "4722", "BANGKOK AIRWAYS": "4511", "ATM CASH ADVANCE": "6011",
}
PROVINCES = ["กรุงเทพมหานคร", "นนทบุรี", "ปทุมธานี", "เชียงใหม่", "ขอนแก่น", "ชลบุรี", "สงขลา"]
STATUS_CANON = ["ACTIVE", "SUSPENDED", "CLOSED", "POSTED", "DECLINED", "REVERSED",
                "PAID_FULL", "PAID_MIN", "PAID_PARTIAL", "LATE_PAID", "UNPAID", "PENDING", "NO_DUE"]
PAID_LIKE = ("PAID", "LATE")


# ---------------- parsers ----------------
def _s(v):
    return "" if v is None else str(v).strip()


def parse_dt(raw):
    """-> (datetime|None, has_time, flag|None)"""
    s = _s(raw)
    if not s:
        return None, False, "MISSING_VALUE"
    try:
        m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?", s)
        if m:
            y, mo, d, h, mi, se = m.groups()
            return dt.datetime(int(y), int(mo), int(d), int(h or 0), int(mi or 0), int(se or 0)), h is not None, None
        m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})(?: (\d{2}):(\d{2}))?", s)
        if m:
            d, mo, y, h, mi = m.groups()
            y, flag = int(y), "MIXED_DATE_FORMAT"
            if y > 2400:
                y, flag = y - 543, "BUDDHIST_YEAR"
            return dt.datetime(y, int(mo), int(d), int(h or 0), int(mi or 0)), h is not None, flag
        m = re.fullmatch(r"(\d{1,2}) (\S+) (\d{4})", s)
        if m and m.group(2) in TH_MON:
            return dt.datetime(int(m.group(3)) - 543, TH_MON[m.group(2)], int(m.group(1))), False, "THAI_TEXT_DATE"
    except ValueError:
        return None, False, "INVALID_DATE"
    return None, False, "UNPARSEABLE_DATE"


def parse_period(raw):
    """-> ('YYYY-MM'|None, flag|None)"""
    s = _s(raw)
    if not s:
        return None, "MISSING_VALUE"
    m = re.fullmatch(r"(\d{4})-(\d{2})", s)
    if m:
        return s, None
    m = re.fullmatch(r"(\d{2})/(\d{4})", s)
    if m:
        return f"{m.group(2)}-{m.group(1)}", "MIXED_PERIOD_FORMAT"
    m = re.fullmatch(r"(\d{4})(\d{2})", s)
    if m:
        return f"{m.group(1)}-{m.group(2)}", "MIXED_PERIOD_FORMAT"
    m = re.fullmatch(r"(\S+) (\d{4})", s)
    if m and m.group(1) in TH_MON:
        return f"{int(m.group(2)) - 543}-{TH_MON[m.group(1)]:02d}", "MIXED_PERIOD_FORMAT"
    m = re.fullmatch(r"([A-Za-z]{3})-(\d{2})", s)
    if m and m.group(1).lower() in EN_MON:
        return f"20{m.group(2)}-{EN_MON[m.group(1).lower()]:02d}", "MIXED_PERIOD_FORMAT"
    return None, "UNPARSEABLE_PERIOD"


def parse_money(raw):
    """-> (float|None, flag|None)  flag: AMOUNT_FORMAT(แก้ได้) | MISSING_VALUE | TEXT_IN_NUMERIC"""
    s = _s(raw)
    if not s:
        return None, "MISSING_VALUE"
    t, neg = s, False
    if t.startswith("(") and t.endswith(")"):
        neg, t = True, t[1:-1]
    t = re.sub(r"(?i)\b(THB|USD|JPY|SGD)\b|฿|บาท", "", t).strip()
    mult = 1
    if re.fullmatch(r"[\d,]+(\.\d+)?[kK]", t):
        mult, t = 1000, t[:-1]
    t = t.replace(",", "").replace(" ", "")
    try:
        v = float(t) * mult
    except ValueError:
        return None, "TEXT_IN_NUMERIC"
    if neg:
        v = -v
    return v, (None if re.fullmatch(r"-?\d+(\.\d+)?", s) else "AMOUNT_FORMAT")


# ---------------- context ----------------
class Ctx:
    def __init__(self, rules):
        self.rules = rules
        self.flags = []
        self.unknown = defaultdict(lambda: defaultdict(lambda: [0, []]))

    def alias(self, kind, builtin_values):
        table = {v.casefold(): v for v in builtin_values}
        for k, v in self.rules.get(kind, {}).items():
            table[k.casefold()] = v
        return table

    def commit(self, ds, res):
        for field, flag, action, detail in res["flags"]:
            self.flags.append([ds, res["key"], field, flag, action, detail])
        for kind, value in res["unk"]:
            u = self.unknown[kind][value]
            u[0] += 1
            if len(u[1]) < 3:
                u[1].append(res["key"])

    def add(self, ds, key, field, flag, action, detail=""):
        self.flags.append([ds, key, field, flag, action, detail])


def _res(key):
    return {"key": key, "row": {}, "flags": [], "unk": []}


def _fk(raw, field, res):
    raw = "" if raw is None else str(raw)
    n = raw.strip().upper()
    if raw != n:
        res["flags"].append((field, "FK_FORMAT", "FIXED", f"'{raw}' -> '{n}'"))
    return n


def _date(raw, field, res, keep_time=False):
    d, has_time, flag = parse_dt(raw)
    if flag:
        res["flags"].append((field, flag, "FIXED" if d else "FLAGGED", f"raw='{_s(raw)}'"))
    if d is None:
        return "", None, False
    return (d.strftime("%Y-%m-%d %H:%M:%S") if keep_time else d.strftime("%Y-%m-%d")), d, has_time


def _money(raw, field, res):
    v, flag = parse_money(raw)
    if flag:
        res["flags"].append((field, flag, "FIXED" if flag == "AMOUNT_FORMAT" else "FLAGGED", f"raw='{_s(raw)}'"))
    return v


def _canon_alias(raw, kind, table, field, flag, res, unknown_kind):
    """ใช้ตาราง alias: ถ้าไม่พบ ไม่เดา -> ใส่ unknown และคืนค่าเดิมที่ trim แล้ว"""
    s = _s(raw)
    if not s:
        return ""
    hit = table.get(s.casefold())
    if hit is None:
        res["unk"].append((unknown_kind, s))
        return s
    if hit != s:
        res["flags"].append((field, flag, "FIXED", f"'{s}' -> '{hit}'"))
    return hit


def _dedupe(ctx, ds, results, keyfield, dupflag="DUPLICATE_KEY", chooser=None):
    kept, idx = [], {}
    for r in results:
        k = r["key"]
        if k in idx:
            prev = kept[idx[k]]
            pick = chooser(prev, r) if chooser else prev
            ctx.add(ds, k, keyfield, dupflag, "DROPPED", "แถวซ้ำ key เดิม เก็บแถวที่สอดคล้อง/แถวแรก")
            if pick is r:
                kept[idx[k]] = r
        else:
            idx[k] = len(kept)
            kept.append(r)
    return kept


def _read(data_dir, name):
    with open(Path(data_dir) / name, newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def _write(out_dir, name, header, rows):
    with open(Path(out_dir) / name, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)


# ---------------- per-dataset cleaners ----------------
def clean_customers(raw, ctx):
    prov_tbl = ctx.alias("province_alias", PROVINCES)
    res_all = []
    for r in raw:
        res = _res("")
        key = _fk(r["customer_id"], "customer_id", res)
        res["key"] = key
        row = {"customer_id": key}
        name_raw = r["full_name"] or ""
        name = name_raw.strip()
        if name_raw != name:
            res["flags"].append(("full_name", "WHITESPACE", "FIXED", ""))
        if name and " " not in name:
            res["flags"].append(("full_name", "NAME_FORMAT", "FLAGGED", "ไม่มีเว้นวรรคชื่อ-สกุล แยกอัตโนมัติไม่ได้"))
        row["full_name"] = name
        nid = _s(r["national_id"])
        m = re.fullmatch(r"(\d)(\d{4})X{5}(\d{2})(\d)", nid)
        if m:
            nid = f"{m.group(1)}-{m.group(2)}-XXXXX-{m.group(3)}-{m.group(4)}"
            res["flags"].append(("national_id", "ID_FORMAT", "FIXED", "เติมขีด"))
        row["national_id"] = nid
        row["birth_date"], _, _ = _date(r["birth_date"], "birth_date", res)
        digits = re.sub(r"\D", "", _s(r["phone"]))
        phone = ""
        if not digits:
            res["flags"].append(("phone", "MISSING_VALUE", "FLAGGED", ""))
        elif digits.startswith("66") and len(digits) == 11:
            phone = "0" + digits[2:]
            res["flags"].append(("phone", "PHONE_FORMAT", "FIXED", "+66 -> 0"))
        elif len(digits) == 10 and digits.startswith("0"):
            phone = digits
            if _s(r["phone"]) != digits:
                res["flags"].append(("phone", "PHONE_FORMAT", "FIXED", "ตัดขีด"))
        elif len(digits) == 9:
            phone = "0" + digits
            res["flags"].append(("phone", "PHONE_FORMAT", "FIXED", "ขาดเลข 0 นำหน้า เติมให้"))
        else:
            res["flags"].append(("phone", "INVALID_PHONE", "FLAGGED", f"raw='{_s(r['phone'])}'"))
        row["phone"] = phone
        email = _s(r["email"]).lower()
        if not email:
            res["flags"].append(("email", "MISSING_VALUE", "FLAGGED", ""))
        elif not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
            res["flags"].append(("email", "INVALID_EMAIL", "FLAGGED", f"raw='{email}'"))
            email = ""
        row["email"] = email
        row["occupation"] = _s(r["occupation"])
        row["employer_name"] = _s(r["employer_name"])
        if r["province"] and r["province"] != r["province"].strip() and r["province"].strip() in PROVINCES:
            res["flags"].append(("province", "WHITESPACE", "FIXED", ""))
        row["province"] = _canon_alias(r["province"], "province_alias", prov_tbl, "province",
                                       "PROVINCE_VARIANT", res, "province")
        inc = _money(r["declared_monthly_income"], "declared_monthly_income", res)
        if inc is not None and inc == 0:
            res["flags"].append(("declared_monthly_income", "ZERO_INCOME", "FLAGGED", "ค่า 0 ถือว่าไม่ทราบ"))
            inc = None
        elif inc is not None and inc >= 5_000_000:
            res["flags"].append(("declared_monthly_income", "INCOME_OUTLIER", "FLAGGED", "ค่าผิดปกติ/placeholder"))
            inc = None
        row["declared_monthly_income"] = "" if inc is None else f"{inc:.2f}"
        row["customer_since"], _, _ = _date(r["customer_since"], "customer_since", res)
        res["row"] = row
        res_all.append(res)
    return _dedupe(ctx, "customers", res_all, "customer_id")


def clean_accounts(raw, ctx, cust_ids):
    st_tbl = ctx.alias("status_alias", STATUS_CANON)
    res_all = []
    for r in raw:
        res = _res("")
        key = _fk(r["account_id"], "account_id", res)
        res["key"] = key
        cid = _fk(r["customer_id"], "customer_id", res)
        if cid not in cust_ids:
            res["flags"].append(("customer_id", "ORPHAN_FK", "FLAGGED", f"customers ไม่มี {cid}"))
        lim = _money(r["credit_limit_or_loan_amount"], "credit_limit_or_loan_amount", res)
        od, _, _ = _date(r["open_date"], "open_date", res)
        status = _canon_alias(r["status"], "status_alias", st_tbl, "status", "STATUS_VARIANT", res, "status")
        res["row"] = {"account_id": key, "customer_id": cid, "product_type": _s(r["product_type"]),
                      "product_name": _s(r["product_name"]),
                      "credit_limit_or_loan_amount": "" if lim is None else f"{lim:.2f}",
                      "term_months": _s(r["term_months"]), "card_last4": _s(r["card_last4"]),
                      "open_date": od, "status": status}
        res_all.append(res)
    return _dedupe(ctx, "accounts", res_all, "account_id")


def _merchant_key(s):
    return re.sub(r"\s*สาขา\s*\d+\s*$", "", _s(s)).strip()


def clean_transactions(raw, ctx, acc_open):
    m_tbl = ctx.alias("merchant_alias", MERCHANT_MASTER)
    st_tbl = ctx.alias("status_alias", STATUS_CANON)
    res_all = []
    for r in raw:
        res = _res("")
        key = _s(r["txn_id"]).upper()
        res["key"] = key
        acc = _fk(r["account_id"], "account_id", res)
        if acc not in acc_open:
            res["flags"].append(("account_id", "ORPHAN_FK", "FLAGGED", f"accounts ไม่มี {acc}"))
        ts_s, ts, has_time = _date(r["txn_datetime"], "txn_datetime", res, keep_time=True)
        if ts is not None and acc in acc_open and acc_open[acc] and ts.date() < acc_open[acc]:
            res["flags"].append(("txn_datetime", "TXN_BEFORE_ACCOUNT_OPEN", "FLAGGED",
                                 f"open_date={acc_open[acc]}"))
        raw_m = _s(r["merchant_name"])
        merchant = ""
        if not raw_m:
            res["flags"].append(("merchant_name", "MISSING_VALUE", "FLAGGED", ""))
        else:
            merchant = _canon_alias(_merchant_key(raw_m), "merchant_alias", m_tbl, "merchant_name",
                                    "MERCHANT_NAME_VARIANT", res, "merchant")
            if merchant == _merchant_key(raw_m) and raw_m != merchant and merchant in MERCHANT_MASTER:
                res["flags"].append(("merchant_name", "MERCHANT_NAME_VARIANT", "FIXED", f"'{raw_m}' -> '{merchant}'"))
        mcc = _s(r["mcc"])
        if not mcc:
            if merchant in MERCHANT_MASTER:
                mcc = MERCHANT_MASTER[merchant]
                res["flags"].append(("mcc", "MISSING_VALUE", "FIXED", "เติมจาก merchant master"))
            else:
                res["flags"].append(("mcc", "MISSING_VALUE", "FLAGGED", ""))
        cur = _s(r["currency"]).upper()
        thb, f2 = parse_money(r["amount_thb"])
        if f2:
            res["flags"].append(("amount_thb", f2, "FLAGGED", ""))
        amt, f = parse_money(r["amount"])
        if f == "AMOUNT_FORMAT":
            res["flags"].append(("amount", f, "FIXED", f"raw='{_s(r['amount'])}'"))
        elif f:
            if cur == "THB" and thb is not None:
                res["flags"].append(("amount", f, "FIXED", "เติมจาก amount_thb"))
                amt = thb
            else:
                res["flags"].append(("amount", f, "FLAGGED", f"raw='{_s(r['amount'])}'"))
        if amt is not None and thb is not None and cur == "THB" and abs(amt - thb) > 0.005:
            if abs(amt - thb * 100) < 0.5:
                res["flags"].append(("amount", "AMOUNT_OUTLIER", "FIXED", f"{amt} -> {thb} (ทศนิยมเลื่อน x100)"))
                amt = thb
            else:
                res["flags"].append(("amount", "AMOUNT_THB_MISMATCH", "FLAGGED", f"amount={amt} thb={thb}"))
        status_raw = _s(r["status"])
        status = _canon_alias(status_raw, "status_alias", st_tbl, "status", "STATUS_VARIANT", res, "status")
        res["row"] = {"txn_id": key, "account_id": acc, "txn_datetime": ts_s, "has_time": has_time,
                      "merchant_name": merchant, "mcc": mcc, "amount": "" if amt is None else f"{amt:.2f}",
                      "currency": cur, "amount_thb": "" if thb is None else f"{thb:.2f}",
                      "status": status, "channel": _s(r["channel"]), "auth_code": _s(r["auth_code"]),
                      "_ts": ts, "_raw_merchant_key": _merchant_key(raw_m).casefold()}
        res_all.append(res)
    return res_all


def dedupe_transactions(ctx, res_all):
    kept = _dedupe(ctx, "transactions", res_all, "txn_id", dupflag="DUPLICATE_TXN")
    groups = defaultdict(list)
    for r in kept:
        row = r["row"]
        groups[(row["account_id"], row["amount_thb"], row["_raw_merchant_key"], row["status"])].append(r)
    drop = set()
    for g in groups.values():
        if len(g) < 2:
            continue
        g.sort(key=lambda x: (x["row"]["_ts"] or dt.datetime.min, x["key"]))
        for i, a in enumerate(g):
            if id(a) in drop:
                continue
            for b in g[i + 1:]:
                ta, tb = a["row"]["_ts"], b["row"]["_ts"]
                if ta is None or tb is None:
                    continue
                both_time = a["row"]["has_time"] and b["row"]["has_time"]
                close = abs((ta - tb).total_seconds()) <= 120 if both_time else ta.date() == tb.date()
                if close and id(b) not in drop:
                    drop.add(id(b))
                    ctx.add("transactions", b["key"], "txn_id", "DUPLICATE_TXN", "DROPPED",
                            f"near-duplicate ของ {a['key']}")
    return [r for r in kept if id(r) not in drop]


def clean_income(raw, ctx, cust_ids, emp_master):
    emp_tbl = ctx.alias("employer_alias", [])
    master = {e.casefold(): e for e in emp_master}
    res_all = []
    for r in raw:
        res = _res("")
        key = _s(r["statement_id"]).upper()
        res["key"] = key
        cid = _fk(r["customer_id"], "customer_id", res)
        if cid not in cust_ids:
            res["flags"].append(("customer_id", "ORPHAN_FK", "FLAGGED", f"customers ไม่มี {cid}"))
        period, pf = parse_period(r["statement_month"])
        if pf:
            res["flags"].append(("statement_month", pf, "FIXED" if period else "FLAGGED", f"raw='{_s(r['statement_month'])}'"))
        emp_raw = _s(r["employer_name"])
        emp = re.sub(r"บจก\.\s*", "บริษัท ", emp_raw)
        emp = re.sub(r"\s*จก\.", " จำกัด", emp).strip()
        hit = emp_tbl.get(emp_raw.casefold()) or master.get(emp.casefold())
        if hit is None:
            if emp_raw:
                res["unk"].append(("employer", emp_raw))
            hit = emp
        elif hit != emp_raw:
            res["flags"].append(("employer_name", "EMPLOYER_NAME_VARIANT", "FIXED", f"'{emp_raw}' -> '{hit}'"))
        gross = _money(r["gross_income"], "gross_income", res)
        ded = _money(r["deductions"], "deductions", res)
        net = _money(r["net_income"], "net_income", res)
        res["row"] = {"statement_id": key, "customer_id": cid, "statement_month": period or "",
                      "income_source": _s(r["income_source"]), "employer_name": hit,
                      "gross_income": "" if gross is None else f"{gross:.2f}",
                      "deductions": "" if ded is None else f"{ded:.2f}",
                      "net_income": "" if net is None else f"{net:.2f}", "doc_type": _s(r["doc_type"]),
                      "_g": gross, "_d": ded, "_n": net}
        res_all.append(res)
    kept = _dedupe(ctx, "income_statements", res_all, "statement_id")
    # outlier ต่อลูกค้า (เทียบ median ของตัวเอง) แล้วค่อยเช็ก net
    by_c = defaultdict(list)
    for r in kept:
        if r["row"]["_g"] is not None:
            by_c[r["row"]["customer_id"]].append(r["row"]["_g"])
    for r in kept:
        row = r["row"]
        g, d, n = row["_g"], row["_d"], row["_n"]
        vals = by_c.get(row["customer_id"], [])
        outlier = False
        if g is not None and len(vals) >= 3 and g > 3 * statistics.median(vals):
            r["flags"].append(("gross_income", "INCOME_OUTLIER", "FLAGGED",
                               f"gross={g:.2f} median={statistics.median(vals):.2f}"))
            outlier = True
        if not outlier and None not in (g, d, n) and abs(n - (g - d)) > 0.01:
            r["flags"].append(("net_income", "NET_NE_GROSS_MINUS_DEDUCTIONS", "FLAGGED",
                               f"net={n:.2f} gross-ded={g - d:.2f}"))
    return kept


def infer_status(bal, mind, pa, pdte, due, asof):
    if bal is None:
        return None
    if bal == 0:
        return "NO_DUE"
    if not pa:
        return "PENDING" if (pdte is None and due and due > asof) else "UNPAID"
    if pdte and due and pdte > due:
        return "LATE_PAID"
    if pa >= bal - 0.005:
        return "PAID_FULL"
    if mind is not None and abs(pa - mind) < 0.005:
        return "PAID_MIN"
    return "PAID_PARTIAL"


def clean_billing(raw, ctx, acc_ids, asof):
    st_tbl = ctx.alias("status_alias", STATUS_CANON)
    res_all = []
    for r in raw:
        res = _res("")
        key = _s(r["bill_id"]).upper()
        res["key"] = key
        acc = _fk(r["account_id"], "account_id", res)
        if acc not in acc_ids:
            res["flags"].append(("account_id", "ORPHAN_FK", "FLAGGED", f"accounts ไม่มี {acc}"))
        period, pf = parse_period(r["statement_month"])
        if pf:
            res["flags"].append(("statement_month", pf, "FIXED" if period else "FLAGGED", f"raw='{_s(r['statement_month'])}'"))
        sd_s, sd, _ = _date(r["statement_date"], "statement_date", res)
        du_s, du, _ = _date(r["due_date"], "due_date", res)
        bal = _money(r["statement_balance"], "statement_balance", res)
        mind = _money(r["min_payment_due"], "min_payment_due", res)
        status_raw = _s(r["payment_status"])
        status = _canon_alias(status_raw, "status_alias", st_tbl, "payment_status", "STATUS_VARIANT", res, "status")
        paid_like = status.startswith(PAID_LIKE)
        pd_raw, pa_raw = _s(r["payment_date"]), _s(r["payment_amount"])
        pd_s, pd_, _ = ("", None, False)
        if pd_raw or paid_like:
            pd_s, pd_, _ = _date(r["payment_date"], "payment_date", res)
        pa = None
        if pa_raw or paid_like:
            pa = _money(r["payment_amount"], "payment_amount", res)
        if pd_ and sd and pd_ < sd:
            res["flags"].append(("payment_date", "PAYMENT_BEFORE_STATEMENT", "FLAGGED",
                                 f"payment={pd_.date()} statement={sd.date()}"))
        if pa and bal and bal > 0 and pa > 3 * bal:
            res["flags"].append(("payment_amount", "OVERPAYMENT_OUTLIER", "FLAGGED", f"pay={pa:.2f} bal={bal:.2f}"))
        inferred = infer_status(bal, mind, pa, pd_.date() if pd_ else None, du.date() if du else None, asof)
        if not status and inferred:
            status = inferred
            res["flags"].append(("payment_status", "MISSING_VALUE", "FIXED", f"อนุมานจากยอด/วันที่ = {inferred}"))
        res["row"] = {"bill_id": key, "account_id": acc, "statement_month": period or "",
                      "statement_date": sd_s, "due_date": du_s,
                      "statement_balance": "" if bal is None else f"{bal:.2f}",
                      "min_payment_due": "" if mind is None else f"{mind:.2f}",
                      "payment_date": pd_s, "payment_amount": "" if pa is None else f"{pa:.2f}",
                      "payment_status": status, "_inferred": inferred}
        res_all.append(res)

    def chooser(prev, new):
        for c in (prev, new):
            if c["row"]["payment_status"] == c["row"]["_inferred"]:
                return c
        return prev
    return _dedupe(ctx, "billing", res_all, "bill_id", chooser=chooser)


# ---------------- orchestrator ----------------
def clean_all(data_dir=DATA_DIR, out_dir=OUT_DIR, rules=None, asof=None):
    asof = asof or dt.date.today()
    rules = rules if rules is not None else load_rules().get("rules", {})
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    ctx = Ctx(rules)
    counts = {}

    raw = {n: _read(data_dir, f"{n}.csv") for n in
           ["customers", "accounts", "transactions", "income_statements", "billing"]}

    cust = clean_customers(raw["customers"], ctx)
    cust_ids = {r["key"] for r in cust}
    emp_master = {r["row"]["employer_name"] for r in cust if r["row"]["employer_name"]}

    accs = clean_accounts(raw["accounts"], ctx, cust_ids)
    acc_open = {}
    for r in accs:
        od = r["row"]["open_date"]
        acc_open[r["key"]] = dt.date.fromisoformat(od) if od else None

    txns = dedupe_transactions(ctx, clean_transactions(raw["transactions"], ctx, acc_open))
    inc = clean_income(raw["income_statements"], ctx, cust_ids, emp_master)
    bill = clean_billing(raw["billing"], ctx, set(acc_open), asof)

    # ข้ามตาราง (เชิงโครงสร้าง): ลูกค้าไม่มีเอกสารรายได้เลย / เดือนที่ขาด
    with_inc = defaultdict(set)
    for r in inc:
        if r["row"]["customer_id"] in cust_ids and r["row"]["statement_month"]:
            with_inc[r["row"]["customer_id"]].add(r["row"]["statement_month"])
    all_months = sorted({m for s in with_inc.values() for m in s})
    for c in cust:
        if c["key"] not in with_inc:
            ctx.add("income_statements", c["key"], "customer_id", "NO_STATEMENT_FOR_CUSTOMER", "FLAGGED",
                    "ไม่มีเอกสารรายได้เลย")
        else:
            for m in all_months:
                if m not in with_inc[c["key"]]:
                    ctx.add("income_statements", f"{c['key']}|{m}", "statement_month", "MISSING_PERIOD",
                            "FLAGGED", "ขาดเดือนนี้")

    specs = [("customers", cust), ("accounts", accs), ("transactions", txns),
             ("income_statements", inc), ("billing", bill)]
    for name, rows in specs:
        for r in rows:
            ctx.commit(name, r)
        header = [h for h in rows[0]["row"] if not h.startswith("_")] if rows else []
        _write(out_dir, f"clean_{name}.csv", header, [[r["row"][h] for h in header] for r in rows])
        counts[name] = {"in": len(raw[name]), "out": len(rows)}

    _write(out_dir, "flags.csv", ["dataset", "row_key", "field", "flag", "action", "detail"], ctx.flags)
    unknown = {kind: sorted(({"value": v, "count": c[0], "sample_keys": c[1]} for v, c in d.items()),
                            key=lambda x: -x["count"]) for kind, d in ctx.unknown.items()}
    (out_dir / "unknown_values.json").write_text(json.dumps(unknown, ensure_ascii=False, indent=2), encoding="utf-8")

    by_flag = Counter(f[3] for f in ctx.flags)
    by_action = Counter(f[4] for f in ctx.flags)
    return {"status": "success", "out_dir": str(out_dir), "rows": counts,
            "flag_counts": dict(by_flag.most_common()), "action_counts": dict(by_action),
            "unknown_summary": {k: {"distinct": len(v), "top": v[:10]} for k, v in unknown.items()}}


def clean_dataset() -> dict:
    """Clean ข้อมูลทั้ง 5 ชุดในโฟลเดอร์ data ด้วยกฎที่อนุมัติแล้วใน knowledge/rules.json

    เขียน clean_*.csv, flags.csv (ทุกการแก้/ธงเตือน) และ unknown_values.json
    (ค่าที่ยังไม่มีกฎ เช่น ชื่อร้านใหม่ ให้เสนอกฎผ่าน propose_rule) ไปที่ output/clean/
    ห้ามแก้ค่าเอง ให้รายงานเฉพาะสิ่งที่ tool คืนมา
    """
    try:
        return clean_all()
    except FileNotFoundError as e:
        return {"status": "error", "message": f"ไม่พบไฟล์: {e.filename}"}
