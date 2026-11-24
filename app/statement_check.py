"""tool สำหรับ statement_check_agent: ตรวจว่าไฟล์ .xlsx ที่ส่งมาตรง template Bank/Daily/Slips หรือไม่
ก่อนกระทบยอด (ไม่แก้ไฟล์ ไม่เดาการจับคู่คอลัมน์ ไม่อ่านชีตเฉลย)
"""
import datetime as dt
import difflib
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook

DATA_DIR = Path(__file__).parent / "data"

# ชื่อชีตและคอลัมน์ที่ reconcile_statements ต้องใช้ (ตรงกับโค้ดอ่านข้อมูลเดิม)
TEMPLATE = {
    "Bank_Statement": {
        "required": ["วันที่", "รายการ", "ถอน (Withdrawal)", "ฝาก (Deposit)", "เลขที่อ้างอิง", "ช่องทาง"],
        "date": ["วันที่"], "number": ["ถอน (Withdrawal)", "ฝาก (Deposit)"], "id": [],
    },
    "Daily_Statement": {
        "required": ["entry_id", "วันที่บันทึก", "รายการ", "รับ (Receipt)", "จ่าย (Payment)", "คู่ค้า/ผู้เกี่ยวข้อง"],
        "date": ["วันที่บันทึก"], "number": ["รับ (Receipt)", "จ่าย (Payment)"], "id": ["entry_id"],
    },
    "Transfer_Slips": {
        "required": ["slip_id", "วันที่ (ค.ศ.)", "เลขที่อ้างอิง", "จำนวนเงิน", "ค่าธรรมเนียม", "ผู้รับ"],
        "date": ["วันที่ (ค.ศ.)"], "number": ["จำนวนเงิน", "ค่าธรรมเนียม"], "id": ["slip_id"],
    },
}
SECRET_SHEETS = {"answer_key", "agent_scoring"}


def _closest(name, candidates):
    """ข้อเสนอคอลัมน์/ชีตที่น่าจะตรง: ชื่อที่ครอบกัน หรือคล้ายกันมาก (เป็นข้อเสนอเท่านั้น)"""
    for c in candidates:
        if c and (c in name or name in c):
            return c
    m = difflib.get_close_matches(name, candidates, n=1, cutoff=0.5)
    return m[0] if m else None


def _num(v):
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


def check_statement_template(filename: str) -> dict:
    """ตรวจว่าไฟล์ .xlsx ตรง template Bank_Statement / Daily_Statement / Transfer_Slips หรือไม่ ก่อนกระทบยอด

    ตรวจชื่อชีต คอลัมน์ที่จำเป็น ชนิดข้อมูล (วันที่/ตัวเลข) รหัสซ้ำ และช่องว่าง
    ไม่แก้ไฟล์ ไม่เดาว่าคอลัมน์ไหนตรงกับคอลัมน์ไหน และไม่เปิดชีตเฉลย (Answer_Key)

    Args:
        filename: ชื่อไฟล์ .xlsx ในโฟลเดอร์ data

    Returns:
        dict: ready (พร้อมกระทบยอดหรือไม่), ผลตรวจรายชีต, ปัญหา และคอลัมน์ที่น่าจะตรงกัน (เป็นข้อเสนอให้คนยืนยัน)
    """
    path = (DATA_DIR / filename).resolve()
    if path.parent != DATA_DIR.resolve() or path.suffix.lower() != ".xlsx":
        return {"status": "error", "message": "ใช้ได้เฉพาะไฟล์ .xlsx ในโฟลเดอร์ data"}
    if not path.exists():
        return {"status": "error", "message": f"ไม่พบไฟล์ {filename}"}
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        return {"status": "error", "message": f"เปิดไฟล์ไม่ได้: {str(e)[:150]}"}

    names = wb.sheetnames
    by_norm = {n.strip().lower(): n for n in names}
    ignored = [n for n in names if n.strip().lower() in SECRET_SHEETS]
    others = [n for n in names if n not in TEMPLATE and n not in ignored]
    sheets, problems = {}, []

    for sname, spec in TEMPLATE.items():
        actual = by_norm.get(sname.lower())
        if actual is None:
            problems.append({"sheet": sname, "severity": "high", "issue": "ไม่พบชีตที่ต้องใช้",
                             "suggest_sheet": _closest(sname, others)})
            sheets[sname] = {"found": False}
            continue
        rows = [list(r) for r in wb[actual].iter_rows(values_only=True)]
        rows = [r for r in rows if any(c not in (None, "") for c in r)]
        if len(rows) < 2:
            problems.append({"sheet": sname, "severity": "high", "issue": "ชีตไม่มีข้อมูล"})
            sheets[sname] = {"found": True, "data_rows": 0}
            continue
        header = [str(h).strip() if h is not None else "" for h in rows[0]]
        data = rows[1:]
        info = {"found": True, "actual_name": actual, "data_rows": len(data), "missing_columns": []}
        for col in spec["required"]:
            if col not in header:
                sug = _closest(col, header)
                info["missing_columns"].append({"column": col, "suggest": sug})
                problems.append({"sheet": sname, "severity": "high", "issue": f"ขาดคอลัมน์ {col}",
                                 "suggest_column": sug})
        idx = {h: i for i, h in enumerate(header)}
        for col in spec["date"]:
            if col in idx:
                bad = [i for i, r in enumerate(data, 1)
                       if idx[col] < len(r) and not isinstance(r[idx[col]], (dt.date, dt.datetime))]
                if bad:
                    problems.append({"sheet": sname, "severity": "high", "column": col,
                                     "issue": f"วันที่ไม่ใช่ชนิดวันที่ {len(bad)} แถว", "rows": bad[:10]})
        for col in spec["number"]:
            if col in idx:
                vals = [r[idx[col]] if idx[col] < len(r) else None for r in data]
                bad = [i for i, v in enumerate(vals, 1) if v not in (None, "", "-") and _num(v) is None]
                if bad:
                    problems.append({"sheet": sname, "severity": "high", "column": col,
                                     "issue": f"ตัวเลขมีข้อความปน {len(bad)} แถว", "rows": bad[:10]})
        for col in spec["id"]:
            if col in idx:
                vals = [r[idx[col]] for r in data if idx[col] < len(r) and r[idx[col]] not in (None, "")]
                dup = [v for v, n in Counter(vals).items() if n > 1]
                if dup:
                    problems.append({"sheet": sname, "severity": "medium", "column": col,
                                     "issue": f"รหัสซ้ำ {len(dup)} ค่า", "examples": [str(d) for d in dup[:5]]})
        sheets[sname] = info
    wb.close()

    high = [p for p in problems if p["severity"] == "high"]
    return {"status": "success", "file": filename, "ready": not high, "sheets": sheets,
            "ignored_sheets": [f"{n} (ไม่เปิดอ่าน)" for n in ignored], "other_sheets": others,
            "problem_count": len(problems), "problems": problems[:40],
            "note": "suggest_* เป็นข้อเสนอเท่านั้น ต้องให้ผู้ใช้ยืนยันก่อนใช้ ห้ามจับคู่คอลัมน์เอง"}