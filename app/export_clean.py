"""tool export_clean_data: รวมผล clean ทั้ง 5 ชุด + flags เป็น Excel ไฟล์เดียวให้ดาวน์โหลด
อ่านจาก output/clean (ที่ clean_dataset สร้าง) ไม่แก้ข้อมูล ไม่เรียกโมเดล
"""
import csv
import datetime as dt
import io
import json
from collections import Counter
from pathlib import Path

from google.adk.tools.tool_context import ToolContext
from google.genai import types
from openpyxl import Workbook
from openpyxl.styles import Font

try:
    from . import cleaner
except ImportError:
    import cleaner

EXPORT_DIR = cleaner.OUT_DIR.parent / "export"
DATASETS = ["customers", "accounts", "transactions", "income_statements", "billing"]
# คอลัมน์ตัวเลข: แปลงเป็นตัวเลขใน Excel (รหัส เบอร์โทร เลขบัตร ฯลฯ คงเป็นข้อความเพื่อไม่ให้เลข 0 นำหน้าหาย)
NUMERIC = {"amount", "amount_thb", "credit_limit_or_loan_amount", "term_months", "declared_monthly_income",
           "gross_income", "deductions", "net_income", "statement_balance", "min_payment_due", "payment_amount"}
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _read_csv(path):
    with open(path, newline="", encoding="utf-8-sig") as f:
        r = csv.reader(f)
        header = next(r, [])
        return header, list(r)


def _cell(col, v):
    if v == "":
        return None
    if col in NUMERIC:
        try:
            return float(v) if "." in v else int(v)
        except ValueError:
            return v
    return v


def build_clean_workbook(clean_dir=None):
    clean_dir = Path(clean_dir or cleaner.OUT_DIR)
    missing = [n for n in DATASETS if not (clean_dir / f"clean_{n}.csv").exists()]
    if missing:
        return None, {"status": "error", "message": f"ยังไม่มีไฟล์ clean: {missing} ให้รัน clean_dataset ก่อน"}
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    summary.append(["ชุดข้อมูล", "แถวหลัง clean"])
    sheets, rows_count = [], {}
    for n in DATASETS:
        header, rows = _read_csv(clean_dir / f"clean_{n}.csv")
        rows_count[n] = len(rows)
        summary.append([n, len(rows)])
        sheets.append((n, header, rows))
    flag_path = clean_dir / "flags.csv"
    fh, frows = _read_csv(flag_path) if flag_path.exists() else (["dataset", "row_key", "field", "flag", "action", "detail"], [])
    summary.append([])
    summary.append(["action", "จำนวน"])
    for k, v in sorted(Counter(r[fh.index("action")] for r in frows).items()):
        summary.append([k, v])
    summary.append([])
    summary.append(["flag", "จำนวน"])
    for k, v in sorted(Counter(r[fh.index("flag")] for r in frows).items()):
        summary.append([k, v])
    unk = clean_dir / "unknown_values.json"
    if unk.exists():
        try:
            data = json.loads(unk.read_text(encoding="utf-8") or "{}")
            summary.append([])
            summary.append(["unknown (ยังไม่มีกฎ)", "จำนวนค่า"])
            for k, items in data.items():
                summary.append([k, len(items)])
        except json.JSONDecodeError:
            pass
    summary.append([])
    summary.append(["หมายเหตุ", "DROPPED = แถวซ้ำที่ถูกลบเท่านั้น ทุกการแก้และธงเตือนดูในชีต Flags"])
    for n, header, rows in sheets:
        ws = wb.create_sheet(n)
        ws.append(header)
        for r in rows:
            ws.append([_cell(h, v) for h, v in zip(header, r)])
    ws = wb.create_sheet("Flags")
    ws.append(fh)
    for r in frows:
        ws.append(r)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2" if ws.title != "Summary" else None
        for c in ws[1]:
            c.font = Font(bold=True)
        for col in ws.columns:
            w = max((len(str(c.value or "")) for c in col[:200]), default=8) + 2
            ws.column_dimensions[col[0].column_letter].width = min(w, 45)
    return wb, {"rows": rows_count, "flag_rows": len(frows)}


async def export_clean_data(tool_context: ToolContext) -> dict:
    """รวมข้อมูลที่ clean แล้วทั้ง 5 ชุดและบันทึกธง (flags) เป็นไฟล์ Excel ไฟล์เดียวให้ดาวน์โหลด

    ต้องรัน clean_dataset มาก่อน (อ่านจาก output/clean) ไม่แก้หรือคำนวณข้อมูลเอง
    Args:
        tool_context: ADK context สำหรับบันทึกไฟล์เป็น artifact
    """
    wb, info = build_clean_workbook()
    if wb is None:
        return info
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    name = f"ktc_clean_data_{dt.date.today().isoformat()}.xlsx"
    path = EXPORT_DIR / name
    try:
        wb.save(path)
    except PermissionError:
        name = f"ktc_clean_data_{dt.datetime.now():%Y-%m-%d_%H%M%S}.xlsx"
        path = EXPORT_DIR / name
        wb.save(path)
    out = {"status": "success", "artifact": name, "saved_path": str(path), **info}
    try:
        buf = io.BytesIO()
        wb.save(buf)
        out["version"] = await tool_context.save_artifact(
            filename=name, artifact=types.Part.from_bytes(data=buf.getvalue(), mime_type=XLSX_MIME))
    except Exception as e:  # noqa: BLE001
        out["artifact_note"] = f"บันทึกเป็น artifact ไม่สำเร็จ ({str(e)[:120]}) แต่ไฟล์อยู่ที่ saved_path"
    return out