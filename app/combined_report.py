"""รวมรายงาน 2 ชุดเป็น Excel ไฟล์เดียว
  - ส่วน REL_: รายงานความสัมพันธ์ข้ามตาราง (relationship.build_workbook)
  - ส่วน REC_: รายงานกระทบยอด Bank/Daily/Slips (statement_reconcile.build_report_workbook)
ชีตทั้งหมดถูกใส่คำนำหน้าเพื่อกันชื่อซ้ำ (Summary, Exceptions) และมีชีต Overview เป็นสารบัญ
สองส่วนเป็นข้อมูลคนละชุดกัน ไม่ได้ join กันด้วย key ใด ๆ
"""
import datetime as dt
import io
from copy import copy
from pathlib import Path

from google.adk.tools.tool_context import ToolContext
from google.genai import types
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

try:
    from .relationship import analyze_full, build_workbook as build_relationship_workbook
    from .statement_reconcile import reconcile_full, build_report_workbook
    from . import cleaner
except ImportError:
    from relationship import analyze_full, build_workbook as build_relationship_workbook
    from statement_reconcile import reconcile_full, build_report_workbook
    import cleaner

COMBINED_DIR = cleaner.OUT_DIR.parent / "combined"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
HEAD = PatternFill("solid", fgColor="1F4E78")


def _copy_sheet(src, dst):
    """คัดลอกค่า รูปแบบ ความกว้าง freeze และ filter จากชีตหนึ่งไปอีกชีต (ข้ามไฟล์ได้)"""
    for row in src.iter_rows():
        for c in row:
            n = dst.cell(row=c.row, column=c.column, value=c.value)
            if c.has_style:
                n.font, n.fill, n.border = copy(c.font), copy(c.fill), copy(c.border)
                n.alignment, n.number_format = copy(c.alignment), c.number_format
    for key, dim in src.column_dimensions.items():
        dst.column_dimensions[key].width = dim.width
    for key, dim in src.row_dimensions.items():
        if dim.height:
            dst.row_dimensions[key].height = dim.height
    dst.freeze_panes = src.freeze_panes
    if src.auto_filter and src.auto_filter.ref:
        dst.auto_filter.ref = src.auto_filter.ref
    for rng in src.merged_cells.ranges:
        dst.merge_cells(str(rng))


def merge_workbooks(parts, notes=None):
    """parts = [(prefix, workbook, คำอธิบายส่วน)]  คืน Workbook ใหม่ที่มี Overview + ทุกชีตพร้อมคำนำหน้า"""
    out = Workbook()
    ov = out.active
    ov.title = "Overview"
    ov.append(["ส่วน", "ชีต", "จำนวนแถวข้อมูล", "คำอธิบาย"])
    ov.append([])  # แถวว่างไว้ แล้วเติมหลังคัดลอกชีต
    ov.delete_rows(2)
    used = {"Overview"}
    for prefix, wb, desc in parts:
        for ws in wb.worksheets:
            title = f"{prefix}{ws.title}"[:31]
            if title in used:
                raise ValueError(f"ชื่อชีตซ้ำ: {title}")
            used.add(title)
            new = out.create_sheet(title)
            _copy_sheet(ws, new)
            r = ov.max_row + 1
            ov.append([desc if ws is wb.worksheets[0] else None, title, max(ws.max_row - 1, 0), None])
            ov.cell(row=r, column=2).hyperlink = f"#'{title}'!A1"
            ov.cell(row=r, column=2).font = Font(color="0563C1", underline="single")
    ov.append([])
    ov.append(["สร้างเมื่อ", dt.datetime.now().strftime("%Y-%m-%d %H:%M")])
    for n in notes or []:
        ov.append(["หมายเหตุ", n])
    for c in ov[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HEAD
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ov.column_dimensions["A"].width = 38
    ov.column_dimensions["B"].width = 34
    ov.column_dimensions["C"].width = 16
    ov.column_dimensions["D"].width = 20
    ov.freeze_panes = "A2"
    return out


def build_combined_workbook(statement_filename):
    """สร้าง Workbook รวม คืน (wb, info) หรือ (None, error dict) ถ้าส่วนใดส่วนหนึ่งสร้างไม่ได้"""
    try:
        rel = analyze_full()
    except FileNotFoundError as e:
        return None, {"status": "error", "message": f"ไม่พบไฟล์ clean: {e.filename} ให้รัน clean_dataset ก่อน"}
    if rel.get("status") != "success":
        return None, rel
    rec = reconcile_full(statement_filename)
    if rec.get("status") != "success":
        return None, rec
    parts = [
        ("REL_", build_relationship_workbook(rel), "รายงานความสัมพันธ์ข้ามตาราง (ข้อมูลลูกค้า/บัญชี/ธุรกรรม/รายได้/บิล)"),
        ("REC_", build_report_workbook(rec), f"รายงานกระทบยอด Bank/Daily/Slips จากไฟล์ {statement_filename}"),
    ]
    notes = ["สองส่วนเป็นข้อมูลคนละชุด ไม่ได้เชื่อมกันด้วย key ใด ๆ รวมไว้ในไฟล์เดียวเพื่อความสะดวกเท่านั้น",
             "ตัวเลขในไฟล์คำนวณโดยโค้ด ไม่ได้ผ่านโมเดล"]
    info = {"relationship_finding_counts": rel["summary"]["finding_counts"],
            "reconcile_category_counts": rec["category_counts"],
            "reconcile_coverage": rec["coverage"]}
    return merge_workbooks(parts, notes), info


async def export_combined_report(statement_filename: str, tool_context: ToolContext) -> dict:
    """สร้างรายงาน Excel ไฟล์เดียวที่รวมรายงานความสัมพันธ์ข้ามตาราง (REL_*) กับรายงานกระทบยอด Bank/Daily/Slips (REC_*)

    ต้องรัน clean_dataset มาก่อน และไฟล์ .xlsx ของ Bank/Daily/Slips ต้องอยู่ในโฟลเดอร์ data
    ถ้าส่วนใดสร้างไม่ได้ จะคืน error โดยไม่สร้างไฟล์ ห้ามอ้างว่าสร้างไฟล์แล้วเมื่อได้ error

    Args:
        statement_filename: ชื่อไฟล์ .xlsx ของ Bank/Daily/Slips ในโฟลเดอร์ data
        tool_context: ADK context สำหรับบันทึกไฟล์ให้ดาวน์โหลด
    """
    wb, info = build_combined_workbook(statement_filename)
    if wb is None:
        return info
    COMBINED_DIR.mkdir(parents=True, exist_ok=True)
    name = f"ktc_combined_report_{dt.date.today().isoformat()}.xlsx"
    path = COMBINED_DIR / name
    try:
        wb.save(path)
    except PermissionError:
        name = f"ktc_combined_report_{dt.datetime.now():%Y-%m-%d_%H%M%S}.xlsx"
        path = COMBINED_DIR / name
        wb.save(path)
    out = {"status": "success", "message": "สร้างรายงานรวมแล้ว", "artifact": name,
           "saved_path": str(path), "sheets": wb.sheetnames, **info}
    try:
        buf = io.BytesIO()
        wb.save(buf)
        out["version"] = await tool_context.save_artifact(
            filename=name, artifact=types.Part.from_bytes(data=buf.getvalue(), mime_type=XLSX_MIME))
    except Exception as e:  # noqa: BLE001
        out["artifact_note"] = f"บันทึกเป็น artifact ไม่สำเร็จ ({str(e)[:120]}) แต่ไฟล์อยู่ที่ saved_path"
    return out
"""รวมรายงาน 2 ชุดเป็น Excel ไฟล์เดียว
  - ส่วน REL_: รายงานความสัมพันธ์ข้ามตาราง (relationship.build_workbook)
  - ส่วน REC_: รายงานกระทบยอด Bank/Daily/Slips (statement_reconcile.build_report_workbook)
ชีตทั้งหมดถูกใส่คำนำหน้าเพื่อกันชื่อซ้ำ (Summary, Exceptions) และมีชีต Overview เป็นสารบัญ
สองส่วนเป็นข้อมูลคนละชุดกัน ไม่ได้ join กันด้วย key ใด ๆ """
import datetime as dt
import io
from copy import copy
from pathlib import Path

from google.adk.tools.tool_context import ToolContext
from google.genai import types
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

try:
    from .relationship import analyze_full, build_workbook as build_relationship_workbook
    from .statement_reconcile import reconcile_full, build_report_workbook
    from . import cleaner
except ImportError:
    from relationship import analyze_full, build_workbook as build_relationship_workbook
    from statement_reconcile import reconcile_full, build_report_workbook
    import cleaner

COMBINED_DIR = cleaner.OUT_DIR.parent / "combined"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
HEAD = PatternFill("solid", fgColor="1F4E78")


def _copy_sheet(src, dst):
    """คัดลอกค่า รูปแบบ ความกว้าง freeze และ filter จากชีตหนึ่งไปอีกชีต (ข้ามไฟล์ได้)"""
    for row in src.iter_rows():
        for c in row:
            n = dst.cell(row=c.row, column=c.column, value=c.value)
            if c.has_style:
                n.font, n.fill, n.border = copy(c.font), copy(c.fill), copy(c.border)
                n.alignment, n.number_format = copy(c.alignment), c.number_format
    for key, dim in src.column_dimensions.items():
        dst.column_dimensions[key].width = dim.width
    for key, dim in src.row_dimensions.items():
        if dim.height:
            dst.row_dimensions[key].height = dim.height
    dst.freeze_panes = src.freeze_panes
    if src.auto_filter and src.auto_filter.ref:
        dst.auto_filter.ref = src.auto_filter.ref
    for rng in src.merged_cells.ranges:
        dst.merge_cells(str(rng))


def merge_workbooks(parts, notes=None):
    """parts = [(prefix, workbook, คำอธิบายส่วน)]  คืน Workbook ใหม่ที่มี Overview + ทุกชีตพร้อมคำนำหน้า"""
    out = Workbook()
    ov = out.active
    ov.title = "Overview"
    ov.append(["ส่วน", "ชีต", "จำนวนแถวข้อมูล", "คำอธิบาย"])
    ov.append([])  # แถวว่างไว้ แล้วเติมหลังคัดลอกชีต
    ov.delete_rows(2)
    used = {"Overview"}
    for prefix, wb, desc in parts:
        for ws in wb.worksheets:
            title = f"{prefix}{ws.title}"[:31]
            if title in used:
                raise ValueError(f"ชื่อชีตซ้ำ: {title}")
            used.add(title)
            new = out.create_sheet(title)
            _copy_sheet(ws, new)
            r = ov.max_row + 1
            ov.append([desc if ws is wb.worksheets[0] else None, title, max(ws.max_row - 1, 0), None])
            ov.cell(row=r, column=2).hyperlink = f"#'{title}'!A1"
            ov.cell(row=r, column=2).font = Font(color="0563C1", underline="single")
    ov.append([])
    ov.append(["สร้างเมื่อ", dt.datetime.now().strftime("%Y-%m-%d %H:%M")])
    for n in notes or []:
        ov.append(["หมายเหตุ", n])
    for c in ov[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HEAD
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ov.column_dimensions["A"].width = 38
    ov.column_dimensions["B"].width = 34
    ov.column_dimensions["C"].width = 16
    ov.column_dimensions["D"].width = 20
    ov.freeze_panes = "A2"
    return out


def build_combined_workbook(statement_filename):
    """สร้าง Workbook รวม คืน (wb, info) หรือ (None, error dict) ถ้าส่วนใดส่วนหนึ่งสร้างไม่ได้"""
    try:
        rel = analyze_full()
    except FileNotFoundError as e:
        return None, {"status": "error", "message": f"ไม่พบไฟล์ clean: {e.filename} ให้รัน clean_dataset ก่อน"}
    if rel.get("status") != "success":
        return None, rel
    rec = reconcile_full(statement_filename)
    if rec.get("status") != "success":
        return None, rec
    parts = [
        ("REL_", build_relationship_workbook(rel), "รายงานความสัมพันธ์ข้ามตาราง (ข้อมูลลูกค้า/บัญชี/ธุรกรรม/รายได้/บิล)"),
        ("REC_", build_report_workbook(rec), f"รายงานกระทบยอด Bank/Daily/Slips จากไฟล์ {statement_filename}"),
    ]
    notes = ["สองส่วนเป็นข้อมูลคนละชุด ไม่ได้เชื่อมกันด้วย key ใด ๆ รวมไว้ในไฟล์เดียวเพื่อความสะดวกเท่านั้น",
             "ตัวเลขในไฟล์คำนวณโดยโค้ด ไม่ได้ผ่านโมเดล"]
    info = {"relationship_finding_counts": rel["summary"]["finding_counts"],
            "reconcile_category_counts": rec["category_counts"],
            "reconcile_coverage": rec["coverage"]}
    return merge_workbooks(parts, notes), info


async def export_combined_report(statement_filename: str, tool_context: ToolContext) -> dict:
    """สร้างรายงาน Excel ไฟล์เดียวที่รวมรายงานความสัมพันธ์ข้ามตาราง (REL_*) กับรายงานกระทบยอด Bank/Daily/Slips (REC_*)

    ต้องรัน clean_dataset มาก่อน และไฟล์ .xlsx ของ Bank/Daily/Slips ต้องอยู่ในโฟลเดอร์ data
    ถ้าส่วนใดสร้างไม่ได้ จะคืน error โดยไม่สร้างไฟล์ ห้ามอ้างว่าสร้างไฟล์แล้วเมื่อได้ error

    Args:
        statement_filename: ชื่อไฟล์ .xlsx ของ Bank/Daily/Slips ในโฟลเดอร์ data
        tool_context: ADK context สำหรับบันทึกไฟล์ให้ดาวน์โหลด
    """
    wb, info = build_combined_workbook(statement_filename)
    if wb is None:
        return info
    COMBINED_DIR.mkdir(parents=True, exist_ok=True)
    name = f"ktc_combined_report_{dt.date.today().isoformat()}.xlsx"
    path = COMBINED_DIR / name
    try:
        wb.save(path)
    except PermissionError:
        name = f"ktc_combined_report_{dt.datetime.now():%Y-%m-%d_%H%M%S}.xlsx"
        path = COMBINED_DIR / name
        wb.save(path)
    out = {"status": "success", "message": "สร้างรายงานรวมแล้ว", "artifact": name,
           "saved_path": str(path), "sheets": wb.sheetnames, **info}
    try:
        buf = io.BytesIO()
        wb.save(buf)
        out["version"] = await tool_context.save_artifact(
            filename=name, artifact=types.Part.from_bytes(data=buf.getvalue(), mime_type=XLSX_MIME))
    except Exception as e:  # noqa: BLE001
        out["artifact_note"] = f"บันทึกเป็น artifact ไม่สำเร็จ ({str(e)[:120]}) แต่ไฟล์อยู่ที่ saved_path"
    return out