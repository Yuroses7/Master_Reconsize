# ruff: noqa
# Copyright 2026 Google LLC
#
# Licensed under the Apache License, Version 2.0 (the "License");
# you may not use this file except in compliance with the License.
# You may obtain a copy of the License at
#
#     https://www.apache.org/licenses/LICENSE-2.0
#
# Unless required by applicable law or agreed to in writing, software
# distributed under the License is distributed on an "AS IS" BASIS,
# WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
# See the License for the specific language governing permissions and
# limitations under the License.

import csv
import re
import statistics
import io

from openpyxl import Workbook
from google.adk.tools.tool_context import ToolContext
from collections import Counter
from pathlib import Path
import datetime as dt
from itertools import combinations
from openpyxl import load_workbook
from google.adk.agents import Agent
from google.adk.apps import App
from google.adk.models import Gemini
from google.genai import types
import json
import os
import urllib.request
from .knowledge_tools import get_data_dictionary, load_rules   # หรือ from knowledge_tools import ... ถ้าไม่ใช่ package
from .cleaner import clean_dataset
from .finance_dataset_reconcile import (
    reconcile_finance_datasets,
    export_finance_reconciliation_report,
)
from .knowledge_tools import get_data_dictionary, load_rules
from .rule_tools import list_pending_rules, approve_rules, reject_rules
from .rule_learner import rule_learner
from .relationship_agent import relationship_agent
from google.adk.tools.mcp_tool import McpToolset
from google.adk.tools.mcp_tool.mcp_session_manager import StdioConnectionParams
from mcp import StdioServerParameters
from google.adk.tools.mcp_tool.mcp_session_manager import (
    StdioConnectionParams,
    StreamableHTTPConnectionParams,
)
from .combined_report import export_combined_report
from .export_clean import export_clean_data
from .statement_check import check_statement_template
from .statement_normalize import propose_statement_mapping, normalize_statement
from .statement_reconcile import reconcile_statements, reconcile_full, build_report_workbook
MODEL = "gemini-flash-lite-latest"
DATA_DIR = Path(__file__).parent / "data"
CLEAN_DIR = Path(__file__).resolve().parent.parent / "output" / "clean"

CF_URL = os.environ.get("CLOUDFLARE_MCP_URL")
CF_TOKEN = os.environ.get("CLOUDFLARE_MCP_TOKEN")

cloudflare_mcp = None
if CF_URL:
    cloudflare_mcp = McpToolset(
        connection_params=StreamableHTTPConnectionParams(
            url=CF_URL,
            headers={"Authorization": f"Bearer {CF_TOKEN}"} if CF_TOKEN else None,
        ),
    )

finance_files_mcp = McpToolset(
    connection_params=StdioConnectionParams(
        server_params=StdioServerParameters(
            command="npx.cmd",
            args=["-y", "@modelcontextprotocol/server-filesystem", str(CLEAN_DIR)],
        ),
        timeout=60,
    ),
    tool_filter=["list_directory"],
)
DATA_EXTS = {".csv", ".xlsx"}


def list_data_files() -> dict:
    """แสดงรายชื่อไฟล์ข้อมูล (.xlsx และ .csv) ในโฟลเดอร์ data ที่ตรวจได้"""
    if not DATA_DIR.exists():
        return {"status": "error", "message": "ไม่พบโฟลเดอร์ data"}
    files = sorted(p.name for p in DATA_DIR.iterdir() if p.suffix.lower() in DATA_EXTS)
    return {"status": "success", "files": files}


def _load_rows(path, sheet):
    if path.suffix.lower() == ".csv":
        with open(path, newline="", encoding="utf-8-sig") as f:
            return "(csv)", [list(r) for r in csv.reader(f)], []
    wb = load_workbook(path, read_only=True, data_only=True)
    names = wb.sheetnames
    ws = wb[sheet] if sheet else wb.worksheets[0]
    data = [list(r) for r in ws.iter_rows(values_only=True)]
    title = ws.title
    wb.close()
    return title, data, names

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


def check_data_file(filename: str, sheet: str = "") -> dict:
    """ตรวจคุณภาพข้อมูลทั่วไปของไฟล์ Excel/CSV: ช่องว่าง แถวซ้ำ รหัสซ้ำ ตัวเลขผิดปกติ

    Args:
        filename: ชื่อไฟล์ในโฟลเดอร์ data เช่น finance_mock_data_Oct2026.xlsx
        sheet: ชื่อชีต (ไม่ระบุ = ชีตแรก)

    Returns:
        dict: จำนวนแถว คอลัมน์ และรายการปัญหาพร้อมเลขแถว (ไม่รวมค่าในเซลล์)
    """
    if sheet.strip().lower() in {"answer_key", "agent_scoring"}:
        return {"status": "error", "message": "ชีตนี้เป็นเฉลย ไม่อนุญาตให้ agent อ่าน"}
    path = (DATA_DIR / filename).resolve()
    if path.parent != DATA_DIR.resolve() or path.suffix.lower() not in DATA_EXTS:
        return {"status": "error", "message": "ใช้ได้เฉพาะ .xlsx หรือ .csv ในโฟลเดอร์ data"}
    if not path.exists():
        return {"status": "error", "message": f"ไม่พบไฟล์ {filename}"}
    try:
        sheet_name, data, sheets = _load_rows(path, sheet or None)
    except KeyError:
        return {"status": "error", "message": f"ไม่พบชีต '{sheet}'"}

    data = [r for r in data if any(c not in (None, "") for c in r)]
    if len(data) < 2:
        return {"status": "error", "message": "ไฟล์ไม่มีข้อมูล"}
    header = [str(h).strip() if h not in (None, "") else f"col{i+1}" for i, h in enumerate(data[0])]
    rows = data[1:]  # เลขแถวด้านล่างนับจากแถวข้อมูลแรก = 1 (ไม่นับแถวว่าง)
    issues = []

    seen = {}
    for i, r in enumerate(rows, start=1):
        key = tuple(r)
        if key in seen:
            issues.append({"severity": "medium", "issue": f"แถวข้อมูลซ้ำทั้งแถว: แถว {i} ซ้ำกับแถว {seen[key]}"})
        else:
            seen[key] = i

    for c, name in enumerate(header):
        col = [r[c] if c < len(r) else None for r in rows]
        filled = [(i, v) for i, v in enumerate(col, start=1) if v not in (None, "")]

        blanks = [i for i, v in enumerate(col, start=1) if v in (None, "")]
        if blanks:
            issues.append({"column": name, "severity": "medium",
                           "issue": f"มีช่องว่าง {len(blanks)} แถว", "rows": blanks[:10]})

        nums = [(i, _to_number(v)) for i, v in filled]
        numeric = [(i, n) for i, n in nums if n is not None]
        if filled and len(numeric) >= 0.8 * len(filled):
            text_rows = [i for i, n in nums if n is None]
            if text_rows:
                issues.append({"column": name, "severity": "high",
                               "issue": "คอลัมน์ตัวเลขแต่มีข้อความปนอยู่", "rows": text_rows[:10]})
            neg = [i for i, n in numeric if n < 0]
            if neg:
                issues.append({"column": name, "severity": "low",
                               "issue": f"มีค่าติดลบ {len(neg)} แถว (ตรวจว่าตั้งใจหรือไม่)", "rows": neg[:10]})
            vals = [n for _, n in numeric]
            if len(vals) >= 10:
                m, s = statistics.mean(vals), statistics.pstdev(vals)
                out = [i for i, n in numeric if s > 0 and abs(n - m) > 4 * s]
                if out:
                    issues.append({"column": name, "severity": "medium",
                                   "issue": f"ค่าสูง/ต่ำผิดปกติ {len(out)} แถว", "rows": out[:10]})

        tokens = set(re.split(r"[^a-z0-9ก-๙]+", name.lower()))
        if tokens & {"id", "no", "code", "number"} or "รหัส" in name or "เลขที่" in name:
            dup_values = [v for v, n in Counter(v for _, v in filled).items() if n > 1]
            if dup_values:
                issues.append({"column": name, "severity": "high",
                               "issue": f"ค่าซ้ำในคอลัมน์รหัส {len(dup_values)} ค่า"})

    return {"status": "success", "file": filename, "sheet": sheet_name, "all_sheets": sheets,
            "data_rows": len(rows), "columns": header,
            "issue_count": len(issues), "issues": issues[:40]}


async def export_reconcile_report(
    filename: str,
    tool_context: ToolContext,
) -> dict:
    """สร้างรายงานกระทบยอด Excel (Summary, Row_Match, Exceptions, In_Out) และบันทึกเป็น ADK artifact

    Args:
        filename: ชื่อไฟล์ .xlsx ในโฟลเดอร์ data
        tool_context: ADK context สำหรับบันทึกไฟล์ให้ผู้ใช้ดาวน์โหลด
    """
    result = reconcile_full(filename)
    if result.get("status") != "success":
        return result

    buffer = io.BytesIO()
    build_report_workbook(result).save(buffer)

    report_name = f"reconcile_{Path(filename).stem}.xlsx"
    artifact = types.Part.from_bytes(
        data=buffer.getvalue(),
        mime_type=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
    )
    version = await tool_context.save_artifact(
        filename=report_name,
        artifact=artifact,
    )

    return {
        "status": "success",
        "message": "สร้างรายงาน Excel แล้ว",
        "artifact": report_name,
        "version": version,
        "exception_count": len(result["exceptions"]),
        "row_count": len(result["rows"]),
    }


statement_check_agent = Agent(
    name="statement_check_agent",
    model=Gemini(model=MODEL, retry_options=types.HttpRetryOptions(attempts=2, initial_delay=2, max_delay=20)),
    description=("ตรวจและกระทบยอดไฟล์ .xlsx แบบ Bank_Statement/Daily_Statement/Transfer_Slips "
                 "ใช้เมื่อผู้ใช้ส่งไฟล์มาให้ตรวจหรือกระทบยอดตาม template"),
    instruction=(
        "You check Bank/Daily/Slips workbooks. Reply in the user's language (Thai if the user writes Thai). "
        "Steps: (1) if no filename is given, call list_data_files and ask which file. "
        "(2) call check_statement_template. If ready=false, report the problems and any suggest_* "
        "values as suggestions only, ask the user to confirm or fix the file, and STOP. "
        "(3) if ready=true, call reconcile_statements and report only returned values: category_counts, direction_totals (money in / money out: Bank vs Daily, plus slips), coverage and exceptions. If any coverage value is not n/n, say some rows were not counted. "
        "(4) when asked for a report, call export_reconcile_report and give the artifact filename; the Excel has sheets Summary, Row_Match (every row matched Bank vs Daily vs slip), Exceptions and In_Out. "
        "Never open or mention the Answer_Key sheet. Never guess column mappings, never change "
        "or infer IDs or amounts. If a result has many exceptions, report counts first and offer the Excel."
    ),
    tools=[list_data_files, check_statement_template, reconcile_statements, export_reconcile_report],
)

OUTPUT_DIR = Path(__file__).resolve().parent.parent / "output"


def save_report_to_disk(filename: str) -> dict:
    """บันทึกรายงานกระทบยอดเป็นไฟล์ Excel ในโฟลเดอร์ output ของโปรเจกต์ (ไม่ต้องใช้ Google)

    Args:
        filename: ชื่อไฟล์ .xlsx ในโฟลเดอร์ data
    """
    rows = prepare_sheet_rows(filename)
    if rows.get("status") != "success":
        return rows
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    for r in rows["summary_values"]:
        ws.append(r)
    ex = wb.create_sheet("Exceptions")
    for r in rows["exceptions_values"]:
        ex.append(r)
    for sheet in wb.worksheets:
        sheet.freeze_panes = "A2"
        for col in sheet.columns:
            width = max(len(str(c.value or "")) for c in col) + 2
            sheet.column_dimensions[col[0].column_letter].width = min(width, 55)
    OUTPUT_DIR.mkdir(exist_ok=True)
    out = OUTPUT_DIR / f"reconcile_{Path(filename).stem}_{dt.date.today().isoformat()}.xlsx"
    wb.save(out)
    return {"status": "success", "path": str(out), "exception_count": rows["exception_count"]}


def prepare_sheet_rows(filename: str) -> dict:
    """เตรียมผลกระทบยอดเป็นแถวพร้อมเขียนลง Google Sheets (ใช้คู่กับ tools ของ Sheets)

    Args:
        filename: ชื่อไฟล์ .xlsx ในโฟลเดอร์ data

    Returns:
        dict: create_body สำหรับสร้างสเปรดชีต ช่วงเซลล์ และค่าของชีต Summary กับ Exceptions
    """
    result = reconcile_statements(filename)
    if result.get("status") != "success":
        return result

    def cell(v):
        if v is None:
            return ""
        return v if isinstance(v, (int, float, str)) else str(v)

    t = result["totals"]
    summary = [["รายการ", "จำนวน"],
               ["ไฟล์ต้นทาง", result["file"]],
               ["รายการใน Bank", t["bank_transactions"]],
               ["รายการใน Daily", t["ledger_entries"]],
               ["สลิปโอนเงิน", t["slips"]],
               ["", ""],
               ["ประเภท", "จำนวน"]]
    summary += [[k, v] for k, v in sorted(result["category_counts"].items())]

    columns = ["category", "bank_ref", "ledger_id", "slip_id", "date",
               "bank_amount", "ledger_amount", "slip_amount", "note"]
    exceptions = [columns] + [[cell(e.get(c)) for c in columns] for e in result["exceptions"]]

    title = f"Reconcile_{Path(filename).stem}_{dt.date.today().isoformat()}"
    return {"status": "success", "title": title,
            "create_body": {"properties": {"title": title},
                            "sheets": [{"properties": {"title": "Summary"}},
                                       {"properties": {"title": "Exceptions"}}]},
            "summary_range": "Summary!A1", "summary_values": summary,
            "exceptions_range": "Exceptions!A1", "exceptions_values": exceptions,
            "exception_count": len(result["exceptions"])}


def send_report_to_sheet_webhook(filename: str) -> dict:
    """ส่งผลกระทบยอดไปเขียนลง Google Sheet ผ่าน Apps Script web app (ไม่ต้องใช้ OAuth/Cloud billing)

    Args:
        filename: ชื่อไฟล์ .xlsx ในโฟลเดอร์ data
    """
    url = os.environ.get("SHEETS_WEBHOOK_URL")
    token = os.environ.get("SHEETS_WEBHOOK_TOKEN")
    if not url or not token:
        return {"status": "error", "message": "ยังไม่ได้ตั้ง SHEETS_WEBHOOK_URL และ SHEETS_WEBHOOK_TOKEN"}
    rows = prepare_sheet_rows(filename)
    if rows.get("status") != "success":
        return rows
    stamp = dt.date.today().isoformat()
    payload = {"token": token,
               "tabs": {f"Summary_{stamp}": rows["summary_values"],
                        f"Exceptions_{stamp}": rows["exceptions_values"]}}
    req = urllib.request.Request(url, data=json.dumps(payload).encode("utf-8"),
                                 headers={"Content-Type": "application/json"}, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except Exception as e:
        return {"status": "error", "message": str(e)[:200]}

finance_reconciliation_agent = Agent(
    name="finance_reconciliation_agent",
    model=Gemini(
        model=MODEL,
        retry_options=types.HttpRetryOptions(
            attempts=2,
            initial_delay=2,
            max_delay=20,
        ),
    ),
    instruction=(
        "You review the five cleaned finance CSV datasets. "
        "When asked to reconcile them, call reconcile_finance_datasets "
        "and report only the returned results. "
        "The mock v2 rules: for CREDIT_CARD accounts statement_balance is compared with the sum of POSTED amount_thb for the same account and calendar month; for NANO_LOAN and PERSONAL_LOAN accounts there are no transactions, so the bill is checked for a consistent installment. Report each row's product_type and rule."
        "Never change or infer IDs or amounts. Keep orphan, REVIEW, and FAIL "
        "records visible. When asked for a downloadable report, call "
        "export_finance_reconciliation_report and provide its artifact filename."
        "If the result has truncated=true, say the lists are samples, report the counts, and offer the Excel report for full detail."
    ),
    tools=[
        reconcile_finance_datasets,
        export_finance_reconciliation_report,
    ],
)

root_agent = Agent(
    # Keep in sync with agents-cli-manifest.yaml (อย่าเปลี่ยนชื่อนี้)
    name="my_agent",
    model=Gemini(
        model=MODEL,
        retry_options=types.HttpRetryOptions(attempts=2, initial_delay=2, max_delay=20),
    ),
instruction=(
    "You are a bank reconciliation reviewer and data-cleaning coordinator. "
    "Reply in the user's language (Thai if the user writes Thai). "

    "RECONCILIATION ROUTING: For the five cleaned finance CSV datasets "
    "(customers, accounts, transactions, income_statements, billing), "
    "delegate to finance_reconciliation_agent. For an .xlsx workbook containing "
    "Bank_Statement, Daily_Statement, and Transfer_Slips, transfer to "
    "statement_check_agent (it validates the template before reconciling). "
    "Never open or mention the Answer_Key sheet. "
    "Report only tool results and do not invent data. "

    "DOWNLOAD ROUTING: A request to export or download the CLEANED data "
    "(clean data, ข้อมูลที่ clean แล้ว) -> call export_clean_data. "
    "Only when the user explicitly asks for a reconciliation (กระทบยอด) report for the "
    "five finance CSV datasets, delegate to finance_reconciliation_agent and have it "
    "call export_finance_reconciliation_report. For the Bank/Daily/Slips workbook, "
    "call export_reconcile_report with the filename. After a successful export, "
    "tell the user the returned artifact filename; report errors without claiming "
    "that a file was created. "
    

    "When the user asks to save the result as a file on this computer, call "
    "save_report_to_disk and report the returned path. When the user asks to send "
    "the result to Google Sheets, call send_report_to_sheet_webhook and report "
    "the returned URL; if it returns an error, report the error without claiming success. "

    "DATA CLEANING (customers, accounts, transactions, income_statements, billing): "
    "Before cleaning, call get_data_dictionary and load_rules. Then call clean_dataset. "
    "Report its row counts, flag counts, and unknown values. Never fix or judge data "
    "yourself. If unknown values remain, transfer to rule_learner to propose rules. "

    "RULE APPROVAL: show proposals with list_pending_rules. Call approve_rules or "
    "reject_rules only when the user explicitly asks, using the exact IDs they name. "
    "After approval, offer to run clean_dataset again. "
    
    "MCP FILE LISTING: When the user asks for filenames in the connected output/clean "
    "folder, you MUST call the MCP list_directory tool and return the filenames from "
    "its result. Do not merely explain the tool or ask the user to repeat the request. "
    "List filenames only; do not read file contents or access folders outside the MCP root. "
    "CLOUDFLARE MCP: when the user asks for server info, echo, or the mock pipeline "
    "summary, call get_server_info, echo, or get_mock_pipeline_summary from the "
    "Cloudflare MCP tools and report only what they return. If those tools are not "
    "available, say they are not connected; never invent results. "

    "RELATIONSHIP: for cross-table relationships, customer overview, or a "
    "relationship report/Excel, transfer to relationship_agent. "

    "EXPORT CLEAN DATA: when the user asks to export or download the cleaned data, "
    "call export_clean_data (after clean_dataset has run) and report the returned "
    "artifact filename and row counts. "

    "STATEMENT FILES: for an .xlsx workbook with Bank/Daily/Slips sheets, or when the user "
    "sends a file to check or reconcile, transfer to statement_check_agent. "

   """COMBINED REPORT:
    - ถ้าผู้ใช้ขอ "รายงานรวม" หรือ "Excel ไฟล์เดียวที่มีทั้งความสัมพันธ์ข้ามตารางและกระทบยอด"
      เรียก export_combined_report(statement_filename) แล้วบอกชื่อไฟล์ที่ได้
    - ถ้ายังไม่ได้ระบุชื่อไฟล์ ให้ถามชื่อไฟล์ก่อน
    - ถ้า tool ตอบ error (เช่น ยังไม่ได้ clean) ให้บอกตามจริงและหยุด ห้ามสร้างไฟล์เอง
    - "ส่งออกข้อมูลที่ clean แล้ว" ใช้ export_clean_data ไม่ใช่ tool นี้."""

    """FLEXIBLE INPUT:
    - ถ้าไฟล์ไม่ตรง template (check_statement_template ได้ ready=false) ให้เรียก propose_statement_mapping
    แล้วแสดงตารางจับคู่ (ชีต/คอลัมน์ต้นทาง → คอลัมน์มาตรฐาน + ความมั่นใจ) และคำเตือนทั้งหมด
    - ถ้า status=blocked ให้หยุดและแจ้งว่าขาดอะไร ห้ามเดา ห้ามเติมข้อมูล
    - เรียก normalize_statement(confirm=True) เฉพาะเมื่อผู้ใช้ยืนยันแล้วเท่านั้น
    ถ้าผู้ใช้แก้การจับคู่ ส่ง overrides_json ตามที่ผู้ใช้บอก
    - รูปแบบที่เคยยืนยัน (known_format=true) แปลงได้เลย
    - แปลงเสร็จ ให้ใช้ไฟล์ std_... ใน reconcile_statements และ export_reconcile_report
    - แจ้ง row_issues ให้ผู้ใช้ทราบก่อนสรุปผลกระทบยอดเสมอ
    - ไม่เปิด Answer_Key."""
),
sub_agents=[
    rule_learner,
    finance_reconciliation_agent,
    relationship_agent,
    statement_check_agent,
],
tools=[
    list_data_files,
    reconcile_statements,
    export_reconcile_report,
    check_data_file,
    save_report_to_disk,
    send_report_to_sheet_webhook,   
    get_data_dictionary,
    load_rules,
    clean_dataset,
    list_pending_rules,
    export_clean_data,
    approve_rules,
    reject_rules,
    export_combined_report,
    finance_files_mcp,
    *([cloudflare_mcp] if cloudflare_mcp else []), 
    propose_statement_mapping, normalize_statement,
],
)
app = App(
    root_agent=root_agent,
    name="app",
)