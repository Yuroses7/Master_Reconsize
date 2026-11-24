"""sub agent "relationship_agent": หาความสัมพันธ์ข้ามตาราง (R1-R3, FK, Customer_360) และสร้างรายงาน Excel
ใช้ร่วมกับ guards.py ที่คุณมีอยู่แล้ว (คุมขนาดคำขอและผลลัพธ์ tool)
"""
from google.adk.agents import Agent
from google.adk.models import Gemini
from google.genai import types

try:
    from .relationship import analyze_relationships, export_relationship_report
    from .guards import log_request_size, limit_tool_output
except ImportError:
    from relationship import analyze_relationships, export_relationship_report
    from guards import log_request_size, limit_tool_output

MODEL = "gemini-flash-lite-latest"

relationship_agent = Agent(
    name="relationship_agent",
    model=Gemini(model=MODEL, retry_options=types.HttpRetryOptions(attempts=2, initial_delay=2, max_delay=20)),
    description=("วิเคราะห์ความสัมพันธ์ข้ามตาราง customers/accounts/transactions/income_statements/billing "
                 "จากข้อมูลที่ clean แล้ว และสร้างรายงาน Excel ใช้เมื่อผู้ใช้ขอหาความสัมพันธ์ ภาพรวมลูกค้า "
                 "หรือรายงานข้ามตาราง"),
    instruction=(
        "You analyze relationships across the five cleaned finance datasets. Reply in the user's language "
        "(Thai if the user writes Thai). Call analyze_relationships and report ONLY what it returns: finding "
        "counts, R1 (billing vs POSTED transactions, with the explained_by breakdown), R2 (declared income vs "
        "income documents), FK integrity and coverage. Explain that most R1 mismatches are explained by other "
        "data defects (orphan or undated transactions); the UNEXPLAINED ones are the real exceptions to review. "
        "Never calculate, match or judge by yourself and never change IDs or amounts. If the tool says the "
        "clean files are missing, tell the user to run clean_dataset first. When the user asks for a "
        "downloadable report or Excel, call export_relationship_report and give the artifact filename; if it "
        "returns artifact_note, also give the saved_path. Report errors without claiming a file was created."
        "For cross-table relationships, customer overview, or explaining why billing mismatches, delegate to relationship_agent"
        "REVIEW rows = MISSING_BILLING + INVALID_STATEMENT_BALANCE + MULTIPLE_BILLS. Total exceptions = sum of exception_counts, which is different from the number of non-PASS rows. "
    ),
    tools=[analyze_relationships, export_relationship_report],
    before_model_callback=log_request_size,
    after_tool_callback=limit_tool_output,
)
