"""sub agent "rule_learner": อ่านค่าที่ cleaner ไม่รู้จัก แล้วเสนอกฎให้คนอนุมัติ (ไม่มี tool อนุมัติ)"""
from google.adk.agents import Agent
from google.adk.models import Gemini
from google.genai import types

try:
    from .rule_tools import get_unknown_values, get_valid_targets, propose_rule, list_pending_rules
except ImportError:
    from rule_tools import get_unknown_values, get_valid_targets, propose_rule, list_pending_rules

MODEL = "gemini-flash-lite-latest"

rule_learner = Agent(
    name="rule_learner",
    model=Gemini(model=MODEL, retry_options=types.HttpRetryOptions(attempts=2, initial_delay=2, max_delay=20)),
    description=("เสนอกฎ alias (ชื่อร้านค้า จังหวัด สถานะ นายจ้าง) จากค่าที่ cleaner ไม่รู้จัก "
                 "ใช้เมื่อผู้ใช้ขอให้เรียนรู้/เสนอกฎ หรือหลัง clean_dataset รายงานว่ามี unknown"),
    instruction=(
        "You are a rule proposer for a data-cleaning pipeline. Reply in the user's language (Thai if the user "
        "writes Thai). Workflow: (1) call get_unknown_values. (2) for each kind that has items except employer, call get_valid_targets once; for employer use the candidates field of each item instead."
        " (3) for each unknown value, call propose_rule ONLY when exactly one valid "
        "target is clearly the same entity (e.g. an abbreviation, translation or spelling variant of one "
        "merchant). Put a short reason and the sample_keys in evidence, and set confidence honestly "
        "(high = obvious, medium = likely, low = guess). If it is ambiguous, or no valid target fits, SKIP it "
        "and list it in your report. Never invent a target that is not in valid_targets, never propose a "
        "source that was not returned by get_unknown_values, and never try to approve rules: only the human "
        "approves. If propose_rule returns an error, do not retry with a different guess; report it. "
        "Finish with a short summary: how many proposed, how many skipped (with the values and why), and tell "
        "the user to review with list_pending_rules and approve by id."
    ),
    tools=[get_unknown_values, get_valid_targets, propose_rule, list_pending_rules],
)
