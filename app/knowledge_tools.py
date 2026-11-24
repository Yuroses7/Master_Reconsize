"""Tools ขั้นที่ 2: สอนโครงสร้างข้อมูลให้ agent (วางไว้ข้าง agent.py)

ใช้: from .knowledge_tools import get_data_dictionary, load_rules
แล้วใส่ใน tools=[...] ของ Agent
"""
import json
from pathlib import Path

KNOWLEDGE_DIR = Path(__file__).parent / "knowledge"
RULES_FILE = KNOWLEDGE_DIR / "rules.json"

DATA_DICTIONARY = {
    "customers": {
        "file": "customers.csv",
        "description": "ข้อมูลลูกค้า 1 แถวต่อ 1 ลูกค้า (อาจมีแถวซ้ำ customer_id)",
        "key": "customer_id",
        "fk": {},
        "columns": {
            "customer_id": "รหัสลูกค้า รูปแบบ C + เลข 6 หลัก",
            "full_name": "คำนำหน้า+ชื่อ นามสกุล",
            "national_id": "เลขบัตรประชาชนแบบ mask",
            "birth_date": "วันเกิด (date)",
            "phone": "เบอร์โทร",
            "email": "อีเมล",
            "occupation": "อาชีพ",
            "employer_name": "ชื่อนายจ้าง/ธุรกิจ",
            "province": "จังหวัด",
            "declared_monthly_income": "รายได้ต่อเดือนที่ลูกค้าแจ้ง (บาท)",
            "customer_since": "วันที่เป็นลูกค้า (date)",
        },
    },
    "accounts": {
        "file": "accounts.csv",
        "description": "บัญชีผลิตภัณฑ์ (บัตรเครดิต, สินเชื่อส่วนบุคคล, nano) 1 ลูกค้ามีได้หลายบัญชี",
        "key": "account_id",
        "fk": {"customer_id": "customers.customer_id"},
        "columns": {
            "account_id": "รหัสบัญชี รูปแบบ A + เลข 8 หลัก",
            "customer_id": "FK -> customers",
            "product_type": "CREDIT_CARD | PERSONAL_LOAN | NANO_LOAN",
            "product_name": "ชื่อผลิตภัณฑ์",
            "credit_limit_or_loan_amount": "วงเงินบัตร หรือยอดอนุมัติสินเชื่อ (บาท)",
            "term_months": "จำนวนงวด (เฉพาะสินเชื่อ)",
            "card_last4": "เลข 4 ตัวท้าย (เฉพาะบัตร)",
            "open_date": "วันเปิดบัญชี (date)",
            "status": "ACTIVE | SUSPENDED | CLOSED",
        },
    },
    "transactions": {
        "file": "transactions.csv",
        "description": "รายการใช้จ่ายบัตรเครดิต พ.ค.-ต.ค. 2026",
        "key": "txn_id",
        "fk": {"account_id": "accounts.account_id"},
        "columns": {
            "txn_id": "รหัสรายการ รูปแบบ T + เลข 7 หลัก",
            "account_id": "FK -> accounts (เฉพาะ CREDIT_CARD)",
            "txn_datetime": "วันเวลาทำรายการ (datetime)",
            "merchant_name": "ชื่อร้านค้า (เขียนได้หลายแบบ ต้อง normalize)",
            "mcc": "Merchant Category Code",
            "amount": "ยอดในสกุลเงิน currency (ลบ = refund)",
            "currency": "THB | USD | JPY | SGD",
            "amount_thb": "ยอดเทียบเป็นบาท (ใช้ตัวนี้ในการรวมยอด)",
            "status": "POSTED | DECLINED | REVERSED",
            "channel": "POS | ONLINE | ATM",
            "auth_code": "รหัสอนุมัติ",
        },
    },
    "income_statements": {
        "file": "income_statements.csv",
        "description": "เอกสารรายได้รายเดือนของลูกค้า (สลิปเงินเดือน/statement บัญชี)",
        "key": "statement_id",
        "fk": {"customer_id": "customers.customer_id"},
        "columns": {
            "statement_id": "รหัสเอกสาร รูปแบบ S + เลข 7 หลัก",
            "customer_id": "FK -> customers",
            "statement_month": "เดือนของเอกสาร (period)",
            "income_source": "SALARY | BUSINESS",
            "employer_name": "ชื่อนายจ้างตามเอกสาร",
            "gross_income": "รายได้ก่อนหัก (บาท)",
            "deductions": "รายการหัก เช่น ประกันสังคม ภาษี (บาท)",
            "net_income": "รายได้สุทธิ (บาท)",
            "doc_type": "PAYSLIP | BANK_STATEMENT",
        },
    },
    "billing": {
        "file": "billing.csv",
        "description": "ใบแจ้งหนี้รายเดือนต่อบัญชี พร้อมผลการชำระ",
        "key": "bill_id",
        "fk": {"account_id": "accounts.account_id"},
        "columns": {
            "bill_id": "รหัสใบแจ้งหนี้ รูปแบบ B + เลข 7 หลัก",
            "account_id": "FK -> accounts",
            "statement_month": "รอบบิล (period)",
            "statement_date": "วันออกใบแจ้งหนี้ (date)",
            "due_date": "วันครบกำหนดชำระ (date)",
            "statement_balance": "ยอดที่ต้องชำระ (บาท)",
            "min_payment_due": "ยอดชำระขั้นต่ำ (บาท)",
            "payment_date": "วันที่ชำระ (ว่างได้ถ้ายังไม่ชำระ)",
            "payment_amount": "ยอดที่ชำระ (บาท)",
            "payment_status": "PAID_FULL | PAID_MIN | PAID_PARTIAL | LATE_PAID | UNPAID | PENDING | NO_DUE",
        },
    },
}

CROSS_RULES = [
    {"id": "R1", "tables": ["billing", "transactions"],
     "rule": "สำหรับบัญชีบัตรเครดิต statement_balance ควรเท่ากับผลรวม amount_thb ของ transactions "
             "ที่ status=POSTED ใน account_id และเดือนเดียวกัน (ไม่นับ DECLINED/REVERSED)"},
    {"id": "R2", "tables": ["income_statements", "customers"],
     "rule": "ค่าเฉลี่ย gross_income ต่อเดือนของลูกค้า ควรใกล้เคียง declared_monthly_income "
             "ถ้าต่างกันมากให้ flag"},
    {"id": "R3", "tables": ["income_statements", "customers"],
     "rule": "employer_name ในเอกสารรายได้ควรเป็นนายจ้างเดียวกับใน customers (หลัง normalize ชื่อ)"},
    {"id": "R4", "tables": ["income_statements"],
     "rule": "net_income ควรเท่ากับ gross_income - deductions"},
    {"id": "R5", "tables": ["transactions", "accounts"],
     "rule": "txn_datetime ต้องไม่ก่อน open_date ของบัญชี"},
    {"id": "R6", "tables": ["billing"],
     "rule": "payment_date ต้องไม่ก่อน statement_date และ payment_amount ไม่ควรเกินยอดหนี้มากผิดปกติ"},
    {"id": "R7", "tables": ["transactions"],
     "rule": "amount กับ amount_thb ต้องสอดคล้องกัน เมื่อ currency=THB ควรเท่ากัน"},
]

NORMALIZATION_HINTS = [
    "วันที่อาจเป็น ISO, dd/mm/yyyy, ปี พ.ศ. (ปี > 2500 ให้ลบ 543) หรือข้อความไทยเช่น '5 พ.ค. 2569'",
    "ตัวเลขเงินอาจมี comma, '฿', 'THB', 'บาท', วงเล็บแทนค่าลบ หรือเป็นข้อความ/ค่าว่าง",
    "FK อาจเป็นตัวพิมพ์เล็กหรือมีช่องว่างหน้าหลัง ให้ trim + upper ก่อน join",
    "ถ้าวันที่กำกวม (เช่น 05/03/2026) อย่าเดา ให้ flag",
    "ห้ามแก้ค่าเอง ถ้าไม่มีกฎรองรับ ให้ส่งเป็นรายการ unknown เพื่อเสนอกฎ",
]


def get_data_dictionary() -> dict:
    """คืนโครงสร้างข้อมูลทั้ง 5 ชุด: ไฟล์ คอลัมน์ key FK กฎความสัมพันธ์ข้ามชุด และแนวทาง normalize

    เรียกเป็นขั้นตอนแรกของทุกงานก่อนอ่านหรือ clean ข้อมูล
    """
    return {"status": "success", "tables": DATA_DICTIONARY, "cross_rules": CROSS_RULES,
            "normalization_hints": NORMALIZATION_HINTS}


def load_rules() -> dict:
    """โหลดกฎที่อนุมัติแล้ว (เช่น mapping ชื่อร้านค้า, รูปแบบวันที่) จาก knowledge/rules.json

    เรียกต่อจาก get_data_dictionary ก่อนเริ่ม clean ถ้ายังไม่มีไฟล์จะคืนกฎว่าง
    """
    if not RULES_FILE.exists():
        return {"status": "success", "rules": {}, "note": "ยังไม่มีกฎที่เรียนรู้"}
    try:
        text = RULES_FILE.read_text(encoding="utf-8").strip()
        return {"status": "success", "rules": json.loads(text) if text else {}}
    except json.JSONDecodeError as e:
        return {"status": "error", "message": f"rules.json อ่านไม่ได้: {e}"}
