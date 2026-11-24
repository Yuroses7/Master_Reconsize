from openpyxl import load_workbook

SRC = "app/data/finance_mock_data_Oct2026.xlsx"   # ปรับชื่อให้ตรงไฟล์จริง

def make(name, fn):
    wb = load_workbook(SRC)
    fn(wb)
    wb.save(f"app/data/{name}")
    print("created", name)

def rename_header(sheet, old, new):
    def fn(wb):
        for c in wb[sheet][1]:
            if c.value == old:
                c.value = new
    return fn

def bad_date(wb):
    ws = wb["Bank_Statement"]
    col = [c.value for c in ws[1]].index("วันที่") + 1
    ws.cell(row=3, column=col).value = "ไม่ทราบ"

def bad_number(wb):
    ws = wb["Transfer_Slips"]
    col = [c.value for c in ws[1]].index("จำนวนเงิน") + 1
    ws.cell(row=3, column=col).value = "abc"

def dup_id(wb):
    ws = wb["Daily_Statement"]
    ws["A3"].value = ws["A2"].value   # entry_id ต้องอยู่คอลัมน์ A (ปรับถ้าไม่ใช่)

make("test_ok.xlsx", lambda wb: None)
make("test_missing_sheet.xlsx", lambda wb: wb.remove(wb["Transfer_Slips"]))
make("test_rename_sheet.xlsx", lambda wb: setattr(wb["Bank_Statement"], "title", "Bank"))
make("test_missing_col.xlsx", rename_header("Bank_Statement", "ฝาก (Deposit)", "Deposit"))
make("test_bad_date.xlsx", bad_date)
make("test_bad_number.xlsx", bad_number)
make("test_dup_id.xlsx", dup_id)