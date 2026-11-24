import csv
import re
from collections import Counter

CLEAN = "output/clean/"

with open(CLEAN + "clean_transactions.csv", newline="", encoding="utf-8-sig") as f:
    status = {r["txn_id"].strip().upper(): r["status"].strip().upper() for r in csv.DictReader(f)}

counts, patterns = Counter(), {}
with open(CLEAN + "flags.csv", newline="", encoding="utf-8-sig") as f:
    for r in csv.DictReader(f):
        if r["dataset"] != "transactions" or r["field"] != "txn_datetime" or r["action"] != "FLAGGED":
            continue
        st = status.get(r["row_key"].strip().upper(), "(dropped)")
        counts[(r["flag"], st)] += 1
        m = re.fullmatch(r"raw='(.*)'", r["detail"] or "", flags=re.S)
        if m and m.group(1).strip():
            pat = re.sub(r"[A-Za-zก-๙]", "a", re.sub(r"\d", "9", m.group(1).strip()))
            patterns.setdefault(r["flag"], Counter())[pat] += 1

print("txn_datetime ที่อ่านวันที่ไม่ได้ (FLAGGED) แยกตามชนิดธงและสถานะธุรกรรม:")
for (flag, st), n in sorted(counts.items(), key=lambda x: -x[1]):
    print(f"  {flag:20} {st:10} {n}")
for flag, c in patterns.items():
    print(f"\nรูปแบบของค่าดิบที่ไม่ผ่าน ({flag}) 9=ตัวเลข a=ตัวอักษร:")
    for pat, n in c.most_common(10):
        print(f"  {pat!r:36} {n}")
if not patterns:
    print("\n(ไม่มีค่าดิบที่ไม่ว่างเลย ทุกรายการเป็นช่องว่างในข้อมูลต้นทาง)")