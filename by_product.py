import csv, collections
from app.finance_dataset_reconcile import _reconcile_finance_full

full = _reconcile_finance_full()
with open("output/clean/clean_accounts.csv", newline="", encoding="utf-8-sig") as f:
    ptype = {r["account_id"].strip().upper(): r["product_type"] for r in csv.DictReader(f)}
c = collections.Counter((ptype.get(r["account_id"], "?"), r["status"]) for r in full["reconciliation"])
for (pt, st), n in sorted(c.items()):
    print(f"{pt:20} {st:8} {n:>5}")