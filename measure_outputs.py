import json
from app.knowledge_tools import get_data_dictionary, load_rules
from app.cleaner import clean_dataset
from app.finance_dataset_reconcile import reconcile_finance_datasets
from app.rule_tools import list_pending_rules, get_unknown_values

for name, fn in [("get_data_dictionary", get_data_dictionary), ("load_rules", load_rules),
                 ("clean_dataset", clean_dataset), ("reconcile_finance_datasets", reconcile_finance_datasets),
                 ("list_pending_rules", list_pending_rules), ("get_unknown_values", get_unknown_values)]:
    try:
        print(f"{name:28} {len(json.dumps(fn(), ensure_ascii=False, default=str)):>8,} chars")
    except Exception as e:
        print(f"{name:28} error: {str(e)[:80]}")