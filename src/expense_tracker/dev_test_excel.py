from datetime import datetime
from uuid import uuid4

from expense_tracker.storage.excel_store import ExcelStore
from expense_tracker.core.schema import DEFAULT_CURRENCY

store = ExcelStore()
store.ensure_ready()

store.add_transaction(
    {
        "id": str(uuid4()),
        "date": datetime.now().strftime("%Y-%m-%d"),
        "type": "expense",
        "amount": 3.50,
        "currency": DEFAULT_CURRENCY,
        "category": "Eating Out",
        "payment_method": "Card",
        "short_description": "Coffee",
        "notes": "",
        "created_at": datetime.now().isoformat(timespec="seconds"),
    }
)

print("OK. Total rows:", len(store.list_transactions()))
print("Latest row:", store.list_transactions()[-1])
