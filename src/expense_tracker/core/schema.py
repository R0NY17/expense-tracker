# src/expense_tracker/core/schema.py

TRANSACTIONS_SHEET = "Transactions"
CATEGORIES_SHEET = "Categories"

TRANSACTION_COLUMNS = [
    "id",
    "date",
    "type",
    "amount",
    "currency",
    "category",
    "payment_method",
    "short_description",
    "notes",
    "created_at",
]

DEFAULT_CATEGORIES = {
    "expense": [
        "Rent",
        "Groceries",
        "Eating Out",
        "Transport",
        "Shopping",
        "Health",
        "Subscriptions",
        "Education",
        "Travel",
        "Misc",
    ],
    "income": [
        "Salary",
        "Freelance",
        "Gift",
        "Refund",
        "Other",
    ],
}

DEFAULT_PAYMENT_METHODS = ["Cash", "Card", "Bank Transfer", "Other"]
DEFAULT_CURRENCY = "EUR"
