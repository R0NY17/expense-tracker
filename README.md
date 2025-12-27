# Expense Tracker (Python + Tkinter)

A lightweight, **desktop-based Expense & Income Tracker** built with **Python, Tkinter, and Excel**.
The project focuses on **clarity, correctness, and incremental feature development**, making it ideal for learning, demos, and personal finance tracking.

---

## Key Features

### Transactions

* Add **Income** and **Expense** entries
* Edit existing transactions
* Delete transactions with confirmation
* Input validation (date, amount, category, type)
* Automatic ID generation per transaction

### Storage

* Data persisted in an **Excel file** (`.xlsx`)
* No external database required
* Safe updates using a defined transaction schema

### Analytics (Integrated UI)

* Embedded analytics inside the app (no popups)
* Auto-refresh on Add / Edit / Delete

**Analytics Views:**

* Monthly Income vs Expense
* Weekly Income vs Expense (ISO weeks)
* Expense by Category
* Income by Category

**Summary Metrics:**

* Total Income
* Total Expense
* Net Balance (Income − Expense)

---

## Screens & UI

The UI is divided into two main tabs:

1. **Transactions**

   * Form for adding/editing transactions
   * Recent transactions table (last 5)

2. **Analytics**

   * Summary totals (Income / Expense / Net)
   * Sub-tabs for Monthly, Weekly, and Category-based charts

All analytics are rendered **live using Matplotlib inside Tkinter**.

---

## Architecture Overview

### Core Principles

* **Separation of concerns**
* UI does not directly manipulate Excel
* Analytics logic is pure & testable

### Modules

* **`core/schema.py`**
  Defines transaction fields, default categories, currency, and payment methods.

* **`storage/excel_store.py`**
  Handles Excel read/write, updates, and deletes using a consistent schema.

* **`analytics/aggregations.py`**
  Converts raw transaction data into:

  * Monthly aggregates
  * Weekly aggregates
  * Category summaries

* **`gui/main_app.py`**
  Tkinter application with tab-based UI and embedded analytics.

---

## Getting Started

### 1 Clone the repository

```bash
git clone <your-repo-url>
cd Expense-Tracker
```

### 2️ Create virtual environment (recommended)

```bash
python -m venv venv
source venv/bin/activate   # Linux/macOS
venv\\Scripts\\activate      # Windows
```

### 3️ Install dependencies

```bash
pip install -r requirements.txt
```

### 4️ Run the application

```bash
python -m expense_tracker.gui.main_app
```

---

## Dependencies

* Python 3.10+
* Tkinter (bundled with Python)
* pandas
* openpyxl
* matplotlib

All dependencies are **free and open-source**.

---

## Current Status

✅ Core transaction management complete
✅ Excel persistence stable
✅ Embedded analytics with auto-refresh
✅ Clean checkpoint reached

---

## Future Scope

* Date range filters (This Month / Last 30 Days)
* Net trend overlays in charts
* CSV export for analytics
* UI polish (themes, spacing)
* Packaging as standalone executable

---

## Intended Use

* Personal expense tracking
* Learning project (Python, Tkinter, data handling)
* Academic demos
* Foundation for future extensions (DB, cloud sync, etc.)

---

## License

This project is open-source and intended for educational and personal use.

---

**Checkpoint:** Analytics + UI integration complete.
Further features will be added incrementally and intentionally.
