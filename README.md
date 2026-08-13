# Inventory Management System (Excel + VBA)

A working inventory tracker built entirely in Excel — custom VBA forms for logging stock movement, live cross-sheet formulas for stock/profit calculations, and a dashboard that updates itself automatically.

▶️ **[Watch the 60-second demo](demo.mp4)**

## What it does

- **Check In / Check Out forms** — custom VBA UserForms with category-filtered product dropdowns, so you're always picking from a clean, relevant list
- **Stock validation** — the Check Out form will not let you remove more units than are actually in stock
- **Add New Product form** — including an in-form "New Category" button, so a brand-new product needing a brand-new category never requires leaving the form
- **Cost Price vs. Selling Price tracked separately** — so profit is a real calculated number, not a guess
- **Live dashboard** — 4 KPI cards (Total Inventory Value, Total Revenue, Total Profit, Needs Reorder), a low-stock alert table, revenue-by-category chart, and a top-5-by-profit table — all driven by formulas, none of it manually maintained

## How it's structured

| Sheet | Purpose |
|---|---|
| **Home** | Landing page with 3 buttons that open the forms |
| **Products** | Master product list — cost, price, category, minimum stock level, and live formulas for current stock, value, revenue, profit, and status |
| **Categories** | Single-column list of categories, feeding every dropdown in the workbook |
| **Inventory** | The raw activity log — every check-in and check-out, one row per event. This is the single source of truth everything else calculates from |
| **Dashboard** | Summary view: KPI cards, low-stock table, revenue by category, top 5 products by profit |

## Design decisions worth calling out

**The Inventory log is separate from the Products snapshot, on purpose.** Products never gets edited directly — its stock, revenue, and profit columns are all formulas reading off Inventory. This means the two sheets can never drift out of sync with each other, and there's a full audit trail of every stock movement, not just a current total.

**Cost Price and Selling Price are two different fields.** A lot of simple inventory sheets only track one "price," which means you can show revenue but never real profit. Tracking both from the start meant profit could be a genuine calculated number (`Units Sold × (Selling Price − Cost Price)`) rather than an approximation.

**Stock validation happens in the form, not after the fact.** The Check Out form checks the live stock count before allowing a submission — blocking overselling at the point of entry rather than needing to catch and fix a negative stock number later.

**The Low Stock table uses Excel's `FILTER` function**, not VBA — a single dynamic array formula does the filtering, spilling automatically as inventory changes. Worth using the right tool for the job even within a VBA-heavy project.

## Tech used

Excel, VBA (UserForms, event-driven code, cross-sheet references), dynamic array formulas (`FILTER`), `SUMIFS`/`INDEX`/`MATCH`/`LARGE` for the dashboard.

## Note on opening the file

This workbook contains macros (`.xlsm`). Excel will show a security warning on open — click **Enable Content** (or **Enable Macros**) to see the forms and buttons work.
