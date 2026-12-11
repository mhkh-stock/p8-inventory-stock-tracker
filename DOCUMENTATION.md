# P8 — Inventory & Stock Tracker: Full Documentation

I am Muhammad Hashir. I built this project as a sample delivery for a service I offer small shops: one workbook that shows what is in stock, what it is worth, what is running low, and what to order next.

This document explains the whole project in order. It covers the problem, the data, the build, the formulas, the checks, and the limits. Every number in this document comes from the code or the sample data in this repo. I checked each number before writing it.

One warning first. The shop in this sample, "PakStore", is fictional. All 48 products are SAMPLE data. I generated them with a script in this repo. No real business and no real stock are involved. The tracker is the real product here. The numbers only prove that the tracker works.

## 1. Overview

This project turns a shop's stock list into a working inventory tracker.

The input is one CSV file. Each row is one product, called a SKU. The output is one Excel workbook with four sheets:

- **Dashboard** — the shop at a glance. Total SKUs, total stock value, low-stock and out-of-stock counts, stock value by category, and a bar chart.
- **Inventory** — all 48 SKUs as an Excel Table, with three formula columns: Stock Value, Margin %, and Status.
- **Reorder List** — only the items that need ordering, each row linked back to its Inventory row, with a suggested order quantity and its cost.
- **Movements** — a sample log of stock in and out for October 2026. It is a log only. It does not change stock levels, and the sheet says so itself.

The key design choice is simple. I did not type any dashboard number, status, or reorder figure by hand. Every one of them is a live Excel formula. When a stock level changes on the Inventory sheet, the dashboard counts, the statuses, and the reorder amounts change with it. There is no typed total that can go stale.

The sample holds 48 SKUs across 5 categories: Groceries (10), Household (10), Electronics (9), Stationery (9), and Personal Care (10). Three SKUs are out of stock and eight are below their reorder point, on purpose, so the Reorder List has real content to show.

The tools are plain on purpose:

- Python 3.12 with openpyxl 3.1.2, pinned in `requirements.txt`.
- Excel or Google Sheets, which is the tool the client already uses.

There is no database, no server, and no paid service in this project.

## 2. Business problem

A small shop owner usually knows roughly what is on the shelves, but not exactly.

Stock counts live in a notebook, or in the owner's head. Nobody notices a product has run out until a customer asks for it. Reorder decisions are guesses made at the supplier's counter. Money sits tied up in slow stock while fast lines run dry, and nobody can say what the shelves are worth today.

The business question behind this project is:

> "What do I have in stock, what is it worth, what is about to run out, and what exactly should I order — without counting shelves by hand every week?"

That gave me four requirements for the build:

1. **Value must be visible.** The owner should see the total stock value, and which category holds the money, without adding anything up.
2. **Low stock must flag itself.** Status should come from a formula comparing stock to a reorder point, not from someone remembering to check.
3. **The order list must build itself.** The owner should order from one list with quantities and costs, not walk the shelves with a notebook.
4. **Margin must sit next to the reorder decision.** Restocking the least profitable line first is a quiet way to lose money. The margin belongs on the same sheet as the stock.

## 3. What it delivers

The deliverable is `outputs/inventory_tracker_SAMPLE.xlsx`. It is in this repo, ready to open. It has four sheets, in this order: Dashboard, Inventory, Reorder List, Movements.

**Dashboard.** Six live KPIs: total SKUs (48), total stock value (PKR 1,162,496), low-stock items (8), out-of-stock items (3), items on the Reorder List (11), and categories tracked (5). Below them, a stock-value-by-category table with each category's share, and a bar chart of the same table. Every value is a formula over the Inventory sheet. Section 7 lists each formula.

**Inventory.** All 48 SKUs, range A1:N49, held as an Excel Table named `InventoryData`. The first 11 columns come from the CSV: SKU, Product, Category, Supplier, Unit, Unit Cost, Selling Price, Stock on Hand, Reorder Point, Reorder Qty, and Lead Time Days. The last three columns are formulas on every row: Stock Value, Margin %, and Status (OUT OF STOCK, LOW STOCK, or OK).

**Reorder List.** The 11 items below their reorder point, including the 3 at zero. Every cell links back to the item's Inventory row, so the list cannot drift from the stock sheet. Two formula columns finish the job: Suggested Order Qty and Order Cost. At the suggested quantities, the list totals PKR 191,760 of stock to buy. That total is the sum of the Order Cost column; I recomputed it from the CSV and the checks script asserts it.

**Movements.** 30 SAMPLE rows for October 2026: date, SKU, product, IN or OUT, quantity, a formula column for the signed stock effect, and a note such as "Supplier delivery" or "Shop sale". The top of the sheet states plainly that these rows do not change Inventory stock levels and there is no live running balance. I would rather label the limit on the sheet than let a client assume the log drives the stock.

**Checks.** `src/checks.py` runs 40 checks over the data and the workbook. All 40 pass on the sample. Section 9 lists what they cover.

**Package note.** `PACKAGE-NOTE.md` describes how I sell this as a service, with three tiers. That file is about the offer, not the build, so I only mention it here and in the file list.

What this project does not deliver is just as clear. No barcode or point-of-sale integration. No automatic order to a supplier. No live stock balance from movements. Section 12 covers these limits in full.

## 4. Data

The data file is `data/raw/inventory_SAMPLE.csv`. It is in this repo. It holds 48 SAMPLE SKUs for the fictional shop PakStore.

I generated the file with `src/generate_sample_data.py`. The script uses random seed 42. Re-running it reproduces the identical CSV. Anyone can regenerate the data and get the same numbers I report here.

The generator works from a fixed catalogue of 48 named products. For each product it draws a unit cost inside a set range for that product. The selling price is the cost times a set markup for that product, rounded to the nearest 5 rupees. Markups run from 1.18 on staples like Cooking Oil 5L and Wheat Flour 10kg up to 1.45 on the USB Cable 1m. The reorder point is random from 8 to 30. Reorder Qty is random from 20 to 60, and Lead Time Days from 3 to 14. Each category has two named sample suppliers, and each SKU is assigned one of them. There are 10 supplier names in total across the file.

Stock levels are set deliberately, not left to chance. Three fixed rows are forced to zero stock. Eight fixed rows are forced below their reorder point. Every other SKU is stocked at or above its reorder point. That is how the sample guarantees exactly 3 out-of-stock and 8 low-stock items, every time it is generated.

The CSV has 11 columns:

| Column | Type | Meaning |
|---|---|---|
| `SKU` | text, unique | Stock code such as `GR-002`. The prefix is the category: GR, HH, EL, ST, PC. |
| `Product` | text | Product name, for example `Cooking Oil 5L`. |
| `Category` | text | Groceries, Household, Electronics, Stationery, or Personal Care. |
| `Supplier` | text | The sample supplier for the SKU. Reference data. |
| `Unit` | text | Selling unit: bag, bottle, pack, piece, and so on. |
| `Unit Cost (PKR)` | integer above 0 | What the shop pays per unit. Drives Stock Value and Order Cost. |
| `Selling Price (PKR)` | integer above cost | What the shop sells it for. Drives Margin %. |
| `Stock on Hand` | integer, 0 or more | Units on the shelves. Drives Status and Stock Value. |
| `Reorder Point` | integer | Stock level that triggers reordering. Drives Status and Suggested Order Qty. |
| `Reorder Qty` | integer | Supplier order quantity on file. Reference only; no formula uses it. |
| `Lead Time Days` | integer | Days the supplier takes to deliver. Reference only; no formula uses it. |

Two columns deserve a plain warning. `Reorder Qty` and `Lead Time Days` look like they should drive the suggested order. They do not. No formula reads them. The suggested quantity comes from the reorder point alone, as section 7 explains. I keep the columns because a real stock list carries them, and the README and data dictionary both say they are reference only.

`data/README.md` holds the same data dictionary inside the repo, so the data explains itself without this document.

For a real client, I replace this CSV with their stock list in the same 11 columns. Nothing else in the build changes. The builder reads however many rows the file has; the sample's 48 is not hard-coded into the workbook formulas, which are built from the row count.

## 5. Architecture / pipeline

The pipeline has three small scripts. Each one does one job.

```text
src/generate_sample_data.py
        │  writes (seed 42)
        ▼
data/raw/inventory_SAMPLE.csv ──▶ src/build_tracker.py ──▶ outputs/inventory_tracker_SAMPLE.xlsx
        │                                                          Dashboard / Inventory /
        └────────────────────────▶ src/checks.py verifies          Reorder List / Movements
                                   the CSV and the workbook
```

**Step 1: generate.** `src/generate_sample_data.py` writes the SAMPLE CSV. It is only needed to reproduce the sample. A real client's stock list takes its place.

**Step 2: build.** `src/build_tracker.py` reads the CSV and builds the workbook with openpyxl. It writes the Inventory sheet first, with the table and the three formula columns. Then the Dashboard formulas and chart. Then the Reorder List, choosing the rows whose stock is below the reorder point and linking each cell back to Inventory. Then the Movements log, generated inside the builder with its own seed 42. Finally it moves the Dashboard to the front, so the workbook opens on the summary page, and saves. It prints one line: the SKU count, the reorder row count, the movement count, and the sheet names.

**Step 3: check.** `src/checks.py` recomputes the headline numbers from the CSV and opens the workbook to confirm its structure and formula strings. It exits with a failure code if any check fails. Section 9 gives the details.

One design point runs through the whole build. The Python builder never calculates a KPI and writes the result. It writes formulas. Excel or Google Sheets does the arithmetic when the file is opened. That is what makes the tracker stay correct when the owner edits a stock level.

There is one place this does not fully hold, and I state it plainly. Which items sit on the Reorder List is decided at build time. If the owner edits stock levels in the workbook, the listed rows update their quantities and costs, and the Dashboard counts update. But an item that newly falls below its reorder point will not appear on the Reorder List by itself, and an item that recovers will stay listed until the workbook is rebuilt. Re-running the builder from an updated CSV refreshes the list membership. Section 12 repeats this limit, because it is the one most likely to surprise a client.

## 6. Database design

This project has no database. I want to say that plainly instead of dressing up a spreadsheet as one.

One shop's stock list does not need a database. The data is one flat list of SKUs. A CSV file and a workbook hold it well. Adding a database would add setup cost for the client and buy nothing at this size.

What stands in place of a database design is the structure of the flat data and the workbook:

- **One table of SKUs.** The CSV is the source. The Inventory sheet is the same table inside the workbook, held as the Excel Table `InventoryData` over A1:N49: 11 input columns plus 3 formula columns.
- **The key is `SKU`.** It is unique across all 48 rows. The checks script asserts there are no duplicates. The category prefix in the code (GR, HH, EL, ST, PC) makes the key readable at a glance.
- **Category and supplier are plain text on each row.** In a database I might split them into their own tables. Here that would only make the client's stock list harder to prepare. The category text is what the Dashboard `SUMIF` formulas group by.
- **Derived values are not stored.** Stock Value, Margin %, Status, every Dashboard KPI, and every reorder figure exist only as formulas. Nothing derived is saved as a typed value, so stored data and reported data cannot drift apart.
- **The Reorder List holds links, not copies.** Each cell points at its Inventory row, for example `=Inventory!A3`. There is one source of truth for a SKU's stock and cost, and the order list reads from it.
- **Movements is a separate log with no link back.** Its SKU and product are plain text values written at build time. It does not update Inventory. That is a stated limit, not an oversight I am hiding.

If a client outgrew this — several branches, barcode scanning, many staff editing stock at once — the honest next step would be a real inventory system with a database behind it. That is a different project. For one shop's stock list, the flat file is the right size.

## 7. Transformation & analysis logic

All of the analysis lives in formulas. This section lists every formula the builder writes, so the logic can be checked cell by cell. Inventory data rows run from row 2 to row 49 in the sample.

### Inventory formula columns

- **Stock Value (column L):** `=H2*F2`, stock on hand times unit cost. This values stock at cost, not at selling price. Cost is the money actually tied up on the shelf, so cost is the right basis for "what is it worth".
- **Margin % (column M):** `=IF(G2=0,0,(G2-F2)/G2)`, selling price minus cost, divided by selling price. This is margin on price, not markup on cost. The `IF` guard shows 0 instead of an error if a price is ever left blank or zero. Shown as a percentage with one decimal.
- **Status (column N):** `=IF(H2=0,"OUT OF STOCK",IF(H2<I2,"LOW STOCK","OK"))`. Zero stock is out. Stock above zero but below the reorder point is low. Stock at or above the reorder point is OK. The boundary matters: stock exactly equal to the reorder point counts as OK, because the test is strictly below.

### Dashboard KPIs

- **Total SKUs (B5):** `=COUNTA(Inventory!A2:A49)`, a count of SKU codes.
- **Total stock value (B6):** `=SUM(Inventory!L2:L49)`, the sum of the Stock Value column.
- **Low-stock items (B7):** `=COUNTIF(Inventory!N2:N49,"LOW STOCK")`.
- **Out-of-stock items (B8):** `=COUNTIF(Inventory!N2:N49,"OUT OF STOCK")`.
- **Items on the Reorder List (B9):** `=B7+B8`. I derive it from the two counts above instead of counting the Reorder List sheet, so the dashboard always agrees with the statuses.
- **Categories tracked (B10):** a `COUNTA` over the category table below it.

The category table, rows 14 to 18, lists the five categories in alphabetical order. Each value is a `SUMIF` over Inventory: add the Stock Value of every row whose category matches. The Share column divides the category value by B6, guarded so a zero total shows 0. The bar chart reads this table, so the chart can never disagree with the numbers next to it. The five category values sum back to the total stock value; the checks script asserts this.

### Reorder List logic

The builder lists a SKU when stock is below the reorder point. That includes zero stock. In the sample that gives 11 rows: GR-002, GR-005, GR-009, HH-004, HH-010, EL-003, EL-007, ST-003, ST-009, PC-003, and PC-008, in Inventory order.

Each row links SKU, Product, Category, Supplier, Unit Cost, Stock on Hand, and Reorder Point back to Inventory. Then two formulas finish the row:

- **Suggested Order Qty (column H):** `=G2*2-F2`, reorder point times two minus stock on hand. In plain words: order enough to bring stock up to twice the reorder point. It is a simple, explainable rule. It does not use the `Reorder Qty` column, the lead time, or any sales rate, because the stock list carries no sales history to base a smarter rule on. I say this in the README limits as well.
- **Order Cost (column I):** `=H2*E2`, suggested quantity times unit cost.

Two examples from the sample. Cooking Oil 5L (GR-002) has 2 in stock against a reorder point of 11, so the suggested quantity is 20 and the order cost is PKR 49,420, the largest single line on the list. Tea Leaves 500g (GR-005) is at zero against a reorder point of 16, so the suggestion is 32 units at PKR 27,200.

### Movements logic

The Movements sheet holds 30 SAMPLE rows for October 2026, generated inside the builder with seed 42. Each row picks a SKU at random, a day from 1 to 31, a movement of IN or OUT weighted toward IN, and a quantity from 1 to 30. IN rows are noted "Supplier delivery". OUT rows are noted "Shop sale" or, less often, "Damaged stock written off". The one formula is the Stock effect column: `=IF(D3="IN",E3,-E3)`, positive for stock in, negative for stock out. The rows are in generation order, not sorted by date. Nothing on this sheet feeds back into Inventory, by design and by the note at the top of the sheet.

### What I deliberately did not do

I did not add demand forecasting, safety-stock maths, or ABC classification. The stock list has no sales history, so any forecast would be invented. The reorder rule stays simple enough for the owner to explain to a supplier. That honesty is worth more than a clever formula on data that cannot support it.

## 8. Outputs

The project produces one main output and keeps its input beside it.

**`outputs/inventory_tracker_SAMPLE.xlsx`** — the deliverable, in this repo. Four sheets:

| Sheet | Contents | Size in the sample |
|---|---|---|
| Dashboard | 6 KPIs, category table with shares, 1 bar chart | A1:C18 plus chart |
| Inventory | 48 SKUs as the `InventoryData` table, 3 formula columns | A1:N49 |
| Reorder List | 11 items linked to Inventory, suggested qty and cost | A1:I12 |
| Movements | Note row, header, 30 SAMPLE log rows | A1:G32 |

I reopened the workbook and confirmed these sheet names, ranges, and the chart count directly. The checks script confirms them too.

A note on reading the file with code: openpyxl writes formulas, not calculated values. A program that reads the workbook without calculating formulas will see the formula text in Dashboard B6, not 1,162,496. The numbers appear when the file is opened in Excel or Google Sheets, which calculate the formulas. This is normal for a formula-driven workbook, and it is why my checks assert the formula strings and recompute the values from the CSV separately.

**`data/raw/inventory_SAMPLE.csv`** — the 48 SAMPLE SKUs the workbook is built from. It is an input, but I list it here because it is also the proof trail: every number in the workbook traces back to this file.

There are no PDF or image outputs in this project. The workbook is the tracker.

## 9. Data-quality checks

`src/checks.py` holds 40 checks. I ran it on the sample and all 40 pass. The script recomputes values from the CSV. It does not trust the workbook, and it does not trust the README.

The checks fall into three groups.

**Numbers and data rules recomputed from the CSV (12 checks):**

1. SKU count is 48.
2. Categories are exactly 5.
3. No duplicate SKUs.
4. No negative stock, and every unit cost is above 0.
5. Selling price is above cost for every SKU.
6. Total stock value is PKR 1,162,496.
7. Low-stock count is 8, and the script prints the 8 SKUs.
8. Out-of-stock count is 3, and the script prints the 3 SKUs.
9. Reorder List size is 11.
10. Category values sum back to the total stock value.
11. Electronics is the top category by stock value, with all five category values printed.
12. Reorder order cost at suggested quantities is PKR 191,760.

**Workbook structure and formulas (27 checks):** sheet names and order; Inventory rows (49 including header); the `InventoryData` table exists and covers A1:N49; the Stock Value, Margin %, and Status formulas are present on row 2 and on all 48 rows; the five Dashboard KPI formulas match their expected strings exactly; the category rows are `SUMIF` formulas; the Dashboard has a bar chart; the Reorder List has 12 rows including header; the Suggested Qty and Order Cost formulas are present on all 11 rows; the first reorder row links to GR-002 at Inventory row 3; every reorder row links back to Inventory; the Movements sheet has 32 rows; its effect formula is present on all 30 rows.

**Honesty check (1 check):** the Movements header states there is no live running balance. I made the limit itself a checked item, so a future edit cannot quietly drop the warning.

Beyond the script, I verified a few things by hand for this document. Total units in stock are 2,079. The top SKU by stock value is EL-004 Bluetooth Earbuds: 59 units at PKR 2,749 cost, worth PKR 162,191. The thinnest margin is Cooking Oil 5L at 15.2% and the widest is USB Cable 1m at 31.3%. I also rebuilt the whole project from a clean copy — generate, build, check — and all 40 checks passed there too.

What the checks do not cover, I should state. They pin the SAMPLE's expected values, including exact formula strings with the sample's row range. On a real client's data, the number checks would fail by design until the expected values are updated to that client's figures. The checks also do not open the file in Excel; they assert formulas, and Excel does the calculating.

## 10. How to run / reproduce

From a fresh clone of this repo, five steps reproduce the sample:

1. Clone the repo and move into its folder: `git clone https://github.com/mhkh-stock/p8-inventory-stock-tracker` then `cd p8-inventory-stock-tracker`.
2. Install the one pinned dependency: `pip install -r requirements.txt` (openpyxl 3.1.2, verified with Python 3.12).
3. Build the workbook: `python3 src/build_tracker.py`. It reads `data/raw/inventory_SAMPLE.csv`, which is already in the repo, and writes `outputs/inventory_tracker_SAMPLE.xlsx`.
4. Run the checks: `python3 src/checks.py`. Expect "ALL CHECKS PASS".
5. Open `outputs/inventory_tracker_SAMPLE.xlsx` in Excel or Google Sheets. The Dashboard shows 48 SKUs, PKR 1,162,496 of stock, 8 low items, and 3 out of stock.

One optional path, outside those five steps: to regenerate the SAMPLE data itself, run `python3 src/generate_sample_data.py` before step 3. Seed 42 makes the CSV identical to the one in the repo, and the script prints the SKU, out, and low counts as a quick sanity check.

For a real client, replace `data/raw/inventory_SAMPLE.csv` with their stock list in the same 11 columns and re-run steps 3 and 4, updating the expected values in `src/checks.py` to their figures first. The workbook formulas are built from the row count, so a longer stock list needs no code change.

## 11. Results

These results describe the SAMPLE data. They show what the tracker surfaces. They are not claims about any real shop.

**Electronics holds over a third of the money.** Total stock value is PKR 1,162,496 across 2,079 units. Electronics is PKR 415,589 of that, 35.7%, from only 9 SKUs. Personal Care follows at PKR 229,518, then Household at PKR 210,207, Groceries at PKR 165,790, and Stationery at PKR 141,392. The single biggest line is Bluetooth Earbuds (EL-004) at PKR 162,191 — about one rupee in seven on the shelves sits in that one product. That is why the category chart sits on the Dashboard, not buried in a tab. "Where is my money tied up" is the first question a shop owner asks.

**11 of 48 SKUs need ordering now, and 3 are already gone.** Tea Leaves 500g, Scrub Sponge (6 pcs), and Colour Pencils (12 pcs) are out of stock. Eight more sit below their reorder point. Cooking Oil 5L is down to 2 against a reorder point of 11. Tissue Box (200 sheets) is down to 1 against a reorder point of 25. At the suggested quantities, the full order comes to PKR 191,760. The owner orders from that one list instead of walking the shelves, and the cost of the order is known before calling the supplier.

**Margins are thinnest where the money moves fastest.** Cooking Oil 5L, a daily staple, keeps 15.2% margin. Wheat Flour 10kg keeps 15.3%. USB Cable 1m keeps 31.3%, and Mobile Stand keeps 28.7%. The Margin % column sits on the Inventory sheet itself, because a reorder decision without a margin check is how a shop restocks its least profitable line first. It is worth noticing that the largest reorder line, Cooking Oil 5L at PKR 49,420, is also the thinnest-margin product in the shop. The tracker puts those two facts one glance apart.

**The formulas held up.** All 40 checks pass. A clean rebuild from the CSV reproduces the workbook and passes the same checks. Statuses, dashboard counts, and reorder amounts are all formulas, so editing a stock level moves every dependent number.

If this were a real client's tracker, my reading would be: the shop's cash is concentrated in Electronics, a fifth of the range needs ordering today, and the biggest restock is the lowest-margin staple. The next questions would be about sales speed per SKU, which this stock list cannot answer. I would not pretend it can.

## 12. Limitations & honest notes

I keep this section blunt. A client should know the edges before paying, not after.

- **SAMPLE data only.** PakStore is fictional. The 48 SKUs are generated, seed 42, with stock levels forced to show 3 out and 8 low. Real stock has damaged units, miscounts, and dead lines. None of that is in the sample, so none of it is proven by the sample.
- **Movements is a log only.** It does not change Inventory stock levels. There is no live running balance. Recording a delivery on Movements does not raise the stock count; the owner still edits Stock on Hand. The sheet says this at the top, and a check guards the warning.
- **Reorder List membership is set at build time.** Editing stock in the workbook updates the listed rows and the Dashboard counts. But a newly low item does not join the list by itself, and a recovered item does not leave it. Re-running the builder from an updated CSV refreshes who is on the list. A fully live list would need array formulas or a script, which I have not built here.
- **Suggested Order Qty is a simple rule.** Reorder Point × 2 − Stock on Hand. It ignores the `Reorder Qty` and `Lead Time Days` columns, which are reference data only, and it ignores sales speed, because the stock list carries no sales history. A fast seller and a slow seller with the same reorder point get the same treatment.
- **Status has one boundary rule.** Stock exactly at the reorder point reads OK. Only stock strictly below it reads LOW STOCK. A client who wants the warning earlier should set reorder points higher.
- **No barcode or POS integration, and no automatic supplier order.** Stock levels change when a person edits them. The Reorder List is the list the owner orders from; nothing sends it anywhere.
- **One shop, one currency.** All values are PKR. There is no multi-branch handling, no expiry-date tracking, and no batch or lot tracking.
- **Stock value is at cost.** The Dashboard total is what the stock cost, not what it would sell for. I chose cost on purpose, but a client expecting retail value should know the basis.
- **Formulas calculate on open.** Open the workbook in Excel or Google Sheets to see the numbers. A raw file reader that does not calculate formulas shows formula text or blanks, not KPI values.
- **Checks pin the sample.** The expected values in `src/checks.py` are the sample's numbers and formula strings. They must be updated before the checks mean anything on client data.
- **No data cleaning.** A messy stock list — duplicate SKUs, blank costs, prices below cost — will produce a wrong tracker. The checks catch some of this on the sample. Cleaning a client's file first is a separate service in my packages.

None of these limits break the core promise. The owner opens one workbook and sees what they have, what it is worth, what is running out, and what to order. The limits mark where this project ends and a bigger engagement would begin.

## 13. File structure

Every file below is in this repo on GitHub. I checked the repo contents directly before writing this list. There are no local-only files in this project: the CSV and the workbook are both committed.

```text
p8-inventory-stock-tracker/
├── README.md                  Project summary and verified numbers
├── DOCUMENTATION.md           This document
├── PACKAGE-NOTE.md            Service tiers and what is not included
├── LICENSE                    Licence file
├── requirements.txt           openpyxl==3.1.2, the only dependency
├── .gitignore                 Python and OS temp-file rules
├── data/
│   ├── README.md              Data dictionary for the sample CSV
│   └── raw/
│       └── inventory_SAMPLE.csv
│                              48 SAMPLE SKUs, 5 categories
├── outputs/
│   └── inventory_tracker_SAMPLE.xlsx
│                              The deliverable workbook: Dashboard,
│                              Inventory, Reorder List, Movements
└── src/
    ├── generate_sample_data.py  Writes the SAMPLE CSV, seed 42
    ├── build_tracker.py         Builds the workbook and formulas
    └── checks.py                40 checks over data and workbook
```

How the files connect, in one line each:

- `generate_sample_data.py` writes the CSV. Nothing else writes data.
- `build_tracker.py` reads the CSV and writes the workbook, including the sample Movements log. It is the only file that creates the deliverable.
- `checks.py` reads the CSV and the workbook. It writes nothing.
- `README.md` is the short version of this document. I left it untouched when adding this file.

That is the whole project. One stock list in, one workbook out, formulas doing the arithmetic, and a checks script keeping every number honest.
