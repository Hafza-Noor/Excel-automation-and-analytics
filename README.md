# Inventory Stock Tracker: In, Out and Balance (Excel)

A formula-driven Excel workbook that tracks stock movements for a small store. Staff enter only the
date, SKU code and quantity; the workbook fills in each item's category and unit from a product master
list and calculates the live stock balance for every SKU automatically.

![Stock In-Out and Balance sheet](stock_tracker.png)

## How it works
| Table | What you enter | What is calculated |
|---|---|---|
| `tb_IN` (stock received) | Date, SKU code, quantity | Category and unit, looked up from the item list |
| `tb_Out` (stock issued) | Date, SKU code, quantity | Category and unit, looked up from the item list |
| `tb_Balance` (current stock) | SKU code | Category, unit and **balance = total in − total out** |

- **Item list:** a master table of 20 products with SKU code, product name, category, brand, unit and
  reorder level.
- **Lookups:** `VLOOKUP` against the item list using structured table references, wrapped in `IFERROR`
  so blank rows stay clean.
- **Balance:** `SUMIF` over the In and Out tables for each SKU, so totals update as soon as a row is added.
- **Excel tables** expand automatically, so new rows inherit the formulas.

## Workbook structure
| Sheet | Purpose |
|---|---|
| `InOut& Balance` | The In, Out and Balance tables |
| `Item List` | Product master data used by the lookups |

## How to use
1. Download `InOut & Balance.xlsx` and open it in Microsoft Excel.
2. Add products to `Item List` if needed.
3. Record deliveries in the **IN** table and issued stock in the **Out** table; category, unit and the
   balance update automatically.

The sample dates are relative to today (`TODAY()-30` and `TODAY()-25`), so they change each day the
file is opened.

## Possible extensions
- Highlight items whose balance falls below their reorder level with conditional formatting.
- Add data validation so only SKU codes from the item list can be entered.
- Summarize stock value and movement by category with a pivot table.

## Skills demonstrated
Excel tables and structured references · VLOOKUP and SUMIF · Error handling with IFERROR ·
Spreadsheet design for data entry

---
Author: [Hafza Noor](https://github.com/hafzanoor)
