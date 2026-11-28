# Enterprise Inventory, Purchase & Supplier Management System (Excel)

## Files
| File | What it is |
|---|---|
| `Inventory_Management_System.xlsx` | The workbook (11 sheets, 7,584 formulas, 0 errors) |
| `InventoryMacros.bas` | VBA module – import it and save as `.xlsm` to get the POST buttons |
| `sample_data/*.csv` | The fictional dataset: 110 products, 20 suppliers, 300 POs, 200 stock movements |
| `screenshots/*.png` | Dashboard, Data Entry Form, Inventory Register, Data Validation Centre |

## Sheets
Dashboard · Data Entry Form · Product Master · Supplier Database · Purchase Register · Inventory Register · Stock Movement Log · Data Validation · Documentation · Formula Reference · User Guide (full details inside the workbook).

## How it works (explain it like this)
1. **Four Excel Tables** hold the data: `tblProducts`, `tblSuppliers`, `tblPurchases`, `tblMovements`. Tables grow automatically and let formulas use names like `tblPurchases[Quantity]`.
2. **Lists** (categories, units, payment terms, PO status, movement types, users) are small tables on the *Data Validation* sheet. Named ranges point at them, so every dropdown updates when you add an item.
3. **Lookups**: typing a Product ID fills name, category, price, stock (INDEX-MATCH / VLOOKUP).
4. **Inventory Register** is 100% formulas: `Closing = Opening + Received − Issued`.
   Received = POs with status *Received* + IN movements (SUMIFS). Issued = OUT movements.
   Status uses IFS: ≤0 Out of Stock, ≤Reorder Level Low Stock, else In Stock.
5. **Data Entry Form**: auto IDs (`MAX+1` via SUMPRODUCT), auto date (`TODAY()`), a ✔/✖ check per field, duplicate detection (COUNTIFS), and a READY TO POST flag.
6. **Posting**: macro version = button. No-macro version = copy the green *paste-ready row* → Paste Special Values into the first blank row of the register.
7. **Dashboard**: three dropdowns (Category, Supplier, Year) feed `"*"`/name criteria into SUMIFS/COUNTIFS, so everything recalculates like slicers. Top-10 uses LARGE + MATCH + INDEX; alerts use a running COUNTIFS sequence.
8. **Audit**: the Data Validation sheet counts duplicates, unknown IDs, bad quantities and negative stock (PASS/CHECK).

## Build steps (to repeat it by hand)
1. Create the 4 data sheets, type headers, Ctrl+T to make tables, rename them (Table Design ▸ Table Name).
2. Create list tables, then name them (Formulas ▸ Name Manager, e.g. `ProductIDs = tblProducts[Product ID]`).
3. Add Data Validation to each input column (list / whole / decimal / date / custom unique).
4. Add calculated columns (lookups, totals, month, duplicate flag).
5. Build the Inventory Register formulas, then conditional formatting for status.
6. Build the Data Entry Form, then the Dashboard (KPI cards → chart data → charts).
7. Lock formula cells (Review ▸ Protect Sheet), then test.

## Testing done
- Full recalculation: 0 formula errors.
- Dashboard KPIs reconciled against an independent Python calculation (inventory value, purchase total, stock units, low/out counts, pending PO value).
- Filter test (Furniture + one supplier): KPIs, trend, Top-10 and alerts changed correctly.
- Form test: lookups, auto IDs, ✔/✖ checks, "cannot issue more than stock" block, READY flag.
- Closing stock is never negative; 10 products out of stock and 18 low stock by design.

## Honest limitations
- **Real PivotTables, PivotCharts and slicers are not in the file** (the tool that built the workbook cannot create them). The dashboard filters are formula-driven instead; click-by-click steps to add a PivotTable + slicers are in the *User Guide* sheet.
- **No `.xlsm` is included**: macro binaries can't be generated here. Import `InventoryMacros.bas` (steps in the User Guide) to produce it in 2 minutes. The macro is untested in desktop Excel.
- **XLOOKUP / FILTER / UNIQUE / SORT** are documented in *Formula Reference* (section F) but not used live, so the file also works in older Excel and LibreOffice. The workbook uses INDEX-MATCH, VLOOKUP, SUMIFS, COUNTIFS, IFS, IFERROR.
- I could not open the file in desktop Excel; verified in LibreOffice. If Excel offers a repair prompt, please tell me.
- Screenshots are LibreOffice renderings.
- Register sheets are intentionally unprotected so tables can expand; Dashboard, Form and Inventory Register are protected (no password).

## Interview talking points
- Why Tables? Auto-expanding ranges, structured references, calculated columns.
- Why INDEX-MATCH over VLOOKUP? Works in any direction, survives inserted columns.
- How do you prevent duplicates? Custom validation with COUNTIF + COUNTIFS flag + form check.
- How is stock calculated? Opening + Received − Issued, all via SUMIFS.
- What would you improve? Real PivotTables/slicers, Power Query import, Power BI version, user roles.
