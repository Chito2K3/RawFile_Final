# Implementation Plan: Reference Sheet Bug Fix & Medicine Catalog Sync

## Overview

Fix the header-row detection bug in `fetchBaselineFromReferenceSheet()` and add two-way sync from the **`2026 INVENTORY D/M`** reference spreadsheet (`1zLM0_lbs73MMEMgY-QeDOadVYMek8WJXPBxZyI5mvtM`, `gid=237243801`) into the local **`Medicine`** master catalog tab (`1sKJcZG-rnNN9_VknrbkxcuomegK1-CuY_iB81AQOFpc`, `gid=87633163`).

---

## 1. Bug Fix: Reference Sheet Header Detection (`gas_project/Code.gs`)

### Problem
In `2026 INVENTORY D/M` (`Inventory Utilization Report`, `gid=237243801`):
- The table header row is on **Row 5**, not Row 1 (`Row 1` contains `"Inventory Utilization Report"`).
- **Column B** is `Item Code` (e.g., `DMC1040406000-0500`), **Column C** is `DCI CODE` (e.g., `DMC000001`), and **Column D** is `Item Description`.
- `fetchBaselineFromReferenceSheet()` currently scans only `data[0]` (Row 1). Because no headers match on Row 1, it falls back to Column A (`No.`) and Column B, causing lookups by DCI code (such as `DMR000001`) to fail.

### Planned Changes (`gas_project/Code.gs`)
1. **Add shared helper `getReferenceSheetParsed_()`**:
   - Open `DCI_CONFIG.REFERENCE_SPREADSHEET_ID` and locate the tab matching `DCI_CONFIG.REFERENCE_SHEET_GID` (`237243801`), falling back to `sheets[0]` if not found.
   - Scan Rows 1–15 (`data[0..14]`) to detect the real header row (Row 5).
   - Map columns dynamically with priority for `DCI CODE`:
     - `colDciCode`: exact match for `DCI CODE` (Column C); only fall back to `ITEM CODE` / `CODE` if no `DCI CODE` column exists.
     - `colDesc`: `ITEM DESCRIPTION` (Column D); fall back to `GENERIC` / `DESCRIPTION`.
     - `colPrice`: `ACQUISITION UNIT COST` / `ACQUISITION PRICE` (Column I, optional).
     - `colQty`: `DCI_CONFIG.BASELINE_QTY_COL_INDEX` (Column AM, 0-based index `38`).
2. **Refactor `fetchBaselineFromReferenceSheet(rawItemCode)`**:
   - Use `getReferenceSheetParsed_()` and scan rows starting at `headerRowIndex + 1`.
   - Parse and return `acquisitionPrice` from Column I when numeric.
   - Automatically enroll the fetched `[DCI CODE, Item Description]` into the local `Medicine` tab via `addMedicineToMasterCatalog()` if it is not yet registered.

---

## 2. Feature: Sync `2026 INVENTORY D/M` → `Medicine` Tab

### A. Backend (`gas_project/Code.gs`)
1. **Add `syncMasterCatalogFromReferenceSheet()`**:
   - Guard concurrent writes with `LockService.getScriptLock()`.
   - Read all rows below `headerRowIndex` from `2026 INVENTORY D/M` via `getReferenceSheetParsed_()`.
   - Open the local `Medicine` tab (or create it if missing) and index existing Column A codes (`UPPERCASE -> { rowIndex, desc }`).
   - Deduplicate incoming reference entries by `DCI CODE` (skipping blank codes):
     - **New codes**: batch-append `[DCI CODE, ITEM DESCRIPTION]` to the bottom of `Medicine` in a single `setValues()` call.
     - **Existing codes with updated descriptions**: optionally update Column B in-place while preserving existing rows and never deleting locally added items.
   - Return `{ success, addedCount, updatedCount, totalCount, catalog }` with the refreshed, sorted catalog so the UI updates immediately.
2. **Add Google Sheets menu integration in `onOpen()`**:
   - Add menu item `🔄 Sync Medicine Catalog from 2026 INVENTORY D/M` mapped to `syncMasterCatalogFromReferenceSheetMenu()`, displaying an alert summary of added and updated counts.

### B. Frontend (`gas_project/Index.html` & `gas_project/JavaScript.html`)
1. **`gas_project/Index.html`**:
   - Add a **`🔄 Sync from Master`** button next to `+ Add to Master` and `Reset Fields` in the *Add Medicine or New Batch Delivery* banner.
2. **`gas_project/JavaScript.html`**:
   - Add `syncCatalogFromReferenceSheet()`: disables the button with a loading state, invokes `google.script.run.syncMasterCatalogFromReferenceSheet()`, updates `state.masterCatalog = res.catalog`, refreshes the `"X in Catalog"` badge, and displays a toast summary (e.g., `Synced Medicine tab: +120 new, 4 updated`).
   - Update `applyBaselineToForm(data)`: pre-fill `#add-price` when `data.acquisitionPrice > 0` (if currently empty) and add the fetched item to `state.masterCatalog` in memory if missing.

---

## 3. Verification Plan

After updating `Code.gs`, `Index.html`, and `JavaScript.html` in Google Apps Script and deploying a **New version** of the Web App:

1. **Test Catalog Sync**:
   - Click **🔄 Sync from Master** in the Web App (or run `🔄 Sync Medicine Catalog from 2026 INVENTORY D/M` from the Google Sheets menu).
   - Confirm codes from `2026 INVENTORY D/M` (`DMC000001`, `DMDON000001`, `DMEP000001`, `DMR000001`, etc.) are appended to `Medicine` without duplicating existing entries like `DMR000002`, and appear in the Add Batch searchable dropdown.
2. **Test Re-Sync Idempotency**:
   - Click **🔄 Sync from Master** a second time and verify `addedCount === 0` (no duplicate rows created).
3. **Test Column AM Baseline Fetch**:
   - Enter `DMR000001` in the Add Medicine / New Batch tab and click **⚡ Fetch Column AM Balance**.
   - Verify it locates Row 9 in `2026 INVENTORY D/M` and populates Generic Description, UOM, Column AM Qty, and Acquisition Price (`31.30`) instead of returning `"not found"`.
4. **Test New Batch FEFO Save**:
   - Submit a new batch and verify it inserts into `Stocks` in FEFO order as expected.

