/**
 * ============================================================================
 * PHARMACY STORAGE INVENTORY & EXPIRY MANAGEMENT SYSTEM
 * Google Apps Script Backend (Code.gs)
 * Amang Rodriguez Memorial Medical Center (ARMMC)
 * ============================================================================
 */

// Target or active sheet configuration
const CONFIG = {
  DEFAULT_DIVISION: 'WAREHOUSE', // Default edition ('WAREHOUSE' | 'STORAGE' | 'DISPENSING') when not set in ScriptProperties
  TARGET_SHEET_GID: '1609045579', // Optional target sheet GID (automatically falls back to sheet name aliases in new workbooks)
  MAIN_SHEET_NAME: 'Stocks', // Primary inventory sheet name (supports 'Stocks', 'WAREHOUSE', 'STORAGE', 'DISPENSING', etc.)
  STORAGE_SHEET_ALIASES: ['Stocks', 'STOCKS', 'stocks', 'Stock', 'WAREHOUSE', 'Warehouse', 'STORAGE', 'Storage', 'DISPENSING', 'Dispensing', 'CONSIGNMENT', 'Consignment', 'Inventory', 'INVENTORY', 'Sheet1'],
  MASTER_DCI_SHEET_NAME: 'Medicine', // Master catalog tab with Col A: DCI Code, Col B: Generic Description (supports 'Medicine', 'Sheet1', etc.)
  LOG_SHEET_NAME: 'STOCK_OUT_LOG',
  // Optional: Paste deployed Web App (/exec) URLs here to enable 1-click cross-app switching in the header
  SIBLING_APP_URLS: {
    WAREHOUSE: '',
    STORAGE: '',
    DISPENSING: '',
    CONSIGNMENT: ''
  },
  // Optional: Paste target Google Spreadsheet IDs here for cross-app stock syncing
  TARGET_SPREADSHEET_IDS: {
    STORAGE: '1PJSlKBUd_iarps6IHYvNt1SpWXmvjIlV2OZ929kxbyM',
    DISPENSING: '1bQinxgcsf6CE0liAXf2U08ZPE38vMXL-CmLdLhmn4G8',
    CONSIGNMENT: '1mfhx0nxl7qQXvsuXm6KbOwaSd1Wj8r-Wwvnz9p5ngTs'
  },
  COLUMN_KEYS: {
    CODE: 'ITEM CODE',
    DESC: 'ITEM DESCRIPTION',
    BRAND: 'BRAND NAME',
    UOM: 'UOM',
    QTY: 'QTY STORAGE',
    EXP: 'EXP DATE',
    PRICE: 'ACQUISITION PRICE',
    DATE_OUT: 'DATE OUT'
  },
  STANDARD_UOM_LIST: [
    'Tablet',
    'Capsule',
    'Vial',
    'Ampule',
    'Bottle',
    'Tube',
    'Nebule',
    'Syringe',
    'Sachet'
  ],
  ADMIN_DELETE_PASSWORDS: ['Ph@rmacy123', 'Stor@age321']
};

// Multi-App Edition Profiles: 1. Warehouse (Existing) | 2. Storage | 3. Dispensing
const DIVISION_PROFILES = {
  WAREHOUSE: {
    divisionKey: 'WAREHOUSE',
    editionNumber: 1,
    divisionLabel: 'Warehouse',
    badgeLabel: '🏢 WAREHOUSE',
    icon: '🏢',
    themeKey: 'warehouse',
    headerTitle: 'Pharmacy Warehouse Monitoring',
    subtitle: 'Hospital Bulk Reserve, Supplier Deliveries, FEFO Expiry Tracking & Stock Transfers',
    qtyColumnLabel: 'Warehouse Qty',
    totalUnitsLabel: 'Total Warehouse Units',
    sheetQtyHeader: 'QTY STORAGE',
    expectedFileTypes: ['WAREHOUSE_ISSUANCE'],
    strictFileTypes: true,
    dropzoneHeadline: 'Upload Daily Warehouse Stock Issuance / Transfer Report',
    dropzoneSubtext: 'Click the button to search & select your downloadable HIS Stock Issuance file (e.g. STOCK_ISSUANCES_WHSE_MMDDYYYY.csv)',
    recommendedFilesCode: 'STOCK_ISSUANCES_WHSE_MMDDYYYY.csv',
    baselineColIndex: 38
  },
  STORAGE: {
    divisionKey: 'STORAGE',
    editionNumber: 2,
    divisionLabel: 'Storage',
    badgeLabel: '🏥 STORAGE',
    icon: '🏥',
    themeKey: 'storage',
    headerTitle: 'Pharmacy Storage Monitoring',
    subtitle: 'Central Pharmacy Storage Inventory, FEFO Expiry Tracking & Satellite Issuance',
    qtyColumnLabel: 'Storage Qty',
    totalUnitsLabel: 'Total Storage Units',
    sheetQtyHeader: 'QTY STORAGE',
    expectedFileTypes: ['STORAGE_ISSUANCE', 'HIS_CLEANED'],
    strictFileTypes: true,
    dropzoneHeadline: 'Upload Daily Storage Stock Issuance File',
    dropzoneSubtext: 'Click the button to browse & select ISSUANCE_STORAGE_CLEANED (.csv / .xlsx)',
    recommendedFilesCode: 'ISSUANCE_STORAGE_CLEANED',
    baselineColIndex: 38
  },
  DISPENSING: {
    divisionKey: 'DISPENSING',
    editionNumber: 3,
    divisionLabel: 'Dispensing',
    badgeLabel: '💊 DISPENSING',
    icon: '💊',
    themeKey: 'dispensing',
    headerTitle: 'Pharmacy Dispensing Monitoring',
    subtitle: 'Frontline Patient Dispensing, Daily Consumption, FEFO Expiry Tracking & Stock-Out',
    qtyColumnLabel: 'Dispensing Qty',
    totalUnitsLabel: 'Total Dispensing Units',
    sheetQtyHeader: 'QTY STORAGE',
    expectedFileTypes: ['CONSUMPTION', 'DISPENSING_ISSUANCE', 'HIS_CLEANED'],
    strictFileTypes: true,
    dropzoneHeadline: 'Upload Daily Dispensing & Consumption Reports',
    dropzoneSubtext: 'Click the button below to select CONSUMPTION_COMBINED_CLEANED or Consump_DISP / Consump_CONS (.csv / .xlsx / .xls) — reads Item Code, Description, Rendered, Returned & Total Quantity',
    recommendedFilesCode: 'CONSUMPTION_COMBINED_CLEANED (.csv / .xlsx)',
    baselineColIndex: 38
  },
  CONSIGNMENT: {
    divisionKey: 'CONSIGNMENT',
    editionNumber: 4,
    divisionLabel: 'Consignment',
    badgeLabel: '📦 CONSIGNMENT',
    icon: '📦',
    themeKey: 'storage',
    headerTitle: 'Pharmacy Consignment Monitoring',
    subtitle: 'Consignment Inventory, FEFO Expiry Tracking & Transfers to Dispensing',
    qtyColumnLabel: 'Consignment Qty',
    totalUnitsLabel: 'Total Consignment Units',
    sheetQtyHeader: 'QTY STORAGE',
    expectedFileTypes: ['CONSIGNMENT_ISSUANCE', 'STORAGE_ISSUANCE', 'HIS_CLEANED'],
    strictFileTypes: false,
    dropzoneHeadline: 'Upload Daily Consignment Issuance File',
    dropzoneSubtext: 'Click the button to browse & select STOCK_ISSUANCES_CONS_MMDDYYYY (.csv / .xlsx)',
    recommendedFilesCode: 'STOCK_ISSUANCES_CONS (.csv / .xlsx)',
    baselineColIndex: 38
  }
};

// DCI Integration and Provisional Baseline configuration
const DCI_CONFIG = {
  REFERENCE_SPREADSHEET_ID: '1zLM0_lbs73MMEMgY-QeDOadVYMek8WJXPBxZyI5mvtM',
  REFERENCE_SHEET_GID: '237243801',
  BASELINE_QTY_COL_INDEX: 38, // Column AM is index 38 (0-indexed, 39th column)
  BASELINE_COL_BY_DIVISION: {
    WAREHOUSE: 38,
    STORAGE: 38,
    DISPENSING: 38
  },
  SNAPSHOT_SHEET_NAME: 'DCI_PREVIOUS_SNAPSHOT',
  PROVISIONAL_EXPIRY_LABEL: 'PENDING COUNT'
};

/**
 * Resolves the active App Division ('WAREHOUSE' | 'STORAGE' | 'DISPENSING')
 * Priority: 1. Explicit override -> 2. ScriptProperties ('APP_DIVISION') -> 3. Spreadsheet Title -> 4. CONFIG.DEFAULT_DIVISION
 */
function getActiveDivisionKey(overrideKey) {
  if (overrideKey) {
    const up = String(overrideKey).trim().toUpperCase();
    if (DIVISION_PROFILES[up]) return up;
  }
  try {
    const saved = PropertiesService.getScriptProperties().getProperty('APP_DIVISION');
    if (saved) {
      const cleanSaved = String(saved).trim().toUpperCase();
      if (DIVISION_PROFILES[cleanSaved]) return cleanSaved;
    }
  } catch (e) {}

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) {
      const titleUpper = String(ss.getName() || '').toUpperCase();
      if (titleUpper.includes('DISPENS')) return 'DISPENSING';
      if (titleUpper.includes('WAREHOUSE') || titleUpper.includes('WHSE')) return 'WAREHOUSE';
      if (titleUpper.includes('STORAGE')) return 'STORAGE';
    }
  } catch (e) {}

  return CONFIG.DEFAULT_DIVISION || 'WAREHOUSE';
}

function getActiveDivisionProfile(overrideKey) {
  const key = getActiveDivisionKey(overrideKey);
  return DIVISION_PROFILES[key] || DIVISION_PROFILES.WAREHOUSE;
}

/**
 * Automatically infers standard hospital UOM from medicine description
 */
function inferUomFromDescription(desc) {
  if (!desc) return 'Tablet';
  const u = String(desc).toUpperCase();

  if (u.includes('CAPSULE') || u.includes(' CAP ') || u.endsWith(' CAP')) return 'Capsule';
  if (u.includes('VIAL')) return 'Vial';
  if (u.includes('AMPULE') || u.includes('AMP ') || u.endsWith(' AMP')) return 'Ampule';
  if (u.includes('NEBULE') || u.includes('RESPIRATORY SOLUTION')) return 'Nebule';
  if (u.includes('SYRINGE') || u.includes('PRE-FILLED') || u.includes('PREFILLED')) return 'Syringe';
  if (u.includes('SACHET') || u.includes('POWDER FOR SUSPENSION')) return 'Sachet';
  if (u.includes('TUBE') || u.includes('OINTMENT') || u.includes('CREAM') || u.includes('GEL')) return 'Tube';
  if (u.includes('BOTTLE') || u.includes('SYRUP') || u.includes('SUSPENSION') || u.includes('ELIXIR') || u.includes('DROPS') || u.includes('OPHTHALMIC') || u.includes('SOLUTION') || u.includes('SHAMPOO')) return 'Bottle';
  if (u.includes('TABLET') || u.includes('TAB ') || u.endsWith(' TAB') || u.includes('CAPLET')) return 'Tablet';

  return 'Tablet';
}

/**
 * Normalizes medicine descriptions (removes prefixes like (C), (DON), (EP) and whitespace)
 */
function cleanGenericDesc(d) {
  return String(d || '').trim().toUpperCase()
    .replace(/^\([A-Z0-9\s-]+\)\s*/, '')
    .replace(/\s+/g, ' ');
}

/**
 * Extracts numeric code digits from code string (e.g. DMC001032 -> 001032)
 */
function extractNumericPart(code) {
  const match = String(code || '').match(/\d+/);
  return match ? match[0] : '';
}

/**
 * Automatically creates custom menu on spreadsheet open
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const activeProf = getActiveDivisionProfile();

  const editionSubMenu = ui.createMenu(`⚙️ App Edition (Current: ${activeProf.divisionLabel})`)
    .addItem('🏢 1. Set as Warehouse Edition', 'setDivisionWarehouseMenu')
    .addItem('🏥 2. Set as Storage Edition', 'setDivisionStorageMenu')
    .addItem('💊 3. Set as Dispensing Edition', 'setDivisionDispensingMenu');

  ui.createMenu(`🏥 Pharmacy Monitoring [${activeProf.divisionKey}]`)
    .addItem(`🚀 Open ${activeProf.divisionLabel} Manager (Sidebar)`, 'showSidebar')
    .addItem(`🖥️ Open ${activeProf.divisionLabel} Manager (Full Dialog)`, 'showDialog')
    .addSeparator()
    .addSubMenu(editionSubMenu)
    .addSeparator()
    .addItem('⚡ File Injection & FEFO Deduction', 'showFileInjectionDialog')
    .addItem('📥 Import Baseline from Master (Col AM)', 'showImportBaselineDialog')
    .addSeparator()
    .addItem('➖ Quick Stock-Out / Dispense', 'showStockOutDialog')
    .addItem('➕ Add Medicine or New Batch', 'showAddBatchDialog')
    .addItem('📑 Register Item in Master Formulary', 'showAddCatalogDialog')
    .addItem('🔄 Sync Medicine Catalog from 2026 INVENTORY D/M', 'syncMasterCatalogFromReferenceSheetMenu')
    .addItem('🔄 Restock 0-Qty Items', 'showRestockDialog')
    .addSeparator()
    .addItem('📋 View Stock-Out Audit Log', 'openLogSheet')
    .addItem('🔍 Track Medicine Audit Trail (Ledger)', 'showMedicineAuditTrailDialog')
    .addItem('🧹 Consolidate Identical Batches in Sheet', 'consolidateIdenticalSheetRows')
    .addItem('🛠️ Fix & Upgrade Stock-Out Log Sheet (12 Cols)', 'repairAndMigrateLogSheet')
    .addItem('🛠️ Ensure / Upgrade Sheet Columns (Option A + UOM)', 'migrateSheetToOptionA')
    .addItem('🧹 Clean Blank Rows & Consolidate Sheet', 'cleanAndConsolidateSheet')
    .addToUi();
}

function setDivisionEditionMenu_(divisionKey) {
  const ui = SpreadsheetApp.getUi();
  const cleanKey = String(divisionKey || '').trim().toUpperCase();
  if (!DIVISION_PROFILES[cleanKey]) {
    ui.alert('Invalid Edition', 'Unknown division key: ' + divisionKey, ui.ButtonSet.OK);
    return;
  }
  PropertiesService.getScriptProperties().setProperty('APP_DIVISION', cleanKey);
  const prof = DIVISION_PROFILES[cleanKey];
  onOpen();
  ui.alert(
    `${prof.icon} Edition Activated: ${prof.editionNumber}. ${prof.divisionLabel}`,
    `This Google Sheet & Web App is now configured as:\n\n` +
    `• Edition: ${prof.editionNumber}. ${prof.headerTitle}\n` +
    `• Quantity Label: ${prof.qtyColumnLabel}\n` +
    `• Recommended Daily Files: ${prof.recommendedFilesCode}\n\n` +
    `Refresh your open Web App tab to see the updated branding immediately.`,
    ui.ButtonSet.OK
  );
}

function setDivisionWarehouseMenu() { setDivisionEditionMenu_('WAREHOUSE'); }
function setDivisionStorageMenu() { setDivisionEditionMenu_('STORAGE'); }
function setDivisionDispensingMenu() { setDivisionEditionMenu_('DISPENSING'); }

/**
 * Admin RPC: Allows switching the spreadsheet's App Edition directly from the Web App UI with Admin Password
 */
function setAppDivisionEditionAdmin(password, divisionKey) {
  if (!isValidAdminPassword_(password)) {
    return { success: false, error: 'Invalid Admin Password. Edition change aborted.' };
  }
  const cleanKey = String(divisionKey || '').trim().toUpperCase();
  if (!DIVISION_PROFILES[cleanKey]) {
    return { success: false, error: 'Invalid division edition selected.' };
  }
  PropertiesService.getScriptProperties().setProperty('APP_DIVISION', cleanKey);
  const prof = getActiveDivisionProfile(cleanKey);
  return {
    success: true,
    divisionProfile: prof,
    message: `Switched this workbook to Edition ${prof.editionNumber}: ${prof.headerTitle} (${prof.badgeLabel})!`
  };
}

/**
 * Web App entrypoint (for standalone web app deployment)
 * Supports optional ?app=warehouse|storage|dispensing URL query override
 */
function doGet(e) {
  const rawQueryDiv = (e && e.parameter && (e.parameter.app || e.parameter.division))
    ? String(e.parameter.app || e.parameter.division).trim().toUpperCase()
    : '';
  const validQueryDiv = DIVISION_PROFILES[rawQueryDiv] ? rawQueryDiv : '';
  const activeProf = getActiveDivisionProfile(validQueryDiv);
  const tpl = HtmlService.createTemplateFromFile('Index');
  tpl.INITIAL_DIVISION_KEY = activeProf.divisionKey;
  tpl.URL_DIVISION_OVERRIDE = validQueryDiv;
  return tpl
    .evaluate()
    .setTitle(`[${activeProf.divisionKey}] ${activeProf.headerTitle} - ARMMC`)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Shows the application in the Google Sheets Sidebar
 */
function showSidebar() {
  const activeProf = getActiveDivisionProfile();
  const tpl = HtmlService.createTemplateFromFile('Index');
  tpl.INITIAL_DIVISION_KEY = activeProf.divisionKey;
  tpl.URL_DIVISION_OVERRIDE = '';
  const html = tpl
    .evaluate()
    .setTitle(`[${activeProf.divisionKey}] ${activeProf.headerTitle} - ARMMC`);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Shows the application in a large Modal Dialog
 */
function showDialog() {
  const activeProf = getActiveDivisionProfile();
  const tpl = HtmlService.createTemplateFromFile('Index');
  tpl.INITIAL_DIVISION_KEY = activeProf.divisionKey;
  tpl.URL_DIVISION_OVERRIDE = '';
  const html = tpl
    .evaluate()
    .setWidth(1200)
    .setHeight(820);
  SpreadsheetApp.getUi().showModalDialog(html, `${activeProf.icon} ${activeProf.headerTitle} - Amang Rodriguez Memorial Medical Center`);
}

function showStockOutDialog() {
  showDialog();
}
function showAddBatchDialog() {
  showDialog();
}
function showRestockDialog() {
  showDialog();
}
function showAddCatalogDialog() {
  showDialog();
}

/**
 * Helper to include HTML sub-files (CSS, JS)
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Navigates or focuses on the STOCK_OUT_LOG sheet
 */
function openLogSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (!logSheet) {
    logSheet = initLogSheet(ss);
  }
  ss.setActiveSheet(logSheet);
}

/**
 * Resolves the primary Inventory sheet and locates its headers
 * Option A Standard with UOM:
 * ITEM CODE | ITEM DESCRIPTION | BRAND NAME | UOM | QTY STORAGE | EXP DATE | ACQUISITION PRICE | DATE OUT
 */
function getInventorySheetInfo(targetGid) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = null;

  // 0. Try target GID (guarantees targeting the exact sheet tab the user is viewing)
  const desiredGid = targetGid || (CONFIG && CONFIG.TARGET_SHEET_GID);
  if (desiredGid) {
    const allSheets = ss.getSheets();
    for (let s of allSheets) {
      if (String(s.getSheetId()) === String(desiredGid)) {
        sheet = s;
        break;
      }
    }
  }

  // 1. Try CONFIG.MAIN_SHEET_NAME if defined (fallback if GID was not specified)
  if (!sheet && CONFIG.MAIN_SHEET_NAME) {
    sheet = ss.getSheetByName(CONFIG.MAIN_SHEET_NAME);
  }
  
  // 2. Try known aliases (Stocks, WAREHOUSE, STORAGE, DISPENSING, Stock, Inventory, etc.)
  if (!sheet) {
    const activeDiv = getActiveDivisionKey();
    const divFirstAliases = [activeDiv, activeDiv.charAt(0) + activeDiv.slice(1).toLowerCase()];
    const aliases = divFirstAliases.concat(CONFIG.STORAGE_SHEET_ALIASES || ['Stocks', 'STOCKS', 'stocks', 'Stock', 'WAREHOUSE', 'STORAGE', 'DISPENSING', 'Inventory', 'INVENTORY']);
    for (let alias of aliases) {
      sheet = ss.getSheetByName(alias);
      if (sheet) break;
    }
  }

  // 3. Fallback: Scan sheets, skipping logs, catalogs, and backups
  if (!sheet) {
    const sheets = ss.getSheets();
    for (let s of sheets) {
      const name = s.getName();
      const lower = name.trim().toLowerCase();
      if (name === CONFIG.LOG_SHEET_NAME || lower.includes('log')) continue;
      if (CONFIG.MASTER_DCI_SHEET_NAME && name === CONFIG.MASTER_DCI_SHEET_NAME) continue;
      if (lower === 'medicine' || lower === 'medicines' || lower === 'sheet1' || lower === 'sheet 1' || lower.includes('catalog') || lower.includes('dci') || lower.includes('formulary')) continue;
      if (lower.includes('backup') || lower.includes('copy') || lower.includes('old') || lower.includes('archive') || lower.includes('snapshot') || lower.includes('temp')) continue;
      
      const data = s.getDataRange().getValues();
      if (data.length > 0) {
        const headerRow = data[0].map(c => String(c).trim().toUpperCase());
        if (headerRow.some(h => h.includes('ITEM CODE') || h.includes('ITEM_CODE') || h.includes('CODE'))) {
          sheet = s;
          break;
        }
      }
    }
  }

  if (!sheet) {
    sheet = ss.getSheets()[0];
  }

  const dataRange = sheet.getDataRange();
  let values = dataRange.getValues();
  
  // If sheet is completely blank or Row 1 is empty, auto-initialize standard headers
  const isSheetEmpty = values.length === 0 || (values.length === 1 && values[0].every(c => !String(c).trim()));
  if (isSheetEmpty) {
    const standardHeaders = [
      'ITEM CODE', 'ITEM DESCRIPTION', 'BRAND NAME', 'UOM',
      'QTY STORAGE', 'EXP DATE', 'ACQUISITION PRICE', 'DATE OUT', 'BATCH ID'
    ];
    sheet.getRange(1, 1, 1, 9).setValues([standardHeaders])
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setBackground('#f3f4f6');
    sheet.setFrozenRows(1);
    values = sheet.getDataRange().getValues();
  }

  // Find column indices
  let headerRow = values[0];
  const hasCodeHeader = headerRow.some(h => String(h).toUpperCase().includes('CODE'));
  if (!hasCodeHeader && headerRow.every(h => !String(h).trim())) {
    const standardHeaders = [
      'ITEM CODE', 'ITEM DESCRIPTION', 'BRAND NAME', 'UOM',
      'QTY STORAGE', 'EXP DATE', 'ACQUISITION PRICE', 'DATE OUT', 'BATCH ID'
    ];
    sheet.getRange(1, 1, 1, 9).setValues([standardHeaders])
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setBackground('#f3f4f6');
    sheet.setFrozenRows(1);
    values = sheet.getDataRange().getValues();
    headerRow = values[0];
  }
  let colCode = -1, colDesc = -1, colBrand = -1, colUom = -1, colQty = -1, colExp = -1, colPrice = -1, colDateOut = -1, colBatchId = -1, colRemarks = -1;

  for (let j = 0; j < headerRow.length; j++) {
    const h = String(headerRow[j]).trim().toUpperCase();
    if (colCode === -1 && (h.includes('CODE') || h.includes('ITEM CODE'))) colCode = j;
    if (colDesc === -1 && (h.includes('DESC') || h.includes('DESCRIPTION') || h.includes('GENERIC'))) colDesc = j;
    if (colBrand === -1 && (h.includes('BRAND') || h.includes('TRADE'))) colBrand = j;
    if (colUom === -1 && (h === 'UOM' || h.includes('UNIT OF MEASURE') || h === 'UNIT' || h.includes('MEASURE'))) colUom = j;
    if (colQty === -1 && (h.includes('QTY') || h.includes('STORAGE') || h.includes('WAREHOUSE') || h.includes('DISPENSING') || h.includes('QUANTITY') || h.includes('STOCK') || h.includes('COUNT') || h.includes('ACTUAL'))) colQty = j;
    if (colExp === -1 && (h.includes('EXP') || h.includes('DATE') || h.includes('EXPIRY')) && !h.includes('OUT')) colExp = j;
    if (colPrice === -1 && (h.includes('PRICE') || h.includes('COST') || h.includes('ACQUISITION'))) colPrice = j;
    if (colDateOut === -1 && (h.includes('DATE OUT') || h.includes('DATE_OUT') || h.includes('OUT DATE') || h.includes('DISPENSED DATE'))) colDateOut = j;
    if (colBatchId === -1 && (h.includes('BATCH ID') || h.includes('BATCH_ID') || h === 'UID' || h.includes('UNIQUE ID'))) colBatchId = j;
    if (colRemarks === -1 && (h === 'REMARKS' || h === 'REMARK' || h.includes('REMARKS'))) colRemarks = j;
  }

  // Fallbacks if columns are not explicitly labeled
  if (colCode === -1) colCode = 0;
  if (colDesc === -1) colDesc = 1;

  // If Option A layout with UOM is present:
  if (colBrand !== -1 && colUom !== -1) {
    if (colQty === -1) colQty = 4;
    if (colExp === -1) colExp = 5;
    if (colPrice === -1) colPrice = 6;
    if (colDateOut === -1 && headerRow.length >= 8) colDateOut = 7;
    if (colBatchId === -1 && headerRow.length >= 9) colBatchId = 8;
  } else if (colBrand !== -1) {
    // Option A without UOM fallback
    if (colQty === -1) colQty = 3;
    if (colExp === -1) colExp = 4;
    if (colPrice === -1) colPrice = 5;
    if (colDateOut === -1 && headerRow.length >= 7) colDateOut = 6;
    if (colBatchId === -1 && headerRow.length >= 8) colBatchId = 7;
  } else {
    // Legacy 4-column fallback: Code(0), Desc(1), Qty(2), Exp(3)
    if (colQty === -1) colQty = 2;
    if (colExp === -1) colExp = 3;
  }

  return {
    sheet: sheet,
    sheetName: sheet.getName(),
    values: values,
    colCode: colCode,
    colDesc: colDesc,
    colBrand: colBrand,
    colUom: colUom,
    colQty: colQty,
    colExp: colExp,
    colPrice: colPrice,
    colDateOut: colDateOut,
    colBatchId: colBatchId,
    colRemarks: colRemarks
  };
}

/**
 * AppSheet-style Unique ID generator (UNIQUEID())
 * Produces an 8-character unique alphanumeric key (e.g., BID-7K9F2A41)
 */
function generateUniqueBatchId() {
  const chars = '23456789ABCDEFGHJKLMNPQRSTUVWXYZ';
  let uid = 'BID-';
  for (let i = 0; i < 8; i++) {
    uid += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return uid;
}

/**
 * Migration Helper: Upgrades the current inventory sheet to Option A layout with UOM:
 * Column A: ITEM CODE
 * Column B: ITEM DESCRIPTION
 * Column C: BRAND NAME
 * Column D: UOM (Dropdown list: Tablet, Capsule, Vial, etc.)
 * Column E: QTY STORAGE
 * Column F: EXP DATE
 * Column G: ACQUISITION PRICE (Repository only)
 * Column H: DATE OUT (Last Dispensed Date)
 */
function migrateSheetToOptionA() {
  const ui = SpreadsheetApp.getUi();
  try {
    const info = getInventorySheetInfo();
    const sheet = info.sheet;

    // Ensure sheet has at least 8 columns
    while (sheet.getMaxColumns() < 8) {
      sheet.insertColumnAfter(sheet.getMaxColumns());
    }

    const checkCols = Math.max(sheet.getLastColumn(), 14);
    const headerRow = sheet.getRange(1, 1, 1, checkCols).getValues()[0];
    const upperHeaders = headerRow.map(h => String(h).trim().toUpperCase());

    // 1. Ensure BRAND NAME is at Column C (index 3)
    const brandColIdx = upperHeaders.findIndex(h => h.includes('BRAND'));
    if (brandColIdx === -1) {
      sheet.insertColumnAfter(2);
      sheet.getRange(1, 3).setValue('BRAND NAME').setFontWeight('bold');
    } else if (brandColIdx !== 2) {
      sheet.getRange(1, 3).setValue('BRAND NAME').setFontWeight('bold');
    }

    // Refresh headers after possible brand insertion
    const curHeaders = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 14)).getValues()[0];
    const curUpper = curHeaders.map(h => String(h).trim().toUpperCase());

    // 2. Ensure UOM is at Column D (index 4)
    const uomColIdx = curUpper.findIndex(h => h === 'UOM' || h.includes('UNIT OF MEASURE') || h === 'UNIT');
    if (uomColIdx === -1) {
      sheet.insertColumnAfter(3);
      sheet.getRange(1, 4).setValue('UOM').setFontWeight('bold').setHorizontalAlignment('center');
    } else if (uomColIdx !== 3) {
      sheet.getRange(1, 4).setValue('UOM').setFontWeight('bold').setHorizontalAlignment('center');
    }

    // Apply native Google Sheets Data Validation dropdown (Tablet, Capsule, Vial, etc.) to Column D
    const maxRows = sheet.getMaxRows();
    if (maxRows > 1) {
      const uomRule = SpreadsheetApp.newDataValidation()
        .requireValueInList(CONFIG.STANDARD_UOM_LIST, true)
        .setAllowInvalid(true)
        .build();
      sheet.getRange(2, 4, maxRows - 1, 1).setDataValidation(uomRule).setHorizontalAlignment('center');

      // Pre-fill empty UOMs for existing rows by auto-detecting from Description
      const dataVals = sheet.getRange(2, 1, maxRows - 1, 4).getValues();
      for (let r = 0; r < dataVals.length; r++) {
        const itemCode = String(dataVals[r][0] || '').trim();
        if (!itemCode) continue;
        const currentUom = String(dataVals[r][3] || '').trim();
        if (!currentUom) {
          const desc = String(dataVals[r][1] || '').trim();
          const detected = inferUomFromDescription(desc);
          if (detected) {
            sheet.getRange(r + 2, 4).setValue(detected);
          }
        }
      }
    }

    // 3. Clear any stray ACQUISITION PRICE headers that may have landed in Column I, J, K
    for (let c = 9; c <= Math.max(sheet.getLastColumn(), 14); c++) {
      const val = String(sheet.getRange(1, c).getValue()).trim().toUpperCase();
      if (val.includes('PRICE') || val.includes('ACQUISITION')) {
        sheet.getRange(1, c).clearContent();
      }
    }

    // 4. Ensure Column E is QTY STORAGE
    sheet.getRange(1, 5).setValue('QTY STORAGE').setFontWeight('bold').setHorizontalAlignment('right');
    if (maxRows > 1) {
      sheet.getRange(2, 5, maxRows - 1, 1).setNumberFormat('#,##0').setHorizontalAlignment('right');
    }

    // 5. Ensure Column F is EXP DATE with mmm-yy date format and upgrade existing text dates to true Date objects
    sheet.getRange(1, 6).setValue('EXP DATE').setFontWeight('bold').setHorizontalAlignment('center');
    if (maxRows > 1) {
      sheet.getRange(2, 6, maxRows - 1, 1).setNumberFormat('dd/MM/yyyy').setHorizontalAlignment('center');
      const ssTz = sheet.getParent().getSpreadsheetTimeZone();
      const expRange = sheet.getRange(2, 6, maxRows - 1, 1);
      const expValues = expRange.getValues();
      for (let r = 0; r < expValues.length; r++) {
        const raw = expValues[r][0];
        if (raw && !(raw instanceof Date)) {
          const parsed = getExpiryDateObject(raw, ssTz);
          if (parsed) {
            sheet.getRange(r + 2, 6).setValue(parsed);
          }
        }
      }
    }

    // 6. Explicitly place ACQUISITION PRICE in Column G (Column 7)
    sheet.getRange(1, 7).setValue('ACQUISITION PRICE').setFontWeight('bold').setHorizontalAlignment('right');
    if (maxRows > 1) {
      sheet.getRange(2, 7, maxRows - 1, 1).setNumberFormat('"₱"#,##0.00');
    }

    // 7. Explicitly place DATE OUT in Column H (Column 8)
    sheet.getRange(1, 8).setValue('DATE OUT').setFontWeight('bold').setHorizontalAlignment('center');
    if (maxRows > 1) {
      sheet.getRange(2, 8, maxRows - 1, 1).setNumberFormat('@').setHorizontalAlignment('center');
    }

    ui.alert(
      'Option A Setup Complete',
      'The sheet columns have been confirmed:\n\n' +
      '• Column A: ITEM CODE\n' +
      '• Column B: ITEM DESCRIPTION\n' +
      '• Column C: BRAND NAME\n' +
      '• Column D: UOM (Dropdown list: Tablet, Capsule, Vial, etc.)\n' +
      '• Column E: QTY STORAGE\n' +
      '• Column F: EXP DATE\n' +
      '• Column G: ACQUISITION PRICE (Repository only)\n' +
      '• Column H: DATE OUT (Last Dispensed Date)\n\n' +
      'Unit of Measure (UOM) dropdown is now active in Google Sheets!',
      ui.ButtonSet.OK
    );
  } catch (err) {
    ui.alert('Error', 'Migration failed: ' + err.message, ui.ButtonSet.OK);
  }
}

/**
 * Fetches all inventory records with parsed quantities, row numbers, brand name, price, and expiry status
 */
function getInventoryData(divisionOverride) {
  try {
    const activeProfile = getActiveDivisionProfile(divisionOverride);
    let info = getInventorySheetInfo();
    const rows = [];
    const ssTz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    const currentYear = parseInt(Utilities.formatDate(new Date(), ssTz, 'yyyy'), 10) || new Date().getFullYear();
    const nextYear = currentYear + 1;

    // AppSheet-style UNIQUEID() Hardening: Auto-ensure 'BATCH ID' column & stamp permanent BID-XXXXXXXX on unstamped rows
    if (info.values.length > 1) {
      let needsBatchIdStamp = (info.colBatchId === -1);
      if (!needsBatchIdStamp) {
        for (let r = 1; r < info.values.length; r++) {
          const cVal = String(info.values[r][info.colCode] || '').trim();
          const bVal = String(info.values[r][info.colBatchId] || '').trim();
          if (cVal && !bVal) {
            needsBatchIdStamp = true;
            break;
          }
        }
      }

      if (needsBatchIdStamp) {
        const stampLock = LockService.getScriptLock();
        if (stampLock.tryLock(3000)) {
          try {
            info = getInventorySheetInfo();
            let batchCol = info.colBatchId;
            if (batchCol === -1) {
              batchCol = info.values[0].length;
              info.sheet.getRange(1, batchCol + 1)
                .setValue('BATCH ID')
                .setFontWeight('bold')
                .setHorizontalAlignment('center');
              info.colBatchId = batchCol;
            }
            const usedIds = new Set();
            const batchColOut = [];
            let stampedAny = false;
            for (let r = 1; r < info.values.length; r++) {
              const cVal = String(info.values[r][info.colCode] || '').trim();
              let curBid = batchCol < info.values[r].length ? String(info.values[r][batchCol] || '').trim() : '';
              if (cVal && (!curBid || usedIds.has(curBid))) {
                do {
                  curBid = generateUniqueBatchId();
                } while (usedIds.has(curBid));
                stampedAny = true;
              }
              if (curBid) usedIds.add(curBid);
              batchColOut.push([curBid]);
              info.values[r][batchCol] = curBid;
            }
            if (stampedAny && batchColOut.length > 0) {
              info.sheet.getRange(2, batchCol + 1, batchColOut.length, 1)
                .setValues(batchColOut)
                .setHorizontalAlignment('center');
            }
          } catch (stampErr) {
            // Non-fatal if user has read-only view permissions; fallback IDs still work
          } finally {
            stampLock.releaseLock();
          }
        }
      }
    }

    for (let i = 1; i < info.values.length; i++) {
      const row = info.values[i];
      const code = String(row[info.colCode] || '').trim();
      if (!code) continue; // Skip empty rows

      const desc = String(row[info.colDesc] || '').trim();
      const brand = info.colBrand !== -1 ? String(row[info.colBrand] || '').trim() : '';
      const uom = info.colUom !== -1 ? String(row[info.colUom] || '').trim() : '';
      const rawQty = row[info.colQty];
      const rawExpVal = row[info.colExp];
      const rawPrice = info.colPrice !== -1 ? row[info.colPrice] : 0;

      // Clean quantity
      let cleanQty = 0;
      if (typeof rawQty === 'number' && !isNaN(rawQty)) {
        cleanQty = rawQty;
      } else {
        const parsed = parseFloat(String(rawQty || '').replace(/[^0-9.-]/g, ''));
        cleanQty = isNaN(parsed) ? 0 : parsed;
      }

      // Clean acquisition price
      let cleanPrice = 0;
      if (typeof rawPrice === 'number' && !isNaN(rawPrice)) {
        cleanPrice = rawPrice;
      } else {
        const parsedPrice = parseFloat(String(rawPrice || '').replace(/[^0-9.-]/g, ''));
        cleanPrice = isNaN(parsedPrice) ? 0 : parsedPrice;
      }

      // Parse expiration robustly (handles Date objects, timestamps, strings like 'Feb-27' or '2027-02-01', and 'PENDING COUNT')
      let expYear = null;
      let expLabel = 'NO EXPIRY';
      let isPendingCount = false;

      if (rawExpVal instanceof Date) {
        expLabel = Utilities.formatDate(rawExpVal, ssTz, 'MMM-yy');
        expYear = parseInt(Utilities.formatDate(rawExpVal, ssTz, 'yyyy'), 10);
      } else if (rawExpVal) {
        const strExp = String(rawExpVal).trim();
        const strExpUpper = strExp.toUpperCase();
        if (strExpUpper.includes('PENDING') || strExpUpper === 'PENDING COUNT' || strExpUpper === 'UNVERIFIED') {
          isPendingCount = true;
          expLabel = 'PENDING COUNT';
        } else {
          // Check for format MMM-yy (e.g. Feb-27, May-30)
          const matchShort = strExp.match(/^([A-Za-z]{3})-(\d{2})$/);
          if (matchShort) {
            expYear = 2000 + parseInt(matchShort[2], 10);
            const m = matchShort[1].charAt(0).toUpperCase() + matchShort[1].slice(1).toLowerCase();
            expLabel = `${m}-${matchShort[2]}`;
          } else {
            const parsedD = new Date(strExp);
            if (!isNaN(parsedD.getTime()) && strExp.length > 8) {
              expLabel = Utilities.formatDate(parsedD, ssTz, 'MMM-yy');
              expYear = parseInt(Utilities.formatDate(parsedD, ssTz, 'yyyy'), 10);
            } else {
              const matchYr = strExp.match(/20(\d{2})/);
              if (matchYr) {
                expYear = 2000 + parseInt(matchYr[1], 10);
              }
              expLabel = strExp || 'NO EXPIRY';
            }
          }
        }
      }

      let expStatus = 'SAFE'; // CRITICAL_2026 (currentYear), NEAR_2027 (nextYear), SAFE, EXPIRED, NO_EXPIRY, PENDING_COUNT
      if (isPendingCount) {
        expStatus = 'PENDING_COUNT';
      } else if (!expYear) {
        expStatus = 'NO_EXPIRY';
      } else if (expYear < currentYear) {
        expStatus = 'EXPIRED';
      } else if (expYear === currentYear) {
        expStatus = 'CRITICAL_2026';
      } else if (expYear === nextYear) {
        expStatus = 'NEAR_2027';
      } else {
        expStatus = 'SAFE';
      }

      const isDonation = code.startsWith('DMDON') || code.startsWith('DMCSP');

      // Format Date Out cleanly (YYYY-MM-DD) & separate Remarks
      let dateOutStr = '';
      let remarksStr = (info.colRemarks !== -1 && row[info.colRemarks]) ? String(row[info.colRemarks]).trim() : '';
      if (info.colDateOut !== -1 && row[info.colDateOut]) {
        const rawDateOut = row[info.colDateOut];
        if (rawDateOut instanceof Date) {
          dateOutStr = Utilities.formatDate(rawDateOut, ssTz, 'yyyy-MM-dd');
        } else {
          const sOut = String(rawDateOut).trim();
          if (sOut.startsWith('📦 From') || /^From\s+(Warehouse|Storage)/i.test(sOut)) {
            if (!remarksStr) remarksStr = sOut;
          } else {
            dateOutStr = sOut;
          }
        }
      }

      let batchId = '';
      if (info.colBatchId !== -1 && row[info.colBatchId]) {
        batchId = String(row[info.colBatchId]).trim();
      }
      if (!batchId) {
        batchId = `BID-${code.replace(/[^A-Za-z0-9]/g, '').slice(0, 8)}-${(brand || 'GEN').replace(/[^A-Za-z0-9]/g, '').slice(0, 3)}-${i + 1}`;
      }

      rows.push({
        batchId: batchId,
        rowIndex: i + 1, // 1-based row index in Google Sheet
        itemCode: code,
        itemDesc: desc,
        brandName: brand,
        uom: uom || inferUomFromDescription(desc),
        qty: cleanQty,
        expDate: expLabel,
        expYear: expYear,
        expStatus: expStatus,
        acquisitionPrice: cleanPrice,
        dateOut: dateOutStr,
        remarks: remarksStr,
        isDonation: isDonation,
        isZeroStock: cleanQty <= 0
      });
    }

    const masterCatalogRes = getMasterDciCatalog();

    return {
      success: true,
      sheetName: info.sheetName,
      totalCount: rows.length,
      hasBrandColumn: info.colBrand !== -1,
      hasUomColumn: info.colUom !== -1,
      hasPriceColumn: info.colPrice !== -1,
      hasDateOutColumn: info.colDateOut !== -1,
      items: rows,
      catalog: masterCatalogRes.catalog || [],
      uomList: CONFIG.STANDARD_UOM_LIST,
      currentYear: currentYear,
      nextYear: nextYear,
      divisionProfile: activeProfile,
      allDivisionProfiles: DIVISION_PROFILES,
      siblingAppUrls: CONFIG.SIBLING_APP_URLS || {}
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Fetches the master list of DCI Codes and Generic Descriptions from 'Medicine' (or 'Sheet1')
 * Column A: DCI Code (Item Code)
 * Column B: Generic Description & Strength
 */
function getMasterDciCatalog() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = null;

    if (CONFIG.MASTER_DCI_SHEET_NAME) {
      sheet = ss.getSheetByName(CONFIG.MASTER_DCI_SHEET_NAME);
    }
    if (!sheet) {
      sheet = ss.getSheetByName('Medicine') || ss.getSheetByName('medicine') || ss.getSheetByName('Sheet1') || ss.getSheetByName('Sheet 1');
    }
    if (!sheet) {
      const sheets = ss.getSheets();
      for (let s of sheets) {
        const sName = s.getName().trim().toLowerCase();
        if (sName === 'medicine' || sName === 'medicines' || sName === 'sheet1' || sName === 'sheet 1' || sName.includes('catalog') || sName.includes('dci') || sName.includes('formulary')) {
          sheet = s;
          break;
        }
      }
    }

    if (!sheet) {
      return { success: false, catalog: [], message: "Master DCI tab ('Medicine' or 'Sheet1') not found." };
    }

    const data = sheet.getDataRange().getValues();
    if (!data || data.length === 0) {
      return { success: true, catalog: [] };
    }

    const catalog = [];
    const seenCodes = new Set();

    for (let i = 0; i < data.length; i++) {
      const row = data[i];
      const rawCode = String(row[0] || '').trim();
      const rawDesc = String(row[1] || '').trim();

      if (!rawCode) continue;

      // Skip header row if it contains header text like "CODE" or "DESCRIPTION"
      if (i === 0 && (rawCode.toUpperCase().includes('CODE') || rawDesc.toUpperCase().includes('DESC'))) {
        continue;
      }

      const upperCode = rawCode.toUpperCase();
      if (!seenCodes.has(upperCode)) {
        seenCodes.add(upperCode);
        catalog.push({
          code: rawCode,
          desc: rawDesc
        });
      }
    }

    // Sort alphabetically by Generic Description
    catalog.sort((a, b) => a.desc.localeCompare(b.desc));

    return {
      success: true,
      catalog: catalog,
      totalCount: catalog.length
    };
  } catch (err) {
    return { success: false, catalog: [], error: err.message };
  }
}

/**
 * Adds a new medicine (DCI Code and Generic Description) to the 'Medicine' master catalog tab.
 * Column A: DCI Code (Item Code)
 * Column B: Generic Description & Strength
 * Prevents duplicates by case-insensitive DCI Code check.
 */
function addMedicineToMasterCatalog(payload) {
  try {
    const { itemCode, itemDesc } = payload || {};
    if (!itemCode || !String(itemCode).trim()) {
      throw new Error("Item Code / DCI Code is required.");
    }
    if (!itemDesc || !String(itemDesc).trim()) {
      throw new Error("Generic Description & Strength is required.");
    }

    const cleanCode = String(itemCode).trim().toUpperCase();
    const cleanDesc = String(itemDesc).trim().toUpperCase();

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = null;
    if (CONFIG.MASTER_DCI_SHEET_NAME) {
      sheet = ss.getSheetByName(CONFIG.MASTER_DCI_SHEET_NAME);
    }
    if (!sheet) {
      sheet = ss.getSheetByName('Medicine') || ss.getSheetByName('medicine') || ss.getSheetByName('Sheet1') || ss.getSheetByName('Sheet 1');
    }
    if (!sheet) {
      const sheets = ss.getSheets();
      for (let s of sheets) {
        const sName = s.getName().trim().toLowerCase();
        if (sName === 'medicine' || sName === 'medicines' || sName === 'sheet1' || sName === 'sheet 1' || sName.includes('catalog') || sName.includes('dci') || sName.includes('formulary')) {
          sheet = s;
          break;
        }
      }
    }

    if (!sheet) {
      // If no catalog sheet exists at all, create 'Medicine' tab
      sheet = ss.insertSheet('Medicine');
      sheet.getRange(1, 1, 1, 2).setValues([['DCI CODE', 'GENERIC DESCRIPTION & STRENGTH']])
        .setFontWeight('bold')
        .setBackground('#f3f4f6');
      sheet.setFrozenRows(1);
    }

    const data = sheet.getDataRange().getValues();
    let codeColIdx = 0;
    let descColIdx = 1;
    let startRow = 0;

    if (data.length > 0) {
      const h0 = String(data[0][0] || '').trim().toUpperCase();
      const h1 = String(data[0][1] || '').trim().toUpperCase();
      if (h0.includes('CODE') || h1.includes('DESC')) {
        startRow = 1;
      }

      // Check for duplicate code
      for (let i = startRow; i < data.length; i++) {
        const existingCode = String(data[i][codeColIdx] || '').trim().toUpperCase();
        if (existingCode === cleanCode) {
          const existingDesc = String(data[i][descColIdx] || '').trim();
          return {
            success: true,
            alreadyExisted: true,
            code: cleanCode,
            desc: existingDesc || cleanDesc,
            message: `[${cleanCode}] already exists in Master Catalog: ${existingDesc || cleanDesc}`
          };
        }
      }
    }

    // Append to the last row of the catalog sheet
    const nextRow = sheet.getLastRow() + 1;
    sheet.getRange(nextRow, 1).setValue(cleanCode).setHorizontalAlignment('left');
    sheet.getRange(nextRow, 2).setValue(cleanDesc).setHorizontalAlignment('left');

    return {
      success: true,
      alreadyExisted: false,
      code: cleanCode,
      desc: cleanDesc,
      message: `Successfully registered [${cleanCode}] ${cleanDesc} into Medicine Master Catalog!`
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Smart Add Medicine or New Batch
 * If itemCode exists, finds the last occurrence and inserts a row directly below it!
 * If itemCode does not exist, appends to the end of the inventory list.
 * Supports Brand Name and Acquisition Price per batch.
 */
function addNewMedicineOrBatch(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000); // Concurrency guard for multi-mobile simultaneous encoders
  try {
    const { itemCode, itemDesc, brandName, qty, expDate, acquisitionPrice } = payload;
    if (!itemCode || !itemDesc) {
      throw new Error("Item Code (DCI) and Generic Description are required.");
    }
    if (!brandName || String(brandName).trim() === '') {
      throw new Error("Brand Name is required for every batch delivery.");
    }

    const cleanCode = String(itemCode).trim();
    const cleanDesc = String(itemDesc).trim();
    const cleanBrand = String(brandName).trim();
    const cleanUom = String(payload.uom || inferUomFromDescription(cleanDesc)).trim();
    const cleanQty = parseFloat(String(qty).replace(/[^0-9.-]/g, '')) || 0;
    const cleanExp = String(expDate || '').trim();
    const cleanPrice = parseFloat(String(acquisitionPrice || '0').replace(/[^0-9.-]/g, '')) || 0;

    // Auto-enroll into Medicine Master Catalog if not already registered
    try {
      addMedicineToMasterCatalog({ itemCode: cleanCode, itemDesc: cleanDesc });
    } catch (catErr) {
      console.warn("Could not auto-enroll into master catalog: " + catErr.message);
    }

    const info = getInventorySheetInfo();
    const sheet = info.sheet;
    const values = info.values;

    // Search for existing item occurrences and their expiry scores for FEFO ordering
    const existingBatches = [];
    const ssTz = sheet.getParent().getSpreadsheetTimeZone();
    const formattedExp = normalizeExpiryString(cleanExp, ssTz);
    const newExpScore = getExpiryComparableScore(cleanExp, ssTz);

    for (let i = 1; i < values.length; i++) {
      const code = String(values[i][info.colCode] || '').trim().toUpperCase();
      if (code === cleanCode.toUpperCase()) {
        const rawExp = values[i][info.colExp];
        const score = getExpiryComparableScore(rawExp, ssTz);
        existingBatches.push({
          rowIndex: i + 1, // 1-based index in sheet
          expScore: score,
          brand: info.colBrand !== -1 ? String(values[i][info.colBrand] || '').trim() : '',
          uom: info.colUom !== -1 ? String(values[i][info.colUom] || '').trim() : '',
          expStr: normalizeExpiryString(rawExp, ssTz)
        });
      }
    }

    let insertedRowIndex = -1;
    let mode = '';

    if (existingBatches.length > 0) {
      // FEFO (First-Expired, First-Out): Find first existing batch that expires LATER than new incoming batch
      const laterBatch = existingBatches.find(b => b.expScore > newExpScore);

      if (laterBatch) {
        // Insert directly ABOVE the later expiring batch so nearest expiry appears first
        sheet.insertRowBefore(laterBatch.rowIndex);
        insertedRowIndex = laterBatch.rowIndex;
        mode = `FEFO Priority: Placed at Row ${insertedRowIndex} above ${laterBatch.brand || 'existing batch'} [${laterBatch.expStr}]`;
      } else {
        // If new batch expires later than or equal to all existing batches, insert below the last batch
        const lastBatch = existingBatches[existingBatches.length - 1];
        sheet.insertRowAfter(lastBatch.rowIndex);
        insertedRowIndex = lastBatch.rowIndex + 1;
        mode = `FEFO Placed: Inserted at Row ${insertedRowIndex} below existing batches`;
      }
    } else {
      // New item: Find first available empty data row (starts at Row 2, never skips down)
      insertedRowIndex = findNextAvailableRow(sheet, info);
      mode = `Added as brand new medicine at Row ${insertedRowIndex}`;
    }

    // 1. Item Code (Left)
    sheet.getRange(insertedRowIndex, info.colCode + 1)
      .setValue(cleanCode)
      .setHorizontalAlignment('left');

    // 2. Generic Name (Left)
    sheet.getRange(insertedRowIndex, info.colDesc + 1)
      .setValue(cleanDesc)
      .setHorizontalAlignment('left');

    // 3. Brand Name (Left)
    if (info.colBrand !== -1) {
      sheet.getRange(insertedRowIndex, info.colBrand + 1)
        .setValue(cleanBrand)
        .setHorizontalAlignment('left');
    }

    // 4. Unit of Measure (UOM) (Center)
    if (info.colUom !== -1) {
      const uomCell = sheet.getRange(insertedRowIndex, info.colUom + 1);
      uomCell.setValue(cleanUom).setHorizontalAlignment('center');
      const uomRule = SpreadsheetApp.newDataValidation()
        .requireValueInList(CONFIG.STANDARD_UOM_LIST, true)
        .setAllowInvalid(true)
        .build();
      uomCell.setDataValidation(uomRule);
    }

    // 5. Storage Quantity (Right aligned, formatted as #,##0)
    sheet.getRange(insertedRowIndex, info.colQty + 1)
      .setValue(cleanQty)
      .setNumberFormat('#,##0')
      .setHorizontalAlignment('right');
    
    // 6. Expiry Date (Proper Date object with mmm-yy number format for true Sheet date representation)
    const expDateObj = getExpiryDateObject(cleanExp, ssTz);
    if (expDateObj) {
      sheet.getRange(insertedRowIndex, info.colExp + 1)
        .setValue(expDateObj)
        .setNumberFormat('dd/MM/yyyy')
        .setHorizontalAlignment('center');
    } else {
      sheet.getRange(insertedRowIndex, info.colExp + 1)
        .setNumberFormat('@')
        .setValue(formattedExp)
        .setHorizontalAlignment('center');
    }

    // 7. Acquisition Price (Right aligned, formatted as ₱#,##0.00)
    if (info.colPrice !== -1) {
      sheet.getRange(insertedRowIndex, info.colPrice + 1)
        .setValue(cleanPrice)
        .setNumberFormat('"₱"#,##0.00')
        .setHorizontalAlignment('right');
    }

    // 8. Date Out (Empty for newly added batch)
    if (info.colDateOut !== -1) {
      sheet.getRange(insertedRowIndex, info.colDateOut + 1)
        .setValue('')
        .setHorizontalAlignment('center');
    }

    // 9. Unique Batch Identifier (AppSheet UNIQUEID style)
    const newBatchId = generateUniqueBatchId();
    if (info.colBatchId !== -1) {
      sheet.getRange(insertedRowIndex, info.colBatchId + 1)
        .setValue(newBatchId)
        .setHorizontalAlignment('center');
    } else if (sheet.getMaxColumns() >= 9) {
      sheet.getRange(insertedRowIndex, 9)
        .setValue(newBatchId)
        .setHorizontalAlignment('center');
    }

    return {
      success: true,
      message: `Successfully saved: [${cleanCode}] ${cleanDesc} (${cleanBrand} - ${cleanUom})`,
      mode: mode,
      insertedRowIndex: insertedRowIndex,
      batchId: newBatchId
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}



/**
 * Converts any expiry value (Date object, 'YYYY-MM', 'YYYY-MM-DD', 'MMM-yy') into a JavaScript Date object.
 * By pharmaceutical convention, expiration is anchored to the last day of the given month.
 */
function getExpiryDateObject(val, tz) {
  if (!val) return null;
  if (val instanceof Date) return val;
  const s = String(val).trim();
  if (!s || s.toUpperCase() === 'NO EXPIRY' || s.toUpperCase() === 'N/A') return null;

  const monthMap = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12
  };

  // 1. Check YYYY-MM (e.g. '2028-12')
  const mIsoMonth = s.match(/^(\d{4})-(\d{1,2})$/);
  if (mIsoMonth) {
    const yr = parseInt(mIsoMonth[1], 10);
    const mo = parseInt(mIsoMonth[2], 10);
    const lastDay = new Date(yr, mo, 0).getDate();
    return new Date(yr, mo - 1, lastDay, 12, 0, 0); // midday avoids timezone boundary drift
  }

  // 2. Check YYYY-MM-DD
  const mIsoDay = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (mIsoDay) {
    const yr = parseInt(mIsoDay[1], 10);
    const mo = parseInt(mIsoDay[2], 10);
    const day = parseInt(mIsoDay[3], 10);
    return new Date(yr, mo - 1, day, 12, 0, 0);
  }

  // 3. Check MMM-yy (e.g. 'Feb-28', 'Dec-28')
  const mShort = s.match(/^([A-Za-z]{3})-(\d{2})$/);
  if (mShort) {
    const mo = monthMap[mShort[1].toLowerCase()];
    if (mo) {
      const yr = 2000 + parseInt(mShort[2], 10);
      const lastDay = new Date(yr, mo, 0).getDate();
      return new Date(yr, mo - 1, lastDay, 12, 0, 0);
    }
  }

  // 4. Check MMM-yyyy (e.g. 'Feb-2028')
  const mLong = s.match(/^([A-Za-z]{3})-(\d{4})$/);
  if (mLong) {
    const mo = monthMap[mLong[1].toLowerCase()];
    if (mo) {
      const yr = parseInt(mLong[2], 10);
      const lastDay = new Date(yr, mo, 0).getDate();
      return new Date(yr, mo - 1, lastDay, 12, 0, 0);
    }
  }

  // 5. Fallback date parse
  const d = new Date(s);
  if (!isNaN(d.getTime())) {
    return d;
  }

  return null;
}

/**
 * Normalizes expiry strings (e.g. "may-30" -> "May-30") and handles Date objects using Spreadsheet timezone
 */
function normalizeExpiryString(inputVal, tz) {
  if (!inputVal) return 'NO EXPIRY';
  if (inputVal instanceof Date) {
    return Utilities.formatDate(inputVal, tz || Session.getScriptTimeZone(), 'MMM-yy');
  }
  const str = String(inputVal).trim();
  if (!str) return 'NO EXPIRY';
  if (str.toUpperCase().includes('PENDING')) return 'PENDING COUNT';

  // Format: MMM-yy (e.g. May-30, Feb-27, Dec-28)
  const match = str.match(/^([A-Za-z]{3})-(\d{2})$/);
  if (match) {
    const m = match[1].charAt(0).toUpperCase() + match[1].slice(1).toLowerCase();
    return `${m}-${match[2]}`;
  }

  // Format: MMM-yyyy (e.g. May-2030)
  const match4 = str.match(/^([A-Za-z]{3})-(\d{4})$/);
  if (match4) {
    const m = match4[1].charAt(0).toUpperCase() + match4[1].slice(1).toLowerCase();
    return `${m}-${match4[2].slice(-2)}`;
  }

  return str;
}

/**
 * Converts expiry values (Date object or strings like 'Feb-28', 'Jan-30', '2028-02-01')
 * into a comparable integer score YYYYMM (e.g. Feb-28 -> 202802, Jan-30 -> 203001)
 * for FEFO (First-Expired, First-Out) sorting.
 */
function getExpiryComparableScore(val, tz) {
  if (!val) return 999999;
  if (val instanceof Date) {
    const y = parseInt(Utilities.formatDate(val, tz || Session.getScriptTimeZone(), 'yyyy'), 10);
    const m = parseInt(Utilities.formatDate(val, tz || Session.getScriptTimeZone(), 'MM'), 10);
    return y * 100 + m;
  }
  const s = String(val).trim();
  if (!s || s.toUpperCase() === 'NO EXPIRY' || s.toUpperCase() === 'N/A') return 999999;
  if (s.toUpperCase().includes('PENDING')) return 999990;

  const monthMap = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12
  };

  // Format MMM-yy (e.g. Feb-28, Jan-30)
  const mShort = s.match(/^([A-Za-z]{3})-(\d{2})$/);
  if (mShort) {
    const mo = monthMap[mShort[1].toLowerCase()] || 0;
    const yr = 2000 + parseInt(mShort[2], 10);
    return yr * 100 + mo;
  }

  // Format MMM-yyyy (e.g. Feb-2028)
  const mLong = s.match(/^([A-Za-z]{3})-(\d{4})$/);
  if (mLong) {
    const mo = monthMap[mLong[1].toLowerCase()] || 0;
    const yr = parseInt(mLong[2], 10);
    return yr * 100 + mo;
  }

  // Format yyyy-MM or yyyy-MM-dd
  const mIso = s.match(/^(\d{4})-(\d{1,2})/);
  if (mIso) {
    const yr = parseInt(mIso[1], 10);
    const mo = parseInt(mIso[2], 10);
    return yr * 100 + mo;
  }

  // Standard date parsing fallback
  const d = new Date(s);
  if (!isNaN(d.getTime())) {
    return d.getFullYear() * 100 + (d.getMonth() + 1);
  }

  // Fallback: match 4-digit year
  const mYr = s.match(/20(\d{2})/);
  if (mYr) {
    return (2000 + parseInt(mYr[1], 10)) * 100 + 12;
  }

  return 999999;
}

/**
 * Records Stock-Out (Deduction of Quantity from specific Brand & Expiry batch)
 * Reduces QTY STORAGE and logs transaction with financial details into STOCK_OUT_LOG sheet
 */
function recordStockOut(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000); // 30-second atomic lock to prevent race conditions among mobile users
  try {
    const { batchId, batchIds, rowIndex, itemCode, qtyOut, dateOut, remarks, isConsolidated, rowIndices } = payload || {};
    const deductQty = parseFloat(qtyOut);

    if (isNaN(deductQty) || deductQty <= 0) {
      throw new Error("Quantity out must be a positive number.");
    }

    const info = getInventorySheetInfo();
    const sheet = info.sheet;
    const values = sheet.getDataRange().getValues();
    const ssTz = sheet.getParent().getSpreadsheetTimeZone();
    const cleanDateOut = String(dateOut || Utilities.formatDate(new Date(), ssTz, 'yyyy-MM-dd')).trim();
    const expectedCode = String(itemCode || '').trim().toUpperCase();

    // CASE 1: Consolidated Multi-Batch Stock-Out (AppSheet-style BATCH_ID resolution + row-order cascade)
    if (isConsolidated && ((Array.isArray(batchIds) && batchIds.length > 1) || (Array.isArray(rowIndices) && rowIndices.length > 1))) {
      const resolvedRowSet = new Set();

      // Primary: Resolve each sub-batch by immutable BATCH ID (immune to concurrent row insertions above)
      if (Array.isArray(batchIds) && batchIds.length > 0 && info.colBatchId !== -1) {
        const bidToRow = new Map();
        for (let r = 1; r < values.length; r++) {
          const bid = String(values[r][info.colBatchId] || '').trim();
          if (bid && !bidToRow.has(bid)) bidToRow.set(bid, r + 1);
        }
        for (let targetBid of batchIds) {
          const cleanBid = String(targetBid || '').trim();
          if (cleanBid && bidToRow.has(cleanBid)) {
            const rNum = bidToRow.get(cleanBid);
            const rCode = String(values[rNum - 1][info.colCode] || '').trim().toUpperCase();
            if (!expectedCode || rCode === expectedCode) {
              resolvedRowSet.add(rNum);
            }
          }
        }
      }

      // Secondary Fallback: Verify rowIndices against expectedCode for any unstamped legacy sub-batches
      if (resolvedRowSet.size === 0 && Array.isArray(rowIndices)) {
        for (let rIdx of rowIndices) {
          const rNum = parseInt(rIdx, 10);
          if (rNum >= 2 && rNum <= values.length) {
            const rCode = String(values[rNum - 1][info.colCode] || '').trim().toUpperCase();
            if (!expectedCode || rCode === expectedCode) {
              resolvedRowSet.add(rNum);
            }
          }
        }
      }

      const orderedRows = Array.from(resolvedRowSet).sort((a, b) => a - b);
      const subBatches = [];
      for (let rIdx of orderedRows) {
        const rData = values[rIdx - 1];
        const rawQ = rData[info.colQty];
        const q = parseSafeNumber_(rawQ);
        const rawP = info.colPrice !== -1 ? rData[info.colPrice] : 0;
        const p = parseSafeNumber_(rawP);

        subBatches.push({
          rowIndex: rIdx,
          itemCode: String(rData[info.colCode] || '').trim(),
          desc: String(rData[info.colDesc] || '').trim(),
          brand: info.colBrand !== -1 ? String(rData[info.colBrand] || '').trim() : '',
          uom: info.colUom !== -1 ? String(rData[info.colUom] || '').trim() : '',
          expDate: normalizeExpiryString(rData[info.colExp], ssTz),
          price: p,
          qty: q
        });
      }

      if (subBatches.length === 0) {
        throw new Error(`Consolidated rows for [${itemCode}] shifted or were modified by another user. Please refresh the inventory.`);
      }

      const totalAvail = subBatches.reduce((sum, b) => sum + b.qty, 0);
      if (deductQty > totalAvail) {
        throw new Error(`Cannot deduct ${deductQty.toLocaleString()} units! Consolidated total stock only has ${totalAvail.toLocaleString()} units.`);
      }

      let needed = deductQty;
      let totalDeducted = 0;
      for (let b of subBatches) {
        if (needed <= 0) break;
        if (b.qty <= 0) continue;

        const deductFromBatch = Math.min(b.qty, needed);
        const newBal = b.qty - deductFromBatch;

        sheet.getRange(b.rowIndex, info.colQty + 1)
          .setValue(newBal)
          .setNumberFormat('#,##0')
          .setHorizontalAlignment('right');

        if (info.colDateOut !== -1) {
          sheet.getRange(b.rowIndex, info.colDateOut + 1)
            .setNumberFormat('@')
            .setValue(cleanDateOut)
            .setHorizontalAlignment('center');
        }

        logStockOutTransaction({
          timestamp: new Date(),
          dateOut: cleanDateOut,
          itemCode: b.itemCode,
          itemDesc: b.desc,
          brandName: b.brand,
          uom: b.uom || inferUomFromDescription(b.desc),
          expDate: b.expDate,
          unitPrice: b.price,
          qtyOut: deductFromBatch,
          previousQty: b.qty,
          remainingBalance: newBal,
          remarks: (remarks || 'Stock-Out Dispense') + ' [Consolidated Batch: Row ' + b.rowIndex + ']'
        });

        needed -= deductFromBatch;
        totalDeducted += deductFromBatch;
      }

      return {
        success: true,
        message: `Successfully dispensed ${totalDeducted.toLocaleString()} units across ${subBatches.length} consolidated batches!`,
        newBalance: totalAvail - totalDeducted
      };
    }

    // CASE 2: Single Batch Stock-Out
    // AppSheet-style UID Resolution: Locate row by BATCH_ID first, preventing index shift collisions
    let targetRowIndex = -1;

    if (batchId && info.colBatchId !== -1) {
      for (let r = 1; r < values.length; r++) {
        if (String(values[r][info.colBatchId] || '').trim() === String(batchId).trim()) {
          targetRowIndex = r + 1;
          break;
        }
      }
    }

    // Fallback: Verify rowIndex against itemCode
    if (targetRowIndex === -1 && rowIndex && rowIndex <= values.length) {
      const codeAtRow = String(values[rowIndex - 1][info.colCode] || '').trim();
      if (codeAtRow.toUpperCase() === String(itemCode).trim().toUpperCase()) {
        targetRowIndex = rowIndex;
      }
    }

    // Fallback: Scan sheet for itemCode match
    if (targetRowIndex === -1) {
      for (let r = 1; r < values.length; r++) {
        const c = String(values[r][info.colCode] || '').trim().toUpperCase();
        if (c === String(itemCode).trim().toUpperCase()) {
          targetRowIndex = r + 1;
          break;
        }
      }
    }

    if (targetRowIndex === -1) {
      throw new Error(`Item [${itemCode}] could not be found. Another mobile user may have modified the row. Please refresh the inventory.`);
    }

    const targetRowData = values[targetRowIndex - 1];
    const targetCode = String(targetRowData[info.colCode] || '').trim();
    const desc = String(targetRowData[info.colDesc] || '').trim();
    const brandName = info.colBrand !== -1 ? String(targetRowData[info.colBrand] || '').trim() : '';
    const uom = info.colUom !== -1 ? String(targetRowData[info.colUom] || '').trim() : '';
    const rawExp = targetRowData[info.colExp];
    const expDate = normalizeExpiryString(rawExp, ssTz);
    
    // Read batch unit price
    const rawPrice = info.colPrice !== -1 ? targetRowData[info.colPrice] : 0;
    const price = typeof rawPrice === 'number' ? rawPrice : (parseFloat(String(rawPrice).replace(/[^0-9.-]/g, '')) || 0);

    const rawCurrentQty = targetRowData[info.colQty];
    const currentQty = typeof rawCurrentQty === 'number' ? rawCurrentQty : (parseFloat(String(rawCurrentQty).replace(/[^0-9.-]/g, '')) || 0);

    if (deductQty > currentQty) {
      throw new Error(`Cannot deduct ${deductQty.toLocaleString()} units! Current storage only has ${currentQty.toLocaleString()} units.`);
    }

    const newQty = currentQty - deductQty;
    const resolvedUom = uom || inferUomFromDescription(desc);

    // Update inventory sheet quantity
    sheet.getRange(targetRowIndex, info.colQty + 1)
      .setValue(newQty)
      .setNumberFormat('#,##0')
      .setHorizontalAlignment('right');

    // Update DATE OUT in inventory sheet
    if (info.colDateOut !== -1) {
      sheet.getRange(targetRowIndex, info.colDateOut + 1)
        .setNumberFormat('@')
        .setValue(cleanDateOut)
        .setHorizontalAlignment('center');
    }

    // Log the transaction (Canonical 12-column audit log, NO DISPENSED BY)
    logStockOutTransaction({
      timestamp: new Date(),
      dateOut: cleanDateOut,
      itemCode: targetCode,
      itemDesc: desc,
      brandName: brandName,
      uom: resolvedUom,
      expDate: expDate,
      unitPrice: price,
      qtyOut: deductQty,
      previousQty: currentQty,
      remainingBalance: newQty,
      remarks: remarks || 'Normal Dispense'
    });

    return {
      success: true,
      itemCode: targetCode,
      itemDesc: desc,
      brandName: brandName,
      uom: resolvedUom,
      expDate: expDate,
      unitPrice: price,
      qtyDeducted: deductQty,
      dateOut: cleanDateOut,
      previousQty: currentQty,
      newQty: newQty,
      message: `Deducted ${deductQty.toLocaleString()} ${resolvedUom} of ${desc} [${brandName || 'Batch'}]. Date Out: ${cleanDateOut}. Balance: ${newQty.toLocaleString()}`
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}



/**
 * Updates an existing row (useful for restocking 0-qty lines with new brand, uom, expiry, price, and qty)
 */
function updateMedicineBatch(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const { batchId, rowIndex, itemCode, itemDesc, brandName, uom, newQty, newExpDate, acquisitionPrice } = payload;
    const info = getInventorySheetInfo();
    const sheet = info.sheet;
    const values = sheet.getDataRange().getValues();

    let targetRowIndex = -1;
    if (batchId && info.colBatchId !== -1) {
      for (let r = 1; r < values.length; r++) {
        if (String(values[r][info.colBatchId] || '').trim() === String(batchId).trim()) {
          targetRowIndex = r + 1;
          break;
        }
      }
    }

    if (targetRowIndex === -1 && rowIndex && rowIndex <= values.length) {
      const codeAtRow = String(values[rowIndex - 1][info.colCode] || '').trim();
      if (codeAtRow.toUpperCase() === String(itemCode).trim().toUpperCase()) {
        targetRowIndex = rowIndex;
      }
    }

    if (targetRowIndex === -1) {
      throw new Error(`Row mismatch! Item [${itemCode}] could not be located. Please refresh.`);
    }

    const cleanQty = parseFloat(String(newQty).replace(/[^0-9.-]/g, '')) || 0;
    const cleanExp = String(newExpDate || '').trim();
    const cleanBrand = String(brandName || '').trim();
    const cleanPrice = parseFloat(String(acquisitionPrice || '0').replace(/[^0-9.-]/g, '')) || 0;

    const ssTz = sheet.getParent().getSpreadsheetTimeZone();
    const formattedExp = normalizeExpiryString(cleanExp, ssTz);

    if (itemDesc) {
      sheet.getRange(targetRowIndex, info.colDesc + 1)
        .setValue(String(itemDesc).trim())
        .setHorizontalAlignment('left');
    }

    if (info.colBrand !== -1 && cleanBrand) {
      sheet.getRange(targetRowIndex, info.colBrand + 1)
        .setValue(cleanBrand)
        .setHorizontalAlignment('left');
    }

    if (info.colUom !== -1 && (uom || itemDesc)) {
      const targetUom = String(uom || inferUomFromDescription(itemDesc)).trim();
      sheet.getRange(targetRowIndex, info.colUom + 1)
        .setValue(targetUom)
        .setHorizontalAlignment('center');
    }

    // Set Quantity (and clear DATE OUT if restocking an Out-of-Stock 0-qty row)
    const prevQtyVal = parseFloat(sheet.getRange(targetRowIndex, info.colQty + 1).getValue()) || 0;
    sheet.getRange(targetRowIndex, info.colQty + 1)
      .setValue(cleanQty)
      .setNumberFormat('#,##0')
      .setHorizontalAlignment('right');
    if (prevQtyVal <= 0 && cleanQty > 0 && info.colDateOut !== -1) {
      sheet.getRange(targetRowIndex, info.colDateOut + 1).clearContent();
    }
    
    // Set Expiration Date
    const expDateObj = getExpiryDateObject(cleanExp, ssTz);
    if (expDateObj) {
      sheet.getRange(targetRowIndex, info.colExp + 1)
        .setValue(expDateObj)
        .setNumberFormat('dd/MM/yyyy')
        .setHorizontalAlignment('center');
    } else {
      sheet.getRange(targetRowIndex, info.colExp + 1)
        .setNumberFormat('@')
        .setValue(formattedExp)
        .setHorizontalAlignment('center');
    }

    // Set Acquisition Price
    if (info.colPrice !== -1) {
      sheet.getRange(targetRowIndex, info.colPrice + 1)
        .setValue(cleanPrice)
        .setNumberFormat('"₱"#,##0.00')
        .setHorizontalAlignment('right');
    }

    // Audit log for manual edit
    try {
      const editorEmail = String(payload.editorEmail || '').trim() || Session.getActiveUser().getEmail() || 'Unknown User';
      const editorRole = String(payload.editorRole || '').trim() || 'EDITOR';
      const now = new Date();
      logStockOutTransaction({
        timestamp: now,
        dateOut: Utilities.formatDate(now, ssTz, 'yyyy-MM-dd'),
        itemCode: itemCode,
        itemDesc: cleanDesc,
        brandName: cleanBrand || 'Standard',
        uom: cleanUom,
        expDate: formattedExp,
        unitPrice: cleanPrice,
        qtyOut: 0,
        previousQty: cleanQty,
        remainingBalance: cleanQty,
        remarks: `✏️ MANUAL EDIT by ${editorEmail} (${editorRole}): Qty=${cleanQty}, Brand=${cleanBrand || 'N/A'}, Exp=${formattedExp}, Price=₱${cleanPrice.toFixed(2)}`
      });
    } catch (logErr) {
      Logger.log('Manual edit log warning: ' + logErr.message);
    }

    // Re-sort sheet alphabetically (Generic Description A-Z) and by FEFO (earliest expiry first)
    try {
      sortSheetAlphabeticalFEFO(sheet, info, ssTz);
    } catch (sortErr) {
      Logger.log('Sort after edit warning: ' + sortErr.message);
    }

    return {
      success: true,
      message: `Updated [${itemCode}] at row ${targetRowIndex}: Brand: ${cleanBrand || 'N/A'}, Qty: ${cleanQty.toLocaleString()}, Expiry: ${formattedExp}, Price: ₱${cleanPrice.toFixed(2)}`
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Sorts inventory sheet rows (Row 2 downward) by Generic Description (A-Z), then FEFO (earliest expiry first).
 */
function sortSheetAlphabeticalFEFO(sheet, info, ssTz) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow <= 2 || lastCol < 1) return;
  const range = sheet.getRange(2, 1, lastRow - 1, lastCol);
  const values = range.getValues();
  const colDesc = info.colDesc !== -1 ? info.colDesc : 1;
  const colExp = info.colExp !== -1 ? info.colExp : 5;

  const monthsMap = { jan:0, feb:1, mar:2, apr:3, may:4, jun:5, jul:6, aug:7, sep:8, oct:9, nov:10, dec:11 };
  const parseExpMs = (v) => {
    if (v instanceof Date && !isNaN(v.getTime())) return v.getTime();
    const s = String(v || '').trim();
    if (!s || /no\s*expiry|pending/i.test(s)) return Number.MAX_SAFE_INTEGER;
    const mMmm = s.match(/^([A-Za-z]{3})-(\d{2,4})$/);
    if (mMmm) {
      const m = monthsMap[mMmm[1].toLowerCase()];
      const y = mMmm[2].length === 2 ? 2000 + parseInt(mMmm[2], 10) : parseInt(mMmm[2], 10);
      if (m !== undefined) return new Date(y, m + 1, 0).getTime();
    }
    const mDmy = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (mDmy) return new Date(parseInt(mDmy[3], 10), parseInt(mDmy[2], 10) - 1, parseInt(mDmy[1], 10)).getTime();
    const mIso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (mIso) return new Date(parseInt(mIso[1], 10), parseInt(mIso[2], 10) - 1, parseInt(mIso[3], 10)).getTime();
    const d = getExpiryDateObject(s, ssTz);
    return d ? d.getTime() : Number.MAX_SAFE_INTEGER;
  };

  values.sort((a, b) => {
    const descA = String(a[colDesc] || '').trim().toUpperCase();
    const descB = String(b[colDesc] || '').trim().toUpperCase();
    if (descA !== descB) return descA.localeCompare(descB);
    return parseExpMs(a[colExp]) - parseExpMs(b[colExp]);
  });

  range.setValues(values);
}

/**
 * Verifies if an email address is the Owner, Editor, or Viewer of the active Google Sheet.
 */
function verifyUserSheetAccess(email) {
  try {
    const cleanEmail = String(email || '').trim().toLowerCase();
    if (!cleanEmail || !cleanEmail.includes('@')) {
      return { success: false, error: 'Please enter a valid Google email address.' };
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const owner = ss.getOwner();
    if (owner && String(owner.getEmail() || '').trim().toLowerCase() === cleanEmail) {
      return { success: true, email: cleanEmail, role: 'OWNER' };
    }
    const editors = ss.getEditors() || [];
    for (let i = 0; i < editors.length; i++) {
      if (String(editors[i].getEmail() || '').trim().toLowerCase() === cleanEmail) {
        return { success: true, email: cleanEmail, role: 'EDITOR' };
      }
    }
    const viewers = ss.getViewers() || [];
    for (let i = 0; i < viewers.length; i++) {
      if (String(viewers[i].getEmail() || '').trim().toLowerCase() === cleanEmail) {
        return { success: true, email: cleanEmail, role: 'VIEWER' };
      }
    }
    return { success: false, error: `Access denied: "${cleanEmail}" is not shared on this Google Sheet.` };
  } catch (err) {
    return { success: false, error: 'Could not verify sheet permissions: ' + err.message };
  }
}



/**
 * Initializes and formats the STOCK_OUT_LOG sheet with Brand, UOM, and Date Out columns
 */
function initLogSheet(ss) {
  const logSheet = ss.insertSheet(CONFIG.LOG_SHEET_NAME);
  const headers = [
    'TIMESTAMP',
    'DATE OUT',
    'ITEM CODE',
    'GENERIC NAME',
    'BRAND NAME',
    'UOM',
    'EXPIRY DATE',
    'UNIT PRICE (₱)',
    'QTY OUT',
    'PREVIOUS QTY',
    'REMAINING BALANCE',
    'REMARKS'
  ];
  
  logSheet.getRange(1, 1, 1, headers.length)
    .setValues([headers])
    .setFontWeight('bold')
    .setBackground('#1e293b')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center');

  logSheet.setFrozenRows(1);
  logSheet.setColumnWidth(1, 160); // Timestamp
  logSheet.setColumnWidth(2, 110); // Date Out
  logSheet.setColumnWidth(3, 120); // Code
  logSheet.setColumnWidth(4, 260); // Generic
  logSheet.setColumnWidth(5, 130); // Brand
  logSheet.setColumnWidth(6, 85);  // UOM
  logSheet.setColumnWidth(7, 95);  // Expiry
  logSheet.setColumnWidth(8, 110); // Unit Price
  logSheet.setColumnWidth(9, 90);  // Qty Out
  logSheet.setColumnWidth(10, 100); // Prev Qty
  logSheet.setColumnWidth(11, 110); // Remaining Balance
  logSheet.setColumnWidth(12, 180); // Remarks

  return logSheet;
}

/**
 * Appends transaction record to STOCK_OUT_LOG with canonical 12 columns
 * Automatically runs self-healing check to repair headers if outdated
 */
/**
 * Robust Expiry Normalizer for Audit Logs:
 * 1. Cross-references active inventory sheet (Stocks) by itemCode and brandName
 * 2. Recovers original 'MMM-yy' (e.g. 'Jun-30', 'Dec-30') from Google Sheets date auto-coercion
 *    (where Sheets coerced 'Jun-30' into June 30 of the current year 2026)
 */
function cleanLogExpiryValue(rawVal, itemCode, brandName, inventoryInfo) {
  if (!rawVal) return 'NO EXPIRY';

  // 1. Cross-reference with active inventory sheet (Stocks) if available
  if (inventoryInfo && inventoryInfo.values && itemCode) {
    const cleanCode = String(itemCode).trim().toUpperCase();
    const cleanBrand = String(brandName || '').trim().toUpperCase();
    for (let r = 1; r < inventoryInfo.values.length; r++) {
      const row = inventoryInfo.values[r];
      const c = String(row[inventoryInfo.colCode] || '').trim().toUpperCase();
      if (c === cleanCode) {
        const b = inventoryInfo.colBrand !== -1 ? String(row[inventoryInfo.colBrand] || '').trim().toUpperCase() : '';
        if (!cleanBrand || b === cleanBrand || !b) {
          const invExp = row[inventoryInfo.colExp];
          if (invExp) {
            const ssTz = inventoryInfo.sheet.getParent().getSpreadsheetTimeZone();
            return normalizeExpiryString(invExp, ssTz);
          }
        }
      }
    }
  }

  const curCoerceYear = new Date().getFullYear();

  // 2. If rawVal is a Date object (coerced by Google Sheets date parser)
  if (rawVal instanceof Date) {
    const yr = rawVal.getFullYear();
    const day = rawVal.getDate();
    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const mon = months[rawVal.getMonth()];
    // If year was defaulted to the entry year (2026..curCoerceYear) and day is 26..31, the day was originally the 2-digit year (e.g. Jun-30 -> June 2030)
    if (yr >= 2026 && yr <= curCoerceYear && day >= 26) {
      return `${mon}-${day}`;
    }
    return `${mon}-${String(yr).slice(-2)}`;
  }

  // 3. If rawVal is a string
  const s = String(rawVal).trim();
  if (!s || s.toUpperCase() === 'NO EXPIRY' || s.toUpperCase() === 'N/A') return 'NO EXPIRY';

  // Format MMM-yy (e.g. Jun-30, Feb-27)
  const mShort = s.match(/^([A-Za-z]{3})-(\d{2})$/);
  if (mShort) {
    return mShort[1].charAt(0).toUpperCase() + mShort[1].slice(1).toLowerCase() + '-' + mShort[2];
  }

  // Long Date string like 'Tue Jun 30 2026 15:00:00 GMT+0800 (Singapore Standard Time)'
  const mLongTs = s.match(/^[A-Za-z]{3}\s+([A-Za-z]{3})\s+(\d{1,2})\s+(\d{4})/);
  if (mLongTs) {
    const mon = mLongTs[1].charAt(0).toUpperCase() + mLongTs[1].slice(1).toLowerCase();
    const day = parseInt(mLongTs[2], 10);
    const yr = parseInt(mLongTs[3], 10);
    if (yr >= 2026 && yr <= curCoerceYear && day >= 26) {
      return `${mon}-${day}`;
    }
    return `${mon}-${String(yr).slice(-2)}`;
  }

  // Fallback Date parser
  const d = new Date(s);
  if (!isNaN(d.getTime()) && s.length > 8) {
    const yr = d.getFullYear();
    const day = d.getDate();
    const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const mon = months[d.getMonth()];
    if (yr >= 2026 && yr <= curCoerceYear && day >= 26) {
      return `${mon}-${day}`;
    }
    return `${mon}-${String(yr).slice(-2)}`;
  }

  return s;
}

/**
 * Appends transaction record to STOCK_OUT_LOG with canonical 12 columns
 * Automatically runs self-healing check to repair headers if outdated
 */
function logStockOutTransaction(data) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!logSheet) {
      logSheet = initLogSheet(ss);
    } else {
      // Self-healing check: Verify Row 1 has the modern 12 headers
      const curHeaders = logSheet.getRange(1, 1, 1, Math.max(logSheet.getLastColumn(), 12)).getValues()[0];
      const hStr = curHeaders.map(h => String(h).toUpperCase()).join('|');
      if (!hStr.includes('DATE OUT') || !hStr.includes('UOM') || hStr.includes('DISPENSED BY') || curHeaders.length < 12) {
        repairAndMigrateLogSheet(false); // Repair silently without blocking popup
        logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
      }
    }

    const ssTz = ss.getSpreadsheetTimeZone();
    const cleanExpDate = cleanLogExpiryValue(data.expDate, data.itemCode, data.brandName, null);
    const nextRow = logSheet.getLastRow() + 1;

    const row = [
      Utilities.formatDate(data.timestamp, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'),
      data.dateOut || Utilities.formatDate(data.timestamp, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
      data.itemCode,
      data.itemDesc,
      data.brandName || '',
      data.uom || '',
      cleanExpDate,
      data.unitPrice || 0,
      data.qtyOut,
      data.previousQty,
      data.remainingBalance,
      data.remarks
    ];

    // Pre-format column 7 (Expiry Date) as Plain Text '@' to permanently lock clean string (e.g. 'Jun-30')
    logSheet.getRange(nextRow, 7).setNumberFormat('@');
    logSheet.getRange(nextRow, 1, 1, 12).setValues([row]);
    
    // Formatting:
    logSheet.getRange(nextRow, 1).setHorizontalAlignment('center');
    logSheet.getRange(nextRow, 2).setNumberFormat('@').setHorizontalAlignment('center');
    logSheet.getRange(nextRow, 3).setHorizontalAlignment('center');
    logSheet.getRange(nextRow, 4).setHorizontalAlignment('left');
    logSheet.getRange(nextRow, 5).setHorizontalAlignment('left');
    logSheet.getRange(nextRow, 6).setHorizontalAlignment('center');
    logSheet.getRange(nextRow, 7).setNumberFormat('@').setHorizontalAlignment('center');
    logSheet.getRange(nextRow, 8).setNumberFormat('"₱"#,##0.00').setHorizontalAlignment('right');
    logSheet.getRange(nextRow, 9, 1, 3).setNumberFormat('#,##0').setHorizontalAlignment('right');
    logSheet.getRange(nextRow, 12).setHorizontalAlignment('left');

    // Auto-enable Google Sheets native Filter for instant medicine filtering directly in spreadsheet
    try {
      if (!logSheet.getFilter() && nextRow >= 2) {
        logSheet.getRange(1, 1, nextRow, 12).createFilter();
      }
    } catch (filterErr) {}
  } catch (err) {
    Logger.log("Error logging stock-out: " + err.message);
  }
}

/**
 * Repairs, normalizes, and migrates STOCK_OUT_LOG to the canonical 12-column layout:
 * TIMESTAMP | DATE OUT | ITEM CODE | GENERIC NAME | BRAND NAME | UOM | EXPIRY DATE | UNIT PRICE (₱) | QTY OUT | PREVIOUS QTY | REMAINING BALANCE | REMARKS
 * Removes 'DISPENSED BY', eliminates total cost, and shifts all misplaced historical entries.
 */
function repairAndMigrateLogSheet(showAlert) {
  let ui = null;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (e) {}

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!logSheet) {
      logSheet = initLogSheet(ss);
      if (showAlert !== false && ui) {
        ui.alert('Stock-Out Log', 'STOCK_OUT_LOG tab was created with the canonical 12-column layout.', ui.ButtonSet.OK);
      }
      return { success: true, message: 'Created new log sheet.' };
    }

    const headers12 = [
      'TIMESTAMP',
      'DATE OUT',
      'ITEM CODE',
      'GENERIC NAME',
      'BRAND NAME',
      'UOM',
      'EXPIRY DATE',
      'UNIT PRICE (₱)',
      'QTY OUT',
      'PREVIOUS QTY',
      'REMAINING BALANCE',
      'REMARKS'
    ];

    const lastRow = logSheet.getLastRow();
    const lastCol = Math.max(logSheet.getLastColumn(), 15);
    const ssTz = ss.getSpreadsheetTimeZone();

    let inventoryInfo = null;
    try {
      inventoryInfo = getInventorySheetInfo();
    } catch (e) {
      Logger.log("Notice: inventory sheet could not be pre-loaded: " + e.message);
    }

    const normalizedRows = [];

    if (lastRow > 1) {
      const dataRange = logSheet.getRange(2, 1, lastRow - 1, lastCol);
      const rawValues = dataRange.getValues();

      for (let i = 0; i < rawValues.length; i++) {
        const r = rawValues[i];
        const tsRaw = r[0];
        if (!tsRaw && !r[1] && !r[2]) continue; // skip blank

        let timestamp = tsRaw instanceof Date ? Utilities.formatDate(tsRaw, ssTz, 'yyyy-MM-dd HH:mm:ss') : String(tsRaw || '').trim();
        let dateOut = '';
        let itemCode = '';
        let genericName = '';
        let brandName = '';
        let uom = '';
        let expDate = '';
        let unitPrice = 0;
        let qtyOut = 0;
        let prevQty = 0;
        let remBal = 0;
        let remarks = '';

        const col1Str = String(r[1] || '').trim();
        const col2Str = String(r[2] || '').trim();
        // Check if r[1] is an Item Code (Legacy 12-column row where r[1] is 'DMR...', r[2] is description)
        const isLegacyCol1Code = /^[A-Z]{2,}[0-9]+/.test(col1Str);

        if (isLegacyCol1Code) {
          // Format like Row 2 from screenshot:
          dateOut = timestamp.split(' ')[0] || Utilities.formatDate(new Date(), ssTz, 'yyyy-MM-dd');
          itemCode = col1Str;
          genericName = col2Str;
          brandName = String(r[3] || '').trim();
          expDate = cleanLogExpiryValue(r[4], itemCode, brandName, inventoryInfo);
          unitPrice = typeof r[5] === 'number' ? r[5] : (parseFloat(String(r[5] || '0').replace(/[^0-9.-]/g, '')) || 0);
          qtyOut = typeof r[6] === 'number' ? r[6] : (parseFloat(String(r[6] || '0').replace(/[^0-9.-]/g, '')) || 0);
          prevQty = typeof r[8] === 'number' ? r[8] : (parseFloat(String(r[8] || '0').replace(/[^0-9.-]/g, '')) || 0);
          remBal = typeof r[9] === 'number' ? r[9] : (parseFloat(String(r[9] || '0').replace(/[^0-9.-]/g, '')) || 0);
          remarks = String(r[10] || '').trim();
          uom = inferUomFromDescription(genericName);
        } else {
          // Modern row format (or Row 3 from screenshot):
          dateOut = col1Str instanceof Date ? Utilities.formatDate(col1Str, ssTz, 'yyyy-MM-dd') : col1Str;
          itemCode = col2Str;
          genericName = String(r[3] || '').trim();
          brandName = String(r[4] || '').trim();
          uom = String(r[5] || '').trim() || inferUomFromDescription(genericName);
          expDate = cleanLogExpiryValue(r[6], itemCode, brandName, inventoryInfo);
          unitPrice = typeof r[7] === 'number' ? r[7] : (parseFloat(String(r[7] || '0').replace(/[^0-9.-]/g, '')) || 0);
          qtyOut = typeof r[8] === 'number' ? r[8] : (parseFloat(String(r[8] || '0').replace(/[^0-9.-]/g, '')) || 0);
          prevQty = typeof r[9] === 'number' ? r[9] : (parseFloat(String(r[9] || '0').replace(/[^0-9.-]/g, '')) || 0);
          remBal = typeof r[10] === 'number' ? r[10] : (parseFloat(String(r[10] || '0').replace(/[^0-9.-]/g, '')) || 0);
          remarks = String(r[11] || '').trim();
        }

        normalizedRows.push([
          timestamp,
          dateOut,
          itemCode,
          genericName,
          brandName,
          uom,
          expDate,
          unitPrice,
          qtyOut,
          prevQty,
          remBal,
          remarks
        ]);
      }
    }

    // Clear entire sheet and rebuild cleanly
    logSheet.clear();
    while (logSheet.getMaxColumns() < 12) {
      logSheet.insertColumnAfter(logSheet.getMaxColumns());
    }

    // Set canonical headers
    logSheet.getRange(1, 1, 1, 12)
      .setValues([headers12])
      .setFontWeight('bold')
      .setBackground('#1e293b')
      .setFontColor('#ffffff')
      .setHorizontalAlignment('center');
    logSheet.setFrozenRows(1);

    // Set Column Widths
    logSheet.setColumnWidth(1, 160); // Timestamp
    logSheet.setColumnWidth(2, 110); // Date Out
    logSheet.setColumnWidth(3, 120); // Item Code
    logSheet.setColumnWidth(4, 260); // Generic Name
    logSheet.setColumnWidth(5, 130); // Brand Name
    logSheet.setColumnWidth(6, 85);  // UOM
    logSheet.setColumnWidth(7, 95);  // Expiry Date
    logSheet.setColumnWidth(8, 110); // Unit Price
    logSheet.setColumnWidth(9, 90);  // Qty Out
    logSheet.setColumnWidth(10, 100); // Prev Qty
    logSheet.setColumnWidth(11, 110); // Remaining Balance
    logSheet.setColumnWidth(12, 180); // Remarks

    // Write back normalized data rows
    if (normalizedRows.length > 0) {
      // Pre-format column 7 (Expiry Date) as Plain Text '@' BEFORE writing values to prevent Google Sheets date coercion
      logSheet.getRange(2, 7, normalizedRows.length, 1).setNumberFormat('@');
      logSheet.getRange(2, 1, normalizedRows.length, 12).setValues(normalizedRows);

      // Formatting
      logSheet.getRange(2, 1, normalizedRows.length, 1).setHorizontalAlignment('center');
      logSheet.getRange(2, 2, normalizedRows.length, 1).setNumberFormat('@').setHorizontalAlignment('center');
      logSheet.getRange(2, 3, normalizedRows.length, 1).setHorizontalAlignment('center');
      logSheet.getRange(2, 4, normalizedRows.length, 1).setHorizontalAlignment('left');
      logSheet.getRange(2, 5, normalizedRows.length, 1).setHorizontalAlignment('left');
      logSheet.getRange(2, 6, normalizedRows.length, 1).setHorizontalAlignment('center');
      logSheet.getRange(2, 7, normalizedRows.length, 1).setNumberFormat('@').setHorizontalAlignment('center');
      logSheet.getRange(2, 8, normalizedRows.length, 1).setNumberFormat('"₱"#,##0.00').setHorizontalAlignment('right');
      logSheet.getRange(2, 9, normalizedRows.length, 3).setNumberFormat('#,##0').setHorizontalAlignment('right');
      logSheet.getRange(2, 12, normalizedRows.length, 1).setHorizontalAlignment('left');
    }

    // Trim any extra columns beyond Col 12 (delete legacy Column M, N, O etc.)
    const curMaxCols = logSheet.getMaxColumns();
    if (curMaxCols > 12) {
      try {
        logSheet.deleteColumns(13, curMaxCols - 12);
      } catch (colErr) {}
    }

    const msg = `Stock-Out Log Upgraded!\n\n` +
      `• Normalized: ${normalizedRows.length} audit records\n` +
      `• Canonical layout: 12 Columns (A to L)\n` +
      `• Removed 'DISPENSED BY' and legacy extra columns\n` +
      `• All dates, codes, and balances are now properly aligned.`;

    if (showAlert !== false && ui) {
      ui.alert('Stock-Out Log Upgrade', msg, ui.ButtonSet.OK);
    }

    return { success: true, message: msg, count: normalizedRows.length };
  } catch (err) {
    if (showAlert !== false && ui) {
      ui.alert('Error', 'Failed to migrate log sheet: ' + err.message, ui.ButtonSet.OK);
    }
    return { success: false, error: err.message };
  }
}

/**
 * Fetches recent audit logs from STOCK_OUT_LOG (Canonical 12-column layout)
 */
function getRecentLogs(limit) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!logSheet || logSheet.getLastRow() <= 1) {
      return { success: true, logs: [] };
    }

    const tz = Session.getScriptTimeZone();
    const max = limit || 500;
    const values = logSheet.getDataRange().getValues();
    const logs = [];

    // Read in reverse chronological order
    for (let i = values.length - 1; i >= 1 && logs.length < max; i--) {
      const r = values[i];
      if (!r || (!r[0] && !r[1] && !r[2])) continue;

      // Robust primitive serialization for Google RPC
      let tsStr = '';
      if (r[0] instanceof Date) {
        tsStr = Utilities.formatDate(r[0], tz, 'yyyy-MM-dd HH:mm:ss');
      } else {
        tsStr = String(r[0] || '').trim();
      }

      let dateOutStr = '';
      if (r[1] instanceof Date) {
        dateOutStr = Utilities.formatDate(r[1], tz, 'yyyy-MM-dd');
      } else {
        dateOutStr = String(r[1] || '').trim();
      }

      const cleanExp = cleanLogExpiryValue(r[6], r[2], r[4], null);

      logs.push({
        timestamp: tsStr,
        dateOut: dateOutStr,
        itemCode: String(r[2] || ''),
        itemDesc: String(r[3] || ''),
        brandName: String(r[4] || ''),
        uom: String(r[5] || ''),
        expDate: String(cleanExp || 'NO EXPIRY'),
        unitPrice: typeof r[7] === 'number' ? r[7] : (parseFloat(String(r[7]).replace(/[^0-9.-]/g, '')) || 0),
        qtyOut: typeof r[8] === 'number' ? r[8] : (parseFloat(String(r[8]).replace(/[^0-9.-]/g, '')) || 0),
        previousQty: typeof r[9] === 'number' ? r[9] : (parseFloat(String(r[9]).replace(/[^0-9.-]/g, '')) || 0),
        remainingBalance: typeof r[10] === 'number' ? r[10] : (parseFloat(String(r[10]).replace(/[^0-9.-]/g, '')) || 0),
        remarks: String(r[11] || '')
      });
    }

    return { success: true, logs: logs };
  } catch (err) {
    Logger.log("getRecentLogs error: " + err.message);
    return { success: false, error: err.message, logs: [] };
  }
}

/**
 * Deep Per-Medicine Audit Ledger Tracker:
 * Aggregates all current inventory batches AND complete historical transaction log
 * for a specific medicine (queried by Item Code, numeric ID, or Generic Description).
 */
function getMedicineAuditTrail(query) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = Session.getScriptTimeZone();
    const ssTz = ss.getSpreadsheetTimeZone();
    const invInfo = getInventorySheetInfo();
    const logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);

    const qClean = String(query || '').trim().toUpperCase();
    if (!qClean) {
      return { success: false, error: 'Query parameter is required' };
    }
    const qNum = extractNumericPart(qClean);
    const qNorm = cleanGenericDesc(qClean);

    // 1. Gather all active batches for this medicine in current active sheet
    const activeBatches = [];
    let canonicalCode = qClean;
    let canonicalDesc = '';
    let canonicalUom = '';
    let totalCurrentStock = 0;

    if (invInfo && invInfo.values) {
      for (let r = 1; r < invInfo.values.length; r++) {
        const row = invInfo.values[r];
        const code = String(row[invInfo.colCode] || '').trim().toUpperCase();
        const desc = String(row[invInfo.colDesc] || '').trim();
        const normDesc = cleanGenericDesc(desc);
        const num = extractNumericPart(code);

        let match = false;
        if (code && code === qClean) match = true;
        else if (qNum && num === qNum && (!qNorm || normDesc.includes(qNorm) || qNorm.includes(normDesc))) match = true;
        else if (qNorm && (normDesc.includes(qNorm) || qNorm.includes(normDesc))) match = true;

        if (match) {
          if (!canonicalCode || canonicalCode.length < code.length) canonicalCode = code;
          if (!canonicalDesc) canonicalDesc = desc;
          const uomVal = invInfo.colUom !== -1 ? String(row[invInfo.colUom] || '').trim() : '';
          if (!canonicalUom && uomVal) canonicalUom = uomVal;

          const qty = parseFloat(String(row[invInfo.colQty] || '0').replace(/[^0-9.-]/g, '')) || 0;
          totalCurrentStock += qty;
          const brand = invInfo.colBrand !== -1 ? String(row[invInfo.colBrand] || '').trim() : '';
          const exp = normalizeExpiryString(row[invInfo.colExp], ssTz);
          const dateOut = invInfo.colDateOut !== -1 ? String(row[invInfo.colDateOut] || '').trim() : '';
          const price = invInfo.colPrice !== -1 ? (parseFloat(String(row[invInfo.colPrice] || '0').replace(/[^0-9.-]/g, '')) || 0) : 0;

          activeBatches.push({
            rowIndex: r + 1,
            itemCode: code,
            brand: brand || 'Standard',
            uom: uomVal || inferUomFromDescription(desc),
            qty: qty,
            expDate: exp,
            dateOut: dateOut,
            unitPrice: price
          });
        }
      }
    }

    // 2. Fetch all matching historical transactions from STOCK_OUT_LOG
    const logs = [];
    let totalDispensedUnits = 0;
    let fileInjectionsCount = 0;
    let manualStockOutCount = 0;
    let shortageWarningsCount = 0;

    if (logSheet && logSheet.getLastRow() > 1) {
      const logVals = logSheet.getDataRange().getValues();
      for (let i = logVals.length - 1; i >= 1; i--) {
        const r = logVals[i];
        if (!r || (!r[0] && !r[1] && !r[2])) continue;

        const logCode = String(r[2] || '').trim().toUpperCase();
        const logDesc = String(r[3] || '').trim();
        const logNorm = cleanGenericDesc(logDesc);
        const logNum = extractNumericPart(logCode);

        let match = false;
        if (logCode && (logCode === qClean || logCode === canonicalCode)) match = true;
        else if (qNum && logNum === qNum && (!qNorm || logNorm.includes(qNorm) || qNorm.includes(logNorm))) match = true;
        else if (qNorm && (logNorm.includes(qNorm) || qNorm.includes(logNorm))) match = true;

        if (match) {
          if (!canonicalDesc) canonicalDesc = logDesc;
          if (!canonicalUom && r[5]) canonicalUom = String(r[5]).trim();

          const qtyOut = typeof r[8] === 'number' ? r[8] : (parseFloat(String(r[8]).replace(/[^0-9.-]/g, '')) || 0);
          const rem = typeof r[10] === 'number' ? r[10] : (parseFloat(String(r[10]).replace(/[^0-9.-]/g, '')) || 0);
          const prev = typeof r[9] === 'number' ? r[9] : (parseFloat(String(r[9]).replace(/[^0-9.-]/g, '')) || 0);
          const remarks = String(r[11] || '');

          totalDispensedUnits += qtyOut;
          if (remarks.includes('File Injection')) fileInjectionsCount++;
          else manualStockOutCount++;

          if (remarks.includes('SHORTAGE') || remarks.includes('OUT OF STOCK') || qtyOut === 0) {
            shortageWarningsCount++;
          }

          let tsStr = '';
          if (r[0] instanceof Date) tsStr = Utilities.formatDate(r[0], tz, 'yyyy-MM-dd HH:mm:ss');
          else tsStr = String(r[0] || '').trim();

          let dateOutStr = '';
          if (r[1] instanceof Date) dateOutStr = Utilities.formatDate(r[1], tz, 'yyyy-MM-dd');
          else dateOutStr = String(r[1] || '').trim();

          const cleanExp = cleanLogExpiryValue(r[6], r[2], r[4], null);

          logs.push({
            timestamp: tsStr,
            dateOut: dateOutStr,
            itemCode: logCode,
            itemDesc: logDesc,
            brandName: String(r[4] || ''),
            uom: String(r[5] || canonicalUom || inferUomFromDescription(logDesc)),
            expDate: String(cleanExp || 'NO EXPIRY'),
            unitPrice: typeof r[7] === 'number' ? r[7] : (parseFloat(String(r[7]).replace(/[^0-9.-]/g, '')) || 0),
            qtyOut: qtyOut,
            previousQty: prev,
            remainingBalance: rem,
            remarks: remarks
          });
        }
      }
    }

    if (!canonicalUom && canonicalDesc) {
      canonicalUom = inferUomFromDescription(canonicalDesc);
    }

    return {
      success: true,
      itemCode: canonicalCode || qClean,
      itemDesc: canonicalDesc || qClean,
      uom: canonicalUom || 'Unit',
      currentTotalStock: totalCurrentStock,
      activeBatches: activeBatches,
      logs: logs,
      metrics: {
        totalDispensedUnits: totalDispensedUnits,
        transactionsCount: logs.length,
        fileInjectionsCount: fileInjectionsCount,
        manualStockOutCount: manualStockOutCount,
        shortageWarningsCount: shortageWarningsCount
      }
    };
  } catch (err) {
    Logger.log("getMedicineAuditTrail error: " + err.message);
    return { success: false, error: err.message, activeBatches: [], logs: [] };
  }
}

/**
 * Finds the first available row for a new medicine:
 * 1. Checks if Row 2 is empty. If Row 2 is empty, returns 2.
 * 2. Checks subsequent rows for the first row with empty Item Code AND Description.
 * 3. If no empty rows exist within the data bounds, appends to the row after the last actual data row.
 */
function findNextAvailableRow(sheet, info) {
  const maxRows = sheet.getMaxRows();
  if (maxRows <= 1) {
    if (maxRows === 1) sheet.insertRowAfter(1);
    return 2;
  }

  const colCodeIdx = (info && info.colCode !== undefined && info.colCode !== -1) ? info.colCode + 1 : 1;
  const colDescIdx = (info && info.colDesc !== undefined && info.colDesc !== -1) ? info.colDesc + 1 : 2;

  const colCodeVals = sheet.getRange(1, colCodeIdx, maxRows, 1).getValues();
  const colDescVals = sheet.getRange(1, colDescIdx, maxRows, 1).getValues();

  // Find the first completely empty data row below header (Row 2 onwards)
  for (let r = 1; r < maxRows; r++) { // r=1 corresponds to Row 2
    const code = String(colCodeVals[r][0] || '').trim();
    const desc = String(colDescVals[r][0] || '').trim();
    if (code === '' && desc === '') {
      return r + 1; // 1-based index in sheet (e.g. Row 2)
    }
  }

  // If all rows down to maxRows are filled, insert a new row
  sheet.insertRowAfter(maxRows);
  return maxRows + 1;
}

/**
 * Finds the actual last row containing medicine data in the sheet.
 * Ignores empty rows with borders, data validation, or ghost formatting.
 * Returns 1 (header row) if the sheet has no medicine entries.
 */
function getLastActualDataRow(sheet, info) {
  const maxRows = sheet.getMaxRows();
  if (maxRows <= 1) return 1;

  const colCodeIdx = (info && info.colCode !== undefined && info.colCode !== -1) ? info.colCode + 1 : 1;
  const colDescIdx = (info && info.colDesc !== undefined && info.colDesc !== -1) ? info.colDesc + 1 : 2;

  const colCodeVals = sheet.getRange(1, colCodeIdx, maxRows, 1).getValues();
  const colDescVals = sheet.getRange(1, colDescIdx, maxRows, 1).getValues();

  for (let r = maxRows - 1; r >= 1; r--) {
    const code = String(colCodeVals[r][0] || '').trim();
    const desc = String(colDescVals[r][0] || '').trim();
    if (code !== '' || desc !== '') {
      return r + 1; // 1-based row index in sheet
    }
  }

  return 1; // Only header row exists
}

/**
 * Clean Blank Rows & Consolidate Sheet
 * Removes all empty ghost rows and shifts entries (e.g., stranded at Row 75)
 * up to Row 2 so the sheet is cleanly packed without any blank row gaps.
 */
function cleanAndConsolidateSheet() {
  let ui = null;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (e) {
    // Running in standalone web app without spreadsheet UI
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const info = getInventorySheetInfo();
    const sheet = info.sheet;
    const maxRows = sheet.getMaxRows();
    if (maxRows <= 1) {
      if (ui) ui.alert('Consolidation', 'The inventory sheet is empty. Nothing to consolidate.', ui.ButtonSet.OK);
      return { success: true, message: 'Sheet is empty.' };
    }

    const lastCol = Math.max(sheet.getLastColumn(), 8);
    const range = sheet.getRange(2, 1, maxRows - 1, lastCol);
    const values = range.getValues();

    const cleanRows = [];
    let emptyCount = 0;

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const code = String(row[info.colCode] || '').trim();
      const desc = String(row[info.colDesc] || '').trim();

      if (code !== '' || desc !== '') {
        cleanRows.push(row);
      } else {
        emptyCount++;
      }
    }

    if (emptyCount === 0) {
      if (ui) ui.alert('Consolidation', 'The sheet is already clean! No empty rows were found.', ui.ButtonSet.OK);
      return { success: true, message: 'No blank rows found.', consolidatedCount: cleanRows.length };
    }

    // Clear existing data range below headers
    range.clearContent();
    range.clearDataValidations();

    // Write back non-empty rows starting at Row 2
    if (cleanRows.length > 0) {
      sheet.getRange(2, 1, cleanRows.length, lastCol).setValues(cleanRows);

      // Re-apply UOM dropdown validation to Column D
      if (info.colUom !== -1) {
        const uomRule = SpreadsheetApp.newDataValidation()
          .requireValueInList(CONFIG.STANDARD_UOM_LIST, true)
          .setAllowInvalid(true)
          .build();
        sheet.getRange(2, info.colUom + 1, cleanRows.length, 1)
          .setDataValidation(uomRule)
          .setHorizontalAlignment('center');
      }

      // Re-apply Qty format
      if (info.colQty !== -1) {
        sheet.getRange(2, info.colQty + 1, cleanRows.length, 1)
          .setNumberFormat('#,##0')
          .setHorizontalAlignment('right');
      }

      // Re-apply Expiry format
      if (info.colExp !== -1) {
        sheet.getRange(2, info.colExp + 1, cleanRows.length, 1)
          .setNumberFormat('dd/MM/yyyy')
          .setHorizontalAlignment('center');
      }

      // Re-apply Price format
      if (info.colPrice !== -1) {
        sheet.getRange(2, info.colPrice + 1, cleanRows.length, 1)
          .setNumberFormat('"₱"#,##0.00')
          .setHorizontalAlignment('right');
      }

      // Re-apply Date Out format
      if (info.colDateOut !== -1) {
        sheet.getRange(2, info.colDateOut + 1, cleanRows.length, 1)
          .setNumberFormat('@')
          .setHorizontalAlignment('center');
      }
    }

    // Optionally trim excessive trailing blank rows to keep the sheet compact
    const targetRowCount = Math.max(cleanRows.length + 25, 50);
    const curMaxRows = sheet.getMaxRows();
    if (curMaxRows > targetRowCount + 15) {
      try {
        sheet.deleteRows(targetRowCount + 1, curMaxRows - targetRowCount);
      } catch (e) {}
    }

    const msg = 'Consolidation Complete!\n\n' +
      '• Removed: ' + emptyCount + ' blank/ghost rows\n' +
      '• Consolidated: ' + cleanRows.length + ' medicine records\n' +
      '• Inventory is now organized starting cleanly at Row 2.';

    if (ui) ui.alert('Clean & Consolidate', msg, ui.ButtonSet.OK);

    return {
      success: true,
      message: msg,
      emptyCount: emptyCount,
      activeCount: cleanRows.length
    };
  } catch (err) {
    if (ui) ui.alert('Error', 'Failed to consolidate sheet: ' + err.message, ui.ButtonSet.OK);
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}



/**
 * One-Click Utility: Physically merges and consolidates identical batch rows in the active Google Sheet
 * Combines rows that share the exact same Item Code, Normalized Generic Description, Brand, and Expiry Date.
 * Sums their quantities into the earliest row, and removes redundant duplicate rows.
 */
function consolidateIdenticalSheetRows() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) {}

  try {
    const info = getInventorySheetInfo();
    const sheet = info.sheet;
    const values = sheet.getDataRange().getValues();
    const ssTz = sheet.getParent().getSpreadsheetTimeZone();

    if (values.length <= 2) {
      if (ui) ui.alert('Consolidation', 'No rows available to consolidate.', ui.ButtonSet.OK);
      return { success: true, count: 0, message: 'No rows available.' };
    }

    // Group rows by unique key: Code + cleanDesc + Brand + Expiry
    const groups = new Map();
    for (let r = 1; r < values.length; r++) {
      const row = values[r];
      const code = String(row[info.colCode] || '').trim().toUpperCase();
      if (!code) continue;

      const desc = String(row[info.colDesc] || '').trim();
      const normDesc = cleanGenericDesc(desc);
      const brand = info.colBrand !== -1 ? String(row[info.colBrand] || '').trim().toUpperCase() : '';
      const exp = normalizeExpiryString(row[info.colExp], ssTz).toUpperCase();

      const key = `${code}|${normDesc}|${brand}|${exp}`;

      const rawQ = row[info.colQty];
      const qty = typeof rawQ === 'number' ? rawQ : (parseFloat(String(rawQ).replace(/[^0-9.-]/g, '')) || 0);
      const rawDateOut = info.colDateOut !== -1 ? String(row[info.colDateOut] || '').trim() : '';

      if (!groups.has(key)) {
        groups.set(key, {
          key: key,
          primaryRowIndex: r + 1, // 1-based index in sheet
          itemCode: code,
          desc: desc,
          brand: brand,
          expDate: exp,
          totalQty: qty,
          latestDateOut: rawDateOut,
          duplicateRowIndices: []
        });
      } else {
        const grp = groups.get(key);
        grp.totalQty += qty;
        if (rawDateOut && (!grp.latestDateOut || rawDateOut > grp.latestDateOut)) {
          grp.latestDateOut = rawDateOut;
        }
        grp.duplicateRowIndices.push(r + 1);
      }
    }

    // Identify duplicate rows to remove and primary rows to update
    let mergedGroupsCount = 0;
    let totalRowsEliminated = 0;
    const rowsToDelete = [];

    groups.forEach(grp => {
      if (grp.duplicateRowIndices.length > 0) {
        mergedGroupsCount++;
        totalRowsEliminated += grp.duplicateRowIndices.length;

        // Update primary row with combined quantity & latest date out
        sheet.getRange(grp.primaryRowIndex, info.colQty + 1)
          .setValue(grp.totalQty)
          .setNumberFormat('#,##0')
          .setHorizontalAlignment('right');

        if (info.colDateOut !== -1 && grp.latestDateOut) {
          sheet.getRange(grp.primaryRowIndex, info.colDateOut + 1)
            .setNumberFormat('@')
            .setValue(grp.latestDateOut)
            .setHorizontalAlignment('center');
        }

        // Add duplicate row indices to deletion list
        grp.duplicateRowIndices.forEach(idx => rowsToDelete.push(idx));
      }
    });

    if (totalRowsEliminated === 0) {
      const msg = 'Sheet is already 100% consolidated! No duplicate identical batches were found.';
      if (ui) ui.alert('Batch Consolidation', msg, ui.ButtonSet.OK);
      return { success: true, count: 0, message: msg };
    }

    // Delete duplicate rows from bottom to top so row indices don't shift
    rowsToDelete.sort((a, b) => b - a);
    for (let rIdx of rowsToDelete) {
      sheet.deleteRow(rIdx);
    }

    const resultMsg = `Consolidation Complete!\n\n` +
      `• Successfully merged ${mergedGroupsCount} identical medicine group(s).\n` +
      `• Combined and removed ${totalRowsEliminated} redundant duplicate row(s).\n` +
      `• Active Sheet tab [${sheet.getName()}] is now cleanly organized!`;

    if (ui) ui.alert('Batch Consolidation Complete', resultMsg, ui.ButtonSet.OK);
    return { success: true, mergedGroupsCount: mergedGroupsCount, rowsEliminated: totalRowsEliminated, message: resultMsg };
  } catch (err) {
    if (ui) ui.alert('Error', 'Failed to consolidate sheet rows: ' + err.message, ui.ButtonSet.OK);
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ============================================================================
 * DCI AUTOMATED DAILY CONSUMPTION & PROVISIONAL BASELINE SYSTEM
 * ============================================================================
 */

/**
 * Shared helper: Opens the external reference Google Sheet ('2026 INVENTORY D/M')
 * and dynamically scans Rows 1-15 to detect the real header row (e.g. Row 5) and column indices.
 */
function getReferenceSheetParsed_() {
  const refSs = SpreadsheetApp.openById(DCI_CONFIG.REFERENCE_SPREADSHEET_ID);
  const sheets = refSs.getSheets();
  let refSheet = null;

  if (DCI_CONFIG.REFERENCE_SHEET_GID) {
    for (let s of sheets) {
      if (String(s.getSheetId()) === String(DCI_CONFIG.REFERENCE_SHEET_GID)) {
        refSheet = s;
        break;
      }
    }
  }
  if (!refSheet) refSheet = sheets[0];

  const data = refSheet.getDataRange().getValues();
  if (!data || data.length === 0) {
    throw new Error("Reference sheet is empty.");
  }

  let headerRowIndex = 0;
  let colDciCode = -1;
  let colItemCode = -1;
  let colDesc = -1;
  let colPrice = -1;
  const activeDivKey = getActiveDivisionKey();
  const colQty = (DCI_CONFIG.BASELINE_COL_BY_DIVISION && typeof DCI_CONFIG.BASELINE_COL_BY_DIVISION[activeDivKey] === 'number')
    ? DCI_CONFIG.BASELINE_COL_BY_DIVISION[activeDivKey]
    : DCI_CONFIG.BASELINE_QTY_COL_INDEX; // Column AM is index 38

  // Scan Rows 1-15 (0..14) to locate the real header row (e.g. Row 5 in '2026 INVENTORY D/M')
  const maxScan = Math.min(data.length, 15);
  for (let r = 0; r < maxScan; r++) {
    const row = data[r];
    let tmpDci = -1;
    let tmpItem = -1;
    let tmpDesc = -1;
    let tmpPrice = -1;

    for (let c = 0; c < row.length; c++) {
      const h = String(row[c] || '').trim().toUpperCase().replace(/\s+/g, ' ');
      if (!h) continue;
      if (h === 'DCI CODE' || h === 'DCI_CODE' || h === 'DCICODE') {
        tmpDci = c;
      } else if (tmpItem === -1 && (h === 'ITEM CODE' || h === 'ITEM_CODE' || h === 'CODE')) {
        tmpItem = c;
      }
      if (tmpDesc === -1 && (h === 'ITEM DESCRIPTION' || h.includes('DESCRIPTION') || h.includes('GENERIC') || h === 'MEDICINE')) {
        tmpDesc = c;
      }
      if (tmpPrice === -1 && (h.includes('ACQUISITION UNIT COST') || h.includes('ACQUISITION PRICE') || h.includes('UNIT COST') || h === 'UNIT PRICE' || h === 'ACQ. PRICE')) {
        tmpPrice = c;
      }
    }

    if ((tmpDci !== -1 || tmpItem !== -1) && tmpDesc !== -1) {
      headerRowIndex = r;
      colDciCode = tmpDci !== -1 ? tmpDci : tmpItem;
      colItemCode = tmpItem;
      colDesc = tmpDesc;
      colPrice = tmpPrice;
      break;
    }
  }

  // Safe defaults matching '2026 INVENTORY D/M' layout if header labels were modified
  if (colDciCode === -1) colDciCode = 2; // Column C (DCI CODE)
  if (colDesc === -1) colDesc = 3;       // Column D (Item Description)

  return {
    sheet: refSheet,
    sheetName: refSheet.getName(),
    data: data,
    headerRowIndex: headerRowIndex,
    colDciCode: colDciCode,
    colItemCode: colItemCode,
    colDesc: colDesc,
    colPrice: colPrice,
    colQty: colQty
  };
}

/**
 * Safely parses numeric sheet cells (guarding against '-', blanks, or NaN serialization bugs)
 */
function parseSafeNumber_(rawVal) {
  if (typeof rawVal === 'number') {
    return isFinite(rawVal) ? rawVal : 0;
  }
  const cleaned = String(rawVal || '').replace(/[^0-9.-]/g, '');
  if (!cleaned) return 0;
  const parsed = parseFloat(cleaned);
  return isFinite(parsed) ? parsed : 0;
}

/**
 * Fetches starting baseline stock from Column AM of the external reference Google Sheet
 * Spreadsheet ID: 1zLM0_lbs73MMEMgY-QeDOadVYMek8WJXPBxZyI5mvtM
 */
function fetchBaselineFromReferenceSheet(rawItemCode) {
  try {
    if (!rawItemCode) throw new Error("Item Code / DCI Code is required.");
    const targetCode = String(rawItemCode).trim().toUpperCase();

    const parsedRef = getReferenceSheetParsed_();
    const { data, headerRowIndex, colDciCode, colItemCode, colDesc, colPrice, colQty, sheetName } = parsedRef;

    let foundRow = null;
    let foundRowIndex = -1;

    // Pass 1: Match by DCI CODE (Column C priority)
    for (let r = headerRowIndex + 1; r < data.length; r++) {
      const dciVal = String(data[r][colDciCode] || '').trim().toUpperCase();
      if (dciVal && dciVal === targetCode) {
        foundRow = data[r];
        foundRowIndex = r + 1;
        break;
      }
    }

    // Pass 2: Dual-code fallback — match by long Item Code (Column B) if user entered hospital item code
    if (!foundRow && colItemCode !== -1 && colItemCode !== colDciCode) {
      for (let r = headerRowIndex + 1; r < data.length; r++) {
        const itemVal = String(data[r][colItemCode] || '').trim().toUpperCase();
        if (itemVal && itemVal === targetCode) {
          foundRow = data[r];
          foundRowIndex = r + 1;
          break;
        }
      }
    }

    if (!foundRow) {
      return {
        success: false,
        message: `Item Code [${targetCode}] was not found in the reference sheet (${sheetName}).`
      };
    }

    const resolvedDciCode = String(foundRow[colDciCode] || '').trim().toUpperCase() || targetCode;
    const desc = String(foundRow[colDesc] || '').trim();
    const parsedQty = foundRow.length > colQty ? parseSafeNumber_(foundRow[colQty]) : 0;
    const parsedPrice = (colPrice !== -1 && foundRow.length > colPrice) ? parseSafeNumber_(foundRow[colPrice]) : 0;

    // Auto-enroll into local 'Medicine' master catalog tab if not yet registered
    let enrolledInCatalog = false;
    if (resolvedDciCode && desc) {
      const enrollRes = addMedicineToMasterCatalog({
        itemCode: resolvedDciCode,
        itemDesc: desc
      });
      enrolledInCatalog = Boolean(enrollRes && enrollRes.success && !enrollRes.alreadyExisted);
    }

    return {
      success: true,
      itemCode: resolvedDciCode,
      itemDesc: desc,
      uom: inferUomFromDescription(desc),
      baselineQty: parsedQty,
      acquisitionPrice: parsedPrice,
      enrolledInCatalog: enrolledInCatalog,
      rowIndex: foundRowIndex,
      sheetName: sheetName
    };
  } catch (err) {
    return {
      success: false,
      error: `Could not read reference sheet: ${err.message}`
    };
  }
}

/**
 * Syncs DCI Codes & Item Descriptions from external '2026 INVENTORY D/M' reference sheet
 * into the local 'Medicine' master catalog tab using single-batch writes.
 */
function syncMasterCatalogFromReferenceSheet() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const parsedRef = getReferenceSheetParsed_();
    const { data: refData, headerRowIndex, colDciCode, colDesc, sheetName: refSheetName } = parsedRef;

    // Collect deduplicated [DCI CODE, ITEM DESCRIPTION] entries from reference sheet
    const incomingMap = new Map();
    for (let r = headerRowIndex + 1; r < refData.length; r++) {
      const rawCode = String(refData[r][colDciCode] || '').trim().toUpperCase();
      const rawDesc = String(refData[r][colDesc] || '').trim();
      if (!rawCode || !rawDesc) continue;
      if (rawCode === 'DCI CODE' || rawCode === 'ITEM CODE' || rawCode === 'CODE') continue;

      if (!incomingMap.has(rawCode)) {
        incomingMap.set(rawCode, rawDesc.toUpperCase());
      }
    }

    if (incomingMap.size === 0) {
      throw new Error(`No valid [DCI CODE, Item Description] rows found in '${refSheetName}'.`);
    }

    // Locate or create local 'Medicine' master catalog sheet
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let medSheet = null;
    if (CONFIG.MASTER_DCI_SHEET_NAME) {
      medSheet = ss.getSheetByName(CONFIG.MASTER_DCI_SHEET_NAME);
    }
    if (!medSheet) {
      medSheet = ss.getSheetByName('Medicine') || ss.getSheetByName('medicine') || ss.getSheetByName('Sheet1') || ss.getSheetByName('Sheet 1');
    }
    if (!medSheet) {
      const sheets = ss.getSheets();
      for (let s of sheets) {
        const sName = s.getName().trim().toLowerCase();
        if (sName === 'medicine' || sName === 'medicines' || sName === 'sheet1' || sName === 'sheet 1' || sName.includes('catalog') || sName.includes('dci') || sName.includes('formulary')) {
          medSheet = s;
          break;
        }
      }
    }
    if (!medSheet) {
      medSheet = ss.insertSheet('Medicine');
      medSheet.getRange(1, 1, 1, 2).setValues([['DCI CODE', 'GENERIC DESCRIPTION & STRENGTH']])
        .setFontWeight('bold')
        .setBackground('#f3f4f6');
      medSheet.setFrozenRows(1);
    }

    const existingData = medSheet.getDataRange().getValues();
    let startRow = 0;
    if (existingData.length > 0) {
      const h0 = String(existingData[0][0] || '').trim().toUpperCase();
      const h1 = String(existingData[0][1] || '').trim().toUpperCase();
      if (h0.includes('CODE') || h1.includes('DESC')) {
        startRow = 1;
      }
    }

    // Index existing local codes: UPPERCASE -> { idxInExistingData, desc }
    const existingIndex = new Map();
    const descColumnValues = [];
    for (let i = startRow; i < existingData.length; i++) {
      const c = String(existingData[i][0] || '').trim().toUpperCase();
      const d = String(existingData[i][1] || '').trim();
      descColumnValues.push([d]);
      if (c && !existingIndex.has(c)) {
        existingIndex.set(c, { arrayOffset: i - startRow, desc: d });
      }
    }

    const newRowsToAppend = [];
    let updatedCount = 0;

    incomingMap.forEach((incomingDesc, code) => {
      if (!existingIndex.has(code)) {
        newRowsToAppend.push([code, incomingDesc]);
      } else {
        const entry = existingIndex.get(code);
        const normExisting = entry.desc.replace(/\s+/g, ' ').trim().toUpperCase();
        const normIncoming = incomingDesc.replace(/\s+/g, ' ').trim().toUpperCase();
        // Update description if local is blank or differs from master reference
        if (normIncoming && normExisting !== normIncoming) {
          descColumnValues[entry.arrayOffset][0] = incomingDesc;
          updatedCount++;
        }
      }
    });

    // Single-batch update for modified descriptions in existing rows (no slow per-row setValue loop)
    if (updatedCount > 0 && descColumnValues.length > 0) {
      medSheet.getRange(startRow + 1, 2, descColumnValues.length, 1).setValues(descColumnValues);
    }

    // Single-batch append for brand-new DCI codes
    if (newRowsToAppend.length > 0) {
      const appendStartRow = Math.max(medSheet.getLastRow() + 1, startRow + 1);
      medSheet.getRange(appendStartRow, 1, newRowsToAppend.length, 2)
        .setValues(newRowsToAppend)
        .setHorizontalAlignment('left');
    }

    // Build refreshed, sorted catalog list for immediate frontend state update
    const refreshedCatalogRes = getMasterDciCatalog();
    const catalog = (refreshedCatalogRes && refreshedCatalogRes.catalog) ? refreshedCatalogRes.catalog : [];

    return {
      success: true,
      addedCount: newRowsToAppend.length,
      updatedCount: updatedCount,
      totalCount: catalog.length,
      catalog: catalog,
      sheetName: medSheet.getName(),
      message: `Synced '${medSheet.getName()}' from '${refSheetName}': +${newRowsToAppend.length} new, ${updatedCount} updated (${catalog.length} total in catalog).`
    };
  } catch (err) {
    return {
      success: false,
      error: `Catalog sync failed: ${err.message}`
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Google Sheets Menu wrapper for syncMasterCatalogFromReferenceSheet()
 */
function syncMasterCatalogFromReferenceSheetMenu() {
  const ui = SpreadsheetApp.getUi();
  const res = syncMasterCatalogFromReferenceSheet();
  if (res && res.success) {
    ui.alert(
      '✅ Medicine Catalog Sync Complete',
      `${res.message}\n\n• Newly Added Codes: ${res.addedCount}\n• Updated Descriptions: ${res.updatedCount}\n• Total Catalog Items: ${res.totalCount}`,
      ui.ButtonSet.OK
    );
  } else {
    ui.alert(
      '❌ Catalog Sync Error',
      (res && res.error) ? res.error : 'Unknown error occurred during catalog sync.',
      ui.ButtonSet.OK
    );
  }
}

/**
 * Onboards an uncounted medicine into Stocks with baseline quantity and provisional 'PENDING COUNT' status
 */
function onboardProvisionalItem(payload) {
  try {
    const { itemCode, itemDesc, baselineQty, brandName, uom, acquisitionPrice } = payload;
    if (!itemCode || !itemDesc) {
      throw new Error("Item Code and Description are required.");
    }

    const cleanQty = parseFloat(String(baselineQty).replace(/[^0-9.-]/g, '')) || 0;
    const cleanPrice = parseFloat(String(acquisitionPrice || '0').replace(/[^0-9.-]/g, '')) || 0;

    return addNewMedicineOrBatch({
      itemCode: String(itemCode).trim().toUpperCase(),
      itemDesc: String(itemDesc).trim().toUpperCase(),
      brandName: String(brandName || 'Unverified').trim(),
      uom: String(uom || inferUomFromDescription(itemDesc)).trim(),
      qty: cleanQty,
      expDate: DCI_CONFIG.PROVISIONAL_EXPIRY_LABEL,
      acquisitionPrice: cleanPrice
    });
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Converts a provisional 'PENDING COUNT' row into one or more verified physical batches with real expiry dates
 */
function verifyAndSplitBatch(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const { rowIndex, batchId, itemCode, itemDesc, batches } = payload;
    if (!batches || !Array.isArray(batches) || batches.length === 0) {
      throw new Error("At least one verified physical batch must be provided.");
    }

    const info = getInventorySheetInfo();
    const sheet = info.sheet;
    const values = sheet.getDataRange().getValues();
    const ssTz = sheet.getParent().getSpreadsheetTimeZone();

    // 1. Locate the target provisional row
    let targetRowIndex = -1;
    if (batchId && info.colBatchId !== -1) {
      for (let r = 1; r < values.length; r++) {
        if (String(values[r][info.colBatchId] || '').trim() === String(batchId).trim()) {
          targetRowIndex = r + 1;
          break;
        }
      }
    }
    if (targetRowIndex === -1 && rowIndex && rowIndex <= values.length) {
      const codeAtRow = String(values[rowIndex - 1][info.colCode] || '').trim().toUpperCase();
      if (codeAtRow === String(itemCode).trim().toUpperCase()) {
        targetRowIndex = rowIndex;
      }
    }

    if (targetRowIndex === -1) {
      throw new Error(`Row for Item [${itemCode}] could not be located. Please refresh the inventory.`);
    }

    // 2. Update the first batch into the existing row in place
    const b1 = batches[0];
    const cleanQty1 = parseFloat(String(b1.qty).replace(/[^0-9.-]/g, '')) || 0;
    const cleanPrice1 = parseFloat(String(b1.price || '0').replace(/[^0-9.-]/g, '')) || 0;
    const cleanBrand1 = String(b1.brandName || '').trim();
    const cleanUom1 = String(b1.uom || inferUomFromDescription(itemDesc)).trim();
    const expObj1 = getExpiryDateObject(b1.expDate, ssTz);

    if (cleanBrand1 && info.colBrand !== -1) {
      sheet.getRange(targetRowIndex, info.colBrand + 1).setValue(cleanBrand1);
    }
    if (cleanUom1 && info.colUom !== -1) {
      sheet.getRange(targetRowIndex, info.colUom + 1).setValue(cleanUom1);
    }

    sheet.getRange(targetRowIndex, info.colQty + 1)
      .setValue(cleanQty1)
      .setNumberFormat('#,##0')
      .setHorizontalAlignment('right');

    if (expObj1) {
      sheet.getRange(targetRowIndex, info.colExp + 1)
        .setValue(expObj1)
        .setNumberFormat('dd/MM/yyyy')
        .setHorizontalAlignment('center');
    } else {
      sheet.getRange(targetRowIndex, info.colExp + 1)
        .setNumberFormat('@')
        .setValue(normalizeExpiryString(b1.expDate, ssTz))
        .setHorizontalAlignment('center');
    }

    if (info.colPrice !== -1) {
      sheet.getRange(targetRowIndex, info.colPrice + 1)
        .setValue(cleanPrice1)
        .setNumberFormat('"₱"#,##0.00')
        .setHorizontalAlignment('right');
    }

    // 3. Insert any additional split batches directly below
    for (let i = 1; i < batches.length; i++) {
      const bExtra = batches[i];
      addNewMedicineOrBatch({
        itemCode: itemCode,
        itemDesc: itemDesc,
        brandName: bExtra.brandName,
        uom: bExtra.uom || cleanUom1,
        qty: bExtra.qty,
        expDate: bExtra.expDate,
        acquisitionPrice: bExtra.price
      });
    }

    return {
      success: true,
      message: `Verified and encoded ${batches.length} batch(es) for [${itemCode}] ${itemDesc}!`
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}



/**
 * Menu Dialog: Shows Import Baseline Dialog
 */
function showImportBaselineDialog() {
  showAddBatchDialog();
}


/**
 * ============================================================================
 * DAILY FILE INJECTION & AUTOMATED CASCADING FEFO DEDUCTION ENGINE
 * ============================================================================
 * Ingests cleaned daily HIS files (CONSUMPTION_COMBINED_CLEANED,
 * ISSUANCE_STORAGE_CLEANED, or ISSUANCE_DISPENSING_CLEANED) and automatically
 * executes cascading FEFO deductions against active batches in the 'Stocks' sheet.
 */
/**
 * Pre-flight check: Inspects STOCK_OUT_LOG for any non-reverted FILE INJECTION matching sourceFileName
 */
function checkDuplicateInjectionFiles(sourceFileName) {
  try {
    const cleanSource = String(sourceFileName || '').trim();
    if (!cleanSource) {
      return { success: true, isDuplicate: false, duplicateFiles: [], priorTimestamp: '' };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const ssTz = ss.getSpreadsheetTimeZone();
    const logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!logSheet || logSheet.getLastRow() <= 1) {
      return { success: true, isDuplicate: false, duplicateFiles: [], priorTimestamp: '' };
    }

    const logData = logSheet.getDataRange().getValues();
    const uploadedNames = cleanSource.split(',').map(s => s.trim().toUpperCase()).filter(Boolean);
    const duplicateMatches = [];
    let priorTimestamp = '';

    for (let lr = logData.length - 1; lr >= 1; lr--) {
      const remarkStr = String(logData[lr][11] || '');
      const remarkUpper = remarkStr.toUpperCase();
      if (!remarkUpper.includes('FILE INJECTION:') || remarkUpper.includes('[REVERTED')) continue;

      for (let u = 0; u < uploadedNames.length; u++) {
        const uName = uploadedNames[u];
        if (uName && remarkUpper.includes(uName)) {
          if (!duplicateMatches.includes(uName)) {
            duplicateMatches.push(uName);
          }
          if (!priorTimestamp) {
            const rawTs = logData[lr][0];
            priorTimestamp = rawTs instanceof Date
              ? Utilities.formatDate(rawTs, ssTz, 'yyyy-MM-dd HH:mm:ss')
              : String(rawTs || '');
          }
        }
      }
    }

    return {
      success: true,
      isDuplicate: duplicateMatches.length > 0,
      duplicateFiles: duplicateMatches,
      priorTimestamp: priorTimestamp || 'an earlier session'
    };
  } catch (err) {
    return { success: false, isDuplicate: false, error: err.message };
  }
}

/**
 * Classifies an ARMMC Item Code + Description into 1 of 5 Procurement Categories
 */
function getProcurementCategoryBackend_(itemCode, itemDesc) {
  const c = String(itemCode || '').trim().toUpperCase();
  const d = String(itemDesc || '').trim();
  if (c.startsWith('DMDON') || c.startsWith('DMCSP') || /^\(\s*(DON|DONCSP|DOH)\b/i.test(d)) return 'DONATION';
  if (c.startsWith('DMEP') || /^\(\s*(EP|EMERGENCY)\b/i.test(d)) return 'EMERGENCY';
  if (c.startsWith('DMC') || /^\(\s*(C|CONSIGNMENT)\s*\)/i.test(d)) return 'CONSIGNMENT';
  if (c.startsWith('DMR')) return 'REGULAR';
  return 'OTHERS';
}

function buildInjectionSourceDetail_(rec, fallbackFileType) {
  let sourceDetail = (rec.fileType || fallbackFileType || 'HIS Report');
  if (rec.recipientSummary) {
    sourceDetail += ' → ' + String(rec.recipientSummary).trim();
  } else if (rec.consumptionQty || rec.storageQty || rec.dispensingQty || rec.wardsQty) {
    const breakdown = [];
    if (rec.storageQty) breakdown.push('Pharm Storage: ' + rec.storageQty);
    if (rec.wardsQty) breakdown.push('Wards/Depts: ' + rec.wardsQty);
    if (rec.dispensingQty) breakdown.push('Disp: ' + rec.dispensingQty);
    if (rec.consumptionQty) breakdown.push('Cons: ' + rec.consumptionQty);
    sourceDetail += ' [' + breakdown.join(', ') + ']';
  }
  return sourceDetail;
}

function executeFileInjectionDeduction(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(45000); // 45-second atomic lock to guarantee concurrency safety
  try {
    const { sourceFileName, fileType, transactionDate, records, forceOverrideDuplicate } = payload || {};
    if (!records || !Array.isArray(records) || records.length === 0) {
      throw new Error("No deduction records provided in file injection payload.");
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const ssTz = ss.getSpreadsheetTimeZone();
    const activeDivKey = getActiveDivisionKey();
    const nowObj = new Date();
    const cleanDate = String(transactionDate || Utilities.formatDate(nowObj, ssTz, 'yyyy-MM-dd')).trim();
    const cleanSource = String(sourceFileName || 'Cleaned HIS File').trim();
    const injBatchId = 'INJ-' + Utilities.formatDate(nowObj, ssTz, 'yyyyMMdd-HHmmss');
    const injPrefix = 'File Injection: [' + activeDivKey + '] ';

    // 0. DUPLICATE FILE INJECTION GUARD: Check STOCK_OUT_LOG before touching any stock
    if (!forceOverrideDuplicate) {
      const logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
      if (logSheet && logSheet.getLastRow() > 1) {
        const logData = logSheet.getDataRange().getValues();
        const uploadedNames = cleanSource.split(',').map(s => s.trim().toUpperCase()).filter(Boolean);
        const duplicateMatches = [];
        let priorTimestamp = '';

        for (let lr = logData.length - 1; lr >= 1; lr--) {
          const remarkStr = String(logData[lr][11] || '');
          const remarkUpper = remarkStr.toUpperCase();
          if (!remarkUpper.includes('FILE INJECTION:') || remarkUpper.includes('[REVERTED')) continue;

          for (let u = 0; u < uploadedNames.length; u++) {
            const uName = uploadedNames[u];
            if (uName && remarkUpper.includes(uName)) {
              if (!duplicateMatches.includes(uName)) {
                duplicateMatches.push(uName);
              }
              if (!priorTimestamp) {
                const rawTs = logData[lr][0];
                priorTimestamp = rawTs instanceof Date
                  ? Utilities.formatDate(rawTs, ssTz, 'yyyy-MM-dd HH:mm:ss')
                  : String(rawTs || '');
              }
            }
          }
        }

        if (duplicateMatches.length > 0) {
          return {
            success: false,
            isDuplicateBlocked: true,
            duplicateFiles: duplicateMatches,
            priorTimestamp: priorTimestamp || 'an earlier session',
            error: '🛑 DUPLICATE FILE BLOCKED: File(s) [' + duplicateMatches.join(', ') + '] were ALREADY injected on ' +
              (priorTimestamp || 'an earlier session') + '. Deduction aborted to prevent subtracting stocks twice!'
          };
        }
      }
    }

    // 1. Fetch active inventory from sheet
    const info = getInventorySheetInfo();
    const sheet = info.sheet;
    const values = sheet.getDataRange().getValues();

    // Map active batches in sheet
    const batchList = [];
    for (let r = 1; r < values.length; r++) {
      const row = values[r];
      const code = String(row[info.colCode] || '').trim().toUpperCase();
      if (!code) continue;

      const rawQty = row[info.colQty];
      const cleanQty = typeof rawQty === 'number' ? rawQty : (parseFloat(String(rawQty).replace(/[^0-9.-]/g, '')) || 0);
      const rawPrice = info.colPrice !== -1 ? row[info.colPrice] : 0;
      const cleanPrice = typeof rawPrice === 'number' ? rawPrice : (parseFloat(String(rawPrice).replace(/[^0-9.-]/g, '')) || 0);
      const expVal = row[info.colExp];
      const sortScore = getExpiryComparableScore(expVal, ssTz);

      batchList.push({
        rowIndex: r + 1,
        batchId: info.colBatchId !== -1 ? String(row[info.colBatchId] || '').trim() : '',
        itemCode: code,
        desc: String(row[info.colDesc] || '').trim(),
        cleanDesc: cleanGenericDesc(row[info.colDesc]),
        procCat: getProcurementCategoryBackend_(code, row[info.colDesc]),
        numericCode: extractNumericPart(code),
        brand: info.colBrand !== -1 ? String(row[info.colBrand] || '').trim() : '',
        uom: info.colUom !== -1 ? String(row[info.colUom] || '').trim() : '',
        qty: cleanQty,
        rawExp: expVal,
        price: cleanPrice,
        sortScore: sortScore
      });
    }

    let totalDeductedUnits = 0;
    let totalReturnedUnits = 0;
    let returnedItemsCount = 0;
    let executedBatchesCount = 0;
    let matchedMedicinesCount = 0;
    const unmatchedMedicines = [];
    const shortageWarnings = [];
    const pendingLogRows = [];
    const queueLogRow = (entry) => {
      pendingLogRows.push([
        entry.timestamp || nowObj,
        entry.dateOut || '',
        entry.itemCode || '',
        entry.itemDesc || '',
        entry.brandName || '',
        entry.uom || '',
        entry.expDate || '',
        entry.unitPrice || 0,
        entry.qtyOut || 0,
        entry.previousQty || 0,
        entry.remainingBalance || 0,
        entry.remarks || ''
      ]);
    };

    // 2. Process each injected record
    for (let i = 0; i < records.length; i++) {
      const rec = records[i];
      const rawCode = String(rec.itemCode || '').trim().toUpperCase();
      const rawDesc = String(rec.medicine || rec.desc || '').trim();
      const normDesc = cleanGenericDesc(rawDesc);
      const numCode = extractNumericPart(rawCode);
      const toDeduct = parseFloat(rec.quantityToDeduct || rec.delta || rec.qty) || 0;
      const toReturn = parseFloat(rec.quantityToReturn || rec.returnedQty) || 0;

      if (toDeduct <= 0 && toReturn <= 0) continue; // Only process positive deductions or returns

      const recProcCat = getProcurementCategoryBackend_(rawCode, rawDesc);

      // 4-tier procurement-safe matching (prevents Consignment/Donation from deducting Regular stock):
      // Tier 1: exact Item Code match
      // Tier 2: same Procurement Category + numeric DCI code core + compatible description
      // Tier 3: same Procurement Category + exact normalized generic description (handles long BizBox codes)
      // Tier 4: exact normalized generic description fallback ONLY when record has no conflicting procurement prefix
      let matchingBatches = batchList.filter(b => b.itemCode === rawCode);
      if (matchingBatches.length === 0 && numCode) {
        matchingBatches = batchList.filter(b => {
          if (b.numericCode !== numCode) return false;
          if (recProcCat !== 'OTHERS' && b.procCat !== recProcCat) return false;
          if (!normDesc || !b.cleanDesc) return true;
          return b.cleanDesc === normDesc || b.cleanDesc.includes(normDesc) || normDesc.includes(b.cleanDesc);
        });
      }
      if (matchingBatches.length === 0 && normDesc && recProcCat !== 'OTHERS') {
        matchingBatches = batchList.filter(b => b.procCat === recProcCat && b.cleanDesc === normDesc);
      }
      if (matchingBatches.length === 0 && normDesc && recProcCat === 'OTHERS') {
        const descCandidates = batchList.filter(b => b.cleanDesc === normDesc);
        const distinctCats = new Set(descCandidates.map(b => b.procCat));
        if (distinctCats.size <= 1) {
          matchingBatches = descCandidates;
        }
      }

      if (matchingBatches.length === 0) {
        unmatchedMedicines.push({
          itemCode: rawCode,
          medicine: rawDesc,
          quantityToDeduct: toDeduct,
          reason: "Not found in active inventory sheet"
        });

        // CRITICAL AUDIT: Log unmatched item into STOCK_OUT_LOG so auditors have a complete trail
        const sourceDetail = buildInjectionSourceDetail_(rec, fileType);

        queueLogRow({
          timestamp: nowObj,
          dateOut: cleanDate,
          itemCode: rawCode,
          itemDesc: rawDesc,
          brandName: '--',
          uom: inferUomFromDescription(rawDesc),
          expDate: 'UNMATCHED',
          unitPrice: 0,
          qtyOut: 0,
          previousQty: 0,
          remainingBalance: 0,
          remarks: injPrefix + cleanSource + ' (' + sourceDetail + ') [' + injBatchId + '] ⚠️ UNMATCHED: Demanded ' + toDeduct.toLocaleString() + ' units - not found in sheet'
        });
        continue;
      }

      matchedMedicinesCount++;

      // Sort matching batches in ascending FEFO order (earliest expiry first), with row index as FIFO tie-breaker
      matchingBatches.sort((a, b) => (a.sortScore - b.sortScore) || (a.rowIndex - b.rowIndex));

      let needed = toDeduct;
      for (let b of matchingBatches) {
        if (needed <= 0) break;
        if (b.qty <= 0) continue; // Batch already exhausted

        const deductFromBatch = Math.min(b.qty, needed);
        const newBal = b.qty - deductFromBatch;

        // Apply update to sheet cell
        sheet.getRange(b.rowIndex, info.colQty + 1)
          .setValue(newBal)
          .setNumberFormat('#,##0')
          .setHorizontalAlignment('right');

        if (info.colDateOut !== -1) {
          sheet.getRange(b.rowIndex, info.colDateOut + 1)
            .setNumberFormat('@')
            .setValue(cleanDate)
            .setHorizontalAlignment('center');
        }

        // Log transaction in STOCK_OUT_LOG
        const resolvedExp = normalizeExpiryString(b.rawExp, ssTz);
        const resolvedUom = b.uom || inferUomFromDescription(b.desc);
        const sourceDetail = buildInjectionSourceDetail_(rec, fileType);

        const bidTag = b.batchId ? ' [BID:' + b.batchId + ']' : '';
        queueLogRow({
          timestamp: nowObj,
          dateOut: cleanDate,
          itemCode: b.itemCode,
          itemDesc: b.desc,
          brandName: b.brand || 'Standard',
          uom: resolvedUom,
          expDate: resolvedExp,
          unitPrice: b.price,
          qtyOut: deductFromBatch,
          previousQty: b.qty,
          remainingBalance: newBal,
          remarks: injPrefix + cleanSource + ' (' + sourceDetail + ') [' + injBatchId + ']' + bidTag
        });

        // Update in-memory batch qty for any subsequent items in file
        b.qty = newBal;
        needed -= deductFromBatch;
        totalDeductedUnits += deductFromBatch;
        executedBatchesCount++;
      }

      // Option A: Add Returned Quantity back to the earliest matching batch (after FEFO deduction)
      if (toReturn > 0 && matchingBatches.length > 0) {
        const retBatch = matchingBatches[0];
        const prevRetQty = retBatch.qty;
        const newRetBal = prevRetQty + toReturn;

        sheet.getRange(retBatch.rowIndex, info.colQty + 1)
          .setValue(newRetBal)
          .setNumberFormat('#,##0')
          .setHorizontalAlignment('right');

        const resolvedExp = normalizeExpiryString(retBatch.rawExp, ssTz);
        const resolvedUom = retBatch.uom || inferUomFromDescription(retBatch.desc);
        const sourceDetail = buildInjectionSourceDetail_(rec, fileType);
        const bidTag = retBatch.batchId ? ' [BID:' + retBatch.batchId + ']' : '';

        queueLogRow({
          timestamp: nowObj,
          dateOut: cleanDate,
          itemCode: retBatch.itemCode,
          itemDesc: retBatch.desc,
          brandName: retBatch.brand || 'Standard',
          uom: resolvedUom,
          expDate: resolvedExp,
          unitPrice: retBatch.price,
          qtyOut: 0,
          previousQty: prevRetQty,
          remainingBalance: newRetBal,
          remarks: injPrefix + cleanSource + ' (' + sourceDetail + ') [' + injBatchId + ']' + bidTag + ' ↩️ RETURNED: +' + toReturn.toLocaleString() + ' units'
        });

        retBatch.qty = newRetBal;
        totalReturnedUnits += toReturn;
        returnedItemsCount++;
      }

      if (needed > 0) {
        shortageWarnings.push({
          itemCode: rawCode,
          medicine: rawDesc,
          requested: toDeduct,
          unfulfilledShortage: needed
        });

        // CRITICAL AUDIT: Log shortage into STOCK_OUT_LOG so auditors and pharmacists see why stock is 0 or short
        const repBatch = matchingBatches.find(b => b) || null;
        const resolvedExp = repBatch ? normalizeExpiryString(repBatch.rawExp, ssTz) : 'OUT OF STOCK';
        const resolvedUom = repBatch ? (repBatch.uom || inferUomFromDescription(repBatch.desc)) : inferUomFromDescription(rawDesc);
        const resolvedBrand = repBatch ? (repBatch.brand || 'Standard') : '--';
        const resolvedPrice = repBatch ? repBatch.price : 0;
        const sourceDetail = buildInjectionSourceDetail_(rec, fileType);

        const fulfilled = toDeduct - needed;
        const shortageRemark = (fulfilled > 0)
          ? injPrefix + cleanSource + ' (' + sourceDetail + ') [' + injBatchId + '] ⚠️ PARTIAL SHORTAGE (Deducted ' + fulfilled.toLocaleString() + ', Unfulfilled: ' + needed.toLocaleString() + ' units - stock exhausted)'
          : injPrefix + cleanSource + ' (' + sourceDetail + ') [' + injBatchId + '] ⚠️ OUT OF STOCK / SHORTAGE (Demanded ' + toDeduct.toLocaleString() + ' units, 0 available in sheet)';

        queueLogRow({
          timestamp: nowObj,
          dateOut: cleanDate,
          itemCode: repBatch ? repBatch.itemCode : rawCode,
          itemDesc: repBatch ? repBatch.desc : rawDesc,
          brandName: resolvedBrand,
          uom: resolvedUom,
          expDate: resolvedExp,
          unitPrice: resolvedPrice,
          qtyOut: 0,
          previousQty: 0,
          remainingBalance: 0,
          remarks: shortageRemark
        });
      }
    }

    // Batch-write all queued audit log rows in ONE single Sheets API call (10x-20x faster)
    if (pendingLogRows.length > 0) {
      let logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
      if (!logSheet) {
        logSheet = ss.insertSheet(CONFIG.LOG_SHEET_NAME);
        logSheet.getRange(1, 1, 1, 12).setValues([[
          'TIMESTAMP', 'DATE OUT', 'ITEM CODE', 'GENERIC NAME', 'BRAND NAME', 'UOM',
          'BATCH EXPIRY', 'UNIT PRICE', 'QTY OUT', 'PREVIOUS QTY', 'REMAINING BALANCE', 'REMARKS'
        ]]).setFontWeight('bold').setBackground('#f3f4f6');
        logSheet.setFrozenRows(1);
      }
      const startRow = logSheet.getLastRow() + 1;
      logSheet.getRange(startRow, 1, pendingLogRows.length, 12).setValues(pendingLogRows);
    }

    return {
      success: true,
      injBatchId: injBatchId,
      totalDeductedUnits: totalDeductedUnits,
      executedBatchesCount: executedBatchesCount,
      matchedMedicinesCount: matchedMedicinesCount,
      unmatchedMedicinesCount: unmatchedMedicines.length,
      unmatchedMedicines: unmatchedMedicines,
      shortageWarnings: shortageWarnings,
      sheetName: sheet.getName(),
      sheetGid: sheet.getSheetId(),
      message: 'File Injection Successful on tab [' + sheet.getName() + '] (gid: ' + sheet.getSheetId() + ')! Deducted ' + totalDeductedUnits.toLocaleString() + ' unit(s) across ' + executedBatchesCount + ' batch(es) via FEFO.'
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Reverts / Rolls back a File Injection session and restores the exact subtracted quantities
 * back to their matching inventory batches in the STORAGE sheet.
 */
function revertFileInjection(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(45000);
  try {
    const { targetSourceFile, targetTimestamp, targetInjId } = payload || {};
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const ssTz = ss.getSpreadsheetTimeZone();
    const logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!logSheet || logSheet.getLastRow() <= 1) {
      throw new Error('No Stock-Out Audit Log found to revert from.');
    }

    const logData = logSheet.getDataRange().getValues();
    const rowsToRevert = [];

    // Identify target injection rows (either by injId, or by sourceFile + timestamp, or most recent active injection)
    let resolvedMatchKey = '';
    for (let r = logData.length - 1; r >= 1; r--) {
      const row = logData[r];
      const remarkStr = String(row[11] || '');
      if (!remarkStr.includes('File Injection:') || remarkStr.includes('[REVERTED')) continue;

      const rawTs = row[0];
      const tsStr = rawTs instanceof Date
        ? Utilities.formatDate(rawTs, ssTz, 'yyyy-MM-dd HH:mm:ss')
        : String(rawTs || '').trim();

      const idMatch = remarkStr.match(/\[(INJ-\d{8}-\d{6})\]/);
      const rowInjId = idMatch ? idMatch[1] : '';

      if (targetInjId && rowInjId === targetInjId) {
        rowsToRevert.push({ logRowIndex: r + 1, row: row, tsStr: tsStr, remarkStr: remarkStr });
      } else if (!targetInjId && targetSourceFile && remarkStr.includes(targetSourceFile)) {
        if (!targetTimestamp || tsStr.substring(0, 16) === String(targetTimestamp).substring(0, 16)) {
          rowsToRevert.push({ logRowIndex: r + 1, row: row, tsStr: tsStr, remarkStr: remarkStr });
        }
      } else if (!targetInjId && !targetSourceFile) {
        // Default to the most recent active file injection session
        const sessionKey = rowInjId || (tsStr.substring(0, 16) + '|' + remarkStr.split('(')[0]);
        if (!resolvedMatchKey) resolvedMatchKey = sessionKey;
        if (sessionKey === resolvedMatchKey) {
          rowsToRevert.push({ logRowIndex: r + 1, row: row, tsStr: tsStr, remarkStr: remarkStr });
        }
      }
    }

    if (rowsToRevert.length === 0) {
      throw new Error('Could not find any active (non-reverted) File Injection records matching your request.');
    }

    const info = getInventorySheetInfo();
    const sheet = info.sheet;
    const invValues = sheet.getDataRange().getValues();

    let totalRestoredUnits = 0;
    let restoredBatchesCount = 0;
    const revertNow = new Date();
    const revertStamp = Utilities.formatDate(revertNow, ssTz, 'yyyy-MM-dd HH:mm');
    const revertLogRows = [];
    let invDirty = false;
    let logRemarksDirty = false;

    for (let i = 0; i < rowsToRevert.length; i++) {
      const item = rowsToRevert[i];
      const lRow = item.row;
      const code = String(lRow[2] || '').trim().toUpperCase();
      const desc = String(lRow[3] || '').trim();
      const brand = String(lRow[4] || '').trim().toUpperCase();
      const uom = String(lRow[5] || '').trim();
      const exp = normalizeExpiryString(lRow[6], ssTz);
      const price = parseFloat(String(lRow[7] || '0').replace(/[^0-9.-]/g, '')) || 0;
      const qtyOut = parseFloat(String(lRow[8] || '0').replace(/[^0-9.-]/g, '')) || 0;

      // Mark the original log row as [REVERTED] in memory (batch-written once after loop for speed)
      const updatedRemark = item.remarkStr + ' [REVERTED on ' + revertStamp + ']';
      logData[item.logRowIndex - 1][11] = updatedRemark;
      logRemarksDirty = true;

      if (qtyOut <= 0) continue; // Shortage/unmatched audit line had 0 deducted

      // Find matching row in active inventory sheet (1. Exact BATCH ID -> 2. Code + Brand + Expiry -> 3. Code + Expiry -> 4. Code alone)
      let targetInvRow = -1;
      const bidMatch = item.remarkStr.match(/\[BID:([^\]]+)\]/i);
      const logBatchId = bidMatch ? String(bidMatch[1] || '').trim() : '';

      if (logBatchId && info.colBatchId !== -1) {
        for (let r = 1; r < invValues.length; r++) {
          if (String(invValues[r][info.colBatchId] || '').trim() === logBatchId) {
            targetInvRow = r;
            break;
          }
        }
      }

      if (targetInvRow === -1) {
        for (let r = 1; r < invValues.length; r++) {
          const iCode = String(invValues[r][info.colCode] || '').trim().toUpperCase();
          if (iCode !== code) continue;
          const iBrand = info.colBrand !== -1 ? String(invValues[r][info.colBrand] || '').trim().toUpperCase() : '';
          const iExp = normalizeExpiryString(invValues[r][info.colExp], ssTz).toUpperCase();
          if (iExp === exp.toUpperCase() && (!brand || brand === 'STANDARD' || iBrand === brand)) {
            targetInvRow = r;
            break;
          }
        }
      }
      // Fallback: match by Item Code + Expiry, or Item Code alone
      if (targetInvRow === -1) {
        for (let r = 1; r < invValues.length; r++) {
          const iCode = String(invValues[r][info.colCode] || '').trim().toUpperCase();
          const iExp = normalizeExpiryString(invValues[r][info.colExp], ssTz);
          if (iCode === code && iExp === exp) {
            targetInvRow = r;
            break;
          }
        }
      }
      if (targetInvRow === -1) {
        for (let r = 1; r < invValues.length; r++) {
          const iCode = String(invValues[r][info.colCode] || '').trim().toUpperCase();
          if (iCode === code) {
            targetInvRow = r;
            break;
          }
        }
      }

      if (targetInvRow !== -1) {
        const curQtyRaw = invValues[targetInvRow][info.colQty];
        const curQty = typeof curQtyRaw === 'number' ? curQtyRaw : (parseFloat(String(curQtyRaw).replace(/[^0-9.-]/g, '')) || 0);
        const restoredQty = curQty + qtyOut;

        // Update in-memory array (batch-written once after loop for speed)
        invValues[targetInvRow][info.colQty] = restoredQty;
        invDirty = true;

        totalRestoredUnits += qtyOut;
        restoredBatchesCount++;

        // Queue audit trail entry for the restoration (batch-appended once after loop)
        revertLogRows.push([
          revertNow,
          Utilities.formatDate(revertNow, ssTz, 'yyyy-MM-dd'),
          code,
          desc,
          String(lRow[4] || ''),
          uom,
          exp,
          price,
          -qtyOut,
          curQty,
          restoredQty,
          'REVERTED File Injection: ' + String(targetSourceFile || 'Previous Injection') + ' (+' + qtyOut.toLocaleString() + ' units restored)'
        ]);
      }
    }

    // Batch write all changes in just 3 fast API calls (prevents timeout on large 400+ item reverts)
    if (invDirty && invValues.length > 1) {
      const qtyCol = invValues.slice(1).map(r => [r[info.colQty]]);
      sheet.getRange(2, info.colQty + 1, qtyCol.length, 1).setValues(qtyCol);
    }
    if (logRemarksDirty && logData.length > 1) {
      const remCol = logData.slice(1).map(r => [r[11]]);
      logSheet.getRange(2, 12, remCol.length, 1).setValues(remCol);
    }
    if (revertLogRows.length > 0) {
      logSheet.getRange(logSheet.getLastRow() + 1, 1, revertLogRows.length, 12).setValues(revertLogRows);
    }

    return {
      success: true,
      restoredUnits: totalRestoredUnits,
      restoredBatchesCount: restoredBatchesCount,
      revertedLogRows: rowsToRevert.length,
      message: 'Successfully reverted File Injection! Restored +' + totalRestoredUnits.toLocaleString() + ' unit(s) across ' + restoredBatchesCount + ' batch(es).'
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}



/**
 * Menu Dialog: Shows File Injection Dialog
 */
function showFileInjectionDialog() {
  const activeProf = getActiveDivisionProfile();
  const tpl = HtmlService.createTemplateFromFile('Index');
  tpl.INITIAL_DIVISION_KEY = activeProf.divisionKey;
  tpl.URL_DIVISION_OVERRIDE = '';
  const html = tpl
    .evaluate()
    .setWidth(1000)
    .setHeight(700)
    .setTitle('⚡ File Injection & Cascading FEFO Deduction - ARMMC');
  SpreadsheetApp.getUi().showModalDialog(html, 'File Injection & FEFO Deduction');
}

/**
 * Menu Dialog: Shows Medicine Audit Trail & Ledger Dialog
 */
function showMedicineAuditTrailDialog() {
  const activeProf = getActiveDivisionProfile();
  const tpl = HtmlService.createTemplateFromFile('Index');
  tpl.INITIAL_DIVISION_KEY = activeProf.divisionKey;
  tpl.URL_DIVISION_OVERRIDE = '';
  const html = tpl
    .evaluate()
    .setWidth(1050)
    .setHeight(720)
    .setTitle('📜 Medicine Audit Ledger & Transaction Tracker - ARMMC');
  SpreadsheetApp.getUi().showModalDialog(html, '📜 Medicine Audit Ledger - ARMMC');
}

/**
 * ============================================================================
 * ADMIN PASSWORD-PROTECTED DELETE HANDLERS
 * ============================================================================
 */
function isValidAdminPassword_(pwd) {
  const clean = String(pwd || '').trim();
  const allowed = CONFIG.ADMIN_DELETE_PASSWORDS || ['Ph@rmacy123', 'Stor@age321'];
  return allowed.indexOf(clean) !== -1;
}

/**
 * Clears all data rows (preserving Row 1 headers) in Stocks, and optionally STOCK_OUT_LOG & snapshot
 */
function clearAllDataAdmin(password, clearLogsToo) {
  if (!isValidAdminPassword_(password)) {
    return { success: false, error: 'Invalid Admin Password. Deletion aborted.' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const info = getInventorySheetInfo();
    const sheet = info.sheet;
    let clearedSheets = [];

    if (sheet && sheet.getLastRow() > 1) {
      sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getMaxColumns()).clearContent();
      clearedSheets.push(sheet.getName());
    }

    if (clearLogsToo) {
      const logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
      if (logSheet && logSheet.getLastRow() > 1) {
        logSheet.getRange(2, 1, logSheet.getLastRow() - 1, logSheet.getMaxColumns()).clearContent();
        clearedSheets.push(logSheet.getName());
      }
      if (typeof DCI_CONFIG !== 'undefined' && DCI_CONFIG.SNAPSHOT_SHEET_NAME) {
        const snapSheet = ss.getSheetByName(DCI_CONFIG.SNAPSHOT_SHEET_NAME);
        if (snapSheet && snapSheet.getLastRow() > 1) {
          snapSheet.getRange(2, 1, snapSheet.getLastRow() - 1, snapSheet.getMaxColumns()).clearContent();
          clearedSheets.push(snapSheet.getName());
        }
      }
    }

    return {
      success: true,
      message: clearedSheets.length > 0
        ? `Cleared all data from: ${clearedSheets.join(', ')} (headers preserved).`
        : 'Sheets are already empty (headers preserved).'
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Deletes a single batch row (or all rows in a consolidated group) from Stocks after verifying Admin Password
 */
function deleteInventoryBatchAdmin(password, payload) {
  if (!isValidAdminPassword_(password)) {
    return { success: false, error: 'Invalid Admin Password. Deletion aborted.' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const { batchId, batchIds, rowIndex, rowIndices, itemCode } = payload || {};
    const info = getInventorySheetInfo();
    const sheet = info.sheet;
    const values = sheet.getDataRange().getValues();
    const expectedCode = String(itemCode || '').trim().toUpperCase();

    // Multi-row consolidated deletion (resolve by BATCH_ID first, then delete bottom-to-top to prevent index shift)
    if ((Array.isArray(batchIds) && batchIds.length > 1) || (Array.isArray(rowIndices) && rowIndices.length > 1)) {
      const rowSet = new Set();

      if (Array.isArray(batchIds) && batchIds.length > 0 && info.colBatchId !== -1) {
        const bidMap = new Map();
        for (let r = 1; r < values.length; r++) {
          const bid = String(values[r][info.colBatchId] || '').trim();
          if (bid && !bidMap.has(bid)) bidMap.set(bid, r + 1);
        }
        for (let b of batchIds) {
          const cleanB = String(b || '').trim();
          if (cleanB && bidMap.has(cleanB)) {
            const rNum = bidMap.get(cleanB);
            if (!expectedCode || String(values[rNum - 1][info.colCode] || '').trim().toUpperCase() === expectedCode) {
              rowSet.add(rNum);
            }
          }
        }
      }

      if (rowSet.size === 0 && Array.isArray(rowIndices)) {
        for (let r of rowIndices) {
          const rNum = parseInt(r, 10);
          if (rNum >= 2 && rNum <= values.length && String(values[rNum - 1][info.colCode] || '').trim().toUpperCase() === expectedCode) {
            rowSet.add(rNum);
          }
        }
      }

      const validRows = Array.from(rowSet).sort((a, b) => b - a);

      if (validRows.length === 0) {
        return { success: false, error: `Could not locate consolidated rows for [${itemCode}]. Please refresh.` };
      }
      for (let i = 0; i < validRows.length; i++) {
        sheet.deleteRow(validRows[i]);
      }
      return {
        success: true,
        message: `Deleted ${validRows.length} consolidated row(s) for [${itemCode}] from ${sheet.getName()}.`
      };
    }

    let targetRowIndex = -1;
    if (batchId && info.colBatchId !== -1) {
      for (let r = 1; r < values.length; r++) {
        if (String(values[r][info.colBatchId] || '').trim() === String(batchId).trim()) {
          targetRowIndex = r + 1;
          break;
        }
      }
    }
    if (targetRowIndex === -1 && rowIndex && rowIndex <= values.length) {
      const codeAtRow = String(values[rowIndex - 1][info.colCode] || '').trim().toUpperCase();
      if (codeAtRow === expectedCode) {
        targetRowIndex = rowIndex;
      }
    }

    if (targetRowIndex === -1) {
      return { success: false, error: `Could not locate row for [${itemCode || batchId}]. Please refresh.` };
    }

    sheet.deleteRow(targetRowIndex);
    return {
      success: true,
      message: `Deleted [${itemCode || batchId}] (Row ${targetRowIndex}) from ${sheet.getName()}.`
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Repairs misparsed 2026 expiry dates in the active sheet by looking up the true
 * expiry date (year > 2026) from upstream Consignment and Storage spreadsheets.
 */
function repair2026ExpiryDatesFromUpstream() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const getSheetInfo = (targetSs) => {
      let sh = null;
      for (let i = 0; i < CONFIG.STORAGE_SHEET_ALIASES.length; i++) {
        const c = targetSs.getSheetByName(CONFIG.STORAGE_SHEET_ALIASES[i]);
        if (c) { sh = c; break; }
      }
      if (!sh) sh = targetSs.getSheets()[0];
      const lastCol = sh ? sh.getLastColumn() : 0;
      const lastRow = sh ? sh.getLastRow() : 0;
      if (!sh || lastCol < 2 || lastRow < 1) return { sheet: sh, lastRow: 0, colCode: -1, colBrand: -1, colExp: -1 };
      const hdrs = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim().toUpperCase());
      const findC = (cands) => {
        for (let k = 0; k < cands.length; k++) {
          const idx = hdrs.indexOf(cands[k]);
          if (idx !== -1) return idx;
        }
        return -1;
      };
      return {
        sheet: sh,
        lastRow: lastRow,
        colCode: findC(['ITEM CODE', 'DCI CODE', 'CODE']),
        colBrand: findC(['BRAND NAME', 'BRAND']),
        colExp: findC(['EXP DATE', 'EXPIRY DATE', 'EXPIRY', 'EXP'])
      };
    };

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const ssTz = ss.getSpreadsheetTimeZone() || 'Asia/Manila';
    const info = getSheetInfo(ss);
    const sheet = info.sheet;
    const lastRow = info.lastRow;
    if (lastRow < 2 || info.colCode === -1 || info.colExp === -1) {
      return { success: false, error: 'Active sheet has no inventory rows.' };
    }

    const upstreamMap = {};
    const loadUpstream = (sheetId) => {
      if (!sheetId || sheetId.includes('PASTE_')) return;
      try {
        const uSs = SpreadsheetApp.openById(sheetId);
        const uInfo = getSheetInfo(uSs);
        const uLastRow = uInfo.lastRow;
        if (uLastRow < 2 || uInfo.colCode === -1 || uInfo.colExp === -1) return;
        const uVals = uInfo.sheet.getRange(2, 1, uLastRow - 1, uInfo.sheet.getLastColumn()).getValues();
        uVals.forEach(r => {
          const code = String(r[uInfo.colCode] || '').trim().toUpperCase();
          const brand = uInfo.colBrand !== -1 ? String(r[uInfo.colBrand] || '').trim().toUpperCase() : '';
          const rawExp = r[uInfo.colExp];
          const expObj = (rawExp instanceof Date && !isNaN(rawExp.getTime())) ? rawExp : getExpiryDateObject(String(rawExp || '').trim(), ssTz);
          if (code && expObj && expObj.getFullYear() > 2026) {
            if (brand) upstreamMap[code + '|' + brand] = expObj;
            if (!upstreamMap[code]) upstreamMap[code] = expObj;
          }
        });
      } catch (e) {
        Logger.log('Upstream lookup warning: ' + e.message);
      }
    };

    loadUpstream(CONFIG.TARGET_SPREADSHEET_IDS && CONFIG.TARGET_SPREADSHEET_IDS.CONSIGNMENT);
    loadUpstream(CONFIG.TARGET_SPREADSHEET_IDS && CONFIG.TARGET_SPREADSHEET_IDS.STORAGE);

    const values = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
    let repairedCount = 0;
    for (let i = 0; i < values.length; i++) {
      const r = values[i];
      const code = String(r[info.colCode] || '').trim().toUpperCase();
      const brand = info.colBrand !== -1 ? String(r[info.colBrand] || '').trim().toUpperCase() : '';
      const rawExp = r[info.colExp];
      const expObj = (rawExp instanceof Date && !isNaN(rawExp.getTime())) ? rawExp : getExpiryDateObject(String(rawExp || '').trim(), ssTz);
      if (code && expObj && expObj.getFullYear() === 2026) {
        let trueExp = upstreamMap[code + '|' + brand] || upstreamMap[code];
        if (!trueExp) {
          const dayNum = expObj.getDate();
          if (dayNum >= 27 && dayNum <= 35) {
            trueExp = new Date(2000 + dayNum, expObj.getMonth() + 1, 0);
          }
        }
        if (trueExp) {
          sheet.getRange(i + 2, info.colExp + 1).setValue(trueExp).setNumberFormat('dd/MM/yyyy').setHorizontalAlignment('center');
          repairedCount++;
        }
      }
    }

    return {
      success: true,
      repairedCount: repairedCount,
      message: `Repaired ${repairedCount} misparsed 2026 expiry date(s) from upstream.`
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Push stock transfers (from Warehouse -> Storage, or Storage -> Dispensing via Pharmacy column)
 * into the target Google Spreadsheet.
 */
function pushTransfersToTargetSheet(transfers, targetDivision) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const divKey = String(targetDivision || '').trim().toUpperCase();
    if (!divKey || (divKey !== 'STORAGE' && divKey !== 'DISPENSING' && divKey !== 'CONSIGNMENT')) {
      return { success: false, error: 'Invalid target division: ' + targetDivision };
    }
    if (!Array.isArray(transfers) || transfers.length === 0) {
      return { success: false, error: 'No transfer items to push.' };
    }

    const props = PropertiesService.getScriptProperties();
    const targetId = (CONFIG.TARGET_SPREADSHEET_IDS && CONFIG.TARGET_SPREADSHEET_IDS[divKey])
      || props.getProperty('TARGET_SHEET_ID_' + divKey)
      || '';
    if (!targetId) {
      return {
        success: false,
        error: `Target Spreadsheet ID for ${divKey} is not configured. Set CONFIG.TARGET_SPREADSHEET_IDS.${divKey} in Code.gs.`
      };
    }

    const targetSs = SpreadsheetApp.openById(targetId);
    let targetSheet = null;
    for (let i = 0; i < CONFIG.STORAGE_SHEET_ALIASES.length; i++) {
      const candidate = targetSs.getSheetByName(CONFIG.STORAGE_SHEET_ALIASES[i]);
      if (candidate) { targetSheet = candidate; break; }
    }
    if (!targetSheet) {
      targetSheet = targetSs.getSheets()[0];
    }
    if (!targetSheet) {
      return { success: false, error: `Could not find an inventory sheet in ${divKey} spreadsheet.` };
    }

    let lastCol = targetSheet.getLastColumn();
    const lastRow = targetSheet.getLastRow();
    if (lastCol < 2 || lastRow < 1) {
      return { success: false, error: `Target sheet "${targetSheet.getName()}" has no header row.` };
    }

    const headers = targetSheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim().toUpperCase());
    const findCol = (candidates) => {
      for (let i = 0; i < candidates.length; i++) {
        const idx = headers.indexOf(candidates[i]);
        if (idx !== -1) return idx;
      }
      return -1;
    };

    const colCode = findCol(['ITEM CODE', 'DCI CODE', 'CODE']);
    const colDesc = findCol(['ITEM DESCRIPTION', 'GENERIC DESCRIPTION', 'DESCRIPTION', 'GENERIC NAME']);
    const colBrand = findCol(['BRAND NAME', 'BRAND']);
    const colUom = findCol(['UOM', 'UNIT']);
    const colQty = findCol(['QTY STORAGE', 'QTY', 'QUANTITY', 'WAREHOUSE QTY', 'STORAGE QTY', 'DISPENSING QTY', 'STOCK']);
    const colExp = findCol(['EXP DATE', 'EXPIRY DATE', 'EXPIRY']);
    const colPrice = findCol(['ACQUISITION PRICE', 'ACQ. PRICE', 'PRICE', 'UNIT COST']);
    const colSource = findCol(['SOURCE', 'FUND SOURCE']);
    const colBatch = findCol(['BATCH ID', 'BATCH', 'LOT NO', 'LOT']);
    const colDateOut = findCol(['DATE OUT']);
    let colRemarks = findCol(['REMARKS', 'REMARK']);
    if (colRemarks === -1) {
      colRemarks = lastCol;
      lastCol = lastCol + 1;
      targetSheet.getRange(1, lastCol).setValue('REMARKS').setFontWeight('bold').setHorizontalAlignment('center').setBackground('#f3f4f6');
    }

    if (colCode === -1 || colQty === -1) {
      return { success: false, error: `Target sheet "${targetSheet.getName()}" is missing ITEM CODE or QTY column.` };
    }

    const data = lastRow > 1 ? targetSheet.getRange(2, 1, lastRow - 1, lastCol).getValues() : [];
    const normExp = (v) => {
      if (!v) return '';
      if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      return String(v).trim();
    };

    let updatedCount = 0;
    let addedCount = 0;
    let totalUnits = 0;
    const rowsToAppend = [];

    transfers.forEach(t => {
      const qty = Number(t.qty) || 0;
      if (qty <= 0) return;
      const code = String(t.itemCode || '').trim().toUpperCase();
      const brand = String(t.brand || '').trim().toUpperCase();
      const exp = normExp(t.expiry).toUpperCase();

      let matchIdx = -1;
      for (let r = 0; r < data.length; r++) {
        const rCode = String(data[r][colCode] || '').trim().toUpperCase();
        if (rCode !== code) continue;
        const rBrand = colBrand !== -1 ? String(data[r][colBrand] || '').trim().toUpperCase() : '';
        const rExp = colExp !== -1 ? normExp(data[r][colExp]).toUpperCase() : '';
        if (rBrand === brand && rExp === exp) {
          matchIdx = r;
          break;
        }
      }

      if (matchIdx !== -1) {
        const currentQty = Number(data[matchIdx][colQty]) || 0;
        const newQty = currentQty + qty;
        data[matchIdx][colQty] = newQty;
        targetSheet.getRange(matchIdx + 2, colQty + 1).setValue(newQty);
        if (colPrice !== -1 && t.price && !data[matchIdx][colPrice]) {
          targetSheet.getRange(matchIdx + 2, colPrice + 1).setValue(t.price);
        }
        updatedCount++;
      } else {
        const newRow = new Array(lastCol).fill('');
        if (colCode !== -1) newRow[colCode] = t.itemCode || '';
        if (colDesc !== -1) newRow[colDesc] = t.itemDesc || '';
        if (colBrand !== -1) newRow[colBrand] = t.brand || '';
        if (colUom !== -1) newRow[colUom] = t.uom || '';
        if (colQty !== -1) newRow[colQty] = qty;
        if (colExp !== -1) {
          const expStr = String(t.expiry || '').trim();
          const ssTz = targetSheet.getParent().getSpreadsheetTimeZone() || 'Asia/Manila';
          const expObj = getExpiryDateObject(expStr, ssTz);
          newRow[colExp] = expObj || (/^[A-Za-z]{3}-\d{2}$/.test(expStr) ? "'" + expStr : expStr);
        }
        if (colPrice !== -1) newRow[colPrice] = t.price || '';
        if (colSource !== -1) newRow[colSource] = t.source || 'Regular';
        if (colBatch !== -1) newRow[colBatch] = t.batchNo || t.batchId || '';
        if (colRemarks !== -1) newRow[colRemarks] = (divKey === 'STORAGE') ? '📦 From Warehouse' : '📦 From Storage';
        rowsToAppend.push(newRow);
        addedCount++;
      }
      totalUnits += qty;
    });

    if (rowsToAppend.length > 0) {
      targetSheet.getRange(lastRow + 1, 1, rowsToAppend.length, lastCol).setValues(rowsToAppend);
    }

    // Sort target sheet data rows alphabetically by Generic Description (A -> Z), then FEFO (earliest expiry first)
    const finalLastRow = targetSheet.getLastRow();
    if (finalLastRow > 2 && colDesc !== -1) {
      const allRows = targetSheet.getRange(2, 1, finalLastRow - 1, lastCol).getValues();
      allRows.sort((a, b) => {
        const dA = cleanGenericDesc(a[colDesc] || a[colCode] || '');
        const dB = cleanGenericDesc(b[colDesc] || b[colCode] || '');
        const cmp = dA.localeCompare(dB);
        if (cmp !== 0) return cmp;
        if (colExp !== -1) {
          return getExpiryComparableScore(a[colExp], Session.getScriptTimeZone()) - getExpiryComparableScore(b[colExp], Session.getScriptTimeZone());
        }
        return 0;
      });
      targetSheet.getRange(2, 1, allRows.length, lastCol).setValues(allRows);
    }

    return {
      success: true,
      targetDivision: divKey,
      updatedCount,
      addedCount,
      totalUnits,
      message: `Synced +${totalUnits} units to ${divKey} (${updatedCount} updated, ${addedCount} new batches).`
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}
