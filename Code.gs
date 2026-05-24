// ============================================================
// Lead Tracker — Web App
// CONFIG lives in:  Logbook Dashboard  (SPREADSHEET_ID)
// LEADS live in:    Logbook 2.0        (LEADS_SPREADSHEET_ID)
// ============================================================

const CONFIG = {
  // —— Spreadsheets ————————————————————————————————————————
  SPREADSHEET_ID:       '1kZOU4BqsFJERnU5J4hlTyRk03C3JrRWlKeIfc7mA_DU', // Logbook Dashboard (config/ops)
  LEADS_SPREADSHEET_ID: '1Kd0smsW26IJR1H5kJ0MP0kH8jPOTazo2_TbLEkgmbRs', // Logbook 2.0 (live leads)

  // —— Sheet names ————————————————————————————————————————
  MAIN_SHEET_KEYWORD: 'MAIN',      // match any sheet whose name contains "MAIN" (case-insensitive)
  VA_SHIFTS_SHEET:    'VA_SHIFTS',
  VA_EMAILS_SHEET:    'VA_EMAILS',

  // —— Logbook 2.0 — lead columns (1-based for getRange / setValue) ——
  COL_VA:             1,   // A — editable
  COL_DATE:           2,   // B — GHL / read-only
  COL_SUB_ACCOUNT:    3,   // C — GHL / read-only
  COL_LEAD_NAME:      4,   // D — GHL / read-only
  COL_ADDRESS:        5,   // E — GHL / read-only
  COL_DISTANCE:       6,   // F — GHL / read-only
  COL_STATUS:         7,   // G — editable
  COL_SCHED_DATE:     8,   // H — editable
  COL_CONFIRMED_BY:   9,   // I — editable
  COL_CONFIRMED_DATE: 10,  // J — editable
  COL_FOLLOWUP_1:     11,  // K — editable
  COL_FOLLOWUP_2:     12,  // L — editable
  COL_FOLLOWUP_3:     13,  // M — editable
  COL_FOLLOWUP_4:     14,  // N — editable
  COL_FOLLOWUP_5:     15,  // O — editable

  // Columns VAs are allowed to edit (1-based)
  EDITABLE_COLS: [1, 7, 8, 9, 10, 11, 12, 13, 14, 15],

  // —— Admin —————————————————————————————————————————————
  ADMIN_EMAILS: ['leila@roofignite.com'],
};

// ============================================================
// WEB APP
// ============================================================

function doGet() {
  const email    = Session.getEffectiveUser().getEmail();
  const configSs = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const vaName   = getVANameByEmail(configSs, email);
  const isAdmin  = CONFIG.ADMIN_EMAILS.includes(email.toLowerCase());

  const tmpl       = HtmlService.createTemplateFromFile('Dashboard');
  tmpl.vaName      = vaName   || '';
  tmpl.userEmail   = email    || '';
  tmpl.isAdmin     = isAdmin;

  return tmpl.evaluate()
    .setTitle('Lead Tracker')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// —— Server functions called from Dashboard ————————————————

/**
 * Returns the leads for the logged-in VA (or all leads for admins).
 * Each lead row includes _sheet and _row so the client can save edits.
 */
function getMyLeads() {
  try {
    const email    = Session.getEffectiveUser().getEmail();
    const cache    = CacheService.getUserCache();
    const cacheKey = 'leads_' + email;

    // Return cached result if fresh (30s)
    const cached = cache.get(cacheKey);
    if (cached) {
      try { return JSON.parse(cached); } catch(e) { /* ignore bad cache */ }
    }

    const configSs = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const leadsSs  = SpreadsheetApp.openById(CONFIG.LEADS_SPREADSHEET_ID);
    const vaName   = getVANameByEmail(configSs, email);
    const isAdmin  = CONFIG.ADMIN_EMAILS.includes(email.toLowerCase());

    if (!vaName && !isAdmin) {
      return { error: 'Your email (' + email + ') is not registered. Ask an admin to add you to the VA_EMAILS sheet.', vaName: null, leads: [] };
    }

    const leads = fetchLeads(leadsSs, isAdmin ? null : vaName);

    const vaSheet = configSs.getSheetByName(CONFIG.VA_SHIFTS_SHEET);
    const vaList  = vaSheet && vaSheet.getLastRow() > 1
      ? vaSheet.getDataRange().getValues().slice(1).map(r => r[0].toString().trim()).filter(Boolean)
      : [];

    const result = {
      vaName:    vaName || 'Admin',
      isAdmin,
      leads,
      dropdowns: {
        vaList,
        statusList: ['', 'Call back', 'Cancelled/Invalid', 'Scheduled', 'No Answer', 'Voicemail', 'Not Interested'],
      },
    };

    // Cache for 30 seconds (avoids hammering Sheets on every tab switch)
    try { cache.put(cacheKey, JSON.stringify(result), 30); } catch(e) { /* ignore if too large */ }

    return result;
  } catch (e) {
    return { error: e.message, vaName: null, leads: [] };
  }
}

/**
 * Saves one cell edit back to Logbook 2.0.
 * Returns { ok: true } or { error: '...' }.
 */
function updateLeadField(sheetName, rowNumber, colNumber, value) {
  try {
    if (!CONFIG.EDITABLE_COLS.includes(colNumber)) {
      return { error: 'Column ' + colNumber + ' is read-only.' };
    }

    const email    = Session.getEffectiveUser().getEmail();
    const configSs = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const vaName   = getVANameByEmail(configSs, email);
    const isAdmin  = CONFIG.ADMIN_EMAILS.includes(email.toLowerCase());

    const leadsSs = SpreadsheetApp.openById(CONFIG.LEADS_SPREADSHEET_ID);
    const sheet   = leadsSs.getSheetByName(sheetName);
    if (!sheet) return { error: 'Sheet not found: ' + sheetName };

    if (!isAdmin) {
      const rowVA = sheet.getRange(rowNumber, CONFIG.COL_VA).getValue().toString().trim();
      if (rowVA.toLowerCase() !== (vaName || '').toLowerCase()) {
        return { error: 'You can only edit your own leads.' };
      }
    }

    sheet.getRange(rowNumber, colNumber).setValue(value);
    SpreadsheetApp.flush();
    return { ok: true };
  } catch (e) {
    return { error: e.message };
  }
}

/**
 * Returns dropdown options for the web app.
 */
function getDropdownOptions() {
  try {
    const configSs = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);

    const vaSheet = configSs.getSheetByName(CONFIG.VA_SHIFTS_SHEET);
    const vaList  = vaSheet && vaSheet.getLastRow() > 1
      ? vaSheet.getDataRange().getValues().slice(1).map(r => r[0].toString().trim()).filter(Boolean)
      : [];

    return {
      vaList,
      statusList: ['', 'Call back', 'Cancelled/Invalid', 'Scheduled', 'No Answer', 'Voicemail', 'Not Interested'],
    };
  } catch (e) {
    return { vaList: [], statusList: [] };
  }
}

// —— Internals ————————————————————————————————————————————

function fetchLeads(leadsSs, vaName) {
  const leads = [];
  const LIMIT = 500;

  leadsSs.getSheets().forEach(sheet => {
    if (!_isLeadSheet(sheet)) return;
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const numCols  = CONFIG.COL_FOLLOWUP_5;
    const startRow = Math.max(2, lastRow - LIMIT + 1);
    const numRows  = lastRow - startRow + 1;

    const headers   = sheet.getRange(1, 1, 1, numCols).getValues()[0];
    const all       = sheet.getRange(startRow, 1, numRows, numCols).getValues();
    const rowOffset = startRow - 1;

    for (let i = 0; i < all.length; i++) {
      const rowVA = all[i][CONFIG.COL_VA - 1].toString().trim();
      if (vaName && rowVA.toLowerCase() !== vaName.toLowerCase()) continue;
      if (!all[i][CONFIG.COL_SUB_ACCOUNT - 1]) continue;

      const lead = { _sheet: sheet.getName(), _row: rowOffset + i + 1 };
      headers.forEach((h, j) => { lead[h || 'col' + (j + 1)] = all[i][j]; });
      leads.push(lead);
    }
  });

  return leads;
}

/** True if this sheet is a lead sheet (name contains "MAIN"). */
function _isLeadSheet(sheet) {
  return sheet.getName().toUpperCase().includes(CONFIG.MAIN_SHEET_KEYWORD);
}

function getVANameByEmail(configSs, email) {
  const sheet = configSs.getSheetByName(CONFIG.VA_EMAILS_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return null;
  const lc   = email.toLowerCase();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if ((data[i][1] || '').toString().trim().toLowerCase() === lc) {
      return data[i][0].toString().trim();
    }
  }
  return null;
}
