// ============================================================
// Setup — run these ONCE before going live
// ============================================================

/**
 * STEP 1: Creates config sheets in the spreadsheet.
 * Run this first. It won't overwrite sheets that already exist.
 */
function setupSheets() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);

  _createSheet(ss, CONFIG.VA_SHIFTS_SHEET, [
    'VA Name', 'Notes',
  ]);

  _createSheet(ss, CONFIG.VA_EMAILS_SHEET, [
    'VA Display Name', 'Google Email (@roofignite.com)', 'Notes',
  ]);

  SpreadsheetApp.getUi().alert(
    '✅ Setup complete!\n\n' +
    'Two config sheets created (or already existed):\n\n' +
    '• VA_SHIFTS   — list every VA name\n' +
    '• VA_EMAILS   — link VA display names to their Google accounts\n\n' +
    'Fill them in, then deploy the web app.'
  );
}

// ── Private helper ───────────────────────────────────────────

function _createSheet(ss, name, headers) {
  if (ss.getSheetByName(name)) {
    Logger.log('Sheet already exists: ' + name);
    return;
  }

  const sheet = ss.insertSheet(name);
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length)
    .setBackground('#1a73e8')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(11);
  sheet.setFrozenRows(1);
  headers.forEach((_, j) => sheet.autoResizeColumn(j + 1));
  Logger.log('Created sheet: ' + name);
}

/**
 * ONE-TIME: Seeds VA_SHIFTS and VA_EMAILS with initial VA names.
 * Delete after running.
 */
function seedVAData() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);

  const shiftsSheet = ss.getSheetByName(CONFIG.VA_SHIFTS_SHEET);
  shiftsSheet.clearContents();
  const shiftsData = [
    ['VA Name', 'Notes'],
    ['Ed',       ''],
    ['Mark',     ''],
    ['Myra',     ''],
    ['Lou',      ''],
    ['Veronica', ''],
    ['Jell',     ''],
    ['Rovy',     ''],
    ['Jessica',  ''],
    ['Jan',      ''],
    ['Bea',      ''],
    ['Klaie',    ''],
    ['Ena',      ''],
    ['Rincee',   ''],
    ['Dan',      ''],
    ['Kirk',     ''],
    ['Jayson',   ''],
    ['Neil',     ''],
    ['Ann',      'Flex VA'],
    ['Maykee',   'Flex VA'],
    ['Reyn',     'Flex VA'],
  ];
  shiftsSheet.getRange(1, 1, shiftsData.length, 2).setValues(shiftsData);
  shiftsSheet.getRange(1, 1, 1, 2).setBackground('#1a73e8').setFontColor('#fff').setFontWeight('bold');
  shiftsSheet.setFrozenRows(1);

  Logger.log('VA_SHIFTS seeded: ' + (shiftsData.length - 1) + ' VAs');
  Logger.log('Done! Fill in VA_EMAILS sheet with Google email addresses.');
}
