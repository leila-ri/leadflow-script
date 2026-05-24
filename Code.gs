// ============================================================
// LOGBOOK – COMPLETE SCRIPT
// ============================================================
const CFG = {
  dashboardSheet: "DASHBOARD",
  leadsSheets:    ["ROOF, MAIN", "HVAC, MAIN", "GUTTER, Main","WINDOWS, MAIN"],
  incentiveSheet: "Incentives Summary",

  subTable: {
    subCol:      2,  // Col B = sub-account name
    vaCol:       4,  // Col D = assigned VA
    flagDateCol: 6,  // Col F = flag windows JSON (auto-managed by trigger)
    startRow:    7,
  },
  flexTable: {
    coreVACol: 8,   // Col H = core VA
    flexVACol: 11,  // Col K = flex VA
    startRow:  7,
    endRow:    50,  // increased from 16 to support more flex VA pairs
  },
  leads: {
    subCol:           3,  // Col C
    confirmedVACol:   9,  // Col I
    confirmedDateCol: 10, // Col J
    startRow:         2,
  },
  vaOut: { col: 7, row: 4 },

  redHex:    "#ea4236",
  orangeHex: "#fbbc04",
  yellowHex: "#ffff00",

  baseRate:   0.50,
  redMult:    2.0,
  orangeMult: 1.5,

  timestampCell: "K1",
  ANCHOR: "2026-03-22",
};


// ── DYNAMIC VA LISTS ─────────────────────────────────────────
// Core VAs = union of:
//   (a) col H of the flex table (VAs paired with a flex VA), AND
//   (b) col D of the sub-account table (ALL assigned VAs)
//   minus any flex VAs from col K.
// This ensures standalone core VAs like Klaie — who have no flex
// coverage partner — are still included.
function getDynamicVALists(dash) {
  var flexMap = buildFlexMap(dash);
  var flexVAs = Object.keys(flexMap);
  var flexSet = {};
  for (var i = 0; i < flexVAs.length; i++) flexSet[flexVAs[i]] = true;

  var coreSet = {};

  // (a) col H of flex table
  for (var row = CFG.flexTable.startRow; row <= CFG.flexTable.endRow; row++) {
    var core = String(dash.getRange(row, CFG.flexTable.coreVACol).getValue()).trim();
    if (core && !flexSet[core]) coreSet[core] = true;
  }

  // (b) col D of sub-account table — catches any VA not in the flex table
  var lastRow = dash.getLastRow();
  var start   = CFG.subTable.startRow;
  if (lastRow >= start) {
    var numRows = lastRow - start + 1;
    var vaVals  = dash.getRange(start, CFG.subTable.vaCol, numRows, 1).getValues();
    for (var i = 0; i < vaVals.length; i++) {
      var va = String(vaVals[i][0]).trim().replace(/,?\s*offline/gi, '').trim();
      if (va && !flexSet[va]) coreSet[va] = true;
    }
  }

  return {
    coreVAs:  Object.keys(coreSet),
    flexVAs:  flexVAs,
    flexMap:  flexMap,
    allKnown: Object.keys(coreSet).concat(flexVAs),
  };
}


// ── BI-WEEKLY PERIOD HELPERS ─────────────────────────────────
function getAnchorDate() {
  // Parse anchor date in UTC to avoid timezone shifts
  var parts = CFG.ANCHOR.split("-");
  return new Date(Date.UTC(parseInt(parts[0]), parseInt(parts[1]) - 1, parseInt(parts[2])));
}

function getBiweeklyPeriod(dateStr) {
  // Parse input date in UTC
  var parts = dateStr.split("-");
  var d = new Date(Date.UTC(parseInt(parts[0]), parseInt(parts[1]) - 1, parseInt(parts[2])));
  var anchor = getAnchorDate();

  var diff = Math.floor((d - anchor) / 86400000);
  var idx = Math.floor(diff / 14);

  var start = new Date(anchor);
  start.setUTCDate(start.getUTCDate() + idx * 14);

  var end = new Date(start);
  end.setUTCDate(end.getUTCDate() + 13);

  return { start: start, end: end, index: idx };
}

// Returns current period and the one immediately before it.
// The previous period is clamped to never start before the ANCHOR date —
// so no data before Mar 22 ever appears.
function getCurrentAndPrevPeriods() {
  var anchor  = getAnchorDate();
  var today   = new Date().toISOString().slice(0, 10);
  var curr    = getBiweeklyPeriod(today);

  var prevEnd = new Date(curr.start); prevEnd.setDate(prevEnd.getDate() - 1);
  var prev    = getBiweeklyPeriod(prevEnd.toISOString().slice(0, 10));

  // Clamp previous period start to anchor so nothing before Mar 22 shows
  if (prev.start < anchor) prev.start = new Date(anchor);

  // If prev and curr are the same period (we are in period 0, no previous yet),
  // just return curr twice — the UI will deduplicate gracefully.
  return { current: curr, previous: prev };
}

// Returns the Sun–Sat weeks covering both active periods (max 4 weeks).
// Weeks are never allowed to start before the ANCHOR date (Mar 22).
function getTwoPeriodsWeeks(currentPeriod, previousPeriod) {
  var anchor  = getAnchorDate();
  var weeks   = [];
  var cursor  = new Date(previousPeriod.start);
  cursor.setDate(cursor.getDate() - cursor.getDay()); // snap to Sunday

  // Never go before anchor
  if (cursor < anchor) cursor = new Date(anchor);

  var endDate = new Date(currentPeriod.end);

  while (cursor <= endDate) {
    var sun = new Date(cursor);
    var sat = new Date(cursor); sat.setDate(sat.getDate() + 6);
    if (sat >= previousPeriod.start && sun <= currentPeriod.end) {
      weeks.push({ sun: new Date(sun), sat: new Date(sat) });
    }
    cursor.setDate(cursor.getDate() + 7);
  }
  return weeks;
}


// ── FLAG WINDOW HELPERS ──────────────────────────────────────
// Col F stores a JSON array of flag windows per dashboard row:
//   [ { flag:"red"|"orange", since:"YYYY-MM-DD", until:"YYYY-MM-DD"|null }, ... ]
//
// Set flag  → push new window { flag, since:today, until:null }
// Clear flag → close last open window { until:today }
//
// This means appointments keep their rate permanently for the dates they were
// booked while a flag was active, even after the flag is removed.

function buildFlagDatesMap(dash) {
  var lastRow = dash.getLastRow();
  var start   = CFG.subTable.startRow;
  if (lastRow < start) return {};

  var numRows  = lastRow - start + 1;
  var subVals  = dash.getRange(start, CFG.subTable.subCol,      numRows, 1).getValues();
  var flagVals = dash.getRange(start, CFG.subTable.flagDateCol,  numRows, 1).getValues();
  var colors   = dash.getRange(start, CFG.subTable.subCol,      numRows, 1).getBackgrounds();
  var map      = {};

  for (var i = 0; i < numRows; i++) {
    var sub = String(subVals[i][0]).trim();
    if (!sub) continue;
    var raw     = String(flagVals[i][0]).trim();
    var windows = [];
    try { windows = raw ? JSON.parse(raw) : []; } catch (e) { windows = []; }

    // Live cell color — used as fallback when col F has no windows yet
    var liveFlag = null;
    if (colorMatches(colors[i][0], CFG.redHex))         liveFlag = "red";
    else if (colorMatches(colors[i][0], CFG.orangeHex)) liveFlag = "orange";

    map[sub] = { windows: windows, liveFlag: liveFlag };
  }
  return map;
}

// Returns the effective flag for an appointment on a specific date.
// entry = { windows: [...], liveFlag: "red"|"orange"|null }
//
// Priority:
//   1. If col F has windows, check if dateStr falls in any window (open or closed).
//      Closed windows still apply — removing a flag does NOT revert past appointments.
//   2. If col F is empty (trigger not yet set up, or account was flagged before
//      the trigger existed), fall back to the live cell color. This means ALL
//      appointments for that account count at the flagged rate until the flag
//      is removed — which is the correct behaviour for legacy accounts.
function effectiveFlagForDate(entry, dateStr) {
  if (!entry) return "white";

  // Support being called with a plain windows array (backward compat)
  var windows  = Array.isArray(entry) ? entry : (entry.windows  || []);
  var liveFlag = Array.isArray(entry) ? null  : (entry.liveFlag || null);

  // Check date windows first
  for (var i = 0; i < windows.length; i++) {
    var since = windows[i].since || "";
    var until = windows[i].until || "9999-12-31";
    if (dateStr >= since && dateStr <= until) return windows[i].flag || "white";
  }

  // No matching window — if there are NO windows at all and the cell is
  // currently flagged, apply the live flag (legacy / pre-trigger accounts).
  // If there ARE windows but none matched, the flag was removed before this
  // appointment date, so return white.
  if (windows.length === 0 && liveFlag) return liveFlag;

  return "white";
}

// Live flag map (current cell color only) — used for dashboard colouring
function buildFlagMap(dash) {
  var map     = {};
  var lastRow = dash.getLastRow();
  var start   = CFG.subTable.startRow;
  if (lastRow < start) return map;

  var numRows = lastRow - start + 1;
  var subs    = dash.getRange(start, CFG.subTable.subCol, numRows, 1).getValues();
  var colors  = dash.getRange(start, CFG.subTable.subCol, numRows, 1).getBackgrounds();
  for (var i = 0; i < numRows; i++) {
    var sub = String(subs[i][0]).trim();
    if (!sub) continue;
    if (colorMatches(colors[i][0], CFG.redHex))         map[sub] = "red";
    else if (colorMatches(colors[i][0], CFG.orangeHex)) map[sub] = "orange";
  }
  return map;
}


// ── ON-EDIT TRIGGER ──────────────────────────────────────────
// Register "onEdit" as an INSTALLABLE trigger in Apps Script → Triggers.
// Simple onEdit does not have permission to read backgrounds — use installable.

function onEdit(e) {
  if (!e) return;
  _handleFlagColorChange(e);
  _handleLeadAutoColor(e);
  _handleCancelledReasonDropdown(e);
}

function _handleFlagColorChange(e) {
  var sheet = e.range.getSheet();
  if (sheet.getName() !== CFG.dashboardSheet) return;
  var col = e.range.getColumn();
  var row = e.range.getRow();
  if (col !== CFG.subTable.subCol || row < CFG.subTable.startRow) return;

  var sub = String(sheet.getRange(row, CFG.subTable.subCol).getValue()).trim();
  if (!sub) return;

  var hex      = sheet.getRange(row, CFG.subTable.subCol).getBackground();
  var isRed    = colorMatches(hex, CFG.redHex);
  var isOrange = colorMatches(hex, CFG.orangeHex);
  var today    = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");

  var flagCell = sheet.getRange(row, CFG.subTable.flagDateCol);
  var raw      = String(flagCell.getValue()).trim();
  var windows  = [];
  try { windows = raw ? JSON.parse(raw) : []; } catch (err) { windows = []; }

  if (isRed || isOrange) {
    // Close any still-open window first (safety net)
    for (var i = 0; i < windows.length; i++) {
      if (!windows[i].until) windows[i].until = today;
    }
    windows.push({ flag: isRed ? "red" : "orange", since: today, until: null });
  } else {
    // Color cleared — close the most recent open window
    for (var i = windows.length - 1; i >= 0; i--) {
      if (!windows[i].until) { windows[i].until = today; break; }
    }
  }

  flagCell.setValue(windows.length ? JSON.stringify(windows) : "");
}

function _handleLeadAutoColor(e) {
  var sheet = e.range.getSheet();
  var found = false;
  for (var i = 0; i < CFG.leadsSheets.length; i++) {
    if (CFG.leadsSheets[i] === sheet.getName()) { found = true; break; }
  }
  if (!found) return;
  var row = e.range.getRow(), col = e.range.getColumn();
  if (col !== CFG.leads.subCol || row < CFG.leads.startRow) return;
  var sub = String(sheet.getRange(row, CFG.leads.subCol).getValue()).trim();
  if (!sub) return;
  var dash    = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CFG.dashboardSheet);
  if (!dash) return;
  var flagMap = buildFlagMap(dash);
  if (flagMap[sub] === "red")         sheet.getRange(row, CFG.leads.subCol).setBackground(CFG.redHex);
  else if (flagMap[sub] === "orange") sheet.getRange(row, CFG.leads.subCol).setBackground(CFG.orangeHex);
}


// ── MAIN BUTTON ──────────────────────────────────────────────
function updateDashboard() {
  var ss   = SpreadsheetApp.getActiveSpreadsheet();
  var dash = ss.getSheetByName(CFG.dashboardSheet);
  if (!dash) { SpreadsheetApp.getUi().alert("DASHBOARD sheet not found."); return; }

  var lists    = getDynamicVALists(dash);
  var allLeads = getAllLeads(ss);

  buildIncentiveSheet(ss, allLeads, lists);
  writeVASubAccountsToDashboard(ss, dash, lists.flexMap);

  dash.getRange(CFG.timestampCell)
    .setValue("Last updated: " + formatDate(new Date()) + " " + formatTime(new Date()));

  SpreadsheetApp.getUi().alert(
    "Done!\n\n" +
    "• Incentives Summary updated (current + previous period only)\n" +
    "• VA Sub-Accounts updated on Dashboard (Col G)"
  );
}


// ── WEB APP ──────────────────────────────────────────────────
function doGet(e) {
  if (e && e.parameter && e.parameter.format === 'json') {

    // ?format=json&data=all → full getAllData() payload (what the HTML dashboard uses)
    if (e.parameter.data === 'all') {
      return ContentService
        .createTextOutput(JSON.stringify(getAllData()))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // ?format=json → payout summary with appt counts + dollar amounts
    var ss      = SpreadsheetApp.getActiveSpreadsheet();
    var lists   = getDynamicVALists(ss.getSheetByName(CFG.dashboardSheet));
    var allVAs  = lists.coreVAs.concat(lists.flexVAs);
    var leads   = getAllLeads(ss);
    var dash    = ss.getSheetByName(CFG.dashboardSheet);
    var flagMap = dash ? buildFlagDatesMap(dash) : {};

    var periods   = getCurrentAndPrevPeriods();
    var tz        = Session.getScriptTimeZone();
    var currStart = Utilities.formatDate(periods.current.start,  tz, "yyyy-MM-dd");
    var currEnd   = Utilities.formatDate(periods.current.end,    tz, "yyyy-MM-dd");
    var prevStart = Utilities.formatDate(periods.previous.start, tz, "yyyy-MM-dd");
    var prevEnd   = Utilities.formatDate(periods.previous.end,   tz, "yyyy-MM-dd");

    var tally = {};
    for (var i = 0; i < allVAs.length; i++) {
      tally[allVAs[i]] = {
        current: 0, currentCount: 0,
        previous: 0, previousCount: 0
      };
    }

    for (var i = 0; i < leads.length; i++) {
      var va  = String(leads[i][CFG.leads.confirmedVACol - 1]).trim();
      var sub = String(leads[i][CFG.leads.subCol - 1]).trim();
      var dt  = leads[i][CFG.leads.confirmedDateCol - 1];
      if (!va || !sub || !dt || !tally[va]) continue;

      var d = new Date(dt);
      if (isNaN(d.getTime())) continue;
      var dateStr = Utilities.formatDate(d, tz, "yyyy-MM-dd");

      var inCurrent  = dateStr >= currStart && dateStr <= currEnd;
      var inPrevious = dateStr >= prevStart && dateStr <= prevEnd;
      if (!inCurrent && !inPrevious) continue;

      var flag = effectiveFlagForDate(flagMap[sub] || [], dateStr);
      var rate = flag === 'red' ? 1.00 : flag === 'orange' ? 0.75 : 0.50;

      if (inCurrent) {
        tally[va].current      += rate;
        tally[va].currentCount++;
      } else {
        tally[va].previous      += rate;
        tally[va].previousCount++;
      }
    }

    var payouts = [];
    for (var i = 0; i < allVAs.length; i++) {
      var va   = allVAs[i];
      var type = lists.flexVAs.indexOf(va) >= 0 ? "Flex" : "Core";
      payouts.push({
        va:               va,
        type:             type,
        current_appts:    tally[va].currentCount,
        current_payout:   "$" + tally[va].current.toFixed(2),
        previous_appts:   tally[va].previousCount,
        previous_payout:  "$" + tally[va].previous.toFixed(2),
      });
    }

    return ContentService
      .createTextOutput(JSON.stringify({
        generated: Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm:ss"),
        periods: {
          current:  { start: currStart, end: currEnd },
          previous: { start: prevStart, end: prevEnd },
        },
        payouts: payouts,
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Logbook Dashboard")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getAllData() {
  var ss   = SpreadsheetApp.getActiveSpreadsheet();
  var dash = ss.getSheetByName(CFG.dashboardSheet);
  if (!dash) return { dashboard: null, incentives: [], periods: {} };

  var lastRow  = dash.getLastRow();
  var startRow = CFG.subTable.startRow;
  var numRows  = lastRow - startRow + 1;
  var dashData = [], colors = [];

  var lists        = getDynamicVALists(dash);
  var knownVAs     = lists.allKnown; // only core + flex VAs
  var flagDatesMap = buildFlagDatesMap(dash);
  var indMap       = {};

  if (numRows > 0) {
    var vals = dash.getRange(startRow, 1, numRows, 5).getValues();
    var bgs  = dash.getRange(startRow, CFG.subTable.subCol, numRows, 1).getBackgrounds();
    for (var i = 0; i < numRows; i++) {
      var sub   = String(vals[i][1]).trim();
      var vaRaw = String(vals[i][3]).trim();
      // Strip offline suffix, get clean VA name
      var va    = vaRaw.replace(/,?\s*offline/gi, "").trim();
      if (!sub || !va) continue;
      // Only include rows where VA is a known core or flex VA
      if (knownVAs.indexOf(va) === -1) continue;
      dashData.push([vals[i][0], sub, vals[i][2], va, vals[i][4]]);
      colors.push(bgs[i][0]);
      indMap[sub] = detectIndustry(String(vals[i][0]), sub);
    }
  }

  // Current + previous periods only
  var periods  = getCurrentAndPrevPeriods();
  var currStart = periods.current.start.toISOString().slice(0, 10);
  var currEnd   = periods.current.end.toISOString().slice(0, 10);
  var prevStart = periods.previous.start.toISOString().slice(0, 10);
  var prevEnd   = periods.previous.end.toISOString().slice(0, 10);

  var incRecords = [];

  for (var s = 0; s < CFG.leadsSheets.length; s++) {
    var sheet = ss.getSheetByName(CFG.leadsSheets[s]);
    if (!sheet) continue;
    var lLast = sheet.getLastRow();
    if (lLast < CFG.leads.startRow) continue;
    var lRows = lLast - CFG.leads.startRow + 1;
    var lData = sheet.getRange(CFG.leads.startRow, 1, lRows, CFG.leads.confirmedDateCol).getValues();

    for (var r = 0; r < lRows; r++) {
      var confirmedBy   = String(lData[r][CFG.leads.confirmedVACol - 1]).trim();
      var confirmedDate = lData[r][CFG.leads.confirmedDateCol - 1];
      var sub           = String(lData[r][CFG.leads.subCol - 1]).trim();
      if (!confirmedBy || !confirmedDate || !sub) continue;
      // Only include known VAs
      if (knownVAs.indexOf(confirmedBy) === -1) continue;

      var d = new Date(confirmedDate);
      if (isNaN(d.getTime())) continue;
      var dateStr = d.toISOString().slice(0, 10);

      var inCurrent  = dateStr >= currStart && dateStr <= currEnd;
      var inPrevious = dateStr >= prevStart && dateStr <= prevEnd;
      if (!inCurrent && !inPrevious) continue;

      var periodStart = inCurrent ? currStart : prevStart;

      var weekSun = new Date(d); weekSun.setDate(d.getDate() - d.getDay());
      var weekSat = new Date(weekSun); weekSat.setDate(weekSun.getDate() + 6);
      var weekLabel = fmtShortDate(weekSun) + " – " + fmtShortDate(weekSat);
      var weekStart = weekSun.toISOString().slice(0, 10);

      var windows = flagDatesMap[sub] || [];
      var effFlag = effectiveFlagForDate(windows, dateStr);

      incRecords.push({
        va:            confirmedBy,
        subaccount:    sub,
        confirmedBy:   confirmedBy,
        confirmedDate: dateStr,
        weekLabel:     weekLabel,
        weekStart:     weekStart,
        periodStart:   periodStart,
        flag:          effFlag,
        industry:      indMap[sub] || detectIndustry("", sub),
        isCurrent:     inCurrent,
      });
    }
  }

  incRecords.sort(function(a, b) { return b.confirmedDate.localeCompare(a.confirmedDate); });

  return {
    dashboard: {
      rows:      dashData,
      colors:    colors,
      flexMap:   lists.flexMap,
      flagDates: flagDatesMap,
    },
    incentives: incRecords,
    periods: {
      current:  { start: currStart, end: currEnd },
      previous: { start: prevStart, end: prevEnd },
    },
  };
}


// ── BUILD INCENTIVES SUMMARY SHEET ───────────────────────────
// Only writes current + previous bi-weekly periods (max 4 weeks).
// When a new period starts, the previous-previous period is automatically
// excluded because getTwoPeriodsWeeks only covers the rolling 2 periods.
function buildIncentiveSheet(ss, allLeads, lists) {
  var sheet = ss.getSheetByName(CFG.incentiveSheet);
  if (!sheet) sheet = ss.insertSheet(CFG.incentiveSheet);
  sheet.clearContents();
  sheet.clearFormats();

  var periods  = getCurrentAndPrevPeriods();
  var weeks    = getTwoPeriodsWeeks(periods.current, periods.previous);
  var allVAs   = lists.coreVAs.concat(lists.flexVAs);

  var dash         = ss.getSheetByName(CFG.dashboardSheet);
  var flagDatesMap = dash ? buildFlagDatesMap(dash) : {};

  var tally = {};
  for (var i = 0; i < allVAs.length; i++) {
    tally[allVAs[i]] = {};
    for (var w = 0; w < weeks.length; w++) tally[allVAs[i]]["w" + w] = { n: 0, o: 0, r: 0 };
  }

  for (var i = 0; i < allLeads.length; i++) {
    var row  = allLeads[i];
    var va   = String(row[CFG.leads.confirmedVACol - 1]).trim();
    var date = row[CFG.leads.confirmedDateCol - 1];
    var sub  = String(row[CFG.leads.subCol - 1]).trim();
    if (!va || !date || !tally[va]) continue;
    var d       = new Date(date);
    var dateStr = d.toISOString().slice(0, 10);
    var wIdx    = -1;
    for (var w = 0; w < weeks.length; w++) {
      if (d >= weeks[w].sun && d <= weeks[w].sat) { wIdx = w; break; }
    }
    if (wIdx === -1) continue;
    var windows = flagDatesMap[sub] || [];
    var flag    = effectiveFlagForDate(windows, dateStr);
    if (flag === "red")         tally[va]["w" + wIdx].r++;
    else if (flag === "orange") tally[va]["w" + wIdx].o++;
    else                        tally[va]["w" + wIdx].n++;
  }

  var r = 1;
  sheet.getRange(r, 1, 1, 8).merge()
    .setValue("Incentives Summary — Current & Previous Period Only")
    .setFontWeight("bold").setFontSize(14).setHorizontalAlignment("center")
    .setBackground("#434343").setFontColor("#ffffff");
  r++;

  sheet.getRange(r, 1, 1, 4).setValues([[
    "Current Period",
    formatDate(periods.current.start) + " – " + formatDate(periods.current.end),
    "Previous Period",
    formatDate(periods.previous.start) + " – " + formatDate(periods.previous.end),
  ]]).setFontWeight("bold").setBackground("#e8f0fe");
  r += 2;

  var totN = 0, totO = 0, totR = 0;
  for (var i = 0; i < allVAs.length; i++) {
    for (var w = 0; w < weeks.length; w++) {
      var d = tally[allVAs[i]]["w" + w];
      totN += d.n; totO += d.o; totR += d.r;
    }
  }
  var totE = totN * CFG.baseRate +
             totO * (CFG.baseRate * CFG.orangeMult) +
             totR * (CFG.baseRate * CFG.redMult);

  sheet.getRange(r, 1, 1, 4)
    .setValues([["Total Confirmed", "Total Earned", "🔴 Red ($1.00)", "🟠 Orange ($0.75)"]])
    .setFontWeight("bold").setBackground("#f3f3f3");
  r++;
  sheet.getRange(r, 1, 1, 4)
    .setValues([[totN + totO + totR, "$" + totE.toFixed(2), totR, totO]])
    .setFontSize(12).setFontWeight("bold");
  r += 2;

  sheet.getRange(r, 1, 1, 8)
    .setValues([["VA", "Type", "Period / Week", "Confirmed", "Normal ($0.50)", "Orange ($0.75)", "Red ($1.00)", "Total Earned"]])
    .setFontWeight("bold").setBackground("#434343").setFontColor("#ffffff");
  r++;

  for (var i = 0; i < allVAs.length; i++) {
    var va      = allVAs[i];
    var type    = lists.flexVAs.indexOf(va) >= 0 ? "Flex" : "Core";
    var vaAppts = 0, vaEarned = 0;
    var shade   = i % 2 === 0 ? "#ffffff" : "#f9f9f9";

    for (var w = 0; w < weeks.length; w++) {
      var d      = tally[va]["w" + w];
      var appts  = d.n + d.o + d.r;
      var earned = d.n * CFG.baseRate +
                   d.o * (CFG.baseRate * CFG.orangeMult) +
                   d.r * (CFG.baseRate * CFG.redMult);
      vaAppts  += appts;
      vaEarned += earned;
      var inCurr    = weeks[w].sun >= periods.current.start;
      var periodTag = inCurr ? "[Current] " : "[Previous] ";
      var wLabel    = periodTag + formatDate(weeks[w].sun) + " – " + formatDate(weeks[w].sat);
      var rowBg     = inCurr ? "#f0f7ff" : shade;
      sheet.getRange(r, 1, 1, 8)
        .setValues([[va, type, wLabel, appts, d.n, d.o, d.r, "$" + earned.toFixed(2)]])
        .setBackground(rowBg);
      if (d.r > 0) sheet.getRange(r, 7).setBackground(CFG.redHex).setFontColor("#ffffff");
      if (d.o > 0) sheet.getRange(r, 6).setBackground(CFG.orangeHex);
      r++;
    }
    sheet.getRange(r, 1, 1, 8)
      .setValues([[va, type, "Subtotal", vaAppts, "", "", "", "$" + vaEarned.toFixed(2)]])
      .setFontWeight("bold").setBackground("#e8f0fe");
    r++;
  }

  sheet.getRange(r, 1, 1, 8)
    .setValues([["GRAND TOTAL", "", "", totN + totO + totR, "", "", "", "$" + totE.toFixed(2)]])
    .setFontWeight("bold").setBackground("#434343").setFontColor("#ffffff");
  sheet.autoResizeColumns(1, 8);
  try { sheet.setFrozenRows(6); } catch (e) {}
}


// ── WRITE VA SUB-ACCOUNTS TO DASHBOARD ───────────────────────
function writeVASubAccountsToDashboard(ss, dash, flexMap) {
  var col = CFG.vaOut.col;
  var row = CFG.vaOut.row;

  var coreToFlex = {};
  for (var fv in flexMap) {
    var cores = flexMap[fv];
    for (var c = 0; c < cores.length; c++) coreToFlex[cores[c]] = fv;
  }

  var lastRow = dash.getLastRow();
  var start   = CFG.subTable.startRow;
  if (lastRow < start) return;
  var numRows = lastRow - start + 1;
  var subVals = dash.getRange(start, CFG.subTable.subCol, numRows, 1).getValues();
  var vaVals  = dash.getRange(start, CFG.subTable.vaCol,  numRows, 1).getValues();
  var colors  = dash.getRange(start, CFG.subTable.subCol, numRows, 1).getBackgrounds();

  dash.getRange(row, col, 300, 5).clearContent().clearFormat();
  dash.getRange(row, col, 1, 5).merge()
    .setValue("Sub-Accounts per VA")
    .setFontWeight("bold").setFontSize(11)
    .setBackground("#434343").setFontColor("#ffffff")
    .setHorizontalAlignment("center");
  dash.getRange(row + 1, col, 1, 5)
    .setValues([["Status", "VA", "Sub-Account", "Type", "Flex VA"]])
    .setFontWeight("bold").setBackground("#f3f3f3");

  var r = row + 2, prevVA = "", rowIdx = 0;
  for (var i = 0; i < numRows; i++) {
    var sub   = String(subVals[i][0]).trim();
    var vaRaw = String(vaVals[i][0]).trim();
    var va    = vaRaw.replace(/,?\s*offline/gi, "").trim();
    if (!sub || !va) continue;
    if (va !== prevVA) { rowIdx++; prevVA = va; }
    var hex      = colors[i][0];
    var isRed    = colorMatches(hex, CFG.redHex);
    var isOrange = colorMatches(hex, CFG.orangeHex);
    var isYellow = colorMatches(hex, CFG.yellowHex);
    var status   = isRed ? "🔴 Priority" : isOrange ? "🟠 Priority" : isYellow ? "🟡 New" : "Normal";
    var flex     = coreToFlex[va] || "";
    var shade    = rowIdx % 2 === 0 ? "#ffffff" : "#f0f4ff";
    var bg       = isRed ? "#fce8e6" : isOrange ? "#fef3cd" : isYellow ? "#fffde7" : shade;
    dash.getRange(r, col, 1, 5).setValues([[status, va, sub, "Core", flex]]).setBackground(bg);
    r++;
  }
  dash.autoResizeColumns(col, 5);
}


// ── HELPERS: LEADS ────────────────────────────────────────────
function getAllLeads(ss) {
  var all = [];
  for (var i = 0; i < CFG.leadsSheets.length; i++) {
    var sheet = ss.getSheetByName(CFG.leadsSheets[i]);
    if (!sheet) continue;
    var last = sheet.getLastRow();
    if (last < CFG.leads.startRow) continue;
    var numRows = last - CFG.leads.startRow + 1;
    all = all.concat(
      sheet.getRange(CFG.leads.startRow, 1, numRows, CFG.leads.confirmedDateCol).getValues()
    );
  }
  return all;
}


// ── HELPERS: FLEX MAP ─────────────────────────────────────────
function buildFlexMap(dash) {
  var map = {};
  for (var row = CFG.flexTable.startRow; row <= CFG.flexTable.endRow; row++) {
    var core = String(dash.getRange(row, CFG.flexTable.coreVACol).getValue()).trim();
    var flex = String(dash.getRange(row, CFG.flexTable.flexVACol).getValue()).trim();
    if (!core || !flex) continue;
    if (!map[flex]) map[flex] = [];
    if (map[flex].indexOf(core) === -1) map[flex].push(core);
  }
  return map;
}


// ── HELPERS: COLORS ───────────────────────────────────────────
function colorMatches(hex, target) {
  if (!hex || hex === "#ffffff" || hex === "white") return false;
  try {
    var a = hexToRgb(hex), b = hexToRgb(target);
    return Math.abs(a[0]-b[0]) < 20 && Math.abs(a[1]-b[1]) < 20 && Math.abs(a[2]-b[2]) < 20;
  } catch (e) { return false; }
}

function colorToFlag(hex) {
  if (!hex || hex === "#ffffff" || hex === "white") return "white";
  try {
    var c  = hex.replace("#","");
    var rv = parseInt(c.slice(0,2),16), g = parseInt(c.slice(2,4),16), b = parseInt(c.slice(4,6),16);
    if (Math.abs(rv-234)<20 && Math.abs(g-66)<20  && Math.abs(b-54)<20)  return "red";
    if (Math.abs(rv-251)<20 && Math.abs(g-188)<20 && Math.abs(b-4)<20)   return "orange";
    if (rv > 220 && g > 220 && b < 30) return "yellow";
  } catch (e) {}
  return "white";
}

function hexToRgb(hex) {
  var c = hex.replace("#","");
  return [parseInt(c.slice(0,2),16), parseInt(c.slice(2,4),16), parseInt(c.slice(4,6),16)];
}

function detectIndustry(col, name) {
  var s = ((col||"")+" "+(name||"")).toLowerCase();
  if (s.includes("hvac")||s.includes("heating")||s.includes("cooling")||
      s.includes("mechanical")||s.includes("refriger")||s.includes("furnace")||
      s.includes("air supply")||s.includes("armor air")||s.includes("kobist")||
      s.includes("brighter home")||s.includes("garden state")||
      s.includes("cotti")||s.includes("mr. cool")||s.includes("thompson heat")||
      s.includes("zone heat")) return "HVAC";
  if (s.includes("gutter")) return "Gutter";
  return "Roofing";
}


// ── HELPERS: FORMATTING ──────────────────────────────────────
function formatDate(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), "MM/dd/yyyy");
}
function formatTime(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), "hh:mm a");
}
function fmtShortDate(d) {
  return (d.getMonth()+1)+"/"+d.getDate()+"/"+d.getFullYear();
}


// ── DELETE ROWS UTILITY ───────────────────────────────────────
function deleteIncentiveRows() {
  var ss     = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ["ROOF, MAIN", "HVAC, MAIN", "GUTTER, Main"];
  for (var i = 0; i < sheets.length; i++) {
    var sheet = ss.getSheetByName(sheets[i]);
    if (!sheet) continue;
    sheet.deleteRows(2, 10);
  }
  SpreadsheetApp.getUi().alert("✅ Done! Rows 2–11 deleted from all 3 sheets.");
}




// ── SYNC COLORS FOR NEW ROWS (Time-based trigger every 1 min) ────
// For new leads added by GHL workflow only
// Ignores inherited colors — applies pure flag-based coloring:
// - Red flag window → red
// - Orange flag window → orange
// - No flag (white/yellow) → white

function syncColorsSinceLastUpdate() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dash = ss.getSheetByName(CFG.dashboardSheet);
  if (!dash) return;

  var flagDatesMap = buildFlagDatesMap(dash);
  var tz = Session.getScriptTimeZone();

  // Process each leads sheet
  for (var s = 0; s < CFG.leadsSheets.length; s++) {
    var sheet = ss.getSheetByName(CFG.leadsSheets[s]);
    if (!sheet) continue;

    var lastRow = sheet.getLastRow();
    if (lastRow < CFG.leads.startRow) continue;

    // Check last 5 rows for newly added leads (GHL automation)
    var checkFrom = Math.max(CFG.leads.startRow, lastRow - 5);
    var numRows = lastRow - checkFrom + 1;
    var data = sheet.getRange(checkFrom, 1, numRows, CFG.leads.confirmedDateCol).getValues();

    for (var r = 0; r < numRows; r++) {
      var row = checkFrom + r;
      var sub = String(data[r][CFG.leads.subCol - 1]).trim();  // col C

      if (!sub) continue;

      var flagEntry = flagDatesMap[sub];
      if (!flagEntry) {
        // No flag for this sub-account → set to white
        sheet.getRange(row, CFG.leads.subCol).setBackground("#ffffff");
        continue;
      }

      // Check BOTH dates: col B (date came) and col J (confirmed date)
      var dateCame = data[r][1];  // col B
      var dateConfirmed = data[r][CFG.leads.confirmedDateCol - 1];  // col J

      var flagFromB = null, flagFromJ = null;

      // Check col B (date came)
      if (dateCame) {
        var d = new Date(dateCame);
        if (!isNaN(d.getTime())) {
          var dateStr = Utilities.formatDate(d, tz, "yyyy-MM-dd");
          flagFromB = effectiveFlagForDate(flagEntry, dateStr);
        }
      }

      // Check col J (confirmed date)
      if (dateConfirmed) {
        var d = new Date(dateConfirmed);
        if (!isNaN(d.getTime())) {
          var dateStr = Utilities.formatDate(d, tz, "yyyy-MM-dd");
          flagFromJ = effectiveFlagForDate(flagEntry, dateStr);
        }
      }

      // Priority: red > orange > white
      var resultFlag = "white";
      if (flagFromB === "red" || flagFromJ === "red") {
        resultFlag = "red";
      } else if (flagFromB === "orange" || flagFromJ === "orange") {
        resultFlag = "orange";
      }

      // Apply the calculated color (ignore whatever was inherited)
      if (resultFlag === "red") {
        sheet.getRange(row, CFG.leads.subCol).setBackground(CFG.redHex);
      } else if (resultFlag === "orange") {
        sheet.getRange(row, CFG.leads.subCol).setBackground(CFG.orangeHex);
      } else {
        // No flag applies → white
        sheet.getRange(row, CFG.leads.subCol).setBackground("#ffffff");
      }
    }
  }
}


// ── HANDLE CANCELLED/INVALID REASON DROPDOWN (onEdit) ──────────
// When col G = "cancelled/invalid", adds required dropdown in col I
// DOES NOT touch colors — retains existing colors and manual changes
// Options: not interested, unqualified, OSA, fake lead, dup lead, # issue

function _handleCancelledReasonDropdown(e) {
  var sheet = e.range.getSheet();
  var found = false;
  for (var i = 0; i < CFG.leadsSheets.length; i++) {
    if (CFG.leadsSheets[i] === sheet.getName()) { found = true; break; }
  }
  if (!found) return;

  var row = e.range.getRow();
  if (row < CFG.leads.startRow) return;

  // Check col G (status)
  var status = String(sheet.getRange(row, 7).getValue()).trim();  // col G
  var reasonCell = sheet.getRange(row, 9);  // col I

  var reasons = ["not interested", "unqualified", "OSA", "fake lead", "dup lead", "# issue","offboarded"];
  var isCancelledOrInvalid = status.toLowerCase().includes("cancelled") || status.toLowerCase().includes("invalid");

  if (isCancelledOrInvalid) {
    // Add REQUIRED dropdown to col I (dropdown only, no color changes)
    var rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(reasons, true)
      .setAllowInvalid(false)
      .setHelpText("Required: Select a reason")
      .build();
    reasonCell.setDataValidation(rule);
  } else {
    // Not cancelled/invalid — remove dropdown only
    reasonCell.clearDataValidations();
  }
}

// ── ADD CANCELLED REASON DROPDOWNS TO EXISTING LEADS ───────────
// One-time bulk function to add dropdown to all existing cancelled/invalid leads
// DOES NOT touch colors — retains all existing colors

function addCancelledReasonDropdowns() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var count = 0;
  var reasons = ["not interested", "unqualified", "OSA", "fake lead", "dup lead", "# issue","offboarded"];

  for (var s = 0; s < CFG.leadsSheets.length; s++) {
    var sheet = ss.getSheetByName(CFG.leadsSheets[s]);
    if (!sheet) continue;

    var lastRow = sheet.getLastRow();
    if (lastRow < CFG.leads.startRow) continue;

    for (var row = CFG.leads.startRow; row <= lastRow; row++) {
      var status = String(sheet.getRange(row, 7).getValue()).trim();  // col G
      var reasonCell = sheet.getRange(row, 9);  // col I

      var isCancelledOrInvalid = status.toLowerCase().includes("cancelled") || status.toLowerCase().includes("invalid");

      if (isCancelledOrInvalid) {
        // Add REQUIRED dropdown (dropdown only, no color manipulation)
        var rule = SpreadsheetApp.newDataValidation()
          .requireValueInList(reasons, true)
          .setAllowInvalid(false)
          .setHelpText("Required: Select a reason")
          .build();
        reasonCell.setDataValidation(rule);
        count++;
      }
    }
  }

  SpreadsheetApp.getUi().alert(
    "✅ Done! Added required dropdown to " + count + " cancelled/invalid leads in col I.\n\n" +
    "✓ All existing colors retained\n" +
    "✓ Manual color changes preserved (not reverted)\n" +
    "✓ Dropdown added to col I (required for cancelled/invalid status)\n\n" +
    "Options: not interested, unqualified, OSA, fake lead, dup lead, # issue"
  );
}
