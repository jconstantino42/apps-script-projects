// ╔══════════════════════════════════════════════════════════════════════╗
// ║  AI QA DELIVERY ANALYSIS — Roster-Driven (v2)                       ║
// ║                                                                     ║
// ║  Scans a Drive folder for BK Correction Tracker files matching      ║
// ║  the current month's date filter, opens each one, cross-references  ║
// ║  against the Maintenance Portfolio AND the INHA Division Config     ║
// ║  roster, and builds the full delivery analysis.                     ║
// ║                                                                     ║
// ║  WHAT'S NEW IN v2:                                                  ║
// ║  • TEAM_MAP is gone — team mapping reads from the roster sheet.     ║
// ║  • asOfDate is auto-derived from DATE_FILTER, so April QA uses      ║
// ║    late-April roster state regardless of when the script is run.    ║
// ║  • New "Roster Snapshot" tab proves which roster state was used.    ║
// ║  • Manager pod (JUDY / KAREN / TARA) shown in summaries.            ║
// ║                                                                     ║
// ║  REQUIRES:                                                          ║
// ║  • RosterClient.gs in this Apps Script project (same one used by    ║
// ║    FridayOpsScan / KarenOpsScan). TimezoneClient.gs is NOT needed.  ║
// ║                                                                     ║
// ║  SETUP (per month):                                                 ║
// ║  1. Update DATE_FILTER below to the QA period (e.g. "April 2026")   ║
// ║  2. Paste fresh Asana CSV into "Maintenance Portfolio" tab          ║
// ║  3. Click 📊 AI QA Analysis → ▶ Run Full Analysis                  ║
// ╚══════════════════════════════════════════════════════════════════════╝

// ── CONFIG (update each month) ──────────────────────────────────────────
const DRIVE_FOLDER_ID = "1P8qaYbgNU_VA0dh4B8FoepGn3ihldXL4";
const DATE_FILTER     = "February 2026 – April 2026";   // ← change this each month (any dash type works)
const PORTFOLIO_TAB   = "Maintenance Portfolio";
const FILE_LIST_TAB   = "BK File Scan";

// Optional override for roster lookups. Blank = auto-derive midpoint of DATE_FILTER period.
// Use ISO format if overriding: "2026-04-15"
const ROSTER_AS_OF_DATE_OVERRIDE = "2026-04-22";


// ── MENU ────────────────────────────────────────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("📊 AI QA Analysis")
    .addItem("🔍 Scan BK Files Only", "scanFilesOnly")
    .addItem("▶ Run Full Analysis", "runFullAnalysis")
    .addSeparator()
    .addItem("🧪 Test Roster Lookup", "testRosterLookup")
    .addItem("ℹ️ About / Help", "showHelp")
    .addToUi();
}


// ── DASH-SAFE FILTER MATCH ──────────────────────────────────────────────
function matchesDateFilter_(name) {
  var normalized = name.replace(/[\u2013\u2014\-]/g, "-");
  var normalizedFilter = DATE_FILTER.replace(/[\u2013\u2014\-]/g, "-");
  return normalized.indexOf(normalizedFilter) !== -1;
}


// ═══════════════════════════════════════════════════════════════════════
// ██  ROSTER AS-OF DATE                                                ██
// ═══════════════════════════════════════════════════════════════════════

/**
 * Returns the date at which to query roster state.
 * Logic:
 *   1. If ROSTER_AS_OF_DATE_OVERRIDE is set, parse and return it.
 *   2. Else, parse DATE_FILTER (e.g. "April 2026", "Jan 2026 - Mar 2026")
 *      and return the midpoint of that period.
 *   3. Fallback: today.
 *
 * Why midpoint and not month-end:
 *   If a BK transferred teams on 4/27, their April work was mostly done
 *   on the OLD team. Midpoint (~4/15) picks the team they were on for
 *   the bulk of the QA period, which matches reality better than month-end.
 */
function getRosterAsOfDate_() {
  if (ROSTER_AS_OF_DATE_OVERRIDE && String(ROSTER_AS_OF_DATE_OVERRIDE).trim().length > 0) {
    var override = new Date(ROSTER_AS_OF_DATE_OVERRIDE);
    if (!isNaN(override.getTime())) return override;
  }
  var months = {
    jan:0,january:0, feb:1,february:1, mar:2,march:2, apr:3,april:3,
    may:4, jun:5,june:5, jul:6,july:6, aug:7,august:7,
    sep:8,september:8,sept:8, oct:9,october:9, nov:10,november:10, dec:11,december:11
  };
  var matches = [];
  var re = /([A-Za-z]+)\s+(\d{4})/g;
  var m;
  while ((m = re.exec(DATE_FILTER)) !== null) {
    var monthIdx = months[m[1].toLowerCase().replace(/\./g, "")];
    if (monthIdx !== undefined) {
      matches.push({ year: parseInt(m[2], 10), month: monthIdx });
    }
  }
  if (matches.length === 0) return new Date();
  matches.sort(function(a, b) {
    if (a.year !== b.year) return a.year - b.year;
    return a.month - b.month;
  });
  var first = matches[0];
  var last  = matches[matches.length - 1];
  var startMs = new Date(first.year, first.month, 1).getTime();
  var endMs   = new Date(last.year, last.month + 1, 0).getTime();   // last day of last month
  return new Date(Math.floor((startMs + endMs) / 2));
}


// ═══════════════════════════════════════════════════════════════════════
// ██  ROSTER LOOKUP (uses RosterClient.gs)                             ██
// ═══════════════════════════════════════════════════════════════════════

/**
 * Look up a BK by name and return their team + manager pod as of asOfDate.
 * Uses RosterClient's resolveName() (fuzzy match on display_name, legal_name,
 * slack_display_name, and aliases). Falls back to "Unknown" if no match.
 *
 * Returns: { team: string, managerPod: string, role: string, matched: boolean,
 *            rosterDisplay: string }
 */
function lookupTeamForBk_(bkName, asOfDate) {
  // resolveName is provided by RosterClient.gs
  var row = null;
  try {
    row = resolveName(bkName, asOfDate);
  } catch (e) {
    // RosterClient missing or sheet inaccessible — fail loud
    throw new Error("Roster lookup failed for '" + bkName + "': " + e.message +
      "\n\nMake sure RosterClient.gs is in this project and ROSTER_CONFIG_SHEET_ID is set.");
  }
  if (!row) {
    return { team: "Unknown", managerPod: "Unknown", role: "Unknown",
             matched: false, rosterDisplay: bkName };
  }
  return {
    team:          String(row.team || "Unknown").trim(),
    managerPod:    String(row.manager_pod || "Unknown").trim(),
    role:          String(row.role || "").trim(),
    matched:       true,
    rosterDisplay: String(row.display_name || row.legal_name || bkName).trim(),
    rosterEmail:   String(row.email || "").trim()
  };
}


/**
 * Quick visual sanity check — runs lookups for every distinct BK name found
 * across the scanned files and shows what team the roster places them on.
 */
function testRosterLookup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var asOfDate = getRosterAsOfDate_();
  ss.toast("Scanning Drive + testing roster lookups for " + Utilities.formatDate(asOfDate, Session.getScriptTimeZone(), "M/d/yyyy"),
    "🧪 Test", -1);

  var found = scanDriveFolder_();
  if (found.length === 0) {
    SpreadsheetApp.getUi().alert("No files match '" + DATE_FILTER + "' yet.");
    return;
  }
  var bkNames = {};
  for (var i = 0; i < found.length; i++) {
    try {
      var sh = SpreadsheetApp.openById(found[i].id).getSheets();
      for (var s = 0; s < sh.length; s++) {
        var name = sh[s].getName();
        if (name.startsWith("_") || /^(dashboard|index|template|sheet\d*)$/i.test(name)) continue;
        var raw = String(sh[s].getRange(1, 1).getValue() || "").trim();
        var bk = raw.replace(/\s*[\u2014\-]\s*BK Correction Tracker.*/i, "").trim();
        if (bk) bkNames[bk] = true;
      }
    } catch (e) {}
  }
  var rows = [["BK Name (from file)", "Roster Match?", "Roster Display", "Team", "Manager Pod", "Role"]];
  Object.keys(bkNames).sort().forEach(function(bk) {
    var lk = lookupTeamForBk_(bk, asOfDate);
    rows.push([bk, lk.matched ? "✓" : "✗ NO MATCH", lk.rosterDisplay, lk.team, lk.managerPod, lk.role]);
  });
  var sheet = getOrCreateTab_(ss, "Roster Lookup Test");
  sheet.clear();
  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sheet.getRange(1, 1, 1, rows[0].length)
    .setBackground("#0A2443").setFontColor("#FFFFFF").setFontWeight("bold");
  sheet.setFrozenRows(1);
  for (var c = 1; c <= rows[0].length; c++) sheet.autoResizeColumn(c);
  SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(sheet);
  ss.toast("Tested " + (rows.length - 1) + " BK names. See 'Roster Lookup Test' tab.",
    "✅ Done", 8);
}


// ═══════════════════════════════════════════════════════════════════════
// ██  SCAN FILES ONLY (no analysis)                                    ██
// ═══════════════════════════════════════════════════════════════════════

function scanFilesOnly() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.toast('Scanning for "' + DATE_FILTER + '" files...', "🔍 File Scan", -1);
  const found = scanDriveFolder_();
  writeFileScanTab_(ss, found);
  ss.toast("Found " + found.length + ' file(s) matching "' + DATE_FILTER + '"', "✅ Scan Complete", 5);
}


// ═══════════════════════════════════════════════════════════════════════
// ██  FULL ANALYSIS (scan + open each file + cross-reference)          ██
// ═══════════════════════════════════════════════════════════════════════

function runFullAnalysis() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const startTime = new Date();
  const asOfDate = getRosterAsOfDate_();
  const asOfDisplay = Utilities.formatDate(asOfDate, Session.getScriptTimeZone(), "M/d/yyyy");

  // ── Step 1: Validate Maintenance Portfolio tab ──
  const portfolioSheet = ss.getSheetByName(PORTFOLIO_TAB);
  if (!portfolioSheet) {
    ui.alert("⚠️ Missing Tab",
      'Create a tab named "' + PORTFOLIO_TAB + '" and paste your Asana CSV export into it.\n\n' +
      "Headers in row 1. Needs at minimum: Org ID, BK Assigned, Team, NAME.",
      ui.ButtonSet.OK);
    return;
  }

  // ── Step 1b: Sanity-check the roster is reachable ──
  try {
    resolveName("Judy Gingerich", asOfDate);  // just verify roster client works
  } catch (e) {
    ui.alert("⚠️ Roster Unavailable",
      "Could not read the INHA Division Config roster.\n\n" +
      "Error: " + e.message + "\n\n" +
      "Make sure RosterClient.gs is in this project and ROSTER_CONFIG_SHEET_ID points to:\n" +
      "1CeDu1BSXqUcGK2IMwvSp9IJ1XBk6KqH95h18kqsJMGM",
      ui.ButtonSet.OK);
    return;
  }

  // ── Step 2: Scan Drive folder for matching files ──
  ss.toast('Scanning Drive for "' + DATE_FILTER + '" files...', "⏳ Step 1/7", -1);
  const foundFiles = scanDriveFolder_();

  if (foundFiles.length === 0) {
    ui.alert("⚠️ No Files Found",
      'No spreadsheets matching "' + DATE_FILTER + '" were found in the Drive folder.\n\n' +
      "Folder: https://drive.google.com/drive/folders/" + DRIVE_FOLDER_ID,
      ui.ButtonSet.OK);
    return;
  }

  writeFileScanTab_(ss, foundFiles);

  // ── Step 3: Build portfolio lookup ──
  ss.toast("Reading portfolio data...", "⏳ Step 2/7", -1);
  const portfolioLookup = buildPortfolioLookup_(portfolioSheet);
  if (Object.keys(portfolioLookup).length === 0) return;

  // ── Step 4: Open each BK file and parse ──
  const allItems = [];
  const bkTotals = {};
  let filesProcessed = 0;
  let filesSkipped = 0;

  for (let f = 0; f < foundFiles.length; f++) {
    ss.toast("Reading file " + (f + 1) + " of " + foundFiles.length + ": " + foundFiles[f].title,
      "⏳ Step 3/7", -1);

    let bkSpreadsheet;
    try {
      bkSpreadsheet = SpreadsheetApp.openById(foundFiles[f].id);
    } catch(e) {
      Logger.log("Could not open: " + foundFiles[f].title + " — " + e.message);
      filesSkipped++;
      continue;
    }

    const sheets = bkSpreadsheet.getSheets();
    let fileHadData = false;
    for (const sheet of sheets) {
      const name = sheet.getName();
      if (name.startsWith("_") || /^(dashboard|index|template|sheet\d*)$/i.test(name)) continue;

      const parsed = parseBkTab_(sheet, foundFiles[f].title);
      if (parsed.items.length > 0) {
        allItems.push(...parsed.items);
        fileHadData = true;
        if (parsed.totals) {
          bkTotals[parsed.items[0].bkSheet] = parsed.totals;
        }
      }
    }
    if (fileHadData) filesProcessed++;
    else filesSkipped++;
  }

  if (allItems.length === 0) {
    ui.alert("⚠️ No Data",
      "Opened " + foundFiles.length + " files but could not find any BK Correction Tracker data.",
      ui.ButtonSet.OK);
    return;
  }

  // ── Step 5: Cross-reference ownership ──
  ss.toast("Cross-referencing ownership (" + allItems.length + " items)...", "⏳ Step 4/7", -1);
  classifyOwnership_(allItems, portfolioLookup, asOfDate);

  // ── Step 6: Build summaries ──
  ss.toast("Building summaries...", "⏳ Step 5/7", -1);
  const bkSummary = buildBkSummary_(allItems, bkTotals, asOfDate);
  const teamSummary = buildTeamSummary_(bkSummary);
  const notTheirsItems = allItems.filter(i => i.status === "Passback" && i.belongsToBk !== true);
  const selfPbItems = allItems.filter(i => (i.status === "Passback" || i.status === "Working") && i.belongsToBk === true);
  const unknownItems = allItems.filter(i => i.status === "Passback" && i.belongsToBk === null);

  // ── Step 7: Write all output tabs ──
  ss.toast("Writing output tabs...", "⏳ Step 6/7", -1);

  writeRosterSnapshotTab_(ss, asOfDate, bkSummary);
  writeTab_(ss, "BK Delivery Summary", bkSummaryToRows_(bkSummary, asOfDisplay), 3);
  writeTab_(ss, "Team Summary", teamSummaryToRows_(teamSummary, asOfDisplay), 3);
  writeTab_(ss, "Reassignment List", notTheirsToRows_(notTheirsItems), 1);
  writeTab_(ss, "Self-Owned Passbacks", selfPbToRows_(selfPbItems), 1);
  writeTab_(ss, "Unknowns - No Match", unknownsToRows_(unknownItems), 1);
  writeTab_(ss, "All Items Detail", allItemsToRows_(allItems), 1);

  // ── Step 8: Format ──
  formatBkSummary_(ss.getSheetByName("BK Delivery Summary"), bkSummary.length);
  formatTeamSummary_(ss.getSheetByName("Team Summary"), teamSummary.length);
  formatReassignment_(ss.getSheetByName("Reassignment List"), notTheirsItems.length);
  formatDetailTabs_(ss.getSheetByName("Self-Owned Passbacks"), selfPbItems.length, 7, "455A64");
  formatDetailTabs_(ss.getSheetByName("Unknowns - No Match"), unknownItems.length, 7, "6A1B9A");
  formatDetailTabs_(ss.getSheetByName("All Items Detail"), allItems.length, 11, "37474F");

  // ── Step 9: Run log ──
  ss.toast("Writing run log...", "⏳ Step 7/7", -1);
  writeRunLog_(ss, startTime, filesProcessed, foundFiles.length, filesSkipped,
    allItems.length, bkSummary.length, notTheirsItems.length, selfPbItems.length, unknownItems.length,
    asOfDisplay);

  // ── Step 10: Clean up default Sheet1 ──
  try {
    const s1 = ss.getSheetByName("Sheet1");
    if (s1 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  } catch(e) {}

  // ── Done ──
  const elapsed = ((new Date() - startTime) / 1000).toFixed(1);
  const unmatchedBks = bkSummary.filter(b => b.team === "Unknown").length;
  ss.toast(
    allItems.length + " items from " + filesProcessed + " files in " + elapsed + "s\n" +
    "Roster: " + asOfDisplay + " | " + bkSummary.length + " BKs (" + unmatchedBks + " unmatched)\n" +
    notTheirsItems.length + " reassign | " + selfPbItems.length + " self-PBs | " + unknownItems.length + " unk orgs" +
    (filesSkipped > 0 ? " | " + filesSkipped + " skipped" : ""),
    "✅ Analysis Complete", 12);
}


// ═══════════════════════════════════════════════════════════════════════
// ██  DRIVE FOLDER SCAN                                                ██
// ═══════════════════════════════════════════════════════════════════════

function scanDriveFolder_() {
  const rootFolder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
  const results = [];
  searchFolder_(rootFolder, results);
  results.sort(function(a, b) { return a.title.localeCompare(b.title); });
  return results;
}

function searchFolder_(folder, results, currentPath) {
  currentPath = currentPath || folder.getName();
  var files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
  while (files.hasNext()) {
    var file = files.next();
    var name = file.getName();
    if (matchesDateFilter_(name)) {
      results.push({
        id: file.getId(), title: name, url: file.getUrl(),
        path: currentPath, lastUpdated: file.getLastUpdated()
      });
    }
  }
  var subFolders = folder.getFolders();
  while (subFolders.hasNext()) {
    var sub = subFolders.next();
    searchFolder_(sub, results, currentPath + " / " + sub.getName());
  }
}

function writeFileScanTab_(ss, foundFiles) {
  var rows = [["Title", "URL", "Folder Path", "Last Updated", "File ID"]];
  for (var i = 0; i < foundFiles.length; i++) {
    rows.push([foundFiles[i].title, foundFiles[i].url, foundFiles[i].path,
      foundFiles[i].lastUpdated, foundFiles[i].id]);
  }
  var sheet = getOrCreateTab_(ss, FILE_LIST_TAB);
  sheet.clear();
  sheet.clearConditionalFormatRules();
  var existingFilter = sheet.getFilter();
  if (existingFilter) existingFilter.remove();
  var bandings = sheet.getBandings();
  for (var b = 0; b < bandings.length; b++) bandings[b].remove();

  if (rows.length > 1) {
    ensureSize_(sheet, rows.length, rows[0].length);
    sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, rows[0].length)
      .setBackground("#0A2443").setFontColor("#FFFFFF").setFontWeight("bold")
      .setFontFamily("Arial").setFontSize(10).setHorizontalAlignment("center");
    sheet.getRange(2, 1, rows.length - 1, rows[0].length).setFontFamily("Arial").setFontSize(10);
    for (var c = 1; c <= rows[0].length; c++) sheet.autoResizeColumn(c);
    sheet.getRange(1, 1, rows.length, rows[0].length).createFilter();
    if (rows.length > 2) {
      sheet.getRange(2, 1, rows.length - 1, rows[0].length).applyRowBanding()
        .setHeaderRowColor(null).setFirstRowColor("#FFFFFF").setSecondRowColor("#F2F2F2");
    }
  } else {
    sheet.getRange(1, 1).setValue('No files found matching: "' + DATE_FILTER + '"');
  }
}


// ═══════════════════════════════════════════════════════════════════════
// ██  PARSE BK TAB                                                     ██
// ═══════════════════════════════════════════════════════════════════════

function parseBkTab_(sheet, sourceFileName) {
  const EMPTY = { items: [], totals: null };
  const data = sheet.getDataRange().getValues();
  if (data.length < 5) return EMPTY;

  const bkRaw = String(data[0][0] || "").trim();
  let bkName = bkRaw.replace(/\s*[\u2014\-]\s*BK Correction Tracker.*/i, "").trim();
  if (!bkName) return EMPTY;

  let headerRow = -1;
  for (let r = 0; r < Math.min(10, data.length); r++) {
    if (String(data[r][0]).trim() === "Org Name") { headerRow = r; break; }
  }
  if (headerRow === -1) return EMPTY;

  const headers = data[headerRow].map(h => String(h).trim());
  const totalPtsCol   = headers.indexOf("Total Points");
  const ptsGrantedCol = headers.indexOf("Points Granted");
  const avgPassCol    = headers.indexOf("Avg Pass Rate");

  const items = [];
  let totals = null;

  for (let r = headerRow + 1; r < data.length; r++) {
    const orgName = String(data[r][0] || "").trim();
    if (!orgName) continue;

    if (/^(total|grand total)/i.test(orgName)) {
      totals = {
        totalPoints:   totalPtsCol !== -1 ? (Number(data[r][totalPtsCol]) || 0) : 0,
        pointsGranted: ptsGrantedCol !== -1 ? (Number(data[r][ptsGrantedCol]) || 0) : 0,
        avgPassRate:   avgPassCol !== -1 ? parsePassRate_(data[r][avgPassCol]) : 0
      };
      continue;
    }

    const status = String(data[r][1] || "").trim();
    if (!status || status === "undefined" || status === "null") continue;

    const orgIdRaw = data[r][2];
    const orgId = orgIdRaw ? parseInt(String(orgIdRaw).replace(/\.0$/, "")) : null;
    if (orgId !== null && isNaN(orgId)) continue;

    const totalSteps = Number(data[r][4]) || 0;
    const passbackSteps = Number(data[r][6]) || 0;

    items.push({
      bkSheet: bkName,
      sourceFile: sourceFileName || "",
      orgName: orgName,
      orgId: orgId,
      status: status,
      totalSteps: totalSteps,
      passbackSteps: passbackSteps,
      portfolioOwner: "",
      portfolioOwnerName: "",
      portfolioTeam: "",
      asanaProject: "",
      belongsToBk: null
    });
  }
  return { items: items, totals: totals };
}

function parsePassRate_(val) {
  if (val === null || val === undefined || val === "" || val === "-") return 0;
  var num = Number(String(val).replace(/%/g, "").trim());
  if (isNaN(num)) return 0;
  if (num > 1) num = num / 100;
  return num;
}


// ═══════════════════════════════════════════════════════════════════════
// ██  PORTFOLIO LOOKUP                                                 ██
// ═══════════════════════════════════════════════════════════════════════

function buildPortfolioLookup_(sheet) {
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) {
    SpreadsheetApp.getUi().alert("⚠️ Portfolio Tab Empty",
      "The " + PORTFOLIO_TAB + " tab has no data. Paste your Asana CSV export with headers in row 1.",
      SpreadsheetApp.getUi().ButtonSet.OK);
    return {};
  }
  const headers = data[0].map(h => String(h).trim());
  const orgIdCol = headers.indexOf("Org ID");
  const bkCol    = headers.indexOf("BK Assigned");
  const teamCol  = headers.indexOf("Team");
  const nameCol  = headers.indexOf("NAME");

  if (orgIdCol === -1 || bkCol === -1) {
    SpreadsheetApp.getUi().alert("⚠️ Missing Columns",
      'The ' + PORTFOLIO_TAB + ' tab needs "Org ID" and "BK Assigned" columns.\n\n' +
      'Found headers: ' + headers.slice(0, 10).join(", ") + "...",
      SpreadsheetApp.getUi().ButtonSet.OK);
    return {};
  }

  const lookup = {};
  for (let r = 1; r < data.length; r++) {
    const orgId = parseInt(data[r][orgIdCol]);
    if (isNaN(orgId)) continue;
    lookup[orgId] = {
      bkEmail: String(data[r][bkCol] || "").trim(),
      team: teamCol !== -1 ? String(data[r][teamCol] || "").trim() : "",
      projectName: nameCol !== -1 ? String(data[r][nameCol] || "").trim() : ""
    };
  }
  return lookup;
}


// ═══════════════════════════════════════════════════════════════════════
// ██  OWNERSHIP CLASSIFICATION                                         ██
// ═══════════════════════════════════════════════════════════════════════

function classifyOwnership_(items, portfolioLookup, asOfDate) {
  // Cache the BK-on-sheet → roster row mapping so we resolve each name once.
  var bkRosterCache = {};

  for (const item of items) {
    if (item.orgId && portfolioLookup[item.orgId]) {
      const port = portfolioLookup[item.orgId];
      item.portfolioOwner = port.bkEmail;
      item.portfolioOwnerName = cleanEmail_(port.bkEmail);
      item.portfolioTeam = port.team;
      item.asanaProject = port.projectName;

      // Use roster to determine if this BK matches the portfolio owner email
      if (!(item.bkSheet in bkRosterCache)) {
        bkRosterCache[item.bkSheet] = lookupTeamForBk_(item.bkSheet, asOfDate);
      }
      var lk = bkRosterCache[item.bkSheet];
      if (lk.matched && lk.rosterEmail) {
        // Email comparison is the most reliable match
        item.belongsToBk = (lk.rosterEmail.toLowerCase() === port.bkEmail.toLowerCase());
      } else {
        // Fall back to fuzzy email match against the BK sheet name
        item.belongsToBk = bkNameMatchesEmailFuzzy_(item.bkSheet, port.bkEmail);
      }
    } else if (item.status === "Passback") {
      item.belongsToBk = null;
    } else {
      item.belongsToBk = true;
    }
  }
}

function bkNameMatchesEmailFuzzy_(bkName, email) {
  if (!email) return null;
  const nameParts = bkName.toLowerCase().trim().split(/\s+/);
  const emailLocal = email.replace(/@.*/, "").replace(/\./g, " ").toLowerCase();
  const emailParts = emailLocal.split(/\s+/);
  let matches = 0;
  for (const np of nameParts) {
    if (np.length < 2) continue;
    for (const ep of emailParts) {
      if (ep.length < 2) continue;
      if (np === ep || (np.length > 3 && ep.startsWith(np)) || (ep.length > 3 && np.startsWith(ep))) {
        matches++;
        break;
      }
    }
  }
  return matches >= 1;
}

function cleanEmail_(email) {
  if (!email) return "";
  return email.replace(/@.*/, "").replace(/\./g, " ").replace(/\b\w/g, c => c.toUpperCase());
}


// ═══════════════════════════════════════════════════════════════════════
// ██  BK + TEAM SUMMARIES                                              ██
// ═══════════════════════════════════════════════════════════════════════

function buildBkSummary_(allItems, bkTotals, asOfDate) {
  const byBk = {};
  for (const item of allItems) {
    if (!byBk[item.bkSheet]) byBk[item.bkSheet] = [];
    byBk[item.bkSheet].push(item);
  }

  const summary = [];
  for (const [bkName, items] of Object.entries(byBk)) {
    const totalOnSheet = items.length;
    const notTheirs = items.filter(i => i.status === "Passback" && i.belongsToBk !== true);
    const notTheirsCount = notTheirs.length;
    const theirs = items.filter(i => !(i.status === "Passback" && i.belongsToBk !== true));
    const trueTotal = theirs.length;
    const complete = theirs.filter(i => i.status === "Complete").length;
    const rfr = theirs.filter(i => i.status === "Ready for Review").length;
    const selfPb = theirs.filter(i => i.status === "Passback").length;
    const working = theirs.filter(i => i.status === "Working").length;
    const delivered = complete + rfr;
    const pct = trueTotal > 0 ? delivered / trueTotal : 0;

    // ROSTER LOOKUP — replaces the old hardcoded TEAM_MAP
    const lk = lookupTeamForBk_(bkName, asOfDate);

    const t = bkTotals[bkName] || {};
    const totalPoints   = t.totalPoints || 0;
    const pointsGranted = t.pointsGranted || 0;
    const avgPassRate   = t.avgPassRate || 0;

    summary.push({
      bkName, team: lk.team, managerPod: lk.managerPod, role: lk.role,
      rosterMatched: lk.matched,
      totalOnSheet, notTheirsCount, trueTotal,
      complete, rfr, selfPb, working, delivered, pct,
      totalPoints, pointsGranted, avgPassRate
    });
  }
  summary.sort((a, b) => b.pct - a.pct);
  return summary;
}

function buildTeamSummary_(bkSummary) {
  const byTeam = {};
  for (const bk of bkSummary) {
    const key = bk.team + " :: " + bk.managerPod;
    if (!byTeam[key]) {
      byTeam[key] = {
        team: bk.team, managerPod: bk.managerPod,
        totalOnSheet: 0, notTheirsCount: 0, trueTotal: 0,
        complete: 0, rfr: 0, selfPb: 0, working: 0, delivered: 0,
        totalPoints: 0, pointsGranted: 0, bkCount: 0, passRateSum: 0
      };
    }
    const t = byTeam[key];
    t.totalOnSheet += bk.totalOnSheet;
    t.notTheirsCount += bk.notTheirsCount;
    t.trueTotal += bk.trueTotal;
    t.complete += bk.complete;
    t.rfr += bk.rfr;
    t.selfPb += bk.selfPb;
    t.working += bk.working;
    t.delivered += bk.delivered;
    t.totalPoints += bk.totalPoints;
    t.pointsGranted += bk.pointsGranted;
    if (bk.avgPassRate > 0) {
      t.passRateSum += bk.avgPassRate;
      t.bkCount++;
    }
  }
  const summary = Object.values(byTeam);
  for (const t of summary) {
    t.pct = t.trueTotal > 0 ? t.delivered / t.trueTotal : 0;
    t.avgPassRate = t.totalPoints > 0 ? t.pointsGranted / t.totalPoints :
                    (t.bkCount > 0 ? t.passRateSum / t.bkCount : 0);
  }
  summary.sort((a, b) => b.pct - a.pct);
  return summary;
}


// ═══════════════════════════════════════════════════════════════════════
// ██  ROSTER SNAPSHOT TAB                                              ██
// ═══════════════════════════════════════════════════════════════════════

function writeRosterSnapshotTab_(ss, asOfDate, bkSummary) {
  const sheet = getOrCreateTab_(ss, "Roster Snapshot");
  sheet.clear();
  sheet.clearConditionalFormatRules();
  const existingFilter = sheet.getFilter();
  if (existingFilter) existingFilter.remove();
  const bandings = sheet.getBandings();
  for (const b of bandings) b.remove();

  const asOfDisplay = Utilities.formatDate(asOfDate, Session.getScriptTimeZone(), "EEEE, MMMM d, yyyy");

  // Title block
  sheet.getRange(1, 1, 1, 6).merge()
    .setValue("Roster Snapshot — " + asOfDisplay)
    .setBackground("#0A2443").setFontColor("#FFFFFF").setFontWeight("bold")
    .setFontFamily("Arial").setFontSize(14).setHorizontalAlignment("center");
  sheet.setRowHeight(1, 36);
  sheet.getRange(2, 1, 1, 6).merge()
    .setValue('QA period filter: "' + DATE_FILTER + '"  •  Roster sourced from INHA Division Config')
    .setBackground("#0A2443").setFontColor("#90CAF9").setFontSize(9)
    .setHorizontalAlignment("center");

  // Section: BKs found in QA scan, grouped by team
  const headers = ["BK on QA Sheet", "Roster Match?", "Team", "Manager Pod", "Role", "Notes"];
  sheet.getRange(4, 1, 1, headers.length).setValues([headers])
    .setBackground("#1565C0").setFontColor("#FFFFFF").setFontWeight("bold")
    .setFontFamily("Arial").setFontSize(10).setHorizontalAlignment("center");

  // Sort BKs by manager pod, then team, then name
  const sorted = bkSummary.slice().sort(function(a, b) {
    if (a.managerPod !== b.managerPod) return a.managerPod.localeCompare(b.managerPod);
    if (a.team !== b.team) return a.team.localeCompare(b.team);
    return a.bkName.localeCompare(b.bkName);
  });

  const rows = sorted.map(function(b) {
    return [
      b.bkName,
      b.rosterMatched ? "✓" : "✗ NO MATCH",
      b.team,
      b.managerPod,
      b.role,
      b.rosterMatched ? "" : "Add to roster or check name spelling"
    ];
  });

  if (rows.length > 0) {
    sheet.getRange(5, 1, rows.length, headers.length).setValues(rows)
      .setFontFamily("Arial").setFontSize(10);
    // Highlight unmatched rows
    const unmatchedColor = "#FFEBEE";
    for (var i = 0; i < rows.length; i++) {
      if (rows[i][1] !== "✓") {
        sheet.getRange(5 + i, 1, 1, headers.length).setBackground(unmatchedColor);
      }
    }
    if (rows.length > 1) {
      sheet.getRange(5, 1, rows.length, headers.length).applyRowBanding()
        .setHeaderRowColor("#FFFFFF").setFirstRowColor("#FFFFFF").setSecondRowColor("#F5F5F5");
    }
  }

  sheet.setFrozenRows(4);
  for (var c = 1; c <= headers.length; c++) sheet.autoResizeColumn(c);

  // Counts at the bottom
  const summaryStartRow = 5 + rows.length + 2;
  const teamCounts = {};
  sorted.forEach(function(b) {
    var key = b.managerPod + " :: " + b.team;
    teamCounts[key] = (teamCounts[key] || 0) + 1;
  });
  sheet.getRange(summaryStartRow, 1, 1, 3).merge()
    .setValue("Team Counts")
    .setBackground("#0055FF").setFontColor("#FFFFFF").setFontWeight("bold").setFontSize(11);
  var rowOff = summaryStartRow + 1;
  Object.keys(teamCounts).sort().forEach(function(key) {
    var parts = key.split(" :: ");
    sheet.getRange(rowOff, 1).setValue(parts[1] || "");
    sheet.getRange(rowOff, 2).setValue(parts[0] || "");
    sheet.getRange(rowOff, 3).setValue(teamCounts[key]);
    rowOff++;
  });
}


// ═══════════════════════════════════════════════════════════════════════
// ██  ROW BUILDERS                                                     ██
// ═══════════════════════════════════════════════════════════════════════

function bkSummaryToRows_(summary, asOfDisplay) {
  const title = ["BK Delivery Summary — Adjusted Totals"];
  const sub = ["Roster as of: " + asOfDisplay + "  •  Last refreshed: " +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "M/d/yyyy, h:mm:ss a")];
  const h = ["Bookkeeper","Team","Manager Pod","Total on Sheet","Not Theirs (Removed)",
    "Their True Total","Working","Passback (Self-Owned)","Ready for Review",
    "Complete","% Delivered","Total Points","Points Granted","Avg Pass Rate","Notes"];
  const rows = [title, sub, h];
  for (const s of summary) {
    rows.push([s.bkName, s.team, s.managerPod, s.totalOnSheet, s.notTheirsCount, s.trueTotal,
      s.working, s.selfPb, s.rfr, s.complete, s.pct,
      s.totalPoints, s.pointsGranted, s.avgPassRate,
      s.rosterMatched ? "" : "⚠ no roster match"]);
  }
  return rows;
}

function teamSummaryToRows_(summary, asOfDisplay) {
  const title = ["Team Delivery Summary — Adjusted Totals"];
  const sub = ["Roster as of: " + asOfDisplay + "  •  Last refreshed: " +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "M/d/yyyy, h:mm:ss a")];
  const h = ["Team","Manager Pod","Total on Sheet","Not Theirs (Removed)","Their True Total",
    "Working","Passback (Self-Owned)","Ready for Review","Complete","% Delivered",
    "Total Points","Points Granted","Avg Pass Rate","Notes"];
  const rows = [title, sub, h];
  for (const t of summary) {
    rows.push([t.team, t.managerPod, t.totalOnSheet, t.notTheirsCount, t.trueTotal,
      t.working, t.selfPb, t.rfr, t.complete, t.pct,
      t.totalPoints, t.pointsGranted, t.avgPassRate, ""]);
  }
  return rows;
}

function notTheirsToRows_(items) {
  items.sort((a, b) => (a.portfolioTeam + a.portfolioOwnerName).localeCompare(b.portfolioTeam + b.portfolioOwnerName));
  const h = ["Portfolio Owner","Portfolio Team","Org Name","Org ID",
    "Total Steps","Passback Steps","Found On BK Sheet","Asana Project"];
  const rows = [h];
  for (const i of items) {
    rows.push([i.portfolioOwnerName, i.portfolioTeam, i.orgName, i.orgId || "",
      i.totalSteps, i.passbackSteps, i.bkSheet, i.asanaProject]);
  }
  return rows;
}

function selfPbToRows_(items) {
  items.sort((a, b) => a.bkSheet.localeCompare(b.bkSheet));
  const h = ["BK Sheet","Org Name","Org ID","Total Steps","Passback Steps",
    "Portfolio Team","Asana Project"];
  const rows = [h];
  for (const i of items) {
    rows.push([i.bkSheet, i.orgName, i.orgId || "", i.totalSteps, i.passbackSteps,
      i.portfolioTeam, i.asanaProject]);
  }
  return rows;
}

function unknownsToRows_(items) {
  const h = ["BK Sheet","Org Name","Org ID","Total Steps","Passback Steps",
    "Portfolio Team","Asana Project"];
  const rows = [h];
  for (const i of items) {
    rows.push([i.bkSheet, i.orgName, i.orgId || "", i.totalSteps, i.passbackSteps,
      i.portfolioTeam, i.asanaProject]);
  }
  return rows;
}

function allItemsToRows_(items) {
  const h = ["BK Sheet","Org Name","Org ID","Status","Total Steps","Passback Steps",
    "Portfolio Owner","Portfolio Team","Belongs to BK","Asana Project","Source File"];
  const rows = [h];
  for (const i of items) {
    const belongs = i.belongsToBk === true ? "Yes" : (i.belongsToBk === false ? "NO" : "Unknown");
    rows.push([i.bkSheet, i.orgName, i.orgId || "", i.status, i.totalSteps, i.passbackSteps,
      i.portfolioOwnerName, i.portfolioTeam, belongs, i.asanaProject, i.sourceFile]);
  }
  return rows;
}


// ═══════════════════════════════════════════════════════════════════════
// ██  WRITE TAB + SHARED HELPERS                                       ██
// ═══════════════════════════════════════════════════════════════════════

function getOrCreateTab_(ss, tabName) {
  var sheet = ss.getSheetByName(tabName);
  if (!sheet) sheet = ss.insertSheet(tabName);
  return sheet;
}

function ensureSize_(sheet, rows, cols) {
  if (sheet.getMaxRows() < rows) sheet.insertRowsAfter(sheet.getMaxRows(), rows - sheet.getMaxRows());
  if (sheet.getMaxColumns() < cols) sheet.insertColumnsAfter(sheet.getMaxColumns(), cols - sheet.getMaxColumns());
}

function writeTab_(spreadsheet, tabName, rows, headerRow) {
  headerRow = headerRow || 1;
  let sheet = spreadsheet.getSheetByName(tabName);
  if (sheet) {
    sheet.clear();
    sheet.clearConditionalFormatRules();
    const existingFilter = sheet.getFilter();
    if (existingFilter) existingFilter.remove();
    const bandings = sheet.getBandings();
    for (const b of bandings) b.remove();
  } else {
    sheet = spreadsheet.insertSheet(tabName);
  }

  if (rows.length > 0) {
    const maxCols = rows.reduce((max, r) => Math.max(max, r.length), 0);
    for (let r = 0; r < rows.length; r++) {
      while (rows[r].length < maxCols) rows[r].push("");
    }
    ensureSize_(sheet, rows.length, maxCols);
    sheet.getRange(1, 1, rows.length, maxCols).setValues(rows);
    sheet.setFrozenRows(headerRow);
    for (let c = 1; c <= maxCols; c++) sheet.autoResizeColumn(c);
    if (rows.length > headerRow) {
      sheet.getRange(headerRow, 1, rows.length - headerRow + 1, maxCols).createFilter();
    }
  }
  return sheet;
}


// ═══════════════════════════════════════════════════════════════════════
// ██  FORMATTING                                                       ██
// ═══════════════════════════════════════════════════════════════════════

function formatBkSummary_(sheet, dataRows) {
  if (!sheet || dataRows === 0) return;
  const lastCol = 15;  // added Manager Pod (col 3)
  const dataStart = 4;

  sheet.getRange(1, 1, 1, lastCol).merge()
    .setBackground("#0A2443").setFontColor("#FFFFFF").setFontWeight("bold")
    .setFontFamily("Arial").setFontSize(14).setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
  sheet.setRowHeight(1, 40);

  sheet.getRange(2, 1, 1, lastCol).merge()
    .setBackground("#0A2443").setFontColor("#90CAF9").setFontWeight("normal")
    .setFontFamily("Arial").setFontSize(9).setHorizontalAlignment("center");

  sheet.getRange(3, 1, 1, lastCol)
    .setBackground("#1565C0").setFontColor("#FFFFFF").setFontWeight("bold")
    .setFontFamily("Arial").setFontSize(10).setHorizontalAlignment("center").setWrap(true);

  sheet.getRange(dataStart, 1, dataRows, lastCol).setFontFamily("Arial").setFontSize(10);
  sheet.getRange(dataStart, 4, dataRows, 7).setHorizontalAlignment("center");
  sheet.getRange(dataStart, 12, dataRows, 2).setHorizontalAlignment("center");

  // % Delivered (col 11) and Avg Pass Rate (col 14)
  sheet.getRange(dataStart, 11, dataRows, 1).setNumberFormat("0.00%").setFontWeight("bold");
  sheet.getRange(dataStart, 14, dataRows, 1).setNumberFormat("0.00%").setFontWeight("bold");

  // Orange highlight on Passback column (col 8)
  sheet.getRange(dataStart, 8, dataRows, 1).setBackground("#FF9800").setFontWeight("bold");

  const rules = [];
  const pctRange = sheet.getRange(dataStart, 11, dataRows, 1);
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThanOrEqualTo(0.95).setRanges([pctRange])
    .setBackground("#C6EFCE").setFontColor("#006100").build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberBetween(0.80, 0.9499).setRanges([pctRange])
    .setBackground("#FFEB9C").setFontColor("#9C5700").build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(0.80).setRanges([pctRange])
    .setBackground("#FFC7CE").setFontColor("#9C0006").build());

  const passRange = sheet.getRange(dataStart, 14, dataRows, 1);
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThanOrEqualTo(0.95).setRanges([passRange])
    .setBackground("#C6EFCE").setFontColor("#006100").build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberBetween(0.80, 0.9499).setRanges([passRange])
    .setBackground("#FFEB9C").setFontColor("#9C5700").build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(0.80).setRanges([passRange])
    .setBackground("#FFC7CE").setFontColor("#9C0006").build());

  sheet.setConditionalFormatRules(rules);

  if (dataRows > 1) {
    sheet.getRange(dataStart, 1, dataRows, lastCol).applyRowBanding()
      .setHeaderRowColor(null).setFirstRowColor("#FFFFFF").setSecondRowColor("#E3F2FD");
  }
}

function formatTeamSummary_(sheet, dataRows) {
  if (!sheet || dataRows === 0) return;
  const lastCol = 14;
  const dataStart = 4;

  sheet.getRange(1, 1, 1, lastCol).merge()
    .setBackground("#0055FF").setFontColor("#FFFFFF").setFontWeight("bold")
    .setFontFamily("Arial").setFontSize(14).setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
  sheet.setRowHeight(1, 40);

  sheet.getRange(2, 1, 1, lastCol).merge()
    .setBackground("#0055FF").setFontColor("#90CAF9").setFontWeight("normal")
    .setFontFamily("Arial").setFontSize(9).setHorizontalAlignment("center");

  sheet.getRange(3, 1, 1, lastCol)
    .setBackground("#1565C0").setFontColor("#FFFFFF").setFontWeight("bold")
    .setFontFamily("Arial").setFontSize(10).setHorizontalAlignment("center").setWrap(true);

  sheet.getRange(dataStart, 1, dataRows, lastCol).setFontFamily("Arial").setFontSize(10);
  sheet.getRange(dataStart, 3, dataRows, 7).setHorizontalAlignment("center");
  sheet.getRange(dataStart, 11, dataRows, 2).setHorizontalAlignment("center");

  // % Delivered (col 10), Avg Pass Rate (col 13)
  sheet.getRange(dataStart, 10, dataRows, 1).setNumberFormat("0.00%").setFontWeight("bold");
  sheet.getRange(dataStart, 13, dataRows, 1).setNumberFormat("0.00%").setFontWeight("bold");

  // Orange highlight on Passback column (col 7)
  sheet.getRange(dataStart, 7, dataRows, 1).setBackground("#FF9800").setFontWeight("bold");

  const rules = [];
  const pctRange = sheet.getRange(dataStart, 10, dataRows, 1);
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThanOrEqualTo(0.95).setRanges([pctRange])
    .setBackground("#C6EFCE").setFontColor("#006100").build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberBetween(0.80, 0.9499).setRanges([pctRange])
    .setBackground("#FFEB9C").setFontColor("#9C5700").build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(0.80).setRanges([pctRange])
    .setBackground("#FFC7CE").setFontColor("#9C0006").build());

  const passRange = sheet.getRange(dataStart, 13, dataRows, 1);
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberGreaterThanOrEqualTo(0.95).setRanges([passRange])
    .setBackground("#C6EFCE").setFontColor("#006100").build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberBetween(0.80, 0.9499).setRanges([passRange])
    .setBackground("#FFEB9C").setFontColor("#9C5700").build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberLessThan(0.80).setRanges([passRange])
    .setBackground("#FFC7CE").setFontColor("#9C0006").build());

  sheet.setConditionalFormatRules(rules);

  if (dataRows > 1) {
    sheet.getRange(dataStart, 1, dataRows, lastCol).applyRowBanding()
      .setHeaderRowColor(null).setFirstRowColor("#FFFFFF").setSecondRowColor("#E3F2FD");
  }
}

function formatReassignment_(sheet, dataRows) {
  if (!sheet || dataRows === 0) return;
  const lastCol = 8;
  sheet.getRange(1, 1, 1, lastCol)
    .setBackground("#880E4F").setFontColor("#FFFFFF").setFontWeight("bold")
    .setFontFamily("Arial").setFontSize(10).setHorizontalAlignment("center").setWrap(true);
  sheet.getRange(2, 1, dataRows, lastCol).setFontFamily("Arial").setFontSize(10);
  if (dataRows > 1) {
    sheet.getRange(2, 1, dataRows, lastCol).applyRowBanding()
      .setHeaderRowColor(null).setFirstRowColor("#FFFFFF").setSecondRowColor("#FCE4EC");
  }
}

function formatDetailTabs_(sheet, dataRows, lastCol, headerColor) {
  if (!sheet || dataRows === 0) return;
  sheet.getRange(1, 1, 1, lastCol)
    .setBackground("#" + headerColor).setFontColor("#FFFFFF").setFontWeight("bold")
    .setFontFamily("Arial").setFontSize(10).setHorizontalAlignment("center").setWrap(true);
  sheet.getRange(2, 1, dataRows, lastCol).setFontFamily("Arial").setFontSize(10);
  if (dataRows > 1) {
    sheet.getRange(2, 1, dataRows, lastCol).applyRowBanding()
      .setHeaderRowColor(null).setFirstRowColor("#FFFFFF").setSecondRowColor("#F5F5F5");
  }
}


// ═══════════════════════════════════════════════════════════════════════
// ██  RUN LOG                                                          ██
// ═══════════════════════════════════════════════════════════════════════

function writeRunLog_(ss, startTime, filesProcessed, filesFound, filesSkipped,
                      items, bks, reassign, selfPb, unknowns, asOfDisplay) {
  let sheet = ss.getSheetByName("Run Log");
  if (!sheet) {
    sheet = ss.insertSheet("Run Log");
    sheet.getRange(1, 1, 1, 11).setValues([["Timestamp","Date Filter","Roster As-Of","Files Found",
      "Files Processed","Files Skipped","Total Items","Total BKs",
      "Reassignment Items","Self-Owned PBs","Unknowns"]]);
    sheet.getRange(1, 1, 1, 11)
      .setBackground("#263238").setFontColor("#FFFFFF").setFontWeight("bold")
      .setFontFamily("Arial").setFontSize(10);
    sheet.setFrozenRows(1);
  }
  sheet.appendRow([new Date(), DATE_FILTER, asOfDisplay, filesFound, filesProcessed, filesSkipped,
    items, bks, reassign, selfPb, unknowns]);

  const totalSheets = ss.getSheets().length;
  ss.moveActiveSheet(totalSheets);
}


// ═══════════════════════════════════════════════════════════════════════
// ██  HELP                                                             ██
// ═══════════════════════════════════════════════════════════════════════

function showHelp() {
  const asOfDate = getRosterAsOfDate_();
  const asOfDisplay = Utilities.formatDate(asOfDate, Session.getScriptTimeZone(), "EEE M/d/yyyy");
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial;padding:8px">' +
    '<h2 style="color:#0A2443">AI QA Delivery Analysis (v2 — Roster-Driven)</h2>' +
    '<p style="background:#FFF3CD;padding:8px;border-radius:4px">' +
    '<b>Current QA period:</b> <code>' + DATE_FILTER + '</code><br>' +
    '<b>Roster as-of date:</b> <code>' + asOfDisplay + '</code> ' +
    '<small>(midpoint of QA period; override with ROSTER_AS_OF_DATE_OVERRIDE)</small></p>' +
    '<p><b>How it works:</b></p>' +
    '<ol>' +
    '<li>Scans Drive folder for BK Correction Tracker files matching the period</li>' +
    '<li>Opens each file and reads tracker data + totals row</li>' +
    '<li>Cross-references each org against the Maintenance Portfolio for ownership</li>' +
    '<li><b>Looks up each BK against the INHA Division Config roster</b> using the as-of date</li>' +
    '<li>Passbacks that don\'t belong to the BK are removed from their denominator</li>' +
    '<li>% Delivered = (Complete + Ready for Review) / True Total</li>' +
    '</ol>' +
    '<p><b>Monthly setup:</b></p>' +
    '<ol>' +
    '<li>Update <code>DATE_FILTER</code> to the new month range</li>' +
    '<li>Paste fresh Asana CSV into "' + PORTFOLIO_TAB + '" tab</li>' +
    '<li>Click <b>▶ Run Full Analysis</b></li>' +
    '</ol>' +
    '<p><b>Pre-flight check:</b> Use <b>🧪 Test Roster Lookup</b> to see how every BK name from the scanned files maps to a roster entry — useful before running full analysis to catch typos.</p>' +
    '<p><b>Output tabs:</b></p>' +
    '<ul>' +
    '<li><b>BK File Scan</b> — files found in Drive</li>' +
    '<li><b>Roster Snapshot</b> — which roster state was used (proof for leadership)</li>' +
    '<li><b>BK Delivery Summary</b> — adjusted % per BK + manager pod + points + pass rate</li>' +
    '<li><b>Team Summary</b> — roll-up by team with manager pod</li>' +
    '<li><b>Reassignment List</b> — passbacks belonging to someone else</li>' +
    '<li><b>Self-Owned Passbacks</b> — legitimate unfinished work</li>' +
    '<li><b>Unknowns</b> — orgs with no portfolio match</li>' +
    '<li><b>All Items Detail</b> — every row for auditing</li>' +
    '<li><b>Run Log</b> — history of each run</li>' +
    '</ul>' +
    '<p style="color:#666;font-size:11px">' +
    'Roster source: <a href="https://docs.google.com/spreadsheets/d/1CeDu1BSXqUcGK2IMwvSp9IJ1XBk6KqH95h18kqsJMGM" target="_blank">INHA Division Config ↗</a></p>' +
    '<p style="color:#666;font-size:11px">' +
    'Drive folder: <a href="https://drive.google.com/drive/folders/' + DRIVE_FOLDER_ID + '" target="_blank">QA outputs ↗</a></p>' +
    '</div>'
  ).setWidth(520).setHeight(680);
  SpreadsheetApp.getUi().showSidebar(html);
}