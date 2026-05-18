// ============================================================
// Baselines.gs — TL Touchpoint Baselines (v1.4)
// ============================================================
// CHANGELOG:
//   v1.4 (May 7, 2026 PM) — BA Performance Rollup polish + monthly detach trend
//     - Renamed "Acts" column header → "Activities" (Judy: stop abbreviating)
//     - NEW Section 2 below the rolling 18-row table: per-BA monthly detach trend
//       for the last 6 months. 17 columns: Manager | BA | Pros | (Mon # / Mon %) × 6 |
//       6-mo # | 6-mo %. Spiff-bonus visibility (BAs get a bonus when monthly detach
//       % stays below an ops-defined threshold). Denominator for now is current Pros
//       count; switches to month-start book size once snapshot history accumulates.
//     - No change to Section 1 logic.
//   v1.3 (May 7, 2026) — Chats + Chat Orgs columns added to BA Performance Rollup
//     - Two new columns between Demos and Detach: Chats (count of intercom replies)
//       and Chat Orgs (unique orgs touched). No Steve baseline for chat — raw counts.
//     - Attribution: by activity owner (matches the v1.2 fix for other activity types).
//     - Coupled change in Main script.gs loadIntercomData(): now also stores raw events
//       keyed by teammate (eventsByTeammate) so 30/60/90 day windows can be computed.
//     - Function signature changed: now accepts intercomData as 5th parameter.
//
//   v1.2 (May 7, 2026) — bug fix in BA Performance Rollup
//     - Activity attribution now by activity OWNER (matches Touchpoint Baselines)
//       instead of by org's current TL. Result: numbers in the two tabs now agree.
//     - Iterates commsData.byOrg directly (catches activity on orgs not in Data tab).
//     - Was undercounting team activity by ~14% in v1.1. No detach/baseline change.
//
//   v1.1 (May 6, 2026) — Status column fix + new BA Performance Rollup tab
//     - Touchpoint Baselines Status column now reflects Total %-of-target
//       (was previously "worst metric across the four" which made every BA red
//       since Zoom is consistently <70% across the team — not actually accurate).
//     - Added writeBAPerformanceRollupTab — single-page rollup of acts/demos/
//       detach/baseline % across 30/60/90 day windows. 6 BAs × 3 = 18 rows.
//
//   v1.0 (May 6, 2026) — initial release
// ============================================================
// Implements Steve Hyre's baseline formula for BA outreach targets:
//   Email = 0.5 per pro per month
//   Zoom  = 0.33 × projects per month  (v1: uses pro count as project proxy)
//   Text  = 0.25 per pro per month
//   Call  = 0.5 per pro per month
//
// Plus Steve's load-adjustment rule:
//   When a BA's pro count >= 2× team average, all targets are halved.
//
// PRODUCES: Per-BA baseline targets, actual rollups for 30/60/90 day windows,
//           and a status classification (meeting / below / well_below / over).
//
// CALLED BY: Main script.gs writeTLScorecard (and optionally distributed sheets)
//
// DEPENDS ON: commsData.byOrg from main script (uses .activities array)
//             records[] from main script (uses .tlEmail, .orgId)
// ============================================================

// ----- CONFIG -----
// All thresholds in one place. When Steve changes the formula, only this
// block needs editing.
var BASELINES_CONFIG = {
  // Steve's per-pro-per-month rates
  EMAIL_PER_PRO_PER_MONTH:    0.5,
  ZOOM_PER_PROJECT_PER_MONTH: 0.33,  // Note: v1 uses pro count as proxy
  TEXT_PER_PRO_PER_MONTH:     0.25,
  CALL_PER_PRO_PER_MONTH:     0.5,

  // Load adjustment — Steve: "double the Pros = cut requirements in half"
  DOUBLE_LOAD_THRESHOLD: 2.0,  // pro count >= 2× team avg triggers halving
  DOUBLE_LOAD_DAMPENER:  0.5,  // multiply targets by this when over threshold

  // Status classification thresholds (% of target)
  STATUS_OVER:       1.30,  // >= 130% = significantly over (good)
  STATUS_MEETING:    1.00,  // 100-129% = meeting target
  STATUS_BELOW:      0.70,  // 70-99%   = below target
  // < 70% = well_below

  // Rollup windows (days)
  WINDOW_30: 30,
  WINDOW_60: 60,
  WINDOW_90: 90,

  // v5.6.0 — Spiff bonus threshold for monthly detach %.
  // When set to a number (e.g., 3.0 means 3%), Section 2 of BA Performance
  // Rollup colors cells green if the BA's monthly detach % is BELOW the
  // threshold (bonus-eligible) and red if AT/ABOVE (not eligible).
  // When null, Section 2 falls back to the original generic thresholds
  // (3% / 5% / 10%). Source: Spiff doc at
  // https://housecall.atlassian.net/wiki/x/_IBN_Q (HR/comp-restricted —
  // ask Karen or HR for the current value).
  SPIFF_DETACH_PCT_MAX: null  // TODO: replace with real threshold (number, not percent string)
};

// ============================================================
// PUBLIC API
// ============================================================

// Top-level function called from Main script.gs.
// Returns: per-BA full baseline report, ready for display.
//
// Input:
//   records   - array of org records (each has .tlEmail, .orgId, etc.)
//   commsData - the existing comms structure with .byOrg map
//
// Output: { baEmail: { name, proCount, teamAvgPros, isOverloaded, dampener,
//                     windows: {
//                       "30": { targets, actuals, gap },
//                       "60": { targets, actuals, gap },
//                       "90": { targets, actuals, gap }
//                     }
//                   }, ... }
function computeAllBaselines(records, commsData) {
  // Step 1: Build pro count per BA
  var proCountByBA = computeProCountByBA(records);

  // Step 2: Compute team average pro count (across BAs with non-zero pros)
  var teamAveragePros = computeTeamAveragePros(proCountByBA);

  // Step 3: Build per-BA activity index from byOrg
  var activitiesByBA = buildBAActivityIndex(commsData);

  // Step 4: For each BA in the roster, compute baseline report
  var report = {};
  var baEmails = getBAEmails();

  for (var i = 0; i < baEmails.length; i++) {
    var baEmail = baEmails[i];
    var info = TL_INFO[baEmail] || {};
    var proCount = proCountByBA[baEmail] || 0;
    var activities = activitiesByBA[baEmail] || [];

    report[baEmail] = computeBaselineForBA(
      baEmail, info.name || baEmail, proCount, teamAveragePros, activities
    );
  }

  return report;
}

// ============================================================
// CORE COMPUTATIONS
// ============================================================

// Builds a count of pros (orgs) per BA from the records array.
// A pro = an org assigned to a TL. We count records where tlEmail matches
// a BA in the roster (PMs are paired with BAs and don't get separate counts).
function computeProCountByBA(records) {
  var counts = {};
  var baEmails = getBAEmails();
  var baSet = {};
  for (var i = 0; i < baEmails.length; i++) baSet[baEmails[i]] = true;

  for (var i = 0; i < records.length; i++) {
    var r = records[i];
    if (!r.tlEmail || r.tlEmail === "" || r.tlEmail === "null") continue;

    // Map paired PM emails to their BA partner so the count rolls up correctly
    var groupKey = (typeof getTeamGroupKey === "function") ? getTeamGroupKey(r.tlEmail) : r.tlEmail;
    if (!baSet[groupKey]) continue;  // Skip non-roster TLs

    counts[groupKey] = (counts[groupKey] || 0) + 1;
  }
  return counts;
}

// Returns the average pro count across all BAs WHO HAVE PROS.
// BAs with zero pros are excluded so they don't artificially deflate the avg.
function computeTeamAveragePros(proCountByBA) {
  var sum = 0, n = 0;
  var keys = Object.keys(proCountByBA);
  for (var i = 0; i < keys.length; i++) {
    if (proCountByBA[keys[i]] > 0) {
      sum += proCountByBA[keys[i]];
      n++;
    }
  }
  return n > 0 ? Math.round(sum / n * 10) / 10 : 0;
}

// Builds per-BA activity index from commsData.byOrg.
// Each BA gets an array of { date, type } objects so we can window-slice.
//
// IMPORTANT: We use byOrg (not byTL) because byOrg has raw activity records
// with dates. byTL only has aggregated counts in fixed buckets, which can't
// be re-sliced into trailing-30/60/90 windows.
function buildBAActivityIndex(commsData) {
  var index = {};
  if (!commsData || !commsData.byOrg) return index;

  var orgIds = Object.keys(commsData.byOrg);
  for (var i = 0; i < orgIds.length; i++) {
    var od = commsData.byOrg[orgIds[i]];
    if (!od.activities) continue;

    for (var j = 0; j < od.activities.length; j++) {
      var act = od.activities[j];
      var ownerEmail = act.owner;
      if (!ownerEmail) continue;

      // Map paired PM activities to their BA partner so the rollup is unified
      var groupKey = (typeof getTeamGroupKey === "function") ? getTeamGroupKey(ownerEmail) : ownerEmail;

      if (!index[groupKey]) index[groupKey] = [];
      index[groupKey].push({ date: act.date, type: act.type });
    }
  }
  return index;
}

// Computes the full baseline report for one BA.
function computeBaselineForBA(baEmail, baName, proCount, teamAveragePros, activities) {
  var loadMultiple = teamAveragePros > 0 ? proCount / teamAveragePros : 0;
  var isOverloaded = loadMultiple >= BASELINES_CONFIG.DOUBLE_LOAD_THRESHOLD;
  var dampener = isOverloaded ? BASELINES_CONFIG.DOUBLE_LOAD_DAMPENER : 1.0;

  var report = {
    baEmail:        baEmail,
    baName:         baName,
    proCount:       proCount,
    teamAveragePros: teamAveragePros,
    loadMultiple:   Math.round(loadMultiple * 100) / 100,
    isOverloaded:   isOverloaded,
    dampener:       dampener,
    windows: {}
  };

  var windows = [BASELINES_CONFIG.WINDOW_30, BASELINES_CONFIG.WINDOW_60, BASELINES_CONFIG.WINDOW_90];

  for (var w = 0; w < windows.length; w++) {
    var windowDays = windows[w];
    var targets = computeWindowTargets(proCount, dampener, windowDays);
    var actuals = countActivitiesInWindow(activities, windowDays);
    var gap = computeBaselineGap(targets, actuals);

    report.windows[String(windowDays)] = {
      windowDays: windowDays,
      targets:    targets,
      actuals:    actuals,
      gap:        gap
    };
  }

  return report;
}

// Returns target counts for a given window length.
// Steve's per-month rates × (window / 30) × dampener.
// PROJECT-COUNT: v1 uses proCount as proxy for project count in zoom calc.
function computeWindowTargets(proCount, dampener, windowDays) {
  var monthMultiplier = windowDays / 30.0;
  var d = dampener;

  return {
    email: Math.round(BASELINES_CONFIG.EMAIL_PER_PRO_PER_MONTH    * proCount * monthMultiplier * d),
    zoom:  Math.round(BASELINES_CONFIG.ZOOM_PER_PROJECT_PER_MONTH * proCount * monthMultiplier * d),
    text:  Math.round(BASELINES_CONFIG.TEXT_PER_PRO_PER_MONTH     * proCount * monthMultiplier * d),
    call:  Math.round(BASELINES_CONFIG.CALL_PER_PRO_PER_MONTH     * proCount * monthMultiplier * d)
  };
}

// Counts activities of each type within a trailing-N-day window from today.
//
// Activity type mapping from existing system:
//   Email subtypes:  Email_Bulk, Email_Reply, Email_Individual
//   Call subtypes:   Call_Connected, Call_Voicemail, Call_NoAnswer
//   SMS  subtypes:   SMS_Inbound, SMS_Outbound
//   Demo:            Demo (used as proxy for "Zoom" in Steve's table)
//   Intro:           Intro
//
// For baseline rollup:
//   email = sum of all Email_* subtypes
//   zoom  = Demo + Intro count (these are the actual zoom meetings)
//   text  = SMS_Outbound (we initiated)
//   call  = Call_Connected + Call_Voicemail + Call_NoAnswer (any attempt)
function countActivitiesInWindow(activities, windowDays) {
  var now = new Date();
  var cutoffMs = now.getTime() - (windowDays * 24 * 60 * 60 * 1000);

  var counts = { email: 0, zoom: 0, text: 0, call: 0 };

  for (var i = 0; i < activities.length; i++) {
    var act = activities[i];
    if (!act.date) continue;
    var actMs = (act.date instanceof Date) ? act.date.getTime() : new Date(act.date).getTime();
    if (isNaN(actMs) || actMs < cutoffMs) continue;

    var t = act.type || "";
    if (t.indexOf("Email") === 0)              counts.email++;
    else if (t === "Demo" || t === "Intro")    counts.zoom++;
    else if (t === "SMS_Outbound")             counts.text++;
    else if (t.indexOf("Call") === 0)          counts.call++;
    // Other types (SMS_Inbound, Chat, etc.) are not counted toward baselines
  }
  return counts;
}

// Compares actuals to targets, returns gap report with status classification.
function computeBaselineGap(targets, actuals) {
  function classifyOne(actual, target) {
    if (target === 0) return { target: 0, actual: actual, gap: actual, pctOfTarget: null, status: actual > 0 ? "over" : "meeting" };
    var pct = actual / target;
    var status = pct >= BASELINES_CONFIG.STATUS_OVER    ? "over"
              : pct >= BASELINES_CONFIG.STATUS_MEETING ? "meeting"
              : pct >= BASELINES_CONFIG.STATUS_BELOW   ? "below"
              :                                          "well_below";
    return { target: target, actual: actual, gap: actual - target, pctOfTarget: Math.round(pct * 100) / 100, status: status };
  }

  var gap = {
    email: classifyOne(actuals.email, targets.email),
    zoom:  classifyOne(actuals.zoom,  targets.zoom),
    text:  classifyOne(actuals.text,  targets.text),
    call:  classifyOne(actuals.call,  targets.call)
  };

  var totalTarget = targets.email + targets.zoom + targets.text + targets.call;
  var totalActual = actuals.email + actuals.zoom + actuals.text + actuals.call;
  gap.total = classifyOne(totalActual, totalTarget);

  // v1.1: Overall status = total %-of-target (matches the Total A/T cell color)
  // Was previously "worst metric across the four" which made every BA red since
  // Zoom is consistently below 70% across the team. Per-metric cells (Email/Zoom/Text/Call)
  // are still individually colored, so weak channels remain visible at a glance.
  gap.overallStatus = gap.total.status;

  return gap;
}

// ============================================================
// HELPERS
// ============================================================

// Returns the BA emails (group keys) from the roster.
// PMs are excluded — they don't have outreach baselines.
function getBAEmails() {
  var baEmails = [];
  for (var i = 0; i < ALL_TEAM.length; i++) {
    var t = ALL_TEAM[i];
    if (t.role === "BA") baEmails.push(t.email);
  }
  return baEmails;
}

// ============================================================
// TOUCHPOINT BASELINES TAB RENDERER
// ============================================================
// Writes the "Touchpoint Baselines" tab to the workbook.
// Called from Phase 3 (Outreach Analytics) after writeTLScorecardTab.
//
// LAYOUT: One row per BA per window (3 rows per BA — 30/60/90 day windows).
// Sorted by overall performance status (worst first) so action items surface.
// Cells color-coded by gap status (well_below=red, below=yellow, meeting=green).
function writeTouchpointBaselinesTab(ss, records, commsData) {
  var ws = (typeof getOrCreateSheet === "function")
    ? getOrCreateSheet(ss, "Touchpoint Baselines")
    : ss.insertSheet("Touchpoint Baselines");

  var tz = Session.getScriptTimeZone();
  var dateStr = Utilities.formatDate(new Date(), tz, "MMMM d, yyyy");

  // ----- TITLE & SUBTITLE -----
  ws.getRange(1, 1).setValue("Touchpoint Baselines — BA Outreach vs. Target")
    .setFontSize(16).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2, 1).setValue("Updated: " + dateStr +
    "  |  Formula: Email 0.5/pro/mo, Zoom 0.33/pro/mo, Text 0.25/pro/mo, Call 0.5/pro/mo  |  Targets halved when BA's pro load \u2265 2\u00d7 team avg")
    .setFontSize(11).setFontFamily("Arial").setFontColor("#555555");
  ws.getRange(3, 1).setValue("Color key:  \uD83D\uDFE9 Meeting target (\u2265100%)   \uD83D\uDFE7 Below (70-99%)   \uD83D\uDFE5 Well below (<70%)   \uD83D\uDFE6 Over target (\u2265130%)")
    .setFontSize(10).setFontFamily("Arial").setFontColor("#888888");

  // ----- COMPUTE BASELINES -----
  var report = computeAllBaselines(records, commsData);
  var baEmails = Object.keys(report);

  if (baEmails.length === 0) {
    ws.getRange(5, 1).setValue("No BA data available — check that records and commsData are loaded.");
    return;
  }

  // ----- SORT BAs WORST-FIRST BY 30-DAY TOTAL STATUS -----
  var statusRank = { "well_below": 0, "below": 1, "meeting": 2, "over": 3 };
  baEmails.sort(function(a, b) {
    var aRep = report[a], bRep = report[b];
    var aStat = aRep.windows["30"] && aRep.windows["30"].gap.total ? aRep.windows["30"].gap.total.status : "meeting";
    var bStat = bRep.windows["30"] && bRep.windows["30"].gap.total ? bRep.windows["30"].gap.total.status : "meeting";
    var diff = statusRank[aStat] - statusRank[bStat];
    if (diff !== 0) return diff;
    // Tiebreaker: lower pct of target = worse = should come first
    var aPct = (aRep.windows["30"].gap.total.pctOfTarget != null) ? aRep.windows["30"].gap.total.pctOfTarget : 999;
    var bPct = (bRep.windows["30"].gap.total.pctOfTarget != null) ? bRep.windows["30"].gap.total.pctOfTarget : 999;
    return aPct - bPct;
  });

  // ----- HEADERS -----
  var headers = ["Manager", "BA", "Pros", "Load", "Window",
    "Email A/T", "Zoom A/T", "Text A/T", "Call A/T", "Total A/T", "Status"];
  ws.getRange(5, 1, 1, headers.length).setValues([headers]);
  if (typeof formatHeaderRow === "function") {
    formatHeaderRow(ws, headers.length, 5);
  } else {
    ws.getRange(5, 1, 1, headers.length).setBackground("#0A2443").setFontColor("#FFFFFF").setFontWeight("bold");
  }

  // ----- DATA ROWS -----
  var rows = [];
  var dataStart = 6;
  var rowMeta = [];  // parallel array tracking which gap status each cell has, for batch coloring

  for (var i = 0; i < baEmails.length; i++) {
    var baEmail = baEmails[i];
    var rep = report[baEmail];
    var info = (typeof TL_INFO !== "undefined") ? (TL_INFO[baEmail] || {}) : {};
    var manager = info.manager || "";
    var loadStr = rep.proCount > 0 ? rep.loadMultiple + "\u00d7" : "—";
    if (rep.isOverloaded) loadStr += " \u26A0\uFE0F";

    var windows = ["30", "60", "90"];
    for (var w = 0; w < windows.length; w++) {
      var wKey = windows[w];
      var win = rep.windows[wKey];
      if (!win) continue;
      var g = win.gap;

      var statusLabel = g.overallStatus === "well_below" ? "🔴 Well Below"
                      : g.overallStatus === "below"      ? "🟧 Below"
                      : g.overallStatus === "meeting"    ? "🟩 Meeting"
                      :                                    "🟦 Over";

      rows.push([
        manager, rep.baName, rep.proCount, loadStr, wKey + "-day",
        formatGapCell(g.email),
        formatGapCell(g.zoom),
        formatGapCell(g.text),
        formatGapCell(g.call),
        formatGapCell(g.total),
        statusLabel
      ]);
      rowMeta.push({
        emailStatus: g.email.status,
        zoomStatus:  g.zoom.status,
        textStatus:  g.text.status,
        callStatus:  g.call.status,
        totalStatus: g.total.status,
        isFirstWindowOfBA: (w === 0)
      });
    }

    // Insert blank separator row between BAs (except after the last one)
    if (i < baEmails.length - 1) {
      rows.push(["", "", "", "", "", "", "", "", "", "", ""]);
      rowMeta.push(null);
    }
  }

  if (rows.length === 0) return;

  // Write all rows in one batch
  ws.getRange(dataStart, 1, rows.length, headers.length).setValues(rows);

  // ----- BATCH COLORING -----
  var range = ws.getRange(dataStart, 1, rows.length, headers.length);
  var bgs = range.getBackgrounds();
  var fcs = range.getFontColors();
  var fws = range.getFontWeights();

  for (var r = 0; r < rows.length; r++) {
    var meta = rowMeta[r];
    if (!meta) continue;  // blank separator row

    // Manager color (blue for Judy, purple for Karen)
    if (rows[r][0] === "Judy")       bgs[r][0] = "#D6EAF8";
    else if (rows[r][0] === "Karen") bgs[r][0] = "#E8DAEF";

    // Color each touchpoint cell by status
    bgs[r][5] = colorForStatus(meta.emailStatus);
    bgs[r][6] = colorForStatus(meta.zoomStatus);
    bgs[r][7] = colorForStatus(meta.textStatus);
    bgs[r][8] = colorForStatus(meta.callStatus);
    bgs[r][9] = colorForStatus(meta.totalStatus);
    if (meta.totalStatus === "well_below") fws[r][9] = "bold";

    // Color status label cell
    bgs[r][10] = colorForStatus(meta.totalStatus);
    if (meta.totalStatus === "well_below" || meta.totalStatus === "below") fws[r][10] = "bold";
  }
  range.setBackgrounds(bgs).setFontColors(fcs).setFontWeights(fws);
  if (typeof formatDataRowsAt === "function") {
    formatDataRowsAt(ws, rows.length, headers.length, dataStart);
  }

  // ----- FORMATTING -----
  ws.setFrozenRows(5);
  ws.setColumnWidth(1, 80);   // Manager
  ws.setColumnWidth(2, 150);  // BA
  ws.setColumnWidth(3, 60);   // Pros
  ws.setColumnWidth(4, 80);   // Load
  ws.setColumnWidth(5, 80);   // Window
  ws.setColumnWidth(6, 100);  // Email A/T
  ws.setColumnWidth(7, 100);  // Zoom A/T
  ws.setColumnWidth(8, 100);  // Text A/T
  ws.setColumnWidth(9, 100);  // Call A/T
  ws.setColumnWidth(10, 110); // Total A/T
  ws.setColumnWidth(11, 130); // Status
}

// Format a single gap cell: "actual/target (pct%)"
function formatGapCell(g) {
  if (!g) return "";
  if (g.target === 0) {
    return g.actual > 0 ? g.actual + " (no tgt)" : "—";
  }
  var pct = g.pctOfTarget != null ? Math.round(g.pctOfTarget * 100) + "%" : "";
  return g.actual + "/" + g.target + (pct ? " (" + pct + ")" : "");
}

// Color hex for a given status string
function colorForStatus(status) {
  if (status === "well_below") return "#FFC7CE";  // light red
  if (status === "below")      return "#FFEB9C";  // yellow
  if (status === "meeting")    return "#C6EFCE";  // green
  if (status === "over")       return "#D6EAF8";  // light blue
  return "#FFFFFF";
}

// ============================================================
// BA PERFORMANCE ROLLUP TAB (v1.1)
// ============================================================
// ============================================================
// v5.6.0: computeMonthStartBookSizes — month-by-month book size
// ============================================================
// Reads _History (current) + _History_Archive_2026_04_24 (older snapshots)
// and returns a map { "YYYY-MM": { ba_email_lower: org_count } } where the
// count for each month is taken from the EARLIEST snapshot in that month
// (closest to month-start = most accurate "book size at start of month").
//
// Used by Section 2 of writeBAPerformanceRollupTab to compute accurate
// monthly detach % for prior months instead of using current pro count
// as a flat denominator (which makes prior-month percentages wrong when
// books grow or shrink). When a month has no snapshot data for a given
// BA, the lookup returns undefined and the caller renders "—".
//
// Snapshot structure (per main.js line 6329):
//   columns: snapshot_date, org_id, bk_email, tl_email, ...
// Data range available: roughly Mar 9 → present (~9 weeks), so March /
// April / May 2026 will compute accurately. Earlier months get "—".
//
// Note on tl_email: snapshots store the TL email at the time of the
// snapshot. For paired teams (BA + PM), this is whichever email was set
// as team lead. If the BA emails in Section 2 don't match the snapshot
// tl_email exactly, the lookup misses — render "—" rather than a wrong
// number. Worth verifying once on first run.
function computeMonthStartBookSizes(ss) {
  var result = {};            // YYYY-MM -> { ba_email -> count_of_unique_orgs }
  var byMonth = {};           // YYYY-MM -> { snapshotDateStr -> { ba_email -> { org_id: true } } }
  var sheetNames = ["_History_Archive_2026_04_24", "_History"];

  for (var sni = 0; sni < sheetNames.length; sni++) {
    var sh = ss.getSheetByName(sheetNames[sni]);
    if (!sh || sh.getLastRow() < 2) continue;
    var data = sh.getDataRange().getValues();
    if (data.length < 2) continue;
    var hdr = data[0];
    var dateCol = -1, emailCol = -1, orgCol = -1;
    for (var hi = 0; hi < hdr.length; hi++) {
      var hk = String(hdr[hi] || "").trim().toLowerCase();
      if (hk === "snapshot_date") dateCol = hi;
      else if (hk === "tl_email") emailCol = hi;
      else if (hk === "org_id") orgCol = hi;
    }
    if (dateCol < 0 || emailCol < 0 || orgCol < 0) {
      Logger.log("computeMonthStartBookSizes: skipping " + sheetNames[sni] +
        " — required columns (snapshot_date / tl_email / org_id) not found.");
      continue;
    }
    for (var ri = 1; ri < data.length; ri++) {
      var dRaw = data[ri][dateCol];
      if (!dRaw) continue;
      var dObj = (dRaw instanceof Date) ? dRaw : new Date(dRaw);
      if (isNaN(dObj.getTime())) continue;
      var mKey = dObj.getFullYear() + "-" + ("0" + (dObj.getMonth() + 1)).slice(-2);
      var dKey = mKey + "-" + ("0" + dObj.getDate()).slice(-2);
      // v5.6.5: dedupe by org_id within each (date, BA) bucket. Without this,
      // days with multiple snapshots (snapshot writer fires per-phase, plus
      // retry cascades) inflate counts by 2x-14x. Surfaced 5/8/26 when Caitlin's
      // May Pros showed 698 for an actual book size of ~179 (May 4 had 3.9
      // snapshots merged). Counting unique org_ids per BA is correct because the
      // snapshot represents the BA's book at that moment in time.
      //
      // v5.6.4: apply PM→BA roll-up so per-month Pros matches the same counting
      // logic the rest of Section 2 uses. Preserve case for getTeamGroupKey
      // lookup (TL_INFO is keyed in original case), lowercase only on storage to
      // match Section 2's baEmailLower lookup.
      var rawEmail = String(data[ri][emailCol] || "").trim();
      if (!rawEmail) continue;
      var grouped = (typeof getTeamGroupKey === "function")
        ? getTeamGroupKey(rawEmail)
        : rawEmail;
      var ba = String(grouped || rawEmail).toLowerCase();
      if (!ba) continue;
      var orgId = data[ri][orgCol];
      if (orgId === null || orgId === undefined || orgId === "") continue;
      var orgKey = String(orgId);
      if (!byMonth[mKey]) byMonth[mKey] = {};
      if (!byMonth[mKey][dKey]) byMonth[mKey][dKey] = {};
      if (!byMonth[mKey][dKey][ba]) byMonth[mKey][dKey][ba] = {};
      byMonth[mKey][dKey][ba][orgKey] = true;
    }
  }

  // For each month, pick the EARLIEST snapshot date (closest to month start),
  // then collapse the per-BA org-id sets into unique counts.
  Object.keys(byMonth).forEach(function(mKey) {
    var dateKeys = Object.keys(byMonth[mKey]).sort();
    if (dateKeys.length > 0) {
      var dayMap = byMonth[mKey][dateKeys[0]];
      var counts = {};
      Object.keys(dayMap).forEach(function(ba) {
        counts[ba] = Object.keys(dayMap[ba]).length;
      });
      result[mKey] = counts;
    }
  });

  Logger.log("computeMonthStartBookSizes: built map for " +
    Object.keys(result).length + " months from snapshot history (v5.6.5: unique-org dedup).");
  // v5.6.4: diagnostic — log a sample BA's per-month counts so Karen can
  // sanity-check after deployment. Picks the first BA email it sees in any
  // month; logs counts across all months found.
  var sampleBa = null;
  var monthKeys = Object.keys(result).sort();
  for (var mki = 0; mki < monthKeys.length && !sampleBa; mki++) {
    var keys = Object.keys(result[monthKeys[mki]]);
    if (keys.length > 0) sampleBa = keys[0];
  }
  if (sampleBa) {
    var sampleLine = "computeMonthStartBookSizes sample (" + sampleBa + "):";
    for (var mki = 0; mki < monthKeys.length; mki++) {
      var mk = monthKeys[mki];
      sampleLine += " " + mk + "=" + (result[mk][sampleBa] || 0);
    }
    Logger.log(sampleLine);
  }
  return result;
}

// ============================================================
// writeBAPerformanceRollupTab — single-page BA rollup (v1.4)
// ============================================================
// Single-page rollup of every BA's recent activity across all signals,
// in 30/60/90 day windows. Built per Judy's request:
//   "If we can get [acts/detach/demos/baselines] as totals — for the acts
//    the detach, the demos, the baselines — if we have that main scorecard
//    roll up have all of that data in it or put that on a different tab."
//
// This is the "different tab" choice — keeps detail tabs (TL Outreach,
// Detach, Demo Outcomes, Touchpoint Baselines) intact, adds a single
// at-a-glance rollup for managers/leadership.
//
// 6 BAs × 3 windows = 18 rows.
//
// CALLED BY: Main script.gs Phase 3, after writeTouchpointBaselinesTab.
//
// INPUTS:
//   ss             - active spreadsheet
//   allRecords     - FULL records array (must include DETACH orgs to count detach)
//   commsData      - existing comms structure with .byOrg[orgId].activities
//   retentionData  - retention map keyed by orgId (for detach date)
function writeBAPerformanceRollupTab(ss, allRecords, commsData, retentionData, intercomData) {
  retentionData = retentionData || {};
  intercomData  = intercomData  || {};
  var ws = getOrCreateSheet(ss, "BA Performance Rollup");
  var tz = Session.getScriptTimeZone();
  var now = new Date();
  var dateStr = Utilities.formatDate(now, tz, "MMMM d, yyyy");

  // Reuse the baseline computation already used for Touchpoint Baselines.
  // The activeRecords subset (no DETACH) is correct for baseline targets,
  // since baselines are about touchpoints to the *current* book.
  var activeRecords = allRecords.filter(function(r) { return r.orgStatus !== "DETACH"; });
  var baselineReport = computeAllBaselines(activeRecords, commsData);

  // ── Title + subtitle + color key ─────────────────────────────────
  ws.getRange(1, 1).setValue("BA Performance Rollup — Activities · Demos · Chats · Detach · Baseline (30/60/90)")
    .setFontSize(16).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");

  ws.getRange(2, 1).setValue(
    "Updated: " + dateStr + "  |  " +
    "Rolling 30/60/90 day windows. Activities attributed by the BA who logged them " +
    "(captures cross-team coverage). " +
    "Detach % = orgs lost ÷ (current Pros + lost). " +
    "Chats has no Steve baseline (raw activity count + unique orgs touched). " +
    "Baseline % = total touchpoints ÷ Steve's per-pro target."
  ).setFontSize(11).setFontFamily("Arial").setFontColor("#555555");

  ws.getRange(3, 1).setValue(
    "Status colors:  🟩 Meeting target (≥100%)   🟧 Below (70-99%)   🟥 Well below (<70%)   🟦 Over target (≥130%)"
  ).setFontSize(10).setFontFamily("Arial").setFontColor("#888888");

  // ── Headers ──────────────────────────────────────────────────────
  var headerRow = 5;
  var headers = ["Manager", "BA", "Pros", "Window",
                 "Activities", "Demos", "Chats", "Chat Orgs",
                 "Detach #", "Detach %",
                 "Baseline %", "Status"];
  ws.getRange(headerRow, 1, 1, headers.length).setValues([headers]);
  formatHeaderRow(ws, headers.length, headerRow);

  // ── Build BA list (BAs only, sorted by Manager then Name) ────────
  var baList = ALL_TEAM.filter(function(t) { return t.role === "BA"; });
  baList.sort(function(a, b) {
    var ma = TL_INFO[a.email] ? TL_INFO[a.email].manager : "Z";
    var mb = TL_INFO[b.email] ? TL_INFO[b.email].manager : "Z";
    if (ma !== mb) return ma < mb ? -1 : 1;
    return a.name < b.name ? -1 : 1;
  });

  // ── For each BA, build the per-org indices we'll filter by window ─
  // baOrgs[baEmail] = { active: [{orgId, ...}], detach: [{orgId, detachDate}] }
  // baActivities[baEmail] = [{date, type}, ...]
  var baOrgs = {};
  var baActivities = {};

  for (var i = 0; i < baList.length; i++) {
    baOrgs[baList[i].email] = { active: [], detach: [] };
    baActivities[baList[i].email] = [];
  }

  // ── PASS 1: org-level data (active + detach), attributed by org's CURRENT TL ──
  // Detach is per-org, so attribution to the current owner is correct.
  for (var i = 0; i < allRecords.length; i++) {
    var r = allRecords[i];
    var groupKey = getTeamGroupKey(r.tlEmail);  // PMs roll up to their BA
    if (!baOrgs[groupKey]) continue;            // not in roster, skip

    if (r.orgStatus === "DETACH") {
      // Determine when the detach happened (best proxy: latest retention status date)
      var detachDate = r.unbilledLatestStatusDate;
      if (!detachDate && retentionData[r.orgId]) {
        detachDate = retentionData[r.orgId].latestStatusDate || retentionData[r.orgId].newestCaseDate;
      }
      baOrgs[groupKey].detach.push({ orgId: r.orgId, detachDate: detachDate });
    } else {
      baOrgs[groupKey].active.push({ orgId: r.orgId });
    }
  }

  // ── PASS 2: activity attribution by activity OWNER (not by org's current TL) ──
  // This matches what Touchpoint Baselines does (buildBAActivityIndex). It means:
  //   1. Activities credited to whoever logged them — represents what the BA actually DID
  //   2. Walks commsData.byOrg directly so we see activities on orgs that don't have
  //      Data-tab work-request rows (which the allRecords iteration would miss)
  //   3. Numbers in this tab will agree with Touchpoint Baselines totals
  // (v1.2 fix — the prior version attributed activities by org's current TL, which
  //  undercounted any activity logged on an org since reassigned and missed activities
  //  on orgs not in the Data tab. Result: BA Performance Rollup totals lagged
  //  Touchpoint Baselines totals by ~14% across the team.)
  if (commsData && commsData.byOrg) {
    var orgIds = Object.keys(commsData.byOrg);
    for (var i = 0; i < orgIds.length; i++) {
      var od = commsData.byOrg[orgIds[i]];
      if (!od.activities) continue;
      for (var j = 0; j < od.activities.length; j++) {
        var a = od.activities[j];
        if (!a.date || a.date > now) continue;
        var ownerEmail = a.owner;
        if (!ownerEmail) continue;
        var groupKey2 = getTeamGroupKey(ownerEmail);
        if (!baActivities[groupKey2]) continue;  // owner not on our BA roster
        baActivities[groupKey2].push({ date: a.date, type: a.type || "" });
      }
    }
  }

  // ── PASS 3 (v1.3): chat events from Intercom, attributed by teammate ──
  // Intercom stores raw events keyed by teammate email (loadIntercomData v5.5.8 added this).
  // Roll up PMs to BAs via getTeamGroupKey, same as activities.
  var baChatEvents = {};
  for (var i = 0; i < baList.length; i++) baChatEvents[baList[i].email] = [];

  if (intercomData && intercomData.eventsByTeammate) {
    var teammates = Object.keys(intercomData.eventsByTeammate);
    for (var ti = 0; ti < teammates.length; ti++) {
      var groupKey3 = getTeamGroupKey(teammates[ti]);
      if (!baChatEvents[groupKey3]) continue;  // teammate not on our BA roster
      var events = intercomData.eventsByTeammate[teammates[ti]];
      for (var ei = 0; ei < events.length; ei++) {
        baChatEvents[groupKey3].push(events[ei]);
      }
    }
  }

  // ── Generate 18 rows: 6 BAs × 3 windows ──────────────────────────
  var windows = [30, 60, 90];
  var dataRows = [];
  var rowMeta = [];  // tracks status per row for batch coloring

  for (var bi = 0; bi < baList.length; bi++) {
    var ba = baList[bi];
    var info = TL_INFO[ba.email] || {};
    var manager = info.manager || "Other";
    var baName = ba.name;

    var report = baselineReport[ba.email] || null;
    var proCount = report ? report.proCount : baOrgs[ba.email].active.length;
    var orgs = baOrgs[ba.email];
    var acts = baActivities[ba.email];
    var chatEvents = baChatEvents[ba.email] || [];

    for (var wi = 0; wi < windows.length; wi++) {
      var win = windows[wi];
      var cutoff = new Date(now.getTime() - win * 86400000);

      // Acts in window
      var actsCount = 0, demosCount = 0;
      for (var ai = 0; ai < acts.length; ai++) {
        if (acts[ai].date < cutoff) continue;
        actsCount++;
        var t = acts[ai].type;
        if (t === "Demo" || t === "Intro" || t.indexOf("Demo") === 0) demosCount++;
      }

      // Chats in window — total count + unique orgs touched
      var chatCount = 0;
      var chatOrgsSet = {};
      for (var ci = 0; ci < chatEvents.length; ci++) {
        var ev = chatEvents[ci];
        if (!ev.date || ev.date < cutoff) continue;
        chatCount++;
        if (ev.orgId) chatOrgsSet[ev.orgId] = true;
      }
      var chatOrgsCount = Object.keys(chatOrgsSet).length;

      // Detach # in window — orgs whose detach signal landed in this window
      var detachCount = 0;
      for (var di = 0; di < orgs.detach.length; di++) {
        var d = orgs.detach[di];
        if (d.detachDate && d.detachDate >= cutoff) detachCount++;
      }
      var bookAtStart = proCount + detachCount;
      var detachPct = bookAtStart > 0 ? (detachCount / bookAtStart * 100) : 0;
      var detachPctStr = bookAtStart > 0 ? rd1(detachPct) + "%" : "—";

      // Baseline % + Status from existing baseline report
      var winKey = String(win);
      var baselinePctStr = "—";
      var status = "meeting";
      if (report && report.windows && report.windows[winKey]) {
        var w = report.windows[winKey];
        if (w.gap && w.gap.total) {
          var pct = w.gap.total.pctOfTarget;
          if (pct !== null && pct !== undefined) {
            baselinePctStr = Math.round(pct * 100) + "%";
            status = w.gap.total.status;  // v1.1 — total status, matches Option A fix above
          }
        }
      }

      var statusLabel = status === "well_below" ? "🔴 Well Below"
                      : status === "below"      ? "🟧 Below"
                      : status === "meeting"    ? "🟩 Meeting"
                      : status === "over"       ? "🟦 Over Target"
                      : "—";

      dataRows.push([
        manager, baName, proCount, win + "-day",
        actsCount, demosCount, chatCount, chatOrgsCount,
        detachCount, detachPctStr,
        baselinePctStr, statusLabel
      ]);

      rowMeta.push({
        manager: manager,
        windowIndex: wi,
        detachPct: detachPct,
        baselinePct: report && report.windows && report.windows[winKey] && report.windows[winKey].gap.total.pctOfTarget,
        status: status
      });
    }
  }

  // ── Write data + apply formatting ────────────────────────────────
  var dataStartRow = headerRow + 1;
  if (dataRows.length > 0) {
    ws.getRange(dataStartRow, 1, dataRows.length, headers.length).setValues(dataRows);

    // Build all formatting arrays in one pass, then apply in batch
    var range = ws.getRange(dataStartRow, 1, dataRows.length, headers.length);
    var bgs = range.getBackgrounds();
    var fcs = range.getFontColors();
    var fws = range.getFontWeights();

    for (var r = 0; r < dataRows.length; r++) {
      var meta = rowMeta[r];

      // Manager color (col 0)
      if (meta.manager === "Judy")  bgs[r][0] = "#D6EAF8";
      else if (meta.manager === "Karen") bgs[r][0] = "#E8DAEF";

      // Detach % cell (col 9, was 7 — shifted by +2 for Chats + Chat Orgs)
      if (meta.detachPct >= 10)      { bgs[r][9] = "#FFC7CE"; fcs[r][9] = "#9C0006"; fws[r][9] = "bold"; }
      else if (meta.detachPct >= 5)  { bgs[r][9] = "#FFEB9C"; fcs[r][9] = "#9C6500"; }

      // Baseline % cell (col 10) — color by status
      bgs[r][10] = colorForStatus(meta.status);

      // Status cell (col 11)
      bgs[r][11] = colorForStatus(meta.status);
      if (meta.status === "well_below" || meta.status === "below") fws[r][11] = "bold";

      // Subtle alternating background for window blocks: shade 60-day rows light
      // so the eye groups each BA's three rows together
      if (meta.windowIndex === 1) {
        for (var c = 1; c < headers.length; c++) {
          if (bgs[r][c] === "#ffffff" || bgs[r][c] === "white" || bgs[r][c] === "") {
            bgs[r][c] = "#FAFAFA";
          }
        }
      }
    }

    range.setBackgrounds(bgs).setFontColors(fcs).setFontWeights(fws);
    formatDataRowsAt(ws, dataRows.length, headers.length, dataStartRow);

    // Add a thin border between BAs (every 3 rows)
    for (var bi = 0; bi < baList.length - 1; bi++) {
      var sepRow = dataStartRow + (bi * 3) + 2;  // last row of this BA
      ws.getRange(sepRow, 1, 1, headers.length)
        .setBorder(null, null, true, null, null, null, "#999999", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    }
  }

  // ════════════════════════════════════════════════════════════════
  // SECTION 2 (v1.4): MONTHLY DETACH TREND — Last 6 Months
  // ════════════════════════════════════════════════════════════════
  // Per-BA monthly detach trend with both count and % per month, plus 6-mo totals.
  // v5.6.0: % now uses MONTH-START BOOK SIZE from snapshot history as denominator,
  // not current pros count. Books fluctuate, so prior-month percentages were
  // previously fuzzy. Months without sufficient snapshot history (pre-March 2026)
  // render as "—" rather than a misleading number.
  // Spiff bonus context: BAs receive a bonus when their monthly detach % stays below
  // an operations-defined threshold (BASELINES_CONFIG.SPIFF_DETACH_PCT_MAX).
  // When that threshold is set, cells color green for bonus-eligible / red for not.
  var s2StartRow = dataStartRow + dataRows.length + 2;

  // v5.6.0: build month-start book size map ONCE before the per-BA loop
  var monthStartBookSizes = computeMonthStartBookSizes(ss);

  // Section title + subtitle
  ws.getRange(s2StartRow, 1).setValue("Monthly Detach Trend — Last 6 Months")
    .setFontSize(13).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(s2StartRow + 1, 1).setValue(
    "Per-BA monthly book view: Pros = book size at start of month (from snapshot history). " +
    "Detached = orgs whose retention status reached DETACH-class that month. " +
    "Det % = detached ÷ that month's Pros. Months without sufficient snapshot history show \"—\".")
    .setFontSize(10).setFontFamily("Arial").setFontColor("#555555").setFontStyle("italic");

  // Build last 6 months list
  var s2Last6 = [];
  var s2D = new Date(now.getTime());
  s2D.setDate(1);
  s2D.setHours(0, 0, 0, 0);
  for (var s2i = 0; s2i < 6; s2i++) {
    s2Last6.unshift(Utilities.formatDate(s2D, tz, "yyyy-MM"));
    s2D.setMonth(s2D.getMonth() - 1);
  }
  // Month labels for headers (e.g., "May '26")
  var s2MonthLabels = {};
  for (var s2i = 0; s2i < s2Last6.length; s2i++) {
    var md = new Date(s2Last6[s2i] + "-15T12:00:00");
    s2MonthLabels[s2Last6[s2i]] = Utilities.formatDate(md, tz, "MMM \u2019yy");
  }

  // Build headers: 3 fixed + 18 month cols (6 × Pros/Det/%) + 3 totals = 24 cols
  // v5.6.3: per-month "Pros" = book size at start of month (book context, not intake).
  // 6-mo summary: "Avg Pros" = mean book size across the 6 months (months without
  // snapshot data are excluded from the average).
  var s2Headers = ["Manager", "BA", "Pros"];
  for (var s2i = 0; s2i < s2Last6.length; s2i++) {
    s2Headers.push(s2MonthLabels[s2Last6[s2i]] + " Pros");
    s2Headers.push(s2MonthLabels[s2Last6[s2i]] + " Detached");
    s2Headers.push(s2MonthLabels[s2Last6[s2i]] + " Det %");
  }
  s2Headers.push("Avg Pros", "6-mo Detached", "6-mo Det %");

  var s2HeaderRow = s2StartRow + 3;
  ws.getRange(s2HeaderRow, 1, 1, s2Headers.length).setValues([s2Headers]);
  formatHeaderRow(ws, s2Headers.length, s2HeaderRow);

  // Build data rows — one per BA
  var s2Rows = [];
  var s2RowMeta = [];  // tracks per-month % for color formatting
  for (var bi = 0; bi < baList.length; bi++) {
    var ba2 = baList[bi];
    var info2 = TL_INFO[ba2.email] || {};
    var manager2 = info2.manager || "Other";
    var baName2 = ba2.name;

    var report2 = baselineReport[ba2.email] || null;
    var proCount2 = report2 ? report2.proCount : baOrgs[ba2.email].active.length;
    var detaches = baOrgs[ba2.email].detach;

    // Bucket this BA's detaches by month
    var byMonth = {};
    for (var di = 0; di < detaches.length; di++) {
      var dd = detaches[di].detachDate;
      if (!dd) continue;
      var ddDate = (dd instanceof Date) ? dd : new Date(dd);
      if (isNaN(ddDate.getTime())) continue;
      var mk = Utilities.formatDate(ddDate, tz, "yyyy-MM");
      byMonth[mk] = (byMonth[mk] || 0) + 1;
    }

    var row = [manager2, baName2, proCount2];
    var monthPcts = [];  // for coloring
    var monthDenoms = [];  // for 6-mo total computation (sum of denominators)
    var sixMoTotal = 0;          // detach total
    var sixMoBookSum = 0;        // v5.6.3: sum of monthly book sizes (for avg)
    var sixMoBookCount = 0;      // v5.6.3: months with valid book size data
    var sixMoDenomSum = 0;
    var baEmailLower = String(ba2.email || "").toLowerCase();
    for (var s2i = 0; s2i < s2Last6.length; s2i++) {
      var mk2 = s2Last6[s2i];
      var count = byMonth[mk2] || 0;
      // Per-month book size from snapshots; "—" when no snapshot history (v5.6.0)
      var monthDenom = (monthStartBookSizes[mk2] && monthStartBookSizes[mk2][baEmailLower]) || 0;
      var pct = monthDenom > 0 ? (count / monthDenom * 100) : 0;
      // v5.6.3: show book size as visible Pros column, not just hidden denominator
      row.push(monthDenom > 0 ? monthDenom : "—");
      row.push(count);
      row.push(monthDenom > 0 ? rd1(pct) + "%" : "—");
      monthPcts.push(monthDenom > 0 ? pct : null);  // null signals "no data" for coloring
      monthDenoms.push(monthDenom);
      sixMoTotal += count;
      if (monthDenom > 0) {
        sixMoBookSum += monthDenom;
        sixMoBookCount++;
      }
      sixMoDenomSum += monthDenom;
    }
    // 6-mo % uses summed denominators across the 6 months (avg book size × 6)
    var sixMoPct = sixMoDenomSum > 0 ? (sixMoTotal / sixMoDenomSum * 100) : 0;
    // v5.6.3: 6-mo Avg Pros = mean book size across months that had snapshot data
    var avgPros = sixMoBookCount > 0 ? Math.round(sixMoBookSum / sixMoBookCount) : "—";
    row.push(avgPros);
    row.push(sixMoTotal);
    row.push(sixMoDenomSum > 0 ? rd1(sixMoPct) + "%" : "—");

    s2Rows.push(row);
    s2RowMeta.push({ manager: manager2, monthPcts: monthPcts, sixMoPct: sixMoPct });
  }

  // Write data + apply formatting
  var s2DataStartRow = s2HeaderRow + 1;
  if (s2Rows.length > 0) {
    ws.getRange(s2DataStartRow, 1, s2Rows.length, s2Headers.length).setValues(s2Rows);
    var s2Range = ws.getRange(s2DataStartRow, 1, s2Rows.length, s2Headers.length);
    var s2Bgs = s2Range.getBackgrounds();
    var s2Fcs = s2Range.getFontColors();
    var s2Fws = s2Range.getFontWeights();

    for (var r = 0; r < s2Rows.length; r++) {
      var meta = s2RowMeta[r];
      // Manager color (col 0)
      if (meta.manager === "Judy") s2Bgs[r][0] = "#D6EAF8";
      else if (meta.manager === "Karen") s2Bgs[r][0] = "#E8DAEF";

      // v5.6.3: column layout: 3-cols-per-month (Pros | Detached | Det %).
      // Pros = 3, 6, 9, 12, 15, 18 (book size — plain text, dim when "—")
      // Detached = 4, 7, 10, 13, 16, 19 (count — bold red if > 0)
      // Det % = 5, 8, 11, 14, 17, 20 (colored by Spiff threshold or generic)
      // 6-mo block: Avg Pros = 21, 6-mo Detached = 22, 6-mo Det % = 23.
      var spiffMax = BASELINES_CONFIG.SPIFF_DETACH_PCT_MAX;
      for (var mi = 0; mi < meta.monthPcts.length; mi++) {
        var prosCol = 3 + (mi * 3);         // 3, 6, 9, 12, 15, 18
        var detCol  = 3 + (mi * 3) + 1;     // 4, 7, 10, 13, 16, 19
        var pctCol  = 3 + (mi * 3) + 2;     // 5, 8, 11, 14, 17, 20
        var p = meta.monthPcts[mi];
        if (p === null) {
          // No book-size data for this month — dim the Pros and % cells
          s2Fcs[r][prosCol] = "#999999";
          s2Fcs[r][pctCol] = "#999999";
        } else if (spiffMax !== null && typeof spiffMax === "number") {
          // Spiff threshold mode
          if (p >= spiffMax)   { s2Bgs[r][pctCol] = "#FFC7CE"; s2Fcs[r][pctCol] = "#9C0006"; s2Fws[r][pctCol] = "bold"; }
          else if (p > 0)      { s2Bgs[r][pctCol] = "#D9EAD3"; s2Fcs[r][pctCol] = "#274E13"; }
          // 0% stays default (clean month)
        } else {
          // Original generic thresholds
          if (p >= 5)      { s2Bgs[r][pctCol] = "#FFC7CE"; s2Fcs[r][pctCol] = "#9C0006"; s2Fws[r][pctCol] = "bold"; }
          else if (p >= 3) { s2Bgs[r][pctCol] = "#FFEB9C"; s2Fcs[r][pctCol] = "#9C6500"; }
          else if (p > 0)  { s2Bgs[r][pctCol] = "#FFF8E5"; s2Fcs[r][pctCol] = "#7D6608"; }
          // 0% stays default
        }

        // Detached count column: bold red if any detach in the month (count is real regardless of denom)
        if (s2Rows[r][detCol] > 0) { s2Fws[r][detCol] = "bold"; s2Fcs[r][detCol] = "#9C0006"; }
        // Pros column: stays plain (book size is just context, not a performance signal)
      }

      // 6-mo Det % (col 23)
      var sm = meta.sixMoPct;
      if (sm >= 10)     { s2Bgs[r][23] = "#FFC7CE"; s2Fcs[r][23] = "#9C0006"; s2Fws[r][23] = "bold"; }
      else if (sm >= 5) { s2Bgs[r][23] = "#FFEB9C"; s2Fcs[r][23] = "#9C6500"; s2Fws[r][23] = "bold"; }
      else if (sm > 0)  { s2Bgs[r][23] = "#FFF8E5"; s2Fcs[r][23] = "#7D6608"; }

      // 6-mo Detached (col 22): bold red if any detach
      if (s2Rows[r][22] > 0) { s2Fws[r][22] = "bold"; s2Fcs[r][22] = "#9C0006"; }
      // Avg Pros (col 21): plain context, no special formatting

      // Alternate row shading
      if (r % 2 === 1) {
        for (var c = 1; c < s2Headers.length; c++) {
          if (s2Bgs[r][c] === "#ffffff" || s2Bgs[r][c] === "white" || s2Bgs[r][c] === "") {
            s2Bgs[r][c] = "#FAFAFA";
          }
        }
      }
    }
    s2Range.setBackgrounds(s2Bgs).setFontColors(s2Fcs).setFontWeights(s2Fws);
    formatDataRowsAt(ws, s2Rows.length, s2Headers.length, s2DataStartRow);
  }

  // Section 2 column widths (v5.6.2: 24 cols total — Manager/BA/Pros at 1-3,
  // then 6 month-blocks of 3 cols each = cols 4-21, then 6-mo block = cols 22-24)
  for (var sc = 4; sc <= 24; sc++) ws.setColumnWidth(sc, 65);

  // ── Final formatting ─────────────────────────────────────────────
  ws.setFrozenRows(headerRow);
  ws.setColumnWidth(1, 80);    // Manager
  ws.setColumnWidth(2, 180);   // BA
  ws.setColumnWidth(3, 70);    // Pros
  ws.setColumnWidth(4, 80);    // Window
  ws.setColumnWidth(5, 90);    // Activities
  ws.setColumnWidth(6, 80);    // Demos
  ws.setColumnWidth(7, 80);    // Chats          (v1.3)
  ws.setColumnWidth(8, 90);    // Chat Orgs      (v1.3)
  ws.setColumnWidth(9, 90);    // Detach #
  ws.setColumnWidth(10, 90);   // Detach %
  ws.setColumnWidth(11, 100);  // Baseline %
  ws.setColumnWidth(12, 130);  // Status

  Logger.log("BA Performance Rollup: wrote " + dataRows.length + " rows for " + baList.length + " BAs.");
}