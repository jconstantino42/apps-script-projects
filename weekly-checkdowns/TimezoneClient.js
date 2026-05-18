/**
 * ═══════════════════════════════════════════════════════════════════════════
 * TimezoneClient.gs
 * Shared library for normalizing timestamps from Slack workflows into
 * America/New_York time (handles EST/EDT automatically).
 *
 * Used by: FridayOpsScan_v5_ROSTER (Judy), KarenOpsScan_v3_ROSTER (Karen),
 *          future TaraOpsScan, Manager Performance Dashboard.
 *
 * Reads from: "INHA Division Config" Google Sheet → TIMEZONE_RULES tab
 *
 * Version: 1.0
 * Built: 2026-04-30
 * Owner: Judy Gingerich
 * ═══════════════════════════════════════════════════════════════════════════
 *
 * THE PROBLEM THIS SOLVES
 * -----------------------
 * Slack workflows write timestamps to Google Sheets in "UTC compact" format
 * by default (e.g. "Apr 24, 2026, 11:30:22 PM" stored as a UTC-interpreted
 * datetime). Setting the sheet's timezone in File → Settings does NOT
 * retroactively convert these values — it only affects the sheet's own
 * date functions (TODAY, NOW, etc).
 *
 * Result: a checkdown submitted at 7:30 PM EDT on Friday lands in the sheet
 * as Saturday morning UTC. Week-boundary logic miscounts it as next-week,
 * BKs get marked non-compliant for days they actually filed on time, and
 * compliance scores have been wrong for weeks.
 *
 * THE FIX
 * -------
 * Treat UTC-compact as the canonical input format. Convert to ET inside
 * the script at read time. One library, one place, one conversion.
 *
 * KEY FUNCTIONS
 * -------------
 *   normalizeTimestamp(rawValue, sourceHint) → Date in ET
 *   toEtDate(date) → Date object adjusted for ET display
 *   formatEt(date, pattern) → string in ET
 *   getEtMidnight(date) → Date at 00:00 ET on the given day
 *   getWeekBoundaries(referenceDate, weekOffset) → {start, end} in ET
 *   isLikelyUtc(rawValue) → boolean diagnostic
 *
 * DESIGN PRINCIPLES
 * -----------------
 * 1. ASSUME UTC by default. Slack's default is UTC compact; treating
 *    everything as UTC unless flagged otherwise is the safe default.
 *
 * 2. DST-AWARE via Apps Script's Utilities.formatDate with
 *    'America/New_York' — this handles the Mar/Nov transitions automatically
 *    without manual offset math.
 *
 * 3. SOURCE OVERRIDES via TIMEZONE_RULES tab. If a specific Slack channel
 *    or sheet is known to be writing local time already (rare), add a row.
 *
 * 4. FAIL VISIBLE not silent. If a timestamp can't be parsed, throw with
 *    enough context to find the bad cell. Silent NaN dates are how
 *    compliance scores got corrupted in the first place.
 */

// ════════════════════════════════════════════════════════════════════════════
// CONFIGURATION
// ════════════════════════════════════════════════════════════════════════════

const TZ_TARGET = 'America/New_York';   // The timezone all reports run in
const TZ_DEFAULT_SOURCE = 'UTC';         // What we assume Slack writes by default
const TZ_RULES_TAB = 'TIMEZONE_RULES';   // Optional override tab in Division Config

let _tzRulesCache = null;

function clearTimezoneCache() {
  _tzRulesCache = null;
}

// ════════════════════════════════════════════════════════════════════════════
// PUBLIC API
// ════════════════════════════════════════════════════════════════════════════

/**
 * Normalize any timestamp value into a Date object representing ET.
 *
 * Accepts:
 *   - JavaScript Date object (assumed UTC unless sourceHint says otherwise)
 *   - String in UTC compact format ("Apr 24, 2026, 11:30:22 PM")
 *   - String in ISO format ("2026-04-24T23:30:22Z")
 *   - Unix timestamp (number, seconds or ms)
 *   - Empty/null → returns null
 *
 * @param {*} rawValue - The cell value as read from the sheet
 * @param {string} [sourceHint] - Optional channel/sheet ID to look up overrides
 * @returns {Date|null} Date object adjusted to ET, or null if input is empty
 *
 * @example
 *   normalizeTimestamp("Apr 24, 2026, 11:30:22 PM")
 *   // → Date for Apr 24, 2026 7:30 PM EDT
 *
 *   normalizeTimestamp(new Date("2026-04-25T03:00:00Z"))
 *   // → Date for Apr 24, 2026 11:00 PM EDT
 */
function normalizeTimestamp(rawValue, sourceHint) {
  if (rawValue === null || rawValue === undefined || rawValue === '') return null;

  const sourceTz = _resolveSourceTimezone_(sourceHint);
  let utcDate = null;

  // Case 1: already a Date object
  if (rawValue instanceof Date) {
    if (isNaN(rawValue.getTime())) {
      throw new Error('TimezoneClient: invalid Date object passed in (NaN)');
    }
    utcDate = rawValue;
  }
  // Case 2: number (unix timestamp)
  else if (typeof rawValue === 'number') {
    // Heuristic: anything before year 2100 in seconds, after in ms
    const ms = rawValue > 4102444800 ? rawValue : rawValue * 1000;
    utcDate = new Date(ms);
  }
  // Case 3: string
  else if (typeof rawValue === 'string') {
    utcDate = _parseTimestampString_(rawValue.trim(), sourceTz);
  }
  else {
    throw new Error('TimezoneClient: unsupported timestamp type: ' + typeof rawValue +
                    ' value=' + JSON.stringify(rawValue));
  }

  if (!utcDate || isNaN(utcDate.getTime())) {
    throw new Error('TimezoneClient: failed to parse timestamp: "' + rawValue + '"');
  }

  return utcDate; // Date objects are always UTC-internal; downstream uses formatEt for display
}

/**
 * Format a Date for display in ET.
 *
 * @param {Date} date
 * @param {string} [pattern] - Java SimpleDateFormat pattern, default 'M/d/yyyy h:mm a'
 * @returns {string}
 *
 * @example
 *   formatEt(new Date("2026-04-25T03:00:00Z"))
 *   // → "4/24/2026 11:00 PM"
 */
function formatEt(date, pattern) {
  if (!date) return '';
  if (!(date instanceof Date) || isNaN(date.getTime())) return '';
  pattern = pattern || 'M/d/yyyy h:mm a';
  return Utilities.formatDate(date, TZ_TARGET, pattern);
}

/**
 * Format the date portion only.
 */
function formatEtDate(date) {
  return formatEt(date, 'M/d/yyyy');
}

/**
 * Get the ET calendar day for a Date as a YYYY-MM-DD string.
 * Useful for grouping/comparison without time component.
 */
function etDayKey(date) {
  if (!date) return null;
  return Utilities.formatDate(date, TZ_TARGET, 'yyyy-MM-dd');
}

/**
 * Get the day-of-week in ET as a number (0=Sun, 6=Sat).
 */
function etDayOfWeek(date) {
  if (!date) return null;
  // Format "u" returns 1=Mon..7=Sun in some locales; safer to use "EEE"
  const name = Utilities.formatDate(date, TZ_TARGET, 'EEE');
  const map = { 'Sun': 0, 'Mon': 1, 'Tue': 2, 'Wed': 3, 'Thu': 4, 'Fri': 5, 'Sat': 6 };
  return map[name];
}

/**
 * Returns true if the date falls on a weekday (Mon-Fri) in ET.
 */
function isEtWeekday(date) {
  const dow = etDayOfWeek(date);
  return dow >= 1 && dow <= 5;
}

/**
 * Get the LW (Last Week) and TW (This Week) boundaries in ET.
 *
 * @param {Date} [referenceDate] - Defaults to now
 * @returns {Object} { lw: {start, end}, tw: {start, end} }
 *           Boundaries are inclusive at start, inclusive at end (Friday end of day).
 *
 * @example
 *   // If today is Fri 2026-04-24:
 *   //   lw.start = Mon 2026-04-13 00:00 ET
 *   //   lw.end   = Fri 2026-04-17 23:59:59.999 ET
 *   //   tw.start = Mon 2026-04-20 00:00 ET
 *   //   tw.end   = Fri 2026-04-24 23:59:59.999 ET
 */
function getWeekBoundaries(referenceDate) {
  const ref = referenceDate || new Date();
  const refKey = etDayKey(ref);

  // Find the Monday of the current week in ET
  const dow = etDayOfWeek(ref); // 0=Sun..6=Sat
  // If reference is Sat (6) or Sun (0), shift to *previous* Friday's week as TW
  // (Friday Ops Scan typically runs Friday afternoon; weekend re-runs should
  //  still treat Mon-Fri just completed as TW.)
  let daysToMon;
  if (dow === 0) daysToMon = 6;       // Sun → previous Mon (6 days back)
  else if (dow === 6) daysToMon = 5;  // Sat → previous Mon (5 days back)
  else daysToMon = dow - 1;           // Mon=0, Tue=1, ..., Fri=4

  const twMon = _addEtDays_(_etMidnight_(refKey), -daysToMon);
  const twFri = _addEtDays_(twMon, 4);
  const twEnd = _endOfEtDay_(twFri);

  const lwMon = _addEtDays_(twMon, -7);
  const lwFri = _addEtDays_(lwMon, 4);
  const lwEnd = _endOfEtDay_(lwFri);

  return {
    lw: { start: lwMon, end: lwEnd },
    tw: { start: twMon, end: twEnd }
  };
}

/**
 * Diagnostic: does this raw value look like a UTC-compact Slack timestamp?
 *
 * @param {*} rawValue
 * @returns {boolean}
 */
function isLikelyUtc(rawValue) {
  if (typeof rawValue === 'string') {
    return _UTC_COMPACT_RE_.test(rawValue.trim());
  }
  if (rawValue instanceof Date) {
    // Heuristic: if this Date in ET lands on Sat 1-5 AM or similar wee hours
    // for a "weekday submission", it's almost certainly UTC misinterpreted.
    // We can't tell for sure from the Date alone — leave to source-config.
    return true; // safe default: assume UTC
  }
  return false;
}

/**
 * Diagnostic: scan a sheet column and report what fraction of values
 * look like UTC-compact format. Useful for verifying source assumptions.
 *
 * @param {string} sheetId
 * @param {string} tabName
 * @param {number} columnIndex - 1-based
 * @param {number} [sampleSize] - default 50
 * @returns {Object} { sampled, utcLooking, otherFormats, examples }
 */
function diagnoseTimestampColumn(sheetId, tabName, columnIndex, sampleSize) {
  sampleSize = sampleSize || 50;
  const ss = SpreadsheetApp.openById(sheetId);
  const tab = ss.getSheetByName(tabName);
  if (!tab) throw new Error('diagnoseTimestampColumn: tab "' + tabName + '" not found');
  const lastRow = tab.getLastRow();
  if (lastRow < 2) return { sampled: 0, utcLooking: 0, otherFormats: 0, examples: [] };

  const startRow = Math.max(2, lastRow - sampleSize + 1);
  const numRows = lastRow - startRow + 1;
  const values = tab.getRange(startRow, columnIndex, numRows, 1).getValues();

  let utcLooking = 0;
  let otherFormats = 0;
  const examples = { utc: [], other: [], empty: 0 };

  values.forEach(function(row) {
    const v = row[0];
    if (v === '' || v === null || v === undefined) {
      examples.empty++;
      return;
    }
    if (isLikelyUtc(v)) {
      utcLooking++;
      if (examples.utc.length < 3) examples.utc.push(String(v));
    } else {
      otherFormats++;
      if (examples.other.length < 3) examples.other.push(String(v));
    }
  });

  return {
    sheetId: sheetId,
    tab: tabName,
    column: columnIndex,
    sampled: values.length,
    utcLooking: utcLooking,
    otherFormats: otherFormats,
    emptyCount: examples.empty,
    pctUtc: values.length ? Math.round(100 * utcLooking / (utcLooking + otherFormats || 1)) : 0,
    examples: examples
  };
}

// ════════════════════════════════════════════════════════════════════════════
// INTERNAL: PARSING
// ════════════════════════════════════════════════════════════════════════════

// Matches: "Apr 24, 2026, 11:30:22 PM" with various spacing/punctuation
const _UTC_COMPACT_RE_ = /^([A-Za-z]{3,9})\.?\s+(\d{1,2}),?\s+(\d{4}),?\s+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([AP]M)$/i;

const _MONTH_MAP_ = {
  jan: 0, january: 0,
  feb: 1, february: 1,
  mar: 2, march: 2,
  apr: 3, april: 3,
  may: 4,
  jun: 5, june: 5,
  jul: 6, july: 6,
  aug: 7, august: 7,
  sep: 8, sept: 8, september: 8,
  oct: 9, october: 9,
  nov: 10, november: 10,
  dec: 11, december: 11
};

function _parseTimestampString_(s, sourceTz) {
  // Pre-normalize new Slack workflow format (added May 2026):
  //   "May 1st, 2026 at 1:02 PM EDT" → "May 1, 2026, 1:02 PM"
  // Strip ordinal suffixes from day numbers, replace " at " with ", ",
  // strip trailing timezone label (EDT, EST, PST, etc.)
  s = s.replace(/(\d+)(st|nd|rd|th)\b/gi, "$1");      // 1st → 1, 2nd → 2, 4th → 4
  s = s.replace(/\s+at\s+/i, ", ");                    // " at " → ", "
  s = s.replace(/\s+(EDT|EST|PDT|PST|UTC|GMT|CDT|CST|MDT|MST)\s*$/i, "");  // strip trailing TZ label

  // Try UTC compact first (most common)
  const m = s.match(_UTC_COMPACT_RE_);
  if (m) {
    const monthIdx = _MONTH_MAP_[m[1].toLowerCase().replace('.', '')];
    if (monthIdx === undefined) {
      throw new Error('TimezoneClient: unknown month "' + m[1] + '" in "' + s + '"');
    }
    const day = parseInt(m[2], 10);
    const year = parseInt(m[3], 10);
    let hour = parseInt(m[4], 10);
    const minute = parseInt(m[5], 10);
    const second = m[6] ? parseInt(m[6], 10) : 0;
    const ampm = m[7].toUpperCase();
    if (ampm === 'PM' && hour !== 12) hour += 12;
    if (ampm === 'AM' && hour === 12) hour = 0;

    // Build the date interpreting these wall-clock values as the source timezone
    return _wallClockToUtc_(year, monthIdx, day, hour, minute, second, sourceTz);
  }

  // Fall back to native Date parsing (handles ISO strings)
  const d = new Date(s);
  if (!isNaN(d.getTime())) return d;

  throw new Error('TimezoneClient: unrecognized timestamp format: "' + s + '"');
}

/**
 * Build a UTC Date from wall-clock components in a given source timezone.
 * For UTC source, this is straightforward (Date.UTC).
 * For ET source, we'd need to know the DST state — Apps Script doesn't
 * expose this directly, so we use a round-trip through formatDate.
 */
function _wallClockToUtc_(year, monthIdx, day, hour, minute, second, sourceTz) {
  if (!sourceTz || sourceTz.toUpperCase() === 'UTC') {
    return new Date(Date.UTC(year, monthIdx, day, hour, minute, second));
  }
  // Source is local — interpret these wall-clock values as if they were in sourceTz
  // Strategy: build a UTC date with the same components, then offset by the
  // sourceTz's offset at that wall-clock time.
  const naiveUtc = new Date(Date.UTC(year, monthIdx, day, hour, minute, second));
  // What does naiveUtc look like when displayed in sourceTz?
  const offsetMin = _getTzOffsetMinutes_(naiveUtc, sourceTz);
  // If sourceTz offset is -240 (EDT), we need to ADD 240 minutes to get true UTC
  return new Date(naiveUtc.getTime() - offsetMin * 60000);
}

function _getTzOffsetMinutes_(date, tzName) {
  // Compare the date displayed in target tz vs UTC
  const utcStr = Utilities.formatDate(date, 'UTC', "yyyy-MM-dd'T'HH:mm:ss");
  const tzStr = Utilities.formatDate(date, tzName, "yyyy-MM-dd'T'HH:mm:ss");
  const utcD = new Date(utcStr + 'Z');
  const tzD = new Date(tzStr + 'Z');
  return (tzD.getTime() - utcD.getTime()) / 60000;
}

// ════════════════════════════════════════════════════════════════════════════
// INTERNAL: ET DATE MATH
// ════════════════════════════════════════════════════════════════════════════

function _etMidnight_(yyyymmddOrDate) {
  const key = (yyyymmddOrDate instanceof Date) ? etDayKey(yyyymmddOrDate) : yyyymmddOrDate;
  // Build midnight ET for this calendar day
  // "2026-04-24" + " 00:00:00" interpreted as ET
  const parts = key.split('-');
  return _wallClockToUtc_(
    parseInt(parts[0], 10),
    parseInt(parts[1], 10) - 1,
    parseInt(parts[2], 10),
    0, 0, 0,
    TZ_TARGET
  );
}

function _endOfEtDay_(date) {
  const key = etDayKey(date);
  const parts = key.split('-');
  return _wallClockToUtc_(
    parseInt(parts[0], 10),
    parseInt(parts[1], 10) - 1,
    parseInt(parts[2], 10),
    23, 59, 59,
    TZ_TARGET
  );
}

function _addEtDays_(date, n) {
  // Add n days while preserving the wall-clock time in ET
  // Simplest correct approach: add 24*n hours, then snap to the same wall-clock
  // time on the resulting calendar day (handles DST transitions).
  const naive = new Date(date.getTime() + n * 86400000);
  const key = etDayKey(naive);
  // Get the original wall-clock time
  const origParts = etDayKey(date);
  const origTimeStr = Utilities.formatDate(date, TZ_TARGET, 'HH:mm:ss').split(':');
  const newParts = key.split('-');
  return _wallClockToUtc_(
    parseInt(newParts[0], 10),
    parseInt(newParts[1], 10) - 1,
    parseInt(newParts[2], 10),
    parseInt(origTimeStr[0], 10),
    parseInt(origTimeStr[1], 10),
    parseInt(origTimeStr[2], 10),
    TZ_TARGET
  );
}

// ════════════════════════════════════════════════════════════════════════════
// SOURCE OVERRIDES (TIMEZONE_RULES tab)
// ════════════════════════════════════════════════════════════════════════════

function _resolveSourceTimezone_(sourceHint) {
  if (!sourceHint) return TZ_DEFAULT_SOURCE;
  const rules = _loadTzRules_();
  if (!rules || rules.length === 0) return TZ_DEFAULT_SOURCE;
  const target = String(sourceHint).trim().toLowerCase();
  for (let i = 0; i < rules.length; i++) {
    const key = String(rules[i].source_id || '').trim().toLowerCase();
    if (key === target) {
      return rules[i].source_timezone || TZ_DEFAULT_SOURCE;
    }
  }
  return TZ_DEFAULT_SOURCE;
}

function _loadTzRules_() {
  if (_tzRulesCache !== null) return _tzRulesCache;
  // Tries to read from same Division Config sheet as RosterClient
  if (typeof ROSTER_CONFIG_SHEET_ID === 'undefined' ||
      ROSTER_CONFIG_SHEET_ID === 'PASTE_INHA_DIVISION_CONFIG_SHEET_ID_HERE') {
    _tzRulesCache = [];
    return _tzRulesCache;
  }
  try {
    const ss = SpreadsheetApp.openById(ROSTER_CONFIG_SHEET_ID);
    const tab = ss.getSheetByName(TZ_RULES_TAB);
    if (!tab) {
      _tzRulesCache = [];
      return _tzRulesCache;
    }
    const values = tab.getDataRange().getValues();
    if (values.length < 2) {
      _tzRulesCache = [];
      return _tzRulesCache;
    }
    const headers = values[0].map(function(h) { return String(h).trim(); });
    const rows = [];
    for (let r = 1; r < values.length; r++) {
      const row = {};
      for (let c = 0; c < headers.length; c++) {
        row[headers[c]] = values[r][c];
      }
      if (row.source_id) rows.push(row);
    }
    _tzRulesCache = rows;
  } catch (e) {
    Logger.log('TimezoneClient: could not load TIMEZONE_RULES tab: ' + e.message);
    _tzRulesCache = [];
  }
  return _tzRulesCache;
}

// ════════════════════════════════════════════════════════════════════════════
// SELF-TEST
// ════════════════════════════════════════════════════════════════════════════

function timezoneSelfTest() {
  const log = [];
  log.push('=== TimezoneClient Self-Test ===');
  log.push('Target timezone: ' + TZ_TARGET);
  log.push('Default source timezone: ' + TZ_DEFAULT_SOURCE);
  log.push('');

  const cases = [
    {
      name: 'Friday 7:30 PM EDT submission, stored as Sat UTC',
      input: 'Apr 25, 2026, 3:30:22 AM',
      expectEt: '4/24/2026 11:30 PM',
      note: 'AFTER DST transition (EDT, UTC-4). Wait — 3:30 AM UTC = 11:30 PM EDT prior day.'
    },
    {
      name: 'Friday 7:30 PM EDT submission, more typical',
      input: 'Apr 24, 2026, 11:30:22 PM',
      expectEt: '4/24/2026 7:30 PM',
      note: '11:30 PM UTC same day = 7:30 PM EDT'
    },
    {
      name: 'Pre-DST: Feb 28 8:00 PM EST',
      input: 'Mar 1, 2026, 1:00:00 AM',
      expectEt: '2/28/2026 8:00 PM',
      note: 'BEFORE DST (EST, UTC-5). 1 AM UTC = 8 PM EST prior day.'
    },
    {
      name: 'DST transition day Mar 8 2026',
      input: 'Mar 8, 2026, 4:00:00 PM',
      expectEt: '3/8/2026 12:00 PM',
      note: 'After 2 AM EST → 3 AM EDT switch. Should display as 12 PM EDT.'
    },
    {
      name: 'Native Date object',
      input: new Date('2026-04-24T23:30:00Z'),
      expectEt: '4/24/2026 7:30 PM',
      note: 'Date object in UTC → should display 7:30 PM EDT'
    },
    {
      name: 'ISO string',
      input: '2026-04-24T23:30:00Z',
      expectEt: '4/24/2026 7:30 PM',
      note: 'ISO format'
    },
    {
      name: 'Empty string',
      input: '',
      expectNull: true
    },
    {
      name: 'Null',
      input: null,
      expectNull: true
    }
  ];

  let passed = 0, failed = 0;
  cases.forEach(function(tc) {
    try {
      const result = normalizeTimestamp(tc.input);
      if (tc.expectNull) {
        if (result === null) {
          log.push('PASS [' + tc.name + '] → null');
          passed++;
        } else {
          log.push('FAIL [' + tc.name + '] expected null, got ' + formatEt(result));
          failed++;
        }
        return;
      }
      const display = formatEt(result);
      const ok = display === tc.expectEt;
      log.push((ok ? 'PASS' : 'FAIL') + ' [' + tc.name + ']');
      log.push('       input:    ' + JSON.stringify(tc.input));
      log.push('       expected: ' + tc.expectEt);
      log.push('       got:      ' + display);
      if (tc.note) log.push('       note:     ' + tc.note);
      ok ? passed++ : failed++;
    } catch (e) {
      log.push('ERROR [' + tc.name + ']: ' + e.message);
      failed++;
    }
  });

  log.push('');
  log.push('=== Week Boundary Tests ===');
  // If reference is Fri 4/24/2026, expect:
  //   tw: Mon 4/20 - Fri 4/24
  //   lw: Mon 4/13 - Fri 4/17
  const refFriday = normalizeTimestamp('Apr 24, 2026, 8:00:00 PM');
  const wb = getWeekBoundaries(refFriday);
  log.push('Reference: Fri 4/24/2026 8:00 PM ET (4/25 12:00 AM UTC)');
  log.push('TW start: ' + formatEt(wb.tw.start) + ' (expect 4/20/2026 12:00 AM)');
  log.push('TW end:   ' + formatEt(wb.tw.end) + '   (expect 4/24/2026 11:59 PM)');
  log.push('LW start: ' + formatEt(wb.lw.start) + ' (expect 4/13/2026 12:00 AM)');
  log.push('LW end:   ' + formatEt(wb.lw.end) + '   (expect 4/17/2026 11:59 PM)');

  log.push('');
  log.push('=== isLikelyUtc tests ===');
  const utcSamples = [
    'Apr 24, 2026, 11:30:22 PM',
    'January 1, 2026, 1:00:00 AM',
    'Dec. 5, 2025, 9:45:00 AM'
  ];
  const nonUtcSamples = [
    '4/24/2026 7:30:22 PM',
    '2026-04-24',
    '11:30 PM'
  ];
  utcSamples.forEach(function(s) {
    log.push((isLikelyUtc(s) ? 'PASS' : 'FAIL') + ' isLikelyUtc("' + s + '") expected true');
  });
  nonUtcSamples.forEach(function(s) {
    log.push((!isLikelyUtc(s) ? 'PASS' : 'FAIL') + ' isLikelyUtc("' + s + '") expected false');
  });

  log.push('');
  log.push('=== Summary: ' + passed + ' passed, ' + failed + ' failed ===');
  Logger.log(log.join('\n'));
  return log.join('\n');
}

/**
 * Diagnostic helper: scan all known checkdown sheets and report timestamp formats.
 * Call this once after wiring up RosterClient to confirm UTC assumption holds
 * across all data sources.
 *
 * Usage: edit the SHEETS_TO_DIAGNOSE array below with your actual sheet IDs
 * and timestamp column indices, then run from Apps Script editor.
 */
function diagnoseAllSheets() {
  const SHEETS_TO_DIAGNOSE = [
    // { name: 'Budget Beavers Checkdown', id: 'PASTE_ID', tab: 'Starting 3.26', col: 1 },
    // { name: 'Scarlet Ledgers Checkdown', id: 'PASTE_ID', tab: 'Starting 3.26', col: 1 },
    // ... add all 13 source sheets
  ];

  if (SHEETS_TO_DIAGNOSE.length === 0) {
    Logger.log('diagnoseAllSheets: no sheets configured. Edit the array in TimezoneClient.gs.');
    return;
  }

  const log = ['=== Timestamp Format Diagnostic ===', ''];
  SHEETS_TO_DIAGNOSE.forEach(function(s) {
    try {
      const result = diagnoseTimestampColumn(s.id, s.tab, s.col, 100);
      log.push(s.name + ':');
      log.push('  Sampled: ' + result.sampled);
      log.push('  UTC-looking: ' + result.utcLooking + ' (' + result.pctUtc + '%)');
      log.push('  Other: ' + result.otherFormats);
      log.push('  Empty: ' + result.emptyCount);
      if (result.examples.utc.length) log.push('  UTC examples: ' + result.examples.utc.join(' | '));
      if (result.examples.other.length) log.push('  Other examples: ' + result.examples.other.join(' | '));
      log.push('');
    } catch (e) {
      log.push(s.name + ': ERROR — ' + e.message);
      log.push('');
    }
  });
  Logger.log(log.join('\n'));
  return log.join('\n');
}