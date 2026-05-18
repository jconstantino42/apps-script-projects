/**
 * ═══════════════════════════════════════════════════════════════════════════
 * RosterClient.gs
 * Shared library for reading the INHA Maintenance Division roster.
 * Used by: FridayOpsScan_v5_ROSTER (Judy), KarenOpsScan_v3_ROSTER (Karen),
 *          future TaraOpsScan, Manager Performance Dashboard.
 *
 * Reads from: "INHA Division Config" Google Sheet
 * Tabs consumed: ROSTER, TEAMS_CONFIG, ROLES_CONFIG
 *
 * Version: 1.0
 * Built: 2026-04-30
 * Owner: Judy Gingerich
 * ═══════════════════════════════════════════════════════════════════════════
 *
 * KEY DESIGN PRINCIPLES
 * ---------------------
 * 1. EFFECTIVE-DATED reads: every roster call takes an asOfDate. Historical
 *    runs (e.g. re-running 4/17/2026) see the pre-reorg roster. Current runs
 *    see the post-reorg roster. This is what makes Phase 4 monthly/quarterly
 *    rollups stay accurate forever.
 *
 * 2. CACHED per execution: the sheet is read once per script execution and
 *    cached in memory. Apps Script invocations are short-lived, so this is
 *    safe and fast. No stale-cache concerns.
 *
 * 3. FUZZY name matching: Slack messages mention people by display name,
 *    nickname, or full name inconsistently. resolveName() handles all three
 *    via the name_aliases column.
 *
 * 4. FAIL LOUD: if the config sheet is missing required columns or has
 *    malformed data, throw immediately. Silent fallbacks to hardcoded defaults
 *    is the exact problem this library is replacing.
 *
 * 5. POD-SCOPED: every function takes a managerPod param ("JUDY"|"KAREN"|"TARA").
 *    Judy's script never accidentally pulls Karen's BKs and vice versa.
 */

// ════════════════════════════════════════════════════════════════════════════
// CONFIGURATION
// ════════════════════════════════════════════════════════════════════════════

/** ID of the "INHA Division Config" Google Sheet. SET THIS BEFORE FIRST USE. */
const ROSTER_CONFIG_SHEET_ID = '1CeDu1BSXqUcGK2IMwvSp9IJ1XBk6KqH95h18kqsJMGM';

/** Tab names within the config sheet. */
const ROSTER_TAB = 'ROSTER';
const TEAMS_TAB = 'TEAMS_CONFIG';
const ROLES_TAB = 'ROLES_CONFIG';

/** Column header → required flag. If true, throws when missing. */
const ROSTER_COLUMNS = {
  employee_id:              { required: true },
  legal_name:               { required: true },
  display_name:             { required: true },
  slack_display_name:       { required: false },
  name_aliases:             { required: false },
  email:                    { required: false },
  slack_user_id:            { required: false },
  role:                     { required: true },
  team:                     { required: true },
  pod:                      { required: false },
  manager_pod:              { required: true },
  manager_name:             { required: false },
  tl_responsibilities:      { required: false },
  excluded_from_checkdown:  { required: true },
  effective_start:          { required: false },
  effective_end:            { required: false },
  status:                   { required: true },
  notes:                    { required: false }
};

const TEAMS_COLUMNS = {
  team_id:              { required: true },
  team_name:            { required: true },
  pod:                  { required: false },
  manager_pod:          { required: true },
  manager_name:         { required: false },
  slack_channel_id:     { required: false },
  slack_channel_name:   { required: false },
  checkdown_sheet_id:   { required: false },
  tl_emails:            { required: false },
  active:               { required: true },
  notes:                { required: false }
};

const ROLES_COLUMNS = {
  role:                          { required: true },
  category:                      { required: false },
  submits_1_1s:                  { required: true },
  appears_in_checkdown_count:    { required: true },
  can_pro_face:                  { required: true },
  is_tl:                         { required: true },
  is_manager:                    { required: true },
  description:                   { required: false }
};

// ════════════════════════════════════════════════════════════════════════════
// IN-MEMORY CACHE (per execution)
// ════════════════════════════════════════════════════════════════════════════

let _rosterCache = null;
let _teamsCache = null;
let _rolesCache = null;

/** Force cache reset. Useful in long-running scripts that update the sheet mid-run. */
function clearRosterCache() {
  _rosterCache = null;
  _teamsCache = null;
  _rolesCache = null;
}

// ════════════════════════════════════════════════════════════════════════════
// LOW-LEVEL SHEET LOADING
// ════════════════════════════════════════════════════════════════════════════

/**
 * Load a tab and return as array of objects keyed by header.
 * Validates required columns are present.
 */
function _loadTab_(tabName, columnSpec) {
  if (ROSTER_CONFIG_SHEET_ID === 'PASTE_INHA_DIVISION_CONFIG_SHEET_ID_HERE') {
    throw new Error(
      'RosterClient: ROSTER_CONFIG_SHEET_ID is not set. ' +
      'Open RosterClient.gs and paste the INHA Division Config sheet ID at the top.'
    );
  }

  let ss;
  try {
    ss = SpreadsheetApp.openById(ROSTER_CONFIG_SHEET_ID);
  } catch (e) {
    throw new Error(
      'RosterClient: Cannot open INHA Division Config sheet (ID=' +
      ROSTER_CONFIG_SHEET_ID + '). Check the ID and that the script account ' +
      'has access. Underlying error: ' + e.message
    );
  }

  const tab = ss.getSheetByName(tabName);
  if (!tab) {
    throw new Error(
      'RosterClient: Tab "' + tabName + '" not found in INHA Division Config sheet. ' +
      'Expected tabs: ROSTER, TEAMS_CONFIG, ROLES_CONFIG.'
    );
  }

  const values = tab.getDataRange().getValues();
  if (values.length < 2) {
    throw new Error('RosterClient: Tab "' + tabName + '" has no data rows.');
  }

  const headers = values[0].map(function(h) { return String(h).trim(); });

  // Validate required columns
  const missingRequired = [];
  Object.keys(columnSpec).forEach(function(col) {
    if (columnSpec[col].required && headers.indexOf(col) === -1) {
      missingRequired.push(col);
    }
  });
  if (missingRequired.length > 0) {
    throw new Error(
      'RosterClient: Tab "' + tabName + '" is missing required columns: ' +
      missingRequired.join(', ') + '. Found columns: ' + headers.join(', ')
    );
  }

  const rows = [];
  for (let r = 1; r < values.length; r++) {
    const row = {};
    for (let c = 0; c < headers.length; c++) {
      row[headers[c]] = values[r][c];
    }
    // Skip fully blank rows
    const hasAnyValue = headers.some(function(h) {
      const v = row[h];
      return v !== '' && v !== null && v !== undefined;
    });
    if (hasAnyValue) {
      rows.push(row);
    }
  }

  return rows;
}

function _loadRoster_() {
  if (_rosterCache) return _rosterCache;
  const rows = _loadTab_(ROSTER_TAB, ROSTER_COLUMNS);
  // Normalize types
  rows.forEach(function(row) {
    row.excluded_from_checkdown = _toBool_(row.excluded_from_checkdown);
    row.effective_start = _toDate_(row.effective_start);
    row.effective_end = _toDate_(row.effective_end);
    row.name_aliases_array = _splitAliases_(row.name_aliases);
  });
  _rosterCache = rows;
  return _rosterCache;
}

function _loadTeams_() {
  if (_teamsCache) return _teamsCache;
  const rows = _loadTab_(TEAMS_TAB, TEAMS_COLUMNS);
  rows.forEach(function(row) {
    row.active = _toBool_(row.active);
    row.tl_emails_array = row.tl_emails ?
      String(row.tl_emails).split('|').map(function(s) { return s.trim(); }).filter(Boolean) : [];
  });
  _teamsCache = rows;
  return _teamsCache;
}

function _loadRoles_() {
  if (_rolesCache) return _rolesCache;
  const rows = _loadTab_(ROLES_TAB, ROLES_COLUMNS);
  rows.forEach(function(row) {
    row.submits_1_1s = _toBool_(row.submits_1_1s);
    row.appears_in_checkdown_count = _toBool_(row.appears_in_checkdown_count);
    row.can_pro_face = _toBool_(row.can_pro_face);
    row.is_tl = _toBool_(row.is_tl);
    row.is_manager = _toBool_(row.is_manager);
  });
  _rolesCache = rows;
  return _rolesCache;
}

// ════════════════════════════════════════════════════════════════════════════
// TYPE COERCION HELPERS
// ════════════════════════════════════════════════════════════════════════════

function _toBool_(v) {
  if (v === true || v === false) return v;
  if (v === null || v === undefined || v === '') return false;
  const s = String(v).trim().toUpperCase();
  return s === 'TRUE' || s === 'YES' || s === '1' || s === 'Y';
}

function _toDate_(v) {
  if (!v) return null;
  if (v instanceof Date) return v;
  const s = String(v).trim();
  if (!s) return null;
  const d = new Date(s);
  if (isNaN(d.getTime())) {
    return null; // Invalid date, treat as no boundary
  }
  return d;
}

function _splitAliases_(s) {
  if (!s) return [];
  return String(s).split('|').map(function(a) { return a.trim().toLowerCase(); }).filter(Boolean);
}

/** Normalize a name for matching: lowercase, strip quotes, collapse whitespace. */
function _normalizeName_(s) {
  if (!s) return '';
  return String(s)
    .toLowerCase()
    .replace(/["']/g, '')
    .replace(/[^\w\s.@-]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

/** Is the row active as of this date? */
function _isActiveOn_(row, asOfDate) {
  if (!asOfDate) asOfDate = new Date();
  const start = row.effective_start;
  const end = row.effective_end;

  // Status filter: never include departed-end-dated rows in "active" reads
  // unless the asOfDate falls within their active window.
  if (start && asOfDate < start) return false;
  if (end && asOfDate > end) return false;

  // Status check: only "active" status counts as active.
  // "departed" with effective_end set means they were active until that date.
  // If we made it here, the date window included them, so honor that.
  // The status field is a label, not a hard filter at this point.
  return true;
}

// ════════════════════════════════════════════════════════════════════════════
// PUBLIC API
// ════════════════════════════════════════════════════════════════════════════

/**
 * Get all active roster rows for a manager pod as of a given date.
 *
 * @param {string} managerPod - "JUDY" | "KAREN" | "TARA"
 * @param {Date} asOfDate - Date to check active status against. Defaults to now.
 * @returns {Array<Object>} Array of roster row objects.
 *
 * @example
 *   const judyTeam = getRoster('JUDY', new Date('2026-04-24'));
 *   // Returns roster as it was on 4/24/2026 (pre-reorg)
 */
function getRoster(managerPod, asOfDate) {
  if (!managerPod) throw new Error('getRoster: managerPod is required');
  asOfDate = asOfDate || new Date();
  const all = _loadRoster_();
  return all.filter(function(row) {
    return String(row.manager_pod).toUpperCase() === managerPod.toUpperCase() &&
           _isActiveOn_(row, asOfDate);
  });
}

/**
 * Get team config rows for a manager pod.
 *
 * @param {string} managerPod
 * @param {boolean} activeOnly - default true
 * @returns {Array<Object>}
 */
function getTeams(managerPod, activeOnly) {
  if (activeOnly === undefined) activeOnly = true;
  const all = _loadTeams_();
  return all.filter(function(row) {
    if (managerPod && String(row.manager_pod).toUpperCase() !== managerPod.toUpperCase()) {
      return false;
    }
    if (activeOnly && !row.active) return false;
    return true;
  });
}

/**
 * Get a single team's config by team_id or team_name.
 *
 * @param {string} teamIdOrName
 * @returns {Object|null}
 */
function getTeam(teamIdOrName) {
  if (!teamIdOrName) return null;
  const all = _loadTeams_();
  const target = String(teamIdOrName).trim().toLowerCase();
  for (let i = 0; i < all.length; i++) {
    if (String(all[i].team_id).toLowerCase() === target ||
        String(all[i].team_name).toLowerCase() === target) {
      return all[i];
    }
  }
  return null;
}

/**
 * Get role config flags for a given role.
 *
 * @param {string} role - e.g. "BK", "Sr. BK", "TL-PM"
 * @returns {Object|null}
 */
function getRoleConfig(role) {
  if (!role) return null;
  const all = _loadRoles_();
  const target = String(role).trim().toLowerCase();
  for (let i = 0; i < all.length; i++) {
    if (String(all[i].role).toLowerCase() === target) {
      return all[i];
    }
  }
  return null;
}

/**
 * Get active BKs for a team, EXCLUDING Sr. BKs and others marked
 * excluded_from_checkdown.  This is what feeds team checkdown compliance.
 *
 * @param {string} teamIdOrName
 * @param {Date} asOfDate
 * @returns {Array<Object>}
 */
function getActiveBKs(teamIdOrName, asOfDate) {
  if (!teamIdOrName) throw new Error('getActiveBKs: teamIdOrName is required');
  asOfDate = asOfDate || new Date();
  const team = getTeam(teamIdOrName);
  const teamName = team ? team.team_name : teamIdOrName;
  const all = _loadRoster_();
  return all.filter(function(row) {
    return String(row.team) === String(teamName) &&
           !row.excluded_from_checkdown &&
           _isActiveOn_(row, asOfDate);
  });
}

/**
 * Get active Sr. BKs (or any role excluded from checkdowns) for a team.
 * Used for the "Sr. BK excluded — separate workflow" note.
 *
 * @param {string} teamIdOrName
 * @param {Date} asOfDate
 * @returns {Array<Object>}
 */
function getExcludedFromCheckdown(teamIdOrName, asOfDate) {
  if (!teamIdOrName) throw new Error('getExcludedFromCheckdown: teamIdOrName is required');
  asOfDate = asOfDate || new Date();
  const team = getTeam(teamIdOrName);
  const teamName = team ? team.team_name : teamIdOrName;
  const all = _loadRoster_();
  return all.filter(function(row) {
    return String(row.team) === String(teamName) &&
           row.excluded_from_checkdown &&
           !_isManagerRow_(row) &&
           _isActiveOn_(row, asOfDate);
  });
}

/**
 * Get TLs for a team. Filtered by responsibilities if specified.
 *
 * @param {string} teamIdOrName
 * @param {Date} asOfDate
 * @param {Object} [opts] - { submits_1_1s: true } to filter
 * @returns {Array<Object>}
 */
function getTLs(teamIdOrName, asOfDate, opts) {
  if (!teamIdOrName) throw new Error('getTLs: teamIdOrName is required');
  asOfDate = asOfDate || new Date();
  opts = opts || {};
  const team = getTeam(teamIdOrName);
  const teamName = team ? team.team_name : teamIdOrName;
  const all = _loadRoster_();

  return all.filter(function(row) {
    if (String(row.team) !== String(teamName)) return false;
    if (!_isActiveOn_(row, asOfDate)) return false;

    const roleCfg = getRoleConfig(row.role);
    if (!roleCfg || !roleCfg.is_tl) return false;

    if (opts.submits_1_1s === true) {
      // Either roleCfg.submits_1_1s is true, OR responsibilities mention it
      const respHas = String(row.tl_responsibilities || '').toLowerCase().indexOf('submits_1_1s') !== -1;
      if (!roleCfg.submits_1_1s && !respHas) return false;
    }
    if (opts.submits_1_1s === false) {
      const respHas = String(row.tl_responsibilities || '').toLowerCase().indexOf('submits_1_1s') !== -1;
      if (roleCfg.submits_1_1s || respHas) return false;
    }
    return true;
  });
}

function _isManagerRow_(row) {
  const cfg = getRoleConfig(row.role);
  return cfg && cfg.is_manager;
}

/**
 * Resolve a name from a Slack message (display name, nickname, or full name)
 * to a roster row. Returns null if no match.
 *
 * Matching priority:
 *   1. Exact match on slack_display_name (case-insensitive)
 *   2. Exact match on display_name
 *   3. Exact match on legal_name
 *   4. Exact match on any alias in name_aliases
 *   5. Substring/token match on legal_name parts
 *
 * @param {string} nameFromSlack
 * @param {Date} asOfDate
 * @param {string} [managerPod] - optional pod scope
 * @returns {Object|null}
 */
function resolveName(nameFromSlack, asOfDate, managerPod) {
  if (!nameFromSlack) return null;
  asOfDate = asOfDate || new Date();
  const normTarget = _normalizeName_(nameFromSlack);
  if (!normTarget) return null;

  const candidates = managerPod ? getRoster(managerPod, asOfDate) : _loadRoster_().filter(function(r) {
    return _isActiveOn_(r, asOfDate);
  });

  // Pass 1: exact slack_display_name
  for (let i = 0; i < candidates.length; i++) {
    if (_normalizeName_(candidates[i].slack_display_name) === normTarget) return candidates[i];
  }
  // Pass 2: exact display_name
  for (let i = 0; i < candidates.length; i++) {
    if (_normalizeName_(candidates[i].display_name) === normTarget) return candidates[i];
  }
  // Pass 3: exact legal_name
  for (let i = 0; i < candidates.length; i++) {
    if (_normalizeName_(candidates[i].legal_name) === normTarget) return candidates[i];
  }
  // Pass 4: alias exact match
  for (let i = 0; i < candidates.length; i++) {
    const aliases = candidates[i].name_aliases_array || [];
    for (let j = 0; j < aliases.length; j++) {
      if (aliases[j] === normTarget) return candidates[i];
    }
  }
  // Pass 5: token match against legal_name (handles "Sheryl Catores" matching "Sheryl 'Sheng' Catores")
  for (let i = 0; i < candidates.length; i++) {
    const legalNorm = _normalizeName_(candidates[i].legal_name);
    if (legalNorm.indexOf(normTarget) !== -1 || normTarget.indexOf(legalNorm) !== -1) {
      // Require at least 3 char overlap to avoid silly matches
      if (normTarget.length >= 3 && legalNorm.length >= 3) return candidates[i];
    }
  }
  return null;
}

/**
 * Look up a person by employee_id (stable, never changes).
 *
 * @param {string} employeeId
 * @returns {Object|null}
 */
function getById(employeeId) {
  if (!employeeId) return null;
  const all = _loadRoster_();
  const target = String(employeeId).trim().toUpperCase();
  for (let i = 0; i < all.length; i++) {
    if (String(all[i].employee_id).toUpperCase() === target) return all[i];
  }
  return null;
}

/**
 * Look up by Slack user ID (most reliable when populated).
 *
 * @param {string} slackUserId
 * @returns {Object|null}
 */
function getBySlackUserId(slackUserId) {
  if (!slackUserId) return null;
  const all = _loadRoster_();
  const target = String(slackUserId).trim();
  for (let i = 0; i < all.length; i++) {
    if (String(all[i].slack_user_id).trim() === target) return all[i];
  }
  return null;
}

/**
 * Get the manager record for a pod.
 *
 * @param {string} managerPod
 * @returns {Object|null}
 */
function getManager(managerPod) {
  const all = _loadRoster_();
  for (let i = 0; i < all.length; i++) {
    const cfg = getRoleConfig(all[i].role);
    if (cfg && cfg.is_manager &&
        String(all[i].manager_pod).toUpperCase() === managerPod.toUpperCase()) {
      return all[i];
    }
  }
  return null;
}

/**
 * For TL email routing: get the email list to send a team's weekly report to.
 *
 * @param {string} teamIdOrName
 * @returns {Array<string>}
 */
function getTeamTLEmails(teamIdOrName) {
  const team = getTeam(teamIdOrName);
  if (!team) return [];
  // Prefer team config tl_emails (explicit, ordered)
  if (team.tl_emails_array && team.tl_emails_array.length > 0) {
    return team.tl_emails_array;
  }
  // Fall back to roster lookup
  const tls = getTLs(teamIdOrName, new Date());
  return tls.map(function(t) { return t.email; }).filter(Boolean);
}

// ════════════════════════════════════════════════════════════════════════════
// SELF-TEST / VALIDATION
// ════════════════════════════════════════════════════════════════════════════

/**
 * Run a self-test against the loaded roster. Logs to Apps Script execution log.
 * Call this manually after updating ROSTER_CONFIG_SHEET_ID.
 */
function rosterSelfTest() {
  const log = [];
  try {
    log.push('=== RosterClient Self-Test ===');
    log.push('Sheet ID: ' + ROSTER_CONFIG_SHEET_ID);

    const roster = _loadRoster_();
    const teams = _loadTeams_();
    const roles = _loadRoles_();
    log.push('ROSTER rows: ' + roster.length);
    log.push('TEAMS_CONFIG rows: ' + teams.length);
    log.push('ROLES_CONFIG rows: ' + roles.length);

    // Pod counts
    const judyAll = getRoster('JUDY');
    const karenAll = getRoster('KAREN');
    const taraAll = getRoster('TARA');
    log.push('Active by pod (today): JUDY=' + judyAll.length +
             ', KAREN=' + karenAll.length + ', TARA=' + taraAll.length);

    // Effective-date sanity: pre-reorg
    const preReorg = new Date('2026-04-20');
    const judyPre = getRoster('JUDY', preReorg);
    log.push('JUDY pod on 2026-04-20: ' + judyPre.length +
             ' (should include Nuah, Ruth-on-BB, Jared-on-SL)');

    // Effective-date sanity: post-reorg
    const postReorg = new Date('2026-05-01');
    const judyPost = getRoster('JUDY', postReorg);
    log.push('JUDY pod on 2026-05-01: ' + judyPost.length +
             ' (should exclude Nuah, Ruth-on-BB, Jared)');

    // Karen gains Jared post-reorg
    const karenPost = getRoster('KAREN', postReorg);
    const karenHasJared = karenPost.some(function(r) { return String(r.legal_name).indexOf('Jared') !== -1; });
    log.push('KAREN has Jared post-reorg: ' + karenHasJared + ' (expected true)');

    // Name resolution tests
    const testNames = [
      { input: 'Sheng',       expectContains: 'Sheryl' },
      { input: 'Kai',         expectContains: 'Meca' },
      { input: 'Jun',         expectContains: 'Romulo' },
      { input: 'Mica',        expectContains: 'Michaela' },
      { input: 'Rue',         expectContains: 'Caron' },
      { input: 'Yel',         expectContains: 'Jan' }
    ];
    testNames.forEach(function(t) {
      const r = resolveName(t.input);
      const ok = r && String(r.legal_name).indexOf(t.expectContains) !== -1;
      log.push('resolveName("' + t.input + '") → ' +
               (r ? r.legal_name : 'null') + ' [' + (ok ? 'PASS' : 'FAIL') + ']');
    });

    // Raye disambiguation: should resolve to Raye Marifosque (Judy)
    // and Caron's "Rue" alias should NOT collide
    const rayeR = resolveName('Raye');
    const rueR = resolveName('Rue');
    log.push('Raye → ' + (rayeR ? rayeR.legal_name + ' (' + rayeR.manager_pod + ')' : 'null'));
    log.push('Rue → ' + (rueR ? rueR.legal_name + ' (' + rueR.manager_pod + ')' : 'null'));

    // Team lookups
    const bbTLs = getTLs('Budget Beavers', postReorg);
    log.push('Budget Beavers TLs (post-reorg): ' + bbTLs.map(function(t) { return t.display_name; }).join(', '));

    const bbBKs = getActiveBKs('Budget Beavers', postReorg);
    log.push('Budget Beavers active BKs (post-reorg): ' + bbBKs.length +
             ' [' + bbBKs.map(function(b) { return b.display_name; }).join(', ') + ']');

    const vvBKs = getActiveBKs('Variance Vigilantes', postReorg);
    log.push('Variance Vigilantes active BKs (post-reorg): ' + vvBKs.length +
             ' (expected 7: original 5 + Ruth + Izhar)');

    log.push('=== Self-Test Complete ===');
  } catch (e) {
    log.push('SELF-TEST ERROR: ' + e.message);
    log.push(e.stack);
  }
  Logger.log(log.join('\n'));
  return log.join('\n');
}