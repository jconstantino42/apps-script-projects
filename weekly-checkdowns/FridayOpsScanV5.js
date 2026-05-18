// ════════════════════════════════════════════════════════════════════════════════
// FRIDAY OPS SCAN v5 — ROSTER-DRIVEN
// HousecallPro · INHA Maintenance Bookkeeping
// Manager: Judy Gingerich
// Built: 2026-05-04
// ════════════════════════════════════════════════════════════════════════════════
//
// WHAT THIS FILE IS
// -----------------
// v5 is an ADDITIVE layer on top of v4.1_TZ. The v4.1_TZ file stays as-is.
// This file adds:
//   - Roster-driven team config (reads Division Config sheet at runtime)
//   - New tech ticket source (Tech Ops Hub v8 — Dashboard tab)
//   - "Claimed by manager" filter on the Manager Dashboard tile
//   - Per-team tech ticket display with Org ID, Pro/Account, Status, Time-to-Claim
//   - Co-TL handling for Budget Ledger (PM + BA pattern)
//   - Shadow mode for safe testing without touching master sheet
//
// HOW TO DEPLOY
// -------------
// 1. In Apps Script, click + next to "Files" → Script
// 2. Name it: FridayOpsScanV5
// 3. Paste this entire file
// 4. Save (Ctrl+S)
// 5. Make sure RosterClient.gs and TimezoneClient.gs are also in the project
//    (they should already be there from v4.1_TZ)
// 6. Open the spreadsheet → 📋 Ops Scan menu → look for new v5 items
// 7. FIRST RUN: click "🔬 Verify v5 Roster Loading" — confirms roster reads correctly
// 8. SECOND: click "🆕 Create v5 Shadow Workbook" — creates a test workbook
//    Copy the workbook ID from the alert and paste into V5_CONFIG.SHADOW_WORKBOOK_ID below
// 9. Save the script again
// 10. Click "▶ Run v5 Scan (Shadow)" — writes to test workbook, doesn't touch master
// 11. Review test workbook output. If it looks right, set V5_CONFIG.SHADOW_MODE = false
// 12. Run again — now writes to master sheet and creates Gmail drafts
//
// HOW TO ROLL BACK
// ----------------
// If anything goes wrong, just delete this file (FridayOpsScanV5) from Apps Script.
// v4.1_TZ keeps working unchanged. No data loss, no Master sheet damage.
//
// ════════════════════════════════════════════════════════════════════════════════


// ════════════════════════════════════════════════════════════════════════════
// V5 CONFIG — additions to the existing v4 CONFIG object
// ════════════════════════════════════════════════════════════════════════════
//
// IMPORTANT: This block runs at script load time and AUGMENTS the existing
// CONFIG object from v4.1_TZ. The v4 CONFIG.TEAMS hardcoded values stay there
// but get overwritten by v5InitFromRoster() at scan start.

(function v5ConfigInit() {
  if (typeof CONFIG === 'undefined') {
    throw new Error('v5: v4.1_TZ CONFIG not found. Make sure the v4.1_TZ file is also in this Apps Script project.');
  }

  // Manager pod identifier — drives roster filtering
  CONFIG.MANAGER_POD = 'JUDY';

  // Email behavior — v5 default is DRAFTS ONLY (safe).
  // Flip to true ONLY when you want emails to auto-send on scan completion.
  // v4 may have set this true; v5 overrides to false for safety during rollout.
  CONFIG.AUTO_SEND_EMAILS = false;

  // Preview mode: when true, shadow runs ALSO create email drafts so you can review.
  // Drafts get a [v5 SHADOW PREVIEW] subject prefix to make them clearly identifiable.
  // Set to false once you've verified email content looks correct.
  CONFIG.PREVIEW_EMAILS_IN_SHADOW = true;

  // Division Config sheet (set ROSTER_CONFIG_SHEET_ID const in RosterClient.gs to this same ID)
  CONFIG.ROSTER_CONFIG_SHEET_ID = '1CeDu1BSXqUcGK2IMwvSp9IJ1XBk6KqH95h18kqsJMGM';

  // SHADOW MODE — when true, v5 writes to test workbook, NOT master sheet, and skips emails.
  // Flip to false ONLY after you've verified shadow output is correct.
  CONFIG.SHADOW_MODE = false;

  // Test workbook ID — set after running v5CreateShadowWorkbook
  // Judy's shadow workbook ID — baked in so you don't have to re-paste after each replace.
  // If you ever need to switch shadow workbooks, just change the string below.
  // (Karen will use her own shadow ID when v5 is replicated to her pod.)
  CONFIG.SHADOW_WORKBOOK_ID = '15DYCaa9alymaMEJ8Xgs5EzZoh3oume4lti8B8uet_Tw';

  // Tech Ops Hub v8 — new tech ticket source
  CONFIG.SOURCE_SHEETS.TECH_TICKETS_V8 = '1rDjeol025wAlPEVvsUVRldX9-_UcHIclcRl6JPCqaH8';
  CONFIG.SOURCE_GIDS.TECH_TICKETS_V8   = 504068603;

  // Tech Ops Hub v8 column mapping (1-based)
  CONFIG.COLS.TECH_V8 = {
    submittedTs: 1,    // Submitted (UTC)
    reporter:    3,    // Reporter (@handle format)
    proAccount:  4,    // Pro/Account
    orgId:       5,    // Org ID
    status:      7,    // Status (canonical)
    blocker:     13,   // Blocker?
    issue:       37,   // Describe the Issue
    claimedBy:   46,   // Claimed By (e.g. "@Judy Gingerich")
    claimedAt:   47,   // Claimed At
  };

  Logger.log('v5 CONFIG additions loaded. Pod=' + CONFIG.MANAGER_POD +
    ', SHADOW_MODE=' + CONFIG.SHADOW_MODE);
})();


// ════════════════════════════════════════════════════════════════════════════
// v5 ROSTER LOADER — Phase 1
// Replaces hardcoded CONFIG.TEAMS with runtime read from Division Config sheet
// Produces output structurally identical to v4 CONFIG.TEAMS so the rest of
// the script (compileCheckdowns, compile1on1s, etc.) needs zero changes.
// ════════════════════════════════════════════════════════════════════════════

/**
 * Load CONFIG.TEAMS for the current manager pod from the Division Config sheet.
 * Returns an object with the same shape as v4's hardcoded CONFIG.TEAMS:
 *   {
 *     TEAM_KEY: {
 *       name, tlName, tlEmail, ccEmail, baTlName,
 *       bks: [...], bkAliases: {...}, srBkAliases: {...},
 *       srBk, checkdownKey, teamNameVariants: [...],
 *       pmTlStartDate, previousPmTl, previousPmTlHandle,  // optional
 *       tlSubmitAliases: [...],                            // optional
 *     }
 *   }
 *
 * @param {string} managerPod - 'JUDY' | 'KAREN' | 'TARA'
 * @param {Date} asOfDate - effective date (default: today, snapshot mode)
 * @returns {Object} CONFIG.TEAMS-compatible object
 */
function loadTeamsFromRoster_(managerPod, asOfDate) {
  asOfDate = asOfDate || new Date();
  if (!managerPod) throw new Error('loadTeamsFromRoster_: managerPod is required');

  // Pull all teams active for this pod
  const teamRows = getTeams(managerPod, true);
  if (!teamRows || teamRows.length === 0) {
    throw new Error('loadTeamsFromRoster_: no active teams found for pod ' + managerPod +
      '. Check Division Config sheet TEAMS_CONFIG tab.');
  }

  Logger.log('loadTeamsFromRoster_: building CONFIG.TEAMS for pod ' + managerPod +
    ' as of ' + asOfDate.toDateString() + ' — ' + teamRows.length + ' teams found');

  const result = {};

  teamRows.forEach(function(teamRow) {
    const teamId   = String(teamRow.team_id   || '').trim();
    const teamName = String(teamRow.team_name || '').trim();
    if (!teamId || !teamName) {
      Logger.log('loadTeamsFromRoster_: skipping team row with missing team_id or team_name');
      return;
    }

    // Get TLs for this team
    const tls = getTLs(teamName, asOfDate);
    let pmTl = null, baTl = null;
    tls.forEach(function(tl) {
      const role = String(tl.role || '').toLowerCase();
      if (role.indexOf('pm') !== -1 || role === 'tl-pm' || role === 'tl pm') pmTl = tl;
      else if (role.indexOf('ba') !== -1 || role === 'tl-ba' || role === 'tl ba') baTl = tl;
      else if (!pmTl) pmTl = tl;  // single TL teams: first TL is PM by default
    });

    if (!pmTl) {
      Logger.log('loadTeamsFromRoster_: WARNING — no PM TL found for ' + teamName);
    }

    // Get BKs (excluding Sr.BKs / others marked excluded_from_checkdown)
    const bkRows = getActiveBKs(teamName, asOfDate);
    const bks = bkRows.map(function(r) { return String(r.display_name || r.legal_name || '').trim(); }).filter(Boolean);

    // Build aliases map: { 'sheng' => 'Sheng Domingo-Catores', ... }
    const bkAliases = {};
    bkRows.forEach(function(r) {
      const canonical = String(r.display_name || r.legal_name || '').trim();
      if (!canonical) return;
      // FIX: also add slack_display_name as an automatic alias.
      // Without this, BKs whose Slack handle differs from display_name (e.g. AJ → arianne.marinay)
      // never match because the Slack message says "Daily Check Down for @arianne.marinay"
      // but the BK in team.bks is "AJ".
      const slackName = String(r.slack_display_name || '').trim().toLowerCase();
      if (slackName) {
        bkAliases[slackName] = canonical;
        // Also add tokenized version (firstname lastname) so token-based matching works.
        // arianne.marinay → "arianne marinay" → tokens "arianne" and "marinay"
        const tokenized = slackName.replace(/[._-]/g, ' ').trim();
        if (tokenized && tokenized !== slackName) {
          bkAliases[tokenized] = canonical;
        }
        // For multi-token slack names, also add each individual token so
        // "@arianne" alone would match (since arianne is unique enough).
        const tokens = tokenized.split(/\s+/).filter(function(t) { return t.length > 2; });
        tokens.forEach(function(t) { if (t) bkAliases[t] = canonical; });
      }
      const aliasList = r.name_aliases_array || [];
      aliasList.forEach(function(alias) {
        const a = String(alias || '').trim().toLowerCase();
        if (a) bkAliases[a] = canonical;
      });
    });

    // Get Sr.BK (if any) — excluded_from_checkdown roster member
    // CRITICAL: filter out TLs from this list. BA TLs may be marked excluded_from_checkdown
    // (since they don't submit checkdowns) but they're NOT Sr.BKs.
    const allExcludedRows = getExcludedFromCheckdown(teamName, asOfDate);
    const excludedRows = allExcludedRows.filter(function(r) {
      const role = String(r.role || '').toLowerCase();
      // Exclude any TL role: TL-PM, TL-BA, TL, TL PM, TL BA, etc.
      const isTl = role.indexOf('tl') !== -1;
      return !isTl;
    });
    let srBk = null;
    const srBkAliases = {};
    if (excludedRows.length > 0) {
      // Take first Sr.BK (teams typically have 0 or 1)
      srBk = String(excludedRows[0].display_name || excludedRows[0].legal_name || '').trim();
      if (excludedRows.length > 1) {
        Logger.log('loadTeamsFromRoster_: NOTE — ' + teamName + ' has ' + excludedRows.length +
          ' excluded non-TL members; using first (' + srBk + ')');
      }
      // Build Sr.BK aliases
      excludedRows.forEach(function(r) {
        const canonical = String(r.display_name || r.legal_name || '').trim();
        if (canonical !== srBk) return;
        // FIX: also add slack_display_name (same fix as regular BKs above)
        const slackName = String(r.slack_display_name || '').trim().toLowerCase();
        if (slackName) {
          srBkAliases[slackName] = canonical;
          const tokenized = slackName.replace(/[._-]/g, ' ').trim();
          if (tokenized && tokenized !== slackName) srBkAliases[tokenized] = canonical;
          const tokens = tokenized.split(/\s+/).filter(function(t) { return t.length > 2; });
          tokens.forEach(function(t) { if (t) srBkAliases[t] = canonical; });
        }
        const aliasList = r.name_aliases_array || [];
        aliasList.forEach(function(alias) {
          const a = String(alias || '').trim().toLowerCase();
          if (a) srBkAliases[a] = canonical;
        });
      });
    }

    // Build team name variants from team_name_variants column or default
    const teamNameVariants = (teamRow.team_name_variants && teamRow.team_name_variants.length > 0)
      ? teamRow.team_name_variants.map(function(v) { return String(v).toLowerCase(); })
      : [teamName.toLowerCase()];

    // Build the v4-compatible team object
    const teamObj = {
      name:              teamName,
      tlName:            pmTl ? String(pmTl.display_name || pmTl.legal_name || '').trim() : null,
      tlEmail:           pmTl ? String(pmTl.email || '').trim() : null,
      ccEmail:           baTl ? String(baTl.email || '').trim() : null,
      baTlName:          baTl ? String(baTl.display_name || baTl.legal_name || '').trim() : null,
      bks:               bks,
      bkAliases:         bkAliases,
      srBkAliases:       Object.keys(srBkAliases).length > 0 ? srBkAliases : undefined,
      srBk:              srBk,
      // checkdownKey: explicit checkdown_key column wins; otherwise default to <team_id>_CHECKDOWN
      // (matches v4's naming convention so SOURCE_SHEETS lookup works)
      checkdownKey:      String(teamRow.checkdown_key || (teamId + '_CHECKDOWN')).trim(),
      teamNameVariants:  teamNameVariants,
    };

    // Add optional fields if present in TEAMS_CONFIG row
    if (teamRow.pm_tl_start_date) {
      teamObj.pmTlStartDate     = teamRow.pm_tl_start_date;
      teamObj.previousPmTl      = teamRow.previous_pm_tl || null;
      teamObj.previousPmTlHandle = teamRow.previous_pm_tl_handle || null;
    }
    if (teamRow.tl_submit_aliases && teamRow.tl_submit_aliases.length > 0) {
      teamObj.tlSubmitAliases = teamRow.tl_submit_aliases;
    }
    if (teamRow.extra_old_tabs && teamRow.extra_old_tabs.length > 0) {
      teamObj.extraOldTabs = teamRow.extra_old_tabs;
    }

    // Use team_id as the CONFIG.TEAMS key (e.g. 'BUDGET_LEDGER', 'RED_DEBT')
    result[teamId] = teamObj;

    Logger.log('  ' + teamId + ' (' + teamName + '): TL=' + teamObj.tlName +
      (teamObj.baTlName ? ', BA=' + teamObj.baTlName : '') +
      ', ' + bks.length + ' BKs' + (srBk ? ', Sr.BK=' + srBk : ''));
  });

  return result;
}

/**
 * Build CONFIG.SOURCE_SHEETS and CONFIG.SOURCE_GIDS entries for the
 * checkdown sheets dynamically from TEAMS_CONFIG.
 *
 * Returns: {
 *   sources: { [checkdown_key]: sheet_id },
 *   gids:    { [checkdown_key]: { old, new, cutoverDate, oldCols, newCols, extraOldTabs? } }
 * }
 *
 * Falls back to v4 hardcoded values for non-checkdown sources (BIZSOL, HIST, etc.)
 * — those don't change between pods.
 */
function loadCheckdownSourcesFromRoster_(managerPod) {
  // Load BOTH active and inactive teams — historical data from dissolved teams
  // (e.g. SL after merge) is needed for cross-sheet stitching of BKs who moved.
  const teams = getTeams(managerPod, false);  // false = include inactive
  const sources = {};
  const gids = {};

  teams.forEach(function(team) {
    // checkdown_key explicit column wins; otherwise use team_id + '_CHECKDOWN'
    // (matches v4 naming convention)
    const key = String(team.checkdown_key || (team.team_id + '_CHECKDOWN') || '').trim();
    if (!key || key === '_CHECKDOWN') return;  // no team_id either — skip
    if (team.checkdown_sheet_id) {
      sources[key] = String(team.checkdown_sheet_id).trim();
    }
    // Build GID config — match v4's dual-tab structure
    const gidConfig = {
      old:         team.checkdown_old_tab || 'Form Responses',
      new:         team.checkdown_new_tab || 'Starting 3.26',
      cutoverDate: team.checkdown_cutover_date || new Date(2026, 2, 26),
      oldCols:     { submittedBy: team.old_submitted_by_col || 8, timestamp: team.old_timestamp_col || 9 },
      newCols:     { submittedBy: team.new_submitted_by_col || 9, timestamp: team.new_timestamp_col || 10 },
    };
    if (team.extra_old_tabs && team.extra_old_tabs.length > 0) {
      gidConfig.extraOldTabs = team.extra_old_tabs;
    }
    gids[key] = gidConfig;
  });

  return { sources: sources, gids: gids };
}

/**
 * Get the list of all TLs across all teams for this pod.
 * Used for ALL_TL_NAMES, BA_TL_NAMES, ASSIGNMENT_TL_NAMES.
 */
function loadTlNamesFromRoster_(managerPod, asOfDate) {
  asOfDate = asOfDate || new Date();
  const teams = getTeams(managerPod, true);
  const all = [], ba = [], assignment = [];

  teams.forEach(function(team) {
    const tls = getTLs(team.team_name, asOfDate);
    tls.forEach(function(tl) {
      const name = String(tl.display_name || tl.legal_name || '').trim();
      if (!name) return;
      const role = String(tl.role || '').toLowerCase();
      if (all.indexOf(name) === -1) all.push(name);
      if (role.indexOf('ba') !== -1 && ba.indexOf(name) === -1) ba.push(name);
      if (assignment.indexOf(name) === -1) assignment.push(name);
    });
  });

  return { all: all, ba: ba, assignment: assignment };
}

/**
 * Get the manager's display name and email for the pod.
 * Used for email "From" field, BCC list, "claimed by me" filter on dashboard.
 */
function loadManagerProfileFromRoster_(managerPod) {
  const mgr = getManager(managerPod);
  if (!mgr) {
    throw new Error('loadManagerProfileFromRoster_: no manager found for pod ' + managerPod +
      '. Check Division Config sheet — should have role=Manager row for this pod.');
  }
  // Use LEGAL NAME for Claimed By match (Tech Ops Hub uses full names like "@Judy Gingerich")
  // display_name might be just "Judy" which won't match
  const matchName = String(mgr.legal_name || mgr.display_name || '').trim();
  const displayName = String(mgr.display_name || mgr.legal_name || '').trim();

  // Tech Ops Hub stores Claimed By in different formats per person:
  //   Judy → "@Judy Gingerich"  (full name)
  //   Karen → "@Karen"          (first name only)
  // The roster supports an override column `claimed_by_tag` for cases like Karen's.
  // If set, use it verbatim. Otherwise default to "@<legal_name>".
  const claimedByOverride = String(mgr.claimed_by_tag || '').trim();
  const claimedByMatch = claimedByOverride || ('@' + matchName);

  return {
    name:           displayName,
    email:          String(mgr.email || '').trim(),
    claimedByMatch: claimedByMatch,
    pod:            managerPod,
  };
}
// ════════════════════════════════════════════════════════════════════════════
// v5 TECH TICKETS — Phase 2
// Swap source from old TECH_TICKETS sheet to Tech Ops Hub v8 (Dashboard tab)
// Adds columns: Org ID, Pro/Account, Status, Claimed By, Claimed At
// Computes: time-to-claim hours per ticket
// Two display surfaces with different filter rules:
//   1. Manager Dashboard tile = filter by Claimed By = "@<Manager Name>"
//   2. TL emails = filter by Reporter matching team's BKs
// ════════════════════════════════════════════════════════════════════════════

// New CONFIG entries — these will be merged into the v5 CONFIG block:
//
//   SOURCE_SHEETS.TECH_TICKETS_V8: '1rDjeol025wAlPEVvsUVRldX9-_UcHIclcRl6JPCqaH8',
//   SOURCE_GIDS.TECH_TICKETS_V8:   504068603,
//
//   COLS.TECH_V8: {
//     submittedTs: 1,    // Submitted (UTC)
//     reporter:    3,    // Reporter (@handle format)
//     proAccount:  4,    // Pro/Account
//     orgId:       5,    // Org ID
//     status:      7,    // Status (canonical)
//     blocker:     13,   // Blocker?
//     issue:       37,   // Describe the Issue
//     claimedBy:   46,   // Claimed By (e.g. "@Judy Gingerich")
//     claimedAt:   47,   // Claimed At
//   },

/**
 * Compile tech tickets from Tech Ops Hub v8 for the current scan window.
 *
 * Returns an array of ticket objects with fields:
 *   timestamp     - Submitted (UTC) as Date
 *   reporter      - @handle string
 *   proAccount    - Pro/Account name
 *   orgId         - Org ID
 *   status        - Status string
 *   blocker       - Blocker? string
 *   issue         - Describe the Issue (truncated for display)
 *   claimedBy     - Claimed By string (e.g. "@Judy Gingerich") or empty
 *   claimedAt     - Claim timestamp as Date or null
 *   timeToClaimHrs - hours between submission and claim, or null if unclaimed
 *   ageHrs         - hours since submission (for "unclaimed Xh" display)
 *   handled        - boolean (true if claimed)
 */
function compileTechTicketsV5(ranges) {
  const { lwStart, twEnd } = ranges;
  const c = CONFIG.COLS.TECH_V8;
  const rows = getRows('TECH_TICKETS_V8');

  const now = new Date();

  return rows
    .filter(function(r) {
      const ts = normalizeTs_(col(r, c.submittedTs));
      return inRange(ts, lwStart, twEnd);
    })
    .map(function(r) {
      const submittedTs = normalizeTs_(col(r, c.submittedTs));
      const claimedAt   = normalizeTs_(col(r, c.claimedAt));
      const claimedBy   = String(col(r, c.claimedBy) || '').trim();
      const handled     = !!claimedBy;

      // fullyClosed = literally has "Closed" in Status (e.g., "Closed — Resolved", "Closed — Not a Tech Issue")
      // This is DIFFERENT from "handled" which just means someone claimed it.
      // Per Judy's clarification: most "claimed" tickets are still in progress, not actually closed.
      const status = String(col(r, c.status) || '');
      const fullyClosed = /\bclosed\b/i.test(status);

      let timeToClaimHrs = null;
      if (handled && claimedAt && submittedTs) {
        const sub = submittedTs instanceof Date ? submittedTs : new Date(submittedTs);
        const cla = claimedAt   instanceof Date ? claimedAt   : new Date(claimedAt);
        if (!isNaN(sub.getTime()) && !isNaN(cla.getTime())) {
          timeToClaimHrs = (cla - sub) / 3600000;
          if (timeToClaimHrs < 0) timeToClaimHrs = null;  // data error
        }
      }

      let ageHrs = null;
      if (submittedTs) {
        const sub = submittedTs instanceof Date ? submittedTs : new Date(submittedTs);
        if (!isNaN(sub.getTime())) {
          ageHrs = (now - sub) / 3600000;
        }
      }

      // Derive sourceTeam by matching reporter against all teams in CONFIG.TEAMS
      // (across all pods so we can label tickets I claimed from other pods too)
      let sourceTeam = '';
      if (CONFIG.TEAMS) {
        for (const teamKey in CONFIG.TEAMS) {
          const team = CONFIG.TEAMS[teamKey];
          if (strictReporterMatch_(String(col(r, c.reporter) || ''), team)) {
            sourceTeam = team.name;
            break;
          }
        }
      }
      // For tickets reported by people NOT on my pod (e.g. Karen's team members),
      // sourceTeam stays empty — that's correct. We could enrich later by reading
      // the org-wide roster, but keep simple for now.

      return {
        timestamp:      submittedTs,
        reporter:       String(col(r, c.reporter) || ''),
        proAccount:     String(col(r, c.proAccount) || ''),
        orgId:          String(col(r, c.orgId) || ''),
        status:         status,
        blocker:        String(col(r, c.blocker) || ''),
        issue:          String(col(r, c.issue) || ''),
        claimedBy:      claimedBy,
        claimedAt:      claimedAt,
        timeToClaimHrs: timeToClaimHrs,
        ageHrs:         ageHrs,
        handled:        handled,         // claimed by someone (any TL/manager)
        fullyClosed:    fullyClosed,      // status literally contains "Closed"
        sourceTeam:     sourceTeam,
      };
    });
}

/**
 * Filter tickets to those CLAIMED BY this manager.
 * Used for the Manager Performance Dashboard "TECH TICKETS" tile.
 *
 * Matches against the manager's "@Display Name" format from the Claimed By column.
 * Example: managerProfile.claimedByMatch = "@Judy Gingerich"
 *
 * @param {Array} tickets - all tickets from compileTechTicketsV5
 * @param {Object} managerProfile - from loadManagerProfileFromRoster_
 * @returns {Array} filtered tickets
 */
function filterTicketsClaimedByManager(tickets, managerProfile) {
  if (!managerProfile || !managerProfile.claimedByMatch) return [];
  const target = String(managerProfile.claimedByMatch).trim().toLowerCase();
  return tickets.filter(function(t) {
    return t.handled && String(t.claimedBy).trim().toLowerCase() === target;
  });
}

/**
 * Filter tickets to those REPORTED BY a member of the given team.
 * Used for per-team TL emails — shows all tickets the team submitted regardless of who claimed.
 *
 * Uses existing matchBk() logic against the team's BK roster.
 *
 * @param {Array} tickets - all tickets from compileTechTicketsV5
 * @param {Object} team   - team object from CONFIG.TEAMS
 * @returns {Array} filtered tickets
 */
function filterTicketsByTeamReporter(tickets, team) {
  if (!team) return [];
  return tickets.filter(function(t) {
    return strictReporterMatch_(t.reporter, team);
  });
}

/**
 * STRICT reporter matching for tech tickets.
 * Avoids the false-positive bug where "jay" (from BK Jay) matches "divyanshi.vijaywargiy".
 *
 * Strategy (in priority order):
 *   1. Exact handle/email match (vash.estabaya, vash.estabaya@housecallpro.com)
 *   2. Exact name match (Vash Estabaya, vash estabaya)
 *   3. Exact alias from bkAliases (whole-token match, NOT substring)
 *   4. Whole-name token match (e.g. reporter "vash.estabaya@..." matches BK "Vash Estabaya"
 *      because "vash" and "estabaya" are BOTH present as discrete tokens)
 *
 * NEVER matches based on a single short token appearing as a substring inside another word.
 */
function strictReporterMatch_(reporter, team) {
  if (!reporter || !team || !team.bks) return false;

  // Normalize reporter: strip @, lowercase, replace dots/dashes with spaces, collapse whitespace
  const norm = String(reporter).toLowerCase()
    .replace(/^@/, '')
    .replace(/@.*$/, '')         // strip email domain
    .replace(/[._-]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!norm) return false;

  // Tokenize reporter into discrete words
  const reporterTokens = norm.split(' ').filter(function(t) { return t.length > 0; });
  if (reporterTokens.length === 0) return false;
  const reporterTokenSet = {};
  reporterTokens.forEach(function(t) { reporterTokenSet[t] = true; });

  // Check each BK
  for (var i = 0; i < team.bks.length; i++) {
    var bkName = team.bks[i];
    var bkNorm = String(bkName).toLowerCase()
      .replace(/[._-]/g, ' ')
      .replace(/['"]/g, '')        // strip quotes from nicknames like "Sheng"
      .replace(/\s+/g, ' ')
      .trim();
    var bkTokens = bkNorm.split(' ').filter(function(t) { return t.length > 0; });
    if (bkTokens.length === 0) continue;

    // Whole-string match
    if (norm === bkNorm) return true;

    // ALL BK tokens must appear as DISCRETE tokens in reporter (whole-word match)
    // This handles "vash.estabaya@..." → "vash estabaya" matching "Vash Estabaya"
    var allTokensPresent = bkTokens.every(function(bkTok) {
      return reporterTokenSet[bkTok] === true;
    });
    if (allTokensPresent) return true;
  }

  // Check aliases as whole-token match too
  if (team.bkAliases) {
    var aliases = Object.keys(team.bkAliases);
    for (var j = 0; j < aliases.length; j++) {
      var alias = aliases[j].toLowerCase();
      // Alias must match a complete reporter token, not be a substring inside one
      if (reporterTokenSet[alias] === true) return team.bkAliases[aliases[j]];
    }
  }

  return false;
}

/**
 * Format the time-to-claim value for display.
 * Returns:
 *   "1.2h"             — claimed within 24h, decimal hours
 *   "18h"              — claimed >= 24h ago but expressed in hours
 *   "(unclaimed 18h)"  — never claimed, with current age
 *   ""                 — no data
 */
function fmtTimeToClaim(ticket) {
  if (ticket.handled && ticket.timeToClaimHrs !== null) {
    const h = ticket.timeToClaimHrs;
    if (h < 24) return h.toFixed(1) + 'h';
    return Math.round(h) + 'h';
  }
  // Handled but no Claimed At timestamp (Tech Ops Hub didn't auto-record it)
  if (ticket.handled) return 'claimed';
  // Not handled — show how long it's been open
  if (!ticket.handled && ticket.ageHrs !== null) {
    return '(unclaimed ' + Math.round(ticket.ageHrs) + 'h)';
  }
  return '';
}

/**
 * Build the tech tickets summary for the Manager Performance Overview tile.
 * Format: "X/Y" where X = claimed by manager, Y = total claimed by manager during window.
 * (Per Judy's spec: shows manager's personal triage activity.)
 */
function buildManagerTicketTileText(myTickets) {
  if (!myTickets || myTickets.length === 0) {
    return { display: '0/0', claimed: 0, total: 0 };
  }
  // X/Y format — both numerator and denominator are tickets I claimed
  // (the screenshot shows "0/0" — same number top and bottom when nothing claimed)
  // I claim it = it counts. Total claimed by me / Total claimed by me = my activity count.
  // Display as count to match screenshot pattern
  const count = myTickets.length;
  return {
    display: count + '/' + count,  // matches "0/0" pattern from screenshot
    claimed: count,
    total:   count,
  };
}
// ════════════════════════════════════════════════════════════════════════════
// v5 TECH TICKET DISPLAY — Phase 3
// Two display surfaces:
//   1. Manager Dashboard tile — "X/Y" where X = claimed by manager, Y = total reported by manager's BKs
//   2. TL email tech ticket section — full table with Org ID, Pro/Account, Status, Issue, Claimed By, Time-to-Claim
// ════════════════════════════════════════════════════════════════════════════

// ── DASHBOARD TILE ───────────────────────────────────────────────────────────
//
// REPLACES this v4 line in writeSummaryDashboard():
//   safeRange(sheet, r, 9, 3).setValue(`${ms.handledCount}/${ms.ticketCount}`)...
//
// With v5: same shape, but ms.handledCount and ms.ticketCount are computed differently.
//
// Computation:
//   ticketCount   = tickets WHERE reporter is on any of MY teams' BK rosters (any status)
//   handledCount  = subset of those WHERE Claimed By = "@<Manager Display Name>"
//
// This answers: "Of the issues my BKs raised this period, how many did I personally triage?"

/**
 * Build manager-scope tech ticket counts for the dashboard tile.
 *
 * @param {Array} allTickets - from compileTechTicketsV5
 * @param {Object} managerProfile - from loadManagerProfileFromRoster_
 * @param {Object} teamsConfig - CONFIG.TEAMS (the loaded v5 teams object)
 * @returns {Object} { ticketCount, handledCount, handledPct, myTickets }
 */
function computeManagerTicketScope(allTickets, managerProfile, teamsConfig) {
  if (!allTickets || allTickets.length === 0) {
    return {
      ticketCount: 0,
      handledCount: 0,
      handledPct: 100,
      teamTickets: [],
      myClaimedTickets: [],
      myClaimedTotal: 0,
      myClaimedHandled: 0,
    };
  }

  // Filter to tickets reported by any BK on any of this manager's teams (STRICT match)
  // Uses strictReporterMatch_ which requires whole-token match — no more "jay" → "vijaywargiy" false positive
  const teamTickets = allTickets.filter(function(t) {
    for (const teamKey in teamsConfig) {
      const team = teamsConfig[teamKey];
      if (strictReporterMatch_(t.reporter, team)) return true;
    }
    return false;
  });

  // Filter to tickets the MANAGER claimed (any reporter, even outside their teams)
  // Used for "Tickets I'm Handling" section + "claimed by me" tile counter
  const target = String(managerProfile.claimedByMatch).trim().toLowerCase();
  const myClaimedTickets = allTickets.filter(function(t) {
    return String(t.claimedBy || '').trim().toLowerCase() === target;
  });

  // Of my claimed tickets, how many are handled (closed/resolved status)
  const myClaimedHandled = myClaimedTickets.filter(function(t) { return t.handled; }).length;
  // Of my claimed tickets, how many have status literally "Closed" (e.g. "Closed — Resolved")
  const myClaimedFullyClosed = myClaimedTickets.filter(function(t) { return t.fullyClosed; }).length;

  // For team-tickets count: tickets reported by my team (regardless of who claimed)
  const ticketCount  = teamTickets.length;
  // Handled count for team tickets (anyone could have handled)
  const handledCount = teamTickets.filter(function(t) { return t.handled; }).length;
  const handledPct   = ticketCount === 0 ? 100 : Math.round((handledCount / ticketCount) * 100);
  // Of team tickets, how many are fully closed (status contains "Closed")
  const teamFullyClosed = teamTickets.filter(function(t) { return t.fullyClosed; }).length;

  // Total tickets in Tech Ops Hub for the period (org-wide context for the tile)
  const totalOrgTickets = allTickets.length;

  return {
    ticketCount:           ticketCount,         // total tickets reported by my team
    handledCount:          handledCount,         // of those, how many are claimed (any handler)
    handledPct:            handledPct,
    teamFullyClosed:       teamFullyClosed,      // of team tickets, how many literally Closed
    teamTickets:           teamTickets,          // for "MY TEAM'S TICKETS" section
    myClaimedTickets:      myClaimedTickets,     // for "TICKETS I'M HANDLING" section
    myClaimedTotal:        myClaimedTickets.length,
    myClaimedHandled:      myClaimedHandled,     // (= myClaimedTotal — every claimed is "handled")
    myClaimedFullyClosed:  myClaimedFullyClosed, // of my claimed, how many literally Closed
    totalOrgTickets:       totalOrgTickets,      // for tile "of X org-wide" context
  };
}


// ── TEAM EMAIL TECH TICKET SECTION ──────────────────────────────────────────
//
// REPLACES the existing buildEmail() tech tickets section (around line 3447).
//
// New columns: Date, Reporter, Org ID, Pro/Account, Status, Issue, Claimed By, Time-to-Claim
// Filter: tickets WHERE reporter matches a BK on this specific team

/**
 * Build the HTML tech ticket section for a TL's weekly email.
 *
 * @param {Array} allTickets - from compileTechTicketsV5
 * @param {Object} team - team object from CONFIG.TEAMS
 * @param {string} F - shared font-family CSS string from buildEmail
 * @returns {string} HTML string (empty if no tickets)
 */
function buildTeamTicketEmailSection(allTickets, team, F) {
  const teamTickets = filterTicketsByTeamReporter(allTickets, team);
  if (teamTickets.length === 0) return '';

  const unclaimed = teamTickets.filter(function(t) { return !t.handled; });
  const ticketBorder = unclaimed.length > 0 ? '#DC2626' : '#1D4ED8';
  const titleSuffix = unclaimed.length > 0
    ? ' — ' + unclaimed.length + ' UNCLAIMED'
    : '';

  // Sort: unclaimed first, then by date (newest first)
  teamTickets.sort(function(a, b) {
    if (a.handled !== b.handled) return a.handled ? 1 : -1;
    const ad = a.timestamp instanceof Date ? a.timestamp : new Date(a.timestamp || 0);
    const bd = b.timestamp instanceof Date ? b.timestamp : new Date(b.timestamp || 0);
    return bd - ad;
  });

  let html = '<table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin:20px 0 10px 0;">'
    + '<tr><td style="background:#0A2443;padding:9px 14px;border-bottom:3px solid ' + ticketBorder + ';">'
    + '<span style="color:#fff;font-weight:700;font-size:11px;letter-spacing:0.06em;' + F + '">'
    + 'TECH TICKETS THIS PERIOD' + titleSuffix
    + '</span></td></tr></table>';

  html += '<table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:1px solid #CBD5E1;">';

  // Header row
  html += '<tr style="background:#F8FAFC;">'
    + '<th style="padding:7px 8px;text-align:left;font-size:10px;color:#374151;' + F + '">Date</th>'
    + '<th style="padding:7px 8px;text-align:left;font-size:10px;color:#374151;' + F + '">Reporter</th>'
    + '<th style="padding:7px 8px;text-align:left;font-size:10px;color:#374151;' + F + '">Org ID</th>'
    + '<th style="padding:7px 8px;text-align:left;font-size:10px;color:#374151;' + F + '">Pro/Account</th>'
    + '<th style="padding:7px 8px;text-align:left;font-size:10px;color:#374151;' + F + '">Status</th>'
    + '<th style="padding:7px 8px;text-align:left;font-size:10px;color:#374151;' + F + '">Issue</th>'
    + '<th style="padding:7px 8px;text-align:left;font-size:10px;color:#374151;' + F + '">Claimed By</th>'
    + '<th style="padding:7px 8px;text-align:right;font-size:10px;color:#374151;' + F + '">Time-to-Claim</th>'
    + '</tr>';

  teamTickets.forEach(function(t, i) {
    const isBlocker  = norm(t.blocker || '').startsWith('y') || t.blocker === true;
    const isUnclaim  = !t.handled;
    const rowBg      = isBlocker ? '#FEF2F2' : (isUnclaim ? '#FFF7ED' : (i % 2 === 0 ? '#FFFFFF' : '#F9FAFB'));

    const claimedByDisplay = t.handled
      ? '<span style="color:#059669;font-weight:bold;">' + (t.claimedBy || '✓') + '</span>'
      : '<span style="color:#DC2626;font-weight:bold;">⚠ Unclaimed</span>';

    const ttcText = fmtTimeToClaim(t);
    const ttcColor = t.handled ? '#059669' : '#DC2626';
    const ttcDisplay = ttcText
      ? '<span style="color:' + ttcColor + ';font-weight:bold;">' + ttcText + '</span>'
      : '—';

    html += '<tr style="background:' + rowBg + ';">'
      + '<td style="padding:7px 8px;font-size:10px;color:#374151;' + F + '">' + fmtDate(t.timestamp) + '</td>'
      + '<td style="padding:7px 8px;font-size:10px;color:#374151;' + F + '">' + fmtReporter(t.reporter) + '</td>'
      + '<td style="padding:7px 8px;font-size:10px;color:#374151;' + F + '">' + (t.orgId || '—') + '</td>'
      + '<td style="padding:7px 8px;font-size:10px;color:#111827;' + F + '">' + (t.proAccount || '—') + '</td>'
      + '<td style="padding:7px 8px;font-size:10px;color:#111827;font-weight:600;' + F + '">' + (t.status || '—') + '</td>'
      + '<td style="padding:7px 8px;font-size:10px;color:#111827;' + F + '">' + (t.issue || '').substring(0, 200) + '</td>'
      + '<td style="padding:7px 8px;font-size:10px;' + F + '">' + claimedByDisplay + '</td>'
      + '<td style="padding:7px 8px;font-size:10px;text-align:right;' + F + '">' + ttcDisplay + '</td>'
      + '</tr>';
  });

  html += '</table>';
  return html;
}


// ── DASHBOARD TECH TICKETS SECTION (full table below the tile) ──────────────
//
// REPLACES the v4 dashboard tech tickets table (around line 2023).
// Shows all tickets reported by ANY of the manager's teams' BKs, with new columns.
//
// Display function — called from writeSummaryDashboard with row pointer.

function writeDashboardTechTicketsV5(sheet, r, allTickets, managerProfile, teamsConfig, C) {
  const scope = computeManagerTicketScope(allTickets, managerProfile, teamsConfig);
  const tickets = scope.teamTickets;

  // Section header
  sectionBar(sheet, r, '🔧 TECH TICKETS', 12, C.DARK_GRAY); r++;

  // Sub-header with manager scope summary
  const summary = scope.handledCount + ' claimed by ' + managerProfile.name +
    ' / ' + scope.ticketCount + ' total reported by your teams';
  sheet.getRange(r, 1)
    .setValue(summary)
    .setBackground(C.LIGHT_GRAY).setFontColor(C.DARK_GRAY).setFontSize(10).setFontStyle('italic')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(r, 18); r++;

  // Table header
  tableHeader(sheet, r, [
    'Date', 'Reporter', 'Team', 'Org ID', 'Pro/Account', 'Status', 'Blocker?', 'Claimed By', 'Time-to-Claim', 'Issue', '', '',
  ]);
  r++;

  if (tickets.length === 0) {
    safeRange(sheet, r, 1, 12)
      .setValue('No tech tickets from your teams this period')
      .setBackground(C.LIGHT_GRAY).setFontSize(10).setVerticalAlignment('middle');
    sheet.setRowHeight(r, 22); r++;
    return r;
  }

  // Sort: unclaimed first, then newest first
  tickets.sort(function(a, b) {
    if (a.handled !== b.handled) return a.handled ? 1 : -1;
    const ad = a.timestamp instanceof Date ? a.timestamp : new Date(a.timestamp || 0);
    const bd = b.timestamp instanceof Date ? b.timestamp : new Date(b.timestamp || 0);
    return bd - ad;
  });

  for (const t of tickets) {
    const isBlocker = norm(t.blocker || '').startsWith('y') || t.blocker === true;
    const isUnclaim = !t.handled;
    const bg = isBlocker ? '#FEE2E2' : (isUnclaim ? '#FFF7ED' : C.LIGHT_GRAY);

    // Determine team for this reporter
    let teamName = '—';
    const reporterName = fmtReporter(t.reporter);
    for (const teamKey in teamsConfig) {
      const team = teamsConfig[teamKey];
      if (matchBk(reporterName, team) || matchBk(t.reporter, team)) {
        teamName = team.name;
        break;
      }
    }

    cell(sheet, r, 1, fmtDate(t.timestamp), bg, C.DARK_GRAY, false, 10);
    cell(sheet, r, 2, reporterName,         bg, C.DARK_GRAY, false, 10);
    cell(sheet, r, 3, teamName,              bg, C.DARK_GRAY, false, 10);
    cell(sheet, r, 4, t.orgId || '—',        bg, C.DARK_GRAY, false, 10);
    cell(sheet, r, 5, t.proAccount || '—',   bg, C.DARK_GRAY, false, 10);
    cell(sheet, r, 6, t.status || '—',       bg, C.DARK_GRAY, true,  10);
    cell(sheet, r, 7, isBlocker ? '🔴 YES' : 'No',
      isBlocker ? C.RED_SOLID : C.GREEN_SOLID, C.WHITE, true, 10);

    if (t.handled) {
      cell(sheet, r, 8, t.claimedBy || '✓ Claimed', bg, C.GREEN_TEXT, true, 10);
    } else {
      cell(sheet, r, 8, '⚠ Unclaimed', C.RED_SOLID, C.WHITE, true, 10);
    }

    const ttcText = fmtTimeToClaim(t);
    cell(sheet, r, 9, ttcText || '—', bg, t.handled ? C.GREEN_TEXT : C.RED_TEXT, true, 10);

    sheet.getRange(r, 10, 1, 3).merge()
      .setValue((t.issue || '').substring(0, 400))
      .setBackground(bg).setFontColor(C.DARK_GRAY).setFontSize(9)
      .setVerticalAlignment('top').setWrap(true);

    sheet.setRowHeight(r, 50);
    r++;
  }

  return r;  // return updated row pointer
}
// ════════════════════════════════════════════════════════════════════════════
// v5 CO-TL HANDLING — Phase 4
// Pattern is already established in v4 for Red Debt + Variance Vigilantes.
// v5 just needs Budget Ledger to use the same pattern, driven by roster data.
//
// Roster data feeds team.tlName (PM TL) and team.baTlName (BA TL).
// All v4 logic that handles co-TLs reads these fields — keeps working as-is.
//
// Two open routing decisions for v5:
//   1. TO/CC for emails — does PM go in TO and BA in CC, or reversed?
//      v4 has: BA in TO, PM in CC (caleb.wireman in TO, anna.espinosa in CC)
//      v5 needs explicit decision — controlled via TEAMS_CONFIG sheet.
//   2. Score attribution — combined team score (no change from v4).
// ════════════════════════════════════════════════════════════════════════════

/**
 * Determine how a team's email should be addressed based on co-TL config.
 *
 * V5 DEFAULT: PM in TO, BA in CC (per Judy's spec on 2026-05-04)
 *
 * The roster loader (loadTeamsFromRoster_) already populates:
 *   team.tlEmail  = PM TL's email
 *   team.ccEmail  = BA TL's email (or null if single TL)
 *
 * So this function just returns those values. The TEAMS_CONFIG sheet has
 * an optional `email_routing` column that can override:
 *   'pm-to-ba-cc'  — PM in TO, BA in CC (default, v5 standard)
 *   'ba-to-pm-cc'  — BA in TO, PM in CC (v4 legacy pattern, only if team needs it)
 *
 * @param {Object} team - team object with tlName, tlEmail, baTlName, ccEmail
 * @param {string} routingPref - from TEAMS_CONFIG row, or 'pm-to-ba-cc' default
 * @returns {Object} { to, cc } with email addresses
 */
function resolveTeamEmailRouting(team, routingPref) {
  const pref = String(routingPref || 'pm-to-ba-cc').toLowerCase().trim();

  // Single-TL team — no routing question
  if (!team.baTlName) {
    return { to: team.tlEmail, cc: '' };
  }

  if (pref === 'ba-to-pm-cc') {
    // Legacy pattern: BA in TO, PM in CC
    // Need to look up emails by name since tlEmail/ccEmail follow PM/BA convention
    return { to: team.ccEmail || team.tlEmail, cc: team.tlEmail || '' };
  }

  // DEFAULT: pm-to-ba-cc — PM in TO, BA in CC
  // This matches roster loader output where tlEmail=PM email, ccEmail=BA email
  return { to: team.tlEmail, cc: team.ccEmail || '' };
}

/**
 * Build the team header line for emails and team tabs:
 *   "TL: Dustin Edwards (PM) + Soraya Volcy (BA)"   for co-TLs
 *   "TL: Dustin Edwards"                            for single TL
 */
function buildTlHeaderLabel(team) {
  if (!team.baTlName) return 'TL: ' + (team.tlName || '—');
  return 'TL: ' + (team.tlName || '—') + ' (PM)  +  ' + team.baTlName + ' (BA)';
}

/**
 * Build the email subject line.
 * Format: "Weekly Team Report — <Team Name> (Week of <date range>)"
 */
function buildEmailSubject(team, weekLabel) {
  return 'Weekly Team Report — ' + team.name + ' (Week of ' + weekLabel + ')';
}

/**
 * For score attribution & 1:1 consistency, both PM and BA TLs count toward
 * "team submitted a 1:1 this week" — keeping v4 behavior unchanged.
 *
 * v4 already does this in compile1on1s() via the standardTLs list which
 * includes both team.tlName AND team.baTlName. Roster-loaded teams produce
 * both fields, so this carries over for free.
 */
// ════════════════════════════════════════════════════════════════════════════
// v5 MAIN RUNNER — Phase 5
// Wires roster loader + tech tickets + co-TL handling into the scan flow.
// Adds shadow mode: writes to a TEST workbook so production master sheet
// is untouched until you flip a flag.
// ════════════════════════════════════════════════════════════════════════════

// ── V5 CONFIG ADDITIONS (merged into CONFIG block) ───────────────────────────
//
// Add these to the v5 CONFIG block:
//
//   MANAGER_POD: 'JUDY',                            // 'JUDY' | 'KAREN' | 'TARA'
//   ROSTER_CONFIG_SHEET_ID: '1CeDu1BSXqUcGK2IMwvSp9IJ1XBk6KqH95h18kqsJMGM',
//   SHADOW_MODE: true,                              // when true, write to TEST workbook
//   SHADOW_WORKBOOK_ID: '',                         // set below or auto-create
//   SOURCE_SHEETS: { ..., TECH_TICKETS_V8: '1rDjeol025wAlPEVvsUVRldX9-_UcHIclcRl6JPCqaH8' },
//   SOURCE_GIDS:   { ..., TECH_TICKETS_V8: 504068603 },
//   COLS:          { ..., TECH_V8: { submittedTs:1, reporter:3, proAccount:4, orgId:5,
//                                     status:7, blocker:13, issue:37, claimedBy:46, claimedAt:47 } },

/**
 * Initialize CONFIG.TEAMS, CONFIG.SOURCE_SHEETS, CONFIG.SOURCE_GIDS, and
 * CONFIG.ALL_TL_NAMES from the Division Config sheet at runtime.
 *
 * Called once at scan start. Fails loudly if roster sheet is unreachable —
 * better to abort than scan with stale hardcoded data.
 */
function v5InitFromRoster() {
  const pod = CONFIG.MANAGER_POD;
  if (!pod) throw new Error('v5InitFromRoster: CONFIG.MANAGER_POD not set');

  // Make sure RosterClient knows where to find the config sheet
  if (typeof ROSTER_CONFIG_SHEET_ID !== 'undefined' && CONFIG.ROSTER_CONFIG_SHEET_ID) {
    // RosterClient.gs declares its own ROSTER_CONFIG_SHEET_ID const — caller is
    // responsible for setting that const inside RosterClient.gs. We just verify
    // they match if both exist.
    Logger.log('v5: pod=' + pod + ', roster sheet=' + CONFIG.ROSTER_CONFIG_SHEET_ID);
  }

  // Snapshot mode — load as of TODAY
  const asOfDate = new Date();

  // 1. Load teams config and convert to v4-shape CONFIG.TEAMS
  const teams = loadTeamsFromRoster_(pod, asOfDate);
  CONFIG.TEAMS = teams;

  // 2. Load checkdown sources (per-team checkdown sheet IDs and GIDs)
  const sources = loadCheckdownSourcesFromRoster_(pod);
  // Merge into existing SOURCE_SHEETS / SOURCE_GIDS — keep non-checkdown sources intact
  Object.keys(sources.sources).forEach(function(k) {
    CONFIG.SOURCE_SHEETS[k] = sources.sources[k];
  });
  Object.keys(sources.gids).forEach(function(k) {
    CONFIG.SOURCE_GIDS[k] = sources.gids[k];
  });
  // Diagnostic: show which checkdown sheet IDs got loaded
  Logger.log('Checkdown sources loaded from roster: ' +
    Object.keys(sources.sources).map(function(k) {
      return k + '=' + (sources.sources[k] ? sources.sources[k].substring(0, 12) + '...' : 'EMPTY');
    }).join(', '));
  if (Object.keys(sources.sources).length === 0) {
    Logger.log('WARNING: no checkdown_sheet_id values loaded from TEAMS_CONFIG. ' +
      'Check that checkdown_sheet_id column is populated for active teams.');
  }

  // 3. Build TL name lists
  const tlNames = loadTlNamesFromRoster_(pod, asOfDate);
  CONFIG.ALL_TL_NAMES         = tlNames.all;
  CONFIG.BA_TL_NAMES          = tlNames.ba;
  CONFIG.ASSIGNMENT_TL_NAMES  = tlNames.assignment;

  // 4. Load manager profile (used for "claimed by me" tile)
  CONFIG.MANAGER_PROFILE = loadManagerProfileFromRoster_(pod);

  Logger.log('v5InitFromRoster done: ' + Object.keys(teams).length + ' teams, ' +
    tlNames.all.length + ' TLs, manager=' + CONFIG.MANAGER_PROFILE.name);
}

/**
 * Get the workbook to write to — shadow workbook in shadow mode, master sheet otherwise.
 */
function v5GetWorkbook() {
  if (CONFIG.SHADOW_MODE) {
    if (!CONFIG.SHADOW_WORKBOOK_ID) {
      throw new Error('v5GetWorkbook: SHADOW_MODE=true but no SHADOW_WORKBOOK_ID set. ' +
        'Run v5CreateShadowWorkbook() first.');
    }
    return SpreadsheetApp.openById(CONFIG.SHADOW_WORKBOOK_ID);
  }
  return SpreadsheetApp.openById(CONFIG.MASTER_SHEET_ID);
}

/**
 * Create a new test workbook for shadow runs. Returns the new sheet ID.
 * Run once via menu, save the ID into CONFIG.SHADOW_WORKBOOK_ID.
 */
function v5CreateShadowWorkbook() {
  const ui = getUiSafe_();
  const today = new Date();
  const name = 'Friday Ops Scan — v5 SHADOW TEST  (' +
    (today.getMonth()+1) + '-' + today.getDate() + ')';
  const wb = SpreadsheetApp.create(name);
  const id = wb.getId();
  // Need a Deputy PTO tab in shadow workbook for compileDeputyPto to work
  wb.insertSheet('Deputy PTO').getRange(1, 1).setValue('Deputy PTO');
  Logger.log('Shadow workbook created: ' + id + ' — ' + name);
  if (ui) ui.alert('✅ Shadow Workbook Created',
    'New test workbook created.\n\nID: ' + id + '\n\nName: ' + name +
    '\n\nNow set CONFIG.SHADOW_WORKBOOK_ID = "' + id + '" in v5 script.',
    ui.ButtonSet.OK);
  return id;
}

/**
 * v5 main runner. Mirrors v4.1_TZ runFridayScan but uses roster-driven config
 * and writes to shadow workbook in shadow mode.
 */
function runFridayScanV5() {
  const ui = getUiSafe_();
  try {
    // STEP 1: Initialize from roster
    Logger.log('═══════════════ v5 SCAN START ═══════════════');
    v5InitFromRoster();

    // STEP 2: Compute date ranges
    const ranges = getWeekRanges();
    Logger.log('LW: ' + fmtDate(ranges.lwStart) + ' - ' + fmtDate(ranges.lwEnd) +
      '  |  TW: ' + fmtDate(ranges.twStart) + ' - ' + fmtDate(ranges.twEnd));

    // STEP 3: Get target workbook (shadow or production)
    const wb = v5GetWorkbook();
    Logger.log('v5: writing to ' + (CONFIG.SHADOW_MODE ? 'SHADOW' : 'PRODUCTION') +
      ' workbook: ' + wb.getId());

    // STEP 4: Pull OOO data (same as v4)
    Logger.log('Compiling OOO sources...');
    // v5 OOO: use new compiler with correct column mapping for THIS sheet's actual layout.
    // v4's compileUnplannedOoo had wrong column mapping and was silently dropping every row.
    const unplannedOooRaw = compileUnplannedOooV5_(ranges);
    const deputyPtoRaw    = compileDeputyPto(wb, ranges);
    const unplannedOoo    = compileAllOoo(unplannedOooRaw, deputyPtoRaw);

    // STEP 5: Compile per-team checkdowns
    // v5 follows BKs across team moves — pulls from old team's sheet for pre-move dates
    Logger.log('Compiling checkdowns (v5 — cross-sheet, follows person across moves)...');
    v5ResetSheetCache_();
    const bkHistoryIndex = buildBkTeamHistoryIndex_(CONFIG.MANAGER_POD);
    Logger.log('Built BK team-history index: ' + Object.keys(bkHistoryIndex).length + ' name keys');
    const checkdowns = {};
    Object.keys(CONFIG.TEAMS).forEach(function(teamKey) {
      checkdowns[teamKey] = compileCheckdownsV5(teamKey, ranges, unplannedOoo, bkHistoryIndex);
      Logger.log('  ' + teamKey + ': teamLW%=' + checkdowns[teamKey].teamLwPct +
        ', teamTW%=' + checkdowns[teamKey].teamTwPct +
        ', team4w=' + checkdowns[teamKey].team4wAvg);
    });

    Logger.log('Compiling 1:1s...');
    const oneOnOnes = compile1on1s(ranges, unplannedOoo);

    Logger.log('Compiling TL verifications...');
    const tlVerification = compileTlVerification(ranges);

    // STEP 6: NEW — pull tech tickets from Tech Ops Hub v8
    Logger.log('Compiling tech tickets (Tech Ops Hub v8)...');
    const allTickets = compileTechTicketsV5(ranges);
    const ticketScope = computeManagerTicketScope(allTickets, CONFIG.MANAGER_PROFILE, CONFIG.TEAMS);
    // Wrap in v4-compatible shape so existing dashboard code doesn't break
    const techTickets = ticketScope.teamTickets;  // teamTickets = all reported by manager's BKs

    Logger.log('Compiling Sr. BK checkdowns (v5 — roster-driven, merged into teams)...');
    const srBkCheckdowns = v5CompileAndMergeSrBks(ranges, unplannedOoo, checkdowns);

    const data = {
      checkdowns: checkdowns,
      oneOnOnes: oneOnOnes,
      tlVerification: tlVerification,
      techTickets: techTickets,           // tickets reported by manager's BKs
      techTicketScope: ticketScope,       // manager-tile counts (claimed/total)
      srBkCheckdowns: srBkCheckdowns,
      unplannedOoo: unplannedOoo,           // full set (unplanned + deputy PTO) — used by team tab compliance
      unplannedOooDashboard: unplannedOooRaw, // unplanned-only — Morgan's preference for dashboard display
    };

    Logger.log('Computing manager score (v5 — dynamic team keys)...');
    data.managerScore = compileManagerScoreV5(data, ranges);
    // OVERRIDE the v4-derived ticket counts with v5 manager-scope counts
    data.managerScore.ticketCount  = ticketScope.ticketCount;
    data.managerScore.handledCount = ticketScope.handledCount;
    data.managerScore.handledPct   = ticketScope.handledPct;
    // v5: also expose the "mine" counters used by the new tile
    data.managerScore.myClaimedTotal       = ticketScope.myClaimedTotal || 0;
    data.managerScore.myClaimedHandled     = ticketScope.myClaimedHandled || 0;
    data.managerScore.myClaimedFullyClosed = ticketScope.myClaimedFullyClosed || 0;
    data.managerScore.teamFullyClosed      = ticketScope.teamFullyClosed || 0;
    data.managerScore.totalOrgTickets      = ticketScope.totalOrgTickets || 0;

    // v5: Sr.BKs are now merged into team.bks{} so the legacy "SR. BOOKKEEPER
    // DAILY CHECKDOWN" section in writeTeamTab would show duplicate data.
    // Pass empty srBkCheckdowns to v4 writeTeamTab so it skips that section.
    // Sr.BKs still appear correctly — they're rows in the main grid now.
    data.srBkCheckdowns = {};

    // STEP 7: Write outputs (v5 versions handle dynamic team count)
    Logger.log('Writing master sheet (v5 dynamic team writers)...');
    writeSummaryDashboardV5(wb, data, ranges);

    // Iterate over teamKeys from CONFIG (could be 4 teams or 3, depends on roster)
    const teamKeys = Object.keys(CONFIG.TEAMS);
    teamKeys.forEach(function(teamKey, idx) {
      writeTeamTab(wb, teamKey, idx + 1, data, ranges);
      SpreadsheetApp.flush();
    });

    // v5: Add subtle "(Sr. BK)" marker to Sr.BK rows on team tabs.
    // Done as post-processing rather than rewriting writeTeamTab — keeps v4
    // logic intact and isolates the marker change to a small, predictable patch.
    Logger.log('Applying Sr.BK markers to team tabs...');
    applySrBkMarkersToAllTeams(wb);
    SpreadsheetApp.flush();

    // v5: Add "(joined M/D)" markers for BKs who moved teams mid-window.
    // Helps Judy spot trend changes around the move date.
    Logger.log('Applying join-date markers to team tabs...');
    applyJoinMarkersToAllTeams(wb, checkdowns);
    SpreadsheetApp.flush();

    write1on1ExecutiveV5(wb, data, ranges, teamKeys.length + 1);
    SpreadsheetApp.flush();
    writeWeeklyInputV5(wb, data, ranges, teamKeys.length + 2);

    // v5: AI analysis explicitly skipped (per Judy on 2026-05-04 — defer to future)
    Logger.log('v5: AI analysis tab skipped (deferred)');

    if (!wb.getSheetByName('Archive Log')) wb.insertSheet('Archive Log').getRange(1,1).setValue('Archive Log');
    if (!wb.getSheetByName('Dashboard'))    wb.insertSheet('Dashboard').getRange(1,1).setValue('Dashboard');

    // Cleanup placeholder tabs
    ['_scan_placeholder_', '_temp_placeholder_', '_pre_clear_placeholder_'].forEach(function(name) {
      const s = wb.getSheetByName(name);
      if (s) try { wb.deleteSheet(s); } catch(e) {}
    });

    // v5: Cleanup stale team tabs from previous v4 runs.
    // When teams reorg (Budget Beavers + Scarlet Ledgers → Budget Ledger), v4 tabs
    // for the old teams stay in the workbook unless we delete them. Without this,
    // the workbook accumulates zombie tabs that confuse anyone reading it.
    //
    // Strategy: delete any tab whose name matches a known historical team that's
    // no longer in CONFIG.TEAMS. Known historical names get added to this list
    // as reorgs happen.
    const KNOWN_HISTORICAL_TEAM_TABS = [
      'Budget Beavers',     // merged into Budget Ledger 5/4/2026
      'Scarlet Ledgers',    // merged into Budget Ledger 5/4/2026
    ];
    const currentTeamNames = Object.keys(CONFIG.TEAMS).map(function(k) { return CONFIG.TEAMS[k].name; });
    KNOWN_HISTORICAL_TEAM_TABS.forEach(function(staleName) {
      // Only delete if the name is NOT in current active teams (defensive — if a name
      // appears in both lists for some reason, current wins and we don't delete).
      if (currentTeamNames.indexOf(staleName) === -1) {
        const stale = wb.getSheetByName(staleName);
        if (stale) {
          try {
            wb.deleteSheet(stale);
            Logger.log('v5 cleanup: deleted stale team tab "' + staleName + '" (no longer in CONFIG.TEAMS)');
          } catch(e) {
            Logger.log('v5 cleanup: could not delete "' + staleName + '": ' + e.message);
          }
        }
      }
    });

    // STEP 8: Email drafts
    // - Production mode: always create drafts (or send if AUTO_SEND_EMAILS=true)
    // - Shadow mode: only create drafts if PREVIEW_EMAILS_IN_SHADOW=true (with [SHADOW] prefix)
    if (CONFIG.SHADOW_MODE && !CONFIG.PREVIEW_EMAILS_IN_SHADOW) {
      Logger.log('SHADOW MODE: skipping email drafts (set PREVIEW_EMAILS_IN_SHADOW=true to preview)');
    } else {
      if (CONFIG.SHADOW_MODE) {
        Logger.log('SHADOW MODE + PREVIEW: creating preview drafts with [SHADOW] subject prefix');
      } else {
        Logger.log('Creating Gmail drafts...');
      }
      createGmailDraftsV5(data, ranges);
    }

    storeWeeklySnapshotV5_(data, ranges);

    Logger.log('═══════════════ v5 SCAN COMPLETE ═══════════════');

    // Use toast (non-blocking) instead of alert (blocks until OK click → causes timeouts).
    // Toast shows for 10 seconds in bottom-right corner of spreadsheet then auto-dismisses.
    // Works the same for manual runs and time-driven triggers.
    const successMsg = 'Mode: ' + (CONFIG.SHADOW_MODE ? 'SHADOW' : 'PRODUCTION') + '\n' +
                       'Teams: ' + teamKeys.length + ' | Tickets: ' + ticketScope.handledCount + '/' + ticketScope.ticketCount +
                       ' | OOO entries: ' + unplannedOoo.length;
    try {
      SpreadsheetApp.getActiveSpreadsheet().toast(successMsg, '✅ v5 Scan Complete', 10);
    } catch (e) {
      Logger.log('Toast skipped (probably running from trigger): ' + successMsg);
    }

  } catch(e) {
    Logger.log('v5 SCAN ERROR: ' + e.message + '\n' + e.stack);
    // Errors stay as alerts — these are rare and worth blocking for since user
    // needs to see and acknowledge. But still wrapped in try/catch so triggers don't break.
    try {
      const ui = getUiSafe_();
      if (ui) ui.alert('❌ v5 Scan Error',
        'Error: ' + e.message + '\n\nCheck Extensions > Apps Script > View > Logs for details.',
        ui.ButtonSet.OK);
    } catch (uiErr) {
      Logger.log('Could not show error alert: ' + uiErr.message);
    }
  }
}

/**
 * v5 Gmail draft creation. Iterates over CONFIG.TEAMS dynamically and uses
 * resolveTeamEmailRouting to determine TO/CC.
 */
function createGmailDraftsV5(data, ranges) {
  const { lwStart, lwEnd } = ranges;
  const weekLabel = fmtDate(lwStart) + '–' + fmtDate(lwEnd);
  const autoSend = CONFIG.AUTO_SEND_EMAILS === true;
  const mgrProfile = CONFIG.MANAGER_PROFILE;
  const F = "font-family:Calibri,'Trebuchet MS',Arial,sans-serif;";
  let sent = 0, drafted = 0;

  Object.keys(CONFIG.TEAMS).forEach(function(key) {
    const team = CONFIG.TEAMS[key];
    let subject = buildEmailSubject(team, weekLabel);
    // In shadow preview mode, prefix subject so drafts are clearly identifiable as tests
    if (CONFIG.SHADOW_MODE) {
      subject = '[v5 SHADOW PREVIEW] ' + subject;
    }
    const routing = resolveTeamEmailRouting(team, team.emailRouting);

    // Build the v4 email HTML, then splice v5 ticket section over the v4 ticket section.
    // v5 ticket section adds: Org ID, Pro/Account, Status, Claimed By, Time-to-Claim.
    let html = buildEmail(key, data, ranges);
    try {
      const v5TicketHtml = buildTeamTicketEmailSection(data.techTickets || [], team, F);
      // Find v4 ticket section by the unique marker "TECH TICKETS THIS PERIOD" inside
      // a section header table, and the </table> that closes the row table.
      // The v4 ticket section structure is:
      //   <table ...>...TECH TICKETS THIS PERIOD...</table>
      //   <table ...>...rows...</table>   ← this is the data table
      // So we need to find the section header table AND the data table that follows,
      // and replace BOTH with the v5 version.
      // Marker-based regex: from "TECH TICKETS THIS PERIOD" inside the heading
      // through the </table> that closes the data table.
      const ticketRegex = /<table[^>]*>\s*<tr>\s*<td[^>]*>\s*<span[^>]*>\s*TECH TICKETS THIS PERIOD[\s\S]*?<\/table>\s*<table[^>]*border-collapse:collapse[^>]*>[\s\S]*?<\/table>/;
      if (ticketRegex.test(html)) {
        html = html.replace(ticketRegex, v5TicketHtml || '');
        Logger.log('v5 email: ticket section spliced for ' + team.name);
      } else if (v5TicketHtml) {
        // No v4 ticket section found (team had no tickets in v4 view) — append v5 section before flags
        Logger.log('v5 email: no v4 ticket marker found for ' + team.name + ' — v5 section may be missing in HTML');
      }
    } catch (e) {
      Logger.log('v5 email ticket splice failed for ' + team.name + ': ' + e.message);
    }

    const opts = {
      htmlBody: html,
      cc: routing.cc,
      bcc: 'morgan.knox@housecallpro.com,steve.hyre@housecallpro.com',
      name: mgrProfile.name,
    };

    if (autoSend) {
      try {
        GmailApp.sendEmail(routing.to, subject, '', opts);
        sent++;
        Logger.log('v5 email sent to ' + routing.to + (routing.cc ? ' (cc: ' + routing.cc + ')' : ''));
      } catch(e) {
        Logger.log('v5 send failed for ' + team.name + ': ' + e.message);
        GmailApp.createDraft(routing.to, subject, '', opts);
        drafted++;
      }
    } else {
      GmailApp.createDraft(routing.to, subject, '', opts);
      drafted++;
    }
  });

  Logger.log('v5 Emails: ' + sent + ' sent, ' + drafted + ' drafted (AUTO_SEND=' + autoSend + ')');
}

// ── V5 MENU ─────────────────────────────────────────────────────────────────
//
// Add these items to onOpen() in v5:
//
//   .addSeparator()
//   .addItem('▶ Run v5 Scan (Shadow)', 'runFridayScanV5')
//   .addItem('🆕 Create v5 Shadow Workbook', 'v5CreateShadowWorkbook')
//   .addItem('🔬 Verify v5 Roster Loading', 'v5VerifyRosterLoading')

/**
 * Sanity check — load roster and print what v5 would use.
 * Run from menu before first scan to verify roster is correct.
 */
function v5VerifyRosterLoading() {
  const ui = getUiSafe_();
  try {
    v5InitFromRoster();
    let report = 'V5 Roster Verification — Pod: ' + CONFIG.MANAGER_POD + '\n\n';
    report += 'Manager: ' + CONFIG.MANAGER_PROFILE.name + ' (' + CONFIG.MANAGER_PROFILE.email + ')\n';
    report += 'Claimed By match: "' + CONFIG.MANAGER_PROFILE.claimedByMatch + '"\n\n';
    Object.keys(CONFIG.TEAMS).forEach(function(key) {
      const t = CONFIG.TEAMS[key];
      report += '── ' + key + ' ──\n';
      report += '  Name: ' + t.name + '\n';
      report += '  TL (PM): ' + t.tlName + '\n';
      if (t.baTlName) report += '  TL (BA): ' + t.baTlName + '\n';
      report += '  BKs (' + t.bks.length + '): ' + t.bks.join(', ') + '\n';
      if (t.srBk) report += '  Sr.BK: ' + t.srBk + '\n';
      report += '\n';
    });
    Logger.log(report);
    if (ui) ui.alert('V5 Roster Loaded', report.substring(0, 1500), ui.ButtonSet.OK);
  } catch(e) {
    if (ui) ui.alert('❌ Roster Load Failed', e.message, ui.ButtonSet.OK);
    Logger.log('v5VerifyRosterLoading error: ' + e.message);
  }
}
// ════════════════════════════════════════════════════════════════════════════
// V5 Sr.BK INTEGRATION — Phase 6
// Promotes Sr.BKs into the main daily checkdown grid so they appear consistently
// alongside regular BKs. Their data still comes from the separate SRBK_CHECKDOWN
// sheet (filtered by Team Lead column), but visually they're just another row.
//
// Three changes:
//   1. compileSrBkCheckdownsV5 — roster-driven (replaces hardcoded list)
//   2. mergeSrBkIntoTeamCheckdowns — folds Sr.BK row into team's bks{} object
//      so they appear in main grid AND count toward team compliance %
//   3. The writeTeamTab function will skip the separate Sr.BK section since
//      Sr.BK is already in the main grid
// ════════════════════════════════════════════════════════════════════════════

/**
 * v5 Sr.BK checkdown compilation. Reads Sr.BK info from the roster instead
 * of using v4's hardcoded list. Filters SRBK_CHECKDOWN sheet rows by Team Lead
 * column to associate each Sr.BK's submissions with their team.
 *
 * @param {Object} ranges - week ranges from getWeekRanges()
 * @param {Array} unplannedOoo - OOO data
 * @param {Date} asOfDate - effective date for roster lookup
 * @returns {Object} keyed by team_id (e.g. 'BL', 'RDR') with Sr.BK data per team
 */
function compileSrBkCheckdownsV5(ranges, unplannedOoo, asOfDate) {
  asOfDate = asOfDate || new Date();
  const { lwStart, lwEnd, twStart, twEnd, w1, w2, w3, w4, fourWeekStart } = ranges;
  const cols = CONFIG.COLS.SRBK_CHECKDOWN;
  const rows = getRows('SRBK_CHECKDOWN');
  const oooMap = buildOooMap(unplannedOoo);

  // Build Sr.BK list FROM ROSTER (one Sr.BK per team that has one)
  const srBks = [];
  Object.keys(CONFIG.TEAMS).forEach(function(teamKey) {
    const team = CONFIG.TEAMS[teamKey];
    if (!team.srBk) return;  // team has no Sr.BK — skip

    // Build TL variants for this team's PM TL (Sr.BK reports to PM TL)
    const tlName = team.tlName || '';
    const tlFirst = tlName.split(' ')[0].toLowerCase();
    const teamNameLower = team.name.toLowerCase();
    const teamVariants = (team.teamNameVariants || [])
      .concat([teamNameLower, tlFirst]).filter(Boolean);

    srBks.push({
      name:        team.srBk,
      tlName:      tlName,
      teamKey:     teamKey,
      tlVariants:  teamVariants,
      bkAliases:   team.srBkAliases || {},
    });
  });

  Logger.log('compileSrBkCheckdownsV5: ' + srBks.length + ' Sr.BKs found in roster: ' +
    srBks.map(function(s) { return s.name + ' (' + s.teamKey + ')'; }).join(', '));

  const result = {};

  for (const srBk of srBks) {
    // Filter SRBK_CHECKDOWN rows for this Sr.BK by matching the Team Lead column
    const srRows = rows.filter(function(r) {
      const tlRaw = norm(String(col(r, cols.tl) || ''));
      if (!inRange(normalizeTs_(col(r, cols.timestamp)), fourWeekStart, twEnd)) return false;
      return nameMatch(tlRaw, srBk.tlName) ||
        srBk.tlVariants.some(function(v) { return tlRaw.includes(v); });
    });

    const subs = {};
    for (const row of srRows) {
      const ts = normalizeTs_(col(row, cols.timestamp));
      if (!ts) continue;
      const key = dk(ts);
      subs[key] = (subs[key] || 0) + 1;
    }

    // OOO lookup using Sr.BK aliases too
    const oooDates = getBkOooDatesForTeamMember(srBk.name, { bkAliases: srBk.bkAliases }, oooMap);
    const lwDays = workingDays(lwStart, lwEnd);
    const twDays = workingDays(twStart, twEnd);
    const lwEligibleDays = lwDays.filter(function(d) { return !oooDates.has(dk(d)); });
    const twEligibleDays = twDays.filter(function(d) { return !oooDates.has(dk(d)); });

    function weekPct(weekStart, weekEnd) {
      const days = workingDays(weekStart, weekEnd);
      if (days.length === 0) return null;
      const eligibleDays = days.filter(function(d) { return !oooDates.has(dk(d)); });
      if (eligibleDays.length === 0) return 100;
      const hits = eligibleDays.filter(function(d) { return (subs[dk(d)] || 0) > 0; }).length;
      return Math.round((hits / eligibleDays.length) * 100);
    }

    const lwGrid = {}, twGrid = {};
    let lwHits = 0, twHits = 0;

    for (const day of lwDays) {
      const key = dk(day);
      const isOoo = oooDates.has(key);
      const hit = isOoo ? null : ((subs[key] || 0) > 0 ? 1 : 0);
      lwGrid[key] = hit;
      if (hit === 1) lwHits += 1;
    }
    for (const day of twDays) {
      const key = dk(day);
      const isOoo = oooDates.has(key);
      const hit = isOoo ? null : ((subs[key] || 0) > 0 ? 1 : 0);
      twGrid[key] = hit;
      if (hit === 1) twHits += 1;
    }

    const lwPct = lwEligibleDays.length > 0 ? Math.round((lwHits / lwEligibleDays.length) * 100) : 100;
    const twPct = twEligibleDays.length > 0 ? Math.round((twHits / twEligibleDays.length) * 100) : 100;
    const combDenom = lwEligibleDays.length + twEligibleDays.length;
    const combPct = combDenom > 0 ? Math.round(((lwHits + twHits) / combDenom) * 100) : 100;
    const w4Pct = weekPct(w4.start, w4.end);
    const w3Pct = weekPct(w3.start, w3.end);
    const w2Pct = weekPct(w2.start, w2.end);
    const w1Pct = lwPct;

    const validWeeks = [w4Pct, w3Pct, w2Pct, w1Pct].filter(function(p) { return p !== null; });
    const fourWeekAvg = validWeeks.length > 0
      ? Math.round(validWeeks.reduce(function(a, b) { return a + b; }, 0) / validWeeks.length) : 0;

    let streak = 0;
    for (const pct of [w1Pct, w2Pct, w3Pct, w4Pct]) {
      if (pct === 100) streak++;
      else break;
    }

    // Output uses the SAME shape as a regular BK entry from compileCheckdowns,
    // PLUS the legacy fields used by the old separate Sr.BK section (kept for
    // backward compatibility — old section won't be rendered in v5).
    result[srBk.teamKey] = {
      name: srBk.name,
      tlName: srBk.tlName,
      // Standard BK fields (same shape as compileCheckdowns output entries)
      lwGrid: lwGrid,
      twGrid: twGrid,
      lwPct: lwPct,
      twPct: twPct,
      combPct: combPct,
      lwHits: lwHits,
      twHits: twHits,
      lwEligibleDays: lwEligibleDays.length,
      twEligibleDays: twEligibleDays.length,
      oooDays: Array.from(oooDates),
      trend: twPct > lwPct ? '\u25b2' : twPct < lwPct ? '\u25bc' : '\u2014',
      w4Pct: w4Pct,
      w3Pct: w3Pct,
      w2Pct: w2Pct,
      w1Pct: w1Pct,
      streak: streak,
      fourWeekAvg: fourWeekAvg,
      fourWeekTrend: (w4Pct !== null && w1Pct !== null)
        ? (w1Pct > w4Pct ? '\u25b2' : w1Pct < w4Pct ? '\u25bc' : '\u2014') : '\u2014',
      // Legacy fields kept for old section (no longer rendered)
      lwDays: lwDays,
      twDays: twDays,
      // Marker so writeTeamTab knows to render the (Sr.BK) suffix
      _isSrBk: true,
    };
  }

  return result;
}

/**
 * Merge each team's Sr.BK data into that team's bks{} object so the Sr.BK
 * appears as just another BK in the main daily grid AND counts toward team %.
 *
 * MUTATES checkdowns in place. Call AFTER compileCheckdowns has run for all teams
 * and AFTER compileSrBkCheckdownsV5 has run.
 *
 * @param {Object} checkdowns - object keyed by teamKey from compileCheckdowns
 * @param {Object} srBkCheckdowns - object keyed by teamKey from compileSrBkCheckdownsV5
 */
function mergeSrBkIntoTeamCheckdowns(checkdowns, srBkCheckdowns) {
  Object.keys(srBkCheckdowns).forEach(function(teamKey) {
    const teamCkd = checkdowns[teamKey];
    if (!teamCkd) {
      Logger.log('mergeSrBkIntoTeamCheckdowns: WARNING — Sr.BK exists for ' + teamKey +
        ' but no team checkdown data found');
      return;
    }
    const srData = srBkCheckdowns[teamKey];
    const srBkName = srData.name;

    // CRITICAL: also add to CONFIG.TEAMS[teamKey].bks array so writeTeamTab's
    // `for (const bkName of team.bks)` loop iterates over Sr.BK row too.
    // Add at end so Sr.BK appears below regular BKs (gives subtle ordering hint).
    const team = CONFIG.TEAMS[teamKey];
    if (team && team.bks && team.bks.indexOf(srBkName) === -1) {
      team.bks.push(srBkName);
      Logger.log('mergeSrBkIntoTeamCheckdowns: appended ' + srBkName + ' to team.bks for ' + teamKey);
    }

    // Also keep team.srBk pointing to this person — used elsewhere for the
    // "(Sr.BK)" subtle marker in 1:1 coverage table.
    // (no change needed — already set by loadTeamsFromRoster_)

    // Add Sr.BK as another entry in the bks{} object
    teamCkd.bks[srBkName] = {
      lwGrid:          srData.lwGrid,
      twGrid:          srData.twGrid,
      lwPct:           srData.lwPct,
      twPct:           srData.twPct,
      combPct:         srData.combPct,
      lwHits:          srData.lwHits,
      twHits:          srData.twHits,
      lwEligibleDays:  srData.lwEligibleDays,
      twEligibleDays:  srData.twEligibleDays,
      oooDays:         srData.oooDays,
      trend:           srData.trend,
      w4Pct:           srData.w4Pct,
      w3Pct:           srData.w3Pct,
      w2Pct:           srData.w2Pct,
      w1Pct:           srData.w1Pct,
      streak:          srData.streak,
      fourWeekAvg:     srData.fourWeekAvg,
      fourWeekTrend:   srData.fourWeekTrend,
      _isSrBk:         true,
    };

    // Recompute team-level totals to include Sr.BK contributions
    const allBks = teamCkd.bks;
    const totalLwHits = Object.values(allBks).reduce(function(s, b) { return s + (b.lwHits || 0); }, 0);
    const totalTwHits = Object.values(allBks).reduce(function(s, b) { return s + (b.twHits || 0); }, 0);
    const lwSlots = Object.values(allBks).reduce(function(s, b) { return s + (b.lwEligibleDays || 0); }, 0);
    const twSlots = Object.values(allBks).reduce(function(s, b) { return s + (b.twEligibleDays || 0); }, 0);

    teamCkd.teamLwPct = lwSlots > 0 ? Math.round((totalLwHits / lwSlots) * 100) : 100;
    teamCkd.teamTwPct = twSlots > 0 ? Math.round((totalTwHits / twSlots) * 100) : 100;
    teamCkd.teamTrend = teamCkd.teamTwPct > teamCkd.teamLwPct ? '\u25b2'
      : teamCkd.teamTwPct < teamCkd.teamLwPct ? '\u25bc' : '\u2014';

    // Recompute team 4-week avg with Sr.BK included
    function teamWeekAvg(weekField) {
      const pcts = Object.values(allBks)
        .map(function(b) { return b[weekField]; })
        .filter(function(p) { return p !== null && p !== undefined; });
      if (pcts.length === 0) return null;
      return Math.round(pcts.reduce(function(a, b) { return a + b; }, 0) / pcts.length);
    }
    const tw4 = teamWeekAvg('w4Pct');
    const tw3 = teamWeekAvg('w3Pct');
    const tw2 = teamWeekAvg('w2Pct');
    const tw1 = teamWeekAvg('w1Pct');
    const validWeekly = [tw4, tw3, tw2, tw1].filter(function(p) { return p !== null; });
    teamCkd.team4wAvg = validWeekly.length > 0
      ? Math.round(validWeekly.reduce(function(a, b) { return a + b; }, 0) / validWeekly.length)
      : Math.round((teamCkd.teamLwPct + teamCkd.teamTwPct) / 2);

    Logger.log('mergeSrBkIntoTeamCheckdowns: ' + teamKey + ' — added ' + srBkName +
      ', team LW% now ' + teamCkd.teamLwPct + ', TW% now ' + teamCkd.teamTwPct +
      ', 4wAvg now ' + teamCkd.team4wAvg);
  });
}

/**
 * Patch the v5 main runner to use the new Sr.BK functions.
 * This is called from runFridayScanV5 in place of the v4 compileSrBkCheckdowns.
 *
 * Returns: srBkCheckdowns object (same shape as v4 for backward compat with
 * any code that might still reference data.srBkCheckdowns directly)
 */
function v5CompileAndMergeSrBks(ranges, unplannedOoo, checkdowns) {
  const srBkCheckdowns = compileSrBkCheckdownsV5(ranges, unplannedOoo, new Date());
  mergeSrBkIntoTeamCheckdowns(checkdowns, srBkCheckdowns);
  return srBkCheckdowns;
}
// ════════════════════════════════════════════════════════════════════════════
// V5 Sr.BK MARKER INJECTION — Phase 7
// After writeTeamTab renders, post-process the team tab to add a subtle
// "(Sr. BK)" suffix to the Sr.BK's name cells. This works because the
// Sr.BK row is already rendered as a regular BK row; we just enhance the
// name cell after the fact.
//
// Two locations to enhance:
//   1. Main daily checkdown compliance grid (row near top)
//   2. 4-Week compliance trend table (row further down)
//
// Visual: name becomes "Ida Gammod (Sr. BK)" with subtle blue tint background
// ════════════════════════════════════════════════════════════════════════════

/**
 * Post-process a team tab to add the (Sr. BK) marker to the Sr.BK row.
 * Should be called immediately after writeTeamTab(wb, teamKey, ...) completes.
 *
 * Looks for the Sr.BK's name in column A and updates matching cells.
 *
 * @param {Spreadsheet} wb - the workbook
 * @param {string} teamKey - the team identifier (e.g. 'BL', 'RDR')
 */
function applySrBkMarkerToTeamTab(wb, teamKey) {
  const team = CONFIG.TEAMS[teamKey];
  if (!team || !team.srBk) return;  // no Sr.BK on this team — nothing to do

  const sheet = wb.getSheetByName(team.name);
  if (!sheet) {
    Logger.log('applySrBkMarkerToTeamTab: tab "' + team.name + '" not found');
    return;
  }

  const srBkName = team.srBk;
  const srBkLabel = srBkName + ' (Sr. BK)';
  // Subtle tint — light blue. Uses same pattern as v4's 1:1 coverage section
  const SR_BG = '#F0F9FF';
  const SR_FG = '#0369A1';

  // Read column A across all rows that might contain the name
  const lastRow = sheet.getLastRow();
  if (lastRow < 1) return;

  const colAValues = sheet.getRange(1, 1, lastRow, 1).getValues();
  let cellsUpdated = 0;

  for (let i = 0; i < colAValues.length; i++) {
    const cellValue = String(colAValues[i][0] || '').trim();
    // Match exact name (case-sensitive — must match how writeTeamTab rendered it)
    if (cellValue === srBkName) {
      const rowNum = i + 1;
      const cell = sheet.getRange(rowNum, 1);
      cell.setValue(srBkLabel);
      cell.setBackground(SR_BG);
      cell.setFontColor(SR_FG);
      cellsUpdated++;
    }
  }

  if (cellsUpdated > 0) {
    Logger.log('applySrBkMarkerToTeamTab: ' + team.name + ' — updated ' + cellsUpdated +
      ' cell(s) for Sr.BK ' + srBkName);
  } else {
    Logger.log('applySrBkMarkerToTeamTab: ' + team.name + ' — Sr.BK ' + srBkName +
      ' not found in column A');
  }
}

/**
 * Apply Sr.BK marker to all team tabs after writes are complete.
 * Called from the main runner after the writeTeamTab loop.
 */
function applySrBkMarkersToAllTeams(wb) {
  Object.keys(CONFIG.TEAMS).forEach(function(teamKey) {
    try {
      applySrBkMarkerToTeamTab(wb, teamKey);
    } catch (e) {
      Logger.log('applySrBkMarkersToAllTeams error for ' + teamKey + ': ' + e.message);
    }
  });
}
// ════════════════════════════════════════════════════════════════════════════
// V5 MANAGER SCORE — Phase 8
// v4's compileManagerScore hardcodes ['BUDGET_BEAVERS', 'SCARLET_LEDGERS', ...]
// which doesn't exist in v5 (now BL, RDR, VV). v5 uses Object.keys(CONFIG.TEAMS)
// to handle whatever team set is loaded from roster.
//
// This is a near-copy of v4's compileManagerScore with two changes:
//   1. teamKeys = Object.keys(CONFIG.TEAMS)  (dynamic instead of hardcoded)
//   2. teamAvgs filter handles missing checkdowns gracefully
// ════════════════════════════════════════════════════════════════════════════

function compileManagerScoreV5(data, ranges) {
  const teamKeys = Object.keys(CONFIG.TEAMS);

  // 1. Overall team health (50%) — avg of all team health scores
  const teamHealthScores = teamKeys
    .map(function(k) {
      try {
        return computeTeamHealthScore(k, data).score;
      } catch (e) {
        Logger.log('compileManagerScoreV5: error computing health for ' + k + ': ' + e.message);
        return null;
      }
    })
    .filter(function(s) { return s !== null; });

  const avgTeamHealth = teamHealthScores.length > 0
    ? Math.round(teamHealthScores.reduce(function(a, b) { return a + b; }, 0) / teamHealthScores.length)
    : 0;
  const teamHealthScore = avgTeamHealth * 0.5;

  // 2. Manager TL 1:1 completion (30%) — same logic as v4
  const standardTLs = [];
  Object.values(CONFIG.TEAMS).forEach(function(team) {
    if (team.tlName   && standardTLs.indexOf(team.tlName)   === -1) standardTLs.push(team.tlName);
    if (team.baTlName && standardTLs.indexOf(team.baTlName) === -1) standardTLs.push(team.baTlName);
  });

  const weeks4 = [ranges.w4, ranges.w3, ranges.w2, ranges.w1];
  let tlWeeksMet = 0;
  const tlWeekDetails = {};

  standardTLs.forEach(function(tl) {
    const team = Object.values(CONFIG.TEAMS).find(function(t) { return t.tlName === tl; });
    const tlAliases = (team && team.tlSubmitAliases) || [];
    const baTlName  = (team && team.baTlName) || null;
    const weeksMet = [];

    weeks4.forEach(function(w) {
      const mgrMet = data.oneOnOnes.mgrTl1on1s.some(function(x) {
        const dateToCheck = x.meetingDate && x.meetingDate instanceof Date && !isNaN(x.meetingDate)
          ? x.meetingDate : x.timestamp;
        if (!inRange(dateToCheck, w.start, w.end)) return false;
        return nameMatch(x.title, tl) || nameMatch(x.submittedBy, tl) ||
          (baTlName && nameMatch(x.title, baTlName)) ||
          tlAliases.some(function(a) { return norm(x.title).includes(norm(a)); });
      });

      const judyTlNormsForScore = standardTLs.map(function(t) { return norm(t); });
      const downlineMet = data.oneOnOnes.downline1on1s.some(function(x) {
        const dateToCheck = x.meetingDate && x.meetingDate instanceof Date && !isNaN(x.meetingDate)
          ? x.meetingDate : x.timestamp;
        if (!inRange(dateToCheck, w.start, w.end)) return false;
        var subNorm = norm(x.submittedBy || '');
        var submittedByJudyTl = judyTlNormsForScore.some(function(n) {
          return subNorm.includes(n) || (subNorm.length > 4 && n.includes(subNorm));
        });
        if (submittedByJudyTl) return false;
        return nameMatch(x.title, tl) ||
          (baTlName && nameMatch(x.title, baTlName)) ||
          tlAliases.some(function(a) { return norm(x.title).includes(norm(a)); });
      });

      const met = mgrMet || downlineMet;
      if (met) tlWeeksMet++;
      weeksMet.push({ week: w, met: met, downlineCovered: !mgrMet && downlineMet });
    });

    tlWeekDetails[tl] = weeksMet;
  });

  const totalPossible = standardTLs.length * 4;
  const judyOneOnOnePct = totalPossible > 0
    ? Math.round((tlWeeksMet / totalPossible) * 100) : 0;
  const tlsMet = standardTLs.filter(function(tl) {
    return tlWeekDetails[tl] && tlWeekDetails[tl].some(function(w) { return w.met; });
  }).length;
  const oneOnOneScore = judyOneOnOnePct * 0.3;

  // 3. Overall team compliance (20%) — avg of all teams' 4-week rolling avg
  const teamAvgs = teamKeys
    .map(function(k) { return data.checkdowns[k] ? data.checkdowns[k].team4wAvg : null; })
    .filter(function(a) { return a !== null && a !== undefined; });
  const overallCompliance = teamAvgs.length > 0
    ? Math.round(teamAvgs.reduce(function(a, b) { return a + b; }, 0) / teamAvgs.length)
    : 0;
  const complianceScore = overallCompliance * 0.2;

  // Tech tickets — overridden after this returns, but compute v4-shape values
  const tickets = data.techTickets || [];
  const handledCount = tickets.filter(function(t) { return t.handled; }).length;
  const handledPct = tickets.length === 0 ? 100 : Math.round((handledCount / tickets.length) * 100);

  const total = Math.round(teamHealthScore + oneOnOneScore + complianceScore);
  const grade = total >= 90 ? 'A' : total >= 80 ? 'B' : total >= 70 ? 'C' : 'D';
  const gradeLabel = total >= 90 ? 'Excellent' : total >= 80 ? 'Strong'
    : total >= 70 ? 'Developing' : 'Needs Attention';
  const gradeColor = total >= 90 ? CONFIG.C.GREEN_SOLID
    : total >= 80 ? '#1D4ED8'
    : total >= 70 ? CONFIG.C.AMBER_SOLID
    : CONFIG.C.RED_SOLID;

  return {
    score: total,
    grade: grade,
    gradeLabel: gradeLabel,
    gradeColor: gradeColor,
    avgTeamHealth: avgTeamHealth,
    judyOneOnOnePct: judyOneOnOnePct,
    tlsMet: tlsMet,
    tlWeeksMet: tlWeeksMet,
    totalPossible: totalPossible,
    tlWeekDetails: tlWeekDetails,
    overallCompliance: overallCompliance,
    handledPct: handledPct,
    ticketCount: tickets.length,
    handledCount: handledCount,
  };
}
// ════════════════════════════════════════════════════════════════════════════
// V5 WRITER OVERRIDES — Phase 9
// 
// v4's display functions hardcode the team key list as 4 specific values.
// v5 uses Object.keys(CONFIG.TEAMS) to handle whatever team set is loaded
// from the roster (currently 3: BL, RDR, VV — was 4 pre-merge).
//
// Each function below is a near-copy of its v4 counterpart with:
//   1. Function renamed with V5 suffix
//   2. teamKeys array replaced with Object.keys(CONFIG.TEAMS)
//   3. Manager score lookup uses managerScoreV5 (already in Phase 8)
//
// NOTE: archiveWeeklyInput and createGmailDrafts are NOT here:
//   - createGmailDrafts: replaced by createGmailDraftsV5 (Phase 5)
//   - archiveWeeklyInput: only runs from menu Submit Week, not during scan
//     Will be handled separately when Judy starts using v5 in production.
//   - runAiAnalysis_: skipped per Judy's request (Karen will rebuild later)
// ════════════════════════════════════════════════════════════════════════════

function writeSummaryDashboardV5(wb, data, ranges) {
  SpreadsheetApp.flush(); // ensure prior operations are committed before writing
  const sheet = getOrCreateTab(wb, 'Summary Dashboard', 0);
  const { lwStart, lwEnd, twStart, twEnd } = ranges;
  const C = CONFIG.C;
  const TEAMS = CONFIG.TEAMS;
  const teamKeys = Object.keys(CONFIG.TEAMS);  // v5: dynamic from roster
  let r = 1;

  // Sheet setup
  sheet.setFrozenRows(3);
  try {
    sheet.setColumnWidth(1, 180);  // Team name
    sheet.setColumnWidth(2, 20);   // spacer
    sheet.setColumnWidth(3, 70);   // LW%
    sheet.setColumnWidth(4, 70);   // TW%
    sheet.setColumnWidth(5, 70);   // Trend
    sheet.setColumnWidth(6, 60);   // 1:1s
    sheet.setColumnWidth(7, 20);   // spacer
    sheet.setColumnWidth(8, 60);   // Flags
    sheet.setColumnWidth(9, 280);  // Notes
    sheet.setColumnWidths(10, 5, 80); // remaining
  } catch(e) {}

  // Title
  safeRange(sheet, r, 1, 12).setValue('FRIDAY OPS SCAN — SUMMARY DASHBOARD   ·   LW: ' + fmtDate(lwStart) + '-' + fmtDate(lwEnd) + '   ·   TW: ' + fmtDate(twStart) + '-' + fmtDate(twEnd));
  sheet.getRange(r, 1).setBackground(C.NAVY); sheet.getRange(r, 1).setFontColor(C.WHITE); sheet.getRange(r, 1).setFontSize(13); sheet.getRange(r, 1).setFontWeight('bold'); sheet.getRange(r, 1).setHorizontalAlignment('center');
  sheet.setRowHeight(r, 38); r += 2;

  // Manager Score
  const ms = data.managerScore;
  if (ms) {
    sectionBar(sheet, r, 'MANAGER PERFORMANCE OVERVIEW — ' + ((CONFIG.MANAGER_PROFILE && CONFIG.MANAGER_PROFILE.name) || CONFIG.MANAGER_POD || 'MANAGER').toUpperCase(), 12, '#1E3A5F'); r++;
    // Label row
    cell(sheet, r, 1,  'MANAGER SCORE',    '#EFF6FF',    C.BLUE,     true, 9, 2);
    cell(sheet, r, 3,  'AVG TEAM HEALTH',  C.LIGHT_GRAY, C.MID_GRAY, true, 9, 2);
    cell(sheet, r, 5,  'TL 1:1 COVERAGE',  C.LIGHT_GRAY, C.MID_GRAY, true, 9, 2);
    cell(sheet, r, 7,  'TEAM COMPLIANCE',  C.LIGHT_GRAY, C.MID_GRAY, true, 9, 2);
    cell(sheet, r, 9,  'TECH TICKETS',     C.LIGHT_GRAY, C.MID_GRAY, true, 9, 3);
    sheet.setRowHeight(r, 18); r++;
    // Value row
    safeRange(sheet, r, 1, 2).setValue(`${ms.grade}  ${ms.score}`).setBackground(ms.gradeColor).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(26).setHorizontalAlignment('center').setVerticalAlignment('middle');
    safeRange(sheet, r, 3, 2).setValue(`${ms.avgTeamHealth}`).setBackground(ms.gradeColor).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(22).setHorizontalAlignment('center').setVerticalAlignment('middle');
    safeRange(sheet, r, 5, 2).setValue(`${ms.tlsMet}/4 TLs`).setBackground(complianceColor(ms.judyOneOnOnePct)).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(22).setHorizontalAlignment('center').setVerticalAlignment('middle');
    safeRange(sheet, r, 7, 2).setValue(`${ms.overallCompliance}%`).setBackground(complianceColor(ms.overallCompliance)).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(22).setHorizontalAlignment('center').setVerticalAlignment('middle');
    // Tech tickets tile: three-line format per Judy's spec
    //   Line 1: "7 claimed by me · 2 fully closed"   (your ownership + true completion)
    //   Line 2: "9 reported by team · 2 fully closed" (team hygiene + true completion)
    //   Line 3: "of 16 org-wide"                      (context)
    // Note: "fully closed" = Status field literally contains "Closed" (Closed — Resolved, etc.)
    //       Since most claimed tickets stay "In Progress", this gap shows work-in-flight.
    const ttLine1 = `${ms.myClaimedTotal} claimed by me  ·  ${ms.myClaimedFullyClosed} fully closed`;
    const ttLine2 = `${ms.ticketCount} reported by team  ·  ${ms.teamFullyClosed} fully closed`;
    const ttLine3 = `of ${ms.totalOrgTickets} org-wide`;
    const ttCombined = ttLine1 + '\n' + ttLine2 + '\n' + ttLine3;
    safeRange(sheet, r, 9, 3).setValue(ttCombined)
      .setBackground(complianceColor(ms.handledPct)).setFontColor(C.WHITE)
      .setFontWeight('bold').setFontSize(11)
      .setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setWrap(true);
    sheet.setRowHeight(r, 56); r++;  // taller to accommodate 3-line tech ticket tile
    // Sub-label row
    cell(sheet, r, 1, ms.gradeLabel,              '#EFF6FF',    ms.gradeColor, true,  8, 2);
    cell(sheet, r, 3, 'avg of all 4 teams (50%)', C.LIGHT_GRAY, C.MID_GRAY,   false, 8, 2);
    cell(sheet, r, 5, `${ms.judyOneOnOnePct}% (30%)`, C.LIGHT_GRAY, C.MID_GRAY, false, 8, 2);
    cell(sheet, r, 7, '4-wk rolling (20%)',        C.LIGHT_GRAY, C.MID_GRAY,   false, 8, 2);
    cell(sheet, r, 9, 'mine \u00b7 team \u00b7 closed status', C.LIGHT_GRAY, C.MID_GRAY,   false, 8, 3);
    sheet.setRowHeight(r, 14); r += 2;
  }

  // Team rollup
  sectionBar(sheet, r, 'TEAM COMPLIANCE ROLLUP', 12); r++;
  tableHeader(sheet, r, ['Team', '', 'LW %', 'TW %', '4-Wk Avg', 'Trend', '1:1s', 'OOO', 'Flags', 'Health Score', 'Notes', '']);
  r++;

  for (const key of teamKeys) {
    const ckd  = data.checkdowns[key];
    const team = TEAMS[key];
    const bg   = C.LIGHT_GRAY;
    // Count unique members covered including Sr. BK
    const allMembersDash = team.srBk ? [...team.bks, team.srBk] : [...team.bks];
    // Use bk1on1Coverage — same source as health score (includes downlines)
    const teamCovDash = data.oneOnOnes.bk1on1Coverage && data.oneOnOnes.bk1on1Coverage[team.name];
    const uniqueBksWith1on1 = allMembersDash.filter(function(bk) {
      return teamCovDash && teamCovDash[bk] && teamCovDash[bk].receivedThisPeriod;
    }).length;
    const flagCount = Object.values(ckd.bks).filter(b => b.twPct < 100 || b.lwPct < 100).length;

    // Use canonical computeTeamHealthScore — score derived from coverage grid, always matches team tabs
    const thsSummary = computeTeamHealthScore(key, data);
    const hScore     = thsSummary.score;
    const hBg       = hScore >= 85 ? C.GREEN_BG  : hScore >= 65 ? C.AMBER_BG  : C.RED_BG;
    const hFg       = hScore >= 85 ? C.GREEN_TEXT : hScore >= 65 ? C.AMBER_TEXT : C.RED_TEXT;

    const teamOooSum = getTeamOooSummaryDashboardV5_(key, data);  // unplanned-only per Morgan
    const oooBg = teamOooSum.totalDays > 0 ? '#FFF7ED' : bg;
    const oooFg = teamOooSum.totalDays > 0 ? '#92400E' : C.MID_GRAY;
    safeRange(sheet, r, 1, 2).setValue(team.name).setBackground(bg).setFontColor(C.DARK_GRAY).setFontWeight('bold').setVerticalAlignment('middle');
    cell(sheet, r, 3, ckd.teamLwPct + '%', complianceColor(ckd.teamLwPct), C.WHITE, true, 11);
    cell(sheet, r, 4, ckd.teamTwPct + '%', complianceColor(ckd.teamTwPct), C.WHITE, true, 11);
    cell(sheet, r, 5, ckd.team4wAvg + '%', complianceColor(ckd.team4wAvg), C.WHITE, true, 11);
    cell(sheet, r, 6, ckd.teamTrend, bg, ckd.teamTrend === '▲' ? C.GREEN_TEXT : ckd.teamTrend === '▼' ? C.RED_TEXT : C.MID_GRAY, true, 13);
    safeRange(sheet, r, 7, 1).setValue(uniqueBksWith1on1 + '/' + allMembersDash.length + ' BKs').setBackground(bg).setFontColor(C.DARK_GRAY).setHorizontalAlignment('center').setVerticalAlignment('middle');
    // OOO column — amber if any OOO days, grey dash if none
    sheet.getRange(r, 8).setValue(teamOooSum.totalDays > 0 ? teamOooSum.totalDays + 'd' : '—')
      .setBackground(oooBg).setFontColor(oooFg).setFontWeight('bold').setFontSize(10)
      .setHorizontalAlignment('center').setVerticalAlignment('middle');
    cell(sheet, r, 9, flagCount > 0 ? flagCount : '✓', flagCount > 0 ? C.RED_SOLID : C.GREEN_SOLID, C.WHITE, true, 11);
    // Health score badge
    sheet.getRange(r, 10).setValue(hScore + ' — ' + (hScore >= 85 ? 'HEALTHY' : hScore >= 65 ? 'WATCH' : 'AT RISK')).setBackground(hBg).setFontColor(hFg).setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle');
    // TW warning in notes column on summary dashboard
    var twDropSumm = ckd.team4wAvg - ckd.teamTwPct;
    if (twDropSumm >= 10) {
      sheet.getRange(r, 11).setValue('⚠️ TW -' + twDropSumm + 'pp vs avg')
        .setBackground('#FEF3C7').setFontColor('#92400E').setFontSize(9).setFontWeight('bold')
        .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
    } else {
      sheet.getRange(r, 11).setBackground(bg);
    }
    sheet.setRowHeight(r, 28); r++;
  }
  r++;

  // Flags
  sectionBar(sheet, r, '⚠ NON-COMPLIANCE FLAGS', 12, C.RED_SOLID); r++;
  tableHeader(sheet, r, ['BK Name', 'Team', 'LW %', 'TW %', 'Issue / Severity', '', '', '', '', '', '', '']);
  r++;
  let flagsFound = false;
  for (const key of teamKeys) {
    const ckd = data.checkdowns[key];
    const team = TEAMS[key];
    for (const [bkName, bkData] of Object.entries(ckd.bks)) {
      if (bkData.lwPct < 100 || bkData.twPct < 100) {
        flagsFound = true;
        const critical = bkData.lwPct === 0 && bkData.twPct === 0;
        const bg = critical ? C.RED_SOLID : C.AMBER_SOLID;
        cell(sheet, r, 1, bkName, bg, C.WHITE, false, 10);
        cell(sheet, r, 2, team.name, bg, C.WHITE, false, 10);
        cell(sheet, r, 3, `${bkData.lwPct}%`, complianceColor(bkData.lwPct), C.WHITE, true, 10);
        cell(sheet, r, 4, `${bkData.twPct}%`, complianceColor(bkData.twPct), C.WHITE, true, 10);
        const msg = critical ? '⚠ CRITICAL — 0% both weeks — escalation required'
          : bkData.twPct === 0 ? '⚠ TW: No submissions this week'
          : bkData.lwPct === 0 ? '⚠ LW: No submissions last week'
          : `Partial — review missed days`;
        sheet.getRange(r, 5).setValue(msg).setBackground(bg).setFontColor(C.WHITE).setFontSize(10).setVerticalAlignment('middle');
        r++;
      }
    }
  }
  if (!flagsFound) {
    safeRange(sheet, r, 1, 14).setValue('✓ No non-compliance flags this period').setBackground(C.GREEN_BG).setFontColor(C.GREEN_TEXT).setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
    r++;
  }
  r++;

  // Tech Tickets — TWO SECTIONS per Judy's spec (2026-05-04)
  //   1. MY TEAM'S TICKETS — reported by my BKs (any status, any handler)
  //   2. TICKETS I'M HANDLING — claimed by me (any reporter)
  // Pull from data.techTicketScope which has both lists pre-filtered

  const ts = data.techTicketScope || {};
  const myTeamTickets   = ts.teamTickets || [];
  const myClaimedTickets = ts.myClaimedTickets || [];

  // ── SECTION 1: MY TEAM'S TICKETS ──────────────────────────────────────────
  sectionBar(sheet, r, 'MY TEAM\u2019S TICKETS — Reported by My BKs', 12, '#0A2443'); r++;
  tableHeader(sheet, r, ['Date', 'Reporter', 'Source Team', 'Status', 'Blocker?', 'Time-to-Claim', 'Claimed By', 'Issue', '', '', '', '']);
  r++;
  if (myTeamTickets.length === 0) {
    safeRange(sheet, r, 1, 12).setValue('\u2713 No tickets reported by my team this period').setBackground(C.GREEN_BG).setFontColor(C.GREEN_TEXT).setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle'); r++;
  } else {
    // Sort: unclaimed first, then by date (newest first)
    const sorted = myTeamTickets.slice().sort(function(a, b) {
      if (a.handled !== b.handled) return a.handled ? 1 : -1;
      const ad = a.timestamp instanceof Date ? a.timestamp : new Date(a.timestamp || 0);
      const bd = b.timestamp instanceof Date ? b.timestamp : new Date(b.timestamp || 0);
      return bd - ad;
    });
    for (const t of sorted) {
      const isBlocker = norm(t.blocker || '').startsWith('y') || t.blocker === true;
      const isUnclaim = !t.handled;
      const bg = isBlocker ? '#FEE2E2' : (isUnclaim ? '#FFF7ED' : C.OFF_WHITE);
      const statusText = t.status || (t.handled ? 'Closed' : 'Open');
      const statusBg = t.handled ? C.GREEN_SOLID : C.AMBER_SOLID;

      cell(sheet, r, 1, fmtDate(t.timestamp), bg, C.DARK_GRAY, false, 10);
      cell(sheet, r, 2, fmtReporter(t.reporter), bg, C.DARK_GRAY, false, 10);
      cell(sheet, r, 3, t.sourceTeam || '', bg, C.MID_GRAY, false, 9);
      cell(sheet, r, 4, statusText, statusBg, C.WHITE, true, 9);
      cell(sheet, r, 5, isBlocker ? 'YES' : 'No', isBlocker ? C.RED_SOLID : bg, isBlocker ? C.WHITE : C.MID_GRAY, isBlocker, 9);
      cell(sheet, r, 6, fmtTimeToClaim(t), bg, C.DARK_GRAY, false, 9);
      cell(sheet, r, 7, t.claimedBy || (isUnclaim ? '(unclaimed)' : ''), bg, isUnclaim ? '#92400E' : C.DARK_GRAY, isUnclaim, 9);
      sheet.getRange(r, 8, 1, 5).merge()
        .setValue(String(t.issue || '').substring(0, 400))
        .setBackground(bg).setFontColor(C.DARK_GRAY).setFontSize(9)
        .setVerticalAlignment('top').setWrap(true);
      sheet.setRowHeight(r, 50);
      r++;
    }
  }
  r++;

  // ── SECTION 2: TICKETS I'M HANDLING ───────────────────────────────────────
  sectionBar(sheet, r, 'TICKETS I\u2019M HANDLING — Claimed by Me', 12, '#0A2443'); r++;
  tableHeader(sheet, r, ['Date', 'Reporter', 'Source Team', 'Status', 'Time-to-Claim', 'Issue', '', '', '', '', '', '']);
  r++;
  if (myClaimedTickets.length === 0) {
    safeRange(sheet, r, 1, 12).setValue('No tickets claimed by me this period').setBackground(C.LIGHT_GRAY).setFontSize(10).setVerticalAlignment('middle'); r++;
  } else {
    // Sort: open first, then by date (newest first)
    const sortedMine = myClaimedTickets.slice().sort(function(a, b) {
      if (a.handled !== b.handled) return a.handled ? 1 : -1;
      const ad = a.timestamp instanceof Date ? a.timestamp : new Date(a.timestamp || 0);
      const bd = b.timestamp instanceof Date ? b.timestamp : new Date(b.timestamp || 0);
      return bd - ad;
    });
    for (const t of sortedMine) {
      const isUnclaim = !t.handled;
      const bg = isUnclaim ? '#FFF7ED' : C.OFF_WHITE;
      const statusText = t.status || (t.handled ? 'Closed' : 'Open');
      const statusBg = t.handled ? C.GREEN_SOLID : C.AMBER_SOLID;

      cell(sheet, r, 1, fmtDate(t.timestamp), bg, C.DARK_GRAY, false, 10);
      cell(sheet, r, 2, fmtReporter(t.reporter), bg, C.DARK_GRAY, false, 10);
      cell(sheet, r, 3, t.sourceTeam || '', bg, C.MID_GRAY, false, 9);
      cell(sheet, r, 4, statusText, statusBg, C.WHITE, true, 9);
      cell(sheet, r, 5, fmtTimeToClaim(t), bg, C.DARK_GRAY, false, 9);
      sheet.getRange(r, 6, 1, 7).merge()
        .setValue(String(t.issue || '').substring(0, 400))
        .setBackground(bg).setFontColor(C.DARK_GRAY).setFontSize(9)
        .setVerticalAlignment('top').setWrap(true);
      sheet.setRowHeight(r, 50);
      r++;
    }
  }
  r++;

  // TL Verification Summary
  sectionBar(sheet, r, 'TL VERIFICATION SUMMARY', 12); r++;

  // Verification detail note
  sheet.getRange(r, 1)
    .setValue('Note: Detailed verification items appear on each team tab. Summary below covers flags only.')
    .setBackground('#EFF6FF').setFontColor('#1E40AF').setFontSize(9).setFontStyle('italic').setVerticalAlignment('middle');
  r++;

  // BizSolDetach
  sheet.getRange(r, 1).setValue('BizSolDetach').setFontWeight('bold').setFontSize(10).setBackground('#E8F0FE').setFontColor(C.NAVY).setVerticalAlignment('middle'); r++;
  tableHeader(sheet, r, ['TL', 'Org ID', 'Submitted', 'Responded?', 'Response Time', '', '', '', '', '', '', '']); r++;
  if (data.tlVerification.bizsolItems.length === 0) {
    safeRange(sheet, r, 1, 14).setValue('No BizSolDetach items tagged to Judy\'s TLs this period').setBackground(C.LIGHT_GRAY).setFontSize(10).setVerticalAlignment('middle'); r++;
  } else {
    let bizIdx = 0;
    for (const item of data.tlVerification.bizsolItems) {
      const statusBg = item.statusColor || responseTimeColor(item.responseHrs);
      const rowBg    = bizIdx % 2 === 0 ? C.WHITE : C.OFF_WHITE;
      cell(sheet, r, 1, item.tl,               rowBg, C.DARK_GRAY, false, 10);
      cell(sheet, r, 2, String(item.orgId),     rowBg, C.DARK_GRAY, false, 10);
      cell(sheet, r, 3, fmtDate(item.submittedTs), rowBg, C.MID_GRAY, false, 10);
      // Status cell only gets the color
      const statusLabel = item.responded ? '✓ Responded' : '✗ No Response — FLAG';
      const rt = item.responseHrs !== null ? ` (${Math.round(item.responseHrs)} biz hrs)` : '';
      cell(sheet, r, 4, statusLabel + rt, statusBg, C.WHITE, true, 10, 9);
      r++; bizIdx++;
    }
  }
  r++;

  // Maintenance Launch
  safeRange(sheet, r, 1, 14).setValue('Maintenance Launch Acknowledgments').setFontWeight('bold').setFontSize(10).setBackground('#E8F0FE').setFontColor(C.NAVY).setVerticalAlignment('middle'); r++;
  tableHeader(sheet, r, ['TL', 'Team', 'Org ID', 'Type', 'Submitted', 'Acknowledged?', 'Response Time', '', '', '', '', '']); r++;
  const allLaunch = [
    ...data.tlVerification.historicalItems.map(x => ({ ...x, type: 'Historical' })),
    ...data.tlVerification.reassignItems.map(x => ({ ...x, type: 'Reassignment' })),
  ];
  if (allLaunch.length === 0) {
    safeRange(sheet, r, 1, 14).setValue('No maintenance launch items this period').setBackground(C.LIGHT_GRAY).setFontSize(10).setVerticalAlignment('middle'); r++;
  } else {
    let launchIdx = 0;
    for (const item of allLaunch) {
      const statusBg = item.statusColor || responseTimeColor(item.hrs);
      const rowBg    = launchIdx % 2 === 0 ? C.WHITE : C.OFF_WHITE;
      cell(sheet, r, 1, item.tl,           rowBg, C.DARK_GRAY, false, 10);
      cell(sheet, r, 2, item.team,          rowBg, C.DARK_GRAY, false, 10);
      cell(sheet, r, 3, String(item.orgId), rowBg, C.DARK_GRAY, false, 10);
      cell(sheet, r, 4, item.type,          rowBg, C.MID_GRAY,  false, 10);
      cell(sheet, r, 5, fmtDate(item.subTs),rowBg, C.MID_GRAY,  false, 10);
      const actionWord = item.type === 'Reassignment' ? 'Claimed' : 'Acknowledged';
      const statusLabel = item.acked ? `✓ ${actionWord}` : `✗ Not ${actionWord} — FLAG`;
      const rt = item.hrs !== null ? ` (${Math.round(item.hrs)}h)` : '';
      cell(sheet, r, 6, statusLabel + rt, statusBg, C.WHITE, true, 10, 7);
      r++; launchIdx++;
    }
  }

  // Column widths
  [160,110,75,75,70,80,80,65,160,110,110,110].forEach((w, i) => sheet.setColumnWidth(i+1, w));
}


function write1on1ExecutiveV5(wb, data, ranges, idx) {
  const sheet = getOrCreateTab(wb, '1-1 Executive View', idx);
  const C = CONFIG.C;
  const TEAMS = CONFIG.TEAMS;
  const teamKeys = Object.keys(CONFIG.TEAMS);  // v5: dynamic from roster
  const { lwStart, lwEnd, twStart, twEnd } = ranges;
  let r = 1;


  safeRange(sheet, r, 1, 10).setValue('1-1 EXECUTIVE VIEW   ·   LW: ' + fmtDate(lwStart) + '-' + fmtDate(lwEnd) + '   ·   TW: ' + fmtDate(twStart) + '-' + fmtDate(twEnd));
  sheet.getRange(r, 1).setBackground(C.NAVY); sheet.getRange(r, 1).setFontColor(C.WHITE); sheet.getRange(r, 1).setFontSize(13); sheet.getRange(r, 1).setFontWeight('bold'); sheet.getRange(r, 1).setHorizontalAlignment('center');
  sheet.setRowHeight(r, 38); r += 2;

  // ── MANAGER SCORE (top of executive view) ──
  const ms = data.managerScore;
  if (ms) {
    sectionBar(sheet, r, 'MANAGER SCORE — ' + ((CONFIG.MANAGER_PROFILE && CONFIG.MANAGER_PROFILE.name) || CONFIG.MANAGER_POD || 'MANAGER').toUpperCase(), 10, '#1E3A5F'); r++;
    tableHeader(sheet, r, ['Manager Score', 'Grade', 'Team Compliance', 'TL 1:1s', 'Tech Tickets', '', '', '', '', '']); r++;
    sheet.getRange(r, 1).setValue(ms.score).setBackground(ms.gradeColor).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(16).setHorizontalAlignment('center').setVerticalAlignment('middle');
    sheet.getRange(r, 2).setValue(`${ms.grade} — ${ms.gradeLabel}`).setBackground(ms.gradeColor).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center').setVerticalAlignment('middle');
    cell(sheet, r, 3, `${ms.overallCompliance}%  avg all teams`, complianceBg(ms.overallCompliance), complianceTextColor(ms.overallCompliance), true, 10);
    cell(sheet, r, 4, `${ms.tlsMet}/4 TLs met (${ms.judyOneOnOnePct}%)`, complianceBg(ms.judyOneOnOnePct), complianceTextColor(ms.judyOneOnOnePct), true, 10);
    cell(sheet, r, 5, `${ms.handledCount}/${ms.ticketCount} handled (${ms.handledPct}%)`, complianceBg(ms.handledPct), complianceTextColor(ms.handledPct), true, 10);
    sheet.getRange(r, 6).setBackground(C.LIGHT_GRAY);
    sheet.setRowHeight(r, 32); r += 2;
  }

  // ── TEAM HEALTH SCORECARD (top of executive view) ──
  sectionBar(sheet, r, 'TEAM HEALTH SCORECARD  —  4-WEEK ROLLING VIEW', 10); r++;
  tableHeader(sheet, r, ['Team', 'TL', 'Health Score', 'Grade', '4-Wk Avg', 'LW %', 'TW %', '1:1 Consistency', 'Critical Flags', 'Direction']); r++;

  for (const key of teamKeys) {
    const team = TEAMS[key];
    const ckd  = data.checkdowns[key];
    const ths  = computeTeamHealthScore(key, data);
    const rowBg = C.WHITE;

    cell(sheet, r, 1, team.name,    rowBg, C.DARK_GRAY, true,  10);
    cell(sheet, r, 2, team.tlName,  rowBg, C.MID_GRAY,  false, 9);
    // Score badge
    sheet.getRange(r, 3).setValue(ths.score).setBackground(ths.gradeColor).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(13).setHorizontalAlignment('center').setVerticalAlignment('middle');
    // Grade
    sheet.getRange(r, 4).setValue(ths.grade + ' — ' + ths.gradeLabel).setBackground(ths.gradeColor).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle');
    // 4-week avg
    cell(sheet, r, 5, ckd.team4wAvg + '%', complianceBg(ckd.team4wAvg), complianceTextColor(ckd.team4wAvg), true, 11);
    cell(sheet, r, 6, ckd.teamLwPct + '%', complianceBg(ckd.teamLwPct), complianceTextColor(ckd.teamLwPct), true, 11);
    cell(sheet, r, 7, ckd.teamTwPct + '%', complianceBg(ckd.teamTwPct), complianceTextColor(ckd.teamTwPct), true, 11);
    // 1:1 consistency — derived from coverage grid (same data as team tab display)
    const consPct = ths.oneOnOnePct;
    const consBg  = consPct === 100 ? C.GREEN_BG : consPct >= 75 ? '#EFF6FF' : C.AMBER_BG;
    const consFg  = consPct === 100 ? C.GREEN_TEXT : consPct >= 75 ? C.BLUE : C.AMBER_TEXT;
    // Count weeks where any BK received a 1:1
    const teamCov = data.oneOnOnes.bk1on1Coverage && data.oneOnOnes.bk1on1Coverage[team.name];
    const allMems = team.srBk ? team.bks.concat([team.srBk]) : team.bks;
    const weeksCov = [0,1,2,3].filter(function(wi) {
      return teamCov && allMems.some(function(bk) { return teamCov[bk] && teamCov[bk].weeks[wi] && teamCov[bk].weeks[wi].received; });
    });
    const consDisplay = weeksCov.length + '/4 weeks (' + consPct + '%)';
    cell(sheet, r, 8, consDisplay, consBg, consFg, true, 10);
    // Critical flags
    const critBg = ths.criticalCount === 0 ? C.GREEN_BG : C.RED_BG;
    const critFg = ths.criticalCount === 0 ? C.GREEN_TEXT : C.RED_TEXT;
    cell(sheet, r, 9, ths.criticalCount === 0 ? 'None' : `${ths.criticalCount} BK(s)`, critBg, critFg, true, 10);
    // 4-week direction
    const sparkPcts2 = [ckd.w4, ckd.w3, ckd.w2, ckd.w1].map((w, i) => {
      const vals = Object.values(ckd.bks).map(b => [b.w4Pct, b.w3Pct, b.w2Pct, b.w1Pct][i]).filter(p => p !== null);
      return vals.length > 0 ? Math.round(vals.reduce((a,b) => a+b,0)/vals.length) : null;
    });
    const spark = sparkPcts2.map(p => p !== null ? p+'%' : '—').join(' → ');
    cell(sheet, r, 10, spark, C.LIGHT_GRAY, C.DARK_GRAY, false, 9);
    sheet.setRowHeight(r, 28);
    r++;
  }
  r += 2;

  // Judy ↔ TL table
  sectionBar(sheet, r, 'JUDY ↔ TL 1:1 SUMMARY', 10); r++;
  tableHeader(sheet, r, ['TL', 'Team', 'Meeting Date', 'Team Health', 'At-Risk Reps?', 'Notes', '', '', '', '']); r++;

  for (const key of teamKeys) {
    const team = TEAMS[key];
    // Sort newest first so .find() returns the MOST RECENT meeting, not the earliest
    // Also match baTlName — Judy meets with BA TLs (Caleb/Caitlin) every week too
    const mgrTlSorted = data.oneOnOnes.mgrTl1on1s.slice().sort(function(a, b) {
      const da = a.meetingDate instanceof Date && !isNaN(a.meetingDate) ? a.meetingDate : new Date(a.timestamp || 0);
      const db = b.meetingDate instanceof Date && !isNaN(b.meetingDate) ? b.meetingDate : new Date(b.timestamp || 0);
      return db - da;
    });
    const m = mgrTlSorted.find(function(x) {
      return nameMatch(x.title, team.tlName) || nameMatch(x.submittedBy, team.tlName) ||
        (team.baTlName && (nameMatch(x.title, team.baTlName) || nameMatch(x.submittedBy, team.baTlName)));
    });
    if (m) {
      const atRisk = m.atRisk && norm(m.atRisk) !== 'no' && m.atRisk.trim().length > 2;
      const bg = atRisk ? '#FEF3C7' : C.LIGHT_GRAY;
      cell(sheet, r, 1, team.tlName, bg, C.DARK_GRAY, false, 10);
      cell(sheet, r, 2, team.name, bg, C.DARK_GRAY, false, 10);
      cell(sheet, r, 3, fmtDate(m.meetingDate), bg, C.DARK_GRAY, false, 10);
      sheet.getRange(r, 4)
        .setValue((m.teamHealth || '').trim())
        .setBackground(bg).setFontColor(C.DARK_GRAY).setFontSize(9)
        .setWrap(true).setVerticalAlignment('top');
      sheet.getRange(r, 5)
        .setValue(atRisk ? (m.atRisk || '').trim() : '✓ None')
        .setBackground(atRisk ? C.AMBER_BG : C.GREEN_BG)
        .setFontColor(atRisk ? C.AMBER_TEXT : C.GREEN_TEXT)
        .setFontWeight('bold').setFontSize(9)
        .setWrap(true).setVerticalAlignment('top');
      sheet.getRange(r, 6).setBackground(bg);
      var execRowLen = Math.max((m.teamHealth || '').length, (m.atRisk || '').length);
      sheet.setRowHeight(r, Math.min(400, Math.max(40, Math.ceil(execRowLen / 80) * 16)));
    } else {
      // Fallback: check downline1on1s for BA TL meetings (submitted via downline form)
      const downlineFallback = team.baTlName
        ? data.oneOnOnes.downline1on1s.slice().sort(function(a, b) {
            const da = a.meetingDate instanceof Date ? a.meetingDate : new Date(a.timestamp || 0);
            const db = b.meetingDate instanceof Date ? b.meetingDate : new Date(b.timestamp || 0);
            return db - da;
          }).find(function(x) {
            return nameMatch(x.title, team.baTlName) || nameMatch(x.title, team.tlName);
          })
        : null;
      if (downlineFallback) {
        cell(sheet, r, 1, team.baTlName || team.tlName, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
        cell(sheet, r, 2, team.name, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
        cell(sheet, r, 3, fmtDate(downlineFallback.meetingDate), C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
        cell(sheet, r, 4, '(via downline form)', C.LIGHT_GRAY, C.MID_GRAY, false, 9);
        cell(sheet, r, 5, '✓ None noted', C.GREEN_BG, C.GREEN_TEXT, true, 10);
        sheet.getRange(r, 6).setBackground(C.LIGHT_GRAY);
      } else {
        cell(sheet, r, 1, team.tlName, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
        cell(sheet, r, 2, team.name, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
        cell(sheet, r, 3, 'No 1:1 found', C.AMBER_SOLID, C.WHITE, true, 10);
        sheet.getRange(r, 4).setBackground(C.LIGHT_GRAY);
      }
    }
    r++;
  }
  r += 2;

  // Risk signals
  sectionBar(sheet, r, '⚠ RISK SIGNALS', 10, C.RED_SOLID); r++;
  tableHeader(sheet, r, ['Severity', 'Team', 'BK / Item', 'Signal', '', '', '', '', '', '']); r++;

  let riskFound = false;
  for (const key of teamKeys) {
    const ckd = data.checkdowns[key];
    const team = TEAMS[key];
    for (const [bkName, b] of Object.entries(ckd.bks)) {
      if (b.twPct === 0 && b.lwPct === 0) {
        riskFound = true;
        cell(sheet, r, 1, 'CRITICAL', C.RED_BG, C.RED_TEXT, true, 10);
        cell(sheet, r, 2, team.name, C.RED_BG, C.RED_TEXT, false, 10);
        cell(sheet, r, 3, bkName, C.RED_BG, C.RED_TEXT, false, 10);
        safeRange(sheet, r, 4, 7).setValue('0% compliance both weeks — escalation required').setBackground(C.RED_BG).setFontColor(C.RED_TEXT).setFontSize(10).setVerticalAlignment('middle'); r++;
      } else if (b.twPct < 60 || b.lwPct < 60) {
        riskFound = true;
        cell(sheet, r, 1, 'WATCH', C.AMBER_BG, C.AMBER_TEXT, true, 10);
        cell(sheet, r, 2, team.name, C.AMBER_BG, C.AMBER_TEXT, false, 10);
        cell(sheet, r, 3, bkName, C.AMBER_BG, C.AMBER_TEXT, false, 10);
        safeRange(sheet, r, 4, 7).setValue(`Low compliance: LW ${b.lwPct}% / TW ${b.twPct}%`).setBackground(C.AMBER_BG).setFontColor(C.AMBER_TEXT).setFontSize(10).setVerticalAlignment('middle'); r++;
      }
    }
  }
  // Filter to Judy's TLs only — TL_REP_1ON1 source contains all TLs including Karen's
  const judyTlNamesForExec = [];
  for (const key of teamKeys) {
    var t = TEAMS[key];
    if (t.tlName) judyTlNamesForExec.push(norm(t.tlName));
    if (t.baTlName) judyTlNamesForExec.push(norm(t.baTlName));
  }
  for (const x of data.oneOnOnes.tlRep1on1s) {
    // Only surface at-risk flags from Judy's TLs — skip Karen's TLs
    var submitter = norm(x.submittedBy || '');
    var isJudyTl = judyTlNamesForExec.some(function(n) { return submitter.includes(n) || n.includes(submitter); });
    if (!isJudyTl) continue;
    if (norm(x.atRisk).startsWith('y')) {
      riskFound = true;
      cell(sheet, r, 1, 'WATCH', C.AMBER_BG, C.AMBER_TEXT, true, 10);
      cell(sheet, r, 2, '(from 1:1)', C.AMBER_BG, C.AMBER_TEXT, false, 10);
      cell(sheet, r, 3, x.title, C.AMBER_BG, C.AMBER_TEXT, false, 10);
      sheet.getRange(r, 4).setValue('TL flagged rep as at-risk in 1:1 workflow').setBackground(C.AMBER_BG).setFontColor(C.AMBER_TEXT).setFontSize(10).setVerticalAlignment('middle'); r++;
    }
  }
  if (!riskFound) {
    safeRange(sheet, r, 1, 14).setValue('✓ No critical risk signals this period').setBackground(C.GREEN_BG).setFontColor(C.GREEN_TEXT).setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle'); r++;
  }
  r += 2;

  // TL→BK 1:1 coverage
  sectionBar(sheet, r, 'TL → BK 1:1 COVERAGE BY TEAM', 10); r++;
  for (const key of teamKeys) {
    const team = TEAMS[key];
    const allTlBk = data.oneOnOnes.tlRep1on1s.filter(x =>
      team.bks.some(bk => bkInTitle(x.title, bk, team.bkAliases)) || nameMatch(x.submittedBy, team.tlName)
      || (team.srBk && bkInTitle(x.title, team.srBk,
          team.srBkAliases ? Object.assign({}, team.bkAliases, team.srBkAliases) : team.bkAliases))
    );
    // Count UNIQUE members covered including Sr. BK — not total submissions
    const allMembersExec = team.srBk ? [...team.bks, team.srBk] : [...team.bks];
    const uniqueCovered  = allMembersExec.filter(bk => allTlBk.some(x => bkInTitle(x.title, bk, team.bkAliases)));
    const missingBks     = allMembersExec.filter(bk => !allTlBk.some(x => bkInTitle(x.title, bk, team.bkAliases)));
    const pct = Math.round((uniqueCovered.length / allMembersExec.length) * 100);
    const bg = pct === 100 ? C.GREEN_SOLID : pct >= 60 ? C.AMBER_SOLID : C.RED_SOLID;
    const label = uniqueCovered.length + '/' + allMembersExec.length + ' members covered (' + pct + '%)' + (missingBks.length > 0 ? '  —  Missing: ' + missingBks.join(', ') : '');
    cell(sheet, r, 1, team.name, C.LIGHT_GRAY, C.DARK_GRAY, true, 10);
    sheet.getRange(r, 2).setValue(label).setBackground(bg).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(11).setVerticalAlignment('middle');
    r++;
  }

  // Column widths — col 4 (team health notes) and col 5 (at-risk) need room to breathe
  sheet.setColumnWidth(1, 160);  // Team / TL name
  sheet.setColumnWidth(2, 130);  // Team
  sheet.setColumnWidth(3, 110);  // Meeting date
  sheet.setColumnWidth(4, 340);  // Team health / notes — wide for full text
  sheet.setColumnWidth(5, 260);  // At-risk — wide for full text
  for (var ci = 6; ci <= 10; ci++) sheet.setColumnWidth(ci, 100);
}

function writeWeeklyInputV5(wb, data, ranges, idx) {
  const sheet = getOrCreateTab(wb, 'Weekly Input', idx);
  const C = CONFIG.C;
  const TEAMS = CONFIG.TEAMS;
  const { lwStart, lwEnd, twStart, twEnd } = ranges;
  let r = 1;


  safeRange(sheet, r, 1, 8).setValue('WEEKLY INPUT   ·   LW: ' + fmtDate(lwStart) + '-' + fmtDate(lwEnd) + '   ·   TW: ' + fmtDate(twStart) + '-' + fmtDate(twEnd));
  sheet.getRange(r, 1).setBackground(C.NAVY); sheet.getRange(r, 1).setFontColor(C.WHITE); sheet.getRange(r, 1).setFontSize(12); sheet.getRange(r, 1).setFontWeight('bold'); sheet.getRange(r, 1).setHorizontalAlignment('center');
  sheet.setRowHeight(r, 36); r += 2;

  // Section 1A
  sectionBar(sheet, r, 'SECTION 1A: PM TL COMPLIANCE', 8); r++;
  tableHeader(sheet, r, ['TL', 'Team', 'LW %', 'TW %', 'Trend', 'Notes', '', '']); r++;

  const allTeamKeys = Object.keys(CONFIG.TEAMS);  // v5: dynamic from roster
  for (const key of allTeamKeys) {
    const team = TEAMS[key];
    const ckd  = data.checkdowns[key];
    cell(sheet, r, 1, `${team.tlName}${team.baTlName ? ' (PM)' : ''}`, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
    cell(sheet, r, 2, team.name, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
    cell(sheet, r, 3, `${ckd.teamLwPct}%`, complianceColor(ckd.teamLwPct), C.WHITE, true, 11);
    cell(sheet, r, 4, `${ckd.teamTwPct}%`, complianceColor(ckd.teamTwPct), C.WHITE, true, 11);
    cell(sheet, r, 5, ckd.teamTrend, C.LIGHT_GRAY, C.DARK_GRAY, true, 12);
    sheet.getRange(r, 6).setBackground(C.LIGHT_GRAY);
    r++;
  }
  r++;

  // Section 1B
  sectionBar(sheet, r, 'SECTION 1B: BA TL COMPLIANCE (Pro-Facing Outreach Only)', 8); r++;
  tableHeader(sheet, r, ['TL', 'Team', 'Type', 'Notes', '', '', '', '']); r++;
  for (const [name, teamName] of [['Caleb Wireman', 'Red Debt Redemption'], ['Caitlin McManus', 'Variance Vigilantes']]) {
    cell(sheet, r, 1, name, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
    cell(sheet, r, 2, teamName, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
    cell(sheet, r, 3, 'BA TL', C.LIGHT_GRAY, C.MID_GRAY, false, 10);
    sheet.getRange(r, 4).setValue('Outreach only — no BK checkdown counts').setBackground(C.LIGHT_GRAY).setFontColor(C.MID_GRAY).setFontSize(10).setFontStyle('italic').setVerticalAlignment('middle');
    r++;
  }
  r++;

  // Section 2: TL Verification
  sectionBar(sheet, r, 'SECTION 2: TL VERIFICATION STATUSES', 8); r++;
  tableHeader(sheet, r, ['Source', 'TL', 'Item', 'Status', '', '', '', '']); r++;

  const allVerif = [
    ...data.tlVerification.bizsolItems.map(x => ({ source: 'BizSolDetach (30d)', tl: x.tl, item: `Org ${x.orgId}`, ok: x.responded, detail: x.responded ? `✓ Responded — ${x.responseHrs !== null ? Math.round(x.responseHrs) + ' biz hrs' : ''}` : '✗ No Response — FLAG  (48 biz hr window)', color: x.statusColor || CONFIG.C.RED_SOLID })),
    ...data.tlVerification.historicalItems.map(x => ({ source: 'Historical Launch (30d)', tl: x.tl, item: `Org ${x.orgId}`, ok: x.acked, detail: x.acked ? `✓ Acknowledged — ${x.hrs !== null ? Math.round(x.hrs) + 'h' : ''}` : '✗ Not Acknowledged — FLAG', color: x.statusColor || CONFIG.C.RED_SOLID })),
    ...data.tlVerification.reassignItems.map(x => ({ source: 'Reassignment (30d)', tl: x.tl, item: `Org ${x.orgId}`, ok: x.acked, detail: x.acked ? `✓ Claimed${x.ackedBy ? ' by ' + x.ackedBy : ''} — ${x.hrs !== null ? Math.round(x.hrs) + 'h' : ''}` : '✗ Not Claimed — FLAG  (7 day window)', color: x.statusColor || CONFIG.C.RED_SOLID })),
  ];

  if (allVerif.length === 0) {
    safeRange(sheet, r, 1, 14).setValue('✓ No TL verification items this period').setBackground(C.GREEN_BG).setFontColor(C.GREEN_TEXT).setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle'); r++;
  } else {
    for (const v of allVerif) {
      cell(sheet, r, 1, v.source, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
      cell(sheet, r, 2, v.tl, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
      cell(sheet, r, 3, v.item, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
      sheet.getRange(r, 4).setValue(v.detail).setBackground(v.ok ? statusTint(v.color) : v.color).setFontColor(v.ok ? statusTintText(v.color) : C.WHITE).setFontSize(10).setVerticalAlignment('middle');
      r++;
    }
  }
  r++;

  // Section 3: Accomplishments
  sectionBar(sheet, r, 'SECTION 3: ACCOMPLISHMENTS (add manually)', 8, C.DARK_GRAY); r++;
  for (const cat of ['Ad Hoc/Reactive', 'Self-Initiated/Proactive', 'Coverage (via Steve)', 'Reporting & Deliverables', 'Process/SOP/System Build', 'Escalation Resolution']) {
    cell(sheet, r, 1, cat + ':', C.LIGHT_GRAY, C.DARK_GRAY, true, 10);
    sheet.getRange(r, 2).setBackground('#FAFAFA');
    sheet.setRowHeight(r, 28); r++;
  }
  r++;

  // Section 4: Pending
  sectionBar(sheet, r, 'SECTION 4: PENDING ITEMS', 8, C.DARK_GRAY); r++;
  for (let i = 0; i < 6; i++) { sheet.getRange(r, 1).setBackground('#FAFAFA'); sheet.setRowHeight(r, 26); r++; }
  r++;

  // Additional Notes
  sectionBar(sheet, r, 'ADDITIONAL NOTES', 8, C.DARK_GRAY); r++;
  for (let i = 0; i < 4; i++) { sheet.getRange(r, 1).setBackground('#FAFAFA'); sheet.setRowHeight(r, 26); r++; }
  r++;

  // ── SECTION 5: OOO SUMMARY ─────────────────────────────────
  // PART A: Auto-detected unplanned callouts (read-only, from Unplanned OOO sheet)
  // PART B: Planned PTO override — enter specific dates from Deputy (one row per person)
  // PART C: TL context — for TLs who missed 1:1s

  sectionBar(sheet, r, 'SECTION 5: OOO & PTO OVERRIDES', 8, '#1E3A5F'); r++;

  // ── PART A: Auto-detected callouts ───────────────────────────
  safeRange(sheet, r, 1, 8)
    .setValue('PART A — Auto-detected unplanned OOO (read-only). Source: Unplanned OOO sheet only. Scheduled PTO still excludes from compliance % on team tabs but is not shown here per Morgan\u2019s spec.')
    .setBackground('#EFF6FF').setFontColor('#1D4ED8').setFontSize(9).setFontStyle('italic').setVerticalAlignment('middle');
  sheet.setRowHeight(r, 18); r++;

  ['Team Member', 'Team', 'OOO Date Range (days excluded)', 'Reason / Leave Type', 'Source'].forEach(function(h, i) {
    sheet.getRange(r, i + 1).setValue(h)
      .setBackground('#334155').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(9)
      .setVerticalAlignment('middle').setHorizontalAlignment('center');
  });
  sheet.setRowHeight(r, 20); r++;

  const oooData = data.unplannedOooDashboard || data.unplannedOoo || [];

  if (oooData.length === 0) {
    safeRange(sheet, r, 1, 5)
      .setValue('No unplanned OOO entries found in the 4-week window.')
      .setBackground('#F8FAFC').setFontColor('#64748B').setFontSize(9).setFontStyle('italic').setVerticalAlignment('middle');
    sheet.setRowHeight(r, 20); r++;
  } else {
    const oooGrouped = {};
    oooData.forEach(function(item) {
      if (!oooGrouped[item.teamMember]) {
        oooGrouped[item.teamMember] = { dates: [], reason: item.reason || '', submittedBy: item.submittedBy || '', oooType: item.oooType || '' };
      }
      (item.oooDates || []).forEach(function(d) {
        if (!oooGrouped[item.teamMember].dates.includes(d)) oooGrouped[item.teamMember].dates.push(d);
      });
    });

    let oooIdx = 0;
    Object.keys(oooGrouped).forEach(function(person) {
      const info = oooGrouped[person];
      let teamName = '';
      Object.keys(CONFIG.TEAMS).forEach(function(key) {
        const team = CONFIG.TEAMS[key];
        if (team.bks.some(function(b) { return nameMatch(b, person); }) || nameMatch(team.srBk || '', person)) {
          teamName = team.name;
        }
      });
      const rowBg = oooIdx % 2 === 0 ? '#FFF7ED' : '#FFFBF5';
      const sorted = info.dates.sort();
      const dateRange = sorted.length === 1 ? sorted[0]
        : sorted[0] + ' to ' + sorted[sorted.length - 1] + ' (' + sorted.length + ' days)';
      const typeBg = (info.oooType || '').toLowerCase().includes('planned') ? '#EFF6FF' : '#FFF7ED';
      const typeFg = (info.oooType || '').toLowerCase().includes('planned') ? '#1D4ED8' : '#92400E';
      sheet.getRange(r, 1).setValue(person).setBackground(rowBg).setFontSize(10).setFontWeight('bold').setFontColor('#92400E').setVerticalAlignment('middle');
      sheet.getRange(r, 2).setValue(teamName).setBackground(rowBg).setFontSize(9).setFontColor('#64748B').setVerticalAlignment('middle');
      sheet.getRange(r, 3).setValue(dateRange).setBackground(rowBg).setFontSize(9).setFontColor('#92400E').setVerticalAlignment('middle');
      sheet.getRange(r, 4).setValue(info.reason).setBackground(rowBg).setFontSize(9).setFontColor('#64748B').setVerticalAlignment('middle');
      const sourceLabel = (info.sources && info.sources.some(function(s) { return s === 'deputy'; }))
        ? (info.sources.some(function(s) { return s !== 'deputy'; }) ? 'Both sources' : 'Deputy')
        : 'OOO Sheet';
      sheet.getRange(r, 5).setValue(sourceLabel).setBackground(typeBg).setFontSize(9).setFontColor(typeFg).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
      sheet.setRowHeight(r, 24); r++; oooIdx++;
    });
  }

  r++; // spacer

  // ── PART B: Planned PTO override (enter dates from Deputy) ───
  safeRange(sheet, r, 1, 8)
    .setValue('PART B — Planned PTO from Deputy. Enter specific dates so those days are excluded from compliance. Format: 3/17 or 3/17, 3/18 or 3/17-3/21')
    .setBackground('#F0FDF4').setFontColor('#15803D').setFontSize(9).setFontStyle('italic').setVerticalAlignment('middle');
  sheet.setRowHeight(r, 18); r++;

  ['BK / TL Name', 'PTO Date(s) — e.g. 3/17 or 3/17, 3/18 or 3/17-3/21', 'Reason'].forEach(function(h, i) {
    sheet.getRange(r, i + 1).setValue(h)
      .setBackground('#166534').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(9)
      .setVerticalAlignment('middle').setHorizontalAlignment('center');
  });
  sheet.setRowHeight(r, 22); r++;

  const ptoBkFirstRow = r;
  const allPeopleNames = [];
  Object.values(CONFIG.TEAMS).forEach(function(team) {
    allPeopleNames.push(team.tlName);
    if (team.baTlName) allPeopleNames.push(team.baTlName);
    if (team.srBk) allPeopleNames.push(team.srBk);
    team.bks.forEach(function(bk) { allPeopleNames.push(bk); });
  });

  // 5 blank rows for PTO entries
  for (let i = 0; i < 5; i++) {
    const rowBg = i % 2 === 0 ? '#F0FDF4' : '#DCFCE7';
    sheet.getRange(r, 1).setBackground(rowBg).setFontSize(10);
    sheet.getRange(r, 2).setBackground(rowBg).setFontSize(9).setFontStyle('italic').setFontColor('#64748B');
    sheet.getRange(r, 3).setBackground(rowBg).setFontSize(9);
    sheet.setRowHeight(r, 26); r++;
  }

  // Name dropdown for Part B
  const ptoBkNameRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(allPeopleNames, true).setAllowInvalid(true)
    .setHelpText('Select the person on PTO').build();
  sheet.getRange(ptoBkFirstRow, 1, 5, 1).setDataValidation(ptoBkNameRule);

  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 280);
  sheet.setColumnWidth(3, 220);
  sheet.setColumnWidth(4, 160);
  sheet.setColumnWidth(5, 120);

  r++; // spacer

  // ── PART C: TL context ───────────────────────────────────────
  safeRange(sheet, r, 1, 8)
    .setValue('PART C — TL context. Add reason if a TL missed 1:1s this period.')
    .setBackground('#EFF6FF').setFontColor('#1D4ED8').setFontSize(9).setFontStyle('italic').setVerticalAlignment('middle');
  sheet.setRowHeight(r, 18); r++;

  ['TL Name', 'Reason / Context', 'Judy Covered?', 'Adjust 1:1 Score?'].forEach(function(h, i) {
    sheet.getRange(r, i + 1).setValue(h)
      .setBackground('#1E3A5F').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(9)
      .setVerticalAlignment('middle').setHorizontalAlignment('center');
  });
  sheet.setRowHeight(r, 22); r++;

  const tlFirstDataRow = r;
  const allTlNames = [];
  Object.values(CONFIG.TEAMS).forEach(function(team) {
    if (team.tlName && !allTlNames.includes(team.tlName)) allTlNames.push(team.tlName);
    if (team.baTlName && !allTlNames.includes(team.baTlName)) allTlNames.push(team.baTlName);
  });

  // Pre-populate TLs with zero 1:1s
  let tlRowCount = 0;
  Object.keys(CONFIG.TEAMS).forEach(function(key) {
    const team = CONFIG.TEAMS[key];
    const tl = team.tlName;
    const hasSubmitted = data.oneOnOnes && data.oneOnOnes.tlRep1on1s &&
      data.oneOnOnes.tlRep1on1s.some(function(x) { return nameMatch(x.submittedBy, tl); });
    if (!hasSubmitted) {
      const rowBg = tlRowCount % 2 === 0 ? '#FFFFFF' : '#F8FAFC';
      sheet.getRange(r, 1).setValue(tl).setBackground(rowBg).setFontSize(10).setVerticalAlignment('middle');
      sheet.getRange(r, 2).setValue('').setBackground('#FAFAFA').setFontSize(9).setVerticalAlignment('middle');
      sheet.getRange(r, 3).setValue('').setBackground('#FAFAFA').setFontSize(9).setHorizontalAlignment('center').setVerticalAlignment('middle');
      sheet.getRange(r, 4).setValue('Yes').setBackground('#BBF7D0').setFontColor('#14532D').setFontSize(9).setHorizontalAlignment('center').setFontWeight('bold').setVerticalAlignment('middle');
      sheet.setRowHeight(r, 26); r++; tlRowCount++;
    }
  });

  // 3 blank TL rows
  for (let i = 0; i < 3; i++) {
    for (let c = 1; c <= 4; c++) sheet.getRange(r, c).setBackground(i % 2 === 0 ? '#FFFFFF' : '#F8FAFC').setFontSize(9);
    sheet.setRowHeight(r, 26); r++;
  }

  const tlTotalRows = tlRowCount + 3;
  sheet.getRange(tlFirstDataRow, 1, tlTotalRows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(allTlNames, true).setAllowInvalid(true).build());
  sheet.getRange(tlFirstDataRow, 3, tlTotalRows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No'], true).setAllowInvalid(false).build());
  sheet.getRange(tlFirstDataRow, 4, tlTotalRows, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No'], true).setAllowInvalid(false).build());

  r++;
  safeRange(sheet, r, 1, 8)
    .setValue('Part B: Enter PTO dates directly from Deputy approval — single day (3/17), multiple days (3/17, 3/18), or range (3/17-3/21). These are excluded from that persons compliance denominator.')
    .setBackground('#F1F5F9').setFontColor('#64748B').setFontSize(8).setFontStyle('italic').setVerticalAlignment('middle');
  sheet.setRowHeight(r, 16); r++;
}

function storeWeeklySnapshotV5_(data, ranges) {
  try {
    const teamKeys = Object.keys(CONFIG.TEAMS);  // v5: dynamic from roster
    const snap = {
      weekOf:      ranges.lwStart ? new Date(ranges.lwStart).toLocaleDateString() : new Date().toLocaleDateString(),
      teams:       {},
      mgrScore:    data.managerScore ? data.managerScore.score : '',
      oneOnOnePct: '',
      verifRate:   '',
      critFlags:   0,
      techTickets: data.techTickets ? data.techTickets.length : 0,
    };

    // Per-team metrics
    teamKeys.forEach(function(key) {
      const ckd = data.checkdowns[key];
      const ths = computeTeamHealthScore(key, data);
      snap.teams[key] = {
        lwPct:  ckd ? ckd.teamLwPct : '',
        twPct:  ckd ? ckd.teamTwPct : '',
        score:  ths ? ths.score : '',
      };
      // Count critical flags (0%/0% BKs)
      if (ckd) {
        Object.values(ckd.bks).forEach(function(b) {
          if (b.lwPct === 0 && b.twPct === 0) snap.critFlags++;
        });
      }
    });

    // 1:1 coverage % — BKs who received a 1:1 this period / total BKs
    var totalBks = 0, coveredBks = 0;
    teamKeys.forEach(function(key) {
      var team = CONFIG.TEAMS[key];
      var allMembers = team.bks.concat(team.srBk ? [team.srBk] : []);
      totalBks += allMembers.length;
      if (data.oneOnOnes && data.oneOnOnes.bk1on1Coverage) {
        allMembers.forEach(function(bk) {
          if (data.oneOnOnes.bk1on1Coverage[bk]) coveredBks++;
        });
      }
    });
    snap.oneOnOnePct = totalBks > 0 ? Math.round((coveredBks / totalBks) * 100) : '';

    // Verification rate — responded / total items across all types
    if (data.tlVerification) {
      var allItems = [].concat(
        data.tlVerification.bizsolItems || [],
        data.tlVerification.historicalItems || [],
        data.tlVerification.reassignItems || [],
        data.tlVerification.acctSupportItems || []
      );
      if (allItems.length > 0) {
        var responded = allItems.filter(function(x) { return x.responded || x.acked || x.claimed; }).length;
        snap.verifRate = Math.round((responded / allItems.length) * 100);
      } else {
        snap.verifRate = 100; // no items = full marks
      }
    }

    PropertiesService.getScriptProperties().setProperty('WEEKLY_SNAPSHOT', JSON.stringify(snap));
    Logger.log('Weekly snapshot stored: ' + JSON.stringify(snap).substring(0, 200));
  } catch(e) {
    Logger.log('storeWeeklySnapshot_ error: ' + e.message);
  }
}


/**
 * v5 helper: get team OOO summary using ONLY unplanned OOO (excludes Deputy PTO).
 * Used for dashboard display per Morgan's spec — dashboard shows unplanned only,
 * but team tabs and compliance % continue using full unplanned+deputy dataset.
 */
function getTeamOooSummaryDashboardV5_(teamKey, data) {
  // Temporarily swap the OOO source, call v4 function, restore
  const fullOoo = data.unplannedOoo;
  data.unplannedOoo = data.unplannedOooDashboard || fullOoo;
  const summary = getTeamOooSummary(teamKey, data);
  data.unplannedOoo = fullOoo;
  return summary;
}
// ════════════════════════════════════════════════════════════════════════════
// V5 CROSS-SHEET CHECKDOWN COMPILATION — Phase 10
//
// Solves the team-move data problem: when Ruth moves from BB to VV on 4/27,
// her checkdowns from BEFORE 4/27 are in BB's sheet, after in VV's.
// v4 only reads ONE sheet per team, so post-move BKs lose pre-move history.
//
// v5 design (per Judy 2026-05-04):
//   - INDIVIDUAL rows on team tabs follow the person — show ALL their data
//     (continuous trend across team moves, helps spot behavioral changes)
//   - TEAM ROLLUP percentages use ONLY current-team data — clean attribution
//     (Shai's VV score reflects only VV-era performance)
//
// Architecture:
//   1. Build a roster index keyed by name → list of {teamId, start, end} rows
//   2. For each BK on each team, walk daily through the 4-week lookback
//   3. For each day: find which team they were on, read THAT team's sheet
//   4. Cache sheet reads (read each sheet ONCE, not per-BK-per-day)
//   5. Track two parallel accumulators: indv (all data) and team (current-team only)
// ════════════════════════════════════════════════════════════════════════════

/**
 * Build an index of BK roster history for a manager pod.
 * Returns: { 'krisha kudera': [{teamId: 'SL', start: Date, end: Date, isCurrentTeam: boolean}, ...] }
 * Names are normalized lowercase for fuzzy matching against checkdown sheets.
 */
function buildBkTeamHistoryIndex_(managerPod) {
  // Get ALL roster rows for this pod (including dissolved-team historical rows)
  // Note: getRoster filters by active-on-date. We want ALL rows, so use an old date for asOf.
  // Actually, the roster has time-bounded rows. We need to walk the whole history.
  // Simplest: read full roster, filter only by manager_pod, ignore active filter.
  const allRoster = _loadRoster_();  // raw, unfiltered

  const index = {};

  allRoster.forEach(function(row) {
    if (String(row.manager_pod).toUpperCase() !== managerPod.toUpperCase()) return;

    const teamName = String(row.team || '').trim();
    if (!teamName) return;

    // Look up team_id from teamName via TEAMS_CONFIG
    const teamConfig = _loadTeams_().find(function(t) {
      return String(t.team_name || '').trim() === teamName;
    });
    if (!teamConfig) return;
    const teamId = String(teamConfig.team_id || '').trim();
    if (!teamId) return;

    const legalName = String(row.legal_name || '').trim();
    const displayName = String(row.display_name || '').trim();
    const aliases = row.name_aliases_array || [];

    const entry = {
      teamId: teamId,
      teamName: teamName,
      start: row.effective_start || null,
      end: row.effective_end || null,
      legalName: legalName,
      displayName: displayName,
      employeeId: String(row.employee_id || '').trim(),
    };

    // Index by all known names/aliases for fuzzy matching
    const namesToIndex = [];
    if (legalName) namesToIndex.push(legalName.toLowerCase());
    if (displayName && displayName.toLowerCase() !== legalName.toLowerCase()) {
      namesToIndex.push(displayName.toLowerCase());
    }
    aliases.forEach(function(a) { namesToIndex.push(a); });

    namesToIndex.forEach(function(n) {
      if (!index[n]) index[n] = [];
      index[n].push(entry);
    });
  });

  return index;
}

/**
 * Given a BK name and a date, find which team_id they were on.
 * Returns null if no match found.
 */
function getBkTeamIdForDate_(bkNameOrAlias, date, history) {
  if (!bkNameOrAlias || !date) return null;
  const norm = String(bkNameOrAlias).toLowerCase().trim();
  const entries = history[norm] || [];

  for (let i = 0; i < entries.length; i++) {
    const e = entries[i];
    const startOk = !e.start || date >= e.start;
    const endOk   = !e.end   || date <= e.end;
    if (startOk && endOk) return e.teamId;
  }
  return null;
}

/**
 * Read all checkdown rows for a sheet, using v4's getCheckdownRows machinery
 * but caching the result per source key so we don't re-read sheets.
 */
const _v5SheetRowsCache = {};
function v5GetCheckdownRowsCached_(sourceKey) {
  if (_v5SheetRowsCache[sourceKey]) return _v5SheetRowsCache[sourceKey];
  try {
    const rows = getCheckdownRows(sourceKey);
    _v5SheetRowsCache[sourceKey] = rows;
    return rows;
  } catch (e) {
    Logger.log('v5GetCheckdownRowsCached_: error reading ' + sourceKey + ': ' + e.message);
    _v5SheetRowsCache[sourceKey] = [];
    return [];
  }
}

/** Reset the sheet cache — call at start of each v5 scan to ensure fresh reads. */
function v5ResetSheetCache_() {
  Object.keys(_v5SheetRowsCache).forEach(function(k) { delete _v5SheetRowsCache[k]; });
}

/**
 * Build a per-BK submissions map across ALL relevant sheets for the lookback window.
 * Returns: { 'Krisha Kudera': { '2026-04-15': 1, '2026-04-16': 1, ... } }
 *
 * For each BK:
 *   For each date in the 4-week window:
 *     - Determine which team they were on (using roster history)
 *     - Read that team's sheet (cached)
 *     - Find their submissions for that date
 *     - Add to subs map
 *
 * @param {Object} team - team object from CONFIG.TEAMS
 * @param {Object} ranges - week ranges
 * @param {Object} bkHistoryIndex - from buildBkTeamHistoryIndex_
 * @returns {Object} subs map { bkName: { dateKey: count } }
 */
function buildSubsMapFollowingPerson_(team, ranges, bkHistoryIndex) {
  const { fourWeekStart, twEnd } = ranges;
  const subs = {};

  // Build the list of all dates in the window
  const allDays = workingDays(fourWeekStart, twEnd);

  team.bks.forEach(function(bkName) {
    subs[bkName] = {};

    // Determine the unique set of teams this BK was on during the window
    const teamsTouched = new Set();
    allDays.forEach(function(d) {
      const tid = getBkTeamIdForDate_(bkName, d, bkHistoryIndex);
      if (tid) teamsTouched.add(tid);
    });

    if (teamsTouched.size === 0) {
      // BK not found in roster history — fall back to current team's sheet only
      teamsTouched.add(getCurrentTeamIdForTeam_(team));
    }

    // Read each sheet ONCE (cached) and accumulate this BK's submissions
    teamsTouched.forEach(function(teamId) {
      const sourceKey = teamId + '_CHECKDOWN';
      const rows = v5GetCheckdownRowsCached_(sourceKey);

      rows.forEach(function(row) {
        const submittedBy = row.submittedBy;
        const ts = normalizeTs_(row.timestamp);
        if (!submittedBy || !ts) return;
        if (!inRange(ts, fourWeekStart, twEnd)) return;

        // Match this row to this BK using v4's matchBk against current team config
        // IMPORTANT: use a SYNTHETIC team object with this BK so the match is per-BK
        const matched = matchBk(submittedBy, team);
        if (matched !== bkName) return;

        // Verify the BK was actually on this teamId for this date
        // (prevents counting a row from BB sheet against BL when the BK was already on VV)
        const teamForThisDate = getBkTeamIdForDate_(bkName, ts, bkHistoryIndex);
        if (teamForThisDate && teamForThisDate !== teamId) return;

        const key = dk(ts);
        subs[bkName][key] = (subs[bkName][key] || 0) + 1;
      });
    });
  });

  return subs;
}

/** Get current team_id for a team object */
function getCurrentTeamIdForTeam_(team) {
  // CONFIG.TEAMS is keyed by team_id, find the key whose value matches this team
  const keys = Object.keys(CONFIG.TEAMS);
  for (let i = 0; i < keys.length; i++) {
    if (CONFIG.TEAMS[keys[i]] === team) return keys[i];
  }
  return null;
}

/**
 * V5 compileCheckdowns — replaces v4's per-team-single-sheet read with
 * cross-sheet stitching that follows BKs across team moves.
 *
 * Critical design point — TWO accumulators per BK:
 *   - subs[bkName][date] — ALL submissions across ALL sheets (for individual row)
 *   - teamSubs[bkName][date] — only submissions from CURRENT team's sheet (for rollup)
 *
 * This implements Judy's spec:
 *   - Individual rows show continuous history (Y)
 *   - Team rollup uses current-team data only (X)
 */
function compileCheckdownsV5(teamKey, ranges, unplannedOoo, bkHistoryIndex) {
  const team = CONFIG.TEAMS[teamKey];
  const { lwStart, lwEnd, twStart, twEnd, w1, w2, w3, w4, fourWeekStart } = ranges;
  const lwDays = workingDays(lwStart, lwEnd);
  const twDays = workingDays(twStart, twEnd);
  const oooMap = buildOooMap(unplannedOoo);

  // Build subs map following person across teams (full history per BK)
  const subs = buildSubsMapFollowingPerson_(team, ranges, bkHistoryIndex);

  // Also build a "team-only subs" map — only counts submissions made while
  // the BK was on THIS team. Used for team rollup.
  const teamSubs = {};
  team.bks.forEach(function(bkName) {
    teamSubs[bkName] = {};
    Object.keys(subs[bkName]).forEach(function(dateKey) {
      // Parse dateKey (YYYY-MM-DD) back to Date
      const parts = dateKey.split('-');
      const d = new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10));
      const teamForDate = getBkTeamIdForDate_(bkName, d, bkHistoryIndex);
      if (teamForDate === teamKey) {
        teamSubs[bkName][dateKey] = subs[bkName][dateKey];
      }
    });
  });

  function weekPct(bkName, weekStart, weekEnd, oooDates, useSubs) {
    const days = workingDays(weekStart, weekEnd);
    if (days.length === 0) return null;
    const ooo = oooDates || getBkOooDatesForTeamMember(bkName, team, oooMap);
    const eligibleDays = days.filter(function(d) { return !ooo.has(dk(d)); });
    if (eligibleDays.length === 0) return 100;
    const subsToUse = useSubs || subs;
    const hits = eligibleDays.filter(function(d) { return (subsToUse[bkName][dk(d)] || 0) > 0; }).length;
    return Math.round((hits / eligibleDays.length) * 100);
  }

  // Pre-cache OOO dates for all BKs
  const bkOooCache = {};
  for (const bkName of team.bks) {
    bkOooCache[bkName] = getBkOooDatesForTeamMember(bkName, team, oooMap);
  }

  // Build per-BK display data using FULL subs (continuous history)
  const bks = {};
  for (const bkName of team.bks) {
    const lwGrid = {}, twGrid = {};
    let lwHits = 0, twHits = 0;
    const oooDates = bkOooCache[bkName];
    const lwEligibleDays = lwDays.filter(function(d) { return !oooDates.has(dk(d)); });
    const twEligibleDays = twDays.filter(function(d) { return !oooDates.has(dk(d)); });

    for (const day of lwDays) {
      const key = dk(day);
      const isOoo = oooDates.has(key);
      const hit = isOoo ? null : ((subs[bkName][key] || 0) > 0 ? 1 : 0);
      lwGrid[key] = hit;
      if (hit === 1) lwHits += 1;
    }
    for (const day of twDays) {
      const key = dk(day);
      const isOoo = oooDates.has(key);
      const hit = isOoo ? null : ((subs[bkName][key] || 0) > 0 ? 1 : 0);
      twGrid[key] = hit;
      if (hit === 1) twHits += 1;
    }

    const lwPct = lwEligibleDays.length > 0 ? Math.round((lwHits / lwEligibleDays.length) * 100) : 100;
    const twPct = twEligibleDays.length > 0 ? Math.round((twHits / twEligibleDays.length) * 100) : 100;
    const combDenom = lwEligibleDays.length + twEligibleDays.length;
    const combPct = combDenom > 0 ? Math.round(((lwHits + twHits) / combDenom) * 100) : 100;

    const w4Pct = weekPct(bkName, w4.start, w4.end, oooDates);
    const w3Pct = weekPct(bkName, w3.start, w3.end, oooDates);
    const w2Pct = weekPct(bkName, w2.start, w2.end, oooDates);
    const w1Pct = lwPct;

    let streak = 0;
    for (const pct of [w1Pct, w2Pct, w3Pct, w4Pct]) {
      if (pct === 100) streak++;
      else break;
    }

    const validWeeks = [w4Pct, w3Pct, w2Pct, w1Pct].filter(function(p) { return p !== null; });
    const fourWeekAvg = validWeeks.length > 0
      ? Math.round(validWeeks.reduce(function(a, b) { return a + b; }, 0) / validWeeks.length) : 0;
    const fourWeekTrend = (w4Pct !== null && w1Pct !== null)
      ? (w1Pct > w4Pct ? '\u25b2' : w1Pct < w4Pct ? '\u25bc' : '\u2014') : '\u2014';

    // Determine when this BK joined the current team (if they did mid-window)
    let joinedCurrentTeamDate = null;
    if (bkHistoryIndex) {
      const norm = String(bkName).toLowerCase().trim();
      const entries = bkHistoryIndex[norm] || [];
      entries.forEach(function(e) {
        if (e.teamId === teamKey && e.start) {
          if (!joinedCurrentTeamDate || e.start > joinedCurrentTeamDate) {
            joinedCurrentTeamDate = e.start;
          }
        }
      });
      // Only flag if start is within the lookback window (otherwise they're "long-term")
      if (joinedCurrentTeamDate && joinedCurrentTeamDate < fourWeekStart) {
        joinedCurrentTeamDate = null;
      }
    }

    bks[bkName] = {
      lwGrid: lwGrid, twGrid: twGrid,
      lwPct: lwPct, twPct: twPct, combPct: combPct,
      lwHits: lwHits, twHits: twHits,
      lwEligibleDays: lwEligibleDays.length,
      twEligibleDays: twEligibleDays.length,
      oooDays: Array.from(oooDates),
      trend: twPct > lwPct ? '\u25b2' : twPct < lwPct ? '\u25bc' : '\u2014',
      w4Pct: w4Pct, w3Pct: w3Pct, w2Pct: w2Pct, w1Pct: w1Pct,
      streak: streak, fourWeekAvg: fourWeekAvg, fourWeekTrend: fourWeekTrend,
      // v5 additions:
      _joinedCurrentTeamDate: joinedCurrentTeamDate,
    };
  }

  // Team-level rates — use teamSubs (current-team data only)
  // This is the "clean separation" Judy specified
  let teamLwHits = 0, teamTwHits = 0, teamLwSlots = 0, teamTwSlots = 0;
  team.bks.forEach(function(bkName) {
    const oooDates = bkOooCache[bkName];
    const lwEligibleDays = lwDays.filter(function(d) { return !oooDates.has(dk(d)); });
    const twEligibleDays = twDays.filter(function(d) { return !oooDates.has(dk(d)); });

    // For team rollup: count hits ONLY for days the BK was on THIS team
    lwDays.forEach(function(d) {
      const key = dk(d);
      if (oooDates.has(key)) return;
      const teamForDate = getBkTeamIdForDate_(bkName, d, bkHistoryIndex);
      if (teamForDate !== teamKey) return;
      teamLwSlots += 1;
      if ((teamSubs[bkName][key] || 0) > 0) teamLwHits += 1;
    });
    twDays.forEach(function(d) {
      const key = dk(d);
      if (oooDates.has(key)) return;
      const teamForDate = getBkTeamIdForDate_(bkName, d, bkHistoryIndex);
      if (teamForDate !== teamKey) return;
      teamTwSlots += 1;
      if ((teamSubs[bkName][key] || 0) > 0) teamTwHits += 1;
    });
  });

  const teamLwPct = teamLwSlots > 0 ? Math.round((teamLwHits / teamLwSlots) * 100) : 100;
  const teamTwPct = teamTwSlots > 0 ? Math.round((teamTwHits / teamTwSlots) * 100) : 100;

  function teamWeekPct(weekStart, weekEnd) {
    // For each BK, compute their pct for this week using teamSubs (current-team only)
    // If they weren't on this team for ANY day this week, exclude them from the avg
    const bkPcts = team.bks.map(function(bkName) {
      const days = workingDays(weekStart, weekEnd);
      const oooDates = bkOooCache[bkName];
      const eligibleDays = days.filter(function(d) {
        if (oooDates.has(dk(d))) return false;
        const teamForDate = getBkTeamIdForDate_(bkName, d, bkHistoryIndex);
        return teamForDate === teamKey;  // only count if BK was on this team that day
      });
      if (eligibleDays.length === 0) return null;  // BK wasn't on team this week
      const hits = eligibleDays.filter(function(d) { return (teamSubs[bkName][dk(d)] || 0) > 0; }).length;
      return Math.round((hits / eligibleDays.length) * 100);
    }).filter(function(p) { return p !== null; });
    if (bkPcts.length === 0) return null;
    return Math.round(bkPcts.reduce(function(a,b){return a+b;},0) / bkPcts.length);
  }

  const tw4Rate = teamWeekPct(w4.start, w4.end);
  const tw3Rate = teamWeekPct(w3.start, w3.end);
  const tw2Rate = teamWeekPct(w2.start, w2.end);
  const tw1Rate = teamWeekPct(w1.start, w1.end);
  const validTeamWeeks = [tw4Rate, tw3Rate, tw2Rate, tw1Rate].filter(function(p) { return p !== null; });
  const team4wAvg = validTeamWeeks.length > 0
    ? Math.round(validTeamWeeks.reduce(function(a,b){return a+b;},0) / validTeamWeeks.length)
    : Math.round((teamLwPct + teamTwPct) / 2);

  // Detect duplicates across the (full) subs map
  const dupes = [];
  team.bks.forEach(function(bkName) {
    Object.keys(subs[bkName]).forEach(function(key) {
      if (subs[bkName][key] >= 2) {
        // Only flag if in current LW/TW range
        const parts = key.split('-');
        const d = new Date(parseInt(parts[0], 10), parseInt(parts[1], 10) - 1, parseInt(parts[2], 10));
        if (inRange(d, lwStart, twEnd)) dupes.push({ bk: bkName, date: key });
      }
    });
  });

  return {
    team: team.name,
    bks: bks,
    lwDays: lwDays, twDays: twDays,
    dupes: dupes,
    teamLwPct: teamLwPct,
    teamTwPct: teamTwPct,
    teamTrend: teamTwPct > teamLwPct ? '\u25b2' : teamTwPct < teamLwPct ? '\u25bc' : '\u2014',
    team4wAvg: Math.round(team4wAvg),
    w1: w1, w2: w2, w3: w3, w4: w4,
  };
}
// ════════════════════════════════════════════════════════════════════════════
// V5 TEAM-JOIN MARKERS — Phase 11
// 
// When a BK joined the current team mid-window (e.g. Ruth joined VV 4/27),
// add a subtle "(joined M/D)" marker to their name cell on the team tab.
// This gives Judy visual context for trend changes around the move date.
//
// Uses the _joinedCurrentTeamDate field set by compileCheckdownsV5.
// Applied as post-processing, similar to Phase 7's Sr.BK marker.
// ════════════════════════════════════════════════════════════════════════════

/**
 * Post-process a team tab to add "(joined M/D)" markers to BKs who joined
 * mid-lookback-window. Should be called immediately after writeTeamTab and 
 * applySrBkMarkerToTeamTab.
 *
 * @param {Spreadsheet} wb
 * @param {string} teamKey
 * @param {Object} checkdowns - the checkdown data (to read _joinedCurrentTeamDate flags)
 */
function applyJoinMarkersToTeamTab(wb, teamKey, checkdowns) {
  const team = CONFIG.TEAMS[teamKey];
  if (!team) return;

  const teamCkd = checkdowns[teamKey];
  if (!teamCkd || !teamCkd.bks) return;

  const sheet = wb.getSheetByName(team.name);
  if (!sheet) return;

  // Find BKs who have a recent join date
  const joinFlags = {};
  Object.keys(teamCkd.bks).forEach(function(bkName) {
    const bkData = teamCkd.bks[bkName];
    if (bkData._joinedCurrentTeamDate) {
      joinFlags[bkName] = bkData._joinedCurrentTeamDate;
    }
  });

  if (Object.keys(joinFlags).length === 0) return;

  // Subtle yellow-ish tint for "joined recently" — different from Sr.BK blue
  const JOIN_BG = '#FEF3C7';  // light amber
  const JOIN_FG = '#92400E';  // dark amber

  const lastRow = sheet.getLastRow();
  if (lastRow < 1) return;

  const colAValues = sheet.getRange(1, 1, lastRow, 1).getValues();
  let cellsUpdated = 0;

  for (let i = 0; i < colAValues.length; i++) {
    const cellValue = String(colAValues[i][0] || '').trim();

    Object.keys(joinFlags).forEach(function(bkName) {
      // Match either the plain name OR the (Sr. BK) variant if applied earlier
      const plainMatch = cellValue === bkName;
      const srBkMatch = cellValue === bkName + ' (Sr. BK)';
      if (!plainMatch && !srBkMatch) return;

      const joinDate = joinFlags[bkName];
      const m = joinDate.getMonth() + 1;
      const d = joinDate.getDate();
      const dateLabel = m + '/' + d;

      // Append the join marker
      const newLabel = cellValue + ' (joined ' + dateLabel + ')';
      const rowNum = i + 1;
      const cell = sheet.getRange(rowNum, 1);
      cell.setValue(newLabel);
      cell.setBackground(JOIN_BG);
      cell.setFontColor(JOIN_FG);
      cellsUpdated++;
    });
  }

  if (cellsUpdated > 0) {
    Logger.log('applyJoinMarkersToTeamTab: ' + team.name + ' — added join markers to ' +
      cellsUpdated + ' cell(s) for: ' + Object.keys(joinFlags).join(', '));
  }
}

/** Apply join markers to all team tabs. */
function applyJoinMarkersToAllTeams(wb, checkdowns) {
  Object.keys(CONFIG.TEAMS).forEach(function(teamKey) {
    try {
      applyJoinMarkersToTeamTab(wb, teamKey, checkdowns);
    } catch (e) {
      Logger.log('applyJoinMarkersToAllTeams error for ' + teamKey + ': ' + e.message);
    }
  });
}
// ════════════════════════════════════════════════════════════════════════════
// PHASE 12 — v5 UNPLANNED OOO COMPILER (correct column mapping)
// ════════════════════════════════════════════════════════════════════════════
//
// WHY THIS EXISTS
// ---------------
// The Unplanned OOO sheet's column layout doesn't match what v4 expects.
// v4 was trying to read OOO Start Date from col 2, but col 2 is actually Reason.
// As a result, v4 has been silently dropping every OOO entry for months.
//
// v5 has its own column mapping for this sheet, hardcoded to match the
// ACTUAL data layout (verified from the live sheet on 2026-05-04):
//
//   Col 1: Team Member        (e.g. "@vaughn.merry")
//   Col 2: Reason             (free text)
//   Col 3: Submitted By       (e.g. "@Karen" — manager who submitted)
//   Col 4: Return Date        ("expected back in seat" — first day BACK)
//   Col 5: Form Timestamp     (date form was submitted = day they called off)
//   Col 6: Delegate           (who's covering)
//
// DESIGN DECISIONS (confirmed with Judy 2026-05-04):
// - "Return date" = first day back at work, so OOO ends day BEFORE return date
// - Multi-day OOOs count weekdays only (Mon–Fri), skipping Sat/Sun
// - Dedupe by person+date: same person same date counted once
// - Skip rows with broken legacy data (where col 4 isn't a date) — these are
//   pre-2026-05 historical rows from before the form was restructured
//
// INTERACTION WITH v4
// -------------------
// We do NOT touch v4's CONFIG.COLS.UNPLANNED_OOO. v4 keeps its broken mapping;
// it just means v4 keeps showing 0 OOO entries. v5 uses this function instead.
// ════════════════════════════════════════════════════════════════════════════

function compileUnplannedOooV5_(ranges) {
  const { fourWeekStart, twEnd } = ranges;
  const rows = getRows('UNPLANNED_OOO');

  // Use TimezoneClient to safely parse dates (handles ISO strings, Date objects, etc.)
  const parseDate_ = function(raw) {
    if (!raw) return null;
    if (raw instanceof Date) return isNaN(raw.getTime()) ? null : raw;
    const s = String(raw).trim();
    if (!s) return null;
    // Try TimezoneClient first if available
    if (typeof normalizeTs_ === 'function') {
      const norm = normalizeTs_(s);
      if (norm instanceof Date && !isNaN(norm.getTime())) return norm;
    }
    // Fallback to native Date parser
    const d = new Date(s);
    return isNaN(d.getTime()) ? null : d;
  };

  // Date key: YYYY-MM-DD in local time
  const dateKey_ = function(d) {
    if (!d) return null;
    if (typeof dk === 'function') return dk(d);
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  };

  // Subtract one day (returns new Date)
  const subtractOneDay_ = function(d) {
    const out = new Date(d);
    out.setDate(out.getDate() - 1);
    return out;
  };

  // Track parse stats for diagnostic logging
  let totalRows = 0, parsedOk = 0, skippedNoTeam = 0, skippedNoReturnDate = 0, skippedOutOfWindow = 0;

  const compiled = rows.map(function(r) {
    totalRows++;

    // Col 1: Team Member (must exist)
    const teamMember = String(col(r, 1) || '').trim();
    if (!teamMember || !teamMember.startsWith('@')) {
      skippedNoTeam++;
      return null;
    }

    // Col 2: Reason
    const reason = String(col(r, 2) || '').trim();

    // Col 3: Submitted By
    const submittedBy = String(col(r, 3) || '').trim();

    // Col 4: Return Date — REQUIRED. If can't parse, this is a legacy/broken row, skip.
    const returnDateRaw = col(r, 4);
    const returnDate = parseDate_(returnDateRaw);
    if (!returnDate) {
      skippedNoReturnDate++;
      return null;
    }

    // Col 5: Form Timestamp — represents day they called off
    const submitTsRaw = col(r, 5);
    const submitTs = parseDate_(submitTsRaw);

    // Col 6: Delegate
    const delegate = String(col(r, 6) || '').trim();

    // Compute OOO start: the date of form submission (= the day they called off)
    // If submission timestamp is missing or unparseable, fall back to (returnDate - 1 day)
    // — assume single day OOO ending the day before return.
    const oooStart = submitTs ? new Date(submitTs.getFullYear(), submitTs.getMonth(), submitTs.getDate())
                              : subtractOneDay_(returnDate);

    // Compute OOO end: day BEFORE return date (since return date = first day back)
    const oooEnd = subtractOneDay_(returnDate);

    // If end is before start (data error like return date < submit date), use single day
    if (oooEnd < oooStart) {
      // Treat as single day OOO on the start date
      const startOnly = new Date(oooStart);
      // Build single-date entry
      const dates = [];
      if (startOnly.getDay() !== 0 && startOnly.getDay() !== 6) {
        dates.push(dateKey_(startOnly));
      }
      if (dates.length === 0) { skippedOutOfWindow++; return null; }
      // Window check
      if (startOnly < fourWeekStart || startOnly > twEnd) { skippedOutOfWindow++; return null; }
      parsedOk++;
      return {
        teamMember: teamMember,
        reason: reason,
        oooType: '',           // v5 sheet doesn't capture type — leave blank
        submittedBy: submittedBy,
        delegate: delegate,
        oooDates: dates,
        start: startOnly,
        end: startOnly,
      };
    }

    // Window check: skip rows entirely outside our 4-week scan window
    if (oooEnd < fourWeekStart || oooStart > twEnd) {
      skippedOutOfWindow++;
      return null;
    }

    // Build array of WEEKDAY dates between start and end (inclusive)
    const dates = [];
    const cur = new Date(oooStart);
    while (cur <= oooEnd) {
      const dow = cur.getDay();
      if (dow !== 0 && dow !== 6) {  // skip Sun (0) and Sat (6)
        dates.push(dateKey_(cur));
      }
      cur.setDate(cur.getDate() + 1);
    }

    if (dates.length === 0) {
      skippedOutOfWindow++;
      return null;
    }

    parsedOk++;
    return {
      teamMember: teamMember,
      reason: reason,
      oooType: '',
      submittedBy: submittedBy,
      delegate: delegate,
      oooDates: dates,
      start: oooStart,
      end: oooEnd,
    };
  }).filter(Boolean);

  Logger.log('compileUnplannedOooV5_: ' + totalRows + ' total rows | ' +
             parsedOk + ' parsed OK | ' +
             skippedNoTeam + ' skipped (no team member) | ' +
             skippedNoReturnDate + ' skipped (no return date — likely legacy row) | ' +
             skippedOutOfWindow + ' skipped (out of window or no weekdays)');

  // DEDUPE by person+date: collapse multiple entries for same person+same day
  // into a single entry. Keep the most recent (last) entry's metadata.
  const seen = {};   // key = "teamMember|date" → entry index
  const deduplicated = [];

  compiled.forEach(function(entry) {
    // Build per-date entries to dedupe
    entry.oooDates.forEach(function(d) {
      const key = entry.teamMember + '|' + d;
      if (!seen[key]) {
        seen[key] = true;
      }
      // (we still keep the original entry — but track that this date is "claimed"
      // by an entry. Below we collapse entries that have ALL their dates duplicated.)
    });
  });

  // Simpler dedupe approach: collapse to one entry per teamMember, merge their dates
  const byPerson = {};
  compiled.forEach(function(entry) {
    const key = entry.teamMember;
    if (!byPerson[key]) {
      byPerson[key] = {
        teamMember: entry.teamMember,
        reason: entry.reason,
        oooType: entry.oooType,
        submittedBy: entry.submittedBy,
        delegate: entry.delegate,
        oooDates: [],
        start: entry.start,
        end: entry.end,
        _dateSet: new Set(),
      };
    }
    entry.oooDates.forEach(function(d) {
      if (!byPerson[key]._dateSet.has(d)) {
        byPerson[key]._dateSet.add(d);
        byPerson[key].oooDates.push(d);
      }
    });
    // Track widest start/end window
    if (entry.start < byPerson[key].start) byPerson[key].start = entry.start;
    if (entry.end   > byPerson[key].end)   byPerson[key].end   = entry.end;
  });

  // Convert byPerson back to array, drop the _dateSet helper
  const finalEntries = Object.keys(byPerson).map(function(k) {
    const e = byPerson[k];
    delete e._dateSet;
    e.oooDates.sort();  // chronological order
    return e;
  });

  Logger.log('compileUnplannedOooV5_: deduplicated to ' + finalEntries.length + ' people, ' +
             finalEntries.reduce(function(s, e) { return s + e.oooDates.length; }, 0) + ' total OOO weekdays');

  return finalEntries;
}
// ════════════════════════════════════════════════════════════════════════════
// PHASE 13 — V5 MENU & TRIGGER FUNCTIONS (NOT a top-level onOpen)
// ════════════════════════════════════════════════════════════════════════════
//
// IMPORTANT: This file does NOT define onOpen() because v4 already has one
// in a separate file. Apps Script can only have ONE onOpen per project.
//
// To switch the menu to v5:
// Open your v4 file in Apps Script and find the line that says:
//     function onOpen() {
// Replace its body with one that calls installV5Menu_() (defined below),
// OR replace the buttons inline. Detailed instructions in the project guide.
//
// This file provides:
//   - installV5Menu_()       — call from onOpen to install v5 menu
//   - setupFridayTriggerV5() — replaces v4 trigger with v5 trigger
// ════════════════════════════════════════════════════════════════════════════

/**
 * Install the v5 menu. Call this from your onOpen() function.
 * Wrapped in try/catch so it never breaks workbook open even if Apps Script
 * is having issues.
 */
function installV5Menu_() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('📋 Ops Scan (v5)')
      .addItem('▶ Run Friday Scan', 'runFridayScanV5')
      .addSeparator()
      .addItem('✅ Submit Week & Post to Slack', 'submitWeekV5')
      .addItem('🔄 Reset for New Week', 'resetForNewWeek')
      .addSeparator()
      .addItem('⏰ Setup Friday Auto-Trigger (8pm ET)', 'setupFridayTriggerV5')
      .addSeparator()
      .addItem('🔬 Verify Roster Loading', 'v5VerifyRosterLoading')
      .addItem('🆕 Create Shadow Workbook (one-time)', 'v5CreateShadowWorkbook')
      .addToUi();
  } catch (e) {
    Logger.log('installV5Menu_ failed: ' + e.message);
  }
}

/**
 * v5 trigger setup. Removes any existing v4 OR v5 trigger, then installs a fresh
 * v5 trigger pointing at runFridayScanV5 for Fridays 8pm ET.
 */
function setupFridayTriggerV5() {
  // Remove ALL existing scan triggers (both v4 and v5) to prevent duplicates.
  ScriptApp.getProjectTriggers()
    .filter(function(t) {
      const fn = t.getHandlerFunction();
      return fn === 'runFridayScan' || fn === 'runFridayScanV5';
    })
    .forEach(function(t) { ScriptApp.deleteTrigger(t); });

  // Install new v5 trigger.
  ScriptApp.newTrigger('runFridayScanV5')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.FRIDAY)
    .atHour(20)  // 8pm ET — project timezone must be America/New_York (File > Project Settings)
    .create();

  // Confirm via toast (non-blocking).
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      'v5 Friday auto-scan scheduled for 8:00 PM ET every Friday. Make sure project timezone is America/New_York.',
      '✅ v5 Trigger Set',
      15
    );
  } catch (e) {
    Logger.log('Trigger set: v5 Friday 8pm ET');
  }
}