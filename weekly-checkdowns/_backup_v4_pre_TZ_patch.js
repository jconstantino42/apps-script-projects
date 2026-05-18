// // ============================================================
// // FRIDAY OPS SCAN — Unified Apps Script v4.0
// // HousecallPro · INHA Maintenance Bookkeeping
// // Manager: Judy Gingerich
// // Architecture: Sheet-Native (reads Google Sheets directly)
// // ============================================================
// //
// // SETUP INSTRUCTIONS:
// // 1. Open your master Google Sheet → Extensions → Apps Script
// // 2. Delete ALL existing code
// // 3. Paste this entire script
// // 4. Update the 2 webhook lines below (DM_WEBHOOK, POD_PARTNERS_WEBHOOK)
// // 5. Save (Ctrl+S) → Close Apps Script → Refresh Sheet
// // 6. You'll see the "📋 Ops Scan" menu
// // 7. First run: authorize when prompted
// // 8. Optional: click "⏰ Setup Friday Auto-Trigger" for 10pm auto-run
// //
// // ── PASTE YOUR WEBHOOKS HERE ────────────────────────────────
// const DM_WEBHOOK            = 'YOUR_DM_SLACK_WEBHOOK_URL';
// const POD_PARTNERS_WEBHOOK  = 'YOUR_POD_PARTNERS_SLACK_WEBHOOK_URL';

// function getUiSafe_() {
//   try { return SpreadsheetApp.getUi(); } catch(e) { return null; }
// }
// function uiAlert_(ui, title, msg) {
//   if (ui) { try { ui.alert(title, msg, ui.ButtonSet.OK); } catch(e) { Logger.log(title + ': ' + msg); } }
//   else { Logger.log('[TRIGGER] ' + title + ': ' + msg); }
// }
// // ────────────────────────────────────────────────────────────


// // ── CONFIGURATION ────────────────────────────────────────────

// const CONFIG = {

//   MASTER_SHEET_ID: '1rbRN79lr9jeeHtPjKx841HmI_1ALbI5Q6Ta76o8ZoLE',

//   // Email delivery: false = Gmail drafts (review first) | true = send directly to TLs
//   // Keep false until scan is confirmed working. Flip to true to enable auto-send.
//   AUTO_SEND_EMAILS: false,

//   SOURCE_SHEETS: {
//     BIZSOL_DETACH:       '12XWxuHEUDs0rerszpjGikQPJ24RwI6QPwkrnmGILzPQ',
//     HISTORICAL_LAUNCH:   '1UK-DQC27x3IMRP9TEYnf-GaneQ9Z225YCPiAXYaP63I',
//     ACCT_REASSIGNMENT:   '1hVHh71jbZzTDhG4p8xf_q3Wwo_VXkMY0k4C-6geseRY',
//     BB_CHECKDOWN:        '1EFVk2roseTfGa1dTDF0M-idBAYEcypjf5G7kdMed4vo',
//     SL_CHECKDOWN:        '1v37naC1hdI_w3eSkgPOu40wCXrRRfi_LlOfOm2-jA28',
//     VV_CHECKDOWN:        '1fm3uwQSFZdDEO-NKhc491KVAHotlPGbACFufuZ_VACM',
//     RDR_CHECKDOWN:       '1wlG4eKPdfM48tIbB2a7gpCpFWb0bk7OReIdNLduzpEc',
//     TECH_TICKETS:        '14NeHA4gTbbej8u5a7GrMoU3tsqNAEedb0HNwgYBKaRE',
//     TL_REP_1ON1:         '1D6OlYnLxKW_WBIYp22xZkSBkd4L4bOCoE2Vb7Ue8GJs',
//     MGR_TL_1ON1:         '1qXiy_azc-BdhwFDGM0cyV_hp0pnLIVv0fdzZF20TTLM',
//     MGR_DOWNLINE_1ON1:   '1HTI8nlIMI1RtU7XC3AMNx4zhNgxS-m9pAcAtMIJ5d6s',
//     SRBK_CHECKDOWN:      '1O011AU9PNMP_tk3_NDqxlPr67EUUAurv9hu9FXPJ_Yw',
//     UNPLANNED_OOO:       '124IFKpAGlwOmxu2Y1edMAxqw-OhEDn1Pa_-XbUXg95w',
//     ACCT_SUPPORT:        '1PAbgQZ8MGlDC9GBhlmdpW75PZgUv9s1poRg-my_JH-c',
//   },

//   // Sheet tab GIDs — 0 = use first tab
//   SOURCE_GIDS: {
//     BIZSOL_DETACH:       2031007261,
//     HISTORICAL_LAUNCH:   0,
//     ACCT_REASSIGNMENT:   0,
//     // All 4 checkdown sheets switch to "Starting 3.26" tab on March 26, 2026.
//     // oldCols = column positions in old Form Responses tab
//     // newCols = column positions in new Starting 3.26 tab (different form structure)
//     //   Old: Submitted By = Col 8, Timestamp = Col 9
//     //   New: Submitted By = Col 9, Timestamp = Col 10
//     // Using tab NAMES not GIDs — names are reliable, GIDs can fail in Apps Script
//     BB_CHECKDOWN:  { old: 'Form Responses', new: 'Starting 3.26', cutoverDate: new Date(2026, 2, 26), oldCols: { submittedBy: 8, timestamp: 9 }, newCols: { submittedBy: 9, timestamp: 10 } },
//     SL_CHECKDOWN:  { old: 'Form Responses', new: 'Starting 3.26', cutoverDate: new Date(2026, 2, 26), oldCols: { submittedBy: 8, timestamp: 9 }, newCols: { submittedBy: 9, timestamp: 10 } },
//     VV_CHECKDOWN:  { old: 'Form Responses', new: 'Starting 3.26', cutoverDate: new Date(2026, 2, 26), oldCols: { submittedBy: 8, timestamp: 9 }, newCols: { submittedBy: 9, timestamp: 10 } },
//     RDR_CHECKDOWN: { old: 'Form Responses', new: 'Starting 3.26', cutoverDate: new Date(2026, 2, 26), oldCols: { submittedBy: 8, timestamp: 9 }, newCols: { submittedBy: 9, timestamp: 10 } },
//     TECH_TICKETS:        1500449588,
//     TL_REP_1ON1:         198388062,
//     MGR_TL_1ON1:         1480276583,
//     MGR_DOWNLINE_1ON1:   79063012,
//     SRBK_CHECKDOWN:      31933463,
//     UNPLANNED_OOO:       136026645,
//     ACCT_SUPPORT:        1678254169,
//   },

//   // Column indices (1-based, matching your actual sheet headers)
//   COLS: {
//     // Checkdowns: "Submitted By" and "Timestamp"
//     BB_CHECKDOWN:   { submittedBy: 8,  timestamp: 9  },  // Form Responses tab (same structure as SL/VV/RDR)
//     SL_CHECKDOWN:   { submittedBy: 8,  timestamp: 9  },
//     VV_CHECKDOWN:   { submittedBy: 8,  timestamp: 9  },
//     RDR_CHECKDOWN:  { submittedBy: 8,  timestamp: 9  },
//     SRBK_CHECKDOWN: { tl: 1, submittedBy: 9,  timestamp: 10 },  // Col 1 = Team Lead
//     // BizSolDetach
//     BIZSOL: { tlPoc: 6, submittedTs: 10, pocResponded: 11, responseTs: 12 },
//     // Historical Launch
//     HIST:   { team: 4, submittedTs: 8, acknowledged: 9, acknowledgedBy: 9, ackTs: 10 },
//     // Account Reassignment
//     REASSIGN: { team: 7, submittedTs: 9, claimedBy: 10, claimedTs: 11, acknowledgedBy: 13, ackTs: 14 },
//     // Tech Tickets
//     // Tech ticket columns (0-indexed from raw sheet):
//     // 0=Submitted Timestamp | 1=Slack Link | 2=Reporter Handle | 3=Pro/Account ID
//     // 4=Org ID | 5=UUID | 6=Source Team | 7=Person that clicked | 8=Time clicked
//     // 9=Product Area | 10=Describe the Issue | 11=Attachment Links | 12=Blocker? | 13=Uploaded files
//     TECH:   { submittedTs: 1, reporter: 3, sourceTeam: 7, handler: 8, issue: 11, blocker: 13 },
//     // TL→Rep 1:1
//     TL_REP: { title: 1, meetingDate: 2, atRisk: 9, submittedBy: 11, timestamp: 12 },
//     // Manager→TL 1:1
//     MGR_TL: { title: 1, meetingDate: 2, teamHealth: 3, atRisk: 6, submittedBy: 10, timestamp: 11 },
//     // Manager Downline 1:1
//     DOWNLINE: { title: 1, meetingDate: 2, submittedBy: 11, timestamp: 12 },
//     // Accounting Support
//     ACCT_SUPPORT: { requestType: 1, submittedBy: 8, timestamp: 9, claimedBy: 12, status: 13 },
//     // Unified OOO sheet — explicit start/end dates for both planned and unplanned
//     // Col 1: Team Member name  |  Col 2: OOO Start Date  |  Col 3: OOO End Date (blank = single day)
//     // Col 4: Reason            |  Col 5: Type (Planned/Unplanned)  |  Col 6: Submitted By
//     UNPLANNED_OOO: { teamMember: 1, oooStart: 2, oooEnd: 3, reason: 4, type: 5, submittedBy: 6 },
//   },

//   TEAMS: {
//     BUDGET_BEAVERS: {
//       name: 'Budget Beavers',
//       tlName: 'Dustin Edwards',
//       tlEmail: 'dustin.edwards@housecallpro.com',
//       ccEmail: null,
//       baTlName: null,
//       bks: ['Vash Estabaya', 'Nuah Bautista', 'Dan Maliwat', 'Sheng Domingo-Catores', 'Ruth Antecristo'],
//       bkAliases: {
//           'sheng': 'Sheng Domingo-Catores', 'sheryl': 'Sheng Domingo-Catores', 'sheryl.catores': 'Sheng Domingo-Catores', 'sheryl catores': 'Sheng Domingo-Catores', 'sheryl.domingo-catores': 'Sheng Domingo-Catores', 'domingo-catores': 'Sheng Domingo-Catores', 'catores': 'Sheng Domingo-Catores',
//           'dancristian': 'Dan Maliwat', 'dancristian.maliwat': 'Dan Maliwat',
//         },
//       srBk: 'Ida Gammod',
//       checkdownKey: 'BB_CHECKDOWN',
//       teamNameVariants: ['budget beavers', 'budget beaver', 'bb'],
//     },
//     SCARLET_LEDGERS: {
//       name: 'Scarlet Ledgers',
//       tlName: 'Soraya Volcy',
//       tlEmail: 'soraya.volcy@housecallpro.com',
//       ccEmail: null,
//       baTlName: null,
//       bks: ['Krisha Kudera', 'Zella Banda', 'Albert Burgos', 'Zurish Quiros', 'Kai Orihuela'],
//       bkAliases: { 'kai': 'Kai Orihuela', 'meca': 'Kai Orihuela', 'kai.orihuela': 'Kai Orihuela', 'meca "kai" orihuela': 'Kai Orihuela', 'orihuela': 'Kai Orihuela' },
//       srBkAliases: { 'jared': 'Jared Maranga', 'jared.maranga': 'Jared Maranga', 'maranga': 'Jared Maranga' },
//       srBk: 'Jared Maranga',
//       checkdownKey: 'SL_CHECKDOWN',
//       teamNameVariants: ['scarlet ledgers', 'scarlet ledger', 'sl', 'scarlet'],
//     },
//     RED_DEBT: {
//       name: 'Red Debt Redemption',
//       tlName: 'Anna Espinosa',
//       tlEmail: 'caleb.wireman@housecallpro.com',
//       ccEmail: 'anna.espinosa@housecallpro.com',
//       baTlName: 'Caleb Wireman',
//       bks: ['Faiza Sanihin', 'Angel Juanillo', 'Maridel Saberon-Usman', 'Romulo Rosario', 'Chen Subong'],
//       bkAliases: { 'fai': 'Faiza Sanihin', 'faiza': 'Faiza Sanihin', 'fai.sanihin': 'Faiza Sanihin', 'sanihin': 'Faiza Sanihin', 'jun': 'Romulo Rosario', 'romulojr': 'Romulo Rosario', 'romulo jr': 'Romulo Rosario', 'rosario': 'Romulo Rosario', 'saberon': 'Maridel Saberon-Usman', 'saberon-usman': 'Maridel Saberon-Usman', 'maridel.saberon': 'Maridel Saberon-Usman' },
//       srBk: null,
//       checkdownKey: 'RDR_CHECKDOWN',
//       teamNameVariants: ['red debt redemption', 'red-debt redemption', 'red debt', 'red-debt', 'rdr'],
//       // TL transition: Caleb → Anna (PM) as of week of Mar 3, 2026
//       pmTlStartDate: new Date(2026, 2, 3),  // March 3 2026 (month is 0-indexed)
//       previousPmTl: 'Caleb Wireman',
//       previousPmTlHandle: 'caleb.wireman',
//     },
//     VARIANCE_VIGILANTES: {
//       name: 'Variance Vigilantes',
//       tlName: 'Shai Bacani',
//       tlEmail: 'caitlin.mcmanus@housecallpro.com',
//       ccEmail: 'shai.bacani@housecallpro.com',
//       baTlName: 'Caitlin McManus',
//       bks: ['Jay Lanticse', 'Rhemy Jane Gabatin', 'Rene Bahian', 'Rochelle Bacani', 'Dezza Lim'],
//       bkAliases: { 'jaymark': 'Jay Lanticse', 'jaymark.lanticse': 'Jay Lanticse', 'dezzaklaire': 'Dezza Lim', 'dezzaklaire.lim': 'Dezza Lim', 'rhemy.gabatin': 'Rhemy Jane Gabatin', 'rhemy': 'Rhemy Jane Gabatin' },
//       srBk: null,
//       checkdownKey: 'VV_CHECKDOWN',
//       teamNameVariants: ['variance vigilantes', 'variance vigilante', 'vv'],
//       // TL transition: Caitlin → Shai (PM) as of week of Mar 3, 2026
//       pmTlStartDate: new Date(2026, 2, 3),  // March 3 2026
//       previousPmTl: 'Caitlin McManus',
//       previousPmTlHandle: 'caitlin.mcmanus',
//     },
//   },

//   ALL_TL_NAMES: ['Dustin Edwards', 'Soraya Volcy', 'Anna Espinosa', 'Caleb Wireman', 'Caitlin McManus', 'Shai Bacani'],
//   // BA TLs only — tracked for BizSolDetach (outreach responsibility)
//   BA_TL_NAMES: ['Caleb Wireman', 'Caitlin McManus'],
//   // All TLs who claim assignments (PM + BA for co-TL teams)
//   ASSIGNMENT_TL_NAMES: ['Dustin Edwards', 'Soraya Volcy', 'Anna Espinosa', 'Caleb Wireman', 'Caitlin McManus', 'Shai Bacani'],

//   C: {
//     NAVY:           '#0A2443',   // primary brand — headers, title bars
//     BLUE:           '#1D4ED8',   // accent — section borders, links
//     BLUE_DARK:      '#1E3A5F',   // TW column headers
//     BLUE_MED:       '#3B82F6',   // lighter accent
//     BLUE_LIGHT:     '#EFF6FF',   // very light blue bg — "what's expected" boxes
//     // Compliance — subtle fills with strong text, not loud cell fills
//     GREEN_BG:       '#BBF7D0',   // light green tint for row backgrounds
//     GREEN_TEXT:     '#15803D',   // dark green text on light backgrounds
//     GREEN_SOLID:    '#2D6A4F',   // deep forest green badge — muted, bold, professional
//     AMBER_BG:       '#FDE68A',   // light amber tint for row backgrounds
//     AMBER_TEXT:     '#92400E',   // dark amber text on light backgrounds
//     AMBER_SOLID:    '#B8860B',   // burnished dark gold badge — warm, not neon
//     RED_BG:         '#FECACA',   // light red tint for row backgrounds
//     RED_TEXT:       '#991B1B',   // dark red text on light backgrounds
//     RED_SOLID:      '#9B2335',   // deep brick red badge — serious without screaming
//     RED_DARK:       '#7C1D1D',   // very dark red — only for confirmed critical items
//     // Neutrals
//     WHITE:          '#FFFFFF',
//     OFF_WHITE:      '#F8FAFC',
//     LIGHT_GRAY:     '#F1F5F9',
//     BORDER:         '#E2E8F0',
//     MID_GRAY:       '#64748B',
//     DARK_GRAY:      '#1E293B',
//     SLATE:          '#475569',
//   },
// };


// // ── DATE UTILITIES ────────────────────────────────────────────

// function getWeekRanges() {
//   const now   = new Date();
//   const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
//   const dow   = today.getDay(); // 0=Sun

//   const twStart = new Date(today);
//   twStart.setDate(today.getDate() - (dow === 0 ? 6 : dow - 1)); // Monday of current week
//   const twEnd = new Date(today);

//   const lwEnd   = new Date(twStart); lwEnd.setDate(twStart.getDate() - 3);   // Friday of prior week
//   const lwStart = new Date(lwEnd);   lwStart.setDate(lwEnd.getDate() - 4);   // Monday of prior week

//   // 30-day lookback for verification items
//   const thirtyDayStart = new Date(today);
//   thirtyDayStart.setDate(today.getDate() - 30);

//   // 4-week rolling windows for trend analysis (W1 = LW, W2-W4 go further back)
//   // Each week is Mon-Fri; W1 is same as LW
//   // priorWeek: go exactly weeksBack * 7 days before refMonday (Mon), add 4 to get Friday
//   // e.g. weeksBack=1 from Mar 23 Mon -> Mar 16 Mon -> Mar 20 Fri ✓
//   function priorWeek(refMonday, weeksBack) {
//     const start = new Date(refMonday);
//     start.setDate(refMonday.getDate() - (weeksBack * 7));
//     const end = new Date(start);
//     end.setDate(start.getDate() + 4); // Friday of that week
//     return { start, end };
//   }
//   const w1 = { start: new Date(lwStart), end: new Date(lwEnd) }; // = LW
//   const w2 = priorWeek(lwStart, 1);
//   const w3 = priorWeek(lwStart, 2);
//   const w4 = priorWeek(lwStart, 3);

//   // fourWeekStart = Monday of W4 (earliest point needed for 4-week pulls)
//   const fourWeekStart = new Date(w4.start);

//   return { lwStart, lwEnd, twStart, twEnd, thirtyDayStart, w1, w2, w3, w4, fourWeekStart };
// }

// function inRange(val, start, end) {
//   if (!val) return false;
//   const d = val instanceof Date ? new Date(val.getFullYear(), val.getMonth(), val.getDate()) : new Date(val);
//   if (isNaN(d.getTime())) return false;
//   return d >= new Date(start.getFullYear(), start.getMonth(), start.getDate())
//       && d <= new Date(end.getFullYear(),   end.getMonth(),   end.getDate());
// }


// // Robust reporter formatter — handles all 3 historical formats in Raw_Intake col C:
// //   "Cheska Zulim"                  → "Cheska Zulim"
// //   "@cheska.zulim"                 → "cheska.zulim"
// //   "cheska.zulim@housecallpro.com" → "cheska.zulim"
// //   "<@U089GD1G725|Cheska Zulim>"   → "Cheska Zulim"
// function fmtReporter(raw) {
//   if (!raw) return '—';
//   var s = String(raw).trim();
//   if (!s) return '—';
//   // Slack mention format: <@UXXX|Display Name>
//   var slackMatch = s.match(/<@[A-Z0-9]+\|([^>]+)>/);
//   if (slackMatch) return slackMatch[1].trim();
//   // Email format: name@domain → take part before @
//   if (s.indexOf('@') > 0) return s.split('@')[0].trim();
//   // @handle format: strip leading @
//   if (s.charAt(0) === '@') return s.substring(1).trim();
//   // Plain name — return as-is
//   return s;
// }

// function fmtDate(d) {
//   if (!d) return '';
//   const dt = d instanceof Date ? d : new Date(d);
//   if (isNaN(dt.getTime())) return String(d);
//   return `${dt.getMonth()+1}/${dt.getDate()}/${dt.getFullYear()}`;
// }

// function workingDays(start, end) {
//   const days = [], cur = new Date(start);
//   while (cur <= end) {
//     if (cur.getDay() !== 0 && cur.getDay() !== 6) days.push(new Date(cur));
//     cur.setDate(cur.getDate() + 1);
//   }
//   return days;
// }

// function dk(d) {
//   const dt = d instanceof Date ? d : new Date(d);
//   return `${dt.getFullYear()}-${String(dt.getMonth()+1).padStart(2,'0')}-${String(dt.getDate()).padStart(2,'0')}`;
// }

// function responseTimeColor(hrs) {
//   // Generic — used where no specific rule applies
//   // null = actioned but no response timestamp captured → show green (actioned counts)
//   if (hrs === null || hrs === undefined) return CONFIG.C.GREEN_SOLID;
//   if (hrs < 24)  return CONFIG.C.GREEN_SOLID;
//   if (hrs < 48)  return CONFIG.C.AMBER_SOLID;
//   return CONFIG.C.RED_SOLID;
// }

// // Historical Launch / Maintenance Launch: 7 calendar days (1 week)
// // null = acknowledged but no timestamp captured → green
// function launchResponseColor(hrs) {
//   if (hrs === null || hrs === undefined) return CONFIG.C.GREEN_SOLID;
//   if (hrs <= 72)   return CONFIG.C.GREEN_SOLID;   // within 3 days — great
//   if (hrs <= 168)  return CONFIG.C.AMBER_SOLID;   // within 7 days — acceptable
//   return CONFIG.C.RED_SOLID;                      // over 7 days — flag
// }

// // BizSolDetach: 48 BUSINESS hours (weekends excluded)
// function businessHoursBetween(start, end) {
//   if (!start || !end) return null;
//   const s = start instanceof Date ? start : new Date(start);
//   const e = end instanceof Date ? end : new Date(end);
//   if (isNaN(s) || isNaN(e) || e <= s) return 0;
//   let hrs = 0;
//   const cur = new Date(s);
//   while (cur < e) {
//     const dow = cur.getDay(); // 0=Sun, 6=Sat
//     if (dow !== 0 && dow !== 6) hrs++; // count only Mon–Fri
//     cur.setHours(cur.getHours() + 1);
//   }
//   return hrs;
// }

// // BizSolDetach color: 48 business hours = 2 business days
// // null = responded but no timestamp captured → green (responded counts)
// function detachResponseColor(businessHrs) {
//   if (businessHrs === null || businessHrs === undefined) return CONFIG.C.GREEN_SOLID;
//   if (businessHrs <= 48)  return CONFIG.C.GREEN_SOLID;   // within 2 business days ✓
//   if (businessHrs <= 72)  return CONFIG.C.AMBER_SOLID;   // up to 3 business days — watch
//   return CONFIG.C.RED_SOLID;                              // overdue
// }

// // Account Reassignment color: up to 7 calendar days
// // null = claimed/acknowledged but no timestamp → green (actioned counts)
// function reassignResponseColor(hrs) {
//   if (hrs === null || hrs === undefined) return CONFIG.C.GREEN_SOLID;
//   if (hrs <= 72)   return CONFIG.C.GREEN_SOLID;   // within 3 days — great
//   if (hrs <= 168)  return CONFIG.C.AMBER_SOLID;   // within 7 days — acceptable
//   return CONFIG.C.RED_SOLID;                      // over 7 days — flag
// }

// function complianceColor(pct) {
//   if (pct >= 90) return CONFIG.C.GREEN_SOLID;
//   if (pct >= 70) return CONFIG.C.AMBER_SOLID;
//   return CONFIG.C.RED_SOLID;
// }

// // Subtle version for row backgrounds — light tint, not full color
// function complianceBg(pct) {
//   if (pct >= 90) return CONFIG.C.GREEN_BG;
//   if (pct >= 70) return CONFIG.C.AMBER_BG;
//   return CONFIG.C.RED_BG;
// }

// function complianceTextColor(pct) {
//   if (pct >= 90) return CONFIG.C.GREEN_TEXT;
//   if (pct >= 70) return CONFIG.C.AMBER_TEXT;
//   return CONFIG.C.RED_TEXT;
// }

// function norm(s) { return String(s || '').trim().toLowerCase(); }

// // Convert a solid status color to a soft light-tint version for row backgrounds
// function statusTint(solidColor) {
//   if (solidColor === CONFIG.C.GREEN_SOLID  || solidColor === '#059669') return CONFIG.C.GREEN_BG;
//   if (solidColor === CONFIG.C.AMBER_SOLID  || solidColor === '#D97706') return CONFIG.C.AMBER_BG;
//   if (solidColor === CONFIG.C.RED_SOLID    || solidColor === '#DC2626') return CONFIG.C.RED_BG;
//   if (solidColor === '#1D4ED8') return '#EFF6FF';
//   return CONFIG.C.LIGHT_GRAY;
// }

// // Light tint text color matching the status
// function statusTintText(solidColor) {
//   if (solidColor === CONFIG.C.GREEN_SOLID  || solidColor === '#059669') return CONFIG.C.GREEN_TEXT;
//   if (solidColor === CONFIG.C.AMBER_SOLID  || solidColor === '#D97706') return CONFIG.C.AMBER_TEXT;
//   if (solidColor === CONFIG.C.RED_SOLID    || solidColor === '#DC2626') return CONFIG.C.RED_TEXT;
//   if (solidColor === '#1D4ED8') return '#1D4ED8';
//   return CONFIG.C.DARK_GRAY;
// }

// // Convert full name to Slack handle format: "Dustin Edwards" → "dustin.edwards"
// function nameToHandle(s) { return String(s || '').trim().toLowerCase().replace(/\s+/g, '.'); }

// // Match a name against a field that may contain full name OR Slack handle
// function nameMatch(field, name) {
//   const f = norm(field);
//   const n = norm(name);
//   const h = nameToHandle(name);
//   return f.includes(n) || f.includes(h);
// }

// // Match a BK name against a title that uses Slack handles (e.g. "1:1 with ruth.antecristo and dustin.edwards")
// // Check if a token appears as a complete word in text — not as substring of a longer word.
// // e.g. "dan" matches "@dan.maliwat" but NOT "@danica.aloc"
// function tokenMatch(text, token) {
//   if (!token || token.length < 1) return false;
//   const escaped = token.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
//   return new RegExp('(?:^|[^a-z0-9])' + escaped + '(?:[^a-z0-9]|$)').test(text);
// }

// function bkInTitle(title, bkName, aliases) {
//   const t = norm(title);
//   const h = nameToHandle(bkName);  // e.g. "dan.maliwat"
//   const n = norm(bkName);          // e.g. "dan maliwat"
//   // Full handle or full name match first (most reliable)
//   if (t.includes(h) || t.includes(n)) return true;
//   // Part match — must be a whole word, 3+ chars
//   // "dan" matches in "@dan.maliwat" but NOT in "@danica.aloc"
//   const parts = h.split('.');
//   if (parts.some(p => p.length >= 3 && tokenMatch(t, p))) return true;
//   // Check aliases — e.g. "sheryl.catores" -> Sheng Domingo-Catores
//   if (aliases) {
//     for (const [alias, canonical] of Object.entries(aliases)) {
//       if (norm(canonical) !== n) continue;
//       const ah     = nameToHandle(alias);
//       const an     = norm(alias);
//       const aParts = ah.split('.');
//       if (t.includes(ah) || t.includes(an)) return true;
//       if (aParts.some(p => p.length >= 3 && tokenMatch(t, p))) return true;
//     }
//   }
//   return false;
// }

// // ── UNPLANNED OOO HELPERS ─────────────────────────────────────

// function personMatchesName(field, fullName, aliases) {
//   const f = norm(field);
//   const n = norm(fullName);
//   const h = nameToHandle(fullName);
//   if (!f) return false;
//   if (f === n || f.includes(n) || f.includes(h)) return true;
//   const parts = h.split('.');
//   if (parts.some(function(p) { return p.length >= 3 && tokenMatch(f, p); })) return true;
//   if (aliases) {
//     for (const alias in aliases) {
//       const canonical = aliases[alias];
//       if (norm(canonical) !== n) continue;
//       const ah = nameToHandle(alias);
//       const an = norm(alias);
//       if (f.includes(ah) || f.includes(an)) return true;
//       const aParts = ah.split('.');
//       if (aParts.some(function(p) { return p.length >= 3 && tokenMatch(f, p); })) return true;
//     }
//   }
//   return false;
// }

// function buildOooMap(unplannedOoo) {
//   const map = {};
//   (unplannedOoo || []).forEach(function(item) {
//     if (!item || !item.teamMember || !item.oooDates) return;
//     if (!map[item.teamMember]) map[item.teamMember] = new Set();
//     item.oooDates.forEach(function(d) { map[item.teamMember].add(d); });
//   });
//   return map;
// }

// // Robust OOO date parser — handles all formats Deputy might export
// // Always returns a local-midnight Date or null
// // Handles: Date objects, ISO (2026-03-30), US (03/30/2026), datetime strings
// function parseOooDate(raw) {
//   if (!raw) return null;
//   // Date object from Sheets — add 12hrs to survive UTC midnight → local previous-day shift
//   if (raw instanceof Date) {
//     if (isNaN(raw.getTime())) return null;
//     var shifted = new Date(raw.getTime() + 12 * 60 * 60 * 1000);
//     return new Date(shifted.getFullYear(), shifted.getMonth(), shifted.getDate());
//   }
//   var s = String(raw).trim();
//   if (!s) return null;
//   // US format: MM/DD/YYYY or M/D/YYYY (Deputy's most common CSV format)
//   var us = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
//   if (us) {
//     return new Date(parseInt(us[3]), parseInt(us[1]) - 1, parseInt(us[2]));
//   }
//   // ISO format: YYYY-MM-DD (strip any time component first)
//   var iso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
//   if (iso) {
//     return new Date(parseInt(iso[1]), parseInt(iso[2]) - 1, parseInt(iso[3]));
//   }
//   // UK/international: DD/MM/YYYY — only if day > 12 (unambiguous)
//   var uk = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
//   if (uk && parseInt(uk[1]) > 12) {
//     return new Date(parseInt(uk[3]), parseInt(uk[2]) - 1, parseInt(uk[1]));
//   }
//   // Last resort: let JS parse it, then shift 12hrs
//   var d = new Date(s);
//   if (!isNaN(d.getTime())) {
//     var shifted2 = new Date(d.getTime() + 12 * 60 * 60 * 1000);
//     return new Date(shifted2.getFullYear(), shifted2.getMonth(), shifted2.getDate());
//   }
//   return null;
// }

// function compileUnplannedOoo(ranges) {
//   // Reads unified OOO sheet — both planned (Deputy approved) and unplanned (day-of callout)
//   // Uses explicit OOO Start Date and OOO End Date columns — no timestamp inference
//   // Blank end date = single day out (same as start)
//   const { fourWeekStart, twEnd } = ranges;
//   const c = CONFIG.COLS.UNPLANNED_OOO;
//   return getRows('UNPLANNED_OOO')
//     .map(function(r) {
//       const teamMember  = String(col(r, c.teamMember) || '').trim();
//       const reason      = String(col(r, c.reason) || '').trim();
//       const oooType     = String(col(r, c.type) || '').trim();
//       const submittedBy = String(col(r, c.submittedBy) || '').trim();

//       if (!teamMember) return null;

//       // Parse OOO Start Date (col 2) — required
//       const startRaw = col(r, c.oooStart);
//       if (!startRaw) return null;
//       const start = parseOooDate(startRaw);
//       if (!start) return null;

//       // Parse OOO End Date (col 3) — optional; blank means single day
//       const endRaw = col(r, c.oooEnd);
//       let end;
//       if (endRaw) {
//         var parsedEnd = parseOooDate(endRaw);
//         end = parsedEnd || new Date(start);
//       } else {
//         end = new Date(start); // blank = single day
//       }

//       // Only include if any OOO date falls in our 4-week window
//       if (end < fourWeekStart || start > twEnd) return null;

//       // Build array of specific working days that are OOO
//       const oooDates = [];
//       const cur = new Date(start);
//       while (cur <= end) {
//         if (cur.getDay() !== 0 && cur.getDay() !== 6) {
//           oooDates.push(dk(cur));
//         }
//         cur.setDate(cur.getDate() + 1);
//       }

//       if (oooDates.length === 0) return null;

//       return { teamMember, reason, oooType, submittedBy, oooDates, start, end };
//     })
//     .filter(Boolean);
// }

// function getBkOooDatesForTeamMember(bkName, team, oooMap) {
//   const matched = new Set();
//   if (!oooMap) return matched;
//   Object.keys(oooMap).forEach(function(rawName) {
//     if (personMatchesName(rawName, bkName, team.bkAliases)) {
//       oooMap[rawName].forEach(function(d) { matched.add(d); });
//     }
//   });
//   return matched;
// }

// // ── DEPUTY PTO READER ─────────────────────────────────────────
// // Reads the "Deputy PTO" tab in the master workbook.
// // Tab is populated manually by Judy each Friday: copy-paste the Deputy leave export.
// // Header-aware — scans row 1 for keyword matches so column order doesn't matter.
// // ALL leave types treated as OOO regardless of label (sick/PTO/scheduled all count).
// // Returns same shape as compileUnplannedOoo() for seamless merging.

// function compileDeputyPto(wb, ranges) {
//   const { fourWeekStart, twEnd } = ranges;
//   try {
//     const sheet = wb.getSheetByName('Deputy PTO');
//     if (!sheet) {
//       Logger.log('Deputy PTO tab not found — skipping');
//       return [];
//     }
//     const rows = sheet.getDataRange().getValues();
//     if (rows.length < 2) return [];

//     // ── Detect columns from header row ──
//     const header = rows[0].map(function(h) { return String(h || '').trim().toLowerCase(); });

//     function findCol(keywords) {
//       for (var i = 0; i < header.length; i++) {
//         var h = header[i];
//         if (keywords.some(function(k) { return h.includes(k); })) return i;
//       }
//       return -1;
//     }

//     // Deputy report columns (YTD leave export):
//     //   "Team member" | "Leave Request Start Date" | "Leave Request End Date"
//     //   "Leave request policy" | "Leave Request Status" | ...
//     const colEmployee = findCol(['team member', 'employee', 'name', 'staff', 'person']);
//     const colStart    = findCol(['start date', 'start', 'from', 'date from', 'leave start', 'begin']);
//     const colEnd      = findCol(['end date', 'end', 'to', 'date to', 'leave end', 'finish', 'return']);
//     const colType     = findCol(['policy', 'leave type', 'type', 'category', 'reason', 'leave name']);
//     const colStatus   = findCol(['status', 'approval', 'approved']);

//     if (colEmployee === -1 || colStart === -1) {
//       Logger.log('Deputy PTO: could not detect Employee or Start columns in header: ' + header.join(', '));
//       return [];
//     }

//     Logger.log('Deputy PTO columns: employee=' + colEmployee + ' start=' + colStart + ' end=' + colEnd + ' type=' + colType + ' status=' + colStatus);

//     const results = [];

//     for (var i = 1; i < rows.length; i++) {
//       const row = rows[i];
//       const teamMember = String(row[colEmployee] || '').trim();
//       if (!teamMember) continue;

//       // Skip if status column exists and is explicitly rejected/pending
//       if (colStatus !== -1) {
//         const status = String(row[colStatus] || '').trim().toLowerCase();
//         // Only skip Cancelled — Declined may mean timed-out approval that was actually approved
//         // All other statuses (Approved, Pending, Declined) are treated as valid OOO
//         if (status && status.includes('cancel')) continue;
//       }

//       // Parse start date
//       const startRaw = colStart !== -1 ? row[colStart] : null;
//       if (!startRaw) continue;
//       // Parse dates safely — shift 12hrs to prevent UTC midnight → local previous-day bug
//       // Google Sheets returns Date objects at UTC midnight which can shift to prior day in Eastern time
//       const start = parseOooDate(startRaw);
//       if (!start) continue;

//       // Parse end date — if missing, treat as single day
//       let end;
//       if (colEnd !== -1 && row[colEnd]) {
//         const endRaw2 = row[colEnd];
//         var parsedDepEnd = parseOooDate(endRaw2);
//         end = parsedDepEnd || new Date(start);
//       } else {
//         end = new Date(start);
//       }

//       // Filter to 4-week window
//       if (end < fourWeekStart || start > twEnd) continue;

//       // Build working day list
//       const oooDates = [];
//       const cur = new Date(start);
//       while (cur <= end) {
//         if (cur.getDay() !== 0 && cur.getDay() !== 6) oooDates.push(dk(cur));
//         cur.setDate(cur.getDate() + 1);
//       }
//       if (oooDates.length === 0) continue;

//       const leaveType = colType !== -1 ? String(row[colType] || '').trim() : 'PTO';

//       results.push({
//         teamMember:  teamMember,
//         reason:      leaveType || 'Deputy PTO',
//         oooType:     'Planned (Deputy)',
//         submittedBy: 'Deputy export',
//         oooDates:    oooDates,
//         start:       start,
//         end:         end,
//         source:      'deputy',
//       });
//     }

//     Logger.log('Deputy PTO: ' + results.length + ' entries compiled');
//     return results;

//   } catch(e) {
//     Logger.log('compileDeputyPto error: ' + e.message);
//     return [];
//   }
// }

// // ── MERGE ALL OOO SOURCES ─────────────────────────────────────
// // Combines Unplanned OOO sheet + Deputy PTO tab into one deduplicated list.
// // De-duplication is by person + date key — a date that appears in both sources
// // is only excluded once. No double-penalizing or double-excusing.

// function compileAllOoo(unplannedOooRows, deputyPtoRows) {
//   // Build roster of ALL known names across Judy's teams (BKs + Sr.BKs + TLs)
//   // Only OOO items matching these people will be included — filters out Karen's team
//   // from the combined Deputy PTO export
//   var judyRosterNorms = new Set();
//   Object.values(CONFIG.TEAMS).forEach(function(team) {
//     (team.bks || []).forEach(function(bk) {
//       judyRosterNorms.add(norm(bk));
//       // Also add first name only for partial matching
//       judyRosterNorms.add(norm(bk).split(' ')[0]);
//     });
//     if (team.srBk)   { judyRosterNorms.add(norm(team.srBk));   judyRosterNorms.add(norm(team.srBk).split(' ')[0]); }
//     if (team.tlName) { judyRosterNorms.add(norm(team.tlName)); judyRosterNorms.add(norm(team.tlName).split(' ')[0]); }
//     if (team.baTlName) { judyRosterNorms.add(norm(team.baTlName)); judyRosterNorms.add(norm(team.baTlName).split(' ')[0]); }
//     // Also add from bkAliases
//     if (team.bkAliases) {
//       Object.values(team.bkAliases).forEach(function(canonical) {
//         judyRosterNorms.add(norm(canonical));
//         judyRosterNorms.add(norm(canonical).split(' ')[0]);
//       });
//     }
//   });

//   function isOnJudysTeam(rawName) {
//     var n = norm(rawName || '');
//     if (!n) return false;
//     // Check exact match or first-name match against roster
//     if (judyRosterNorms.has(n)) return true;
//     var firstName = n.split(' ')[0];
//     // First name must be at least 4 chars to avoid false positives (e.g. "Ann" matching "Anna")
//     if (firstName.length >= 4 && judyRosterNorms.has(firstName)) return true;
//     // Check if any roster name is contained in rawName or vice versa
//     for (var rn of judyRosterNorms) {
//       if (rn.length >= 4 && (n.includes(rn) || rn.includes(n))) return true;
//     }
//     return false;
//   }

//   // Build a map: normalizedName -> Set of date keys (auto-deduplicates)
//   const dateMap = {};

//   function addToMap(rows) {
//     (rows || []).forEach(function(item) {
//       if (!item || !item.teamMember || !item.oooDates) return;
//       const key = norm(item.teamMember);
//       if (!dateMap[key]) dateMap[key] = { teamMember: item.teamMember, dates: new Set(), entries: [] };
//       item.oooDates.forEach(function(d) { dateMap[key].dates.add(d); });
//       dateMap[key].entries.push(item);
//     });
//   }

//   // Filter each source to Judy's roster before merging
//   addToMap((unplannedOooRows || []).filter(function(item) {
//     return item && isOnJudysTeam(item.teamMember);
//   }));
//   addToMap((deputyPtoRows || []).filter(function(item) {
//     return item && isOnJudysTeam(item.teamMember);
//   }));

//   // Flatten back to array with merged oooDates per person
//   const merged = [];
//   Object.values(dateMap).forEach(function(info) {
//     // Use the most informative entry (prefer unplanned entries, they have richer context)
//     const best = info.entries.find(function(e) { return e.source !== 'deputy'; }) || info.entries[0];
//     var hasUnplanned = info.entries.some(function(e) { return e.source !== 'deputy'; });
//     var hasDeputy    = info.entries.some(function(e) { return e.source === 'deputy'; });
//     var sourceLabel  = hasUnplanned && hasDeputy ? 'Both sources'
//                      : hasDeputy ? 'Deputy'
//                      : 'OOO Sheet';
//     // Prefer the unplanned OOO reason (more specific) — fall back to Deputy reason
//     var bestReason = (best.reason && best.reason.trim()) ? best.reason
//       : info.entries.map(function(e) { return e.reason || ''; }).filter(Boolean)[0] || '';

//     merged.push({
//       teamMember:  best.teamMember,
//       reason:      bestReason,
//       oooType:     sourceLabel,
//       submittedBy: info.entries.map(function(e) { return e.submittedBy || ''; }).filter(Boolean).join(', '),
//       oooDates:    Array.from(info.dates),
//       sources:     info.entries.map(function(e) { return e.source || 'ooo_sheet'; }),
//     });
//   });

//   Logger.log('compileAllOoo: ' + unplannedOooRows.length + ' unplanned + ' + deputyPtoRows.length + ' deputy = ' + merged.length + ' people, ' +
//     merged.reduce(function(s, m) { return s + m.oooDates.length; }, 0) + ' total OOO days (deduplicated)');

//   return merged;
// }



// // ── TEAM HEALTH SCORE ─────────────────────────────────────────
// // Composite 0-100 score per team. Used in Executive View + team tab headers.
// // Weights: 50% compliance, 30% 1:1 coverage, 20% no critical flags
// function computeTeamHealthScore(teamKey, data) {
//   const ckd    = data.checkdowns[teamKey];
//   const team   = CONFIG.TEAMS[teamKey];
//   const bkData = Object.values(ckd.bks);

//   // ── WEIGHTS ──────────────────────────────────────────────────
//   // 50% checkdown compliance  — only real-time visibility into remote team daily work
//   // 35% 1:1 consistency      — TL coaching investment, early warning system
//   // 15% no critical flags    — BKs at 0% both weeks = immediate escalation required
//   //
//   // Verification (detach/assignments/support) is intentionally EXCLUDED from the score.
//   // Reason: volume of items received is outside TL control. Response behavior is tracked
//   // and displayed separately as a TL Accountability section — not mixed into team health.

//   // 1. Compliance (45%)
//   // Count how many BKs have valid data for W3 and W4 (older weeks)
//   // If fewer than half the team has W3/W4 data, we don't have a meaningful 4-week avg yet.
//   // In that case use the LW/TW average to avoid inflating the score with partial data.
//   const bksWithW3 = bkData.filter(b => b.w3Pct !== null).length;
//   const bksWithW4 = bkData.filter(b => b.w4Pct !== null).length;
//   const hasEnough4wData = bksWithW3 >= Math.ceil(bkData.length / 2) &&
//                           bksWithW4 >= Math.ceil(bkData.length / 2);

//   const compliancePct = hasEnough4wData && ckd.team4wAvg > 0
//     ? ckd.team4wAvg
//     : Math.round((ckd.teamLwPct + ckd.teamTwPct) / 2);

//   const complianceScore = compliancePct * 0.50;

//   // 2. 1:1 consistency (30%) — derived from per-BK coverage grid (single source of truth)
//   // A week counts if ANY BK on this team received a 1:1 that week.
//   // This ensures score matches exactly what's displayed in the coverage grid.
//   const teamCoverage = data.oneOnOnes.bk1on1Coverage && data.oneOnOnes.bk1on1Coverage[team.name];
//   let oneOnOnePct = 0;
//   if (teamCoverage) {
//     const allMembers = team.srBk ? [...team.bks, team.srBk] : [...team.bks];
//     // For each of the 4 weeks, check if at least one team member received a 1:1
//     const weeksCovered = [0, 1, 2, 3].filter(function(wi) {
//       return allMembers.some(function(bk) {
//         return teamCoverage[bk] && teamCoverage[bk].weeks[wi] && teamCoverage[bk].weeks[wi].received;
//       });
//     });
//     oneOnOnePct = Math.round((weeksCovered.length / 4) * 100);
//   }
//   const oneOnOneScore = oneOnOnePct * 0.35;

//   // 3. No critical flags (15%) — full 15 pts if zero 0%/0% BKs, scaled otherwise
//   const criticalCount = bkData.filter(b => b.lwPct === 0 && b.twPct === 0).length;
//   const flagScore     = criticalCount === 0 ? 15 : Math.max(0, 15 - (criticalCount * 7));

//   // 4. Verification response rate (10%) — conditional on items existing
//   // Gather all verification items for this team's TLs (both PM + BA for co-TL teams)
//   const tlNames = [team.tlName, team.baTlName].filter(Boolean);

//   // BizSolDetach — BA TL only
//   const bizsolItems = (data.tlVerification && data.tlVerification.bizsolItems || [])
//     .filter(x => tlNames.some(tl => norm(x.tl).includes(norm(tl))));

//   // Maintenance launches + reassignments — either TL on the team
//   const launchItems = [
//     ...(data.tlVerification && data.tlVerification.historicalItems || []),
//     ...(data.tlVerification && data.tlVerification.reassignItems   || []),
//   ].filter(x => x.team === team.name);

//   // Accounting support — tagged TL only
//   const acctItems = (data.tlVerification && data.tlVerification.acctSupportItems || [])
//     .filter(x => tlNames.some(tl => norm(x.tl || '').includes(norm(tl))));

//   const allVerifItems = [...bizsolItems, ...launchItems, ...acctItems];

//   // Verification data compiled for DISPLAY only — not included in health score
//   // TL accountability metrics (detach response, assignments, support) are shown
//   // separately on the Summary Dashboard. They are outside TL volume control.
//   let verifScore = 0; // not in score
//   let verifPct   = 100;
//   let verifDetail = 'Not scored — see TL Accountability section';

//   if (allVerifItems.length > 0) {
//     // Timeliness-weighted scoring — consistent with displayed green/amber/red colors:
//     //   Green  (responded on time)  = 1.0 — full credit
//     //   Amber  (responded but late) = 0.5 — partial credit
//     //   Red    (no response/overdue)= 0.0 — no credit
//     const GREEN  = CONFIG.C.GREEN_SOLID;
//     const AMBER  = CONFIG.C.AMBER_SOLID;
//     let weightedScore = 0;
//     let onTime = 0, late = 0, missed = 0;

//     allVerifItems.forEach(function(x) {
//       const actioned = x.responded === true || x.acked === true || x.claimed === true;
//       if (!actioned) {
//         missed++;
//         // no credit
//       } else if (x.statusColor === GREEN) {
//         weightedScore += 1.0;
//         onTime++;
//       } else if (x.statusColor === AMBER) {
//         weightedScore += 0.5;
//         late++;
//       } else {
//         // responded but color is red (e.g. responded extremely late)
//         weightedScore += 0.25;
//         late++;
//       }
//     });

//     const maxScore = allVerifItems.length;
//     verifPct   = Math.round((weightedScore / maxScore) * 100);
//     verifScore = verifPct * 0.1;

//     const parts = [];
//     if (onTime > 0) parts.push(onTime + ' on time');
//     if (late  > 0) parts.push(late  + ' late (-50%)');
//     if (missed > 0) parts.push(missed + ' missed');
//     verifDetail = parts.join(', ') + '  (' + verifPct + '% weighted)';
//   }

//   // Total: 50% compliance + 35% 1:1s + 15% flags = 100%
//   const total = Math.round(complianceScore + oneOnOneScore + flagScore);
//   const grade      = total >= 90 ? 'A' : total >= 80 ? 'B' : total >= 70 ? 'C' : 'D';
//   const gradeLabel = total >= 90 ? 'Excellent' : total >= 80 ? 'Strong' : total >= 70 ? 'Developing' : 'At Risk';
//   const gradeColor = total >= 90 ? CONFIG.C.GREEN_SOLID : total >= 80 ? '#1D4ED8' : total >= 70 ? CONFIG.C.AMBER_SOLID : CONFIG.C.RED_SOLID;

//   return {
//     score: total, grade, gradeLabel, gradeColor,
//     compliancePct, oneOnOnePct, criticalCount,
//     verifPct, verifDetail, verifItemCount: allVerifItems.length,
//   };
// }


// // ── SHEET READING ─────────────────────────────────────────────
// // Cache openById calls — each call is a network round-trip.
// // Opening the same spreadsheet 20 times adds ~10-20 seconds to execution.
// const SS_CACHE_ = {};
// function openSS_(id) {
//   if (!SS_CACHE_[id]) SS_CACHE_[id] = SpreadsheetApp.openById(id);
//   return SS_CACHE_[id];
// }

// function getRows(sheetKey) {
//   const id  = CONFIG.SOURCE_SHEETS[sheetKey];
//   const gid = CONFIG.SOURCE_GIDS[sheetKey];
//   try {
//     const ss = openSS_(id);
//     const sheet = gid === 0
//       ? ss.getSheets()[0]
//       : typeof gid === 'string'
//         ? (ss.getSheetByName(gid) || ss.getSheets()[0])
//         : (ss.getSheets().find(s => s.getSheetId() === gid) || ss.getSheets()[0]);
//     const data = sheet.getDataRange().getValues();
//     return data.length > 1 ? data.slice(1) : []; // skip header row
//   } catch(e) {
//     Logger.log('getRows(' + sheetKey + ') error: ' + e.message);
//     return [];
//   }
// }

// function col(row, colNum) { return row[colNum - 1]; } // 1-based helper

// // ── Dual-tab checkdown reader ─────────────────────────────────
// // Reads from old AND new tab for the transition period (March 26, 2026).
// // Before cutover: old tab only. After cutover: new tab only.
// // During the transition week both tabs may have data — this merges them.
// // Reads checkdown rows handling the old→new tab transition on March 26 2026.
// // Returns plain array of normalized {submittedBy, timestamp} objects so
// // compileCheckdowns never has to worry about column positions.
// function getCheckdownRows(sheetKey) {
//   const id  = CONFIG.SOURCE_SHEETS[sheetKey];
//   const cfg = CONFIG.SOURCE_GIDS[sheetKey];

//   // Legacy config (plain number or string) — single tab
//   if (!cfg || typeof cfg !== 'object') {
//     const rows = getRows(sheetKey);
//     const c    = CONFIG.COLS[sheetKey];
//     return rows.map(r => ({ submittedBy: r[c.submittedBy - 1], timestamp: r[c.timestamp - 1], _raw: r }));
//   }

//   // Dual-tab config — handle old and new tab with different column positions
//   try {
//     const today  = new Date();
//     const ss     = openSS_(id);
//     const result = [];

//     function readTab(gidOrName, cols) {
//       try {
//         let sheet;
//         if (gidOrName === 0 || gidOrName === '0') {
//           sheet = ss.getSheets()[0];
//         } else if (typeof gidOrName === 'string') {
//           sheet = ss.getSheetByName(gidOrName);
//         } else {
//           sheet = ss.getSheets().find(s => s.getSheetId() === gidOrName) || null;
//         }
//         if (!sheet) { Logger.log(sheetKey + ': tab not found — ' + gidOrName); return []; }
//         const data = sheet.getDataRange().getValues();
//         const rows = data.length > 1 ? data.slice(1) : [];
//         Logger.log(sheetKey + ': ' + rows.length + ' rows from "' + sheet.getName() + '"');
//         return rows.map(r => ({
//           submittedBy: r[cols.submittedBy - 1],
//           timestamp:   r[cols.timestamp   - 1],
//           _raw: r,
//         }));
//       } catch(e) {
//         Logger.log(sheetKey + ' readTab error (' + gidOrName + '): ' + e.message);
//         return [];
//       }
//     }

//     // Tab reading strategy:
//     //   Before cutover:      old tab only
//     //   During transition:   both tabs (cutover through cutover + 4 weeks)
//     //   After transition:    new tab only (old data has aged out of 4-week window)
//     const transitionEnd = new Date(cfg.cutoverDate);
//     transitionEnd.setDate(transitionEnd.getDate() + 28);

//     if (today < cfg.cutoverDate) {
//       result.push(...readTab(cfg.old, cfg.oldCols));
//       if (cfg.extraOldTabs) cfg.extraOldTabs.forEach(function(t) { result.push(...readTab(t, cfg.oldCols)); });
//     } else if (today <= transitionEnd) {
//       result.push(...readTab(cfg.old, cfg.oldCols));
//       if (cfg.extraOldTabs) cfg.extraOldTabs.forEach(function(t) { result.push(...readTab(t, cfg.oldCols)); });
//       result.push(...readTab(cfg.new, cfg.newCols));
//     } else {
//       result.push(...readTab(cfg.new, cfg.newCols));
//     }

//     Logger.log(sheetKey + ': total ' + result.length + ' normalized rows');
//     return result;

//   } catch(e) {
//     Logger.log(sheetKey + ' getCheckdownRows error: ' + e.message);
//     return [];
//   }
// }


// // ── BK NAME MATCHING ──────────────────────────────────────────

// function matchBk(submittedBy, team) {
//   const n = norm(submittedBy);
//   // Check aliases first
//   for (const [alias, canonical] of Object.entries(team.bkAliases)) {
//     if (n.includes(alias)) return canonical;
//   }
//   // Check canonical BK names
//   for (const bk of team.bks) {
//     const nBk = norm(bk);
//     if (n === nBk || n.includes(nBk) || nBk.includes(n)) return bk;
//     // First/last name partial match (at least 4 chars)
//     const parts = nBk.split(' ');
//     if (parts.some(p => p.length >= 3 && n.includes(p))) return bk;
//   }
//   return null;
// }

// function findTeamByName(teamStr) {
//   const n = norm(teamStr);
//   for (const team of Object.values(CONFIG.TEAMS)) {
//     if (team.teamNameVariants.some(v => n.includes(v))) return team.name;
//   }
//   return null;
// }

// function tlNameForTeam(teamName) {
//   const t = Object.values(CONFIG.TEAMS).find(t => t.name === teamName);
//   return t ? t.tlName : teamName;
// }


// // ── CHECKDOWN COMPILATION ─────────────────────────────────────

// function compileCheckdowns(teamKey, ranges, unplannedOoo) {
//   const team = CONFIG.TEAMS[teamKey];
//   const rows = getCheckdownRows(team.checkdownKey);
//   const { lwStart, lwEnd, twStart, twEnd, w1, w2, w3, w4, fourWeekStart } = ranges;
//   const lwDays = workingDays(lwStart, lwEnd);
//   const twDays = workingDays(twStart, twEnd);
//   const oooMap = buildOooMap(unplannedOoo);

//   const subs = {};
//   const dupes = [];
//   for (const bk of team.bks) subs[bk] = {};

//   for (const row of rows) {
//     const submittedBy = row.submittedBy;
//     const ts = row.timestamp;
//     if (!submittedBy || !ts) continue;
//     if (!inRange(ts, fourWeekStart, twEnd)) continue;
//     const bkName = matchBk(submittedBy, team);
//     if (!bkName) continue;
//     const key = dk(ts);
//     subs[bkName][key] = (subs[bkName][key] || 0) + 1;
//     if (subs[bkName][key] === 2 && inRange(ts, lwStart, twEnd)) dupes.push({ bk: bkName, date: key });
//   }

//   // weekPct accepts pre-computed oooDates to avoid re-fetching per week
//   function weekPct(bkName, weekStart, weekEnd, oooDates) {
//     const days = workingDays(weekStart, weekEnd);
//     if (days.length === 0) return null;
//     const ooo = oooDates || getBkOooDatesForTeamMember(bkName, team, oooMap);
//     const eligibleDays = days.filter(function(d) { return !ooo.has(dk(d)); });
//     if (eligibleDays.length === 0) return 100;
//     const hits = eligibleDays.filter(function(d) { return (subs[bkName][dk(d)] || 0) > 0; }).length;
//     return Math.round((hits / eligibleDays.length) * 100);
//   }

//   // Pre-cache OOO dates for all BKs — avoid repeated oooMap scans
//   const bkOooCache = {};
//   for (const bkName of team.bks) {
//     bkOooCache[bkName] = getBkOooDatesForTeamMember(bkName, team, oooMap);
//   }

//   const bks = {};
//   for (const bkName of team.bks) {
//     const lwGrid = {}, twGrid = {};
//     let lwHits = 0, twHits = 0;
//     const oooDates = bkOooCache[bkName];
//     const lwEligibleDays = lwDays.filter(function(d) { return !oooDates.has(dk(d)); });
//     const twEligibleDays = twDays.filter(function(d) { return !oooDates.has(dk(d)); });

//     for (const day of lwDays) {
//       const key = dk(day);
//       const isOoo = oooDates.has(key);
//       const hit = isOoo ? null : ((subs[bkName][key] || 0) > 0 ? 1 : 0);
//       lwGrid[key] = hit;
//       if (hit === 1) lwHits += 1;
//     }
//     for (const day of twDays) {
//       const key = dk(day);
//       const isOoo = oooDates.has(key);
//       const hit = isOoo ? null : ((subs[bkName][key] || 0) > 0 ? 1 : 0);
//       twGrid[key] = hit;
//       if (hit === 1) twHits += 1;
//     }

//     const lwPct = lwEligibleDays.length > 0 ? Math.round((lwHits / lwEligibleDays.length) * 100) : 100;
//     const twPct = twEligibleDays.length > 0 ? Math.round((twHits / twEligibleDays.length) * 100) : 100;
//     const combDenom = lwEligibleDays.length + twEligibleDays.length;
//     const combPct = combDenom > 0 ? Math.round(((lwHits + twHits) / combDenom) * 100) : 100;

//     const w4Pct = weekPct(bkName, w4.start, w4.end, oooDates);
//     const w3Pct = weekPct(bkName, w3.start, w3.end, oooDates);
//     const w2Pct = weekPct(bkName, w2.start, w2.end, oooDates);
//     const w1Pct = lwPct;

//     let streak = 0;
//     for (const pct of [w1Pct, w2Pct, w3Pct, w4Pct]) {
//       if (pct === 100) streak++;
//       else break;
//     }

//     const validWeeks = [w4Pct, w3Pct, w2Pct, w1Pct].filter(function(p) { return p !== null; });
//     const fourWeekAvg = validWeeks.length > 0
//       ? Math.round(validWeeks.reduce(function(a, b) { return a + b; }, 0) / validWeeks.length) : 0;
//     const fourWeekTrend = (w4Pct !== null && w1Pct !== null)
//       ? (w1Pct > w4Pct ? '\u25b2' : w1Pct < w4Pct ? '\u25bc' : '\u2014') : '\u2014';

//     bks[bkName] = {
//       lwGrid, twGrid, lwPct, twPct, combPct,
//       lwHits, twHits,
//       lwEligibleDays: lwEligibleDays.length,
//       twEligibleDays: twEligibleDays.length,
//       oooDays: Array.from(oooDates),
//       trend: twPct > lwPct ? '\u25b2' : twPct < lwPct ? '\u25bc' : '\u2014',
//       w4Pct, w3Pct, w2Pct, w1Pct,
//       streak, fourWeekAvg, fourWeekTrend,
//     };
//   }

//   // Team-level rates using eligible slots (OOO excluded)
//   const totalLwHits = Object.values(bks).reduce(function(s, b) { return s + b.lwHits; }, 0);
//   const totalTwHits = Object.values(bks).reduce(function(s, b) { return s + b.twHits; }, 0);
//   const lwSlots = Object.values(bks).reduce(function(s, b) { return s + b.lwEligibleDays; }, 0);
//   const twSlots = Object.values(bks).reduce(function(s, b) { return s + b.twEligibleDays; }, 0);
//   const teamLwPct = lwSlots > 0 ? Math.round((totalLwHits / lwSlots) * 100) : 100;
//   const teamTwPct = twSlots > 0 ? Math.round((totalTwHits / twSlots) * 100) : 100;

//   function teamWeekPct(weekStart, weekEnd) {
//     const bkPcts = team.bks.map(function(bkName) {
//       return weekPct(bkName, weekStart, weekEnd);
//     }).filter(function(p) { return p !== null; });
//     if (bkPcts.length === 0) return null;
//     return Math.round(bkPcts.reduce(function(a,b){return a+b;},0) / bkPcts.length);
//   }

//   const tw4Rate = teamWeekPct(w4.start, w4.end);
//   const tw3Rate = teamWeekPct(w3.start, w3.end);
//   const tw2Rate = teamWeekPct(w2.start, w2.end);
//   const tw1Rate = teamWeekPct(w1.start, w1.end);
//   const validTeamWeeks = [tw4Rate, tw3Rate, tw2Rate, tw1Rate].filter(function(p) { return p !== null; });
//   const team4wAvg = validTeamWeeks.length > 0
//     ? Math.round(validTeamWeeks.reduce(function(a,b){return a+b;},0) / validTeamWeeks.length)
//     : Math.round((teamLwPct + teamTwPct) / 2);

//   return {
//     team: team.name,
//     bks, lwDays, twDays, dupes,
//     teamLwPct, teamTwPct,
//     teamTrend: teamTwPct > teamLwPct ? '\u25b2' : teamTwPct < teamLwPct ? '\u25bc' : '\u2014',
//     team4wAvg: Math.round(team4wAvg),
//     w1, w2, w3, w4,
//   };
// }


// // ── 1:1 COMPILATION ───────────────────────────────────────────

// function compile1on1s(ranges, unplannedOoo) {
//   const { lwStart, twEnd, w1, w2, w3, w4, fourWeekStart } = ranges;
//   const c = CONFIG.COLS;

//   // Pull all TL→Rep 1:1s for the current period (LW+TW)
//   const tlRep1on1s = getRows('TL_REP_1ON1')
//     .filter(r => inRange(col(r, c.TL_REP.timestamp), lwStart, twEnd))
//     .map(r => ({
//       title:       String(col(r, c.TL_REP.title)       || ''),
//       meetingDate: col(r, c.TL_REP.meetingDate),
//       atRisk:      String(col(r, c.TL_REP.atRisk)      || ''),
//       submittedBy: String(col(r, c.TL_REP.submittedBy) || ''),
//       timestamp:   col(r, c.TL_REP.timestamp),
//       // Rich content fields from the form
//       assignments: String(col(r, 4) || ''),   // current status / roadblocks
//       qaFeedback:  String(col(r, 5) || ''),   // QA evaluation feedback
//       pastDue:     String(col(r, 6) || ''),   // past due tasks
//       helpNeeded:  String(col(r, 7) || ''),   // additional help/resources needed
//       wentWell:    String(col(r, 8) || ''),   // what went well
//       notes:       String(col(r, 10) || ''),  // general notes
//     }));

//   // Pull ALL TL→Rep 1:1s for 4-week trend (W4 start to today)
//   // TL→BK 1:1s — filter wide, use meetingDate for week assignment where available
//   const allTlRep4w = getRows('TL_REP_1ON1')
//     .filter(r => {
//       const meetDate = col(r, c.TL_REP.meetingDate);
//       const subDate  = col(r, c.TL_REP.timestamp);
//       return inRange(meetDate, fourWeekStart, twEnd) || inRange(subDate, fourWeekStart, twEnd);
//     })
//     .map(r => ({
//       title:       String(col(r, c.TL_REP.title)       || ''),
//       meetingDate: col(r, c.TL_REP.meetingDate),
//       submittedBy: String(col(r, c.TL_REP.submittedBy) || ''),
//       timestamp:   col(r, c.TL_REP.timestamp),
//     }));

//   // Build 4-week 1:1 consistency per TL
//   // Handles transition TLs (Anna/Shai): only score weeks they've been in seat
//   // Downline 1:1s — filter by MEETING DATE not submit timestamp
//   // The meeting date is what determines which week the 1:1 counts toward.
//   // Submissions are often entered after the fact so timestamp is unreliable for week assignment.
//   const downline1on1s = getRows('MGR_DOWNLINE_1ON1')
//     .filter(r => {
//       const meetDate = col(r, c.DOWNLINE.meetingDate);
//       const subDate  = col(r, c.DOWNLINE.timestamp);
//       // Accept if meeting date falls in our 4-week window, OR submit date does (belt-and-suspenders)
//       return inRange(meetDate, fourWeekStart, twEnd) || inRange(subDate, fourWeekStart, twEnd);
//     })
//     .map(r => ({
//       title:       String(col(r, c.DOWNLINE.title)       || ''),
//       meetingDate: col(r, c.DOWNLINE.meetingDate),
//       submittedBy: String(col(r, c.DOWNLINE.submittedBy) || ''),
//       timestamp:   col(r, c.DOWNLINE.timestamp),
//     }));

//   const tl1on1Consistency = {};
//   // Build TL list from CONFIG so it stays correct if TLs change
//   // Include ALL TLs — PM and BA TLs both count toward 1:1 consistency
//   // For BA TLs: credit comes from manager downline 1:1s since they don't submit workflow 1:1s
//   const standardTLs = [];
//   Object.values(CONFIG.TEAMS).forEach(function(team) {
//     if (team.tlName && !standardTLs.includes(team.tlName)) standardTLs.push(team.tlName);
//     if (team.baTlName && !standardTLs.includes(team.baTlName)) standardTLs.push(team.baTlName);
//   });

//   // Build transition lookup from team config
//   const transitionMap = {};
//   for (const team of Object.values(CONFIG.TEAMS)) {
//     if (team.pmTlStartDate) {
//       transitionMap[team.tlName] = {
//         startDate:      team.pmTlStartDate,
//         previousTl:     team.previousPmTl,
//         previousHandle: team.previousPmTlHandle,
//       };
//     }
//   }

//   for (const tl of standardTLs) {
//     const transition = transitionMap[tl];
//     const weeks = [w4, w3, w2, w1].map(w => {
//       if (transition && w.start < transition.startDate) {
//         // Pre-transition week — check prior TL's submissions
//         const prevSubmitted = allTlRep4w.some(r =>
//           inRange(r.timestamp, w.start, w.end) &&
//           nameMatch(r.submittedBy, transition.previousTl)
//         );
//         return { start: w.start, end: w.end, submitted: prevSubmitted, priorTl: true, tlLabel: transition.previousTl };
//       }
//       // Current TL's week — check PM TL, BA TL (co-TL teams), submit aliases, and downline 1:1s
//       // Find team by PM TL name OR BA TL name
//       const team = Object.values(CONFIG.TEAMS).find(function(t) {
//         return t.tlName === tl || t.baTlName === tl;
//       });
//       const tlAliases   = (team && team.tlSubmitAliases) || [];
//       const baTlName    = (team && team.baTlName) || null;
//       // If this TL IS the BA TL, note that — BA TLs don't submit 1:1 workflows
//       // so tlSubmitted will be false, but downlineMet can still give them credit
//       const isThisBaTl  = team && team.baTlName === tl;

//       // Check TL workflow submissions — either PM or BA TL submitting counts
//       const tlSubmitted = allTlRep4w.some(function(r) {
//         if (!inRange(r.timestamp, w.start, w.end)) return false;
//         if (nameMatch(r.submittedBy, tl)) return true;
//         if (tlAliases.some(function(a) { return norm(r.submittedBy).includes(norm(a)); })) return true;
//         if (baTlName && nameMatch(r.submittedBy, baTlName)) return true;
//         return false;
//       });

//       // Also check downline 1:1s — use MEETING DATE for week assignment
//       // Only count submissions by leaders (Steve/Morgan), not by the TL themselves
//       const downlineSubmitted = downline1on1s.some(function(r) {
//         const dateToCheck = r.meetingDate && r.meetingDate instanceof Date && !isNaN(r.meetingDate)
//           ? r.meetingDate : r.timestamp;
//         if (!inRange(dateToCheck, w.start, w.end)) return false;
//         // Skip if the TL themselves submitted this report (avoids false credits from TL→BK reports)
//         var rSubNorm = norm(r.submittedBy || '');
//         if (nameMatch(r.submittedBy, tl) || (baTlName && nameMatch(r.submittedBy, baTlName))) return false;
//         if (rSubNorm.length > 4 && (norm(tl).includes(rSubNorm) || rSubNorm.includes(norm(tl).split(' ')[0]))) return false;
//         return nameMatch(r.title, tl) ||
//           (baTlName && nameMatch(r.title, baTlName)) ||
//           tlAliases.some(function(a) { return norm(r.title).includes(norm(a)); });
//       });

//       const submitted = tlSubmitted || downlineSubmitted;

//       // Check if TL has an OOO entry for any day in this week
//       // If so, exempt the week — don't count as missed, remove from denominator
//       const tlOooDates = new Set();
//       (unplannedOoo || []).forEach(function(item) {
//         if (personMatchesName(item.teamMember, tl, {})) {
//           (item.oooDates || []).forEach(function(d) { tlOooDates.add(d); });
//         }
//       });
//       const workDaysThisWeek = workingDays(w.start, w.end);
//       const tlOooThisWeek = workDaysThisWeek.some(function(d) { return tlOooDates.has(dk(d)); });
//       // Exempt = TL was OOO AND nothing was submitted (if they submitted despite OOO, count it normally)
//       const oooExempt = tlOooThisWeek && !submitted;

//       return { start: w.start, end: w.end, submitted, oooExempt, priorTl: false, tlLabel: tl };
//     });

//     // Score only in-seat, non-exempt weeks for current TL
//     const inSeatWeeks    = weeks.filter(function(w) { return !w.priorTl && !w.oooExempt; });
//     const weeksSubmitted = inSeatWeeks.filter(function(w) { return w.submitted; }).length;
//     const totalScored    = inSeatWeeks.length || 1;

//     tl1on1Consistency[tl] = {
//       weeks,
//       weeksSubmitted,
//       totalScored,
//       pct: Math.round((weeksSubmitted / totalScored) * 100),
//       isTransitioning: !!transition,
//       inSeatWeeks: inSeatWeeks.length,
//     };
//   }

//   // Manager→TL 1:1s — pull full 4-week window, use meetingDate for week assignment
//   const mgrTl1on1s = getRows('MGR_TL_1ON1')
//     .filter(r => {
//       const meetDate = col(r, c.MGR_TL.meetingDate);
//       const subDate  = col(r, c.MGR_TL.timestamp);
//       return inRange(meetDate, fourWeekStart, twEnd) || inRange(subDate, fourWeekStart, twEnd);
//     })
//     .map(r => ({
//       title:       String(col(r, c.MGR_TL.title)       || ''),
//       meetingDate: col(r, c.MGR_TL.meetingDate),
//       teamHealth:  String(col(r, c.MGR_TL.teamHealth)  || ''),  // Col 3
//       using1on1:   String(col(r, 4)  || ''),   // Using rep dashboard for 1:1?
//       monDueDates: String(col(r, 5)  || ''),   // Monitoring due dates?
//       atRisk:      String(col(r, c.MGR_TL.atRisk) || ''),       // Col 6 — at risk reps
//       helpNeeded:  String(col(r, 7)  || ''),   // Additional help/resources
//       workload:    String(col(r, 8)  || ''),   // Workload / pressure points
//       notes:       String(col(r, 9)  || ''),   // General notes
//       submittedBy: String(col(r, c.MGR_TL.submittedBy) || ''),
//       timestamp:   col(r, c.MGR_TL.timestamp),
//     }));


//   // ── Per-BK 1:1 coverage grid across 4 weeks ──
//   // For each team, for each BK, track which of W4/W3/W2/W1 they received a 1:1 in
//   const bk1on1Coverage = {};
//   for (const team of Object.values(CONFIG.TEAMS)) {
//     const teamCoverage = {};
//     // Include ALL team members in 1:1 coverage — regular BKs AND Sr. BK
//     // Sr. BKs are excluded from checkdown compliance counts but DO receive 1:1s
//     const allTeamMembers = team.srBk ? [...team.bks, team.srBk] : [...team.bks];
//     for (const bk of allTeamMembers) {
//       const weeks = [w4, w3, w2, w1].map(w => {
//         // Use meeting date for week assignment — submitted date is unreliable
//         const bkAliasesW = bk === team.srBk && team.srBkAliases
//           ? Object.assign({}, team.bkAliases, team.srBkAliases) : team.bkAliases;
//         const received =
//           allTlRep4w.some(function(r) {
//             const dateToCheck = r.meetingDate && r.meetingDate instanceof Date && !isNaN(r.meetingDate)
//               ? r.meetingDate : r.timestamp;
//             return inRange(dateToCheck, w.start, w.end) && bkInTitle(r.title, bk, bkAliasesW);
//           }) ||
//           downline1on1s.some(function(r) {
//             // Manager directly met with this BK — counts as coverage for that week
//             const dateToCheck = r.meetingDate && r.meetingDate instanceof Date && !isNaN(r.meetingDate)
//               ? r.meetingDate : r.timestamp;
//             return inRange(dateToCheck, w.start, w.end) && bkInTitle(r.title, bk, bkAliasesW);
//           });
//         return { start: w.start, end: w.end, received };
//       });
//       const weeksReceived   = weeks.filter(w => w.received).length;
//       const bkAliasesTP = bk === team.srBk && team.srBkAliases
//         ? Object.assign({}, team.bkAliases, team.srBkAliases) : team.bkAliases;
//       const receivedThisPeriod =
//         tlRep1on1s.some(function(r) { return bkInTitle(r.title, bk, bkAliasesTP); }) ||
//         downline1on1s.some(function(r) { return bkInTitle(r.title, bk, bkAliasesTP); });
//       const sessionCount =
//         tlRep1on1s.filter(function(r) { return bkInTitle(r.title, bk, bkAliasesTP); }).length +
//         downline1on1s.filter(function(r) { return bkInTitle(r.title, bk, bkAliasesTP); }).length;
//       teamCoverage[bk] = {
//         weeks,
//         weeksReceived,
//         pct: Math.round((weeksReceived / 4) * 100),
//         receivedThisPeriod,
//         sessionCount,      // >1 = additional sessions (coaching, catch-up etc)
//         isSrBk: bk === team.srBk,
//       };
//     }
//     // Store total member count including Sr. BK for coverage math
//     bk1on1Coverage[team.name] = teamCoverage;
//     bk1on1Coverage[team.name + '_memberCount'] = allTeamMembers.length;
//   }

//   return { tlRep1on1s, mgrTl1on1s, downline1on1s, tl1on1Consistency, bk1on1Coverage };
// }


// // ── TL VERIFICATION COMPILATION ───────────────────────────────

// function compileTlVerification(ranges) {
//   const { lwStart, thirtyDayStart, twEnd } = ranges;
//   const c = CONFIG.COLS;

//   // BizSolDetach — 30-day lookback, 48 BUSINESS HOURS response window (weekends excluded)
//   const bizsolItems = getRows('BIZSOL_DETACH')
//     .filter(r => inRange(col(r, c.BIZSOL.submittedTs), thirtyDayStart, twEnd))
//     .map(r => {
//       const tlRaw   = String(col(r, c.BIZSOL.tlPoc) || '');
//       // Field may contain Slack mention format: "<@U08PB888G9M|Caleb Wireman>"
//       // Extract display name after the pipe if present
//       const slackMatch = tlRaw.match(/<@[A-Z0-9]+[|]([^>]+)>/);
//       const tlDisplay  = slackMatch ? slackMatch[1] : tlRaw;
//       // BizSolDetach: only BA TLs handle outreach (Caleb, Caitlin)
//       const matched = CONFIG.BA_TL_NAMES.find(t =>
//         norm(tlDisplay).includes(norm(t)) || norm(tlDisplay).includes(nameToHandle(t)) ||
//         norm(tlRaw).includes(norm(t))     || norm(tlRaw).includes(nameToHandle(t))
//       );
//       if (!matched) return null;
//       const responded      = !!String(col(r, c.BIZSOL.pocResponded) || '').trim();
//       const subTs          = col(r, c.BIZSOL.submittedTs);
//       const resTs          = col(r, c.BIZSOL.responseTs);
//       // Use business hours for detach (48h window, weekends don't count)
//       const responseHrs    = (responded && resTs && subTs)
//         ? businessHoursBetween(new Date(subTs), new Date(resTs)) : null;
//       const statusColor    = responded ? detachResponseColor(responseHrs) : CONFIG.C.RED_SOLID;
//       return { orgId: col(r, 1), tl: matched, submittedTs: subTs, responded, responseHrs, statusColor, type: 'detach' };
//     })
//     .filter(Boolean);

//   // Historical Launch — 30-day lookback
//   const historicalItems = getRows('HISTORICAL_LAUNCH')
//     .filter(r => inRange(col(r, c.HIST.submittedTs), thirtyDayStart, twEnd))
//     .map(r => {
//       const teamName = findTeamByName(String(col(r, c.HIST.team) || ''));
//       if (!teamName) return null;
//       // Acknowledged col stores TL handle (e.g. @kelsey.jackson) or TRUE/FALSE
//       const ackedRaw = col(r, c.HIST.acknowledged);
//       const acked    = ackedRaw === true || (!!String(ackedRaw || '').trim() && String(ackedRaw).toLowerCase() !== 'false');
//       // Read who actually acknowledged — col 9 stores the TL handle when clicked
//       const ackedByRaw = String(col(r, c.HIST.acknowledgedBy) || '').trim();
//       const ackedByName = ackedByRaw && ackedByRaw !== 'TRUE' && ackedByRaw !== 'FALSE'
//         ? ackedByRaw.replace(/^@/, '') : tlNameForTeam(teamName);
//       const subTs   = col(r, c.HIST.submittedTs);
//       const ackTs   = col(r, c.HIST.ackTs);
//       const hrs     = (acked && ackTs && subTs) ? (new Date(ackTs) - new Date(subTs)) / 3600000 : null;
//       const statusColor = acked ? launchResponseColor(hrs) : CONFIG.C.RED_SOLID;
//       return { orgId: col(r, 1), team: teamName, tl: ackedByName, subTs, acked, hrs, statusColor, type: 'launch' };
//     })
//     .filter(Boolean);

//   // Account Reassignment — 30-day lookback, up to 7 calendar days response window
//   // Checks BOTH old "Claimed" button (col 10/11) and new "Acknowledged" button (col 13/14)
//   const reassignItems = getRows('ACCT_REASSIGNMENT')
//     .filter(r => inRange(col(r, c.REASSIGN.submittedTs), thirtyDayStart, twEnd))
//     .map(r => {
//       const teamName = findTeamByName(String(col(r, c.REASSIGN.team) || ''));
//       if (!teamName) return null;
//       // Accept either old "Claimed" (col 10) or new "Acknowledged" (col 13) as actioned
//       // For co-TL teams (RDR, VV) either the PM or BA TL can claim
//       const claimedBy      = String(col(r, c.REASSIGN.claimedBy)      || '').trim();
//       const acknowledgedBy = String(col(r, c.REASSIGN.acknowledgedBy) || '').trim();
//       const acked          = !!(claimedBy || acknowledgedBy);
//       const subTs          = col(r, c.REASSIGN.submittedTs);
//       const ackTs          = col(r, c.REASSIGN.ackTs) || col(r, c.REASSIGN.claimedTs);
//       const ackedBy        = acknowledgedBy || claimedBy;
//       const hrs            = (acked && ackTs && subTs) ? (new Date(ackTs) - new Date(subTs)) / 3600000 : null;
//       const statusColor    = acked ? reassignResponseColor(hrs) : CONFIG.C.RED_SOLID;
//       // Find which TL is responsible (PM TL for display, but either PM or BA can action)
//       const responsibleTl  = tlNameForTeam(teamName);
//       return { orgId: col(r, 1), team: teamName, tl: responsibleTl, subTs, acked, ackedBy, hrs, statusColor, type: 'reassign' };
//     })
//     .filter(Boolean);

//   // Accounting Support — only tickets submitted by Judy's BKs
//   const allBkMap = {};
//   for (const team of Object.values(CONFIG.TEAMS)) {
//     for (const bk of team.bks) allBkMap[norm(bk)] = { teamName: team.name, tlName: team.tlName };
//   }

//   const acctSupportItems = getRows('ACCT_SUPPORT')
//     .filter(r => inRange(col(r, c.ACCT_SUPPORT.timestamp), lwStart, twEnd))
//     .map(r => {
//       const submittedBy = String(col(r, c.ACCT_SUPPORT.submittedBy) || '');
//       const bkKey = Object.keys(allBkMap).find(k => norm(submittedBy).includes(k));
//       if (!bkKey) return null;
//       const { teamName, tlName } = allBkMap[bkKey];
//       const claimedBy = String(col(r, c.ACCT_SUPPORT.claimedBy) || '');
//       return {
//         requestType: String(col(r, c.ACCT_SUPPORT.requestType) || ''),
//         submittedBy, teamName, tlName,
//         timestamp:   col(r, c.ACCT_SUPPORT.timestamp),
//         claimedBy,
//         status:      String(col(r, c.ACCT_SUPPORT.status) || ''),
//         claimed:     !!claimedBy.trim(),
//       };
//     })
//     .filter(Boolean);

//   return { bizsolItems, historicalItems, reassignItems, acctSupportItems };
// }


// // ── TECH TICKETS ──────────────────────────────────────────────

// function compileTechTickets(ranges) {
//   const { lwStart, twEnd } = ranges;
//   const c = CONFIG.COLS.TECH;
//   return getRows('TECH_TICKETS')
//     .filter(r => inRange(col(r, c.submittedTs), lwStart, twEnd))
//     .map(r => ({
//       timestamp:  col(r, c.submittedTs),
//       reporter:   String(col(r, c.reporter) || ''),
//       sourceTeam: String(col(r, c.sourceTeam) || ''),
//       handler:    String(col(r, c.handler)    || ''),
//       issue:      String(col(r, c.issue)      || ''),
//       blocker:    String(col(r, c.blocker)    || ''),
//       handled:    !!String(col(r, c.handler)  || '').trim(),
//     }));
// }


// // ── SR. BK CHECKDOWN COMPILATION ────────────────────────────
// // Filters SRBK_CHECKDOWN by Team Lead (Col 1) to get per-Sr.BK daily grid
// // OOO days (null) excluded from compliance denominator

// function compileSrBkCheckdowns(ranges, unplannedOoo) {
//   const { lwStart, lwEnd, twStart, twEnd, w1, w2, w3, w4, fourWeekStart } = ranges;
//   const cols = CONFIG.COLS.SRBK_CHECKDOWN;
//   const rows = getRows('SRBK_CHECKDOWN');
//   const oooMap = buildOooMap(unplannedOoo);

//   const srBks = [
//     { name: 'Ida Gammod',    tlName: 'Dustin Edwards', teamKey: 'BUDGET_BEAVERS',
//       tlVariants: ['dustin', 'budget beaver', 'budget beavers', 'bb'] },
//     { name: 'Jared Maranga', tlName: 'Soraya Volcy',   teamKey: 'SCARLET_LEDGERS',
//       tlVariants: ['soraya', 'scarlet ledger', 'scarlet ledgers', 'sl'] },
//   ];

//   const result = {};

//   for (const srBk of srBks) {
//     const srRows = rows.filter(function(r) {
//       const tlRaw = norm(String(col(r, cols.tl) || ''));
//       if (!inRange(col(r, cols.timestamp), fourWeekStart, twEnd)) return false;
//       return nameMatch(tlRaw, srBk.tlName) || srBk.tlVariants.some(function(v) { return tlRaw.includes(v); });
//     });

//     const subs = {};
//     for (const row of srRows) {
//       const ts = col(row, cols.timestamp);
//       if (!ts) continue;
//       const key = dk(ts);
//       subs[key] = (subs[key] || 0) + 1;
//     }

//     const oooDates = getBkOooDatesForTeamMember(srBk.name, { bkAliases: {} }, oooMap);
//     const lwDays = workingDays(lwStart, lwEnd);
//     const twDays = workingDays(twStart, twEnd);
//     const lwEligibleDays = lwDays.filter(function(d) { return !oooDates.has(dk(d)); });
//     const twEligibleDays = twDays.filter(function(d) { return !oooDates.has(dk(d)); });

//     function weekPct(weekStart, weekEnd) {
//       const days = workingDays(weekStart, weekEnd);
//       if (days.length === 0) return null;
//       const eligibleDays = days.filter(function(d) { return !oooDates.has(dk(d)); });
//       if (eligibleDays.length === 0) return 100;
//       const hits = eligibleDays.filter(function(d) { return (subs[dk(d)] || 0) > 0; }).length;
//       return Math.round((hits / eligibleDays.length) * 100);
//     }

//     const lwGrid = {}, twGrid = {};
//     let lwHits = 0, twHits = 0;

//     for (const day of lwDays) {
//       const key = dk(day);
//       const isOoo = oooDates.has(key);
//       const hit = isOoo ? null : ((subs[key] || 0) > 0 ? 1 : 0);
//       lwGrid[key] = hit;
//       if (hit === 1) lwHits += 1;
//     }
//     for (const day of twDays) {
//       const key = dk(day);
//       const isOoo = oooDates.has(key);
//       const hit = isOoo ? null : ((subs[key] || 0) > 0 ? 1 : 0);
//       twGrid[key] = hit;
//       if (hit === 1) twHits += 1;
//     }

//     const lwPct = lwEligibleDays.length > 0 ? Math.round((lwHits / lwEligibleDays.length) * 100) : 100;
//     const twPct = twEligibleDays.length > 0 ? Math.round((twHits / twEligibleDays.length) * 100) : 100;
//     const w4Pct = weekPct(w4.start, w4.end);
//     const w3Pct = weekPct(w3.start, w3.end);
//     const w2Pct = weekPct(w2.start, w2.end);
//     const w1Pct = lwPct;

//     const validWeeks = [w4Pct, w3Pct, w2Pct, w1Pct].filter(function(p) { return p !== null; });
//     const fourWeekAvg = validWeeks.length > 0
//       ? Math.round(validWeeks.reduce(function(a, b) { return a + b; }, 0) / validWeeks.length) : 0;

//     let streak = 0;
//     for (const pct of [w1Pct, w2Pct, w3Pct, w4Pct]) {
//       if (pct === 100) streak++;
//       else break;
//     }

//     result[srBk.teamKey] = {
//       name: srBk.name, tlName: srBk.tlName,
//       lwGrid, twGrid, lwDays, twDays,
//       lwPct, twPct, fourWeekAvg, streak,
//       w4Pct, w3Pct, w2Pct, w1Pct,
//       trend: twPct > lwPct ? '\u25b2' : twPct < lwPct ? '\u25bc' : '\u2014',
//       fourWeekTrend: (w4Pct !== null && w1Pct !== null)
//         ? (w1Pct > w4Pct ? '\u25b2' : w1Pct < w4Pct ? '\u25bc' : '\u2014') : '\u2014',
//     };
//   }

//   return result;
// }


// function compileManagerScore(data, ranges) {
//   const teamKeys = ['BUDGET_BEAVERS', 'SCARLET_LEDGERS', 'RED_DEBT', 'VARIANCE_VIGILANTES'];

//   // 1. Overall team health (50%) — avg of all 4 team health scores
//   const teamHealthScores = teamKeys.map(k => computeTeamHealthScore(k, data).score);
//   const avgTeamHealth = Math.round(teamHealthScores.reduce((a, b) => a + b, 0) / teamHealthScores.length);
//   const teamHealthScore = avgTeamHealth * 0.5;

//   // 2. Manager TL 1:1 completion (30%) — 4-week view, per-TL, with downline credit
//   // Mirrors TL→BK consistency scoring exactly:
//   //   - For each of W4/W3/W2/W1, did manager meet with each TL?
//   //   - If Steve/Morgan did a downline 1:1 with that TL that week, it counts
//   //   - Score = TL-weeks with meeting / (numTLs * 4)
//   const standardTLs = [];
//   Object.values(CONFIG.TEAMS).forEach(function(team) {
//     if (team.tlName   && !standardTLs.includes(team.tlName))   standardTLs.push(team.tlName);
//     if (team.baTlName && !standardTLs.includes(team.baTlName)) standardTLs.push(team.baTlName);
//   });

//   const weeks4 = [ranges.w4, ranges.w3, ranges.w2, ranges.w1];
//   let tlWeeksMet = 0;
//   const tlWeekDetails = {}; // for display on team tabs

//   standardTLs.forEach(function(tl) {
//     const team = Object.values(CONFIG.TEAMS).find(function(t) { return t.tlName === tl; });
//     const tlAliases = (team && team.tlSubmitAliases) || [];
//     const baTlName  = (team && team.baTlName) || null;
//     const weeksMet = [];

//     weeks4.forEach(function(w) {
//       // Check manager→TL 1:1 submission (meeting date in this week)
//       const mgrMet = data.oneOnOnes.mgrTl1on1s.some(function(x) {
//         const dateToCheck = x.meetingDate && x.meetingDate instanceof Date && !isNaN(x.meetingDate)
//           ? x.meetingDate : x.timestamp;
//         if (!inRange(dateToCheck, w.start, w.end)) return false;
//         return nameMatch(x.title, tl) || nameMatch(x.submittedBy, tl) ||
//           (baTlName && nameMatch(x.title, baTlName)) ||
//           tlAliases.some(function(a) { return norm(x.title).includes(norm(a)); });
//       });

//       // Check downline 1:1 — if Steve/Morgan met with this TL that week, it counts
//       // CRITICAL: only credit when submitter is a leader (not the TL themselves)
//       // The downline source contains ALL downline reports including TL→BK reports
//       // submitted by Judy's TLs. Filtering by submitter prevents false credits.
//       const judyTlNormsForScore = standardTLs.map(function(t) { return norm(t); });
//       const downlineMet = data.oneOnOnes.downline1on1s.some(function(x) {
//         const dateToCheck = x.meetingDate && x.meetingDate instanceof Date && !isNaN(x.meetingDate)
//           ? x.meetingDate : x.timestamp;
//         if (!inRange(dateToCheck, w.start, w.end)) return false;
//         // Skip if the submitter is one of Judy's TLs (they submitted about their own team, not a leader meeting with them)
//         var subNorm = norm(x.submittedBy || '');
//         var submittedByJudyTl = judyTlNormsForScore.some(function(n) {
//           return subNorm.includes(n) || (subNorm.length > 4 && n.includes(subNorm));
//         });
//         if (submittedByJudyTl) return false;
//         return nameMatch(x.title, tl) ||
//           (baTlName && nameMatch(x.title, baTlName)) ||
//           tlAliases.some(function(a) { return norm(x.title).includes(norm(a)); });
//       });

//       const met = mgrMet || downlineMet;
//       if (met) tlWeeksMet++;
//       weeksMet.push({ week: w, met, downlineCovered: !mgrMet && downlineMet });
//     });

//     tlWeekDetails[tl] = weeksMet;
//   });

//   const totalPossible = standardTLs.length * 4;
//   const judyOneOnOnePct = totalPossible > 0
//     ? Math.round((tlWeeksMet / totalPossible) * 100) : 0;
//   const tlsMet = standardTLs.filter(function(tl) {
//     return tlWeekDetails[tl] && tlWeekDetails[tl].some(function(w) { return w.met; });
//   }).length;
//   const oneOnOneScore = judyOneOnOnePct * 0.3;

//   // 3. Overall team compliance (20%) — avg of all 4 teams' 4-week rolling avg
//   const teamAvgs = teamKeys.map(k => data.checkdowns[k].team4wAvg);
//   const overallCompliance = Math.round(teamAvgs.reduce((a, b) => a + b, 0) / teamAvgs.length);
//   const complianceScore = overallCompliance * 0.2;

//   // Tech tickets — tracked for display but not weighted (Judy is the only one handling these)
//   const tickets = data.techTickets;
//   const handledCount = tickets.filter(t => t.handled).length;
//   const handledPct = tickets.length === 0 ? 100 : Math.round((handledCount / tickets.length) * 100);

//   const total = Math.round(teamHealthScore + oneOnOneScore + complianceScore);
//   const grade = total >= 90 ? 'A' : total >= 80 ? 'B' : total >= 70 ? 'C' : 'D';
//   const gradeLabel = total >= 90 ? 'Excellent' : total >= 80 ? 'Strong' : total >= 70 ? 'Developing' : 'Needs Attention';
//   const gradeColor = total >= 90 ? CONFIG.C.GREEN_SOLID : total >= 80 ? '#1D4ED8' : total >= 70 ? CONFIG.C.AMBER_SOLID : CONFIG.C.RED_SOLID;

//   return {
//     score: total, grade, gradeLabel, gradeColor,
//     avgTeamHealth, judyOneOnOnePct, tlsMet, tlWeeksMet, totalPossible,
//     tlWeekDetails,
//     overallCompliance,
//     handledPct, ticketCount: tickets.length, handledCount,
//   };
// }




// // ── SHEET WRITING HELPERS ─────────────────────────────────────

// function getOrCreateTab(wb, name, index) {
//   // Pre-clear in runFridayScan already deleted all output tabs.
//   // This function just inserts a fresh sheet — never needs to delete.
//   // Defensive: if somehow the tab still exists (e.g. called outside of runFridayScan),
//   // delete and recreate it cleanly.
//   const existing = wb.getSheetByName(name);
//   if (existing) {
//     if (wb.getSheets().filter(s => s.getName() !== name).length === 0) {
//       wb.insertSheet('_temp_placeholder_');
//     }
//     try { wb.deleteSheet(existing); } catch(e) {}
//   }
//   return wb.insertSheet(name, index);
// }

// // Safe merge helper — breakApart first, then merge. Fast no-op on fresh sheets.
// function safeRange(sheet, r, c, numCols) {
//   const range = sheet.getRange(r, c, 1, numCols);
//   try { range.breakApart(); } catch(e) {}
//   if (numCols > 1) range.merge();
//   return range;
// }

// function cell(sheet, r, c, value, bg, fg, bold, size, colSpan) {
//   const range = (colSpan && colSpan > 1) ? safeRange(sheet, r, c, colSpan) : sheet.getRange(r, c);
//   range.setValue(value);
//   if (bg)   range.setBackground(bg);
//   if (fg)   range.setFontColor(fg);
//   if (bold) range.setFontWeight('bold');
//   if (size) range.setFontSize(size);
//   range.setVerticalAlignment('middle');
//   return range;
// }

// function sectionBar(sheet, r, label, colSpan, bg) {
//   const range = safeRange(sheet, r, 1, colSpan || 14);
//   range.setValue(label);
//   range.setBackground(bg || CONFIG.C.NAVY);
//   range.setFontColor(CONFIG.C.WHITE);
//   range.setFontWeight('bold');
//   range.setFontSize(11);
//   range.setVerticalAlignment('middle');
//   range.setHorizontalAlignment('left');
//   range.setPaddingLeft && range.setPaddingLeft(10);
//   range.setBorder(false, false, true, false, false, false, CONFIG.C.BLUE, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
//   sheet.setRowHeight(r, 32);
// }

// function tableHeader(sheet, r, labels, startCol) {
//   startCol = startCol || 1;
//   for (let i = 0; i < labels.length; i++) {
//     const c = sheet.getRange(r, startCol + i);
//     c.setValue(labels[i]);
//     c.setBackground('#1E3A5F');
//     c.setFontColor(CONFIG.C.WHITE);
//     c.setFontWeight('bold');
//     c.setFontSize(10);
//     c.setVerticalAlignment('middle');
//     c.setHorizontalAlignment('center');
//     c.setWrap(true);
//   }
//   sheet.setRowHeight(r, 28);
// }

// // Apply alternating row shading to a data range
// function applyRowShading(sheet, startRow, endRow, cols) {
//   for (let r = startRow; r <= endRow; r++) {
//     const bg = r % 2 === 0 ? '#F8FAFC' : '#FFFFFF';
//     sheet.getRange(r, 1, 1, cols).setBackground(bg);
//   }
// }

// // Apply standard sheet setup: freeze top rows, set default font
// function setupSheet(sheet, freezeRows) {
//   sheet.setFrozenRows(freezeRows || 1);
//   try { sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).setFontFamily('Calibri'); } catch(e) {}
// }


// // ── TAB 1: SUMMARY DASHBOARD ──────────────────────────────────

// // ── OOO METRICS HELPER ───────────────────────────────────────
// // Returns OOO summary for a team: total days, list of people, source breakdown
// function getTeamOooSummary(teamKey, data) {
//   var team = CONFIG.TEAMS[teamKey];
//   var allPeople = team.srBk ? team.bks.concat([team.srBk]) : team.bks.slice();
//   var oooItems = data.unplannedOoo || [];

//   var teamOoo = [];
//   oooItems.forEach(function(item) {
//     var isOnTeam = allPeople.some(function(p) { return personMatchesName(item.teamMember, p, team.bkAliases); }) ||
//       (team.srBkAliases && allPeople.some(function(p) { return personMatchesName(item.teamMember, p, team.srBkAliases); }));
//     if (isOnTeam) teamOoo.push(item);
//   });

//   if (teamOoo.length === 0) return { totalDays: 0, peopleCount: 0, label: '—', names: [], items: [] };

//   // Deduplicate by person+date
//   var personDays = {};
//   teamOoo.forEach(function(item) {
//     var key = item.teamMember;
//     if (!personDays[key]) personDays[key] = new Set();
//     (item.oooDates || []).forEach(function(d) { personDays[key].add(d); });
//   });

//   var names = Object.keys(personDays);
//   var totalDays = names.reduce(function(s, n) { return s + personDays[n].size; }, 0);
//   var label = totalDays === 0 ? '—'
//     : totalDays + ' day' + (totalDays > 1 ? 's' : '') + '  (' + names.join(', ') + ')';

//   return { totalDays: totalDays, peopleCount: names.length, label: label, names: names, items: teamOoo };
// }

// function writeSummaryDashboard(wb, data, ranges) {
//   SpreadsheetApp.flush(); // ensure prior operations are committed before writing
//   const sheet = getOrCreateTab(wb, 'Summary Dashboard', 0);
//   const { lwStart, lwEnd, twStart, twEnd } = ranges;
//   const C = CONFIG.C;
//   const TEAMS = CONFIG.TEAMS;
//   const teamKeys = ['BUDGET_BEAVERS', 'SCARLET_LEDGERS', 'RED_DEBT', 'VARIANCE_VIGILANTES'];
//   let r = 1;

//   // Sheet setup
//   sheet.setFrozenRows(3);
//   try {
//     sheet.setColumnWidth(1, 180);  // Team name
//     sheet.setColumnWidth(2, 20);   // spacer
//     sheet.setColumnWidth(3, 70);   // LW%
//     sheet.setColumnWidth(4, 70);   // TW%
//     sheet.setColumnWidth(5, 70);   // Trend
//     sheet.setColumnWidth(6, 60);   // 1:1s
//     sheet.setColumnWidth(7, 20);   // spacer
//     sheet.setColumnWidth(8, 60);   // Flags
//     sheet.setColumnWidth(9, 280);  // Notes
//     sheet.setColumnWidths(10, 5, 80); // remaining
//   } catch(e) {}

//   // Title
//   safeRange(sheet, r, 1, 12).setValue('FRIDAY OPS SCAN — SUMMARY DASHBOARD   ·   LW: ' + fmtDate(lwStart) + '-' + fmtDate(lwEnd) + '   ·   TW: ' + fmtDate(twStart) + '-' + fmtDate(twEnd));
//   sheet.getRange(r, 1).setBackground(C.NAVY); sheet.getRange(r, 1).setFontColor(C.WHITE); sheet.getRange(r, 1).setFontSize(13); sheet.getRange(r, 1).setFontWeight('bold'); sheet.getRange(r, 1).setHorizontalAlignment('center');
//   sheet.setRowHeight(r, 38); r += 2;

//   // Manager Score
//   const ms = data.managerScore;
//   if (ms) {
//     sectionBar(sheet, r, 'MANAGER PERFORMANCE OVERVIEW — JUDY GINGERICH', 12, '#1E3A5F'); r++;
//     // Label row
//     cell(sheet, r, 1,  'MANAGER SCORE',    '#EFF6FF',    C.BLUE,     true, 9, 2);
//     cell(sheet, r, 3,  'AVG TEAM HEALTH',  C.LIGHT_GRAY, C.MID_GRAY, true, 9, 2);
//     cell(sheet, r, 5,  'TL 1:1 COVERAGE',  C.LIGHT_GRAY, C.MID_GRAY, true, 9, 2);
//     cell(sheet, r, 7,  'TEAM COMPLIANCE',  C.LIGHT_GRAY, C.MID_GRAY, true, 9, 2);
//     cell(sheet, r, 9,  'TECH TICKETS',     C.LIGHT_GRAY, C.MID_GRAY, true, 9, 3);
//     sheet.setRowHeight(r, 18); r++;
//     // Value row
//     safeRange(sheet, r, 1, 2).setValue(`${ms.grade}  ${ms.score}`).setBackground(ms.gradeColor).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(26).setHorizontalAlignment('center').setVerticalAlignment('middle');
//     safeRange(sheet, r, 3, 2).setValue(`${ms.avgTeamHealth}`).setBackground(ms.gradeColor).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(22).setHorizontalAlignment('center').setVerticalAlignment('middle');
//     safeRange(sheet, r, 5, 2).setValue(`${ms.tlsMet}/4 TLs`).setBackground(complianceColor(ms.judyOneOnOnePct)).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(22).setHorizontalAlignment('center').setVerticalAlignment('middle');
//     safeRange(sheet, r, 7, 2).setValue(`${ms.overallCompliance}%`).setBackground(complianceColor(ms.overallCompliance)).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(22).setHorizontalAlignment('center').setVerticalAlignment('middle');
//     safeRange(sheet, r, 9, 3).setValue(`${ms.handledCount}/${ms.ticketCount}`).setBackground(complianceColor(ms.handledPct)).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(18).setHorizontalAlignment('center').setVerticalAlignment('middle');
//     sheet.setRowHeight(r, 40); r++;
//     // Sub-label row
//     cell(sheet, r, 1, ms.gradeLabel,              '#EFF6FF',    ms.gradeColor, true,  8, 2);
//     cell(sheet, r, 3, 'avg of all 4 teams (50%)', C.LIGHT_GRAY, C.MID_GRAY,   false, 8, 2);
//     cell(sheet, r, 5, `${ms.judyOneOnOnePct}% (30%)`, C.LIGHT_GRAY, C.MID_GRAY, false, 8, 2);
//     cell(sheet, r, 7, '4-wk rolling (20%)',        C.LIGHT_GRAY, C.MID_GRAY,   false, 8, 2);
//     cell(sheet, r, 9, 'triaged this period',        C.LIGHT_GRAY, C.MID_GRAY,   false, 8, 3);
//     sheet.setRowHeight(r, 14); r += 2;
//   }

//   // Team rollup
//   sectionBar(sheet, r, 'TEAM COMPLIANCE ROLLUP', 12); r++;
//   tableHeader(sheet, r, ['Team', '', 'LW %', 'TW %', '4-Wk Avg', 'Trend', '1:1s', 'OOO', 'Flags', 'Health Score', 'Notes', '']);
//   r++;

//   for (const key of teamKeys) {
//     const ckd  = data.checkdowns[key];
//     const team = TEAMS[key];
//     const bg   = C.LIGHT_GRAY;
//     // Count unique members covered including Sr. BK
//     const allMembersDash = team.srBk ? [...team.bks, team.srBk] : [...team.bks];
//     // Use bk1on1Coverage — same source as health score (includes downlines)
//     const teamCovDash = data.oneOnOnes.bk1on1Coverage && data.oneOnOnes.bk1on1Coverage[team.name];
//     const uniqueBksWith1on1 = allMembersDash.filter(function(bk) {
//       return teamCovDash && teamCovDash[bk] && teamCovDash[bk].receivedThisPeriod;
//     }).length;
//     const flagCount = Object.values(ckd.bks).filter(b => b.twPct < 100 || b.lwPct < 100).length;

//     // Use canonical computeTeamHealthScore — score derived from coverage grid, always matches team tabs
//     const thsSummary = computeTeamHealthScore(key, data);
//     const hScore     = thsSummary.score;
//     const hBg       = hScore >= 85 ? C.GREEN_BG  : hScore >= 65 ? C.AMBER_BG  : C.RED_BG;
//     const hFg       = hScore >= 85 ? C.GREEN_TEXT : hScore >= 65 ? C.AMBER_TEXT : C.RED_TEXT;

//     const teamOooSum = getTeamOooSummary(key, data);
//     const oooBg = teamOooSum.totalDays > 0 ? '#FFF7ED' : bg;
//     const oooFg = teamOooSum.totalDays > 0 ? '#92400E' : C.MID_GRAY;
//     safeRange(sheet, r, 1, 2).setValue(team.name).setBackground(bg).setFontColor(C.DARK_GRAY).setFontWeight('bold').setVerticalAlignment('middle');
//     cell(sheet, r, 3, ckd.teamLwPct + '%', complianceColor(ckd.teamLwPct), C.WHITE, true, 11);
//     cell(sheet, r, 4, ckd.teamTwPct + '%', complianceColor(ckd.teamTwPct), C.WHITE, true, 11);
//     cell(sheet, r, 5, ckd.team4wAvg + '%', complianceColor(ckd.team4wAvg), C.WHITE, true, 11);
//     cell(sheet, r, 6, ckd.teamTrend, bg, ckd.teamTrend === '▲' ? C.GREEN_TEXT : ckd.teamTrend === '▼' ? C.RED_TEXT : C.MID_GRAY, true, 13);
//     safeRange(sheet, r, 7, 1).setValue(uniqueBksWith1on1 + '/' + allMembersDash.length + ' BKs').setBackground(bg).setFontColor(C.DARK_GRAY).setHorizontalAlignment('center').setVerticalAlignment('middle');
//     // OOO column — amber if any OOO days, grey dash if none
//     sheet.getRange(r, 8).setValue(teamOooSum.totalDays > 0 ? teamOooSum.totalDays + 'd' : '—')
//       .setBackground(oooBg).setFontColor(oooFg).setFontWeight('bold').setFontSize(10)
//       .setHorizontalAlignment('center').setVerticalAlignment('middle');
//     cell(sheet, r, 9, flagCount > 0 ? flagCount : '✓', flagCount > 0 ? C.RED_SOLID : C.GREEN_SOLID, C.WHITE, true, 11);
//     // Health score badge
//     sheet.getRange(r, 10).setValue(hScore + ' — ' + (hScore >= 85 ? 'HEALTHY' : hScore >= 65 ? 'WATCH' : 'AT RISK')).setBackground(hBg).setFontColor(hFg).setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle');
//     // TW warning in notes column on summary dashboard
//     var twDropSumm = ckd.team4wAvg - ckd.teamTwPct;
//     if (twDropSumm >= 10) {
//       sheet.getRange(r, 11).setValue('⚠️ TW -' + twDropSumm + 'pp vs avg')
//         .setBackground('#FEF3C7').setFontColor('#92400E').setFontSize(9).setFontWeight('bold')
//         .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
//     } else {
//       sheet.getRange(r, 11).setBackground(bg);
//     }
//     sheet.setRowHeight(r, 28); r++;
//   }
//   r++;

//   // Flags
//   sectionBar(sheet, r, '🚨 NON-COMPLIANCE FLAGS', 12, C.RED_SOLID); r++;
//   tableHeader(sheet, r, ['BK Name', 'Team', 'LW %', 'TW %', 'Issue / Severity', '', '', '', '', '', '', '']);
//   r++;
//   let flagsFound = false;
//   for (const key of teamKeys) {
//     const ckd = data.checkdowns[key];
//     const team = TEAMS[key];
//     for (const [bkName, bkData] of Object.entries(ckd.bks)) {
//       if (bkData.lwPct < 100 || bkData.twPct < 100) {
//         flagsFound = true;
//         const critical = bkData.lwPct === 0 && bkData.twPct === 0;
//         const bg = critical ? C.RED_SOLID : C.AMBER_SOLID;
//         cell(sheet, r, 1, bkName, bg, C.WHITE, false, 10);
//         cell(sheet, r, 2, team.name, bg, C.WHITE, false, 10);
//         cell(sheet, r, 3, `${bkData.lwPct}%`, complianceColor(bkData.lwPct), C.WHITE, true, 10);
//         cell(sheet, r, 4, `${bkData.twPct}%`, complianceColor(bkData.twPct), C.WHITE, true, 10);
//         const msg = critical ? '🔴 CRITICAL — 0% both weeks — escalation required'
//           : bkData.twPct === 0 ? '🟡 TW: No submissions this week'
//           : bkData.lwPct === 0 ? '🟡 LW: No submissions last week'
//           : `Partial — review missed days`;
//         sheet.getRange(r, 5).setValue(msg).setBackground(bg).setFontColor(C.WHITE).setFontSize(10).setVerticalAlignment('middle');
//         r++;
//       }
//     }
//   }
//   if (!flagsFound) {
//     safeRange(sheet, r, 1, 14).setValue('✓ No non-compliance flags this period').setBackground(C.GREEN_BG).setFontColor(C.GREEN_TEXT).setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
//     r++;
//   }
//   r++;

//   // Tech Tickets
//   sectionBar(sheet, r, '🔧 TECH TICKETS', 12, C.DARK_GRAY); r++;
//   tableHeader(sheet, r, ['Date', 'Reporter', 'Source Team', 'Blocker?', 'Handler', 'Issue', '', '', '', '', '', '']);
//   r++;
//   if (data.techTickets.length === 0) {
//     safeRange(sheet, r, 1, 14).setValue('No tech tickets this period').setBackground(C.LIGHT_GRAY).setFontSize(10).setVerticalAlignment('middle'); r++;
//   } else {
//     for (const t of data.techTickets) {
//       const isBlocker = norm(t.blocker).startsWith('y') || norm(t.blocker) === 'true';
//       const bg = isBlocker ? '#FEE2E2' : C.LIGHT_GRAY;
//       cell(sheet, r, 1, fmtDate(t.timestamp), bg, C.DARK_GRAY, false, 10);
//       cell(sheet, r, 2, fmtReporter(t.reporter), bg, C.DARK_GRAY, false, 10);
//       cell(sheet, r, 3, t.sourceTeam, bg, C.DARK_GRAY, false, 10);
//       cell(sheet, r, 4, isBlocker ? '🔴 YES' : 'No', isBlocker ? C.RED_SOLID : C.GREEN_SOLID, C.WHITE, true, 10);
//       cell(sheet, r, 5, t.handler || '⚠ Unhandled', t.handled ? bg : C.AMBER_SOLID, t.handled ? C.DARK_GRAY : C.WHITE, false, 10);
//       sheet.getRange(r, 6, 1, 7).merge()
//         .setValue(t.issue.substring(0, 400))
//         .setBackground(bg).setFontColor(C.DARK_GRAY).setFontSize(9)
//         .setVerticalAlignment('top').setWrap(true);
//       sheet.setRowHeight(r, 50);
//       r++;
//     }
//   }
//   r++;

//   // TL Verification Summary
//   sectionBar(sheet, r, 'TL VERIFICATION SUMMARY', 12); r++;

//   // Verification detail note
//   sheet.getRange(r, 1)
//     .setValue('Note: Detailed verification items appear on each team tab. Summary below covers flags only.')
//     .setBackground('#EFF6FF').setFontColor('#1E40AF').setFontSize(9).setFontStyle('italic').setVerticalAlignment('middle');
//   r++;

//   // BizSolDetach
//   sheet.getRange(r, 1).setValue('BizSolDetach').setFontWeight('bold').setFontSize(10).setBackground('#E8F0FE').setFontColor(C.NAVY).setVerticalAlignment('middle'); r++;
//   tableHeader(sheet, r, ['TL', 'Org ID', 'Submitted', 'Responded?', 'Response Time', '', '', '', '', '', '', '']); r++;
//   if (data.tlVerification.bizsolItems.length === 0) {
//     safeRange(sheet, r, 1, 14).setValue('No BizSolDetach items tagged to Judy\'s TLs this period').setBackground(C.LIGHT_GRAY).setFontSize(10).setVerticalAlignment('middle'); r++;
//   } else {
//     let bizIdx = 0;
//     for (const item of data.tlVerification.bizsolItems) {
//       const statusBg = item.statusColor || responseTimeColor(item.responseHrs);
//       const rowBg    = bizIdx % 2 === 0 ? C.WHITE : C.OFF_WHITE;
//       cell(sheet, r, 1, item.tl,               rowBg, C.DARK_GRAY, false, 10);
//       cell(sheet, r, 2, String(item.orgId),     rowBg, C.DARK_GRAY, false, 10);
//       cell(sheet, r, 3, fmtDate(item.submittedTs), rowBg, C.MID_GRAY, false, 10);
//       // Status cell only gets the color
//       const statusLabel = item.responded ? '✓ Responded' : '✗ No Response — FLAG';
//       const rt = item.responseHrs !== null ? ` (${Math.round(item.responseHrs)} biz hrs)` : '';
//       cell(sheet, r, 4, statusLabel + rt, statusBg, C.WHITE, true, 10, 9);
//       r++; bizIdx++;
//     }
//   }
//   r++;

//   // Maintenance Launch
//   safeRange(sheet, r, 1, 14).setValue('Maintenance Launch Acknowledgments').setFontWeight('bold').setFontSize(10).setBackground('#E8F0FE').setFontColor(C.NAVY).setVerticalAlignment('middle'); r++;
//   tableHeader(sheet, r, ['TL', 'Team', 'Org ID', 'Type', 'Submitted', 'Acknowledged?', 'Response Time', '', '', '', '', '']); r++;
//   const allLaunch = [
//     ...data.tlVerification.historicalItems.map(x => ({ ...x, type: 'Historical' })),
//     ...data.tlVerification.reassignItems.map(x => ({ ...x, type: 'Reassignment' })),
//   ];
//   if (allLaunch.length === 0) {
//     safeRange(sheet, r, 1, 14).setValue('No maintenance launch items this period').setBackground(C.LIGHT_GRAY).setFontSize(10).setVerticalAlignment('middle'); r++;
//   } else {
//     let launchIdx = 0;
//     for (const item of allLaunch) {
//       const statusBg = item.statusColor || responseTimeColor(item.hrs);
//       const rowBg    = launchIdx % 2 === 0 ? C.WHITE : C.OFF_WHITE;
//       cell(sheet, r, 1, item.tl,           rowBg, C.DARK_GRAY, false, 10);
//       cell(sheet, r, 2, item.team,          rowBg, C.DARK_GRAY, false, 10);
//       cell(sheet, r, 3, String(item.orgId), rowBg, C.DARK_GRAY, false, 10);
//       cell(sheet, r, 4, item.type,          rowBg, C.MID_GRAY,  false, 10);
//       cell(sheet, r, 5, fmtDate(item.subTs),rowBg, C.MID_GRAY,  false, 10);
//       const actionWord = item.type === 'Reassignment' ? 'Claimed' : 'Acknowledged';
//       const statusLabel = item.acked ? `✓ ${actionWord}` : `✗ Not ${actionWord} — FLAG`;
//       const rt = item.hrs !== null ? ` (${Math.round(item.hrs)}h)` : '';
//       cell(sheet, r, 6, statusLabel + rt, statusBg, C.WHITE, true, 10, 7);
//       r++; launchIdx++;
//     }
//   }

//   // Column widths
//   [160,110,75,75,70,80,80,65,160,110,110,110].forEach((w, i) => sheet.setColumnWidth(i+1, w));
// }


// // ── TABS 2-5: TEAM TABS ───────────────────────────────────────

// function writeTeamTab(wb, teamKey, tabIndex, data, ranges) {
//   const team = CONFIG.TEAMS[teamKey];
//   const ckd  = data.checkdowns[teamKey];
//   const C    = CONFIG.C;
//   const { lwStart, lwEnd, twStart, twEnd } = ranges;
//   const sheet = getOrCreateTab(wb, team.name, tabIndex);
//   const twDays = ckd.twDays;
//   const lwDays = ckd.lwDays;
//   const dayLabels = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri'];
//   let r = 1;

//   // Sheet setup — column widths, freeze, font
//   sheet.setFrozenRows(2);
//   try {
//     sheet.setColumnWidth(1, 170);   // BK name
//     sheet.setColumnWidth(2, 65);    // Mon TW
//     sheet.setColumnWidth(3, 65);    // Tue TW
//     sheet.setColumnWidth(4, 65);    // Wed TW
//     sheet.setColumnWidth(5, 65);    // Thu TW
//     sheet.setColumnWidth(6, 65);    // Fri TW
//     sheet.setColumnWidth(7, 65);    // Mon LW
//     sheet.setColumnWidth(8, 65);    // Tue LW
//     sheet.setColumnWidth(9, 65);    // Wed LW
//     sheet.setColumnWidth(10, 65);   // Thu LW
//     sheet.setColumnWidth(11, 65);   // Fri LW
//     sheet.setColumnWidth(12, 65);   // TW%
//     sheet.setColumnWidth(13, 65);   // LW%
//     sheet.setColumnWidth(14, 80);   // Trend
//   } catch(e) {}

//   // Title bar

//   safeRange(sheet, r, 1, 14).setValue(team.name.toUpperCase() + '   ·   TL: ' + team.tlName + (team.baTlName ? '  (PM)  +  ' + team.baTlName + '  (BA)' : '') + '   ·   LW: ' + fmtDate(lwStart) + '-' + fmtDate(lwEnd) + '   TW: ' + fmtDate(twStart) + '-' + fmtDate(twEnd));
//   sheet.getRange(r, 1).setBackground(C.NAVY); sheet.getRange(r, 1).setFontColor(C.WHITE); sheet.getRange(r, 1).setFontSize(12); sheet.getRange(r, 1).setFontWeight('bold'); sheet.getRange(r, 1).setHorizontalAlignment('left');
//   sheet.setRowHeight(r, 38); r += 2;

//   // Team Health Score + Rate boxes
//   const ths = computeTeamHealthScore(teamKey, data);
//   // Row 1: labels
//   cell(sheet, r, 1,  'TEAM HEALTH',  '#EFF6FF', C.BLUE,     true, 9,  2);
//   cell(sheet, r, 3,  'LAST WEEK',    C.LIGHT_GRAY, C.MID_GRAY, true, 9, 2);
//   cell(sheet, r, 5,  'THIS WEEK',    C.LIGHT_GRAY, C.MID_GRAY, true, 9, 2);
//   cell(sheet, r, 7,  'WoW',          C.LIGHT_GRAY, C.MID_GRAY, true, 9, 2);
//   cell(sheet, r, 9,  '4-WEEK AVG',   C.LIGHT_GRAY, C.MID_GRAY, true, 9, 2);
//   cell(sheet, r, 11, '4-WK TREND',   C.LIGHT_GRAY, C.MID_GRAY, true, 9, 2);
//   sheet.setRowHeight(r, 20); r++;
//   // Row 2: values
//   safeRange(sheet, r, 1, 2).setValue(`${ths.grade}  ${ths.score}`).setBackground(ths.gradeColor).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(26).setHorizontalAlignment('center').setVerticalAlignment('middle');
//   safeRange(sheet, r, 3, 2).setValue(`${ckd.teamLwPct}%`).setBackground(complianceColor(ckd.teamLwPct)).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(24).setHorizontalAlignment('center').setVerticalAlignment('middle');
//   safeRange(sheet, r, 5, 2).setValue(`${ckd.teamTwPct}%`).setBackground(complianceColor(ckd.teamTwPct)).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(24).setHorizontalAlignment('center').setVerticalAlignment('middle');
//   const diff = ckd.teamTwPct - ckd.teamLwPct;
//   safeRange(sheet, r, 7, 2).setValue(`${ckd.teamTrend} ${diff > 0 ? '+' : ''}${diff !== 0 ? diff + 'pp' : ''}`).setBackground(C.LIGHT_GRAY).setFontColor(diff > 0 ? C.GREEN_SOLID : diff < 0 ? C.RED_SOLID : C.MID_GRAY).setFontWeight('bold').setFontSize(18).setHorizontalAlignment('center').setVerticalAlignment('middle');
//   safeRange(sheet, r, 9, 2).setValue(`${ckd.team4wAvg}%`).setBackground(complianceColor(ckd.team4wAvg)).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(24).setHorizontalAlignment('center').setVerticalAlignment('middle');
//   // 4-week sparkline text W4→W1
//   const sparkPcts = [ckd.w4, ckd.w3, ckd.w2, ckd.w1].map((w, i) => {
//     const weekPcts = Object.values(ckd.bks).map(b => [b.w4Pct, b.w3Pct, b.w2Pct, b.w1Pct][i]);
//     const valid = weekPcts.filter(p => p !== null);
//     return valid.length > 0 ? Math.round(valid.reduce((a,b) => a+b, 0) / valid.length) : null;
//   });
//   const sparkText = sparkPcts.map(p => p !== null ? p + '%' : '—').join('  →  ');
//   safeRange(sheet, r, 11, 4).setValue(sparkText).setBackground(C.LIGHT_GRAY).setFontColor(C.DARK_GRAY).setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle');
//   sheet.setRowHeight(r, 42); r++;
//   // Row 3: sub-labels
//   cell(sheet, r, 1, ths.gradeLabel, '#EFF6FF', ths.gradeColor, true, 8, 2);
//   cell(sheet, r, 3, `LW compliance`, C.LIGHT_GRAY, C.MID_GRAY, false, 8, 2);
//   cell(sheet, r, 5, `TW compliance`, C.LIGHT_GRAY, C.MID_GRAY, false, 8, 2);
//   cell(sheet, r, 7, `vs last week`, C.LIGHT_GRAY, C.MID_GRAY, false, 8, 2);
//   cell(sheet, r, 9, `rolling 4-week`, C.LIGHT_GRAY, C.MID_GRAY, false, 8, 2);
//   cell(sheet, r, 11, `W4 → W3 → W2 → W1 (LW)`, C.LIGHT_GRAY, C.MID_GRAY, false, 8, 4);
//   sheet.setRowHeight(r, 16); r++;
//   // Score breakdown row
//   const scoreBreakdown = 'Compliance 50%: ' + ths.compliancePct + '%' +
//     '  |  1:1s 35%: ' + ths.oneOnOnePct + '%' +
//     '  |  Flags 15%: ' + (ths.criticalCount === 0 ? 'None' : ths.criticalCount + ' critical') +
//     '  |  Verification: ' + ths.verifDetail;
//   safeRange(sheet, r, 1, 14).setValue(scoreBreakdown).setBackground('#F8FAFC').setFontColor(C.MID_GRAY).setFontSize(8).setFontStyle('italic').setVerticalAlignment('middle');
//   sheet.setRowHeight(r, 14); r++;

//   // TW warning — shown when TW drops 10pp+ below 4-week avg
//   // Score is historical (4-week) so this surfaces current-week dip without distorting the score
//   var twDrop = ckd.team4wAvg - ckd.teamTwPct;
//   if (twDrop >= 10) {
//     var twWarnMsg = '⚠️  TW TRENDING DOWN ' + twDrop + 'pp BELOW 4-WEEK AVG (' + ckd.teamTwPct + '% TW vs ' + ckd.team4wAvg + '% avg)'
//       + '  —  Score reflects 4-week history. Watch next week.';
//     safeRange(sheet, r, 1, 14).setValue(twWarnMsg)
//       .setBackground('#FEF3C7').setFontColor('#92400E').setFontSize(9).setFontWeight('bold')
//       .setVerticalAlignment('middle').setWrap(true);
//     sheet.setRowHeight(r, 18); r++;
//   }
//   r++;

//   // OOO summary line — shows who was out and how many days were excused this period
//   var teamOooData = getTeamOooSummary(teamKey, data);
//   if (teamOooData.totalDays > 0) {
//     var oooLine = 'OOO this period: ' + teamOooData.totalDays + ' day' + (teamOooData.totalDays > 1 ? 's' : '') +
//       ' excused across ' + teamOooData.peopleCount + ' team member' + (teamOooData.peopleCount > 1 ? 's' : '') +
//       '  —  ' + teamOooData.names.join(', ') +
//       '  —  Excluded from compliance denominator';
//     safeRange(sheet, r, 1, 14).setValue(oooLine)
//       .setBackground('#FFF7ED').setFontColor('#92400E').setFontSize(9).setFontStyle('italic')
//       .setVerticalAlignment('middle').setFontWeight('bold');
//     sheet.setRowHeight(r, 18); r++;
//   }

//   // Sr. BK note
//   if (team.srBk) {
//     safeRange(sheet, r, 1, 14).setValue('>>  Sr. BK excluded from checkdown counts: ' + team.srBk + ' — separate SRBK checkdown workflow.').setBackground('#FFF7ED').setFontColor('#92400E').setFontSize(9).setFontStyle('italic').setVerticalAlignment('middle');
//     r++;
//   }
//   r++;

//   // Checkdown grid — BATCHED for speed (one setValues + setBackgrounds call per grid)
//   sectionBar(sheet, r, 'DAILY CHECKDOWN COMPLIANCE', 14); r++;
//   const statsCol = 2 + twDays.length + lwDays.length;
//   const totalCols = statsCol + 3; // name + days + 4 stat cols

//   // Header row — batched
//   {
//     const hdrVals = [['Bookkeeper']];
//     const hdrBgs  = [[C.DARK_GRAY]];
//     const hdrFgs  = [[C.WHITE]];
//     twDays.forEach((d, i) => { hdrVals[0].push('TW ' + dayLabels[i] + '\n' + fmtDate(d)); hdrBgs[0].push(C.BLUE_DARK); hdrFgs[0].push(C.WHITE); });
//     lwDays.forEach((d, i) => { hdrVals[0].push('LW ' + dayLabels[i] + '\n' + fmtDate(d)); hdrBgs[0].push(C.MID_GRAY);  hdrFgs[0].push(C.WHITE); });
//     ['TW%','LW%','Comb%','Trend'].forEach(function(label, i) {
//       const bg = i < 1 ? C.BLUE_DARK : i < 2 ? C.MID_GRAY : C.DARK_GRAY;
//       hdrVals[0].push(label); hdrBgs[0].push(bg); hdrFgs[0].push(C.WHITE);
//     });
//     const hdrRange = sheet.getRange(r, 1, 1, hdrVals[0].length);
//     hdrRange.setValues(hdrVals).setBackgrounds(hdrBgs).setFontColors(hdrFgs)
//       .setFontWeights([hdrVals[0].map(function() { return 'bold'; })])
//       .setFontSizes([hdrVals[0].map(function() { return 10; })])
//       .setHorizontalAlignments([hdrVals[0].map(function() { return 'center'; })])
//       .setVerticalAlignments([hdrVals[0].map(function() { return 'middle'; })]);
//     sheet.setRowHeight(r, 36); r++;
//   }

//   // BK data rows — build full 2D arrays, write in 2 calls (values + backgrounds)
//   const bkCount = team.bks.length;
//   const numCols  = statsCol + 3; // 0-indexed width
//   const gridVals = [];
//   const gridBgs  = [];
//   const gridFgs  = [];
//   const gridWts  = [];

//   for (const bkName of team.bks) {
//     const b = ckd.bks[bkName];
//     const bkIdx = gridVals.length;
//     const rowBg = bkIdx % 2 === 0 ? C.WHITE : C.OFF_WHITE;
//     const rowVals = [bkName];
//     const rowBgs  = [rowBg];
//     const rowFgs  = [C.DARK_GRAY];
//     const rowWts  = ['bold'];

//     twDays.forEach(function(d) {
//       const hit = b.twGrid[dk(d)];
//       const isOoo = hit === null;
//       rowVals.push(isOoo ? 'OOO' : (hit ? '✓' : '—'));
//       rowBgs.push(isOoo ? '#FFF7ED' : (hit ? C.GREEN_BG : C.RED_BG));
//       rowFgs.push(isOoo ? '#92400E' : (hit ? C.GREEN_TEXT : C.RED_TEXT));
//       rowWts.push('bold');
//     });
//     lwDays.forEach(function(d) {
//       const hit = b.lwGrid[dk(d)];
//       const isOoo = hit === null;
//       rowVals.push(isOoo ? 'OOO' : (hit ? '✓' : '—'));
//       rowBgs.push(isOoo ? '#FFF7ED' : (hit ? '#E0F2F1' : '#FEE2E2'));
//       rowFgs.push(isOoo ? '#92400E' : (hit ? '#064E3B' : '#7F1D1D'));
//       rowWts.push('bold');
//     });
//     // % stat badges
//     [b.twPct, b.lwPct, b.combPct].forEach(function(pct) {
//       rowVals.push(pct + '%');
//       rowBgs.push(complianceColor(pct));
//       rowFgs.push(C.WHITE);
//       rowWts.push('bold');
//     });
//     // Trend
//     const trendFg = b.trend === '▲' ? C.GREEN_TEXT : b.trend === '▼' ? C.RED_TEXT : C.MID_GRAY;
//     rowVals.push(b.trend); rowBgs.push(rowBg); rowFgs.push(trendFg); rowWts.push('bold');

//     gridVals.push(rowVals);
//     gridBgs.push(rowBgs);
//     gridFgs.push(rowFgs);
//     gridWts.push(rowWts);
//   }

//   if (gridVals.length > 0) {
//     const gridRange = sheet.getRange(r, 1, gridVals.length, gridVals[0].length);
//     gridRange.setValues(gridVals).setBackgrounds(gridBgs).setFontColors(gridFgs).setFontWeights(gridWts)
//       .setFontSizes([gridVals.map(function() { return new Array(gridVals[0].length).fill(10); })[0]].concat(
//         gridVals.slice(1).map(function() { return new Array(gridVals[0].length).fill(10); })
//       ))
//       .setHorizontalAlignments(gridVals.map(function(row) { return row.map(function(_, i) { return i === 0 ? 'left' : 'center'; }); }))
//       .setVerticalAlignments(gridVals.map(function(row) { return row.map(function() { return 'middle'; }); }));
//     for (let i = 0; i < gridVals.length; i++) sheet.setRowHeight(r + i, 28);
//     r += gridVals.length;
//   }
//   r += 2;

//   // ── 4-WEEK BK COMPLIANCE TREND TABLE ──
//   sectionBar(sheet, r, '4-WEEK COMPLIANCE TREND  (W4 = oldest  →  W1 = last week)', 14); r++;
//   tableHeader(sheet, r, ['Team Member', `W4  ${fmtDate(ckd.w4.start)}`, `W3  ${fmtDate(ckd.w3.start)}`, `W2  ${fmtDate(ckd.w2.start)}`, `W1 / LW  ${fmtDate(ckd.w1.start)}`, 'TW (live)', '4-Wk Avg', '4-Wk Dir', 'Streak', '', '', '', '', ''], 1);
//   r++;
//   // 4-week trend — batched
//   {
//     const tVals = [], tBgs = [], tFgs = [], tWts = [];
//     team.bks.forEach(function(bkName, idx) {
//       const b = ckd.bks[bkName];
//       const rowBg = idx % 2 === 0 ? C.WHITE : C.OFF_WHITE;
//       const rv = [bkName], rb = [rowBg], rf = [C.DARK_GRAY], rw = ['bold'];
//       [b.w4Pct, b.w3Pct, b.w2Pct, b.w1Pct].forEach(function(pct) {
//         if (pct === null) { rv.push('—'); rb.push(rowBg); rf.push(C.MID_GRAY); rw.push('normal'); }
//         else { rv.push(pct + '%'); rb.push(complianceBg(pct)); rf.push(complianceTextColor(pct)); rw.push('bold'); }
//       });
//       // TW% already excludes OOO days from denominator — show clean percentage only
//       rv.push(b.twPct + '%'); rb.push(complianceBg(b.twPct)); rf.push(complianceTextColor(b.twPct)); rw.push('bold');
//       rv.push(b.fourWeekAvg + '%'); rb.push(complianceColor(b.fourWeekAvg)); rf.push(C.WHITE); rw.push('bold');
//       const dirFg = b.fourWeekTrend === '▲' ? C.GREEN_TEXT : b.fourWeekTrend === '▼' ? C.RED_TEXT : C.MID_GRAY;
//       rv.push(b.fourWeekTrend); rb.push(rowBg); rf.push(dirFg); rw.push('bold');
//       const streakBg = b.streak >= 3 ? C.GREEN_BG : b.streak >= 1 ? '#EFF6FF' : rowBg;
//       const streakFg = b.streak >= 3 ? C.GREEN_TEXT : b.streak >= 1 ? C.BLUE : C.MID_GRAY;
//       rv.push(b.streak === 0 ? '—' : b.streak + ' wks'); rb.push(streakBg); rf.push(streakFg); rw.push(b.streak > 0 ? 'bold' : 'normal');
//       tVals.push(rv); tBgs.push(rb); tFgs.push(rf); tWts.push(rw);
//     });
//     if (tVals.length > 0) {
//       const tr = sheet.getRange(r, 1, tVals.length, tVals[0].length);
//       tr.setValues(tVals).setBackgrounds(tBgs).setFontColors(tFgs).setFontWeights(tWts)
//         .setVerticalAlignments(tVals.map(function(row) { return row.map(function() { return 'middle'; }); }));
//       for (let i = 0; i < tVals.length; i++) sheet.setRowHeight(r + i, 24);
//       r += tVals.length;
//     }
//   }
//   r += 2;

//   // ── TL → BK 1:1 SUMMARIES ────────────────────────────────────
//   // NOTE: The separate TL consistency grid has been removed.
//   // The per-BK Coverage grid below is the single source of truth for 1:1 data.
//   // Score is derived from the coverage grid: weeks where any BK received a 1:1 = TL submitted that week.
//   sectionBar(sheet, r, 'TL → BK 1:1 SUMMARIES  (content from TL workflow submissions)', 14); r++;

//   // Use AND not OR — submitted by this TL AND contains one of their BKs
//   // Prevents cross-team contamination (e.g. 'mark' in 'jaymark' matching wrong team)
//   const tlSubmitAliasesDisp = team.tlSubmitAliases || [];
//   const byThisTlDisp = function(x) {
//     return nameMatch(x.submittedBy, team.tlName) ||
//       (team.baTlName && nameMatch(x.submittedBy, team.baTlName)) ||
//       tlSubmitAliasesDisp.some(function(a) { return norm(x.submittedBy).includes(norm(a)); });
//   };
//   const srBkAliasesAll = team.srBkAliases
//     ? Object.assign({}, team.bkAliases, team.srBkAliases) : team.bkAliases;
//   const hasThisTeamBkDisp = function(x) {
//     return team.bks.some(function(bk) { return bkInTitle(x.title, bk, team.bkAliases); }) ||
//       (team.srBk && bkInTitle(x.title, team.srBk, srBkAliasesAll));
//   };
//   const tlBk = data.oneOnOnes.tlRep1on1s.filter(function(x) {
//     return byThisTlDisp(x) && hasThisTeamBkDisp(x);
//   });

//   if (tlBk.length === 0) {
//     safeRange(sheet, r, 1, 14).setValue('No TL→BK 1:1 submissions found this period').setBackground(C.AMBER_BG).setFontColor(C.AMBER_TEXT).setFontSize(10).setVerticalAlignment('middle'); r++;
//   } else {
//     // Coverage summary row
//     // Include Sr. BK in coverage denominator — they're team members who receive 1:1s
//     const allTeamMembersForCov = team.srBk ? [...team.bks, team.srBk] : [...team.bks];
//     const getSrAliases = function(bk) { return bk === team.srBk && team.srBkAliases ? Object.assign({}, team.bkAliases, team.srBkAliases) : team.bkAliases; };
//     const without    = allTeamMembersForCov.filter(function(bk) { return !tlBk.some(function(x) { return bkInTitle(x.title, bk, getSrAliases(bk)); }) && !data.oneOnOnes.downline1on1s.some(function(x) { return bkInTitle(x.title, bk, getSrAliases(bk)); }); });
//     const coveredBks = allTeamMembersForCov.filter(function(bk) { return tlBk.some(function(x) { return bkInTitle(x.title, bk, getSrAliases(bk)); }) || data.oneOnOnes.downline1on1s.some(function(x) { return bkInTitle(x.title, bk, getSrAliases(bk)); }); });
//     const covPct = Math.round((coveredBks.length / allTeamMembersForCov.length) * 100);
//     const covBg = covPct === 100 ? C.GREEN_BG : covPct >= 60 ? C.AMBER_BG : C.RED_BG;
//     const covFg = covPct === 100 ? C.GREEN_TEXT : covPct >= 60 ? C.AMBER_TEXT : C.RED_TEXT;
//     sheet.getRange(r, 1)
//       .setValue(`Coverage: ${coveredBks.length}/${team.bks.length} BKs had 1:1s this period (${covPct}%)${without.length > 0 ? '  —  Missing: ' + without.join(', ') : ''}`)
//       .setBackground(covBg).setFontColor(covFg).setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
//     r++;
//     r++;

//     // Per-BK 1:1 content cards
//     for (const x of tlBk) {
//       const atRisk = norm(x.atRisk).startsWith('y');
//       const cardBg = atRisk ? C.AMBER_BG : C.OFF_WHITE;
//       const cardBorder = atRisk ? C.AMBER_TEXT : C.MID_GRAY;

//       // Card header row — BK name, date, at-risk badge
//       const headerBg = atRisk ? '#FEF3C7' : '#F1F5F9';
//       safeRange(sheet, r, 1, 14)
//         .setValue('1:1  ' + x.title + '  |  ' + fmtDate(x.meetingDate) + (atRisk ? '   ⚠ AT RISK' : ''))
//         .setBackground(headerBg)
//         .setFontColor(atRisk ? C.AMBER_TEXT : C.NAVY)
//         .setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
//       r++;

//       // Content rows — only show fields that have content
//       function contentRow(label, value) {
//         if (!value || value.trim().length < 2) return;
//         cell(sheet, r, 1, label, C.LIGHT_GRAY, C.MID_GRAY, true, 9, 3);
//         safeRange(sheet, r, 4, 11)
//           .setValue(value.trim())
//           .setBackground(C.WHITE).setFontColor(C.DARK_GRAY).setFontSize(9)
//           .setVerticalAlignment('top').setWrap(true);
//         // Dynamic height — no ceiling cap so full content is always visible
//         sheet.setRowHeight(r, Math.max(28, Math.ceil(value.trim().length / 65) * 16));
//         r++;
//       }

//       contentRow('What Went Well', x.wentWell);
//       contentRow('Assignments / Roadblocks', x.assignments);
//       contentRow('QA Feedback', x.qaFeedback);
//       contentRow('Past Due Items', x.pastDue);
//       contentRow('Help Needed', x.helpNeeded);
//       contentRow('General Notes', x.notes);
//       // At-risk detail
//       if (atRisk && x.atRisk.trim().length > 1) {
//         cell(sheet, r, 1, 'AT RISK — Detail', C.RED_BG, C.RED_TEXT, true, 9, 3);
//         safeRange(sheet, r, 4, 11)
//           .setValue(x.atRisk.trim().substring(0, 800))
//           .setBackground(C.RED_BG).setFontColor(C.RED_TEXT).setFontSize(9)
//           .setVerticalAlignment('top').setWrap(true);
//         sheet.setRowHeight(r, Math.min(200, Math.max(28, Math.ceil(x.atRisk.trim().length / 80) * 16)));
//         r++;
//       }
//       r++; // spacing between cards
//     }
//   }
//   r++;

//   // ── 4-WEEK 1:1 CONSISTENCY (TL) ──────────────────────────────
//   // ── PER-BK 1:1 COVERAGE GRID (4 weeks) ──────────────────────
//   sectionBar(sheet, r, '1:1 COVERAGE BY TEAM MEMBER — LAST 4 WEEKS  (TL → BK workflow)', 14); r++;

//   const bkCoverage = data.oneOnOnes.bk1on1Coverage && data.oneOnOnes.bk1on1Coverage[team.name];

//   if (!bkCoverage) {
//     safeRange(sheet, r, 1, 14).setValue('No 1:1 coverage data available').setBackground(C.LIGHT_GRAY).setFontColor(C.MID_GRAY).setFontSize(10).setVerticalAlignment('middle'); r++;
//   } else {
//     // Header row with week date ranges
//     const w4s = ckd.w4 ? fmtDate(ckd.w4.start) : 'W4';
//     const w3s = ckd.w3 ? fmtDate(ckd.w3.start) : 'W3';
//     const w2s = ckd.w2 ? fmtDate(ckd.w2.start) : 'W2';
//     const w1s = ckd.w1 ? fmtDate(ckd.w1.start) : 'W1';
//     tableHeader(sheet, r, ['Team Member', 'W4  ' + w4s, 'W3  ' + w3s, 'W2  ' + w2s, 'W1 / LW  ' + w1s, 'This Period', '4-Wk Coverage', 'Missed Weeks', '', '', '', '', '', ''], 1); r++;

//     // All team members including Sr. BK
//     const allMembers = team.srBk ? [...team.bks, team.srBk] : [...team.bks];
//     const totalMembers = allMembers.length;

//     // Coverage summary — count all members including Sr. BK
//     const coveredTw = allMembers.filter(bk => bkCoverage[bk] && bkCoverage[bk].receivedThisPeriod).length;
//     const covPct    = Math.round((coveredTw / totalMembers) * 100);
//     const covBg     = covPct === 100 ? C.GREEN_BG : covPct >= 60 ? C.AMBER_BG : C.RED_BG;
//     const covFg     = covPct === 100 ? C.GREEN_TEXT : covPct >= 60 ? C.AMBER_TEXT : C.RED_TEXT;
//     const notYet    = allMembers.filter(bk => !bkCoverage[bk] || !bkCoverage[bk].receivedThisPeriod);
//     sheet.getRange(r, 1)
//       .setValue('Current period coverage: ' + coveredTw + '/' + totalMembers + ' members (' + covPct + '%)'
//         + (notYet.length > 0 ? '  —  Not yet: ' + notYet.join(', ') : '  —  All members covered this period'))
//       .setBackground(covBg).setFontColor(covFg).setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
//     r++;

//     // Per-member rows — regular BKs first, then Sr. BK with a subtle distinction
//     let bkCovIdx = 0;
//     for (const bkName of allMembers) {
//       const cov    = bkCoverage[bkName];
//       const isSrBk = bkName === team.srBk;
//       // Sr. BK gets a slightly different row background to distinguish
//       const rowBg  = isSrBk ? '#F0F9FF' : (bkCovIdx % 2 === 0 ? C.WHITE : C.OFF_WHITE);
//       const nameLabel = isSrBk ? bkName + ' (Sr. BK)' : bkName;

//       if (!cov) {
//         cell(sheet, r, 1, nameLabel, rowBg, C.DARK_GRAY, true, 10);
//         sheet.getRange(r, 2).setValue('No data').setBackground(rowBg).setFontColor(C.MID_GRAY).setFontSize(9).setVerticalAlignment('middle');
//         r++; if (!isSrBk) bkCovIdx++; continue;
//       }

//       cell(sheet, r, 1, nameLabel, rowBg, isSrBk ? '#0369A1' : C.DARK_GRAY, true, 10);

//       // W4/W3/W2/W1 — batched
//       { const _v=[cov.weeks.map(w=>w.received?'✓':'—')];
//         const _b=[cov.weeks.map(w=>w.received?C.GREEN_BG:C.RED_BG)];
//         const _f=[cov.weeks.map(w=>w.received?C.GREEN_TEXT:C.RED_TEXT)];
//         sheet.getRange(r,2,1,cov.weeks.length).setValues(_v).setBackgrounds(_b).setFontColors(_f)
//              .setFontWeight('bold').setFontSize(12).setHorizontalAlignment('center').setVerticalAlignment('middle'); }

//       // This period badge — show session count if >1 (additional sessions are valid)
//       const tpBg = cov.receivedThisPeriod ? C.GREEN_BG : C.RED_BG;
//       const tpFg = cov.receivedThisPeriod ? C.GREEN_TEXT : C.RED_TEXT;
//       const sessionLabel = cov.receivedThisPeriod
//         ? (cov.sessionCount > 1 ? '✓ ' + cov.sessionCount + ' sessions' : '✓ Done')
//         : '— None';
//       sheet.getRange(r, 6)
//         .setValue(sessionLabel)
//         .setBackground(tpBg).setFontColor(tpFg).setFontWeight('bold').setFontSize(10)
//         .setHorizontalAlignment('center').setVerticalAlignment('middle');

//       // 4-week coverage % badge
//       cell(sheet, r, 7, cov.weeksReceived + '/4 (' + cov.pct + '%)', complianceColor(cov.pct), C.WHITE, true, 10);

//       // Missed weeks note
//       const missedWeekNums = cov.weeks.map((w, i) => !w.received ? 'W' + (i + 1) : null).filter(Boolean);
//       const missedLabel = missedWeekNums.length === 0 ? 'None' : missedWeekNums.join(', ');
//       const missedBg    = missedWeekNums.length === 0 ? C.GREEN_BG : missedWeekNums.length >= 3 ? C.RED_BG : C.AMBER_BG;
//       const missedFg    = missedWeekNums.length === 0 ? C.GREEN_TEXT : missedWeekNums.length >= 3 ? C.RED_TEXT : C.AMBER_TEXT;
//       safeRange(sheet, r, 8, 7)
//         .setValue(missedLabel)
//         .setBackground(missedBg).setFontColor(missedFg).setFontSize(10)
//         .setHorizontalAlignment('center').setVerticalAlignment('middle');

//       sheet.setRowHeight(r, 26);
//       if (!isSrBk) bkCovIdx++;
//       r++;
//     }
//   }
//   r++;

//   // ── MANAGER ↔ TL 1:1 INSIGHTS ──────────────────────────────
//   // Current period only (LW+TW) — same window as checkdowns and TL→BK 1:1s
//   // Shows separate cards for PM TL and BA TL if both met this period
//   sectionBar(sheet, r, 'MANAGER ↔ TL 1:1 INSIGHTS  (Judy ↔ ' + team.tlName + (team.baTlName ? ' / ' + team.baTlName : '') + ')', 14, C.BLUE_DARK); r++;
//   // PM TL meetings — current period only
//   const mgrTlPm = data.oneOnOnes.mgrTl1on1s.filter(function(x) {
//     const dt = x.meetingDate instanceof Date && !isNaN(x.meetingDate) ? x.meetingDate : x.timestamp;
//     if (!inRange(dt, lwStart, twEnd)) return false;
//     return nameMatch(x.title, team.tlName) || nameMatch(x.submittedBy, team.tlName);
//   });

//   // BA TL meetings — current period only (check mgrTl1on1s first, then downline1on1s)
//   const mgrTlBa = team.baTlName ? data.oneOnOnes.mgrTl1on1s.filter(function(x) {
//     const dt = x.meetingDate instanceof Date && !isNaN(x.meetingDate) ? x.meetingDate : x.timestamp;
//     if (!inRange(dt, lwStart, twEnd)) return false;
//     return nameMatch(x.title, team.baTlName) || nameMatch(x.submittedBy, team.baTlName);
//   }) : [];

//   // Fallback: check downline1on1s for BA TL if nothing found in mgrTl1on1s
//   const mgrTlBaFallback = (team.baTlName && mgrTlBa.length === 0)
//     ? data.oneOnOnes.downline1on1s.filter(function(x) {
//         const dt = x.meetingDate instanceof Date && !isNaN(x.meetingDate) ? x.meetingDate : x.timestamp;
//         if (!inRange(dt, lwStart, twEnd)) return false;
//         return nameMatch(x.title, team.baTlName);
//       })
//     : [];

//   const mgrTlBaAll = mgrTlBa.concat(mgrTlBaFallback);
//   const mgrTlAll = mgrTlPm.concat(mgrTlBaAll);

//   // Check if any meetings exist specifically in TW (this week)
//   var mgrTlTwOnly = mgrTlAll.filter(function(x) {
//     var dt = x.meetingDate instanceof Date && !isNaN(x.meetingDate) ? x.meetingDate : x.timestamp;
//     return inRange(dt, twStart, twEnd);
//   });
//   var mgrTlLwOnly = mgrTlAll.filter(function(x) {
//     var dt = x.meetingDate instanceof Date && !isNaN(x.meetingDate) ? x.meetingDate : x.timestamp;
//     return inRange(dt, lwStart, new Date(twStart.getTime() - 1));
//   });

//   if (mgrTlAll.length === 0) {
//     safeRange(sheet, r, 1, 14).setValue('⚠️  No Manager↔TL 1:1 workflow submitted this period (LW + TW) — Submit the INHA Manager and TL 1-1 Report in #pod-partners').setBackground(C.AMBER_BG).setFontColor(C.AMBER_TEXT).setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle').setWrap(true);
//     sheet.setRowHeight(r, 22); r++;
//   } else {
//     // Warn if meetings exist from LW but nothing submitted for TW yet
//     if (mgrTlTwOnly.length === 0 && mgrTlLwOnly.length > 0) {
//       safeRange(sheet, r, 1, 14).setValue('⚠️  No TW 1:1 workflow yet — showing LW meeting below. Submit this week’s INHA Manager and TL 1-1 Report in #pod-partners when ready.').setBackground('#FEF3C7').setFontColor('#92400E').setFontWeight('bold').setFontSize(9).setVerticalAlignment('middle').setWrap(true);
//       sheet.setRowHeight(r, 18); r++;
//     }
//     for (const x of mgrTlAll) {
//       // Determine which TL this meeting is for (for card header label)
//       const thisTlName = (team.baTlName && (nameMatch(x.title, team.baTlName) || nameMatch(x.submittedBy || '', team.baTlName)))
//         ? team.baTlName : team.tlName;
//       const atRisk = x.atRisk && norm(x.atRisk) !== 'no' && x.atRisk.trim().length > 2;
//       // Header
//       const mgrCardBg = atRisk ? '#FEF3C7' : '#F1F5F9';
//       safeRange(sheet, r, 1, 14)
//         .setValue('Meeting: ' + fmtDate(x.meetingDate) + '  |  ' + (typeof thisTlName !== 'undefined' ? thisTlName : team.tlName) + (atRisk ? '   ⚠ AT-RISK REPS FLAGGED' : ''))
//         .setBackground(mgrCardBg).setFontColor(atRisk ? C.AMBER_TEXT : C.NAVY).setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle'); r++;

//       function mgrRow(label, value) {
//         if (!value || value.trim().length < 2) return;
//         cell(sheet, r, 1, label, C.LIGHT_GRAY, C.MID_GRAY, true, 9, 3);
//         safeRange(sheet, r, 4, 11)
//           .setValue(value.trim().substring(0, 500))
//           .setBackground(C.WHITE).setFontColor(C.DARK_GRAY).setFontSize(9)
//           .setVerticalAlignment('top').setWrap(true);
//         sheet.setRowHeight(r, Math.min(320, Math.max(28, Math.ceil(value.trim().length / 70) * 16)));
//         r++;
//       }
//       mgrRow('Team Performance', x.teamHealth);
//       mgrRow('Workload / Pressure Points', x.workload);
//       mgrRow('Help / Resources Needed', x.helpNeeded);
//       mgrRow('General Notes', x.notes);
//       if (atRisk && x.atRisk.trim().length > 1) {
//         cell(sheet, r, 1, 'AT RISK — Reps', C.AMBER_BG, C.AMBER_TEXT, true, 9, 3);
//         safeRange(sheet, r, 4, 11)
//           .setValue(x.atRisk.trim().substring(0, 500))
//           .setBackground(C.AMBER_BG).setFontColor(C.AMBER_TEXT).setFontSize(9)
//           .setVerticalAlignment('top').setWrap(true);
//         r++;
//       }
//       r++;
//     }
//   }
//   r++;

//   // TL Verification
//   const verifTitle = team.baTlName
//     ? `TL VERIFICATION — ${team.tlName.toUpperCase()} (PM)  +  ${team.baTlName.toUpperCase()} (BA)`
//     : `TL VERIFICATION — ${team.tlName.toUpperCase()}`;
//   sectionBar(sheet, r, verifTitle, 14, C.DARK_GRAY); r++;

//   // BizSolDetach
//   // For co-TL teams, check BOTH TLs — BizSolDetach can be tagged to either
//   const tlsToCheck = [team.tlName, team.baTlName].filter(Boolean);
//   const tlBizsol = data.tlVerification.bizsolItems.filter(x =>
//     tlsToCheck.some(tl => norm(x.tl).includes(norm(tl)))
//   );
//   safeRange(sheet, r, 1, 14).setValue('BizSolDetach:').setFontWeight('bold').setFontSize(10).setFontColor(C.DARK_GRAY).setVerticalAlignment('middle'); r++;
//   if (tlBizsol.length === 0) {
//     safeRange(sheet, r, 1, 14).setValue('No items tagged to this TL.').setBackground(C.LIGHT_GRAY).setFontColor(C.MID_GRAY).setFontSize(10).setVerticalAlignment('middle'); r++;
//   } else {
//     let bIdx = 0;
//     for (const item of tlBizsol) {
//       const statusBg = item.statusColor || responseTimeColor(item.responseHrs);
//       const rowBg    = bIdx % 2 === 0 ? C.WHITE : C.OFF_WHITE;
//       const rt       = item.responseHrs !== null ? ` (${Math.round(item.responseHrs)} biz hrs)` : '';
//       const statusLabel = item.responded ? '✓ Responded' + rt : '✗ No Response — FLAG';
//       cell(sheet, r, 1, `Org ${item.orgId}`, rowBg, C.DARK_GRAY, false, 10, 2);
//       cell(sheet, r, 3, item.tl || '', rowBg, C.MID_GRAY, false, 9, 2);
//       cell(sheet, r, 5, fmtDate(item.submittedTs), rowBg, C.MID_GRAY, false, 10, 1);
//       cell(sheet, r, 6, statusLabel, statusBg, C.WHITE, true, 10, 9);
//       r++; bIdx++;
//     }
//   }

//   // Maintenance Launch
//   const tlLaunch = [
//     ...data.tlVerification.historicalItems.filter(x => x.team === team.name),
//     ...data.tlVerification.reassignItems.filter(x => x.team === team.name),
//   ];
//   safeRange(sheet, r, 1, 14).setValue('Maintenance Launch Acknowledgments:').setFontWeight('bold').setFontSize(10).setFontColor(C.DARK_GRAY).setVerticalAlignment('middle'); r++;
//   if (tlLaunch.length === 0) {
//     safeRange(sheet, r, 1, 14).setValue('No maintenance launch items routed to this team.').setBackground(C.LIGHT_GRAY).setFontColor(C.MID_GRAY).setFontSize(10).setVerticalAlignment('middle'); r++;
//   } else {
//     let lIdx = 0;
//     for (const item of tlLaunch) {
//       const statusBg   = item.statusColor || responseTimeColor(item.hrs);
//       const rowBg      = lIdx % 2 === 0 ? C.WHITE : C.OFF_WHITE;
//       const rt         = item.hrs !== null ? ` (${Math.round(item.hrs)}h)` : '';
//       const actionWord = item.type === 'reassign' ? 'Claimed' : 'Acknowledged';
//       const statusLabel = item.acked ? `✓ ${actionWord}` + rt : `✗ Not ${actionWord} — FLAG`;
//       cell(sheet, r, 1, `Org ${item.orgId}`, rowBg, C.DARK_GRAY, false, 10, 2);
//       cell(sheet, r, 3, item.type || 'Launch', rowBg, C.MID_GRAY, false, 10, 2);
//       cell(sheet, r, 5, fmtDate(item.subTs), rowBg, C.MID_GRAY, false, 10, 2);
//       cell(sheet, r, 7, statusLabel, statusBg, C.WHITE, true, 10, 8);
//       r++; lIdx++;
//     }
//   }
//   r++;

//   // ── SR. BK DAILY CHECKDOWN ─────────────────────────────────
//   const srBkData = data.srBkCheckdowns && data.srBkCheckdowns[teamKey];
//   if (srBkData) {
//     sectionBar(sheet, r, `SR. BOOKKEEPER DAILY CHECKDOWN — ${srBkData.name.toUpperCase()}`, 14, '#1E3A5F'); r++;

//     // Header row (same structure as BK grid)
//     const srBkBg = '#F0F9FF'; // light blue tint to distinguish from BK rows
//     sheet.getRange(r, 1).setValue('Sr. Bookkeeper').setBackground('#1E3A5F').setFontColor(C.WHITE).setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
//     { const _sv=[srBkData.twDays.map((d,i)=>'TW '+dayLabels[i]+'\n'+fmtDate(d)).concat(srBkData.lwDays.map((d,i)=>'LW '+dayLabels[i]+'\n'+fmtDate(d)))];
//       const _sb=[srBkData.twDays.map(()=>C.BLUE_DARK).concat(srBkData.lwDays.map(()=>C.MID_GRAY))];
//       sheet.getRange(r,2,1,_sv[0].length).setValues(_sv).setBackgrounds(_sb)
//            .setFontColor(C.WHITE).setFontWeight('bold').setFontSize(9).setWrap(true).setHorizontalAlignment('center'); }
//     const srStatsCol = 2 + srBkData.twDays.length + srBkData.lwDays.length;
//     [['TW%', C.BLUE_DARK], ['LW%', C.MID_GRAY], ['4-Wk', C.DARK_GRAY], ['Trend', C.DARK_GRAY]].forEach(([label, bg], i) => {
//       sheet.getRange(r, srStatsCol + i).setValue(label).setBackground(bg).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle');
//     });
//     sheet.setRowHeight(r, 36); r++;

//     // Sr. BK data row
//     sheet.getRange(r, 1).setValue(srBkData.name).setBackground(srBkBg).setFontColor(C.DARK_GRAY).setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
//     { const _tw=srBkData.twDays.map(function(d){return srBkData.twGrid[dk(d)];});
//       const _lw=srBkData.lwDays.map(function(d){return srBkData.lwGrid[dk(d)];});
//       const _dv=[_tw.map(function(h){return h===null?'OOO':h?'✓':'—';}).concat(_lw.map(function(h){return h===null?'OOO':h?'✓':'—';}))];
//       const _db=[_tw.map(function(h){return h===null?'#FFF7ED':h?C.GREEN_BG:C.RED_BG;}).concat(_lw.map(function(h){return h===null?'#FFF7ED':h?'#E0F2F1':'#FEE2E2';}))];
//       const _df=[_tw.map(function(h){return h===null?'#92400E':h?C.GREEN_TEXT:C.RED_TEXT;}).concat(_lw.map(function(h){return h===null?'#92400E':h?'#064E3B':'#7F1D1D';}))];
//       sheet.getRange(r,2,1,_dv[0].length).setValues(_dv).setBackgrounds(_db).setFontColors(_df)
//            .setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center').setVerticalAlignment('middle'); }
//     cell(sheet, r, srStatsCol,   `${srBkData.twPct}%`,      complianceColor(srBkData.twPct),      C.WHITE, true, 10);
//     cell(sheet, r, srStatsCol+1, `${srBkData.lwPct}%`,      complianceColor(srBkData.lwPct),      C.WHITE, true, 10);
//     cell(sheet, r, srStatsCol+2, `${srBkData.fourWeekAvg}%`,complianceColor(srBkData.fourWeekAvg),C.WHITE, true, 10);
//     const srTrendFg = srBkData.trend === '▲' ? C.GREEN_TEXT : srBkData.trend === '▼' ? C.RED_TEXT : C.MID_GRAY;
//     cell(sheet, r, srStatsCol+3, srBkData.trend, srBkBg, srTrendFg, true, 13);
//     sheet.setRowHeight(r, 28); r++;

//     // Streak note if applicable
//     if (srBkData.streak >= 2) {
//       sheet.getRange(r, 1).setValue(`${srBkData.name} — ${srBkData.streak}-week 100% streak`).setBackground(C.GREEN_BG).setFontColor(C.GREEN_TEXT).setFontSize(9).setFontStyle('italic').setVerticalAlignment('middle'); r++;
//     }
//     r += 2;
//   }

//   // ── DOWNLINE 1:1s (Judy → TLs, not mandatory but tracked) ──
//   const downlines = data.oneOnOnes.downline1on1s.filter(x =>
//     team.bks.some(bk => bkInTitle(x.title, bk, team.bkAliases)) ||
//     nameMatch(x.title, team.tlName) ||
//     nameMatch(x.submittedBy, team.tlName)
//   );
//   sectionBar(sheet, r, 'DOWNLINE 1:1s — JUDY ↔ BK  (encouraged, not mandatory)', 14, '#334155'); r++;
//   if (downlines.length === 0) {
//     safeRange(sheet, r, 1, 14).setValue('No downline 1:1s recorded for this team this period — encouraged when time allows').setBackground(C.AMBER_BG).setFontColor(C.AMBER_TEXT).setFontSize(10).setFontStyle('italic').setVerticalAlignment('middle'); r++;
//   } else {
//     tableHeader(sheet, r, ['1:1 Title', 'Meeting Date', 'Submitted By', '', '', '', '', '', '', '', '', '', '', '']); r++;
//     for (const x of downlines) {
//       const rowBg = C.OFF_WHITE;
//       cell(sheet, r, 1, x.title, rowBg, C.DARK_GRAY, false, 10, 2);
//       cell(sheet, r, 3, fmtDate(x.meetingDate), rowBg, C.DARK_GRAY, false, 10);
//       cell(sheet, r, 4, x.submittedBy, rowBg, C.MID_GRAY, false, 9, 11);
//       r++;
//     }
//     // Amber note — not a red flag, just visibility
//     sheet.getRange(r, 1).setValue(`${downlines.length} downline 1:1(s) completed this period`).setBackground('#FEF3C7').setFontColor('#92400E').setFontSize(9).setFontStyle('italic').setVerticalAlignment('middle'); r++;
//   }
//   r += 2;

//   // Notes section
//   sheet.getRange(r, 1).setValue('NOTES / CONTEXT (add manually after scan):').setBackground(C.LIGHT_GRAY).setFontColor(C.DARK_GRAY).setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle'); r++;
//   for (let i = 0; i < 4; i++) { sheet.getRange(r, 1).setBackground('#FAFAFA'); sheet.setRowHeight(r, 24); r++; }



//   // Column widths
//   sheet.setColumnWidth(1, 170);
//   for (let i = 2; i <= 11; i++) sheet.setColumnWidth(i, 68);
//   for (let i = 12; i <= 14; i++) sheet.setColumnWidth(i, 75);
// }


// // ── TAB 6: 1:1 EXECUTIVE VIEW ─────────────────────────────────

// function write1on1Executive(wb, data, ranges, idx) {
//   const sheet = getOrCreateTab(wb, '1-1 Executive View', idx);
//   const C = CONFIG.C;
//   const TEAMS = CONFIG.TEAMS;
//   const teamKeys = ['BUDGET_BEAVERS', 'SCARLET_LEDGERS', 'RED_DEBT', 'VARIANCE_VIGILANTES'];
//   const { lwStart, lwEnd, twStart, twEnd } = ranges;
//   let r = 1;


//   safeRange(sheet, r, 1, 10).setValue('1-1 EXECUTIVE VIEW   ·   LW: ' + fmtDate(lwStart) + '-' + fmtDate(lwEnd) + '   ·   TW: ' + fmtDate(twStart) + '-' + fmtDate(twEnd));
//   sheet.getRange(r, 1).setBackground(C.NAVY); sheet.getRange(r, 1).setFontColor(C.WHITE); sheet.getRange(r, 1).setFontSize(13); sheet.getRange(r, 1).setFontWeight('bold'); sheet.getRange(r, 1).setHorizontalAlignment('center');
//   sheet.setRowHeight(r, 38); r += 2;

//   // ── MANAGER SCORE (top of executive view) ──
//   const ms = data.managerScore;
//   if (ms) {
//     sectionBar(sheet, r, 'MANAGER SCORE — JUDY GINGERICH', 10, '#1E3A5F'); r++;
//     tableHeader(sheet, r, ['Manager Score', 'Grade', 'Team Compliance', 'TL 1:1s', 'Tech Tickets', '', '', '', '', '']); r++;
//     sheet.getRange(r, 1).setValue(ms.score).setBackground(ms.gradeColor).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(16).setHorizontalAlignment('center').setVerticalAlignment('middle');
//     sheet.getRange(r, 2).setValue(`${ms.grade} — ${ms.gradeLabel}`).setBackground(ms.gradeColor).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(11).setHorizontalAlignment('center').setVerticalAlignment('middle');
//     cell(sheet, r, 3, `${ms.overallCompliance}%  avg all teams`, complianceBg(ms.overallCompliance), complianceTextColor(ms.overallCompliance), true, 10);
//     cell(sheet, r, 4, `${ms.tlsMet}/4 TLs met (${ms.judyOneOnOnePct}%)`, complianceBg(ms.judyOneOnOnePct), complianceTextColor(ms.judyOneOnOnePct), true, 10);
//     cell(sheet, r, 5, `${ms.handledCount}/${ms.ticketCount} handled (${ms.handledPct}%)`, complianceBg(ms.handledPct), complianceTextColor(ms.handledPct), true, 10);
//     sheet.getRange(r, 6).setBackground(C.LIGHT_GRAY);
//     sheet.setRowHeight(r, 32); r += 2;
//   }

//   // ── TEAM HEALTH SCORECARD (top of executive view) ──
//   sectionBar(sheet, r, 'TEAM HEALTH SCORECARD  —  4-WEEK ROLLING VIEW', 10); r++;
//   tableHeader(sheet, r, ['Team', 'TL', 'Health Score', 'Grade', '4-Wk Avg', 'LW %', 'TW %', '1:1 Consistency', 'Critical Flags', 'Direction']); r++;

//   for (const key of teamKeys) {
//     const team = TEAMS[key];
//     const ckd  = data.checkdowns[key];
//     const ths  = computeTeamHealthScore(key, data);
//     const rowBg = C.WHITE;

//     cell(sheet, r, 1, team.name,    rowBg, C.DARK_GRAY, true,  10);
//     cell(sheet, r, 2, team.tlName,  rowBg, C.MID_GRAY,  false, 9);
//     // Score badge
//     sheet.getRange(r, 3).setValue(ths.score).setBackground(ths.gradeColor).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(13).setHorizontalAlignment('center').setVerticalAlignment('middle');
//     // Grade
//     sheet.getRange(r, 4).setValue(ths.grade + ' — ' + ths.gradeLabel).setBackground(ths.gradeColor).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center').setVerticalAlignment('middle');
//     // 4-week avg
//     cell(sheet, r, 5, ckd.team4wAvg + '%', complianceBg(ckd.team4wAvg), complianceTextColor(ckd.team4wAvg), true, 11);
//     cell(sheet, r, 6, ckd.teamLwPct + '%', complianceBg(ckd.teamLwPct), complianceTextColor(ckd.teamLwPct), true, 11);
//     cell(sheet, r, 7, ckd.teamTwPct + '%', complianceBg(ckd.teamTwPct), complianceTextColor(ckd.teamTwPct), true, 11);
//     // 1:1 consistency — derived from coverage grid (same data as team tab display)
//     const consPct = ths.oneOnOnePct;
//     const consBg  = consPct === 100 ? C.GREEN_BG : consPct >= 75 ? '#EFF6FF' : C.AMBER_BG;
//     const consFg  = consPct === 100 ? C.GREEN_TEXT : consPct >= 75 ? C.BLUE : C.AMBER_TEXT;
//     // Count weeks where any BK received a 1:1
//     const teamCov = data.oneOnOnes.bk1on1Coverage && data.oneOnOnes.bk1on1Coverage[team.name];
//     const allMems = team.srBk ? team.bks.concat([team.srBk]) : team.bks;
//     const weeksCov = [0,1,2,3].filter(function(wi) {
//       return teamCov && allMems.some(function(bk) { return teamCov[bk] && teamCov[bk].weeks[wi] && teamCov[bk].weeks[wi].received; });
//     });
//     const consDisplay = weeksCov.length + '/4 weeks (' + consPct + '%)';
//     cell(sheet, r, 8, consDisplay, consBg, consFg, true, 10);
//     // Critical flags
//     const critBg = ths.criticalCount === 0 ? C.GREEN_BG : C.RED_BG;
//     const critFg = ths.criticalCount === 0 ? C.GREEN_TEXT : C.RED_TEXT;
//     cell(sheet, r, 9, ths.criticalCount === 0 ? 'None' : `${ths.criticalCount} BK(s)`, critBg, critFg, true, 10);
//     // 4-week direction
//     const sparkPcts2 = [ckd.w4, ckd.w3, ckd.w2, ckd.w1].map((w, i) => {
//       const vals = Object.values(ckd.bks).map(b => [b.w4Pct, b.w3Pct, b.w2Pct, b.w1Pct][i]).filter(p => p !== null);
//       return vals.length > 0 ? Math.round(vals.reduce((a,b) => a+b,0)/vals.length) : null;
//     });
//     const spark = sparkPcts2.map(p => p !== null ? p+'%' : '—').join(' → ');
//     cell(sheet, r, 10, spark, C.LIGHT_GRAY, C.DARK_GRAY, false, 9);
//     sheet.setRowHeight(r, 28);
//     r++;
//   }
//   r += 2;

//   // Judy ↔ TL table
//   sectionBar(sheet, r, 'JUDY ↔ TL 1:1 SUMMARY', 10); r++;
//   tableHeader(sheet, r, ['TL', 'Team', 'Meeting Date', 'Team Health', 'At-Risk Reps?', 'Notes', '', '', '', '']); r++;

//   for (const key of teamKeys) {
//     const team = TEAMS[key];
//     // Sort newest first so .find() returns the MOST RECENT meeting, not the earliest
//     // Also match baTlName — Judy meets with BA TLs (Caleb/Caitlin) every week too
//     const mgrTlSorted = data.oneOnOnes.mgrTl1on1s.slice().sort(function(a, b) {
//       const da = a.meetingDate instanceof Date && !isNaN(a.meetingDate) ? a.meetingDate : new Date(a.timestamp || 0);
//       const db = b.meetingDate instanceof Date && !isNaN(b.meetingDate) ? b.meetingDate : new Date(b.timestamp || 0);
//       return db - da;
//     });
//     const m = mgrTlSorted.find(function(x) {
//       return nameMatch(x.title, team.tlName) || nameMatch(x.submittedBy, team.tlName) ||
//         (team.baTlName && (nameMatch(x.title, team.baTlName) || nameMatch(x.submittedBy, team.baTlName)));
//     });
//     if (m) {
//       const atRisk = m.atRisk && norm(m.atRisk) !== 'no' && m.atRisk.trim().length > 2;
//       const bg = atRisk ? '#FEF3C7' : C.LIGHT_GRAY;
//       cell(sheet, r, 1, team.tlName, bg, C.DARK_GRAY, false, 10);
//       cell(sheet, r, 2, team.name, bg, C.DARK_GRAY, false, 10);
//       cell(sheet, r, 3, fmtDate(m.meetingDate), bg, C.DARK_GRAY, false, 10);
//       sheet.getRange(r, 4)
//         .setValue((m.teamHealth || '').trim())
//         .setBackground(bg).setFontColor(C.DARK_GRAY).setFontSize(9)
//         .setWrap(true).setVerticalAlignment('top');
//       sheet.getRange(r, 5)
//         .setValue(atRisk ? (m.atRisk || '').trim() : '✓ None')
//         .setBackground(atRisk ? C.AMBER_BG : C.GREEN_BG)
//         .setFontColor(atRisk ? C.AMBER_TEXT : C.GREEN_TEXT)
//         .setFontWeight('bold').setFontSize(9)
//         .setWrap(true).setVerticalAlignment('top');
//       sheet.getRange(r, 6).setBackground(bg);
//       var execRowLen = Math.max((m.teamHealth || '').length, (m.atRisk || '').length);
//       sheet.setRowHeight(r, Math.min(400, Math.max(40, Math.ceil(execRowLen / 80) * 16)));
//     } else {
//       // Fallback: check downline1on1s for BA TL meetings (submitted via downline form)
//       const downlineFallback = team.baTlName
//         ? data.oneOnOnes.downline1on1s.slice().sort(function(a, b) {
//             const da = a.meetingDate instanceof Date ? a.meetingDate : new Date(a.timestamp || 0);
//             const db = b.meetingDate instanceof Date ? b.meetingDate : new Date(b.timestamp || 0);
//             return db - da;
//           }).find(function(x) {
//             return nameMatch(x.title, team.baTlName) || nameMatch(x.title, team.tlName);
//           })
//         : null;
//       if (downlineFallback) {
//         cell(sheet, r, 1, team.baTlName || team.tlName, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
//         cell(sheet, r, 2, team.name, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
//         cell(sheet, r, 3, fmtDate(downlineFallback.meetingDate), C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
//         cell(sheet, r, 4, '(via downline form)', C.LIGHT_GRAY, C.MID_GRAY, false, 9);
//         cell(sheet, r, 5, '✓ None noted', C.GREEN_BG, C.GREEN_TEXT, true, 10);
//         sheet.getRange(r, 6).setBackground(C.LIGHT_GRAY);
//       } else {
//         cell(sheet, r, 1, team.tlName, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
//         cell(sheet, r, 2, team.name, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
//         cell(sheet, r, 3, 'No 1:1 found', C.AMBER_SOLID, C.WHITE, true, 10);
//         sheet.getRange(r, 4).setBackground(C.LIGHT_GRAY);
//       }
//     }
//     r++;
//   }
//   r += 2;

//   // Risk signals
//   sectionBar(sheet, r, '🚨 RISK SIGNALS', 10, C.RED_SOLID); r++;
//   tableHeader(sheet, r, ['Severity', 'Team', 'BK / Item', 'Signal', '', '', '', '', '', '']); r++;

//   let riskFound = false;
//   for (const key of teamKeys) {
//     const ckd = data.checkdowns[key];
//     const team = TEAMS[key];
//     for (const [bkName, b] of Object.entries(ckd.bks)) {
//       if (b.twPct === 0 && b.lwPct === 0) {
//         riskFound = true;
//         cell(sheet, r, 1, 'CRITICAL', C.RED_BG, C.RED_TEXT, true, 10);
//         cell(sheet, r, 2, team.name, C.RED_BG, C.RED_TEXT, false, 10);
//         cell(sheet, r, 3, bkName, C.RED_BG, C.RED_TEXT, false, 10);
//         safeRange(sheet, r, 4, 7).setValue('0% compliance both weeks — escalation required').setBackground(C.RED_BG).setFontColor(C.RED_TEXT).setFontSize(10).setVerticalAlignment('middle'); r++;
//       } else if (b.twPct < 60 || b.lwPct < 60) {
//         riskFound = true;
//         cell(sheet, r, 1, 'WATCH', C.AMBER_BG, C.AMBER_TEXT, true, 10);
//         cell(sheet, r, 2, team.name, C.AMBER_BG, C.AMBER_TEXT, false, 10);
//         cell(sheet, r, 3, bkName, C.AMBER_BG, C.AMBER_TEXT, false, 10);
//         safeRange(sheet, r, 4, 7).setValue(`Low compliance: LW ${b.lwPct}% / TW ${b.twPct}%`).setBackground(C.AMBER_BG).setFontColor(C.AMBER_TEXT).setFontSize(10).setVerticalAlignment('middle'); r++;
//       }
//     }
//   }
//   // Filter to Judy's TLs only — TL_REP_1ON1 source contains all TLs including Karen's
//   const judyTlNamesForExec = [];
//   for (const key of teamKeys) {
//     var t = TEAMS[key];
//     if (t.tlName) judyTlNamesForExec.push(norm(t.tlName));
//     if (t.baTlName) judyTlNamesForExec.push(norm(t.baTlName));
//   }
//   for (const x of data.oneOnOnes.tlRep1on1s) {
//     // Only surface at-risk flags from Judy's TLs — skip Karen's TLs
//     var submitter = norm(x.submittedBy || '');
//     var isJudyTl = judyTlNamesForExec.some(function(n) { return submitter.includes(n) || n.includes(submitter); });
//     if (!isJudyTl) continue;
//     if (norm(x.atRisk).startsWith('y')) {
//       riskFound = true;
//       cell(sheet, r, 1, 'WATCH', C.AMBER_BG, C.AMBER_TEXT, true, 10);
//       cell(sheet, r, 2, '(from 1:1)', C.AMBER_BG, C.AMBER_TEXT, false, 10);
//       cell(sheet, r, 3, x.title, C.AMBER_BG, C.AMBER_TEXT, false, 10);
//       sheet.getRange(r, 4).setValue('TL flagged rep as at-risk in 1:1 workflow').setBackground(C.AMBER_BG).setFontColor(C.AMBER_TEXT).setFontSize(10).setVerticalAlignment('middle'); r++;
//     }
//   }
//   if (!riskFound) {
//     safeRange(sheet, r, 1, 14).setValue('✓ No critical risk signals this period').setBackground(C.GREEN_BG).setFontColor(C.GREEN_TEXT).setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle'); r++;
//   }
//   r += 2;

//   // TL→BK 1:1 coverage
//   sectionBar(sheet, r, 'TL → BK 1:1 COVERAGE BY TEAM', 10); r++;
//   for (const key of teamKeys) {
//     const team = TEAMS[key];
//     const allTlBk = data.oneOnOnes.tlRep1on1s.filter(x =>
//       team.bks.some(bk => bkInTitle(x.title, bk, team.bkAliases)) || nameMatch(x.submittedBy, team.tlName)
//       || (team.srBk && bkInTitle(x.title, team.srBk,
//           team.srBkAliases ? Object.assign({}, team.bkAliases, team.srBkAliases) : team.bkAliases))
//     );
//     // Count UNIQUE members covered including Sr. BK — not total submissions
//     const allMembersExec = team.srBk ? [...team.bks, team.srBk] : [...team.bks];
//     const uniqueCovered  = allMembersExec.filter(bk => allTlBk.some(x => bkInTitle(x.title, bk, team.bkAliases)));
//     const missingBks     = allMembersExec.filter(bk => !allTlBk.some(x => bkInTitle(x.title, bk, team.bkAliases)));
//     const pct = Math.round((uniqueCovered.length / allMembersExec.length) * 100);
//     const bg = pct === 100 ? C.GREEN_SOLID : pct >= 60 ? C.AMBER_SOLID : C.RED_SOLID;
//     const label = uniqueCovered.length + '/' + allMembersExec.length + ' members covered (' + pct + '%)' + (missingBks.length > 0 ? '  —  Missing: ' + missingBks.join(', ') : '');
//     cell(sheet, r, 1, team.name, C.LIGHT_GRAY, C.DARK_GRAY, true, 10);
//     sheet.getRange(r, 2).setValue(label).setBackground(bg).setFontColor(C.WHITE).setFontWeight('bold').setFontSize(11).setVerticalAlignment('middle');
//     r++;
//   }

//   // Column widths — col 4 (team health notes) and col 5 (at-risk) need room to breathe
//   sheet.setColumnWidth(1, 160);  // Team / TL name
//   sheet.setColumnWidth(2, 130);  // Team
//   sheet.setColumnWidth(3, 110);  // Meeting date
//   sheet.setColumnWidth(4, 340);  // Team health / notes — wide for full text
//   sheet.setColumnWidth(5, 260);  // At-risk — wide for full text
//   for (var ci = 6; ci <= 10; ci++) sheet.setColumnWidth(ci, 100);
// }


// // ── TAB 7: WEEKLY INPUT ───────────────────────────────────────

// function writeWeeklyInput(wb, data, ranges, idx) {
//   const sheet = getOrCreateTab(wb, 'Weekly Input', idx);
//   const C = CONFIG.C;
//   const TEAMS = CONFIG.TEAMS;
//   const { lwStart, lwEnd, twStart, twEnd } = ranges;
//   let r = 1;


//   safeRange(sheet, r, 1, 8).setValue('WEEKLY INPUT   ·   LW: ' + fmtDate(lwStart) + '-' + fmtDate(lwEnd) + '   ·   TW: ' + fmtDate(twStart) + '-' + fmtDate(twEnd));
//   sheet.getRange(r, 1).setBackground(C.NAVY); sheet.getRange(r, 1).setFontColor(C.WHITE); sheet.getRange(r, 1).setFontSize(12); sheet.getRange(r, 1).setFontWeight('bold'); sheet.getRange(r, 1).setHorizontalAlignment('center');
//   sheet.setRowHeight(r, 36); r += 2;

//   // Section 1A
//   sectionBar(sheet, r, 'SECTION 1A: PM TL COMPLIANCE', 8); r++;
//   tableHeader(sheet, r, ['TL', 'Team', 'LW %', 'TW %', 'Trend', 'Notes', '', '']); r++;

//   const allTeamKeys = ['BUDGET_BEAVERS', 'SCARLET_LEDGERS', 'RED_DEBT', 'VARIANCE_VIGILANTES'];
//   for (const key of allTeamKeys) {
//     const team = TEAMS[key];
//     const ckd  = data.checkdowns[key];
//     cell(sheet, r, 1, `${team.tlName}${team.baTlName ? ' (PM)' : ''}`, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
//     cell(sheet, r, 2, team.name, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
//     cell(sheet, r, 3, `${ckd.teamLwPct}%`, complianceColor(ckd.teamLwPct), C.WHITE, true, 11);
//     cell(sheet, r, 4, `${ckd.teamTwPct}%`, complianceColor(ckd.teamTwPct), C.WHITE, true, 11);
//     cell(sheet, r, 5, ckd.teamTrend, C.LIGHT_GRAY, C.DARK_GRAY, true, 12);
//     sheet.getRange(r, 6).setBackground(C.LIGHT_GRAY);
//     r++;
//   }
//   r++;

//   // Section 1B
//   sectionBar(sheet, r, 'SECTION 1B: BA TL COMPLIANCE (Pro-Facing Outreach Only)', 8); r++;
//   tableHeader(sheet, r, ['TL', 'Team', 'Type', 'Notes', '', '', '', '']); r++;
//   for (const [name, teamName] of [['Caleb Wireman', 'Red Debt Redemption'], ['Caitlin McManus', 'Variance Vigilantes']]) {
//     cell(sheet, r, 1, name, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
//     cell(sheet, r, 2, teamName, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
//     cell(sheet, r, 3, 'BA TL', C.LIGHT_GRAY, C.MID_GRAY, false, 10);
//     sheet.getRange(r, 4).setValue('Outreach only — no BK checkdown counts').setBackground(C.LIGHT_GRAY).setFontColor(C.MID_GRAY).setFontSize(10).setFontStyle('italic').setVerticalAlignment('middle');
//     r++;
//   }
//   r++;

//   // Section 2: TL Verification
//   sectionBar(sheet, r, 'SECTION 2: TL VERIFICATION STATUSES', 8); r++;
//   tableHeader(sheet, r, ['Source', 'TL', 'Item', 'Status', '', '', '', '']); r++;

//   const allVerif = [
//     ...data.tlVerification.bizsolItems.map(x => ({ source: 'BizSolDetach (30d)', tl: x.tl, item: `Org ${x.orgId}`, ok: x.responded, detail: x.responded ? `✓ Responded — ${x.responseHrs !== null ? Math.round(x.responseHrs) + ' biz hrs' : ''}` : '✗ No Response — FLAG  (48 biz hr window)', color: x.statusColor || CONFIG.C.RED_SOLID })),
//     ...data.tlVerification.historicalItems.map(x => ({ source: 'Historical Launch (30d)', tl: x.tl, item: `Org ${x.orgId}`, ok: x.acked, detail: x.acked ? `✓ Acknowledged — ${x.hrs !== null ? Math.round(x.hrs) + 'h' : ''}` : '✗ Not Acknowledged — FLAG', color: x.statusColor || CONFIG.C.RED_SOLID })),
//     ...data.tlVerification.reassignItems.map(x => ({ source: 'Reassignment (30d)', tl: x.tl, item: `Org ${x.orgId}`, ok: x.acked, detail: x.acked ? `✓ Claimed${x.ackedBy ? ' by ' + x.ackedBy : ''} — ${x.hrs !== null ? Math.round(x.hrs) + 'h' : ''}` : '✗ Not Claimed — FLAG  (7 day window)', color: x.statusColor || CONFIG.C.RED_SOLID })),
//   ];

//   if (allVerif.length === 0) {
//     safeRange(sheet, r, 1, 14).setValue('✓ No TL verification items this period').setBackground(C.GREEN_BG).setFontColor(C.GREEN_TEXT).setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle'); r++;
//   } else {
//     for (const v of allVerif) {
//       cell(sheet, r, 1, v.source, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
//       cell(sheet, r, 2, v.tl, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
//       cell(sheet, r, 3, v.item, C.LIGHT_GRAY, C.DARK_GRAY, false, 10);
//       sheet.getRange(r, 4).setValue(v.detail).setBackground(v.ok ? statusTint(v.color) : v.color).setFontColor(v.ok ? statusTintText(v.color) : C.WHITE).setFontSize(10).setVerticalAlignment('middle');
//       r++;
//     }
//   }
//   r++;

//   // Section 3: Accomplishments
//   sectionBar(sheet, r, 'SECTION 3: ACCOMPLISHMENTS (add manually)', 8, C.DARK_GRAY); r++;
//   for (const cat of ['Ad Hoc/Reactive', 'Self-Initiated/Proactive', 'Coverage (via Steve)', 'Reporting & Deliverables', 'Process/SOP/System Build', 'Escalation Resolution']) {
//     cell(sheet, r, 1, cat + ':', C.LIGHT_GRAY, C.DARK_GRAY, true, 10);
//     sheet.getRange(r, 2).setBackground('#FAFAFA');
//     sheet.setRowHeight(r, 28); r++;
//   }
//   r++;

//   // Section 4: Pending
//   sectionBar(sheet, r, 'SECTION 4: PENDING ITEMS', 8, C.DARK_GRAY); r++;
//   for (let i = 0; i < 6; i++) { sheet.getRange(r, 1).setBackground('#FAFAFA'); sheet.setRowHeight(r, 26); r++; }
//   r++;

//   // Additional Notes
//   sectionBar(sheet, r, 'ADDITIONAL NOTES', 8, C.DARK_GRAY); r++;
//   for (let i = 0; i < 4; i++) { sheet.getRange(r, 1).setBackground('#FAFAFA'); sheet.setRowHeight(r, 26); r++; }
//   r++;

//   // ── SECTION 5: OOO SUMMARY ─────────────────────────────────
//   // PART A: Auto-detected unplanned callouts (read-only, from Unplanned OOO sheet)
//   // PART B: Planned PTO override — enter specific dates from Deputy (one row per person)
//   // PART C: TL context — for TLs who missed 1:1s

//   sectionBar(sheet, r, 'SECTION 5: OOO & PTO OVERRIDES', 8, '#1E3A5F'); r++;

//   // ── PART A: Auto-detected callouts ───────────────────────────
//   safeRange(sheet, r, 1, 8)
//     .setValue('PART A — Auto-detected OOO (read-only). Sources: Unplanned OOO sheet + Deputy PTO tab. All leave types excluded. Same day from both sources counts once only.')
//     .setBackground('#EFF6FF').setFontColor('#1D4ED8').setFontSize(9).setFontStyle('italic').setVerticalAlignment('middle');
//   sheet.setRowHeight(r, 18); r++;

//   ['Team Member', 'Team', 'OOO Date Range (days excluded)', 'Reason / Leave Type', 'Source'].forEach(function(h, i) {
//     sheet.getRange(r, i + 1).setValue(h)
//       .setBackground('#334155').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(9)
//       .setVerticalAlignment('middle').setHorizontalAlignment('center');
//   });
//   sheet.setRowHeight(r, 20); r++;

//   const oooData = data.unplannedOoo || [];

//   if (oooData.length === 0) {
//     safeRange(sheet, r, 1, 5)
//       .setValue('No unplanned OOO entries found in the 4-week window.')
//       .setBackground('#F8FAFC').setFontColor('#64748B').setFontSize(9).setFontStyle('italic').setVerticalAlignment('middle');
//     sheet.setRowHeight(r, 20); r++;
//   } else {
//     const oooGrouped = {};
//     oooData.forEach(function(item) {
//       if (!oooGrouped[item.teamMember]) {
//         oooGrouped[item.teamMember] = { dates: [], reason: item.reason || '', submittedBy: item.submittedBy || '', oooType: item.oooType || '' };
//       }
//       (item.oooDates || []).forEach(function(d) {
//         if (!oooGrouped[item.teamMember].dates.includes(d)) oooGrouped[item.teamMember].dates.push(d);
//       });
//     });

//     let oooIdx = 0;
//     Object.keys(oooGrouped).forEach(function(person) {
//       const info = oooGrouped[person];
//       let teamName = '';
//       Object.keys(CONFIG.TEAMS).forEach(function(key) {
//         const team = CONFIG.TEAMS[key];
//         if (team.bks.some(function(b) { return nameMatch(b, person); }) || nameMatch(team.srBk || '', person)) {
//           teamName = team.name;
//         }
//       });
//       const rowBg = oooIdx % 2 === 0 ? '#FFF7ED' : '#FFFBF5';
//       const sorted = info.dates.sort();
//       const dateRange = sorted.length === 1 ? sorted[0]
//         : sorted[0] + ' to ' + sorted[sorted.length - 1] + ' (' + sorted.length + ' days)';
//       const typeBg = (info.oooType || '').toLowerCase().includes('planned') ? '#EFF6FF' : '#FFF7ED';
//       const typeFg = (info.oooType || '').toLowerCase().includes('planned') ? '#1D4ED8' : '#92400E';
//       sheet.getRange(r, 1).setValue(person).setBackground(rowBg).setFontSize(10).setFontWeight('bold').setFontColor('#92400E').setVerticalAlignment('middle');
//       sheet.getRange(r, 2).setValue(teamName).setBackground(rowBg).setFontSize(9).setFontColor('#64748B').setVerticalAlignment('middle');
//       sheet.getRange(r, 3).setValue(dateRange).setBackground(rowBg).setFontSize(9).setFontColor('#92400E').setVerticalAlignment('middle');
//       sheet.getRange(r, 4).setValue(info.reason).setBackground(rowBg).setFontSize(9).setFontColor('#64748B').setVerticalAlignment('middle');
//       const sourceLabel = (info.sources && info.sources.some(function(s) { return s === 'deputy'; }))
//         ? (info.sources.some(function(s) { return s !== 'deputy'; }) ? 'Both sources' : 'Deputy')
//         : 'OOO Sheet';
//       sheet.getRange(r, 5).setValue(sourceLabel).setBackground(typeBg).setFontSize(9).setFontColor(typeFg).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
//       sheet.setRowHeight(r, 24); r++; oooIdx++;
//     });
//   }

//   r++; // spacer

//   // ── PART B: Planned PTO override (enter dates from Deputy) ───
//   safeRange(sheet, r, 1, 8)
//     .setValue('PART B — Planned PTO from Deputy. Enter specific dates so those days are excluded from compliance. Format: 3/17 or 3/17, 3/18 or 3/17-3/21')
//     .setBackground('#F0FDF4').setFontColor('#15803D').setFontSize(9).setFontStyle('italic').setVerticalAlignment('middle');
//   sheet.setRowHeight(r, 18); r++;

//   ['BK / TL Name', 'PTO Date(s) — e.g. 3/17 or 3/17, 3/18 or 3/17-3/21', 'Reason'].forEach(function(h, i) {
//     sheet.getRange(r, i + 1).setValue(h)
//       .setBackground('#166534').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(9)
//       .setVerticalAlignment('middle').setHorizontalAlignment('center');
//   });
//   sheet.setRowHeight(r, 22); r++;

//   const ptoBkFirstRow = r;
//   const allPeopleNames = [];
//   Object.values(CONFIG.TEAMS).forEach(function(team) {
//     allPeopleNames.push(team.tlName);
//     if (team.baTlName) allPeopleNames.push(team.baTlName);
//     if (team.srBk) allPeopleNames.push(team.srBk);
//     team.bks.forEach(function(bk) { allPeopleNames.push(bk); });
//   });

//   // 5 blank rows for PTO entries
//   for (let i = 0; i < 5; i++) {
//     const rowBg = i % 2 === 0 ? '#F0FDF4' : '#DCFCE7';
//     sheet.getRange(r, 1).setBackground(rowBg).setFontSize(10);
//     sheet.getRange(r, 2).setBackground(rowBg).setFontSize(9).setFontStyle('italic').setFontColor('#64748B');
//     sheet.getRange(r, 3).setBackground(rowBg).setFontSize(9);
//     sheet.setRowHeight(r, 26); r++;
//   }

//   // Name dropdown for Part B
//   const ptoBkNameRule = SpreadsheetApp.newDataValidation()
//     .requireValueInList(allPeopleNames, true).setAllowInvalid(true)
//     .setHelpText('Select the person on PTO').build();
//   sheet.getRange(ptoBkFirstRow, 1, 5, 1).setDataValidation(ptoBkNameRule);

//   sheet.setColumnWidth(1, 200);
//   sheet.setColumnWidth(2, 280);
//   sheet.setColumnWidth(3, 220);
//   sheet.setColumnWidth(4, 160);
//   sheet.setColumnWidth(5, 120);

//   r++; // spacer

//   // ── PART C: TL context ───────────────────────────────────────
//   safeRange(sheet, r, 1, 8)
//     .setValue('PART C — TL context. Add reason if a TL missed 1:1s this period.')
//     .setBackground('#EFF6FF').setFontColor('#1D4ED8').setFontSize(9).setFontStyle('italic').setVerticalAlignment('middle');
//   sheet.setRowHeight(r, 18); r++;

//   ['TL Name', 'Reason / Context', 'Judy Covered?', 'Adjust 1:1 Score?'].forEach(function(h, i) {
//     sheet.getRange(r, i + 1).setValue(h)
//       .setBackground('#1E3A5F').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(9)
//       .setVerticalAlignment('middle').setHorizontalAlignment('center');
//   });
//   sheet.setRowHeight(r, 22); r++;

//   const tlFirstDataRow = r;
//   const allTlNames = [];
//   Object.values(CONFIG.TEAMS).forEach(function(team) {
//     if (team.tlName && !allTlNames.includes(team.tlName)) allTlNames.push(team.tlName);
//     if (team.baTlName && !allTlNames.includes(team.baTlName)) allTlNames.push(team.baTlName);
//   });

//   // Pre-populate TLs with zero 1:1s
//   let tlRowCount = 0;
//   Object.keys(CONFIG.TEAMS).forEach(function(key) {
//     const team = CONFIG.TEAMS[key];
//     const tl = team.tlName;
//     const hasSubmitted = data.oneOnOnes && data.oneOnOnes.tlRep1on1s &&
//       data.oneOnOnes.tlRep1on1s.some(function(x) { return nameMatch(x.submittedBy, tl); });
//     if (!hasSubmitted) {
//       const rowBg = tlRowCount % 2 === 0 ? '#FFFFFF' : '#F8FAFC';
//       sheet.getRange(r, 1).setValue(tl).setBackground(rowBg).setFontSize(10).setVerticalAlignment('middle');
//       sheet.getRange(r, 2).setValue('').setBackground('#FAFAFA').setFontSize(9).setVerticalAlignment('middle');
//       sheet.getRange(r, 3).setValue('').setBackground('#FAFAFA').setFontSize(9).setHorizontalAlignment('center').setVerticalAlignment('middle');
//       sheet.getRange(r, 4).setValue('Yes').setBackground('#BBF7D0').setFontColor('#14532D').setFontSize(9).setHorizontalAlignment('center').setFontWeight('bold').setVerticalAlignment('middle');
//       sheet.setRowHeight(r, 26); r++; tlRowCount++;
//     }
//   });

//   // 3 blank TL rows
//   for (let i = 0; i < 3; i++) {
//     for (let c = 1; c <= 4; c++) sheet.getRange(r, c).setBackground(i % 2 === 0 ? '#FFFFFF' : '#F8FAFC').setFontSize(9);
//     sheet.setRowHeight(r, 26); r++;
//   }

//   const tlTotalRows = tlRowCount + 3;
//   sheet.getRange(tlFirstDataRow, 1, tlTotalRows, 1).setDataValidation(
//     SpreadsheetApp.newDataValidation().requireValueInList(allTlNames, true).setAllowInvalid(true).build());
//   sheet.getRange(tlFirstDataRow, 3, tlTotalRows, 1).setDataValidation(
//     SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No'], true).setAllowInvalid(false).build());
//   sheet.getRange(tlFirstDataRow, 4, tlTotalRows, 1).setDataValidation(
//     SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No'], true).setAllowInvalid(false).build());

//   r++;
//   safeRange(sheet, r, 1, 8)
//     .setValue('Part B: Enter PTO dates directly from Deputy approval — single day (3/17), multiple days (3/17, 3/18), or range (3/17-3/21). These are excluded from that persons compliance denominator.')
//     .setBackground('#F1F5F9').setFontColor('#64748B').setFontSize(8).setFontStyle('italic').setVerticalAlignment('middle');
//   sheet.setRowHeight(r, 16); r++;
// }

// // ── EMAIL HTML BUILDER ────────────────────────────────────────

// function buildEmail(teamKey, data, ranges) {
//   const team  = CONFIG.TEAMS[teamKey];
//   const ckd   = data.checkdowns[teamKey];
//   const C     = CONFIG.C;
//   const { lwStart, lwEnd, twStart, twEnd } = ranges;
//   const twDays = ckd.twDays;
//   const lwDays = ckd.lwDays;
//   const days   = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri'];

//   // ── helpers ──────────────────────────────────────────────────
//   const F = "font-family:Calibri,'Trebuchet MS',Arial,sans-serif;";
//   function sectionHead(label, borderColor) {
//     borderColor = borderColor || '#1D4ED8';
//     return '<table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin:20px 0 10px 0;">'
//       + '<tr><td style="background:#0A2443;padding:9px 14px;border-bottom:3px solid ' + borderColor + ';">'
//       + '<span style="color:#ffffff;font-weight:700;font-size:11px;letter-spacing:0.06em;' + F + '">' + label + '</span>'
//       + '</td></tr></table>';
//   }
//   function pctBadge(pct) {
//     const bg = complianceColor(pct);
//     return '<span style="background:' + bg + ';color:#fff;font-weight:700;font-size:11px;padding:2px 8px;border-radius:2px;' + F + '">' + pct + '%</span>';
//   }
//   function subtlePct(pct) {  // light tint version for trend table cells
//     const bg  = pct >= 90 ? '#D1FAE5' : pct >= 70 ? '#FEF3C7' : '#FEE2E2';
//     const fg  = pct >= 90 ? '#065F46' : pct >= 70 ? '#92400E' : '#991B1B';
//     return '<span style="background:' + bg + ';color:' + fg + ';font-weight:700;font-size:11px;padding:2px 7px;border-radius:2px;' + F + '">' + pct + '%</span>';
//   }

//   // ── Team Health Score ─────────────────────────────────────────
//   const ths = computeTeamHealthScore(teamKey, data);

//   // ── 4-week spark (team level) ─────────────────────────────────
//   const sparkPcts = [ckd.w4, ckd.w3, ckd.w2, ckd.w1].map((w, wi) => {
//     const vals = Object.values(ckd.bks).map(b => [b.w4Pct, b.w3Pct, b.w2Pct, b.w1Pct][wi]).filter(p => p !== null);
//     return vals.length > 0 ? Math.round(vals.reduce((a, b) => a + b, 0) / vals.length) : null;
//   });
//   const sparkHtml = sparkPcts.map(p => p !== null ? pctBadge(p) : '<span style="color:#9CA3AF;">&#8212;</span>').join('<span style="color:#CBD5E1;padding:0 4px;">&#8594;</span>');

//   // ── Daily compliance grid ─────────────────────────────────────
//   let grid = '<table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:1px solid #CBD5E1;">'
//     + '<tr>'
//     + '<th style="background:#0A2443;color:#fff;padding:8px 12px;text-align:left;font-size:10px;font-weight:600;border-right:1px solid #1E3A5F;' + F + '">Team Member</th>';
//   twDays.forEach((d, i) => {
//     grid += '<th style="background:#1E3A5F;color:#fff;padding:6px 4px;text-align:center;font-size:9px;font-weight:600;border-right:1px solid #0A2443;' + F + '">TW ' + days[i] + '<br><span style="font-weight:400;color:#93C5FD;">' + fmtDate(d) + '</span></th>';
//   });
//   lwDays.forEach((d, i) => {
//     grid += '<th style="background:#334155;color:#fff;padding:6px 4px;text-align:center;font-size:9px;font-weight:600;border-right:1px solid #475569;' + F + '">LW ' + days[i] + '<br><span style="font-weight:400;color:#CBD5E1;">' + fmtDate(d) + '</span></th>';
//   });
//   grid += '<th style="background:#0A2443;color:#fff;padding:6px;text-align:center;font-size:9px;border-left:2px solid #1D4ED8;' + F + '">TW%</th>'
//        +  '<th style="background:#0A2443;color:#fff;padding:6px;text-align:center;font-size:9px;' + F + '">LW%</th>'
//        +  '<th style="background:#0A2443;color:#fff;padding:6px;text-align:center;font-size:9px;' + F + '">Trend</th></tr>';

//   let bkIdx = 0;
//   for (const bk of team.bks) {
//     const b    = ckd.bks[bk];
//     const rowBg = bkIdx % 2 === 0 ? '#FFFFFF' : '#F8FAFC';
//     const trendFg = b.trend === '▲' ? '#065F46' : b.trend === '▼' ? '#991B1B' : '#64748B';
//     grid += '<tr><td style="padding:7px 12px;background:' + rowBg + ';border-bottom:1px solid #E2E8F0;font-weight:600;font-size:11px;color:#1E293B;border-right:1px solid #E2E8F0;' + F + '">' + bk + '</td>';
//     twDays.forEach(d => {
//       const h = b.twGrid[dk(d)];
//       var twCellBg = h === null ? '#FFF7ED' : (h ? '#D1FAE5' : '#FEE2E2');
//       var twCellFg = h === null ? '#92400E' : (h ? '#065F46' : '#991B1B');
//       var twCellTxt = h === null ? 'OOO' : (h ? '&#10003;' : '&mdash;');
//       grid += '<td style="text-align:center;background:' + twCellBg + ';color:' + twCellFg + ';font-weight:700;padding:7px 4px;font-size:11px;border-bottom:1px solid #E2E8F0;border-right:1px solid #E2E8F0;">' + twCellTxt + '</td>';
//     });
//     lwDays.forEach(d => {
//       const h = b.lwGrid[dk(d)];
//       var lwCellBg = h === null ? '#FFFBEB' : (h ? '#ECFDF5' : '#FEF2F2');
//       var lwCellFg = h === null ? '#B45309' : (h ? '#064E3B' : '#7F1D1D');
//       var lwCellTxt = h === null ? 'OOO' : (h ? '&#10003;' : '&mdash;');
//       grid += '<td style="text-align:center;background:' + lwCellBg + ';color:' + lwCellFg + ';font-weight:700;padding:7px 4px;font-size:11px;border-bottom:1px solid #E2E8F0;border-right:1px solid #E2E8F0;">' + lwCellTxt + '</td>';
//     });
//     grid += '<td style="text-align:center;background:' + complianceColor(b.twPct) + ';color:#fff;font-weight:700;padding:7px 5px;font-size:11px;border-left:2px solid #1D4ED8;border-bottom:1px solid rgba(255,255,255,0.2);">' + b.twPct + '%</td>'
//           + '<td style="text-align:center;background:' + complianceColor(b.lwPct) + ';color:#fff;font-weight:700;padding:7px 5px;font-size:11px;border-bottom:1px solid rgba(255,255,255,0.2);">' + b.lwPct + '%</td>'
//           + '<td style="text-align:center;background:' + rowBg + ';color:' + trendFg + ';font-weight:700;padding:7px 5px;font-size:13px;border-bottom:1px solid #E2E8F0;">' + b.trend + '</td></tr>';
//     bkIdx++;
//   }
//   grid += '</table>';

//   // ── 4-week BK trend table ─────────────────────────────────────
//   let trendTable = '<table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:1px solid #CBD5E1;">'
//     + '<tr>'
//     + '<th style="background:#0A2443;color:#fff;padding:7px 12px;text-align:left;font-size:10px;font-weight:600;' + F + '">Team Member</th>'
//     + '<th style="background:#334155;color:#fff;padding:6px;text-align:center;font-size:9px;' + F + '">W4</th>'
//     + '<th style="background:#334155;color:#fff;padding:6px;text-align:center;font-size:9px;' + F + '">W3</th>'
//     + '<th style="background:#334155;color:#fff;padding:6px;text-align:center;font-size:9px;' + F + '">W2</th>'
//     + '<th style="background:#1E3A5F;color:#fff;padding:6px;text-align:center;font-size:9px;' + F + '">W1 / LW</th>'
//     + '<th style="background:#1E3A5F;color:#fff;padding:6px;text-align:center;font-size:9px;border-left:1px solid #1D4ED8;' + F + '">TW (live)</th>'
//     + '<th style="background:#0A2443;color:#fff;padding:6px;text-align:center;font-size:9px;border-left:2px solid #1D4ED8;' + F + '">4-Wk Avg</th>'
//     + '<th style="background:#0A2443;color:#fff;padding:6px;text-align:center;font-size:9px;' + F + '">Streak</th>'
//     + '</tr>';

//   bkIdx = 0;
//   for (const bk of team.bks) {
//     const b    = ckd.bks[bk];
//     const rowBg = bkIdx % 2 === 0 ? '#FFFFFF' : '#F8FAFC';
//     const streakLabel = b.streak === 0 ? '&mdash;' : b.streak + ' wk' + (b.streak > 1 ? 's' : '');
//     const streakStyle = b.streak >= 3
//       ? 'background:#D1FAE5;color:#065F46;font-weight:700;padding:2px 7px;border-radius:2px;'
//       : b.streak >= 1
//       ? 'background:#EFF6FF;color:#1D4ED8;font-weight:700;padding:2px 7px;border-radius:2px;'
//       : 'color:#9CA3AF;';
//     const wkCells = [b.w4Pct, b.w3Pct, b.w2Pct, b.w1Pct].map(p =>
//       '<td style="text-align:center;padding:7px 5px;border-bottom:1px solid #E2E8F0;border-right:1px solid #E2E8F0;background:' + rowBg + ';">'
//       + (p !== null ? subtlePct(p) : '<span style="color:#9CA3AF;font-size:10px;">N/A</span>')
//       + '</td>'
//     ).join('');
//     trendTable += '<tr>'
//       + '<td style="padding:7px 12px;background:' + rowBg + ';border-bottom:1px solid #E2E8F0;font-weight:600;font-size:11px;color:#1E293B;border-right:1px solid #E2E8F0;' + F + '">' + bk + '</td>'
//       + wkCells
//       + '<td style="text-align:center;padding:7px 5px;border-bottom:1px solid #E2E8F0;border-right:1px solid #E2E8F0;background:' + rowBg + ';">' + subtlePct(b.twPct) + '</td>'
//       + '<td style="text-align:center;padding:7px 5px;border-bottom:1px solid rgba(255,255,255,0.2);border-left:2px solid #1D4ED8;background:' + complianceColor(b.fourWeekAvg) + ';">'
//       +   '<span style="color:#fff;font-weight:700;font-size:11px;">' + b.fourWeekAvg + '%</span></td>'
//       + '<td style="text-align:center;padding:7px 5px;border-bottom:1px solid #E2E8F0;background:' + rowBg + ';">'
//       +   '<span style="font-size:11px;' + streakStyle + '">' + streakLabel + '</span></td>'
//       + '</tr>';
//     bkIdx++;
//   }
//   trendTable += '</table>';

//   // ── 1:1 Consistency ───────────────────────────────────────────
//   // 1:1 consistency in email — derived from per-BK coverage grid (same source as workbook display)
//   // Shows each BK row with W4/W3/W2/W1 checkmarks. Single source of truth.
//   const teamCovEmail = data.oneOnOnes.bk1on1Coverage && data.oneOnOnes.bk1on1Coverage[team.name];
//   let consistencyHtml = '';
//   if (teamCovEmail) {
//     const allMembersEmail = team.srBk ? team.bks.concat([team.srBk]) : [...team.bks];
//     // Count weeks where ANY member received a 1:1 — this is the TL consistency metric
//     const weeksWithAny = [0,1,2,3].filter(function(wi) {
//       return allMembersEmail.some(function(bk) {
//         return teamCovEmail[bk] && teamCovEmail[bk].weeks[wi] && teamCovEmail[bk].weeks[wi].received;
//       });
//     });
//     const consPct = Math.round((weeksWithAny.length / 4) * 100);
//     const consBg = consPct === 100 ? '#D1FAE5' : consPct >= 75 ? '#EFF6FF' : '#FEF3C7';
//     const consFg = consPct === 100 ? '#065F46' : consPct >= 75 ? '#1D4ED8' : '#92400E';

//     consistencyHtml = '<table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:1px solid #CBD5E1;">'
//       + '<tr>'
//       + '<th style="background:#0A2443;color:#fff;padding:7px 12px;text-align:left;font-size:10px;font-weight:600;' + F + '">Team Member</th>'
//       + '<th style="background:#334155;color:#fff;padding:6px;text-align:center;font-size:9px;' + F + '">W4</th>'
//       + '<th style="background:#334155;color:#fff;padding:6px;text-align:center;font-size:9px;' + F + '">W3</th>'
//       + '<th style="background:#1E3A5F;color:#fff;padding:6px;text-align:center;font-size:9px;' + F + '">W2</th>'
//       + '<th style="background:#1E3A5F;color:#fff;padding:6px;text-align:center;font-size:9px;' + F + '">W1 / LW</th>'
//       + '<th style="background:#0A2443;color:#fff;padding:6px;text-align:center;font-size:9px;border-left:2px solid #1D4ED8;' + F + '">4-Wk</th>'
//       + '</tr>';

//     allMembersEmail.forEach(function(bk) {
//       const bkCov = teamCovEmail[bk];
//       if (!bkCov) return;
//       const isSr = bk === team.srBk;
//       const rowBgEmail = isSr ? '#EFF6FF' : '#FFFFFF';
//       const nameFg = isSr ? '#1D4ED8' : '#1E293B';
//       const nameLabel = isSr ? bk + ' (Sr. BK)' : bk;
//       consistencyHtml += '<tr>'
//         + '<td style="padding:7px 12px;background:' + rowBgEmail + ';font-size:10px;color:' + nameFg + ';font-weight:' + (isSr ? '700' : '500') + ';border-bottom:1px solid #E2E8F0;border-right:1px solid #E2E8F0;' + F + '">' + nameLabel + '</td>';
//       bkCov.weeks.forEach(function(w) {
//         const bg = w.received ? '#D1FAE5' : '#FEE2E2';
//         const fg = w.received ? '#065F46' : '#991B1B';
//         consistencyHtml += '<td style="text-align:center;padding:7px 5px;background:' + bg + ';border-bottom:1px solid #E2E8F0;border-right:1px solid #E2E8F0;">'
//           + '<span style="font-size:12px;color:' + fg + ';font-weight:700;">' + (w.received ? '&#10003;' : '&mdash;') + '</span></td>';
//       });
//       const pctBg = bkCov.pct === 100 ? '#D1FAE5' : bkCov.pct >= 75 ? '#EFF6FF' : '#FEF3C7';
//       const pctFg = bkCov.pct === 100 ? '#065F46' : bkCov.pct >= 75 ? '#1D4ED8' : '#92400E';
//       consistencyHtml += '<td style="text-align:center;padding:7px 8px;background:' + pctBg + ';border-bottom:1px solid #E2E8F0;border-left:2px solid #1D4ED8;">'
//         + '<span style="font-size:10px;color:' + pctFg + ';font-weight:700;' + F + '">' + bkCov.weeksReceived + '/4 (' + bkCov.pct + '%)</span></td>'
//         + '</tr>';
//     });

//     // Summary footer row — TL consistency
//     consistencyHtml += '<tr style="border-top:2px solid #1D4ED8;">'
//       + '<td colspan="5" style="padding:7px 12px;background:#F8FAFC;font-size:10px;color:#475569;font-style:italic;' + F + '">TL submitted in ' + weeksWithAny.length + '/4 weeks (any BK received = week counts)</td>'
//       + '<td style="text-align:center;padding:7px 8px;background:' + consBg + ';border-left:2px solid #1D4ED8;">'
//       + '<span style="font-size:10px;color:' + consFg + ';font-weight:700;' + F + '">' + consPct + '%</span></td>'
//       + '</tr>'
//       + '</table>';

//     if (team.baTlName) {
//       consistencyHtml += '<p style="margin:4px 0 0;font-size:9px;color:#64748B;font-style:italic;' + F + '">'
//         + team.baTlName + ' (BA TL) &mdash; either TL submitting counts toward consistency score.</p>';
//     }
//   }

//   // ── Flags ─────────────────────────────────────────────────────
//   const flags = team.bks.filter(bk => ckd.bks[bk].twPct < 100 || ckd.bks[bk].lwPct < 100);
//   // OOO section — show team member absences so TLs understand compliance context
//   var oooData = (data.unplannedOoo || []).filter(function(item) {
//     return team.bks.some(function(bk) {
//       return norm(item.teamMember).includes(norm(bk)) || norm(bk).includes(norm(item.teamMember.split(' ')[0]));
//     }) || (team.srBk && (norm(item.teamMember).includes(norm(team.srBk)) || norm(team.srBk).includes(norm(item.teamMember.split(' ')[0]))));
//   });
//   var oooHtml = '';
//   if (oooData.length > 0) {
//     oooHtml = sectionHead('TEAM ABSENCES THIS PERIOD', '#059669');
//     oooHtml += '<table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:1px solid #CBD5E1;">';
//     oooHtml += '<tr style="background:#F0FDF4;"><th style="padding:7px 10px;text-align:left;font-size:10px;color:#065F46;' + F + '">Team Member</th>'
//       + '<th style="padding:7px 10px;text-align:left;font-size:10px;color:#065F46;' + F + '">Days Out</th>'
//       + '<th style="padding:7px 10px;text-align:left;font-size:10px;color:#065F46;' + F + '">Reason</th>'
//       + '<th style="padding:7px 10px;text-align:left;font-size:10px;color:#065F46;' + F + '">Source</th></tr>';
//     oooData.forEach(function(item, i) {
//       var rowBg = i % 2 === 0 ? '#FFFFFF' : '#F9FFF9';
//       var dates = (item.oooDates || []).sort();
//       var daysLabel = dates.length + ' day' + (dates.length !== 1 ? 's' : '')
//         + (dates.length > 0 ? ' (' + dates[0] + (dates.length > 1 ? ' – ' + dates[dates.length-1] : '') + ')' : '');
//       oooHtml += '<tr style="background:' + rowBg + ';">'
//         + '<td style="padding:7px 10px;font-size:10px;color:#111827;' + F + '">' + item.teamMember + '</td>'
//         + '<td style="padding:7px 10px;font-size:10px;color:#374151;' + F + '">' + daysLabel + '</td>'
//         + '<td style="padding:7px 10px;font-size:10px;color:#374151;font-style:italic;' + F + '">' + (item.reason || '—') + '</td>'
//         + '<td style="padding:7px 10px;font-size:10px;color:#6B7280;' + F + '">' + (item.oooType || '—') + '</td>'
//         + '</tr>';
//     });
//     oooHtml += '</table><p style="margin:4px 0 0 0;font-size:9px;color:#6B7280;font-style:italic;' + F + '">OOO days are excluded from compliance calculations.</p>';
//   }

//   // Tech tickets section — show open/unhandled tickets from this team
//   // Show ALL tickets this period on every team email — TL should see full picture
//   // Reporter field (col 3 = Reporter Handle) shows who submitted
//   // Filter tickets to this team only — use matchBk() which handles aliases, handles, and name variants
//   // matchBk returns the canonical BK name if the reporter belongs to this team, null otherwise
//   var teamTickets = (data.techTickets || []).filter(function(t) {
//     return !!matchBk(t.reporter || '', team);
//   });
//   var ticketsHtml = '';
//   if (teamTickets.length > 0) {
//     var unhandled = teamTickets.filter(function(t) { return !t.handled; });
//     var ticketColor = unhandled.length > 0 ? '#7C1D1D' : '#1E3A5F';
//     var ticketBorder = unhandled.length > 0 ? '#DC2626' : '#1D4ED8';
//     ticketsHtml = sectionHead('TECH TICKETS THIS PERIOD' + (unhandled.length > 0 ? ' — ' + unhandled.length + ' UNHANDLED' : ''), ticketBorder);
//     ticketsHtml += '<table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:1px solid #CBD5E1;">';
//     ticketsHtml += '<tr style="background:#F8FAFC;"><th style="padding:7px 10px;text-align:left;font-size:10px;color:#374151;' + F + '">Date</th>'
//       + '<th style="padding:7px 10px;text-align:left;font-size:10px;color:#374151;' + F + '">Reporter</th>'
//       + '<th style="padding:7px 10px;text-align:left;font-size:10px;color:#374151;' + F + '">Issue</th>'
//       + '<th style="padding:7px 10px;text-align:center;font-size:10px;color:#374151;' + F + '">Blocker?</th>'
//       + '<th style="padding:7px 10px;text-align:left;font-size:10px;color:#374151;' + F + '">Status</th></tr>';
//     teamTickets.forEach(function(t, i) {
//       var isBlocker = norm(t.blocker || '').startsWith('y') || t.blocker === true;
//       var rowBg = isBlocker ? '#FEF2F2' : (i % 2 === 0 ? '#FFFFFF' : '#F9FAFB');
//       var handlerLabel = t.handled ? ('<span style="color:#059669;font-weight:bold;">✓ ' + (t.handler || 'Handled') + '</span>') : '<span style="color:#DC2626;font-weight:bold;">⚠ Unhandled</span>';
//       ticketsHtml += '<tr style="background:' + rowBg + ';">'
//         + '<td style="padding:7px 10px;font-size:10px;color:#374151;' + F + '">' + fmtDate(t.timestamp) + '</td>'
//         + '<td style="padding:7px 10px;font-size:10px;color:#374151;' + F + '">' + fmtReporter(t.reporter) + '</td>'
//         + '<td style="padding:7px 10px;font-size:10px;color:#111827;' + F + '">' + (t.issue || '').substring(0, 200) + '</td>'
//         + '<td style="padding:7px 10px;font-size:10px;text-align:center;color:' + (isBlocker ? '#DC2626' : '#059669') + ';font-weight:bold;' + F + '">' + (isBlocker ? '🔴 YES' : 'No') + '</td>'
//         + '<td style="padding:7px 10px;font-size:10px;' + F + '">' + handlerLabel + '</td>'
//         + '</tr>';
//     });
//     ticketsHtml += '</table>';
//   }

//   let flagsHtml = '';
//   if (flags.length > 0) {
//     flagsHtml = '<table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:20px;border:1px solid #CBD5E1;">'
//       + '<tr><td style="background:#1E3A5F;padding:9px 14px;border-left:4px solid #DC2626;">'
//       + '<span style="color:#fff;font-weight:700;font-size:11px;letter-spacing:0.05em;' + F + '">ITEMS REQUIRING ATTENTION &nbsp;(' + flags.length + ' of ' + team.bks.length + ')</span>'
//       + '</td></tr>'
//       + '<tr><td style="background:#F8FAFC;padding:6px 14px;border-bottom:1px solid #E2E8F0;">'
//       + '<span style="font-size:10px;color:#64748B;' + F + '">Verify against PTO records before initiating coaching conversations.</span>'
//       + '</td></tr>'
//       + '<tr><td style="padding:0;"><table style="border-collapse:collapse;width:100%;">'
//       + '<tr style="background:#F1F5F9;">'
//       + '<th style="padding:7px 14px;text-align:left;font-size:10px;color:#475569;font-weight:600;border-bottom:1px solid #E2E8F0;' + F + '">Team Member</th>'
//       + '<th style="padding:7px 8px;text-align:center;font-size:10px;color:#475569;font-weight:600;border-bottom:1px solid #E2E8F0;width:55px;' + F + '">LW</th>'
//       + '<th style="padding:7px 8px;text-align:center;font-size:10px;color:#475569;font-weight:600;border-bottom:1px solid #E2E8F0;width:55px;' + F + '">TW</th>'
//       + '<th style="padding:7px 8px;text-align:center;font-size:10px;color:#475569;font-weight:600;border-bottom:1px solid #E2E8F0;width:55px;' + F + '">4-Wk</th>'
//       + '<th style="padding:7px 14px;text-align:left;font-size:10px;color:#475569;font-weight:600;border-bottom:1px solid #E2E8F0;' + F + '">Suggested Action</th>'
//       + '</tr>';
//     for (const bk of flags) {
//       const b = ckd.bks[bk];
//       const isCrit = b.lwPct === 0 && b.twPct === 0;
//       const isDeclining = b.twPct < b.lwPct;
//       const lb = isCrit ? 'border-left:3px solid #DC2626;' : 'border-left:3px solid #D97706;';
//       const bs = 'display:inline-block;padding:2px 8px;font-size:10px;font-weight:700;border-radius:2px;';
//       const badge = isCrit
//         ? '<span style="' + bs + 'background:#FEE2E2;color:#991B1B;">Escalate</span>'
//         : isDeclining
//         ? '<span style="' + bs + 'background:#FEF3C7;color:#92400E;">Coach</span>'
//         : '<span style="' + bs + 'background:#EFF6FF;color:#1D4ED8;">Monitor</span>';
//       const note = isCrit ? 'No submissions two consecutive weeks. Documented escalation recommended.'
//         : isDeclining ? 'Declining week-over-week. Proactive check-in recommended.'
//         : b.twPct > b.lwPct ? 'Partial compliance, trending up. Acknowledge and continue monitoring.'
//         : 'Partial compliance. Confirm no unlogged PTO.';
//       flagsHtml += '<tr style="' + lb + '">'
//         + '<td style="padding:8px 14px;border-bottom:1px solid #E2E8F0;font-weight:600;font-size:11px;color:#1E293B;' + F + '">' + bk + '</td>'
//         + '<td style="text-align:center;background:' + complianceColor(b.lwPct) + ';color:#fff;font-weight:700;font-size:11px;padding:8px;border-bottom:1px solid rgba(255,255,255,0.15);">' + b.lwPct + '%</td>'
//         + '<td style="text-align:center;background:' + complianceColor(b.twPct) + ';color:#fff;font-weight:700;font-size:11px;padding:8px;border-bottom:1px solid rgba(255,255,255,0.15);">' + b.twPct + '%</td>'
//         + '<td style="text-align:center;background:' + complianceColor(b.fourWeekAvg) + ';color:#fff;font-weight:700;font-size:11px;padding:8px;border-bottom:1px solid rgba(255,255,255,0.15);">' + b.fourWeekAvg + '%</td>'
//         + '<td style="padding:8px 14px;border-bottom:1px solid #E2E8F0;font-size:11px;color:#374151;line-height:1.5;' + F + '">' + badge + ' &nbsp;' + note + '</td>'
//         + '</tr>';
//     }
//     flagsHtml += '</table></td></tr></table>';
//   }

//   // ── Bright spots ──────────────────────────────────────────────
//   const bright = team.bks.filter(bk => ckd.bks[bk].twPct === 100 && ckd.bks[bk].lwPct === 100);
//   const brightHtml = bright.length > 0
//     ? '<table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:12px;">'
//       + '<tr><td style="background:#F0FDF4;border-left:3px solid #059669;padding:10px 14px;">'
//       + '<span style="font-size:11px;color:#065F46;font-weight:600;' + F + '">Full Compliance &nbsp;&mdash;&nbsp; </span>'
//       + '<span style="font-size:11px;color:#374151;' + F + '">' + bright.join(', ') + ' achieved 100% both weeks</span>'
//       + '</td></tr></table>'
//     : '';

//   // ── TL Verification ───────────────────────────────────────────
//   const baTl = team.baTlName;
//   // Check both TLs for co-TL teams
//   const tlsForEmail = [team.tlName, baTl].filter(Boolean);
//   const tlBizsol  = data.tlVerification.bizsolItems.filter(x =>
//     tlsForEmail.some(tl => nameMatch(x.tl, tl))
//   );
//   const tlLaunch  = [
//     ...data.tlVerification.historicalItems.filter(x => x.team === team.name),
//     ...data.tlVerification.reassignItems.filter(x => x.team === team.name),
//   ];
//   let verifHtml = '';
//   if (tlBizsol.length > 0 || tlLaunch.length > 0) {
//     verifHtml = sectionHead('TL VERIFICATION STATUS (30-DAY)');
//     verifHtml += '<table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;border:1px solid #CBD5E1;">'
//       + '<tr style="background:#F1F5F9;">'
//       + '<th style="padding:7px 12px;text-align:left;font-size:10px;color:#475569;font-weight:600;border-bottom:1px solid #E2E8F0;' + F + '">Type</th>'
//       + '<th style="padding:7px 8px;text-align:left;font-size:10px;color:#475569;font-weight:600;border-bottom:1px solid #E2E8F0;' + F + '">Org ID</th>'
//       + '<th style="padding:7px 8px;text-align:left;font-size:10px;color:#475569;font-weight:600;border-bottom:1px solid #E2E8F0;' + F + '">Submitted</th>'
//       + '<th style="padding:7px 12px;text-align:left;font-size:10px;color:#475569;font-weight:600;border-bottom:1px solid #E2E8F0;' + F + '">Status</th>'
//       + '</tr>';
//     for (const x of tlBizsol) {
//       const bg = x.statusColor || CONFIG.C.RED_SOLID;
//       const label = x.responded ? ('&#10003; Responded' + (x.responseHrs !== null ? ' (' + Math.round(x.responseHrs) + ' biz hrs)' : '')) : '&#10007; No Response &mdash; FLAG';
//       verifHtml += '<tr>'
//         + '<td style="padding:7px 12px;border-bottom:1px solid #E2E8F0;font-size:11px;color:#374151;' + F + '">BizSolDetach</td>'
//         + '<td style="padding:7px 8px;border-bottom:1px solid #E2E8F0;font-size:11px;color:#374151;">' + x.orgId + '</td>'
//         + '<td style="padding:7px 8px;border-bottom:1px solid #E2E8F0;font-size:11px;color:#374151;">' + fmtDate(x.submittedTs) + '</td>'
//         + '<td style="padding:7px 12px;border-bottom:1px solid #E2E8F0;background:' + bg + ';">'
//         + '<span style="color:#fff;font-weight:700;font-size:11px;' + F + '">' + label + '</span></td>'
//         + '</tr>';
//     }
//     for (const x of tlLaunch) {
//       const bg = x.statusColor || CONFIG.C.RED_SOLID;
//       const typeLabel = x.type === 'reassign' ? 'Assignment' : 'Hist. Launch';
//       const label = x.acked
//         ? ('&#10003; ' + (x.type === 'reassign' ? 'Claimed' : 'Acknowledged') + (x.hrs !== null ? ' (' + Math.round(x.hrs) + 'h)' : ''))
//         : ('&#10007; Not ' + (x.type === 'reassign' ? 'Claimed' : 'Acknowledged') + ' &mdash; FLAG');
//       verifHtml += '<tr>'
//         + '<td style="padding:7px 12px;border-bottom:1px solid #E2E8F0;font-size:11px;color:#374151;' + F + '">' + typeLabel + '</td>'
//         + '<td style="padding:7px 8px;border-bottom:1px solid #E2E8F0;font-size:11px;color:#374151;">' + x.orgId + '</td>'
//         + '<td style="padding:7px 8px;border-bottom:1px solid #E2E8F0;font-size:11px;color:#374151;">' + fmtDate(x.subTs) + '</td>'
//         + '<td style="padding:7px 12px;border-bottom:1px solid #E2E8F0;background:' + bg + ';">'
//         + '<span style="color:#fff;font-weight:700;font-size:11px;' + F + '">' + label + '</span></td>'
//         + '</tr>';
//     }
//     verifHtml += '</table>';
//   }

//   // ── Assemble email ────────────────────────────────────────────
//   return '<!DOCTYPE html><html><head><meta charset="UTF-8"></head>'
//     + '<body style="margin:0;padding:20px 0;background:#E8ECF0;' + F + '">'
//     + '<table width="100%" cellpadding="0" cellspacing="0" border="0" style="background:#E8ECF0;">'
//     + '<tr><td align="center">'
//     + '<table width="700" cellpadding="0" cellspacing="0" border="0" style="max-width:700px;background:#ffffff;border-radius:6px;overflow:hidden;border:1px solid #D1D5DB;">'

//     // ── Header ──
//     + '<tr><td style="background:#0A2443;padding:0;">'
//     + '<table width="100%" cellpadding="0" cellspacing="0" border="0">'
//     + '<tr><td style="background:#1D4ED8;height:5px;font-size:0;">&nbsp;</td></tr>'
//     + '<tr><td style="padding:20px 28px 16px 28px;">'
//     + '<div style="color:#fff;font-size:22px;font-weight:700;letter-spacing:0.02em;' + F + '">' + team.name + '</div>'
//     + '<div style="color:#93C5FD;font-size:12px;margin-top:5px;' + F + '">Weekly Team Report &nbsp;&#183;&nbsp; <strong>LW:</strong> ' + fmtDate(lwStart) + '&ndash;' + fmtDate(lwEnd) + ' &nbsp;&#183;&nbsp; <strong>TW:</strong> ' + fmtDate(twStart) + '&ndash;' + fmtDate(twEnd) + '</div>'
//     + '<div style="color:#93C5FD;font-size:11px;margin-top:3px;' + F + '">TL: <strong style="color:#fff;">' + team.tlName + '</strong>'
//     + (team.baTlName ? ' <span style="color:#6B8DB0;">(PM)</span> &nbsp;&#183;&nbsp; <strong style="color:#fff;">' + team.baTlName + '</strong> <span style="color:#6B8DB0;">(BA)</span>' : '')
//     + '</div></td></tr></table></td></tr>'

//     // ── Health Score + Stat Boxes ──
//     + '<tr><td style="background:#F8FAFC;border-bottom:2px solid #E2E8F0;padding:0;">'
//     + '<table width="100%" cellpadding="0" cellspacing="0" border="0">'
//     + '<tr>'
//     // Health Score box
//     + '<td width="22%" style="padding:16px 8px;text-align:center;border-right:1px solid #E2E8F0;">'
//     + '<div style="font-size:9px;color:#6B7280;font-weight:700;text-transform:uppercase;letter-spacing:0.08em;' + F + '">Team Health</div>'
//     + '<div style="font-size:32px;font-weight:700;color:' + ths.gradeColor + ';line-height:1;margin-top:4px;' + F + '">' + ths.grade + '&nbsp;' + ths.score + '</div>'
//     + '<div style="font-size:10px;font-weight:600;color:' + ths.gradeColor + ';margin-top:3px;' + F + '">' + ths.gradeLabel + '</div>'
//     + '</td>'
//     // LW%
//     + '<td width="19%" style="padding:16px 8px;text-align:center;border-right:1px solid #E2E8F0;">'
//     + '<div style="font-size:9px;color:#6B7280;font-weight:700;text-transform:uppercase;letter-spacing:0.08em;' + F + '">Last Week</div>'
//     + '<div style="font-size:30px;font-weight:700;color:' + complianceColor(ckd.teamLwPct) + ';line-height:1;margin-top:4px;' + F + '">' + ckd.teamLwPct + '%</div>'
//     + '<div style="font-size:9px;color:#9CA3AF;margin-top:3px;' + F + '">compliance</div>'
//     + '</td>'
//     // TW%
//     + '<td width="19%" style="padding:16px 8px;text-align:center;border-right:1px solid #E2E8F0;">'
//     + '<div style="font-size:9px;color:#6B7280;font-weight:700;text-transform:uppercase;letter-spacing:0.08em;' + F + '">This Week</div>'
//     + '<div style="font-size:30px;font-weight:700;color:' + complianceColor(ckd.teamTwPct) + ';line-height:1;margin-top:4px;' + F + '">' + ckd.teamTwPct + '%</div>'
//     + '<div style="font-size:9px;color:#9CA3AF;margin-top:3px;' + F + '">compliance</div>'
//     + '</td>'
//     // 4-week avg
//     + '<td width="19%" style="padding:16px 8px;text-align:center;border-right:1px solid #E2E8F0;">'
//     + '<div style="font-size:9px;color:#6B7280;font-weight:700;text-transform:uppercase;letter-spacing:0.08em;' + F + '">4-Week Avg</div>'
//     + '<div style="font-size:30px;font-weight:700;color:' + complianceColor(ckd.team4wAvg) + ';line-height:1;margin-top:4px;' + F + '">' + ckd.team4wAvg + '%</div>'
//     + '<div style="font-size:9px;color:#9CA3AF;margin-top:3px;' + F + '">rolling</div>'
//     + '</td>'
//     // WoW trend
//     + '<td width="21%" style="padding:16px 8px;text-align:center;">'
//     + '<div style="font-size:9px;color:#6B7280;font-weight:700;text-transform:uppercase;letter-spacing:0.08em;' + F + '">4-Week Trend</div>'
//     + '<div style="font-size:11px;margin-top:6px;' + F + '">' + sparkHtml + '</div>'
//     + '<div style="font-size:9px;color:#9CA3AF;margin-top:4px;' + F + '">W4 &rarr; W1</div>'
//     + '</td>'
//     + '</tr></table></td></tr>'

//     // ── Body ──
//     + '<tr><td style="padding:22px 28px;">'

//     + sectionHead('DAILY CHECKDOWN COMPLIANCE')
//     + grid
//     + (team.srBk ? '<p style="margin:5px 0 0 0;font-size:9px;color:#6B7280;font-style:italic;' + F + '">>> Sr. BK excluded: ' + team.srBk + ' &mdash; separate SRBK workflow.</p>' : '')

//     + sectionHead('4-WEEK COMPLIANCE TREND  (W4 = oldest &nbsp;&rarr;&nbsp; W1 = last week)')
//     + trendTable

//     + sectionHead('1:1 CONSISTENCY &mdash; LAST 4 WEEKS')
//     + consistencyHtml

//     + flagsHtml
//     + brightHtml
//     + verifHtml
//     + oooHtml
//     + ticketsHtml

//     // TW Warning banner — shown when TW drops 10pp+ below 4-week avg
//     + (function() {
//         var drop = ckd.team4wAvg - ckd.teamTwPct;
//         if (drop < 10) return '';
//         return '<table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:16px;">'
//           + '<tr><td style="background:#FEF3C7;border-left:4px solid #D97706;padding:12px 16px;">'
//           + '<div style="font-size:11px;' + F + '"><strong style="color:#92400E;">\u26a0\ufe0f THIS WEEK\'S COMPLIANCE (' + ckd.teamTwPct + '%) IS ' + drop + 'pp BELOW YOUR 4-WEEK AVERAGE (' + ckd.team4wAvg + '%)</strong><br>'
//           + '<span style="color:#78350F;">Your team health score reflects your 4-week history, which remains strong. This week\'s result enters the rolling average next Friday \u2014 finishing the week strong will protect that score.</span></div>'
//           + '</td></tr></table>';
//       })()

//     // What's Expected
//     + '<table width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:22px;">'
//     + '<tr><td style="background:#EFF6FF;border-left:4px solid #1D4ED8;padding:12px 16px;">'
//     + '<div style="font-size:12px;' + F + '"><strong style="color:#0A2443;">WHAT\'S EXPECTED</strong><br>'
//     + '<span style="color:#374151;">Daily checkdowns by end of shift every working day. 1:1s completed weekly. Maintenance launch acknowledgments within 7 calendar days (1 week). BizSolDetach responses within 48 business hours.</span></div>'
//     + '</td></tr></table>'

//     + '</td></tr>'

//     // Footer
//     + '<tr><td style="background:#F8FAFC;padding:12px 28px;border-top:1px solid #E2E8F0;">'
//     + '<p style="margin:0;font-size:10px;color:#9CA3AF;' + F + '">Friday Ops Scan &nbsp;&#183;&nbsp; HousecallPro INHA Maintenance Bookkeeping &nbsp;&#183;&nbsp; Judy Gingerich, Manager of Bookkeeping</p>'
//     + '</td></tr>'

//     + '</table></td></tr></table></body></html>';
// }


// function createGmailDrafts(data, ranges) {
//   const { lwStart, lwEnd } = ranges;
//   const weekLabel = fmtDate(lwStart) + '–' + fmtDate(lwEnd);
//   const autoSend = CONFIG.AUTO_SEND_EMAILS === true;
//   let sent = 0, drafted = 0;

//   for (const key of ['BUDGET_BEAVERS', 'SCARLET_LEDGERS', 'RED_DEBT', 'VARIANCE_VIGILANTES']) {
//     const team = CONFIG.TEAMS[key];
//     const subject = 'Weekly Team Report — ' + team.name + ' (Week of ' + weekLabel + ')';
//     const opts = { htmlBody: buildEmail(key, data, ranges), cc: team.ccEmail || '', bcc: 'morgan.knox@housecallpro.com,steve.hyre@housecallpro.com', name: 'Judy Gingerich' };

//     if (autoSend) {
//       try {
//         GmailApp.sendEmail(team.tlEmail, subject, '', opts);
//         sent++;
//         Logger.log('Email sent to ' + team.tlEmail);
//       } catch(e) {
//         Logger.log('Send failed for ' + team.name + ': ' + e.message + ' — falling back to draft');
//         GmailApp.createDraft(team.tlEmail, subject, '', opts);
//         drafted++;
//       }
//     } else {
//       GmailApp.createDraft(team.tlEmail, subject, '', opts);
//       drafted++;
//     }
//   }

//   Logger.log('Emails: ' + sent + ' sent, ' + drafted + ' drafted (AUTO_SEND_EMAILS=' + autoSend + ')');
// }


// // ── ARCHIVE ───────────────────────────────────────────────────

// // ── Build snapshot from existing team tabs (fallback when storeWeeklySnapshot_ didn't run) ──
// // Reads the formatted values written by the scan — reliable because we know exactly what we wrote
// function buildSnapFromTabs_(wb) {
//   const snap = {
//     weekOf:      new Date().toLocaleDateString(),
//     teams:       {},
//     mgrScore:    '',
//     oneOnOnePct: '',
//     verifRate:   '',
//     critFlags:   0,
//     techTickets: '',
//   };

//   const teamKeyMap = {
//     'BUDGET_BEAVERS':      'Budget Beavers',
//     'SCARLET_LEDGERS':     'Scarlet Ledgers',
//     'RED_DEBT':            'Red Debt Redemption',
//     'VARIANCE_VIGILANTES': 'Variance Vigilantes',
//   };

//   for (const [key, tabName] of Object.entries(teamKeyMap)) {
//     try {
//       const ts = wb.getSheetByName(tabName);
//       if (!ts) { snap.teams[key] = { lwPct: '', twPct: '', score: '' }; continue; }

//       // Scan the first 40 rows looking for % values and grade+score patterns
//       const vals = ts.getRange(1, 1, 40, 14).getValues();
//       let lwPct = null, twPct = null, score = null, critBks = 0;

//       for (let i = 0; i < vals.length; i++) {
//         for (let j = 0; j < vals[i].length; j++) {
//           const v = String(vals[i][j]).trim();
//           // % pattern — pick up first two distinct % values (LW then TW)
//           const pctMatch = v.match(/^(\d{1,3})%$/);
//           if (pctMatch) {
//             const n = parseInt(pctMatch[1]);
//             if (n >= 0 && n <= 100) {
//               if (lwPct === null) lwPct = n;
//               else if (twPct === null && n !== lwPct) twPct = n;
//             }
//           }
//           // Grade+score pattern: "A 94" or "B 82" etc
//           const gradeMatch = v.match(/^([ABCD])\s+(\d{1,3})$/);
//           if (gradeMatch && score === null) score = parseInt(gradeMatch[2]);
//           // Count ✗ compliance markers as critical flags (0%)
//           if (v === '✗' || v === '0%') critBks++;
//         }
//       }

//       snap.teams[key] = {
//         lwPct:  lwPct !== null ? lwPct : '',
//         twPct:  twPct !== null ? twPct : '',
//         score:  score !== null ? score : '',
//       };
//       snap.critFlags += critBks > 5 ? Math.floor(critBks / 5) : 0; // rough estimate

//     } catch(e) {
//       Logger.log('buildSnapFromTabs_ error for ' + tabName + ': ' + e.message);
//       snap.teams[key] = { lwPct: '', twPct: '', score: '' };
//     }
//   }

//   // Try manager score from Summary Dashboard
//   try {
//     const sd = wb.getSheetByName('Summary Dashboard');
//     if (sd) {
//       const sdVals = sd.getRange(1, 1, 30, 12).getValues();
//       for (let i = 0; i < sdVals.length; i++) {
//         for (let j = 0; j < sdVals[i].length; j++) {
//           const v = String(sdVals[i][j]).trim();
//           const gm = v.match(/^([ABCD])\s+(\d{1,3})$/);
//           if (gm && snap.mgrScore === '') { snap.mgrScore = parseInt(gm[2]); break; }
//         }
//         if (snap.mgrScore !== '') break;
//       }
//     }
//   } catch(e) { Logger.log('buildSnapFromTabs_ summary error: ' + e.message); }

//   Logger.log('buildSnapFromTabs_ result: ' + JSON.stringify(snap).substring(0, 300));
//   return snap;
// }

// // ── Read Overrides from Weekly Input tab ────────────────────
// // Returns object with TL OOOs, BK OOOs, and Judy-covered items
// function readOverrides_(input) {
//   // Section 5 has 3 parts:
//   //   Part A: read-only callout display (skipped here)
//   //   Part B: BK / TL Name + PTO Date(s) + Reason — planned PTO from Deputy
//   //   Part C: TL Name + Reason + Judy Covered? + Adjust Score?
//   const result = { tlOoo: [], bkOoo: [], judyCovered: [], bkPtoDates: {}, raw: [] };
//   try {
//     const vals = input.getDataRange().getValues();
//     let inSection5 = false;
//     let inPartB    = false;
//     let inPartC    = false;

//     for (let i = 0; i < vals.length; i++) {
//       const col0   = String(vals[i][0] || '').trim();
//       const col0Up = col0.toUpperCase();

//       if (col0Up.includes('SECTION 5') || col0Up.includes('OOO & PTO')) { inSection5 = true; continue; }
//       if (!inSection5) continue;

//       if (col0Up === 'BK / TL NAME') { inPartB = true; inPartC = false; continue; }
//       if (col0Up === 'TL NAME')      { inPartC = true; inPartB = false; continue; }

//       // Skip instruction/header/legend rows
//       if (col0Up.includes('PART A') || col0Up.includes('PART B') || col0Up.includes('PART C') ||
//           col0Up === 'TEAM MEMBER' || col0Up.includes('NO UNPLANNED')) continue;

//       if (!col0) continue;

//       // ── Part B: planned PTO from Deputy ──────────────────────
//       if (inPartB) {
//         const person  = col0;
//         const dateStr = String(vals[i][1] || '').trim();
//         const reason  = String(vals[i][2] || '').trim();
//         if (!dateStr) continue;

//         const year = new Date().getFullYear();
//         const parsedDates = [];

//         function parseD(s) {
//           s = s.trim().replace(/-/g, '/');
//           var parts = s.split('/');
//           if (parts.length < 2) return null;
//           var d = new Date(year, parseInt(parts[0]) - 1, parseInt(parts[1]));
//           return isNaN(d.getTime()) ? null : d;
//         }

//         // Range like "3/17-3/21" or "3/17 - 3/21"
//         var rangeParts = dateStr.match(/^(\d{1,2}\/\d{1,2})\s*-\s*(\d{1,2}\/\d{1,2})$/);
//         if (rangeParts) {
//           var startD = parseD(rangeParts[1]);
//           var endD   = parseD(rangeParts[2]);
//           if (startD && endD) {
//             var cur = new Date(startD);
//             while (cur <= endD) {
//               if (cur.getDay() !== 0 && cur.getDay() !== 6) parsedDates.push(dk(cur));
//               cur.setDate(cur.getDate() + 1);
//             }
//           }
//         } else {
//           // Comma-separated: "3/17" or "3/17, 3/18, 3/19"
//           dateStr.split(',').forEach(function(part) {
//             var d = parseD(part);
//             if (d && d.getDay() !== 0 && d.getDay() !== 6) parsedDates.push(dk(d));
//           });
//         }

//         if (parsedDates.length > 0) {
//           if (!result.bkPtoDates[person]) result.bkPtoDates[person] = [];
//           parsedDates.forEach(function(d) {
//             if (!result.bkPtoDates[person].includes(d)) result.bkPtoDates[person].push(d);
//           });
//           result.bkOoo.push({ bk: person, reason: reason || 'Planned PTO', daysOoo: parsedDates.length, oooDates: parsedDates });
//           Logger.log('Part B PTO: ' + person + ' dates=' + parsedDates.join(', '));
//         }
//       }

//       // ── Part C: TL context ────────────────────────────────────
//       if (inPartC) {
//         var tl     = col0;
//         var reason = String(vals[i][1] || '').trim();
//         var judy   = String(vals[i][2] || '').trim().toUpperCase();
//         var adjust = String(vals[i][3] || '').trim().toUpperCase();
//         result.raw.push({ tl: tl, reason: reason, judy: judy, adjust: adjust });
//         result.tlOoo.push({
//           tl:          tl,
//           reason:      reason,
//           daysOoo:     5,
//           judyCovered: judy === 'YES' || judy === 'Y',
//           adjustScore: adjust === 'YES' || adjust === 'Y',
//         });
//         if (judy === 'YES' || judy === 'Y') {
//           result.judyCovered.push({ who: tl, type: 'TL OOO', reason: reason });
//         }
//         Logger.log('Part C TL: ' + tl + ' adjust=' + adjust);
//       }
//     }
//     Logger.log('readOverrides_: ' + result.tlOoo.length + ' TL, ' +
//       Object.keys(result.bkPtoDates).length + ' BK PTO people, ' +
//       result.judyCovered.length + ' covered');
//   } catch(e) {
//     Logger.log('readOverrides_ error: ' + e.message);
//   }
//   return result;
// }


// // ── Archive Log Column Map (v4) ──────────────────────────────
// // One row per week. Metrics stored at scan time, written at submit time.
// // Columns:
// //  1  Week Of            2  Submitted At        3  BB LW%
// //  4  BB TW%             5  BB Score            6  SL LW%
// //  7  SL TW%             8  SL Score            9  RDR LW%
// // 10  RDR TW%           11  RDR Score          12  VV LW%
// // 13  VV TW%            14  VV Score           15  Manager Score
// // 16  1:1 Coverage%     17  Verif Rate%        18  Critical Flags
// // 19  Tech Tickets      20  Accomplishments    21  Notes
// // 22  BB AI Insights    23  SL AI Insights     24  RDR AI Insights
// // 25  VV AI Insights    (Phase 3 — blank until AI enabled)

// const ARCHIVE_HEADERS = [
//   'Week Of', 'Submitted At',
//   'BB LW%', 'BB TW%', 'BB Score',
//   'SL LW%', 'SL TW%', 'SL Score',
//   'RDR LW%', 'RDR TW%', 'RDR Score',
//   'VV LW%', 'VV TW%', 'VV Score',
//   'Mgr Score', '1:1 Coverage%', 'Verif Rate%', 'Critical Flags', 'Tech Tickets',
//   'Accomplishments', 'Notes',
//   'BB AI Insights', 'SL AI Insights', 'RDR AI Insights', 'VV AI Insights',
// ];

// function ensureArchiveHeaders_(archive) {
//   const firstCell = String(archive.getRange(1, 1).getValue());
//   // Rebuild header if blank, old v3 format, or wrong v4 format
//   const needsHeader = !firstCell || firstCell.includes('Dustin-BK CDs') ||
//                       firstCell.includes('Week Archived') || firstCell === 'Archive Log — auto-populated on Submit';
//   if (needsHeader) {
//     archive.clearContents();
//     archive.clearFormats();
//     const hdrRange = archive.getRange(1, 1, 1, ARCHIVE_HEADERS.length);
//     hdrRange.setValues([ARCHIVE_HEADERS]);
//     hdrRange.setBackground('#0A2443').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(10);
//     archive.setFrozenRows(1);
//     ARCHIVE_HEADERS.forEach((_, i) => archive.setColumnWidth(i + 1, i >= 19 ? 200 : 80));
//     SpreadsheetApp.flush();
//     Logger.log('Archive Log headers rebuilt');
//   }
// }

// // Called at end of every scan — stores key metrics in Script Properties
// // so they survive until Submit is clicked (could be Monday)
// function storeWeeklySnapshot_(data, ranges) {
//   try {
//     const teamKeys = ['BUDGET_BEAVERS', 'SCARLET_LEDGERS', 'RED_DEBT', 'VARIANCE_VIGILANTES'];
//     const snap = {
//       weekOf:      ranges.lwStart ? new Date(ranges.lwStart).toLocaleDateString() : new Date().toLocaleDateString(),
//       teams:       {},
//       mgrScore:    data.managerScore ? data.managerScore.score : '',
//       oneOnOnePct: '',
//       verifRate:   '',
//       critFlags:   0,
//       techTickets: data.techTickets ? data.techTickets.length : 0,
//     };

//     // Per-team metrics
//     teamKeys.forEach(function(key) {
//       const ckd = data.checkdowns[key];
//       const ths = computeTeamHealthScore(key, data);
//       snap.teams[key] = {
//         lwPct:  ckd ? ckd.teamLwPct : '',
//         twPct:  ckd ? ckd.teamTwPct : '',
//         score:  ths ? ths.score : '',
//       };
//       // Count critical flags (0%/0% BKs)
//       if (ckd) {
//         Object.values(ckd.bks).forEach(function(b) {
//           if (b.lwPct === 0 && b.twPct === 0) snap.critFlags++;
//         });
//       }
//     });

//     // 1:1 coverage % — BKs who received a 1:1 this period / total BKs
//     var totalBks = 0, coveredBks = 0;
//     teamKeys.forEach(function(key) {
//       var team = CONFIG.TEAMS[key];
//       var allMembers = team.bks.concat(team.srBk ? [team.srBk] : []);
//       totalBks += allMembers.length;
//       if (data.oneOnOnes && data.oneOnOnes.bk1on1Coverage) {
//         allMembers.forEach(function(bk) {
//           if (data.oneOnOnes.bk1on1Coverage[bk]) coveredBks++;
//         });
//       }
//     });
//     snap.oneOnOnePct = totalBks > 0 ? Math.round((coveredBks / totalBks) * 100) : '';

//     // Verification rate — responded / total items across all types
//     if (data.tlVerification) {
//       var allItems = [].concat(
//         data.tlVerification.bizsolItems || [],
//         data.tlVerification.historicalItems || [],
//         data.tlVerification.reassignItems || [],
//         data.tlVerification.acctSupportItems || []
//       );
//       if (allItems.length > 0) {
//         var responded = allItems.filter(function(x) { return x.responded || x.acked || x.claimed; }).length;
//         snap.verifRate = Math.round((responded / allItems.length) * 100);
//       } else {
//         snap.verifRate = 100; // no items = full marks
//       }
//     }

//     PropertiesService.getScriptProperties().setProperty('WEEKLY_SNAPSHOT', JSON.stringify(snap));
//     Logger.log('Weekly snapshot stored: ' + JSON.stringify(snap).substring(0, 200));
//   } catch(e) {
//     Logger.log('storeWeeklySnapshot_ error: ' + e.message);
//   }
// }

// function archiveWeeklyInput() {
//   try {
//     const wb      = SpreadsheetApp.getActiveSpreadsheet();
//     const input   = wb.getSheetByName('Weekly Input');
//     if (!input) throw new Error('Weekly Input tab not found');

//     let archive = wb.getSheetByName('Archive Log');
//     if (!archive) archive = wb.insertSheet('Archive Log');
//     ensureArchiveHeaders_(archive);

//     // Clean up any incomplete rows (e.g. from a previously failed Submit)
//     // A valid data row has at least 5 columns populated. Rows with fewer are stale partials.
//     const lastRow = archive.getLastRow();
//     if (lastRow > 1) {
//       const existing = archive.getRange(2, 1, lastRow - 1, 25).getValues();
//       for (let i = existing.length - 1; i >= 0; i--) {
//         const filledCols = existing[i].filter(function(v) { return v !== '' && v !== null; }).length;
//         if (filledCols < 5) {
//           archive.deleteRow(i + 2); // +2 because header is row 1 and array is 0-indexed
//           Logger.log('Removed incomplete archive row at row ' + (i + 2));
//         }
//       }
//       SpreadsheetApp.flush();
//     }

//     // Read overrides first — they affect scores before archiving
//     const overrides = readOverrides_(input);
//     Logger.log('Overrides found: ' + overrides.raw.length + ' entries');

//     // Pull stored snapshot from scan time
//     // If no snapshot exists (script was updated after scan ran), read directly from team tabs
//     const snapRaw = PropertiesService.getScriptProperties().getProperty('WEEKLY_SNAPSHOT');
//     let snap = snapRaw ? JSON.parse(snapRaw) : null;

//     if (!snap) {
//       Logger.log('No stored snapshot — building from team tabs (fallback mode)');
//       snap = buildSnapFromTabs_(wb);
//     }

//     // Pull accomplishments and notes from Weekly Input tab
//     const inputVals = input.getDataRange().getValues();
//     let accomplishments = '';
//     let notes = '';
//     inputVals.forEach(function(row) {
//       const label = String(row[0] || '').trim();
//       const val   = String(row[1] || row[2] || '').trim();
//       if (label.toLowerCase().includes('accomplishment') && val) accomplishments = val.substring(0, 1000);
//       if (label.toLowerCase().includes('notes') && val) notes = val.substring(0, 500);
//     });

//     // Append override context to accomplishments and notes
//     if (overrides.judyCovered.length > 0) {
//       const coveredList = overrides.judyCovered.map(function(x) {
//         return x.who + (x.reason ? ' (' + x.reason + ')' : '');
//       }).join('; ');
//       accomplishments = (accomplishments ? accomplishments + ' | ' : '') + 'Coverage: ' + coveredList;
//     }
//     if (overrides.tlOoo.length > 0 || overrides.bkOoo.length > 0) {
//       const oooList = overrides.tlOoo.concat(overrides.bkOoo).map(function(x) {
//         const daysStr = x.daysOoo ? ' (' + x.daysOoo + ' day' + (x.daysOoo === 1 ? '' : 's') + ' OOO)' : '';
//         return (x.tl || x.bk) + daysStr + (x.reason ? ' — ' + x.reason : ' (OOO)');
//       }).join('; ');
//       notes = (notes ? notes + ' | ' : '') + 'OOO/Override: ' + oooList;
//     }

//     // Apply BK OOO days to compliance scores in snapshot
//     // For each BK OOO, reduce their team's LW compliance by proportional days
//     // e.g. 1 BK out 2 days in a 5-BK team with 5-day week: 2 fewer slots out of 25 total
//     if (snap && snap.teams && overrides.bkOoo.length > 0) {
//       overrides.bkOoo.forEach(function(ov) {
//         if (!ov.daysOoo || ov.daysOoo <= 0) return;
//         Object.keys(snap.teams).forEach(function(key) {
//           const team = CONFIG.TEAMS[key];
//           if (!team || !team.bks.some(function(b) { return norm(b) === norm(ov.bk); })) return;
//           const t = snap.teams[key];
//           // Recalculate LW% excluding OOO days from denominator
//           // Current LW% is stored. We can approximate the adjustment:
//           // If a BK was out N days, the team had (5 * numBks - N) actual available slots
//           // The compliance score = hits / available_slots
//           // We bump up the stored LW% by proportional credit for the OOO days
//           if (typeof t.lwPct === 'number') {
//             const numBks = team.bks.length;
//             const weekDays = 5; // standard working days in LW
//             const totalSlots = numBks * weekDays;
//             const oooSlots = ov.daysOoo; // slots that should be excluded
//             const adjustedDenom = totalSlots - oooSlots;
//             if (adjustedDenom > 0 && t.lwPct < 100) {
//               // Scale up: the BK's OOO days were misses; remove them from denominator
//               const currentHits = Math.round((t.lwPct / 100) * totalSlots);
//               const adjustedPct = Math.min(100, Math.round((currentHits / adjustedDenom) * 100));
//               Logger.log('BK OOO adjustment: ' + ov.bk + ' (' + ov.daysOoo + ' days) team ' + key + ' LW% ' + t.lwPct + '% -> ' + adjustedPct + '%');
//               t.lwPct = adjustedPct;
//               t.bkOooAdjusted = true;
//             }
//           }
//         });
//       });
//       // Recalculate team scores with adjusted LW%
//       if (snap.mgrScore !== undefined) {
//         const teamScores = Object.values(snap.teams).map(function(t) { return typeof t.score === 'number' ? t.score : 0; });
//         snap.mgrScore = Math.min(100, Math.round(teamScores.reduce(function(a,b){return a+b;},0) / teamScores.length));
//       }
//     }

//     // Adjust 1:1 consistency score for TL OOOs where Adjust Score = Yes
//     const tlOooToAdjust = overrides.tlOoo.filter(function(ov) { return ov.adjustScore; });
//     if (snap && snap.teams && tlOooToAdjust.length > 0) {
//       tlOooToAdjust.forEach(function(ov) {
//         Object.keys(snap.teams).forEach(function(key) {
//           const team = CONFIG.TEAMS[key];
//           if (!team) return;
//           if (norm(team.tlName) !== norm(ov.tl) && norm(team.baTlName || '') !== norm(ov.tl)) return;
//           const t = snap.teams[key];
//           if (typeof t.score === 'number' && t.score < 100) {
//             // 1:1 consistency = 30% of score. Full credit restores up to 30 points.
//             t.score = Math.min(100, t.score + 30);
//             t.oooAdjusted = true;
//             Logger.log('Score adjusted for TL OOO (' + ov.tl + ') team ' + key + ': ' + t.score);
//           }
//         });
//       });
//       // Recalculate manager score from adjusted team scores
//       const teamScores = Object.values(snap.teams).map(function(t) { return typeof t.score === 'number' ? t.score : 0; });
//       snap.mgrScore = Math.min(100, Math.round(teamScores.reduce(function(a,b){return a+b;},0) / teamScores.length));
//       Logger.log('Manager score recalculated after OOO adjustments: ' + snap.mgrScore);
//     }

//     // Build the archive row
//     const now = new Date();
//     const teamKeys = ['BUDGET_BEAVERS', 'SCARLET_LEDGERS', 'RED_DEBT', 'VARIANCE_VIGILANTES'];
//     const row = [
//       snap ? snap.weekOf : now.toLocaleDateString(),   // Week Of
//       now.toLocaleString(),                             // Submitted At
//     ];

//     // Per-team: LW%, TW%, Score
//     teamKeys.forEach(function(key) {
//       const t = snap && snap.teams && snap.teams[key];
//       row.push(t ? t.lwPct  : '');
//       row.push(t ? t.twPct  : '');
//       row.push(t ? t.score  : '');
//     });

//     // Summary metrics
//     row.push(snap ? snap.mgrScore    : '');  // Manager Score
//     row.push(snap ? snap.oneOnOnePct : '');  // 1:1 Coverage%
//     row.push(snap ? snap.verifRate   : '');  // Verif Rate%
//     row.push(snap ? snap.critFlags   : '');  // Critical Flags
//     row.push(snap ? snap.techTickets : '');  // Tech Tickets
//     row.push(accomplishments);               // Accomplishments
//     row.push(notes);                         // Notes
//     row.push('', '', '', '');               // AI Insights (Phase 3 — blank)

//     // Write row
//     const nextRow = archive.getLastRow() + 1;
//     const dataRange = archive.getRange(nextRow, 1, 1, row.length);
//     dataRange.setValues([row]);

//     // Color code compliance columns
//     const complianceCols = [3, 4, 6, 7, 9, 10, 12, 13]; // LW% and TW% cols
//     complianceCols.forEach(function(c) {
//       const val = row[c - 1];
//       if (typeof val === 'number') {
//         const bg = val >= 90 ? '#BBF7D0' : val >= 70 ? '#FDE68A' : '#FECACA';
//         archive.getRange(nextRow, c).setBackground(bg);
//       }
//     });

//     // Score columns — bold
//     [5, 8, 11, 14, 15].forEach(function(c) {
//       archive.getRange(nextRow, c).setFontWeight('bold');
//     });

//     // Alternating row shading
//     if (nextRow % 2 === 0) archive.getRange(nextRow, 1, 1, row.length).setBackground('#F8FAFC');

//     SpreadsheetApp.flush();
//     Logger.log('Archive row written at row ' + nextRow);
//     return true;

//   } catch(e) {
//     Logger.log('archiveWeeklyInput error: ' + e.message);
//     Logger.log('Archive Error: Could not archive: ' + e.message);
//     return false;
//   }
// }


// // ── MAIN RUNNER ───────────────────────────────────────────────

// // ── CLEAR TABS — run this BEFORE running the scan ────────────────────────────
// // Deletes all output tabs so the scan writes to fresh sheets with no merge history.
// // Keeping this as a separate step (not inside runFridayScan) is intentional —
// // it gives Google Sheets time to fully process deletions before writing begins.
// function clearTabsBeforeScan() {
// const ui = getUiSafe_();
//   const wb = SpreadsheetApp.getActiveSpreadsheet();
//   const KEEP = ['Archive Log', 'Dashboard', 'Deputy PTO'];
//   const toDelete = wb.getSheets().filter(s => !KEEP.includes(s.getName()));

//   if (toDelete.length === 0) {
//     ui.alert('✅ Already clear', 'No output tabs found — ready to run scan.', ui.ButtonSet.OK);
//     return;
//   }

//   // Always keep at least one sheet
//   if (toDelete.length === wb.getSheets().length) {
//     wb.insertSheet('_placeholder_');
//     SpreadsheetApp.flush();
//   }

//   let deleted = 0;
//   toDelete.forEach(s => {
//     try { wb.deleteSheet(s); deleted++; } catch(e) { Logger.log('Could not delete: ' + s.getName()); }
//   });
//   // Critical: flush + sleep ensures Google Sheets fully commits all deletions
//   // before the scan starts writing. Without this, merge conflicts can occur.
//   SpreadsheetApp.flush();
//   Utilities.sleep(2000);

//   ui.alert(
//     '✅ Tabs Cleared',
//     deleted + ' tab(s) deleted.\n\nNow click  ▶ Run Friday Scan Now',
//     ui.ButtonSet.OK
//   );
// }

// // ══════════════════════════════════════════════════════════════
// // PHASE 3 — AI 1:1 ANALYSIS (Claude Haiku via Anthropic API)
// // ══════════════════════════════════════════════════════════════
// // Setup (one-time): Apps Script → ⚙ Project Settings → Script Properties
// //   Add: ANTHROPIC_API_KEY = your key (from console.anthropic.com/settings/keys)
// //   Cost: ~$0.001 per scan. Personal account — company SSO does not work.
// // The scan completes fully whether or not AI analysis runs.
// // ══════════════════════════════════════════════════════════════

// function getAnthropicKey_() {
//   try { return PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY') || null; }
//   catch(e) { return null; }
// }

// function callClaude_(prompt, systemPrompt) {
//   const apiKey = getAnthropicKey_();
//   if (!apiKey) return null;
//   try {
//     const options = {
//       method: 'post',
//       contentType: 'application/json',
//       headers: { 'x-api-key': apiKey, 'anthropic-version': '2023-06-01' },
//       payload: JSON.stringify({
//         model: 'claude-haiku-4-5',
//         max_tokens: 400,
//         system: systemPrompt,
//         messages: [{ role: 'user', content: prompt }],
//       }),
//       muteHttpExceptions: true,
//       // Apps Script has no native HTTP timeout — we track elapsed time manually
//     };
//     const t = Date.now();
//     const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', options);
//     Logger.log('AI call: ' + (Date.now() - t) + 'ms');
//     const json = JSON.parse(res.getContentText());
//     return (json.content && json.content[0]) ? json.content[0].text.trim() : null;
//   } catch(e) {
//     Logger.log('AI error: ' + e.message);
//     return null;
//   }
// }


// // ── AI INPUT SUMMARY TAB ─────────────────────────────────────
// // Writes a compact plain-text summary of this week's scan data
// // to the "AI Input" tab. Judy shares this with Claude in the
// // Friday Ops Scan conversation to generate rich insights without
// // needing an API key or risking script timeouts.
// //
// // What Claude does with it:
// //   - Identifies risk patterns across teams
// //   - Generates coaching talking points for each TL
// //   - Surfaces cross-team themes from 1:1 content
// //   - Writes narrative summaries for the Weekly Input

// function writeAiInputSummary_(wb, data, ranges) {
//   try {
//     var sheetName = 'AI Input';
//     var sheet = wb.getSheetByName(sheetName);
//     if (!sheet) sheet = wb.insertSheet(sheetName);
//     sheet.clearContents();
// sheet.clearFormats();
// sheet.setTabColor('#6366F1');

//     var C = CONFIG.C;
//     var r = 1;

//     function hdr(label) {
//       sheet.getRange(r, 1, 1, 4).merge()
//         .setValue(label).setBackground(C.NAVY).setFontColor('#FFFFFF')
//         .setFontWeight('bold').setFontSize(10);
//       r++;
//     }
//     function row2(label, val) {
//       sheet.getRange(r, 1).setValue(label).setFontWeight('bold').setFontSize(9).setBackground('#F1F5F9');
//       sheet.getRange(r, 2, 1, 3).merge().setValue(val || '—').setFontSize(9).setWrap(true);
//       r++;
//     }
//     function gap() { r++; }

//     // ── Header ──
//     sheet.getRange(r, 1, 1, 4).merge()
//       .setValue('FRIDAY OPS SCAN — AI INPUT SUMMARY  |  Week of ' + fmtDate(ranges.lwStart) + ' – ' + fmtDate(ranges.lwEnd))
//       .setBackground('#312E81').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(12);
//     r++; r++;

//     row2('Instructions for Claude',
//       'This tab contains structured scan data. ' +
//       'For each team: identify risk signals, coaching opportunities, bright spots. ' +
//       'Surface cross-team themes. ' +
//       'Generate talking points for the Monday meeting with Steve/Morgan. ' +
//       'Flag any BKs needing immediate attention.');
//     gap();

//     // ── Team compliance summary ──
//     var teamKeys = Object.keys(CONFIG.TEAMS);
//     hdr('CHECKDOWN COMPLIANCE');
//     row2('Period', 'LW = ' + fmtDate(ranges.lwStart) + '–' + fmtDate(ranges.lwEnd) +
//          '  |  TW = ' + fmtDate(ranges.twStart) + '–' + fmtDate(ranges.twEnd));

//     teamKeys.forEach(function(key) {
//       var ckd  = data.checkdowns[key];
//       var team = CONFIG.TEAMS[key];
//       if (!ckd) return;
//       hdr(team.name.toUpperCase() + '  (TL: ' + team.tlName + (team.baTlName ? ' / ' + team.baTlName : '') + ')');
//       row2('Team LW%', ckd.teamLwPct + '%  |  TW: ' + ckd.teamTwPct + '%  |  4wAvg: ' + ckd.team4wAvg + '%');

//       // Per-BK detail
//       var bkLines = [];
//       team.bks.forEach(function(bk) {
//         var b = ckd.bks[bk];
//         if (!b) return;
//         var flags = [];
//         if (b.lwPct < 100) flags.push('LW ' + b.lwPct + '%');
//         if (b.twPct < 100) flags.push('TW ' + b.twPct + '%');
//         if (b.oooDays && b.oooDays.length > 0) flags.push('OOO ' + b.oooDays.length + 'd');
//         bkLines.push(bk + ': ' + (flags.length > 0 ? flags.join(', ') : '✓ Full compliance'));
//       });
//       row2('Per-BK', bkLines.join(' | '));

//       // Critical flags
//       var zeros = team.bks.filter(function(bk) {
//         var b = ckd.bks[bk];
//         return b && b.lwPct === 0 && b.twPct === 0;
//       });
//       if (zeros.length > 0) row2('⚠️  CRITICAL (0% both weeks)', zeros.join(', '));
//       gap();
//     });

//     // ── 1:1 Coverage ──
//     hdr('1:1 COVERAGE  (current period)');
//     teamKeys.forEach(function(key) {
//       var team = CONFIG.TEAMS[key];
//       var cov  = data.oneOnOnes.bk1on1Coverage && data.oneOnOnes.bk1on1Coverage[team.name];
//       if (!cov) { row2(team.name, 'No data'); return; }
//       var allMembers = team.srBk ? team.bks.concat([team.srBk]) : team.bks.slice();
//       var covered = allMembers.filter(function(bk) { return cov[bk] && cov[bk].receivedThisPeriod; });
//       var missing  = allMembers.filter(function(bk) { return !cov[bk] || !cov[bk].receivedThisPeriod; });
//       row2(team.name,
//         covered.length + '/' + allMembers.length + ' covered' +
//         (missing.length > 0 ? '  |  Missing: ' + missing.join(', ') : '  ✓ All covered'));
//     });
//     gap();

//     // ── Manager 1:1 summary — Judy's TLs only ──
//     hdr('MANAGER \u2194 TL 1:1s (current period \u2014 Judy TLs only)');

//     // Build list of Judy's TL names for filtering
//     var judyTlNamesAi = [];
//     Object.values(CONFIG.TEAMS).forEach(function(t) {
//       if (t.tlName)   judyTlNamesAi.push(norm(t.tlName));
//       if (t.baTlName) judyTlNamesAi.push(norm(t.baTlName));
//     });

//     // Build both full names and email handles for robust matching
//     var judyTlHandlesAi = [];
//     Object.values(CONFIG.TEAMS).forEach(function(t) {
//       [t.tlName, t.baTlName].filter(Boolean).forEach(function(name) {
//         judyTlHandlesAi.push(norm(name));
//         // Also add email-handle style: "Dustin Edwards" -> "dustin.edwards"
//         var parts = name.trim().split(/\s+/);
//         if (parts.length >= 2) judyTlHandlesAi.push(parts[0].toLowerCase() + '.' + parts[parts.length-1].toLowerCase());
//         // First name only (fallback — used when title just has first name)
//         if (parts[0].length >= 4) judyTlHandlesAi.push(parts[0].toLowerCase());
//       });
//     });

//     var mgrMeetings = data.oneOnOnes.mgrTl1on1s.filter(function(x) {
//       var dt = x.meetingDate instanceof Date && !isNaN(x.meetingDate) ? x.meetingDate : x.timestamp;
//       if (!inRange(dt, ranges.lwStart, ranges.twEnd)) return false;
//       // Check title and all text fields for any of Judy's TL name variants
//       // Only check title and submittedBy — NOT content fields like teamHealth/notes
//       // Content fields can contain names from other teams and cause false matches
//       var titleNorm = norm(x.title || '');
//       var subNorm   = norm(x.submittedBy || '');
//       var checkText = titleNorm + ' ' + subNorm;
//       return judyTlHandlesAi.some(function(n) { return checkText.includes(n); });
//     });

//     if (mgrMeetings.length === 0) {
//       row2('Status', 'No Judy→TL 1:1s found this period');
//     } else {
//       mgrMeetings.forEach(function(x) {
//         row2(fmtDate(x.meetingDate) + '  |  ' + (x.title || '').substring(0, 60),
//           'At-risk: ' + (x.atRisk || 'none') +
//           ' | Health: ' + (x.teamHealth || '-') +
//           ' | Workload: ' + (x.workload || '-') +
//           ' | Notes: ' + (x.notes || '-'));
//       });
//     }
//     gap();

//     // ── Verification ──
//     hdr('TL VERIFICATION FLAGS');
//     var verif = data.tlVerification;
//     var allVerifItems = []
//       .concat((verif && verif.bizsolItems   || []).filter(function(x) { return !x.responded; }))
//       .concat((verif && verif.historicalItems || []).filter(function(x) { return !x.acked; }))
//       .concat((verif && verif.reassignItems  || []).filter(function(x) { return !x.acked; }))
//       .concat((verif && verif.acctSupportItems || []).filter(function(x) { return !x.claimed; }));
//     if (allVerifItems.length === 0) {
//       row2('Status', '✓ No open verification items');
//     } else {
//       allVerifItems.forEach(function(item) {
//         row2((item.tl || item.team || 'Unknown') + ' — ' + (item.type || 'Verif'),
//           'Not responded/claimed  |  Org: ' + (item.orgId || '—'));
//       });
//     }
//     gap();

//     // ── OOO this period ──
//     hdr('OOO THIS PERIOD');
//     var oooItems = data.unplannedOoo || [];
//     // Use dk() for date comparison — OOO dates stored as YYYY-MM-DD, dk() produces same format
//     var oooWindowStart = dk(ranges.lwStart);
//     var oooInWindow = oooItems.filter(function(item) {
//       return (item.oooDates || []).some(function(d) { return d >= oooWindowStart; });
//     });
//     if (oooInWindow.length === 0) {
//       row2('Status', 'No OOO entries this period — check Deputy PTO tab name is exactly "Deputy PTO"');
//     } else {
//       oooInWindow.forEach(function(item) {
//         row2(item.teamMember + ' [' + (item.oooType || 'OOO Sheet') + ']', (item.oooDates || []).length + ' day(s)  |  ' + (item.reason || '') + '  |  Dates: ' + (item.oooDates || []).slice(0, 3).join(', ') + ((item.oooDates || []).length > 3 ? '...' : ''));
//       });
//     }
//     // Debug: show ALL raw names from OOO sources so mismatches can be spotted
//     if (oooItems.length > 0) {
//       row2('All OOO names found', oooItems.map(function(i) { return i.teamMember; }).join(', '));
//     }

//     // Column widths
//     sheet.setColumnWidth(1, 200);
//     sheet.setColumnWidth(2, 500);
//     sheet.setColumnWidth(3, 1);
//     sheet.setColumnWidth(4, 1);

//     Logger.log('AI Input tab written — ' + (r-1) + ' rows');
//   } catch(e) {
//     Logger.log('writeAiInputSummary_ error: ' + e.message);
//   }
// }

// function runAiAnalysis_(data, ranges) {
//   if (!getAnthropicKey_()) { Logger.log('AI: no API key — skipping'); return {}; }

//   const systemPrompt = `You are an operations analyst helping a bookkeeping manager understand patterns in weekly 1:1 data.
// Be concise and specific. Write in plain business English.
// Use exactly these section headers:
// TRENDS: (2-3 sentences on patterns)
// RISK SIGNALS: (specific concerns with names, or "None identified.")
// COACHING OPPORTUNITIES: (1-2 concrete suggestions for the TL)
// BRIGHT SPOTS: (genuine positives, keep brief)
// MANAGER FOCUS: (one clear recommendation for Judy this week)`;

//   const TEAMS = CONFIG.TEAMS;
//   const results = {};
//   const teamKeys = ['BUDGET_BEAVERS', 'SCARLET_LEDGERS', 'RED_DEBT', 'VARIANCE_VIGILANTES'];
//   const budgetMs = 60000; // 60s total budget across all 4 teams
//   const startAll = Date.now();

//   for (const key of teamKeys) {
//     if (Date.now() - startAll > budgetMs) {
//       Logger.log('AI: budget exceeded — stopping at ' + key);
//       break;
//     }
//     try {
//       const team = TEAMS[key];
//       const ckd  = data.checkdowns[key];
//       const tlBk = data.oneOnOnes.tlRep1on1s.filter(x =>
//         team.bks.some(bk => bkInTitle(x.title, bk, team.bkAliases)) ||
//         nameMatch(x.submittedBy, team.tlName)
//       );
//       const mgrTl = data.oneOnOnes.mgrTl1on1s.filter(x =>
//         nameMatch(x.title, team.tlName) || nameMatch(x.submittedBy, team.tlName)
//       );
//       if (tlBk.length === 0 && mgrTl.length === 0) { results[key] = null; continue; }

//       let prompt = 'Team: ' + team.name + ' | TL: ' + team.tlName + (team.baTlName ? ' (PM), ' + team.baTlName + ' (BA)' : '') + '\n';
//       prompt += 'Compliance LW: ' + ckd.teamLwPct + '% TW: ' + ckd.teamTwPct + '% 4wAvg: ' + ckd.team4wAvg + '%\n\n';
//       tlBk.forEach(function(x) {
//         prompt += '1:1 with ' + x.title + ' (' + fmtDate(x.meetingDate) + '):\n';
//         if (x.wentWell)    prompt += '  Went well: '    + x.wentWell.substring(0,200)   + '\n';
//         if (x.assignments) prompt += '  Roadblocks: '   + x.assignments.substring(0,200) + '\n';
//         if (x.qaFeedback)  prompt += '  QA feedback: '  + x.qaFeedback.substring(0,200)  + '\n';
//         if (x.helpNeeded)  prompt += '  Help needed: '  + x.helpNeeded.substring(0,150)  + '\n';
//         if (x.notes)       prompt += '  Notes: '        + x.notes.substring(0,150)        + '\n';
//         if (norm(x.atRisk).startsWith('y')) prompt += '  AT RISK: ' + x.atRisk + '\n';
//       });
//       mgrTl.forEach(function(x) {
//         prompt += 'Judy/TL 1:1 (' + fmtDate(x.meetingDate) + '):\n';
//         if (x.teamHealth)  prompt += '  Team health: '  + x.teamHealth.substring(0,200) + '\n';
//         if (x.workload)    prompt += '  Workload: '     + x.workload.substring(0,150)    + '\n';
//         if (x.helpNeeded)  prompt += '  Help needed: '  + x.helpNeeded.substring(0,150) + '\n';
//         if (x.atRisk && x.atRisk.trim().length > 2) prompt += '  AT RISK: ' + x.atRisk + '\n';
//       });
//             Logger.log('AI: analyzing ' + key + '...');
//       results[key] = callClaude_(prompt, systemPrompt);
//       Utilities.sleep(300);
//     } catch(e) {
//       Logger.log('AI team error ' + key + ': ' + e.message);
//       results[key] = null;
//     }
//   }
//   Logger.log('AI: done. Total time: ' + (Date.now() - startAll) + 'ms');
//   return results;
// }

// function writeAiInsights_(sheet, analysis, C) {
//   if (!analysis) return;
//   const sections = { 'TRENDS': null, 'RISK SIGNALS': null, 'COACHING OPPORTUNITIES': null, 'BRIGHT SPOTS': null, 'MANAGER FOCUS': null };
//   const keys = Object.keys(sections);
//   keys.forEach((name, i) => {
//     const start = analysis.indexOf(name + ':');
//     if (start === -1) return;
//     const next = keys[i + 1] ? analysis.indexOf(keys[i + 1] + ':') : analysis.length;
//     sections[name] = analysis.substring(start + name.length + 1, next > -1 ? next : undefined).trim();
//   });

//   let r = sheet.getLastRow() + 2;
//   const colors = {
//     'TRENDS':                 { hdr: '#1E3A5F', hdrFg: '#93C5FD', bg: '#EFF6FF', fg: '#1E3A5F' },
//     'RISK SIGNALS':           { hdr: '#7C1D1D', hdrFg: '#FEE2E2', bg: C.RED_BG,   fg: C.RED_TEXT  },
//     'COACHING OPPORTUNITIES': { hdr: '#78350F', hdrFg: '#FDE68A', bg: C.AMBER_BG, fg: C.AMBER_TEXT },
//     'BRIGHT SPOTS':           { hdr: '#14532D', hdrFg: '#BBF7D0', bg: C.GREEN_BG, fg: C.GREEN_TEXT },
//     'MANAGER FOCUS':          { hdr: '#0C4A6E', hdrFg: '#BAE6FD', bg: '#F0F9FF',  fg: '#0C4A6E'   },
//   };

//   // Section header
//   const hdr = sheet.getRange(r, 1);
//   hdr.setValue('AI INSIGHTS — Patterns & Analysis (powered by Claude)');
//   hdr.setBackground('#1E3A5F'); hdr.setFontColor('#93C5FD'); hdr.setFontWeight('bold'); hdr.setFontSize(11); hdr.setVerticalAlignment('middle');
//   sheet.setRowHeight(r, 30); r++;
//   sheet.getRange(r, 1).setValue('Auto-generated from 1:1 content. Apply your own judgment.').setBackground('#F8FAFC').setFontColor('#64748B').setFontSize(9).setFontStyle('italic').setVerticalAlignment('middle');
//   sheet.setRowHeight(r, 14); r++;

//   keys.forEach(name => {
//     const text = sections[name];
//     if (!text || text.trim().length < 3) return;
//     const cfg = colors[name];
//     sheet.getRange(r, 1).setValue(name).setBackground(cfg.hdr).setFontColor(cfg.hdrFg).setFontWeight('bold').setFontSize(9).setVerticalAlignment('middle');
//     sheet.getRange(r, 2).setValue(text.trim()).setBackground(cfg.bg).setFontColor(cfg.fg).setFontSize(10).setVerticalAlignment('top').setWrap(true);
//     sheet.setRowHeight(r, Math.min(100, Math.max(24, Math.ceil(text.trim().length / 100) * 16)));
//     r++;
//   });
// }

// function setupAnthropicApiKey() {
//   const ui = SpreadsheetApp.getUi();
//   const res = ui.prompt('Set Anthropic API Key', 'Paste your key (starts with sk-ant-).\nGet one at: console.anthropic.com/settings/keys', ui.ButtonSet.OK_CANCEL);
//   if (res.getSelectedButton() !== ui.Button.OK) return;
//   const key = res.getResponseText().trim();
//   if (!key.startsWith('sk-ant-')) { ui.alert('⚠️ Does not look like an Anthropic key. Should start with sk-ant-'); return; }
//   PropertiesService.getScriptProperties().setProperty('ANTHROPIC_API_KEY', key);
//   ui.alert('✅ API key saved! AI analysis will run on your next scan.');
// }

// function runFridayScan() {
//   const ui = getUiSafe_();
//   try {

//     const ranges = getWeekRanges();
//     Logger.log(`LW: ${fmtDate(ranges.lwStart)} – ${fmtDate(ranges.lwEnd)}  |  TW: ${fmtDate(ranges.twStart)} – ${fmtDate(ranges.twEnd)}`);

//     Logger.log('Compiling OOO sources...');
//     const wb = SpreadsheetApp.getActiveSpreadsheet();
//     const unplannedOooRaw = compileUnplannedOoo(ranges);
//     const deputyPtoRaw    = compileDeputyPto(wb, ranges);
//     // Merge + deduplicate both sources — same date for same person only excluded once
//     const unplannedOoo    = compileAllOoo(unplannedOooRaw, deputyPtoRaw);

//     Logger.log('Compiling checkdowns...');
//     const checkdowns = {
//       BUDGET_BEAVERS:      compileCheckdowns('BUDGET_BEAVERS',      ranges, unplannedOoo),
//       SCARLET_LEDGERS:     compileCheckdowns('SCARLET_LEDGERS',     ranges, unplannedOoo),
//       RED_DEBT:            compileCheckdowns('RED_DEBT',            ranges, unplannedOoo),
//       VARIANCE_VIGILANTES: compileCheckdowns('VARIANCE_VIGILANTES', ranges, unplannedOoo),
//     };

//     Logger.log('Compiling 1:1s...');
//     const oneOnOnes = compile1on1s(ranges, unplannedOoo);

//     Logger.log('Compiling TL verifications...');
//     const tlVerification = compileTlVerification(ranges);

//     Logger.log('Compiling tech tickets...');
//     const techTickets = compileTechTickets(ranges);

//     Logger.log('Compiling Sr. BK checkdowns...');
//     const srBkCheckdowns = compileSrBkCheckdowns(ranges, unplannedOoo);

//     const data = { checkdowns, oneOnOnes, tlVerification, techTickets, srBkCheckdowns, unplannedOoo };

//     Logger.log('Computing manager score...');
//     data.managerScore = compileManagerScore(data, ranges);

//     // AI analysis runs AFTER sheet writing so the workbook is always complete
//     // even if the AI call times out or fails
//     Logger.log('Writing master sheet...');
//     // wb already declared above for Deputy PTO compilation — reused here
//     // No pre-clear here — user runs "🗑️ Clear Tabs Before Scan" from the menu first.
//     // Separating clear and write into two distinct operations (with a human step
//     // between) is the only reliable way to avoid merge conflicts in Google Sheets.

//     writeSummaryDashboard(wb, data, ranges);
//     writeTeamTab(wb, 'BUDGET_BEAVERS',      1, data, ranges);
//     SpreadsheetApp.flush();
//     writeTeamTab(wb, 'SCARLET_LEDGERS',     2, data, ranges);
//     SpreadsheetApp.flush();
//     writeTeamTab(wb, 'RED_DEBT',            3, data, ranges);
//     SpreadsheetApp.flush();
//     writeTeamTab(wb, 'VARIANCE_VIGILANTES', 4, data, ranges);
//     SpreadsheetApp.flush();
//     write1on1Executive(wb, data, ranges, 5);
//     SpreadsheetApp.flush();
//     writeWeeklyInput(wb, data, ranges, 6);

//     // ── Phase 3: Claude-in-conversation insight generation ─────────
//     // Instead of calling the Haiku API (which caused timeouts), insights are
//     // generated by Claude directly in the Friday Ops Scan conversation.
//     // The script writes a compact data summary to the "AI Input" tab.
//     // Judy shares that tab with Claude → Claude writes rich insights back.
//     Logger.log('Writing AI Input summary tab...');
// try { writeAiInputSummary_(wb, data, ranges); } catch(e) { Logger.log('AI Input tab skipped: ' + e.message); }

//     // Ensure Archive Log and Dashboard tabs exist
//     if (!wb.getSheetByName('Archive Log'))  wb.insertSheet('Archive Log',  7).getRange(1,1).setValue('Archive Log — auto-populated on Submit');
//     if (!wb.getSheetByName('Dashboard'))    wb.insertSheet('Dashboard',    8).getRange(1,1).setValue('Dashboard — auto-calculated (coming in Phase 3)');

//     // Clean up placeholder and any other temp sheets
//     ['_scan_placeholder_', '_temp_placeholder_', '_pre_clear_placeholder_', '_HeaderDump'].forEach(name => {
//       const s = wb.getSheetByName(name);
//       if (s) try { wb.deleteSheet(s); } catch(e) {}
//     });

//     Logger.log('Creating Gmail drafts...');
//     createGmailDrafts(data, ranges);

//     // Store weekly metrics snapshot for Archive Log (read back at Submit time)
//     storeWeeklySnapshot_(data, ranges);

//     uiAlert_(ui, '✅ Scan Complete!',
//       'All done!\n\n' +
//       '• Summary Dashboard updated\n' +
//       '• Budget Beavers tab updated\n' +
//       '• Scarlet Ledgers tab updated\n' +
//       '• Red Debt Redemption tab updated\n' +
//       '• Variance Vigilantes tab updated\n' +
//       '• 1:1 Executive View updated\n' +
//       '• Weekly Input pre-filled\n' +
//       '• 4 Gmail drafts created\n\n' +
//       'Review the Weekly Input tab, add your accomplishments and notes, then click Submit when ready.',
//       ui.ButtonSet.OK);

//   } catch(e) {
//     Logger.log(`SCAN ERROR: ${e.message}\n${e.stack}`);
//     uiAlert_(ui, '❌ Scan Error', `Error: ${e.message}\n\nCheck Extensions > Apps Script > View > Logs for details.`, ui.ButtonSet.OK);
//   }
// }


// // ── SUBMIT ────────────────────────────────────────────────────

// // ── APPLY OVERRIDES TO TEAM TABS ─────────────────────────────
// // Reads Section 5 overrides from Weekly Input and updates team tab displays.
// // Run this AFTER filling in overrides if you want the team tabs to reflect
// // OOO context before sending TL emails (optional — Submit always applies overrides to Archive Log).
// function applyOverridesToTabs() {
//   const ui  = SpreadsheetApp.getUi();
//   const wb  = SpreadsheetApp.getActiveSpreadsheet();
//   const input = wb.getSheetByName('Weekly Input');
//   if (!input) { ui.alert('⚠️', 'Weekly Input tab not found.', ui.ButtonSet.OK); return; }

//   const overrides = readOverrides_(input);
//   if (overrides.raw.length === 0) {
//     ui.alert('No Overrides Found', 'Section 5 of Weekly Input has no override entries.', ui.ButtonSet.OK);
//     return;
//   }

//   const teamNameMap = {
//     'BUDGET_BEAVERS':      'Budget Beavers',
//     'SCARLET_LEDGERS':     'Scarlet Ledgers',
//     'RED_DEBT':            'Red Debt Redemption',
//     'VARIANCE_VIGILANTES': 'Variance Vigilantes',
//   };

//   let updated = 0;

//   // ── TL OOO overrides: find "No 1:1s submitted" flags on team tabs and restyle ──
//   for (const ov of overrides.tlOoo) {
//     const tl = ov.tl;
//     // Find which team this TL belongs to
//     for (const [key, tabName] of Object.entries(teamNameMap)) {
//       const team = CONFIG.TEAMS[key];
//       if (!team) continue;
//       if (norm(team.tlName) !== norm(tl) && norm(team.baTlName || '') !== norm(tl)) continue;

//       const ts = wb.getSheetByName(tabName);
//       if (!ts) continue;

//       // Scan tab for "No 1:1s submitted" or "Missed" cells and replace with OOO indicator
//       const numRows = ts.getLastRow();
//       if (numRows < 1) continue;
//       const vals = ts.getRange(1, 1, numRows, 14).getValues();
//       for (let i = 0; i < vals.length; i++) {
//         for (let j = 0; j < vals[i].length; j++) {
//           const v = String(vals[i][j]);
//           if (v === 'Missed' || v.includes('No 1:1') || v.includes('No 1:1s')) {
//             const cell = ts.getRange(i + 1, j + 1);
//             cell.setValue(ov.judyCovered ? '✓ OOO (Judy)' : '— OOO')
//               .setBackground('#FFF7ED').setFontColor('#92400E').setFontWeight('bold').setFontSize(9);
//             updated++;
//           }
//         }
//       }
//       // Add OOO note to the 1:1 consistency section header if visible
//       break;
//     }
//   }

//   // ── BK OOO overrides: find 0% / '—' cells for that BK and restyle ──
//   for (const ov of overrides.bkOoo) {
//     for (const [key, tabName] of Object.entries(teamNameMap)) {
//       const team = CONFIG.TEAMS[key];
//       if (!team || !team.bks.some(function(b) { return norm(b) === norm(ov.bk); })) continue;

//       const ts = wb.getSheetByName(tabName);
//       if (!ts) continue;

//       const numRows = ts.getLastRow();
//       const vals = ts.getRange(1, 1, numRows, 14).getValues();
//       let inBkRow = false;
//       for (let i = 0; i < vals.length; i++) {
//         // Find the BK's row by name in col 1
//         if (norm(String(vals[i][0])) === norm(ov.bk)) { inBkRow = true; }
//         if (!inBkRow) continue;
//         // Restyle '—' miss cells in this row to amber OOO style
//         for (let j = 1; j < Math.min(vals[i].length, 12); j++) {
//           if (vals[i][j] === '—') {
//             ts.getRange(i + 1, j + 1)
//               .setValue('OOO').setBackground('#FFF7ED').setFontColor('#92400E').setFontSize(8).setFontWeight('normal');
//             updated++;
//           }
//         }
//         // Also update the 0% badge if present
//         for (let j = 0; j < vals[i].length; j++) {
//           if (String(vals[i][j]) === '0%') {
//             ts.getRange(i + 1, j + 1)
//               .setValue('OOO').setBackground('#FFF7ED').setFontColor('#92400E').setFontWeight('bold').setFontSize(9);
//             updated++;
//           }
//         }
//         break; // only one BK row
//       }
//       break;
//     }
//   }

//   // ── Update health score badge on each affected team tab ──────
//   // For TL OOO with Adjust Score = Yes: recalculate grade badge
//   for (const ov of overrides.tlOoo) {
//     if (!ov.adjustScore) continue;
//     for (const [key, tabName] of Object.entries(teamNameMap)) {
//       const team = CONFIG.TEAMS[key];
//       if (!team) continue;
//       if (norm(team.tlName) !== norm(ov.tl) && norm(team.baTlName || '') !== norm(ov.tl)) continue;
//       const ts = wb.getSheetByName(tabName);
//       if (!ts) continue;
//       // Find the grade+score badge cell (format: "A 82" or "B 74" etc) in first 15 rows
//       const topVals = ts.getRange(1, 1, 15, 3).getValues();
//       for (let i = 0; i < topVals.length; i++) {
//         for (let j = 0; j < topVals[i].length; j++) {
//           const v = String(topVals[i][j]).trim();
//           const m = v.match(/^([ABCD])\s+(\d{1,3})$/);
//           if (m) {
//             const oldScore = parseInt(m[2]);
//             const newScore = Math.min(100, oldScore + 30);
//             const newGrade = newScore >= 90 ? 'A' : newScore >= 80 ? 'B' : newScore >= 70 ? 'C' : 'D';
//             const gradeColor = newScore >= 90 ? '#059669' : newScore >= 80 ? '#1D4ED8' : newScore >= 70 ? '#D97706' : '#DC2626';
//             ts.getRange(i + 1, j + 1)
//               .setValue(newGrade + '  ' + newScore)
//               .setBackground(gradeColor)
//               .setFontColor('#FFFFFF').setFontWeight('bold');
//             updated++;
//             Logger.log('Score badge updated on ' + tabName + ': ' + v + ' -> ' + newGrade + '  ' + newScore);
//             break;
//           }
//         }
//       }
//       // Also update the score breakdown line (italic sub-label row)
//       const allVals = ts.getRange(1, 1, 20, 14).getValues();
//       for (let i = 0; i < allVals.length; i++) {
//         const v = String(allVals[i][0]).trim();
//         if (v.startsWith('Compliance 45%:') || v.includes('1:1s 30%:')) {
//           ts.getRange(i + 1, 1).setValue(v + '  [OOO adjusted +30pts]');
//           break;
//         }
//       }
//       break; // only one team per TL
//     }
//   }

//   SpreadsheetApp.flush();

//   const badgeUpdates = overrides.tlOoo.filter(function(ov) { return ov.adjustScore; }).length;
//   if (updated > 0) {
//     ui.alert('✅ Overrides Applied',
//       updated + ' update(s) applied to team tabs.\n\n' +
//       (badgeUpdates > 0 ? badgeUpdates + ' health score badge(s) recalculated (+30pts for TL OOO).\n\n' : '') +
//       'Amber cells = OOO indicators. Updated score badges show adjusted values.\n\nHit Submit when ready to archive.',
//       ui.ButtonSet.OK);
//   } else {
//     ui.alert('ℹ️ No Cells Updated',
//       'Overrides were found but no matching cells were located on team tabs.\n\nThis is normal if the scan already showed them differently, or if this weeks flags were for TW not LW.',
//       ui.ButtonSet.OK);
//   }
// }

// function submitWeek() {
//   const ui = SpreadsheetApp.getUi();
//   if (ui.alert('Submit Week', 'Archive this week to Archive Log and post to #inha_pod-partners?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

//   // Step 1: Archive
//   const archived = archiveWeeklyInput();
//   if (!archived) return; // error already shown by archiveWeeklyInput

//   // Step 2: Slack post — skip gracefully if webhook not configured
//   let slackStatus = '';
//   if (POD_PARTNERS_WEBHOOK && !POD_PARTNERS_WEBHOOK.includes('PASTE')) {
//     try {
//       const sheetUrl = 'https://docs.google.com/spreadsheets/d/' + CONFIG.MASTER_SHEET_ID;
//       const res = UrlFetchApp.fetch(POD_PARTNERS_WEBHOOK, {
//         method: 'post',
//         contentType: 'application/json',
//         payload: JSON.stringify({ text: 'Weekly Manager Checkdown Submitted ✅\n<' + sheetUrl + '|View Google Sheet>' }),
//         muteHttpExceptions: true,
//       });
//       slackStatus = res.getResponseCode() === 200 ? '\nSlack: ✅ Posted to #inha_pod-partners' : '\nSlack: ⚠️ Post failed (code ' + res.getResponseCode() + ')';
//     } catch(e) {
//       slackStatus = '\nSlack: ⚠️ Could not post (' + e.message + ')';
//     }
//   } else {
//     slackStatus = '\nSlack: ⏭️ Skipped (webhook not configured)';
//   }

//   ui.alert('✅ Week Submitted', 'Archive Log updated successfully.' + slackStatus, ui.ButtonSet.OK);
// }

// function resetForNewWeek() {
//   const ui = SpreadsheetApp.getUi();
//   if (ui.alert('Reset', 'Clear Weekly Input tab for next week?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
//   const wb = SpreadsheetApp.getActiveSpreadsheet();
//   const sheet = wb.getSheetByName('Weekly Input');
//   if (sheet) {
//     sheet.clearContents();
//     sheet.clearFormats();
//   }
//   ui.alert('✅ Reset', 'Weekly Input cleared. Ready for next scan.', ui.ButtonSet.OK);
// }


// // ── TRIGGER SETUP ─────────────────────────────────────────────

// function setupFridayTrigger() {
//   ScriptApp.getProjectTriggers()
//     .filter(t => t.getHandlerFunction() === 'runFridayScan')
//     .forEach(t => ScriptApp.deleteTrigger(t));

//   ScriptApp.newTrigger('runFridayScan')
//     .timeBased()
//     .onWeekDay(ScriptApp.WeekDay.FRIDAY)
//     .atHour(20) // 8pm — set project timezone to America/New_York in File > Project Settings
//     .create();

//   SpreadsheetApp.getUi().alert('✅ Trigger Set',
//     'Auto-scan scheduled for 11:00 PM ET every Friday.\n\nIMPORTANT: Go to File > Project Settings > Time zone and set it to America/New_York (US Eastern Time) if you haven\'t already.',
//     SpreadsheetApp.getUi().ButtonSet.OK);
// }


// // ── MENU ──────────────────────────────────────────────────────

// function onOpen() {
//   SpreadsheetApp.getUi()
//     .createMenu('📋 Ops Scan')
//     .addItem('🗑️ Step 1 — Clear Tabs Before Scan', 'clearTabsBeforeScan')
//     .addItem('▶ Step 2 — Run Friday Scan Now', 'runFridayScan')
//     .addSeparator()
//     .addItem('✅ Submit Week & Post to Slack', 'submitWeek')
//     .addItem('🟡 Apply Overrides to Team Tabs', 'applyOverridesToTabs')
//     .addItem('🔄 Reset for New Week', 'resetForNewWeek')
//     .addSeparator()
//     .addItem('⏰ Setup Friday Auto-Trigger (11pm ET)', 'setupFridayTrigger')
//     .addSeparator()
//     .addItem('🤖 Setup AI Analysis (Anthropic API Key)', 'setupAnthropicApiKey')
//     .addToUi();
// }