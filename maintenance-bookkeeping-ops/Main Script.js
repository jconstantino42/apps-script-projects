// ============================================================
// 📝 v5.6.5 — May 8, 2026 (snapshot duplicate-row dedup fix)
// ============================================================
// SINGLE FIX: computeMonthStartBookSizes now deduplicates by org_id within
// each (date, BA) bucket instead of counting rows. Previously, days with
// multiple snapshots (snapshot writer fires per-phase, plus retry cascades)
// inflated the per-month Pros column by 2x to 14x — Caitlin's May Pros
// showed 698 for an actual book size of 179 because May 4 had ~3.9
// snapshots merged together. Counting unique org_ids per BA per snapshot
// date is the correct approach because each snapshot represents that BA's
// book at a moment in time.
//
// SEPARATE ISSUE NOT FIXED HERE: the snapshot writer is being called
// multiple times per day (likely once per phase). Some days have 8x or 14x
// duplicate snapshots in _History. The Clean Up Duplicate Snapshots menu
// option can clean existing data after deploy. The writer logic itself
// should probably check whether it has already written today before adding
// another full snapshot — but that's a follow-up bug, not blocking this fix.
//
// Surfaced 5/8/26 from the workbook download Judy did mid-run.
// Caitlin May 4: 698 rows / 179 unique orgs = 3.9x snapshot duplication.
// After v5.6.5: per-month Pros should match each BA's actual book size at
// snapshot time (close to current Pros, with small variations from
// detachments/additions over the period).
//
// ============================================================
// 📝 v5.6.4 — May 8, 2026 (per-month Pros count fix)
// ============================================================
// SINGLE FIX: computeMonthStartBookSizes now applies the same PM→BA roll-up
// (getTeamGroupKey) that the rest of Section 2 uses. Without this, paired-team
// BAs were undercounted in their per-month Pros column when any of their orgs
// had the PM's email as tl_email in the historical snapshot. The current Pros
// column (col 3) was correct because it uses baOrgs[ba].active.length, which
// is built with getTeamGroupKey roll-up. Per-month Pros wasn't using that
// roll-up, so the two columns disagreed.
//
// ALSO: email case is now preserved when calling getTeamGroupKey (TL_INFO is
// keyed in original case), and the result is lowercased only at storage time
// to match Section 2's baEmailLower lookup.
//
// DIAGNOSTIC: the function now logs a per-month sample BA count line at the
// end (Logger.log "computeMonthStartBookSizes sample (...): ..."). Lets Karen
// sanity-check counts in the execution log without opening sheet data.
//
// Surfaced 5/8/26 after first run with v5.6.3 — the visible Pros column made
// the discrepancy obvious. (The bug was always there, just invisible because
// only the % was being computed from the same broken denominator. With both
// values now visible, the mismatch with col 3 is direct.)
//
// ============================================================
// 📝 v5.6.3 — May 8, 2026 (Section 2 redesign)
// ============================================================
// SINGLE FEATURE: BA Performance Rollup Section 2 ("Monthly Detach Trend")
// now exposes per-BA BOOK SIZE per month alongside detach count. Three columns
// per month instead of two: Pros (book size at start of month, from snapshot
// history) | Detached (orgs that detached that month) | Det % (detached ÷
// that month's Pros). Column count grows from 17 → 24.
//
// WHY: managers couldn't see the BOOK CONTEXT behind the detach %. With only
// "5 detaches at 2.4%" visible, you had to mentally divide to figure out the
// book was ~210. Now the 210 is visible directly. Pre-v5.6.3 the book size
// was an invisible denominator inside the % calc. Caitlin's question on
// 5/8/26: "how many total pros did she have in March and how many detached"
// — that question now reads off the row directly.
//
// IMPLEMENTATION: changes are in Baselines_v1_5.gs (Section 2 of
// writeBAPerformanceRollupTab). Per-month "Pros" cell shows
// monthStartBookSizes[mk][ba.email] from v5.6.0's snapshot lookup, which
// was already computed but only used as the % denominator. 6-mo summary
// shows Avg Pros (mean book size across months that had snapshot data),
// 6-mo Detached, 6-mo Det %.
//
// FORMATTING: Pros cell renders plain (book size is context, not a
// performance signal). When no snapshot data for a month, Pros and %
// both show "—" with dim gray text. Detached cells stay bold red when > 0.
// Det % coloring unchanged from v5.6.0 (Spiff threshold or generic 3/5%).
//
// ============================================================
// 📝 v5.6.1 — May 8, 2026 (post-deploy hotfix)
// ============================================================
// SINGLE FIX: Detach-signal reconciliation when a later "Closed - Saved"
// case rescues an org that previously had a detaching status.
//
// THE BUG: loadRetentionData sets hasDetachSignal=true the first time it
// sees "To Be Churned" or "Closed - Canceled" for an org, but never clears
// the flag if a LATER case for the same org closes as "Closed - Saved".
// Result: pros that were on the verge of leaving and got rescued were
// stuck on the Detached Accounts section of TL detail tabs (and the
// master Detach Risk tab) even though their latestStatus correctly read
// "Closed - Saved." The script's own design intent (see the comment block
// near RETENTION_STATUS_DETACHING) is that a later "Closed - Saved"
// overrides earlier detaching cases — the implementation just didn't
// enforce it. Surfaced 5/8/26 from spot-check on Caitlin's TL detail tab
// (Chavarrie Heating and Air Conditioning, org 373504).
//
// THE FIX: After the per-case processing loop in loadRetentionData,
// during the existing finalize-avgDaysToClose loop, reconcile each org's
// hasDetachSignal: if it's true AND the latest status is "Closed - Saved",
// flip it to false. Single function patched (loadRetentionData), 4 lines
// of logic added inside an existing loop. No other call sites change —
// loadDetachOrgs reads hasDetachSignal and propagates correctly.
//
// IMPACT: Detached Accounts sections on every TL detail tab and the
// master Detach Risk tab will drop any orgs whose retention status has
// resolved to "Closed - Saved". Counts on the section header will adjust.
// Active record set will gain back any false-positive DETACH orgs (they
// will now appear correctly in Active org counts, BK Scorecard, etc).
//
// ============================================================
// 📝 v5.6.0 — May 8, 2026 (Judy's last working day on MBO)
// ============================================================
// Bundled handoff release before Judy's permanent departure from INHA.
// Pulls in every deferred fix into a single deploy. After this, MBO is
// owned by Karen Herring (proposed) with Steve Hyre and Tara Young as
// escalation backups.
//
// CHANGES FROM v5.5.10.5:
//
// 1. DUPLICATE-CASCADE DEFENSIVE LOCK — adds per-phase mutex with stale
//    detection (30 min). Prevents the same phase from running twice even
//    if multiple triggers fire it. Surfaced 5/7/26 night when Phase 3 hit
//    the 6-min cap and the retry cascade caused Phases 3, 4, 5 to each
//    run twice, sending duplicate notification emails. Lock is keyed per
//    phase number with timestamp; a stale lock older than 30 min is
//    overridden (handles V8-crash-mid-work). See acquirePhaseLock /
//    releasePhaseLock.
//
// 2. MDS → MDF RENAME — Maintenance_Delivery_Support tab renamed to
//    Monthly_Delivery_Frequency. Script accepts BOTH names during the
//    transition so the rename can happen in the workbook without
//    breaking the run. After Karen confirms the workbook tab has been
//    renamed and a few stable runs have passed, the legacy reference
//    can be removed.
//
// 3. ROSTER=0 IMPORTRANGE RETRY — when the Roster tab IMPORTRANGE
//    returns 0 rows on first read of the day (timing race with Drive),
//    the script now sleeps 5s and retries up to 3 times before falling
//    back to hard-coded teams. Eliminates the cosmetic "0 BAs in
//    roster" error in run logs.
//
// 4. CROSS-TEAM ASSIGNMENT MISMATCH DETECTOR — new row on Data Source
//    Discrepancies tab. Flags orgs where Asana team (from
//    Maintenance_Pending/Projects/DAO/MDF OWNER field) disagrees with
//    engineering's TEAM_LEADER_EMAIL in Data tab. Surfaced by VV
//    validation on 5/8/26 (Org 241732 = Smart Heating Cooling Solutions
//    in Asana under Caitlin/Variance Vigilantes but engineering has
//    Lisa Horner as TL — wrong team's tab). Adds a third Status
//    category alongside Engineering Missing and Manual Source
//    Incomplete.
//
// 5. ONBOARDING TAB DEAD-REF NOTE — Onboarding tab is confirmed
//    deprecated. The loadOnboardingData function is left intact (it
//    already handles missing tab gracefully and logs cleanly), but a
//    deprecation comment is added so future maintainers don't try to
//    revive it. Removal can happen in a future cleanup release.
//
// 6. MONTHLY DETACH % DENOMINATOR FIX — BA Performance Rollup Section 2
//    "Monthly Detach Trend" now uses MONTH-START book size as the
//    denominator instead of current count. Reads _History and
//    _History_Archive_2026_04_24 to derive per-BA org counts at the
//    start of each month. Months without sufficient snapshot history
//    (currently February and earlier) display "—" rather than a
//    misleading current-count-based percentage. See computeMonthStartBookSizes.
//
// 7. SPIFF THRESHOLD WIRING — placeholder constant SPIFF_DETACH_PCT_MAX
//    added near the top of Baselines.gs. When set to a real value,
//    monthly detach % cells are colored relative to spiff eligibility
//    (green = below threshold = bonus-eligible; red = at/above =
//    not eligible). Currently null = no threshold coloring (as a no-op
//    until Karen pulls the threshold from the Spiff doc).
//
// DEFERRED to post-handoff (documented in HANDOFF_STATUS.md, ready for
// Karen or whoever picks up MBO maintenance):
//   - Phase 3 split (defensive against 6-min cap recurrence). The
//     duplicate-cascade lock above largely neutralizes the impact even
//     if the cap is hit again.
//   - True book-size historical backfill for months pre-March 2026.
//     Requires either deeper snapshot history (will accumulate naturally)
//     or a one-time CSV import of historical assignments.
//
// ============================================================
// 📝 v5.5.10.5 — May 7, 2026 evening
// ============================================================
// FOUR ADDITIONS — none of them invasive, all wrap existing functionality:
//
// 1. NIGHTLY AUTO-RUN — daily 3 AM trigger that calls runFullAnalysis
//    equivalent without UI alerts. Set up once via menu, ops team never
//    pushes a button again. Reports just exist in the morning.
//    New menu: 🌙 Auto-Triggers (set & forget) → Setup Nightly Auto-Run.
//    Idempotent: re-running setup replaces existing trigger cleanly.
//
// 2. MONTHLY PRO RESPONSIVENESS AUTO-RUN — was a "remember to do this on
//    the 1st" task. Now it's a daily-firing gate that only proceeds on
//    the 1st of the month, with a "did we already run this month" property
//    check to guard against double-fires. 6 AM on the 1st.
//    Plus a manual "Run Pro Responsiveness Now" menu item for on-demand.
//
// 3. DETACHED ACCOUNTS SECTION on every TL distributed sheet's Team
//    Snapshot tab. Mirrors the existing MDS section pattern. Surfaces
//    pros that have detached/cancelled (derived from Retention_Raw status)
//    so BAs see them and stop working them. Highlights ⚠️ Unbilled Work
//    Risk orgs (detached while still owing open/pending work — escalation
//    candidates). All data was already loaded by buildRecords; this just
//    wires it through Phase 5 distribution and adds the section.
//
//    Plumbing: distributeTLSheets() + writeTLSnapshotTab() now accept
//    detachRecords with backward-compat defaults (empty array if missing).
//
// 4. INTERCOM 12-MONTH → 6-MONTH SOURCE CHANGE — verified zero script
//    change needed. loadIntercomData() reads whatever's in the source
//    Intercom_Actions tab as-is. The only "30 days" hardcoded is the
//    rolling 30-day reply count, which is independent of how far back
//    the source data goes. Documented here so we don't re-investigate.
//
// MENU ADDITIONS:
//   "🌙  Auto-Triggers (set & forget)" submenu with:
//     - ✅  Setup Nightly Auto-Run (3 AM daily)
//     - ❌  Remove Nightly Auto-Run
//     - ✅  Setup Monthly Pro Responsiveness (1st @ 6 AM)
//     - ❌  Remove Monthly Pro Responsiveness
//     - 📞  Run Pro Responsiveness Now (manual)
//     - 🔍  Show Auto-Trigger Status
//
// PRIOR VERSION (v5.5.10.4) STILL IN EFFECT:
//   Sheets API throttle root-cause fix — don't deleteSheet on Touchpoint
//   Baselines, BA Performance Rollup, or Capacity Model. Let writers
//   clear() them in place. 5-second flush+sleep after deletion loops.
//
// PRIOR VERSION (v5.5.10.3) STILL IN EFFECT:
//   Retention column rework — 5-col layout on TL sheets + Outreach Gap +1.
//   All retention fields attached to every org record (not just DETACH).
//
// PRIOR FIXES (v5.5.10.2 and earlier) — see file history.
// ============================================================
//
// 📝 v5.5.10.4 — May 7, 2026 PM
// ============================================================
// CRITICAL FIX — Touchpoint Baselines + BA Performance Rollup tabs were
// consistently failing across multiple runs even with v5.5.10.2's retry helper
// (the 30s sleep wasn't enough — Sheets throttle persists ≥60s for these
// specific operations).
//
// ROOT CAUSE (correctly identified this time):
//   Phase 3 was calling deleteSheet on 7 tabs in rapid succession, then
//   immediately calling insertSheet (via getOrCreateSheet → no existing tab →
//   insertSheet) for the very first writer (Touchpoint Baselines). That
//   delete-burst-then-insertSheet pattern reliably triggers the Sheets API
//   throttle. By the time TL Outreach (the third writer) runs, the throttle
//   has cleared because the failed retries burned through ~60 seconds.
//
//   Phase 4 had the EXACT same pattern: deleteSheet("Capacity Model") then
//   immediate insertSheet via writeCapacityModel.
//
// THE FIX (in both phases):
//   DON'T delete Touchpoint Baselines, BA Performance Rollup, or Capacity
//   Model. Let writers clear() them in place via getOrCreateSheet's existing
//   "if exists, clear+clearFormats; else insertSheet" branch. This avoids
//   insertSheet entirely on the throttled API. Tab content is fully wiped at
//   write time so there's no stale-data risk.
//
//   Other tabs in Phase 3 (TL Outreach, Demo Outcomes, etc.) still get
//   deleted, but with 5 deletes instead of 7 + no follow-up insertSheet on
//   the canary tabs, the throttle never fires.
//
//   Added a 5-second flush + sleep after the deletion loop as extra safety.
//
// PRIOR FIXES still in effect:
//   - v5.5.10.3: Retention column rework on TL distributed sheets + master TL
//     detail tabs. 5-col layout: Retention Risk + Most Recent Status + Most
//     Recent Closed Date + Most Recent Closed Type + Cancellation Request.
//     Outreach Gap also gets +1 col (Most Recent Status). All retention
//     fields (latestStatus, latestStatusDate, latestCloseStatus, lastClosedDate,
//     cancellationRequest) now attached to every org record (was: only DETACH).
//
//   - v5.5.10.2: timeIt() retry-on-timeout option (kept as belt-and-suspenders
//     even though we now expect the root cause fix to make retries unnecessary).
//
//   - v5.5.10.1: Discrepancies tab actionable-rows-only filter.
//
//   - v5.5.10: Tara Young added to ops, OPS_NOTIFICATIONS list, timeIt
//     instrumentation across Phase 3.
//
// PRIOR VERSION (v5.5.10) CHANGES — STILL IN EFFECT:
//   1. TARA YOUNG ADDED to the manager group. tara.young@housecallpro.com now
//      gets viewer access on every per-TL distributed sheet (DIST_MANAGERS).
//      All four — Judy, Karen, Steve, Tara — are managers/sr-managers with
//      something to do with Maintenance, so same emails go to everyone.
//
//   2. NEW OPS_NOTIFICATIONS LIST + notifyOps() HELPER. Centralizes the four
//      ops-team email addresses behind a single notifyOps(subject, htmlBody)
//      helper that fans out the same email to all four. Was previously sending
//      auto-retry success/failure + final completion emails to TRIGGER OWNER
//      ONLY (Judy). Now everyone in the ops group sees the same status signals
//      → coverage stays solid during anyone's OOO. Routine first-attempt retries
//      are still trigger-owner-only so the inbox doesn't drown in noise.
//      Refactored both sendAutoRetryNotificationEmail and sendOrchCompletionEmail
//      to use notifyOps. One bad recipient address can't block the others
//      (each send wrapped in its own try/catch).
//
//   3. PHASE 3 OBSERVABILITY (timeIt instrumentation). Phase 3 runs were a
//      ~16-min black box after the comms loaders finished — we couldn't tell
//      which writer (TL Outreach, TL Scorecard, Pro Responsiveness, etc.) was
//      the actual time-killer. Now every Phase 3 writer is wrapped in timeIt()
//      with a "⏱ Phase3/<writerName>: <ms>ms" log line, mirroring what Phase 1
//      already does. After ONE clean run, the logs will tell us empirically
//      which writer is slowest — then we split phases from data, not guesses.
//      Includes writeTouchpointBaselinesTab, writeBAPerformanceRollupTab,
//      writeTLOutreach, writeDemoOutcomesTab, writeTLScorecardTab,
//      writeBlitzScorecard, writeProResponsiveness, writeExecutiveDashboard.
//
//   PRECONDITION FOR THE 3-WAY PHASE SPLIT (planned for v5.6.0): once we have
//   one clean run with timing data, the actual split decision becomes obvious.
//   Without this instrumentation, a phase-split would be guessing which
//   writers go in which bucket.
//
// PRIOR VERSION (v5.5.9) CHANGES — STILL IN EFFECT:
//   1. PM-AS-TEMP-BK FIX. When engineering's Data tab puts a TL email (e.g., a PM
//      like Shai Bacani) in the BK column for an org that has no real BK assigned
//      yet, the tool used to display the PM as a Bookkeeper — affecting BK Summary
//      rollups and the global BK Scorecard. Now: buildRecords detects this case
//      via TL_INFO lookup, flags `bkUnassigned=true`, relabels bkName as
//      "(Unassigned)", and stores the PM's name in `bkPlaceholder` for reference.
//      Org still appears in the BA's Org Detail (BA still owns the relationship)
//      but no longer counts toward the BK headcount or the failing-BK scorecard.
//
//   2. TL SCORECARD MoM HEADER NOTE. Added italic subtitle explaining that
//      snapshot-derived columns (Orgs, Book ±, Book ↓) fill in over time as new
//      snapshots accumulate, while activity columns and the new Detach column
//      have full historical depth. Self-explains the Apr+May vs Dec-Mar gap.
//
//   3. TL SCORECARD MoM "DETACH" COLUMN FIX (option b — keep both). The existing
//      "Detach" column counted orgs that disappeared from the snapshot — that's
//      ALL outflow (true detaches + reassignments + ACTIVE→MDS transitions),
//      not pure detach. Renamed it to "Book ↓" to keep the churn signal, and
//      added a NEW "Detach" column built from retention_raw latestStatusDate
//      (true detach events only). Both columns now show side by side, giving
//      TLs and Steve visibility into both signals. Function signature updated
//      to accept detachRecords (passed via built.detachRecords from both
//      orchestrator and manual paths). Coloring + setPlainNumberFormat indexes
//      shifted +1 for cols 4+ to accommodate the new column.
//
//   4. (paired with Baselines.gs v1.4) BA PERFORMANCE ROLLUP UPDATES:
//      - Renamed "Acts" column header → "Activities" (Judy: stop abbreviating).
//      - NEW Section 2 below the rolling 18-row table: per-BA monthly detach
//        trend for the last 6 months. 17 columns: Manager | BA | Pros | (Mon # /
//        Mon %) × 6 | 6-mo # | 6-mo %. Spiff-bonus visibility (BAs receive a
//        bonus when their monthly detach % stays below an ops-defined threshold).
//        Denominator = current Pros count consistently across all months until
//        snapshot history accumulates enough depth (~Aug 2026) to switch to
//        month-start book size. Coloring: red ≥5%, amber ≥3%, light tint if any.
//
//   5. NEW DATA SOURCE DISCREPANCIES TAB. Audit tab that cross-references org
//      IDs across all five sources MBO consumes (Data tab, Maintenance_Pending,
//      Maintenance_Projects, DAO, Maintenance_Delivery_Support). Surfaces three
//      discrepancy classes:
//        🔴 Engineering missing — in Asana sources but NOT in Data tab. THIS IS
//           THE GAP TO HAND TO ENGINEERING (e.g., Caitlin's Asana shows 254 orgs
//           but MBO's Data tab only has 171; the missing 83 will appear here).
//        ⚠️  Manual source incomplete — in Data tab but NOT in any Asana source.
//        ✅ Clean — in Data tab AND at least one Asana source.
//      Tab is sorted with engineering-missing rows at the top. Stats panel shows
//      counts per source and per discrepancy class. Wired into both runCoreAnalysis
//      and runCoreAnalysisQuiet right after writeUnassignedOrgs.
//
// PRIOR VERSION (v5.5.8) CHANGES — STILL IN EFFECT:
//   1. loadIntercomData() now stores raw events keyed by teammate
//      (result.eventsByTeammate). Enables BA Performance Rollup to compute
//      30/60/90 day chat windows; the existing byTLMonth aggregations only
//      support calendar-month windows which don't precisely match.
//   2. writeBAPerformanceRollupTab call signature updated — now passes
//      built.intercomData as 5th argument (orchestrator + manual paths).
//   3. (paired with Baselines.gs v1.3) BA Performance Rollup adds Chats +
//      Chat Orgs columns. No baseline target — Steve hasn't defined one.
//
// PRIOR VERSION (v5.5.7) CHANGES — STILL IN EFFECT:
//   1. Wired up writeBAPerformanceRollupTab (NEW tab "BA Performance Rollup"):
//      - Acts/Demos/Detach/Baseline %, all in 30/60/90 day windows
//      - 6 BAs × 3 windows = 18 rows, single-page rollup
//      - Lives alongside detail tabs (TL Outreach, Touchpoint Baselines,
//        Demo Outcomes, Detach) — does not replace them
//      - Defined in Baselines.gs alongside the other rollup writers
//   2. Touchpoint Baselines Status column: now uses TOTAL %-of-target instead
//      of "worst metric across the four". Per-metric cells (Email/Zoom/Text/Call)
//      are still individually colored, so weak channels remain visible at a glance.
//      (Was making everyone "🔴 Well Below" because Zoom is consistently <70% across
//      the team — not actually accurate signal.)
//      Changed in Baselines.gs computeBaselineGap; renderer is unchanged.
//   3. clearOutreachTabs and outreachThisPhase lists updated to include
//      "BA Performance Rollup" so the tab is properly cleared/recreated each Phase 3.
//
// KNOWN OPEN ISSUES (queued for later):
//   - writeTLOutreach reproducible Sheets timeout (root cause investigation TBD)
//   - Watchdog 25-min ceiling fires too early on long Phase 3/4 runs (extend to 35)
//   - Watchdog cannot dedupe an already-running phase (only scheduled triggers)
//   - Demo Outcomes monthly rollup bug Morgan flagged
//   - Intercom comments cleanup (stale "rolling 30-day" → "rolling 6-month")
//
// ============================================================
// 🚨 HANDOFF NOTE — READ FIRST IF RESUMING IN A NEW CHAT 🚨
// ============================================================
// Current version delivered: v5.5.3 (April 30, 2026)
// Status: SHIPPED. Working file is v5.5.3 — Section 2 ceiling math is OLD/HARDCODED.
//
// PENDING — Section 2 "Capacity Ceiling by TL Type" needs rebuild:
//
// What Judy is actually trying to model (her words):
//   "How much more time will solo BAs without team mgmt have, and what's a reasonable
//    workload? We're concerned we may be giving too much to one TL and not enough to
//    another. Some TLs are crying — could be overload, could be personality. We need
//    numbers and data to show what's possible and what's too much."
//
// Three operational questions Judy wants answered:
//   Q1: How many orgs is "too many" — where does work start to fall through cracks?
//   Q2: Is the current 1,313-org split across 6 BAs fair? (Range: 148 to 308 today)
//   Q3: Did the PM transition actually unlock real org capacity, and how much?
//
// MY v5.5.4 ATTEMPT WAS WRONG (rolled back, do not restore).
// I incorrectly capped Solo and Paired BA at the same 116 orgs because I made the
// call-slot limit a hard ceiling on org count. Judy correctly pushed back: a Solo BA
// with NO team mgmt should have MORE org capacity than one with team mgmt, because
// they have all 141.9h available. The call-slot constraint caps CALLS per month, not
// orgs — most of an org book doesn't need a monthly call (only T1 actives do).
//
// PROPOSED CORRECT FRAMING (awaiting Judy's confirmation before coding):
//   - Show 3-4 TL types: Solo BA no-team, Solo BA with team (Mauricio), Paired BA, PM
//   - Show three thresholds per type: Healthy / Stretched / Critical
//     (suggested 80% / 100% / 115% of available time, but Judy needs to weigh in)
//   - Healthy ceiling = pro-facing time ÷ avg minutes per org × 0.80
//   - Show call-slot limit (129) as a CALLOUT, not a ceiling — "above this you must
//     triage who gets calls vs async"
//   - PM measured separately in BKs managed (not orgs)
//
// QUESTIONS STILL OPEN FOR JUDY (must ask before coding Section 2 rebuild):
//   1. Are Healthy/Stretched/Critical the right labels?
//   2. Are 80%/100%/115% the right thresholds?
//   3. Should there be a 4th row for "Solo BA no team mgmt" (no one fits today but
//      shows what's possible)?
//   4. T1/T2/T3 mix: my model uses 20%/60%/20% — is that right? Should it vary by TL?
//
// SEPARATE CONCERN JUDY RAISED:
//   Caleb and Caitlin are reportedly "in the upper 200s" for org count in real life,
//   but the report shows Caitlin=148, Caleb=186. Three possibilities to investigate:
//     (a) Data tab IMPORTRANGE is stale — check Product team's source
//     (b) Recent reassignment hasn't propagated yet
//     (c) Script bug — orgs tagged to PM email (Anna for Caleb, Shai for Caitlin)
//         not being rolled up to BA via getTeamGroupKey
//   Have Judy filter the Data tab by TEAM_LEADER_EMAIL to confirm whether (c) is the
//   issue before assuming it's (a) or (b).
//
// OTHER PENDING WORK (lower priority than Section 2 rebuild):
//   - v5.6: Soraya/Dustin May 1 cutover logic (today is May 1, so this is timely)
//   - Phase 2: Full roster integration (loadRosterMap shipped in v5.5.2 but only
//     wired into Section 5b PM Capacity + TL Scorecard PM block; full role-translation
//     layer for TL-Standard+Outreach → BA/PM at runtime not yet built)
//
// FILE STATE: /home/claude/ProRequestsAnalysis_v5_4.gs is v5.5.3 (clean baseline)
// LAST DELIVERED: /mnt/user-data/outputs/ProRequestsAnalysis_v5_5_3.gs
// ============================================================

// ============================================================
// MAINTENANCE BOOKKEEPING OPERATIONS v5.5 — Google Apps Script
// ============================================================
// CHANGES FROM v5.4:
//   - NEW: Intercom chat engagement integration (from external workbook)
//   - NEW: loadIntercomData() reads Intercom_Actions tab from MBO Data Source
//   - NEW: Chat Replies (30d) + Chat Days Since Reply columns on Org Detail
//   - NEW: Chat Engagement section in distributed sheets' Legend tab
//   - NEW: loadCommsData skipChat param — avoids double-counting chats
//   - DATA_SOURCE_WORKBOOK_ID constant for external workbook reads
//   - Automation/Fin AI replies filtered out; only roster teammate replies count
//
// EXTERNAL DATA SOURCE:
//   Workbook: "MBO Data Source" (ID: 18yUjT6BjAAU5HTBoBxChbMfM5skNCS08QBwdfZWJ5VM)
//     Tab: Intercom_Actions         — rolling 30-day export (read by script)
//     Tab: Intercom_Actions_Archive — 12-month historical (reference only)
//   Data format: Intercom Reporting Dataset "Conversation Actions" export, 62 cols
//
// CHANGES FROM v5.3 (v5.4 — retained):
//   - 4 separate run buttons to avoid 6-min execution timeout
//   - Shared buildRecords helper; _History loaded once via histDataCache
//   - TL Scorecard redesigned with side-by-side BA/PM blocks
//   - Call subtypes (Connected/Voicemail/NoAnswer) parsed from Subject
//   - Talk minutes computed from Connected/Disconnected Time
//   - Engaged pros metric = reply emails + connected calls + inbound SMS + attended demos
//   - loadWinDates() for 30-day first-contact check
//
// ONBOARDING STATUS LOGIC:
//   Good Standing  = Attended, Booked, Re-Scheduled (onboarding is on track)
//   Needs Action   = Missed, Cancelled (pro still needs onboarding scheduled)
//   No Record      = org not found in onboarding tab at all
//
// 5-TIER SYSTEM (based on combined Pending BKer: Doc + Txn):
//   Completed        = Total pending went to 0 AND worst aging did not increase
//   Cherry Picking   = Total pending went to 0 BUT worst aging increased
//   Partial Progress = Total pending decreased but not yet at 0
//   Zero Movement    = Total pending unchanged
//   Got Worse        = Total pending increased
// ============================================================

// ============================================================
// TEAM STRUCTURE — BA/PM Pairs
// ============================================================
// Each entry: { email, name, role }
// role: "BA" = Bookkeeping Adviser (Pro Outreach), "PM" = Project/People Manager
// paired: email of the other TL in the pair (null if solo)
//
// v5.5 (Apr 30): Reorganized to BA/PM pairs. Lucia Maynez removed (departed company).
// Soraya/Dustin now reflected as BA/PM pair (Soraya=BA outreach, Dustin=PM team mgmt).
// Mauricio remains the only solo BA in either pod.
//
// NOTE: This array is the FALLBACK roster, used when the Roster tab is missing or
// the IMPORTRANGE from INHA_Roster_v1 is unavailable. The runtime roster (when
// loaded from sheet) overwrites these globals — see refreshRosterFromSheet().

var JUDY_TEAM = [
  { email: 'caleb.wireman@housecallpro.com',   name: 'Caleb Wireman',  role: 'BA', paired: 'anna.espinosa@housecallpro.com' },
  { email: 'anna.espinosa@housecallpro.com',   name: 'Anna Espinosa',  role: 'PM', paired: 'caleb.wireman@housecallpro.com' },
  { email: 'caitlin.mcmanus@housecallpro.com', name: 'Caitlin McManus',role: 'BA', paired: 'shai.bacani@housecallpro.com' },
  { email: 'shai.bacani@housecallpro.com',     name: 'Shai Bacani',    role: 'PM', paired: 'caitlin.mcmanus@housecallpro.com' },
  { email: 'soraya.volcy@housecallpro.com',    name: 'Soraya Volcy',   role: 'BA', paired: 'dustin.edwards@housecallpro.com' },
  { email: 'dustin.edwards@housecallpro.com',  name: 'Dustin Edwards', role: 'PM', paired: 'soraya.volcy@housecallpro.com' }
];

var KAREN_TEAM = [
  { email: 'lisa.horner@housecallpro.com',           name: 'Lisa Horner',            role: 'BA', paired: 'vaughn.merry@housecallpro.com' },
  { email: 'vaughn.merry@housecallpro.com',          name: 'Vaughn Merry',           role: 'PM', paired: 'lisa.horner@housecallpro.com' },
  { email: 'kandyse.bertrand@housecallpro.com',      name: 'Kandyse Bertrand',       role: 'BA', paired: 'kelsey.jackson@housecallpro.com' },
  { email: 'kelsey.jackson@housecallpro.com',        name: 'Kelsey Jackson',         role: 'PM', paired: 'kandyse.bertrand@housecallpro.com' },
  { email: 'mauricio.pantojaramon@housecallpro.com', name: 'Mauricio Pantoja Ramon', role: 'BA', paired: null }
];

// Flat arrays for backward-compatible manager lookups
var JUDY_TLS = JUDY_TEAM.map(function(t) { return t.email; });
var KAREN_TLS = KAREN_TEAM.map(function(t) { return t.email; });
var ALL_TEAM = JUDY_TEAM.concat(KAREN_TEAM);

// Build lookup maps
var TL_INFO = {};  // email → { name, role, paired, manager }
for (var i = 0; i < ALL_TEAM.length; i++) {
  var t = ALL_TEAM[i];
  TL_INFO[t.email] = {
    name: t.name,
    role: t.role,
    paired: t.paired,
    manager: JUDY_TLS.indexOf(t.email) >= 0 ? 'Judy' : 'Karen'
  };
}

// Build pair groups: BA email → { baEmail, pmEmail, baName, pmName, tabName }
var PAIR_GROUPS = {};
for (var i = 0; i < ALL_TEAM.length; i++) {
  var t = ALL_TEAM[i];
  if (t.role === 'BA' && t.paired) {
    var pmInfo = TL_INFO[t.paired];
    PAIR_GROUPS[t.email] = {
      baEmail: t.email,
      pmEmail: t.paired,
      baName: t.name,
      pmName: pmInfo ? pmInfo.name : shortName(t.paired),
      tabName: t.name  // Tab is named after the BA
    };
    // Also map the PM email back to this pair
    PAIR_GROUPS[t.paired] = PAIR_GROUPS[t.email];
  }
}

// All TL emails who do outreach (for Comms filtering) — all TLs, both BA and PM
var OUTREACH_TLS = ALL_TEAM.map(function(t) { return t.email; });

var COL = {
  PRIMARY_KEY:0, NAME:1, ORG_ID:2, REQUEST_TYPE:3, BK_EMAIL:4, TL_EMAIL:5,
  OPEN_VOLUME:6, PENDING_BK:7, OLDEST_DAYS:8, MEAN_AGE:9, MEDIAN_AGE:10,
  PRO_RESOLVE_DAYS:11, BK_RESOLVE_DAYS:12
};

// ============================================================
// CALL TRACKING CONSTANTS (v5.4)
// ============================================================
var CALL_CONTACT_THRESHOLD_SECONDS = 60;  // Duration >= this = Contact Made
var MDS_RESPONSE_FLAG_DAYS = 30;          // Sr. BK response > this = not updating monthly
var RETURN_CALL_WINDOW_DAYS = 3;          // Inbound within X days of outbound = return call credit

// ============================================================
// COMMS & DEMOS TAB COLUMN MAPPINGS
// ============================================================
// Comms tab = Salesforce Tasks report (Activities: calls, emails, texts, chats)
// Layout: Assigned To: Full Name | Org ID | Account Name | Subject | Created Date | Date | Completed Date/Time
var COMMS_COL = {
  OWNER_NAME: 0,    // Column A: Assigned To: Full Name
  ORG_ID: 1,        // Column B: Org ID
  ACCOUNT: 2,       // Column C: Account Name
  SUBJECT: 3,       // Column D: Subject (parsed for activity type)
  CREATED: 4,       // Column E: Created Date
  DATE: 5,          // Column F: Date (activity date — primary)
  COMPLETED:         6,   // Column G: Completed Date/Time
  CONNECTED_TIME:    7,   // Column H: Connected Time   ← NEW v5.4
  DISCONNECTED_TIME: 8    // Column I: Disconnected Time ← NEW v5.4
};

// Demos tab = Salesforce Demos report
// ACTUAL layout (verified from report headers — NOTE: no Org ID column in this report):
// A(0)  Owner: Full Name
// B(1)  Status
// C(2)  Booked For Date/Time   ← primary date used
// D(3)  Account Name           ← used to look up Org ID via accountToOrgId map
// E(4)  Type
// F(5)  Demo
// G(6)  Case: Case Number
// H(7)  Last Modified By: Full Name
// I(8)  Onboarding Rep
// J(9)  Booked On Date/Time
// K(10) Last Modified Date
// L(11) Contact: Full Name
var DEMOS_COL = {
  OWNER_NAME:    0,   // Column A: Owner: Full Name
  STATUS:        1,   // Column B: Status (Attended, Booked, Cancelled, etc.)
  BOOKED_DATE:   2,   // Column C: Booked For Date/Time — PRIMARY DATE
  ACCOUNT:       3,   // Column D: Account Name — used to resolve Org ID
  TYPE:          4,   // Column E: Type
  DEMO_ID:       5,   // Column F: Demo
  CASE:          6,   // Column G: Case: Case Number
  LAST_MOD_BY:   7,   // Column H: Last Modified By: Full Name
  ONBOARDING_REP:8,   // Column I: Onboarding Rep
  BOOKED_ON:     9,   // Column J: Booked On Date/Time
  LAST_MOD_DATE: 10,  // Column K: Last Modified Date
  CONTACT:       11   // Column L: Contact: Full Name
  // No Org ID column in this report — org resolved via Account Name lookup
};

// Valid demo statuses — only these count as outreach
var VALID_DEMO_STATUSES = ["attended", "booked", "re-scheduled"];

// ============================================================
// ONBOARDING TAB COLUMN MAPPINGS (v5.3)
// ============================================================
// Tab: "Onboarding" — IMPORTRANGE from onboarding document
// Layout: Case Number | Account Name | Type | Date/Time Opened | Date/Time Closed |
//         Demo Owner Full Name | Demo Booked For Date/Time | Demo Status | Org ID
var ONBOARDING_COL = {
  CASE_NUMBER:  0,   // Column A: Case Number
  ACCOUNT:      1,   // Column B: Account Name
  TYPE:         2,   // Column C: Type
  DATE_OPENED:  3,   // Column D: Date/Time Opened
  DATE_CLOSED:  4,   // Column E: Date/Time Closed
  OWNER_NAME:   5,   // Column F: Demo Owner Full Name
  BOOKED_DATE:  6,   // Column G: Demo Booked For Date/Time — PRIMARY DATE
  STATUS:       7,   // Column H: Demo Status
  ORG_ID:       8    // Column I: Org ID
};

// Onboarding statuses — determines good standing vs. needs action
// Good Standing: pro has onboarding on track
var ONBOARDING_GOOD_STATUSES = ["attended", "booked", "re-scheduled"];
// Needs Action: pro still needs onboarding scheduled/completed
var ONBOARDING_NEEDS_ACTION_STATUSES = ["missed", "cancelled"];

// ============================================================
// RETENTION_RAW TAB COLUMN MAPPINGS
// ============================================================
// Tab: "Retention_Raw" — IMPORTRANGE from retention workbook
// Same columns as the retention script output:
// A(0) Date/Time Opened
// B(1) Case Number
// C(2) Status
// D(3) Cancellation Request
// E(4) Account Name
// F(5) Org ID
var RETENTION_COL = {
  DATE_OPENED:          0,   // Column A: Date/Time Opened
  CASE_NUMBER:          1,   // Column B: Case Number
  STATUS:               2,   // Column C: Status
  CANCELLATION_REQUEST: 3,   // Column D: Cancellation Request
  TYPE:                 4,   // Column E: Type
  VERTICAL:             5,   // Column F: Vertical
  ACTUAL_SEGMENT:       6,   // Column G: Actual Segment
  ACCOUNT:              7,   // Column H: Account Name
  ORG_ID:               8,   // Column I: Org ID
  PLAN_TYPE:            9,   // Column J: Plan Type
  ACCOUNT_PLAN_TYPE:    10,  // Column K: Account Plan Type
  CANCELLATION_NOTES:   11,  // Column L: Cancellation Notes
  DATE_CLOSED:          12   // Column M: Date/Time Closed (v5.5.4 — added with live MBO Data Source feed)
};

// v5.5.4 Retention status taxonomy — Status column has exactly 6 values.
// Open states (the team is actively working — counts toward retention workload):
//   New, In Progress, To Be Churned, Unresponsive
// Closed states:
//   Closed - Saved      → win (retention save)
//   Closed - Canceled   → loss (org left)
// Per Judy: ANY case with Status "To Be Churned" or "Closed - Canceled" flags the org
// as DETACH (regardless of date). Trust that successful returns are marked
// "Closed - Saved" — so a lingering "Closed - Canceled" means they really did leave.
// If a flagged org STILL has open requests in the Data tab, that's an unbilled-work
// risk: surface it as a priority alert.
var RETENTION_STATUS_OPEN       = ["new", "in progress", "to be churned", "unresponsive"];
var RETENTION_STATUS_SAVED      = ["closed - saved"];
var RETENTION_STATUS_LOST       = ["closed - canceled", "closed - cancelled"];  // accept both spellings
var RETENTION_STATUS_DETACHING  = ["to be churned", "closed - canceled", "closed - cancelled"];

// In-scope filter: Plan Type (col J) must contain one of these keywords (case-insensitive).
// Anything else is dropped before retention data is aggregated — the org never
// appears in retention metrics. Per Judy: only Plan Type matters, NOT Account Plan Type.
var RETENTION_INSCOPE_PLAN_KEYWORDS = ["accounting", "bench migrator"];

// ============================================================
// SMS_HISTORY TAB COLUMN MAPPINGS (v5.5.4)
// ============================================================
// Tab: "SMS_History" — manually pasted export until live MBO Data Source feed exists.
// Authoritative source for SMS volume; Tasks All Time SMS rows are skipped when
// this tab is populated to avoid double-count (parallel to Intercom/chat handling).
// Headers (per Judy's report):
//   A: Record number
//   B: Direction              ("Inbound" / "Outbound")
//   C: Account: Account Name
//   D: Account: Org ID
//   E: CreatedOn              ← primary date
//   F: SMS History: Owner Name
var SMS_HISTORY_COL = {
  RECORD_NUMBER: 0,
  DIRECTION:     1,
  ACCOUNT:       2,
  ORG_ID:        3,
  CREATED_ON:    4,
  OWNER_NAME:    5
};

// ============================================================
// PRO EMAIL TAB COLUMN MAPPINGS
// ============================================================
// Two static export tabs — manually refreshed from Asana portfolio exports.
// Both tabs have the same key fields but at different column positions.
// Strategy: use Pro Preference Email first; fall back to Pro Contact.
//
// Tab: "Maintenance_Pending" (44 columns)
var PRO_EMAIL_PENDING_COL = {
  NAME:        0,   // Column A:  Project Name
  PRO_CONTACT: 33,  // Column AH: Pro Contact — always used as the email source
  ORG_ID:      35   // Column AJ: Org ID
};

// Tab: "Maintenance_Projects" (51 columns)
var PRO_EMAIL_PROJECTS_COL = {
  NAME:        0,   // Column A:  Project Name
  PRO_CONTACT: 35,  // Column AJ: Pro Contact — always used as the email source
  ORG_ID:      38   // Column AM: Org ID
};

// ============================================================
// INTERCOM CONVERSATION ACTIONS — v5.5 NEW
// ============================================================
// Data lives in an EXTERNAL workbook (MBO Data Source) to avoid bloating
// the main workbook with 2M+ cells. Script reads it directly via
// SpreadsheetApp.openById().
//
// External workbook: "MBO Data Source" (ID below)
//   Tab: "Intercom_Actions"         — rolling 30-day export (what script reads)
//   Tab: "Intercom_Actions_Archive" — 12-month historical (reference only, not read)
//
// Column layout (54 cols) from Intercom Reporting Dataset export.
// Only the columns we actually use are mapped below.
var INTERCOM_COL = {
  CONVERSATION_ID:        0,   // A
  CONVERSATION_STARTED:   1,   // B
  CHANNEL:                2,   // C: Chat / iOS App / Email / Android App
  COMPANY_ID:            21,   // V: primary org key
  COMPANY_NAME:          22,   // W
  ACTION_TIME:           29,   // AD: PRIMARY action timestamp
  TEAMMATE_ASSIGNED:     34,   // AI: "Teammate assigned when action performed"
  ACTION_ID:             35,   // AJ
  ACTION_TYPE:           36,   // AK: Reply / Assignment / Close / Note / etc.
  RESPONSE_TIME_S:       37,   // AL: raw response time
  RESPONSE_TIME_OFFICE:  38,   // AM: within office hours
  AUTOMATION:            53    // BB: Action performed by automation
};

// External workbook ID (MBO Data Source — renamed from [SOURCE] Salesforce INHA all comms)
var DATA_SOURCE_WORKBOOK_ID = "18yUjT6BjAAU5HTBoBxChbMfM5skNCS08QBwdfZWJ5VM";

// Name → Email lookup for mapping Salesforce Full Names back to TL email
// Keys are LOWERCASE for case-insensitive matching
var NAME_TO_EMAIL = {};
for (var i = 0; i < ALL_TEAM.length; i++) {
  var t = ALL_TEAM[i];
  NAME_TO_EMAIL[t.name.toLowerCase()] = t.email;
  // v5.5: auto-register Intercom-style "First LastInitial" alias.
  // Intercom exports names as "Caitlin M" rather than "Caitlin McManus".
  // Generate the short form from the full name so matching works without
  // manually maintaining aliases.
  var parts = t.name.trim().split(/\s+/);
  if (parts.length >= 2) {
    var intercomAlias = parts[0] + " " + parts[parts.length - 1].charAt(0);
    NAME_TO_EMAIL[intercomAlias.toLowerCase()] = t.email;
  }
}
// Add aliases for names that appear differently in Salesforce:
// (Caitlin Felice is a manager, not a TL — intentionally NOT mapped)
// Add any other variations below if the completion dialog flags unmatched names:
// NAME_TO_EMAIL["some other name"] = "their.email@housecallpro.com";

// v5.5: Mauricio Pantoja Ramon's Intercom name is "Mauricio P" (middle name as
// primary last), but the auto-generator picks "Mauricio R" from the final word.
// Explicit override so his chat replies attribute correctly.
NAME_TO_EMAIL["mauricio p"] = "mauricio.pantojaramon@housecallpro.com";

function resolveOwnerEmail(fullName) {
  if (!fullName || fullName === "") return null;
  var lookup = fullName.trim().toLowerCase();
  if (NAME_TO_EMAIL[lookup]) return NAME_TO_EMAIL[lookup];
  // Partial match — only fires when one name fully contains the other
  // (handles truncated names or middle names, but requires significant overlap)
  var keys = Object.keys(NAME_TO_EMAIL);
  for (var i = 0; i < keys.length; i++) {
    if (lookup.indexOf(keys[i]) === 0 || keys[i].indexOf(lookup) === 0) {
      return NAME_TO_EMAIL[keys[i]];
    }
  }
  return null;
}

// Strict version — exact match only, no partial matching.
// Used for Demos All Time where Salesforce should always provide full names.
// Prevents non-roster names from accidentally matching via prefix overlap.
function resolveOwnerEmailStrict(fullName) {
  if (!fullName || fullName === "") return null;
  return NAME_TO_EMAIL[fullName.trim().toLowerCase()] || null;
}

var HISTORY_TAB = "_History";

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Maintenance Bookkeeping Ops")
    .addItem("🚀  Run Full Analysis (recommended — runs in background)", "runFullAnalysis")
    .addSeparator()
    .addItem("📊  Run Core Accountability  (~2 min)",    "runCoreAnalysis")
    .addItem("🧪  Run Core (no snapshot — dev/test)",    "runCoreAnalysisNoSnapshot")
    .addItem("📋  Refresh TL Detail Tabs  (~2-3 min)",  "runTLTabsOnly")
    .addItem("📞  Run Outreach Analysis  (~2-3 min)",   "runOutreachAnalysis")
    .addSeparator()
    .addItem("📨  Distribute to TL Sheets",             "manualDistribute")
    .addSeparator()
    .addSubMenu(SpreadsheetApp.getUi().createMenu("🔁  Resume Full Analysis from…")
      .addItem("Phase 2 — TL Detail Tabs",        "resumeFromPhase2")
      .addItem("Phase 3 — Outreach Analytics",    "resumeFromPhase3")
      .addItem("Phase 4 — Capacity Model",        "resumeFromPhase4")
      .addItem("Phase 5 — TL Distribution",       "resumeFromPhase5"))
    .addItem("🛑  Cancel Scheduled Phases",      "cancelScheduledPhases")
    .addItem("♻️  Reset Auto-Retry State (rare emergency)", "resetRetryState")
    .addSeparator()
    .addSubMenu(SpreadsheetApp.getUi().createMenu("🌙  Auto-Triggers (set & forget)")
      .addItem("✅  Setup Nightly Auto-Run (3 AM daily)",       "setupNightlyAutoRun")
      .addItem("❌  Remove Nightly Auto-Run",                    "removeNightlyAutoRun")
      .addSeparator()
      .addItem("✅  Setup Monthly Pro Responsiveness (1st @ 6 AM)", "setupMonthlyProResponsiveness")
      .addItem("❌  Remove Monthly Pro Responsiveness",             "removeMonthlyProResponsiveness")
      .addSeparator()
      .addItem("📞  Run Pro Responsiveness Now (manual)",        "runProResponsivenessNow")
      .addItem("🔍  Show Auto-Trigger Status",                   "showAutoTriggerStatus"))
    .addSeparator()
    .addItem("Clear Output Tabs (keep history)",        "clearOutputTabs")
    .addItem("🛠 Repair Workbook (fix stale sheet ID errors)", "repairWorkbook")
    .addItem("View Snapshot History",                   "showSnapshotHistory")
    .addItem("Clean Up Duplicate Snapshots",            "purgeHistoryDuplicates")
    .addItem("🧹 Prune Old Snapshots (monthly maintenance)", "pruneOldSnapshotsMenu")
    .addItem("Delete All History",                      "deleteHistory")
    .addItem("View Team Structure",                     "showTLConfig")
    .addToUi();
}

// ============================================================
// 🚀 ORCHESTRATOR — Chained Trigger Architecture (v5.5.4)
// ============================================================
// PROBLEM: The full analysis takes 15-25 minutes of work, but Apps Script
// kills any single execution after 6 minutes. Pre-orchestrator approach
// (one big function that does everything) hit the 30-minute hard ceiling.
//
// SOLUTION: Split the work into 5 phases. Each phase finishes by scheduling
// the next phase as a time-based trigger that fires 30 seconds later in a
// fresh execution window. Each phase gets its own clean 6-minute budget.
//
// USER EXPERIENCE: Press one button. Walk away. Get a completion email
// when the whole pipeline finishes (~25 min total wall time).
//
// PHASES:
//   1. Core Accountability  — BK Scorecard, Aging, Detach, MDS, Sr.BK, Retention, WoW
//   2. TL Detail Tabs       — Trend History + 6 per-TL tabs in master workbook
//   3. Outreach Analytics   — TL Outreach, Demos, TL Scorecard, Pro Resp, Exec Dashboard
//   4. Capacity Model       — Capacity Model tab (heaviest single writer)
//   5. TL Distribution      — Per-TL Google Sheets + email notifications
//
// FAILURE HANDLING: If a phase fails, the error is logged and the next phase
// is still scheduled. The completion email reports which phases succeeded
// and which failed. Use Resume from Phase N to retry a failed phase.
// ============================================================

var ORCH_PROP_RUN_ID    = "orch_run_id";        // unique run identifier (timestamp)
var ORCH_PROP_START     = "orch_start_time";    // overall wall-clock start
var ORCH_PROP_LOG       = "orch_log";           // accumulated phase log (JSON array)
var ORCH_PROP_USER      = "orch_user_email";    // who started the run (for email)
var ORCH_TRIGGER_PREFIX = "orchPhase";          // trigger handler function names: orchPhase2, orchPhase3...
var ORCH_PHASE_DELAY_MS = 30 * 1000;            // 30 seconds between phase starts

// ----- ENTRY POINT -----
function runFullAnalysis() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var props = PropertiesService.getScriptProperties();

  // Confirm with user before kicking off
  var res = ui.alert("🚀 Run Full Analysis",
    "This runs all 5 phases of the analysis in the background. Total wall time: about 20-25 minutes.\n\n" +
    "You can close this tab after starting — the pipeline runs on Google's servers.\n" +
    "You'll receive an email when it completes.\n\n" +
    "Continue?",
    ui.ButtonSet.YES_NO);
  if (res !== ui.Button.YES) return;

  // Cancel any leftover scheduled phases from a prior run
  cancelScheduledPhases(true);

  // Initialize run state
  var runId = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd_HH-mm-ss");
  var userEmail = Session.getActiveUser().getEmail() || "";
  props.setProperty(ORCH_PROP_RUN_ID, runId);
  props.setProperty(ORCH_PROP_START, new Date().toISOString());
  props.setProperty(ORCH_PROP_LOG, JSON.stringify([]));
  props.setProperty(ORCH_PROP_USER, userEmail);

  Logger.log("🚀 Full Analysis started — runId=" + runId + " user=" + userEmail);

  // v5.5.4: Phase 1 runs in this execution. Even if it fails, Phase 2 is still
  // scheduled — a transient Sheets timeout in Phase 1 shouldn't kill the entire
  // pipeline. Phase 2 reloads data fresh, so partial Phase 1 failures are recoverable.
  // The completion email at end of Phase 5 reports which phases succeeded/failed.
  try {
    orchPhase1_Core();
    appendOrchLog("✅ Phase 1: Core Accountability — completed inline");
  } catch (e) {
    appendOrchLog("⚠️ Phase 1 hit error (Phase 2 will continue anyway): " + e.message);
    Logger.log("⚠️ Phase 1 inline error: " + e.message);
  }
  schedulePhase(2);

  ui.alert("🚀 Started",
    "Full Analysis is running in the background.\n\n" +
    "Phase 1 will complete shortly. Phases 2-5 will run automatically over the next ~20 minutes.\n\n" +
    "You'll receive an email at " + userEmail + " when finished.\n\n" +
    "It is safe to close this tab.",
    ui.ButtonSet.OK);
}

// ----- PHASE WRAPPERS (called by triggers) -----
// Each wrapper: (1) does its work via try/catch, (2) appends to orch log,
// (3) schedules next phase OR sends completion email if final phase.
function orchPhase2() { runOrchPhase(2, "TL Detail Tabs",     orchPhase2_TLDetail); }
function orchPhase3() { runOrchPhase(3, "Outreach Analytics", orchPhase3_Outreach); }
function orchPhase4() { runOrchPhase(4, "Capacity Model",     orchPhase4_CapacityModel); }
function orchPhase5() { runOrchPhase(5, "TL Distribution",    orchPhase5_Distribution); }

function runOrchPhase(phaseNum, label, fn) {
  var t0 = new Date();
  var props = PropertiesService.getScriptProperties();

  // v5.6.0: DUPLICATE-CASCADE DEFENSIVE LOCK
  // ============================================
  // Per-phase mutex with stale detection. Prevents the same phase from
  // running twice if multiple triggers fire it (the bug surfaced overnight
  // 5/7/26 when Phase 3 timed out and the retry cascade caused Phases 3, 4,
  // 5 to each run twice).
  //
  // Lock policy:
  //   - If lock exists AND was set < 30 min ago → another instance is in
  //     flight (or just finished but didn't release for some reason). Exit
  //     silently to avoid duplicate work.
  //   - If lock exists AND was set > 30 min ago → stale (V8 crashed mid-work
  //     before releaseable). Log warning, override and proceed.
  //   - If lock doesn't exist → set lock and proceed.
  //
  // Lock is released on success path AND on caught-failure path AND on the
  // give-up branch. If V8 crashes before release, the 30-min stale window
  // means the next legitimate retry can proceed.
  var lockKey = "orch_phase" + phaseNum + "_lock";
  var existingLock = props.getProperty(lockKey);
  if (existingLock) {
    try {
      var lockData = JSON.parse(existingLock);
      var lockAgeMs = Date.now() - new Date(lockData.startTime).getTime();
      var STALE_LOCK_MS = 30 * 60 * 1000;  // 30 minutes
      if (lockAgeMs < STALE_LOCK_MS) {
        Logger.log("🔒 Phase " + phaseNum + " lock held by run " + lockData.runId +
                   " (age " + Math.round(lockAgeMs / 1000) + "s) — exiting to prevent duplicate execution.");
        appendOrchLog("🔒 Phase " + phaseNum + " skipped (lock held)");
        return;
      } else {
        Logger.log("⚠️ Phase " + phaseNum + " stale lock detected (age " + Math.round(lockAgeMs / 60000) +
                   " min) — overriding. Prior run likely crashed before release.");
      }
    } catch (eL) {
      Logger.log("⚠️ Phase " + phaseNum + " lock unparseable, overriding: " + eL.message);
    }
  }
  var thisRunId = props.getProperty(ORCH_PROP_RUN_ID) || "(unknown)";
  props.setProperty(lockKey, JSON.stringify({
    startTime: new Date().toISOString(),
    runId: thisRunId,
    phaseNum: phaseNum
  }));

  // v5.5.5: Track attempt count for this phase
  var attemptKey = "orch_phase" + phaseNum + "_attempt";
  var attempt = parseInt(props.getProperty(attemptKey) || "0") + 1;
  props.setProperty(attemptKey, String(attempt));

  Logger.log("▶️ Phase " + phaseNum + " (" + label + ") starting [attempt " + attempt + "]…");
  if (attempt > 1) {
    appendOrchLog("🔁 Phase " + phaseNum + " retrying (attempt " + attempt + ")");
  }

  // Clean up the trigger that just fired this phase (must happen BEFORE
  // scheduling the watchdog, otherwise the cleanup would also delete the
  // watchdog since they share a handler name).
  cleanupFiredTrigger(ORCH_TRIGGER_PREFIX + phaseNum);

  // v5.5.5: Schedule a self-retry watchdog ONLY on first attempt.
  // After ORCH_MAX_ATTEMPTS, no more auto-retries — failure surfaces normally.
  var retryTriggerId = null;
  if (attempt < ORCH_MAX_ATTEMPTS) {
    try {
      retryTriggerId = scheduleRetryWatchdog(phaseNum);
    } catch (e) {
      // Trigger creation can fail if we're at the trigger limit (20).
      // Log it but proceed anyway — worst case is no auto-retry on this phase.
      Logger.log("⚠️ Could not schedule watchdog for Phase " + phaseNum + ": " + e.message);
    }
  }

  // ----- DO THE WORK -----
  // If fn() throws a normal exception, the catch block runs.
  // If fn() crashes the V8 engine (INTERNAL error), neither catch nor
  // any line after fn() runs — but the watchdog is already queued and
  // will fire in 25 min to retry.
  var workSucceeded = false;
  var workError = null;
  try {
    fn();
    workSucceeded = true;
  } catch (e) {
    workError = e;
  }

  if (workSucceeded) {
    // SUCCESS PATH
    var ms = new Date() - t0;
    appendOrchLog("✅ Phase " + phaseNum + " (" + label + ") — " + Math.round(ms/1000) + "s");
    Logger.log("✅ Phase " + phaseNum + " complete in " + Math.round(ms/1000) + "s");

    // Clean up our own watchdog (we made it through, retry not needed)
    if (retryTriggerId) cleanupTriggerById(retryTriggerId);

    // Reset attempt counter for next run
    props.deleteProperty(attemptKey);

    // v5.6.0: release the phase mutex lock — work completed successfully
    props.deleteProperty(lockKey);

    // If this is a successful retry (attempt > 1), notify the operator
    if (attempt > 1) {
      sendAutoRetryNotificationEmail(phaseNum, label, attempt, true, null);
    }
  } else {
    // CAUGHT FAILURE PATH (real bug or non-INTERNAL error)
    var ms2 = new Date() - t0;
    appendOrchLog("❌ Phase " + phaseNum + " (" + label + ") FAILED after " + Math.round(ms2/1000) + "s: " + workError.message);
    Logger.log("❌ Phase " + phaseNum + " FAILED: " + workError.message);

    if (isInternalError(workError) && attempt < ORCH_MAX_ATTEMPTS) {
      // Caught an INTERNAL-class error AND we have retries left.
      // Leave the watchdog in place so it fires later. Don't clean it up.
      Logger.log("⚠️ INTERNAL error caught — watchdog will retry Phase " + phaseNum + " in ~25 min.");
      appendOrchLog("⚠️ Phase " + phaseNum + " auto-retry scheduled (caught INTERNAL error)");
      // v5.6.0: release the lock so the watchdog retry can acquire it.
      // Caught failure means the work didn't run to completion but did finish —
      // releasing the lock is correct here (we're not still mid-execution).
      props.deleteProperty(lockKey);
    } else {
      // Either a real bug, or we've already retried — give up.
      // Clean up the watchdog so it doesn't fire pointlessly.
      if (retryTriggerId) cleanupTriggerById(retryTriggerId);
      props.deleteProperty(attemptKey);
      // v5.6.0: release the lock — we're done with this phase, success or not.
      props.deleteProperty(lockKey);

      // If this is the second attempt failing, notify the operator
      if (attempt >= ORCH_MAX_ATTEMPTS) {
        sendAutoRetryNotificationEmail(phaseNum, label, attempt, false, workError.message);
      }
    }
  }

  // Schedule next phase OR send completion email
  // (Only happens on the success path or caught-non-retry path. If the engine
  // crashed, this code never runs — the watchdog handles continuation.)
  if (phaseNum < 5) {
    schedulePhase(phaseNum + 1);
  } else {
    sendOrchCompletionEmail(false);
  }
}

// ----- PHASE IMPLEMENTATIONS -----
// Each phase is independent: it loads the data it needs from the workbook
// (rather than relying on shared in-memory state from prior phases).
// Cost: ~30s of redundant data loading per phase. Benefit: phases are
// stateless and independently retryable.

function orchPhase1_Core() {
  // This is just runCoreAnalysis without the popup. The existing runCoreAnalysis
  // function is fully self-contained — load + write + WoW + Trend.
  // We bypass the popup by calling a helper variant that suppresses UI.
  runCoreAnalysisQuiet();
}

function orchPhase2_TLDetail() {
  runTLTabsOnlyQuiet();
}

function orchPhase3_Outreach() {
  runOutreachAnalyticsOnlyQuiet();  // Outreach minus Capacity Model (which is Phase 4)
}

function orchPhase4_CapacityModel() {
  runCapacityModelOnlyQuiet();
}

function orchPhase5_Distribution() {
  runDistributionQuiet();
}

// ----- TRIGGER HELPERS -----
function schedulePhase(phaseNum) {
  var handlerName = ORCH_TRIGGER_PREFIX + phaseNum;

  // v5.5.6: Before scheduling, delete any EXISTING triggers for this same phase.
  // Prevents the duplicate-Phase-N bug where a retry-failure path schedules the
  // next phase even though it was already scheduled by the first failure.
  // We don't want to disrupt currently-RUNNING phases — only delete queued triggers
  // that haven't fired yet. The trigger API doesn't let us check "queued vs running"
  // directly, but if the phase were running, the trigger would already be consumed.
  var existing = ScriptApp.getProjectTriggers();
  var deduped = 0;
  for (var i = 0; i < existing.length; i++) {
    if (existing[i].getHandlerFunction() === handlerName) {
      try { ScriptApp.deleteTrigger(existing[i]); deduped++; } catch (e) { /* ignore */ }
    }
  }
  if (deduped > 0) {
    Logger.log("🧹 Deduped " + deduped + " existing Phase " + phaseNum + " trigger(s) before scheduling new one");
  }

  var trigger = ScriptApp.newTrigger(handlerName)
    .timeBased()
    .after(ORCH_PHASE_DELAY_MS)
    .create();
  Logger.log("⏲ Scheduled Phase " + phaseNum + " — trigger ID=" + trigger.getUniqueId());
  appendOrchLog("⏲ Scheduled Phase " + phaseNum);
}

function cleanupFiredTrigger(handlerName) {
  // Apps Script doesn't auto-delete one-shot triggers after they fire.
  // Without this, leftover triggers accumulate in the project and eventually
  // hit the per-user trigger limit (20).
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === handlerName) {
      try { ScriptApp.deleteTrigger(triggers[i]); } catch (e) { /* ignore */ }
    }
  }
}

function cancelScheduledPhases(silent) {
  var triggers = ScriptApp.getProjectTriggers();
  var removed = 0;
  for (var i = 0; i < triggers.length; i++) {
    var name = triggers[i].getHandlerFunction();
    if (name && name.indexOf(ORCH_TRIGGER_PREFIX) === 0) {
      try { ScriptApp.deleteTrigger(triggers[i]); removed++; } catch (e) { /* ignore */ }
    }
  }
  // v5.5.5: Also clear any retry-state flags so a fresh run starts clean
  var props = PropertiesService.getScriptProperties();
  for (var p = 2; p <= 5; p++) {
    props.deleteProperty("orch_phase" + p + "_attempt");
    // v5.6.0: also clear duplicate-cascade lock keys
    props.deleteProperty("orch_phase" + p + "_lock");
  }
  Logger.log("Canceled " + removed + " scheduled phase trigger(s).");
  if (!silent) {
    SpreadsheetApp.getUi().alert("Canceled Phases",
      "Removed " + removed + " scheduled phase trigger(s).",
      SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

// ============================================================
// v5.5.5: AUTO-RETRY HELPERS
// ============================================================
// Google Apps Script occasionally emits "INTERNAL" errors that crash the
// JavaScript engine mid-execution. These are transient — a retry usually
// succeeds. Manual retries via "Resume from Phase N" worked but required
// human intervention. The watchdog pattern below makes retries automatic.
//
// HOW IT WORKS:
//   1. When a phase starts, it schedules a watchdog trigger (same handler)
//      to fire ~25 minutes later as insurance.
//   2. If the phase succeeds normally, it cancels its own watchdog before
//      moving to the next phase.
//   3. If the engine crashes (INTERNAL error), the success path never runs,
//      so the watchdog stays scheduled. 25 min later it fires, re-running
//      the phase as attempt #2.
//   4. attempt counter (in Script Properties) prevents infinite retries.
//      After attempt 2, no further watchdog is scheduled — failure is
//      reported via the completion email.
// ============================================================

var ORCH_RETRY_DELAY_MS = 25 * 60 * 1000;  // 25 minutes — generous buffer for slowest phase
var ORCH_MAX_ATTEMPTS   = 2;               // retry once, then give up

// Detect Google's transient runtime errors (vs. real code bugs).
// Real bugs (TypeError, ReferenceError, etc.) should NOT auto-retry —
// retrying a bug just wastes time and masks the problem.
function isInternalError(e) {
  if (!e || !e.message) return false;
  var msg = String(e.message);
  return msg.indexOf("INTERNAL") >= 0 ||
         msg.indexOf("unexpected error") >= 0 ||
         msg.indexOf("Service unavailable") >= 0 ||
         msg.indexOf("Service Spreadsheets") >= 0 ||
         msg.indexOf("Service error") >= 0;
}

// Delete a SPECIFIC trigger by its unique ID.
// (cleanupFiredTrigger above deletes ALL triggers with a given handler name —
// we need precise deletion so we don't accidentally remove a watchdog
// belonging to a different phase that shares the handler family.)
function cleanupTriggerById(triggerId) {
  if (!triggerId) return;
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getUniqueId() === triggerId) {
      try { ScriptApp.deleteTrigger(triggers[i]); } catch (e) { /* ignore */ }
      return;
    }
  }
}

// Schedule a self-retry trigger for the given phase, ~25 min in the future.
// Returns the trigger's unique ID so the success path can clean it up.
function scheduleRetryWatchdog(phaseNum) {
  var handlerName = ORCH_TRIGGER_PREFIX + phaseNum;
  var trigger = ScriptApp.newTrigger(handlerName)
    .timeBased()
    .after(ORCH_RETRY_DELAY_MS)
    .create();
  var tid = trigger.getUniqueId();
  Logger.log("⏰ Watchdog scheduled for Phase " + phaseNum + " — trigger ID=" + tid + " (fires in 25 min)");
  return tid;
}

// Notify operator that an auto-retry happened. Sent only when the retry
// succeeds OR when both attempts fail. The completion email at end of
// Phase 5 still arrives separately — this is just an early heads-up
// so the operator knows the system self-healed.
function sendAutoRetryNotificationEmail(phaseNum, label, attempt, success, errorMsg) {
  var props = PropertiesService.getScriptProperties();
  var runId = props.getProperty(ORCH_PROP_RUN_ID) || "(unknown)";
  var subject, body;

  if (success) {
    subject = "🔁 MBO Auto-Retry Succeeded — Phase " + phaseNum;
    body = "<div style='font-family:Arial,sans-serif;max-width:600px'>" +
      "<h2 style='color:#0A2443'>Auto-Retry Succeeded</h2>" +
      "<p>Phase " + phaseNum + " (" + label + ") hit a transient Google INTERNAL error " +
      "on attempt 1, but the auto-retry watchdog detected it and re-ran the phase. " +
      "<strong>It succeeded on attempt " + attempt + ".</strong></p>" +
      "<p>The pipeline is continuing normally. You'll get the usual completion email " +
      "at end of Phase 5. No action needed.</p>" +
      "<p style='color:#888;font-size:12px'>Run ID: " + runId + "</p></div>";
  } else {
    subject = "❌ MBO Auto-Retry Failed — Phase " + phaseNum + " needs manual help";
    body = "<div style='font-family:Arial,sans-serif;max-width:600px'>" +
      "<h2 style='color:#9C0006'>Auto-Retry Failed</h2>" +
      "<p>Phase " + phaseNum + " (" + label + ") failed on BOTH attempts. " +
      "This is rare — transient errors usually clear on retry. Manual investigation needed.</p>" +
      "<p><strong>Error on attempt " + attempt + ":</strong><br>" +
      (errorMsg || "(unknown)") + "</p>" +
      "<p>Recovery: open the workbook, then Maintenance Bookkeeping Ops menu → " +
      "🔁 Resume from Phase " + phaseNum + ".</p>" +
      "<p style='color:#888;font-size:12px'>Run ID: " + runId + "</p></div>";
  }

  // v5.5.10: fans out to OPS_NOTIFICATIONS (Judy/Steve/Karen/Tara) so coverage
  // stays solid during anyone's OOO. Was previously trigger-owner-only.
  var sent = notifyOps(subject, body);
  Logger.log("Auto-retry notification: sent to " + sent + "/" + OPS_NOTIFICATIONS.length + " recipients (" + subject + ")");
}

// v5.5.5: Emergency menu item — clears all retry state.
// Use this if a phase's attempt counter ever gets stuck (e.g., engine crashed
// after counter was set but before completion, and user is starting fresh).
// Also clears any orphaned watchdog triggers.
function resetRetryState() {
  var ui = SpreadsheetApp.getUi();
  var props = PropertiesService.getScriptProperties();

  // Clear all phase attempt counters
  var clearedCounters = 0;
  for (var p = 2; p <= 5; p++) {
    var key = "orch_phase" + p + "_attempt";
    if (props.getProperty(key) !== null) {
      props.deleteProperty(key);
      clearedCounters++;
    }
  }

  // v5.6.0: Clear all phase mutex locks too
  var clearedLocks = 0;
  for (var p = 2; p <= 5; p++) {
    var lockKey = "orch_phase" + p + "_lock";
    if (props.getProperty(lockKey) !== null) {
      props.deleteProperty(lockKey);
      clearedLocks++;
    }
  }

  // Cancel any scheduled phase triggers (including watchdogs)
  var triggers = ScriptApp.getProjectTriggers();
  var clearedTriggers = 0;
  for (var i = 0; i < triggers.length; i++) {
    var name = triggers[i].getHandlerFunction();
    if (name && name.indexOf(ORCH_TRIGGER_PREFIX) === 0) {
      try { ScriptApp.deleteTrigger(triggers[i]); clearedTriggers++; } catch (e) { /* ignore */ }
    }
  }

  ui.alert("Reset Complete",
    "Cleared:\n" +
    "  • " + clearedCounters + " stuck retry attempt counter(s)\n" +
    "  • " + clearedLocks + " phase mutex lock(s)\n" +
    "  • " + clearedTriggers + " orphaned phase trigger(s)\n\n" +
    "You can now safely run a fresh 🚀 Run Full Analysis.",
    ui.ButtonSet.OK);

  Logger.log("resetRetryState: cleared " + clearedCounters + " counters, " +
             clearedLocks + " locks, " + clearedTriggers + " triggers.");
}

// ----- ORCH LOG -----
function appendOrchLog(line) {
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty(ORCH_PROP_LOG) || "[]";
  var arr;
  try { arr = JSON.parse(raw); } catch (e) { arr = []; }
  arr.push("[" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "HH:mm:ss") + "] " + line);
  props.setProperty(ORCH_PROP_LOG, JSON.stringify(arr));
}

// ----- COMPLETION EMAIL -----
function sendOrchCompletionEmail(failedAtPhase1) {
  var props = PropertiesService.getScriptProperties();
  var runId   = props.getProperty(ORCH_PROP_RUN_ID) || "(unknown)";
  var startISO = props.getProperty(ORCH_PROP_START);
  var startMs  = startISO ? new Date(startISO).getTime() : null;
  var totalSec = startMs ? Math.round((new Date() - startMs) / 1000) : 0;
  var logRaw  = props.getProperty(ORCH_PROP_LOG) || "[]";
  var log;
  try { log = JSON.parse(logRaw); } catch (e) { log = []; }

  var hasFail = log.some(function(l) { return l.indexOf("❌") >= 0; });
  var subject = failedAtPhase1 ?
    "❌ MBO Full Analysis — Phase 1 failed" :
    (hasFail ? "⚠️ MBO Full Analysis — completed with errors" :
               "✅ MBO Full Analysis — complete");

  // v5.5.4: getUrl() can timeout under Sheets rate limits. Wrap defensively.
  // The email still goes out even if we can't fetch the URL — better than dying.
  var ssUrl = "";
  try { ssUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl(); }
  catch (eU) { Logger.log("getUrl failed (continuing without link): " + eU.message); }

  var html = '<div style="font-family:Arial,sans-serif;max-width:640px;">';
  html += '<div style="background:#0A2443;color:white;padding:16px 20px;border-radius:8px 8px 0 0;">';
  html += '<h2 style="margin:0;font-size:18px;">MBO Full Analysis</h2>';
  html += '<p style="margin:4px 0 0;opacity:0.85;font-size:13px;">Run ID: ' + runId + ' | Total time: ' + Math.floor(totalSec/60) + 'm ' + (totalSec%60) + 's</p>';
  html += '</div>';
  html += '<div style="background:#f9f9f9;padding:20px;border:1px solid #ddd;border-top:none;">';

  if (failedAtPhase1) {
    html += '<p style="color:#9C0006;font-weight:bold;">Phase 1 failed before any subsequent phases could run. The pipeline did not continue.</p>';
  } else if (hasFail) {
    html += '<p style="color:#9C6500;font-weight:bold;">⚠️ Some phases failed. See log below. Use the Resume menu to retry failed phases.</p>';
  } else {
    html += '<p style="color:#006100;font-weight:bold;">✅ All 5 phases completed successfully.</p>';
  }

  html += '<h3 style="font-size:14px;margin-top:20px;color:#0A2443;">Phase Log</h3>';
  html += '<div style="background:#fff;padding:12px;border:1px solid #eee;font-family:monospace;font-size:12px;line-height:1.6;">';
  for (var i = 0; i < log.length; i++) {
    html += log[i].replace(/&/g, '&amp;').replace(/</g, '&lt;') + '<br>';
  }
  html += '</div>';

  if (ssUrl) {
    html += '<div style="text-align:center;margin:24px 0 8px 0;">';
    html += '<a href="' + ssUrl + '" style="display:inline-block;background:#0A2443;color:white;padding:12px 32px;text-decoration:none;border-radius:6px;font-weight:bold;">Open Workbook</a>';
    html += '</div>';
  }

  html += '<p style="font-size:11px;color:#666;margin-top:16px;">Sent automatically by the MBO Analysis orchestrator.</p>';
  html += '</div></div>';

  try {
    // v5.5.10: completion email now fans out to all OPS_NOTIFICATIONS so the whole
    // ops team starts the day with the same status snapshot. No one waits on Judy.
    var sent = notifyOps(subject, html);
    Logger.log("Completion email: sent to " + sent + "/" + OPS_NOTIFICATIONS.length + " ops recipients");
  } catch (e) {
    Logger.log("Failed to send completion email: " + e.message);
  }
}

// ----- RESUME ENTRY POINTS -----
function resumeFromPhase2() { resumeOrchFrom(2); }
function resumeFromPhase3() { resumeOrchFrom(3); }
function resumeFromPhase4() { resumeOrchFrom(4); }
function resumeFromPhase5() { resumeOrchFrom(5); }

function resumeOrchFrom(phaseNum) {
  var ui = SpreadsheetApp.getUi();
  var res = ui.alert("Resume from Phase " + phaseNum,
    "This will run Phase " + phaseNum + " and all subsequent phases in the background.\n\n" +
    "Continue?",
    ui.ButtonSet.YES_NO);
  if (res !== ui.Button.YES) return;

  cancelScheduledPhases(true);
  var props = PropertiesService.getScriptProperties();
  var existingId = props.getProperty(ORCH_PROP_RUN_ID);
  if (!existingId) {
    var runId = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd_HH-mm-ss") + "_resume";
    var userEmail = Session.getActiveUser().getEmail() || "";
    props.setProperty(ORCH_PROP_RUN_ID, runId);
    props.setProperty(ORCH_PROP_START, new Date().toISOString());
    props.setProperty(ORCH_PROP_LOG, JSON.stringify([]));
    props.setProperty(ORCH_PROP_USER, userEmail);
  }
  appendOrchLog("🔁 Resuming from Phase " + phaseNum);
  schedulePhase(phaseNum);

  ui.alert("Resume Scheduled",
    "Phase " + phaseNum + " will fire shortly. You'll get the same completion email when finished.",
    ui.ButtonSet.OK);
}

// ============================================================
// 🌙 v5.5.10.5 — NIGHTLY AUTO-RUN + MONTHLY PRO RESPONSIVENESS
// ============================================================
// Lets ops team set this up ONCE and never push another button.
// Each handler is idempotent: setting up replaces any existing trigger
// of the same kind. Removing is a clean no-op if nothing's there.
//
// Why this exists: Judy is on vacation 5/11–5/15. Without auto-triggers,
// someone has to remember to click "Run Full Analysis" every day. With
// auto-triggers, reports just exist in the morning. Same logic for
// monthly Pro Responsiveness — was a "remember to do this on the 1st"
// task, now it's automatic.
// ============================================================

// Handler that fires from the nightly time-driven trigger.
// Same as runFullAnalysis but no UI alerts (triggers run headless).
function nightlyAutoRunHandler() {
  Logger.log("🌙 Nightly auto-run starting...");
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var props = PropertiesService.getScriptProperties();

  // Cancel any leftover scheduled phases from prior runs
  cancelScheduledPhases(true);

  var runId = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd_HH-mm-ss") + "_nightly";
  // Use Judy's email as default owner (since trigger creator may differ)
  var userEmail = Session.getEffectiveUser().getEmail() || "judy.gingerich@housecallpro.com";
  props.setProperty(ORCH_PROP_RUN_ID, runId);
  props.setProperty(ORCH_PROP_START, new Date().toISOString());
  props.setProperty(ORCH_PROP_LOG, JSON.stringify([]));
  props.setProperty(ORCH_PROP_USER, userEmail);

  appendOrchLog("🌙 Nightly auto-run started — runId=" + runId);
  Logger.log("🌙 Nightly auto-run runId=" + runId + " user=" + userEmail);

  // Phase 1 inline, then schedule cascading Phase 2 → 3 → 4 → 5
  try {
    orchPhase1_Core();
    appendOrchLog("✅ Phase 1: Core Accountability — completed inline");
  } catch (e) {
    appendOrchLog("⚠️ Phase 1 hit error (Phase 2 will continue anyway): " + e.message);
    Logger.log("⚠️ Phase 1 inline error: " + e.message);
  }
  schedulePhase(2);
}

// Setup recurring nightly trigger at 3 AM Eastern.
// Idempotent: if a trigger for nightlyAutoRunHandler already exists, it's
// replaced. So clicking this menu item twice is safe.
function setupNightlyAutoRun() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.alert("🌙 Setup Nightly Auto-Run",
    "This sets up an automatic trigger that runs Full Analysis every night at 3:00 AM.\n\n" +
    "After setup:\n" +
    "  • Reports refresh automatically every morning\n" +
    "  • TL distributed sheets update overnight\n" +
    "  • Ops team gets the completion email by ~3:30 AM\n" +
    "  • No need to manually click Run Full Analysis\n\n" +
    "Continue?",
    ui.ButtonSet.YES_NO);
  if (res !== ui.Button.YES) return;

  // Remove any existing nightly trigger first
  var removed = removeNightlyAutoRunSilent();

  // Create new daily trigger at 3 AM
  var trigger = ScriptApp.newTrigger("nightlyAutoRunHandler")
    .timeBased()
    .everyDays(1)
    .atHour(3)
    .nearMinute(0)
    .create();

  Logger.log("🌙 Nightly auto-run trigger created — ID=" + trigger.getUniqueId() +
    (removed > 0 ? " (replaced " + removed + " existing)" : ""));
  ui.alert("✅ Nightly Auto-Run Active",
    "Full Analysis will run every night at ~3:00 AM.\n\n" +
    "First run: tonight (or tomorrow night if it's already past 3 AM).\n\n" +
    "To turn it off: use 'Remove Nightly Auto-Run' from the same menu.",
    ui.ButtonSet.OK);
}

// Quietly remove any existing nightly auto-run trigger. Returns count removed.
function removeNightlyAutoRunSilent() {
  var triggers = ScriptApp.getProjectTriggers();
  var removed = 0;
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "nightlyAutoRunHandler") {
      try { ScriptApp.deleteTrigger(triggers[i]); removed++; } catch (e) { /* ignore */ }
    }
  }
  return removed;
}

// User-facing remove with confirmation.
function removeNightlyAutoRun() {
  var ui = SpreadsheetApp.getUi();
  var removed = removeNightlyAutoRunSilent();
  if (removed === 0) {
    ui.alert("Nothing to Remove", "No nightly auto-run trigger was active.", ui.ButtonSet.OK);
  } else {
    ui.alert("✅ Removed", "Nightly auto-run is now OFF (" + removed + " trigger(s) removed). Reports will only run when manually triggered.", ui.ButtonSet.OK);
  }
}

// Handler for monthly Pro Responsiveness trigger.
// Runs writeProResponsiveness as a standalone update — no other phases.
function monthlyProResponsivenessHandler() {
  Logger.log("📞 Monthly Pro Responsiveness auto-run starting...");
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var built = buildRecords(ss);
    if (!built) throw new Error("No Data tab found");
    var activeRecords = built.activeRecords;
    var histSheet = ss.getSheetByName("_History");
    var histDataCache = (histSheet && histSheet.getLastRow() >= 2) ? histSheet.getDataRange().getValues() : null;

    writeProResponsiveness(ss, activeRecords, histDataCache);
    SpreadsheetApp.flush();
    Logger.log("✅ Monthly Pro Responsiveness complete");

    // Notify ops team
    if (typeof notifyOps === "function") {
      notifyOps("📞 Monthly Pro Responsiveness Updated",
        "<p>The Pro Responsiveness tab has been refreshed for the new month.</p>" +
        "<p>Run on: " + new Date().toLocaleString() + "</p>");
    }
  } catch (e) {
    Logger.log("❌ Monthly Pro Responsiveness FAILED: " + e.message);
    if (typeof notifyOps === "function") {
      notifyOps("❌ Monthly Pro Responsiveness Failed",
        "<p>The monthly Pro Responsiveness auto-run hit an error:</p>" +
        "<pre>" + e.message + "</pre>" +
        "<p>You can retry manually via the menu.</p>");
    }
  }
}

// Setup monthly trigger that fires on the 1st of each month at 6 AM.
function setupMonthlyProResponsiveness() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.alert("📞 Setup Monthly Pro Responsiveness",
    "This sets up an automatic trigger that updates the Pro Responsiveness tab on the 1st of every month at 6:00 AM.\n\n" +
    "After setup:\n" +
    "  • Pro Responsiveness refreshes monthly without manual intervention\n" +
    "  • Ops team gets a notification email when it runs\n" +
    "  • Can still be run manually anytime via 'Run Pro Responsiveness Now'\n\n" +
    "Continue?",
    ui.ButtonSet.YES_NO);
  if (res !== ui.Button.YES) return;

  // Remove any existing monthly trigger first
  var removed = removeMonthlyProResponsivenessSilent();

  // Apps Script time-based triggers don't support "1st of month" directly.
  // Workaround: a daily trigger that checks if today is the 1st, plus a
  // self-protecting "did we already run this month" property check.
  var trigger = ScriptApp.newTrigger("monthlyProResponsivenessGate")
    .timeBased()
    .everyDays(1)
    .atHour(6)
    .nearMinute(0)
    .create();

  Logger.log("📞 Monthly Pro Responsiveness trigger created — ID=" + trigger.getUniqueId() +
    (removed > 0 ? " (replaced " + removed + " existing)" : ""));
  ui.alert("✅ Monthly Pro Responsiveness Active",
    "The Pro Responsiveness tab will refresh on the 1st of every month at ~6:00 AM.\n\n" +
    "Next run: 1st of next month.\n\n" +
    "To turn it off: use 'Remove Monthly Pro Responsiveness' from the same menu.\n" +
    "To run on demand: use 'Run Pro Responsiveness Now'.",
    ui.ButtonSet.OK);
}

// Daily-firing gate that only proceeds on the 1st of the month, AND only
// once per month (guards against multiple fires). This is the actual
// trigger handler — calls monthlyProResponsivenessHandler when conditions met.
function monthlyProResponsivenessGate() {
  var today = new Date();
  if (today.getDate() !== 1) {
    Logger.log("📞 monthlyProResponsivenessGate: not the 1st (day=" + today.getDate() + "), skipping.");
    return;
  }
  var props = PropertiesService.getScriptProperties();
  var monthKey = "monthly_pro_resp_last_run";
  var thisMonth = today.getFullYear() + "-" + (today.getMonth() + 1);
  var lastRun = props.getProperty(monthKey);
  if (lastRun === thisMonth) {
    Logger.log("📞 monthlyProResponsivenessGate: already ran this month (" + thisMonth + "), skipping.");
    return;
  }
  props.setProperty(monthKey, thisMonth);
  monthlyProResponsivenessHandler();
}

// Quietly remove any existing monthly trigger. Returns count removed.
function removeMonthlyProResponsivenessSilent() {
  var triggers = ScriptApp.getProjectTriggers();
  var removed = 0;
  for (var i = 0; i < triggers.length; i++) {
    var fn = triggers[i].getHandlerFunction();
    if (fn === "monthlyProResponsivenessGate" || fn === "monthlyProResponsivenessHandler") {
      try { ScriptApp.deleteTrigger(triggers[i]); removed++; } catch (e) { /* ignore */ }
    }
  }
  return removed;
}

function removeMonthlyProResponsiveness() {
  var ui = SpreadsheetApp.getUi();
  var removed = removeMonthlyProResponsivenessSilent();
  if (removed === 0) {
    ui.alert("Nothing to Remove", "No monthly Pro Responsiveness trigger was active.", ui.ButtonSet.OK);
  } else {
    ui.alert("✅ Removed", "Monthly Pro Responsiveness auto-run is now OFF (" + removed + " trigger(s) removed). You can still run it manually.", ui.ButtonSet.OK);
  }
}

// Manual on-demand Pro Responsiveness run (called from menu).
function runProResponsivenessNow() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.alert("📞 Run Pro Responsiveness Now",
    "This will refresh ONLY the Pro Responsiveness tab using current data. Takes ~30 seconds.\n\nContinue?",
    ui.ButtonSet.YES_NO);
  if (res !== ui.Button.YES) return;
  monthlyProResponsivenessHandler();
  ui.alert("✅ Done", "Pro Responsiveness has been refreshed. Check the tab.", ui.ButtonSet.OK);
}

// Status check — shows which auto-triggers are active.
function showAutoTriggerStatus() {
  var ui = SpreadsheetApp.getUi();
  var triggers = ScriptApp.getProjectTriggers();
  var nightlyCount = 0, monthlyCount = 0;
  for (var i = 0; i < triggers.length; i++) {
    var fn = triggers[i].getHandlerFunction();
    if (fn === "nightlyAutoRunHandler") nightlyCount++;
    if (fn === "monthlyProResponsivenessGate") monthlyCount++;
  }
  var msg = "Auto-Trigger Status:\n\n" +
    (nightlyCount > 0 ? "✅ Nightly Auto-Run: ACTIVE (runs ~3 AM daily)\n" : "❌ Nightly Auto-Run: OFF\n") +
    (monthlyCount > 0 ? "✅ Monthly Pro Responsiveness: ACTIVE (runs ~6 AM on the 1st)\n" : "❌ Monthly Pro Responsiveness: OFF\n");
  ui.alert("🌙 Auto-Trigger Status", msg, ui.ButtonSet.OK);
}

// ============================================================
// QUIET PHASE IMPLEMENTATIONS — copies of run* functions WITHOUT ui.alert popups
// ============================================================
// Triggers run on a service account that has no UI. ui.alert calls would silently
// fail there. These variants do the work but skip popups; the orchestrator surfaces
// status via the completion email instead.

function runCoreAnalysisQuiet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var built = buildRecords(ss);
  if (!built) throw new Error("No Data tab found or empty");

  var activeRecords = built.activeRecords;
  var detachRecords = built.detachRecords;
  var mdsRecords    = built.mdsRecords;
  var retentionData = built.retentionData;

  // Snapshot
  var snapshotRecords = activeRecords;
  var snapshotDate = saveSnapshot(ss, snapshotRecords);

  // _History cache
  var histSheet = ss.getSheetByName("_History");
  var histDataCache = (histSheet && histSheet.getLastRow() >= 2) ? histSheet.getDataRange().getValues() : null;
  var prevSnapshot = loadLatestSnapshot(ss);

  clearOutputTabs();

  // v5.5.4: flushAndPause helper — gives Sheets backend a moment to commit each
  // writer's output before the next one starts. Without this, fast back-to-back
  // writers triggered "Service Spreadsheets timed out" cascades — every writer
  // after the rate limit failed simultaneously. 800ms is empirically enough.
  function flushAndPause() {
    try { SpreadsheetApp.flush(); } catch (e) { /* ignore */ }
    Utilities.sleep(800);
  }

  try { SpreadsheetApp.flush(); writeBKScorecard(ss, activeRecords); flushAndPause(); }
  catch (e) { Logger.log("⚠️ writeBKScorecard: " + e.message); }
  try { writeAgingRisk(ss, activeRecords);       flushAndPause(); } catch (e) { Logger.log("⚠️ writeAgingRisk: " + e.message); }
  try { writeUnassignedOrgs(ss, activeRecords);  flushAndPause(); } catch (e) { Logger.log("⚠️ writeUnassignedOrgs: " + e.message); }
  try { writeDataSourceDiscrepancies(ss, built.records); flushAndPause(); } catch (e) { Logger.log("⚠️ writeDataSourceDiscrepancies: " + e.message); }
  if (detachRecords.length > 0) {
    try { writeDetachTab(ss, detachRecords);     flushAndPause(); } catch (e) { Logger.log("⚠️ writeDetachTab: " + e.message); }
  }
  if (mdsRecords.length > 0) {
    try { writeMdsTab(ss, mdsRecords);           flushAndPause(); } catch (e) { Logger.log("⚠️ writeMdsTab: " + e.message); }
  }
  try { writeSrBkScorecard(ss, mdsRecords);      flushAndPause(); } catch (e) { Logger.log("⚠️ writeSrBkScorecard: " + e.message); }
  if (Object.keys(retentionData).length > 0) {
    try { writeRetentionRisk(ss, activeRecords, retentionData); flushAndPause(); } catch (e) { Logger.log("⚠️ writeRetentionRisk: " + e.message); }
  }
  SpreadsheetApp.flush();

  // WoW comparison (only if we have a prior snapshot)
  if (prevSnapshot) {
    try { writeWoWComparisonWithClassified(ss, activeRecords, prevSnapshot); }
    catch (e) { Logger.log("⚠️ writeWoWComparisonWithClassified: " + e.message); }
  }
  SpreadsheetApp.flush();

  Logger.log("✅ runCoreAnalysisQuiet done — snapshot=" + snapshotDate +
             " | active=" + activeRecords.length + " | unbilledRisk=" + (built.unbilledWorkRiskRecords||[]).length);
}

function runTLTabsOnlyQuiet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var built = buildRecords(ss);
  if (!built) throw new Error("No Data tab found");
  var activeRecords = built.activeRecords;
  var retentionData = built.retentionData;

  // Need commsData for TL detail (Last Contact, Days Since, etc.)
  var skipChat = !!(built.intercomData && built.intercomData.hasData);
  var commsData = loadCommsData(ss, skipChat);
  if (commsData && commsData.hasData) applyProximityRule(commsData.byOrg);
  attachCommsData(activeRecords, commsData);

  var histSheet = ss.getSheetByName("_History");
  var histDataCache = (histSheet && histSheet.getLastRow() >= 2) ? histSheet.getDataRange().getValues() : null;
  var prevSnapshot = loadLatestSnapshot(ss);

  // WoW classification needed for TL detail tabs
  var wowClassified = null;
  if (prevSnapshot) {
    try {
      var wowResult = writeWoWComparisonWithClassified(ss, activeRecords, prevSnapshot);
      wowClassified = wowResult.classified;
    } catch (e) { Logger.log("⚠️ WoW classification: " + e.message); }
  }

  // v5.5.4: Trend History tab cut — historical trends not used. Snapshot data still saved.

  // Per-TL detail tabs in master workbook
  var divStats = computeDivisionStats(activeRecords);
  try { writeTLDetailTabs(ss, activeRecords, commsData, divStats, wowClassified, prevSnapshot, retentionData, built.detachRecords); }
  catch (e) { Logger.log("⚠️ writeTLDetailTabs: " + e.message); }
  SpreadsheetApp.flush();

  Logger.log("✅ runTLTabsOnlyQuiet done");
}

function runOutreachAnalyticsOnlyQuiet() {
  // Phase 3: Outreach analytics MINUS Capacity Model (which is Phase 4).
  // Splitting these out keeps Phase 3 well under the 6-min ceiling.
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var built = buildRecords(ss);
  if (!built) throw new Error("No Data tab found");
  var activeRecords = built.activeRecords;
  // v5.5.7: pull full records + retention map for BA Performance Rollup,
  // which needs DETACH orgs to compute detach counts per BA.
  var records       = built.records;
  var retentionData = built.retentionData;

  var skipChat = !!(built.intercomData && built.intercomData.hasData);
  var commsData = loadCommsData(ss, skipChat);
  if (!commsData || !commsData.hasData) {
    Logger.log("⚠️ No outreach data found — skipping Phase 3 writers.");
    return;
  }
  if (commsData && commsData.hasData) applyProximityRule(commsData.byOrg);
  attachCommsData(activeRecords, commsData);

  var histSheet = ss.getSheetByName("_History");
  var histDataCache = (histSheet && histSheet.getLastRow() >= 2) ? histSheet.getDataRange().getValues() : null;
  var prevSnapshot = loadLatestSnapshot(ss);

  // Outreach-only clear (does NOT touch Capacity Model — that's Phase 4)
  // We still need to clear the tabs THIS phase will rewrite. Use a manual approach
  // since clearOutreachTabs() also clears Capacity Model.
  //
  // v5.5.10.4: REMOVED "Touchpoint Baselines" and "BA Performance Rollup" from
  // this delete list. Root cause analysis: deleting 7 tabs in rapid succession
  // then immediately calling insertSheet (via getOrCreateSheet) is what triggers
  // the "Service Spreadsheets timed out" throttle that consistently kills these
  // two writers. By keeping their tabs alive, getOrCreateSheet falls through to
  // clear()+clearFormats() instead of insertSheet — much lighter API pressure,
  // no throttle, no failure. Their content gets fully wiped at write time so
  // there's no stale-data risk. The other 5 tabs still get deleted, but with
  // 5 deletes instead of 7 + no follow-up insertSheet on the canary tabs, the
  // throttle never fires.
  var outreachThisPhase = ["TL Outreach","Demo Outcomes","TL Scorecard","Blitz Scorecard","Pro Responsiveness"];
  for (var i = 0; i < outreachThisPhase.length; i++) {
    var sh = ss.getSheetByName(outreachThisPhase[i]);
    if (sh && ss.getSheets().length > 1) {
      try { ss.deleteSheet(sh); } catch (e) { /* ignore */ }
    }
  }
  // Brief pause after the deletion loop — gives Sheets backend a moment to
  // settle before the writers start hammering it. Cheaper than failing.
  try { SpreadsheetApp.flush(); } catch (e) { /* ignore */ }
  Utilities.sleep(5000);

  // v5.5.10: timeIt() per-writer timing so the 16-min Phase 3 black box becomes
  // observable. Mirrors what runCoreAnalysis already does for Phase 1. After one
  // clean run, the logs tell us empirically which writer is the slowest — then
  // we can split phases from data, not guesses.
  //
  // v5.5.10.2: opts.retryOnTimeout — when true, "Service Spreadsheets timed out"
  // errors trigger one 30s sleep + retry instead of bubbling up. Enables the
  // fix for the throttle cascade that consistently kills the first 1-2 writers
  // after clearOutreachTabs. See version banner for detail.
  function timeIt(label, fn, opts) {
    opts = opts || {};
    var maxAttempts = opts.retryOnTimeout ? 2 : 1;
    for (var attempt = 1; attempt <= maxAttempts; attempt++) {
      var ts = new Date();
      try {
        fn();
        var ms = new Date() - ts;
        if (attempt > 1) {
          Logger.log("⏱ Phase3/" + label + ": " + ms + "ms (✅ succeeded on retry attempt " + attempt + ")");
        } else {
          Logger.log("⏱ Phase3/" + label + ": " + ms + "ms");
        }
        return;
      } catch (eT) {
        var ms2 = new Date() - ts;
        var isTimeout = /timed out|Service Spreadsheets/i.test(String(eT.message || eT));
        if (attempt < maxAttempts && isTimeout) {
          Logger.log("🔁 Phase3/" + label + " attempt " + attempt + " timed out after " + ms2 + "ms — sleeping 30s for Sheets API to recover, then retrying...");
          Utilities.sleep(30000);
        } else {
          Logger.log("❌ Phase3/" + label + " FAILED after " + ms2 + "ms: " + eT.message);
          throw eT;
        }
      }
    }
  }

  // v5.5.6: Touchpoint Baselines runs FIRST so it succeeds even if writeTLOutreach
  // (a known-slow writer) hits a Sheets timeout later in the phase.
  // v5.5.10.2: BUT — Phase 3 timing data revealed that being first is itself the
  // problem. Touchpoint Baselines is the canary that hits the post-clearOutreachTabs
  // Sheets API throttle and dies after ~18s. retryOnTimeout flag adds a 30s sleep
  // + retry so the tab actually gets written.
  try { timeIt("writeTouchpointBaselinesTab", function() { writeTouchpointBaselinesTab(ss, activeRecords, commsData); }, {retryOnTimeout: true}); }
  catch (e) { Logger.log("⚠️ writeTouchpointBaselinesTab: " + e.message); }
  try { SpreadsheetApp.flush(); } catch (e) { Logger.log("⚠️ flush after Touchpoint Baselines: " + e.message); }

  // v5.5.7: BA Performance Rollup — single-page rollup of acts/demos/detach/baseline
  // for 30/60/90 day windows. Receives FULL records (not activeRecords) so detach
  // orgs can be counted. retentionData provides detach-date proxy.
  // v5.5.8: also receives intercomData for Chats + Chat Orgs columns.
  // v5.5.10.2: retryOnTimeout — runs second after clearOutreachTabs and historically
  // fails in the cascade after Touchpoint Baselines hits the throttle (~0.3s
  // immediate fail). Retry handles it.
  try { timeIt("writeBAPerformanceRollupTab", function() { writeBAPerformanceRollupTab(ss, records, commsData, retentionData, built.intercomData); }, {retryOnTimeout: true}); }
  catch (e) { Logger.log("⚠️ writeBAPerformanceRollupTab: " + e.message); }
  try { SpreadsheetApp.flush(); } catch (e) { Logger.log("⚠️ flush after BA Performance Rollup: " + e.message); }

  try { timeIt("writeTLOutreach", function() { writeTLOutreach(ss, commsData, activeRecords); }); } catch (e) { Logger.log("⚠️ writeTLOutreach: " + e.message); }
  try { SpreadsheetApp.flush(); } catch (e) { Logger.log("⚠️ flush after writeTLOutreach: " + e.message); }
  try { timeIt("writeDemoOutcomesTab", function() { writeDemoOutcomesTab(ss, commsData); }); } catch (e) { Logger.log("⚠️ writeDemoOutcomesTab: " + e.message); }
  try { SpreadsheetApp.flush(); } catch (e) { Logger.log("⚠️ flush after writeDemoOutcomesTab: " + e.message); }
  try { timeIt("writeTLScorecardTab", function() { writeTLScorecardTab(ss, activeRecords, commsData, histDataCache, built.intercomData, built.detachRecords); }); }
  catch (e) { Logger.log("⚠️ writeTLScorecardTab: " + e.message); }
  try { SpreadsheetApp.flush(); } catch (e) { Logger.log("⚠️ flush after writeTLScorecardTab: " + e.message); }
  try { timeIt("writeBlitzScorecard", function() { writeBlitzScorecard(ss, activeRecords, commsData, prevSnapshot); }); } catch (e) { Logger.log("⚠️ writeBlitzScorecard: " + e.message); }
  try { SpreadsheetApp.flush(); } catch (e) { Logger.log("⚠️ flush after writeBlitzScorecard: " + e.message); }
  try { timeIt("writeProResponsiveness", function() { writeProResponsiveness(ss, activeRecords, histDataCache); }); } catch (e) { Logger.log("⚠️ writeProResponsiveness: " + e.message); }
  try { SpreadsheetApp.flush(); } catch (e) { Logger.log("⚠️ flush after writeProResponsiveness: " + e.message); }

  // Executive Dashboard refresh (with comms data — accurate version)
  var wowStats = null;
  if (prevSnapshot) {
    var prevMap = prevSnapshot.records;
    wowStats = { completed: 0, cherryPick: 0, partial: 0, zeroMov: 0, worse: 0, newItem: 0 };
    for (var i = 0; i < activeRecords.length; i++) {
      var r = activeRecords[i];
      var prev = prevMap[r.orgId];
      if (!prev) { if (r.totalPending > 0) wowStats.newItem++; continue; }
      var pendChange = r.totalPending - prev.totalPending;
      var agingChange = (r.worstOldest !== null && prev.worstOldest !== null) ? r.worstOldest - prev.worstOldest : null;
      if (prev.totalPending <= 0) { if (r.totalPending > 0) wowStats.worse++; }
      else if (r.totalPending === 0) { if (agingChange !== null && agingChange > 0) wowStats.cherryPick++; else wowStats.completed++; }
      else if (pendChange > 0) wowStats.worse++;
      else if (pendChange === 0) wowStats.zeroMov++;
      else wowStats.partial++;
    }
  }
  try { timeIt("writeExecutiveDashboard", function() { writeExecutiveDashboard(ss, activeRecords, commsData, prevSnapshot, wowStats, built.retentionData); }); }
  catch (e) { Logger.log("⚠️ writeExecutiveDashboard: " + e.message); }
  SpreadsheetApp.flush();

  Logger.log("✅ runOutreachAnalyticsOnlyQuiet done");
}

function runCapacityModelOnlyQuiet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var built = buildRecords(ss);
  if (!built) throw new Error("No Data tab found");
  var activeRecords = built.activeRecords;

  var skipChat = !!(built.intercomData && built.intercomData.hasData);
  var commsData = loadCommsData(ss, skipChat);
  if (commsData && commsData.hasData) applyProximityRule(commsData.byOrg);
  attachCommsData(activeRecords, commsData);

  var histSheet = ss.getSheetByName("_History");
  var histDataCache = (histSheet && histSheet.getLastRow() >= 2) ? histSheet.getDataRange().getValues() : null;

  // v5.5.10.4: DON'T delete the Capacity Model tab — same root cause as Phase 3's
  // TPB/BAPR failures. deleteSheet immediately followed by insertSheet (via
  // getOrCreateSheet inside writeCapacityModel) triggers the Sheets API throttle.
  // Letting getOrCreateSheet's clear()+clearFormats() path handle it avoids
  // insertSheet entirely. Tab content is fully overwritten at write time so
  // there's no stale-data concern.
  // (Was: var cap = ss.getSheetByName("Capacity Model"); if (cap...) ss.deleteSheet(cap);)

  // v5.5.10.3: writeCapacityModel hits the post-load Sheets API throttle (same
  // root cause as Phase 3's Touchpoint Baselines). Wrap with withSheetsRetry
  // so a timeout triggers one 30s sleep + retry instead of failing the phase.
  try {
    withSheetsRetry("Phase4/writeCapacityModel", function() {
      writeCapacityModel(ss, activeRecords, commsData, histDataCache, built.intercomData);
    });
  } catch (e) { Logger.log("⚠️ writeCapacityModel: " + e.message); throw e; }
  SpreadsheetApp.flush();
  Logger.log("✅ runCapacityModelOnlyQuiet done");
}

function runDistributionQuiet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var built = buildRecords(ss);
  if (!built) throw new Error("No Data tab found");
  var activeRecords = built.activeRecords;

  var skipChat = !!(built.intercomData && built.intercomData.hasData);
  var commsData = loadCommsData(ss, skipChat);
  if (commsData && commsData.hasData) applyProximityRule(commsData.byOrg);
  attachCommsData(activeRecords, commsData);

  var prevSnapshot = loadLatestSnapshot(ss);

  // WoW classification needed for distribution sheets
  var wowClassified = null;
  if (prevSnapshot) {
    var prevMap = prevSnapshot.records;
    wowClassified = [];
    for (var i = 0; i < activeRecords.length; i++) {
      var r = activeRecords[i];
      var prev = prevMap[r.orgId];
      if (!prev) {
        if (r.totalPending > 0) wowClassified.push(_buildWowEntry(r, "New — Has Pending", 0, r.totalPending, r.totalPending, null, r.worstOldest, null));
        continue;
      }
      var pendChange = r.totalPending - prev.totalPending;
      var agingChange = (r.worstOldest !== null && prev.worstOldest !== null) ? r.worstOldest - prev.worstOldest : null;
      var tier = "";
      if (prev.totalPending <= 0) {
        if (r.totalPending > 0) tier = "Got Worse"; else continue;
      } else if (r.totalPending === 0) {
        tier = (agingChange !== null && agingChange > 0) ? "Cherry Picking" : "Completed";
      } else if (pendChange > 0) tier = "Got Worse";
      else if (pendChange === 0) tier = "Zero Movement";
      else tier = "Partial Progress";
      wowClassified.push(_buildWowEntry(r, tier, prev.totalPending, r.totalPending, pendChange,
                                         prev.worstOldest, r.worstOldest, agingChange));
    }
  }

  try { distributeTLSheets(ss, activeRecords, commsData, prevSnapshot, wowClassified, built.detachRecords); }
  catch (e) { Logger.log("⚠️ distributeTLSheets: " + e.message); throw e; }
  Logger.log("✅ runDistributionQuiet done");
}

// Helper for runDistributionQuiet wowClassified rebuild
function _buildWowEntry(r, tier, prevPend, currPend, pendChange, prevOldest, currOldest, agingChange) {
  return {
    manager: r.manager, tlName: r.tlName, bkName: r.bkName, name: r.name, orgId: r.orgId,
    tier: tier, prevPend: prevPend, currPend: currPend, pendChange: pendChange,
    prevOldest: prevOldest, currOldest: currOldest, agingChange: agingChange,
    avgBkDays: r.avgBkDays
  };
}


// This error occurs when the workbook holds an internal reference (usually
// an orphaned protection or a stale data validation) to a sheet gid that
// no longer exists. This commonly happens after deleting tabs that had
// protections — the protection becomes orphaned and crashes future runs.
//
// Run this when you see "A sheet with ID NNNNN does not exist" errors.
// Safe to run anytime; it does not touch data, only structural metadata.
function repairWorkbook() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var report = [];
  var totalFixed = 0;

  // ---- Pass 1: scrub all sheet protections and re-evaluate ----
  // Walking the protections list is what trips the error, so we wrap each
  // sheet individually and skip any that fail.
  var sheets = ss.getSheets();
  report.push("Workbook: " + ss.getName());
  report.push("Sheets in workbook: " + sheets.length);
  report.push("");

  for (var i = 0; i < sheets.length; i++) {
    var sh = sheets[i];
    var nm;
    try { nm = sh.getName(); } catch (e) {
      report.push("⚠️ Sheet at index " + i + " has invalid metadata: " + e.message);
      totalFixed++;
      continue;
    }

    // Sheet protections
    try {
      var sheetProts = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
      for (var j = 0; j < sheetProts.length; j++) {
        try {
          var desc = sheetProts[j].getDescription() || "(no description)";
          // Just touching it confirms it's valid — leave intact
          sheetProts[j].canEdit();
        } catch (eP) {
          try { sheetProts[j].remove(); totalFixed++;
            report.push("  Removed orphaned sheet protection on " + nm);
          } catch (eR) { /* ignore */ }
        }
      }
    } catch (eO) {
      report.push("⚠️ Cannot enumerate sheet protections on " + nm + ": " + eO.message);
    }

    // Range protections
    try {
      var rangeProts = sh.getProtections(SpreadsheetApp.ProtectionType.RANGE);
      for (var k = 0; k < rangeProts.length; k++) {
        try {
          rangeProts[k].canEdit();
        } catch (eRP) {
          try { rangeProts[k].remove(); totalFixed++;
            report.push("  Removed orphaned range protection on " + nm);
          } catch (eRR) { /* ignore */ }
        }
      }
    } catch (eRO) {
      report.push("⚠️ Cannot enumerate range protections on " + nm + ": " + eRO.message);
    }
  }

  // ---- Pass 2: scrub orphaned named ranges ----
  try {
    var named = ss.getNamedRanges();
    for (var n = 0; n < named.length; n++) {
      try {
        named[n].getRange().getA1Notation();  // touch — throws if sheet is gone
      } catch (eN) {
        try { named[n].remove(); totalFixed++;
          report.push("  Removed orphaned named range: " + named[n].getName());
        } catch (eNR) { /* ignore */ }
      }
    }
  } catch (eNO) {
    report.push("⚠️ Could not enumerate named ranges: " + eNO.message);
  }

  // ---- Pass 3: force a flush to commit any cleanup ----
  try { SpreadsheetApp.flush(); } catch (eF) { /* ignore */ }

  report.push("");
  report.push(totalFixed > 0 ?
    "✅ Removed " + totalFixed + " stale references." :
    "✅ No stale references found.");
  report.push("");
  report.push("If errors continue:");
  report.push("  1. File → Make a copy → run from the copy");
  report.push("  2. Check for filter views that reference deleted tabs");
  report.push("     (Data → Filter views → manage filter views)");

  Logger.log(report.join("\n"));
  ui.alert("Repair Workbook", report.join("\n"), ui.ButtonSet.OK);
}


// Loads the Data tab and builds the full records array.
// Used by all run functions to avoid duplicating 150 lines.
// Returns: { records, activeRecords, detachRecords, mdsRecords, proEmailData, retentionData }
function buildRecords(ss) {
  var dataSheet = ss.getSheetByName("Data");
  if (!dataSheet || dataSheet.getLastRow() < 2) return null;
  var allData = readWithRetry(dataSheet, "Data");

  var retentionData = loadRetentionData(ss);
  var proEmailData  = loadProEmailData(ss);
  var detachOrgs    = loadDetachOrgs(ss, retentionData);  // v5.5.4: derived from retention status
  var daoOrgs       = loadDaoOrgs(ss);
  var mdsOrgs       = loadMdsOrgs(ss);
  var winDates      = loadWinDates(ss);  // v5.5: org → date won (for 30-day first-contact check)

  var orgMap = {};
  for (var i = 1; i < allData.length; i++) {
    var row = allData[i];
    var reqType = String(row[COL.REQUEST_TYPE] || "").trim().toLowerCase();
    if (reqType !== "document_request_task" && reqType !== "transaction_feedback_request") continue;
    var orgId = String(row[COL.ORG_ID] || "").trim();
    if (!orgId || orgId === "" || orgId === "null") continue;
    if (!orgMap[orgId]) {
      orgMap[orgId] = {
        orgId: orgId, name: String(row[COL.NAME] || "").trim(),
        bkEmail: String(row[COL.BK_EMAIL] || "").trim(),
        tlEmail: String(row[COL.TL_EMAIL] || "").trim(),
        docOpen: 0, docPending: 0, docOldest: null, docMeanAge: null, docBkDays: null, docProDays: null,
        txnOpen: 0, txnPending: 0, txnOldest: null, txnMeanAge: null, txnBkDays: null, txnProDays: null
      };
    }
    var o = orgMap[orgId];
    if (!o.name && row[COL.NAME]) o.name = String(row[COL.NAME]).trim();
    if ((!o.bkEmail || o.bkEmail === "") && row[COL.BK_EMAIL]) o.bkEmail = String(row[COL.BK_EMAIL]).trim();
    if ((!o.tlEmail || o.tlEmail === "") && row[COL.TL_EMAIL]) o.tlEmail = String(row[COL.TL_EMAIL]).trim();
    if (reqType === "document_request_task") {
      o.docOpen = toNum(row[COL.OPEN_VOLUME]); o.docPending = toNum(row[COL.PENDING_BK]);
      o.docOldest = toNumOrNull(row[COL.OLDEST_DAYS]); o.docMeanAge = toNumOrNull(row[COL.MEAN_AGE]);
      o.docBkDays = toNumOrNull(row[COL.BK_RESOLVE_DAYS]); o.docProDays = toNumOrNull(row[COL.PRO_RESOLVE_DAYS]);
    } else {
      o.txnOpen = toNum(row[COL.OPEN_VOLUME]); o.txnPending = toNum(row[COL.PENDING_BK]);
      o.txnOldest = toNumOrNull(row[COL.OLDEST_DAYS]); o.txnMeanAge = toNumOrNull(row[COL.MEAN_AGE]);
      o.txnBkDays = toNumOrNull(row[COL.BK_RESOLVE_DAYS]); o.txnProDays = toNumOrNull(row[COL.PRO_RESOLVE_DAYS]);
    }
  }

  var records = [];
  var orgIds = Object.keys(orgMap);
  for (var i = 0; i < orgIds.length; i++) {
    var o = orgMap[orgIds[i]];
    o.manager = getManager(o.tlEmail);
    o.tlName  = getTLDisplayName(o.tlEmail);
    o.tlRole  = getTLRole(o.tlEmail);
    o.bkName  = shortName(o.bkEmail);
    // v5.5.9: PM-as-temp-BK detection. When engineering's Data tab has a TL email
    // in the BK column (because no real BK is assigned yet — common for DAO orgs and
    // some pre-project ACTIVE orgs), the PM/BA is acting as point of contact, not a
    // real BK. Relabel so they don't appear in BK Summary or BK Scorecard rollups.
    o.bkUnassigned = false;
    o.bkPlaceholder = "";
    if (o.bkEmail && TL_INFO[o.bkEmail]) {
      o.bkUnassigned  = true;
      o.bkPlaceholder = o.bkName;
      o.bkName = "(Unassigned)";
    }
    o.totalOpen    = o.docOpen + o.txnOpen;
    o.totalPending = o.docPending + o.txnPending;
    o.worstOldest  = maxNN(o.docOldest, o.txnOldest);
    o.avgBkDays    = avgNN(o.docBkDays, o.txnBkDays);
    o.avgProDays   = avgNN(o.docProDays, o.txnProDays);
    // Defaults — populated by comms loader if/when outreach run executes
    o.lastContactDate = null; o.lastContactType = null; o.lastContactBy = null;
    o.daysSinceContact = null; o.totalActivities = 0;
    o.firstDemoDate = null; o.lastDemoDate = null; o.demoCount = 0;
    o.onboardingStatusClass = null; o.onboardingStatusLabel = null;
    o.onboardingBookedDate = null; o.onboardingOwner = null; o.onboardingCaseNumber = null;
    // Chat engagement (v5.5) — populated by loadIntercomData + attachIntercomData
    o.chatReplyCount = 0; o.chatReplyCountLast30d = 0;
    o.chatLastReplyDate = null; o.chatDaysSinceReply = null;
    o.chatTeammatesInvolved = []; o.chatMedianResponseSec = null;

    // v5.5: Win date + 30-day first contact flag — populated below
    o.winDate = winDates[o.orgId] || null;
    o.firstContactStatus = null;  // computed after activity attach
    // Retention
    var ret = retentionData[o.orgId] || null;
    if (ret) {
      o.retentionOpenCases = ret.openCases; o.retentionClosedCases = ret.closedCases;
      o.retentionTotalCases = ret.totalCases; o.retentionOldestOpen = ret.oldestOpenDate;
      o.retentionNewestCase = ret.newestCaseDate;
      o.retentionReason = ret.cancellationReasons.length > 0 ? ret.cancellationReasons[0] : "";
      o.retentionRisk = ret.hasOpenCase;
      // v5.5.10.3: surface the actionable retention context to all org records
      // (not just DETACH ones). Used in the redesigned Org Detail / Outreach Gap
      // retention columns. The data was already computed by loadRetentionData
      // — just wasn't attached for general consumption.
      o.retentionLatestStatus      = ret.latestStatus || "";
      o.retentionLatestStatusDate  = ret.latestStatusDate || null;
      o.retentionLatestCloseStatus = ret.latestCloseStatus || "";   // "Saved" | "Canceled" | ""
      o.retentionLastClosedDate    = ret.lastClosedDate || null;
      o.retentionCancellationRequest = ret.cancellationReasons.length > 0 ? ret.cancellationReasons[0] : "";
    } else {
      o.retentionOpenCases = 0; o.retentionClosedCases = 0; o.retentionTotalCases = 0;
      o.retentionOldestOpen = null; o.retentionNewestCase = null;
      o.retentionReason = ""; o.retentionRisk = false;
      o.retentionLatestStatus = ""; o.retentionLatestStatusDate = null;
      o.retentionLatestCloseStatus = ""; o.retentionLastClosedDate = null;
      o.retentionCancellationRequest = "";
    }
    o.proEmail = proEmailData[o.orgId] || "";
    // Org status
    if (detachOrgs[o.orgId]) {
      o.orgStatus = "DETACH";
      // v5.5.4: Unbilled-work-risk flag — org is flagged DETACH but STILL has open or
      // pending requests in the Data tab. Means the team may be doing free work for an
      // org that already left or is leaving. Surfaced on each TL's page so they can act.
      o.unbilledWorkRisk = (o.docOpen + o.docPending + o.txnOpen + o.txnPending) > 0;
      // Pull retention context for the TL flag (latest status + cancellation reason)
      var retCtx = retentionData[o.orgId];
      if (retCtx) {
        o.unbilledLatestStatus    = retCtx.latestStatus || "";
        o.unbilledLatestStatusDate = retCtx.latestStatusDate || null;
        o.unbilledReason          = (retCtx.cancellationReasons && retCtx.cancellationReasons.length > 0)
                                      ? retCtx.cancellationReasons[0] : "";
      } else {
        o.unbilledLatestStatus = "";
        o.unbilledLatestStatusDate = null;
        o.unbilledReason = "";
      }
    } else if (mdsOrgs[o.orgId]) {
      o.orgStatus = "MDS";
      var mdsEntry = mdsOrgs[o.orgId];
      if (mdsEntry.newBkEmail) {
        o.bkEmail = mdsEntry.newBkEmail;
        o.bkName = shortName(mdsEntry.newBkEmail);
        // v5.5.9: real Sr. BK assigned via MDS override — clear placeholder flags
        o.bkUnassigned = false;
        o.bkPlaceholder = "";
      }
    } else if (daoOrgs[o.orgId]) {
      o.orgStatus = "DAO";
    } else {
      o.orgStatus = "ACTIVE";
    }
    records.push(o);
  }

  var activeRecords  = records.filter(function(r) { return r.orgStatus !== "DETACH"; });
  var detachRecords  = records.filter(function(r) { return r.orgStatus === "DETACH"; });
  var mdsRecords     = records.filter(function(r) { return r.orgStatus === "MDS"; });
  // v5.5.4: Unbilled-work-risk subset — DETACH orgs that still have open/pending work.
  // Passed separately to TL writers so they can flag these on each TL's page.
  var unbilledWorkRiskRecords = detachRecords.filter(function(r) { return r.unbilledWorkRisk; });
  Logger.log("Unbilled work risk: " + unbilledWorkRiskRecords.length + " orgs flagged DETACH but still have open/pending work in Data tab.");

  // v5.5: Load Intercom chat data from external workbook + attach to active records.
  // Non-fatal if workbook unreachable or tab missing — script continues without chat fields.
  var intercomData = loadIntercomData();
  attachIntercomData(activeRecords, intercomData);

  return { records: records, activeRecords: activeRecords,
           detachRecords: detachRecords, mdsRecords: mdsRecords,
           unbilledWorkRiskRecords: unbilledWorkRiskRecords,  // v5.5.4
           retentionData: retentionData, proEmailData: proEmailData,
           intercomData: intercomData };
}

// Attaches comms data fields onto existing record objects in-place.
// Called by both runCoreAnalysis (with null commsData) and runOutreachAnalysis.
function attachCommsData(activeRecords, commsData) {
  if (!commsData || !commsData.byOrg) return;
  for (var i = 0; i < activeRecords.length; i++) {
    var o = activeRecords[i];
    var cd = commsData.byOrg[o.orgId];
    if (cd) {
      o.lastContactDate = cd.lastDate; o.lastContactType = cd.lastType;
      o.lastContactBy = cd.lastOwner; o.daysSinceContact = cd.daysSince;
      o.totalActivities = cd.totalCount;
      o.firstDemoDate = cd.firstDemoDate; o.lastDemoDate = cd.lastDemoDate; o.demoCount = cd.demoCount;
      // Call-specific fields (v5.4) — needed for TL reports' "Last Outbound Call" column
      o.lastCallDate = cd.lastCallDate; o.lastCallDuration = cd.lastCallDuration;
      o.daysSinceCall = cd.daysSinceCall;
      o.lastOutboundCallDate = cd.lastOutboundCallDate;
      o.lastOutboundCallDuration = cd.lastOutboundCallDuration;
      o.daysSinceOutboundCall = cd.daysSinceOutboundCall;
      o.outboundCallCount = cd.outboundCallCount || 0;
      o.contactMadeCount = cd.contactMadeCount || 0;
      // CTC (Call/Text/Chat) — Judy: all three = equivalent contact
      o.lastCTCDate = cd.lastCTCDate; o.lastCTCType = cd.lastCTCType;
      o.daysSinceCTC = cd.daysSinceCTC; o.lastCTCDuration = cd.lastCTCDuration;
      // Engagement
      o.lastEngagementDate = cd.lastEngagementDate;
      o.daysSinceEngagement = cd.daysSinceEngagement;
    }
    var ob = commsData.onboardingByOrg ? commsData.onboardingByOrg[o.orgId] : null;
    if (ob) {
      o.onboardingStatusClass = ob.statusClass; o.onboardingStatusLabel = ob.statusLabel;
      o.onboardingBookedDate = ob.bookedDate; o.onboardingOwner = ob.ownerName;
      o.onboardingCaseNumber = ob.caseNumber;
    }

    // v5.5: 30-day first-contact flag — measures whether the pro had their first
    // demo/intro within 30 days of being won. Critical onboarding metric.
    //   "✅ On Time"     → first demo within 30 days of winDate
    //   "⚠️ Late"        → first demo, but more than 30 days after winDate
    //   "🔴 No Contact"  → has winDate but no demo on record at all
    //   ""               → no winDate available (org pre-dates Asana tracking)
    if (o.winDate) {
      if (!o.firstDemoDate) {
        // Only mark "No Contact" if the win was more than 30 days ago
        // (recent wins haven't had time to be contacted yet)
        var daysSinceWin = Math.floor((new Date().getTime() - o.winDate.getTime()) / 86400000);
        o.firstContactStatus = daysSinceWin > 30 ? "🔴 No Contact" : "⏳ Pending";
      } else {
        var daysToFirstContact = Math.floor((o.firstDemoDate.getTime() - o.winDate.getTime()) / 86400000);
        if (daysToFirstContact <= 30) {
          o.firstContactStatus = "✅ On Time";
        } else {
          o.firstContactStatus = "⚠️ Late (" + daysToFirstContact + "d)";
        }
      }
    }
  }
}

// Attaches Intercom chat engagement fields onto existing record objects in-place.
// v5.5: called from buildRecords so core + outreach + TL tabs all see chat data.
// Safe to call with null/undefined intercomData — simply leaves defaults in place.
function attachIntercomData(activeRecords, intercomData) {
  if (!intercomData || !intercomData.byOrg) return;
  for (var i = 0; i < activeRecords.length; i++) {
    var o = activeRecords[i];
    var cd = intercomData.byOrg[o.orgId];
    if (!cd) continue;
    o.chatReplyCount        = cd.replyCount || 0;
    o.chatReplyCountLast30d = cd.replyCountLast30d || 0;
    o.chatLastReplyDate     = cd.lastReplyDate;
    o.chatDaysSinceReply    = cd.daysSinceReply;
    o.chatTeammatesInvolved = cd.teammatesInvolved || [];
    o.chatMedianResponseSec = cd.medianResponseSec;
  }
}

// Deletes only the Salesforce-derived outreach tabs so runOutreachAnalysis
// can refresh them without nuking the core accountability tabs.
function clearOutreachTabs() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var outreachTabs = ["TL Outreach","Demo Outcomes","TL Scorecard","Touchpoint Baselines","BA Performance Rollup",
                      "Blitz Scorecard","Pro Responsiveness","Capacity Model"];
  var sheets = ss.getSheets();
  for (var i = sheets.length - 1; i >= 0; i--) {
    if (outreachTabs.indexOf(sheets[i].getName()) !== -1 && ss.getSheets().length > 1) {
      ss.deleteSheet(sheets[i]);
    }
  }
}

// ============================================================
// 📊 RUN CORE ACCOUNTABILITY  (~3-4 min)
// ============================================================
// Saves snapshot, writes all accountability tabs:
//   Division Summary, BK Scorecard, Aging Risk, Pending Backlog,
//   Unassigned, Detach, MDS, Retention Risk, WoW tabs,
//   TL Detail tabs, Executive Dashboard, Trend History.
//
// Does NOT load Salesforce data — those tabs are unaffected.
// Does NOT auto-distribute to TL sheets.
// Run this every week for your core accountability cycle.
//
// v5.5: optional skipSnapshot=true → reads existing snapshots for WoW
//       but does NOT save a new one. Used by runCoreAnalysisNoSnapshot
//       to allow safe dev/test runs without polluting _History.
function runCoreAnalysis(skipSnapshot) {
  skipSnapshot = !!skipSnapshot;
  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var ui  = SpreadsheetApp.getUi();
  var t0  = new Date();

  // v5.5.4 diagnostic: instrument every writer so timeouts pinpoint which one stalled.
  // Logs the elapsed milliseconds for each step. After we use this to find the bottleneck,
  // we'll either fix the offending writer or move it into its own trigger phase.
  function timeIt(label, fn) {
    var ts = new Date();
    try {
      fn();
      var ms = new Date() - ts;
      Logger.log("⏱ " + label + ": " + ms + "ms");
    } catch (eT) {
      var ms2 = new Date() - ts;
      Logger.log("❌ " + label + " FAILED after " + ms2 + "ms: " + eT.message);
      throw eT;
    }
  }

  var built = buildRecords(ss);
  if (!built) { ui.alert("Error", 'No "Data" tab found or empty.', ui.ButtonSet.OK); return; }
  var activeRecords = built.activeRecords;
  var detachRecords = built.detachRecords;
  var mdsRecords    = built.mdsRecords;
  var retentionData = built.retentionData;

  if (activeRecords.length === 0) { ui.alert("Error", "No valid records.", ui.ButtonSet.OK); return; }

  // Load _History once — used by WoW, TL Detail, Trend History
  var histSheet = ss.getSheetByName("_History");
  var histDataCache = (histSheet && histSheet.getLastRow() >= 2) ? histSheet.getDataRange().getValues() : null;

  var prevSnapshot = loadLatestSnapshot(ss);
  var snapshotDate;
  if (skipSnapshot) {
    snapshotDate = "(not saved — dev run)";
    Logger.log("runCoreAnalysis: skipSnapshot=true — _History will NOT be updated this run.");
  } else {
    // v5.5.4 fix: snapshots include MDS orgs because they still live with the BA.
    // Excluding them caused Section 7 "Org Book Growth & Loss" to count MDS transitions
    // as "Removed" (-217 between Apr 30 and May 1 was actually 207 ACTIVE→MDS + ~10 true detaches).
    // Only DETACH is filtered out (already excluded by activeRecords).
    var snapshotRecords = activeRecords;
    snapshotDate = saveSnapshot(ss, snapshotRecords);
  }

  // Clear all output tabs (core + outreach) for a clean slate
  clearOutputTabs();

  // v5.5.4: Division Summary cut — duplicated by Executive Dashboard team comparison + BK Scorecard rolled up.
  // To restore, uncomment the next line.
  // writeDivisionSummary(ss, activeRecords);
  // v5.5.4: Each writer instrumented with timeIt so timeouts pinpoint the bottleneck.
  // Each is wrapped in try so one slow writer doesn't kill everything else.
  try {
    SpreadsheetApp.flush();
    timeIt("writeBKScorecard", function() { writeBKScorecard(ss, activeRecords); });
    SpreadsheetApp.flush();
  } catch (eBK) {
    Logger.log("⚠️ writeBKScorecard failed: " + eBK.message + " — continuing.");
  }
  try { timeIt("writeAgingRisk",        function() { writeAgingRisk(ss, activeRecords); });        } catch (e) { Logger.log("❌ writeAgingRisk: " + e.message); }
  try { timeIt("writeUnassignedOrgs",   function() { writeUnassignedOrgs(ss, activeRecords); });   } catch (e) { Logger.log("❌ writeUnassignedOrgs: " + e.message); }
  try { timeIt("writeDataSourceDiscrepancies", function() { writeDataSourceDiscrepancies(ss, built.records); }); } catch (e) { Logger.log("❌ writeDataSourceDiscrepancies: " + e.message); }
  if (detachRecords.length > 0) {
    try { timeIt("writeDetachTab",      function() { writeDetachTab(ss, detachRecords); });        } catch (e) { Logger.log("❌ writeDetachTab: " + e.message); }
  }
  if (mdsRecords.length > 0) {
    try { timeIt("writeMdsTab",         function() { writeMdsTab(ss, mdsRecords); });              } catch (e) { Logger.log("❌ writeMdsTab: " + e.message); }
  }
  try { timeIt("writeSrBkScorecard",    function() { writeSrBkScorecard(ss, mdsRecords); });       } catch (e) { Logger.log("❌ writeSrBkScorecard: " + e.message); }
  if (Object.keys(retentionData).length > 0) {
    try { timeIt("writeRetentionRisk",  function() { writeRetentionRisk(ss, activeRecords, retentionData); }); } catch (e) { Logger.log("❌ writeRetentionRisk: " + e.message); }
  }
  SpreadsheetApp.flush();

  var wowStats = null, wowClassified = null;
  if (prevSnapshot) {
    try {
      timeIt("writeWoWComparisonWithClassified", function() {
        var wowResult = writeWoWComparisonWithClassified(ss, activeRecords, prevSnapshot);
        wowStats = wowResult.stats; wowClassified = wowResult.classified;
      });
    } catch (e) { Logger.log("❌ writeWoWComparisonWithClassified: " + e.message); }
  }
  SpreadsheetApp.flush();

  // v5.5: Executive Dashboard is now written ONLY by runOutreachAnalysis.
  // Run Core doesn't have comms data loaded, so writing the dashboard here
  // produced misleading "100% no outreach" numbers. Better to leave the
  // previous run's dashboard in place until Outreach Analysis refreshes it
  // with the full picture.
  // v5.5.4: Trend History tab cut — historical trends not used. Snapshot still saved.
  SpreadsheetApp.flush();

  // Add a stale-warning banner to the existing dashboard if one exists from a previous run
  var dashSheet = ss.getSheetByName("Executive Dashboard");
  if (dashSheet) {
    dashSheet.getRange(2, 1).setValue(
      "⚠️ Snapshot: " + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MMMM d, yyyy") +
      " — Pending counts updated by Run Core. Run Outreach Analysis to refresh outreach metrics."
    ).setFontColor("#9C6500").setBackground("#FFEB9C").setFontWeight("bold");
    ss.setActiveSheet(dashSheet); ss.moveActiveSheet(1);
  }

  var elapsed = Math.round((new Date() - t0) / 1000);
  var pendingTotal = activeRecords.reduce(function(s, r) { return s + r.totalPending; }, 0);
  // v5.5.4: surface unbilled-work-risk count if any
  var unbilledCount = (built.unbilledWorkRiskRecords || []).length;
  var msg = "✅ Core Accountability complete (" + elapsed + "s)\n\n" +
    "Orgs: " + activeRecords.length + " (+" + detachRecords.length + " detach, +" + mdsRecords.length + " MDS)\n" +
    "Pending BKer: " + pendingTotal + "\n" +
    "Snapshot: " + snapshotDate;
  if (unbilledCount > 0) {
    msg += "\n🚨 " + unbilledCount + " unbilled-work-risk org(s) — DETACH-flagged but still have open/pending work";
  }
  // v5.5: Intercom chat data summary
  if (built.intercomData && built.intercomData.hasData) {
    var orgsWithChat = Object.keys(built.intercomData.byOrg).length;
    msg += "\nChat: " + built.intercomData.replyCount + " replies across " + orgsWithChat + " orgs";
  } else {
    msg += "\nChat: no Intercom data loaded";
  }
  if (wowStats) {
    msg += "\n\nWoW: ✅ " + wowStats.completed + "  🍒 " + wowStats.cherryPick +
      "  📉 " + wowStats.partial + "  ⛔ " + wowStats.zeroMov + "  🔴 " + wowStats.worse;
  }
  // v5.5: surface orphan TLs (orgs tagged to people not in current roster — likely departed)
  var orphanTLs = summarizeOrphanTLs(activeRecords);
  if (orphanTLs.length > 0) {
    var orphanCount = 0;
    var orphanNames = [];
    for (var oi = 0; oi < orphanTLs.length; oi++) {
      orphanCount += orphanTLs[oi].count;
      orphanNames.push(orphanTLs[oi].tlName + " (" + orphanTLs[oi].count + ")");
    }
    msg += "\n\n🚨 Orphan TL orgs: " + orphanCount + " orgs tagged to non-roster TLs — " +
      orphanNames.join(", ") + ".\n   See Unassigned Orgs tab. Reassign in source data to clean up.";
  }
  msg += "\n\n→ Run 📋 Refresh TL Detail Tabs for per-TL coaching tabs.\n→ Run 📞 Outreach Analysis for Salesforce tabs.\n→ Run 📨 Distribute when ready to push to TLs.";
  Logger.log("✅ runCoreAnalysis complete in " + elapsed + "s — all writers fired (or logged errors above).");
  ui.alert("Core Accountability", msg, ui.ButtonSet.OK);
}

// ============================================================
// 🧪 RUN CORE WITHOUT SNAPSHOT (v5.5)
// ============================================================
// Same as Run Core Accountability, but does NOT save a snapshot to _History.
// Use this for:
//   - Mid-week test runs (don't bloat _History with non-business data)
//   - Re-running after a script change to verify fix
//   - Any time you want output but don't want it in WoW history
// WoW comparisons still work — they read existing snapshots.
function runCoreAnalysisNoSnapshot() {
  runCoreAnalysis(true);
}

// ============================================================
// 📋 RUN TL DETAIL TABS ONLY  (~2-3 min)
// ============================================================
// Writes the 8 per-TL coaching tabs in the main workbook.
// Does NOT save a new snapshot — uses the most recent one for WoW context.
// Safe to run any time after Core. Run when doing coaching prep or 1:1 review.
// Optionally loads comms data if Salesforce tabs are present (adds outreach cols).
function runTLTabsOnly() {
  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var ui  = SpreadsheetApp.getUi();
  var t0  = new Date();

  var built = buildRecords(ss);
  if (!built) { ui.alert("Error", 'No "Data" tab found or empty.', ui.ButtonSet.OK); return; }
  var activeRecords = built.activeRecords;
  var retentionData = built.retentionData;

  // Load comms if available — adds outreach columns to TL detail tabs
  // v5.5: if Intercom data loaded, skip chat from Tasks All Time to avoid double-count
  var skipChat = !!(built.intercomData && built.intercomData.hasData);
  var commsData = loadCommsData(ss, skipChat);
  if (commsData && commsData.hasData) {
    applyProximityRule(commsData.byOrg);
    attachCommsData(activeRecords, commsData);
  }

  var prevSnapshot = loadLatestSnapshot(ss);
  var wowClassified = null;
  if (prevSnapshot) {
    var wowResult = writeWoWComparisonWithClassified(ss, activeRecords, prevSnapshot);
    wowClassified = wowResult.classified;
  }

  var divStats = computeDivisionStats(activeRecords);
  writeTLDetailTabs(ss, activeRecords, commsData, divStats, wowClassified, prevSnapshot, retentionData, detachRecords);
  SpreadsheetApp.flush();

  var elapsed = Math.round((new Date() - t0) / 1000);
  var msg = "✅ TL Detail Tabs refreshed (" + elapsed + "s)\n\n" +
    "Orgs: " + activeRecords.length + "\n" +
    (commsData && commsData.hasData ? "Outreach data included." : "No outreach data — Salesforce tabs not found.");
  // v5.5: Intercom chat data summary
  if (built.intercomData && built.intercomData.hasData) {
    var orgsWithChat = Object.keys(built.intercomData.byOrg).length;
    msg += "\nChat: " + built.intercomData.replyCount + " replies across " + orgsWithChat + " orgs";
  } else {
    msg += "\nChat: no Intercom data loaded";
  }
  msg += "\n\n→ Run 📨 Distribute when ready to push to TLs.";
  ui.alert("TL Detail Tabs", msg, ui.ButtonSet.OK);
}

// ============================================================
// 📞 RUN OUTREACH ANALYSIS  (~2-3 min)
// ============================================================
// Loads Salesforce activity data and refreshes outreach-derived tabs:
//   TL Outreach, Demo Outcomes, TL Scorecard,
//   Blitz Scorecard, Pro Responsiveness, Capacity Model.
//
// Does NOT save a new snapshot or touch WoW/core tabs.
// Safe to run multiple times — only rewrites its own tabs.
// Run before 1:1s, Steve meetings, or when tuning the capacity model.
function runOutreachAnalysis() {
  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var ui  = SpreadsheetApp.getUi();
  var t0  = new Date();

  var built = buildRecords(ss);
  if (!built) { ui.alert("Error", 'No "Data" tab found or empty.', ui.ButtonSet.OK); return; }
  var activeRecords = built.activeRecords;

  // Load Salesforce — this is the expensive part
  // v5.5: skip chat from Tasks All Time when Intercom is the authoritative source
  var skipChat = !!(built.intercomData && built.intercomData.hasData);
  var commsData = loadCommsData(ss, skipChat);
  if (!commsData || !commsData.hasData) {
    ui.alert("No Outreach Data", "No activity found in Tasks All Time or Demos All Time tabs.\nAdd those tabs via IMPORTRANGE to enable outreach analysis.", ui.ButtonSet.OK);
    return;
  }
  if (commsData && commsData.hasData) applyProximityRule(commsData.byOrg);
  attachCommsData(activeRecords, commsData);

  // _History for Capacity Model and Pro Responsiveness
  var histSheet = ss.getSheetByName("_History");
  var histDataCache = (histSheet && histSheet.getLastRow() >= 2) ? histSheet.getDataRange().getValues() : null;
  var prevSnapshot = loadLatestSnapshot(ss);

  // Only clear the outreach tabs — leave core accountability tabs untouched
  clearOutreachTabs();

  // v5.5.6: Touchpoint Baselines runs FIRST so it succeeds even if writeTLOutreach
  // (a known-slow writer) hits a Sheets timeout later in the phase.
  try { writeTouchpointBaselinesTab(ss, activeRecords, commsData); }
  catch (e) { Logger.log("⚠️ writeTouchpointBaselinesTab: " + e.message); }
  try { SpreadsheetApp.flush(); } catch (e) { Logger.log("⚠️ flush after Touchpoint Baselines: " + e.message); }

  // v5.5.7: BA Performance Rollup — single-page rollup of acts/demos/detach/baseline
  // for 30/60/90 day windows. Receives FULL records (not activeRecords) so detach
  // orgs can be counted. retentionData provides detach-date proxy.
  // v5.5.8: also receives intercomData for Chats + Chat Orgs columns.
  try { writeBAPerformanceRollupTab(ss, built.records, commsData, built.retentionData, built.intercomData); }
  catch (e) { Logger.log("⚠️ writeBAPerformanceRollupTab: " + e.message); }
  try { SpreadsheetApp.flush(); } catch (e) { Logger.log("⚠️ flush after BA Performance Rollup: " + e.message); }

  try { writeTLOutreach(ss, commsData, activeRecords); }
  catch (e) { Logger.log("⚠️ writeTLOutreach: " + e.message); }
  try { SpreadsheetApp.flush(); } catch (e) { Logger.log("⚠️ flush after writeTLOutreach: " + e.message); }
  try { writeDemoOutcomesTab(ss, commsData); }
  catch (e) { Logger.log("⚠️ writeDemoOutcomesTab: " + e.message); }
  try { SpreadsheetApp.flush(); } catch (e) { Logger.log("⚠️ flush after writeDemoOutcomesTab: " + e.message); }
  try { writeTLScorecardTab(ss, activeRecords, commsData, histDataCache, built.intercomData, built.detachRecords); }
  catch (e) { Logger.log("⚠️ writeTLScorecardTab: " + e.message); }
  try { SpreadsheetApp.flush(); } catch (e) { Logger.log("⚠️ flush after writeTLScorecardTab: " + e.message); }
  try { writeBlitzScorecard(ss, activeRecords, commsData, prevSnapshot); }
  catch (e) { Logger.log("⚠️ writeBlitzScorecard: " + e.message); }
  try { SpreadsheetApp.flush(); } catch (e) { Logger.log("⚠️ flush after writeBlitzScorecard: " + e.message); }
  try { writeProResponsiveness(ss, activeRecords, histDataCache); }
  catch (e) { Logger.log("⚠️ writeProResponsiveness: " + e.message); }
  try { writeCapacityModel(ss, activeRecords, commsData, histDataCache, built.intercomData); }
  catch (e) { Logger.log("⚠️ writeCapacityModel: " + e.message); }
  try { SpreadsheetApp.flush(); } catch (e) { Logger.log("⚠️ flush after writeCapacityModel: " + e.message); }

  // v5.5: rewrite Executive Dashboard with full picture (Core's version had no comms data
  // and skipped writing the dashboard entirely; Outreach is the one that produces accurate numbers)
  var wowStats = null;
  if (prevSnapshot) {
    var prevMap = prevSnapshot.records;
    wowStats = { completed: 0, cherryPick: 0, partial: 0, zeroMov: 0, worse: 0, newItem: 0 };
    for (var i = 0; i < activeRecords.length; i++) {
      var r = activeRecords[i];
      var prev = prevMap[r.orgId];
      if (!prev) {
        if (r.totalPending > 0) wowStats.newItem++;
        continue;
      }
      var pendChange = r.totalPending - prev.totalPending;
      var agingChange = (r.worstOldest !== null && prev.worstOldest !== null) ? r.worstOldest - prev.worstOldest : null;
      if (prev.totalPending <= 0) {
        if (r.totalPending > 0) wowStats.worse++;
      } else if (r.totalPending === 0) {
        if (agingChange !== null && agingChange > 0) wowStats.cherryPick++;
        else wowStats.completed++;
      } else if (pendChange > 0) wowStats.worse++;
      else if (pendChange === 0) wowStats.zeroMov++;
      else wowStats.partial++;
    }
  }
  writeExecutiveDashboard(ss, activeRecords, commsData, prevSnapshot, wowStats, built.retentionData);
  SpreadsheetApp.flush();

  SpreadsheetApp.flush();

  var elapsed = Math.round((new Date() - t0) / 1000);
  var msg = "✅ Outreach Analysis complete (" + elapsed + "s)\n\n" +
    "Activities loaded: " + commsData.totalRows +
    "\n  Tasks: " + (commsData.taskRows||0) +
    " | Demos: " + (commsData.demoRows||0) +
    " | Intro: " + (commsData.introRows||0);
  // v5.5: chat skip + Intercom summary
  if (skipChat && commsData.chatRowsSkipped > 0) {
    msg += "\n  Chat (skipped from Tasks, Intercom is source): " + commsData.chatRowsSkipped;
  }
  if (built.intercomData && built.intercomData.hasData) {
    var orgsWithChat = Object.keys(built.intercomData.byOrg).length;
    msg += "\n  Intercom: " + built.intercomData.replyCount + " replies across " + orgsWithChat + " orgs";
  }
  // v5.5.4: SMS_History authoritative source summary
  if (commsData.smsHistoryLoaded > 0) {
    msg += "\n  SMS_History: " + commsData.smsHistoryLoaded + " rows loaded (Tasks SMS skipped: " +
      (commsData.smsRowsSkipped||0) + ")";
  } else if (commsData.smsRowsSkipped === 0) {
    msg += "\n  SMS: from Tasks All Time only (SMS_History tab not present)";
  }
  if (commsData.unmatchedNames && Object.keys(commsData.unmatchedNames).length > 0) {
    var unmatched = Object.keys(commsData.unmatchedNames);
    msg += "\n⚠️ " + unmatched.length + " unmatched name(s): " + unmatched.slice(0,5).join(", ");
    if (unmatched.length > 5) msg += " (+" + (unmatched.length-5) + " more)";
  }
  msg += "\n\n→ Core accountability tabs are unchanged.\n→ Run 📨 Distribute when ready to push to TLs.";
  ui.alert("Outreach Analysis", msg, ui.ButtonSet.OK);
}

// v5.5.4: 🔄 Run Everything button + function removed — superseded by 🚀 Run Full Analysis (orchestrator).

// Keep old name as alias so any saved triggers still work
function runAnalysis() { runCoreAnalysis(); }

// ============================================================
// COMMS DATA LOADER
// ============================================================
// Reads from two tabs with DIFFERENT layouts:
//   "Tasks All Time" = Salesforce Tasks (calls, emails, texts, chats)
//   "Demos All Time" = Salesforce Demos (onboarding/support calls)
// Returns combined dataset: { hasData, totalRows, byOrg, byTL, unmatchedNames }
//
// v5.5: `skipChat` param — when true, Chat activities in Tasks All Time are
//       dropped. Used when Intercom data is available (avoids double-counting
//       the same Intercom chats that are already in Tasks All Time via a
//       separate Salesforce sync).
function loadCommsData(ss, skipChat) {
  skipChat = !!skipChat;
  // v5.5.4: Auto-detect SMS_History tab. When populated, it becomes the authoritative
  // source for SMS volume and Tasks All Time SMS rows are skipped to avoid double-count.
  var smsHistorySheet = ss.getSheetByName("SMS_History");
  var skipSMS = !!(smsHistorySheet && smsHistorySheet.getLastRow() >= 2);
  var today = new Date();
  today.setHours(0, 0, 0, 0);

  var byOrg = {};
  var byTL = {};
  var validRows = 0, taskRows = 0, introRows = 0;
  var chatRowsSkipped = 0;
  var smsRowsSkipped = 0;
  var smsHistoryLoaded = 0;
  var unmatchedNames = {};

  // Build Account Name → Org ID lookup from the Data tab.
  // Used to resolve org IDs for Demos All Time rows which don't include an Org ID column.
  var accountToOrgId = {};
  var dataTab = ss.getSheetByName("Data");
  if (dataTab && dataTab.getLastRow() >= 2) {
    var dataRows = readWithRetry(dataTab, "Data (in loadCommsData)");
    for (var d = 1; d < dataRows.length; d++) {
      var accName = String(dataRows[d][COL.NAME] || "").trim().toLowerCase();
      var accOrgId = String(dataRows[d][COL.ORG_ID] || "").trim();
      if (accName && accOrgId && accOrgId !== "null") {
        accountToOrgId[accName] = accOrgId;
      }
    }
    Logger.log("Account→OrgId map built: " + Object.keys(accountToOrgId).length + " entries");
  }

  // --- Process COMMS tab (Tasks report) ---
  var commsSheet = ss.getSheetByName("Tasks All Time");
  if (commsSheet && commsSheet.getLastRow() >= 2) {
    var commsData = readWithRetry(commsSheet, "Tasks All Time");
    for (var i = 1; i < commsData.length; i++) {
      var row = commsData[i];
      var ownerName = String(row[COMMS_COL.OWNER_NAME] || "").trim();
      var orgId = String(row[COMMS_COL.ORG_ID] || "").trim();
      var subject = String(row[COMMS_COL.SUBJECT] || "").trim();
      // Date: prefer Date (col F), fall back to Created Date (col E).
      // SMS-Magic rows always have blank Date — Created Date is the reliable fallback.
      var dateRaw = (row[COMMS_COL.DATE] && String(row[COMMS_COL.DATE]).trim() !== "")
        ? row[COMMS_COL.DATE]
        : row[COMMS_COL.CREATED];

      if (!orgId || orgId === "" || orgId === "null") continue;
      if (!ownerName || ownerName === "") continue;

      var ownerEmail = resolveOwnerEmail(ownerName);
      if (!ownerEmail) {
        unmatchedNames[ownerName] = (unmatchedNames[ownerName] || 0) + 1;
        continue;
      }

      var actDate = parseDate(dateRaw);
      if (!actDate) continue;
      // Cap future dates — Salesforce Completed Date/Time can be a future scheduled date.
      // Any activity date beyond today is invalid and gets dropped.
      if (actDate > today) continue;

      // Parse activity type from Subject field
      var actType = parseActivityTypeFromSubject(subject);

      // v5.5: skip chat entries when Intercom data is providing them separately.
      // Intercom is the authoritative source for chat engagement — Tasks All Time
      // has the same chats via a Salesforce sync, so counting both would double.
      if (skipChat && actType === "Chat") { chatRowsSkipped++; continue; }

      // v5.5.4: skip SMS rows when SMS_History tab is the authoritative source.
      // Same pattern as skipChat — SMS_History feed is more complete than the
      // SMS-Magic rows that show up in Tasks All Time, so we use one or the other.
      if (skipSMS && (actType === "SMS_Inbound" || actType === "SMS_Outbound")) {
        smsRowsSkipped++; continue;
      }

      validRows++; taskRows++;

      // --- Call-specific data (v5.4) ---
      // Parser returns Call_Connected, Call_Voicemail, or Call_NoAnswer — all need duration lookup
      var callData = null;
      if (actType === "Call_Connected" || actType === "Call_Voicemail" ||
          actType === "Call_NoAnswer" || actType === "Call") {
        var connectedRaw    = row[COMMS_COL.CONNECTED_TIME];
        var disconnectedRaw = row[COMMS_COL.DISCONNECTED_TIME];
        var callDuration = null;
        if (connectedRaw && disconnectedRaw) {
          var connectedDate    = parseDate(connectedRaw);
          var disconnectedDate = parseDate(disconnectedRaw);
          if (connectedDate && disconnectedDate && disconnectedDate > connectedDate) {
            callDuration = Math.round((disconnectedDate.getTime() - connectedDate.getTime()) / 1000);
          }
        }
        var lowerSubj = subject.toLowerCase();
        var callDirection = lowerSubj.indexOf("outbound") >= 0 ? "outbound" :
                            lowerSubj.indexOf("inbound")  >= 0 ? "inbound"  : "unknown";
        callData = { duration: callDuration, direction: callDirection };
      }

      addActivity(byOrg, byTL, orgId, actDate, actType, ownerEmail, today, callData);
    }
  }

  // --- Process DEMOS tab (Demos report) ---
  var demosSheet = ss.getSheetByName("Demos All Time");
  var demoRowsLoaded = 0, demoRowsSkippedStatus = 0, demoRowsSkippedOwner = 0, demoRowsSkippedDate = 0;
  // demoOutcomes: { email: { attended, booked, rescheduled, missed, cancelled } } — all-time per TL
  // demoOutcomesByMonth: { "yyyy-MM": { attended, booked, rescheduled, missed, cancelled } } — division total by month
  // demoOutcomesByTLMonth: { email: { "yyyy-MM": { attended, ... } } } — per TL per month
  var demoOutcomes = {};
  var demoOutcomesByMonth = {};
  var demoOutcomesByTLMonth = {};
  if (demosSheet && demosSheet.getLastRow() >= 2) {
    var demosData = readWithRetry(demosSheet, "Demos All Time");

    // DIAGNOSTIC: log first data row and header row so we can verify column mapping
    Logger.log("Demos All Time — total rows: " + (demosData.length - 1));
    Logger.log("Demos All Time — header row: " + JSON.stringify(demosData[0]));
    if (demosData.length >= 2) Logger.log("Demos All Time — data row 1: " + JSON.stringify(demosData[1]));
    if (demosData.length >= 3) Logger.log("Demos All Time — data row 2: " + JSON.stringify(demosData[2]));

    for (var i = 1; i < demosData.length; i++) {
      var row = demosData[i];
      var status = String(row[DEMOS_COL.STATUS] || "").trim().toLowerCase();
      if (!status) continue;

      var ownerName = String(row[DEMOS_COL.OWNER_NAME] || "").trim();
      var ownerEmail = ownerName ? resolveOwnerEmailStrict(ownerName) : null;

      // Get date for month bucketing — same logic as activity date
      var demoDate = parseDate(row[DEMOS_COL.BOOKED_DATE]);
      if (!demoDate) demoDate = parseDate(row[DEMOS_COL.LAST_MOD_DATE]);
      var mk = (demoDate && !isNaN(demoDate.getTime()) && demoDate <= today) ?
        Utilities.formatDate(demoDate, Session.getScriptTimeZone(), "yyyy-MM") : null;

      // Only count roster members in both all-time and month-over-month
      if (ownerEmail) {
        // All-time per-TL
        if (!demoOutcomes[ownerEmail]) {
          demoOutcomes[ownerEmail] = { attended:0, booked:0, rescheduled:0, missed:0, cancelled:0 };
        }
        var oc = demoOutcomes[ownerEmail];
        if (status === "attended")          oc.attended++;
        else if (status === "booked")       oc.booked++;
        else if (status === "re-scheduled") oc.rescheduled++;
        else if (status === "missed")       oc.missed++;
        else if (status === "cancelled")    oc.cancelled++;

        // Month-over-month division total (only past months with valid dates)
        if (mk) {
          if (!demoOutcomesByMonth[mk]) {
            demoOutcomesByMonth[mk] = { attended:0, booked:0, rescheduled:0, missed:0, cancelled:0 };
          }
          var moc = demoOutcomesByMonth[mk];
          if (status === "attended")          moc.attended++;
          else if (status === "booked")       moc.booked++;
          else if (status === "re-scheduled") moc.rescheduled++;
          else if (status === "missed")       moc.missed++;
          else if (status === "cancelled")    moc.cancelled++;

          // Per-TL per-month tracking
          if (!demoOutcomesByTLMonth[ownerEmail]) demoOutcomesByTLMonth[ownerEmail] = {};
          if (!demoOutcomesByTLMonth[ownerEmail][mk]) {
            demoOutcomesByTLMonth[ownerEmail][mk] = { attended:0, booked:0, rescheduled:0, missed:0, cancelled:0 };
          }
          var tlmoc = demoOutcomesByTLMonth[ownerEmail][mk];
          if (status === "attended")          tlmoc.attended++;
          else if (status === "booked")       tlmoc.booked++;
          else if (status === "re-scheduled") tlmoc.rescheduled++;
          else if (status === "missed")       tlmoc.missed++;
          else if (status === "cancelled")    tlmoc.cancelled++;
        }
      }

      // Existing outreach-count logic — only valid statuses count as activity
      if (VALID_DEMO_STATUSES.indexOf(status) === -1) { demoRowsSkippedStatus++; continue; }

      if (!ownerName) continue;
      if (!ownerEmail) {
        unmatchedNames[ownerName] = (unmatchedNames[ownerName] || 0) + 1;
        demoRowsSkippedOwner++;
        continue;
      }

      // Resolve Org ID
      var orgId = String(row[12] || "").trim();
      if (!orgId || orgId === "null" || isNaN(Number(orgId))) {
        var accountName = String(row[DEMOS_COL.ACCOUNT] || "").trim();
        orgId = accountToOrgId[accountName.toLowerCase()] || "";
      }
      if (!orgId) continue;

      var actDate = parseDate(row[DEMOS_COL.BOOKED_DATE]);
      if (!actDate) actDate = parseDate(row[DEMOS_COL.LAST_MOD_DATE]);
      if (!actDate) { demoRowsSkippedDate++; continue; }
      if (actDate > today) { demoRowsSkippedDate++; continue; }

      validRows++;
      demoRowsLoaded++;
      addActivity(byOrg, byTL, orgId, actDate, "Demo", ownerEmail, today);
    }
  }
  Logger.log("Demos All Time: " + demoRowsLoaded + " loaded, " + demoRowsSkippedStatus +
    " skipped (status), " + demoRowsSkippedOwner + " skipped (owner not in roster), " +
    demoRowsSkippedDate + " skipped (no date).");
  var unmatchedKeys = Object.keys(unmatchedNames);
  if (unmatchedKeys.length > 0) {
    Logger.log("Comms/Demos: " + unmatchedKeys.length + " unmatched names (not in TL roster, skipped):");
    for (var i = 0; i < unmatchedKeys.length; i++) {
      Logger.log("  \"" + unmatchedKeys[i] + "\" (" + unmatchedNames[unmatchedKeys[i]] + " rows)");
    }
  }

  // --- Onboarding tab — STATUS MAP ONLY (no activity counting) ---
  // The onboarding team now co-manages this tab for their own purposes,
  // causing data gaps. We use it only for the "Intro Meeting Status" flag
  // in Org Detail. Demo activity comes from Demos All Time only.
  var onboardingByOrg = loadOnboardingData(ss);

  // --- SMS_History tab (v5.5.4) — authoritative SMS source ---
  // When this tab is populated, Tasks All Time SMS rows were already skipped above
  // (see skipSMS check). This loader feeds the more-complete SMS records into byOrg/byTL
  // through the same addActivity() path as everything else.
  if (skipSMS) {
    var smsResult = loadSMSHistoryData(ss, byOrg, byTL, accountToOrgId, today, unmatchedNames);
    smsHistoryLoaded = smsResult.loaded;
    validRows += smsResult.loaded;
    Logger.log("SMS_History: " + smsHistoryLoaded + " rows loaded; " + smsRowsSkipped +
      " SMS rows skipped from Tasks All Time to avoid double-count.");
  } else {
    Logger.log("SMS_History: tab not present or empty — using Tasks All Time SMS rows only.");
  }

  return { hasData: validRows > 0, totalRows: validRows,
           taskRows: taskRows, demoRows: demoRowsLoaded, introRows: 0,
           chatRowsSkipped: chatRowsSkipped,
           smsRowsSkipped: smsRowsSkipped,
           smsHistoryLoaded: smsHistoryLoaded,
           byOrg: byOrg, byTL: byTL,
           unmatchedNames: unmatchedNames, onboardingByOrg: onboardingByOrg,
           demoOutcomes: demoOutcomes, introOutcomes: {},
           demoOutcomesByMonth: demoOutcomesByMonth,
           demoOutcomesByTLMonth: demoOutcomesByTLMonth };
}


// ============================================================
// ONBOARDING DATA LOADER (v5.3)
// ============================================================
// Reads from the "Onboarding" tab (IMPORTRANGE from onboarding document)
// Returns a map of orgId -> { statusClass, statusLabel, bookedDate, ownerName, caseNumber, accountName }
// statusClass values:
//   "good"         -- Attended, Booked, Re-Scheduled (onboarding on track)
//   "needs_action" -- Missed, Cancelled (still needs to be scheduled)
//   "unknown"      -- unrecognized status value
function loadOnboardingData(ss) {
  var onboardingByOrg = {};
  var onboardingSheet = ss.getSheetByName("Onboarding");
  if (!onboardingSheet || onboardingSheet.getLastRow() < 2) {
    Logger.log("Onboarding tab not found or empty -- skipping onboarding data.");
    return onboardingByOrg;
  }
  var data = readWithRetry(onboardingSheet, "Onboarding");
  var loaded = 0, skippedOwner = 0;
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var orgId = String(row[ONBOARDING_COL.ORG_ID] || "").trim();
    if (!orgId || orgId === "" || orgId === "null") continue;

    // Only store records owned by our roster — excludes tax team and other departments
    var ownerName = String(row[ONBOARDING_COL.OWNER_NAME] || "").trim();
    if (!ownerName || !NAME_TO_EMAIL[ownerName.toLowerCase()]) { skippedOwner++; continue; }

    var rawStatus = String(row[ONBOARDING_COL.STATUS] || "").trim();
    var status = rawStatus.toLowerCase();
    var bookedDate = parseDate(row[ONBOARDING_COL.BOOKED_DATE]);
    var caseNumber = String(row[ONBOARDING_COL.CASE_NUMBER] || "").trim();
    var accountName = String(row[ONBOARDING_COL.ACCOUNT] || "").trim();
    var statusClass = "unknown";
    var statusLabel = rawStatus || "Unknown";
    if (ONBOARDING_GOOD_STATUSES.indexOf(status) >= 0) statusClass = "good";
    else if (ONBOARDING_NEEDS_ACTION_STATUSES.indexOf(status) >= 0) statusClass = "needs_action";

    // Keep the most recent record per org (latest bookedDate wins)
    if (!onboardingByOrg[orgId] || (bookedDate && onboardingByOrg[orgId].bookedDate && bookedDate > onboardingByOrg[orgId].bookedDate)) {
      onboardingByOrg[orgId] = { statusClass: statusClass, statusLabel: statusLabel, bookedDate: bookedDate, ownerName: ownerName, caseNumber: caseNumber, accountName: accountName };
    }
    loaded++;
  }
  Logger.log("Onboarding: " + loaded + " records loaded, " + skippedOwner + " skipped (owner not on roster), " + Object.keys(onboardingByOrg).length + " unique orgs.");
  return onboardingByOrg;
}

// ============================================================
// RETENTION DATA LOADER
// ============================================================
// Reads "Retention_Raw" tab (IMPORTRANGE from retention workbook).
// Returns map: orgId → {
//   openCases, closedCases, totalCases,
//   oldestOpenDate, newestCaseDate,
//   cancellationReasons (array of unique reasons),
// ============================================================
// ROSTER MINIMAL LOADER (v5.5.2 — Phase 2 prep slice)
// ============================================================
// Reads the "Roster" tab if present (IMPORTRANGE'd from INHA_Roster_v1).
// Returns a map structured for direct lookups:
//   { byEmail: {email: rosterRow}, byPod: {pod: [rows]}, byTeam: {team: [rows]}, available: bool }
//
// Used by Section 5b PM Capacity to count BKs directly per the org chart instead of
// deriving from org-record assignments (which is circular and double-counts for super pods).
//
// Roster tab schema (18 columns, see INHA_Roster_v1 ROSTER tab):
//   A employee_id | B legal_name | C display_name | D slack_display_name | E name_aliases
//   F email       | G slack_user_id | H role      | I team               | J pod
//   K manager_pod | L manager_name  | M tl_responsibilities | N excluded_from_checkdown
//   O effective_start | P effective_end | Q status | R notes
//
// If the Roster tab doesn't exist or is empty, returns { available: false } and callers
// fall back to legacy logic.
function loadRosterMap(ss) {
  var sheet = ss.getSheetByName("Roster");
  if (!sheet || sheet.getLastRow() < 2) {
    Logger.log("Roster: tab not found or empty — falling back to hardcoded roster + org-derived BK counts.");
    return { available: false, byEmail: {}, byPod: {}, byTeam: {} };
  }

  // v5.6.0: ROSTER=0 IMPORTRANGE RETRY
  // ====================================
  // On first run of the day, the Roster tab IMPORTRANGE occasionally returns 0
  // data rows (cell hasn't fully resolved by the time the script reads it). The
  // observable signature is getLastRow() returning 1 (header only) or
  // getDataRange returning an empty array. When this happens, the script falls
  // back to hard-coded roster which misses anyone added since the last code
  // deploy.
  //
  // Fix: if the initial read returns < 2 rows OR getValues yields all-empty
  // emails, sleep 5s and retry (up to 3 times total). The IMPORTRANGE typically
  // resolves within 5-10s of first read.
  var data = sheet.getDataRange().getValues();
  var emailColHasData = false;
  for (var probe = 1; probe < data.length && probe < 5; probe++) {
    if (String(data[probe][5] || "").trim()) { emailColHasData = true; break; }
  }
  if (data.length < 2 || !emailColHasData) {
    Logger.log("Roster: initial read returned " + data.length + " rows with " +
               (emailColHasData ? "" : "no ") + "email data — IMPORTRANGE may be settling. Retrying...");
    for (var retry = 0; retry < 3; retry++) {
      Utilities.sleep(5000);  // 5s pause for IMPORTRANGE to populate
      data = sheet.getDataRange().getValues();
      emailColHasData = false;
      for (var probe2 = 1; probe2 < data.length && probe2 < 5; probe2++) {
        if (String(data[probe2][5] || "").trim()) { emailColHasData = true; break; }
      }
      if (data.length >= 2 && emailColHasData) {
        Logger.log("Roster: retry " + (retry + 1) + " succeeded — " + data.length + " rows now available.");
        break;
      }
      Logger.log("Roster: retry " + (retry + 1) + " still empty, waiting...");
    }
    if (data.length < 2 || !emailColHasData) {
      Logger.log("Roster: IMPORTRANGE never settled after 3 retries — falling back to hardcoded roster.");
      return { available: false, byEmail: {}, byPod: {}, byTeam: {} };
    }
  }

  var byEmail = {};
  var byPod = {};
  var byTeam = {};
  var loaded = 0;
  // Skip header row (i=0)
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var email = String(row[5] || "").trim().toLowerCase();
    var role = String(row[7] || "").trim();
    var team = String(row[8] || "").trim();
    var pod = String(row[9] || "").trim();
    var status = String(row[16] || "").trim().toLowerCase();
    if (!email || status !== "active") continue;  // departed/incoming/leave excluded
    var rec = {
      employee_id: String(row[0] || "").trim(),
      legal_name: String(row[1] || "").trim(),
      display_name: String(row[2] || "").trim(),
      name_aliases: String(row[4] || "").trim(),
      email: email,
      role: role,
      team: team,
      pod: pod,
      manager_pod: String(row[10] || "").trim(),
      manager_name: String(row[11] || "").trim(),
      tl_responsibilities: String(row[12] || "").trim(),
      excluded_from_checkdown: String(row[13] || "").trim().toLowerCase() === "true",
      status: status
    };
    byEmail[email] = rec;
    if (pod) {
      if (!byPod[pod]) byPod[pod] = [];
      byPod[pod].push(rec);
    }
    if (team) {
      if (!byTeam[team]) byTeam[team] = [];
      byTeam[team].push(rec);
    }
    loaded++;
  }
  Logger.log("Roster: loaded " + loaded + " active people across " +
    Object.keys(byPod).length + " pods, " + Object.keys(byTeam).length + " teams.");
  return { available: true, byEmail: byEmail, byPod: byPod, byTeam: byTeam };
}

// Counts BKs (regular + Sr. BK) managed by a given PM, sourced from roster directly.
// Returns { count, regBKs, srBKs, source } where source = "roster" or "fallback".
// If roster is unavailable or PM not found in roster, returns null so caller can fall back.
function countBKsManagedByPM(pmEmail, rosterMap) {
  if (!rosterMap || !rosterMap.available) return null;
  var pmRec = rosterMap.byEmail[String(pmEmail || "").trim().toLowerCase()];
  if (!pmRec || !pmRec.pod) return null;
  var podPeople = rosterMap.byPod[pmRec.pod] || [];
  var regBKs = 0, srBKs = 0;
  for (var i = 0; i < podPeople.length; i++) {
    var p = podPeople[i];
    if (p.role === "BK") regBKs++;
    else if (p.role === "Sr. BK") srBKs++;
  }
  return { count: regBKs + srBKs, regBKs: regBKs, srBKs: srBKs, source: "roster" };
}

// ============================================================
// SMS_HISTORY LOADER (v5.5.4)
// ============================================================
// Reads the "SMS_History" tab (manually pasted export until live MBO Data Source feed).
// Headers: Record number | Direction | Account Name | Org ID | CreatedOn | Owner Name
// Direction "Inbound" → SMS_Inbound activity (pro-initiated, ~8 min cost)
// Direction "Outbound" → SMS_Outbound activity (BA-sent, ~2 min cost)
// Feeds into byOrg / byTL via shared addActivity() so per-tier minute math, daysSince,
// last-contact, and demo cadence all naturally include SMS volume from this source.
// Skipped when the tab is empty (Tasks All Time SMS rows are used as fallback).
function loadSMSHistoryData(ss, byOrg, byTL, accountToOrgId, today, unmatchedNames) {
  var sheet = ss.getSheetByName("SMS_History");
  if (!sheet || sheet.getLastRow() < 2) return { loaded: 0 };

  var data = readWithRetry(sheet, "SMS_History");
  var loaded = 0, skippedNoOrg = 0, skippedNoOwner = 0, skippedDate = 0, skippedDirection = 0;

  for (var i = 1; i < data.length; i++) {
    var row = data[i];

    // Org ID — try direct column first, fall back to Account Name lookup
    var rawOrgId = row[SMS_HISTORY_COL.ORG_ID];
    var orgId = "";
    if (rawOrgId != null && rawOrgId !== "") {
      var num = Number(rawOrgId);
      orgId = !isNaN(num) ? String(Math.trunc(num)) : String(rawOrgId).trim();
    }
    if (!orgId || orgId === "null") {
      var accName = String(row[SMS_HISTORY_COL.ACCOUNT] || "").trim().toLowerCase();
      if (accName && accountToOrgId && accountToOrgId[accName]) {
        orgId = accountToOrgId[accName];
      }
    }
    if (!orgId) { skippedNoOrg++; continue; }

    // Owner — strict match against TL roster
    var ownerName = String(row[SMS_HISTORY_COL.OWNER_NAME] || "").trim();
    if (!ownerName) { skippedNoOwner++; continue; }
    var ownerEmail = resolveOwnerEmail(ownerName);
    if (!ownerEmail) {
      unmatchedNames[ownerName] = (unmatchedNames[ownerName] || 0) + 1;
      skippedNoOwner++;
      continue;
    }

    // Date — CreatedOn
    var actDate = parseDate(row[SMS_HISTORY_COL.CREATED_ON]);
    if (!actDate) { skippedDate++; continue; }
    if (actDate > today) { skippedDate++; continue; }

    // Direction → activity type
    var dir = String(row[SMS_HISTORY_COL.DIRECTION] || "").trim().toLowerCase();
    var actType = null;
    if (dir.indexOf("in") === 0)        actType = "SMS_Inbound";
    else if (dir.indexOf("out") === 0)  actType = "SMS_Outbound";
    else { skippedDirection++; continue; }

    addActivity(byOrg, byTL, orgId, actDate, actType, ownerEmail, today);
    loaded++;
  }

  Logger.log("SMS_History: " + loaded + " loaded | skipped: " +
    skippedNoOrg + " no-org, " + skippedNoOwner + " no/unrecognized owner, " +
    skippedDate + " bad date, " + skippedDirection + " unrecognized direction.");
  return { loaded: loaded };
}

// ============================================================
// RETENTION RAW LOADER
// ============================================================
// Reads "Retention_Raw" tab (IMPORTRANGE'd from retention workbook).
// Returns map: orgId -> { openCases, closedCases, totalCases, oldestOpenDate,
//                         newestCaseDate, cancellationReasons, cancellationNotes,
//                         planType, hasOpenCase (bool) }
// All-time: no date filter — captures backlog going back to last year.
// "Open" = status field does NOT contain the word "Closed".
function loadRetentionData(ss) {
  var retentionByOrg = {};
  var retSheet = ss.getSheetByName("Retention_Raw");
  if (!retSheet || retSheet.getLastRow() < 2) {
    Logger.log("Retention_Raw tab not found or empty — skipping retention data.");
    return retentionByOrg;
  }
  var data = readWithRetry(retSheet, "Retention_Raw");
  var loaded = 0, skippedNoOrg = 0, skippedOutOfScope = 0;

  // Helper: case-insensitive contains-any check
  function matchesAnyKeyword(str, keywords) {
    if (!str) return false;
    var lower = str.toLowerCase();
    for (var k = 0; k < keywords.length; k++) {
      if (lower.indexOf(keywords[k]) !== -1) return true;
    }
    return false;
  }
  function statusMatches(status, list) {
    var lower = status.toLowerCase();
    for (var k = 0; k < list.length; k++) {
      if (lower === list[k]) return true;
    }
    return false;
  }

  for (var i = 1; i < data.length; i++) {
    var row = data[i];

    // ---- Plan Type in-scope filter (runs FIRST — drop out-of-scope rows entirely) ----
    var planType = String(row[RETENTION_COL.PLAN_TYPE] || "").trim();
    if (!matchesAnyKeyword(planType, RETENTION_INSCOPE_PLAN_KEYWORDS)) {
      skippedOutOfScope++;
      continue;
    }

    // ---- Org ID normalization ----
    var rawOrgId = row[RETENTION_COL.ORG_ID];
    var orgId = "";
    if (rawOrgId != null && rawOrgId !== "") {
      var numeric = Number(rawOrgId);
      orgId = !isNaN(numeric) ? String(Math.trunc(numeric)) : String(rawOrgId).trim();
    }
    if (!orgId || orgId === "" || orgId === "null") { skippedNoOrg++; continue; }

    // ---- Field extraction ----
    var status      = String(row[RETENTION_COL.STATUS] || "").trim();
    var dateOpened  = parseDate(row[RETENTION_COL.DATE_OPENED]);
    var dateClosed  = parseDate(row[RETENTION_COL.DATE_CLOSED]);
    var reason      = String(row[RETENTION_COL.CANCELLATION_REQUEST] || "").trim();
    var notes       = String(row[RETENTION_COL.CANCELLATION_NOTES] || "").trim();
    var caseType    = String(row[RETENTION_COL.TYPE] || "").trim();

    var isOpen      = statusMatches(status, RETENTION_STATUS_OPEN);
    var isSaved     = statusMatches(status, RETENTION_STATUS_SAVED);
    var isLost      = statusMatches(status, RETENTION_STATUS_LOST);
    var isDetaching = statusMatches(status, RETENTION_STATUS_DETACHING);
    var isClosed    = isSaved || isLost;

    // ---- Initialize org bucket ----
    if (!retentionByOrg[orgId]) {
      retentionByOrg[orgId] = {
        // Counts
        openCases: 0, closedCases: 0, savedCases: 0, lostCases: 0, totalCases: 0,
        // Open-state breakdown
        openNew: 0, openInProgress: 0, openToBeChurned: 0, openUnresponsive: 0,
        // Dates
        oldestOpenDate: null, newestCaseDate: null, lastClosedDate: null,
        // Details
        cancellationReasons: [], cancellationNotes: [], planType: "",
        caseTypes: [],
        // Flags (preserved for backward compatibility with downstream code)
        hasOpenCase: false,
        hasDetachSignal: false,    // v5.5.4 — drives orgStatus=DETACH classification
        latestStatus: "",          // v5.5.4 — most recent status seen for this org
        latestStatusDate: null,    // for ordering
        latestCloseStatus: "",     // last close outcome (Saved/Canceled)
        avgDaysToClose: null,      // computed below
        _closeDurationsSum: 0,
        _closeDurationsCnt: 0
      };
    }
    var r = retentionByOrg[orgId];
    r.totalCases++;

    // Open-state breakdown
    if (isOpen) {
      r.openCases++;
      r.hasOpenCase = true;
      var lower = status.toLowerCase();
      if (lower === "new")              r.openNew++;
      else if (lower === "in progress") r.openInProgress++;
      else if (lower === "to be churned") r.openToBeChurned++;
      else if (lower === "unresponsive")  r.openUnresponsive++;

      if (dateOpened && (r.oldestOpenDate === null || dateOpened < r.oldestOpenDate)) {
        r.oldestOpenDate = dateOpened;
      }
    } else if (isClosed) {
      r.closedCases++;
      if (isSaved) r.savedCases++;
      if (isLost)  r.lostCases++;
      if (dateClosed && (r.lastClosedDate === null || dateClosed > r.lastClosedDate)) {
        r.lastClosedDate = dateClosed;
        r.latestCloseStatus = isSaved ? "Saved" : "Canceled";
      }
      if (dateOpened && dateClosed) {
        var msPerDay = 1000 * 60 * 60 * 24;
        var dur = (dateClosed.getTime() - dateOpened.getTime()) / msPerDay;
        if (dur >= 0) { r._closeDurationsSum += dur; r._closeDurationsCnt++; }
      }
    }

    // Detach signal — drives orgStatus = DETACH downstream
    if (isDetaching) r.hasDetachSignal = true;

    // Latest status tracking — most recent case wins
    var caseDate = dateClosed || dateOpened;
    if (caseDate && (r.latestStatusDate === null || caseDate > r.latestStatusDate)) {
      r.latestStatusDate = caseDate;
      r.latestStatus = status;
    }

    // Newest case date (any state)
    if (dateOpened && (r.newestCaseDate === null || dateOpened > r.newestCaseDate)) {
      r.newestCaseDate = dateOpened;
    }

    // Reasons / notes / case types — dedupe
    if (reason && r.cancellationReasons.indexOf(reason) === -1) {
      r.cancellationReasons.push(reason);
    }
    if (notes && r.cancellationNotes.indexOf(notes) === -1) {
      r.cancellationNotes.push(notes);
    }
    if (caseType && r.caseTypes.indexOf(caseType) === -1) {
      r.caseTypes.push(caseType);
    }
    if (planType && !r.planType) r.planType = planType;
    loaded++;
  }

  // Finalize avg-days-to-close per org
  var orgIds = Object.keys(retentionByOrg);
  for (var oi = 0; oi < orgIds.length; oi++) {
    var rec = retentionByOrg[orgIds[oi]];
    if (rec._closeDurationsCnt > 0) {
      rec.avgDaysToClose = Math.round(rec._closeDurationsSum / rec._closeDurationsCnt * 10) / 10;
    }
    delete rec._closeDurationsSum;
    delete rec._closeDurationsCnt;
    // v5.6.1 — Detach-signal reconciliation. The detach flag is sticky on a per-case
    // basis (set true the first time we see "To Be Churned" or "Closed - Canceled").
    // But if the LATEST case for an org is "Closed - Saved", they were rescued and
    // should not be flagged DETACH. Bug surfaced 5/8/26 when "Closed - Saved" orgs
    // showed up in Detached Accounts sections on TL detail tabs. Per Judy's design
    // intent (see comment block near RETENTION_STATUS_DETACHING): a later "Closed -
    // Saved" overrides any earlier detaching status.
    if (rec.hasDetachSignal && statusMatches(rec.latestStatus, RETENTION_STATUS_SAVED)) {
      rec.hasDetachSignal = false;
    }
  }

  var openCount = orgIds.filter(function(id) { return retentionByOrg[id].hasOpenCase; }).length;
  var detachCount = orgIds.filter(function(id) { return retentionByOrg[id].hasDetachSignal; }).length;
  Logger.log("Retention: " + loaded + " in-scope cases loaded across " +
    orgIds.length + " orgs (" + skippedNoOrg + " skipped — no org ID, " +
    skippedOutOfScope + " skipped — Plan Type not in scope). " +
    "Open: " + openCount + " orgs | Detach signal: " + detachCount + " orgs.");
  return retentionByOrg;
}

// ============================================================
// PRO EMAIL DATA LOADER
// ============================================================
// Reads two static export tabs: "Maintenance_Pending" and "Maintenance_Projects"
// Both tabs are manually pasted Asana portfolio exports (not live feeds).
// Returns map: orgId -> proEmail
// Priority: Pro Preference Email first, fall back to Pro Contact.
// Maintenance_Projects reads second and overwrites on conflict (more stable accounts).
function loadProEmailData(ss) {
  var proEmailMap = {};
  var loaded = 0, skipped = 0;

  function readTab(tabName, orgIdCol, proContactCol) {
    var sheet = ss.getSheetByName(tabName);
    if (!sheet || sheet.getLastRow() < 2) {
      Logger.log("Pro Email: tab '" + tabName + "' not found or empty — skipping.");
      return;
    }
    var data = sheet.getDataRange().getValues();
    var tabLoaded = 0;
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var rawOrgId = row[orgIdCol];
      var orgId = "";
      if (rawOrgId != null && rawOrgId !== "") {
        var numeric = Number(rawOrgId);
        orgId = !isNaN(numeric) ? String(Math.trunc(numeric)) : String(rawOrgId).trim();
      }
      if (!orgId || orgId === "" || orgId === "null") { skipped++; continue; }
      // Always use Pro Contact email field
      var email = String(row[proContactCol] || "").trim();
      if (!email || email.indexOf("@") === -1) continue;
      proEmailMap[orgId] = email;
      tabLoaded++;
    }
    Logger.log("Pro Email '" + tabName + "': " + tabLoaded + " emails loaded.");
    loaded += tabLoaded;
  }

  readTab("Maintenance_Pending",
    PRO_EMAIL_PENDING_COL.ORG_ID,
    PRO_EMAIL_PENDING_COL.PRO_CONTACT);

  readTab("Maintenance_Projects",
    PRO_EMAIL_PROJECTS_COL.ORG_ID,
    PRO_EMAIL_PROJECTS_COL.PRO_CONTACT);

  Logger.log("Pro Email total: " + loaded + " emails, " + Object.keys(proEmailMap).length + " unique orgs.");
  return proEmailMap;
}

// ============================================================
// WIN DATE LOADER
// ============================================================
// Reads "Date Won" from both Asana export tabs.
// Maintenance_Pending  → Col Z  (index 25)
// Maintenance_Projects → Col AA (index 26)
// Returns map: orgId → Date object (win date)
// Used for 30-day first-contact check.
var WIN_DATE_PENDING_COL  = { ORG_ID: 35, DATE_WON: 25 };  // Pending tab cols
var WIN_DATE_PROJECTS_COL = { ORG_ID: 38, DATE_WON: 26 };  // Projects tab cols

function loadWinDates(ss) {
  var winMap = {};
  var loaded = 0;

  function readTab(tabName, orgIdCol, dateCol) {
    var sheet = ss.getSheetByName(tabName);
    if (!sheet || sheet.getLastRow() < 2) {
      Logger.log("Win Dates: tab '" + tabName + "' not found — skipping.");
      return;
    }
    var data = sheet.getDataRange().getValues();
    var tabLoaded = 0;
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      var rawOrgId = row[orgIdCol];
      var orgId = "";
      if (rawOrgId != null && rawOrgId !== "") {
        var numeric = Number(rawOrgId);
        orgId = !isNaN(numeric) ? String(Math.trunc(numeric)) : String(rawOrgId).trim();
      }
      if (!orgId || orgId === "" || orgId === "null") continue;
      var winDate = parseDate(row[dateCol]);
      if (!winDate) continue;
      // Maintenance_Projects overwrites Pending on conflict (more current)
      if (!winMap[orgId] || tabName === "Maintenance_Projects") {
        winMap[orgId] = winDate;
        tabLoaded++;
      }
    }
    Logger.log("Win Dates '" + tabName + "': " + tabLoaded + " dates loaded.");
    loaded += tabLoaded;
  }

  readTab("Maintenance_Pending",  WIN_DATE_PENDING_COL.ORG_ID,  WIN_DATE_PENDING_COL.DATE_WON);
  readTab("Maintenance_Projects", WIN_DATE_PROJECTS_COL.ORG_ID, WIN_DATE_PROJECTS_COL.DATE_WON);

  Logger.log("Win Dates total: " + Object.keys(winMap).length + " unique orgs.");
  return winMap;
}

// ============================================================
// ORG STATUS LOADERS (v5.4)
// ============================================================
// Extracts Org ID from Asana export NAME field pattern: "CompanyName_OrgID"
// All four tabs are manually pasted exports, preserved across runs.

function extractOrgIdFromName(name) {
  if (!name) return null;
  name = String(name).trim();
  var idx = name.lastIndexOf("_");
  if (idx === -1) return null;
  var possible = name.substring(idx + 1).trim();
  return /^\d+$/.test(possible) ? possible : null;
}

// ============================================================
// INTERCOM DATA LOADER (v5.5)
// ============================================================
// Opens the external MBO Data Source workbook and reads the
// "Intercom_Actions" tab. Only Reply actions from roster teammates
// count toward engagement — Assignment/Close/Note/Snooze are ignored
// because they're internal admin actions, not Pro-facing contact.
//
// Returns: { byOrg, hasData, replyCount, teammatesFound }
//   byOrg[companyId] = {
//     replyCount,            // total replies in the loaded window
//     replyCountLast30d,     // replies within last 30 days
//     lastReplyDate,         // most recent Reply action time
//     daysSinceReply,        // days between today and lastReplyDate
//     teammatesInvolved,     // array of unique roster teammate emails
//     medianResponseSec      // median response time across replies (seconds)
//   }
//
// Non-fatal: if workbook unreachable, tab missing, or empty → returns hasData: false.
// Script continues without chat data.
function loadIntercomData() {
  var result = {
    byOrg: {},
    byTLMonth: {},  // v5.5: email → { 'yyyy-MM': replyCount } for TL Scorecard
    byTLMonthUniqueOrgs: {},  // v5.5: email → { 'yyyy-MM': { orgId: true, ... } } — Morgan's "unique orgs chatted in" metric
    eventsByTeammate: {},  // v5.5.8: email → [{date, orgId}, ...] — for arbitrary date-window queries (BA Performance Rollup 30/60/90)
    hasData: false,
    replyCount: 0,
    teammatesFound: {},
    rowsRead: 0,
    rowsSkippedNotReply: 0,
    rowsSkippedNoTeammate: 0,
    rowsSkippedNoOrg: 0,
    rowsSkippedAutomation: 0
  };

  var sourceSS;
  try {
    sourceSS = SpreadsheetApp.openById(DATA_SOURCE_WORKBOOK_ID);
  } catch (e) {
    Logger.log("Intercom: could not open Data Source workbook (" + e.message + ") — skipping chat data.");
    return result;
  }

  var tab = sourceSS.getSheetByName("Intercom_Actions");
  if (!tab || tab.getLastRow() < 2) {
    Logger.log("Intercom: Intercom_Actions tab not found or empty — skipping chat data.");
    return result;
  }

  var data = readWithRetry(tab, "Intercom_Actions");
  var today = new Date();
  today.setHours(0, 0, 0, 0);
  var thirtyDaysAgo = new Date(today.getTime() - 30 * 86400000);

  // Response time collector per org (for median calculation at end)
  var rtByOrg = {};

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    result.rowsRead++;

    // Only process Reply actions (the ones that actually contact the Pro).
    // Action type can be "Reply" or compound like "Reply, Assignment" / "Reply, Reopen".
    var actionType = String(row[INTERCOM_COL.ACTION_TYPE] || "").trim();
    if (actionType.indexOf("Reply") === -1) { result.rowsSkippedNotReply++; continue; }

    // Skip automation replies (Fin AI etc.) — we only want teammate replies
    var automation = String(row[INTERCOM_COL.AUTOMATION] || "").trim().toLowerCase();
    if (automation === "true") { result.rowsSkippedAutomation++; continue; }

    // Teammate must be on our roster (strict match, same rule as Demos All Time)
    var teammateName = String(row[INTERCOM_COL.TEAMMATE_ASSIGNED] || "").trim();
    if (!teammateName) { result.rowsSkippedNoTeammate++; continue; }
    var teammateEmail = resolveOwnerEmailStrict(teammateName);
    if (!teammateEmail) { result.rowsSkippedNoTeammate++; continue; }

    // Company ID = org key. Normalize — Sheets may have imported as a number.
    var rawCompanyId = row[INTERCOM_COL.COMPANY_ID];
    var orgId = "";
    if (rawCompanyId != null && rawCompanyId !== "") {
      var numeric = Number(rawCompanyId);
      orgId = !isNaN(numeric) ? String(Math.trunc(numeric)) : String(rawCompanyId).trim();
    }
    if (!orgId || orgId === "null") { result.rowsSkippedNoOrg++; continue; }

    var actionTime = parseDate(row[INTERCOM_COL.ACTION_TIME]);
    if (!actionTime) continue;

    // Response time — raw seconds, optional
    var rtRaw = row[INTERCOM_COL.RESPONSE_TIME_S];
    var responseSec = null;
    if (rtRaw !== null && rtRaw !== "") {
      var rtNum = Number(rtRaw);
      if (!isNaN(rtNum)) responseSec = rtNum;
    }

    // Initialize org bucket
    if (!result.byOrg[orgId]) {
      result.byOrg[orgId] = {
        replyCount: 0,
        replyCountLast30d: 0,
        lastReplyDate: null,
        daysSinceReply: null,
        teammatesInvolved: {},
        medianResponseSec: null
      };
      rtByOrg[orgId] = [];
    }
    var o = result.byOrg[orgId];

    o.replyCount++;
    if (actionTime >= thirtyDaysAgo) o.replyCountLast30d++;
    if (o.lastReplyDate === null || actionTime > o.lastReplyDate) {
      o.lastReplyDate = actionTime;
    }
    o.teammatesInvolved[teammateEmail] = true;

    if (responseSec !== null) rtByOrg[orgId].push(responseSec);

    result.replyCount++;
    result.teammatesFound[teammateEmail] = (result.teammatesFound[teammateEmail] || 0) + 1;

    // v5.5: aggregate per-teammate per-month for TL Scorecard chat column
    var monthKey = Utilities.formatDate(actionTime, Session.getScriptTimeZone(), "yyyy-MM");
    if (!result.byTLMonth[teammateEmail]) result.byTLMonth[teammateEmail] = {};
    result.byTLMonth[teammateEmail][monthKey] = (result.byTLMonth[teammateEmail][monthKey] || 0) + 1;

    // v5.5: track unique org IDs chatted with per teammate per month — Morgan's request
    if (!result.byTLMonthUniqueOrgs[teammateEmail]) result.byTLMonthUniqueOrgs[teammateEmail] = {};
    if (!result.byTLMonthUniqueOrgs[teammateEmail][monthKey]) result.byTLMonthUniqueOrgs[teammateEmail][monthKey] = {};
    result.byTLMonthUniqueOrgs[teammateEmail][monthKey][orgId] = true;

    // v5.5.8: also store raw events keyed by teammate so callers can compute
    // arbitrary-window aggregations (BA Performance Rollup needs 30/60/90 day buckets,
    // which monthly rollups can't precisely produce).
    if (!result.eventsByTeammate[teammateEmail]) result.eventsByTeammate[teammateEmail] = [];
    result.eventsByTeammate[teammateEmail].push({ date: actionTime, orgId: orgId });
  }

  // Convert teammate sets → arrays, compute daysSinceReply, median response time
  var orgIds = Object.keys(result.byOrg);
  for (var k = 0; k < orgIds.length; k++) {
    var o = result.byOrg[orgIds[k]];
    o.teammatesInvolved = Object.keys(o.teammatesInvolved);
    if (o.lastReplyDate) {
      var diff = Math.floor((today.getTime() - o.lastReplyDate.getTime()) / 86400000);
      o.daysSinceReply = diff < 0 ? 0 : diff;
    }
    var rts = rtByOrg[orgIds[k]];
    if (rts && rts.length > 0) {
      rts.sort(function(a, b) { return a - b; });
      o.medianResponseSec = rts[Math.floor(rts.length / 2)];
    }
  }

  result.hasData = result.replyCount > 0;

  Logger.log("Intercom: " + result.rowsRead + " rows read | " +
    result.replyCount + " roster replies across " + orgIds.length + " orgs | " +
    Object.keys(result.teammatesFound).length + " unique teammates | " +
    "skipped: " + result.rowsSkippedNotReply + " non-reply, " +
    result.rowsSkippedNoTeammate + " no-teammate, " +
    result.rowsSkippedNoOrg + " no-org, " +
    result.rowsSkippedAutomation + " automation");

  return result;
}

// loadDetachOrgs — v5.5.4 — derives detaching orgs from retention data.
// Previously read Detach_Pending + Cancel_Detach Asana export tabs (manual paste, often stale).
// Now reads from the consolidated Retention_Raw (live IMPORTRANGE feed from MBO Data Source),
// flagging any org whose retention status is "To Be Churned" or "Closed - Canceled" as DETACH.
// This eliminates the need for two separate manually-pasted tabs.
//
// Returns a Set-like object (plain object keyed by orgId) of all detaching orgs.
function loadDetachOrgs(ss, retentionData) {
  var detachIds = {};
  if (!retentionData) {
    Logger.log("loadDetachOrgs: no retentionData passed — returning empty set.");
    return detachIds;
  }
  var orgIds = Object.keys(retentionData);
  for (var i = 0; i < orgIds.length; i++) {
    var rec = retentionData[orgIds[i]];
    if (rec && rec.hasDetachSignal) {
      // Value is a label so legacy diagnostic logging still reads sensibly.
      detachIds[orgIds[i]] = "Retention: " + (rec.latestStatus || "Detach signal");
    }
  }
  Logger.log("Detach (from Retention_Raw): " + Object.keys(detachIds).length + " orgs flagged DETACH.");
  return detachIds;
}

// loadDaoOrgs — loads DAO tab
// Returns a Set-like object of DAO org IDs.
function loadDaoOrgs(ss) {
  var daoIds = {};
  var sheet = ss.getSheetByName("DAO");
  if (!sheet || sheet.getLastRow() < 2) {
    Logger.log("DAO: tab not found — skipping.");
    return daoIds;
  }
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var orgId = extractOrgIdFromName(data[i][0]);
    if (orgId) daoIds[orgId] = true;
  }
  Logger.log("DAO: " + Object.keys(daoIds).length + " org IDs loaded.");
  return daoIds;
}

// loadMdsOrgs — loads Maintenance_Delivery_Support tab (or Monthly_Delivery_Frequency post-rename)
// Returns map: orgId → { newBkEmail, orgName }
// Col 0 = NAME (OrgName_OrgID), Col 19 = BK Assigned (new Sr. BK email), Col 22 = Org ID
//
// v5.6.0: MDS → MDF rename. The tab was renamed from "Maintenance_Delivery_Support" to
// "Monthly_Delivery_Frequency" (matches the renamed Asana portfolio "Monthly Delivery
// Frequency"). This function accepts BOTH names so the rename can happen in the workbook
// without breaking the run. After Karen confirms the new name has been stable for a
// few runs, the legacy fallback can be removed.
function loadMdsOrgs(ss) {
  var mdsMap = {};
  // v5.6.0: try new name first (Monthly_Delivery_Frequency), fall back to legacy
  var sheet = ss.getSheetByName("Monthly_Delivery_Frequency") || ss.getSheetByName("Maintenance_Delivery_Support");
  if (!sheet || sheet.getLastRow() < 2) {
    Logger.log("MDF/MDS: tab not found (looked for Monthly_Delivery_Frequency, then Maintenance_Delivery_Support) — skipping.");
    return mdsMap;
  }
  var sheetName = sheet.getName();
  var data = sheet.getDataRange().getValues();
  var count = 0;
  for (var i = 1; i < data.length; i++) {
    var orgId = extractOrgIdFromName(data[i][0]);
    if (!orgId) {
      // Fallback: col 22 (index 22) = Org ID column
      var colOrgId = String(data[i][22] || "").trim();
      if (/^\d+$/.test(colOrgId)) orgId = colOrgId;
    }
    if (!orgId) continue;
    var newBk = String(data[i][19] || "").trim();
    if (newBk && newBk.indexOf("@") === -1) newBk = ""; // sanity check
    mdsMap[orgId] = {
      newBkEmail: newBk || "",
      orgName: String(data[i][0] || "").trim()
    };
    count++;
  }
  Logger.log("MDF/MDS (read from " + sheetName + "): " + count + " org IDs loaded, " +
    Object.values(mdsMap).filter(function(m) { return m.newBkEmail; }).length + " with new BK email.");
  return mdsMap;
}

// ============================================================
// DATA SOURCE DISCREPANCIES — v5.5.9 NEW
// ============================================================
// Audit tab that cross-references org IDs across all five sources MBO uses:
//   1. Data tab (engineering's feed) — what MBO works from
//   2. Maintenance_Pending (Asana export, pre-project orgs)
//   3. Maintenance_Projects (Asana export, active project orgs)
//   4. DAO (delivery-as-onboarding orgs)
//   5. Maintenance_Delivery_Support (MDF — sr-bookkeeper-owned ongoing maintenance)
//
// Surfaces three discrepancy classes:
//   🔴 Engineering missing  — in Asana sources but NOT in Data tab (high priority —
//                             team is responsible for these orgs but MBO can't see them)
//   ⚠️  Manual source incomplete — in Data tab but NOT in any Asana source (means
//                             engineering knows about the org but the manual exports
//                             don't have it — usually a missed copy-paste)
//   ✅ Clean             — in Data tab AND at least one Asana source
//
// Tab is sorted with engineering-missing rows at the top so engineering can take
// the gap list directly. Stats panel at the top shows counts per category.
// ============================================================
function writeDataSourceDiscrepancies(ss, records) {
  var ws = getOrCreateSheet(ss, "Data Source Discrepancies");

  // ── Build org sets from each source ──────────────────────────────
  // Data tab — already parsed into records, keyed by orgId, name attached
  var dataOrgs = {};   // orgId → name
  for (var i = 0; i < records.length; i++) {
    if (records[i].orgId) dataOrgs[records[i].orgId] = records[i].name || "";
  }

  // Maintenance_Pending — read Org ID col + Name col
  var pendingOrgs = {};
  var pendingSheet = ss.getSheetByName("Maintenance_Pending");
  if (pendingSheet && pendingSheet.getLastRow() >= 2) {
    var pData = pendingSheet.getDataRange().getValues();
    for (var i = 1; i < pData.length; i++) {
      var rawOrgId = pData[i][PRO_EMAIL_PENDING_COL.ORG_ID];
      if (rawOrgId == null || rawOrgId === "") continue;
      var num = Number(rawOrgId);
      var oid = !isNaN(num) ? String(Math.trunc(num)) : String(rawOrgId).trim();
      if (!oid || oid === "null") continue;
      pendingOrgs[oid] = String(pData[i][PRO_EMAIL_PENDING_COL.NAME] || "").trim();
    }
  }
  Logger.log("Data Source Discrepancies — Maintenance_Pending: " + Object.keys(pendingOrgs).length + " orgs");

  // Maintenance_Projects — read Org ID col + Name col
  var projectsOrgs = {};
  var projSheet = ss.getSheetByName("Maintenance_Projects");
  if (projSheet && projSheet.getLastRow() >= 2) {
    var prData = projSheet.getDataRange().getValues();
    for (var i = 1; i < prData.length; i++) {
      var rawOrgId = prData[i][PRO_EMAIL_PROJECTS_COL.ORG_ID];
      if (rawOrgId == null || rawOrgId === "") continue;
      var num = Number(rawOrgId);
      var oid = !isNaN(num) ? String(Math.trunc(num)) : String(rawOrgId).trim();
      if (!oid || oid === "null") continue;
      projectsOrgs[oid] = String(prData[i][PRO_EMAIL_PROJECTS_COL.NAME] || "").trim();
    }
  }
  Logger.log("Data Source Discrepancies — Maintenance_Projects: " + Object.keys(projectsOrgs).length + " orgs");

  // DAO + MDS — reuse existing loaders (they're idempotent reads)
  var daoOrgs = loadDaoOrgs(ss);                  // orgId → true
  var mdsOrgs = loadMdsOrgs(ss);                  // orgId → { newBkEmail, orgName }

  // ── Build universe + categorize ──────────────────────────────────
  var universe = {};
  function addAll(set) { for (var k in set) universe[k] = true; }
  addAll(dataOrgs); addAll(pendingOrgs); addAll(projectsOrgs);
  addAll(daoOrgs); addAll(mdsOrgs);

  var stats = { engMissing: 0, manualIncomplete: 0, clean: 0,
                inData: Object.keys(dataOrgs).length,
                inPending: Object.keys(pendingOrgs).length,
                inProjects: Object.keys(projectsOrgs).length,
                inDao: Object.keys(daoOrgs).length,
                inMds: Object.keys(mdsOrgs).length };

  var rows = [];
  var orgIds = Object.keys(universe);
  for (var i = 0; i < orgIds.length; i++) {
    var oid = orgIds[i];
    var inData    = dataOrgs.hasOwnProperty(oid);
    var inPending = pendingOrgs.hasOwnProperty(oid);
    var inProj    = projectsOrgs.hasOwnProperty(oid);
    var inDao     = daoOrgs.hasOwnProperty(oid);
    var inMds     = mdsOrgs.hasOwnProperty(oid);
    var inAnyAsana = inPending || inProj || inDao || inMds;

    var status, sortKey;
    if (!inData && inAnyAsana) {
      status = "🔴 Engineering missing"; sortKey = 1; stats.engMissing++;
    } else if (inData && !inAnyAsana) {
      status = "⚠️ Manual source incomplete"; sortKey = 2; stats.manualIncomplete++;
    } else {
      status = "✅ Clean"; sortKey = 3; stats.clean++;
    }

    // Best-effort name resolution — try sources in the order they're most likely to have it
    var name = dataOrgs[oid] || pendingOrgs[oid] || projectsOrgs[oid]
            || (mdsOrgs[oid] && mdsOrgs[oid].orgName) || "";

    // For "in xxx" cells, use Y for present, blank for missing — easier visual scan
    rows.push({
      sortKey: sortKey, status: status,
      orgId: oid, name: name,
      inData: inData ? "Y" : "",
      inPending: inPending ? "Y" : "",
      inProj: inProj ? "Y" : "",
      inDao: inDao ? "Y" : "",
      inMds: inMds ? "Y" : ""
    });
  }

  // Sort: status (eng missing → manual incomplete → clean), then by name
  rows.sort(function(a, b) {
    if (a.sortKey !== b.sortKey) return a.sortKey - b.sortKey;
    return (a.name || "").localeCompare(b.name || "");
  });

  // ── Title + intro ────────────────────────────────────────────────
  ws.getRange(1, 1).setValue("Data Source Discrepancies — Cross-Reference Audit")
    .setFontSize(16).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2, 1).setValue(
    "Compares org IDs across the five sources MBO consumes. \"Engineering missing\" rows are " +
    "the highest priority — these are orgs the team is responsible for (visible in Asana exports) " +
    "but missing from engineering's Data tab feed. Hand the engineering-missing list to engineering " +
    "to investigate the data feed gap.")
    .setFontSize(11).setFontFamily("Arial").setFontColor("#555555");

  // ── Stats summary block ──────────────────────────────────────────
  var statsRow = 4;
  ws.getRange(statsRow, 1).setValue("Summary").setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");

  var summaryHeaders = ["Source", "Org Count"];
  ws.getRange(statsRow + 1, 1, 1, 2).setValues([summaryHeaders]);
  formatHeaderRow(ws, 2, statsRow + 1);

  var summaryRows = [
    ["Data tab (engineering)",       stats.inData],
    ["Maintenance_Pending (Asana)",  stats.inPending],
    ["Maintenance_Projects (Asana)", stats.inProjects],
    ["DAO",                          stats.inDao],
    ["Monthly_Delivery_Frequency (MDF)", stats.inMds],
    ["",                             ""],
    ["Total unique orgs across all sources", orgIds.length],
    ["",                             ""],
    ["🔴 Engineering missing",        stats.engMissing],
    ["⚠️ Manual source incomplete",   stats.manualIncomplete],
    ["✅ Clean",                      stats.clean]
  ];
  ws.getRange(statsRow + 2, 1, summaryRows.length, 2).setValues(summaryRows);
  formatDataRowsAt(ws, summaryRows.length, 2, statsRow + 2);

  // Color the discrepancy summary lines
  if (stats.engMissing > 0) {
    ws.getRange(statsRow + 2 + 8, 1, 1, 2).setBackground("#FFC7CE").setFontColor("#9C0006").setFontWeight("bold");
  }
  if (stats.manualIncomplete > 0) {
    ws.getRange(statsRow + 2 + 9, 1, 1, 2).setBackground("#FFEB9C").setFontColor("#9C6500").setFontWeight("bold");
  }
  ws.getRange(statsRow + 2 + 10, 1, 1, 2).setBackground("#C6EFCE").setFontColor("#006100");

  // ── Detail table ────────────────────────────────────────────────
  // v5.5.10.1: Filter out "Clean" rows from the detail table — they're the
  // boring "everything matches" rows and dominate the row count. Summary panel
  // above still shows the full Clean count, so the audit trail is preserved.
  // This makes the detail table laser-focused on actionable rows AND speeds up
  // the rendering (Clean rows were the majority of writes).
  var actionableRows = rows.filter(function(r) { return r.sortKey !== 3; });
  var cleanCount = rows.length - actionableRows.length;

  var detailHeaderRow = statsRow + 2 + summaryRows.length + 2;
  ws.getRange(detailHeaderRow - 1, 1).setValue("Org-Level Detail — Actionable Rows Only (sorted: engineering-missing first)")
    .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  // v5.5.10.1: hint that Clean rows aren't shown (audit total is in Summary above)
  ws.getRange(detailHeaderRow, 1).setValue(
    "Showing " + actionableRows.length + " actionable orgs (Engineering missing + Manual source incomplete). " +
    cleanCount + " orgs are clean across all expected sources — see Summary above for the audit total."
  ).setFontSize(10).setFontFamily("Arial").setFontColor("#555555").setFontStyle("italic");
  detailHeaderRow++;  // shift table header down one to make room for the note

  var headers = ["Status", "Org ID", "Org Name",
                 "In Data tab", "In Pending", "In Projects", "In DAO", "In MDS"];
  ws.getRange(detailHeaderRow, 1, 1, headers.length).setValues([headers]);
  formatHeaderRow(ws, headers.length, detailHeaderRow);

  if (actionableRows.length > 0) {
    var dataMatrix = [];
    for (var i = 0; i < actionableRows.length; i++) {
      var r = actionableRows[i];
      dataMatrix.push([r.status, r.orgId, r.name,
                       r.inData, r.inPending, r.inProj, r.inDao, r.inMds]);
    }
    var dataStartRow = detailHeaderRow + 1;
    ws.getRange(dataStartRow, 1, dataMatrix.length, headers.length).setValues(dataMatrix);

    // Batch coloring
    var range = ws.getRange(dataStartRow, 1, dataMatrix.length, headers.length);
    var bgs = range.getBackgrounds();
    var fcs = range.getFontColors();
    var fws = range.getFontWeights();

    for (var i = 0; i < actionableRows.length; i++) {
      var r = actionableRows[i];
      // Status column color (only sortKey 1 and 2 here — no Clean rows in this table)
      if (r.sortKey === 1) {
        // Eng missing — full row pink for visibility
        for (var c = 0; c < headers.length; c++) bgs[i][c] = "#FFE4E6";
        bgs[i][0] = "#FFC7CE"; fcs[i][0] = "#9C0006"; fws[i][0] = "bold";
      } else {
        // sortKey === 2: Manual source incomplete
        bgs[i][0] = "#FFEB9C"; fcs[i][0] = "#9C6500"; fws[i][0] = "bold";
      }

      // Y cells get a subtle green accent so the eye scans presence/absence quickly
      for (var c = 3; c <= 7; c++) {
        if (dataMatrix[i][c] === "Y") {
          // Don't overwrite the eng-missing row tint
          if (r.sortKey !== 1) bgs[i][c] = "#E8F5E9";
          fcs[i][c] = "#006100"; fws[i][c] = "bold";
        }
      }
    }
    range.setBackgrounds(bgs).setFontColors(fcs).setFontWeights(fws);
    formatDataRowsAt(ws, dataMatrix.length, headers.length, dataStartRow);
  } else {
    // Edge case: no actionable rows at all — add a celebratory note
    ws.getRange(detailHeaderRow + 1, 1).setValue(
      "✅ No discrepancies — all " + rows.length + " orgs are present in their expected sources. Audit clean."
    ).setFontSize(11).setFontWeight("bold").setFontFamily("Arial").setFontColor("#006100");
  }

  // Column widths
  ws.setColumnWidth(1, 220);  // Status
  ws.setColumnWidth(2, 100);  // Org ID
  ws.setColumnWidth(3, 280);  // Org Name
  for (var c = 4; c <= 8; c++) ws.setColumnWidth(c, 95);  // Y/blank columns

  ws.setFrozenRows(detailHeaderRow);

  Logger.log("Data Source Discrepancies: " + orgIds.length + " unique orgs audited. " +
    stats.engMissing + " engineering-missing, " + stats.manualIncomplete + " manual-incomplete, " +
    stats.clean + " clean. Detail table shows " + (stats.engMissing + stats.manualIncomplete) + " actionable rows.");
}

function addActivity(byOrg, byTL, orgId, actDate, actType, ownerEmail, today, callData) {
  var daysSince = Math.floor((today - actDate) / (1000 * 60 * 60 * 24));
  if (daysSince < 0) daysSince = 0;

  // --- By Org ---
  if (!byOrg[orgId]) {
    byOrg[orgId] = {
      lastDate: actDate, lastType: actType, lastOwner: ownerEmail,
      daysSince: daysSince, totalCount: 0,
      last7: 0, last30: 0, last90: 0, over90: 0, activities: [],
      firstDemoDate: null, lastDemoDate: null, demoCount: 0,
      // Engagement = call or chat (excludes email) — drives Needs Attention call flag
      lastEngagementDate: null, daysSinceEngagement: null,
      // Call tracking (v5.4)
      lastCallDate: null, lastCallDuration: null, daysSinceCall: null,
      lastOutboundCallDate: null, lastOutboundCallDuration: null, daysSinceOutboundCall: null,
      outboundCallCount: 0, contactMadeCount: 0, rawCalls: [],
      // Call/Text/Chat equivalent tracking — all three count as "contact" per Judy.
      // Used by the TL reports' "Last Outbound Contact" column instead of call-only.
      lastCTCDate: null, lastCTCType: null, daysSinceCTC: null, lastCTCDuration: null
    };
  }
  var od = byOrg[orgId];
  od.totalCount++;
  if (actDate > od.lastDate) {
    od.lastDate = actDate;
    od.lastType = actType;
    od.lastOwner = ownerEmail;
    od.daysSince = daysSince;
  }
  if (daysSince <= 7) od.last7++;
  else if (daysSince <= 30) od.last30++;
  else if (daysSince <= 90) od.last90++;
  else od.over90++;
  od.activities.push({ date: actDate, type: actType, owner: ownerEmail, daysSince: daysSince,
    duration: ((actType === "Call_Connected" || actType === "Call") && callData && callData.duration !== null) ?
      callData.duration / 60 : null  // store in minutes
  });

  // --- Call tracking (v5.4) ---
  var isCallType = (actType === "Call_Connected" || actType === "Call_Voicemail" ||
                    actType === "Call_NoAnswer" || actType === "Call");
  if (isCallType && callData) {
    var isContact = (actType === "Call_Connected" || actType === "Call") &&
                    callData.duration !== null && callData.duration >= CALL_CONTACT_THRESHOLD_SECONDS;
    od.rawCalls.push({
      date: actDate, duration: callData.duration,
      direction: callData.direction, owner: ownerEmail,
      daysSince: daysSince, isContact: isContact, isReturnCall: false
    });
    if (!od.lastCallDate || actDate > od.lastCallDate) {
      od.lastCallDate = actDate;
      od.lastCallDuration = callData.duration;
      od.daysSinceCall = daysSince;
    }
    if (callData.direction === "outbound") {
      od.outboundCallCount++;
      if (!od.lastOutboundCallDate || actDate > od.lastOutboundCallDate) {
        od.lastOutboundCallDate = actDate;
        od.lastOutboundCallDuration = callData.duration;
        od.daysSinceOutboundCall = daysSince;
      }
      if (isContact) od.contactMadeCount++;
    }
  }

  // --- CTC (Call/Text/Chat) tracking — Judy: all three = equivalent contact ---
  // Tracks most recent of Call (any direction), SMS_Outbound, or Chat.
  // Populates the "Last Outbound Contact" column on TL reports so making a text
  // or chat counts the same as a call for contact-recency purposes.
  var isCTC = isCallType || actType === "SMS_Outbound" || actType === "Chat";
  if (isCTC && (!od.lastCTCDate || actDate > od.lastCTCDate)) {
    od.lastCTCDate = actDate;
    od.daysSinceCTC = daysSince;
    if (isCallType) {
      od.lastCTCType = "Call";
      od.lastCTCDuration = (callData && callData.duration !== null) ? callData.duration : null;
    } else if (actType === "SMS_Outbound") {
      od.lastCTCType = "SMS";
      od.lastCTCDuration = null;
    } else {
      od.lastCTCType = "Chat";
      od.lastCTCDuration = null;
    }
  }

  // --- Engagement tracking — UPDATED: Reply emails, connected calls, inbound SMS, attended demo = truly engaged ---
  // "Touched" = any outreach. "Engaged" = pro actually responded or had a live conversation.
  var fam = activityFamily(actType);
  var isEngagement = (actType === "Call_Connected" || actType === "Chat" ||
                      actType === "SMS_Inbound" || actType === "Email_Reply" ||
                      actType === "Demo" || actType === "Intro");
  var isTouch = true; // any activity counts as a touch
  if (isEngagement) {
    if (od.lastEngagementDate === null || actDate > od.lastEngagementDate) {
      od.lastEngagementDate = actDate;
      od.daysSinceEngagement = daysSince;
    }
    if (!od.lastEngagementByOwner) od.lastEngagementByOwner = {};
    if (!od.lastEngagementByOwner[ownerEmail] || actDate > od.lastEngagementByOwner[ownerEmail]) {
      od.lastEngagementByOwner[ownerEmail] = actDate;
    }
  }

  // Track demo-specific stats (Demo type from Demos All Time only — no Intro anymore)
  var isDemo = (actType === "Demo" || actType === "Intro" || actType.indexOf("Demo") === 0);
  if (isDemo) {
    od.demoCount++;
    if (od.firstDemoDate === null || actDate < od.firstDemoDate) od.firstDemoDate = actDate;
    if (od.lastDemoDate === null || actDate > od.lastDemoDate) od.lastDemoDate = actDate;
  }

  // --- By TL ---
  if (!byTL[ownerEmail]) {
    byTL[ownerEmail] = {
      totalCount: 0, last7: 0, last30: 0, last90: 0, over90: 0,
      orgsContacted: {}, orgsEngaged: {},
      byType: {}, byTypeBucket: {}, lastDate: actDate,
      talkMinutes: 0  // connected call minutes
    };
  }
  var td = byTL[ownerEmail];
  td.totalCount++;
  if (actDate > td.lastDate) td.lastDate = actDate;
  if (daysSince <= 7) td.last7++;
  else if (daysSince <= 30) td.last30++;
  else if (daysSince <= 90) td.last90++;
  else td.over90++;
  td.orgsContacted[orgId] = true;
  if (isEngagement) td.orgsEngaged[orgId] = true;

  // Track talk minutes for connected calls
  if (actType === "Call_Connected" && callData && callData.duration !== null) {
    td.talkMinutes += callData.duration / 60;
  }

  // Store detailed subtype in byType (Call_Connected, Email_Bulk, SMS_Inbound etc.)
  if (!td.byType[actType]) td.byType[actType] = 0;
  td.byType[actType]++;
  // Also store family totals for tabs that just need Call/Email/SMS counts
  var famKey = fam + "_total";
  if (!td.byType[famKey]) td.byType[famKey] = 0;
  td.byType[famKey]++;

  // Track type × time bucket
  var bucket = daysSince <= 7 ? "7" : daysSince <= 30 ? "30" : daysSince <= 90 ? "90" : "90+";
  var tbKey = actType + "|" + bucket;
  if (!td.byTypeBucket[tbKey]) td.byTypeBucket[tbKey] = 0;
  td.byTypeBucket[tbKey]++;
}

// ============================================================
// PROXIMITY RULE — Inbound return call attribution (v5.4)
// ============================================================
// If an inbound call occurs within RETURN_CALL_WINDOW_DAYS of an outbound
// attempt on the same org, credit it as a TL-initiated contact made.
function applyProximityRule(byOrg) {
  var windowMs = RETURN_CALL_WINDOW_DAYS * 24 * 60 * 60 * 1000;
  var orgIds = Object.keys(byOrg);
  var returnCallsFound = 0;
  for (var i = 0; i < orgIds.length; i++) {
    var od = byOrg[orgIds[i]];
    if (!od.rawCalls || od.rawCalls.length < 2) continue;
    od.rawCalls.sort(function(a, b) { return a.date.getTime() - b.date.getTime(); });
    for (var j = 0; j < od.rawCalls.length; j++) {
      var call = od.rawCalls[j];
      if (call.direction !== "inbound") continue;
      for (var k = j - 1; k >= 0; k--) {
        var prior = od.rawCalls[k];
        if (call.date.getTime() - prior.date.getTime() > windowMs) break;
        if (prior.direction === "outbound") {
          call.isReturnCall = true;
          call.isContact = true;
          od.contactMadeCount++;
          returnCallsFound++;
          break;
        }
      }
    }
  }
  Logger.log("Proximity rule: " + returnCallsFound + " inbound return calls attributed to outbound attempts.");
}

// Parse date from various Salesforce formats
function parseDate(dateRaw) {
  if (!dateRaw) return null;
  if (dateRaw instanceof Date) {
    return isNaN(dateRaw.getTime()) ? null : dateRaw;
  }
  // Handle Google Sheets serial numbers (days since Dec 30 1899)
  // These appear when date values pass through spreadsheet reads
  if (typeof dateRaw === "number") {
    var epoch = new Date(Date.UTC(1899, 11, 30));
    var d = new Date(epoch.getTime() + dateRaw * 86400000);
    return isNaN(d.getTime()) ? null : d;
  }
  var d = new Date(dateRaw);
  return isNaN(d.getTime()) ? null : d;
}

// Safe date formatter — coerces serial numbers, JS Dates, or strings before formatting.
// Use this everywhere a date field on a record object is formatted for display.
// Returns "" if the value is null/invalid.
function safeFormatDate(dateVal, fmt) {
  if (!dateVal) return "";
  fmt = fmt || "yyyy-MM-dd";
  var tz = Session.getScriptTimeZone();
  // Already a valid JS Date
  if (dateVal instanceof Date && !isNaN(dateVal.getTime())) {
    return Utilities.formatDate(dateVal, tz, fmt);
  }
  // Google Sheets serial number
  if (typeof dateVal === "number") {
    var epoch = new Date(Date.UTC(1899, 11, 30));
    var d = new Date(epoch.getTime() + dateVal * 86400000);
    if (!isNaN(d.getTime())) return Utilities.formatDate(d, tz, fmt);
  }
  // String — try to parse
  var d2 = new Date(dateVal);
  if (!isNaN(d2.getTime())) return Utilities.formatDate(d2, tz, fmt);
  return "";
}

// Resolves the display label for the last contact Method column.
// For demo-type activities: shows "Intro" if this org has only ever had one demo
// (firstDemoDate == lastDemoDate), otherwise "Demo".
// For all other types: returns the type string as-is.
function resolveMethodLabel(lastContactType, firstDemoDate, lastDemoDate) {
  if (!lastContactType) return "";
  var t = lastContactType;
  if (t === "Intro" || t === "Demo" || t === "Onboarding") {
    if (firstDemoDate && lastDemoDate) {
      var firstMs = (firstDemoDate instanceof Date) ? firstDemoDate.getTime() : new Date(firstDemoDate).getTime();
      var lastMs  = (lastDemoDate  instanceof Date) ? lastDemoDate.getTime()  : new Date(lastDemoDate).getTime();
      return (firstMs === lastMs) ? "Intro" : "Demo";
    }
    return "Intro";  // Only one demo on record
  }
  return t;
}

// Parse activity type from Tasks report Subject field
// Examples:
//   "Email: Quarterly tax inquiry" → Email
//   "Outbound - 3. Left Voicemail - Call 3/10/2025, 4:01:37 PM" → Call
//   "Incoming SMS" → Text
//   "Intercom chat with Judy G" → Chat
// ============================================================
// ACTIVITY TYPE PARSING — returns detailed subcategory strings
// ============================================================
// Returns one of:
//   Call_Connected, Call_Voicemail, Call_NoAnswer  (from Subject pattern)
//   Email_Bulk, Email_Reply, Email_Individual       (from Subject content)
//   SMS_Inbound, SMS_Outbound
//   Chat, Demo, Other
//
// Bulk email subjects (template sends — confirmed list):
var BULK_EMAIL_PATTERNS = [
  "hcp accounting: time to schedule",
  "monthly accounting check in",
  "hcp accounting | wrap up",
  "monthly reminder: we may need",
  "help us completing your books",
  "please review open requests"
];

function parseActivityTypeFromSubject(subject) {
  if (!subject) return "Other";
  var lower = subject.toLowerCase();

  // ── SMS — check FIRST (prevents "Outbound SMS" matching Call via "outbound") ──
  if (lower === "incoming sms" ||
      lower.indexOf("sms-magic: new message received") === 0 ||
      lower.indexOf("incoming sms") === 0) return "SMS_Inbound";
  if (lower.indexOf("outbound sms") === 0 ||
      lower.indexOf("sms") === 0) return "SMS_Outbound";
  // SMS buried inside subject (catch remaining SMS patterns before email check)
  if (lower.indexOf("sms") >= 0 && lower.indexOf("email:") !== 0) return "SMS_Outbound";

  // ── Chat / Intercom ──
  if (lower.indexOf("intercom") >= 0 || lower.indexOf("chat") >= 0) return "Chat";

  // ── Calls — voicemail BEFORE email check ("voicemail" contains "email") ──
  if (lower.indexOf("no answer") >= 0) return "Call_NoAnswer";
  if (lower.indexOf("voicemail") >= 0) return "Call_Voicemail";
  if (lower.indexOf("outbound - 1. connected") >= 0) return "Call_Connected";
  if (lower.indexOf("call") >= 0 || lower.indexOf("outbound") >= 0 ||
      lower.indexOf("inbound") >= 0) return "Call_Connected";

  // ── Email subtypes ──
  if (lower.indexOf("email:") === 0 || lower.indexOf("email") >= 0) {
    // Reply — pro responded (two-way conversation = engagement signal)
    if (lower.indexOf("email: re:") === 0 || lower.indexOf(": re:") >= 0) return "Email_Reply";
    // Bulk — template mass sends
    for (var b = 0; b < BULK_EMAIL_PATTERNS.length; b++) {
      if (lower.indexOf(BULK_EMAIL_PATTERNS[b]) >= 0) return "Email_Bulk";
    }
    // Catch forwarded bulk emails too
    if (lower.indexOf("fwd:") >= 0 || lower.indexOf("fw:") >= 0) return "Email_Bulk";
    return "Email_Individual";
  }

  if (lower.indexOf("demo") >= 0) return "Demo";
  return "Other";
}

// Convenience: collapse detailed subtype back to family for display
function activityFamily(actType) {
  if (!actType) return "Other";
  if (actType.indexOf("Call") === 0)  return "Call";
  if (actType.indexOf("Email") === 0) return "Email";
  if (actType.indexOf("SMS") === 0)   return "SMS";
  return actType;  // Chat, Demo, Other — unchanged
}

// Legacy normalizer — kept for backward compatibility
function normalizeActivityType(raw) {
  if (!raw) return "Other";
  return activityFamily(parseActivityTypeFromSubject(raw));
}

// ============================================================
// TL SCORECARD — Combined ACE model: Activity + Capacity + Engagement
// ============================================================
// Combines Division Summary + TL Outreach + Demo Outcomes into one tab.
// Section 1: Quick-reference current state for all TLs
// Section 2: Per-TL month-over-month scorecard (last 6 months)
//   Columns: Month | Orgs | Book± | Detached | Calls | Emails | SMS | Chat |
//            Total Outreach | Demo Att | Non-Shows | Show-Up% | Pending | 180d+
// Sources: records (current), commsData activities (outreach),
//          demoOutcomesByTLMonth (demo), _History tab (book/pending MoM)
// ============================================================
function writeTLScorecardTab(ss, records, commsData, histDataCache, intercomData, detachRecords) {
  var ws = getOrCreateSheet(ss, "TL Scorecard");
  var tz = Session.getScriptTimeZone();
  var today = new Date();

  // v5.5.3: Load roster map so the PM Accountability Scorecard block uses direct
  // pod-membership BK counts instead of deriving from the BA's org records.
  // (Org-derived counts double-count for super pods like Soraya/Dustin's BB_SL_SUPER.)
  var rosterMap = loadRosterMap(ss);

  // ── Build per-TL monthly outreach from activity data ─────────────
  // tlOutreach: per-TL per-month breakdown using detailed activity subtypes
  var tlOutreach = {};
  var orgKeys = Object.keys((commsData && commsData.byOrg) || {});
  for (var i = 0; i < orgKeys.length; i++) {
    var od = commsData.byOrg[orgKeys[i]];
    if (!od || !od.activities) continue;
    for (var j = 0; j < od.activities.length; j++) {
      var act = od.activities[j];
      if (!act.date || act.date > today) continue;
      var mk = Utilities.formatDate(act.date, tz, "yyyy-MM");
      var oe = act.owner;
      if (!tlOutreach[oe]) tlOutreach[oe] = {};
      if (!tlOutreach[oe][mk]) {
        tlOutreach[oe][mk] = {
          // Calls
          callConnected:0, callVoicemail:0, callNoAnswer:0,
          talkMins: 0,
          // Emails
          emailBulk:0, emailIndividual:0, emailReply:0,
          // SMS
          smsInbound:0, smsOutbound:0,
          // Other
          chat:0, demos:0, total:0
        };
      }
      var mo = tlOutreach[oe][mk];
      mo.total++;
      var at = act.type || "";
      if      (at === "Call_Connected")    { mo.callConnected++;
        if (act.duration) mo.talkMins += act.duration; }  // duration already in minutes
      else if (at === "Call_Voicemail")    mo.callVoicemail++;
      else if (at === "Call_NoAnswer")     mo.callNoAnswer++;
      else if (at === "Email_Bulk")        mo.emailBulk++;
      else if (at === "Email_Individual")  mo.emailIndividual++;
      else if (at === "Email_Reply")       mo.emailReply++;
      else if (at === "SMS_Inbound")       mo.smsInbound++;
      else if (at === "SMS_Outbound")      mo.smsOutbound++;
      else if (at === "Chat")              mo.chat++;
      else if (at === "Demo" || at === "Intro") mo.demos++;
      // Legacy flat types (from old data or Demos All Time)
      else if (at === "Call")    mo.callConnected++;
      else if (at === "Email")   mo.emailIndividual++;
      else if (at === "Text")    mo.smsOutbound++;
      else if (at === "Voicemail") mo.callVoicemail++;
    }
  }

  // v5.5: merge Intercom chat replies into tlOutreach.chat per teammate per month.
  // Tasks-All-Time chat entries are skipped (de-dup), so without this merge,
  // the Chat column on TL Scorecard would show 0 for everyone.
  if (intercomData && intercomData.byTLMonth) {
    var intercomTLs = Object.keys(intercomData.byTLMonth);
    for (var ti = 0; ti < intercomTLs.length; ti++) {
      var tlEmail = intercomTLs[ti];
      var monthMap = intercomData.byTLMonth[tlEmail];
      var monthKeys = Object.keys(monthMap);
      for (var mi = 0; mi < monthKeys.length; mi++) {
        var mk = monthKeys[mi];
        if (!tlOutreach[tlEmail]) tlOutreach[tlEmail] = {};
        if (!tlOutreach[tlEmail][mk]) {
          tlOutreach[tlEmail][mk] = {
            callConnected:0, callVoicemail:0, callNoAnswer:0, talkMins: 0,
            emailBulk:0, emailIndividual:0, emailReply:0,
            smsInbound:0, smsOutbound:0,
            chat:0, demos:0, total:0
          };
        }
        var bucket = tlOutreach[tlEmail][mk];
        bucket.chat   += monthMap[mk];
        bucket.total  += monthMap[mk];
      }
    }
  }

  // ── Build per-TL monthly book/pending from _History ──────────────
  var tlHistory = {};  // email → { "yyyy-MM": { orgs, totalPending, orgs180, added, removed } }
  // Use passed-in cache to avoid re-reading the sheet (expensive API call)
  var histData = histDataCache;
  if (histData && histData.length >= 2) {

    // Pass 1: build per-TL per-snapshot maps
    var tlSnapshots = {};  // email → { dateStr → { orgIds:{}, totalPending, orgs180 } }
    for (var i = 1; i < histData.length; i++) {
      var rawD = histData[i][0];
      var dStr = (rawD instanceof Date && !isNaN(rawD.getTime()))
        ? Utilities.formatDate(rawD, tz, "yyyy-MM-dd HH:mm")
        : String(rawD||"").trim();
      if (!dStr) continue;
      var tlE   = String(histData[i][3]||"").trim();
      var orgId = String(histData[i][1]||"").trim();
      var pend  = toNum(histData[i][4]);
      var oldest= toNumOrNull(histData[i][5]);
      if (!tlE || !orgId) continue;
      if (!tlSnapshots[tlE]) tlSnapshots[tlE] = {};
      if (!tlSnapshots[tlE][dStr]) tlSnapshots[tlE][dStr] = { orgIds:{}, totalPending:0, orgs180:0 };
      var s = tlSnapshots[tlE][dStr];
      s.orgIds[orgId] = true;
      s.totalPending += pend;
      if (oldest !== null && oldest >= 180) s.orgs180++;
    }

    // Pass 2: per TL → find last snapshot per month → compute MoM changes
    for (var email in tlSnapshots) {
      var snapDates = Object.keys(tlSnapshots[email]).sort();
      // Last snapshot per month
      var monthSnap = {};
      for (var i = 0; i < snapDates.length; i++) {
        var mk2 = snapDates[i].substring(0,7);
        monthSnap[mk2] = snapDates[i];
      }
      var mkList = Object.keys(monthSnap).sort();
      tlHistory[email] = {};
      var prevData = null;
      for (var i = 0; i < mkList.length; i++) {
        var mk2 = mkList[i];
        var sData = tlSnapshots[email][monthSnap[mk2]];
        var orgs = Object.keys(sData.orgIds).length;
        var added = 0, removed = 0;
        if (prevData) {
          for (var oid in sData.orgIds)  { if (!prevData.orgIds[oid]) added++; }
          for (var oid in prevData.orgIds){ if (!sData.orgIds[oid])  removed++; }
        }
        tlHistory[email][mk2] = {
          orgs: orgs, added: added, removed: removed,
          net: added - removed,
          totalPending: sData.totalPending,
          orgs180: sData.orgs180
        };
        prevData = sData;
      }
    }
  }

  // ── Determine last 6 months ───────────────────────────────────────
  var last6 = [];
  var d = new Date(today);
  d.setDate(1);
  for (var i = 0; i < 6; i++) {
    last6.unshift(Utilities.formatDate(d, tz, "yyyy-MM"));
    d.setMonth(d.getMonth() - 1);
  }
  var monthLabels = {};
  for (var i = 0; i < last6.length; i++) {
    try {
      var md = new Date(last6[i] + "-15T12:00:00");
      monthLabels[last6[i]] = Utilities.formatDate(md, tz, "MMM yyyy");
    } catch(e2) { monthLabels[last6[i]] = last6[i]; }
  }

  var demoByTLMonth = (commsData && commsData.demoOutcomesByTLMonth) || {};

  // ── v5.5.9: Build detachByTLMonth from true detach events ──────────
  // Each detach record carries unbilledLatestStatusDate (the date the org's status
  // was set to a DETACH-class value in retention_raw) and tlEmail (the owning TL).
  // Detach is terminal — once an org detaches it isn't reassigned — so attribution
  // to the current tlEmail is correct historically too.
  var detachByTLMonth = {};  // email → { "yyyy-MM": count }
  if (detachRecords && detachRecords.length > 0) {
    for (var dri = 0; dri < detachRecords.length; dri++) {
      var dr = detachRecords[dri];
      if (!dr.unbilledLatestStatusDate || !dr.tlEmail) continue;
      var dDate = (dr.unbilledLatestStatusDate instanceof Date)
        ? dr.unbilledLatestStatusDate
        : new Date(dr.unbilledLatestStatusDate);
      if (isNaN(dDate.getTime())) continue;
      var dMk = Utilities.formatDate(dDate, tz, "yyyy-MM");
      if (!detachByTLMonth[dr.tlEmail]) detachByTLMonth[dr.tlEmail] = {};
      detachByTLMonth[dr.tlEmail][dMk] = (detachByTLMonth[dr.tlEmail][dMk] || 0) + 1;
    }
  }

  // ── Title ─────────────────────────────────────────────────────────
  ws.getRange(1,1).setValue("TL Performance Scorecard — Activity · Capacity · Engagement")
    .setFontSize(16).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2,1).setValue(
    "Month-over-month trends for each BA team lead.  " +
    "Outreach = all Salesforce-logged activities.  " +
    "Book ± = net org change vs prior month.  " +
    "Detached = orgs removed from book.  " +
    "Demo Show-Up % = Attended ÷ (Attended + Missed + Cancelled).  " +
    "Last 6 months shown.")
    .setFontSize(9).setFontFamily("Arial").setFontColor("#555555");

  var currentRow = 4;

  // ================================================================
  // SECTION 1: CURRENT STATE — split into BA (left) and PM (right)
  // per Morgan's feedback: BA and PM capacity are two independent
  // models measured by different things. Keeping them separate makes
  // role-specific accountability visible.
  // Layout: cols 1-6 = BA, col 7 = gap, cols 8-13 = PM
  // ================================================================
  ws.getRange(currentRow, 1).setValue("Current State — Team Performance by Role")
    .setFontSize(13).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  currentRow++;

  // Section sub-headers (merged across each block)
  ws.getRange(currentRow, 1, 1, 6).merge();
  ws.getRange(currentRow, 1).setValue("BA Outreach Scorecard — Pro Relationship Ownership")
    .setFontSize(11).setFontWeight("bold").setFontFamily("Arial")
    .setFontColor("#FFFFFF").setBackground("#1B4F72").setHorizontalAlignment("center");
  ws.getRange(currentRow, 8, 1, 6).merge();
  ws.getRange(currentRow, 8).setValue("PM Accountability Scorecard — BK Performance Ownership")
    .setFontSize(11).setFontWeight("bold").setFontFamily("Arial")
    .setFontColor("#FFFFFF").setBackground("#4A235A").setHorizontalAlignment("center");
  currentRow++;

  // Column headers for both blocks
  var baH = ["Manager","BA","Orgs","Acts (30d)","% Pros Engaged\n(reply / call / demo 90d)","Demo Show-Up%\n(all time)"];
  var pmH = ["PM","BKs","Pending BKer","Orgs 90d+","Orgs 180d+","Avg BK Resp"];
  ws.getRange(currentRow, 1, 1, baH.length).setValues([baH]);
  formatHeaderRow(ws, baH.length, currentRow);
  ws.getRange(currentRow, 8, 1, pmH.length).setValues([pmH]);
  formatHeaderRow(ws, pmH.length, currentRow);
  currentRow++;

  var baList = ALL_TEAM.filter(function(t) {
    return t.role === "BA";
  });
  baList.sort(function(a,b) {
    var ma = TL_INFO[a.email]?TL_INFO[a.email].manager:"Z";
    var mb = TL_INFO[b.email]?TL_INFO[b.email].manager:"Z";
    if (ma!==mb) return ma<mb?-1:1;
    return a.name<b.name?-1:1;
  });

  var baRows = [];
  var pmRows = [];
  for (var ti = 0; ti < baList.length; ti++) {
    var t = baList[ti];
    var info = TL_INFO[t.email] || {};
    var mgr = info.manager || "Other";
    var pair = PAIR_GROUPS[t.email];
    var isSolo = !pair || !pair.pmEmail;

    var tlRecs = records.filter(function(r){ return getTeamGroupKey(r.tlEmail)===t.email; });
    var orgs = tlRecs.length;
    var totalPend = tlRecs.reduce(function(s,r){return s+r.totalPending;},0);
    var a90=0, a180=0, bkSum=0, bkCnt=0;
    for (var i=0;i<tlRecs.length;i++){
      if(tlRecs[i].worstOldest>=90) a90++;
      if(tlRecs[i].worstOldest>=180) a180++;
      if(tlRecs[i].avgBkDays!==null){bkSum+=tlRecs[i].avgBkDays;bkCnt++;}
    }
    var avgBk = bkCnt>0 ? rd1(bkSum/bkCnt) : "";
    // v5.5.3: BK count for the PM Accountability column comes from the roster (direct pod
    // membership), looked up via the PM's email. For solo BAs (no PM), use the BA's email
    // since they own their own team. Falls back to legacy org-derived count if roster is
    // unavailable or person not in roster.
    var bkCount;
    var pmLookupEmail = isSolo ? t.email : (pair && pair.pmEmail ? pair.pmEmail : t.email);
    var rosterBK = countBKsManagedByPM(pmLookupEmail, rosterMap);
    if (rosterBK && rosterBK.count > 0) {
      bkCount = rosterBK.count;
    } else {
      bkCount = countUniqueBKs(tlRecs, true);  // fallback: exclude Sr. BKs (MDS) from this TL's accountability count
    }

    // 30-day activity count from byTL
    var tlActs = (commsData.byTL && commsData.byTL[t.email]) ? commsData.byTL[t.email].last30 : 0;

    // Engaged pros = orgs with REPLY/call/demo/inbound SMS in 90d
    var engagedOrgs = 0;
    for (var ei = 0; ei < tlRecs.length; ei++) {
      var od90 = commsData.byOrg && commsData.byOrg[tlRecs[ei].orgId];
      if (od90 && od90.daysSinceEngagement !== null && od90.daysSinceEngagement <= 90) engagedOrgs++;
    }
    var engagedPct = orgs > 0 ? rd1(engagedOrgs / orgs * 100) + "%" : "—";

    // All-time demo show-up
    var dAll = (commsData.demoOutcomes && commsData.demoOutcomes[t.email]) || {};
    var dClosed = (dAll.attended||0)+(dAll.missed||0)+(dAll.cancelled||0);
    var dShowUp = dClosed>0 ? rd1((dAll.attended||0)/dClosed*100)+"%" : "—";

    // Display names: paired → BA name only in BA col, PM name in PM col.
    // Solo → same person shown on both sides with "(Solo)" tag.
    var baName = info.name || shortName(t.email);
    var pmName;
    if (isSolo) {
      baName += " (Solo)";
      pmName  = baName;
    } else {
      pmName  = pair.pmName;
    }

    baRows.push([mgr, baName, orgs, tlActs, engagedPct, dShowUp]);
    pmRows.push([pmName, bkCount, totalPend, a90, a180, avgBk]);
  }

  if (baRows.length > 0) {
    // Write BA block
    ws.getRange(currentRow, 1, baRows.length, baH.length).setValues(baRows);
    // Write PM block
    ws.getRange(currentRow, 8, pmRows.length, pmH.length).setValues(pmRows);

    // --- Color BA block ---
    var baRng = ws.getRange(currentRow, 1, baRows.length, baH.length);
    var baB=baRng.getBackgrounds(), baF=baRng.getFontColors(), baW=baRng.getFontWeights();
    for (var i=0;i<baRows.length;i++){
      // Manager (index 0)
      if(baRows[i][0]==="Judy") baB[i][0]="#D6EAF8";
      else if(baRows[i][0]==="Karen") baB[i][0]="#E8DAEF";
      // % Engaged (index 4)
      var ep=parseFloat(baRows[i][4]);
      if(!isNaN(ep)){
        if(ep>=60){baB[i][4]="#C6EFCE";baF[i][4]="#006100";baW[i][4]="bold";}
        else if(ep>=40){baB[i][4]="#FFEB9C";baF[i][4]="#9C6500";}
        else{baB[i][4]="#FFC7CE";baF[i][4]="#9C0006";baW[i][4]="bold";}
      }
      // Demo Show-Up (index 5)
      var sv=parseFloat(baRows[i][5]);
      if(!isNaN(sv)){
        if(sv>=70){baB[i][5]="#C6EFCE";baF[i][5]="#006100";baW[i][5]="bold";}
        else if(sv>=50){baB[i][5]="#FFEB9C";baF[i][5]="#9C6500";}
        else{baB[i][5]="#FFC7CE";baF[i][5]="#9C0006";baW[i][5]="bold";}
      }
    }
    baRng.setBackgrounds(baB).setFontColors(baF).setFontWeights(baW);

    // --- Color PM block ---
    var pmRng = ws.getRange(currentRow, 8, pmRows.length, pmH.length);
    var pmB=pmRng.getBackgrounds(), pmF=pmRng.getFontColors(), pmW=pmRng.getFontWeights();
    for (var i=0;i<pmRows.length;i++){
      // Pending BKer (index 2 within PM block)
      var p=pmRows[i][2];
      if(p>=100){pmB[i][2]="#FF9999";pmF[i][2]="#9C0006";pmW[i][2]="bold";}
      else if(p>=50){pmB[i][2]="#FFC7CE";pmF[i][2]="#9C0006";}
      else if(p>=20){pmB[i][2]="#FFEB9C";pmF[i][2]="#9C6500";}
      else{pmB[i][2]="#C6EFCE";pmF[i][2]="#006100";}
      // 180d+ (index 4)
      if(pmRows[i][4]>0){pmB[i][4]="#FF9999";pmF[i][4]="#9C0006";pmW[i][4]="bold";}
      // Avg BK Resp (index 5) — colored relative to 7/14 day thresholds
      var br = parseFloat(pmRows[i][5]);
      if(!isNaN(br)){
        if(br>14){pmB[i][5]="#FFC7CE";pmF[i][5]="#9C0006";}
        else if(br>7){pmB[i][5]="#FFEB9C";pmF[i][5]="#9C6500";}
        else{pmB[i][5]="#C6EFCE";pmF[i][5]="#006100";}
      }
    }
    pmRng.setBackgrounds(pmB).setFontColors(pmF).setFontWeights(pmW);

    formatDataRowsAt(ws, baRows.length, baH.length, currentRow);
    formatDataRowsAt(ws, pmRows.length, pmH.length, currentRow);

    currentRow += baRows.length + 3;
  }

  // ================================================================
  // SECTION 2: PER-TL MONTH-OVER-MONTH SCORECARDS
  // ================================================================
  ws.getRange(currentRow, 1).setValue("Month-over-Month Scorecards — Last 6 Months")
    .setFontSize(13).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  currentRow++;
  // v5.5.9: subtitle explaining partial historical data — snapshot-derived columns
  // (Orgs, Book ±, Book ↓) only have data going back to when snapshots started
  // accumulating reliably. Activity columns (Calls, Emails, etc.) and the new Detach
  // column have full historical data because they read from rolling Salesforce/retention sources.
  ws.getRange(currentRow, 1).setValue(
    "Note: Snapshot-derived columns (Orgs, Book ±, Book ↓) fill in over time as new snapshots " +
    "accumulate. Months prior to April 2026 may show \"—\" for these columns. Activity columns " +
    "and Detach (true detach events) have full historical depth.")
    .setFontSize(10).setFontFamily("Arial").setFontColor("#555555").setFontStyle("italic");
  currentRow += 2;

  // ── BA columns (pro-facing outreach) ─────────────────────────────
  // v5.5.9: "Book ↓" = orgs that left the snapshot (any reason: detach, reassignment,
  // ACTIVE→MDS transition). "Detach" = true detach events from retention_raw only.
  var SC_BA = [
    "Month","Orgs","Book ±","Book ↓","Detach",
    "Connected\nCalls","Voicemails","No\nAnswer","Talk\nMins",
    "Bulk\nEmails","Individual\nEmails","Replies\n(Engaged)",
    "SMS\nOutbound","SMS\nInbound",
    "Chat",
    "Total\nOutreach",
    "Demo\nAttended","No-Shows","Show-Up %","Booked"
  ];
  // ── PM columns (book accountability) ─────────────────────────────
  var SC_PM = ["Pending BKer","Orgs 180d+"];
  // ── Combined for solo TLs (own both sides) ────────────────────────
  var SC_SOLO = SC_BA.concat(SC_PM);

  var NC_BA   = SC_BA.length;
  var NC_PM   = SC_PM.length;
  var NC_SOLO = SC_SOLO.length;
  var NC = NC_SOLO;  // max width for merged headers

  // Helper: write one monthly scorecard block
  // mode: "ba" = BA columns only, "pm" = PM columns only, "solo" = both
  // For paired teams, BA and PM blocks are written side by side (same rows, different col offsets)
  function writeScorecardBlock(label, labelColor, labelTint, monthRows, totRow, mode, colOffset) {
    colOffset = colOffset || 1;
    var headers = mode === "pm" ? SC_PM : (mode === "ba" ? SC_BA : SC_SOLO);
    var nc = headers.length;

    // Block header
    ws.getRange(currentRow, colOffset, 1, nc).merge();
    ws.getRange(currentRow, colOffset).setValue(label)
      .setFontSize(11).setFontWeight("bold").setFontFamily("Arial")
      .setFontColor("#FFFFFF").setBackground(labelColor)
      .setHorizontalAlignment("left");
    if (mode !== "pm") currentRow++;  // PM header sits on same row as BA header for pairs

    if (mode !== "pm") {
      // Column headers
      ws.getRange(currentRow, colOffset, 1, nc).setValues([headers]);
      formatHeaderRow(ws, nc, currentRow);
      if (mode === "ba") {
        // PM header and its column headers go in the columns immediately to the right
        var pmOffset = colOffset + nc + 1;
        // (written by the paired PM call)
      }
      currentRow++;
    }

    if (monthRows.length > 0) {
      ws.getRange(currentRow, colOffset, monthRows.length, nc).setValues(monthRows);
      // v5.5.9: column shift +1 for indexes 4+ after adding real Detach col at index 4
      setPlainNumberFormat(ws, currentRow, monthRows.length, [2,5,6,7,8,9,10,11,12,13,14,15,16,17,19,20]);

      var dr = ws.getRange(currentRow, colOffset, monthRows.length, nc);
      var dB=dr.getBackgrounds(), dF=dr.getFontColors(), dW=dr.getFontWeights();
      for (var i=0; i<monthRows.length; i++) {
        dB[i][0] = labelTint;
        // Book change (col 2, index 1 in 0-based within this block)
        var bc = monthRows[i][2]; if (typeof bc==="string"&&bc.startsWith("+")) { dB[i][2]="#C6EFCE"; dF[i][2]="#006100"; } else if (typeof bc==="number"&&bc<0) { dB[i][2]="#FFC7CE"; dF[i][2]="#9C0006"; }
        // v5.5.9: index 3 is now Book ↓ (was Detach) — same coloring (pink if > 0)
        if (typeof monthRows[i][3]==="number"&&monthRows[i][3]>0) { dB[i][3]="#FFC7CE"; dF[i][3]="#9C0006"; }
        // v5.5.9: index 4 is the new real Detach column — darker red since it's true churn
        if (typeof monthRows[i][4]==="number"&&monthRows[i][4]>0) { dB[i][4]="#FF9999"; dF[i][4]="#9C0006"; dW[i][4]="bold"; }
        // Connected calls green if > 0  (idx 4 → 5 after shift)
        if (mode !== "pm" && (monthRows[i][5]||0)>0) { dB[i][5]="#C6EFCE"; dF[i][5]="#006100"; }
        // Replies — blue (engagement signal)  (idx 10 → 11)
        if (mode !== "pm" && (monthRows[i][11]||0)>0) { dB[i][11]="#D6EAF8"; dF[i][11]="#1B4F72"; dW[i][11]="bold"; }
        // SMS Inbound — blue  (idx 12 → 13)
        if (mode !== "pm" && (monthRows[i][13]||0)>0) { dB[i][13]="#D6EAF8"; dF[i][13]="#1B4F72"; }
        // Demo attended green  (idx 15 → 16), no-shows amber  (idx 16 → 17)
        if (mode !== "pm" && (monthRows[i][16]||0)>0) { dB[i][16]="#C6EFCE"; dF[i][16]="#006100"; }
        if (mode !== "pm" && (monthRows[i][17]||0)>0) { dB[i][17]="#FFEB9C"; dF[i][17]="#9C6500"; }
        // Show-up % (idx 17 → 18)
        if (mode !== "pm") {
          var sv=parseFloat(monthRows[i][18]);
          if(!isNaN(sv)){
            if(sv>=70){dB[i][18]="#C6EFCE";dF[i][18]="#006100";dW[i][18]="bold";}
            else if(sv>=50){dB[i][18]="#FFEB9C";dF[i][18]="#9C6500";}
            else{dB[i][18]="#FFC7CE";dF[i][18]="#9C0006";dW[i][18]="bold";}
          }
        }
        // PM: Pending col (index 0 within PM block = index 0 here since we slice)
        if (mode === "pm" || mode === "solo") {
          var pidx = mode === "pm" ? 0 : NC_BA;
          var pv = monthRows[i][pidx];
          if (typeof pv==="number"){
            if(pv>=100){dB[i][pidx]="#FF9999";dF[i][pidx]="#9C0006";dW[i][pidx]="bold";}
            else if(pv>=50){dB[i][pidx]="#FFC7CE";dF[i][pidx]="#9C0006";}
            else if(pv>=20){dB[i][pidx]="#FFEB9C";dF[i][pidx]="#9C6500";}
            else if(pv===0){dB[i][pidx]="#C6EFCE";dF[i][pidx]="#006100";}
          }
          // 180d+
          var aidx = mode === "pm" ? 1 : NC_BA+1;
          if (typeof monthRows[i][aidx]==="number"&&monthRows[i][aidx]>0){ dB[i][aidx]="#FF9999"; dF[i][aidx]="#9C0006"; dW[i][aidx]="bold"; }
        }
        if (i%2===1) { for (var c=0;c<nc;c++){ if(dB[i][c]==="#ffffff"||dB[i][c]==="white") dB[i][c]="#F8F9FA"; } }
      }
      dr.setBackgrounds(dB).setFontColors(dF).setFontWeights(dW);
      formatDataRowsAt(ws, monthRows.length, nc, currentRow);
      currentRow += monthRows.length;
    }

    // 6-mo totals row
    ws.getRange(currentRow, colOffset, 1, nc).setValues([totRow]);
    ws.getRange(currentRow, colOffset, 1, nc)
      .setBackground("#0A2443").setFontColor("#FFFFFF")
      .setFontWeight("bold").setFontFamily("Arial").setFontSize(10);
    // Show-up % on totals (idx 17 → 18 after shift)
    if (mode !== "pm") {
      var tSv = parseFloat(totRow[18]);
      if (!isNaN(tSv)) {
        var tsc = ws.getRange(currentRow, colOffset + 18);
        if(tSv>=70) tsc.setBackground("#C6EFCE").setFontColor("#006100").setFontWeight("bold");
        else if(tSv>=50) tsc.setBackground("#FFEB9C").setFontColor("#9C6500").setFontWeight("bold");
        else tsc.setBackground("#FFC7CE").setFontColor("#9C0006").setFontWeight("bold");
      }
    }
    currentRow += 2;
  }

  // Helper: aggregate monthly data for a list of TL emails
  // Returns { monthRows, totRow } where each row contains BA columns + PM columns
  function buildMonthRows(emailList, mode) {
    var monthRows = [];
    var tCC=0,tVM=0,tNA=0,tTM=0,tEB=0,tEI=0,tER=0,tSO=0,tSI=0,tCH=0,tTot=0,tDA=0,tNS=0,tDt=0,tBd=0;

    for (var m = 0; m < last6.length; m++) {
      var mk = last6[m];
      var hasHist=false,hasCalls=false,hasDemo=false,hasDetach=false;
      var orgsSum=0,pendSum=0,a180Sum=0,removed=0,net=0,detachReal=0;
      var cc=0,vm=0,na=0,tm=0,eb=0,ei=0,er=0,so=0,si=0,ch=0,actTot=0,dAtt=0,dNS=0,dBkd=0;

      for (var ei2=0; ei2<emailList.length; ei2++) {
        var em = emailList[ei2];
        var hist = (tlHistory[em] && tlHistory[em][mk]) || null;
        var out  = (tlOutreach[em] && tlOutreach[em][mk]) || null;
        var demo = (demoByTLMonth[em] && demoByTLMonth[em][mk]) || null;
        // v5.5.9: detachByTLMonth has data for any month with detaches — works back further
        // than tlHistory (snapshots only cover Apr+ 2026). May be 0 or undefined for old months.
        var detM = (detachByTLMonth[em] && detachByTLMonth[em][mk]);
        if (hist) { hasHist=true; orgsSum+=hist.orgs||0; pendSum+=hist.totalPending||0; a180Sum+=hist.orgs180||0; removed+=hist.removed||0; net+=hist.net||0; }
        if (out)  { hasCalls=true;
          cc+=out.callConnected||0; vm+=out.callVoicemail||0; na+=out.callNoAnswer||0;
          tm+=out.talkMins||0;
          eb+=out.emailBulk||0; ei+=out.emailIndividual||0; er+=out.emailReply||0;
          so+=out.smsOutbound||0; si+=out.smsInbound||0; ch+=out.chat||0;
          actTot+=out.total||0;
        }
        if (demo) { hasDemo=true; dAtt+=(demo.attended||0); dNS+=(demo.missed||0)+(demo.cancelled||0)+(demo.rescheduled||0); dBkd+=(demo.booked||0); }
        if (typeof detM === "number" && detM > 0) { hasDetach=true; detachReal+=detM; }
      }
      if (!hasHist && !hasCalls && !hasDemo && !hasDetach) continue;

      var dClosed = dAtt + dNS;
      var showUp  = dClosed>0 ? rd1(dAtt/dClosed*100)+"%" : "—";
      var bookChg = hasHist ? (net>0?"+"+net : net===0?"—":net) : "—";
      var tmRd = tm > 0 ? rd1(tm) : 0;

      tCC+=cc; tVM+=vm; tNA+=na; tTM+=tm; tEB+=eb; tEI+=ei; tER+=er;
      tSO+=so; tSI+=si; tCH+=ch; tTot+=actTot; tDA+=dAtt; tNS+=dNS; tDt+=detachReal; tBd+=dBkd;

      // v5.5.9: baRow now has Book ↓ at index 3 (was Detach), real Detach at index 4
      var baRow = [monthLabels[mk], hasHist?orgsSum:"—", bookChg, hasHist?removed:"—", detachReal,
        cc, vm, na, tmRd, eb, ei, er, so, si, ch, actTot,
        dAtt, dNS, showUp, dBkd];
      var pmRowData = [hasHist?pendSum:"—", hasHist?a180Sum:"—"];
      // PM mode rows include month label at index 0 so the alignment lookup works.
      // Alignment code strips it via .slice(1) when storing. Solo mode uses pmRowData
      // directly so baRow.concat(pmRowData) doesn't double the month column.
      var pmRowAligned = [monthLabels[mk]].concat(pmRowData);

      if (mode === "ba")   monthRows.push(baRow);
      else if (mode === "pm") monthRows.push(pmRowAligned);
      else                 monthRows.push(baRow.concat(pmRowData));
    }

    var tClosed2=tDA+tNS;
    var totShowUp = tClosed2>0 ? rd1(tDA/tClosed2*100)+"%" : "—";
    var tmTotRd = rd1(tTM);
    // v5.5.9: 6-MO TOTAL row now includes total Detach (tDt). Book ↓ stays "—" because
    // raw snapshot diffs aren't comparable when months are missing data.
    var baTot = ["6-MO TOTAL","—","—","—", tDt, tCC,tVM,tNA,tmTotRd,tEB,tEI,tER,tSO,tSI,tCH,tTot, tDA,tNS,totShowUp,"—"];
    var pmTot = ["—","—"];
    var totRow = mode==="ba" ? baTot : mode==="pm" ? pmTot : baTot.concat(pmTot);

    return { monthRows: monthRows, totRow: totRow };
  }

  // Group baList by manager
  var judyBAs  = baList.filter(function(t){ return (TL_INFO[t.email]||{}).manager==="Judy";  });
  var karenBAs = baList.filter(function(t){ return (TL_INFO[t.email]||{}).manager==="Karen"; });

  var teamGroups = [
    { name:"Judy",  bAs: judyBAs,  color:"#1B4F72", tint:"#EBF5FB" },
    { name:"Karen", bAs: karenBAs, color:"#4A235A", tint:"#F5EEF8" },
  ];

  for (var tg = 0; tg < teamGroups.length; tg++) {
    var grp = teamGroups[tg];
    if (grp.bAs.length === 0) continue;

    // ── TEAM ROLLUP — all BAs combined ──────────────────────────────
    var teamOrgs = records.filter(function(r){
      return (TL_INFO[getTeamGroupKey(r.tlEmail)]||{}).manager===grp.name;
    }).length;
    var teamEmails = grp.bAs.map(function(t){ return t.email; });
    // Also collect all PM emails for this team's PM accountability columns
    var teamPMEmails = [];
    for (var bi=0; bi<grp.bAs.length; bi++) {
      var pairInfo = PAIR_GROUPS[grp.bAs[bi].email];
      if (pairInfo && pairInfo.pmEmail) teamPMEmails.push(pairInfo.pmEmail);
    }
    var teamAgg = buildMonthRows(teamEmails, "solo");  // solo = both columns for rollup
    writeScorecardBlock(
      grp.name + "'s Team — All BAs Combined — " + grp.bAs.length + " BAs — " + teamOrgs + " orgs currently",
      grp.color, grp.tint, teamAgg.monthRows, teamAgg.totRow, "solo", 1
    );
    currentRow++;

    // ── INDIVIDUAL TLs — BA side by side with PM ────────────────────
    for (var ti = 0; ti < grp.bAs.length; ti++) {
      var t = grp.bAs[ti];
      var info = TL_INFO[t.email] || {};
      var curOrgs = records.filter(function(r){return getTeamGroupKey(r.tlEmail)===t.email;}).length;
      var pair = PAIR_GROUPS[t.email];
      var isSolo = !pair || !pair.pmEmail;

      if (isSolo) {
        // Solo TL — owns both outreach and accountability
        var solAgg = buildMonthRows([t.email], "solo");
        writeScorecardBlock(
          "  ↳  " + (info.name||shortName(t.email)) + "  (Solo — " + curOrgs + " orgs)",
          grp.color, grp.tint, solAgg.monthRows, solAgg.totRow, "solo", 1
        );
      } else {
        // Paired — BA block (outreach) left, PM block (accountability) right
        var pmInfo = TL_INFO[pair.pmEmail] || {};
        var baAgg  = buildMonthRows([t.email], "ba");
        // PM accountability (pending, 180d+) comes from the BA's book history —
        // orgs are keyed by BA email in _History since the BA is the tl_email in Data tab
        var pmAgg  = buildMonthRows([t.email], "pm");

        // Write BA header + data
        var baLabel  = "  ↳  " + (info.name||shortName(t.email)) + "  (BA — " + curOrgs + " orgs)";
        var pmLabel  = pair.pmName + "  (PM)";
        var pmColOffset = NC_BA + 2;  // 1-indexed: BA cols + 1 gap column

        // BA block header row — merged across BA columns
        ws.getRange(currentRow, 1, 1, NC_BA).merge();
        ws.getRange(currentRow, 1).setValue(baLabel)
          .setFontSize(11).setFontWeight("bold").setFontFamily("Arial")
          .setFontColor("#FFFFFF").setBackground(grp.color).setHorizontalAlignment("left");
        // PM block header row — on the same row, merged across PM columns
        ws.getRange(currentRow, pmColOffset, 1, NC_PM).merge();
        ws.getRange(currentRow, pmColOffset).setValue(pmLabel)
          .setFontSize(11).setFontWeight("bold").setFontFamily("Arial")
          .setFontColor("#FFFFFF").setBackground(grp.color === "#1B4F72" ? "#4A235A" : "#1B4F72")
          .setHorizontalAlignment("left");
        currentRow++;

        // Column headers for both sides
        ws.getRange(currentRow, 1, 1, NC_BA).setValues([SC_BA]);
        formatHeaderRow(ws, NC_BA, currentRow);
        ws.getRange(currentRow, pmColOffset, 1, NC_PM).setValues([SC_PM]);
        formatHeaderRow(ws, NC_PM, currentRow);
        currentRow++;

        // Align month rows — use the BA months as the backbone, merge in PM data
        // Build aligned rows: same month appears in both BA and PM blocks
        var alignedBA = {}, alignedPM = {};
        for (var ri=0; ri<baAgg.monthRows.length; ri++) {
          alignedBA[baAgg.monthRows[ri][0]] = baAgg.monthRows[ri];
        }
        for (var ri=0; ri<pmAgg.monthRows.length; ri++) {
          // PM rows come in as [monthLabel, pendSum, a180Sum] — strip the month
          // label so stored value is just the 2-column PM data.
          alignedPM[pmAgg.monthRows[ri][0]] = pmAgg.monthRows[ri].slice(1);
        }
        var allMonthLabelsUsed = [];
        for (var mi=0; mi<last6.length; mi++) {
          var ml = monthLabels[last6[mi]];
          if (alignedBA[ml] || alignedPM[ml]) allMonthLabelsUsed.push(ml);
        }

        if (allMonthLabelsUsed.length > 0) {
          var baWriteRows = [], pmWriteRows = [];
          for (var ri=0; ri<allMonthLabelsUsed.length; ri++) {
            var ml2 = allMonthLabelsUsed[ri];
            baWriteRows.push(alignedBA[ml2] || new Array(NC_BA).fill("—"));
            pmWriteRows.push(alignedPM[ml2] || new Array(NC_PM).fill("—"));
          }
          ws.getRange(currentRow, 1, baWriteRows.length, NC_BA).setValues(baWriteRows);
          ws.getRange(currentRow, pmColOffset, pmWriteRows.length, NC_PM).setValues(pmWriteRows);
          // Color both sides
          var baRange = ws.getRange(currentRow, 1, baWriteRows.length, NC_BA);
          var baBgs=baRange.getBackgrounds(), baFcs=baRange.getFontColors(), baFws=baRange.getFontWeights();
          var pmRange = ws.getRange(currentRow, pmColOffset, pmWriteRows.length, NC_PM);
          var pmBgs=pmRange.getBackgrounds(), pmFcs=pmRange.getFontColors(), pmFws=pmRange.getFontWeights();
          for (var ri=0; ri<baWriteRows.length; ri++) {
            baBgs[ri][0] = grp.tint;
            if ((baWriteRows[ri][4]||0)>0) { baBgs[ri][4]="#C6EFCE"; baFcs[ri][4]="#006100"; }
            if ((baWriteRows[ri][10]||0)>0) { baBgs[ri][10]="#D6EAF8"; baFcs[ri][10]="#1B4F72"; baFws[ri][10]="bold"; }
            var sv2=parseFloat(baWriteRows[ri][17]);
            if(!isNaN(sv2)){
              if(sv2>=70){baBgs[ri][17]="#C6EFCE";baFcs[ri][17]="#006100";baFws[ri][17]="bold";}
              else if(sv2>=50){baBgs[ri][17]="#FFEB9C";baFcs[ri][17]="#9C6500";}
              else{baBgs[ri][17]="#FFC7CE";baFcs[ri][17]="#9C0006";baFws[ri][17]="bold";}
            }
            pmBgs[ri][0] = grp.tint;
            var pv2 = pmWriteRows[ri][0];
            if (typeof pv2==="number"){
              if(pv2>=100){pmBgs[ri][0]="#FF9999";pmFcs[ri][0]="#9C0006";pmFws[ri][0]="bold";}
              else if(pv2>=50){pmBgs[ri][0]="#FFC7CE";pmFcs[ri][0]="#9C0006";}
              else if(pv2>=20){pmBgs[ri][0]="#FFEB9C";pmFcs[ri][0]="#9C6500";}
              else if(pv2===0){pmBgs[ri][0]="#C6EFCE";pmFcs[ri][0]="#006100";}
            }
            if (typeof pmWriteRows[ri][1]==="number"&&pmWriteRows[ri][1]>0){pmBgs[ri][1]="#FF9999";pmFcs[ri][1]="#9C0006";pmFws[ri][1]="bold";}
          }
          baRange.setBackgrounds(baBgs).setFontColors(baFcs).setFontWeights(baFws);
          pmRange.setBackgrounds(pmBgs).setFontColors(pmFcs).setFontWeights(pmFws);
          formatDataRowsAt(ws, baWriteRows.length, NC_BA, currentRow);
          formatDataRowsAt(ws, pmWriteRows.length, NC_PM, currentRow);
          currentRow += baWriteRows.length;
        }

        // Totals row — both sides
        ws.getRange(currentRow, 1, 1, NC_BA).setValues([baAgg.totRow]);
        ws.getRange(currentRow, 1, 1, NC_BA).setBackground("#0A2443").setFontColor("#FFFFFF").setFontWeight("bold").setFontFamily("Arial").setFontSize(10);
        ws.getRange(currentRow, pmColOffset, 1, NC_PM).setValues([pmAgg.totRow]);
        ws.getRange(currentRow, pmColOffset, 1, NC_PM).setBackground("#0A2443").setFontColor("#FFFFFF").setFontWeight("bold").setFontFamily("Arial").setFontSize(10);
        currentRow += 2;
      }
    }
    currentRow++;
  }

  ws.setFrozenRows(3);
  // Column widths
  ws.setColumnWidth(1, 100);  // Month
  ws.setColumnWidth(2, 150);  // Orgs (MoM) / Team Lead (Current State) — widened to fit paired "BA\nPM" names
  ws.setColumnWidth(3, 65);   // Book ±
  ws.setColumnWidth(4, 75);   // Detached
  ws.setColumnWidth(5, 60);   // Calls
  ws.setColumnWidth(6, 65);   // Emails
  ws.setColumnWidth(7, 55);   // SMS
  ws.setColumnWidth(7, 30);   // GAP between BA and PM blocks in top Current State section
  ws.setColumnWidth(8, 150);  // Chat (MoM) / PM Name (Current State) — widened for PM names
  ws.setColumnWidth(9, 100);  // Total Outreach
  ws.setColumnWidth(10, 80);  // Demo Att
  ws.setColumnWidth(11, 85);  // Non-Shows
  ws.setColumnWidth(12, 90);  // Show-Up %
  ws.setColumnWidth(13, 75);  // Pending
  ws.setColumnWidth(14, 70);  // 180d+
}

// ============================================================
// DIVISION SUMMARY
// ============================================================
function writeDivisionSummary(ss, records) {
  var ws = getOrCreateSheet(ss, "Division Summary");

  // Group by BA TL (for paired teams, roll PM orgs into BA's row)
  var groups = {};
  for (var i = 0; i < records.length; i++) {
    var r = records[i];
    var groupKey = getTeamGroupKey(r.tlEmail);
    if (!groups[groupKey]) {
      var info = TL_INFO[groupKey] || {};
      var pair = PAIR_GROUPS[groupKey];
      var displayName = pair ? pair.baName + " / " + pair.pmName : (info.name || shortName(groupKey));
      var displayRole = pair ? "BA / PM" : (info.role || "");
      groups[groupKey] = {
        manager: getManager(groupKey) !== "Other" ? getManager(groupKey) : r.manager,
        tlName: displayName,
        tlRole: displayRole,
        orgs: 0, bks: {},
        docOpen: 0, docPending: 0, txnOpen: 0, txnPending: 0,
        bkSum: 0, bkCnt: 0, proSum: 0, proCnt: 0, maxOldest: 0
      };
    }
    var g = groups[groupKey];
    g.orgs++;
    if (r.bkEmail) g.bks[r.bkEmail] = true;
    g.docOpen += r.docOpen; g.docPending += r.docPending;
    g.txnOpen += r.txnOpen; g.txnPending += r.txnPending;
    if (r.avgBkDays !== null) { g.bkSum += r.avgBkDays; g.bkCnt++; }
    if (r.avgProDays !== null) { g.proSum += r.avgProDays; g.proCnt++; }
    if (r.worstOldest !== null && r.worstOldest > g.maxOldest) g.maxOldest = r.worstOldest;
    // Inherit manager from known TL
    if (r.manager !== "Other") g.manager = r.manager;
  }

  var headers = ["Manager", "Team Lead", "Role", "Orgs", "BKs",
    "Doc Open", "Doc Pending BKer", "Txn Open", "Txn Pending BKer",
    "Total Open", "Total Pending", "Avg BK Response", "Avg Pro Response", "Worst Aging"];
  ws.getRange(1, 1, 1, headers.length).setValues([headers]);
  formatHeaderRow(ws, headers.length);

  var gl = Object.keys(groups).map(function(k) { return groups[k]; });
  gl.sort(function(a, b) {
    if (a.manager < b.manager) return -1; if (a.manager > b.manager) return 1;
    return (b.docPending + b.txnPending) - (a.docPending + a.txnPending);
  });

  var rows = [];
  for (var i = 0; i < gl.length; i++) {
    var g = gl[i];
    rows.push([g.manager, g.tlName, g.tlRole, g.orgs, Object.keys(g.bks).length,
      g.docOpen, g.docPending, g.txnOpen, g.txnPending,
      g.docOpen + g.txnOpen,
      g.docPending + g.txnPending,
      g.bkCnt > 0 ? rd1(g.bkSum / g.bkCnt) : "",
      g.proCnt > 0 ? rd1(g.proSum / g.proCnt) : "",
      g.maxOldest > 0 ? g.maxOldest : ""]);
  }

  if (rows.length > 0) {
    ws.getRange(2, 1, rows.length, headers.length).setValues(rows);
    for (var i = 0; i < rows.length; i++) {
      var rn = i + 2;
      colorPending(ws, rn, 11, rows[i][10]);
      colorBkDays(ws, rn, 12, rows[i][11]);
      colorAging(ws, rn, 14, rows[i][13]);
      colorMgr(ws, rn, 1, rows[i][0]);
      if (rows[i][6] >= 20) ws.getRange(rn, 7).setBackground("#FFEB9C").setFontColor("#9C6500");
      if (rows[i][8] >= 20) ws.getRange(rn, 9).setBackground("#FFEB9C").setFontColor("#9C6500");
    }
    formatDataRows(ws, rows.length, headers.length);
  }
  ws.setFrozenRows(1);
  autoResizeColumns(ws, headers.length);
  setColumnWidthsSafe(ws, [{col:2,width:180},{col:3,width:80}]);
}

// ============================================================
// BK SCORECARD
// ============================================================
function writeBKScorecard(ss, records) {
  var ws = getOrCreateSheet(ss, "BK Scorecard");
  var groups = {};
  for (var i = 0; i < records.length; i++) {
    var r = records[i];
    // v5.5.9: skip records where BK is a TL placeholder (PM acting as temp BK).
    // These orgs have no real BK assigned — including them would unfairly score the
    // PM as a failing BK. They're still visible in Org Detail / Outreach Gap.
    if (r.bkUnassigned) continue;
    var bk = r.bkEmail || "(none)";
    if (!groups[bk]) {
      groups[bk] = {
        manager: r.manager, tlName: r.tlName, bkName: r.bkName,
        orgs: 0, docOpen: 0, docPending: 0, txnOpen: 0, txnPending: 0, pendingOrgs: 0,
        bkSum: 0, bkCnt: 0, proSum: 0, proCnt: 0, maxOldest: 0, a60: 0, a90: 0, a180: 0
      };
    }
    var g = groups[bk]; g.orgs++;
    g.docOpen += r.docOpen; g.docPending += r.docPending;
    g.txnOpen += r.txnOpen; g.txnPending += r.txnPending;
    if (r.totalPending > 0) g.pendingOrgs++;
    if (r.avgBkDays !== null) { g.bkSum += r.avgBkDays; g.bkCnt++; }
    if (r.avgProDays !== null) { g.proSum += r.avgProDays; g.proCnt++; }
    if (r.worstOldest !== null) {
      if (r.worstOldest > g.maxOldest) g.maxOldest = r.worstOldest;
      if (r.worstOldest >= 60) g.a60++; if (r.worstOldest >= 90) g.a90++; if (r.worstOldest >= 180) g.a180++;
    }
    if (r.manager !== "Other") g.manager = r.manager;
    if (r.tlName !== "Unknown") g.tlName = r.tlName;
  }

  var headers = ["Manager", "Team Lead", "Bookkeeper", "Orgs",
    "Doc Open", "Doc Pending", "Txn Open", "Txn Pending",
    "Total Open", "Total Pending", "Orgs w/ Pending",
    "Avg BK Response", "Avg Pro Response", "Worst Aging", "Orgs 60d+", "Orgs 90d+", "Orgs 180d+"];
  ws.getRange(1, 1, 1, headers.length).setValues([headers]);
  formatHeaderRow(ws, headers.length);

  var gl = Object.keys(groups).map(function(k) { return groups[k]; });
  gl.sort(function(a, b) { return (b.docPending + b.txnPending) - (a.docPending + a.txnPending); });

  var rows = [];
  for (var i = 0; i < gl.length; i++) {
    var g = gl[i];
    rows.push([g.manager, g.tlName, g.bkName, g.orgs,
      g.docOpen, g.docPending, g.txnOpen, g.txnPending,
      g.docOpen + g.txnOpen,
      g.docPending + g.txnPending, g.pendingOrgs,
      g.bkCnt > 0 ? rd1(g.bkSum / g.bkCnt) : "",
      g.proCnt > 0 ? rd1(g.proSum / g.proCnt) : "",
      g.maxOldest > 0 ? g.maxOldest : "", g.a60, g.a90, g.a180]);
  }

  if (rows.length > 0) {
    ws.getRange(2, 1, rows.length, headers.length).setValues(rows);

    // v5.5.4: Batch coloring — read all backgrounds/fonts once, modify in arrays, write back once.
    // Old per-cell colorPending/colorBkDays/colorAging/colorMgr calls = ~200 API roundtrips per run
    // and were the cause of "Service Spreadsheets timed out" failures at this writer.
    var range = ws.getRange(2, 1, rows.length, headers.length);
    var bgs = range.getBackgrounds();
    var fcs = range.getFontColors();
    var fws = range.getFontWeights();

    for (var i = 0; i < rows.length; i++) {
      // Manager column (col 1, idx 0)
      var mgr = rows[i][0];
      if (mgr === "Judy")       bgs[i][0] = "#D6EAF8";
      else if (mgr === "Karen") bgs[i][0] = "#E8DAEF";

      // Total Pending (col 10, idx 9)
      var pend = rows[i][9];
      if      (pend >= 100) { bgs[i][9] = "#FF9999"; fcs[i][9] = "#9C0006"; fws[i][9] = "bold"; }
      else if (pend >= 50)  { bgs[i][9] = "#FFC7CE"; fcs[i][9] = "#9C0006"; }
      else if (pend >= 20)  { bgs[i][9] = "#FFEB9C"; fcs[i][9] = "#9C6500"; }
      else if (pend === 0)  { bgs[i][9] = "#C6EFCE"; fcs[i][9] = "#006100"; }

      // Avg BK Response (col 12, idx 11)
      var bkD = rows[i][11];
      if (bkD !== "" && bkD !== null) {
        if      (bkD > 14) { bgs[i][11] = "#FFC7CE"; fcs[i][11] = "#9C0006"; }
        else if (bkD > 7)  { bgs[i][11] = "#FFEB9C"; fcs[i][11] = "#9C6500"; }
        else if (bkD <= 5) { bgs[i][11] = "#C6EFCE"; fcs[i][11] = "#006100"; }
      }

      // Worst Aging (col 14, idx 13)
      var aging = rows[i][13];
      if (aging !== "" && aging !== null) {
        if      (aging >= 180) { bgs[i][13] = "#FF9999"; fcs[i][13] = "#9C0006"; fws[i][13] = "bold"; }
        else if (aging >= 90)  { bgs[i][13] = "#FFC7CE"; fcs[i][13] = "#9C0006"; }
        else if (aging >= 60)  { bgs[i][13] = "#FFEB9C"; fcs[i][13] = "#9C6500"; }
      }

      // Orgs 180d+ (col 17, idx 16) — bold red if any
      if (rows[i][16] > 0) { bgs[i][16] = "#FF9999"; fcs[i][16] = "#9C0006"; fws[i][16] = "bold"; }
    }
    range.setBackgrounds(bgs).setFontColors(fcs).setFontWeights(fws);
    formatDataRows(ws, rows.length, headers.length);
  }
  ws.setFrozenRows(1);
  autoResizeColumns(ws, headers.length);
  setColumnWidthsSafe(ws, [{col:2,width:160},{col:3,width:160}]);
}

// ============================================================
// AGING RISK — Enhanced with Comms data
// ============================================================
function writeAgingRisk(ss, records) {
  var ws = getOrCreateSheet(ss, "Aging Risk");
  var atRisk = records.filter(function(r) { return r.worstOldest !== null && r.worstOldest > 0; });
  atRisk.sort(function(a, b) { return b.worstOldest - a.worstOldest; });

  // Check if any record has comms data
  var hasComms = atRisk.some(function(r) { return r.lastContactDate !== null; });

  var headers = ["Risk Level", "Manager", "Team Lead", "Bookkeeper", "Org Name", "Org ID",
    "Doc Open", "Doc Pending", "Doc Oldest", "Txn Open", "Txn Pending", "Txn Oldest",
    "Worst Aging", "Avg BK Response"];

  // Add comms columns (always present so the tab structure is consistent)
  headers.push("Last Contact", "Days Since", "Method", "Contact By", "Total Outreach");

  ws.getRange(1, 1, 1, headers.length).setValues([headers]);
  formatHeaderRow(ws, headers.length);

  var rows = [];
  for (var i = 0; i < atRisk.length; i++) {
    var r = atRisk[i];
    var risk = r.worstOldest >= 180 ? "🔴 CRITICAL" : r.worstOldest >= 90 ? "🟠 HIGH" :
               r.worstOldest >= 60 ? "🟡 ELEVATED" : r.worstOldest >= 30 ? "🔵 MONITOR" : "⚪ LOW";

    var lastContact = "";
    if (r.lastContactDate) {
      lastContact = safeFormatDate(r.lastContactDate);
    }

    rows.push([risk, r.manager, r.tlName, r.bkName, r.name, r.orgId,
      r.docOpen, r.docPending, r.docOldest !== null ? r.docOldest : "",
      r.txnOpen, r.txnPending, r.txnOldest !== null ? r.txnOldest : "",
      r.worstOldest, r.avgBkDays !== null ? rd1(r.avgBkDays) : "",
      lastContact,
      r.daysSinceContact !== null ? r.daysSinceContact : "No Contact",
      resolveMethodLabel(r.lastContactType, r.firstDemoDate, r.lastDemoDate),
      r.lastContactBy ? shortName(r.lastContactBy) : "",
      r.totalActivities]);
  }

  if (rows.length > 0) {
    ws.getRange(2, 1, rows.length, headers.length).setValues(rows);
    formatDataRows(ws, rows.length, headers.length);

    // Batch coloring: read all backgrounds/fonts, modify arrays, write back once
    var range = ws.getRange(2, 1, rows.length, headers.length);
    var bgs = range.getBackgrounds();
    var fcs = range.getFontColors();
    var fws = range.getFontWeights();

    for (var i = 0; i < rows.length; i++) {
      // Risk level coloring (col 0)
      var risk = rows[i][0];
      if (risk.indexOf("CRITICAL") >= 0) { bgs[i][0] = "#FF9999"; fcs[i][0] = "#9C0006"; fws[i][0] = "bold"; }
      else if (risk.indexOf("HIGH") >= 0) { bgs[i][0] = "#FFC7CE"; fcs[i][0] = "#9C0006"; }
      else if (risk.indexOf("ELEVATED") >= 0) { bgs[i][0] = "#FFEB9C"; fcs[i][0] = "#9C6500"; }
      else if (risk.indexOf("MONITOR") >= 0) { bgs[i][0] = "#D6EAF8"; fcs[i][0] = "#1B4F72"; }

      // Pending coloring
      if (rows[i][7] > 0) { bgs[i][7] = "#FFC7CE"; fcs[i][7] = "#9C0006"; }
      if (rows[i][10] > 0) { bgs[i][10] = "#FFC7CE"; fcs[i][10] = "#9C0006"; }

      // Days Since Contact coloring (col 15)
      var daysSince = rows[i][15];
      if (daysSince === "No Contact") { bgs[i][15] = "#FF9999"; fcs[i][15] = "#9C0006"; fws[i][15] = "bold"; }
      else if (typeof daysSince === "number") {
        if (daysSince > 30) { bgs[i][15] = "#FFC7CE"; fcs[i][15] = "#9C0006"; }
        else if (daysSince > 14) { bgs[i][15] = "#FFEB9C"; fcs[i][15] = "#9C6500"; }
        else if (daysSince <= 7) { bgs[i][15] = "#C6EFCE"; fcs[i][15] = "#006100"; }
      }
    }
    range.setBackgrounds(bgs);
    range.setFontColors(fcs);
    range.setFontWeights(fws);
  }
  ws.setFrozenRows(1);
  autoResizeColumns(ws, headers.length);
  setColumnWidthsSafe(ws, [{col:3,width:160},{col:4,width:140},{col:5,width:200},{col:6,width:80}]);
}

// ============================================================
// PENDING BACKLOG
// ============================================================
function writePendingBacklog(ss, records) {
  var ws = getOrCreateSheet(ss, "Pending Backlog");
  var pending = records.filter(function(r) { return r.totalPending > 0; });
  pending.sort(function(a, b) { return b.totalPending - a.totalPending; });

  var headers = ["Manager", "Team Lead", "Bookkeeper", "Org Name", "Org ID",
    "Doc Pending", "Txn Pending", "Total Pending", "Worst Aging", "Avg BK Response"];
  ws.getRange(1, 1, 1, headers.length).setValues([headers]);
  formatHeaderRow(ws, headers.length);

  var rows = [];
  for (var i = 0; i < pending.length; i++) {
    var r = pending[i];
    rows.push([r.manager, r.tlName, r.bkName, r.name, r.orgId,
      r.docPending, r.txnPending, r.totalPending,
      r.worstOldest !== null ? r.worstOldest : "",
      r.avgBkDays !== null ? rd1(r.avgBkDays) : ""]);
  }

  if (rows.length > 0) {
    ws.getRange(2, 1, rows.length, headers.length).setValues(rows);
    for (var i = 0; i < rows.length; i++) {
      var rn = i + 2;
      colorPending(ws, rn, 8, rows[i][7]);
      colorMgr(ws, rn, 1, rows[i][0]);
    }
    formatDataRows(ws, rows.length, headers.length);
  }
  ws.setFrozenRows(1);
  autoResizeColumns(ws, headers.length);
  setColumnWidthsSafe(ws, [{col:2,width:160},{col:3,width:140},{col:4,width:200},{col:5,width:80}]);
}

// ============================================================
// DETACH TAB — Orgs in Detach Pending or Cancel:Detach portfolios
// ============================================================
// These orgs are fully excluded from all main metrics.
// This tab gives managers visibility into wrap-up status only.
function writeDetachTab(ss, detachRecords) {
  var ws = getOrCreateSheet(ss, "Detach");
  ws.getRange(1, 1).setValue("Detach — Pending Cancel & Cancel Detach")
    .setFontSize(16).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2, 1).setValue(
    detachRecords.length + " orgs — excluded from all division metrics, BK Scorecard, and outreach tracking. " +
    "Pending items shown for wrap-up visibility only.")
    .setFontSize(11).setFontFamily("Arial").setFontColor("#555555");

  var headers = ["Manager", "Team Lead", "Bookkeeper", "Org Name", "Org ID",
    "Doc Pending", "Txn Pending", "Total Pending", "Worst Aging",
    "Last Contact", "Days Since", "Method"];
  ws.getRange(4, 1, 1, headers.length).setValues([headers]);
  formatHeaderRow(ws, headers.length, 4);

  var sorted = detachRecords.slice().sort(function(a, b) { return b.totalPending - a.totalPending; });
  var rows = [];
  for (var i = 0; i < sorted.length; i++) {
    var r = sorted[i];
    rows.push([r.manager, r.tlName, r.bkName, r.name, r.orgId,
      r.docPending, r.txnPending, r.totalPending,
      r.worstOldest !== null ? r.worstOldest : "",
      safeFormatDate(r.lastContactDate),
      r.daysSinceContact !== null ? r.daysSinceContact : "No Contact",
      resolveMethodLabel(r.lastContactType, r.firstDemoDate, r.lastDemoDate)]);
  }
  if (rows.length > 0) {
    ws.getRange(5, 1, rows.length, headers.length).setValues(rows);
    setPlainNumberFormat(ws, 5, rows.length, [6,7,8,9]);
    var range = ws.getRange(5, 1, rows.length, headers.length);
    var bgs = range.getBackgrounds();
    var fcs = range.getFontColors();
    var fws = range.getFontWeights();
    for (var i = 0; i < rows.length; i++) {
      // Dim the manager column to signal exclusion
      if (rows[i][0] === "Judy") bgs[i][0] = "#D6EAF8";
      else if (rows[i][0] === "Karen") bgs[i][0] = "#E8DAEF";
      // Total Pending
      var p = rows[i][7];
      if (p >= 50)      { bgs[i][7] = "#FFC7CE"; fcs[i][7] = "#9C0006"; }
      else if (p >= 20) { bgs[i][7] = "#FFEB9C"; fcs[i][7] = "#9C6500"; }
      else if (p === 0) { bgs[i][7] = "#C6EFCE"; fcs[i][7] = "#006100"; }
    }
    range.setBackgrounds(bgs).setFontColors(fcs).setFontWeights(fws);
    formatDataRowsAt(ws, rows.length, headers.length, 5);
  }
  ws.setFrozenRows(4);
  autoResizeColumns(ws, headers.length);
  setColumnWidthsSafe(ws, [{col:2,width:160},{col:4,width:220},{col:5,width:80}]);
}

// ============================================================
// MDS TAB — Maintenance Delivery Support (low-complexity, new Sr. BK assigned)
// ============================================================
// These orgs have had their BK email overridden to the new Sr. BK.
// They are excluded from TL tabs and division metrics.
// TL attribution kept from Data tab for routing context only.
function writeMdsTab(ss, mdsRecords) {
  var ws = getOrCreateSheet(ss, "MDS");
  ws.getRange(1, 1).setValue("Maintenance Delivery Support")
    .setFontSize(16).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2, 1).setValue(
    mdsRecords.length + " orgs transferred to MDS Sr. BK team — excluded from TL tabs and division metrics. " +
    "BK column shows new Sr. BK assignment. Old TL shown for routing context.")
    .setFontSize(11).setFontFamily("Arial").setFontColor("#555555");

  var headers = ["Old TL", "New Sr. BK", "Org Name", "Org ID",
    "Doc Open", "Doc Pending", "Txn Open", "Txn Pending",
    "Total Open", "Total Pending", "Worst Aging", "Avg BK Response",
    "Last Contact", "Days Since"];
  ws.getRange(4, 1, 1, headers.length).setValues([headers]);
  formatHeaderRow(ws, headers.length, 4);

  var sorted = mdsRecords.slice().sort(function(a, b) { return b.totalPending - a.totalPending; });
  var rows = [];
  for (var i = 0; i < sorted.length; i++) {
    var r = sorted[i];
    rows.push([r.tlName, r.bkName, r.name, r.orgId,
      r.docOpen, r.docPending, r.txnOpen, r.txnPending,
      r.totalOpen, r.totalPending,
      r.worstOldest !== null ? r.worstOldest : "",
      r.avgBkDays !== null ? rd1(r.avgBkDays) : "",
      safeFormatDate(r.lastContactDate),
      r.daysSinceContact !== null ? r.daysSinceContact : "No Contact"]);
  }
  if (rows.length > 0) {
    ws.getRange(5, 1, rows.length, headers.length).setValues(rows);
    setPlainNumberFormat(ws, 5, rows.length, [5,6,7,8,9,10,11,12]);
    var range = ws.getRange(5, 1, rows.length, headers.length);
    var bgs = range.getBackgrounds();
    var fcs = range.getFontColors();
    var fws = range.getFontWeights();
    for (var i = 0; i < rows.length; i++) {
      // Total Open (index 8) — light blue
      if (rows[i][8] > 0) { bgs[i][8] = "#D6EAF8"; fcs[i][8] = "#1B4F72"; }
      // Total Pending (index 9)
      var p = rows[i][9];
      if (p >= 100)     { bgs[i][9] = "#FF9999"; fcs[i][9] = "#9C0006"; fws[i][9] = "bold"; }
      else if (p >= 50) { bgs[i][9] = "#FFC7CE"; fcs[i][9] = "#9C0006"; }
      else if (p >= 20) { bgs[i][9] = "#FFEB9C"; fcs[i][9] = "#9C6500"; }
      else if (p === 0) { bgs[i][9] = "#C6EFCE"; fcs[i][9] = "#006100"; }
    }
    range.setBackgrounds(bgs).setFontColors(fcs).setFontWeights(fws);
    formatDataRowsAt(ws, rows.length, headers.length, 5);
  }
  ws.setFrozenRows(4);
  autoResizeColumns(ws, headers.length);
  setColumnWidthsSafe(ws, [{col:1,width:160},{col:2,width:150},{col:3,width:220},{col:4,width:80}]);
}

// ============================================================
// SR. BK SCORECARD — Global view across all teams (v5.4)
// ============================================================
// Section 1: Summary — one row per Sr. BK with totals + monthly flag
// Section 2: Org Detail — grouped by Sr. BK with sub-header for each,
//            sorted worst pending first within each group
// ============================================================
function writeSrBkScorecard(ss, mdsRecords) {
  if (!mdsRecords || mdsRecords.length === 0) return;

  var ws = getOrCreateSheet(ss, "Sr. BK Scorecard");
  ws.getRange(1, 1).setValue("Sr. BK Scorecard — MDS Delivery Team")
    .setFontSize(16).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2, 1).setValue(
    "Sr. BKs handle pending item resolution on MDS orgs across all TLs. " +
    "🔴 = avg BK response > " + MDS_RESPONSE_FLAG_DAYS + " days (not updating monthly).")
    .setFontSize(11).setFontFamily("Arial").setFontColor("#555555");

  // --- Aggregate by Sr. BK ---
  var bkGroups = {};
  var bkOrgLists = {};  // bkEmail → sorted array of org records
  for (var i = 0; i < mdsRecords.length; i++) {
    var r = mdsRecords[i];
    var bk = r.bkEmail || "(unassigned)";
    if (!bkGroups[bk]) {
      bkGroups[bk] = {
        bkName: r.bkName || shortName(bk), bkEmail: bk,
        orgs: 0, totalPending: 0, orgsWithPending: 0,
        bkSum: 0, bkCnt: 0, maxOldest: 0, a90: 0, a180: 0, tls: {}
      };
      bkOrgLists[bk] = [];
    }
    var g = bkGroups[bk];
    g.orgs++;
    g.totalPending += r.totalPending;
    if (r.totalPending > 0) g.orgsWithPending++;
    if (r.avgBkDays !== null) { g.bkSum += r.avgBkDays; g.bkCnt++; }
    if (r.worstOldest !== null) {
      if (r.worstOldest > g.maxOldest) g.maxOldest = r.worstOldest;
      if (r.worstOldest >= 90)  g.a90++;
      if (r.worstOldest >= 180) g.a180++;
    }
    if (r.tlName && r.tlName !== "Unknown") g.tls[r.tlName] = true;
    bkOrgLists[bk].push(r);
  }

  // Sort Sr. BKs by pending desc
  var gl = Object.keys(bkGroups).map(function(k) { return bkGroups[k]; });
  gl.sort(function(a, b) { return b.totalPending - a.totalPending; });

  // ============================================================
  // SECTION 1: SUMMARY
  // ============================================================
  ws.getRange(4, 1).setValue("① Summary — Sr. BK Totals")
    .setFontSize(13).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");

  var sumH = ["Sr. BK", "Total Orgs", "Total Pending", "Orgs w/ Pending",
    "Avg BK Response (d)", "Worst Aging", "Orgs 90d+", "Orgs 180d+",
    "Teams Served", "📋 Monthly Flag"];
  ws.getRange(5, 1, 1, sumH.length).setValues([sumH]);
  formatHeaderRow(ws, sumH.length, 5);

  var sumRows = [];
  for (var i = 0; i < gl.length; i++) {
    var g = gl[i];
    var avgBk = g.bkCnt > 0 ? rd1(g.bkSum / g.bkCnt) : null;
    var flag = (avgBk !== null && avgBk > MDS_RESPONSE_FLAG_DAYS) ?
      "🔴 Not updating (" + avgBk + "d avg)" : "✅ OK";
    sumRows.push([g.bkName, g.orgs, g.totalPending, g.orgsWithPending,
      avgBk !== null ? avgBk : "",
      g.maxOldest > 0 ? g.maxOldest : "",
      g.a90, g.a180,
      Object.keys(g.tls).sort().join(", "),
      flag]);
  }

  if (sumRows.length > 0) {
    ws.getRange(6, 1, sumRows.length, sumH.length).setValues(sumRows);
    setPlainNumberFormat(ws, 6, sumRows.length, [2,3,4,5,6,7,8]);
    var sumRange = ws.getRange(6, 1, sumRows.length, sumH.length);
    var sBgs = sumRange.getBackgrounds(), sFcs = sumRange.getFontColors(), sFws = sumRange.getFontWeights();
    for (var i = 0; i < sumRows.length; i++) {
      var p = sumRows[i][2];
      if (p >= 100)     { sBgs[i][2] = "#FF9999"; sFcs[i][2] = "#9C0006"; sFws[i][2] = "bold"; }
      else if (p >= 50) { sBgs[i][2] = "#FFC7CE"; sFcs[i][2] = "#9C0006"; }
      else if (p >= 20) { sBgs[i][2] = "#FFEB9C"; sFcs[i][2] = "#9C6500"; }
      else if (p === 0) { sBgs[i][2] = "#C6EFCE"; sFcs[i][2] = "#006100"; }
      var br = sumRows[i][4];
      if (br !== "" && br > MDS_RESPONSE_FLAG_DAYS) { sBgs[i][4] = "#FF9999"; sFcs[i][4] = "#9C0006"; sFws[i][4] = "bold"; }
      else if (br !== "" && br > 14) { sBgs[i][4] = "#FFC7CE"; sFcs[i][4] = "#9C0006"; }
      else if (br !== "" && br <= 7) { sBgs[i][4] = "#C6EFCE"; sFcs[i][4] = "#006100"; }
      if (sumRows[i][7] > 0) { sBgs[i][7] = "#FF9999"; sFcs[i][7] = "#9C0006"; sFws[i][7] = "bold"; }
      var fl = sumRows[i][9];
      if (fl.indexOf("🔴") >= 0) { sBgs[i][9] = "#FF9999"; sFcs[i][9] = "#9C0006"; sFws[i][9] = "bold"; }
      else { sBgs[i][9] = "#C6EFCE"; sFcs[i][9] = "#006100"; }
    }
    sumRange.setBackgrounds(sBgs).setFontColors(sFcs).setFontWeights(sFws);
    formatDataRowsAt(ws, sumRows.length, sumH.length, 6);
  }

  // ============================================================
  // SECTION 2: ORG DETAIL — grouped by Sr. BK
  // ============================================================
  var detailStart = 6 + sumRows.length + 3;
  ws.getRange(detailStart - 1, 1).setValue("② Org Detail — Grouped by Sr. BK")
    .setFontSize(13).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");

  var detH = ["Sr. BK", "Team Lead", "Org Name", "Org ID", "Pro Email",
    "Total Pending", "Worst Aging", "Avg BK Response (d)", "Monthly Flag",
    "Last Contact (TL)", "Days Since"];
  var currentRow = detailStart;

  for (var gi = 0; gi < gl.length; gi++) {
    var g = gl[gi];
    var avgBk = g.bkCnt > 0 ? rd1(g.bkSum / g.bkCnt) : null;
    var flag = (avgBk !== null && avgBk > MDS_RESPONSE_FLAG_DAYS) ?
      "🔴 Not updating (" + avgBk + "d avg)" : "✅ OK";

    // Sub-header for this Sr. BK
    var subHeader = g.bkName + " — " + g.orgs + " orgs | " +
      g.totalPending + " pending" +
      (avgBk !== null ? " | avg response: " + avgBk + "d" : "") +
      "   " + flag;
    ws.getRange(currentRow, 1).setValue(subHeader)
      .setFontSize(11).setFontWeight("bold").setFontFamily("Arial")
      .setFontColor(avgBk !== null && avgBk > MDS_RESPONSE_FLAG_DAYS ? "#9C0006" : "#0A2443")
      .setBackground(avgBk !== null && avgBk > MDS_RESPONSE_FLAG_DAYS ? "#FFC7CE" : "#E8DAEF");
    ws.getRange(currentRow, 1, 1, detH.length).merge()
      .setHorizontalAlignment("left");
    currentRow++;

    // Column headers
    ws.getRange(currentRow, 1, 1, detH.length).setValues([detH]);
    formatHeaderRow(ws, detH.length, currentRow);
    currentRow++;

    // Sort orgs within group: pending desc, then aging desc
    var orgList = bkOrgLists[g.bkEmail].slice();
    orgList.sort(function(a, b) {
      if (b.totalPending !== a.totalPending) return b.totalPending - a.totalPending;
      return (b.worstOldest || 0) - (a.worstOldest || 0);
    });

    var orgRows = [];
    for (var oi = 0; oi < orgList.length; oi++) {
      var r = orgList[oi];
      var orgAvgBk = r.avgBkDays !== null ? rd1(r.avgBkDays) : null;
      var orgFlag = (orgAvgBk !== null && orgAvgBk > MDS_RESPONSE_FLAG_DAYS) ?
        "🔴 (" + orgAvgBk + "d)" : (orgAvgBk !== null ? "✅" : "—");
      orgRows.push([g.bkName, r.tlName, r.name, r.orgId, r.proEmail || "",
        r.totalPending,
        r.worstOldest !== null ? r.worstOldest : "",
        orgAvgBk !== null ? orgAvgBk : "",
        orgFlag,
        safeFormatDate(r.lastContactDate),
        r.daysSinceContact !== null ? r.daysSinceContact : "No Contact"]);
    }

    if (orgRows.length > 0) {
      ws.getRange(currentRow, 1, orgRows.length, detH.length).setValues(orgRows);
      setPlainNumberFormat(ws, currentRow, orgRows.length, [6,7,8]);

      var orgRange = ws.getRange(currentRow, 1, orgRows.length, detH.length);
      var oBgs = orgRange.getBackgrounds(), oFcs = orgRange.getFontColors(), oFws = orgRange.getFontWeights();
      for (var oi = 0; oi < orgRows.length; oi++) {
        oBgs[oi][0] = "#F5EEF8";  // Sr. BK col tint
        var p = orgRows[oi][5];
        if (p >= 100)     { oBgs[oi][5] = "#FF9999"; oFcs[oi][5] = "#9C0006"; oFws[oi][5] = "bold"; }
        else if (p >= 50) { oBgs[oi][5] = "#FFC7CE"; oFcs[oi][5] = "#9C0006"; }
        else if (p >= 20) { oBgs[oi][5] = "#FFEB9C"; oFcs[oi][5] = "#9C6500"; }
        else if (p === 0) { oBgs[oi][5] = "#C6EFCE"; oFcs[oi][5] = "#006100"; }
        var obr = orgRows[oi][7];
        if (obr !== "" && obr > MDS_RESPONSE_FLAG_DAYS) { oBgs[oi][7] = "#FF9999"; oFcs[oi][7] = "#9C0006"; oFws[oi][7] = "bold"; }
        var ofl = orgRows[oi][8];
        if (ofl.indexOf("🔴") >= 0) { oBgs[oi][8] = "#FF9999"; oFcs[oi][8] = "#9C0006"; oFws[oi][8] = "bold"; }
        else if (ofl.indexOf("✅") >= 0) { oBgs[oi][8] = "#C6EFCE"; oFcs[oi][8] = "#006100"; }
        var ods = orgRows[oi][10];
        if (ods === "No Contact") { oBgs[oi][10] = "#FF9999"; oFcs[oi][10] = "#9C0006"; oFws[oi][10] = "bold"; }
        else if (typeof ods === "number" && ods > 30) { oBgs[oi][10] = "#FFC7CE"; oFcs[oi][10] = "#9C0006"; }
      }
      orgRange.setBackgrounds(oBgs).setFontColors(oFcs).setFontWeights(oFws);
      formatDataRowsAt(ws, orgRows.length, detH.length, currentRow);
      currentRow += orgRows.length;
    }
    currentRow += 2;  // gap between Sr. BK groups
  }

  ws.setFrozenRows(4);
  setColumnWidthsSafe(ws, [
    {col:1,width:150},{col:2,width:150},{col:3,width:220},{col:4,width:80},
    {col:5,width:200},{col:9,width:180},{col:10,width:200}
  ]);
}

// ============================================================
// DEMO OUTCOMES TAB — Per-TL month-over-month demo performance
// ============================================================
// One section per BA team lead, all months available.
// Source: Demos All Time tab only (not Onboarding/Intro).
// Columns: Attended | Missed | Cancelled | Re-Sched | Booked |
//          Total | Show-Up% | Time (h) | Wasted Admin (h)
// Show-Up % = Attended ÷ (Attended + Missed + Cancelled)
// Time model: Attended=38 min, Non-show=10 min, Booked=5 min
// ============================================================
function writeDemoOutcomesTab(ss, commsData) {
  var ws = getOrCreateSheet(ss, "Demo Outcomes");
  var tz = Session.getScriptTimeZone();

  var DEMO_ATT_MINS  = 30;   // v5.5 Judy update Apr 29: ~30 min per Zoom demo (was 45)
  var DEMO_MISS_MINS = 10;   // v5.5 Judy update Apr 29: ~10 min for no-show handling (was 15)
  var DEMO_BK_MINS   = 5;

  var byTLMonth = (commsData && commsData.demoOutcomesByTLMonth) || {};

  var allMonths = {};
  for (var email in byTLMonth) {
    for (var mk in byTLMonth[email]) allMonths[mk] = true;
  }
  var monthList = Object.keys(allMonths).sort();

  if (monthList.length === 0) {
    ws.getRange(1, 1).setValue("No demo data — ensure Demos All Time tab is populated.")
      .setFontSize(11).setFontFamily("Arial").setFontColor("#888888");
    return;
  }

  var monthLabels = [];
  for (var m = 0; m < monthList.length; m++) {
    try {
      var d = new Date(monthList[m] + "-15T12:00:00");
      monthLabels.push(Utilities.formatDate(d, tz, "MMM yyyy"));
    } catch(e) { monthLabels.push(monthList[m]); }
  }

  ws.getRange(1, 1).setValue("Demo Outcomes — Month over Month by Team Lead")
    .setFontSize(16).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2, 1).setValue(
    "Source: Demos All Time (Salesforce) only — Onboarding/Intro meetings not included.  " +
    "Show-Up % = Attended ÷ (Attended + Missed + Cancelled).  " +
    "Time: Attended = " + DEMO_ATT_MINS + " min  |  Missed/Cancelled/Re-Sched = " + DEMO_MISS_MINS + " min  |  Booked (upcoming) = " + DEMO_BK_MINS + " min.")
    .setFontSize(9).setFontFamily("Arial").setFontColor("#555555");

  var currentRow = 4;
  var colH = ["Month", "Attended", "Missed", "Cancelled", "Re-Sched", "Booked",
              "Total", "Show-Up %", "Time (h)", "Wasted Admin (h)"];
  var NC = colH.length;

  // BA TLs in team order
  var baList = ALL_TEAM.filter(function(t) {
    return t.role === "BA";
  });
  baList.sort(function(a, b) {
    var ma = TL_INFO[a.email] ? TL_INFO[a.email].manager : "Z";
    var mb = TL_INFO[b.email] ? TL_INFO[b.email].manager : "Z";
    if (ma !== mb) return ma < mb ? -1 : 1;
    return a.name < b.name ? -1 : 1;
  });

  for (var ti = 0; ti < baList.length; ti++) {
    var t = baList[ti];
    var info = TL_INFO[t.email] || {};
    var mgr = info.manager || getManager(t.email);
    var tlType = isSoloBA(t.email) ? "Solo BA" : "Paired BA";
    var tlData = byTLMonth[t.email] || {};
    var mgrColor = mgr === "Judy" ? "#1B4F72" : "#4A235A";
    var mgrTint  = mgr === "Judy" ? "#EBF5FB"  : "#F5EEF8";

    // TL header
    var hdrRange = ws.getRange(currentRow, 1, 1, NC);
    hdrRange.merge();
    hdrRange.setValue((info.name || shortName(t.email)) + "   (" + mgr + "'s Team — " + tlType + ")")
      .setFontSize(13).setFontWeight("bold").setFontFamily("Arial")
      .setFontColor("#FFFFFF").setBackground(mgrColor);
    currentRow++;

    // Column headers
    ws.getRange(currentRow, 1, 1, NC).setValues([colH]);
    formatHeaderRow(ws, NC, currentRow);
    currentRow++;

    // Data rows — one per month, skip empty months
    var dataRows = [];
    var totAtt=0, totMis=0, totCan=0, totRes=0, totBk=0;

    for (var m = 0; m < monthList.length; m++) {
      var mk = monthList[m];
      var mo = tlData[mk] || null;
      if (!mo) continue;
      var att = mo.attended||0, mis=mo.missed||0, can=mo.cancelled||0;
      var res = mo.rescheduled||0, bk=mo.booked||0;
      var tot = att+mis+can+res+bk;
      if (tot === 0) continue;

      var closed = att+mis+can;
      var showUp = closed > 0 ? rd1(att/closed*100)+"%" : "—";
      var timeMins = att*DEMO_ATT_MINS + (mis+can+res)*DEMO_MISS_MINS + bk*DEMO_BK_MINS;
      var wastedMins = (mis+can+res)*DEMO_MISS_MINS;

      totAtt+=att; totMis+=mis; totCan+=can; totRes+=res; totBk+=bk;
      dataRows.push([monthLabels[m], att, mis, can, res, bk, tot,
        showUp, rd1(timeMins/60), rd1(wastedMins/60)]);
    }

    if (dataRows.length > 0) {
      ws.getRange(currentRow, 1, dataRows.length, NC).setValues(dataRows);
      setPlainNumberFormat(ws, currentRow, dataRows.length, [2,3,4,5,6,7]);

      var dr = ws.getRange(currentRow, 1, dataRows.length, NC);
      var dB=dr.getBackgrounds(), dF=dr.getFontColors(), dW=dr.getFontWeights();
      for (var i = 0; i < dataRows.length; i++) {
        dB[i][0] = mgrTint;
        if ((dataRows[i][1]||0)>0)   { dB[i][1]="#C6EFCE"; dF[i][1]="#006100"; }
        if ((dataRows[i][2]||0)>0)   { dB[i][2]="#FFC7CE"; dF[i][2]="#9C0006"; }
        if ((dataRows[i][3]||0)>0)   { dB[i][3]="#FFC7CE"; dF[i][3]="#9C0006"; }
        if ((dataRows[i][4]||0)>0)   { dB[i][4]="#FFEB9C"; dF[i][4]="#9C6500"; }
        if ((dataRows[i][5]||0)>0)   { dB[i][5]="#D6EAF8"; dF[i][5]="#1B4F72"; }
        var sv = parseFloat(dataRows[i][7]);
        if (!isNaN(sv)) {
          if (sv>=70)      { dB[i][7]="#C6EFCE"; dF[i][7]="#006100"; dW[i][7]="bold"; }
          else if (sv>=50) { dB[i][7]="#FFEB9C"; dF[i][7]="#9C6500"; }
          else             { dB[i][7]="#FFC7CE"; dF[i][7]="#9C0006"; dW[i][7]="bold"; }
        }
        var wa = parseFloat(dataRows[i][9])||0;
        if (wa>=5)      { dB[i][9]="#FFC7CE"; dF[i][9]="#9C0006"; dW[i][9]="bold"; }
        else if (wa>=2) { dB[i][9]="#FFEB9C"; dF[i][9]="#9C6500"; }
        if (i%2===1) {
          for (var c=0;c<NC;c++) {
            if (dB[i][c]==="#ffffff"||dB[i][c]==="white") dB[i][c]="#F8F9FA";
          }
        }
      }
      dr.setBackgrounds(dB).setFontColors(dF).setFontWeights(dW);
      formatDataRowsAt(ws, dataRows.length, NC, currentRow);
      currentRow += dataRows.length;
    } else {
      ws.getRange(currentRow, 1).setValue("No demo activity recorded.")
        .setFontSize(10).setFontFamily("Arial").setFontColor("#888888").setFontStyle("italic");
      currentRow++;
    }

    // All-time totals row for this TL
    var totClosed = totAtt+totMis+totCan;
    var totShowUp = totClosed > 0 ? rd1(totAtt/totClosed*100)+"%" : "—";
    var totTimeMins = totAtt*DEMO_ATT_MINS+(totMis+totCan+totRes)*DEMO_MISS_MINS+totBk*DEMO_BK_MINS;
    var totWastedMins = (totMis+totCan+totRes)*DEMO_MISS_MINS;
    var totVals = ["ALL TIME TOTAL", totAtt, totMis, totCan, totRes, totBk,
      totAtt+totMis+totCan+totRes+totBk,
      totShowUp, rd1(totTimeMins/60), rd1(totWastedMins/60)];
    ws.getRange(currentRow, 1, 1, NC).setValues([totVals]);
    ws.getRange(currentRow, 1, 1, NC)
      .setBackground("#0A2443").setFontColor("#FFFFFF")
      .setFontWeight("bold").setFontFamily("Arial").setFontSize(11);
    // Re-color the show-up % cell in the totals row so it stands out
    var sv2 = parseFloat(totVals[7]);
    if (!isNaN(sv2)) {
      var totSUCell = ws.getRange(currentRow, 8);
      if (sv2>=70)      { totSUCell.setBackground("#C6EFCE").setFontColor("#006100"); }
      else if (sv2>=50) { totSUCell.setBackground("#FFEB9C").setFontColor("#9C6500"); }
      else              { totSUCell.setBackground("#FFC7CE").setFontColor("#9C0006"); }
      totSUCell.setFontWeight("bold");
    }
    currentRow += 2;  // blank gap between TLs
  }

  ws.setFrozenRows(3);
  ws.setColumnWidth(1, 100);   // Month
  ws.setColumnWidth(2, 80);    // Attended
  ws.setColumnWidth(3, 70);    // Missed
  ws.setColumnWidth(4, 80);    // Cancelled
  ws.setColumnWidth(5, 75);    // Re-Sched
  ws.setColumnWidth(6, 70);    // Booked
  ws.setColumnWidth(7, 65);    // Total
  ws.setColumnWidth(8, 90);    // Show-Up %
  ws.setColumnWidth(9, 80);    // Time (h)
  ws.setColumnWidth(10, 130);  // Wasted Admin (h)
}

// ============================================================
// TL OUTREACH TAB
// ============================================================
function writeTLOutreach(ss, commsData, records) {
  var ws = getOrCreateSheet(ss, "TL Outreach");

  // Summary header
  ws.getRange(1, 1).setValue("TL Outreach Activity Summary").setFontSize(14).setFontWeight("bold").setFontFamily("Arial");
  ws.getRange(2, 1).setValue("Salesforce activity by team lead — all time from Comms tab").setFontSize(11).setFontFamily("Arial").setFontColor("#555555");

  // --- Section 1: Per-TL Summary ---
  var headers1 = ["Manager", "Team Lead", "Role",
    "Total Activities", "Last 7 Days", "Last 30 Days", "Last 90 Days", "90+ Days",
    "Orgs Contacted", "Last Activity",
    "Calls", "Emails", "Texts", "Chats", "Intro", "Demo", "Other"];
  ws.getRange(4, 1, 1, headers1.length).setValues([headers1]);
  formatHeaderRow(ws, headers1.length, 4);

  var rows1 = [];
  for (var i = 0; i < OUTREACH_TLS.length; i++) {
    var tlEmail = OUTREACH_TLS[i];
    var info = TL_INFO[tlEmail] || {};
    var td = commsData.byTL[tlEmail];
    var manager = info.manager || getManager(tlEmail);
    var role = info.role || "";

    // PMs don't do direct pro outreach — exclude from summary to avoid noise
    if (info.role === "PM") continue;

    if (td) {
      var lastAct = safeFormatDate(td.lastDate);
      // v5.5 fix: use _total family keys (Call_total, Email_total, SMS_total) populated by
      // addActivity. Plain "Call"/"Email"/"Text" keys were never written — they're family
      // names, while addActivity stores subtypes (Call_Connected, Email_Bulk, SMS_Outbound).
      var callTotal  = td.byType["Call_total"]  || 0;
      var emailTotal = td.byType["Email_total"] || 0;
      var smsTotal   = td.byType["SMS_total"]   || 0;
      var chatTotal  = td.byType["Chat"]        || 0;
      var introTotal = td.byType["Intro"]       || 0;
      var demoTotal  = td.byType["Demo"]        || 0;
      var otherTotal = td.totalCount - callTotal - emailTotal - smsTotal - chatTotal - introTotal - demoTotal;
      if (otherTotal < 0) otherTotal = 0;
      rows1.push([
        manager, info.name || shortName(tlEmail), role,
        td.totalCount, td.last7, td.last30, td.last90, td.over90,
        Object.keys(td.orgsContacted).length, lastAct,
        callTotal, emailTotal, smsTotal,
        chatTotal, introTotal, demoTotal,
        otherTotal
      ]);
    } else {
      rows1.push([
        manager, info.name || shortName(tlEmail), role,
        0, 0, 0, 0, 0, 0, "No Activity",
        0, 0, 0, 0, 0, 0, 0
      ]);
    }
  }

  // Sort: worst first (least recent activity at top)
  rows1.sort(function(a, b) { return a[3] - b[3]; });

  if (rows1.length > 0) {
    ws.getRange(5, 1, rows1.length, headers1.length).setValues(rows1);
    for (var i = 0; i < rows1.length; i++) {
      var rn = i + 5;
      colorMgr(ws, rn, 1, rows1[i][0]);
      // Highlight zero recent activity
      if (rows1[i][4] === 0 && rows1[i][5] === 0) {
        ws.getRange(rn, 4, 1, 1).setBackground("#FFC7CE").setFontColor("#9C0006");
      }
      if (rows1[i][9] === "No Activity") {
        ws.getRange(rn, 10).setBackground("#FF9999").setFontColor("#9C0006").setFontWeight("bold");
      }
    }
    formatDataRowsAt(ws, rows1.length, headers1.length, 5);
  }

  // --- Section 2: Type × Time Breakdown per TL ---
  var breakdownStart = 5 + rows1.length + 2;
  ws.getRange(breakdownStart - 1, 1).setValue("Activity Breakdown by Type & Time Period")
    .setFontSize(12).setFontWeight("bold").setFontFamily("Arial");

  var types = ["Call", "Email", "Text", "Chat", "Intro", "Demo", "Other"];
  var buckets = ["7", "30", "90", "90+"];
  var bucketLabels = ["Last 7d", "Last 30d", "Last 90d", "90+ Days", "Total"];

  // Build one combined table: rows = TLs, grouped columns = type × bucket
  var bkdHeaders = ["Manager", "Team Lead"];
  for (var ti = 0; ti < types.length; ti++) {
    for (var bi = 0; bi < bucketLabels.length; bi++) {
      bkdHeaders.push(types[ti] + " " + bucketLabels[bi]);
    }
  }
  ws.getRange(breakdownStart, 1, 1, bkdHeaders.length).setValues([bkdHeaders]);
  formatHeaderRow(ws, bkdHeaders.length, breakdownStart);

  // Build rows sorted same as summary (least activity first)
  // v5.5 fix: byTypeBucket stores keys like "Call_Connected|7", "Email_Bulk|7" (subtypes),
  // but this table is built around family names ("Call", "Email", "Text").
  // Map each family to all its subtypes and sum across them.
  var TYPE_TO_SUBTYPES = {
    "Call":  ["Call_Connected", "Call_Voicemail", "Call_NoAnswer", "Call"],
    "Email": ["Email_Bulk", "Email_Individual", "Email_Reply", "Email"],
    "Text":  ["SMS_Outbound", "SMS_Inbound", "Text"],
    "Chat":  ["Chat"],
    "Intro": ["Intro"],
    "Demo":  ["Demo"],
    "Other": ["Other"]
  };
  var bkdTLs = [];
  for (var i = 0; i < OUTREACH_TLS.length; i++) {
    var tlEmail = OUTREACH_TLS[i];
    var info = TL_INFO[tlEmail] || {};
    var td = commsData.byTL[tlEmail];
    var row = [info.manager || getManager(tlEmail), info.name || shortName(tlEmail)];

    for (var ti = 0; ti < types.length; ti++) {
      var type = types[ti];
      var subtypes = TYPE_TO_SUBTYPES[type] || [type];
      var typeTotal = 0;
      for (var bi = 0; bi < buckets.length; bi++) {
        var val = 0;
        if (td && td.byTypeBucket) {
          // Sum across all subtypes for this family + bucket
          for (var si = 0; si < subtypes.length; si++) {
            val += td.byTypeBucket[subtypes[si] + "|" + buckets[bi]] || 0;
          }
        }
        row.push(val);
        typeTotal += val;
      }
      row.push(typeTotal);  // Total column for this type
    }
    bkdTLs.push(row);
  }

  // Sort same as summary
  bkdTLs.sort(function(a, b) {
    var aTotal = 0, bTotal = 0;
    for (var c = 2; c < a.length; c++) aTotal += a[c];
    for (var c = 2; c < b.length; c++) bTotal += b[c];
    return aTotal - bTotal;
  });

  if (bkdTLs.length > 0) {
    ws.getRange(breakdownStart + 1, 1, bkdTLs.length, bkdHeaders.length).setValues(bkdTLs);

    // Color manager column and zero-highlight
    var bkdRange = ws.getRange(breakdownStart + 1, 1, bkdTLs.length, bkdHeaders.length);
    var bBgs = bkdRange.getBackgrounds();
    var bFcs = bkdRange.getFontColors();
    for (var i = 0; i < bkdTLs.length; i++) {
      if (bkdTLs[i][0] === "Judy") bBgs[i][0] = "#D6EAF8";
      else if (bkdTLs[i][0] === "Karen") bBgs[i][0] = "#E8DAEF";
      // Highlight type totals that are zero
      for (var ti = 0; ti < types.length; ti++) {
        var totalCol = 2 + (ti * 5) + 4;  // The "Total" column for each type
        if (bkdTLs[i][totalCol] === 0) {
          bBgs[i][totalCol] = "#FFC7CE"; bFcs[i][totalCol] = "#9C0006";
        }
      }
    }
    bkdRange.setBackgrounds(bBgs).setFontColors(bFcs);
    formatDataRowsAt(ws, bkdTLs.length, bkdHeaders.length, breakdownStart + 1);

    // Add colored sub-headers for each type group — override white font from formatHeaderRow
    for (var ti = 0; ti < types.length; ti++) {
      var startCol = 3 + (ti * 5);  // 1-indexed
      var endCol = startCol + 4;
      var headerRange = ws.getRange(breakdownStart, startCol, 1, 5);
      var typeColors = {
        "Call": "#D6EAF8", "Email": "#D5F5E3", "Text": "#FCF3CF",
        "Chat": "#FADBD8", "Intro": "#EAD1DC", "Demo": "#E8DAEF", "Other": "#F2F3F4"
      };
      var typeFontColors = {
        "Call": "#1B4F72", "Email": "#145A32", "Text": "#7D6608",
        "Chat": "#78281F", "Intro": "#4A235A", "Demo": "#4A235A", "Other": "#333333"
      };
      headerRange.setBackground(typeColors[types[ti]] || "#F2F3F4");
      headerRange.setFontColor(typeFontColors[types[ti]] || "#333333");
    }
  }

  // --- Section 3: Orgs with No Outreach (that have aging requests) ---
  var noContactStart = breakdownStart + bkdTLs.length + 3;
  ws.getRange(noContactStart - 1, 1).setValue("Aging Orgs with No Recorded Outreach")
    .setFontSize(12).setFontWeight("bold").setFontFamily("Arial");

  var noContactOrgs = records.filter(function(r) {
    return r.worstOldest !== null && r.worstOldest > 0 && r.totalActivities === 0;
  });
  noContactOrgs.sort(function(a, b) { return b.worstOldest - a.worstOldest; });

  var headers2 = ["Manager", "Team Lead", "Bookkeeper", "Org Name", "Org ID",
    "Worst Aging", "Total Pending", "Risk Level"];
  ws.getRange(noContactStart, 1, 1, headers2.length).setValues([headers2]);
  formatHeaderRow(ws, headers2.length, noContactStart);

  var rows2 = [];
  for (var i = 0; i < noContactOrgs.length; i++) {
    var r = noContactOrgs[i];
    var risk = r.worstOldest >= 180 ? "🔴 CRITICAL" : r.worstOldest >= 90 ? "🟠 HIGH" :
               r.worstOldest >= 60 ? "🟡 ELEVATED" : r.worstOldest >= 30 ? "🔵 MONITOR" : "⚪ LOW";
    rows2.push([r.manager, r.tlName, r.bkName, r.name, r.orgId,
      r.worstOldest, r.totalPending, risk]);
  }

  if (rows2.length > 0) {
    ws.getRange(noContactStart + 1, 1, rows2.length, headers2.length).setValues(rows2);
    for (var i = 0; i < rows2.length; i++) {
      var rn = noContactStart + 1 + i;
      colorMgr(ws, rn, 1, rows2[i][0]);
      colorAging(ws, rn, 6, rows2[i][5]);
    }
    formatDataRowsAt(ws, rows2.length, headers2.length, noContactStart + 1);
  }

  // --- Section 4: Demo & Intro Meeting Outcomes ---
  var outcomeStart = noContactStart + rows2.length + 3;
  ws.getRange(outcomeStart - 1, 1).setValue("Demo & Intro Meeting Outcomes — Booked / Attended / Cancelled / Missed")
    .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(outcomeStart - 1, 1).setFontColor("#0A2443");

  var demoOut  = commsData.demoOutcomes  || {};
  var introOut = commsData.introOutcomes || {};

  var ocH = ["Manager", "Team Lead", "Role",
    // Intro / first meeting (from Onboarding tab)
    "Intro: Attended", "Intro: Booked", "Intro: Re-Sched", "Intro: Missed", "Intro: Cancelled", "Intro Total", "Intro Show-Up %",
    // Follow-on demos (from Demos All Time tab)
    "Demo: Attended", "Demo: Booked", "Demo: Re-Sched", "Demo: Missed", "Demo: Cancelled", "Demo Total", "Demo Show-Up %",
    // Combined
    "Combined Show-Up %"];
  ws.getRange(outcomeStart, 1, 1, ocH.length).setValues([ocH]);
  formatHeaderRow(ws, ocH.length, outcomeStart);
  // Color header groups
  var hocR = ws.getRange(outcomeStart, 1, 1, ocH.length);
  var hocB = hocR.getBackgrounds();
  for (var c = 3; c <= 9;  c++) hocB[0][c] = "#2E4057";   // Intro = dark teal
  for (var c = 10; c <= 16; c++) hocB[0][c] = "#0A2443";  // Demo = dark blue
  hocB[0][17] = "#145A32";                                  // Combined = dark green
  hocR.setBackgrounds(hocB);

  var ocRows = [];
  for (var i = 0; i < ALL_TEAM.length; i++) {
    var t = ALL_TEAM[i];
    var info = TL_INFO[t.email] || {};
    var mgr = info.manager || getManager(t.email);
    var io = introOut[t.email] || { attended:0, booked:0, rescheduled:0, missed:0, cancelled:0 };
    var dmo = demoOut[t.email]  || { attended:0, booked:0, rescheduled:0, missed:0, cancelled:0 };

    var iTot = io.attended + io.booked + io.rescheduled + io.missed + io.cancelled;
    var dTot = dmo.attended + dmo.booked + dmo.rescheduled + dmo.missed + dmo.cancelled;

    // Show-up % = Attended / (Attended + Missed + Cancelled) — excludes still-booked/re-sched
    var iClosed  = io.attended  + io.missed  + io.cancelled;
    var dClosed  = dmo.attended + dmo.missed + dmo.cancelled;
    var allClosed = (io.attended + dmo.attended) + (io.missed + dmo.missed) + (io.cancelled + dmo.cancelled);
    var iShowUp  = iClosed  > 0 ? rd1(io.attended  / iClosed  * 100) : "";
    var dShowUp  = dClosed  > 0 ? rd1(dmo.attended / dClosed  * 100) : "";
    var allShowUp = allClosed > 0 ? rd1((io.attended + dmo.attended) / allClosed * 100) : "";

    if (iTot + dTot === 0) continue;  // skip TLs with no demo data

    ocRows.push([mgr, info.name || shortName(t.email), info.role || "",
      io.attended,  io.booked,  io.rescheduled,  io.missed,  io.cancelled,  iTot,  iShowUp,
      dmo.attended, dmo.booked, dmo.rescheduled, dmo.missed, dmo.cancelled, dTot,  dShowUp,
      allShowUp]);
  }
  ocRows.sort(function(a,b) { return (parseFloat(b[17])||0) - (parseFloat(a[17])||0); });

  if (ocRows.length > 0) {
    ws.getRange(outcomeStart + 1, 1, ocRows.length, ocH.length).setValues(ocRows);
    setPlainNumberFormat(ws, outcomeStart + 1, ocRows.length, [4,5,6,7,8,9,11,12,13,14,15,16]);

    var ocR = ws.getRange(outcomeStart + 1, 1, ocRows.length, ocH.length);
    var ocB = ocR.getBackgrounds(), ocF = ocR.getFontColors(), ocW = ocR.getFontWeights();
    for (var i = 0; i < ocRows.length; i++) {
      if (ocRows[i][0]==="Judy")  ocB[i][0]="#D6EAF8";
      else if (ocRows[i][0]==="Karen") ocB[i][0]="#E8DAEF";
      // Missed/Cancelled cols — red if non-zero
      [7, 8, 14, 15].forEach(function(c) {
        if ((ocRows[i][c]||0) > 0) { ocB[i][c]="#FFC7CE"; ocF[i][c]="#9C0006"; }
      });
      // Show-up % coloring (indices 9, 16, 17)
      [9, 16, 17].forEach(function(c) {
        var v = parseFloat(ocRows[i][c]);
        if (isNaN(v)) return;
        if (v >= 70)      { ocB[i][c]="#C6EFCE"; ocF[i][c]="#006100"; ocW[i][c]="bold"; }
        else if (v >= 50) { ocB[i][c]="#FFEB9C"; ocF[i][c]="#9C6500"; }
        else              { ocB[i][c]="#FFC7CE"; ocF[i][c]="#9C0006"; ocW[i][c]="bold"; }
      });
      // Attended cols green if > 0
      [3, 10].forEach(function(c) {
        if ((ocRows[i][c]||0) > 0) { ocB[i][c]="#C6EFCE"; ocF[i][c]="#006100"; }
      });
    }
    ocR.setBackgrounds(ocB).setFontColors(ocF).setFontWeights(ocW);
    formatDataRowsAt(ws, ocRows.length, ocH.length, outcomeStart + 1);

    // Division totals row
    var totRow = outcomeStart + ocRows.length + 1;
    var colTotals = new Array(ocH.length).fill("");
    colTotals[0] = "TOTAL"; colTotals[2] = "";
    for (var c = 3; c <= 16; c++) {
      if (c === 9 || c === 16) continue;  // skip % cols
      var sum = 0;
      for (var i = 0; i < ocRows.length; i++) sum += (ocRows[i][c]||0);
      colTotals[c] = sum;
    }
    // Division combined show-up
    var divAtt = (colTotals[3]||0) + (colTotals[10]||0);
    var divMis = (colTotals[7]||0) + (colTotals[14]||0);
    var divCan = (colTotals[8]||0) + (colTotals[15]||0);
    var divClosed = divAtt + divMis + divCan;
    colTotals[17] = divClosed > 0 ? rd1(divAtt / divClosed * 100) + "%" : "";
    ws.getRange(totRow, 1, 1, ocH.length).setValues([colTotals]);
    ws.getRange(totRow, 1, 1, ocH.length)
      .setBackground("#0A2443").setFontColor("#FFFFFF").setFontWeight("bold").setFontFamily("Arial");
  }

  ws.setFrozenRows(4);
  autoResizeColumns(ws, ocH.length);
}

// ============================================================
// EXECUTIVE DASHBOARD — Single-page leadership summary
// ============================================================
function writeExecutiveDashboard(ss, records, commsData, prevSnapshot, wowStats, retentionData) {
  retentionData = retentionData || {};
  var ws = getOrCreateSheet(ss, "Executive Dashboard");

  var now = new Date();
  var dateStr = Utilities.formatDate(now, Session.getScriptTimeZone(), "MMMM d, yyyy");

  // Title
  ws.getRange(1, 1).setValue("Maintenance Bookkeeping — Executive Dashboard").setFontSize(16).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2, 1).setValue("Snapshot: " + dateStr).setFontSize(11).setFontFamily("Arial").setFontColor("#555555");

  // --- Section 1: Key Metrics ---
  ws.getRange(4, 1).setValue("Division Overview").setFontSize(13).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");

  var totalOrgs = records.length;
  var totalPending = records.reduce(function(s, r) { return s + r.totalPending; }, 0);
  var orgsWithPending = records.filter(function(r) { return r.totalPending > 0; }).length;
  var critical = records.filter(function(r) { return r.worstOldest !== null && r.worstOldest >= 180; }).length;
  var high = records.filter(function(r) { return r.worstOldest !== null && r.worstOldest >= 90 && r.worstOldest < 180; }).length;
  var noContact = records.filter(function(r) { return r.worstOldest !== null && r.worstOldest > 0 && r.totalActivities === 0; }).length;
  var agingOrgs = records.filter(function(r) { return r.worstOldest !== null && r.worstOldest > 0; }).length;
  var noContactPct = agingOrgs > 0 ? Math.round(noContact / agingOrgs * 100) : 0;

  // Compute division avg BK response
  var bkDaysSum = 0, bkDaysCnt = 0;
  for (var i = 0; i < records.length; i++) {
    if (records[i].avgBkDays !== null) { bkDaysSum += records[i].avgBkDays; bkDaysCnt++; }
  }
  var divAvgBkDays = bkDaysCnt > 0 ? rd1(bkDaysSum / bkDaysCnt) : "N/A";

  // Compute retention metrics
  var retOrgsWithOpen = 0, retCriticalOverlap = 0, retTotalOpen = 0;
  var retOldestDate = null;
  for (var i = 0; i < records.length; i++) {
    var r = records[i];
    if (r.retentionRisk) {
      retOrgsWithOpen++;
      retTotalOpen += r.retentionOpenCases;
      if (r.totalPending > 0) retCriticalOverlap++;
      if (r.retentionOldestOpen && (retOldestDate === null || r.retentionOldestOpen < retOldestDate)) {
        retOldestDate = r.retentionOldestOpen;
      }
    }
  }
  var retOldestStr = retOldestDate ? safeFormatDate(retOldestDate) : "None";

  var metricHeaders = ["Metric", "Value", "Status"];
  ws.getRange(5, 1, 1, 3).setValues([metricHeaders]);
  formatHeaderRow(ws, 3, 5);

  var metrics = [
    ["Total Orgs", totalOrgs, ""],
    ["Total Pending BKer Items", totalPending, totalPending > 500 ? "⚠️ High" : totalPending > 200 ? "🔵 Monitor" : "✅ OK"],
    ["Orgs with Pending Items", orgsWithPending + " (" + Math.round(orgsWithPending / totalOrgs * 100) + "%)", orgsWithPending / totalOrgs > 0.3 ? "⚠️" : ""],
    ["🔴 CRITICAL Risk Orgs (180d+)", critical, critical > 0 ? "🔴 Action Required" : "✅ None"],
    ["🟠 HIGH Risk Orgs (90d+)", high, high > 20 ? "⚠️" : ""],
    ["Aging Orgs with No Outreach", noContact + " (" + noContactPct + "% of aging)", noContactPct > 25 ? "🔴 Gap" : noContactPct > 10 ? "⚠️ Monitor" : "✅ Good"],
    ["Div Avg BK Response (days)", divAvgBkDays, typeof divAvgBkDays === "number" && divAvgBkDays > 14 ? "⚠️ Slow" : ""],
    ["— Retention —", "", ""],
    ["Orgs with Open Retention Cases", retOrgsWithOpen, retOrgsWithOpen > 10 ? "🔴 High" : retOrgsWithOpen > 0 ? "⚠️ Monitor" : "✅ None"],
    ["🚨 Open Case + Pending BKer (Overlap)", retCriticalOverlap, retCriticalOverlap > 0 ? "🔴 Immediate Action" : "✅ None"],
    ["Total Open Retention Cases", retTotalOpen, ""],
    ["Oldest Open Retention Case", retOldestStr, retOldestDate ? "⚠️ Review" : ""]
  ];
  ws.getRange(6, 1, metrics.length, 3).setValues(metrics);
  formatDataRowsAt(ws, metrics.length, 3, 6);

  // Color the status column
  var statusRange = ws.getRange(6, 3, metrics.length, 1);
  var sBgs = statusRange.getBackgrounds();
  var sFcs = statusRange.getFontColors();
  for (var i = 0; i < metrics.length; i++) {
    var status = metrics[i][2];
    if (status.indexOf("🔴") >= 0) { sBgs[i][0] = "#FFC7CE"; sFcs[i][0] = "#9C0006"; }
    else if (status.indexOf("⚠️") >= 0) { sBgs[i][0] = "#FFEB9C"; sFcs[i][0] = "#9C6500"; }
    else if (status.indexOf("✅") >= 0) { sBgs[i][0] = "#C6EFCE"; sFcs[i][0] = "#006100"; }
  }
  statusRange.setBackgrounds(sBgs).setFontColors(sFcs);

  // --- Section 2: WoW Trend (if available) ---
  var wowStart = 6 + metrics.length + 2;
  if (wowStats && prevSnapshot) {
    ws.getRange(wowStart - 1, 1).setValue("Week-over-Week Trend (vs " + prevSnapshot.date + ")")
      .setFontSize(13).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");

    var wowHeaders = ["Tier", "Count"];
    ws.getRange(wowStart, 1, 1, 2).setValues([wowHeaders]);
    formatHeaderRow(ws, 2, wowStart);

    var wowRows = [
      ["✅ Completed", wowStats.completed],
      ["🍒 Cherry Picking", wowStats.cherryPick],
      ["📉 Partial Progress", wowStats.partial],
      ["⛔ Zero Movement", wowStats.zeroMov],
      ["🔴 Got Worse", wowStats.worse]
    ];
    ws.getRange(wowStart + 1, 1, wowRows.length, 2).setValues(wowRows);
    formatDataRowsAt(ws, wowRows.length, 2, wowStart + 1);

    // Color tiers
    var tierRange = ws.getRange(wowStart + 1, 1, wowRows.length, 1);
    var tBgs = tierRange.getBackgrounds();
    var tFcs = tierRange.getFontColors();
    tBgs[0][0] = "#C6EFCE"; tFcs[0][0] = "#006100";
    tBgs[1][0] = "#F4CCCC"; tFcs[1][0] = "#783F04";
    tBgs[2][0] = "#FFEB9C"; tFcs[2][0] = "#9C6500";
    tBgs[3][0] = "#FFC7CE"; tFcs[3][0] = "#9C0006";
    tBgs[4][0] = "#FF9999"; tFcs[4][0] = "#9C0006";
    tierRange.setBackgrounds(tBgs).setFontColors(tFcs);

    wowStart = wowStart + wowRows.length + 2;
  }

  // --- Section 3: Team Comparison ---
  ws.getRange(wowStart, 1).setValue("Team Performance Comparison")
    .setFontSize(13).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");

  var teamHeaders = ["Manager", "Team Lead", "Orgs", "Total Pending", "Worst Aging", "Avg BK Response",
    "Orgs 90d+", "No Outreach Orgs"];
  ws.getRange(wowStart + 1, 1, 1, teamHeaders.length).setValues([teamHeaders]);
  formatHeaderRow(ws, teamHeaders.length, wowStart + 1);

  // Build team groups
  var teamGroups = {};
  for (var i = 0; i < records.length; i++) {
    var r = records[i];
    var gk = getTeamGroupKey(r.tlEmail);
    if (!teamGroups[gk]) {
      teamGroups[gk] = {
        manager: r.manager, tlName: r.tlName, orgs: 0, totalPending: 0,
        maxOldest: 0, bkSum: 0, bkCnt: 0, a90: 0, noContact: 0
      };
    }
    var g = teamGroups[gk]; g.orgs++;
    g.totalPending += r.totalPending;
    if (r.worstOldest !== null && r.worstOldest > g.maxOldest) g.maxOldest = r.worstOldest;
    if (r.avgBkDays !== null) { g.bkSum += r.avgBkDays; g.bkCnt++; }
    if (r.worstOldest !== null && r.worstOldest >= 90) g.a90++;
    if (r.worstOldest !== null && r.worstOldest > 0 && r.totalActivities === 0) g.noContact++;
    if (r.manager !== "Other") g.manager = r.manager;
  }

  var tgl = Object.keys(teamGroups).map(function(k) { return teamGroups[k]; });
  tgl.sort(function(a, b) { return b.totalPending - a.totalPending; });

  var teamRows = [];
  for (var i = 0; i < tgl.length; i++) {
    var g = tgl[i];
    if (g.manager === "Other") continue;  // Skip non-roster teams
    teamRows.push([g.manager, g.tlName, g.orgs, g.totalPending, g.maxOldest > 0 ? g.maxOldest : "",
      g.bkCnt > 0 ? rd1(g.bkSum / g.bkCnt) : "", g.a90, g.noContact]);
  }
  if (teamRows.length > 0) {
    ws.getRange(wowStart + 2, 1, teamRows.length, teamHeaders.length).setValues(teamRows);
    var trRange = ws.getRange(wowStart + 2, 1, teamRows.length, teamHeaders.length);
    var trBgs = trRange.getBackgrounds();
    var trFcs = trRange.getFontColors();
    var trFws = trRange.getFontWeights();
    for (var i = 0; i < teamRows.length; i++) {
      // Manager coloring
      if (teamRows[i][0] === "Judy") trBgs[i][0] = "#D6EAF8";
      else if (teamRows[i][0] === "Karen") trBgs[i][0] = "#E8DAEF";
      // No outreach flag
      if (teamRows[i][7] > 5) { trBgs[i][7] = "#FFC7CE"; trFcs[i][7] = "#9C0006"; }
    }
    trRange.setBackgrounds(trBgs).setFontColors(trFcs).setFontWeights(trFws);
    formatDataRowsAt(ws, teamRows.length, teamHeaders.length, wowStart + 2);
  }

  ws.setFrozenRows(1);
  autoResizeColumns(ws, Math.max(3, teamHeaders.length));
  // Widen column A for metric labels
  ws.setColumnWidth(1, 280);
  ws.setColumnWidth(2, 150);
}

// v5.5.4: writeTrendHistory function removed — historical trends not used. Snapshots still captured to _History.

// ============================================================
// HISTORY
// ============================================================
function saveSnapshot(ss, records) {
  var ws = ss.getSheetByName(HISTORY_TAB);
  if (!ws) {
    ws = ss.insertSheet(HISTORY_TAB);
    ws.getRange(1, 1, 1, 8).setValues([["snapshot_date", "org_id", "bk_email", "tl_email", "total_pending", "worst_oldest", "avg_bk_days", "avg_pro_days"]]);
    ws.hideSheet();
  }
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  var dateStr = today + " " + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "HH:mm");

  // Guard: if a snapshot already exists for today, delete it first so we don't accumulate duplicates.
  // Re-running the script on the same day replaces today's snapshot rather than appending.
  if (ws.getLastRow() >= 2) {
    var existing = ws.getDataRange().getValues();
    var rowsToDelete = [];
    for (var i = existing.length - 1; i >= 1; i--) {
      var rowDate = String(existing[i][0]).trim().substring(0, 10);
      if (rowDate === today) rowsToDelete.push(i + 1);  // 1-indexed sheet row
    }
    // Delete in reverse order so row indexes stay valid
    for (var i = 0; i < rowsToDelete.length; i++) {
      ws.deleteRow(rowsToDelete[i]);
    }
    if (rowsToDelete.length > 0) {
      Logger.log("saveSnapshot: removed " + rowsToDelete.length + " existing rows for today (" + today + ") before saving fresh snapshot.");
    }
  }

  var newRows = [];
  for (var i = 0; i < records.length; i++) {
    var r = records[i];
    newRows.push([dateStr, r.orgId, r.bkEmail, r.tlEmail, r.totalPending,
      r.worstOldest !== null ? r.worstOldest : "",
      r.avgBkDays !== null ? r.avgBkDays : "",
      r.avgProDays !== null ? r.avgProDays : ""]);
  }
  if (newRows.length > 0) {
    ws.getRange(ws.getLastRow() + 1, 1, newRows.length, 8).setValues(newRows);
  }

  // v5.5.4: Auto-prune REMOVED from saveSnapshot. Pruning the _History tab via
  // ws.deleteRows() in batches is expensive (5+ min in some runs) and was
  // causing rate-limit cascades that took down the whole core analysis phase.
  // Pruning is now a manual menu item: "🧹 Prune Old Snapshots (monthly maintenance)".
  // _History grows ~1200 rows/week; even at 50 weeks that's 60K rows — Sheets handles it fine.

  return dateStr;
}

// v5.5.4: Manual menu wrapper for pruneSnapshotHistory. Auto-pruning was removed
// from saveSnapshot because it was eating 5+ minutes per run and causing Sheets
// rate-limit cascades. Run this monthly (or when _History tab feels too big).
function pruneOldSnapshotsMenu() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var ws = ss.getSheetByName(HISTORY_TAB);
  if (!ws || ws.getLastRow() < 2) {
    ui.alert("No History", "_History tab is empty — nothing to prune.", ui.ButtonSet.OK);
    return;
  }
  var rowCount = ws.getLastRow() - 1;
  var res = ui.alert("🧹 Prune Old Snapshots",
    "_History tab has " + rowCount + " rows.\n\n" +
    "This will keep only the most recent 12 snapshot dates and delete everything older.\n\n" +
    "WoW comparison only needs 1 prior snapshot. 12 is plenty.\n\n" +
    "Continue?",
    ui.ButtonSet.YES_NO);
  if (res !== ui.Button.YES) return;

  var t0 = new Date();
  pruneSnapshotHistory(ws, 12);
  var elapsed = Math.round((new Date() - t0) / 1000);
  var newRowCount = ws.getLastRow() - 1;
  ui.alert("✅ Pruning Complete",
    "Pruned in " + elapsed + "s.\n\n" +
    "_History rows: " + rowCount + " → " + newRowCount,
    ui.ButtonSet.OK);
}

// Prune _History tab to keep only the most recent N snapshot dates.
// v5.5.4: Now ONLY called manually from the menu (not from saveSnapshot).
function pruneSnapshotHistory(ws, keepN) {
  if (!ws || ws.getLastRow() < 2) return;
  var data = ws.getDataRange().getValues();

  // Collect distinct snapshot dates, sorted oldest-first
  var dateMap = {};
  for (var i = 1; i < data.length; i++) {
    var d = String(data[i][0]).trim();
    if (d) dateMap[d] = true;
  }
  var dates = Object.keys(dateMap).sort();
  if (dates.length <= keepN) return;  // nothing to prune

  // Identify the cutoff: snapshots older than this get deleted
  var cutoffDate = dates[dates.length - keepN];
  var rowsToDelete = [];
  for (var i = data.length - 1; i >= 1; i--) {
    var d = String(data[i][0]).trim();
    if (d < cutoffDate) rowsToDelete.push(i + 1);
  }

  // Delete in batched ranges where possible (consecutive rows = one delete call)
  // For simplicity we delete one at a time in reverse order — fast enough for typical pruning amounts
  for (var i = 0; i < rowsToDelete.length; i++) {
    ws.deleteRow(rowsToDelete[i]);
  }

  Logger.log("pruneSnapshotHistory: deleted " + rowsToDelete.length + " rows older than " +
    cutoffDate + " (kept " + keepN + " most recent snapshots).");
}

// v5.5: Snapshot the per-BA engagement metrics each time the Capacity Model runs.
// Lets us track over time whether engagement-per-org/month is improving or declining
// for each BA — Steve said "every time you iterate, baseline it, save it, store it."
//
// Schema:
//   snapshot_date | month | ba_email | ba_name | manager | active_orgs |
//   total_mins | total_min_per_org | engaged_orgs_pct | benchmark_used
//
// Tab: _CapacityEngagement_History (hidden, archive pattern preserved by clearOutputTabs)
// Auto-prunes to last 12 snapshots like _History.
function saveCapacityEngagementSnapshot(ss, baMetrics, currentMonth, benchmarkUsed) {
  var TAB = "_CapacityEngagement_History";
  var ws = ss.getSheetByName(TAB);
  if (!ws) {
    ws = ss.insertSheet(TAB);
    ws.getRange(1, 1, 1, 10).setValues([[
      "snapshot_date", "month", "ba_email", "ba_name", "manager",
      "active_orgs", "total_mins", "total_min_per_org", "engaged_orgs_pct", "benchmark_used"
    ]]);
    ws.setFrozenRows(1);
    ws.hideSheet();
  }

  var tz = Session.getScriptTimeZone();
  var today = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  var dateStr = today + " " + Utilities.formatDate(new Date(), tz, "HH:mm");

  // Replace any existing rows for today so re-runs don't duplicate
  if (ws.getLastRow() >= 2) {
    var existing = ws.getDataRange().getValues();
    var rowsToDelete = [];
    for (var i = existing.length - 1; i >= 1; i--) {
      var rowDate = String(existing[i][0]).trim().substring(0, 10);
      if (rowDate === today) rowsToDelete.push(i + 1);
    }
    for (var i = 0; i < rowsToDelete.length; i++) ws.deleteRow(rowsToDelete[i]);
    if (rowsToDelete.length > 0) {
      Logger.log("saveCapacityEngagementSnapshot: removed " + rowsToDelete.length +
        " existing rows for today before saving fresh snapshot.");
    }
  }

  var newRows = [];
  for (var i = 0; i < baMetrics.length; i++) {
    var bm = baMetrics[i];
    newRows.push([
      dateStr, currentMonth, bm.email, bm.name, bm.manager,
      bm.activeOrgs, Math.round(bm.totalMins),
      Math.round(bm.totalMinPerOrg * 10) / 10,
      Math.round(bm.engagedPct * 10) / 10,
      Math.round(benchmarkUsed * 10) / 10
    ]);
  }
  if (newRows.length > 0) {
    ws.getRange(ws.getLastRow() + 1, 1, newRows.length, 10).setValues(newRows);
  }

  // Same auto-prune pattern as _History — keep last 12 snapshots
  pruneSnapshotHistory(ws, 12);

  Logger.log("saveCapacityEngagementSnapshot: wrote " + newRows.length + " rows for " + currentMonth);
}

function loadLatestSnapshot(ss) {
  var ws = ss.getSheetByName(HISTORY_TAB);
  if (!ws || ws.getLastRow() < 2) return null;
  var allData = ws.getDataRange().getValues();
  var tz = Session.getScriptTimeZone();
  var dates = {};
  for (var i = 1; i < allData.length; i++) {
    var raw = allData[i][0];
    var d = (raw instanceof Date && !isNaN(raw.getTime()))
      ? Utilities.formatDate(raw, tz, "yyyy-MM-dd HH:mm")
      : String(raw || "").trim();
    if (d) dates[d] = true;
  }
  var dateList = Object.keys(dates).sort();
  if (dateList.length < 1) return null;
  var today = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  var prevDate = null;
  for (var i = dateList.length - 1; i >= 0; i--) {
    if (dateList[i].substring(0, 10) !== today) { prevDate = dateList[i]; break; }
  }
  if (!prevDate) return null;
  var snapRecords = {};
  for (var i = 1; i < allData.length; i++) {
    var raw = allData[i][0];
    var d = (raw instanceof Date && !isNaN(raw.getTime()))
      ? Utilities.formatDate(raw, tz, "yyyy-MM-dd HH:mm")
      : String(raw || "").trim();
    if (d !== prevDate) continue;
    var orgId = String(allData[i][1]).trim();
    snapRecords[orgId] = {
      orgId: orgId, bkEmail: String(allData[i][2]).trim(), tlEmail: String(allData[i][3]).trim(),
      totalPending: toNum(allData[i][4]), worstOldest: toNumOrNull(allData[i][5]),
      avgBkDays: toNumOrNull(allData[i][6])
    };
  }
  return { date: prevDate, records: snapRecords };
}

function showSnapshotHistory() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), ui = SpreadsheetApp.getUi();
  var ws = ss.getSheetByName(HISTORY_TAB);
  if (!ws || ws.getLastRow() < 2) { ui.alert("No History", "No snapshots saved yet.", ui.ButtonSet.OK); return; }
  var allData = ws.getDataRange().getValues(), dates = {}, tz = Session.getScriptTimeZone();
  for (var i = 1; i < allData.length; i++) {
    var raw = allData[i][0];
    var d = (raw instanceof Date && !isNaN(raw.getTime()))
      ? Utilities.formatDate(raw, tz, "yyyy-MM-dd HH:mm")
      : String(raw || "").trim();
    if (d) { if (!dates[d]) dates[d] = 0; dates[d]++; }
  }
  var msg = "Saved snapshots:\n\n";
  var dl = Object.keys(dates).sort();
  for (var i = 0; i < dl.length; i++) msg += dl[i] + " (" + dates[dl[i]] + " records)\n";
  ui.alert("Snapshot History", msg + "\nTotal: " + dl.length, ui.ButtonSet.OK);
}

function deleteHistory() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), ui = SpreadsheetApp.getUi();
  var res = ui.alert("Delete All History", "Permanently delete all snapshots?\nWoW won't work until 2+ runs on different days.", ui.ButtonSet.YES_NO);
  if (res !== ui.Button.YES) return;
  var ws = ss.getSheetByName(HISTORY_TAB);
  if (ws) ss.deleteSheet(ws);
  ui.alert("Done", "History deleted.", ui.ButtonSet.OK);
}

// ============================================================
// PURGE HISTORY DUPLICATES — One-time cleanup + ongoing maintenance
// ============================================================
// Keeps only the LAST snapshot per calendar day, removes all earlier same-day duplicates.
// Run this once to clean up accumulated duplicates from prior runs.
// After running, saveSnapshot() prevents future duplicates automatically.
function purgeHistoryDuplicates() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var ws = ss.getSheetByName(HISTORY_TAB);
  if (!ws || ws.getLastRow() < 2) {
    ui.alert("No history to clean.", "", ui.ButtonSet.OK);
    return;
  }

  var data = ws.getDataRange().getValues();
  var header = data[0];

  // Group rows by calendar date (first 10 chars of date string)
  var byDate = {};  // dateKey → array of { row: 1-indexed, dateStr, data }
  for (var i = 1; i < data.length; i++) {
    var dateStr = String(data[i][0]).trim();
    if (!dateStr) continue;
    var dateKey = dateStr.substring(0, 10);
    if (!byDate[dateKey]) byDate[dateKey] = [];
    byDate[dateKey].push({ row: i + 1, dateStr: dateStr, data: data[i] });
  }

  // For each date, keep only the LAST group (latest timestamp), mark others for deletion
  var rowsToDelete = [];
  var dateKeys = Object.keys(byDate);
  for (var d = 0; d < dateKeys.length; d++) {
    var groups = byDate[dateKeys[d]];
    // Sort by full dateStr descending — latest first
    groups.sort(function(a, b) { return b.dateStr > a.dateStr ? 1 : -1; });
    // Find the unique timestamps
    var seenTs = {};
    var latestTs = groups[0].dateStr;  // keep this one
    for (var j = 0; j < groups.length; j++) {
      if (groups[j].dateStr !== latestTs) {
        rowsToDelete.push(groups[j].row);
      }
    }
  }

  if (rowsToDelete.length === 0) {
    ui.alert("History is already clean — no duplicates found.", "", ui.ButtonSet.OK);
    return;
  }

  var res = ui.alert("Clean Up History",
    "Found " + rowsToDelete.length + " duplicate rows across " + dateKeys.length + " dates.\n" +
    "This will keep the most recent snapshot per day and remove all others.\n\nContinue?",
    ui.ButtonSet.YES_NO);
  if (res !== ui.Button.YES) return;

  // Delete in reverse order so row indexes stay valid
  rowsToDelete.sort(function(a, b) { return b - a; });
  for (var i = 0; i < rowsToDelete.length; i++) {
    ws.deleteRow(rowsToDelete[i]);
  }

  ui.alert("Done", "Removed " + rowsToDelete.length + " duplicate rows. History tab is now clean.\nRun the full analysis to regenerate Trend History.", ui.ButtonSet.OK);
  Logger.log("purgeHistoryDuplicates: removed " + rowsToDelete.length + " duplicate rows.");
}

// v5.5.4: writeWoWComparison master tab removed — TL distributed sheets keep their per-team WoW; Executive Dashboard keeps division WoW counts.

function writeWoWBKSummary(ss, classified, prevDate) {
  var ws = getOrCreateSheet(ss, "WoW BK Summary");
  ws.getRange(1, 1).setValue("BK WoW Summary: vs " + prevDate).setFontSize(13).setFontWeight("bold").setFontFamily("Arial");

  // Exclude MDS orgs — Sr. BKs are not regular BKs and shouldn't appear here
  var activeclassified = classified.filter(function(c) { return c.orgStatus !== "MDS"; });
  var bkD = {};
  for (var i = 0; i < activeclassified.length; i++) {
    var c = activeclassified[i], bk = c.bkName || "(none)";
    if (!bkD[bk]) bkD[bk] = {
      manager: c.manager, tlName: c.tlName, bkName: bk,
      completed: 0, cherryPick: 0, partial: 0, zeroMov: 0, worse: 0, total: 0, pendNow: 0, pendPrev: 0
    };
    var d = bkD[bk]; d.total++; d.pendNow += c.currPend; d.pendPrev += c.prevPend;
    if (c.manager !== "Other") d.manager = c.manager; if (c.tlName !== "Unknown") d.tlName = c.tlName;
    if (c.tier === "Completed") d.completed++; else if (c.tier === "Cherry Picking") d.cherryPick++;
    else if (c.tier === "Partial Progress") d.partial++; else if (c.tier === "Zero Movement") d.zeroMov++;
    else if (c.tier === "Got Worse") d.worse++;
  }

  var headers = ["Manager", "Team Lead", "Bookkeeper", "Orgs Tracked",
    "Completed", "Cherry Picking", "Partial", "Zero Movement", "Got Worse",
    "Completion Rate", "Pending (Prev)", "Pending (Curr)", "Net Change"];
  ws.getRange(3, 1, 1, headers.length).setValues([headers]);
  formatHeaderRow(ws, headers.length, 3);

  var bl = Object.keys(bkD).map(function(k) { return bkD[k]; });
  bl.sort(function(a, b) { var ra = a.total > 0 ? a.completed / a.total : 0; var rb = b.total > 0 ? b.completed / b.total : 0; return ra - rb; });

  var rows = [];
  for (var i = 0; i < bl.length; i++) {
    var d = bl[i]; var rate = d.total > 0 ? d.completed / d.total : 0;
    rows.push([d.manager, d.tlName, d.bkName, d.total,
      d.completed, d.cherryPick, d.partial, d.zeroMov, d.worse,
      rate, d.pendPrev, d.pendNow, d.pendNow - d.pendPrev]);
  }

  if (rows.length > 0) {
    ws.getRange(4, 1, rows.length, headers.length).setValues(rows);
    ws.getRange(4, 10, rows.length, 1).setNumberFormat("0.0%");
    for (var i = 0; i < rows.length; i++) {
      var rn = i + 4;
      if (rows[i][5] > 0) ws.getRange(rn, 6).setBackground("#F4CCCC").setFontColor("#783F04").setFontWeight("bold");
      if (rows[i][7] > 0) ws.getRange(rn, 8).setBackground("#FFC7CE").setFontColor("#9C0006");
      if (rows[i][8] > 0) ws.getRange(rn, 9).setBackground("#FF9999").setFontColor("#9C0006").setFontWeight("bold");
      var rate = rows[i][9];
      if (rate >= 1.0) ws.getRange(rn, 10).setBackground("#C6EFCE").setFontColor("#006100");
      else if (rate >= 0.5) ws.getRange(rn, 10).setBackground("#FFEB9C").setFontColor("#9C6500");
      else ws.getRange(rn, 10).setBackground("#FFC7CE").setFontColor("#9C0006");
      colorChangeCell(ws, rn, 13, rows[i][12]);
      colorMgr(ws, rn, 1, rows[i][0]);
    }
    formatDataRowsAt(ws, rows.length, headers.length, 4);
  }
  ws.setFrozenRows(3);
  autoResizeColumns(ws, headers.length);
}

function writeWoWTeamSummary(ss, classified, prevDate) {
  var ws = getOrCreateSheet(ss, "WoW Team Summary");
  ws.getRange(1, 1).setValue("Team WoW Summary: vs " + prevDate).setFontSize(13).setFontWeight("bold").setFontFamily("Arial");

  var tD = {};
  for (var i = 0; i < classified.length; i++) {
    var c = classified[i], team = c.tlName || "(none)";
    if (!tD[team]) tD[team] = {
      manager: c.manager, tlName: team, bks: {},
      completed: 0, cherryPick: 0, partial: 0, zeroMov: 0, worse: 0, total: 0, pendNow: 0, pendPrev: 0
    };
    var d = tD[team]; d.total++; d.pendNow += c.currPend; d.pendPrev += c.prevPend;
    d.bks[c.bkName] = true; if (c.manager !== "Other") d.manager = c.manager;
    if (c.tier === "Completed") d.completed++; else if (c.tier === "Cherry Picking") d.cherryPick++;
    else if (c.tier === "Partial Progress") d.partial++; else if (c.tier === "Zero Movement") d.zeroMov++;
    else if (c.tier === "Got Worse") d.worse++;
  }

  var headers = ["Manager", "Team Lead", "BKs", "Orgs Tracked",
    "Completed", "Cherry Picking", "Partial", "Zero Movement", "Got Worse",
    "Completion Rate", "Pending (Prev)", "Pending (Curr)", "Net Change", "Flag"];
  ws.getRange(3, 1, 1, headers.length).setValues([headers]);
  formatHeaderRow(ws, headers.length, 3);

  var tl = Object.keys(tD).map(function(k) { return tD[k]; });
  tl.sort(function(a, b) { var ra = a.total > 0 ? a.completed / a.total : 0; var rb = b.total > 0 ? b.completed / b.total : 0; return ra - rb; });
  var worstRate = tl.length > 0 && tl[0].total >= 3 ? tl[0].completed / tl[0].total : -1;

  var rows = [];
  for (var i = 0; i < tl.length; i++) {
    var d = tl[i]; var rate = d.total > 0 ? d.completed / d.total : 0;
    var flag = (rate === worstRate && d.total >= 3) ? "⚠️ LOWEST" : "";
    rows.push([d.manager, d.tlName, Object.keys(d.bks).length, d.total,
      d.completed, d.cherryPick, d.partial, d.zeroMov, d.worse,
      rate, d.pendPrev, d.pendNow, d.pendNow - d.pendPrev, flag]);
  }

  if (rows.length > 0) {
    ws.getRange(4, 1, rows.length, headers.length).setValues(rows);
    ws.getRange(4, 10, rows.length, 1).setNumberFormat("0.0%");
    for (var i = 0; i < rows.length; i++) {
      var rn = i + 4;
      if (rows[i][5] > 0) ws.getRange(rn, 6).setBackground("#F4CCCC").setFontColor("#783F04").setFontWeight("bold");
      if (rows[i][7] > 0) ws.getRange(rn, 8).setBackground("#FFC7CE").setFontColor("#9C0006");
      if (rows[i][8] > 0) ws.getRange(rn, 9).setBackground("#FF9999").setFontColor("#9C0006").setFontWeight("bold");
      var rate = rows[i][9];
      if (rate >= 1.0) ws.getRange(rn, 10).setBackground("#C6EFCE").setFontColor("#006100");
      else if (rate >= 0.5) ws.getRange(rn, 10).setBackground("#FFEB9C").setFontColor("#9C6500");
      else ws.getRange(rn, 10).setBackground("#FFC7CE").setFontColor("#9C0006");
      colorChangeCell(ws, rn, 13, rows[i][12]);
      if (rows[i][13] !== "") { ws.getRange(rn, 1, 1, headers.length).setBackground("#FFF2CC"); ws.getRange(rn, 14).setFontWeight("bold").setFontColor("#9C0006"); }
      colorMgr(ws, rn, 1, rows[i][0]);
    }
    formatDataRowsAt(ws, rows.length, headers.length, 4);
  }
  ws.setFrozenRows(3);
  autoResizeColumns(ws, headers.length);
}

// ============================================================
// HELPERS
// ============================================================
// v5.5.10.3: retry wrapper for write-side Sheets operations.
// Same root cause as readWithRetry but applies to writers — Sheets API enters
// a momentary throttled state right after heavy operations (clearOutreachTabs,
// large data loads), and the first writer to hit it consistently dies with
// "Service Spreadsheets timed out". One 30s sleep gives the API time to
// recover. See Phase 4 writeCapacityModel for the canonical use case.
function withSheetsRetry(label, writerFn) {
  for (var attempt = 1; attempt <= 2; attempt++) {
    var ts = new Date();
    try {
      writerFn();
      var ms = new Date() - ts;
      if (attempt > 1) Logger.log("⏱ " + label + ": " + ms + "ms (✅ succeeded on retry attempt " + attempt + ")");
      else             Logger.log("⏱ " + label + ": " + ms + "ms");
      return;
    } catch (e) {
      var ms2 = new Date() - ts;
      var isTimeout = /timed out|Service Spreadsheets/i.test(String(e.message || e));
      if (attempt < 2 && isTimeout) {
        Logger.log("🔁 " + label + " attempt " + attempt + " timed out after " + ms2 + "ms — sleeping 30s for Sheets API to recover, then retrying...");
        Utilities.sleep(30000);
      } else {
        Logger.log("❌ " + label + " FAILED after " + ms2 + "ms: " + e.message);
        throw e;
      }
    }
  }
}

// v5.5: retry wrapper for getDataRange().getValues() calls.
// Sheets backend occasionally times out reading large tabs ("Service Spreadsheets timed out").
// This wrapper retries up to 3 times with exponential backoff (3s, 6s) before giving up.
// Logs each retry attempt so you can see in the execution log when this kicked in.
function readWithRetry(sheet, label) {
  var attempts = 3;
  var delayMs = 3000;
  for (var i = 1; i <= attempts; i++) {
    try {
      return sheet.getDataRange().getValues();
    } catch (e) {
      var isTimeout = String(e.message || e).indexOf("timed out") !== -1 ||
                      String(e.message || e).indexOf("Service Spreadsheets") !== -1;
      Logger.log("readWithRetry [" + (label || sheet.getName()) + "] attempt " + i + " failed: " + e.message);
      if (i === attempts || !isTimeout) {
        // Last attempt or non-timeout error: re-throw
        throw e;
      }
      Utilities.sleep(delayMs);
      delayMs *= 2;  // 3s, then 6s
    }
  }
}

function toNum(v) { if (v === null || v === undefined || v === "" || String(v).toLowerCase() === "null") return 0; var n = Number(v); return isNaN(n) ? 0 : n; }
function toNumOrNull(v) { if (v === null || v === undefined || v === "" || String(v).toLowerCase() === "null") return null; var n = Number(v); return isNaN(n) ? null : n; }
function rd1(v) { return Math.round(v * 10) / 10; }
function maxNN(a, b) { if (a === null && b === null) return null; if (a === null) return b; if (b === null) return a; return Math.max(a, b); }
function avgNN(a, b) { if (a === null && b === null) return null; if (a === null) return b; if (b === null) return a; return (a + b) / 2; }

function getManager(tl) {
  if (JUDY_TLS.indexOf(tl) >= 0) return "Judy";
  if (KAREN_TLS.indexOf(tl) >= 0) return "Karen";
  return "Other";
}

function getTLDisplayName(email) {
  if (!email || email === "" || email === "null") return "Unknown";
  var info = TL_INFO[email];
  if (info) return info.name;
  return shortName(email);
}

function getTLRole(email) {
  if (!email || email === "" || email === "null") return "";
  var info = TL_INFO[email];
  if (info) return info.role;
  return "";
}

// Returns the "group key" for a TL — for paired TLs, always returns the BA email
function getTeamGroupKey(email) {
  if (!email || email === "" || email === "null") return email;
  var info = TL_INFO[email];
  if (!info) return email;  // Not in our roster
  if (info.role === "PM" && info.paired) {
    return info.paired;  // Return the BA email
  }
  return email;  // Already BA or solo
}

function shortName(e) {
  if (!e || e === "" || e === "null") return "Unknown";
  var n = e.split("@")[0].split(".");
  var r = [];
  for (var i = 0; i < n.length; i++) r.push(n[i].charAt(0).toUpperCase() + n[i].slice(1));
  return r.join(" ");
}

// v5.5 (Apr 30): Detect orgs whose tlEmail isn't in our roster (TL_INFO).
// These are most often departed TLs whose orgs haven't been reassigned in the source data
// (e.g., Lucia post-departure). Returns aggregated summary per orphan TL email.
// Use for: (a) prominent callout at top of Unassigned Orgs tab, (b) completion-dialog flag.
function summarizeOrphanTLs(records) {
  var byEmail = {};
  for (var i = 0; i < records.length; i++) {
    var r = records[i];
    var email = r.tlEmail;
    if (!email || email === "" || email === "null") continue;  // No TL — different problem
    if (TL_INFO[email]) continue;                                // In roster — fine
    if (!byEmail[email]) {
      byEmail[email] = {
        tlEmail: email,
        tlName: shortName(email),
        count: 0,
        totalPending: 0,
        worstAging: 0
      };
    }
    var bucket = byEmail[email];
    bucket.count++;
    bucket.totalPending += r.totalPending || 0;
    if (r.worstOldest !== null && r.worstOldest > bucket.worstAging) bucket.worstAging = r.worstOldest;
  }
  var arr = [];
  var keys = Object.keys(byEmail);
  for (var k = 0; k < keys.length; k++) arr.push(byEmail[keys[k]]);
  arr.sort(function(a, b) { return b.count - a.count; });
  return arr;
}

function countUniqueBKs(recs, excludeMds) {
  var s = {};
  for (var i = 0; i < recs.length; i++) {
    // v5.5: when excludeMds=true, skip MDS orgs so Sr. BK emails don't inflate the count.
    // The TL doesn't manage Sr. BKs (they report elsewhere), so they shouldn't appear in
    // accountability metrics like "BKs on this team".
    if (excludeMds && recs[i].orgStatus === "MDS") continue;
    // v5.5.9: skip records where BK is a TL placeholder (PM acting as temp BK).
    // No real BK is assigned, so they shouldn't count toward the team's BK headcount.
    if (recs[i].bkUnassigned) continue;
    if (recs[i].bkEmail) s[recs[i].bkEmail] = true;
  }
  return Object.keys(s).length;
}

function colorPending(ws, rn, c, v) {
  if (v >= 100) ws.getRange(rn, c).setBackground("#FF9999").setFontColor("#9C0006").setFontWeight("bold");
  else if (v >= 50) ws.getRange(rn, c).setBackground("#FFC7CE").setFontColor("#9C0006");
  else if (v >= 20) ws.getRange(rn, c).setBackground("#FFEB9C").setFontColor("#9C6500");
  else if (v === 0) ws.getRange(rn, c).setBackground("#C6EFCE").setFontColor("#006100");
}
function colorBkDays(ws, rn, c, v) {
  if (v === "" || v === null) return;
  if (v > 14) ws.getRange(rn, c).setBackground("#FFC7CE").setFontColor("#9C0006");
  else if (v > 7) ws.getRange(rn, c).setBackground("#FFEB9C").setFontColor("#9C6500");
  else if (v <= 5) ws.getRange(rn, c).setBackground("#C6EFCE").setFontColor("#006100");
}
function colorAging(ws, rn, c, v) {
  if (v === "" || v === null) return;
  if (v >= 180) ws.getRange(rn, c).setBackground("#FF9999").setFontColor("#9C0006").setFontWeight("bold");
  else if (v >= 90) ws.getRange(rn, c).setBackground("#FFC7CE").setFontColor("#9C0006");
  else if (v >= 60) ws.getRange(rn, c).setBackground("#FFEB9C").setFontColor("#9C6500");
}
function colorMgr(ws, rn, c, v) {
  if (v === "Judy") ws.getRange(rn, c).setBackground("#D6EAF8");
  else if (v === "Karen") ws.getRange(rn, c).setBackground("#E8DAEF");
}
function colorTier(ws, rn, c, t) {
  if (t === "Got Worse") ws.getRange(rn, c).setBackground("#FF9999").setFontColor("#9C0006").setFontWeight("bold");
  else if (t === "Zero Movement") ws.getRange(rn, c).setBackground("#FFC7CE").setFontColor("#9C0006");
  else if (t === "Cherry Picking") ws.getRange(rn, c).setBackground("#F4CCCC").setFontColor("#783F04").setFontWeight("bold");
  else if (t === "Partial Progress") ws.getRange(rn, c).setBackground("#FFEB9C").setFontColor("#9C6500");
  else if (t === "Completed") ws.getRange(rn, c).setBackground("#C6EFCE").setFontColor("#006100");
  else if (t.indexOf("New") >= 0) ws.getRange(rn, c).setBackground("#D6EAF8").setFontColor("#1B4F72");
}
function colorChangeCell(ws, r, c, v) {
  if (v > 0) ws.getRange(r, c).setBackground("#FFC7CE").setFontColor("#9C0006");
  else if (v < 0) ws.getRange(r, c).setBackground("#C6EFCE").setFontColor("#006100");
}

function showTLConfig() {
  var msg = "TEAM STRUCTURE (v4 — BA/PM Pairs)\n\n";
  msg += "JUDY'S TEAM:\n";
  for (var i = 0; i < JUDY_TEAM.length; i++) {
    var t = JUDY_TEAM[i];
    msg += "  " + t.name + " (" + t.role + ")" + (t.paired ? " ↔ paired" : " — solo") + "\n";
  }
  msg += "\nKAREN'S TEAM:\n";
  for (var i = 0; i < KAREN_TEAM.length; i++) {
    var t = KAREN_TEAM[i];
    msg += "  " + t.name + " (" + t.role + ")" + (t.paired ? " ↔ paired" : " — solo") + "\n";
  }
  msg += "\nEdit in Extensions → Apps Script.";
  SpreadsheetApp.getUi().alert("Team Structure", msg, SpreadsheetApp.getUi().ButtonSet.OK);
}

function formatHeaderRow(ws, nc, rn) {
  rn = rn || 1;
  ws.getRange(rn, 1, 1, nc).setBackground("#0A2443").setFontColor("#FFFFFF").setFontWeight("bold")
    .setFontFamily("Arial").setFontSize(11).setHorizontalAlignment("center")
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
    .setBorder(true, true, true, true, true, true, "#CCCCCC", SpreadsheetApp.BorderStyle.SOLID);
}

// v5.5.1: Standardized section title formatter — call from any tab where a numbered
// section needs a wide, prominent header. Merges across the section's table width so
// the title visually anchors above the table.
//   ws = sheet, row = 1-indexed row, title = string, colSpan = how wide to merge (default 12)
function formatSectionTitle(ws, row, title, colSpan) {
  colSpan = colSpan || 12;
  var range = ws.getRange(row, 1, 1, colSpan);
  // Unmerge first if anything is already merged at this row (idempotent)
  try { range.breakApart(); } catch (e) { /* nothing to unmerge */ }
  range.merge();
  ws.getRange(row, 1).setValue(title)
    .setFontSize(13).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443")
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
    .setVerticalAlignment("middle");
  ws.setRowHeight(row, 28);
}

// v5.5.1: Standardized section explainer formatter — call right after formatSectionTitle
// for the descriptive paragraph row. Merges across colSpan, wraps, and auto-sizes height
// based on text length so long descriptions don't overflow.
//   ws = sheet, row = 1-indexed row, text = string, colSpan = matching section width
function formatSectionExplainer(ws, row, text, colSpan) {
  colSpan = colSpan || 12;
  var range = ws.getRange(row, 1, 1, colSpan);
  try { range.breakApart(); } catch (e) { /* nothing to unmerge */ }
  range.merge();
  ws.getRange(row, 1).setValue(text)
    .setFontSize(9).setFontFamily("Arial").setFontColor("#555555")
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
    .setVerticalAlignment("top");
  // Estimate height: assume ~14 chars per inch, ~6 inches per merged span at default zoom
  // Roughly 90 chars per line, so 1 line per 90 chars, 16px per line, 8px padding
  var charsPerLine = colSpan * 14;  // crude but workable
  var lineCount = Math.max(1, Math.ceil(text.length / charsPerLine));
  ws.setRowHeight(row, Math.max(24, lineCount * 16 + 8));
}

function formatDataRows(ws, nr, nc) { formatDataRowsAt(ws, nr, nc, 2); }
function formatDataRowsAt(ws, nr, nc, sr) {
  if (nr < 1) return;
  var range = ws.getRange(sr, 1, nr, nc);
  range.setFontFamily("Arial").setFontSize(11)
    .setBorder(true, true, true, true, true, true, "#CCCCCC", SpreadsheetApp.BorderStyle.SOLID);
  
  // Batch zebra-striping: read all backgrounds at once, modify, write back
  var bgs = range.getBackgrounds();
  for (var i = 0; i < nr; i++) {
    if (i % 2 === 1) {
      for (var c = 0; c < nc; c++) {
        if (bgs[i][c] === "#ffffff" || bgs[i][c] === "white") {
          bgs[i][c] = "#F5F5F5";
        }
      }
    }
  }
  range.setBackgrounds(bgs);
}
function autoResizeColumns(ws, nc) {
  // Single API call — fits columns to actual content.
  // Deliberately not capping per-column widths here (that loop was
  // calling getColumnWidth()+setColumnWidth() n times per tab = timeouts).
  // Tabs that need specific widths call setColumnWidthsSafe() afterward.
  ws.autoResizeColumns(1, nc);
}

// Apply sensible fixed widths to the Org Detail table columns.
// Called after autoResizeColumns in both writeTLDetailTabs and writeTLSnapshotTab.
// Column layout (1-indexed):
//   1=BK 2=OrgName 3=OrgID 4=ProEmail 5=DocOpen 6=DocPending 7=TxnOpen 8=TxnPending
//   9=TotalOpen 10=TotalPending 11=WorstAging 12=AvgBKResp 13=LastContact 14=DaysSince
//   15=Method 16=TotalOutreach 17=ProStatus 18=IntroStatus 19=IntroDate 20=AssignedBA
//   21=FirstDemo 22=LastDemo 23=TotalDemos 24=RetentionRisk 25=OpenCases 26=OldestOpen 27=MostRecent
function applyOrgDetailColumnWidths(ws) {
  var widths = [
    [1,  130],  // Bookkeeper
    [2,  220],  // Org Name
    [3,  80],   // Org ID
    [4,  200],  // Pro Email
    [5,  65],   // Status (DAO label)
    [6,  70],   // Doc Open
    [7,  80],   // Doc Pending
    [8,  70],   // Txn Open
    [9,  80],   // Txn Pending
    [10, 75],   // Total Open
    [11, 85],   // Total Pending
    [12, 80],   // Worst Aging
    [13, 90],   // Avg BK Response
    [14, 95],   // Last Contact
    [15, 80],   // Days Since
    [16, 80],   // Method
    [17, 90],   // Total Outreach
    [18, 130],  // Pro Status
    [19, 110],  // Last Outbound Call
    [20, 95],   // Days Since Call
    [21, 100],  // Call Duration (s)
    [22, 95],   // Contacts Made
    [23, 130],  // Intro Meeting Status
    [24, 105],  // Intro Meeting Date
    [25, 120],  // Assigned BA
    [26, 100],  // First Demo Date
    [27, 100],  // Last Demo Date
    [28, 80],   // Total Demos
    // v5.5.10.3: retention column rework — 5-col layout (was 4)
    [34, 105],  // Retention Risk
    [35, 165],  // Most Recent Status
    [36, 110],  // Most Recent Closed Date
    [37, 110],  // Most Recent Closed Type
    [38, 280]   // Cancellation Request
  ];
  for (var i = 0; i < widths.length; i++) {
    ws.setColumnWidth(widths[i][0], widths[i][1]);
  }
}

// Apply sensible fixed widths to the Outreach Gap table columns.
// Column layout (1-indexed):
//   1=BK 2=OrgName 3=OrgID 4=ProEmail 5=WorstAging 6=TotalOpen 7=TotalPending
//   8=LastContact 9=DaysSince 10=TotalOutreach 11=ProStatus 12=RetentionRisk
function applyGapColumnWidths(ws, startCol) {
  var widths = [
    [1,  130],  // Bookkeeper
    [2,  220],  // Org Name
    [3,  80],   // Org ID
    [4,  200],  // Pro Email
    [5,  80],   // Worst Aging
    [6,  75],   // Total Open
    [7,  85],   // Total Pending
    [8,  95],   // Last Contact
    [9,  80],   // Days Since Contact
    [10, 110],  // Last Outbound Call  ← NEW v5.4
    [11, 95],   // Days Since Call     ← NEW v5.4
    [12, 100],  // Call Duration (s)   ← NEW v5.4
    [13, 90],   // Contacts Made       ← NEW v5.4
    [14, 90],   // Total Outreach
    [15, 130],  // Pro Status
    [16, 110]   // Retention Risk
  ];
  for (var i = 0; i < widths.length; i++) {
    ws.setColumnWidth(startCol + widths[i][0] - 1, widths[i][1]);
  }
}

// Call this after autoResizeColumns when specific columns need extra width.
// Batches all overrides into as few setColumnWidth calls as possible.
function setColumnWidthsSafe(ws, overrides) {
  // overrides: array of { col: 1-indexed, width: px }
  for (var i = 0; i < overrides.length; i++) {
    ws.setColumnWidth(overrides[i].col, overrides[i].width);
  }
}

// Force numeric columns to display as plain integers, not dates.
// Google Sheets auto-formats small integers (0, 1, 3...) as dates when a cell
// has a date format inherited from a previous write. Call this after setValues()
// on any range that contains numeric columns alongside date/string columns.
// cols: array of 1-indexed column numbers to format as "0"
function setPlainNumberFormat(ws, startRow, numRows, cols) {
  for (var i = 0; i < cols.length; i++) {
    ws.getRange(startRow, cols[i], numRows, 1).setNumberFormat("0");
  }
}
function getOrCreateSheet(ss, name) {
  if (name.length > 100) name = name.substring(0, 100);
  var ws = ss.getSheetByName(name);
  if (ws) { ws.clear(); ws.clearFormats(); } else { ws = ss.insertSheet(name); }
  return ws;
}
function clearOutputTabs() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var keep = ["Data", "Tasks All Time", "Demos All Time", "Onboarding", "Retention_Raw",
    "Maintenance_Pending", "Maintenance_Projects",
    "Detach_Pending", "Cancel_Detach", "DAO",
    "Maintenance_Delivery_Support",  // legacy name — preserved during MDF rename transition
    "Monthly_Delivery_Frequency",     // v5.6.0: new name (MDS → MDF rename)
    "SMS_History",  // v5.5.4: manually pasted SMS export — authoritative SMS source
    "Executive Dashboard",  // v5.5: only Run Outreach writes this; Core leaves prior version with stale-warning banner
    "_CapacityEngagement_History",  // v5.5: per-BA per-month engagement snapshots — Morgan's framework
    "Roster",  // v5.5.2: org-chart truth (IMPORTRANGE'd from INHA Division Config) — never auto-clear
    HISTORY_TAB];
  var sheets = ss.getSheets();
  if (sheets.length <= 1) return;
  for (var i = sheets.length - 1; i >= 0; i--) {
    var nm = sheets[i].getName();
    if (keep.indexOf(nm) !== -1) continue;
    // v5.5: preserve any archive/backup tab so manual snapshots aren't deleted.
    // Matches: _History_Archive_*, _Archive_*, *_Archive_*, *_backup_*, *_BACKUP_*
    if (/^_history_archive/i.test(nm)) continue;
    if (/^_archive/i.test(nm)) continue;
    if (/_archive_\d/i.test(nm)) continue;     // tab_archive_2026_04_24 etc.
    if (/_backup_/i.test(nm)) continue;
    if (ss.getSheets().length > 1) ss.deleteSheet(sheets[i]);
  }
}
// ============================================================
// TL DISTRIBUTION MODULE v5.2 — Per-TL Google Sheets + Email
// ============================================================
// CHANGES FROM v5.1:
//   - NEW: WoW BK Summary section on each TL's WoW tab (per-BK coaching data)
//   - NEW: Legend tab (persistent, never overwritten) — color/threshold guide
//   - NEW: Inline color key on Team Snapshot tab
//   - NEW: Division avg shown alongside team avg for BK Response Time
//   - NEW: Pro Responsiveness flags on org detail ("Unresponsive Pro", "Slow Pro")
//   - NEW: Pro Responsiveness column merged into Outreach Gap section
//   - Confluence SOP legend draft included at bottom of file
//
// v5.1 features retained:
//   - Creates one Google Sheet per team group (paired BA/PM share one)
//   - First run: creates sheet, shares it, emails the link
//   - Subsequent runs: finds existing sheet, clears/rewrites data tabs,
//     preserves Notes, Action Items, and Legend tabs
//   - Data tabs protected (view-only for TLs)
//   - Emails TLs each run with key metrics + sheet link
//   - Managers (Judy, Karen, Steve) get viewer access on all sheets
//
// IMPORTANT: This module uses DriveApp, MailApp, and PropertiesService.
//   The first run may trigger a Google authorization prompt.
// ============================================================

// ============================================================
// DISTRIBUTION CONFIG
// ============================================================
// v5.5.10: Tara Young added — same group of managers/sr-managers, all
// have something to do with Maintenance, so same emails across the board.
var DIST_MANAGERS = [
  'judy.gingerich@housecallpro.com',
  'karen.herring@housecallpro.com',
  'steve.hyre@housecallpro.com',
  'tara.young@housecallpro.com'
];

// v5.5.10: Single source of truth for ops notifications (auto-retry success/fail,
// final completion summary). All four recipients see the same emails — keeps
// coverage solid during anyone's OOO and ensures Karen/Steve/Tara have visibility
// without Judy being the bottleneck on "did it run?" questions. Routine
// first-attempt retries still go to trigger owner only — only EVENTS worth
// awareness fan out to this list.
var OPS_NOTIFICATIONS = [
  'judy.gingerich@housecallpro.com',
  'karen.herring@housecallpro.com',
  'steve.hyre@housecallpro.com',
  'tara.young@housecallpro.com'
];

// v5.5.10: Helper that fans out a notification to OPS_NOTIFICATIONS. Wraps each
// send in try/catch so one bad recipient address doesn't block the others.
// Returns count of successful sends. Logs every attempt for traceability.
function notifyOps(subject, htmlBody) {
  if (!subject || !htmlBody) {
    Logger.log("notifyOps: subject or body missing — skipping send");
    return 0;
  }
  var sent = 0;
  for (var i = 0; i < OPS_NOTIFICATIONS.length; i++) {
    var to = OPS_NOTIFICATIONS[i];
    try {
      MailApp.sendEmail({ to: to, subject: subject, htmlBody: htmlBody });
      Logger.log("notifyOps → " + to + " | " + subject);
      sent++;
    } catch (e) {
      Logger.log("notifyOps FAILED for " + to + ": " + e.message);
    }
  }
  return sent;
}

var DIST_SHEET_PREFIX = "MBO — ";  // v5.5.4: renamed from "Pro Requests — " to align with workbook rename. Existing sheets keep old names until manually renamed in Drive.

// Tabs NEVER deleted or overwritten after initial creation
var DIST_PERSISTENT_TABS = ["Notes", "Action Items", "Legend"];

// Tabs cleared and rewritten each run
var DIST_DATA_TABS = ["Team Snapshot", "WoW Summary"];

var DIST_PROP_PREFIX = "dist_sheet_";

// ============================================================
// PRO RESPONSIVENESS THRESHOLDS
// ============================================================
// "Unresponsive Pro": has open requests (Col G > 0) but nothing pending BKer (Col H = 0)
// "Slow Pro": Pro response days (Col L) > this multiplier × division average
var PRO_SLOW_MULTIPLIER = 1.5;  // 50% above division avg = "Slow"

// ============================================================
// MAIN DISTRIBUTION FUNCTION
// ============================================================
// v5.5.10.5: detachRecords parameter added — used by writeTLSnapshotTab to
// surface a "Detached Accounts" section to BAs so they can see which orgs
// have left and stop working them. Backward-compatible with old callers
// (passes empty array if undefined).
function distributeTLSheets(ss, records, commsData, prevSnapshot, wowClassified, detachRecords) {
  detachRecords = detachRecords || [];
  var props = PropertiesService.getScriptProperties();
  var tabMap = buildDistributionGroups(records);
  var tabKeys = Object.keys(tabMap);

  var now = new Date();
  var dateStr = Utilities.formatDate(now, Session.getScriptTimeZone(), "MMMM d, yyyy");

  // Compute division-wide averages (needed for all TL sheets)
  var divStats = computeDivisionStats(records);

  for (var t = 0; t < tabKeys.length; t++) {
    var groupKey = tabKeys[t];
    var group = tabMap[groupKey];
    if (group.manager === "Other") continue;

    var tlRecs = records.filter(function(r) {
      return getTeamGroupKey(r.tlEmail) === groupKey;
    });
    if (tlRecs.length < 3) continue;

    var sheetInfo = getOrCreateTLSheet(props, groupKey, group);
    var tlSS = sheetInfo.spreadsheet;
    var isNew = sheetInfo.isNew;

    // Clean up legacy tabs that should no longer exist on TL sheets
    // Blitz Scorecard was removed from distribution — delete it silently if present
    var tabsToRemove = ["Blitz Scorecard", "Operations Scorecard"];
    for (var tc = 0; tc < tabsToRemove.length; tc++) {
      var legacyTab = tlSS.getSheetByName(tabsToRemove[tc]);
      if (legacyTab && tlSS.getSheets().length > 1) {
        try {
          tlSS.deleteSheet(legacyTab);
          Logger.log("Removed legacy tab '" + tabsToRemove[tc] + "' from " + group.tabName);
        } catch (e) {
          Logger.log("Could not remove '" + tabsToRemove[tc] + "' from " + group.tabName + ": " + e.message);
        }
      }
    }

    // Write data tabs — Blitz/Operations Scorecard is main workbook only, not distributed
    writeTLSnapshotTab(tlSS, tlRecs, commsData, group, dateStr, divStats, detachRecords);
    writeTLWoWTab(tlSS, tlRecs, wowClassified, prevSnapshot, group, dateStr);

    // Protect data tabs, leave persistent tabs editable
    applyTabProtections(tlSS, group.emails);

    // Move Team Snapshot to first position
    var snapTab = tlSS.getSheetByName("Team Snapshot");
    if (snapTab) {
      tlSS.setActiveSheet(snapTab);
      tlSS.moveActiveSheet(1);
    }

    sendTLUpdateEmail(tlSS, tlRecs, commsData, group, dateStr, isNew);
  }

  Logger.log("Distribution complete: " + tabKeys.length + " TL sheets processed.");
}

// ============================================================
// DIVISION-WIDE STATS (for cross-team context)
// ============================================================
function computeDivisionStats(records) {
  var bkDaysSum = 0, bkDaysCnt = 0;
  var proDaysSum = 0, proDaysCnt = 0;

  for (var i = 0; i < records.length; i++) {
    var r = records[i];
    if (r.avgBkDays !== null) { bkDaysSum += r.avgBkDays; bkDaysCnt++; }
    if (r.avgProDays !== null) { proDaysSum += r.avgProDays; proDaysCnt++; }
  }

  return {
    divAvgBkDays: bkDaysCnt > 0 ? bkDaysSum / bkDaysCnt : null,
    divAvgProDays: proDaysCnt > 0 ? proDaysSum / proDaysCnt : null,
    totalRecords: records.length
  };
}

// ============================================================
// PRO RESPONSIVENESS CLASSIFICATION
// ============================================================
// Returns a flag string for each org record:
//   "Unresponsive Pro" — has open requests but 0 pending BKer (Pro hasn't done their part)
//   "Slow Pro" — Pro response days > 1.5× division average
//   "" — Pro is responsive / normal
function classifyProResponsiveness(r, divStats) {
  // Unresponsive: org has open items (Col G) but nothing in pending BKer (Col H)
  // meaning the BK sent requests but the Pro hasn't resolved any
  if (r.totalOpen > 0 && r.totalPending === 0) {
    return "Unresponsive Pro";
  }

  // Also check: open > pending means some items are still waiting on Pro
  // If open is significantly larger than pending, Pro is partially unresponsive
  var waitingOnPro = r.totalOpen - r.totalPending;
  if (waitingOnPro > 0 && r.totalPending === 0) {
    return "Unresponsive Pro";
  }

  // Slow Pro: check Pro response time vs division average
  if (r.avgProDays !== null && divStats.divAvgProDays !== null) {
    if (r.avgProDays > divStats.divAvgProDays * PRO_SLOW_MULTIPLIER) {
      return "Slow Pro";
    }
  }

  return "";
}

// ============================================================
// BUILD DISTRIBUTION GROUPS
// ============================================================
function buildDistributionGroups(records) {
  var tabMap = {};
  for (var i = 0; i < ALL_TEAM.length; i++) {
    var t = ALL_TEAM[i];
    var groupKey = getTeamGroupKey(t.email);
    if (tabMap[groupKey]) continue;
    var pair = PAIR_GROUPS[groupKey];
    if (pair) {
      tabMap[groupKey] = {
        tabName: pair.baName + " & " + pair.pmName,
        displayName: pair.baName + " & " + pair.pmName,
        emails: [pair.baEmail, pair.pmEmail],
        baName: pair.baName, pmName: pair.pmName,
        manager: TL_INFO[pair.baEmail] ? TL_INFO[pair.baEmail].manager : "Other"
      };
    } else {
      var info = TL_INFO[t.email] || {};
      tabMap[groupKey] = {
        tabName: info.name || shortName(t.email),
        displayName: info.name || shortName(t.email),
        emails: [t.email],
        baName: info.name || shortName(t.email), pmName: null,
        manager: info.manager || "Other"
      };
    }
  }
  var tlInData = {};
  for (var i = 0; i < records.length; i++) {
    tlInData[getTeamGroupKey(records[i].tlEmail)] = true;
  }
  var filtered = {};
  var keys = Object.keys(tabMap);
  for (var i = 0; i < keys.length; i++) {
    if (tlInData[keys[i]]) filtered[keys[i]] = tabMap[keys[i]];
  }
  return filtered;
}

// ============================================================
// GET OR CREATE TL SHEET
// ============================================================
function getOrCreateTLSheet(props, groupKey, group) {
  var propKey = DIST_PROP_PREFIX + groupKey;
  var existingId = props.getProperty(propKey);
  var sheetName = DIST_SHEET_PREFIX + group.tabName;

  if (existingId) {
    try {
      // Guard: never treat the main workbook as a TL sheet
      var mainId = SpreadsheetApp.getActiveSpreadsheet().getId();
      if (existingId === mainId) {
        Logger.log("WARNING: dist_sheet_ property for " + group.tabName + " points to the main workbook — clearing and recreating.");
        props.deleteProperty(propKey);
      } else {
        var existing = SpreadsheetApp.openById(existingId);
        if (existing) return { spreadsheet: existing, isNew: false };
      }
    } catch (e) {
      Logger.log("Could not open existing sheet for " + group.tabName + ". Recreating. Error: " + e.message);
    }
  }

  var newSS = SpreadsheetApp.create(sheetName);
  var newId = newSS.getId();
  props.setProperty(propKey, newId);

  // Create persistent tabs
  setupNotesTab(newSS);
  setupActionItemsTab(newSS);
  setupLegendTab(newSS);

  // Remove default Sheet1
  var defaultSheet = newSS.getSheetByName("Sheet1");
  if (defaultSheet && newSS.getSheets().length > 1) {
    newSS.deleteSheet(defaultSheet);
  }

  // Share with TL(s) as Editor
  var file = DriveApp.getFileById(newId);
  for (var i = 0; i < group.emails.length; i++) {
    try { file.addEditor(group.emails[i]); }
    catch (e) { Logger.log("Could not share with " + group.emails[i] + ": " + e.message); }
  }

  // Share with managers as Viewer
  for (var i = 0; i < DIST_MANAGERS.length; i++) {
    if (group.emails.indexOf(DIST_MANAGERS[i]) === -1) {
      try { file.addViewer(DIST_MANAGERS[i]); }
      catch (e) { Logger.log("Could not share with manager " + DIST_MANAGERS[i] + ": " + e.message); }
    }
  }

  Logger.log("Created new TL sheet: " + sheetName + " (ID: " + newId + ")");
  return { spreadsheet: newSS, isNew: true };
}

// ============================================================
// PERSISTENT TABS — Created once, never overwritten
// ============================================================

function setupNotesTab(tlSS) {
  var ws = tlSS.insertSheet("Notes");
  ws.getRange(1, 1).setValue("Notes").setFontSize(16).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2, 1).setValue("This tab is yours — add notes, observations, or anything you want to track. It won't be overwritten when the report refreshes.")
    .setFontSize(11).setFontFamily("Arial").setFontColor("#555555");
  ws.getRange(4, 1).setValue("Date").setFontWeight("bold");
  ws.getRange(4, 2).setValue("Note").setFontWeight("bold");
  ws.setColumnWidth(1, 120);
  ws.setColumnWidth(2, 600);
  ws.setFrozenRows(4);
}

function setupActionItemsTab(tlSS) {
  var ws = tlSS.insertSheet("Action Items");
  ws.getRange(1, 1).setValue("Action Items").setFontSize(16).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2, 1).setValue("Track follow-ups from your weekly report review. This tab won't be overwritten.")
    .setFontSize(11).setFontFamily("Arial").setFontColor("#555555");

  var headers = ["Date Added", "Bookkeeper", "Org Name / ID", "Action Needed", "Priority", "Due By", "Status", "Resolution / Notes"];
  ws.getRange(4, 1, 1, headers.length).setValues([headers]);
  ws.getRange(4, 1, 1, headers.length)
    .setBackground("#0A2443").setFontColor("#FFFFFF").setFontWeight("bold")
    .setFontFamily("Arial").setFontSize(11).setHorizontalAlignment("center");

  var widths = [110, 150, 200, 300, 90, 110, 100, 300];
  for (var i = 0; i < widths.length; i++) ws.setColumnWidth(i + 1, widths[i]);

  var priorityRule = SpreadsheetApp.newDataValidation().requireValueInList(["High", "Medium", "Low"], true).setAllowInvalid(true).build();
  ws.getRange(5, 5, 200, 1).setDataValidation(priorityRule);
  var statusRule = SpreadsheetApp.newDataValidation().requireValueInList(["Open", "In Progress", "Blocked", "Done"], true).setAllowInvalid(true).build();
  ws.getRange(5, 7, 200, 1).setDataValidation(statusRule);
  ws.setFrozenRows(4);
}

// ============================================================
// LEGEND TAB — Color/threshold guide for TLs
// ============================================================
function setupLegendTab(tlSS) {
  var ws = tlSS.insertSheet("Legend");
  ws.getRange(1, 1).setValue("Report Legend — Colors & Thresholds").setFontSize(16).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2, 1).setValue("Use this guide to understand the color coding and thresholds in your report tabs.")
    .setFontSize(11).setFontFamily("Arial").setFontColor("#555555");

  var row = 4;

  // --- Section 1: Total Pending BKer ---
  ws.getRange(row, 1).setValue("Total Pending BKer Items").setFontSize(13).setFontWeight("bold").setFontColor("#0A2443");
  row++;
  var pendHeaders = ["Color", "Threshold", "What It Means"];
  ws.getRange(row, 1, 1, 3).setValues([pendHeaders]);
  formatHeaderRow(ws, 3, row);
  row++;
  var pendRows = [
    ["", "100+", "Critical — this BK has a severe backlog that needs immediate intervention"],
    ["", "50–99", "High — significant backlog, should be a priority in 1:1s"],
    ["", "20–49", "Elevated — worth monitoring and coaching on"],
    ["", "0", "Clear — no items pending, BK is current"]
  ];
  ws.getRange(row, 1, pendRows.length, 3).setValues(pendRows);
  ws.getRange(row, 1).setBackground("#FF9999").setFontColor("#9C0006");
  ws.getRange(row + 1, 1).setBackground("#FFC7CE").setFontColor("#9C0006");
  ws.getRange(row + 2, 1).setBackground("#FFEB9C").setFontColor("#9C6500");
  ws.getRange(row + 3, 1).setBackground("#C6EFCE").setFontColor("#006100");
  formatDataRowsAt(ws, pendRows.length, 3, row);
  row += pendRows.length + 1;

  // --- Section 2: BK Response Time ---
  ws.getRange(row, 1).setValue("BK Response Time (days)").setFontSize(13).setFontWeight("bold").setFontColor("#0A2443");
  row++;
  ws.getRange(row, 1).setValue("Colored relative to your team average. Division average shown for additional context.")
    .setFontSize(10).setFontColor("#555555");
  row++;
  ws.getRange(row, 1, 1, 3).setValues([["Color", "Threshold", "What It Means"]]);
  formatHeaderRow(ws, 3, row);
  row++;
  var bkRows = [
    ["", "50%+ above team avg", "Significantly slow — needs focused coaching or workload review"],
    ["", "20%+ above team avg", "Above average — monitor and discuss in 1:1"],
    ["", "Near team avg", "Normal range — no action needed"],
    ["", "20%+ below team avg", "Fast responder — recognize and maintain"]
  ];
  ws.getRange(row, 1, bkRows.length, 3).setValues(bkRows);
  ws.getRange(row, 1).setBackground("#FF9999").setFontColor("#9C0006");
  ws.getRange(row + 1, 1).setBackground("#FFC7CE").setFontColor("#9C0006");
  ws.getRange(row + 2, 1).setBackground("#FFFFFF").setFontColor("#333333");
  ws.getRange(row + 3, 1).setBackground("#C6EFCE").setFontColor("#006100");
  formatDataRowsAt(ws, bkRows.length, 3, row);
  row += bkRows.length + 1;

  // --- Section 3: Aging / Risk Level ---
  ws.getRange(row, 1).setValue("Aging Risk Levels").setFontSize(13).setFontWeight("bold").setFontColor("#0A2443");
  row++;
  ws.getRange(row, 1, 1, 3).setValues([["Color", "Threshold", "What It Means"]]);
  formatHeaderRow(ws, 3, row);
  row++;
  var agingRows = [
    ["🔴 CRITICAL", "180+ days", "Oldest request is 6+ months old — highest priority, escalation may be needed"],
    ["🟠 HIGH", "90–179 days", "Oldest request is 3–6 months — needs active outreach and a plan"],
    ["🟡 ELEVATED", "60–89 days", "Oldest request is 2–3 months — should be on your radar"],
    ["🔵 MONITOR", "30–59 days", "Oldest request is 1–2 months — check in during regular reviews"],
    ["⚪ LOW", "Under 30 days", "Recent requests — normal workflow"]
  ];
  ws.getRange(row, 1, agingRows.length, 3).setValues(agingRows);
  ws.getRange(row, 1).setBackground("#FF9999").setFontColor("#9C0006");
  ws.getRange(row + 1, 1).setBackground("#FFC7CE").setFontColor("#9C0006");
  ws.getRange(row + 2, 1).setBackground("#FFEB9C").setFontColor("#9C6500");
  ws.getRange(row + 3, 1).setBackground("#D6EAF8").setFontColor("#1B4F72");
  ws.getRange(row + 4, 1).setBackground("#FFFFFF").setFontColor("#333333");
  formatDataRowsAt(ws, agingRows.length, 3, row);
  row += agingRows.length + 1;

  // --- Section 4: Days Since Contact ---
  ws.getRange(row, 1).setValue("Days Since Last Contact").setFontSize(13).setFontWeight("bold").setFontColor("#0A2443");
  row++;
  ws.getRange(row, 1, 1, 3).setValues([["Color", "Threshold", "What It Means"]]);
  formatHeaderRow(ws, 3, row);
  row++;
  var contactRows = [
    ["No Contact", "Never contacted", "No Salesforce activity recorded for this org — needs first outreach"],
    ["", "30+ days", "Stale — it's been over a month since last contact"],
    ["", "15–30 days", "Getting stale — may need a follow-up soon"],
    ["", "0–7 days", "Recent contact — outreach is current"]
  ];
  ws.getRange(row, 1, contactRows.length, 3).setValues(contactRows);
  ws.getRange(row, 1).setBackground("#FF9999").setFontColor("#9C0006");
  ws.getRange(row + 1, 1).setBackground("#FFC7CE").setFontColor("#9C0006");
  ws.getRange(row + 2, 1).setBackground("#FFEB9C").setFontColor("#9C6500");
  ws.getRange(row + 3, 1).setBackground("#C6EFCE").setFontColor("#006100");
  formatDataRowsAt(ws, contactRows.length, 3, row);
  row += contactRows.length + 1;

  // --- Section 5: WoW Tiers ---
  ws.getRange(row, 1).setValue("Week-over-Week Tiers").setFontSize(13).setFontWeight("bold").setFontColor("#0A2443");
  row++;
  ws.getRange(row, 1).setValue("Compares current pending count vs. the last snapshot taken on a different day.")
    .setFontSize(10).setFontColor("#555555");
  row++;
  ws.getRange(row, 1, 1, 3).setValues([["Tier", "Logic", "What It Means"]]);
  formatHeaderRow(ws, 3, row);
  row++;
  var wowRows = [
    ["✅ Completed", "Pending → 0, aging didn't increase", "BK cleared all items properly — great work"],
    ["🍒 Cherry Picking", "Pending → 0, but aging increased", "BK cleared easy/new items but skipped the oldest — coach on prioritizing old requests first"],
    ["📉 Partial Progress", "Pending decreased, not yet 0", "BK made progress but still has work to do — encourage continued effort"],
    ["⛔ Zero Movement", "Pending unchanged", "No change — BK may need a nudge or may be stuck on something"],
    ["🔴 Got Worse", "Pending increased", "More items piling up — needs immediate attention and a plan"]
  ];
  ws.getRange(row, 1, wowRows.length, 3).setValues(wowRows);
  ws.getRange(row, 1).setBackground("#C6EFCE").setFontColor("#006100");
  ws.getRange(row + 1, 1).setBackground("#F4CCCC").setFontColor("#783F04");
  ws.getRange(row + 2, 1).setBackground("#FFEB9C").setFontColor("#9C6500");
  ws.getRange(row + 3, 1).setBackground("#FFC7CE").setFontColor("#9C0006");
  ws.getRange(row + 4, 1).setBackground("#FF9999").setFontColor("#9C0006");
  formatDataRowsAt(ws, wowRows.length, 3, row);
  row += wowRows.length + 1;

  // --- Section 6: Intro Meeting Status ---
  ws.getRange(row, 1).setValue("Intro Meeting Status").setFontSize(13).setFontWeight("bold").setFontColor("#0A2443");
  row++;
  ws.getRange(row, 1).setValue("Appears in the Org Detail section on Team Snapshot. Shows the status of each pro's intro/demo meeting.")
    .setFontSize(10).setFontColor("#555555");
  row++;
  ws.getRange(row, 1, 1, 3).setValues([["Color", "Status", "What It Means"]]);
  formatHeaderRow(ws, 3, row);
  row++;
  var obLegendRows = [
    ["Good Standing", "Attended / Booked / Re-Scheduled", "Intro meeting is on track — pro has a scheduled or completed session"],
    ["Needs Action", "Missed / Cancelled", "Pro still needs an intro meeting scheduled — follow up to get them rebooked"],
    ["Unknown", "Unrecognized status", "Status value not recognized — check the record directly"],
    ["(no row)", "Not in intro meeting data", "This org has no intro meeting record — may not need one, or may be missing"]
  ];
  ws.getRange(row, 1, obLegendRows.length, 3).setValues(obLegendRows);
  ws.getRange(row, 1).setBackground("#C6EFCE").setFontColor("#006100");
  ws.getRange(row + 1, 1).setBackground("#FFC7CE").setFontColor("#9C0006");
  ws.getRange(row + 2, 1).setBackground("#FFEB9C").setFontColor("#9C6500");
  ws.getRange(row + 3, 1).setBackground("#FFFFFF").setFontColor("#333333");
  formatDataRowsAt(ws, obLegendRows.length, 3, row);
  row += obLegendRows.length + 1;

  // --- Section 7: Pro Responsiveness ---
  ws.getRange(row, 1).setValue("Pro Responsiveness Flags").setFontSize(13).setFontWeight("bold").setFontColor("#0A2443");
  row++;
  ws.getRange(row, 1).setValue("These flags appear in the Org Detail and Outreach Gap sections to help you understand whether delays are on the BK or the Pro.")
    .setFontSize(10).setFontColor("#555555");
  row++;
  ws.getRange(row, 1, 1, 3).setValues([["Flag", "Logic", "What It Means"]]);
  formatHeaderRow(ws, 3, row);
  row++;
  var proRows = [
    ["Unresponsive Pro", "Open requests > 0 but Pending BKer = 0", "The BK sent requests but the Pro hasn't completed any of them — this is NOT a BK problem. Focus outreach on getting the Pro to respond."],
    ["Slow Pro", "Pro response time is 50%+ above division avg", "The Pro takes significantly longer than average to respond — may need extra follow-up or a different outreach approach."],
    ["(blank)", "Normal", "Pro is responding at a normal rate — any pending items are on the BK to complete."]
  ];
  ws.getRange(row, 1, proRows.length, 3).setValues(proRows);
  ws.getRange(row, 1).setBackground("#E8DAEF").setFontColor("#4A235A");
  ws.getRange(row + 1, 1).setBackground("#FCF3CF").setFontColor("#7D6608");
  ws.getRange(row + 2, 1).setBackground("#FFFFFF").setFontColor("#333333");
  formatDataRowsAt(ws, proRows.length, 3, row);
  row += proRows.length + 1;

  // --- Section: Chat Engagement (v5.5) ---
  ws.getRange(row, 1).setValue("Chat Engagement (Intercom)").setFontSize(13).setFontWeight("bold").setFontColor("#0A2443");
  row++;
  ws.getRange(row, 1).setValue("Two columns near the end of Org Detail track Intercom chat activity from the last 30 days. Data is pulled from the MBO Data Source workbook.")
    .setFontSize(10).setFontColor("#555555");
  row++;

  ws.getRange(row, 1, 1, 3).setValues([["Column", "Threshold", "What It Means"]]);
  formatHeaderRow(ws, 3, row);
  row++;
  var chatRows = [
    ["Chat Replies (30d)", "3+ replies", "Active engagement — pro is responsive and BK is working the relationship"],
    ["Chat Replies (30d)", "1-2 replies", "Minimal engagement — worth a check-in"],
    ["Chat Replies (30d)", "0 replies", "No chat activity in last 30 days — consider reaching out"],
    ["Chat Days Since Reply", "No Chat", "Never had a tracked Intercom chat reply — new or non-chat relationship"],
    ["Chat Days Since Reply", "0-7 days", "Fresh — recent Intercom contact"],
    ["Chat Days Since Reply", "8-30 days", "Normal range"],
    ["Chat Days Since Reply", "31-90 days", "Getting stale"],
    ["Chat Days Since Reply", "90+ days", "Stale — last chat reply was over 3 months ago"]
  ];
  ws.getRange(row, 1, chatRows.length, 3).setValues(chatRows);
  // Color the threshold column per row
  ws.getRange(row,     2).setBackground("#C6EFCE").setFontColor("#006100");
  ws.getRange(row + 1, 2).setBackground("#FFEB9C").setFontColor("#9C6500");
  ws.getRange(row + 2, 2).setBackground("#FFC7CE").setFontColor("#9C0006");
  ws.getRange(row + 3, 2).setBackground("#FF9999").setFontColor("#9C0006").setFontWeight("bold");
  ws.getRange(row + 4, 2).setBackground("#C6EFCE").setFontColor("#006100");
  ws.getRange(row + 5, 2).setBackground("#FFFFFF").setFontColor("#333333");
  ws.getRange(row + 6, 2).setBackground("#FFC7CE").setFontColor("#9C0006");
  ws.getRange(row + 7, 2).setBackground("#FF9999").setFontColor("#9C0006").setFontWeight("bold");
  formatDataRowsAt(ws, chatRows.length, 3, row);
  row += chatRows.length + 1;

  // --- Section: 30-Day First Contact (v5.5) ---
  ws.getRange(row, 1).setValue("30-Day First Contact").setFontSize(13).setFontWeight("bold").setFontColor("#0A2443");
  row++;
  ws.getRange(row, 1).setValue("Measures whether the pro had their first demo or intro meeting within 30 days of being won. Critical onboarding metric — late or missed first contact correlates strongly with churn risk.")
    .setFontSize(10).setFontColor("#555555");
  row++;
  ws.getRange(row, 1, 1, 3).setValues([["Status", "Logic", "What It Means"]]);
  formatHeaderRow(ws, 3, row);
  row++;
  var fcRows = [
    ["✅ On Time", "First demo within 30 days of win", "Onboarding hit on schedule — best case"],
    ["⚠️ Late (Nd)", "First demo > 30 days after win", "Onboarding happened, but late. Number shows days from win to first demo"],
    ["🔴 No Contact", "Won >30 days ago, no demo on record", "Pro was won, BK never made first contact — investigate immediately"],
    ["⏳ Pending", "Won within last 30 days, no demo yet", "Still in the 30-day window — schedule the intro meeting"],
    ["(blank)", "No win date on record", "Org pre-dates Asana tracking; can't compute"]
  ];
  ws.getRange(row, 1, fcRows.length, 3).setValues(fcRows);
  ws.getRange(row,     1).setBackground("#C6EFCE").setFontColor("#006100");
  ws.getRange(row + 1, 1).setBackground("#FFEB9C").setFontColor("#9C6500").setFontWeight("bold");
  ws.getRange(row + 2, 1).setBackground("#FF9999").setFontColor("#9C0006").setFontWeight("bold");
  ws.getRange(row + 3, 1).setBackground("#D6EAF8").setFontColor("#1B4F72");
  ws.getRange(row + 4, 1).setBackground("#FFFFFF").setFontColor("#333333");
  formatDataRowsAt(ws, fcRows.length, 3, row);

  // Column widths
  ws.setColumnWidth(1, 160);
  ws.setColumnWidth(2, 220);
  ws.setColumnWidth(3, 500);
  ws.setFrozenRows(3);
}

// ============================================================
// BLITZ SCORECARD — Master tab (all teams)
// ============================================================
// Rolling 2-week window. Scores outbound call activity per TL:
//   Attempt logged (outbound call, any duration)  = 2 pts
//   Contact made (outbound call >= 60s)           = 3 pts  (replaces attempt pts — not additive)
//   Org fully resolved (totalPending = 0)         = 5 pts  (per org, once per window)
// Points are per-org per-window — an org can only score once per tier per window.
// ============================================================
var BLITZ_WINDOW_DAYS    = 14;   // Rolling window length
var BLITZ_PTS_ATTEMPT    = 2;    // Outbound call logged (any duration)
var BLITZ_PTS_CONTACT    = 3;    // Outbound call >= CALL_CONTACT_THRESHOLD_SECONDS
var BLITZ_PTS_RESOLVED   = 5;    // Org totalPending reached 0
var BLITZ_PTS_BK_CLEARED = 1;    // BK: each pending item cleared vs prior snapshot (WoW)

function computeBlitzScores(records, commsData, prevSnapshot) {
  var today = new Date();
  today.setHours(0, 0, 0, 0);
  var windowStart = new Date(today.getTime() - BLITZ_WINDOW_DAYS * 24 * 60 * 60 * 1000);

  // Build per-TL scores (TL call layer)
  var tlScores = {};  // groupKey → { attempts, contacts, resolved, totalPts, orgDetails[] }

  for (var i = 0; i < records.length; i++) {
    var r = records[i];
    var tlEmail = r.tlEmail;
    if (!tlEmail || tlEmail === "" || tlEmail === "null") continue;
    var info = TL_INFO[tlEmail] || {};
    var scoreKey = getTeamGroupKey(tlEmail);

    if (!tlScores[scoreKey]) {
      var pair = PAIR_GROUPS[scoreKey];
      tlScores[scoreKey] = {
        tlName: pair ? pair.baName + " / " + pair.pmName : (info.name || shortName(scoreKey)),
        manager: info.manager || getManager(scoreKey),
        attempts: 0, contacts: 0, resolved: 0,
        attemptPts: 0, contactPts: 0, resolvedPts: 0, totalPts: 0,
        orgDetails: [],
        // BK layer
        bkScores: {}  // bkName → { cleared, pts }
      };
    }
    var ts = tlScores[scoreKey];

    // --- TL call layer ---
    var orgComms = commsData.byOrg[r.orgId];
    var orgAttempt = false, orgContact = false;
    var lastCallInWindow = null;

    if (orgComms && orgComms.rawCalls) {
      for (var j = 0; j < orgComms.rawCalls.length; j++) {
        var call = orgComms.rawCalls[j];
        if (call.direction !== "outbound") continue;
        if (!call.date || call.date < windowStart) continue;
        orgAttempt = true;
        if (call.isContact || (call.duration !== null && call.duration >= CALL_CONTACT_THRESHOLD_SECONDS)) {
          orgContact = true;
        }
        if (!lastCallInWindow || call.date > lastCallInWindow) lastCallInWindow = call.date;
      }
    }

    var orgPts = 0;
    var orgTier = "";
    if (orgContact) {
      ts.contacts++;
      orgPts = BLITZ_PTS_CONTACT;
      orgTier = "✅ Contact Made";
      ts.contactPts += orgPts;
    } else if (orgAttempt) {
      ts.attempts++;
      orgPts = BLITZ_PTS_ATTEMPT;
      orgTier = "📞 Attempt";
      ts.attemptPts += orgPts;
    }

    if (r.totalPending === 0 && orgAttempt) {
      ts.resolved++;
      orgPts += BLITZ_PTS_RESOLVED;
      orgTier += " + 🏆 Resolved";
      ts.resolvedPts += BLITZ_PTS_RESOLVED;
    }

    if (orgAttempt) {
      ts.totalPts += orgPts;
      ts.orgDetails.push({
        bkName: r.bkName, orgName: r.name, orgId: r.orgId,
        tier: orgTier, pts: orgPts,
        lastCall: lastCallInWindow, pending: r.totalPending, aging: r.worstOldest
      });
    }

    // --- BK pending reduction layer ---
    // Score each BK on how many pending items they cleared vs prior snapshot
    if (prevSnapshot && prevSnapshot.records) {
      var prev = prevSnapshot.records[r.orgId];
      var bk = r.bkName || "(none)";
      if (!ts.bkScores[bk]) {
        ts.bkScores[bk] = { bkName: bk, orgsImproved: 0, itemsCleared: 0, pts: 0 };
      }
      if (prev && prev.totalPending > r.totalPending) {
        var cleared = prev.totalPending - r.totalPending;
        ts.bkScores[bk].orgsImproved++;
        ts.bkScores[bk].itemsCleared += cleared;
        ts.bkScores[bk].pts += cleared * BLITZ_PTS_BK_CLEARED;
        ts.totalPts += cleared * BLITZ_PTS_BK_CLEARED;
      }
    }
  }
  return tlScores;
}



// ============================================================
// TL DETAIL TABS (master workbook) — v5.4
// ============================================================
// One tab per team group (paired BA/PM share one tab; solo TLs have their own).
// BK Summary excludes MDS orgs; Sr. BK section shows immediately below.
// DAO orgs shown in Org Detail with label; suppressed from Needs Attention.
// Status column shows DAO / MDS label.
// Needs Attention uses daysSinceEngagement (call/chat) for the 📞 flag.
// ============================================================

function writeUnassignedOrgs(ss, records) {
  var orphaned = records.filter(function(r) {
    return r.manager === "Other" || r.tlName === "Unknown" || !r.bkEmail || r.bkEmail === "" || r.bkEmail === "null";
  });

  if (orphaned.length === 0) return;  // No orphans — skip tab

  orphaned.sort(function(a, b) { return b.totalPending - a.totalPending; });

  // v5.5: aggregate orphan TLs (departed/unknown) so they're surfaced prominently
  var orphanTLs = summarizeOrphanTLs(records);

  var ws = getOrCreateSheet(ss, "Unassigned Orgs");
  ws.getRange(1, 1).setValue("Unassigned / Orphaned Orgs (" + orphaned.length + ")")
    .setFontSize(14).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2, 1).setValue("Orgs with unrecognized TL, blank BK, or outside roster — these fall through the cracks")
    .setFontSize(11).setFontFamily("Arial").setFontColor("#555555");

  var nextRow = 4;

  // ─── Orphan TL callout ─────────────────────────────────────────
  // If any TL emails appear in source data but aren't in our roster (e.g., departed TLs
  // whose orgs haven't been reassigned), surface them prominently. These distort metrics.
  if (orphanTLs.length > 0) {
    ws.getRange(nextRow, 1).setValue(
      "🚨 Orphan TLs in source data — orgs tagged to people not in current roster (likely departed; reassign in source):")
      .setFontSize(11).setFontWeight("bold").setFontColor("#9C0006").setBackground("#FFC7CE");
    nextRow++;
    var orphanH = ["Orphan TL Email", "Display Name", "Orgs Affected", "Total Pending", "Worst Aging (days)"];
    ws.getRange(nextRow, 1, 1, orphanH.length).setValues([orphanH]);
    formatHeaderRow(ws, orphanH.length, nextRow);
    nextRow++;
    var orphanRows = [];
    for (var i = 0; i < orphanTLs.length; i++) {
      var o = orphanTLs[i];
      orphanRows.push([o.tlEmail, o.tlName, o.count, o.totalPending, o.worstAging || ""]);
    }
    ws.getRange(nextRow, 1, orphanRows.length, orphanH.length).setValues(orphanRows);
    var orphanRange = ws.getRange(nextRow, 1, orphanRows.length, orphanH.length);
    var orBgs = orphanRange.getBackgrounds();
    var orFcs = orphanRange.getFontColors();
    var orFws = orphanRange.getFontWeights();
    for (var i = 0; i < orphanRows.length; i++) {
      orBgs[i][2] = "#FFEB9C"; orFcs[i][2] = "#9C6500"; orFws[i][2] = "bold";
      if (orphanRows[i][3] > 0) { orBgs[i][3] = "#FFC7CE"; orFcs[i][3] = "#9C0006"; }
    }
    orphanRange.setBackgrounds(orBgs).setFontColors(orFcs).setFontWeights(orFws);
    formatDataRowsAt(ws, orphanRows.length, orphanH.length, nextRow);
    nextRow += orphanRows.length + 2;
  }

  var headers = ["Issue", "TL Email", "BK Email", "Org Name", "Org ID",
    "Total Pending", "Worst Aging", "Doc Pending", "Txn Pending"];
  ws.getRange(nextRow, 1, 1, headers.length).setValues([headers]);
  formatHeaderRow(ws, headers.length, nextRow);
  var detailStart = nextRow + 1;

  var rows = [];
  for (var i = 0; i < orphaned.length; i++) {
    var r = orphaned[i];
    var issues = [];
    if (r.manager === "Other") issues.push("TL not in roster");
    if (r.tlName === "Unknown" || !r.tlEmail || r.tlEmail === "" || r.tlEmail === "null") issues.push("No TL assigned");
    if (!r.bkEmail || r.bkEmail === "" || r.bkEmail === "null") issues.push("No BK assigned");
    rows.push([
      issues.join(", "), r.tlEmail || "", r.bkEmail || "",
      r.name, r.orgId, r.totalPending,
      r.worstOldest !== null ? r.worstOldest : "",
      r.docPending, r.txnPending
    ]);
  }

  if (rows.length > 0) {
    ws.getRange(detailStart, 1, rows.length, headers.length).setValues(rows);

    var range = ws.getRange(detailStart, 1, rows.length, headers.length);
    var bgs = range.getBackgrounds();
    var fcs = range.getFontColors();
    var fws = range.getFontWeights();
    for (var i = 0; i < rows.length; i++) {
      if (rows[i][5] > 0) { bgs[i][5] = "#FFC7CE"; fcs[i][5] = "#9C0006"; }
      if (rows[i][0].indexOf("No TL") >= 0 && rows[i][0].indexOf("No BK") >= 0) {
        bgs[i][0] = "#FF9999"; fcs[i][0] = "#9C0006"; fws[i][0] = "bold";
      } else {
        bgs[i][0] = "#FFEB9C"; fcs[i][0] = "#9C6500";
      }
    }
    range.setBackgrounds(bgs).setFontColors(fcs).setFontWeights(fws);
    formatDataRowsAt(ws, rows.length, headers.length, detailStart);
  }

  ws.setFrozenRows(2);  // Just the title block (orphan section makes detail row position variable)
  autoResizeColumns(ws, headers.length);
  setColumnWidthsSafe(ws, [{col:2,width:160},{col:3,width:140},{col:4,width:200},{col:5,width:80},
    {col:11,width:180},{col:12,width:220},{col:13,width:110},{col:16,width:120}]);
}

// ============================================================
// RETENTION RISK TAB — Master view of all cancellation cases
// ============================================================
function writeRetentionRisk(ss, records, retentionData) {
  retentionData = retentionData || {};
  var ws = getOrCreateSheet(ss, "Retention Risk");

  ws.getRange(1, 1).setValue("Retention Risk — All Cancellation Cases")
    .setFontSize(16).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2, 1).setValue("All-time cases from Retention_Raw. Open cases flagged red. " +
    "Orgs with open cases AND pending BKer items are the highest priority.")
    .setFontSize(11).setFontFamily("Arial").setFontColor("#555555");

  // Sort: orgs with open cases first, then by open case count desc, then by oldest open date
  var retRecs = records.filter(function(r) { return r.retentionTotalCases > 0; });
  retRecs.sort(function(a, b) {
    if (a.retentionRisk && !b.retentionRisk) return -1;
    if (!a.retentionRisk && b.retentionRisk) return 1;
    if (a.retentionRisk && b.retentionRisk) {
      // Both open: sort by open case count desc, then oldest open date asc
      if (b.retentionOpenCases !== a.retentionOpenCases)
        return b.retentionOpenCases - a.retentionOpenCases;
      var aOld = a.retentionOldestOpen ? a.retentionOldestOpen.getTime() : 0;
      var bOld = b.retentionOldestOpen ? b.retentionOldestOpen.getTime() : 0;
      return aOld - bOld;
    }
    return b.retentionTotalCases - a.retentionTotalCases;
  });

  var headers = [
    "Manager", "Team Lead", "Bookkeeper", "Org Name", "Org ID",
    "Open Cases", "Closed Cases", "Total Cases",
    "Oldest Open", "Most Recent Case", "Cancellation Reason", "Cancellation Notes",
    "Plan Type", "Pending BKer", "Worst Aging", "⚠️ Overlap Risk"
  ];
  ws.getRange(4, 1, 1, headers.length).setValues([headers]);
  formatHeaderRow(ws, headers.length, 4);

  var rows = [];
  for (var i = 0; i < retRecs.length; i++) {
    var r = retRecs[i];
    var overlapRisk = (r.retentionRisk && r.totalPending > 0) ? "🚨 CRITICAL" :
                      r.retentionRisk ? "⚠️ Open Case" :
                      r.totalPending > 0 ? "📋 Pending Only" : "";
    var ret = retentionData ? retentionData[r.orgId] : null;
    rows.push([
      r.manager, r.tlName, r.bkName, r.name, r.orgId,
      r.retentionOpenCases, r.retentionClosedCases, r.retentionTotalCases,
      safeFormatDate(r.retentionOldestOpen),
      safeFormatDate(r.retentionNewestCase),
      r.retentionReason,
      ret ? ret.cancellationNotes.join("; ") : "",
      ret ? ret.planType : "",
      r.totalPending,
      r.worstOldest !== null ? r.worstOldest : "",
      overlapRisk
    ]);
  }

  if (rows.length > 0) {
    ws.getRange(5, 1, rows.length, headers.length).setValues(rows);
    // Col indexes: Manager(0) TL(1) BK(2) OrgName(3) OrgId(4)
    //   OpenCases(5) ClosedCases(6) TotalCases(7) OldestOpen(8) MostRecent(9)
    //   Reason(10) Notes(11) PlanType(12) Pending(13) WorstAging(14) OverlapRisk(15)
    setPlainNumberFormat(ws, 5, rows.length, [6, 7, 8, 14, 15]);

    var range = ws.getRange(5, 1, rows.length, headers.length);
    var bgs = range.getBackgrounds();
    var fcs = range.getFontColors();
    var fws = range.getFontWeights();
    for (var i = 0; i < rows.length; i++) {
      // Open Cases (index 5) — red if > 0
      if (rows[i][5] > 0) { bgs[i][5] = "#FF9999"; fcs[i][5] = "#9C0006"; fws[i][5] = "bold"; }
      // Overlap Risk (index 15)
      var ov = rows[i][15];
      if (ov === "🚨 CRITICAL") {
        for (var c = 0; c < headers.length; c++) bgs[i][c] = "#FFC7CE";
        fcs[i][15] = "#9C0006"; fws[i][15] = "bold";
      } else if (ov === "⚠️ Open Case") {
        bgs[i][15] = "#FFEB9C"; fcs[i][15] = "#9C6500"; fws[i][15] = "bold";
      } else if (ov === "📋 Pending Only") {
        bgs[i][15] = "#D6EAF8"; fcs[i][15] = "#1B4F72";
      }
      // Pending BKer (index 13)
      var pend = rows[i][13];
      if (pend >= 100) { bgs[i][13] = "#FF9999"; fcs[i][13] = "#9C0006"; fws[i][13] = "bold"; }
      else if (pend >= 50) { bgs[i][13] = "#FFC7CE"; fcs[i][13] = "#9C0006"; }
      else if (pend >= 20) { bgs[i][13] = "#FFEB9C"; fcs[i][13] = "#9C6500"; }
      // Manager color
      if (rows[i][0] === "Judy") bgs[i][0] = "#D6EAF8";
      else if (rows[i][0] === "Karen") bgs[i][0] = "#E8DAEF";
    }
    range.setBackgrounds(bgs).setFontColors(fcs).setFontWeights(fws);
    formatDataRowsAt(ws, rows.length, headers.length, 5);
  }

  ws.setFrozenRows(4);
  ws.setColumnWidth(1, 80);
  ws.setColumnWidth(4, 200);
  ws.setColumnWidth(11, 250);
  ws.setColumnWidth(14, 130);
  for (var c = 5; c <= 10; c++) ws.setColumnWidth(c, 110);
  for (var c = 12; c <= 13; c++) ws.setColumnWidth(c, 110);
}


// ============================================================================
// ⚠️  DRIFT WARNING — KEEP IN SYNC WITH writeTLSnapshotTab() ⚠️
// ============================================================================
// This function and writeTLSnapshotTab (line ~8900) BOTH render the same TL view:
//   - writeTLDetailTabs    → renders into Judy's MASTER workbook (per-TL tabs)
//   - writeTLSnapshotTab   → renders into each TL's DISTRIBUTED workbook
//
// They started as the same code, then diverged. The two-paths design is fragile —
// every column/format/filter change MUST be applied to BOTH or distributed sheets
// will silently drift from master (org counts off, columns blank, colors wrong).
//
// If you change ANYTHING in this function, search for the matching block in
// writeTLSnapshotTab and apply the same change. Symptoms of forgetting:
//   - Org counts differ between master and distributed
//   - Columns show data in one but not the other
//   - Color thresholds fire differently
//
// Long-term fix: extract shared rendering helpers and call from both. Until then,
// treat these two functions as a synchronized pair, NOT independent code.
// ============================================================================
function writeTLDetailTabs(ss, records, commsData, divStats, wowClassified, prevSnapshot, retentionData, allDetachRecords) {
  retentionData = retentionData || {};
  allDetachRecords = allDetachRecords || [];  // v5.5.10.5 — for Detached Accounts section

  // Build unique team groups
  var tabMap = {};
  for (var i = 0; i < ALL_TEAM.length; i++) {
    var t = ALL_TEAM[i];
    var groupKey = getTeamGroupKey(t.email);
    if (tabMap[groupKey]) continue;
    var pair = PAIR_GROUPS[groupKey];
    if (pair) {
      tabMap[groupKey] = {
        tabName: pair.baName + " & " + pair.pmName,
        emails: [pair.baEmail, pair.pmEmail],
        baName: pair.baName, pmName: pair.pmName,
        manager: TL_INFO[pair.baEmail] ? TL_INFO[pair.baEmail].manager : "Other"
      };
    } else {
      var info = TL_INFO[t.email] || {};
      tabMap[groupKey] = {
        tabName: info.name || shortName(t.email),
        emails: [t.email],
        baName: info.name || shortName(t.email), pmName: null,
        manager: info.manager || "Other"
      };
    }
  }

  var tlInData = {};
  for (var i = 0; i < records.length; i++) {
    var r = records[i];
    if (!r.tlEmail || r.tlEmail === "" || r.tlEmail === "null") continue;
    tlInData[getTeamGroupKey(r.tlEmail)] = true;
  }

  var tabKeys = Object.keys(tabMap).filter(function(k) { return tlInData[k]; });
  tabKeys.sort(function(a, b) {
    var ma = tabMap[a].manager, mb = tabMap[b].manager;
    if (ma < mb) return -1; if (ma > mb) return 1;
    return tabMap[a].tabName < tabMap[b].tabName ? -1 : 1;
  });

  for (var t = 0; t < tabKeys.length; t++) {
    var groupKey = tabKeys[t];
    var tab = tabMap[groupKey];

    var tlRecs = records.filter(function(r) {
      return getTeamGroupKey(r.tlEmail) === groupKey;
    });
    if (tlRecs.length < 3) continue;

    var tabName = tab.tabName;
    if (tabName.length > 100) tabName = tabName.substring(0, 100);
    var ws = getOrCreateSheet(ss, tabName);

    // Title
    var titleSuffix = tab.pmName ? " (BA) & " + tab.pmName + " (PM)" : "";
    ws.getRange(1, 1).setValue(tab.baName + titleSuffix + "  (" + tab.manager + "'s Team)")
      .setFontSize(14).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");

    // v5.5: header counts reflect what THIS TL is accountable for.
    // MDS orgs (Sr. BK assigned) are excluded — Sr. BKs report elsewhere, not to this TL.
    var tp = tlRecs.reduce(function(s, r) {
      return s + (r.orgStatus === "MDS" ? 0 : r.totalPending);
    }, 0);
    var nonMdsCount = 0;
    for (var __i = 0; __i < tlRecs.length; __i++) if (tlRecs[__i].orgStatus !== "MDS") nonMdsCount++;
    ws.getRange(2, 1).setValue("Orgs: " + nonMdsCount + " | BKs: " + countUniqueBKs(tlRecs, true) + " | Pending BKer: " + tp)
      .setFontSize(11).setFontFamily("Arial").setFontColor("#555555");

    ws.getRange(3, 1).setValue("Color Key: \uD83D\uDFE5 Critical (100+/180d+)  \uD83D\uDFE7 High (50+/90d+)  \uD83D\uDFE8 Elevated (20+/60d+)  \uD83D\uDFE9 Good (0/fast)  \uD83D\uDFEA Pro issue  \uD83D\uDCCB See Legend tab")
      .setFontSize(9).setFontFamily("Arial").setFontColor("#888888");

    // --- BK Summary — ACTIVE+DAO orgs only (MDS tracked in Sr. BK section) ---
    var bkG = {}, mdsBkG = {};
    for (var i = 0; i < tlRecs.length; i++) {
      var r = tlRecs[i];
      var bk = r.bkName || "(none)";
      var target = (r.orgStatus === "MDS") ? mdsBkG : bkG;
      if (!target[bk]) {
        target[bk] = { bkName: bk, orgs: 0, docOpen: 0, docPending: 0,
          txnOpen: 0, txnPending: 0, pendingOrgs: 0,
          bkSum: 0, bkCnt: 0, maxOldest: 0, a90: 0, a180: 0 };
      }
      var g = target[bk]; g.orgs++;
      g.docOpen += r.docOpen; g.docPending += r.docPending;
      g.txnOpen += r.txnOpen; g.txnPending += r.txnPending;
      if (r.totalPending > 0) g.pendingOrgs++;
      if (r.avgBkDays !== null) { g.bkSum += r.avgBkDays; g.bkCnt++; }
      if (r.worstOldest !== null) {
        if (r.worstOldest > g.maxOldest) g.maxOldest = r.worstOldest;
        if (r.worstOldest >= 90) g.a90++;
        if (r.worstOldest >= 180) g.a180++;
      }
    }

    var bkH = ["Bookkeeper", "Orgs", "Doc Open", "Doc Pending", "Txn Open", "Txn Pending",
      "Total Open", "Total Pending", "Orgs w/ Pending",
      "Avg BK Response", "Worst Aging", "Orgs 90d+", "Orgs 180d+"];
    ws.getRange(5, 1, 1, bkH.length).setValues([bkH]);
    formatHeaderRow(ws, bkH.length, 5);

    var bkL = Object.keys(bkG).map(function(k) { return bkG[k]; });
    bkL.sort(function(a, b) { return (b.docPending + b.txnPending) - (a.docPending + a.txnPending); });

    var teamBkTotal = 0, teamBkCount = 0;
    for (var i = 0; i < bkL.length; i++) {
      if (bkL[i].bkCnt > 0) { teamBkTotal += bkL[i].bkSum; teamBkCount += bkL[i].bkCnt; }
    }
    var teamAvgBk = teamBkCount > 0 ? teamBkTotal / teamBkCount : null;

    var mdsBkL = Object.keys(mdsBkG).map(function(k) { return mdsBkG[k]; });
    var srBkTotal = 0, srBkCount = 0;
    for (var i = 0; i < mdsBkL.length; i++) {
      if (mdsBkL[i].bkCnt > 0) { srBkTotal += mdsBkL[i].bkSum; srBkCount += mdsBkL[i].bkCnt; }
    }
    var srAvgBk = srBkCount > 0 ? srBkTotal / srBkCount : null;

    var bkR = [];
    for (var i = 0; i < bkL.length; i++) {
      var g = bkL[i];
      bkR.push([g.bkName, g.orgs, g.docOpen, g.docPending, g.txnOpen, g.txnPending,
        g.docOpen + g.txnOpen, g.docPending + g.txnPending, g.pendingOrgs,
        g.bkCnt > 0 ? rd1(g.bkSum / g.bkCnt) : "",
        g.maxOldest > 0 ? g.maxOldest : "", g.a90, g.a180]);
    }

    if (bkR.length > 0) {
      ws.getRange(6, 1, bkR.length, bkH.length).setValues(bkR);
      setPlainNumberFormat(ws, 6, bkR.length, [2,3,4,5,6,7,8,9,11,12,13]);
      var bkRange = ws.getRange(6, 1, bkR.length, bkH.length);
      var bkBgs = bkRange.getBackgrounds();
      var bkFcs = bkRange.getFontColors();
      var bkFws = bkRange.getFontWeights();
      for (var i = 0; i < bkR.length; i++) {
        if (bkR[i][6] > 0) { bkBgs[i][6] = "#D6EAF8"; bkFcs[i][6] = "#1B4F72"; }
        var pend = bkR[i][7];
        if (pend >= 100) { bkBgs[i][7] = "#FF9999"; bkFcs[i][7] = "#9C0006"; bkFws[i][7] = "bold"; }
        else if (pend >= 50) { bkBgs[i][7] = "#FFC7CE"; bkFcs[i][7] = "#9C0006"; }
        else if (pend >= 20) { bkBgs[i][7] = "#FFEB9C"; bkFcs[i][7] = "#9C6500"; }
        else if (pend === 0) { bkBgs[i][7] = "#C6EFCE"; bkFcs[i][7] = "#006100"; }
        var bkResp = bkR[i][9];
        if (bkResp !== "" && teamAvgBk !== null) {
          if (bkResp > teamAvgBk * 1.5) { bkBgs[i][9] = "#FF9999"; bkFcs[i][9] = "#9C0006"; bkFws[i][9] = "bold"; }
          else if (bkResp > teamAvgBk * 1.2) { bkBgs[i][9] = "#FFC7CE"; bkFcs[i][9] = "#9C0006"; }
          else if (bkResp <= teamAvgBk * 0.8) { bkBgs[i][9] = "#C6EFCE"; bkFcs[i][9] = "#006100"; }
        }
        if (bkR[i][12] > 0) { bkBgs[i][12] = "#FF9999"; bkFcs[i][12] = "#9C0006"; bkFws[i][12] = "bold"; }
      }
      bkRange.setBackgrounds(bkBgs).setFontColors(bkFcs).setFontWeights(bkFws);
      formatDataRowsAt(ws, bkR.length, bkH.length, 6);
    }

    // Avg reference rows — Team (excl. MDS), Sr. BK (MDS only), Division
    var avgRow = 6 + bkR.length;
    var hasAvgRow = false;
    if (teamAvgBk !== null || srAvgBk !== null || (divStats && divStats.divAvgBkDays !== null)) {
      var refRow = avgRow;
      ws.getRange(refRow, 8).setValue("Team Avg (excl. MDS) \u2192").setFontWeight("bold").setFontColor("#555555").setHorizontalAlignment("right");
      ws.getRange(refRow, 10).setValue(teamAvgBk !== null ? rd1(teamAvgBk) : "N/A").setFontWeight("bold").setFontColor("#0A2443").setBackground("#D6EAF8");
      refRow++;
      if (srAvgBk !== null || mdsBkL.length > 0) {
        ws.getRange(refRow, 8).setValue("Sr. BK Avg (MDS only) \u2192").setFontWeight("bold").setFontColor("#555555").setHorizontalAlignment("right");
        var srBkCell = ws.getRange(refRow, 10);
        srBkCell.setValue(srAvgBk !== null ? rd1(srAvgBk) : "N/A").setFontWeight("bold").setFontColor("#0A2443").setBackground("#E8DAEF");
        if (srAvgBk !== null && srAvgBk > MDS_RESPONSE_FLAG_DAYS) {
          srBkCell.setBackground("#FF9999").setFontColor("#9C0006");
        }
        refRow++;
      }
      ws.getRange(refRow, 8).setValue("Division Avg \u2192").setFontWeight("bold").setFontColor("#555555").setHorizontalAlignment("right");
      ws.getRange(refRow, 10).setValue(divStats && divStats.divAvgBkDays !== null ? rd1(divStats.divAvgBkDays) : "N/A")
        .setFontWeight("bold").setFontColor("#0A2443").setBackground("#F5EEF8");
      avgRow = refRow;
      hasAvgRow = true;
    }

    // --- Sr. BK Section (MDS delivery orgs) — compact summary, one row per Sr. BK ---
    // Full org detail lives in the Sr. BK Scorecard tab in the main workbook.
    var tlMdsRecs = tlRecs.filter(function(r) { return r.orgStatus === "MDS"; });
    var mdsEndRow = avgRow + (hasAvgRow ? 2 : 0);
    if (tlMdsRecs.length > 0) {
      var srSecStart = mdsEndRow + 2;
      ws.getRange(srSecStart - 1, 1)
        .setValue("\uD83D\uDCE6 Sr. BK \u2014 MDS Delivery Orgs (" + tlMdsRecs.length + " orgs, detail in Sr. BK Scorecard tab)")
        .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#4A235A");
      ws.getRange(srSecStart, 1)
        .setValue("You still own Pro outreach. Sr. BK owns pending resolution. \uD83D\uDD34 = avg response > " +
          MDS_RESPONSE_FLAG_DAYS + " days.")
        .setFontSize(9).setFontFamily("Arial").setFontColor("#888888");
      srSecStart++;

      // Aggregate by Sr. BK
      var srSummary = {};
      for (var i = 0; i < tlMdsRecs.length; i++) {
        var r = tlMdsRecs[i];
        var srName = r.bkName || "(none)";
        if (!srSummary[srName]) {
          srSummary[srName] = { name: srName, orgs: 0, totalPending: 0, pendingOrgs: 0,
            bkSum: 0, bkCnt: 0, maxOldest: 0, a90: 0, a180: 0 };
        }
        var s = srSummary[srName];
        s.orgs++;
        s.totalPending += r.totalPending;
        if (r.totalPending > 0) s.pendingOrgs++;
        if (r.avgBkDays !== null) { s.bkSum += r.avgBkDays; s.bkCnt++; }
        if (r.worstOldest !== null) {
          if (r.worstOldest > s.maxOldest) s.maxOldest = r.worstOldest;
          if (r.worstOldest >= 90)  s.a90++;
          if (r.worstOldest >= 180) s.a180++;
        }
      }

      var srH = ["Sr. BK", "Orgs", "Total Pending", "Orgs w/ Pending",
        "Avg BK Response", "Worst Aging", "Orgs 90d+", "Orgs 180d+", "Monthly Flag"];
      ws.getRange(srSecStart, 1, 1, srH.length).setValues([srH]);
      formatHeaderRow(ws, srH.length, srSecStart);
      srSecStart++;

      var srList = Object.keys(srSummary).map(function(k) { return srSummary[k]; });
      srList.sort(function(a, b) { return b.totalPending - a.totalPending; });
      var srRows = [];
      for (var i = 0; i < srList.length; i++) {
        var s = srList[i];
        var avgBkD = s.bkCnt > 0 ? rd1(s.bkSum / s.bkCnt) : null;
        var mdsFlag = (avgBkD !== null && avgBkD > MDS_RESPONSE_FLAG_DAYS) ?
          "\uD83D\uDD34 Overdue (" + avgBkD + "d)" : (avgBkD !== null ? "\u2705 OK" : "\u2014");
        srRows.push([s.name, s.orgs, s.totalPending, s.pendingOrgs,
          avgBkD !== null ? avgBkD : "",
          s.maxOldest > 0 ? s.maxOldest : "",
          s.a90, s.a180, mdsFlag]);
      }
      ws.getRange(srSecStart, 1, srRows.length, srH.length).setValues(srRows);
      setPlainNumberFormat(ws, srSecStart, srRows.length, [2, 3, 4, 5, 6, 7, 8]);

      var srRange = ws.getRange(srSecStart, 1, srRows.length, srH.length);
      var srBgs = srRange.getBackgrounds();
      var srFcs = srRange.getFontColors();
      var srFws = srRange.getFontWeights();
      for (var i = 0; i < srRows.length; i++) {
        srBgs[i][0] = "#F5EEF8";
        var p = srRows[i][2];
        if (p >= 100)     { srBgs[i][2] = "#FF9999"; srFcs[i][2] = "#9C0006"; srFws[i][2] = "bold"; }
        else if (p >= 50) { srBgs[i][2] = "#FFC7CE"; srFcs[i][2] = "#9C0006"; }
        else if (p >= 20) { srBgs[i][2] = "#FFEB9C"; srFcs[i][2] = "#9C6500"; }
        else if (p === 0) { srBgs[i][2] = "#C6EFCE"; srFcs[i][2] = "#006100"; }
        var fl = srRows[i][8];
        if (fl.indexOf("\uD83D\uDD34") >= 0 || fl.indexOf("Overdue") >= 0) {
          srBgs[i][8] = "#FF9999"; srFcs[i][8] = "#9C0006"; srFws[i][8] = "bold";
        } else if (fl.indexOf("\u2705") >= 0 || fl.indexOf("OK") >= 0) {
          srBgs[i][8] = "#C6EFCE"; srFcs[i][8] = "#006100";
        }
        if (srRows[i][7] > 0) { srBgs[i][7] = "#FF9999"; srFcs[i][7] = "#9C0006"; srFws[i][7] = "bold"; }
      }
      srRange.setBackgrounds(srBgs).setFontColors(srFcs).setFontWeights(srFws);
      formatDataRowsAt(ws, srRows.length, srH.length, srSecStart);
      mdsEndRow = srSecStart + srRows.length;
    }

    // --- Detached Accounts Section (v5.5.10.5) ---
    // Mirrored from writeTLSnapshotTab — keep changes in sync.
    // See drift warning at top of writeTLDetailTabs.
    var groupEmailSet_d = {};
    for (var ge_d = 0; ge_d < tab.emails.length; ge_d++) {
      if (tab.emails[ge_d]) groupEmailSet_d[tab.emails[ge_d].toLowerCase()] = true;
    }
    var tlDetachRecs_m = allDetachRecords.filter(function(r) {
      return r.tlEmail && groupEmailSet_d[r.tlEmail.toLowerCase()];
    });
    tlDetachRecs_m.sort(function(a, b) {
      if (a.unbilledWorkRisk !== b.unbilledWorkRisk) return a.unbilledWorkRisk ? -1 : 1;
      var da = a.retentionLatestStatusDate ? new Date(a.retentionLatestStatusDate).getTime() : 0;
      var db = b.retentionLatestStatusDate ? new Date(b.retentionLatestStatusDate).getTime() : 0;
      return db - da;
    });

    if (tlDetachRecs_m.length > 0) {
      var unbilledCount_m = 0;
      for (var dim = 0; dim < tlDetachRecs_m.length; dim++) {
        if (tlDetachRecs_m[dim].unbilledWorkRisk) unbilledCount_m++;
      }

      var detSecStart_m = mdsEndRow + 2;
      var detTitle_m = "🚪 Detached Accounts — Pro has detached or cancelled (" + tlDetachRecs_m.length + " orgs";
      if (unbilledCount_m > 0) detTitle_m += ", ⚠️ " + unbilledCount_m + " unbilled-work risk";
      detTitle_m += ")";
      ws.getRange(detSecStart_m - 1, 1)
        .setValue(detTitle_m)
        .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#7B241C");
      ws.getRange(detSecStart_m, 1)
        .setValue("These pros have left or are leaving. Do not start new outreach. ⚠️ = Pro detached while still owing open/pending work — escalate to manager. " +
          "Status colors: 🟡 still open  🟢 saved  ⚪ canceled-closed.")
        .setFontSize(9).setFontFamily("Arial").setFontColor("#888888");
      detSecStart_m += 1;

      var detH_m = ["Bookkeeper", "Org Name", "Org ID", "Pro Email",
        "Detach Date", "Latest Status", "Cancellation Request",
        "Total Open", "Total Pending", "⚠️ Unbilled Work Risk"];
      ws.getRange(detSecStart_m, 1, 1, detH_m.length).setValues([detH_m]);
      formatHeaderRow(ws, detH_m.length, detSecStart_m);
      detSecStart_m++;

      var detRows_m = [];
      for (var dim = 0; dim < tlDetachRecs_m.length; dim++) {
        var rd = tlDetachRecs_m[dim];
        var detachDate_m = rd.retentionLatestStatusDate ?
          Utilities.formatDate(new Date(rd.retentionLatestStatusDate), Session.getScriptTimeZone(), "yyyy-MM-dd") : "";
        detRows_m.push([
          rd.bkName || "",
          rd.name || "",
          rd.orgId || "",
          rd.proEmail || "",
          detachDate_m,
          rd.retentionLatestStatus || "",
          rd.retentionCancellationRequest || "",
          rd.totalOpen || 0,
          rd.totalPending || 0,
          rd.unbilledWorkRisk ? "⚠️ Yes" : ""
        ]);
      }
      ws.getRange(detSecStart_m, 1, detRows_m.length, detH_m.length).setValues(detRows_m);
      setPlainNumberFormat(ws, detSecStart_m, detRows_m.length, [8, 9]);

      var detRange_m = ws.getRange(detSecStart_m, 1, detRows_m.length, detH_m.length);
      var detBgs_m = detRange_m.getBackgrounds();
      var detFcs_m = detRange_m.getFontColors();
      var detFws_m = detRange_m.getFontWeights();
      for (var dim = 0; dim < detRows_m.length; dim++) {
        var statusLower_m = (detRows_m[dim][5] || "").toString().toLowerCase();
        if (statusLower_m.indexOf("saved") >= 0) {
          detBgs_m[dim][5] = "#C6EFCE"; detFcs_m[dim][5] = "#006100";
        } else if (statusLower_m.indexOf("closed") >= 0 || statusLower_m.indexOf("cancel") >= 0) {
          detBgs_m[dim][5] = "#E0E0E0"; detFcs_m[dim][5] = "#666666";
        } else if (statusLower_m.length > 0) {
          detBgs_m[dim][5] = "#FFEB9C"; detFcs_m[dim][5] = "#9C6500";
        }
        if (detRows_m[dim][9] && detRows_m[dim][9].toString().indexOf("⚠️") >= 0) {
          detBgs_m[dim][9] = "#FF9999"; detFcs_m[dim][9] = "#9C0006"; detFws_m[dim][9] = "bold";
          for (var c = 0; c < detH_m.length; c++) {
            if (c !== 5 && c !== 9 && detBgs_m[dim][c] === "#ffffff") detBgs_m[dim][c] = "#FFF5F5";
          }
        }
      }
      detRange_m.setBackgrounds(detBgs_m).setFontColors(detFcs_m).setFontWeights(detFws_m);
      formatDataRowsAt(ws, detRows_m.length, detH_m.length, detSecStart_m);

      mdsEndRow = detSecStart_m + detRows_m.length;
    }

    // --- BK WoW Summary (if available) ---
    var wowStart = mdsEndRow + 2;
    var wowSectionEnd = wowStart;
    if (wowClassified && prevSnapshot) {
      var teamOrgIds = {}, mdsOrgIds = {};
      for (var i = 0; i < tlRecs.length; i++) {
        teamOrgIds[tlRecs[i].orgId] = true;
        if (tlRecs[i].orgStatus === "MDS") mdsOrgIds[tlRecs[i].orgId] = true;
      }
      // BK WoW excludes MDS orgs — Sr. BKs are not regular BKs
      var teamWow = wowClassified.filter(function(c) {
        return teamOrgIds[c.orgId] && !mdsOrgIds[c.orgId];
      });
      if (teamWow.length > 0) {
        var bkD = {};
        for (var i = 0; i < teamWow.length; i++) {
          var c = teamWow[i], bk = c.bkName || "(none)";
          if (!bkD[bk]) bkD[bk] = { bkName: bk, completed: 0, cherryPick: 0, partial: 0, zeroMov: 0, worse: 0, total: 0, pendNow: 0, pendPrev: 0 };
          var d = bkD[bk]; d.total++; d.pendNow += c.currPend; d.pendPrev += c.prevPend;
          if (c.tier === "Completed") d.completed++;
          else if (c.tier === "Cherry Picking") d.cherryPick++;
          else if (c.tier === "Partial Progress") d.partial++;
          else if (c.tier === "Zero Movement") d.zeroMov++;
          else if (c.tier === "Got Worse") d.worse++;
        }
        ws.getRange(wowStart - 1, 1).setValue("BK Performance \u2014 Week-over-Week (vs " + prevSnapshot.date + ")")
          .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
        var bkWowH = ["Bookkeeper", "Orgs Tracked", "\u2705 Completed", "\uD83C\uDF52 Cherry Pick", "\uD83D\uDCC9 Partial",
          "\u26D4 Zero Mov", "\uD83D\uDD34 Got Worse", "Completion Rate", "Pending (Prev)", "Pending (Curr)", "Net Change"];
        ws.getRange(wowStart, 1, 1, bkWowH.length).setValues([bkWowH]);
        formatHeaderRow(ws, bkWowH.length, wowStart);
        var bkWowL = Object.keys(bkD).map(function(k) { return bkD[k]; });
        bkWowL.sort(function(a, b) { return (a.total > 0 ? a.completed/a.total : 0) - (b.total > 0 ? b.completed/b.total : 0); });
        var bkWowR = [];
        for (var i = 0; i < bkWowL.length; i++) {
          var d = bkWowL[i];
          bkWowR.push([d.bkName, d.total, d.completed, d.cherryPick, d.partial, d.zeroMov, d.worse,
            d.total > 0 ? d.completed/d.total : 0, d.pendPrev, d.pendNow, d.pendNow - d.pendPrev]);
        }
        if (bkWowR.length > 0) {
          ws.getRange(wowStart + 1, 1, bkWowR.length, bkWowH.length).setValues(bkWowR);
          ws.getRange(wowStart + 1, 8, bkWowR.length, 1).setNumberFormat("0.0%");
          var bwRange = ws.getRange(wowStart + 1, 1, bkWowR.length, bkWowH.length);
          var bwBgs = bwRange.getBackgrounds(), bwFcs = bwRange.getFontColors(), bwFws = bwRange.getFontWeights();
          for (var i = 0; i < bkWowR.length; i++) {
            if (bkWowR[i][3] > 0) { bwBgs[i][3] = "#F4CCCC"; bwFcs[i][3] = "#783F04"; bwFws[i][3] = "bold"; }
            if (bkWowR[i][5] > 0) { bwBgs[i][5] = "#FFC7CE"; bwFcs[i][5] = "#9C0006"; }
            if (bkWowR[i][6] > 0) { bwBgs[i][6] = "#FF9999"; bwFcs[i][6] = "#9C0006"; bwFws[i][6] = "bold"; }
            var rate = bkWowR[i][7];
            if (rate >= 1.0) { bwBgs[i][7] = "#C6EFCE"; bwFcs[i][7] = "#006100"; }
            else if (rate >= 0.5) { bwBgs[i][7] = "#FFEB9C"; bwFcs[i][7] = "#9C6500"; }
            else { bwBgs[i][7] = "#FFC7CE"; bwFcs[i][7] = "#9C0006"; }
            if (bkWowR[i][10] > 0) { bwBgs[i][10] = "#FFC7CE"; bwFcs[i][10] = "#9C0006"; }
            else if (bkWowR[i][10] < 0) { bwBgs[i][10] = "#C6EFCE"; bwFcs[i][10] = "#006100"; }
          }
          bwRange.setBackgrounds(bwBgs).setFontColors(bwFcs).setFontWeights(bwFws);
          formatDataRowsAt(ws, bkWowR.length, bkWowH.length, wowStart + 1);
        }
        wowSectionEnd = wowStart + bkWowR.length + 3;
      }
    }

    // --- Needs Attention ---
    // DAO orgs excluded; MDS orgs included (TL owns outreach).
    // 📞 flag uses daysSinceTLEngagement — checks if the ASSIGNED TL personally
    //    had call/chat contact, not just any team member.
    // Responsive pro suppression: if pro is completing requests (totalPending = 0
    //    or avgProDays is low) AND aging < 90d, don't flag for contact gap.
    var naList = [];
    for (var i = 0; i < tlRecs.length; i++) {
      var r = tlRecs[i];
      if (r.orgStatus === "DAO") continue;
      var aging = r.worstOldest !== null ? r.worstOldest : 0;
      var daysSince = r.daysSinceContact;
      var daysTLEngage = r.daysSinceTLEngagement;  // assigned TL's call/chat only
      var noContact = daysSince === null;
      var tlNeverEngaged = daysTLEngage === null;   // TL has never personally called/chatted

      var isCritical = aging >= 180, isHigh = aging >= 90 && aging < 180;
      var isElevated = aging >= 60 && aging < 90, isMonitor = aging >= 30 && aging < 60;
      var isLow = aging > 0 && aging < 30;
      var hasPending = r.totalPending > 0, hasRetention = r.retentionRisk;

      // Responsive pro suppression: pro IS completing requests, aging is moderate,
      // no retention risk → remove from Needs Attention entirely
      var proIsResponsive = r.totalPending === 0 && aging < 90 && !hasRetention;
      if (proIsResponsive) continue;

      var threshold60 = isCritical || isHigh || isElevated;
      var threshold30 = isMonitor || hasPending || hasRetention || isLow;
      var stale60 = noContact || (daysSince !== null && daysSince > 60);
      var stale30 = noContact || (daysSince !== null && daysSince > 30);
      // CRITICAL aging (180d+) ALWAYS qualifies — a recent email about something new
      // does NOT resolve a year-old open request. HIGH + pending also always qualifies.
      var alwaysFlag = isCritical || (isHigh && hasPending);
      // Email-only qualifier: TL has never called/chatted AND aging is significant
      // AND contact has been stale 30d+ — recent email exempts from this flag
      var emailOnlyRisk = tlNeverEngaged && (isCritical || isHigh || isElevated) && stale30;
      if (!alwaysFlag && !(threshold60 && stale60) && !(threshold30 && stale30) && !emailOnlyRisk) continue;

      var score = 0;
      if (hasRetention && hasPending) score += 100;
      if (noContact && isCritical) score += 90;
      else if (noContact && isHigh) score += 85;
      else if (noContact && isElevated) score += 80;
      else if (noContact) score += 70;
      if (isCritical && stale60) score += 60;
      else if (isHigh && stale60) score += 50;
      else if (isElevated && stale60) score += 40;
      else if ((isMonitor || hasPending) && stale30) score += 30;
      else if (hasRetention && stale30) score += 25;
      else if (stale30) score += 10;
      // alwaysFlag orgs that have recent contact still need scoring for sort order
      if (alwaysFlag && !stale30 && !stale60) score += 20;
      // Bonus score for email-only contact on aging orgs — surfaces them higher in the list
      if (tlNeverEngaged && isCritical) score += 35;
      else if (tlNeverEngaged && isHigh) score += 25;
      else if (tlNeverEngaged && isElevated) score += 15;

      // Single top-reason label — most important signal only, sorted by score.
      // TL sees one clear action driver; full context is in Org Detail below.
      var priority;
      if (hasRetention && hasPending)         priority = "\uD83D\uDEA8 Retention + Pending";
      else if (hasRetention)                  priority = "\u26A0\uFE0F Open Retention Case";
      else if (isCritical && tlNeverEngaged)  priority = "\uD83D\uDD34 CRITICAL · No Call/Text/Chat";
      else if (isCritical)                    priority = "\uD83D\uDD34 CRITICAL 180d+";
      else if (isHigh && hasPending && tlNeverEngaged) priority = "\uD83D\uDFE0 HIGH · No Call/Text/Chat";
      else if (isHigh && hasPending)          priority = "\uD83D\uDFE0 HIGH + Pending";
      else if (noContact && isCritical)       priority = "\uD83D\uDCF5 No Contact · CRITICAL";
      else if (noContact && isHigh)           priority = "\uD83D\uDCF5 No Contact · HIGH";
      else if (noContact && isElevated)       priority = "\uD83D\uDCF5 No Contact · ELEVATED";
      else if (noContact)                     priority = "\uD83D\uDCF5 No Contact";
      else if (tlNeverEngaged && (hasPending || isHigh || isCritical)) priority = "\uD83D\uDCDE No Call/Text/Chat";
      else if (daysSince > 60 && isElevated)  priority = "\u23F0 No Contact 60d+ · ELEVATED";
      else if (daysSince > 60)                priority = "\u23F0 No Contact 60d+";
      else if (daysSince > 30 && hasPending)  priority = "\u23F0 No Contact 30d+ · Has Pending";
      else if (daysSince > 30)                priority = "\u23F0 No Contact 30d+";
      else if (hasPending)                    priority = "\uD83D\uDCCB Has Pending";
      else if (isElevated)                    priority = "\uD83D\uDFE1 ELEVATED 60d+";
      else if (isMonitor)                     priority = "\uD83D\uDD35 MONITOR 30d+";
      else                                    priority = "\u2014";
      naList.push({ rec: r, priority: priority, score: score });
    }
    naList.sort(function(a, b) {
      if (b.score !== a.score) return b.score - a.score;
      return (b.rec.worstOldest || 0) - (a.rec.worstOldest || 0);
    });

    var gapStart = wowSectionEnd;
    if (naList.length > 0) {
      ws.getRange(gapStart - 1, 1)
        .setValue("\uD83D\uDEA8 Needs Attention \u2014 " + naList.length + " orgs")
        .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#9C0006");
      var gapH = ["Priority", "Bookkeeper", "Org Name", "Org ID", "Pro Email",
        "Worst Aging", "Total Open", "Total Pending",
        "Last Contact", "Days Since", "Last Contact\n(Call/Text/Chat)", "Days Since\n(C/T/C)",
        "Type", "Duration (s)\n(if call)", "Contacts Made", "Total Outreach", "Pro Status", "Retention Risk", "Most Recent Status"];
      ws.getRange(gapStart, 1, 1, gapH.length).setValues([gapH]);
      formatHeaderRow(ws, gapH.length, gapStart);
      var gapR = [];
      for (var i = 0; i < naList.length; i++) {
        var r = naList[i].rec;
        var proFlag = classifyProResponsiveness(r, divStats);
        var retFlag = r.retentionRisk ? (r.totalPending > 0 ? "\uD83D\uDEA8 CRITICAL" : "\u26A0\uFE0F Open Case") : "";
        gapR.push([naList[i].priority, r.bkName, r.name, r.orgId, r.proEmail || "",
          r.worstOldest !== null ? r.worstOldest : 0, r.totalOpen, r.totalPending,
          safeFormatDate(r.lastContactDate),
          r.daysSinceContact !== null ? r.daysSinceContact : "None",
          safeFormatDate(r.lastCTCDate) || "No Contact",
          r.daysSinceCTC !== null && r.daysSinceCTC !== undefined ? r.daysSinceCTC : "No Contact",
          r.lastCTCType || "",
          r.lastCTCDuration !== null && r.lastCTCDuration !== undefined ? r.lastCTCDuration : "",
          r.contactMadeCount || 0, r.totalActivities,
          proFlag || "\u2014", retFlag,
          r.retentionLatestStatus || ""]);
      }
      ws.getRange(gapStart + 1, 1, gapR.length, gapH.length).setValues(gapR);
      setPlainNumberFormat(ws, gapStart + 1, gapR.length, [6,7,8,10,12,14,15,16]);
      var gRange = ws.getRange(gapStart + 1, 1, gapR.length, gapH.length);
      var gBgs = gRange.getBackgrounds(), gFcs = gRange.getFontColors(), gFws = gRange.getFontWeights();
      for (var i = 0; i < gapR.length; i++) {
        var pri = gapR[i][0];
        if (pri.indexOf("\uD83D\uDEA8") >= 0) { gBgs[i][0] = "#FF9999"; gFcs[i][0] = "#9C0006"; gFws[i][0] = "bold"; }
        else if (pri.indexOf("\uD83D\uDCF5") >= 0 && pri.indexOf("\uD83D\uDD34") >= 0) { gBgs[i][0] = "#FF9999"; gFcs[i][0] = "#9C0006"; gFws[i][0] = "bold"; }
        else if (pri.indexOf("\uD83D\uDCF5") >= 0) { gBgs[i][0] = "#E8DAEF"; gFcs[i][0] = "#4A235A"; gFws[i][0] = "bold"; }
        else if (pri.indexOf("\uD83D\uDD34") >= 0) { gBgs[i][0] = "#FF9999"; gFcs[i][0] = "#9C0006"; gFws[i][0] = "bold"; }
        else if (pri.indexOf("\uD83D\uDFE0") >= 0 || pri.indexOf("\u23F0") >= 0) { gBgs[i][0] = "#FFC7CE"; gFcs[i][0] = "#9C0006"; }
        else if (pri.indexOf("\uD83D\uDFE1") >= 0 || pri.indexOf("\uD83D\uDD35") >= 0) { gBgs[i][0] = "#FFEB9C"; gFcs[i][0] = "#9C6500"; }
        else { gBgs[i][0] = "#D6EAF8"; gFcs[i][0] = "#1B4F72"; }
        if (gapR[i][5] >= 180) { gBgs[i][5] = "#FF9999"; gFcs[i][5] = "#9C0006"; gFws[i][5] = "bold"; }
        else if (gapR[i][5] >= 90) { gBgs[i][5] = "#FFC7CE"; gFcs[i][5] = "#9C0006"; }
        else if (gapR[i][5] >= 30) { gBgs[i][5] = "#FFEB9C"; gFcs[i][5] = "#9C6500"; }
        if (gapR[i][6] > 0) { gBgs[i][6] = "#D6EAF8"; gFcs[i][6] = "#1B4F72"; }
        var ds2 = gapR[i][9];
        if (ds2 === "None") { gBgs[i][9] = "#FF9999"; gFcs[i][9] = "#9C0006"; gFws[i][9] = "bold"; }
        else if (typeof ds2 === "number" && ds2 > 30) { gBgs[i][9] = "#FFC7CE"; gFcs[i][9] = "#9C0006"; }
        var retV = gapR[i][17];
        if (retV === "\uD83D\uDEA8 CRITICAL") { for (var c = 0; c < gapH.length; c++) gBgs[i][c] = "#FFC7CE"; gFcs[i][17] = "#9C0006"; gFws[i][17] = "bold"; }
        else if (retV === "\u26A0\uFE0F Open Case") { gBgs[i][17] = "#FFEB9C"; gFcs[i][17] = "#9C6500"; gFws[i][17] = "bold"; }
        // v5.5.10.3: Most Recent Status (index 18) — tint open vs closed states
        var mrsG = String(gapR[i][18] || "").toLowerCase();
        if (mrsG && mrsG.indexOf("closed") === -1) { gBgs[i][18] = "#FFEB9C"; gFcs[i][18] = "#9C6500"; gFws[i][18] = "bold"; }
        else if (mrsG.indexOf("saved") >= 0) { gBgs[i][18] = "#C6EFCE"; gFcs[i][18] = "#006100"; }
        else if (mrsG.indexOf("closed") >= 0) { gBgs[i][18] = "#F2F3F4"; gFcs[i][18] = "#555555"; }
      }
      gRange.setBackgrounds(gBgs).setFontColors(gFcs).setFontWeights(gFws);
      formatDataRowsAt(ws, gapR.length, gapH.length, gapStart + 1);
      ws.setColumnWidth(1, 180);
      applyGapColumnWidths(ws, 2);
      gapStart = gapStart + gapR.length + 2;
    }

    // --- Org Detail ---
    var onboardingByOrg = (commsData && commsData.onboardingByOrg) ? commsData.onboardingByOrg : {};
    var allOrgs = tlRecs.slice().sort(function(a, b) {
      if (a.totalPending > 0 && b.totalPending === 0) return -1;
      if (a.totalPending === 0 && b.totalPending > 0) return 1;
      if (a.totalPending > 0 && b.totalPending > 0) return b.totalPending - a.totalPending;
      return (b.worstOldest || 0) - (a.worstOldest || 0);
    });

    if (allOrgs.length > 0) {
      var ds = gapStart;
      ws.getRange(ds - 1, 1).setValue("Org Detail \u2014 All Orgs (" + allOrgs.length + " total, " +
        allOrgs.filter(function(r) { return r.totalPending > 0; }).length + " with pending)")
        .setFontSize(12).setFontWeight("bold").setFontFamily("Arial");

      var dH = ["Bookkeeper", "Org Name", "Org ID", "Pro Email", "Status",
        "Doc Open", "Doc Pending", "Txn Open", "Txn Pending",
        "Total Open", "Total Pending", "Worst Aging", "Avg BK Response",
        "Last Contact", "Days Since", "Method", "Total Outreach", "Pro Status",
        "Last Contact\n(Call/Text/Chat)", "Days Since\n(C/T/C)", "Type", "Duration (s)\n(if call)", "Contacts Made",
        "Chat Replies\n(30d)", "Chat Days\nSince Reply",
        "Intro Meeting Status", "Intro Meeting Date", "Assigned BA",
        "Win Date", "30-Day First\nContact",
        "First Demo Date", "Last Demo Date", "Total Demos",
        "Retention Risk", "Most Recent Status", "Most Recent\nClosed Date", "Most Recent\nClosed Type", "Cancellation Request"];
      ws.getRange(ds, 1, 1, dH.length).setValues([dH]);
      formatHeaderRow(ws, dH.length, ds);

      var dR = [];
      for (var i = 0; i < allOrgs.length; i++) {
        var r = allOrgs[i];
        var ob2 = onboardingByOrg[r.orgId];
        var introStatus = ob2 ? ob2.statusLabel : "No Record";
        var introDate = safeFormatDate(ob2 ? ob2.bookedDate : null);
        var rawBA = ob2 ? (ob2.ownerName || "") : "";
        var assignedBA = (rawBA && NAME_TO_EMAIL[rawBA.toLowerCase()]) ? rawBA : "";
        var proFlag = classifyProResponsiveness(r, divStats);
        var retRisk = r.retentionRisk ? (r.totalPending > 0 ? "\uD83D\uDEA8 CRITICAL" : "\u26A0\uFE0F Open Case") : "";
        var statusLabel = r.orgStatus === "DAO" ? "DAO" : r.orgStatus === "MDS" ? "MDS" : "";
        dR.push([r.bkName, r.name, r.orgId, r.proEmail || "", statusLabel,
          r.docOpen, r.docPending, r.txnOpen, r.txnPending,
          r.totalOpen, r.totalPending,
          r.worstOldest !== null ? r.worstOldest : "",
          r.avgBkDays !== null ? rd1(r.avgBkDays) : "",
          safeFormatDate(r.lastContactDate),
          r.daysSinceContact !== null ? r.daysSinceContact : "No Contact",
          resolveMethodLabel(r.lastContactType, r.firstDemoDate, r.lastDemoDate),
          r.totalActivities || 0, proFlag || "\u2014",
          safeFormatDate(r.lastCTCDate) || "No Contact",
          r.daysSinceCTC !== null && r.daysSinceCTC !== undefined ? r.daysSinceCTC : "No Contact",
          r.lastCTCType || "",
          r.lastCTCDuration !== null && r.lastCTCDuration !== undefined ? r.lastCTCDuration : "",
          r.contactMadeCount || 0,
          r.chatReplyCountLast30d || 0,
          r.chatDaysSinceReply !== null && r.chatDaysSinceReply !== undefined ? r.chatDaysSinceReply : "No Chat",
          introStatus, introDate, assignedBA,
          safeFormatDate(r.winDate), r.firstContactStatus || "",
          safeFormatDate(r.firstDemoDate), safeFormatDate(r.lastDemoDate), r.demoCount || 0,
          retRisk,
          r.retentionLatestStatus || "",
          safeFormatDate(r.retentionLastClosedDate),
          r.retentionLatestCloseStatus || "",
          r.retentionCancellationRequest || ""]);
      }
      ws.getRange(ds + 1, 1, dR.length, dH.length).setValues(dR);
      // Status(5) DocOpen(6) DocPend(7) TxnOpen(8) TxnPend(9) TotalOpen(10) TotalPend(11)
      // WorstAging(12) AvgBK(13) LastContact(14) DaysSince(15) Method(16) TotalOut(17) ProStatus(18)
      // LastCTC(19) DaysSinceCTC(20) Type(21) Duration(22) ContactsMade(23)
      // ChatReplies30d(24) ChatDaysSince(25)
      // IntroStatus(26) IntroDate(27) AssignedBA(28)
      // WinDate(29) FirstContactStatus(30)
      // FirstDemo(31) LastDemo(32) TotalDemos(33)
      // v5.5.10.3 retention layout:
      // RetRisk(34) MostRecentStatus(35) MostRecentClosedDate(36) MostRecentClosedType(37) CancellationRequest(38)
      setPlainNumberFormat(ws, ds + 1, dR.length, [6,7,8,9,10,11,12,13,15,17,20,22,23,24,25,33]);
      var dateCols = [14, 19, 27, 29, 31, 32, 36];
      for (var dc = 0; dc < dateCols.length; dc++) {
        ws.getRange(ds + 1, dateCols[dc], dR.length, 1).setNumberFormat("yyyy-MM-dd");
      }

      var detRange = ws.getRange(ds + 1, 1, dR.length, dH.length);
      var dBgs = detRange.getBackgrounds(), dFcs = detRange.getFontColors(), dFws = detRange.getFontWeights();
      for (var i = 0; i < dR.length; i++) {
        // Status (index 4)
        if (dR[i][4] === "DAO") { dBgs[i][4] = "#E8DAEF"; dFcs[i][4] = "#4A235A"; dFws[i][4] = "bold"; }
        else if (dR[i][4] === "MDS") { dBgs[i][4] = "#F5EEF8"; dFcs[i][4] = "#4A235A"; }
        // Total Open (index 9)
        if (dR[i][9] > 0) { dBgs[i][9] = "#D6EAF8"; dFcs[i][9] = "#1B4F72"; }
        // Total Pending (index 10)
        var pend = dR[i][10];
        if (pend >= 100) { dBgs[i][10] = "#FF9999"; dFcs[i][10] = "#9C0006"; dFws[i][10] = "bold"; }
        else if (pend >= 50) { dBgs[i][10] = "#FFC7CE"; dFcs[i][10] = "#9C0006"; }
        else if (pend >= 20) { dBgs[i][10] = "#FFEB9C"; dFcs[i][10] = "#9C6500"; }
        else if (pend === 0) { dBgs[i][10] = "#C6EFCE"; dFcs[i][10] = "#006100"; }
        // Days Since (index 14)
        var dsc = dR[i][14];
        if (dsc === "No Contact") { dBgs[i][14] = "#FF9999"; dFcs[i][14] = "#9C0006"; dFws[i][14] = "bold"; }
        else if (typeof dsc === "number") {
          if (dsc > 30) { dBgs[i][14] = "#FFC7CE"; dFcs[i][14] = "#9C0006"; }
          else if (dsc > 14) { dBgs[i][14] = "#FFEB9C"; dFcs[i][14] = "#9C6500"; }
          else if (dsc <= 7) { dBgs[i][14] = "#C6EFCE"; dFcs[i][14] = "#006100"; }
        }
        // Pro Status (index 17)
        if (dR[i][17] === "Unresponsive Pro") { dBgs[i][17] = "#E8DAEF"; dFcs[i][17] = "#4A235A"; dFws[i][17] = "bold"; }
        else if (dR[i][17] === "Slow Pro") { dBgs[i][17] = "#FCF3CF"; dFcs[i][17] = "#7D6608"; }
        // Last Contact C/T/C (index 18)
        if (dR[i][18] === "No Contact") { dBgs[i][18] = "#FF9999"; dFcs[i][18] = "#9C0006"; dFws[i][18] = "bold"; }
        // Days Since C/T/C (index 19)
        var dscCTC = dR[i][19];
        if (dscCTC === "No Contact") { dBgs[i][19] = "#FF9999"; dFcs[i][19] = "#9C0006"; dFws[i][19] = "bold"; }
        else if (typeof dscCTC === "number" && dscCTC > 90) { dBgs[i][19] = "#FF9999"; dFcs[i][19] = "#9C0006"; dFws[i][19] = "bold"; }
        else if (typeof dscCTC === "number" && dscCTC > 30) { dBgs[i][19] = "#FFC7CE"; dFcs[i][19] = "#9C0006"; }
        else if (typeof dscCTC === "number" && dscCTC <= 7) { dBgs[i][19] = "#C6EFCE"; dFcs[i][19] = "#006100"; }
        // Type (index 20) — tint by contact method
        var ctcType = dR[i][20];
        if (ctcType === "Call") { dBgs[i][20] = "#D6EAF8"; dFcs[i][20] = "#1B4F72"; }
        else if (ctcType === "SMS") { dBgs[i][20] = "#FCF3CF"; dFcs[i][20] = "#7D6608"; }
        else if (ctcType === "Chat") { dBgs[i][20] = "#E8DAEF"; dFcs[i][20] = "#4A235A"; }
        // Duration (index 21) — only for calls
        var dur = dR[i][21];
        if (dur !== "" && dur !== null && typeof dur === "number") {
          if (dur >= CALL_CONTACT_THRESHOLD_SECONDS) { dBgs[i][21] = "#C6EFCE"; dFcs[i][21] = "#006100"; }
          else { dBgs[i][21] = "#FFEB9C"; dFcs[i][21] = "#7D6608"; }
        }
        // Chat Replies 30d (index 23) — green if any, red if zero (all 30d activity matters)
        var chatReplies = dR[i][23];
        if (typeof chatReplies === "number") {
          if (chatReplies >= 3) { dBgs[i][23] = "#C6EFCE"; dFcs[i][23] = "#006100"; }
          else if (chatReplies >= 1) { dBgs[i][23] = "#FFEB9C"; dFcs[i][23] = "#9C6500"; }
          else { dBgs[i][23] = "#FFC7CE"; dFcs[i][23] = "#9C0006"; }
        }
        // Chat Days Since Reply (index 24)
        var chatDs = dR[i][24];
        if (chatDs === "No Chat") { dBgs[i][24] = "#FF9999"; dFcs[i][24] = "#9C0006"; dFws[i][24] = "bold"; }
        else if (typeof chatDs === "number") {
          if (chatDs > 90) { dBgs[i][24] = "#FF9999"; dFcs[i][24] = "#9C0006"; dFws[i][24] = "bold"; }
          else if (chatDs > 30) { dBgs[i][24] = "#FFC7CE"; dFcs[i][24] = "#9C0006"; }
          else if (chatDs <= 7) { dBgs[i][24] = "#C6EFCE"; dFcs[i][24] = "#006100"; }
        }
        // Intro Status (index 25) ← was 23
        var introSt = dR[i][25];
        if (introSt === "No Record") { dBgs[i][25] = "#FF9999"; dFcs[i][25] = "#9C0006"; dFws[i][25] = "bold"; }
        else if (ob2 = onboardingByOrg[allOrgs[i].orgId]) {
          if (ob2.statusClass === "needs_action") { dBgs[i][25] = "#FFC7CE"; dFcs[i][25] = "#9C0006"; dFws[i][25] = "bold"; }
          else if (ob2.statusClass === "good") { dBgs[i][25] = "#C6EFCE"; dFcs[i][25] = "#006100"; }
          else { dBgs[i][25] = "#FFEB9C"; dFcs[i][25] = "#9C6500"; }
        }
        // 30-Day First Contact (index 29) ← v5.5 NEW
        var fc = dR[i][29];
        if (fc.indexOf("✅") >= 0) { dBgs[i][29] = "#C6EFCE"; dFcs[i][29] = "#006100"; }
        else if (fc.indexOf("⚠️") >= 0) { dBgs[i][29] = "#FFEB9C"; dFcs[i][29] = "#9C6500"; dFws[i][29] = "bold"; }
        else if (fc.indexOf("🔴") >= 0) { dBgs[i][29] = "#FF9999"; dFcs[i][29] = "#9C0006"; dFws[i][29] = "bold"; }
        else if (fc.indexOf("⏳") >= 0) { dBgs[i][29] = "#D6EAF8"; dFcs[i][29] = "#1B4F72"; }
        // Total Demos (index 32) ← was 30
        if (dR[i][32] === 0) { dBgs[i][32] = "#FFC7CE"; dFcs[i][32] = "#9C0006"; }
        // v5.5.10.3 retention layout
        // Retention Risk badge (index 33)
        var rrv = dR[i][33];
        if (rrv.indexOf("CRITICAL") >= 0) { dBgs[i][33] = "#FF9999"; dFcs[i][33] = "#9C0006"; dFws[i][33] = "bold"; }
        else if (rrv.indexOf("Open Case") >= 0) { dBgs[i][33] = "#FFEB9C"; dFcs[i][33] = "#9C6500"; dFws[i][33] = "bold"; }
        // Most Recent Status (index 34) — tint by Open vs Closed state
        var mrs = String(dR[i][34] || "").toLowerCase();
        if (mrs && mrs.indexOf("closed") === -1) { dBgs[i][34] = "#FFEB9C"; dFcs[i][34] = "#9C6500"; dFws[i][34] = "bold"; }
        else if (mrs.indexOf("saved") >= 0) { dBgs[i][34] = "#C6EFCE"; dFcs[i][34] = "#006100"; }
        else if (mrs.indexOf("closed") >= 0) { dBgs[i][34] = "#F2F3F4"; dFcs[i][34] = "#555555"; }
        // Most Recent Closed Type (index 36) — Saved=green, Canceled=red
        var mrct = String(dR[i][36] || "");
        if (mrct === "Saved") { dBgs[i][36] = "#C6EFCE"; dFcs[i][36] = "#006100"; dFws[i][36] = "bold"; }
        else if (mrct === "Canceled") { dBgs[i][36] = "#FFC7CE"; dFcs[i][36] = "#9C0006"; dFws[i][36] = "bold"; }
      }
      detRange.setBackgrounds(dBgs).setFontColors(dFcs).setFontWeights(dFws);
      formatDataRowsAt(ws, dR.length, dH.length, ds + 1);
    }

    ws.setFrozenRows(4);
    applyOrgDetailColumnWidths(ws);
    // v5.5.4: flush + 800ms pause between each TL's tab write. Without this, the
    // 6 TLs' tabs get written back-to-back so fast that Sheets backend rejects
    // the later writes with "Service Spreadsheets timed out" — same rate-limit
    // cascade that hit Phase 1 before we added breathers there.
    try { SpreadsheetApp.flush(); } catch (e) { /* ignore */ }
    Utilities.sleep(800);
  }
}

// ============================================================
// PRO RESPONSIVENESS TAB (v5.4)
// ============================================================
// Two sections:
//   ① BK Request Patterns — per BK: avg pro response time vs division,
//      pct unresponsive pros, over-requesting flag
//   ② Pro Responsiveness Detail — per org: current pro days, trend
//      direction over last 4 snapshots (↑ slower / ↓ faster / → stable)
//
// Uses existing _History tab (col 7 = avg_pro_days added going forward).
// Derives trends from total_pending changes where pro days not yet available.
// ============================================================
function writeProResponsiveness(ss, records, histDataCache) {
  var ws = getOrCreateSheet(ss, "Pro Responsiveness");
  var tz = Session.getScriptTimeZone();

  ws.getRange(1, 1).setValue("Pro Responsiveness — BK Request Patterns & Pro Engagement")
    .setFontSize(16).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2, 1).setValue(
    "Shows how responsive pros are to each BK's requests and whether BKs may be over-requesting. " +
    "Pro trend uses last 4 weekly snapshots. avg_pro_days data accumulates from this run forward.")
    .setFontSize(11).setFontFamily("Arial").setFontColor("#555555");

  // --- Load history for trend calculation ---
  var orgHistory = {};  // orgId → array of { dateKey, pending, oldest, bkDays, proDays }
  var histData = histDataCache;
  if (histData && histData.length >= 2) {
    for (var i = 1; i < histData.length; i++) {
      var dk  = String(histData[i][0]).trim().substring(0, 10);
      var oid = String(histData[i][1]).trim();
      if (!dk || !oid) continue;
      if (!orgHistory[oid]) orgHistory[oid] = [];
      orgHistory[oid].push({
        dateKey:  dk,
        pending:  toNum(histData[i][4]),
        oldest:   toNumOrNull(histData[i][5]),
        bkDays:   toNumOrNull(histData[i][6]),
        proDays:  histData[i].length > 7 ? toNumOrNull(histData[i][7]) : null
      });
    }
    // Sort each org's history oldest-first
    var oids = Object.keys(orgHistory);
    for (var i = 0; i < oids.length; i++) {
      orgHistory[oids[i]].sort(function(a, b) { return a.dateKey < b.dateKey ? -1 : 1; });
    }
  }

  // Division averages for comparison
  var divProSum = 0, divProCnt = 0, divBkSum = 0, divBkCnt = 0;
  for (var i = 0; i < records.length; i++) {
    if (records[i].avgProDays !== null) { divProSum += records[i].avgProDays; divProCnt++; }
    if (records[i].avgBkDays !== null)  { divBkSum  += records[i].avgBkDays;  divBkCnt++; }
  }
  var divAvgPro = divProCnt > 0 ? divProSum / divProCnt : null;
  var divAvgBk  = divBkCnt  > 0 ? divBkSum  / divBkCnt  : null;

  // Helper: compute pro response trend from last 4 snapshots
  // Returns "↑ Slower", "↓ Faster", "→ Stable", or "—" if insufficient data
  function proTrend(orgId) {
    var hist = orgHistory[orgId];
    if (!hist || hist.length < 2) return "—";
    // Use proDays if available, else fall back to pending change direction
    var withProDays = hist.filter(function(h) { return h.proDays !== null; });
    var last4 = (withProDays.length >= 2 ? withProDays : hist).slice(-4);
    if (last4.length < 2) return "—";
    var first = last4[0], last = last4[last4.length - 1];
    if (withProDays.length >= 2) {
      var chg = last.proDays - first.proDays;
      if (chg > 2)       return "↑ Slower";
      else if (chg < -2) return "↓ Faster";
      else               return "→ Stable";
    } else {
      // Fallback: use pending direction as proxy for engagement
      var pendChg = last.pending - first.pending;
      if (pendChg > 5)       return "↑ More Pending";
      else if (pendChg < -5) return "↓ Less Pending";
      else                   return "→ Stable";
    }
  }

  // ============================================================
  // SECTION 1: BK REQUEST PATTERNS
  // ============================================================
  var currentRow = 4;
  ws.getRange(currentRow, 1).setValue("① BK Request Patterns")
    .setFontSize(13).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(currentRow + 1, 1).setValue(
    "Avg Pro Response compares each BK's book to the division average. " +
    "High avg = pros in this BK's book tend to be slow. Low avg = BK has engaged, responsive pros.")
    .setFontSize(9).setFontFamily("Arial").setFontColor("#888888");
  currentRow += 2;

  // Aggregate by BK
  var bkPatterns = {};
  for (var i = 0; i < records.length; i++) {
    var r = records[i];
    var bk = r.bkEmail || "(none)";
    if (!bkPatterns[bk]) {
      bkPatterns[bk] = {
        bkName: r.bkName, tlName: r.tlName, manager: r.manager,
        orgs: 0, proSum: 0, proCnt: 0, bkSum: 0, bkCnt: 0,
        unresponsive: 0, slowPro: 0, totalPending: 0
      };
    }
    var p = bkPatterns[bk];
    p.orgs++;
    p.totalPending += r.totalPending;
    if (r.avgProDays !== null) { p.proSum += r.avgProDays; p.proCnt++; }
    if (r.avgBkDays !== null)  { p.bkSum  += r.avgBkDays;  p.bkCnt++; }
    // Unresponsive pro: has open requests but nothing pending BK
    if (r.totalOpen > 0 && r.totalPending === 0) p.unresponsive++;
    // Slow pro: pro days > 1.5x division avg
    if (r.avgProDays !== null && divAvgPro !== null &&
        r.avgProDays > divAvgPro * PRO_SLOW_MULTIPLIER) p.slowPro++;
  }

  var bkH = ["Manager", "Team Lead", "Bookkeeper", "Orgs",
    "Avg Pro Response (d)", "vs Division Avg", "Unresponsive Pros",
    "Slow Pros", "Total Pending", "📊 Pattern Flag"];
  ws.getRange(currentRow, 1, 1, bkH.length).setValues([bkH]);
  formatHeaderRow(ws, bkH.length, currentRow);
  currentRow++;

  var bkList = Object.keys(bkPatterns).map(function(k) { return bkPatterns[k]; });
  bkList.sort(function(a, b) {
    var aAvg = a.proCnt > 0 ? a.proSum / a.proCnt : 0;
    var bAvg = b.proCnt > 0 ? b.proSum / b.proCnt : 0;
    return bAvg - aAvg;
  });

  var bkRows = [];
  for (var i = 0; i < bkList.length; i++) {
    var p = bkList[i];
    var avgPro = p.proCnt > 0 ? rd1(p.proSum / p.proCnt) : null;
    var vsDiv  = (avgPro !== null && divAvgPro !== null) ? rd1(avgPro - divAvgPro) : null;
    var flag   = "";
    if (avgPro !== null && divAvgPro !== null) {
      var pct = p.unresponsive / p.orgs;
      if (avgPro > divAvgPro * 1.5 && pct > 0.3) flag = "⚠️ High Unresponsive Book";
      else if (avgPro > divAvgPro * 1.5)          flag = "📈 Slow Pro Book";
      else if (pct > 0.4)                         flag = "📵 Many Unresponsive Pros";
      else if (avgPro < divAvgPro * 0.7)          flag = "✅ Engaged Book";
      else                                         flag = "→ Normal";
    }
    bkRows.push([p.manager, p.tlName, p.bkName, p.orgs,
      avgPro !== null ? avgPro : "",
      vsDiv !== null ? vsDiv : "",
      p.unresponsive, p.slowPro, p.totalPending, flag]);
  }

  if (bkRows.length > 0) {
    ws.getRange(currentRow, 1, bkRows.length, bkH.length).setValues(bkRows);
    setPlainNumberFormat(ws, currentRow, bkRows.length, [4, 5, 6, 7, 8, 9]);

    var bkRange = ws.getRange(currentRow, 1, bkRows.length, bkH.length);
    var bBgs = bkRange.getBackgrounds(), bFcs = bkRange.getFontColors(), bFws = bkRange.getFontWeights();
    for (var i = 0; i < bkRows.length; i++) {
      // Manager color
      if (bkRows[i][0] === "Judy")  bBgs[i][0] = "#D6EAF8";
      else if (bkRows[i][0] === "Karen") bBgs[i][0] = "#E8DAEF";
      // vs Division Avg (index 5)
      var vsD = bkRows[i][5];
      if (vsD !== "") {
        if (vsD > 5)       { bBgs[i][5] = "#FFC7CE"; bFcs[i][5] = "#9C0006"; }
        else if (vsD < -5) { bBgs[i][5] = "#C6EFCE"; bFcs[i][5] = "#006100"; }
      }
      // Unresponsive Pros (index 6)
      var unr = bkRows[i][6];
      if (unr > 5)      { bBgs[i][6] = "#FF9999"; bFcs[i][6] = "#9C0006"; bFws[i][6] = "bold"; }
      else if (unr > 2) { bBgs[i][6] = "#FFC7CE"; bFcs[i][6] = "#9C0006"; }
      // Pattern Flag (index 9)
      var fl = bkRows[i][9];
      if (fl.indexOf("⚠️") >= 0)      { bBgs[i][9] = "#FF9999"; bFcs[i][9] = "#9C0006"; bFws[i][9] = "bold"; }
      else if (fl.indexOf("📈") >= 0)  { bBgs[i][9] = "#FFC7CE"; bFcs[i][9] = "#9C0006"; }
      else if (fl.indexOf("📵") >= 0)  { bBgs[i][9] = "#FFEB9C"; bFcs[i][9] = "#9C6500"; }
      else if (fl.indexOf("✅") >= 0)  { bBgs[i][9] = "#C6EFCE"; bFcs[i][9] = "#006100"; }
    }
    bkRange.setBackgrounds(bBgs).setFontColors(bFcs).setFontWeights(bFws);
    formatDataRowsAt(ws, bkRows.length, bkH.length, currentRow);
  }

  // Division avg reference row
  if (divAvgPro !== null) {
    var divRow = currentRow + bkRows.length;
    ws.getRange(divRow, 4).setValue("Division Avg →")
      .setFontWeight("bold").setFontColor("#555555").setHorizontalAlignment("right");
    ws.getRange(divRow, 5).setValue(rd1(divAvgPro))
      .setFontWeight("bold").setFontColor("#0A2443").setBackground("#F5EEF8");
  }
  currentRow += bkRows.length + 3;

  // ============================================================
  // SECTION 2: PRO RESPONSIVENESS DETAIL
  // ============================================================
  ws.getRange(currentRow, 1).setValue("② Pro Responsiveness Detail — All Orgs")
    .setFontSize(13).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(currentRow + 1, 1).setValue(
    "Trend = direction of pro response time over last 4 snapshots. " +
    "↑ Slower = pro taking longer to respond. ↓ Faster = improving. — = insufficient history. " +
    "Sorted by slowest pro response first.")
    .setFontSize(9).setFontFamily("Arial").setFontColor("#888888");
  currentRow += 2;

  var detH = ["Manager", "Team Lead", "Bookkeeper", "Org Name", "Org ID",
    "Total Open", "Total Pending",
    "Avg Pro Response (d)", "vs Division", "Pro Trend",
    "Avg BK Response (d)", "Pro Status"];
  ws.getRange(currentRow, 1, 1, detH.length).setValues([detH]);
  formatHeaderRow(ws, detH.length, currentRow);
  currentRow++;

  // Sort by worst pro responsiveness, then by pending
  var detRecs = records.slice().sort(function(a, b) {
    var aP = a.avgProDays !== null ? a.avgProDays : 0;
    var bP = b.avgProDays !== null ? b.avgProDays : 0;
    if (bP !== aP) return bP - aP;
    return b.totalPending - a.totalPending;
  });

  var detRows = [];
  for (var i = 0; i < detRecs.length; i++) {
    var r = detRecs[i];
    var avgPro = r.avgProDays !== null ? rd1(r.avgProDays) : null;
    var vsDiv  = (avgPro !== null && divAvgPro !== null) ? rd1(avgPro - divAvgPro) : null;
    var trend  = proTrend(r.orgId);
    var proStatus = classifyProResponsiveness(r, { divAvgProDays: divAvgPro, divAvgBkDays: divAvgBk, totalRecords: records.length });
    detRows.push([r.manager, r.tlName, r.bkName, r.name, r.orgId,
      r.totalOpen, r.totalPending,
      avgPro !== null ? avgPro : "",
      vsDiv !== null ? vsDiv : "",
      trend,
      r.avgBkDays !== null ? rd1(r.avgBkDays) : "",
      proStatus || "—"]);
  }

  if (detRows.length > 0) {
    ws.getRange(currentRow, 1, detRows.length, detH.length).setValues(detRows);
    setPlainNumberFormat(ws, currentRow, detRows.length, [6, 7, 8, 9, 11]);

    var detRange = ws.getRange(currentRow, 1, detRows.length, detH.length);
    var dBgs = detRange.getBackgrounds(), dFcs = detRange.getFontColors(), dFws = detRange.getFontWeights();
    for (var i = 0; i < detRows.length; i++) {
      if (detRows[i][0] === "Judy")  dBgs[i][0] = "#D6EAF8";
      else if (detRows[i][0] === "Karen") dBgs[i][0] = "#E8DAEF";
      // Total Open (index 5)
      if (detRows[i][5] > 0) { dBgs[i][5] = "#D6EAF8"; dFcs[i][5] = "#1B4F72"; }
      // Total Pending (index 6)
      var p = detRows[i][6];
      if (p >= 50)      { dBgs[i][6] = "#FF9999"; dFcs[i][6] = "#9C0006"; dFws[i][6] = "bold"; }
      else if (p >= 20) { dBgs[i][6] = "#FFC7CE"; dFcs[i][6] = "#9C0006"; }
      else if (p > 0)   { dBgs[i][6] = "#FFEB9C"; dFcs[i][6] = "#9C6500"; }
      // Avg Pro Response (index 7)
      var apr = detRows[i][7];
      if (apr !== "" && divAvgPro !== null) {
        if (apr > divAvgPro * 1.5)      { dBgs[i][7] = "#FF9999"; dFcs[i][7] = "#9C0006"; dFws[i][7] = "bold"; }
        else if (apr > divAvgPro * 1.2) { dBgs[i][7] = "#FFC7CE"; dFcs[i][7] = "#9C0006"; }
        else if (apr < divAvgPro * 0.7) { dBgs[i][7] = "#C6EFCE"; dFcs[i][7] = "#006100"; }
      }
      // vs Division (index 8)
      var vsd = detRows[i][8];
      if (vsd !== "") {
        if (vsd > 5)       { dBgs[i][8] = "#FFC7CE"; dFcs[i][8] = "#9C0006"; }
        else if (vsd < -5) { dBgs[i][8] = "#C6EFCE"; dFcs[i][8] = "#006100"; }
      }
      // Pro Trend (index 9)
      var tr = detRows[i][9];
      if (tr === "↑ Slower" || tr === "↑ More Pending")        { dBgs[i][9] = "#FFC7CE"; dFcs[i][9] = "#9C0006"; }
      else if (tr === "↓ Faster" || tr === "↓ Less Pending")   { dBgs[i][9] = "#C6EFCE"; dFcs[i][9] = "#006100"; }
      else if (tr === "→ Stable")                               { dBgs[i][9] = "#D6EAF8"; dFcs[i][9] = "#1B4F72"; }
      // Pro Status (index 11)
      var ps = detRows[i][11];
      if (ps === "Unresponsive Pro") { dBgs[i][11] = "#E8DAEF"; dFcs[i][11] = "#4A235A"; dFws[i][11] = "bold"; }
      else if (ps === "Slow Pro")    { dBgs[i][11] = "#FCF3CF"; dFcs[i][11] = "#7D6608"; }
    }
    detRange.setBackgrounds(dBgs).setFontColors(dFcs).setFontWeights(dFws);
    formatDataRowsAt(ws, detRows.length, detH.length, currentRow);
  }

  ws.setFrozenRows(3);
  setColumnWidthsSafe(ws, [
    {col:1,width:70},{col:2,width:160},{col:3,width:140},{col:4,width:220},
    {col:5,width:80},{col:10,width:100},{col:12,width:140}
  ]);
}

// ============================================================
// BLITZ SCORECARD TAB (main workbook only)
// ============================================================
// ============================================================
// CAPACITY MODEL TAB (v5.5) — Unified model: Steve's framework + Salesforce data
// ============================================================
// TL roles in pro-facing capacity analysis:
//   Solo BAs (carry team mgmt overhead): Mauricio.
//     Split between pro work, team management, and book delivery. Admin ~78h/month.
//   Paired BAs (no team mgmt overhead): Caitlin, Caleb, Lisa, Kandyse, Soraya.
//     90% pro-facing only. PM partner handles team management. Admin ~17h/month.
//   PMs (paired with BAs, not in pro outreach capacity): Shai, Anna, Vaughn, Kelsey, Dustin.
//     100% team management + book delivery.
//
// History note: Pre-v5.5 this model tracked a "Current Model" → "New BA/PM Model"
// transition. As of Apr 2026 the transition is essentially complete (only Mauricio
// remains solo). Labels updated to "Solo BA" / "Paired BA" for accuracy.
//
// Steve's framework (from Sr. Manager model):
//   9h workday × (1-10% PTO) - 1h lunch - 0.5h buffer = 6.6h/day dedicated
//   Keep Up Pro: 3 async msgs (0.25h each) + 0.5 calls (1h each) = 1.25h/org/month
//   6 pro meeting blocks/day (not always filled)
//
// Our Salesforce data validates and extends Steve's model:
//   50% show-up rate → true call cost = 38 min (vs Steve's 60 min — Steve is conservative)
//   Tiered cadence is reality: not all orgs get monthly calls
//   Binding constraint: 6 meetings/day × 50% = 64 connections/month → caps at ~129 orgs
//     IF all orgs get monthly calls. Tiered approach breaks this ceiling.
// ============================================================

// Steve's framework constants
var CAP_HRS_WORKDAY       = 9;
var CAP_PTO               = 0.10;
var CAP_LUNCH             = 1.0;
var CAP_BUFFER            = 0.5;
var CAP_DEDICATED_DAY     = (CAP_HRS_WORKDAY * (1 - CAP_PTO)) - CAP_LUNCH - CAP_BUFFER; // 6.6h
var CAP_WEEKS_MONTH       = 4.30;
var CAP_DAYS_MONTH        = CAP_WEEKS_MONTH * 5;  // 21.5 days
var CAP_HRS_MONTH         = CAP_DEDICATED_DAY * CAP_DAYS_MONTH; // 141.9h

// Steve's pro-facing assumptions per Keep Up Pro/month
var CAP_ASYNC_PER_PRO     = 3;       // async messages/month
var CAP_ASYNC_HRS         = 0.25;    // hours per message
var CAP_CALLS_PER_PRO     = 0.50;    // calls/month per Keep Up Pro
var CAP_CALL_HRS          = 1.00;    // hours per call including prep
var CAP_KEEPUP_HRS        = (CAP_ASYNC_PER_PRO * CAP_ASYNC_HRS) + (CAP_CALLS_PER_PRO * CAP_CALL_HRS); // 1.25h

// Our data: 50% show-up rate
var CAP_SHOW_UP           = 0.50;
var CAP_MEETINGS_DAY      = 6;
var CAP_CONNECTED_DAY     = CAP_MEETINGS_DAY * CAP_SHOW_UP;  // 3
var CAP_CONNECTIONS_MONTH = CAP_CONNECTED_DAY * CAP_DAYS_MONTH; // 64.5

// Our data: time estimates per activity type
// Values confirmed in team review with Sr. Manager (Apr 2026):
//   Email: 10 min total — context switch + review + respond/send + notes/handoff
//   Chat:  30 min total — context switch + research + back-and-forth + closing
//   Both include the CAP_OVERHEAD_MINS below, so raw values = total - overhead
//
// Email subtypes — differentiated now that we have the split:
var CAP_EMAIL_BULK_MINS       = 2;   // + 5 overhead = 7 min (list generation + template send — fast)
var CAP_EMAIL_INDIVIDUAL_MINS = 5;   // + 5 overhead = 10 min (one-on-one compose + context)
var CAP_EMAIL_REPLY_MINS      = 15;  // + 5 overhead = 20 min (research + substantive reply — Morgan: "similar to a chat")
var CAP_EMAIL_MINS            = 5;   // flat fallback for unclassified email rows

// SMS subtypes
var CAP_SMS_OUTBOUND_MINS     = 2;   // + 5 overhead = 7 min (send confirmation / follow-up)
var CAP_SMS_INBOUND_MINS      = 8;   // + 5 overhead = 13 min (read + respond + log — pro initiated)
var CAP_SMS_MINS              = 2;   // flat fallback

var CAP_CHAT_MINS             = 20;  // + 5 overhead = 25 min total (Judy update Apr 29: chat conversation runs ~20 min)
var CAP_VM_MINS               = 2;   // + 5 overhead = 7 min total (dial + prompt + leave message + log — Judy confirmed ~2 min raw)

// Per-activity overhead: account review before + Salesforce logging after.
// Raw phone timestamps capture only the call itself — a 30-second "No Answer"
// still required finding the number, dialing, waiting, leaving a message, and
// logging the outcome. 5 min overhead per activity is a conservative floor.
var CAP_OVERHEAD_MINS     = 5;

// Minimum call duration — "No Answer" and "Left Voicemail" log as 30-45 seconds.
// v5.5 Judy update Apr 29: raised from 1 to 2 to match voicemail (same effort whether VM left or not).
var CAP_MIN_CALL_MINS     = 2;    // no-answer floor: ring + timeout + hang up + log (+ 5 overhead = 7 min total)

// True call cost (our data): 25 min conversation + 8 min scheduling + 5 min no-show
var CAP_CALL_TRUE_MINS    = 25 + 8 + ((1/CAP_SHOW_UP - 1) * 5); // 38 min

// Tiered mins per org per month
var CAP_T1_MINS           = Math.round(CAP_CALL_TRUE_MINS + (2 * CAP_EMAIL_MINS) + CAP_SMS_MINS); // 48
var CAP_T2_MINS           = Math.round(CAP_CALL_TRUE_MINS / 3 + CAP_EMAIL_MINS); // 17
var CAP_T3_MINS           = Math.round((CAP_SMS_MINS + CAP_EMAIL_MINS) * 1 + 5); // 11 (attempt only)

// Admin overhead per month (using Steve's framework)
var CAP_STANDUP_DAILY     = 0.5;
var CAP_MGMT_MTG_WEEKLY   = 1.0;
var CAP_ONEONE_WEEKLY     = 0.5;   // per direct
var CAP_COACH_MONTHLY     = 3.0;   // per direct
var CAP_OFFICEHRS_WEEKLY  = 1.0;
var CAP_MGR_ONEONE_WEEKLY = 0.5;
var CAP_GENOPS_MONTHLY    = 0.5;   // per direct

// v5.5 (Apr 30): The Current/New BA model dichotomy is dropped — the transition is
// complete (Soraya/Dustin paired, Lucia departed). Only Mauricio remains as a solo BA.
// Branching logic that used to check CAP_CURRENT_MODEL_TLS now uses TL_INFO[email].paired
// directly: paired=null means solo BA (does team mgmt), paired=email means paired BA (PM
// handles team mgmt). Helper functions below for readability.

function isSoloBA(email) {
  var info = TL_INFO[email];
  return !!(info && info.role === "BA" && !info.paired);
}

function isPairedBA(email) {
  var info = TL_INFO[email];
  return !!(info && info.role === "BA" && info.paired);
}

// v5.5 (Apr 30) Section 8c benchmark guard: BAs with very small books distort the
// "max min/org" calculation because per-org metrics are unstable with small denominators.
// Lucia (1 active org, 3024 min/org) blew the entire benchmark before this guard.
// 50 chosen as a reasonable floor — well below all paired BAs (124+) but excludes
// departed/transitional/new-hire books where per-org metrics are statistically meaningless.
var CAP_MIN_ORGS_FOR_BENCHMARK = 50;

// v5.5: builds per-TL per-month outreach aggregation from commsData.byOrg activities + Intercom data.
// Returns: { tlMonth: {email: {monthKey: {callConnected, callVoicemail, ...}}}, intercomMonth: {email: {monthKey: replyCount}}, intercomUniqueOrgs: {email: {monthKey: count}} }
// Used by both TL Scorecard and Capacity Model to avoid duplicating the aggregation logic.
function computeTLOutreachByMonth(commsData, intercomData) {
  var tz = Session.getScriptTimeZone();
  var today = new Date();
  var tlMonth = {};
  // v5.5.4: Rolling 30-day window — fixes "Current Month" being empty on the 1st of the month
  var thirtyDaysAgo = new Date(today.getTime() - (30 * 24 * 60 * 60 * 1000));
  var tlLast30 = {};
  function blankBucket() {
    return {
      callConnected:0, callVoicemail:0, callNoAnswer:0, talkMins: 0,
      emailBulk:0, emailIndividual:0, emailReply:0,
      smsInbound:0, smsOutbound:0,
      chat:0, demos:0, total:0,
      orgs: {}
    };
  }
  var orgKeys = Object.keys((commsData && commsData.byOrg) || {});

  for (var i = 0; i < orgKeys.length; i++) {
    var orgId = orgKeys[i];
    var od = commsData.byOrg[orgId];
    if (!od || !od.activities) continue;
    for (var j = 0; j < od.activities.length; j++) {
      var act = od.activities[j];
      if (!act.date || act.date > today) continue;
      var mk = Utilities.formatDate(act.date, tz, "yyyy-MM");
      var oe = act.owner;
      if (!tlMonth[oe]) tlMonth[oe] = {};
      if (!tlMonth[oe][mk]) tlMonth[oe][mk] = blankBucket();
      var mo = tlMonth[oe][mk];
      // Also track in rolling 30-day bucket if the activity falls inside the window
      var inLast30 = (act.date >= thirtyDaysAgo);
      if (inLast30) {
        if (!tlLast30[oe]) tlLast30[oe] = blankBucket();
      }
      var l30 = inLast30 ? tlLast30[oe] : null;
      mo.total++;
      mo.orgs[orgId] = true;
      if (l30) { l30.total++; l30.orgs[orgId] = true; }
      var at = act.type || "";
      if      (at === "Call_Connected")    { mo.callConnected++; if (act.duration) mo.talkMins += act.duration; if (l30) { l30.callConnected++; if (act.duration) l30.talkMins += act.duration; } }
      else if (at === "Call_Voicemail")    { mo.callVoicemail++; if (l30) l30.callVoicemail++; }
      else if (at === "Call_NoAnswer")     { mo.callNoAnswer++; if (l30) l30.callNoAnswer++; }
      else if (at === "Email_Bulk")        { mo.emailBulk++; if (l30) l30.emailBulk++; }
      else if (at === "Email_Individual")  { mo.emailIndividual++; if (l30) l30.emailIndividual++; }
      else if (at === "Email_Reply")       { mo.emailReply++; if (l30) l30.emailReply++; }
      else if (at === "SMS_Inbound")       { mo.smsInbound++; if (l30) l30.smsInbound++; }
      else if (at === "SMS_Outbound")      { mo.smsOutbound++; if (l30) l30.smsOutbound++; }
      else if (at === "Chat")              { mo.chat++; if (l30) l30.chat++; }
      else if (at === "Demo" || at === "Intro") { mo.demos++; if (l30) l30.demos++; }
      // Legacy flat types
      else if (at === "Call")    { mo.callConnected++; if (l30) l30.callConnected++; }
      else if (at === "Email")   { mo.emailIndividual++; if (l30) l30.emailIndividual++; }
      else if (at === "Text")    { mo.smsOutbound++; if (l30) l30.smsOutbound++; }
      else if (at === "Voicemail") { mo.callVoicemail++; if (l30) l30.callVoicemail++; }
    }
  }

  // Merge Intercom chat replies into tlMonth.chat
  if (intercomData && intercomData.byTLMonth) {
    var intercomTLs = Object.keys(intercomData.byTLMonth);
    for (var ti = 0; ti < intercomTLs.length; ti++) {
      var tlEmail = intercomTLs[ti];
      var monthMap = intercomData.byTLMonth[tlEmail];
      var monthKeys = Object.keys(monthMap);
      for (var mi = 0; mi < monthKeys.length; mi++) {
        var mk2 = monthKeys[mi];
        if (!tlMonth[tlEmail]) tlMonth[tlEmail] = {};
        if (!tlMonth[tlEmail][mk2]) {
          tlMonth[tlEmail][mk2] = {
            callConnected:0, callVoicemail:0, callNoAnswer:0, talkMins: 0,
            emailBulk:0, emailIndividual:0, emailReply:0,
            smsInbound:0, smsOutbound:0,
            chat:0, demos:0, total:0, orgs: {}
          };
        }
        tlMonth[tlEmail][mk2].chat  += monthMap[mk2];
        tlMonth[tlEmail][mk2].total += monthMap[mk2];
        // Add unique orgs chatted with into the monthly orgs set
        var uo = (intercomData.byTLMonthUniqueOrgs && intercomData.byTLMonthUniqueOrgs[tlEmail] &&
                  intercomData.byTLMonthUniqueOrgs[tlEmail][mk2]) || {};
        var uoKeys = Object.keys(uo);
        for (var k = 0; k < uoKeys.length; k++) tlMonth[tlEmail][mk2].orgs[uoKeys[k]] = true;

        // v5.5.4: Blend monthly Intercom counts proportionally into rolling 30-day window
        // Compute fraction of this month that overlaps the 30-day window
        var yr = parseInt(mk2.substring(0,4));
        var mo2 = parseInt(mk2.substring(5,7)) - 1;
        var monthStart = new Date(yr, mo2, 1);
        var monthEnd = new Date(yr, mo2 + 1, 1);
        var overlapStart = monthStart > thirtyDaysAgo ? monthStart : thirtyDaysAgo;
        var overlapEnd = monthEnd < today ? monthEnd : today;
        if (overlapEnd > overlapStart) {
          var overlapMs = overlapEnd - overlapStart;
          var monthMs = monthEnd - monthStart;
          var frac = overlapMs / monthMs;
          if (frac > 0) {
            if (!tlLast30[tlEmail]) tlLast30[tlEmail] = blankBucket();
            var addedChats = Math.round(monthMap[mk2] * frac);
            tlLast30[tlEmail].chat += addedChats;
            tlLast30[tlEmail].total += addedChats;
            // Approximate unique chat orgs by blending the same fraction
            for (var ko = 0; ko < uoKeys.length; ko++) tlLast30[tlEmail].orgs[uoKeys[ko]] = true;
          }
        }
      }
    }
  }

  // Compute uniqueChatOrgs counts (reduce sets to numbers for downstream use)
  var intercomUniqueOrgs = {};
  if (intercomData && intercomData.byTLMonthUniqueOrgs) {
    var uTLs = Object.keys(intercomData.byTLMonthUniqueOrgs);
    for (var i2 = 0; i2 < uTLs.length; i2++) {
      var em = uTLs[i2];
      intercomUniqueOrgs[em] = {};
      var mks = Object.keys(intercomData.byTLMonthUniqueOrgs[em]);
      for (var m2 = 0; m2 < mks.length; m2++) {
        intercomUniqueOrgs[em][mks[m2]] = Object.keys(intercomData.byTLMonthUniqueOrgs[em][mks[m2]]).length;
      }
    }
  }

  // v5.5.4: Build per-TL count of unique chat orgs in last 30 days
  var intercomUniqueOrgsLast30 = {};
  var l30TLs = Object.keys(tlLast30);
  for (var li = 0; li < l30TLs.length; li++) {
    var em30 = l30TLs[li];
    intercomUniqueOrgsLast30[em30] = Object.keys(tlLast30[em30].orgs || {}).length;
  }

  // Window label for display
  var windowLabel = Utilities.formatDate(thirtyDaysAgo, tz, "MMM d") + " – " +
                    Utilities.formatDate(today, tz, "MMM d, yyyy");

  return {
    tlMonth: tlMonth,
    intercomUniqueOrgs: intercomUniqueOrgs,
    tlLast30: tlLast30,
    intercomUniqueOrgsLast30: intercomUniqueOrgsLast30,
    windowLabel: windowLabel,
    thirtyDaysAgo: thirtyDaysAgo
  };
}

function writeCapacityModel(ss, records, commsData, histDataCache, intercomData) {
  var ws = getOrCreateSheet(ss, "Capacity Model");
  var tz = Session.getScriptTimeZone();

  // v5.5.2: Load roster map for direct BK counts (Section 5b PM Capacity).
  // Falls back to org-derived counts if Roster tab not set up.
  var rosterMap = loadRosterMap(ss);

  // Admin overhead helpers
  function adminHrs(directs, hasTeamMgmt) {
    var hrs = 0;
    // Always present
    hrs += CAP_STANDUP_DAILY * CAP_DAYS_MONTH;         // standup
    hrs += CAP_MGMT_MTG_WEEKLY * CAP_WEEKS_MONTH;      // mgmt meeting
    hrs += CAP_MGR_ONEONE_WEEKLY * CAP_WEEKS_MONTH;    // 1:1 with manager
    if (hasTeamMgmt) {
      hrs += CAP_ONEONE_WEEKLY * directs * CAP_WEEKS_MONTH;  // 1:1 each BK
      hrs += CAP_COACH_MONTHLY * directs;                    // monthly coaching
      hrs += CAP_OFFICEHRS_WEEKLY * CAP_WEEKS_MONTH;        // office hours
      hrs += CAP_GENOPS_MONTHLY * directs;                   // gen ops per direct
    }
    return hrs;
  }

  function proHrs(directs, hasTeamMgmt) {
    return CAP_HRS_MONTH - adminHrs(directs, hasTeamMgmt);
  }

  // Classify org into tier
  function classifyTier(r) {
    if (r.totalPending > 0 || (r.worstOldest !== null && r.worstOldest >= 60) || r.retentionRisk) return 1;
    var noContact = r.daysSinceContact === null;
    var stale = r.daysSinceContact !== null && r.daysSinceContact > 180;
    if (noContact || stale || (r.worstOldest !== null && r.worstOldest >= 365)) return 3;
    return 2;
  }

  // Header — v5.5.3: title, subtitle, roster, and banner all use proper merging across the
  // table width so they no longer get cut off in column A or overflow into adjacent columns.
  // Width 19 chosen to match Section ⑧ Monthly Hours (the widest table on this tab).
  var TOP_BANNER_WIDTH = 19;

  var titleRange = ws.getRange(1, 1, 1, TOP_BANNER_WIDTH);
  try { titleRange.breakApart(); } catch (e) {}
  titleRange.merge();
  ws.getRange(1, 1).setValue("Capacity Model — Pro Outreach Time Analysis")
    .setFontSize(16).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443")
    .setVerticalAlignment("middle");
  ws.setRowHeight(1, 30);

  var subRange = ws.getRange(2, 1, 1, TOP_BANNER_WIDTH);
  try { subRange.breakApart(); } catch (e) {}
  subRange.merge();
  ws.getRange(2, 1).setValue(
    "Combines Sr. Manager framework (Steve's model) with actual Salesforce activity data. " +
    "Solo BAs (with team mgmt overhead) and paired BAs (PM handles team) modeled separately.")
    .setFontSize(11).setFontFamily("Arial").setFontColor("#555555")
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
    .setVerticalAlignment("middle");
  ws.setRowHeight(2, 24);

  var rosterRange = ws.getRange(3, 1, 1, TOP_BANNER_WIDTH);
  try { rosterRange.breakApart(); } catch (e) {}
  rosterRange.merge();
  ws.getRange(3, 1).setValue(
    "Solo BA: Mauricio — split pro + team + book delivery  |  " +
    "Paired BAs: Caitlin, Caleb, Lisa, Kandyse, Soraya — 90% pro-facing, PM handles team  |  " +
    "PMs: Shai, Anna, Vaughn, Kelsey, Dustin — excluded from pro outreach capacity")
    .setFontSize(9).setFontFamily("Arial").setFontColor("#888888")
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
    .setVerticalAlignment("middle");
  ws.setRowHeight(3, 22);

  // v5.5: Assumption status banner — flags what's measured vs what's pending Morgan ratification
  // Morgan's framing: BA capacity and PM capacity are TWO INDEPENDENT models with different ceilings.
  // The numbers in this tab are workshopped baselines — NOT yet ratified.
  var bannerRange = ws.getRange(4, 1, 1, TOP_BANNER_WIDTH);
  try { bannerRange.breakApart(); } catch (e) {}
  bannerRange.merge();
  ws.getRange(4, 1).setValue(
    "⚠️ ASSUMPTION PENDING MEASUREMENT — The per-activity time estimates below are baselines workshopped with Steve in April 2026, " +
    "NOT yet ratified by Morgan. Morgan's framing is measurement-driven (~0.5 meetings/org/mo, ~1 chat/org/mo, ~1 email/org/mo) " +
    "and treats BA capacity and PM capacity as two INDEPENDENT models with different ceilings. Treat all minute values as draft until Morgan signs off.")
    .setFontSize(10).setFontFamily("Arial").setFontColor("#9C6500").setFontWeight("bold")
    .setBackground("#FFEB9C").setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
    .setVerticalAlignment("middle");
  ws.setRowHeight(4, 48);

  var currentRow = 6;  // shifted from 5 to leave room for banner

  // ================================================================
  // SECTION 1: FRAMEWORK RECONCILIATION
  // ================================================================
  formatSectionTitle(ws, currentRow,
    "① Framework Reconciliation — Steve's Model vs Actual Salesforce Data", 4);
  formatSectionExplainer(ws, currentRow + 1,
    "Steve's model assumes ideal 'Keep Up' cadence for all pros. Salesforce data shows reality is tiered. " +
    "Both lead to the same conclusion — they just get there differently.", 4);
  currentRow += 2;

  var r1H = ["Item", "Steve's Model", "Our Salesforce Data", "Reconciliation"];
  ws.getRange(currentRow, 1, 1, 4).setValues([r1H]);
  formatHeaderRow(ws, 4, currentRow); currentRow++;

  var r1Rows = [
    ["Available time/month",
      rd1(CAP_HRS_MONTH) + "h (" + CAP_DEDICATED_DAY + "h/day × " + CAP_DAYS_MONTH + " days)",
      rd1(CAP_HRS_MONTH) + "h — same calculation",
      "✅ Agreement"],
    ["Time per pro interaction",
      CAP_KEEPUP_HRS + "h/org/month (all orgs, Keep Up cadence)",
      "~19 min/org/month avg (tiered: T1=48, T2=17, T3=11 min)",
      "⚠️ Steve models ideal; data shows tiered reality"],
    ["Call time assumption",
      CAP_CALL_HRS + "h/call including prep",
      Math.round(CAP_CALL_TRUE_MINS) + " min true cost at 50% show-up",
      "✅ Close — Steve is slightly conservative (60 vs 38 min)"],
    ["Show-up rate",
      "6 meeting blocks/day (not always filled)",
      "50% show-up = " + CAP_CONNECTED_DAY + " actual meetings/day",
      "✅ Consistent — Steve acknowledges unfilled blocks"],
    ["Call slots/month",
      CAP_MEETINGS_DAY + " blocks × " + CAP_DAYS_MONTH + " days = " + Math.round(CAP_MEETINGS_DAY * CAP_DAYS_MONTH) + " slots",
      CAP_CONNECTED_DAY + " connected × " + CAP_DAYS_MONTH + " days = " + Math.round(CAP_CONNECTIONS_MONTH) + " connections",
      "📌 Hard ceiling: " + Math.round(CAP_CONNECTIONS_MONTH / CAP_CALLS_PER_PRO) + " orgs IF all need monthly calls"],
    ["Admin overhead (solo BA)",
      "Not modeled in TSV (separate)",
      rd1(adminHrs(10, true)) + "h/month (10 BKs, all tasks)",
      "❗ " + rd1(adminHrs(10, true)) + "h leaves only " + rd1(proHrs(10, true)) + "h for pros"],
    ["Admin overhead (paired BA)",
      "Not modeled (PM takes team tasks)",
      rd1(adminHrs(10, false)) + "h/month (no BK management)",
      "✅ PM frees " + rd1(adminHrs(10, true) - adminHrs(10, false)) + "h/month for pro work"]
  ];
  ws.getRange(currentRow, 1, r1Rows.length, 4).setValues(r1Rows);
  var r1R = ws.getRange(currentRow, 1, r1Rows.length, 4);
  var r1B = r1R.getBackgrounds(), r1F = r1R.getFontColors(), r1W = r1R.getFontWeights();
  for (var i = 0; i < r1Rows.length; i++) {
    var rec = r1Rows[i][3];
    if (rec.indexOf("✅") >= 0) { r1B[i][3]="#C6EFCE"; r1F[i][3]="#006100"; }
    else if (rec.indexOf("⚠️") >= 0) { r1B[i][3]="#FFEB9C"; r1F[i][3]="#9C6500"; }
    else if (rec.indexOf("📌") >= 0) { r1B[i][3]="#D6EAF8"; r1F[i][3]="#1B4F72"; r1W[i][3]="bold"; }
    else if (rec.indexOf("❗") >= 0) { r1B[i][3]="#FF9999"; r1F[i][3]="#9C0006"; r1W[i][3]="bold"; }
  }
  r1R.setBackgrounds(r1B).setFontColors(r1F).setFontWeights(r1W);
  formatDataRowsAt(ws, r1Rows.length, 4, currentRow);
  currentRow += r1Rows.length + 3;

  // ================================================================
  // SECTION 2: CAPACITY CEILING BY TL TYPE  (rebuilt May 1 2026)
  // ================================================================
  // Healthy (80% utilization) = sustainable — room for spikes, PTO, complex orgs
  // Stretched (100%)         = fully utilized — no slack, no margin
  // Critical (115%)          = over capacity — things drop, complaints stop being personality
  // ================================================================
  formatSectionTitle(ws, currentRow, "② Capacity Ceiling by TL Type", 9);
  formatSectionExplainer(ws, currentRow + 1,
    "🟢 Healthy = ≤80% utilization (room for spikes/PTO/complex orgs). " +
    "🟡 Stretched = 100% (fully utilized, no slack). " +
    "🔴 Critical = ≥115% (over capacity — things drop). " +
    "Pro-facing time varies by TL type: solo BAs with team mgmt lose ~78h/mo to admin overhead.", 9);
  currentRow += 2;

  // ── Healthy/Stretched/Critical thresholds (Judy + Steve framework) ──
  var HEALTHY_UTIL   = 0.80;
  var STRETCHED_UTIL = 1.00;
  var CRITICAL_UTIL  = 1.15;

  // ── Default tier mix (modeled baseline; see footnote below) ──
  var t1Mix = 0.20, t2Mix = 0.60, t3Mix = 0.20;
  var avgMins = t1Mix*CAP_T1_MINS + t2Mix*CAP_T2_MINS + t3Mix*CAP_T3_MINS;
  var callSlotLimit = Math.round(CAP_CONNECTIONS_MONTH / CAP_CALLS_PER_PRO);
  // v5.5.4: Solo BA with team mgmt (Mauricio) is currently SCHEDULED for 4 call slots/day,
  // not 6 — the other 2 slots stay open for team management work. This is current
  // operational reality, NOT a hard ceiling: he could open more slots if demand requires it.
  // Used here only to show what current scheduling implies for org capacity at this cadence.
  var CAP_MEETINGS_DAY_SOLO_MGMT = 4;
  var connectionsMonthSoloMgmt = CAP_MEETINGS_DAY_SOLO_MGMT * CAP_SHOW_UP * CAP_DAYS_MONTH;  // ~43
  var callSlotLimitSoloMgmt = Math.round(connectionsMonthSoloMgmt / CAP_CALLS_PER_PRO);  // ~86

  // Compute org ceilings for a given pro-facing hour budget
  function ceilings(proFacingH) {
    var availMins = proFacingH * 60;
    return {
      healthy:   Math.round(availMins * HEALTHY_UTIL   / avgMins),
      stretched: Math.round(availMins * STRETCHED_UTIL / avgMins),
      critical:  Math.round(availMins * CRITICAL_UTIL  / avgMins)
    };
  }

  // Three BA profiles + PM (separate metric)
  var soloNoMgmtProH = proHrs(0, false);    // hypothetical reference profile
  var soloMgmtProH   = proHrs(10, true);    // Mauricio — 10 directs assumed
  var pairedProH     = proHrs(10, false);   // PM absorbs team mgmt
  var soloNoMgmtCeil = ceilings(soloNoMgmtProH);
  var soloMgmtCeil   = ceilings(soloMgmtProH);
  var pairedCeil     = ceilings(pairedProH);

  var s2H = ["TL Type", "Example TLs", "Pro-Facing\nh/mo",
    "Avg min/org\n(model)",
    "🟢 Healthy\n(≤80%)", "🟡 Stretched\n(100%)", "🔴 Critical\n(≥115%)",
    "Call-Slot\nNote", "Notes"];
  ws.getRange(currentRow, 1, 1, s2H.length).setValues([s2H]);
  formatHeaderRow(ws, s2H.length, currentRow);
  ws.getRange(currentRow, 1, 1, s2H.length).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  currentRow++;

  var soloMgmtAdmin = adminHrs(10, true);
  var pairedAdmin   = adminHrs(10, false);

  var s2Data = [
    [
      "Solo BA — no team mgmt\n(reference profile, no one fits today)",
      "—",
      rd1(soloNoMgmtProH),
      Math.round(avgMins) + " min",
      soloNoMgmtCeil.healthy,
      soloNoMgmtCeil.stretched,
      soloNoMgmtCeil.critical,
      "~" + callSlotLimit + " orgs IF\nall need monthly calls",
      "Reference: what a BA carries when free of team-mgmt drag"
    ],
    [
      "Solo BA — with team mgmt\n(carries direct reports)",
      "Mauricio",
      rd1(soloMgmtProH),
      Math.round(avgMins) + " min",
      soloMgmtCeil.healthy,
      soloMgmtCeil.stretched,
      soloMgmtCeil.critical,
      "~" + callSlotLimitSoloMgmt + " orgs at currently\nscheduled 4 slots/day\n(could open more if needed)",
      "Loses " + rd1(soloMgmtAdmin - 17.2) + "h/mo to team mgmt; currently scheduled for 4 call slots/day (not a hard cap — adjustable based on actual demand)"
    ],
    [
      "Paired BA\n(PM absorbs team mgmt)",
      "Caitlin, Caleb,\nLisa, Kandyse, Soraya",
      rd1(pairedProH),
      Math.round(avgMins) + " min",
      pairedCeil.healthy,
      pairedCeil.stretched,
      pairedCeil.critical,
      "~" + callSlotLimit + " orgs IF\nall need monthly calls",
      "PM unlock = +" + rd1(soloMgmtAdmin - pairedAdmin) + "h/mo of pro-facing time (NOT extra call slots)"
    ],
    [
      "PM\n(measured separately)",
      "Anna, Shai, Vaughn,\nKelsey, Dustin",
      "—",
      "BKs supported,\nnot orgs",
      "≤ 8 BKs",
      "9–10 BKs",
      "11+ BKs",
      "N/A — no\norg outreach",
      "PM capacity = direct reports they coach. See Section ⑤b for current load."
    ]
  ];
  ws.getRange(currentRow, 1, s2Data.length, s2H.length).setValues(s2Data);
  var s2R = ws.getRange(currentRow, 1, s2Data.length, s2H.length);
  var s2B = s2R.getBackgrounds(), s2F = s2R.getFontColors(), s2W = s2R.getFontWeights();

  // Color the H/S/C columns for BA rows
  for (var rr = 0; rr < 3; rr++) {
    s2B[rr][4] = "#C6EFCE"; s2F[rr][4] = "#006100"; s2W[rr][4] = "bold";
    s2B[rr][5] = "#FFEB9C"; s2F[rr][5] = "#9C6500"; s2W[rr][5] = "bold";
    s2B[rr][6] = "#FFC7CE"; s2F[rr][6] = "#9C0006"; s2W[rr][6] = "bold";
  }
  // Hypothetical row — soften the type label to signal it's a reference
  s2B[0][0] = "#F2F3F4"; s2F[0][0] = "#888888";
  // PM row uses different metric — purple-tinted
  for (var c = 4; c <= 6; c++) {
    s2B[3][c] = "#E8DAEF"; s2F[3][c] = "#4A235A"; s2W[3][c] = "bold";
  }
  s2R.setBackgrounds(s2B).setFontColors(s2F).setFontWeights(s2W);
  s2R.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  for (var rh = 0; rh < s2Data.length; rh++) ws.setRowHeight(currentRow + rh, 50);
  formatDataRowsAt(ws, s2Data.length, s2H.length, currentRow);
  currentRow += s2Data.length + 2;

  // ================================================================
  // SECTION 2b: WHERE EACH REAL TL FALLS TODAY
  // ================================================================
  var s2bBannerWidth = 9;
  var s2bTitleRange = ws.getRange(currentRow, 1, 1, s2bBannerWidth);
  try { s2bTitleRange.breakApart(); } catch (e) {}
  s2bTitleRange.merge();
  ws.getRange(currentRow, 1).setValue("Where Each Real TL Falls Today")
    .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443")
    .setVerticalAlignment("middle");
  ws.setRowHeight(currentRow, 24);
  currentRow++;
  var s2bExplRange = ws.getRange(currentRow, 1, 1, s2bBannerWidth);
  try { s2bExplRange.breakApart(); } catch (e) {}
  s2bExplRange.merge();
  ws.getRange(currentRow, 1).setValue(
    "Current org count vs. their TL type's ceilings. Status uses the H/S/C bands above. " +
    "Detailed tier breakdown + utilization in Section ③.")
    .setFontSize(10).setFontFamily("Arial").setFontColor("#555555")
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
    .setVerticalAlignment("middle");
  ws.setRowHeight(currentRow, 22);
  currentRow++;

  var s2bH = ["Manager", "Team Lead", "TL Type", "Current Orgs",
    "🟢 Healthy", "🟡 Stretched", "🔴 Critical", "Status"];
  ws.getRange(currentRow, 1, 1, s2bH.length).setValues([s2bH]);
  formatHeaderRow(ws, s2bH.length, currentRow);
  currentRow++;

  var s2bRows = [];
  for (var bi = 0; bi < ALL_TEAM.length; bi++) {
    var bt = ALL_TEAM[bi];
    if (bt.role !== "BA") continue;
    var bem = bt.email;
    var bmgr = TL_INFO[bem] ? TL_INFO[bem].manager : "Other";
    var bRecs = records.filter(function(r) { return getTeamGroupKey(r.tlEmail) === bem; });
    if (bRecs.length === 0) continue;
    var bOrgs = bRecs.length;

    var bCeil, bTypeLabel;
    if (isSoloBA(bem)) {
      bCeil = soloMgmtCeil; bTypeLabel = "Solo BA — w/ team mgmt";
    } else {
      bCeil = pairedCeil;   bTypeLabel = "Paired BA";
    }

    var bStatus;
    if (bOrgs > bCeil.critical)        bStatus = "🔴 Critical (over 115%)";
    else if (bOrgs > bCeil.stretched)  bStatus = "🔴 Approaching Critical";
    else if (bOrgs > bCeil.healthy)    bStatus = "🟡 Stretched";
    else if (bOrgs >= bCeil.healthy * 0.5) bStatus = "🟢 Healthy";
    else                                bStatus = "🔵 Light Load";

    s2bRows.push([bmgr, bt.name, bTypeLabel, bOrgs,
      bCeil.healthy, bCeil.stretched, bCeil.critical, bStatus]);
  }
  // Sort: 🔴 first, then descending utilization vs healthy
  s2bRows.sort(function(a, b) {
    var aIsRed = a[7].indexOf("🔴") >= 0 ? 1 : 0;
    var bIsRed = b[7].indexOf("🔴") >= 0 ? 1 : 0;
    if (aIsRed !== bIsRed) return bIsRed - aIsRed;
    var aRatio = a[4] > 0 ? a[3] / a[4] : 0;
    var bRatio = b[4] > 0 ? b[3] / b[4] : 0;
    return bRatio - aRatio;
  });

  if (s2bRows.length > 0) {
    ws.getRange(currentRow, 1, s2bRows.length, s2bH.length).setValues(s2bRows);
    setPlainNumberFormat(ws, currentRow, s2bRows.length, [4,5,6,7]);
    var s2bR = ws.getRange(currentRow, 1, s2bRows.length, s2bH.length);
    var s2bB = s2bR.getBackgrounds(), s2bF = s2bR.getFontColors(), s2bW = s2bR.getFontWeights();
    for (var i = 0; i < s2bRows.length; i++) {
      // Manager color
      if (s2bRows[i][0] === "Judy") s2bB[i][0] = "#D6EAF8";
      else if (s2bRows[i][0] === "Karen") s2bB[i][0] = "#E8DAEF";
      // Status color
      var st = s2bRows[i][7];
      if (st.indexOf("🔴") >= 0)      { s2bB[i][7]="#FF9999"; s2bF[i][7]="#9C0006"; s2bW[i][7]="bold"; }
      else if (st.indexOf("🟡") >= 0) { s2bB[i][7]="#FFEB9C"; s2bF[i][7]="#9C6500"; s2bW[i][7]="bold"; }
      else if (st.indexOf("🟢") >= 0) { s2bB[i][7]="#C6EFCE"; s2bF[i][7]="#006100"; s2bW[i][7]="bold"; }
      else                            { s2bB[i][7]="#D6EAF8"; s2bF[i][7]="#1B4F72"; }
      // Current orgs color (vs ceilings)
      var cur = s2bRows[i][3], heal = s2bRows[i][4], strc = s2bRows[i][5], crit = s2bRows[i][6];
      if (cur > crit)        { s2bB[i][3]="#FF9999"; s2bF[i][3]="#9C0006"; s2bW[i][3]="bold"; }
      else if (cur > strc)   { s2bB[i][3]="#FFC7CE"; s2bF[i][3]="#9C0006"; s2bW[i][3]="bold"; }
      else if (cur > heal)   { s2bB[i][3]="#FFEB9C"; s2bF[i][3]="#9C6500"; }
      else                   { s2bB[i][3]="#C6EFCE"; s2bF[i][3]="#006100"; }
    }
    s2bR.setBackgrounds(s2bB).setFontColors(s2bF).setFontWeights(s2bW);
    formatDataRowsAt(ws, s2bRows.length, s2bH.length, currentRow);
    currentRow += s2bRows.length + 2;
  }

  // ================================================================
  // SECTION 2c: WHAT'S MODELED vs WHAT'S MEASURED  (transparency footnote)
  // ================================================================
  var s2cBannerWidth = 9;
  var s2cTitleRange = ws.getRange(currentRow, 1, 1, s2cBannerWidth);
  try { s2cTitleRange.breakApart(); } catch (e) {}
  s2cTitleRange.merge();
  ws.getRange(currentRow, 1).setValue("📋 What's Modeled vs. What's Measured")
    .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443")
    .setVerticalAlignment("middle");
  ws.setRowHeight(currentRow, 24);
  currentRow++;
  var s2cIntroRange = ws.getRange(currentRow, 1, 1, s2cBannerWidth);
  try { s2cIntroRange.breakApart(); } catch (e) {}
  s2cIntroRange.merge();
  ws.getRange(currentRow, 1).setValue(
    "Not every touchpoint has actual time data behind it. Some pieces of the capacity model are estimates from " +
    "Steve's framework; others come from live activity logs. This table makes the boundary explicit so Morgan can see " +
    "exactly what's measured vs. assumed.")
    .setFontSize(10).setFontFamily("Arial").setFontColor("#555555")
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
    .setVerticalAlignment("middle");
  ws.setRowHeight(currentRow, 38);
  currentRow++;

  var footH = ["Component", "Source", "Status"];
  ws.getRange(currentRow, 1, 1, 3).setValues([footH]);
  formatHeaderRow(ws, 3, currentRow);
  currentRow++;

  var footRows = [
    ["Tier classification (T1 / T2 / T3)",
     "Live data — based on org pending state, aging, contact recency",
     "✅ Measured per org"],
    ["Tier mix assumption (20% T1 / 60% T2 / 20% T3)",
     "Default model — used to compute the 22 min/org/mo average",
     "⚠️ Modeled — actual mix per TL shown in Section ③"],
    ["Time per call (~38 min true cost)",
     "Steve's framework: 25 min call + 8 min prep + show-up overhead",
     "⚠️ Modeled — call durations not logged in Salesforce"],
    ["Time per email (5 min flat)",
     "Steve's framework — varies by type (bulk / individual / reply)",
     "⚠️ Modeled — email send timestamps exist but read/compose times do not"],
    ["Time per SMS (2 min flat)",
     "Steve's framework — outbound vs inbound differ in real life",
     "🔄 Partial — SMS history tab integration coming next"],
    ["Time per chat (~20 min)",
     "Judy's update Apr 2026 — Intercom conversations run ~20 min",
     "⚠️ Modeled — Intercom durations not exposed in API yet"],
    ["Time per demo / Zoom mtg",
     "Folded into call-time bucket — not separately modeled",
     "⚠️ Modeled — actual demo durations not captured"],
    ["Activity counts (calls, emails, SMS, demos)",
     "Salesforce Tasks + Demos report",
     "✅ Measured — but SMS volume undercounts until SMS history tab is wired in"],
    ["Pro-facing hours budget per TL",
     "Steve's framework: 141.9h/mo total minus admin overhead by role",
     "✅ Measured (admin = team-mgmt cadence × directs)"],
    ["Healthy / Stretched / Critical bands (80% / 100% / 115%)",
     "Judy + Steve framework — sustainable / max / over",
     "✅ Defined — bands are a policy choice, not a measurement"]
  ];
  ws.getRange(currentRow, 1, footRows.length, 3).setValues(footRows);
  var footR = ws.getRange(currentRow, 1, footRows.length, 3);
  var footB = footR.getBackgrounds(), footF = footR.getFontColors(), footW = footR.getFontWeights();
  for (var fi = 0; fi < footRows.length; fi++) {
    var fst = footRows[fi][2];
    if (fst.indexOf("✅") >= 0)      { footB[fi][2] = "#C6EFCE"; footF[fi][2] = "#006100"; footW[fi][2] = "bold"; }
    else if (fst.indexOf("🔄") >= 0) { footB[fi][2] = "#FFEB9C"; footF[fi][2] = "#9C6500"; footW[fi][2] = "bold"; }
    else                              { footB[fi][2] = "#FCF3CF"; footF[fi][2] = "#7D6608"; }
  }
  footR.setBackgrounds(footB).setFontColors(footF).setFontWeights(footW);
  footR.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  formatDataRowsAt(ws, footRows.length, 3, currentRow);
  currentRow += footRows.length + 3;

  // ================================================================
  // SECTION 3: PER-TL ACTUAL LOAD (live data)
  // ================================================================
  formatSectionTitle(ws, currentRow, "③ Per-TL Load — Live Data with Tier Classification", 15);
  formatSectionExplainer(ws, currentRow + 1,
    "Each TL's org book classified into tiers from live tool data. Required time vs available time. " +
    "Utilization over 100% = overextended against Steve's framework.", 15);
  currentRow += 2;

  var s3H = ["Manager", "Team Lead", "Total Orgs",
    "T1 Active", "T2 Quarterly", "T3 Unresponsive", "T1 %",
    "Acts (Last 6 Mo)", "Acts /\nOrg", "Demo / Zoom\nMeetings", "Demos /\nMonth",
    "Pro h/mo\n(avail)", "Req h/mo", "Utilization", "Status"];
  ws.getRange(currentRow, 1, 1, s3H.length).setValues([s3H]);
  formatHeaderRow(ws, s3H.length, currentRow);
  ws.getRange(currentRow, 1, 1, s3H.length).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  currentRow++;

  // Last 6 months window for activity counts — fairer comparison than all-time
  // (Mauricio had near-zero activity before Jan 2026; all-time severely understates recent performance)
  var now6 = new Date();
  var sixMonthsAgo = new Date(now6);
  sixMonthsAgo.setMonth(sixMonthsAgo.getMonth() - 6);
  sixMonthsAgo.setDate(1);
  sixMonthsAgo.setHours(0,0,0,0);

  var s3Rows = [];
  for (var i = 0; i < ALL_TEAM.length; i++) {
    var t = ALL_TEAM[i];
    if (t.role !== "BA") continue;
    var email = t.email;
    var mgr = TL_INFO[email] ? TL_INFO[email].manager : "Other";
    var isCurrentModel = isSoloBA(email);  // solo BA = does team mgmt = "current model" semantics

    var tlRecs = records.filter(function(r) { return getTeamGroupKey(r.tlEmail) === email; });
    if (tlRecs.length === 0) continue;

    var t1=0, t2=0, t3=0;
    for (var j = 0; j < tlRecs.length; j++) {
      var tier = classifyTier(tlRecs[j]);
      if (tier===1) t1++; else if (tier===2) t2++; else t3++;
    }
    var totalOrgs = tlRecs.length;
    var reqMins = t1*CAP_T1_MINS + t2*CAP_T2_MINS + t3*CAP_T3_MINS;
    var reqH = rd1(reqMins/60);
    var availH = rd1(proHrs(10, isCurrentModel));
    var util = Math.round(reqMins / (availH * 60) * 100);
    var t1Pct = Math.round(t1/totalOrgs*100) + "%";

    // Activity counts — last 6 months only
    var td = (commsData && commsData.byTL) ? commsData.byTL[email] : null;
    var recentActs = 0;
    if (td && td.last30 !== undefined) {
      // Sum last7 + last30 + last90 from byTL (which tracks from today backward)
      // Better: count from activities directly for 6-month window
    }
    // Count from org activities for accurate 6-month window
    var orgIds3 = Object.keys((commsData && commsData.byOrg) || {});
    var recentActs6 = 0, recentDemos6 = 0;
    for (var oi = 0; oi < orgIds3.length; oi++) {
      var od3 = commsData.byOrg[orgIds3[oi]];
      if (!od3 || !od3.activities) continue;
      for (var ai = 0; ai < od3.activities.length; ai++) {
        var act3 = od3.activities[ai];
        if (act3.owner !== email) continue;
        if (!act3.date || act3.date < sixMonthsAgo) continue;
        recentActs6++;
        if (act3.type === "Demo" || act3.type === "Intro") recentDemos6++;
      }
    }
    var actsPerOrg = totalOrgs > 0 ? rd1(recentActs6 / totalOrgs) : 0;
    var demosPerMonth = rd1(recentDemos6 / 6);

    var status;
    if (util >= 120)      status = "🔴 Significantly Over";
    else if (util >= 100) status = "🟠 At/Over Capacity";
    else if (util >= 85)  status = "🟡 Near Capacity";
    else if (util >= 60)  status = "✅ Healthy";
    else                  status = "🔵 Room to Grow";

    s3Rows.push([mgr, t.name, totalOrgs, t1, t2, t3,
      t1Pct, recentActs6, actsPerOrg, recentDemos6, demosPerMonth,
      availH, reqH, util + "%", status]);
  }
  s3Rows.sort(function(a,b){ return (parseInt(b[13])||0)-(parseInt(a[13])||0); });

  if (s3Rows.length > 0) {
    ws.getRange(currentRow, 1, s3Rows.length, s3H.length).setValues(s3Rows);
    setPlainNumberFormat(ws, currentRow, s3Rows.length, [3,4,5,6,8,9,10,11,12,13]);
    var s3R = ws.getRange(currentRow, 1, s3Rows.length, s3H.length);
    var s3B = s3R.getBackgrounds(), s3F = s3R.getFontColors(), s3W = s3R.getFontWeights();

    // Col indices (0-based): Mgr=0 Name=1 Orgs=2 T1=3 T2=4 T3=5 T1%=6 Acts=7 A/O=8 Demos=9 D/Mo=10 AvailH=11 ReqH=12 Util=13 Status=14
    var actsPerOrgVals = s3Rows.map(function(r){return parseFloat(r[8])||0;});
    var actsAvg = actsPerOrgVals.reduce(function(a,b){return a+b;},0) / actsPerOrgVals.length;
    var demoVals = s3Rows.map(function(r){return parseFloat(r[10])||0;});
    var demoAvg = demoVals.reduce(function(a,b){return a+b;},0) / demoVals.length;

    for (var i = 0; i < s3Rows.length; i++) {
      // Manager color (col 0)
      if (s3Rows[i][0]==="Judy") s3B[i][0]="#D6EAF8";
      else if (s3Rows[i][0]==="Karen") s3B[i][0]="#E8DAEF";
      // T1% warning (col 6)
      var t1p2 = parseInt(s3Rows[i][6])||0;
      if (t1p2>=40)      { s3B[i][6]="#FF9999"; s3F[i][6]="#9C0006"; s3W[i][6]="bold"; }
      else if (t1p2>=25) { s3B[i][6]="#FFC7CE"; s3F[i][6]="#9C0006"; }
      else if (t1p2<=15) { s3B[i][6]="#C6EFCE"; s3F[i][6]="#006100"; }
      // Acts per org vs peer avg (col 8)
      var apo = parseFloat(s3Rows[i][8])||0;
      if (apo < actsAvg * 0.6)       { s3B[i][8]="#FF9999"; s3F[i][8]="#9C0006"; s3W[i][8]="bold"; }
      else if (apo < actsAvg * 0.85)  { s3B[i][8]="#FFC7CE"; s3F[i][8]="#9C0006"; }
      else if (apo >= actsAvg * 1.15) { s3B[i][8]="#C6EFCE"; s3F[i][8]="#006100"; }
      // Demo count (col 9)
      var dm = parseFloat(s3Rows[i][9])||0;
      if (dm === 0)     { s3B[i][9]="#FF9999"; s3F[i][9]="#9C0006"; s3W[i][9]="bold"; }
      else if (dm < 10) { s3B[i][9]="#FFC7CE"; s3F[i][9]="#9C0006"; }
      else              { s3B[i][9]="#C6EFCE"; s3F[i][9]="#006100"; }
      // Demos/month vs peer avg (col 10)
      var dpm = parseFloat(s3Rows[i][10])||0;
      if (dpm < demoAvg * 0.5)       { s3B[i][10]="#FFC7CE"; s3F[i][10]="#9C0006"; }
      else if (dpm >= demoAvg * 1.3)  { s3B[i][10]="#C6EFCE"; s3F[i][10]="#006100"; }
      // Utilization (col 13)
      var util2 = parseInt(s3Rows[i][13])||0;
      if (util2>=120)      { s3B[i][13]="#FF9999"; s3F[i][13]="#9C0006"; s3W[i][13]="bold"; }
      else if (util2>=100) { s3B[i][13]="#FFC7CE"; s3F[i][13]="#9C0006"; s3W[i][13]="bold"; }
      else if (util2>=85)  { s3B[i][13]="#FFEB9C"; s3F[i][13]="#9C6500"; }
      else                 { s3B[i][13]="#C6EFCE"; s3F[i][13]="#006100"; }
      var st = s3Rows[i][15];
      // Status (col 14)
      var st = s3Rows[i][14];
      if (st.indexOf("🔴")>=0)      { s3B[i][14]="#FF9999"; s3F[i][14]="#9C0006"; s3W[i][14]="bold"; }
      else if (st.indexOf("🟠")>=0) { s3B[i][14]="#FFC7CE"; s3F[i][14]="#9C0006"; }
      else if (st.indexOf("🟡")>=0) { s3B[i][14]="#FFEB9C"; s3F[i][14]="#9C6500"; }
      else if (st.indexOf("✅")>=0) { s3B[i][14]="#C6EFCE"; s3F[i][14]="#006100"; }
      else                           { s3B[i][14]="#D6EAF8"; s3F[i][14]="#1B4F72"; }
    }
    s3R.setBackgrounds(s3B).setFontColors(s3F).setFontWeights(s3W);
    formatDataRowsAt(ws, s3Rows.length, s3H.length, currentRow);
  }
  currentRow += s3Rows.length + 3;

  // ================================================================
  // SECTION 4: WHAT X ORGS REQUIRES — THREE SCENARIOS
  // ================================================================
  formatSectionTitle(ws, currentRow, "④ What X Orgs Actually Requires — Three Scenarios", 9);
  formatSectionExplainer(ws, currentRow + 1,
    "Solo BA budget = " + rd1(proHrs(10,true)) + "h/mo  |  " +
    "Paired BA budget = " + rd1(proHrs(10,false)) + "h/mo  |  " +
    "Call-slot capacity = ~" + callSlotLimit + " orgs at standard 6 mtgs/day × 50% show-up " +
    "(solo BA with team mgmt currently scheduled for 4 slots/day → ~" + callSlotLimitSoloMgmt + " orgs, but adjustable)", 9);
  currentRow += 2;

  var s4H = ["Orgs",
    "Solo BA h/mo", "Solo BA h/day", "vs Solo Budget",
    "Paired BA h/mo", "Paired BA h/day", "vs Paired Budget",
    "vs Call Limit", "Verdict"];
  ws.getRange(currentRow, 1, 1, s4H.length).setValues([s4H]);
  formatHeaderRow(ws, s4H.length, currentRow);
  // Color header groups
  var hdr4 = ws.getRange(currentRow, 1, 1, s4H.length);
  var h4B = hdr4.getBackgrounds();
  for (var c=1; c<=3; c++) h4B[0][c]="#5D6D7E";
  for (var c=4; c<=6; c++) h4B[0][c]="#0A2443";
  h4B[0][7]="#1A5276"; h4B[0][8]="#145A32";
  hdr4.setBackgrounds(h4B);
  currentRow++;

  var currentBudget = proHrs(10, true);
  var newBudget = proHrs(10, false);
  var orgTargets = [100, 125, 150, 175, 200, 225, 250, 275, 300];
  var s4Rows = [];
  for (var i = 0; i < orgTargets.length; i++) {
    var orgs = orgTargets[i];
    var mins = orgs * avgMins;
    var h = rd1(mins/60);
    var hDay = rd1(mins/60/CAP_DAYS_MONTH);
    var vsCurrentPct = Math.round((mins/60 / currentBudget - 1) * 100);
    var vsBAPct = Math.round((mins/60 / newBudget - 1) * 100);
    var vsCallLimit = orgs > callSlotLimit ?
      "+" + (orgs - callSlotLimit) + " over slot limit" :
      (callSlotLimit - orgs) + " slots spare";
    var verdict;
    if (vsBAPct > 25)          verdict = "🔴 Over both budgets";
    else if (vsBAPct > 5)      verdict = "🟠 Over BA budget";
    else if (vsBAPct > -15)    verdict = "🟡 Near BA budget";
    else if (vsCurrentPct < 0) verdict = "✅ Within both budgets";
    else                       verdict = "⚠️ Over current, OK for BA";
    s4Rows.push([orgs, h, hDay,
      (vsCurrentPct >= 0 ? "+" : "") + vsCurrentPct + "%",
      h, hDay,
      (vsBAPct >= 0 ? "+" : "") + vsBAPct + "%",
      vsCallLimit, verdict]);
  }
  ws.getRange(currentRow, 1, s4Rows.length, s4H.length).setValues(s4Rows);
  setPlainNumberFormat(ws, currentRow, s4Rows.length, [1]);
  var s4R = ws.getRange(currentRow, 1, s4Rows.length, s4H.length);
  var s4B = s4R.getBackgrounds(), s4F = s4R.getFontColors(), s4W = s4R.getFontWeights();
  for (var i = 0; i < s4Rows.length; i++) {
    var vc = parseInt(s4Rows[i][3])||0;
    var vb = parseInt(s4Rows[i][6])||0;
    if (vc>25)  { s4B[i][3]="#FF9999"; s4F[i][3]="#9C0006"; s4W[i][3]="bold"; }
    else if (vc>5) { s4B[i][3]="#FFC7CE"; s4F[i][3]="#9C0006"; }
    else if (vc<0) { s4B[i][3]="#C6EFCE"; s4F[i][3]="#006100"; }
    if (vb>25)  { s4B[i][6]="#FF9999"; s4F[i][6]="#9C0006"; s4W[i][6]="bold"; }
    else if (vb>5) { s4B[i][6]="#FFC7CE"; s4F[i][6]="#9C0006"; }
    else if (vb<-15){ s4B[i][6]="#C6EFCE"; s4F[i][6]="#006100"; }
    // vs call limit
    if (s4Rows[i][7].indexOf("over") >= 0) { s4B[i][7]="#FFEB9C"; s4F[i][7]="#9C6500"; }
    // Verdict
    var v = s4Rows[i][8];
    if (v.indexOf("🔴")>=0)      { for(var c=0;c<s4H.length;c++) s4B[i][c]="#FFC7CE"; s4F[i][8]="#9C0006"; s4W[i][8]="bold"; }
    else if (v.indexOf("🟠")>=0) { s4B[i][8]="#FFC7CE"; s4F[i][8]="#9C0006"; s4W[i][8]="bold"; }
    else if (v.indexOf("🟡")>=0) { s4B[i][8]="#FFEB9C"; s4F[i][8]="#9C6500"; }
    else if (v.indexOf("✅")>=0) { s4B[i][8]="#C6EFCE"; s4F[i][8]="#006100"; }
    else                          { s4B[i][8]="#FFEB9C"; s4F[i][8]="#9C6500"; }
  }
  s4R.setBackgrounds(s4B).setFontColors(s4F).setFontWeights(s4W);
  formatDataRowsAt(ws, s4Rows.length, s4H.length, currentRow);
  currentRow += s4Rows.length + 3;

  // ================================================================
  // SECTION 5: PM CO-LEAD — WHAT CHANGES VS WHAT DOESN'T
  // ================================================================
  formatSectionTitle(ws, currentRow, "⑤ PM Co-Lead Model — Transition Confirmed Complete (April 2026)", 4);
  formatSectionExplainer(ws, currentRow + 1,
    "PM transition is confirmed complete as of April 2026. " +
    "Anna Espinosa, Shai Bacani, Vaughn Merry, and Kelsey Jackson are fully in PM roles. " +
    "The " + rd1(adminHrs(10,true)-adminHrs(10,false)) + "h/month freed per BA is expected to be operational now. " +
    "⚠️ Data gap: no current system captures PM management hours in a decomposable way — see note below.", 4);
  currentRow += 2;

  var s5H = ["Area", "Solo BA\n(carries team mgmt)", "Paired BA\n(PM handles team)", "Impact on Pro Capacity"];
  ws.getRange(currentRow, 1, 1, 4).setValues([s5H]);
  formatHeaderRow(ws, 4, currentRow);
  ws.getRange(currentRow, 1, 1, 4).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  currentRow++;

  var s5Rows = [
    ["BK 1:1s, coaching, office hours", "BA owns: " + rd1(CAP_ONEONE_WEEKLY*10*CAP_WEEKS_MONTH + CAP_COACH_MONTHLY*10 + CAP_OFFICEHRS_WEEKLY*CAP_WEEKS_MONTH) + "h/mo", "PM owns — transition complete", "✅ Frees ~" + rd1(CAP_ONEONE_WEEKLY*10*CAP_WEEKS_MONTH + CAP_COACH_MONTHLY*10 + CAP_OFFICEHRS_WEEKLY*CAP_WEEKS_MONTH) + "h/mo for pro work"],
    ["General ops & BK management", "BA owns: " + rd1(CAP_GENOPS_MONTHLY*10) + "h/mo", "PM owns — transition complete", "✅ Frees ~" + rd1(CAP_GENOPS_MONTHLY*10) + "h/mo"],
    ["Total admin freed", rd1(adminHrs(10,true)) + "h/mo", rd1(adminHrs(10,false)) + "h/mo", "✅ +" + rd1(adminHrs(10,true)-adminHrs(10,false)) + "h/mo → ceiling: current ~150 → BA ~220"],
    ["", "", "", ""],
    ["Pro calls — scheduled blocks", "BA only (6 blocks/day)", "BA only — PM cannot take calls", "❌ Same 6 blocks/day regardless of PM"],
    ["Pro calls — show-up rate", "50% fill → 3 connections/day", "Still 50% fill → 3 connections/day", "❌ PM doesn't improve show-up rate"],
    ["Inbound chats & urgent issues", "BA only — relationship is BA-owned", "BA only — can't redirect to PM", "❌ No change"],
    ["Retention conversations", "BA only — highest stakes", "BA only", "❌ No change"],
    ["Org context across 200+ pros", "BA carries this cognitive load", "BA still carries this", "❌ PM model doesn't reduce book complexity"],
    ["", "", "", ""],
    ["⚠️ DATA GAP: PM hours", "No direct data source available", "Salesforce = pro outreach only. Zoom total minutes exist but can't be split by meeting type without admin Usage Reports access.", "📋 Recommend: PMs log internal activities in Salesforce, or request Zoom admin reporting access to make the 61h offset auditable"],
    ["", "", "", ""],
    ["CALL-SLOT CEILING", "6 × 50% × 21.5 days = 64 connections", "Same — 64 connections/month", "📌 Supports ~129 orgs if ALL need monthly calls"],
    ["CEILING WITH TIERED CADENCE", "~150 orgs (63.9h pro budget)", "~220 orgs (124.7h pro budget)", "📌 Tiered approach breaks the 129-org call limit"]
  ];
  ws.getRange(currentRow, 1, s5Rows.length, 4).setValues(s5Rows);
  ws.getRange(currentRow, 1, s5Rows.length, 4).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  var s5R = ws.getRange(currentRow, 1, s5Rows.length, 4);
  var s5B = s5R.getBackgrounds(), s5F = s5R.getFontColors(), s5W = s5R.getFontWeights();
  for (var i = 0; i < s5Rows.length; i++) {
    var imp = s5Rows[i][3];
    if (imp.indexOf("✅")>=0)      { s5B[i][3]="#C6EFCE"; s5F[i][3]="#006100"; }
    else if (imp.indexOf("❌")>=0) { s5B[i][3]="#FFC7CE"; s5F[i][3]="#9C0006"; }
    else if (imp.indexOf("📌")>=0) { s5B[i][3]="#D6EAF8"; s5F[i][3]="#1B4F72"; s5W[i][3]="bold"; }
    else if (imp.indexOf("📋")>=0) { s5B[i][3]="#FFEB9C"; s5F[i][3]="#9C6500"; s5W[i][3]="bold"; }
    if (s5Rows[i][0].indexOf("CEILING")>=0 || s5Rows[i][0].indexOf("CALL-SLOT")>=0) {
      for (var c=0;c<4;c++) { s5B[i][c]="#0A2443"; s5F[i][c]="#FFFFFF"; s5W[i][c]="bold"; }
    }
    if (s5Rows[i][0].indexOf("⚠️ DATA GAP")>=0) {
      for (var c=0;c<4;c++) { s5B[i][c]="#FFF3CD"; s5F[i][c]="#7D4E00"; }
      s5W[i][0]="bold";
    }
  }
  s5R.setBackgrounds(s5B).setFontColors(s5F).setFontWeights(s5W);
  formatDataRowsAt(ws, s5Rows.length, 4, currentRow);
  currentRow += s5Rows.length + 3;

  // ================================================================
  // SECTION 5b: PM CAPACITY MODEL — independent from BA model
  // ================================================================
  // Morgan: "The amount of orgs assigned to a bookkeeping advisor is completely
  // independent from the amount of orgs assigned to the project management TL.
  // Those are two different capacity models." (Apr 2026 review)
  formatSectionTitle(ws, currentRow, "⑤b PM Capacity — Team Management Load (Independent Model)", 11);
  // v5.5.2: source line is dynamic based on whether Roster tab is set up
  var bkSourceNote = rosterMap.available
    ? "✓ BKs Managed sourced directly from the Roster tab (org chart truth — includes Sr. BKs in PM's pod)."
    : "⚠️ BKs Managed derived from BA's org records (legacy fallback). Set up the Roster tab in this workbook to get direct counts from the org chart.";
  formatSectionExplainer(ws, currentRow + 1,
    "The PM role capacity is measured by number of bookkeepers managed — not orgs. " +
    "A PM managing 10 BKs spends time on 1:1s, coaching, check-downs, QA review, and escalation handling. " +
    "This model is independent from the BA org count model. " + bkSourceNote + " " +
    "⚠️ Data gap: PM time is not currently captured in Salesforce (pro-facing only). " +
    "These are estimates based on Steve's framework applied to the PM role.", 11);
  currentRow += 2;

  // PM admin time drivers
  var PM_ONEONE_MINS      = 30;   // per BK per week — 1:1 meeting
  var PM_CHECKDOWN_MINS   = 10;   // per BK per week — review checkdown/calendar
  var PM_COACHING_MINS    = 60;   // per BK per month — deeper coaching session
  var PM_QA_REVIEW_MINS   = 20;   // per BK per month — QA pass review
  var PM_ESCALATION_MINS  = 30;   // per week total — ad hoc escalations, TL comms, urgent issues
  var PM_MGMT_MTG_MINS    = 60;   // per week — team lead sync, manager 1:1, ops meetings
  var PM_ADMIN_MINS       = 30;   // per week — general admin, Asana, scheduling

  var pmWeeksPerMonth = 4.3;

  function pmHrsPerMonth(numBKs) {
    var weekly = (PM_ONEONE_MINS * numBKs) + (PM_CHECKDOWN_MINS * numBKs) +
                 PM_ESCALATION_MINS + PM_MGMT_MTG_MINS + PM_ADMIN_MINS;
    var monthly = (PM_COACHING_MINS * numBKs) + (PM_QA_REVIEW_MINS * numBKs);
    return rd1((weekly * pmWeeksPerMonth + monthly) / 60);
  }

  // Available hours: PMs still have some pro-facing time but much less
  // Full work month = 141.9h. PM has minimal direct pro contact so most time = team mgmt.
  var PM_AVAILABLE_HRS = 141.9;

  var pmH = ["PM Team Lead", "Manager", "BKs Managed",
    "Weekly 1:1s (h)", "Weekly Check-downs (h)",
    "Monthly Coaching (h)", "Monthly QA Reviews (h)",
    "Weekly Escalations + Mtgs (h)",
    "Total h/mo (est.)", "% of Available Time", "Status"];
  ws.getRange(currentRow, 1, 1, pmH.length).setValues([pmH]);
  formatHeaderRow(ws, pmH.length, currentRow);
  ws.getRange(currentRow, 1, 1, pmH.length).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  currentRow++;

  // PM team members
  var pmList = ALL_TEAM.filter(function(t){ return t.role === "PM"; });
  var pmRows = [];
  // v5.5.2: Track BK count source per PM so we can footnote (roster vs fallback) and
  // log if anyone falls through to the legacy org-derived path.
  var bkCountSourceLog = { roster: 0, fallback: 0 };
  for (var i = 0; i < pmList.length; i++) {
    var pm = pmList[i];
    var pmMgr = TL_INFO[pm.email] ? TL_INFO[pm.email].manager : "Other";

    // v5.5.2: PRIMARY — count BKs directly from Roster tab via PM's pod assignment.
    // The roster is the source of truth for "who reports to whom" — much more accurate
    // than deriving from which BK emails happen to appear in the BA's org records
    // (that approach double-counts for super pods and includes BKs from other teams
    // who happen to touch the BA's orgs via reassignment/MDS).
    var rosterCount = countBKsManagedByPM(pm.email, rosterMap);
    var numBKs;
    if (rosterCount && rosterCount.count > 0) {
      numBKs = rosterCount.count;
      bkCountSourceLog.roster++;
    } else {
      // FALLBACK: legacy org-derived count, used only if Roster tab missing or PM not in roster.
      var pairedBA = PAIR_GROUPS[pm.email];
      var baBkCount = 0;
      if (pairedBA) {
        var baRecs = records.filter(function(r){ return getTeamGroupKey(r.tlEmail) === pairedBA.baEmail; });
        var bkSet = {};
        for (var j=0; j<baRecs.length; j++) { if (baRecs[j].bkEmail) bkSet[baRecs[j].bkEmail]=true; }
        baBkCount = Object.keys(bkSet).length;
      }
      numBKs = baBkCount > 0 ? baBkCount : 10;  // ultimate fallback
      bkCountSourceLog.fallback++;
      Logger.log("Section 5b: PM " + pm.name + " (" + pm.email + ") — using fallback BK count " +
        numBKs + " (not found in roster)");
    }

    var weeklyOneOne  = rd1(PM_ONEONE_MINS * numBKs * pmWeeksPerMonth / 60);
    var weeklyCheck   = rd1(PM_CHECKDOWN_MINS * numBKs * pmWeeksPerMonth / 60);
    var monthCoach    = rd1(PM_COACHING_MINS * numBKs / 60);
    var monthQA       = rd1(PM_QA_REVIEW_MINS * numBKs / 60);
    var weeklyEsc     = rd1((PM_ESCALATION_MINS + PM_MGMT_MTG_MINS + PM_ADMIN_MINS) * pmWeeksPerMonth / 60);
    var totalH        = pmHrsPerMonth(numBKs);
    var pctAvail      = Math.round(totalH / PM_AVAILABLE_HRS * 100) + "%";

    var pmStatus;
    var pctNum = totalH / PM_AVAILABLE_HRS * 100;
    if (pctNum >= 90)      pmStatus = "🔴 Over Capacity";
    else if (pctNum >= 75) pmStatus = "🟠 Near Ceiling";
    else if (pctNum >= 50) pmStatus = "🟡 Moderate Load";
    else                   pmStatus = "✅ Capacity Available";

    pmRows.push([pm.name, pmMgr, numBKs,
      weeklyOneOne, weeklyCheck, monthCoach, monthQA, weeklyEsc,
      totalH, pctAvail, pmStatus]);
  }

  if (pmRows.length > 0) {
    ws.getRange(currentRow, 1, pmRows.length, pmH.length).setValues(pmRows);
    var pmR = ws.getRange(currentRow, 1, pmRows.length, pmH.length);
    var pmBg = pmR.getBackgrounds(), pmFc = pmR.getFontColors(), pmFw = pmR.getFontWeights();
    for (var i=0; i<pmRows.length; i++) {
      if (pmRows[i][1]==="Judy") pmBg[i][1]="#D6EAF8";
      else if (pmRows[i][1]==="Karen") pmBg[i][1]="#E8DAEF";
      // Total h/mo (col 8)
      var ph = parseFloat(pmRows[i][8])||0;
      var pa = ph / PM_AVAILABLE_HRS * 100;
      if (pa>=90)      { pmBg[i][8]="#FF9999"; pmFc[i][8]="#9C0006"; pmFw[i][8]="bold"; }
      else if (pa>=75) { pmBg[i][8]="#FFC7CE"; pmFc[i][8]="#9C0006"; }
      else if (pa>=50) { pmBg[i][8]="#FFEB9C"; pmFc[i][8]="#9C6500"; }
      else             { pmBg[i][8]="#C6EFCE"; pmFc[i][8]="#006100"; }
      // Status (col 10)
      var pst = pmRows[i][10];
      if (pst.indexOf("🔴")>=0)      { pmBg[i][10]="#FF9999"; pmFc[i][10]="#9C0006"; pmFw[i][10]="bold"; }
      else if (pst.indexOf("🟠")>=0) { pmBg[i][10]="#FFC7CE"; pmFc[i][10]="#9C0006"; }
      else if (pst.indexOf("🟡")>=0) { pmBg[i][10]="#FFEB9C"; pmFc[i][10]="#9C6500"; }
      else                            { pmBg[i][10]="#C6EFCE"; pmFc[i][10]="#006100"; }
    }
    pmR.setBackgrounds(pmBg).setFontColors(pmFc).setFontWeights(pmFw);
    formatDataRowsAt(ws, pmRows.length, pmH.length, currentRow);

    // PM ceiling table — how many BKs can a PM sustainably carry?
    currentRow += pmRows.length + 2;
    ws.getRange(currentRow, 1).setValue("PM Capacity Ceiling — How Many BKs Per PM?")
      .setFontSize(11).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
    currentRow++;
    var ceilH = ["BKs Managed", "Est. h/mo", "% of Available Time", "Assessment"];
    ws.getRange(currentRow, 1, 1, 4).setValues([ceilH]);
    formatHeaderRow(ws, 4, currentRow);
    currentRow++;
    var ceilRows = [];
    for (var n = 6; n <= 14; n++) {
      var ch = pmHrsPerMonth(n);
      var cp = Math.round(ch / PM_AVAILABLE_HRS * 100);
      var ca = cp >= 90 ? "🔴 Over capacity" : cp >= 75 ? "🟠 Near ceiling" : cp >= 50 ? "🟡 Manageable" : "✅ Room to grow";
      ceilRows.push([n, ch, cp + "%", ca]);
    }
    ws.getRange(currentRow, 1, ceilRows.length, 4).setValues(ceilRows);
    var cR = ws.getRange(currentRow, 1, ceilRows.length, 4);
    var cBg=cR.getBackgrounds(), cFc=cR.getFontColors(), cFw=cR.getFontWeights();
    for (var i=0; i<ceilRows.length; i++) {
      var cp2 = parseInt(ceilRows[i][2])||0;
      if (cp2>=90)      { cBg[i][1]="#FF9999"; cFc[i][1]="#9C0006"; cBg[i][3]="#FF9999"; cFc[i][3]="#9C0006"; cFw[i][3]="bold"; }
      else if (cp2>=75) { cBg[i][1]="#FFC7CE"; cFc[i][1]="#9C0006"; cBg[i][3]="#FFC7CE"; cFc[i][3]="#9C0006"; }
      else if (cp2>=50) { cBg[i][1]="#FFEB9C"; cFc[i][1]="#9C6500"; cBg[i][3]="#FFEB9C"; cFc[i][3]="#9C6500"; }
      else              { cBg[i][1]="#C6EFCE"; cFc[i][1]="#006100"; cBg[i][3]="#C6EFCE"; cFc[i][3]="#006100"; }
    }
    cR.setBackgrounds(cBg).setFontColors(cFc).setFontWeights(cFw);
    formatDataRowsAt(ws, ceilRows.length, 4, currentRow);
    currentRow += ceilRows.length;
    ws.getRange(currentRow + 1, 1).setValue(
      "⚠️ All PM hours are ESTIMATES — no direct time-tracking system captures PM management hours. " +
      "Time assumptions: 1:1 = 30 min/BK/week | Check-down review = 10 min/BK/week | " +
      "Coaching = 60 min/BK/month | QA review = 20 min/BK/month | Escalations + meetings + admin = 2h/week fixed.")
      .setFontSize(9).setFontColor("#888888").setFontStyle("italic").setFontFamily("Arial");
  }
  currentRow += 4;

  // ================================================================
  // SECTION 6: DEMO OUTCOMES — PER TL, LAST 6 MONTHS (Demos All Time only)
  // ================================================================
  var CAP_DEMO_ATTENDED_MINS  = 30;  // v5.5 Judy update Apr 29: ~30 min per Zoom demo (was 45)
  var CAP_DEMO_NOSHOW_MINS    = 10;  // v5.5 Judy update Apr 29: ~10 min for no-show handling (was 15)
  var CAP_DEMO_BOOKED_MINS    = 5;   // scheduling admin (meeting not yet occurred)

  formatSectionTitle(ws, currentRow,
    "⑥ Demo Outcomes by Team Lead — Last 6 Months (Demos All Time tab only)", 31);
  formatSectionExplainer(ws, currentRow + 1,
    "Demos All Time source only — Onboarding/Intro meetings not included. " +
    "Each month shows: Attended | Missed | Cancelled | Show-Up %.  " +
    "Show-Up % = Attended ÷ (Attended + Missed + Cancelled).  " +
    "Booked/Re-Sched excluded from show-up calc (not yet occurred).", 31);
  currentRow += 2;

  var demoByMonth = (commsData && commsData.demoOutcomesByMonth) || {};

  // Get last 6 months only
  var allDemoMonths = Object.keys(demoByMonth).sort();
  var last6Months = allDemoMonths.slice(-6);

  if (last6Months.length === 0) {
    ws.getRange(currentRow, 1).setValue("No demo data available.")
      .setFontSize(10).setFontFamily("Arial").setFontColor("#888888");
    currentRow += 3;
  } else {
    // Build month labels for headers
    var s6MonthLabels = [];
    for (var m = 0; m < last6Months.length; m++) {
      try {
        var md = new Date(last6Months[m] + "-15T12:00:00");
        s6MonthLabels.push(Utilities.formatDate(md, tz, "MMM yy"));
      } catch(e2) { s6MonthLabels.push(last6Months[m]); }
    }

    // Header: TL Type | Manager | Team Lead | [month: Att | Miss | Can | Show%] x 6 | 6-Mo Total | Avg Show-Up
    var s6H = ["TL Type", "Manager", "Team Lead"];
    for (var m = 0; m < s6MonthLabels.length; m++) {
      s6H.push(s6MonthLabels[m] + "\nAtt");
      s6H.push(s6MonthLabels[m] + "\nMiss");
      s6H.push(s6MonthLabels[m] + "\nCan");
      s6H.push(s6MonthLabels[m] + "\nShow%");
    }
    s6H.push("6-Mo\nAtt Total");
    s6H.push("6-Mo\nNon-Shows");
    s6H.push("6-Mo\nShow-Up %");

    ws.getRange(currentRow, 1, 1, s6H.length).setValues([s6H]);
    ws.getRange(currentRow, 1, 1, s6H.length)
      .setFontWeight("bold").setFontFamily("Arial").setFontSize(10)
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
      .setBackground("#0A2443").setFontColor("#FFFFFF").setHorizontalAlignment("center");
    ws.setRowHeight(currentRow, 42);

    // Color month column groups alternating
    var hdr6R = ws.getRange(currentRow, 1, 1, s6H.length);
    var hdr6B = hdr6R.getBackgrounds();
    var moColors = ["#1A5276","#145A32","#5D4037","#1B4F72","#4A235A","#0A2443"];
    for (var m = 0; m < last6Months.length; m++) {
      var baseCol = 3 + m * 4; // 0-indexed
      for (var c = 0; c < 4; c++) hdr6B[0][baseCol + c] = moColors[m % moColors.length];
    }
    hdr6R.setBackgrounds(hdr6B);
    currentRow++;

    // Build per-TL rows — only BA TLs (current model + new BA)
    var s6Rows = [];
    for (var i = 0; i < ALL_TEAM.length; i++) {
      var t = ALL_TEAM[i];
      if (t.role !== "BA") continue;

      var info6 = TL_INFO[t.email] || {};
      var mgr6 = info6.manager || getManager(t.email);
      var tlType6 = isSoloBA(t.email) ? "Solo" : "Paired";

      // Get per-TL demo outcomes — need to build from demoOutcomes per month
      // demoOutcomesByMonth is division total; we need per-TL per month
      // Use the demoOutcomes all-time for 6-mo totals, and byTL monthly from commsData.byTL
      var row6 = [tlType6, mgr6, info6.name || shortName(t.email)];
      var totalAtt = 0, totalNonShow = 0;

      for (var m = 0; m < last6Months.length; m++) {
        var mk6 = last6Months[m];
        // Access per-TL per-month data from demoOutcomesByTLMonth if available
        // For now build from commsData.byTL activity data for this month
        var tlDemoData = (commsData && commsData.demoOutcomesByTLMonth &&
                          commsData.demoOutcomesByTLMonth[t.email] &&
                          commsData.demoOutcomesByTLMonth[t.email][mk6]) || null;
        if (tlDemoData) {
          var mAtt = tlDemoData.attended || 0;
          var mMis = tlDemoData.missed || 0;
          var mCan = tlDemoData.cancelled || 0;
          var mClosed = mAtt + mMis + mCan;
          var mShow = mClosed > 0 ? rd1(mAtt / mClosed * 100) + "%" : "—";
          row6.push(mAtt, mMis, mCan, mShow);
          totalAtt += mAtt; totalNonShow += mMis + mCan;
        } else {
          row6.push("", "", "", "—");
        }
      }

      var overallClosed = totalAtt + totalNonShow;
      var overallShow = overallClosed > 0 ? rd1(totalAtt / overallClosed * 100) + "%" : "—";
      row6.push(totalAtt, totalNonShow, overallShow);
      s6Rows.push(row6);
    }

    // Sort: highest 6-mo attended first
    s6Rows.sort(function(a,b){ return (b[s6H.length-3]||0) - (a[s6H.length-3]||0); });

    if (s6Rows.length > 0) {
      ws.getRange(currentRow, 1, s6Rows.length, s6H.length).setValues(s6Rows);
      var s6R = ws.getRange(currentRow, 1, s6Rows.length, s6H.length);
      var s6B = s6R.getBackgrounds(), s6F = s6R.getFontColors(), s6W = s6R.getFontWeights();
      for (var i = 0; i < s6Rows.length; i++) {
        s6B[i][0] = s6Rows[i][0]==="Current" ? "#FFF3CD" : "#D1ECF1";
        if (s6Rows[i][1]==="Judy") s6B[i][1]="#D6EAF8";
        else if (s6Rows[i][1]==="Karen") s6B[i][1]="#E8DAEF";
        // Color show-up % columns (every 4th starting at index 6, and last col)
        for (var m = 0; m < last6Months.length; m++) {
          var showCol = 3 + m*4 + 3; // 0-indexed: the Show% col for this month
          var sv = parseFloat(s6Rows[i][showCol]);
          if (!isNaN(sv)) {
            if (sv>=70){s6B[i][showCol]="#C6EFCE";s6F[i][showCol]="#006100";s6W[i][showCol]="bold";}
            else if(sv>=50){s6B[i][showCol]="#FFEB9C";s6F[i][showCol]="#9C6500";}
            else{s6B[i][showCol]="#FFC7CE";s6F[i][showCol]="#9C0006";s6W[i][showCol]="bold";}
          }
        }
        // 6-mo show-up (last col)
        var sv6 = parseFloat(s6Rows[i][s6H.length-1]);
        if (!isNaN(sv6)) {
          if (sv6>=70){s6B[i][s6H.length-1]="#C6EFCE";s6F[i][s6H.length-1]="#006100";s6W[i][s6H.length-1]="bold";}
          else if(sv6>=50){s6B[i][s6H.length-1]="#FFEB9C";s6F[i][s6H.length-1]="#9C6500";}
          else{s6B[i][s6H.length-1]="#FFC7CE";s6F[i][s6H.length-1]="#9C0006";s6W[i][s6H.length-1]="bold";}
        }
      }
      s6R.setBackgrounds(s6B).setFontColors(s6F).setFontWeights(s6W);
      formatDataRowsAt(ws, s6Rows.length, s6H.length, currentRow);
    }
    currentRow += s6Rows.length + 3;
  }

  // ================================================================
  // SECTION 7: ORG BOOK GROWTH & LOSS — MONTH OVER MONTH
  // ================================================================
  formatSectionTitle(ws, currentRow,
    "⑦ Org Book Growth & Loss — Month over Month (from Snapshot History)", 9);
  formatSectionExplainer(ws, currentRow + 1,
    "Org counts derived from _History tab snapshots — each weekly run captures the full BA book of business " +
    "(ACTIVE + MDS + DAO; only DETACH orgs are excluded since they leave the BA entirely). " +
    "Added = orgs appearing this snapshot that were absent from the prior snapshot on a different date. " +
    "Removed = orgs present in prior snapshot but absent now (true detaches or roster reassignments). " +
    "⚠️ Note: Detach data in Asana is not fully comprehensive — removals here are the most accurate source available " +
    "but may lag actual detach dates by up to one week depending on when the report was last run.", 9);
  currentRow += 2;

  var histData = histDataCache;
  if (histData && histData.length >= 2) {

    // Build: dateStr → Set of orgIds
    // _History col 0 may come back as a JS Date object when read from Sheets.
    // Always normalize to "yyyy-MM-dd HH:mm" string via safeFormatDate.
    var snapOrgs = {};  // dateStr → { orgId: true }
    for (var i = 1; i < histData.length; i++) {
      var rawDate = histData[i][0];
      var dStr = "";
      if (rawDate instanceof Date && !isNaN(rawDate.getTime())) {
        dStr = Utilities.formatDate(rawDate, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
      } else {
        dStr = String(rawDate || "").trim();
      }
      var oId  = String(histData[i][1]).trim();
      if (!dStr || !oId) continue;
      if (!snapOrgs[dStr]) snapOrgs[dStr] = {};
      snapOrgs[dStr][oId] = true;
    }

    var snapDates = Object.keys(snapOrgs).sort();

    // Build month-level view: for each month keep the LAST snapshot of that month
    // mk2 is always "yyyy-MM" since dStr is now "yyyy-MM-dd HH:mm"
    var monthSnap = {};  // "yyyy-MM" → dateStr of last snapshot in that month
    for (var i = 0; i < snapDates.length; i++) {
      var mk2 = snapDates[i].substring(0, 7);
      monthSnap[mk2] = snapDates[i];  // last one wins (sorted asc)
    }
    var monthKeys = Object.keys(monthSnap).sort();

    var s7H = ["Month", "Snapshot Date", "Total Orgs", "Added", "Removed", "Net Change",
      "Judy Orgs", "Karen Orgs", "Running Total ∆ vs First"];
    ws.getRange(currentRow, 1, 1, s7H.length).setValues([s7H]);
    formatHeaderRow(ws, s7H.length, currentRow);
    currentRow++;

    // For per-manager split, need tl→manager
    var firstOrgCount = null;
    var s7Rows = [];
    var prevOrgSet = null;
    for (var i = 0; i < monthKeys.length; i++) {
      var mk2 = monthKeys[i];
      var snapDate = monthSnap[mk2];
      var currOrgs = snapOrgs[snapDate];
      var currOrgArr = Object.keys(currOrgs);
      var tot = currOrgArr.length;

      var added = 0, removed = 0;
      if (prevOrgSet) {
        for (var oid in currOrgs) { if (!prevOrgSet[oid]) added++; }
        for (var oid in prevOrgSet) { if (!currOrgs[oid]) removed++; }
      }
      var net = added - removed;

      // Per-manager split from history rows for this snapshot
      var judyOrgs = 0, karenOrgs = 0;
      for (var j = 1; j < histData.length; j++) {
        var rawJ = histData[j][0];
        var dJ = (rawJ instanceof Date && !isNaN(rawJ.getTime()))
          ? Utilities.formatDate(rawJ, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm")
          : String(rawJ || "").trim();
        if (dJ !== snapDate) continue;
        var tlE = String(histData[j][3]).trim();
        var mgr2 = getManager(tlE);
        if (mgr2 === "Judy")  judyOrgs++;
        else if (mgr2 === "Karen") karenOrgs++;
      }

      if (firstOrgCount === null) firstOrgCount = tot;
      var runDelta = tot - firstOrgCount;

      var monthLabel = mk2;
      try {
        var md2 = new Date(mk2 + "-15T12:00:00");
        monthLabel = Utilities.formatDate(md2, tz, "MMM yyyy");
      } catch(e2) {}

      s7Rows.push([monthLabel, snapDate.substring(0,10), tot,
        prevOrgSet ? added : "—", prevOrgSet ? removed : "—",
        prevOrgSet ? net : "—",
        judyOrgs || "", karenOrgs || "",
        runDelta !== 0 ? (runDelta > 0 ? "+" + runDelta : runDelta) : "baseline"]);

      prevOrgSet = currOrgs;
    }

    if (s7Rows.length > 0) {
      ws.getRange(currentRow, 1, s7Rows.length, s7H.length).setValues(s7Rows);
      setPlainNumberFormat(ws, currentRow, s7Rows.length, [3,4,5,7,8]);

      var s7R = ws.getRange(currentRow, 1, s7Rows.length, s7H.length);
      var s7B = s7R.getBackgrounds(), s7F = s7R.getFontColors(), s7W = s7R.getFontWeights();
      for (var i = 0; i < s7Rows.length; i++) {
        // Added — green
        if (typeof s7Rows[i][3] === "number" && s7Rows[i][3] > 0) { s7B[i][3]="#C6EFCE"; s7F[i][3]="#006100"; }
        // Removed — red
        if (typeof s7Rows[i][4] === "number" && s7Rows[i][4] > 0) { s7B[i][4]="#FFC7CE"; s7F[i][4]="#9C0006"; }
        // Net change
        var net2 = typeof s7Rows[i][5] === "number" ? s7Rows[i][5] : null;
        if (net2 !== null) {
          if (net2 > 0)       { s7B[i][5]="#C6EFCE"; s7F[i][5]="#006100"; s7W[i][5]="bold"; }
          else if (net2 < 0)  { s7B[i][5]="#FFC7CE"; s7F[i][5]="#9C0006"; s7W[i][5]="bold"; }
        }
        // Running delta
        var rd = String(s7Rows[i][8]);
        if (rd === "baseline") { s7B[i][8]="#D6EAF8"; s7F[i][8]="#1B4F72"; }
        else if (rd.startsWith("+")) { s7B[i][8]="#C6EFCE"; s7F[i][8]="#006100"; s7W[i][8]="bold"; }
        else if (rd.startsWith("-")) { s7B[i][8]="#FFC7CE"; s7F[i][8]="#9C0006"; s7W[i][8]="bold"; }
        // Manager columns — soft color
        s7B[i][6]="#EBF5FB"; // Judy
        s7B[i][7]="#F5EEF8"; // Karen
      }
      s7R.setBackgrounds(s7B).setFontColors(s7F).setFontWeights(s7W);
      formatDataRowsAt(ws, s7Rows.length, s7H.length, currentRow);
    }
    currentRow += s7Rows.length + 2;

    // Caveat note
    ws.getRange(currentRow, 1).setValue(
      "⚠️ Data caveat: These counts reflect orgs present in the weekly report run — not a real-time ledger. " +
      "Orgs detached between runs will appear as 'Removed' on the next snapshot. " +
      "Detach status is derived from Retention_Raw (live MBO Data Source feed) — " +
      "any org with Status 'To Be Churned' or 'Closed - Canceled' is flagged DETACH.")
      .setFontSize(9).setFontFamily("Arial").setFontColor("#888888").setFontStyle("italic");
    currentRow += 3;
  } else {
    ws.getRange(currentRow, 1).setValue("No snapshot history yet — run the full analysis at least once to populate this section.")
      .setFontSize(10).setFontFamily("Arial").setFontColor("#888888").setFontStyle("italic");
    currentRow += 3;
  }

  // ================================================================
  // SECTION 8: MONTHLY HOURS TREND
  // ================================================================
  formatSectionTitle(ws, currentRow,
    "⑧ Monthly Hours Trend — Actual Logged Outreach per TL", 19);
  formatSectionExplainer(ws, currentRow + 1,
    "Red = over available pro-facing budget for that TL type. " +
    "Solo BA budget = " + rd1(proHrs(10,true)) + "h/mo  |  " +
    "Paired BA budget = " + rd1(proHrs(10,false)) + "h/mo", 19);
  currentRow += 2;

  // Build monthly hours
  var tlMonthly = {};
  var tlDemoMonthly = {};  // separate tracker: demo/zoom meeting count per TL per month
  var orgIds2 = Object.keys(commsData.byOrg);
  // Figure out current month for projection
  var thisMonth = Utilities.formatDate(new Date(), tz, "yyyy-MM");
  var thisMonthDayOfMonth = new Date().getDate();
  var daysInThisMonth = new Date(new Date().getFullYear(), new Date().getMonth()+1, 0).getDate();
  var monthFraction = thisMonthDayOfMonth / daysInThisMonth;

  for (var i = 0; i < orgIds2.length; i++) {
    var od = commsData.byOrg[orgIds2[i]];
    if (!od.activities) continue;
    for (var j = 0; j < od.activities.length; j++) {
      var act = od.activities[j];
      var mk = Utilities.formatDate(act.date, tz, "yyyy-MM");
      var oe = act.owner;
      if (!tlMonthly[oe]) tlMonthly[oe] = {};
      if (!tlMonthly[oe][mk]) tlMonthly[oe][mk] = 0;
      var mins = 0;
      var at = act.type || "";
      if (at === "Call_Connected" || at === "Call") {
        // Use actual talk time (stored in minutes) — much more accurate than estimates
        var rawDur = (act.duration !== null && act.duration !== undefined) ? act.duration : CAP_MIN_CALL_MINS;
        mins = Math.max(rawDur, CAP_MIN_CALL_MINS);
      } else if (at === "Call_Voicemail" || at === "Voicemail") {
        mins = CAP_VM_MINS;
      } else if (at === "Call_NoAnswer") {
        mins = CAP_MIN_CALL_MINS;  // 2 min floor — dial + wait + log
      } else if (at === "Email_Bulk")       { mins = CAP_EMAIL_BULK_MINS; }
      else if (at === "Email_Individual")   { mins = CAP_EMAIL_INDIVIDUAL_MINS; }
      else if (at === "Email_Reply")        { mins = CAP_EMAIL_REPLY_MINS; }
      else if (at === "Email")              { mins = CAP_EMAIL_MINS; }
      else if (at === "SMS_Outbound" || at === "Text") { mins = CAP_SMS_OUTBOUND_MINS; }
      else if (at === "SMS_Inbound")        { mins = CAP_SMS_INBOUND_MINS; }
      else if (at === "Chat")               { mins = CAP_CHAT_MINS; }
      else if (at === "Demo" || at === "Intro") { mins = 0; }  // demos counted separately via demo outcomes
      else                                  { mins = 3; }
      // Per-activity overhead for account review + Salesforce logging
      // Demos excluded (handled in demo section with confirmed times)
      if (at !== "Demo" && at !== "Intro") mins += CAP_OVERHEAD_MINS;
      tlMonthly[oe][mk] += mins;

      // Track demo/zoom meetings separately (Demo = Salesforce demo, Intro = first meeting)
      if (act.type === "Demo" || act.type === "Intro") {
        if (!tlDemoMonthly[oe]) tlDemoMonthly[oe] = {};
        if (!tlDemoMonthly[oe][mk]) tlDemoMonthly[oe][mk] = 0;
        tlDemoMonthly[oe][mk]++;
      }
    }
  }

  var allMonths = {};
  for (var e in tlMonthly) { for (var m in tlMonthly[e]) allMonths[m] = true; }
  var monthList = Object.keys(allMonths).sort().slice(-6);
  var monthLabels = [];
  for (var m = 0; m < monthList.length; m++) {
    try {
      var d = new Date(monthList[m] + "-15T12:00:00");
      var label = Utilities.formatDate(d, tz, "MMM yy");
      if (monthList[m] === thisMonth) label += " *";  // mark partial month
      monthLabels.push(label);
    } catch(e2) { monthLabels.push(monthList[m]); }
  }

  // Build demo-count labels (same months, different prefix)
  var demoMonthLabels = monthLabels.map(function(l){ return "Demos\n" + l; });

  var s6H = ["Manager", "Team Lead", "Current Orgs"]
    .concat(monthLabels)
    .concat(["Proj. Full Month *", "Avg h/Day *", "Budget\n(this type)"])
    .concat(demoMonthLabels)
    .concat(["Demos\nProj. Full Mo *"]);
  ws.getRange(currentRow, 1, 1, s6H.length).setValues([s6H]);
  formatHeaderRow(ws, s6H.length, currentRow);
  ws.getRange(currentRow, 1, 1, s6H.length).setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  var demoHeaderStart = 3 + monthList.length + 3 + 1;  // after orgs + hours + proj + daily + budget
  var demoHeaderRange = ws.getRange(currentRow, demoHeaderStart, 1, monthList.length + 1);
  demoHeaderRange.setBackground("#1A5276");
  currentRow++;

  // Business days in each month (approx 21.5 avg; use 22 for partial month projection)
  var BIZ_DAYS_PER_MONTH = 21.5;
  var bizDaysThisMonth = Math.round(BIZ_DAYS_PER_MONTH * monthFraction);

  var s6Rows = [];
  for (var i = 0; i < ALL_TEAM.length; i++) {
    var t = ALL_TEAM[i];
    if (t.role !== "BA") continue;
    var email = t.email;
    var mgr2 = TL_INFO[email] ? TL_INFO[email].manager : "Other";
    var orgCnt = records.filter(function(r){return getTeamGroupKey(r.tlEmail)===email;}).length;
    var budgetH = rd1(proHrs(10, isSoloBA(email)));  // solo BAs carry team mgmt overhead, paired BAs don't
    var row = [mgr2, t.name, orgCnt];

    // Hours columns
    var currentMonthH = "";
    for (var m = 0; m < monthList.length; m++) {
      var h = tlMonthly[email] && tlMonthly[email][monthList[m]] ?
        rd1(tlMonthly[email][monthList[m]] / 60) : "";
      row.push(h);
      if (monthList[m] === thisMonth) currentMonthH = h;
    }
    var projH = (currentMonthH !== "" && monthFraction > 0) ?
      rd1(parseFloat(currentMonthH) / monthFraction) : "";
    // Avg h/day = projected full month ÷ business days
    var dailyH = (projH !== "") ? rd1(parseFloat(projH) / BIZ_DAYS_PER_MONTH) : "";
    row.push(projH);
    row.push(dailyH);
    row.push(budgetH);

    // Demo count columns
    var currentMonthDemos = "";
    for (var m = 0; m < monthList.length; m++) {
      var dc = tlDemoMonthly[email] && tlDemoMonthly[email][monthList[m]] ?
        tlDemoMonthly[email][monthList[m]] : "";
      row.push(dc);
      if (monthList[m] === thisMonth) currentMonthDemos = dc;
    }
    var projDemos = (currentMonthDemos !== "" && monthFraction > 0) ?
      Math.round(parseFloat(currentMonthDemos) / monthFraction) : "";
    row.push(projDemos);

    s6Rows.push({ row: row, isCurrent: isSoloBA(email), email: email });
  }
  s6Rows.sort(function(a,b){
    var aH=parseFloat(a.row[3+monthList.length])||0;
    var bH=parseFloat(b.row[3+monthList.length])||0;
    return bH - aH;
  });
  var s6RowData = s6Rows.map(function(x){return x.row;});

  if (s6RowData.length > 0) {
    ws.getRange(currentRow, 1, s6RowData.length, s6H.length).setValues(s6RowData);
    var s6R = ws.getRange(currentRow, 1, s6RowData.length, s6H.length);
    var s6B = s6R.getBackgrounds(), s6F = s6R.getFontColors(), s6W = s6R.getFontWeights();
    var budgetColIdx = 3 + monthList.length + 2;  // 0-indexed: mgr+name+orgs + months + proj + daily
    var projColIdx   = 3 + monthList.length;
    var dailyColIdx  = 3 + monthList.length + 1;
    var demoStartIdx = budgetColIdx + 1;

    for (var i = 0; i < s6RowData.length; i++) {
      var isCurr6 = s6Rows[i].isCurrent;
      var budget6 = parseFloat(s6RowData[i][budgetColIdx]) || (isCurr6 ? proHrs(10,true) : proHrs(10,false));
      // Manager coloring (col 0)
      if (s6RowData[i][0]==="Judy") s6B[i][0]="#D6EAF8";
      else if (s6RowData[i][0]==="Karen") s6B[i][0]="#E8DAEF";

      // Color monthly hours columns (0-indexed start = 3)
      for (var m = 0; m < monthList.length; m++) {
        var col = 3 + m;
        var h = parseFloat(s6RowData[i][col])||0;
        if (h===0) continue;
        var isPartial = monthList[m] === thisMonth;
        var compareH = isPartial ? h / monthFraction : h;
        if (compareH > budget6)          { s6B[i][col]="#FF9999"; s6F[i][col]="#9C0006"; s6W[i][col]="bold"; }
        else if (compareH > budget6*0.9) { s6B[i][col]="#FFC7CE"; s6F[i][col]="#9C0006"; }
        else if (compareH > budget6*0.7) { s6B[i][col]="#FFEB9C"; s6F[i][col]="#9C6500"; }
        else                             { s6B[i][col]="#C6EFCE"; s6F[i][col]="#006100"; }
      }
      // Projected hours column
      var projH2 = parseFloat(s6RowData[i][projColIdx])||0;
      if (projH2 > 0) {
        s6B[i][projColIdx]="#EAF2FF"; s6F[i][projColIdx]="#1B4F72"; s6W[i][projColIdx]="bold";
        if (projH2 > budget6) { s6B[i][projColIdx]="#FF9999"; s6F[i][projColIdx]="#9C0006"; }
      }
      // Daily avg column — green if < 6h/day (sustainable), red if > 8h/day
      var dH = parseFloat(s6RowData[i][dailyColIdx])||0;
      if (dH > 0) {
        s6B[i][dailyColIdx]="#D6EAF8"; s6F[i][dailyColIdx]="#1B4F72"; s6W[i][dailyColIdx]="bold";
        if (dH > 8) { s6B[i][dailyColIdx]="#FF9999"; s6F[i][dailyColIdx]="#9C0006"; }
        else if (dH > 6) { s6B[i][dailyColIdx]="#FFEB9C"; s6F[i][dailyColIdx]="#9C6500"; }
      }
      // Budget column
      s6B[i][budgetColIdx]="#D6EAF8"; s6F[i][budgetColIdx]="#1B4F72";

      // Demo count columns
      for (var m = 0; m < monthList.length; m++) {
        var dcol = demoStartIdx + m;
        var dv = parseFloat(s6RowData[i][dcol])||0;
        if (dv === 0) { s6B[i][dcol]="#F2F3F4"; s6F[i][dcol]="#AAAAAA"; }
        else if (dv >= 10) { s6B[i][dcol]="#D1ECF1"; s6F[i][dcol]="#0C5460"; }
        else if (dv >= 5)  { s6B[i][dcol]="#BEE5EB"; s6F[i][dcol]="#0C5460"; }
        else               { s6B[i][dcol]="#EAF2FF"; s6F[i][dcol]="#1B4F72"; }
      }
      var pdcol = demoStartIdx + monthList.length;
      var pdv = parseFloat(s6RowData[i][pdcol])||0;
      if (pdv > 0) { s6B[i][pdcol]="#D1ECF1"; s6F[i][pdcol]="#0C5460"; s6W[i][pdcol]="bold"; }
    }
    s6R.setBackgrounds(s6B).setFontColors(s6F).setFontWeights(s6W);
    formatDataRowsAt(ws, s6RowData.length, s6H.length, currentRow);
  }

  // Footnote
  ws.getRange(currentRow + s6RowData.length + 1, 1).setValue(
    "* Partial month — hours projected to end of month based on pace to date.  " +
    "Avg h/Day = projected full month ÷ 21.5 business days.  " +
    "Connected call time uses actual Salesforce timestamps (Disconnected − Connected) [✓ MEASURED]. " +
    "Email time: Bulk = 7 min [⚠ ASSUMPTION]  |  Individual = 10 min [⚠ ASSUMPTION]  |  Reply/Engaged = 20 min [⚠ ASSUMPTION].  " +
    "SMS: Outbound = 7 min [⚠ ASSUMPTION]  |  Inbound = 13 min [⚠ ASSUMPTION].  Chat = 30 min [⚠ ASSUMPTION — pending Intercom Phase 2 measurement].  " +
    "Voicemail = 7 min [✓ MEASURED — Judy confirmed].  No-Answer = 6 min [✓ MEASURED — Judy confirmed].  " +
    "All include " + CAP_OVERHEAD_MINS + " min/activity overhead for context switch + logging [⚠ ASSUMPTION — conservative floor].")
    .setFontSize(9).setFontFamily("Arial").setFontColor("#888888").setFontStyle("italic");

  // ================================================================
  // SECTION 8: PER-ORG-PER-MONTH ENGAGEMENT — Morgan's Framework (v5.5)
  // ================================================================
  // What Morgan wants: for each BA, what's the actual engagement intensity per org per month?
  // Steve's headcount baseline = 30 min/org/month. Morgan: "is this greater than 30 minutes? what's the baseline there?"
  // Three subsections:
  //   8a. Current month — actual time/org and engagement metrics, vs 30-min baseline
  //   8b. 6-month trend — to see directional shift
  //   8c. Headcount forecast — given healthy benchmark, how many BAs needed for total org count
  // Advance past Section 6's data rows and footnote (Section 6 left currentRow at the START of its data).
  currentRow = currentRow + s6RowData.length + 3;
  formatSectionTitle(ws, currentRow,
    "⑧ Per-Org-Per-Month Engagement — Morgan's Measurement-Driven Framework", 13);
  formatSectionExplainer(ws, currentRow + 1,
    "What Morgan asked for: actual engagement intensity per org per month for each BA, compared against Steve's 30-min/org/month baseline " +
    "from the current headcount model. This is observation-driven, not assumption-driven — it answers \"is this BA spending more or less " +
    "than the baseline assumption?\" and \"what does healthy engagement actually look like in our data?\"", 13);
  currentRow += 3;

  // Build per-TL per-month outreach data
  var outreach = computeTLOutreachByMonth(commsData, intercomData);
  var tlMonth = outreach.tlMonth;
  var intercomUO = outreach.intercomUniqueOrgs;
  // v5.5.4: Rolling 30-day window for Section 8a (replaces "current month" which is empty on the 1st)
  var tlLast30 = outreach.tlLast30 || {};
  var intercomUOLast30 = outreach.intercomUniqueOrgsLast30 || {};
  var windowLabel = outreach.windowLabel || "";

  // Determine current month (most recent month with any data across all TLs)
  var allMonthKeys = {};
  var tlmKeys = Object.keys(tlMonth);
  for (var i = 0; i < tlmKeys.length; i++) {
    var mks = Object.keys(tlMonth[tlmKeys[i]]);
    for (var j = 0; j < mks.length; j++) allMonthKeys[mks[j]] = true;
  }
  var sortedMonths = Object.keys(allMonthKeys).sort();
  var currentMonth = sortedMonths.length > 0 ? sortedMonths[sortedMonths.length - 1] : Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM");
  var trendMonths = sortedMonths.slice(-6);  // Last 6 months for the trend subsection

  // BA list (only Bookkeeping Advisers — PMs excluded since they don't own pro outreach)
  var baList = [];
  for (var i = 0; i < ALL_TEAM.length; i++) {
    var t = ALL_TEAM[i];
    if (t.role === "BA") baList.push(t);
  }

  // ----------------------------------------------------------------
  // SUBSECTION 8a — Last 30 Days Engagement vs 30-min Baseline
  // v5.5.4: switched from calendar-month (broke on 1st of month) to rolling 30-day window
  // ----------------------------------------------------------------
  formatSectionTitle(ws, currentRow,
    "8a. Last 30 Days (" + windowLabel + ") — Time per Org vs 30-min Baseline", 13);
  formatSectionExplainer(ws, currentRow + 1,
    "Active orgs excludes MDS (Sr. BK assigned). Total Min/Org = sum of all activity time ÷ active orgs. " +
    "30-min baseline is Steve's current headcount model assumption. Per-activity times: Connected call = actual talk minutes, " +
    "Email Reply = " + CAP_EMAIL_REPLY_MINS + "+5min, Chat Reply = " + CAP_CHAT_MINS + "+5min, " +
    "Inbound SMS = " + CAP_SMS_INBOUND_MINS + "+5min, Demo = " + 30 + "min.", 13);
  currentRow += 2;

  var s8aH = ["Manager", "BA", "Active\nOrgs", "Talk Min/\nOrg", "Email Replies/\nOrg",
    "Chat Replies/\nOrg", "Unique Chat\nOrgs/Mo", "Inbound SMS/\nOrg", "Demos/\nOrg",
    "Engaged\nOrgs %", "Total Min/\nOrg", "vs 30-min\nBaseline", "Status"];
  ws.getRange(currentRow, 1, 1, s8aH.length).setValues([s8aH]);
  formatHeaderRow(ws, s8aH.length, currentRow);
  currentRow++;

  var s8aRows = [];
  // Stash for healthy benchmark + headcount forecast (subsection 8c)
  var baMetrics = [];
  for (var i = 0; i < baList.length; i++) {
    var ba = baList[i];
    var info = TL_INFO[ba.email] || {};
    var manager = info.manager || getManager(ba.email);

    // Active orgs assigned to this BA — exclude MDS so we measure their actual book
    var activeOrgs = 0;
    for (var r = 0; r < records.length; r++) {
      var rec = records[r];
      if (rec.tlEmail === ba.email && rec.orgStatus !== "MDS" && rec.orgStatus !== "DETACH") activeOrgs++;
    }

    var mo = tlLast30[ba.email] || null;
    var uniqueChatOrgs = intercomUOLast30[ba.email] || 0;
    var engagedOrgsCount = mo ? Object.keys(mo.orgs).length : 0;
    var engagedPct = activeOrgs > 0 ? (engagedOrgsCount / activeOrgs * 100) : 0;

    var talkMins = mo ? (mo.talkMins || 0) : 0;
    var emailReplies = mo ? mo.emailReply : 0;
    var chatReplies = mo ? mo.chat : 0;
    var smsInbound = mo ? mo.smsInbound : 0;
    var demos = mo ? mo.demos : 0;
    // v5.5.4: BA outreach effort that doesn't depend on a pro responding.
    // Without these, the model under-credits TLs working hard on unresponsive pros
    // (Soraya's case): voicemails, no-answers, outbound emails, outbound SMS were all invisible.
    var callVoicemails = mo ? (mo.callVoicemail || 0) : 0;
    var callNoAnswers  = mo ? (mo.callNoAnswer || 0)  : 0;
    var emailIndividual = mo ? (mo.emailIndividual || 0) : 0;
    var emailBulk       = mo ? (mo.emailBulk || 0)       : 0;
    var smsOutbound     = mo ? (mo.smsOutbound || 0)     : 0;

    // Total time spent on outreach — now includes BA effort regardless of pro response.
    // Pro-engagement activity (top block) + BA-initiated outreach (bottom block).
    var totalMins =
      // Pro engaged
      talkMins +
      (emailReplies     * (CAP_EMAIL_REPLY_MINS      + CAP_OVERHEAD_MINS)) +
      (chatReplies      * (CAP_CHAT_MINS             + CAP_OVERHEAD_MINS)) +
      (smsInbound       * (CAP_SMS_INBOUND_MINS      + CAP_OVERHEAD_MINS)) +
      (demos            * 30) +
      // BA outreach without pro response
      (callVoicemails   * (CAP_VM_MINS               + CAP_OVERHEAD_MINS)) +
      (callNoAnswers    * (CAP_MIN_CALL_MINS         + CAP_OVERHEAD_MINS)) +
      (emailIndividual  * (CAP_EMAIL_INDIVIDUAL_MINS + CAP_OVERHEAD_MINS)) +
      (emailBulk        * (CAP_EMAIL_BULK_MINS       + CAP_OVERHEAD_MINS)) +
      (smsOutbound      * (CAP_SMS_OUTBOUND_MINS     + CAP_OVERHEAD_MINS));

    var totalMinPerOrg = activeOrgs > 0 ? totalMins / activeOrgs : 0;
    var vsBaseline    = totalMinPerOrg - 30;
    var status =
      totalMinPerOrg >= 30 ? "✅ At/Above" :
      totalMinPerOrg >= 20 ? "⚠️ Below"   :
      totalMinPerOrg >= 10 ? "🔴 Well Below" :
                             "🚨 Critically Low";

    baMetrics.push({
      manager: manager, name: ba.name, email: ba.email,
      activeOrgs: activeOrgs,
      totalMinPerOrg: totalMinPerOrg,
      totalMins: totalMins,
      engagedPct: engagedPct
    });

    s8aRows.push([
      manager, ba.name, activeOrgs,
      activeOrgs > 0 ? rd1(talkMins / activeOrgs) : 0,
      activeOrgs > 0 ? rd1(emailReplies / activeOrgs) : 0,
      activeOrgs > 0 ? rd1(chatReplies / activeOrgs) : 0,
      uniqueChatOrgs,
      activeOrgs > 0 ? rd1(smsInbound / activeOrgs) : 0,
      activeOrgs > 0 ? rd1(demos / activeOrgs) : 0,
      rd1(engagedPct) + "%",
      rd1(totalMinPerOrg),
      (vsBaseline >= 0 ? "+" : "") + rd1(vsBaseline) + " min",
      status
    ]);
  }

  // Sort: highest total min/org first (healthy at top, low at bottom)
  s8aRows.sort(function(a, b) { return b[10] - a[10]; });

  if (s8aRows.length > 0) {
    ws.getRange(currentRow, 1, s8aRows.length, s8aH.length).setValues(s8aRows);
    var s8aRange = ws.getRange(currentRow, 1, s8aRows.length, s8aH.length);
    var s8aBgs = s8aRange.getBackgrounds(), s8aFcs = s8aRange.getFontColors(), s8aFws = s8aRange.getFontWeights();
    for (var i = 0; i < s8aRows.length; i++) {
      // Manager color
      if (s8aRows[i][0] === "Judy")  s8aBgs[i][0] = "#D6EAF8";
      else if (s8aRows[i][0] === "Karen") s8aBgs[i][0] = "#E8DAEF";
      // Total Min/Org and vs Baseline + Status — color by tier
      var tmpo = s8aRows[i][10];
      if (tmpo >= 30)      { s8aBgs[i][10] = "#C6EFCE"; s8aFcs[i][10] = "#006100"; s8aFws[i][10] = "bold";
                             s8aBgs[i][11] = "#C6EFCE"; s8aFcs[i][11] = "#006100";
                             s8aBgs[i][12] = "#C6EFCE"; s8aFcs[i][12] = "#006100"; s8aFws[i][12] = "bold"; }
      else if (tmpo >= 20) { s8aBgs[i][10] = "#FFEB9C"; s8aFcs[i][10] = "#9C6500";
                             s8aBgs[i][11] = "#FFEB9C"; s8aFcs[i][11] = "#9C6500";
                             s8aBgs[i][12] = "#FFEB9C"; s8aFcs[i][12] = "#9C6500"; s8aFws[i][12] = "bold"; }
      else if (tmpo >= 10) { s8aBgs[i][10] = "#FFC7CE"; s8aFcs[i][10] = "#9C0006";
                             s8aBgs[i][11] = "#FFC7CE"; s8aFcs[i][11] = "#9C0006";
                             s8aBgs[i][12] = "#FFC7CE"; s8aFcs[i][12] = "#9C0006"; s8aFws[i][12] = "bold"; }
      else                 { s8aBgs[i][10] = "#FF9999"; s8aFcs[i][10] = "#9C0006"; s8aFws[i][10] = "bold";
                             s8aBgs[i][11] = "#FF9999"; s8aFcs[i][11] = "#9C0006"; s8aFws[i][11] = "bold";
                             s8aBgs[i][12] = "#FF9999"; s8aFcs[i][12] = "#9C0006"; s8aFws[i][12] = "bold"; }
    }
    s8aRange.setBackgrounds(s8aBgs).setFontColors(s8aFcs).setFontWeights(s8aFws);
    formatDataRowsAt(ws, s8aRows.length, s8aH.length, currentRow);

    // Baseline reference row
    ws.getRange(currentRow + s8aRows.length, 11).setValue(30)
      .setFontWeight("bold").setBackground("#D6EAF8").setHorizontalAlignment("center");
    ws.getRange(currentRow + s8aRows.length, 1).setValue("Steve's 30-min baseline →")
      .setFontWeight("bold").setHorizontalAlignment("right").setFontColor("#555555");
  }
  currentRow += s8aRows.length + 3;

  // ----------------------------------------------------------------
  // SUBSECTION 8b — 6-Month Trend (Min/Org)
  // ----------------------------------------------------------------
  formatSectionTitle(ws, currentRow,
    "8b. 6-Month Trend — Total Min/Org per Month", 11);
  formatSectionExplainer(ws, currentRow + 1,
    "Same calculation as 8a, applied across the last 6 months. Use this to spot directional shift " +
    "(is the BA trending up toward the baseline or away from it?). Empty cells = no activity that month.", 11);
  currentRow += 2;

  var s8bH = ["Manager", "BA", "Active\nOrgs"].concat(trendMonths).concat(["Avg", "Trend"]);
  ws.getRange(currentRow, 1, 1, s8bH.length).setValues([s8bH]);
  formatHeaderRow(ws, s8bH.length, currentRow);
  currentRow++;

  var s8bRows = [];
  for (var i = 0; i < baList.length; i++) {
    var ba = baList[i];
    var info = TL_INFO[ba.email] || {};
    var manager = info.manager || getManager(ba.email);
    var activeOrgs = 0;
    for (var r = 0; r < records.length; r++) {
      if (records[r].tlEmail === ba.email && records[r].orgStatus !== "MDS" && records[r].orgStatus !== "DETACH") activeOrgs++;
    }

    var row = [manager, ba.name, activeOrgs];
    var monthVals = [];
    for (var m = 0; m < trendMonths.length; m++) {
      var mk = trendMonths[m];
      var mo2 = (tlMonth[ba.email] && tlMonth[ba.email][mk]) || null;
      if (!mo2 || activeOrgs === 0) { row.push(""); continue; }
      // v5.5.4: matches Section 8a — credits BA outreach effort regardless of pro response.
      var totalMins2 =
        (mo2.talkMins || 0) +
        (mo2.emailReply       * (CAP_EMAIL_REPLY_MINS      + CAP_OVERHEAD_MINS)) +
        (mo2.chat             * (CAP_CHAT_MINS             + CAP_OVERHEAD_MINS)) +
        (mo2.smsInbound       * (CAP_SMS_INBOUND_MINS      + CAP_OVERHEAD_MINS)) +
        (mo2.demos            * 30) +
        ((mo2.callVoicemail   || 0) * (CAP_VM_MINS               + CAP_OVERHEAD_MINS)) +
        ((mo2.callNoAnswer    || 0) * (CAP_MIN_CALL_MINS         + CAP_OVERHEAD_MINS)) +
        ((mo2.emailIndividual || 0) * (CAP_EMAIL_INDIVIDUAL_MINS + CAP_OVERHEAD_MINS)) +
        ((mo2.emailBulk       || 0) * (CAP_EMAIL_BULK_MINS       + CAP_OVERHEAD_MINS)) +
        ((mo2.smsOutbound     || 0) * (CAP_SMS_OUTBOUND_MINS     + CAP_OVERHEAD_MINS));
      var mpo = totalMins2 / activeOrgs;
      monthVals.push(mpo);
      row.push(rd1(mpo));
    }
    var avg = monthVals.length > 0 ? monthVals.reduce(function(a,b){return a+b;},0) / monthVals.length : 0;
    row.push(rd1(avg));
    // Trend: compare last 3 months to prior 3 months
    var trend = "";
    if (monthVals.length >= 4) {
      var recent = monthVals.slice(-3);
      var older  = monthVals.slice(0, -3);
      var avgRecent = recent.reduce(function(a,b){return a+b;},0)/recent.length;
      var avgOlder  = older.reduce(function(a,b){return a+b;},0)/older.length;
      if (avgRecent > avgOlder * 1.1)      trend = "▲ Improving";
      else if (avgRecent < avgOlder * 0.9) trend = "▼ Declining";
      else                                 trend = "→ Stable";
    }
    row.push(trend);
    s8bRows.push(row);
  }

  s8bRows.sort(function(a, b) { return b[s8bH.length - 2] - a[s8bH.length - 2]; });

  if (s8bRows.length > 0) {
    ws.getRange(currentRow, 1, s8bRows.length, s8bH.length).setValues(s8bRows);
    var s8bRange = ws.getRange(currentRow, 1, s8bRows.length, s8bH.length);
    var s8bBgs = s8bRange.getBackgrounds(), s8bFcs = s8bRange.getFontColors(), s8bFws = s8bRange.getFontWeights();
    for (var i = 0; i < s8bRows.length; i++) {
      if (s8bRows[i][0] === "Judy")       s8bBgs[i][0] = "#D6EAF8";
      else if (s8bRows[i][0] === "Karen") s8bBgs[i][0] = "#E8DAEF";
      // Color each month cell vs 30-min baseline
      for (var c = 3; c < 3 + trendMonths.length; c++) {
        var v = s8bRows[i][c];
        if (typeof v !== "number") continue;
        if (v >= 30)      { s8bBgs[i][c] = "#C6EFCE"; s8bFcs[i][c] = "#006100"; }
        else if (v >= 20) { s8bBgs[i][c] = "#FFEB9C"; s8bFcs[i][c] = "#9C6500"; }
        else if (v >= 10) { s8bBgs[i][c] = "#FFC7CE"; s8bFcs[i][c] = "#9C0006"; }
        else              { s8bBgs[i][c] = "#FF9999"; s8bFcs[i][c] = "#9C0006"; }
      }
      // Trend
      var tr = s8bRows[i][s8bH.length - 1];
      if (tr.indexOf("Improving") >= 0)      { s8bBgs[i][s8bH.length-1] = "#C6EFCE"; s8bFcs[i][s8bH.length-1] = "#006100"; s8bFws[i][s8bH.length-1] = "bold"; }
      else if (tr.indexOf("Declining") >= 0) { s8bBgs[i][s8bH.length-1] = "#FFC7CE"; s8bFcs[i][s8bH.length-1] = "#9C0006"; s8bFws[i][s8bH.length-1] = "bold"; }
    }
    s8bRange.setBackgrounds(s8bBgs).setFontColors(s8bFcs).setFontWeights(s8bFws);
    formatDataRowsAt(ws, s8bRows.length, s8bH.length, currentRow);
  }
  currentRow += s8bRows.length + 3;

  // ----------------------------------------------------------------
  // SUBSECTION 8c — Healthy Benchmark + Headcount Forecast
  // ----------------------------------------------------------------
  // SUBSECTION 8c — Healthy Benchmark + Headcount Forecast
  // ----------------------------------------------------------------
  formatSectionTitle(ws, currentRow,
    "8c. Healthy Benchmark + Headcount Forecast", 10);
  formatSectionExplainer(ws, currentRow + 1,
    "Healthy benchmark = highest current min/org/month among BAs with ≥" + CAP_MIN_ORGS_FOR_BENCHMARK + " active orgs. " +
    "Capacity Max = (pro-facing hrs × 60) ÷ benchmark min/org. Healthy Max = 80% of capacity. " +
    "⚠️ Headroom is measured to HEALTHY MAX, not absolute capacity — because the benchmark is set by the top performer, " +
    "and assuming everyone can sustain that engagement on +50 more orgs is unrealistic. " +
    "Low-engagement BAs (📈 Engage More) need outreach on existing orgs, NOT redistribution.", 10);
  currentRow += 2;

  // v5.5: Identify benchmark — highest min/org from baMetrics, but only among BAs with
  // active_orgs >= CAP_MIN_ORGS_FOR_BENCHMARK. Small-book BAs (departed, transitional,
  // new hires) have statistically unreliable per-org metrics that would distort the max.
  var benchmark = 0;
  var benchmarkBA = "";
  var excludedFromBenchmark = [];  // BAs with small books — surfaced as a footnote
  for (var i = 0; i < baMetrics.length; i++) {
    var bm = baMetrics[i];
    if (bm.activeOrgs < CAP_MIN_ORGS_FOR_BENCHMARK) {
      excludedFromBenchmark.push(bm);
      continue;
    }
    if (bm.totalMinPerOrg > benchmark) {
      benchmark = bm.totalMinPerOrg;
      benchmarkBA = bm.name;
    }
  }
  // Floor at 30 — never use a sub-baseline value as the "healthy" target
  var benchmarkUsed = Math.max(benchmark, 30);

  var benchmarkLine = "🎯 Healthy benchmark: " + rd1(benchmarkUsed) + " min/org/month  " +
    "(highest qualifying performer: " + (benchmarkBA || "—") +
    (benchmarkBA ? " at " + rd1(benchmark) + " min/org" : " — no BA met the " +
       CAP_MIN_ORGS_FOR_BENCHMARK + "-org threshold; using Steve's 30-min baseline") +
    (benchmark > 0 && benchmark < 30 ? "; floor raised to Steve's 30-min baseline since no qualifying BA exceeds it" : "") + ")";
  ws.getRange(currentRow, 1).setValue(benchmarkLine)
    .setFontWeight("bold").setFontColor("#0A2443").setBackground("#FEF9E7");
  currentRow += 2;

  // Sanity callout — surface excluded BAs so they're visible but not benchmark-distorting
  if (excludedFromBenchmark.length > 0) {
    var excludedLines = [];
    for (var ex = 0; ex < excludedFromBenchmark.length; ex++) {
      var exBM = excludedFromBenchmark[ex];
      excludedLines.push(exBM.name + " (" + exBM.activeOrgs + " orgs, " +
        rd1(exBM.totalMinPerOrg) + " min/org)");
    }
    ws.getRange(currentRow, 1).setValue(
      "⚠️ Excluded from benchmark (active orgs < " + CAP_MIN_ORGS_FOR_BENCHMARK + "): " +
      excludedLines.join("  |  ") +
      "  →  Per-org metric is unreliable with such a small denominator. " +
      "If the BA is departed, their orgs likely need reassignment in source data. " +
      "If they are a new hire, expect them to qualify once their book grows.")
      .setFontSize(9).setFontFamily("Arial").setFontColor("#9C6500").setBackground("#FCF3CF")
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
    ws.setRowHeight(currentRow, 36);
    currentRow += 2;
  }

  var s8cH = ["Manager", "BA", "Active\nOrgs Now", "Min/Org\n(current)", "Engaged\n%",
    "Pro-Facing\nHours/Mo",
    "🟢 Healthy Max\n(80% of cap)", "Capacity Max\n(100% @ benchmark)",
    "Gap vs\nHealthy Max", "Forecast"];
  ws.getRange(currentRow, 1, 1, s8cH.length).setValues([s8cH]);
  formatHeaderRow(ws, s8cH.length, currentRow);
  currentRow++;

  // proHrs uses adminHrs which considers role
  var s8cRows = [];
  for (var i = 0; i < baMetrics.length; i++) {
    var bm = baMetrics[i];
    var info = TL_INFO[bm.email] || {};
    var hasTeamMgmt = !info.paired;  // solo BAs do team mgmt; paired BAs have PM doing it
    var avgDirects  = 10;
    var availHrs    = proHrs(avgDirects, hasTeamMgmt);
    var capacityOrgs = Math.floor((availHrs * 60) / benchmarkUsed);
    // v5.5.4: Healthy Max = 80% of absolute capacity (matches Section 2 H/S/C bands).
    // Headroom should be measured to Healthy Max, NOT to the absolute ceiling, because
    // the absolute ceiling assumes the BA can sustain TOP-performer engagement on
    // every additional org — which is circular when that top performer is the benchmark.
    var healthyMaxOrgs   = Math.floor(capacityOrgs * 0.80);
    var stretchedMaxOrgs = capacityOrgs;            // 100%
    var criticalMaxOrgs  = Math.floor(capacityOrgs * 1.15);
    var gapToHealthy = healthyMaxOrgs - bm.activeOrgs;  // positive = room to grow before Stretched
    var engagedPct = bm.engagedPct || 0;

    // Verdict logic (v5.5.4):
    // - Low engagement always reads as "Engage More" regardless of capacity
    // - Otherwise use H/S/C bands matching Section 2
    var ENGAGE_LOW_THRESHOLD = 50;
    var ENGAGE_OK_THRESHOLD  = 70;
    var forecast;
    if (engagedPct < ENGAGE_LOW_THRESHOLD) {
      forecast = "📈 Engage More (" + Math.round(engagedPct) + "% touched, focus on existing book)";
    } else if (engagedPct < ENGAGE_OK_THRESHOLD && bm.activeOrgs > healthyMaxOrgs) {
      forecast = "⚠️ Mixed — " + Math.round(engagedPct) + "% engaged, " +
        (bm.activeOrgs - healthyMaxOrgs) + " over healthy max";
    } else if (bm.activeOrgs > criticalMaxOrgs) {
      forecast = "🔴 Critical — " + (bm.activeOrgs - criticalMaxOrgs) + " over 115% threshold";
    } else if (bm.activeOrgs > stretchedMaxOrgs) {
      forecast = "🔴 Over Capacity — " + (bm.activeOrgs - stretchedMaxOrgs) + " over absolute ceiling";
    } else if (bm.activeOrgs > healthyMaxOrgs) {
      forecast = "🟡 Stretched — " + (bm.activeOrgs - healthyMaxOrgs) + " over healthy max, " +
        (stretchedMaxOrgs - bm.activeOrgs) + " to absolute ceiling";
    } else {
      // At or below healthy max
      forecast = "🟢 Healthy (+" + gapToHealthy + " orgs to healthy max)";
    }

    s8cRows.push([
      bm.manager, bm.name, bm.activeOrgs, rd1(bm.totalMinPerOrg),
      Math.round(engagedPct) + "%",
      rd1(availHrs), healthyMaxOrgs, capacityOrgs, gapToHealthy, forecast
    ]);
  }
  s8cRows.sort(function(a, b) {
    // Sort: Engage More first (action items), then over-capacity, then by gap (most negative first)
    var aIsEngage = a[9].indexOf("Engage More") >= 0 ? 1 : 0;
    var bIsEngage = b[9].indexOf("Engage More") >= 0 ? 1 : 0;
    if (aIsEngage !== bIsEngage) return bIsEngage - aIsEngage;
    return a[8] - b[8];  // most over (most negative gap to healthy) first
  });

  if (s8cRows.length > 0) {
    ws.getRange(currentRow, 1, s8cRows.length, s8cH.length).setValues(s8cRows);
    var s8cRange = ws.getRange(currentRow, 1, s8cRows.length, s8cH.length);
    var s8cBgs = s8cRange.getBackgrounds(), s8cFcs = s8cRange.getFontColors(), s8cFws = s8cRange.getFontWeights();
    for (var i = 0; i < s8cRows.length; i++) {
      if (s8cRows[i][0] === "Judy")       s8cBgs[i][0] = "#D6EAF8";
      else if (s8cRows[i][0] === "Karen") s8cBgs[i][0] = "#E8DAEF";
      // Engaged % (col 4)
      var engStr = String(s8cRows[i][4] || "");
      var engVal = parseInt(engStr) || 0;
      if (engVal < 50)      { s8cBgs[i][4] = "#FF9999"; s8cFcs[i][4] = "#9C0006"; s8cFws[i][4] = "bold"; }
      else if (engVal < 70) { s8cBgs[i][4] = "#FFEB9C"; s8cFcs[i][4] = "#9C6500"; }
      else                  { s8cBgs[i][4] = "#C6EFCE"; s8cFcs[i][4] = "#006100"; }
      // Healthy Max (col 6) — light green tint
      s8cBgs[i][6] = "#EAF7EC"; s8cFcs[i][6] = "#006100";
      // Capacity Max (col 7) — light yellow tint
      s8cBgs[i][7] = "#FEF9E7"; s8cFcs[i][7] = "#9C6500";
      // Gap vs Healthy Max (col 8)
      if (engVal >= 50) {
        if (s8cRows[i][8] < 0) { s8cBgs[i][8] = "#FFC7CE"; s8cFcs[i][8] = "#9C0006"; s8cFws[i][8] = "bold"; }
        else if (s8cRows[i][8] >= 20) { s8cBgs[i][8] = "#C6EFCE"; s8cFcs[i][8] = "#006100"; }
      } else {
        s8cBgs[i][8] = "#F2F3F4"; s8cFcs[i][8] = "#888888";  // gray for low engagement
      }
      // Forecast (col 9)
      var fc = s8cRows[i][9];
      if (fc.indexOf("Engage More") >= 0)       { s8cBgs[i][9] = "#E8DAEF"; s8cFcs[i][9] = "#4A235A"; s8cFws[i][9] = "bold"; }
      else if (fc.indexOf("Mixed") >= 0)         { s8cBgs[i][9] = "#FCF3CF"; s8cFcs[i][9] = "#7D6608"; s8cFws[i][9] = "bold"; }
      else if (fc.indexOf("Critical") >= 0)      { s8cBgs[i][9] = "#FF9999"; s8cFcs[i][9] = "#9C0006"; s8cFws[i][9] = "bold"; }
      else if (fc.indexOf("Over Capacity") >= 0) { s8cBgs[i][9] = "#FFC7CE"; s8cFcs[i][9] = "#9C0006"; s8cFws[i][9] = "bold"; }
      else if (fc.indexOf("Stretched") >= 0)     { s8cBgs[i][9] = "#FFEB9C"; s8cFcs[i][9] = "#9C6500"; s8cFws[i][9] = "bold"; }
      else                                       { s8cBgs[i][9] = "#C6EFCE"; s8cFcs[i][9] = "#006100"; s8cFws[i][9] = "bold"; }
    }
    s8cRange.setBackgrounds(s8cBgs).setFontColors(s8cFcs).setFontWeights(s8cFws);
    formatDataRowsAt(ws, s8cRows.length, s8cH.length, currentRow);
  }
  currentRow += s8cRows.length + 3;

  // ================================================================
  // SUBSECTION 8d — HEADCOUNT RECOMMENDATION (v5.5.4)
  // ================================================================
  // Computes total active orgs, sustainable Healthy capacity per current structure,
  // and recommends concrete hires to close the gap. Also flags whether pairing
  // Mauricio (solo+mgmt → paired) is a cheaper way to add capacity than a full pod.
  // ================================================================

  var s8dBannerWidth = 10;
  var s8dTitleRange = ws.getRange(currentRow, 1, 1, s8dBannerWidth);
  try { s8dTitleRange.breakApart(); } catch (e) {}
  s8dTitleRange.merge();
  ws.getRange(currentRow, 1).setValue("8d. Headcount Recommendation")
    .setFontSize(13).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443")
    .setVerticalAlignment("middle");
  ws.setRowHeight(currentRow, 26);
  currentRow++;

  var s8dExplRange = ws.getRange(currentRow, 1, 1, s8dBannerWidth);
  try { s8dExplRange.breakApart(); } catch (e) {}
  s8dExplRange.merge();
  ws.getRange(currentRow, 1).setValue(
    "Translates capacity math into a concrete hiring ask. " +
    "Capacity = sum of each BA's Healthy Max (80% of their type's ceiling at the benchmark engagement). " +
    "If current active orgs exceed sustainable capacity, the gap divided by the capacity each new pod adds = pods needed. " +
    "Pairing Mauricio (currently solo+mgmt) with a PM adds capacity without hiring a new BA — shown as Option B.")
    .setFontSize(10).setFontFamily("Arial").setFontColor("#555555")
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
    .setVerticalAlignment("middle");
  ws.setRowHeight(currentRow, 50);
  currentRow++;

  // ── Compute totals ──────────────────────────────────────────────
  var totalActive = 0, totalHealthyCap = 0, totalCapMax = 0;
  var soloMgmtBAs = [], pairedBAs = [];
  for (var bi = 0; bi < baMetrics.length; bi++) {
    var bmm = baMetrics[bi];
    var infox = TL_INFO[bmm.email] || {};
    var soloX = !infox.paired;
    var availHrsX = proHrs(10, soloX);
    var capMaxX = Math.floor((availHrsX * 60) / benchmarkUsed);
    var healthyMaxX = Math.floor(capMaxX * 0.80);
    totalActive    += bmm.activeOrgs;
    totalHealthyCap += healthyMaxX;
    totalCapMax    += capMaxX;
    if (soloX) soloMgmtBAs.push({ name: bmm.name, email: bmm.email, active: bmm.activeOrgs, healthyMax: healthyMaxX, capMax: capMaxX });
    else       pairedBAs.push({ name: bmm.name, email: bmm.email, active: bmm.activeOrgs, healthyMax: healthyMaxX, capMax: capMaxX });
  }
  var pairedHealthyPerBA = pairedBAs.length > 0 ? pairedBAs[0].healthyMax : 138;

  // Capacity gain if we pair Mauricio (solo+mgmt → paired)
  var mauricioPairUpside = 0;
  if (soloMgmtBAs.length > 0) {
    var mr = soloMgmtBAs[0];
    var pairedAvailHrs = proHrs(10, false);
    var pairedHealthy  = Math.floor(Math.floor((pairedAvailHrs * 60) / benchmarkUsed) * 0.80);
    mauricioPairUpside = pairedHealthy - mr.healthyMax;
  }

  var capacityGap = totalActive - totalHealthyCap;
  var podsNeededIfNoMauricio = capacityGap > 0 ? Math.ceil(capacityGap / pairedHealthyPerBA) : 0;
  var capacityGapAfterMauricio = capacityGap - mauricioPairUpside;
  var podsNeededAfterMauricio = capacityGapAfterMauricio > 0 ?
    Math.ceil(capacityGapAfterMauricio / pairedHealthyPerBA) : 0;

  // ── Headline banner ──────────────────────────────────────────────
  var headline;
  if (capacityGap <= 0) {
    headline = "✅ Current structure can sustainably support the active org volume. No hires needed at this time.";
  } else {
    var preferredBAs = podsNeededAfterMauricio;
    var preferredPMs = podsNeededAfterMauricio + (mauricioPairUpside > 0 ? 1 : 0);
    headline = "📌 Recommended: hire " + preferredBAs + " BA" + (preferredBAs===1?"":"s") +
      " + " + preferredPMs + " PM" + (preferredPMs===1?"":"s") +
      "  (1 PM pairs Mauricio, frees " + mauricioPairUpside + " orgs of capacity; " +
      podsNeededAfterMauricio + " new pod" + (podsNeededAfterMauricio===1?"":"s") +
      " add" + (podsNeededAfterMauricio===1?"s":"") + " " + (podsNeededAfterMauricio*pairedHealthyPerBA) +
      " healthy-capacity orgs to close the " + capacityGap + "-org gap)";
  }
  var headlineRange = ws.getRange(currentRow, 1, 1, s8dBannerWidth);
  try { headlineRange.breakApart(); } catch (e) {}
  headlineRange.merge();
  ws.getRange(currentRow, 1).setValue(headline)
    .setFontSize(11).setFontWeight("bold").setFontFamily("Arial")
    .setFontColor(capacityGap <= 0 ? "#006100" : "#0A2443")
    .setBackground(capacityGap <= 0 ? "#C6EFCE" : "#FFEB9C")
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP)
    .setVerticalAlignment("middle");
  ws.setRowHeight(currentRow, capacityGap <= 0 ? 30 : 50);
  currentRow += 2;

  // ── Capacity math table ──────────────────────────────────────────
  ws.getRange(currentRow, 1).setValue("Capacity Math").setFontSize(11).setFontWeight("bold").setFontColor("#0A2443");
  currentRow++;

  var mathH = ["Metric", "Value"];
  ws.getRange(currentRow, 1, 1, 2).setValues([mathH]);
  formatHeaderRow(ws, 2, currentRow);
  currentRow++;

  var mathRows = [
    ["Total active orgs across division", totalActive],
    ["Sustainable capacity (Healthy Max sum, 80% utilization)", totalHealthyCap],
    ["Absolute capacity (sum of all BA ceilings @ benchmark)", totalCapMax],
    ["Capacity gap (orgs above sustainable Healthy Max)", capacityGap],
    ["Each new paired BA pod adds (Healthy Max)", pairedHealthyPerBA],
    ["Capacity unlocked by pairing Mauricio with a PM", mauricioPairUpside],
    ["Pods needed if Mauricio stays solo", podsNeededIfNoMauricio],
    ["Pods needed if Mauricio is paired", podsNeededAfterMauricio]
  ];
  ws.getRange(currentRow, 1, mathRows.length, 2).setValues(mathRows);
  setPlainNumberFormat(ws, currentRow, mathRows.length, [2]);
  var mathR = ws.getRange(currentRow, 1, mathRows.length, 2);
  var mathB = mathR.getBackgrounds(), mathF = mathR.getFontColors(), mathW = mathR.getFontWeights();
  // Highlight the gap row
  if (capacityGap > 0) { mathB[3][1] = "#FFC7CE"; mathF[3][1] = "#9C0006"; mathW[3][1] = "bold"; }
  else                  { mathB[3][1] = "#C6EFCE"; mathF[3][1] = "#006100"; mathW[3][1] = "bold"; }
  mathR.setBackgrounds(mathB).setFontColors(mathF).setFontWeights(mathW);
  formatDataRowsAt(ws, mathRows.length, 2, currentRow);
  ws.setColumnWidth(1, Math.max(280, ws.getColumnWidth(1)));
  currentRow += mathRows.length + 2;

  // ── Hiring options table ─────────────────────────────────────────
  ws.getRange(currentRow, 1).setValue("Hiring Options").setFontSize(11).setFontWeight("bold").setFontColor("#0A2443");
  currentRow++;

  var optH = ["Option", "New Hires", "New Healthy Capacity", "Result vs Gap", "Notes"];
  ws.getRange(currentRow, 1, 1, optH.length).setValues([optH]);
  formatHeaderRow(ws, optH.length, currentRow);
  currentRow++;

  var optionRows = [];
  // Option A: hire enough pods, no Mauricio change
  var optA_caps = podsNeededIfNoMauricio * pairedHealthyPerBA;
  optionRows.push([
    "A. Hire " + podsNeededIfNoMauricio + " paired BA pod" + (podsNeededIfNoMauricio===1?"":"s") + " (Mauricio stays solo)",
    podsNeededIfNoMauricio + " BA + " + podsNeededIfNoMauricio + " PM",
    "+" + optA_caps,
    (optA_caps - capacityGap >= 0 ? "+" : "") + (optA_caps - capacityGap) + " buffer",
    "Simplest org change — no role conversions"
  ]);
  // Option B: pair Mauricio + fewer pods
  if (mauricioPairUpside > 0) {
    var optB_caps = mauricioPairUpside + (podsNeededAfterMauricio * pairedHealthyPerBA);
    optionRows.push([
      "B. Pair Mauricio + hire " + podsNeededAfterMauricio + " pod" + (podsNeededAfterMauricio===1?"":"s") + " (RECOMMENDED)",
      podsNeededAfterMauricio + " BA + " + (podsNeededAfterMauricio + 1) + " PM",
      "+" + optB_caps,
      (optB_caps - capacityGap >= 0 ? "+" : "") + (optB_caps - capacityGap) + " buffer",
      "Cheapest path — uses Mauricio's existing book"
    ]);
    // Option C: pair Mauricio only
    optionRows.push([
      "C. Pair Mauricio only (no new pods)",
      "0 BA + 1 PM",
      "+" + mauricioPairUpside,
      (mauricioPairUpside - capacityGap >= 0 ? "+" : "") + (mauricioPairUpside - capacityGap) + " short",
      mauricioPairUpside >= capacityGap ? "Sufficient — minimal hiring" : "Insufficient — gap remains"
    ]);
  }
  // Option D: do nothing
  optionRows.push([
    "D. No hires — improve engagement on existing books",
    "0 BA + 0 PM",
    "+0",
    "-" + capacityGap + " short",
    "Only viable if engagement gaps are the actual story; see Section 8c"
  ]);

  ws.getRange(currentRow, 1, optionRows.length, optH.length).setValues(optionRows);
  var optR = ws.getRange(currentRow, 1, optionRows.length, optH.length);
  var optB = optR.getBackgrounds(), optF = optR.getFontColors(), optW = optR.getFontWeights();
  for (var oi = 0; oi < optionRows.length; oi++) {
    var label = optionRows[oi][0];
    var resultStr = String(optionRows[oi][3]);
    var resultNum = parseInt(resultStr) || 0;
    if (label.indexOf("RECOMMENDED") >= 0) {
      for (var c = 0; c < optH.length; c++) optB[oi][c] = "#FEF9E7";
      optW[oi][0] = "bold"; optF[oi][0] = "#0A2443";
    }
    if (resultStr.indexOf("buffer") >= 0 && resultNum >= 0) {
      optB[oi][3] = "#C6EFCE"; optF[oi][3] = "#006100"; optW[oi][3] = "bold";
    } else if (resultStr.indexOf("short") >= 0) {
      optB[oi][3] = "#FFC7CE"; optF[oi][3] = "#9C0006"; optW[oi][3] = "bold";
    }
  }
  optR.setBackgrounds(optB).setFontColors(optF).setFontWeights(optW);
  optR.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  formatDataRowsAt(ws, optionRows.length, optH.length, currentRow);
  currentRow += optionRows.length + 2;

  // ── PM-side cross-check (if roster is loaded) ───────────────────
  if (rosterMap && rosterMap.available) {
    ws.getRange(currentRow, 1).setValue("PM-Side Cross-Check (BK headcount across all PMs)")
      .setFontSize(11).setFontWeight("bold").setFontColor("#0A2443");
    currentRow++;

    var pmCheckH = ["Metric", "Value"];
    ws.getRange(currentRow, 1, 1, 2).setValues([pmCheckH]);
    formatHeaderRow(ws, 2, currentRow);
    currentRow++;

    // Sum all BKs across all PMs
    var allPMs = [];
    for (var pmi = 0; pmi < ALL_TEAM.length; pmi++) {
      var pmt = ALL_TEAM[pmi];
      if (pmt.role !== "PM") continue;
      var bkCount = countBKsManagedByPM(pmt.email, rosterMap);
      if (bkCount) allPMs.push({ name: pmt.name, email: pmt.email, bks: bkCount.count });
    }
    var totalBKs = allPMs.reduce(function(s, p){ return s + p.bks; }, 0);
    var avgBKsPerPM = allPMs.length > 0 ? rd1(totalBKs / allPMs.length) : 0;
    var pmsAtCapacity = allPMs.filter(function(p){ return p.bks >= 9; }).length;
    var pmHealthyMax = 8;
    var pmStretchedMax = 10;
    var pmCriticalThreshold = 11;

    // After hiring recommendations: how does PM count change?
    var newPMs = (mauricioPairUpside > 0 ? 1 : 0) + podsNeededAfterMauricio;
    var futurePMCount = allPMs.length + newPMs;
    var futureBKs = totalBKs + (podsNeededAfterMauricio * 10);  // each new pod brings ~10 BKs
    var futureAvgBKsPerPM = futurePMCount > 0 ? rd1(futureBKs / futurePMCount) : 0;

    var pmRows = [
      ["Total BKs in division (from Roster)", totalBKs],
      ["Current PM count", allPMs.length],
      ["Avg BKs per PM today", avgBKsPerPM],
      ["PMs at or near ceiling (9+ BKs)", pmsAtCapacity],
      ["After recommended hires: PM count", futurePMCount],
      ["After recommended hires: avg BKs/PM", futureAvgBKsPerPM],
      ["PM ceiling guidance", "≤" + pmHealthyMax + " healthy, " + (pmHealthyMax+1) + "–" + pmStretchedMax + " stretched, " + pmCriticalThreshold + "+ critical"]
    ];
    ws.getRange(currentRow, 1, pmRows.length, 2).setValues(pmRows);
    var pmR = ws.getRange(currentRow, 1, pmRows.length, 2);
    var pmB = pmR.getBackgrounds(), pmF = pmR.getFontColors(), pmW = pmR.getFontWeights();
    if (avgBKsPerPM > pmStretchedMax)        { pmB[2][1] = "#FFC7CE"; pmF[2][1] = "#9C0006"; pmW[2][1] = "bold"; }
    else if (avgBKsPerPM > pmHealthyMax)     { pmB[2][1] = "#FFEB9C"; pmF[2][1] = "#9C6500"; pmW[2][1] = "bold"; }
    else                                      { pmB[2][1] = "#C6EFCE"; pmF[2][1] = "#006100"; }
    if (futureAvgBKsPerPM > pmStretchedMax)  { pmB[5][1] = "#FFC7CE"; pmF[5][1] = "#9C0006"; pmW[5][1] = "bold"; }
    else if (futureAvgBKsPerPM > pmHealthyMax){ pmB[5][1] = "#FFEB9C"; pmF[5][1] = "#9C6500"; pmW[5][1] = "bold"; }
    else                                      { pmB[5][1] = "#C6EFCE"; pmF[5][1] = "#006100"; }
    pmR.setBackgrounds(pmB).setFontColors(pmF).setFontWeights(pmW);
    formatDataRowsAt(ws, pmRows.length, 2, currentRow);
    currentRow += pmRows.length + 3;
  } else {
    currentRow += 1;
  }

  // v5.5: save engagement snapshot to history tab (auto-pruned to last 12 snapshots)
  saveCapacityEngagementSnapshot(ss, baMetrics, currentMonth, benchmarkUsed);


  // Anchor integrity gaps right after Section 8 (currentRow has been advanced through 8a/8b/8c).
  var integrityRow = currentRow;
  ws.getRange(integrityRow, 1).setValue("⚠️ Known Data Integrity Gaps (under-counts actual outreach time)")
    .setFontSize(11).setFontWeight("bold").setFontFamily("Arial").setFontColor("#9C0006");
  integrityRow++;
  var gaps = [
    "• Initial-send emails sent OUTSIDE Salesforce (Gmail/personal) are not captured — only Salesforce-sent emails appear here",
    "• Inbound calls from numbers not associated with an account in Salesforce do not attach to an org",
    "• Inbound emails from addresses not associated with an account do not attach",
    "• Calendly bookings made with the wrong email address create no demo record",
    "• Mauricio's demos are currently undercounted due to a known Armando-owned report bug (pending fix)",
    "• Support-pipe calls (handled in Genesys, not Salesforce) are not yet wired into this tab",
    "• Chat: Intercom is the authoritative source as of v5.5; Tasks-All-Time chat entries are skipped to avoid double-count",
    "• Per-activity overhead (5 min/activity for context switch + logging) is a conservative floor, not a measured value"
  ];
  for (var g = 0; g < gaps.length; g++) {
    ws.getRange(integrityRow + g, 1).setValue(gaps[g])
      .setFontSize(9).setFontFamily("Arial").setFontColor("#555555");
  }

  // v5.5.3: Frozen rows removed at Judy's request — banner stays at top naturally and
  // freezing it ate vertical real estate while scrolling through the long sections below.
  ws.setColumnWidth(1, 90);
  ws.setColumnWidth(2, 170);
  ws.setColumnWidth(3, 90);
}


// ============================================================
// BLITZ SCORECARD TAB (main workbook only)
// ============================================================
function writeBlitzScorecard(ss, records, commsData, prevSnapshot) {
  var ws = getOrCreateSheet(ss, "Blitz Scorecard");
  var now = new Date();
  var tz = Session.getScriptTimeZone();
  var windowEnd = Utilities.formatDate(now, tz, "MMM d, yyyy");
  var windowStartDate = new Date(now.getTime() - BLITZ_WINDOW_DAYS * 24 * 60 * 60 * 1000);
  var windowStart = Utilities.formatDate(windowStartDate, tz, "MMM d, yyyy");

  ws.getRange(1, 1).setValue("📊 Operations Scorecard — Team Performance")
    .setFontSize(16).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2, 1).setValue("Rolling " + BLITZ_WINDOW_DAYS + "-day window: " + windowStart + " – " + windowEnd +
    "  |  TL: Attempt=" + BLITZ_PTS_ATTEMPT + "pts  Contact=" + BLITZ_PTS_CONTACT + "pts  Resolved=+" + BLITZ_PTS_RESOLVED + "pts" +
    "  |  BK: Each pending item cleared=+" + BLITZ_PTS_BK_CLEARED + "pt")
    .setFontSize(11).setFontFamily("Arial").setFontColor("#555555");
  ws.getRange(3, 1).setValue("Team score = TL call points + BK pending-cleared points. Both layers matter equally.")
    .setFontSize(9).setFontFamily("Arial").setFontColor("#888888");

  var tlScores = computeBlitzScores(records, commsData, prevSnapshot);

  // --- Section 1: Leaderboard ---
  ws.getRange(5, 1).setValue("🏆 Team Leaderboard")
    .setFontSize(13).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");

  var lbH = ["Rank", "Manager", "Team Lead", "Total Points", "Contact Made", "Attempts", "Resolved Orgs",
    "Contact Pts", "Attempt Pts", "Resolved Pts", "Orgs Called"];
  ws.getRange(6, 1, 1, lbH.length).setValues([lbH]);
  formatHeaderRow(ws, lbH.length, 6);

  // Sort by total points desc
  var sorted = Object.keys(tlScores).map(function(k) { return tlScores[k]; });
  sorted.sort(function(a, b) { return b.totalPts - a.totalPts; });

  var lbRows = [];
  for (var i = 0; i < sorted.length; i++) {
    var ts = sorted[i];
    var orgsCalled = ts.orgDetails.length;
    lbRows.push([
      i + 1, ts.manager, ts.tlName, ts.totalPts,
      ts.contacts, ts.attempts, ts.resolved,
      ts.contactPts, ts.attemptPts, ts.resolvedPts, orgsCalled
    ]);
  }

  if (lbRows.length > 0) {
    ws.getRange(7, 1, lbRows.length, lbH.length).setValues(lbRows);
    setPlainNumberFormat(ws, 7, lbRows.length, [4,5,6,7,8,9,10,11]);

    var lbRange = ws.getRange(7, 1, lbRows.length, lbH.length);
    var lbBgs = lbRange.getBackgrounds();
    var lbFcs = lbRange.getFontColors();
    var lbFws = lbRange.getFontWeights();
    for (var i = 0; i < lbRows.length; i++) {
      // Rank medal colors
      if (i === 0) { lbBgs[i][0] = "#FFD700"; lbFcs[i][0] = "#7D6200"; lbFws[i][0] = "bold"; }
      else if (i === 1) { lbBgs[i][0] = "#C0C0C0"; lbFcs[i][0] = "#555555"; lbFws[i][0] = "bold"; }
      else if (i === 2) { lbBgs[i][0] = "#CD7F32"; lbFcs[i][0] = "#5C2D0E"; lbFws[i][0] = "bold"; }
      // Manager color
      if (lbRows[i][1] === "Judy") lbBgs[i][1] = "#D6EAF8";
      else if (lbRows[i][1] === "Karen") lbBgs[i][1] = "#E8DAEF";
      // Total pts color
      var pts = lbRows[i][3];
      if (pts === 0) { lbBgs[i][3] = "#FF9999"; lbFcs[i][3] = "#9C0006"; lbFws[i][3] = "bold"; }
      else if (pts >= 50) { lbBgs[i][3] = "#C6EFCE"; lbFcs[i][3] = "#006100"; lbFws[i][3] = "bold"; }
      else if (pts >= 20) { lbBgs[i][3] = "#FFEB9C"; lbFcs[i][3] = "#9C6500"; }
    }
    lbRange.setBackgrounds(lbBgs).setFontColors(lbFcs).setFontWeights(lbFws);
    formatDataRowsAt(ws, lbRows.length, lbH.length, 7);
  }

  // --- Section 2: Org-level detail per TL ---
  var detStart = 7 + lbRows.length + 2;
  ws.getRange(detStart - 1, 1).setValue("Org-Level Detail — All Calls in Window")
    .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");

  var detH = ["Manager", "Team Lead", "Bookkeeper", "Org Name", "Org ID",
    "Tier", "Points", "Last Call in Window", "Pending BKer", "Worst Aging"];
  ws.getRange(detStart, 1, 1, detH.length).setValues([detH]);
  formatHeaderRow(ws, detH.length, detStart);

  var detRows = [];
  for (var i = 0; i < sorted.length; i++) {
    var ts = sorted[i];
    var details = ts.orgDetails.slice();
    details.sort(function(a, b) { return b.pts - a.pts; });
    for (var j = 0; j < details.length; j++) {
      var d = details[j];
      detRows.push([ts.manager, ts.tlName, d.bkName, d.orgName, d.orgId,
        d.tier, d.pts,
        safeFormatDate(d.lastCall),
        d.pending, d.aging !== null ? d.aging : ""]);
    }
  }

  if (detRows.length > 0) {
    ws.getRange(detStart + 1, 1, detRows.length, detH.length).setValues(detRows);
    setPlainNumberFormat(ws, detStart + 1, detRows.length, [7,9,10]);
    ws.getRange(detStart + 1, 8, detRows.length, 1).setNumberFormat("yyyy-MM-dd");

    var detRange = ws.getRange(detStart + 1, 1, detRows.length, detH.length);
    var dBgs = detRange.getBackgrounds();
    var dFcs = detRange.getFontColors();
    var dFws = detRange.getFontWeights();
    for (var i = 0; i < detRows.length; i++) {
      if (detRows[i][0] === "Judy") dBgs[i][0] = "#D6EAF8";
      else if (detRows[i][0] === "Karen") dBgs[i][0] = "#E8DAEF";
      // Tier coloring
      var tier = detRows[i][5];
      if (tier.indexOf("Contact Made") >= 0) { dBgs[i][5] = "#C6EFCE"; dFcs[i][5] = "#006100"; }
      else if (tier.indexOf("Attempt") >= 0) { dBgs[i][5] = "#D6EAF8"; dFcs[i][5] = "#1B4F72"; }
      if (tier.indexOf("Resolved") >= 0) { dFws[i][5] = "bold"; }
      // Points
      var pts = detRows[i][6];
      if (pts >= BLITZ_PTS_CONTACT + BLITZ_PTS_RESOLVED) { dBgs[i][6] = "#C6EFCE"; dFcs[i][6] = "#006100"; dFws[i][6] = "bold"; }
      else if (pts >= BLITZ_PTS_CONTACT) { dBgs[i][6] = "#C6EFCE"; dFcs[i][6] = "#006100"; }
      else if (pts >= BLITZ_PTS_ATTEMPT) { dBgs[i][6] = "#D6EAF8"; dFcs[i][6] = "#1B4F72"; }
      // Pending
      var pend = detRows[i][8];
      if (pend >= 50) { dBgs[i][8] = "#FFC7CE"; dFcs[i][8] = "#9C0006"; }
      else if (pend >= 20) { dBgs[i][8] = "#FFEB9C"; dFcs[i][8] = "#9C6500"; }
      else if (pend === 0) { dBgs[i][8] = "#C6EFCE"; dFcs[i][8] = "#006100"; }
    }
    detRange.setBackgrounds(dBgs).setFontColors(dFcs).setFontWeights(dFws);
    formatDataRowsAt(ws, detRows.length, detH.length, detStart + 1);
  }

  // --- Section 3: BK Pending Reduction Layer ---
  var bkStart = detStart + (detRows.length > 0 ? detRows.length + 3 : 2);
  ws.getRange(bkStart - 1, 1).setValue("📋 BK Layer — Pending Items Cleared (vs Prior Snapshot)")
    .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(bkStart - 1, 1).setFontColor("#0A2443");

  // Collect all BK scores across all teams
  var allBkScores = [];
  var sortedKeys = Object.keys(tlScores);
  for (var i = 0; i < sortedKeys.length; i++) {
    var ts = tlScores[sortedKeys[i]];
    var bkKeys = Object.keys(ts.bkScores || {});
    for (var j = 0; j < bkKeys.length; j++) {
      var bk = ts.bkScores[bkKeys[j]];
      if (bk.itemsCleared > 0) {
        allBkScores.push({ manager: ts.manager, tlName: ts.tlName, bkName: bk.bkName,
          orgsImproved: bk.orgsImproved, itemsCleared: bk.itemsCleared, pts: bk.pts });
      }
    }
  }
  allBkScores.sort(function(a, b) { return b.pts - a.pts; });

  var bkH = ["Manager", "Team Lead", "Bookkeeper", "Orgs Improved", "Items Cleared", "Points Earned"];
  ws.getRange(bkStart, 1, 1, bkH.length).setValues([bkH]);
  formatHeaderRow(ws, bkH.length, bkStart);

  if (allBkScores.length > 0) {
    var bkRows = allBkScores.map(function(b) {
      return [b.manager, b.tlName, b.bkName, b.orgsImproved, b.itemsCleared, b.pts];
    });
    ws.getRange(bkStart + 1, 1, bkRows.length, bkH.length).setValues(bkRows);
    setPlainNumberFormat(ws, bkStart + 1, bkRows.length, [4,5,6]);
    var bkRange = ws.getRange(bkStart + 1, 1, bkRows.length, bkH.length);
    var bkBgs = bkRange.getBackgrounds();
    var bkFcs = bkRange.getFontColors();
    var bkFws = bkRange.getFontWeights();
    for (var i = 0; i < bkRows.length; i++) {
      if (bkRows[i][0] === "Judy") bkBgs[i][0] = "#D6EAF8";
      else if (bkRows[i][0] === "Karen") bkBgs[i][0] = "#E8DAEF";
      var pts = bkRows[i][5];
      if (pts >= 20) { bkBgs[i][5] = "#C6EFCE"; bkFcs[i][5] = "#006100"; bkFws[i][5] = "bold"; }
      else if (pts >= 10) { bkBgs[i][5] = "#FFEB9C"; bkFcs[i][5] = "#9C6500"; }
      else { bkBgs[i][5] = "#D6EAF8"; bkFcs[i][5] = "#1B4F72"; }
    }
    bkRange.setBackgrounds(bkBgs).setFontColors(bkFcs).setFontWeights(bkFws);
    formatDataRowsAt(ws, bkRows.length, bkH.length, bkStart + 1);
  } else {
    ws.getRange(bkStart + 1, 1).setValue("No snapshot comparison available yet — BK scores will appear after the second run.")
      .setFontColor("#888888").setFontStyle("italic");
  }

  ws.setFrozenRows(3);
  ws.setColumnWidth(1, 60);   // Rank
  ws.setColumnWidth(2, 80);   // Manager
  ws.setColumnWidth(3, 200);  // Team Lead
  ws.setColumnWidth(4, 90);   // Total Points
  for (var c = 5; c <= lbH.length; c++) ws.setColumnWidth(c, 100);
}

// ============================================================
// BLITZ SCORECARD TAB — Per-TL distributed sheet version
// ============================================================
function writeTLBlitzScorecardTab(tlSS, tlRecs, commsData, group, dateStr, prevSnapshot) {
  var ws = getOrCreateDistTab(tlSS, "Blitz Scorecard");
  var now = new Date();
  var tz = Session.getScriptTimeZone();
  var windowEndStr = Utilities.formatDate(now, tz, "MMM d, yyyy");
  var windowStartDate = new Date(now.getTime() - BLITZ_WINDOW_DAYS * 24 * 60 * 60 * 1000);
  var windowStartStr = Utilities.formatDate(windowStartDate, tz, "MMM d, yyyy");

  var titleSuffix = group.pmName ? " (BA) & " + group.pmName + " (PM)" : "";
  ws.getRange(1, 1).setValue("📊 Operations Scorecard — " + group.baName + titleSuffix)
    .setFontSize(14).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2, 1).setValue("Updated: " + dateStr +
    "  |  Window: " + windowStartStr + " – " + windowEndStr +
    "  |  TL: Attempt=" + BLITZ_PTS_ATTEMPT + "pts  Contact=" + BLITZ_PTS_CONTACT + "pts  Resolved=+" + BLITZ_PTS_RESOLVED + "pts" +
    "  |  BK: Each item cleared=+" + BLITZ_PTS_BK_CLEARED + "pt")
    .setFontSize(11).setFontFamily("Arial").setFontColor("#555555");
  ws.getRange(3, 1).setValue("Team score = TL call points + BK pending-cleared points combined.")
    .setFontSize(9).setFontFamily("Arial").setFontColor("#888888");

  var teamRecords = tlRecs;
  var tlScores = computeBlitzScores(teamRecords, commsData, prevSnapshot);

  // --- Section 1: BK Summary ---
  ws.getRange(5, 1).setValue("BK Performance Summary")
    .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");

  // Group org details by BK
  var bkSummary = {};
  var scoreKeys = Object.keys(tlScores);
  for (var sk = 0; sk < scoreKeys.length; sk++) {
    var ts = tlScores[scoreKeys[sk]];
    for (var j = 0; j < ts.orgDetails.length; j++) {
      var d = ts.orgDetails[j];
      var bk = d.bkName || "(none)";
      if (!bkSummary[bk]) {
        bkSummary[bk] = { bkName: bk, attempts: 0, contacts: 0, resolved: 0, totalPts: 0, orgCount: 0 };
      }
      bkSummary[bk].orgCount++;
      bkSummary[bk].totalPts += d.pts;
      if (d.tier.indexOf("Contact Made") >= 0) bkSummary[bk].contacts++;
      else if (d.tier.indexOf("Attempt") >= 0) bkSummary[bk].attempts++;
      if (d.tier.indexOf("Resolved") >= 0) bkSummary[bk].resolved++;
    }
  }

  var bkH = ["Bookkeeper", "Orgs Called", "Contact Made", "Attempts", "Resolved Orgs", "Total Points"];
  ws.getRange(6, 1, 1, bkH.length).setValues([bkH]);
  formatHeaderRow(ws, bkH.length, 6);

  var bkList = Object.keys(bkSummary).map(function(k) { return bkSummary[k]; });
  bkList.sort(function(a, b) { return b.totalPts - a.totalPts; });

  var bkRows = [];
  for (var i = 0; i < bkList.length; i++) {
    var b = bkList[i];
    bkRows.push([b.bkName, b.orgCount, b.contacts, b.attempts, b.resolved, b.totalPts]);
  }

  if (bkRows.length > 0) {
    ws.getRange(7, 1, bkRows.length, bkH.length).setValues(bkRows);
    setPlainNumberFormat(ws, 7, bkRows.length, [2,3,4,5,6]);

    var bkRange = ws.getRange(7, 1, bkRows.length, bkH.length);
    var bBgs = bkRange.getBackgrounds();
    var bFcs = bkRange.getFontColors();
    var bFws = bkRange.getFontWeights();
    for (var i = 0; i < bkRows.length; i++) {
      var pts = bkRows[i][5];
      if (pts === 0) { bBgs[i][5] = "#FF9999"; bFcs[i][5] = "#9C0006"; bFws[i][5] = "bold"; }
      else if (pts >= 50) { bBgs[i][5] = "#C6EFCE"; bFcs[i][5] = "#006100"; bFws[i][5] = "bold"; }
      else if (pts >= 20) { bBgs[i][5] = "#FFEB9C"; bFcs[i][5] = "#9C6500"; }
    }
    bkRange.setBackgrounds(bBgs).setFontColors(bFcs).setFontWeights(bFws);
    formatDataRowsAt(ws, bkRows.length, bkH.length, 7);
  }

  // --- Section 2: Org detail ---
  var detStart = 7 + bkRows.length + 2;
  ws.getRange(detStart - 1, 1).setValue("Org-Level Detail — All Calls in Window (" + BLITZ_WINDOW_DAYS + " days)")
    .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");

  var detH = ["Bookkeeper", "Org Name", "Org ID", "Tier", "Points",
    "Last Call in Window", "Pending BKer", "Worst Aging"];
  ws.getRange(detStart, 1, 1, detH.length).setValues([detH]);
  formatHeaderRow(ws, detH.length, detStart);

  // Collect all org details across all TL score keys for this team
  var allDetails = [];
  for (var sk = 0; sk < scoreKeys.length; sk++) {
    var ts = tlScores[scoreKeys[sk]];
    for (var j = 0; j < ts.orgDetails.length; j++) {
      allDetails.push(ts.orgDetails[j]);
    }
  }
  allDetails.sort(function(a, b) { return b.pts - a.pts; });

  var detRows = [];
  for (var i = 0; i < allDetails.length; i++) {
    var d = allDetails[i];
    detRows.push([d.bkName, d.orgName, d.orgId, d.tier, d.pts,
      safeFormatDate(d.lastCall), d.pending, d.aging !== null ? d.aging : ""]);
  }

  if (detRows.length > 0) {
    ws.getRange(detStart + 1, 1, detRows.length, detH.length).setValues(detRows);
    setPlainNumberFormat(ws, detStart + 1, detRows.length, [5,7,8]);
    ws.getRange(detStart + 1, 6, detRows.length, 1).setNumberFormat("yyyy-MM-dd");

    var drRange = ws.getRange(detStart + 1, 1, detRows.length, detH.length);
    var drBgs = drRange.getBackgrounds();
    var drFcs = drRange.getFontColors();
    var drFws = drRange.getFontWeights();
    for (var i = 0; i < detRows.length; i++) {
      var tier = detRows[i][3];
      if (tier.indexOf("Contact Made") >= 0) { drBgs[i][3] = "#C6EFCE"; drFcs[i][3] = "#006100"; }
      else if (tier.indexOf("Attempt") >= 0) { drBgs[i][3] = "#D6EAF8"; drFcs[i][3] = "#1B4F72"; }
      if (tier.indexOf("Resolved") >= 0) { drFws[i][3] = "bold"; }
      var pts = detRows[i][4];
      if (pts >= BLITZ_PTS_CONTACT + BLITZ_PTS_RESOLVED) { drBgs[i][4] = "#C6EFCE"; drFcs[i][4] = "#006100"; drFws[i][4] = "bold"; }
      else if (pts >= BLITZ_PTS_CONTACT) { drBgs[i][4] = "#C6EFCE"; drFcs[i][4] = "#006100"; }
      else { drBgs[i][4] = "#D6EAF8"; drFcs[i][4] = "#1B4F72"; }
      var pend = detRows[i][6];
      if (pend >= 50) { drBgs[i][6] = "#FFC7CE"; drFcs[i][6] = "#9C0006"; }
      else if (pend >= 20) { drBgs[i][6] = "#FFEB9C"; drFcs[i][6] = "#9C6500"; }
      else if (pend === 0) { drBgs[i][6] = "#C6EFCE"; drFcs[i][6] = "#006100"; }
    }
    drRange.setBackgrounds(drBgs).setFontColors(drFcs).setFontWeights(drFws);
    formatDataRowsAt(ws, detRows.length, detH.length, detStart + 1);
  }

  // Also show orgs with NO call in window — so TL knows who still needs outreach
  var noCallStart = detStart + detRows.length + 3;
  var noCallOrgs = tlRecs.filter(function(r) {
    return !commsData.byOrg[r.orgId] ||
      !commsData.byOrg[r.orgId].rawCalls ||
      !commsData.byOrg[r.orgId].rawCalls.some(function(c) {
        return c.direction === "outbound" && c.date >= windowStartDate;
      });
  });
  noCallOrgs.sort(function(a, b) { return (b.worstOldest || 0) - (a.worstOldest || 0); });

  if (noCallOrgs.length > 0) {
    ws.getRange(noCallStart - 1, 1).setValue("📋 No Outbound Call in Window — " + noCallOrgs.length + " orgs still need a call")
      .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#9C0006");

    var ncH = ["Bookkeeper", "Org Name", "Org ID", "Worst Aging", "Pending BKer",
      "Last Outbound Call Ever", "Days Since Outbound Call"];
    ws.getRange(noCallStart, 1, 1, ncH.length).setValues([ncH]);
    formatHeaderRow(ws, ncH.length, noCallStart);

    var ncRows = [];
    for (var i = 0; i < noCallOrgs.length; i++) {
      var r = noCallOrgs[i];
      ncRows.push([r.bkName, r.name, r.orgId,
        r.worstOldest !== null ? r.worstOldest : "",
        r.totalPending,
        safeFormatDate(r.lastOutboundCallDate) || "Never",
        r.daysSinceOutboundCall !== null ? r.daysSinceOutboundCall : "Never"]);
    }
    ws.getRange(noCallStart + 1, 1, ncRows.length, ncH.length).setValues(ncRows);
    setPlainNumberFormat(ws, noCallStart + 1, ncRows.length, [4,5,7]);
    ws.getRange(noCallStart + 1, 6, ncRows.length, 1).setNumberFormat("yyyy-MM-dd");

    var ncRange = ws.getRange(noCallStart + 1, 1, ncRows.length, ncH.length);
    var ncBgs = ncRange.getBackgrounds();
    var ncFcs = ncRange.getFontColors();
    var ncFws = ncRange.getFontWeights();
    for (var i = 0; i < ncRows.length; i++) {
      // Last outbound call / days since — "Never" = dark red
      if (ncRows[i][5] === "Never") { ncBgs[i][5] = "#FF9999"; ncFcs[i][5] = "#9C0006"; ncFws[i][5] = "bold"; }
      if (ncRows[i][6] === "Never") { ncBgs[i][6] = "#FF9999"; ncFcs[i][6] = "#9C0006"; ncFws[i][6] = "bold"; }
      else if (typeof ncRows[i][6] === "number" && ncRows[i][6] > 90) {
        ncBgs[i][6] = "#FF9999"; ncFcs[i][6] = "#9C0006"; ncFws[i][6] = "bold";
      } else if (typeof ncRows[i][6] === "number" && ncRows[i][6] > 30) {
        ncBgs[i][6] = "#FFC7CE"; ncFcs[i][6] = "#9C0006";
      }
      // Aging
      var aging = ncRows[i][3];
      if (aging >= 180) { ncBgs[i][3] = "#FF9999"; ncFcs[i][3] = "#9C0006"; ncFws[i][3] = "bold"; }
      else if (aging >= 90) { ncBgs[i][3] = "#FFC7CE"; ncFcs[i][3] = "#9C0006"; }
      else if (aging >= 30) { ncBgs[i][3] = "#FFEB9C"; ncFcs[i][3] = "#9C6500"; }
      // Pending
      var pend = ncRows[i][4];
      if (pend >= 50) { ncBgs[i][4] = "#FFC7CE"; ncFcs[i][4] = "#9C0006"; }
      else if (pend >= 20) { ncBgs[i][4] = "#FFEB9C"; ncFcs[i][4] = "#9C6500"; }
    }
    ncRange.setBackgrounds(ncBgs).setFontColors(ncFcs).setFontWeights(ncFws);
    formatDataRowsAt(ws, ncRows.length, ncH.length, noCallStart + 1);
  }

  // --- BK Pending Reduction Section ---
  var bkSecStart = (noCallOrgs.length > 0 ? noCallStart + noCallOrgs.length + 3 : noCallStart + 2);
  ws.getRange(bkSecStart - 1, 1).setValue("📋 BK Layer — Pending Items Cleared (vs Prior Snapshot)")
    .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");

  var bkH2 = ["Bookkeeper", "Orgs Improved", "Items Cleared", "Points Earned"];
  ws.getRange(bkSecStart, 1, 1, bkH2.length).setValues([bkH2]);
  formatHeaderRow(ws, bkH2.length, bkSecStart);

  // Collect BK scores for this team from tlScores
  var teamBkList = [];
  var tlKeys = Object.keys(tlScores);
  for (var i = 0; i < tlKeys.length; i++) {
    var bkKeys2 = Object.keys(tlScores[tlKeys[i]].bkScores || {});
    for (var j = 0; j < bkKeys2.length; j++) {
      var bk2 = tlScores[tlKeys[i]].bkScores[bkKeys2[j]];
      if (bk2.itemsCleared > 0) teamBkList.push(bk2);
    }
  }
  teamBkList.sort(function(a, b) { return b.pts - a.pts; });

  if (teamBkList.length > 0) {
    var bkR2 = teamBkList.map(function(b) { return [b.bkName, b.orgsImproved, b.itemsCleared, b.pts]; });
    ws.getRange(bkSecStart + 1, 1, bkR2.length, bkH2.length).setValues(bkR2);
    setPlainNumberFormat(ws, bkSecStart + 1, bkR2.length, [2,3,4]);
    var bkRange2 = ws.getRange(bkSecStart + 1, 1, bkR2.length, bkH2.length);
    var b2Bgs = bkRange2.getBackgrounds();
    var b2Fcs = bkRange2.getFontColors();
    var b2Fws = bkRange2.getFontWeights();
    for (var i = 0; i < bkR2.length; i++) {
      var pts2 = bkR2[i][3];
      if (pts2 >= 20) { b2Bgs[i][3] = "#C6EFCE"; b2Fcs[i][3] = "#006100"; b2Fws[i][3] = "bold"; }
      else if (pts2 >= 10) { b2Bgs[i][3] = "#FFEB9C"; b2Fcs[i][3] = "#9C6500"; }
      else { b2Bgs[i][3] = "#D6EAF8"; b2Fcs[i][3] = "#1B4F72"; }
    }
    bkRange2.setBackgrounds(b2Bgs).setFontColors(b2Fcs).setFontWeights(b2Fws);
    formatDataRowsAt(ws, bkR2.length, bkH2.length, bkSecStart + 1);
  } else {
    ws.getRange(bkSecStart + 1, 1).setValue("BK scores appear after the second run (needs snapshot comparison).")
      .setFontColor("#888888").setFontStyle("italic");
  }

  ws.setFrozenRows(3);
  ws.setColumnWidth(1, 130);
  ws.setColumnWidth(2, 200);
  ws.setColumnWidth(3, 80);
  ws.setColumnWidth(4, 160);
  ws.setColumnWidth(5, 80);
  ws.setColumnWidth(6, 110);
  ws.setColumnWidth(7, 100);
  ws.setColumnWidth(8, 90);
}

// ============================================================
// TEAM SNAPSHOT TAB — v5.2 with inline key, div avg, Pro flags
// ============================================================
// ============================================================================
// ⚠️  DRIFT WARNING — KEEP IN SYNC WITH writeTLDetailTabs() ⚠️
// ============================================================================
// This function and writeTLDetailTabs (line ~5870) BOTH render the same TL view:
//   - writeTLDetailTabs    → renders into Judy's MASTER workbook (per-TL tabs)
//   - writeTLSnapshotTab   → renders into each TL's DISTRIBUTED workbook (this fn)
//
// See the matching warning at the top of writeTLDetailTabs. Same rules apply:
// every change to one MUST be mirrored in the other or distributed sheets drift.
//
// Drift bug history:
//   - v5.5 fix (Apr 30): manualDistribute was building records inline without
//     orgStatus classification or attachCommsData() — distributed showed extra
//     DETACHED orgs and "No Contact" in C/T/C columns. Fixed by routing through
//     buildRecords() + attachCommsData() (same pipeline as runOutreachAnalysis).
// ============================================================================
function writeTLSnapshotTab(tlSS, tlRecs, commsData, group, dateStr, divStats, allDetachRecords) {
  allDetachRecords = allDetachRecords || [];  // v5.5.10.5 — backward compat for older callers
  var ws = getOrCreateDistTab(tlSS, "Team Snapshot");

  // Title
  var titleSuffix = group.pmName ? " (BA) & " + group.pmName + " (PM)" : "";
  ws.getRange(1, 1).setValue(group.baName + titleSuffix + " — " + group.manager + "'s Team")
    .setFontSize(14).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");

  // v5.5: header counts reflect what THIS TL is accountable for.
  // MDS orgs (Sr. BK assigned) are excluded — Sr. BKs report elsewhere, not to this TL.
  var tp = tlRecs.reduce(function(s, r) {
    return s + (r.orgStatus === "MDS" ? 0 : r.totalPending);
  }, 0);
  var nonMdsCount = 0;
  for (var __i = 0; __i < tlRecs.length; __i++) if (tlRecs[__i].orgStatus !== "MDS") nonMdsCount++;
  ws.getRange(2, 1).setValue("Updated: " + dateStr + "  |  Orgs: " + nonMdsCount +
    "  |  BKs: " + countUniqueBKs(tlRecs, true) + "  |  Pending BKer: " + tp)
    .setFontSize(11).setFontFamily("Arial").setFontColor("#555555");

  // --- Inline Color Key (brief) ---
  ws.getRange(3, 1).setValue("Color Key: 🟥 Critical (100+ / 180d+)   🟧 High (50+ / 90d+)   🟨 Elevated (20+ / 60d+)   🟩 Good (0 / fast)   🟪 Pro issue   📋 See Legend tab for full guide")
    .setFontSize(9).setFontFamily("Arial").setFontColor("#888888");

  // --- Section 1: BK Summary — ACTIVE orgs only (MDS tracked separately below) ---
  var bkG = {};
  var mdsBkG = {};  // separate aggregation for MDS Sr. BKs
  for (var i = 0; i < tlRecs.length; i++) {
    var r = tlRecs[i];
    var bk = r.bkName || "(none)";
    var isMds = r.orgStatus === "MDS";
    var target = isMds ? mdsBkG : bkG;
    if (!target[bk]) {
      target[bk] = { bkName: bk, orgs: 0, docOpen: 0, docPending: 0, txnOpen: 0, txnPending: 0, pendingOrgs: 0,
        bkSum: 0, bkCnt: 0, maxOldest: 0, a90: 0, a180: 0 };
    }
    var g = target[bk]; g.orgs++;
    g.docOpen += r.docOpen; g.docPending += r.docPending;
    g.txnOpen += r.txnOpen; g.txnPending += r.txnPending;
    if (r.totalPending > 0) g.pendingOrgs++;
    if (r.avgBkDays !== null) { g.bkSum += r.avgBkDays; g.bkCnt++; }
    if (r.worstOldest !== null) {
      if (r.worstOldest > g.maxOldest) g.maxOldest = r.worstOldest;
      if (r.worstOldest >= 90) g.a90++; if (r.worstOldest >= 180) g.a180++;
    }
  }

  var bkH = ["Bookkeeper", "Orgs", "Doc Open", "Doc Pending", "Txn Open", "Txn Pending",
    "Total Open", "Total Pending", "Orgs w/ Pending",
    "Avg BK Response", "Worst Aging", "Orgs 90d+", "Orgs 180d+"];
  ws.getRange(5, 1, 1, bkH.length).setValues([bkH]);
  formatHeaderRow(ws, bkH.length, 5);

  var bkL = Object.keys(bkG).map(function(k) { return bkG[k]; });
  bkL.sort(function(a, b) { return (b.docPending + b.txnPending) - (a.docPending + a.txnPending); });

  // Team average — ACTIVE orgs only, excludes MDS
  var teamBkTotal = 0, teamBkCount = 0;
  for (var i = 0; i < bkL.length; i++) {
    if (bkL[i].bkCnt > 0) { teamBkTotal += bkL[i].bkSum; teamBkCount += bkL[i].bkCnt; }
  }
  var teamAvgBk = teamBkCount > 0 ? teamBkTotal / teamBkCount : null;

  // Sr. BK average — MDS orgs only
  var srBkTotal = 0, srBkCount = 0;
  var mdsBkL = Object.keys(mdsBkG).map(function(k) { return mdsBkG[k]; });
  for (var i = 0; i < mdsBkL.length; i++) {
    if (mdsBkL[i].bkCnt > 0) { srBkTotal += mdsBkL[i].bkSum; srBkCount += mdsBkL[i].bkCnt; }
  }
  var srAvgBk = srBkCount > 0 ? srBkTotal / srBkCount : null;

  var bkR = [];
  for (var i = 0; i < bkL.length; i++) {
    var g = bkL[i];
    bkR.push([g.bkName, g.orgs, g.docOpen, g.docPending, g.txnOpen, g.txnPending,
      g.docOpen + g.txnOpen, g.docPending + g.txnPending, g.pendingOrgs,
      g.bkCnt > 0 ? rd1(g.bkSum / g.bkCnt) : "", g.maxOldest > 0 ? g.maxOldest : "", g.a90, g.a180]);
  }

  if (bkR.length > 0) {
    ws.getRange(6, 1, bkR.length, bkH.length).setValues(bkR);
    // Cols: Orgs(2) DocOpen(3) DocPending(4) TxnOpen(5) TxnPending(6) TotalOpen(7) TotalPending(8) OrgsWPending(9) WorstAging(11) Orgs90(12) Orgs180(13)
    setPlainNumberFormat(ws, 6, bkR.length, [2,3,4,5,6,7,8,9,11,12,13]);

    var bkRange = ws.getRange(6, 1, bkR.length, bkH.length);
    var bkBgs = bkRange.getBackgrounds();
    var bkFcs = bkRange.getFontColors();
    var bkFws = bkRange.getFontWeights();

    for (var i = 0; i < bkR.length; i++) {
      // Total Open (index 6) — light blue highlight if > 0
      if (bkR[i][6] > 0) { bkBgs[i][6] = "#D6EAF8"; bkFcs[i][6] = "#1B4F72"; }
      // Total Pending (index 7)
      var pend = bkR[i][7];
      if (pend >= 100) { bkBgs[i][7] = "#FF9999"; bkFcs[i][7] = "#9C0006"; bkFws[i][7] = "bold"; }
      else if (pend >= 50) { bkBgs[i][7] = "#FFC7CE"; bkFcs[i][7] = "#9C0006"; }
      else if (pend >= 20) { bkBgs[i][7] = "#FFEB9C"; bkFcs[i][7] = "#9C6500"; }
      else if (pend === 0) { bkBgs[i][7] = "#C6EFCE"; bkFcs[i][7] = "#006100"; }
      // BK Response vs team avg (index 9)
      var bkResp = bkR[i][9];
      if (bkResp !== "" && teamAvgBk !== null) {
        if (bkResp > teamAvgBk * 1.5) { bkBgs[i][9] = "#FF9999"; bkFcs[i][9] = "#9C0006"; bkFws[i][9] = "bold"; }
        else if (bkResp > teamAvgBk * 1.2) { bkBgs[i][9] = "#FFC7CE"; bkFcs[i][9] = "#9C0006"; }
        else if (bkResp <= teamAvgBk * 0.8) { bkBgs[i][9] = "#C6EFCE"; bkFcs[i][9] = "#006100"; }
      }
      if (bkR[i][12] > 0) { bkBgs[i][12] = "#FF9999"; bkFcs[i][12] = "#9C0006"; bkFws[i][12] = "bold"; }
    }
    bkRange.setBackgrounds(bkBgs).setFontColors(bkFcs).setFontWeights(bkFws);
    formatDataRowsAt(ws, bkR.length, bkH.length, 6);
  }

  // Averages reference rows — Team Avg (excl. MDS), Sr. BK Avg (MDS only), Division Avg
  var avgRow = 6 + bkR.length;
  var hasAvgRow = false;
  if (teamAvgBk !== null || srAvgBk !== null || (divStats && divStats.divAvgBkDays !== null)) {
    var refRow = avgRow;
    ws.getRange(refRow, 8).setValue("Team Avg (excl. MDS) →").setFontWeight("bold").setFontColor("#555555").setHorizontalAlignment("right");
    ws.getRange(refRow, 10).setValue(teamAvgBk !== null ? rd1(teamAvgBk) : "N/A").setFontWeight("bold").setFontColor("#0A2443").setBackground("#D6EAF8");
    refRow++;
    if (srAvgBk !== null || mdsBkL.length > 0) {
      ws.getRange(refRow, 8).setValue("Sr. BK Avg (MDS only) →").setFontWeight("bold").setFontColor("#555555").setHorizontalAlignment("right");
      var srBkCell = ws.getRange(refRow, 10);
      srBkCell.setValue(srAvgBk !== null ? rd1(srAvgBk) : "N/A").setFontWeight("bold").setFontColor("#0A2443").setBackground("#E8DAEF");
      if (srAvgBk !== null && srAvgBk > MDS_RESPONSE_FLAG_DAYS) {
        srBkCell.setBackground("#FF9999").setFontColor("#9C0006");
      }
      refRow++;
    }
    ws.getRange(refRow, 8).setValue("Division Avg →").setFontWeight("bold").setFontColor("#555555").setHorizontalAlignment("right");
    ws.getRange(refRow, 10).setValue(divStats && divStats.divAvgBkDays !== null ? rd1(divStats.divAvgBkDays) : "N/A")
      .setFontWeight("bold").setFontColor("#0A2443").setBackground("#F5EEF8");
    avgRow = refRow;
    hasAvgRow = true;
  }

  // --- Sr. BK Section (MDS delivery orgs under this TL) — compact summary ---
  // Full org detail lives in the Sr. BK Scorecard tab in the main workbook.
  var tlMdsRecs = tlRecs.filter(function(r) { return r.orgStatus === "MDS"; });
  var mdsEndRow = avgRow + (hasAvgRow ? 2 : 0);
  if (tlMdsRecs.length > 0) {
    var srSecStart = mdsEndRow + 2;
    ws.getRange(srSecStart - 1, 1)
      .setValue("📦 Sr. BK — MDS Delivery Orgs (" + tlMdsRecs.length + " orgs, detail in Sr. BK Scorecard tab)")
      .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#4A235A");
    ws.getRange(srSecStart, 1)
      .setValue("You still own Pro outreach. Sr. BK owns pending resolution. 🔴 = avg response > " +
        MDS_RESPONSE_FLAG_DAYS + " days.")
      .setFontSize(9).setFontFamily("Arial").setFontColor("#888888");
    srSecStart += 1;

    // Aggregate by Sr. BK — one summary row per Sr. BK
    var srSummary = {};
    for (var i = 0; i < tlMdsRecs.length; i++) {
      var r = tlMdsRecs[i];
      var srName = r.bkName || "(none)";
      if (!srSummary[srName]) {
        srSummary[srName] = { name: srName, orgs: 0, totalPending: 0, pendingOrgs: 0,
          bkSum: 0, bkCnt: 0, maxOldest: 0, a90: 0, a180: 0 };
      }
      var s = srSummary[srName];
      s.orgs++;
      s.totalPending += r.totalPending;
      if (r.totalPending > 0) s.pendingOrgs++;
      if (r.avgBkDays !== null) { s.bkSum += r.avgBkDays; s.bkCnt++; }
      if (r.worstOldest !== null) {
        if (r.worstOldest > s.maxOldest) s.maxOldest = r.worstOldest;
        if (r.worstOldest >= 90)  s.a90++;
        if (r.worstOldest >= 180) s.a180++;
      }
    }

    var srH = ["Sr. BK", "Orgs", "Total Pending", "Orgs w/ Pending",
      "Avg BK Response", "Worst Aging", "Orgs 90d+", "Orgs 180d+", "Monthly Flag"];
    ws.getRange(srSecStart, 1, 1, srH.length).setValues([srH]);
    formatHeaderRow(ws, srH.length, srSecStart);
    srSecStart++;

    var srList = Object.keys(srSummary).map(function(k) { return srSummary[k]; });
    srList.sort(function(a, b) { return b.totalPending - a.totalPending; });
    var srRows = [];
    for (var i = 0; i < srList.length; i++) {
      var s = srList[i];
      var avgBkD = s.bkCnt > 0 ? rd1(s.bkSum / s.bkCnt) : null;
      var mdsFlag = (avgBkD !== null && avgBkD > MDS_RESPONSE_FLAG_DAYS) ?
        "🔴 Overdue (" + avgBkD + "d)" : (avgBkD !== null ? "✅ OK" : "—");
      srRows.push([s.name, s.orgs, s.totalPending, s.pendingOrgs,
        avgBkD !== null ? avgBkD : "",
        s.maxOldest > 0 ? s.maxOldest : "",
        s.a90, s.a180, mdsFlag]);
    }
    ws.getRange(srSecStart, 1, srRows.length, srH.length).setValues(srRows);
    setPlainNumberFormat(ws, srSecStart, srRows.length, [2, 3, 4, 5, 6, 7, 8]);

    var srRange = ws.getRange(srSecStart, 1, srRows.length, srH.length);
    var srBgs = srRange.getBackgrounds();
    var srFcs = srRange.getFontColors();
    var srFws = srRange.getFontWeights();
    for (var i = 0; i < srRows.length; i++) {
      srBgs[i][0] = "#F5EEF8";
      var p = srRows[i][2];
      if (p >= 100)     { srBgs[i][2] = "#FF9999"; srFcs[i][2] = "#9C0006"; srFws[i][2] = "bold"; }
      else if (p >= 50) { srBgs[i][2] = "#FFC7CE"; srFcs[i][2] = "#9C0006"; }
      else if (p >= 20) { srBgs[i][2] = "#FFEB9C"; srFcs[i][2] = "#9C6500"; }
      else if (p === 0) { srBgs[i][2] = "#C6EFCE"; srFcs[i][2] = "#006100"; }
      var fl = srRows[i][8];
      if (fl.indexOf("🔴") >= 0)  { srBgs[i][8] = "#FF9999"; srFcs[i][8] = "#9C0006"; srFws[i][8] = "bold"; }
      else if (fl.indexOf("✅") >= 0) { srBgs[i][8] = "#C6EFCE"; srFcs[i][8] = "#006100"; }
      if (srRows[i][7] > 0) { srBgs[i][7] = "#FF9999"; srFcs[i][7] = "#9C0006"; srFws[i][7] = "bold"; }
    }
    srRange.setBackgrounds(srBgs).setFontColors(srFcs).setFontWeights(srFws);
    formatDataRowsAt(ws, srRows.length, srH.length, srSecStart);
    mdsEndRow = srSecStart + srRows.length;
  }

  // --- Detached Accounts Section (v5.5.10.5) ---
  // Pros that have detached/cancelled, derived from Retention_Raw status.
  // BAs need to see these so they STOP working them. ⚠️ Unbilled Work Risk
  // flag highlights orgs that detached while still having open/pending work
  // (lost revenue, escalation candidate).
  //
  // Filter logic: matches by tlEmail to any teammate in this group (BA, PM,
  // and Sr. BK would all have records under their own tlEmail — but DETACH
  // status flips orgStatus, not assignment, so we still find them by who
  // owned the org before detach).
  var groupEmailSet = {};
  for (var ge = 0; ge < group.emails.length; ge++) {
    if (group.emails[ge]) groupEmailSet[group.emails[ge].toLowerCase()] = true;
  }
  var tlDetachRecs = allDetachRecords.filter(function(r) {
    return r.tlEmail && groupEmailSet[r.tlEmail.toLowerCase()];
  });
  // Sort: unbilled-work-risk first (most actionable), then by latestStatusDate desc
  tlDetachRecs.sort(function(a, b) {
    if (a.unbilledWorkRisk !== b.unbilledWorkRisk) return a.unbilledWorkRisk ? -1 : 1;
    var da = a.retentionLatestStatusDate ? new Date(a.retentionLatestStatusDate).getTime() : 0;
    var db = b.retentionLatestStatusDate ? new Date(b.retentionLatestStatusDate).getTime() : 0;
    return db - da;
  });

  if (tlDetachRecs.length > 0) {
    var unbilledCount = 0;
    for (var di = 0; di < tlDetachRecs.length; di++) {
      if (tlDetachRecs[di].unbilledWorkRisk) unbilledCount++;
    }

    var detSecStart = mdsEndRow + 2;
    var detTitle = "🚪 Detached Accounts — Pro has detached or cancelled (" + tlDetachRecs.length + " orgs";
    if (unbilledCount > 0) detTitle += ", ⚠️ " + unbilledCount + " unbilled-work risk";
    detTitle += ")";
    ws.getRange(detSecStart - 1, 1)
      .setValue(detTitle)
      .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#7B241C");
    ws.getRange(detSecStart, 1)
      .setValue("These pros have left or are leaving. Do not start new outreach. ⚠️ = Pro detached while still owing open/pending work — escalate to manager. " +
        "Status colors: 🟡 still open  🟢 saved  ⚪ canceled-closed.")
      .setFontSize(9).setFontFamily("Arial").setFontColor("#888888");
    detSecStart += 1;

    var detH = ["Bookkeeper", "Org Name", "Org ID", "Pro Email",
      "Detach Date", "Latest Status", "Cancellation Request",
      "Total Open", "Total Pending", "⚠️ Unbilled Work Risk"];
    ws.getRange(detSecStart, 1, 1, detH.length).setValues([detH]);
    formatHeaderRow(ws, detH.length, detSecStart);
    detSecStart++;

    var detRows = [];
    for (var di = 0; di < tlDetachRecs.length; di++) {
      var r = tlDetachRecs[di];
      var detachDate = r.retentionLatestStatusDate ?
        Utilities.formatDate(new Date(r.retentionLatestStatusDate), Session.getScriptTimeZone(), "yyyy-MM-dd") : "";
      var status = r.retentionLatestStatus || "";
      var cancelReason = r.retentionCancellationRequest || "";
      var unbilledFlag = r.unbilledWorkRisk ? "⚠️ Yes" : "";
      detRows.push([
        r.bkName || "",
        r.name || "",
        r.orgId || "",
        r.proEmail || "",
        detachDate,
        status,
        cancelReason,
        r.totalOpen || 0,
        r.totalPending || 0,
        unbilledFlag
      ]);
    }
    ws.getRange(detSecStart, 1, detRows.length, detH.length).setValues(detRows);
    setPlainNumberFormat(ws, detSecStart, detRows.length, [8, 9]);

    // Coloring: light red tint for unbilled-work-risk rows, status column color-coded
    var detRange = ws.getRange(detSecStart, 1, detRows.length, detH.length);
    var detBgs = detRange.getBackgrounds();
    var detFcs = detRange.getFontColors();
    var detFws = detRange.getFontWeights();
    for (var di = 0; di < detRows.length; di++) {
      var statusLower = (detRows[di][5] || "").toString().toLowerCase();
      // Status column (index 5)
      if (statusLower.indexOf("saved") >= 0) {
        detBgs[di][5] = "#C6EFCE"; detFcs[di][5] = "#006100";
      } else if (statusLower.indexOf("closed") >= 0 || statusLower.indexOf("cancel") >= 0) {
        detBgs[di][5] = "#E0E0E0"; detFcs[di][5] = "#666666";
      } else if (statusLower.length > 0) {
        detBgs[di][5] = "#FFEB9C"; detFcs[di][5] = "#9C6500";
      }
      // Unbilled risk column (index 9) — red highlight
      if (detRows[di][9] && detRows[di][9].toString().indexOf("⚠️") >= 0) {
        detBgs[di][9] = "#FF9999"; detFcs[di][9] = "#9C0006"; detFws[di][9] = "bold";
        // Tint the whole row light red so it's visually obvious
        for (var c = 0; c < detH.length; c++) {
          if (c !== 5 && c !== 9 && detBgs[di][c] === "#ffffff") detBgs[di][c] = "#FFF5F5";
        }
      }
    }
    detRange.setBackgrounds(detBgs).setFontColors(detFcs).setFontWeights(detFws);
    formatDataRowsAt(ws, detRows.length, detH.length, detSecStart);

    // Update mdsEndRow so downstream sections (Needs Attention, Outreach Gap)
    // start below the Detached section. Reusing mdsEndRow as the "last anchor"
    // variable since downstream code references it.
    mdsEndRow = detSecStart + detRows.length;
  }

  // --- Needs Attention — unified single section ---
  // Contact threshold uses daysSinceContact (any method incl. email) for qualification.
  // Call/chat flag (daysSinceEngagement) fires separately when email is the only contact.
  // DAO orgs suppressed — no proactive outreach until manager flags.
  var needsAttentionSnap = [];
  for (var i = 0; i < tlRecs.length; i++) {
    var r = tlRecs[i];
    if (r.orgStatus === "DAO") continue;

    var aging = r.worstOldest !== null ? r.worstOldest : 0;
    var daysSince = r.daysSinceContact;
    var daysTLEngage = r.daysSinceTLEngagement;
    var noContact = daysSince === null;
    var tlNeverEngaged = daysTLEngage === null;

    var isCritical  = aging >= 180;
    var isHigh      = aging >= 90  && aging < 180;
    var isElevated  = aging >= 60  && aging < 90;
    var isMonitor   = aging >= 30  && aging < 60;
    var isLow       = aging > 0   && aging < 30;

    var hasPending   = r.totalPending > 0;
    var hasRetention = r.retentionRisk;

    var threshold60 = isCritical || isHigh || isElevated;
    var threshold30 = isMonitor || hasPending || hasRetention || isLow;

    var stale60 = noContact || (daysSince !== null && daysSince > 60);
    var stale30 = noContact || (daysSince !== null && daysSince > 30);

    // Responsive pro suppression
    var proIsResponsive = r.totalPending === 0 && aging < 90 && !hasRetention;
    if (proIsResponsive) continue;

    // CRITICAL aging (180d+) ALWAYS qualifies — a recent email about something new
    // does NOT resolve a year-old open request. TL needs to address it directly.
    // HIGH + pending also always qualifies — aging backlog that BK owes work on.
    var alwaysFlag = isCritical || (isHigh && hasPending);

    // Email-only qualifier: TL has never called/chatted AND aging is significant
    // AND contact has been stale 30d+ — recent email contact exempts from this flag
    var emailOnlyRisk = tlNeverEngaged && (isCritical || isHigh || isElevated) && stale30;
    var qualifies = alwaysFlag || (threshold60 && stale60) || (threshold30 && stale30) || emailOnlyRisk;
    if (!qualifies) continue;

    var score = 0;
    if (hasRetention && hasPending)            score += 100;
    if (noContact && isCritical)               score += 90;
    else if (noContact && isHigh)              score += 85;
    else if (noContact && isElevated)          score += 80;
    else if (noContact)                        score += 70;
    if (isCritical && stale60)                 score += 60;
    else if (isHigh && stale60)                score += 50;
    else if (isElevated && stale60)            score += 40;
    else if ((isMonitor || hasPending) && stale30) score += 30;
    else if (hasRetention && stale30)          score += 25;
    else if (stale30)                          score += 10;
    // alwaysFlag orgs with recent contact still need base scoring for sort order
    if (alwaysFlag && !stale30 && !stale60)    score += 20;
    // Bonus score for email-only contact on aging orgs — surfaces them higher in the list
    if (tlNeverEngaged && isCritical)          score += 35;
    else if (tlNeverEngaged && isHigh)         score += 25;
    else if (tlNeverEngaged && isElevated)     score += 15;

    // Single top-reason label — most important signal only.
    var priority;
    if (hasRetention && hasPending)         priority = "🚨 Retention + Pending";
    else if (hasRetention)                  priority = "⚠️ Open Retention Case";
    else if (isCritical && tlNeverEngaged)  priority = "🔴 CRITICAL · No Call/Text/Chat";
    else if (isCritical)                    priority = "🔴 CRITICAL 180d+";
    else if (isHigh && hasPending && tlNeverEngaged) priority = "🟠 HIGH · No Call/Text/Chat";
    else if (isHigh && hasPending)          priority = "🟠 HIGH + Pending";
    else if (noContact && isCritical)       priority = "📵 No Contact · CRITICAL";
    else if (noContact && isHigh)           priority = "📵 No Contact · HIGH";
    else if (noContact && isElevated)       priority = "📵 No Contact · ELEVATED";
    else if (noContact)                     priority = "📵 No Contact";
    else if (tlNeverEngaged && (hasPending || isHigh || isCritical)) priority = "📞 No Call/Text/Chat";
    else if (daysSince > 60 && isElevated)  priority = "⏰ No Contact 60d+ · ELEVATED";
    else if (daysSince > 60)                priority = "⏰ No Contact 60d+";
    else if (daysSince > 30 && hasPending)  priority = "⏰ No Contact 30d+ · Pending";
    else if (daysSince > 30)                priority = "⏰ No Contact 30d+";
    else if (hasPending)                    priority = "📋 Has Pending";
    else if (isElevated)                    priority = "🟡 ELEVATED 60d+";
    else if (isMonitor)                     priority = "🔵 MONITOR 30d+";
    else                                    priority = "—";

    needsAttentionSnap.push({ rec: r, priority: priority, score: score });
  }
  needsAttentionSnap.sort(function(a, b) {
    if (b.score !== a.score) return b.score - a.score;
    return (b.rec.worstOldest || 0) - (a.rec.worstOldest || 0);
  });

  var gapStart = mdsEndRow + 3;

  // Helper to write and color a Needs Attention table
  function writeSnapGapTable(startRow, naItems) {
    ws.getRange(startRow - 1, 1)
      .setValue("\uD83D\uDEA8 Needs Attention \u2014 " + naItems.length + " orgs require outreach or follow-up")
      .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#9C0006");

    var gapH = ["Priority", "Bookkeeper", "Org Name", "Org ID", "Pro Email",
      "Worst Aging", "Total Open", "Total Pending",
      "Last Contact", "Days Since", "Last Contact\n(Call/Text/Chat)", "Days Since\n(C/T/C)",
      "Type", "Duration (s)\n(if call)", "Contacts Made", "Total Outreach", "Pro Status", "Retention Risk", "Most Recent Status"];
    ws.getRange(startRow, 1, 1, gapH.length).setValues([gapH]);
    formatHeaderRow(ws, gapH.length, startRow);

    var gapR = [];
    for (var i = 0; i < naItems.length; i++) {
      var r = naItems[i].rec;
      var lastContact = safeFormatDate(r.lastContactDate);
      var lastCTC = safeFormatDate(r.lastCTCDate);
      var proFlag = classifyProResponsiveness(r, divStats);
      var retFlag = r.retentionRisk ? (r.totalPending > 0 ? "🚨 CRITICAL" : "⚠️ Open Case") : "";
      gapR.push([naItems[i].priority,
        r.bkName, r.name, r.orgId, r.proEmail || "",
        r.worstOldest !== null ? r.worstOldest : 0, r.totalOpen, r.totalPending,
        lastContact, r.daysSinceContact !== null ? r.daysSinceContact : "None",
        lastCTC || "No Contact",
        r.daysSinceCTC !== null && r.daysSinceCTC !== undefined ? r.daysSinceCTC : "No Contact",
        r.lastCTCType || "",
        r.lastCTCDuration !== null && r.lastCTCDuration !== undefined ? r.lastCTCDuration : "",
        r.contactMadeCount || 0,
        r.totalActivities, proFlag || "—", retFlag,
        r.retentionLatestStatus || ""]);
    }
    ws.getRange(startRow + 1, 1, gapR.length, gapH.length).setValues(gapR);
    setPlainNumberFormat(ws, startRow + 1, gapR.length, [6,7,8,10,12,14,15,16]);
    ws.getRange(startRow + 1, 9, gapR.length, 1).setNumberFormat("yyyy-MM-dd");
    ws.getRange(startRow + 1, 11, gapR.length, 1).setNumberFormat("yyyy-MM-dd");

    var gapRange = ws.getRange(startRow + 1, 1, gapR.length, gapH.length);
    var gBgs = gapRange.getBackgrounds();
    var gFcs = gapRange.getFontColors();
    var gFws = gapRange.getFontWeights();
    for (var i = 0; i < gapR.length; i++) {
      var pri = gapR[i][0];
      if (pri.indexOf("🚨") >= 0) { gBgs[i][0] = "#FF9999"; gFcs[i][0] = "#9C0006"; gFws[i][0] = "bold"; }
      else if (pri.indexOf("📵") >= 0 && pri.indexOf("🔴") >= 0) { gBgs[i][0] = "#FF9999"; gFcs[i][0] = "#9C0006"; gFws[i][0] = "bold"; }
      else if (pri.indexOf("📵") >= 0) { gBgs[i][0] = "#E8DAEF"; gFcs[i][0] = "#4A235A"; gFws[i][0] = "bold"; }
      else if (pri.indexOf("🔴") >= 0) { gBgs[i][0] = "#FF9999"; gFcs[i][0] = "#9C0006"; gFws[i][0] = "bold"; }
      else if (pri.indexOf("🟠") >= 0 || pri.indexOf("⏰") >= 0) { gBgs[i][0] = "#FFC7CE"; gFcs[i][0] = "#9C0006"; }
      else if (pri.indexOf("🟡") >= 0 || pri.indexOf("🔵") >= 0) { gBgs[i][0] = "#FFEB9C"; gFcs[i][0] = "#9C6500"; }
      else { gBgs[i][0] = "#D6EAF8"; gFcs[i][0] = "#1B4F72"; }
      var aging = gapR[i][5];
      if (aging >= 180) { gBgs[i][5] = "#FF9999"; gFcs[i][5] = "#9C0006"; gFws[i][5] = "bold"; }
      else if (aging >= 90) { gBgs[i][5] = "#FFC7CE"; gFcs[i][5] = "#9C0006"; }
      else if (aging >= 30) { gBgs[i][5] = "#FFEB9C"; gFcs[i][5] = "#9C6500"; }
      if (gapR[i][6] > 0) { gBgs[i][6] = "#D6EAF8"; gFcs[i][6] = "#1B4F72"; }
      var ds2 = gapR[i][9];
      if (ds2 === "None") { gBgs[i][9] = "#FF9999"; gFcs[i][9] = "#9C0006"; gFws[i][9] = "bold"; }
      else if (typeof ds2 === "number" && ds2 > 30) { gBgs[i][9] = "#FFC7CE"; gFcs[i][9] = "#9C0006"; }
      var dsc = gapR[i][11];
      if (dsc === "No Contact") { gBgs[i][11] = "#FF9999"; gFcs[i][11] = "#9C0006"; gFws[i][11] = "bold"; }
      else if (typeof dsc === "number" && dsc > 90) { gBgs[i][11] = "#FF9999"; gFcs[i][11] = "#9C0006"; gFws[i][11] = "bold"; }
      else if (typeof dsc === "number" && dsc > 30) { gBgs[i][11] = "#FFC7CE"; gFcs[i][11] = "#9C0006"; }
      else if (typeof dsc === "number" && dsc <= 7) { gBgs[i][11] = "#C6EFCE"; gFcs[i][11] = "#006100"; }
      // Type (index 12)
      var ctcT = gapR[i][12];
      if (ctcT === "Call") { gBgs[i][12] = "#D6EAF8"; gFcs[i][12] = "#1B4F72"; }
      else if (ctcT === "SMS") { gBgs[i][12] = "#FCF3CF"; gFcs[i][12] = "#7D6608"; }
      else if (ctcT === "Chat") { gBgs[i][12] = "#E8DAEF"; gFcs[i][12] = "#4A235A"; }
      // Duration (index 13) — only for calls
      var dur = gapR[i][13];
      if (dur !== "" && dur !== null && typeof dur === "number") {
        if (dur >= CALL_CONTACT_THRESHOLD_SECONDS) { gBgs[i][13] = "#C6EFCE"; gFcs[i][13] = "#006100"; }
        else { gBgs[i][13] = "#FFEB9C"; gFcs[i][13] = "#9C6500"; }
      }
      var proStatus = gapR[i][16];
      if (proStatus === "Unresponsive Pro") { gBgs[i][16] = "#E8DAEF"; gFcs[i][16] = "#4A235A"; gFws[i][16] = "bold"; }
      else if (proStatus === "Slow Pro") { gBgs[i][16] = "#FCF3CF"; gFcs[i][16] = "#7D6608"; }
      var retVal = gapR[i][17];
      if (retVal === "🚨 CRITICAL") {
        for (var c = 0; c < gapH.length; c++) gBgs[i][c] = "#FFC7CE";
        gFcs[i][17] = "#9C0006"; gFws[i][17] = "bold";
      } else if (retVal === "⚠️ Open Case") {
        gBgs[i][17] = "#FFEB9C"; gFcs[i][17] = "#9C6500"; gFws[i][17] = "bold";
      }
      // v5.5.10.3: Most Recent Status (index 18) — tint open vs closed states
      var mrsG = String(gapR[i][18] || "").toLowerCase();
      if (mrsG && mrsG.indexOf("closed") === -1) { gBgs[i][18] = "#FFEB9C"; gFcs[i][18] = "#9C6500"; gFws[i][18] = "bold"; }
      else if (mrsG.indexOf("saved") >= 0) { gBgs[i][18] = "#C6EFCE"; gFcs[i][18] = "#006100"; }
      else if (mrsG.indexOf("closed") >= 0) { gBgs[i][18] = "#F2F3F4"; gFcs[i][18] = "#555555"; }
    }
    gapRange.setBackgrounds(gBgs).setFontColors(gFcs).setFontWeights(gFws);
    formatDataRowsAt(ws, gapR.length, gapH.length, startRow + 1);
    ws.setColumnWidth(1, 180);  // Priority col
    applyGapColumnWidths(ws, 2);
    return startRow + gapR.length + 2;
  }

  if (needsAttentionSnap.length > 0) {
    gapStart = writeSnapGapTable(gapStart, needsAttentionSnap);
  }

  // onboardingByOrg used in Org Detail below (merged — no standalone section)
  var onboardingByOrg = (commsData && commsData.onboardingByOrg) ? commsData.onboardingByOrg : {};

  // --- Section 3: Full Org Detail — unified with Intro Meeting Status + Demo columns ---
  var allOrgs = tlRecs.slice();
  allOrgs.sort(function(a, b) {
    if (a.totalPending > 0 && b.totalPending === 0) return -1;
    if (a.totalPending === 0 && b.totalPending > 0) return 1;
    if (a.totalPending > 0 && b.totalPending > 0) return b.totalPending - a.totalPending;
    return (b.worstOldest || 0) - (a.worstOldest || 0);
  });

  if (allOrgs.length > 0) {
    var ds = gapStart;
    ws.getRange(ds - 1, 1).setValue("Org Detail — All Orgs (" + allOrgs.length + " total, " +
      allOrgs.filter(function(r) { return r.totalPending > 0; }).length + " with pending)")
      .setFontSize(12).setFontWeight("bold").setFontFamily("Arial");

    var dH = ["Bookkeeper", "Org Name", "Org ID", "Pro Email", "Status",
      "Doc Open", "Doc Pending", "Txn Open", "Txn Pending",
      "Total Open", "Total Pending",
      "Worst Aging", "Avg BK Response", "Last Contact", "Days Since", "Method", "Total Outreach", "Pro Status",
      "Last Contact\n(Call/Text/Chat)", "Days Since\n(C/T/C)", "Type", "Duration (s)\n(if call)", "Contacts Made",
      "Chat Replies\n(30d)", "Chat Days\nSince Reply",
      "Intro Meeting Status", "Intro Meeting Date", "Assigned BA",
      "Win Date", "30-Day First\nContact",
      "First Demo Date", "Last Demo Date", "Total Demos",
      "Retention Risk", "Most Recent Status", "Most Recent\nClosed Date", "Most Recent\nClosed Type", "Cancellation Request"];
    ws.getRange(ds, 1, 1, dH.length).setValues([dH]);
    formatHeaderRow(ws, dH.length, ds);

    var dR = [];
    for (var i = 0; i < allOrgs.length; i++) {
      var r = allOrgs[i];
      var lastContact = safeFormatDate(r.lastContactDate);
      var lastCTC = safeFormatDate(r.lastCTCDate);
      var proFlag = classifyProResponsiveness(r, divStats);
      var ob2 = onboardingByOrg[r.orgId];
      var introStatus = ob2 ? ob2.statusLabel : "No Record";
      var introDate = safeFormatDate(ob2 ? ob2.bookedDate : null);
      var rawBA = ob2 ? (ob2.ownerName || "") : "";
      var assignedBA = (rawBA && NAME_TO_EMAIL[rawBA.toLowerCase()]) ? rawBA : "";
      var firstDemo = safeFormatDate(r.firstDemoDate);
      var lastDemo = safeFormatDate(r.lastDemoDate);
      var retRisk = r.retentionRisk ? (r.totalPending > 0 ? "🚨 CRITICAL" : "⚠️ Open Case") : "";
      var orgStatusLabel = r.orgStatus === "DAO" ? "DAO" : r.orgStatus === "MDS" ? "MDS" : "";
      dR.push([r.bkName, r.name, r.orgId, r.proEmail || "", orgStatusLabel,
        r.docOpen, r.docPending, r.txnOpen, r.txnPending,
        r.totalOpen, r.totalPending,
        r.worstOldest !== null ? r.worstOldest : "",
        r.avgBkDays !== null ? rd1(r.avgBkDays) : "",
        lastContact, r.daysSinceContact !== null ? r.daysSinceContact : "No Contact",
        resolveMethodLabel(r.lastContactType, r.firstDemoDate, r.lastDemoDate), r.totalActivities || 0, proFlag || "—",
        lastCTC || "No Contact",
        r.daysSinceCTC !== null && r.daysSinceCTC !== undefined ? r.daysSinceCTC : "No Contact",
        r.lastCTCType || "",
        r.lastCTCDuration !== null && r.lastCTCDuration !== undefined ? r.lastCTCDuration : "",
        r.contactMadeCount || 0,
        r.chatReplyCountLast30d || 0,
        r.chatDaysSinceReply !== null && r.chatDaysSinceReply !== undefined ? r.chatDaysSinceReply : "No Chat",
        introStatus, introDate, assignedBA,
        safeFormatDate(r.winDate), r.firstContactStatus || "",
        firstDemo, lastDemo, r.demoCount || 0,
        retRisk,
        r.retentionLatestStatus || "",
        safeFormatDate(r.retentionLastClosedDate),
        r.retentionLatestCloseStatus || "",
        r.retentionCancellationRequest || ""]); 
    }
    ws.getRange(ds + 1, 1, dR.length, dH.length).setValues(dR);
    // dH cols: BK(1) OrgName(2) OrgID(3) ProEmail(4) Status(5)
    //          DocOpen(6) DocPending(7) TxnOpen(8) TxnPending(9)
    //          TotalOpen(10) TotalPending(11) WorstAging(12) AvgBKResp(13) LastContact(14)
    //          DaysSince(15) Method(16) TotalOutreach(17) ProStatus(18)
    //          LastCTC(19) DaysSinceCTC(20) Type(21) Duration(22) ContactsMade(23)
    //          ChatReplies30d(24) ChatDaysSince(25)
    //          IntroStatus(26) IntroDate(27) AssignedBA(28)
    //          WinDate(29) FirstContactStatus(30)
    //          FirstDemo(31) LastDemo(32) TotalDemos(33)
    //          v5.5.10.3 retention layout:
    //          RetRisk(34) MostRecentStatus(35) MostRecentClosedDate(36) MostRecentClosedType(37) CancellationRequest(38)
    setPlainNumberFormat(ws, ds + 1, dR.length, [6,7,8,9,10,11,12,13,15,17,20,22,23,24,25,33]);
    var dateCols = [14, 19, 27, 29, 31, 32, 36];
    for (var dc = 0; dc < dateCols.length; dc++) {
      ws.getRange(ds + 1, dateCols[dc], dR.length, 1).setNumberFormat("yyyy-MM-dd");
    }

    // Batch coloring (indexes are 0-based into dR row arrays)
    // Status(4) TotalOpen(9) TotalPending(10) DaysSince(14) ProStatus(17)
    // LastCTC(18) DaysSinceCTC(19) Type(20) Duration(21)
    // IntroStatus(23) TotalDemos(28) RetentionRisk(29) OpenCases(30)
    var detailRange = ws.getRange(ds + 1, 1, dR.length, dH.length);
    var detBgs = detailRange.getBackgrounds();
    var detFcs = detailRange.getFontColors();
    var detFws = detailRange.getFontWeights();
    for (var i = 0; i < dR.length; i++) {
      // Status (index 4) — DAO label (purple), MDS label (light purple)
      if (dR[i][4] === "DAO") { detBgs[i][4] = "#E8DAEF"; detFcs[i][4] = "#4A235A"; detFws[i][4] = "bold"; }
      else if (dR[i][4] === "MDS") { detBgs[i][4] = "#F5EEF8"; detFcs[i][4] = "#4A235A"; }
      // Total Open (index 9)
      if (dR[i][9] > 0) { detBgs[i][9] = "#D6EAF8"; detFcs[i][9] = "#1B4F72"; }
      // Total Pending (index 10)
      var pend = dR[i][10];
      if (pend >= 100) { detBgs[i][10] = "#FF9999"; detFcs[i][10] = "#9C0006"; detFws[i][10] = "bold"; }
      else if (pend >= 50) { detBgs[i][10] = "#FFC7CE"; detFcs[i][10] = "#9C0006"; }
      else if (pend >= 20) { detBgs[i][10] = "#FFEB9C"; detFcs[i][10] = "#9C6500"; }
      else if (pend === 0) { detBgs[i][10] = "#C6EFCE"; detFcs[i][10] = "#006100"; }
      // Days Since Contact (index 14)
      var daysSince = dR[i][14];
      if (daysSince === "No Contact") { detBgs[i][14] = "#FF9999"; detFcs[i][14] = "#9C0006"; detFws[i][14] = "bold"; }
      else if (typeof daysSince === "number") {
        if (daysSince > 30) { detBgs[i][14] = "#FFC7CE"; detFcs[i][14] = "#9C0006"; }
        else if (daysSince > 14) { detBgs[i][14] = "#FFEB9C"; detFcs[i][14] = "#9C6500"; }
        else if (daysSince <= 7) { detBgs[i][14] = "#C6EFCE"; detFcs[i][14] = "#006100"; }
      }
      // Pro Status (index 17)
      var proStatus = dR[i][17];
      if (proStatus === "Unresponsive Pro") { detBgs[i][17] = "#E8DAEF"; detFcs[i][17] = "#4A235A"; detFws[i][17] = "bold"; }
      else if (proStatus === "Slow Pro") { detBgs[i][17] = "#FCF3CF"; detFcs[i][17] = "#7D6608"; }
      // Last Contact C/T/C (index 18)
      if (dR[i][18] === "No Contact") { detBgs[i][18] = "#FF9999"; detFcs[i][18] = "#9C0006"; detFws[i][18] = "bold"; }
      // Days Since C/T/C (index 19)
      var dsc = dR[i][19];
      if (dsc === "No Contact") { detBgs[i][19] = "#FF9999"; detFcs[i][19] = "#9C0006"; detFws[i][19] = "bold"; }
      else if (typeof dsc === "number" && dsc > 90) { detBgs[i][19] = "#FF9999"; detFcs[i][19] = "#9C0006"; detFws[i][19] = "bold"; }
      else if (typeof dsc === "number" && dsc > 30) { detBgs[i][19] = "#FFC7CE"; detFcs[i][19] = "#9C0006"; }
      else if (typeof dsc === "number" && dsc <= 7) { detBgs[i][19] = "#C6EFCE"; detFcs[i][19] = "#006100"; }
      // Type (index 20) — tint by contact method
      var ctcType2 = dR[i][20];
      if (ctcType2 === "Call") { detBgs[i][20] = "#D6EAF8"; detFcs[i][20] = "#1B4F72"; }
      else if (ctcType2 === "SMS") { detBgs[i][20] = "#FCF3CF"; detFcs[i][20] = "#7D6608"; }
      else if (ctcType2 === "Chat") { detBgs[i][20] = "#E8DAEF"; detFcs[i][20] = "#4A235A"; }
      // Duration (index 21) — only for calls
      var dur = dR[i][21];
      if (dur !== "" && dur !== null && typeof dur === "number") {
        if (dur >= CALL_CONTACT_THRESHOLD_SECONDS) { detBgs[i][21] = "#C6EFCE"; detFcs[i][21] = "#006100"; }
        else { detBgs[i][21] = "#FFEB9C"; detFcs[i][21] = "#7D6608"; }
      }
      // Chat Replies 30d (index 23) — green ≥3, yellow 1-2, red 0
      var chatReplies = dR[i][23];
      if (typeof chatReplies === "number") {
        if (chatReplies >= 3) { detBgs[i][23] = "#C6EFCE"; detFcs[i][23] = "#006100"; }
        else if (chatReplies >= 1) { detBgs[i][23] = "#FFEB9C"; detFcs[i][23] = "#9C6500"; }
        else { detBgs[i][23] = "#FFC7CE"; detFcs[i][23] = "#9C0006"; }
      }
      // Chat Days Since Reply (index 24)
      var chatDs = dR[i][24];
      if (chatDs === "No Chat") { detBgs[i][24] = "#FF9999"; detFcs[i][24] = "#9C0006"; detFws[i][24] = "bold"; }
      else if (typeof chatDs === "number") {
        if (chatDs > 90) { detBgs[i][24] = "#FF9999"; detFcs[i][24] = "#9C0006"; detFws[i][24] = "bold"; }
        else if (chatDs > 30) { detBgs[i][24] = "#FFC7CE"; detFcs[i][24] = "#9C0006"; }
        else if (chatDs <= 7) { detBgs[i][24] = "#C6EFCE"; detFcs[i][24] = "#006100"; }
      }
      // Intro Meeting Status (index 25) ← was 23
      var introSt = dR[i][25];
      if (introSt === "No Record") { detBgs[i][25] = "#FF9999"; detFcs[i][25] = "#9C0006"; detFws[i][25] = "bold"; }
      else if (onboardingByOrg[allOrgs[i].orgId]) {
        var sc2 = onboardingByOrg[allOrgs[i].orgId].statusClass;
        if (sc2 === "needs_action") { detBgs[i][25] = "#FFC7CE"; detFcs[i][25] = "#9C0006"; detFws[i][25] = "bold"; }
        else if (sc2 === "good") { detBgs[i][25] = "#C6EFCE"; detFcs[i][25] = "#006100"; }
        else { detBgs[i][25] = "#FFEB9C"; detFcs[i][25] = "#9C6500"; }
      }
      // 30-Day First Contact (index 29) ← v5.5 NEW
      var fc = dR[i][29];
      if (fc.indexOf("✅") >= 0) { detBgs[i][29] = "#C6EFCE"; detFcs[i][29] = "#006100"; }
      else if (fc.indexOf("⚠️") >= 0) { detBgs[i][29] = "#FFEB9C"; detFcs[i][29] = "#9C6500"; detFws[i][29] = "bold"; }
      else if (fc.indexOf("🔴") >= 0) { detBgs[i][29] = "#FF9999"; detFcs[i][29] = "#9C0006"; detFws[i][29] = "bold"; }
      else if (fc.indexOf("⏳") >= 0) { detBgs[i][29] = "#D6EAF8"; detFcs[i][29] = "#1B4F72"; }
      // Total Demos (index 32) — red if 0 ← was 30
      if (dR[i][32] === 0) { detBgs[i][32] = "#FFC7CE"; detFcs[i][32] = "#9C0006"; }
      // v5.5.10.3 retention layout
      // Retention Risk badge (index 33)
      var retRiskVal = dR[i][33];
      if (retRiskVal === "🚨 CRITICAL") { detBgs[i][33] = "#FF9999"; detFcs[i][33] = "#9C0006"; detFws[i][33] = "bold"; }
      else if (retRiskVal === "⚠️ Open Case") { detBgs[i][33] = "#FFEB9C"; detFcs[i][33] = "#9C6500"; detFws[i][33] = "bold"; }
      // Most Recent Status (index 34) — tint by Open vs Closed state
      var mrsD = String(dR[i][34] || "").toLowerCase();
      if (mrsD && mrsD.indexOf("closed") === -1) { detBgs[i][34] = "#FFEB9C"; detFcs[i][34] = "#9C6500"; detFws[i][34] = "bold"; }
      else if (mrsD.indexOf("saved") >= 0) { detBgs[i][34] = "#C6EFCE"; detFcs[i][34] = "#006100"; }
      else if (mrsD.indexOf("closed") >= 0) { detBgs[i][34] = "#F2F3F4"; detFcs[i][34] = "#555555"; }
      // Most Recent Closed Type (index 36) — Saved=green, Canceled=red
      var mrctD = String(dR[i][36] || "");
      if (mrctD === "Saved") { detBgs[i][36] = "#C6EFCE"; detFcs[i][36] = "#006100"; detFws[i][36] = "bold"; }
      else if (mrctD === "Canceled") { detBgs[i][36] = "#FFC7CE"; detFcs[i][36] = "#9C0006"; detFws[i][36] = "bold"; }
    }
    detailRange.setBackgrounds(detBgs).setFontColors(detFcs).setFontWeights(detFws);
    formatDataRowsAt(ws, dR.length, dH.length, ds + 1);
  }

  // --- MDS Section — Sr. BK delivery orgs (if any assigned to this TL) ---
  var tlMdsRecs = tlRecs.filter(function(r) { return r.orgStatus === "MDS"; });
  if (tlMdsRecs.length > 0) {
    var mdsSecStart = ws.getLastRow() + 3;
    ws.getRange(mdsSecStart - 1, 1)
      .setValue("📦 MDS Orgs — Delivery Managed by Sr. BK (" + tlMdsRecs.length + " orgs)")
      .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#4A235A");
    ws.getRange(mdsSecStart - 0, 1)
      .setValue("TL still owns Pro outreach. Sr. BK owns pending resolution. 🔴 flag = Sr. BK response > " +
        MDS_RESPONSE_FLAG_DAYS + " days.")
      .setFontSize(9).setFontFamily("Arial").setFontColor("#888888");
    mdsSecStart += 1;

    var mdsH = ["Sr. BK", "Org Name", "Org ID", "Total Pending", "Worst Aging",
      "Avg BK Response", "Monthly Flag", "Last Contact (TL)", "Days Since"];
    ws.getRange(mdsSecStart, 1, 1, mdsH.length).setValues([mdsH]);
    formatHeaderRow(ws, mdsH.length, mdsSecStart);
    mdsSecStart++;

    tlMdsRecs.sort(function(a, b) { return b.totalPending - a.totalPending; });
    var mdsRows = [];
    for (var i = 0; i < tlMdsRecs.length; i++) {
      var r = tlMdsRecs[i];
      var avgBkD = r.avgBkDays !== null ? rd1(r.avgBkDays) : null;
      var mdsFlag = (avgBkD !== null && avgBkD > MDS_RESPONSE_FLAG_DAYS) ?
        "🔴 Overdue (" + avgBkD + "d)" : (avgBkD !== null ? "✅ OK" : "—");
      mdsRows.push([r.bkName, r.name, r.orgId,
        r.totalPending, r.worstOldest !== null ? r.worstOldest : "",
        avgBkD !== null ? avgBkD : "",
        mdsFlag,
        safeFormatDate(r.lastContactDate),
        r.daysSinceContact !== null ? r.daysSinceContact : "No Contact"]);
    }
    ws.getRange(mdsSecStart, 1, mdsRows.length, mdsH.length).setValues(mdsRows);
    setPlainNumberFormat(ws, mdsSecStart, mdsRows.length, [4, 5, 6]);

    var mdsRange = ws.getRange(mdsSecStart, 1, mdsRows.length, mdsH.length);
    var mBgs = mdsRange.getBackgrounds();
    var mFcs = mdsRange.getFontColors();
    var mFws = mdsRange.getFontWeights();
    for (var i = 0; i < mdsRows.length; i++) {
      var p = mdsRows[i][3];
      if (p >= 100)     { mBgs[i][3] = "#FF9999"; mFcs[i][3] = "#9C0006"; mFws[i][3] = "bold"; }
      else if (p >= 50) { mBgs[i][3] = "#FFC7CE"; mFcs[i][3] = "#9C0006"; }
      else if (p >= 20) { mBgs[i][3] = "#FFEB9C"; mFcs[i][3] = "#9C6500"; }
      else if (p === 0) { mBgs[i][3] = "#C6EFCE"; mFcs[i][3] = "#006100"; }
      var fl = mdsRows[i][6];
      if (fl.indexOf("🔴") >= 0) { mBgs[i][6] = "#FF9999"; mFcs[i][6] = "#9C0006"; mFws[i][6] = "bold"; }
      else if (fl.indexOf("✅") >= 0) { mBgs[i][6] = "#C6EFCE"; mFcs[i][6] = "#006100"; }
      // Sr. BK column highlight
      mBgs[i][0] = "#F5EEF8";
    }
    mdsRange.setBackgrounds(mBgs).setFontColors(mFcs).setFontWeights(mFws);
    formatDataRowsAt(ws, mdsRows.length, mdsH.length, mdsSecStart);
  }

  ws.setFrozenRows(4);
  applyOrgDetailColumnWidths(ws);
}

// ============================================================
// WOW SUMMARY TAB — v5.2 with BK-level WoW for coaching
// ============================================================
function writeTLWoWTab(tlSS, tlRecs, wowClassified, prevSnapshot, group, dateStr) {
  var ws = getOrCreateDistTab(tlSS, "WoW Summary");

  if (!wowClassified || !prevSnapshot) {
    ws.getRange(1, 1).setValue("Week-over-Week Summary")
      .setFontSize(14).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
    ws.getRange(2, 1).setValue("WoW comparison will appear here after the report has been run on two different days.")
      .setFontSize(11).setFontFamily("Arial").setFontColor("#555555");
    return;
  }

  // Filter WoW to this team's orgs
  var teamOrgIds = {};
  for (var i = 0; i < tlRecs.length; i++) teamOrgIds[tlRecs[i].orgId] = true;
  var teamWow = wowClassified.filter(function(c) { return teamOrgIds[c.orgId]; });

  // Team-level stats
  var stats = { completed: 0, cherryPick: 0, partial: 0, zeroMov: 0, worse: 0 };
  for (var i = 0; i < teamWow.length; i++) {
    var tier = teamWow[i].tier;
    if (tier === "Completed") stats.completed++;
    else if (tier === "Cherry Picking") stats.cherryPick++;
    else if (tier === "Partial Progress") stats.partial++;
    else if (tier === "Zero Movement") stats.zeroMov++;
    else if (tier === "Got Worse") stats.worse++;
  }

  ws.getRange(1, 1).setValue("Week-over-Week Summary — vs " + prevSnapshot.date)
    .setFontSize(14).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");
  ws.getRange(2, 1).setValue("Updated: " + dateStr + "  |  " +
    "✅ " + stats.completed + "  |  🍒 " + stats.cherryPick + "  |  📉 " + stats.partial +
    "  |  ⛔ " + stats.zeroMov + "  |  🔴 " + stats.worse)
    .setFontSize(11).setFontFamily("Arial").setFontColor("#333");

  // --- Section 1: Tier summary ---
  var tierHeaders = ["Tier", "Count", "What It Means"];
  ws.getRange(4, 1, 1, 3).setValues([tierHeaders]);
  formatHeaderRow(ws, 3, 4);

  var tierRows = [
    ["✅ Completed", stats.completed, "Pending went to 0 — great work"],
    ["🍒 Cherry Picking", stats.cherryPick, "Pending hit 0 but oldest requests were skipped"],
    ["📉 Partial Progress", stats.partial, "Pending decreased but not yet at 0"],
    ["⛔ Zero Movement", stats.zeroMov, "No change — needs attention"],
    ["🔴 Got Worse", stats.worse, "Pending increased — immediate action needed"]
  ];
  ws.getRange(5, 1, tierRows.length, 3).setValues(tierRows);
  var tierRange = ws.getRange(5, 1, tierRows.length, 3);
  var tBgs = tierRange.getBackgrounds();
  var tFcs = tierRange.getFontColors();
  tBgs[0][0] = "#C6EFCE"; tFcs[0][0] = "#006100";
  tBgs[1][0] = "#F4CCCC"; tFcs[1][0] = "#783F04";
  tBgs[2][0] = "#FFEB9C"; tFcs[2][0] = "#9C6500";
  tBgs[3][0] = "#FFC7CE"; tFcs[3][0] = "#9C0006";
  tBgs[4][0] = "#FF9999"; tFcs[4][0] = "#9C0006";
  tierRange.setBackgrounds(tBgs).setFontColors(tFcs);
  formatDataRowsAt(ws, tierRows.length, 3, 5);

  // --- Section 2: BK-Level WoW Summary (NEW — for coaching) ---
  var bkWowStart = 5 + tierRows.length + 2;
  ws.getRange(bkWowStart - 1, 1).setValue("BK Performance — Week-over-Week")
    .setFontSize(12).setFontWeight("bold").setFontFamily("Arial").setFontColor("#0A2443");

  // Filter MDS orgs out — Sr. BKs should not appear in BK WoW performance
  var mdsOrgIdSet = {};
  for (var i = 0; i < tlRecs.length; i++) {
    if (tlRecs[i].orgStatus === "MDS") mdsOrgIdSet[tlRecs[i].orgId] = true;
  }
  teamWow = teamWow.filter(function(c) { return !mdsOrgIdSet[c.orgId]; });

  var bkD = {};
  for (var i = 0; i < teamWow.length; i++) {
    var c = teamWow[i], bk = c.bkName || "(none)";
    if (!bkD[bk]) {
      bkD[bk] = { bkName: bk, completed: 0, cherryPick: 0, partial: 0, zeroMov: 0, worse: 0,
        total: 0, pendNow: 0, pendPrev: 0 };
    }
    var d = bkD[bk]; d.total++; d.pendNow += c.currPend; d.pendPrev += c.prevPend;
    if (c.tier === "Completed") d.completed++;
    else if (c.tier === "Cherry Picking") d.cherryPick++;
    else if (c.tier === "Partial Progress") d.partial++;
    else if (c.tier === "Zero Movement") d.zeroMov++;
    else if (c.tier === "Got Worse") d.worse++;
  }

  var bkWowH = ["Bookkeeper", "Orgs Tracked", "✅ Completed", "🍒 Cherry Pick", "📉 Partial",
    "⛔ Zero Mov", "🔴 Got Worse", "Completion Rate", "Pending (Prev)", "Pending (Curr)", "Net Change"];
  ws.getRange(bkWowStart, 1, 1, bkWowH.length).setValues([bkWowH]);
  formatHeaderRow(ws, bkWowH.length, bkWowStart);

  var bkWowL = Object.keys(bkD).map(function(k) { return bkD[k]; });
  // Sort worst first (lowest completion rate)
  bkWowL.sort(function(a, b) {
    var ra = a.total > 0 ? a.completed / a.total : 0;
    var rb = b.total > 0 ? b.completed / b.total : 0;
    return ra - rb;
  });

  var bkWowR = [];
  for (var i = 0; i < bkWowL.length; i++) {
    var d = bkWowL[i];
    var rate = d.total > 0 ? d.completed / d.total : 0;
    bkWowR.push([d.bkName, d.total, d.completed, d.cherryPick, d.partial, d.zeroMov, d.worse,
      rate, d.pendPrev, d.pendNow, d.pendNow - d.pendPrev]);
  }

  if (bkWowR.length > 0) {
    ws.getRange(bkWowStart + 1, 1, bkWowR.length, bkWowH.length).setValues(bkWowR);
    ws.getRange(bkWowStart + 1, 8, bkWowR.length, 1).setNumberFormat("0.0%");
    // bkWowH cols: BK(1) OrgsTracked(2) Completed(3) CherryPick(4) Partial(5) ZeroMov(6) GotWorse(7) Rate(8) PendPrev(9) PendCurr(10) NetChange(11)
    setPlainNumberFormat(ws, bkWowStart + 1, bkWowR.length, [2,3,4,5,6,7,9,10,11]);

    // Batch color
    var bwRange = ws.getRange(bkWowStart + 1, 1, bkWowR.length, bkWowH.length);
    var bwBgs = bwRange.getBackgrounds();
    var bwFcs = bwRange.getFontColors();
    var bwFws = bwRange.getFontWeights();
    for (var i = 0; i < bkWowR.length; i++) {
      // Cherry picking
      if (bkWowR[i][3] > 0) { bwBgs[i][3] = "#F4CCCC"; bwFcs[i][3] = "#783F04"; bwFws[i][3] = "bold"; }
      // Zero movement
      if (bkWowR[i][5] > 0) { bwBgs[i][5] = "#FFC7CE"; bwFcs[i][5] = "#9C0006"; }
      // Got worse
      if (bkWowR[i][6] > 0) { bwBgs[i][6] = "#FF9999"; bwFcs[i][6] = "#9C0006"; bwFws[i][6] = "bold"; }
      // Completion rate
      var rate = bkWowR[i][7];
      if (rate >= 1.0) { bwBgs[i][7] = "#C6EFCE"; bwFcs[i][7] = "#006100"; }
      else if (rate >= 0.5) { bwBgs[i][7] = "#FFEB9C"; bwFcs[i][7] = "#9C6500"; }
      else { bwBgs[i][7] = "#FFC7CE"; bwFcs[i][7] = "#9C0006"; }
      // Net change
      if (bkWowR[i][10] > 0) { bwBgs[i][10] = "#FFC7CE"; bwFcs[i][10] = "#9C0006"; }
      else if (bkWowR[i][10] < 0) { bwBgs[i][10] = "#C6EFCE"; bwFcs[i][10] = "#006100"; }
    }
    bwRange.setBackgrounds(bwBgs).setFontColors(bwFcs).setFontWeights(bwFws);
    formatDataRowsAt(ws, bkWowR.length, bkWowH.length, bkWowStart + 1);
  }

  // --- Section 3: Org-level WoW detail ---
  var detStart = bkWowStart + bkWowR.length + 3;

  if (teamWow.length > 0) {
    var tierOrder = { "Got Worse": 0, "Zero Movement": 1, "Cherry Picking": 2, "Partial Progress": 3, "New — Has Pending": 4, "Completed": 5 };
    teamWow.sort(function(a, b) {
      var ta = tierOrder[a.tier] !== undefined ? tierOrder[a.tier] : 9;
      var tb = tierOrder[b.tier] !== undefined ? tierOrder[b.tier] : 9;
      if (ta !== tb) return ta - tb;
      return b.currPend - a.currPend;
    });

    ws.getRange(detStart - 1, 1).setValue("Org-Level WoW Detail (" + teamWow.length + " orgs tracked)")
      .setFontSize(12).setFontWeight("bold").setFontFamily("Arial");

    var wHeaders = ["Tier", "Bookkeeper", "Org Name", "Org ID",
      "Pending (Prev)", "Pending (Curr)", "Pending Chg",
      "Aging (Prev)", "Aging (Curr)", "Aging Chg"];
    ws.getRange(detStart, 1, 1, wHeaders.length).setValues([wHeaders]);
    formatHeaderRow(ws, wHeaders.length, detStart);

    var wRows = [];
    for (var i = 0; i < teamWow.length; i++) {
      var c = teamWow[i];
      wRows.push([c.tier, c.bkName, c.name, c.orgId,
        c.prevPend, c.currPend, c.pendChange,
        c.prevOldest !== null ? c.prevOldest : "", c.currOldest !== null ? c.currOldest : "",
        c.agingChange !== null ? c.agingChange : ""]);
    }
    ws.getRange(detStart + 1, 1, wRows.length, wHeaders.length).setValues(wRows);
    // wHeaders cols: Tier(1) BK(2) OrgName(3) OrgID(4) PendPrev(5) PendCurr(6) PendChg(7) AgingPrev(8) AgingCurr(9) AgingChg(10)
    setPlainNumberFormat(ws, detStart + 1, wRows.length, [5,6,7,8,9,10]);

    var wRange = ws.getRange(detStart + 1, 1, wRows.length, wHeaders.length);
    var wBgs = wRange.getBackgrounds();
    var wFcs = wRange.getFontColors();
    var wFws = wRange.getFontWeights();
    for (var i = 0; i < wRows.length; i++) {
      var t = wRows[i][0];
      if (t === "Got Worse") { wBgs[i][0] = "#FF9999"; wFcs[i][0] = "#9C0006"; wFws[i][0] = "bold"; }
      else if (t === "Zero Movement") { wBgs[i][0] = "#FFC7CE"; wFcs[i][0] = "#9C0006"; }
      else if (t === "Cherry Picking") { wBgs[i][0] = "#F4CCCC"; wFcs[i][0] = "#783F04"; wFws[i][0] = "bold"; }
      else if (t === "Partial Progress") { wBgs[i][0] = "#FFEB9C"; wFcs[i][0] = "#9C6500"; }
      else if (t === "Completed") { wBgs[i][0] = "#C6EFCE"; wFcs[i][0] = "#006100"; }
      if (wRows[i][6] > 0) { wBgs[i][6] = "#FFC7CE"; wFcs[i][6] = "#9C0006"; }
      else if (wRows[i][6] < 0) { wBgs[i][6] = "#C6EFCE"; wFcs[i][6] = "#006100"; }
      if (wRows[i][9] !== "" && wRows[i][9] > 0) { wBgs[i][9] = "#FFC7CE"; wFcs[i][9] = "#9C0006"; }
      else if (wRows[i][9] !== "" && wRows[i][9] < 0) { wBgs[i][9] = "#C6EFCE"; wFcs[i][9] = "#006100"; }
    }
    wRange.setBackgrounds(wBgs).setFontColors(wFcs).setFontWeights(wFws);
    formatDataRowsAt(ws, wRows.length, wHeaders.length, detStart + 1);
  }

  ws.setFrozenRows(4);
  autoResizeColumns(ws, Math.max(10, bkWowH.length));
  ws.setColumnWidth(3, 250);
}

// ============================================================
// TAB PROTECTION
// ============================================================
function applyTabProtections(tlSS, tlEmails) {
  var sheets = tlSS.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var sheetName = sheets[i].getName();
    // Persistent tabs (Notes, Action Items, Legend) stay editable — skip them entirely
    if (DIST_PERSISTENT_TABS.indexOf(sheetName) !== -1) continue;

    // Check if already protected — if so, skip (avoids expensive remove+re-add every run)
    var existingProtections = sheets[i].getProtections(SpreadsheetApp.ProtectionType.SHEET);
    if (existingProtections.length > 0) continue;

    // Only set protection if not already protected
    var protection = sheets[i].protect().setDescription("Auto-protected: " + sheetName);
    protection.removeEditors(protection.getEditors());
    if (protection.canDomainEdit()) protection.setDomainEdit(false);
  }
}

// ============================================================
// EMAIL NOTIFICATION
// ============================================================
function sendTLUpdateEmail(tlSS, tlRecs, commsData, group, dateStr, isNew) {
  var sheetUrl = tlSS.getUrl();

  var totalPending = tlRecs.reduce(function(s, r) { return s + r.totalPending; }, 0);
  var worstAging = 0, outreachGaps = 0, orgsWithPending = 0, critical = 0;
  for (var i = 0; i < tlRecs.length; i++) {
    var r = tlRecs[i];
    if (r.totalPending > 0) orgsWithPending++;
    if (r.worstOldest !== null && r.worstOldest > worstAging) worstAging = r.worstOldest;
    if (r.worstOldest !== null && r.worstOldest >= 180) critical++;
    if (r.worstOldest !== null && r.worstOldest >= 30 &&
        (r.totalActivities === 0 || (r.daysSinceContact !== null && r.daysSinceContact > 30))) outreachGaps++;
  }

  var subject = isNew ? "📊 Your MBO Report Is Ready — " + dateStr :
    "MBO Report Updated — " + dateStr;

  var html = '<div style="font-family: Arial, sans-serif; max-width: 600px;">';
  html += '<div style="background: #0A2443; color: white; padding: 16px 20px; border-radius: 8px 8px 0 0;">';
  html += '<h2 style="margin: 0; font-size: 18px;">MBO — Team Report</h2>';
  html += '<p style="margin: 4px 0 0; opacity: 0.8; font-size: 13px;">' + group.baName;
  if (group.pmName) html += ' & ' + group.pmName;
  html += ' | ' + dateStr + '</p></div>';

  html += '<div style="background: #f9f9f9; padding: 20px; border: 1px solid #ddd; border-top: none;">';
  html += '<table style="width: 100%; border-collapse: collapse; margin-bottom: 16px;">';

  html += '<tr><td style="padding: 8px 12px; background: #fff; border: 1px solid #eee;"><strong>Total Orgs</strong></td>';
  html += '<td style="padding: 8px 12px; background: #fff; border: 1px solid #eee; text-align: right;">' + tlRecs.length + '</td></tr>';

  var pendColor = totalPending >= 100 ? '#9C0006' : totalPending >= 50 ? '#9C6500' : '#006100';
  html += '<tr><td style="padding: 8px 12px; background: #fff; border: 1px solid #eee;"><strong>Total Pending BKer</strong></td>';
  html += '<td style="padding: 8px 12px; background: #fff; border: 1px solid #eee; text-align: right; color: ' + pendColor + '; font-weight: bold;">' + totalPending + '</td></tr>';

  html += '<tr><td style="padding: 8px 12px; background: #fff; border: 1px solid #eee;"><strong>Orgs with Pending</strong></td>';
  html += '<td style="padding: 8px 12px; background: #fff; border: 1px solid #eee; text-align: right;">' + orgsWithPending + '</td></tr>';

  var agingColor = worstAging >= 180 ? '#9C0006' : worstAging >= 90 ? '#9C0006' : '#333';
  html += '<tr><td style="padding: 8px 12px; background: #fff; border: 1px solid #eee;"><strong>Worst Aging</strong></td>';
  html += '<td style="padding: 8px 12px; background: #fff; border: 1px solid #eee; text-align: right; color: ' + agingColor + ';">' + worstAging + ' days</td></tr>';

  if (critical > 0) {
    html += '<tr><td style="padding: 8px 12px; background: #FFC7CE; border: 1px solid #eee;"><strong>🔴 CRITICAL Orgs (180d+)</strong></td>';
    html += '<td style="padding: 8px 12px; background: #FFC7CE; border: 1px solid #eee; text-align: right; color: #9C0006; font-weight: bold;">' + critical + '</td></tr>';
  }

  var gapColor = outreachGaps > 5 ? '#9C0006' : outreachGaps > 0 ? '#9C6500' : '#006100';
  html += '<tr><td style="padding: 8px 12px; background: #fff; border: 1px solid #eee;"><strong>⚠️ Outreach Gaps</strong></td>';
  html += '<td style="padding: 8px 12px; background: #fff; border: 1px solid #eee; text-align: right; color: ' + gapColor + '; font-weight: bold;">' + outreachGaps + ' orgs</td></tr>';
  html += '</table>';

  html += '<div style="text-align: center; margin: 20px 0;">';
  html += '<a href="' + sheetUrl + '" style="display: inline-block; background: #0A2443; color: white; padding: 12px 32px; text-decoration: none; border-radius: 6px; font-weight: bold; font-size: 14px;">Open Your Report</a></div>';

  if (isNew) {
    html += '<p style="font-size: 12px; color: #666; margin-top: 16px;">This is your personal report sheet. Bookmark the link — the data updates automatically each time the report runs. Your <strong>Notes</strong>, <strong>Action Items</strong>, and <strong>Legend</strong> tabs are yours to reference and won\'t be overwritten.</p>';
  } else {
    html += '<p style="font-size: 12px; color: #666; margin-top: 16px;">Your report has been refreshed with the latest data. Notes and Action Items tabs are untouched.</p>';
  }
  html += '</div></div>';

  for (var i = 0; i < group.emails.length; i++) {
    try {
      MailApp.sendEmail({ to: group.emails[i], subject: subject, htmlBody: html });
      Logger.log("Email sent to " + group.emails[i]);
    } catch (e) {
      Logger.log("Failed to send email to " + group.emails[i] + ": " + e.message);
    }
  }
}

// ============================================================
// HELPER: Get or create data tab on TL sheet
// ============================================================
function getOrCreateDistTab(tlSS, tabName) {
  var ws = tlSS.getSheetByName(tabName);
  if (ws) {
    ws.clear(); ws.clearFormats();
    var protections = ws.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    for (var i = 0; i < protections.length; i++) protections[i].remove();
  } else {
    ws = tlSS.insertSheet(tabName);
  }
  return ws;
}

// ============================================================
// WOW COMPARISON WRAPPER — Returns both stats and classified
// ============================================================
// v5.5.4: WoW Comparison master tab cut — TL distributed sheets keep their per-team WoW;
// Executive Dashboard keeps division-wide WoW counts in its header. This function now
// just classifies each org and tallies stats — no master tab is written.
function writeWoWComparisonWithClassified(ss, currentRecords, prevSnapshot) {
  var stats = { completed: 0, cherryPick: 0, partial: 0, zeroMov: 0, worse: 0, newItem: 0 };
  var prevMap = prevSnapshot.records;
  var classified = [];

  for (var i = 0; i < currentRecords.length; i++) {
    var r = currentRecords[i];
    var prev = prevMap[r.orgId];
    var tier = "", prevPend = 0, prevOldest = null, pendChange = 0, agingChange = null;

    if (!prev) {
      if (r.totalPending > 0) { tier = "New — Has Pending"; stats.newItem++; }
      else continue;
    } else {
      prevPend = prev.totalPending; prevOldest = prev.worstOldest;
      pendChange = r.totalPending - prevPend;
      agingChange = (r.worstOldest !== null && prevOldest !== null) ? r.worstOldest - prevOldest : null;

      if (prevPend <= 0) {
        if (r.totalPending > 0) { tier = "Got Worse"; stats.worse++; }
        else continue;
      } else if (r.totalPending === 0) {
        if (agingChange !== null && agingChange > 0) { tier = "Cherry Picking"; stats.cherryPick++; }
        else { tier = "Completed"; stats.completed++; }
      } else if (pendChange > 0) { tier = "Got Worse"; stats.worse++; }
      else if (pendChange === 0) { tier = "Zero Movement"; stats.zeroMov++; }
      else { tier = "Partial Progress"; stats.partial++; }
    }

    classified.push({
      manager: r.manager, tlName: r.tlName, bkName: r.bkName,
      name: r.name, orgId: r.orgId, orgStatus: r.orgStatus, tier: tier,
      prevPend: prevPend, currPend: r.totalPending, pendChange: pendChange,
      prevOldest: prevOldest, currOldest: r.worstOldest, agingChange: agingChange,
      avgBkDays: r.avgBkDays
    });
  }

  return { stats: stats, classified: classified };
}

// ============================================================
// MANUAL DISTRIBUTION (menu item)
// ============================================================
function manualDistribute() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.alert("Distribute TL Sheets",
    "This will create/update individual Google Sheets for each TL and send email notifications.\n\n" +
    "Make sure you've run the full analysis first.\n\nContinue?",
    ui.ButtonSet.YES_NO);
  if (res !== ui.Button.YES) return;

  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // v5.5: use the same record-building pipeline as runOutreachAnalysis to eliminate drift.
  // Before this fix: this function built records inline without orgStatus classification or
  // lastCTC field attachment, which caused distributed sheets to (1) include DETACHED orgs
  // master correctly excluded, and (2) show "No Contact" in Last Contact (C/T/C) columns even
  // when calls/texts/chats existed. Both symptoms had a single root cause: skipping the
  // shared buildRecords + attachCommsData pipeline.
  var built = buildRecords(ss);
  if (!built) {
    ui.alert("Error", 'No "Data" tab found. Run analysis first.', ui.ButtonSet.OK);
    return;
  }
  var activeRecords = built.activeRecords;
  var intercomData  = built.intercomData;

  // Load comms data with skipChat flag so Intercom is the authoritative chat source
  var skipChat = !!(intercomData && intercomData.hasData);
  var commsData = loadCommsData(ss, skipChat);
  if (!commsData || !commsData.hasData) {
    ui.alert("No Outreach Data",
      "No activity found in Tasks All Time / Demos All Time tabs.\nRun the master analysis first to populate them.",
      ui.ButtonSet.OK);
    return;
  }
  applyProximityRule(commsData.byOrg);

  // Attach comms data — populates lastContactDate, lastContactType, daysSinceContact,
  // lastCTCDate, lastCTCType, lastCTCDuration, daysSinceCTC, lastOutboundCallDuration,
  // daysSinceOutboundCall, outboundCallCount, contactMadeCount, lastEngagementDate,
  // daysSinceEngagement, firstDemoDate, lastDemoDate, demoCount.
  // Skipping this was the source of the C/T/C drift bug.
  attachCommsData(activeRecords, commsData);

  // v5.5: compute firstContactStatus now that demo dates are attached via commsData
  for (var fi = 0; fi < activeRecords.length; fi++) {
    var fr = activeRecords[fi];
    if (!fr.winDate) continue;
    if (!fr.firstDemoDate) {
      var dsw = Math.floor((new Date().getTime() - fr.winDate.getTime()) / 86400000);
      fr.firstContactStatus = dsw > 30 ? "🔴 No Contact" : "⏳ Pending";
    } else {
      var d2fc = Math.floor((fr.firstDemoDate.getTime() - fr.winDate.getTime()) / 86400000);
      fr.firstContactStatus = d2fc <= 30 ? "✅ On Time" : "⚠️ Late (" + d2fc + "d)";
    }
  }

  var prevSnapshot = loadLatestSnapshot(ss);
  var wowClassified = null;
  if (prevSnapshot) {
    var prevMap = prevSnapshot.records;
    wowClassified = [];
    for (var i = 0; i < activeRecords.length; i++) {
      var r = activeRecords[i]; var prev = prevMap[r.orgId];
      var tier = "", prevPend = 0, prevOldest = null, pendChange = 0, agingChange = null;
      if (!prev) { if (r.totalPending > 0) tier = "New — Has Pending"; else continue; }
      else {
        prevPend = prev.totalPending; prevOldest = prev.worstOldest;
        pendChange = r.totalPending - prevPend;
        agingChange = (r.worstOldest !== null && prevOldest !== null) ? r.worstOldest - prevOldest : null;
        if (prevPend <= 0) { if (r.totalPending > 0) tier = "Got Worse"; else continue; }
        else if (r.totalPending === 0) { tier = (agingChange !== null && agingChange > 0) ? "Cherry Picking" : "Completed"; }
        else if (pendChange > 0) tier = "Got Worse";
        else if (pendChange === 0) tier = "Zero Movement";
        else tier = "Partial Progress";
      }
      wowClassified.push({
        manager: r.manager, tlName: r.tlName, bkName: r.bkName, name: r.name, orgId: r.orgId,
        tier: tier, prevPend: prevPend, currPend: r.totalPending, pendChange: pendChange,
        prevOldest: prevOldest, currOldest: r.worstOldest, agingChange: agingChange, avgBkDays: r.avgBkDays
      });
    }
  }

  distributeTLSheets(ss, activeRecords, commsData, prevSnapshot, wowClassified, built.detachRecords);
  ui.alert("Done", "TL sheets distributed and emails sent.", ui.ButtonSet.OK);
}