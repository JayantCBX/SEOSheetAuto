/** **************************** GA4 + GMC + CallRail → Daily + Range SEO (Multi + Monthly) ****************************
  Sheets:
    - "Accounts"                (GA4 + GMC + CallRail + Monthly config)
    - "Daily SEO (Multi)"       (GA4 + GMC + CallRail metrics, fact table)
    - "Daily SEO (Errors)"      (shared GA4+GMC+CR errors)
    - "GA4 Properties (Mine)"   (optional inventory)
    - "SEO Range (Aggregate)"   (GA4 + GMC + CallRail aggregate)
    - "[Month Year]"            (e.g. "December 2025", "January 2026") = monthly performance tabs
    - "Monthly Template"        (optional template for new monthly tabs)

  REQUIRED SCOPES (appsscript.json):
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/analytics.readonly",
    "https://www.googleapis.com/auth/script.external_request",
    "https://www.googleapis.com/auth/userinfo.email",
    "https://www.googleapis.com/auth/content"
*****************************************************************************************************/

const ACCOUNTS_SHEET_NAME  = 'Accounts';
const MULTI_SHEET_NAME     = 'Daily SEO (Multi)';
const ERR_SHEET_NAME       = 'Daily SEO (Errors)';
const GA4_INV_SHEET_NAME   = 'GA4 Properties (Mine)';
const RANGE_SHEET_NAME     = 'SEO Range (Aggregate)';

// Monthly tabs
const MONTHLY_TEMPLATE_SHEET_NAME = 'Monthly Template';  // optional template for new months

// Toggle: also write raw rows into "Daily SEO (Multi)"?
const WRITE_DAILY_FACT_SHEET = true;

// If true, reruns will UPDATE existing (Date + Account) rows instead of skipping.
const UPSERT_DAILY_FACT_SHEET = true;
const UPSERT_RANGE_AGGREGATE_SHEET = true;

const MAX_RETRIES = 5;          // GA4 backoff
const BASE_SLEEP_MS = 400;      // GA4 backoff
const BETWEEN_PROPERTY_PAUSE_MS = 120;

// GMC namespace
const GMCX = Object.freeze({
  MAX_RETRIES: 5,
  BASE_SLEEP_MS: 450
});

// GA4 channel labels
const CHANNELS = {
  ORGANIC: 'Organic Search',
  DIRECT: 'Direct',
  REFERRAL: 'Referral',
  ORGANIC_SHOPPING: 'Organic Shopping',
};

/***************************** CALLRAIL CONSTANTS *****************************/
const CRX = Object.freeze({
  BASE_URL: 'https://api.callrail.com/v3',
  MAX_RETRIES: 5,
  BASE_SLEEP_MS: 450
});

/******************************** MENU ********************************/
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('SEO Automation')
    .addItem('Run Daily (Multi-Account)', 'runDailyMulti')
    .addItem('Run for Date (Multi)…', 'runForDateMultiPrompt_')
    .addItem('Backfill Range (Daily Rows)…', 'runRangeMultiPrompt_')
    .addItem('Backfill Range (Aggregate)…', 'runRangeAggregatePrompt_')
    .addSeparator()
    .addItem('Fix Headers (force)', 'fixHeadersNow_')
    .addSeparator()
    .addItem('Create My Daily Trigger (06:05)', 'createMyDailyTrigger')
    .addItem('Create Second Daily Trigger (10:00 IST)', 'createMySecondYesterdayTrigger')
    .addItem('Delete My Triggers', 'deleteMyTriggers')
    .addSeparator()
    .addItem('Check Accounts (Quick Test)', 'testAccountsConfig_')
    .addItem('Diagnose Accounts (Deep)', 'diagnoseAccountsDeep_')
    .addItem('List My GA4 Properties', 'listMyGA4Properties_')
    .addSeparator()
    .addItem('Who am I? (debug)', 'whoAmI')
    .addSeparator()
    .addItem('Sign out / Switch account…', 'signOut_')
    .addToUi();

}
function onInstall(e){ onOpen(e); }

/************************* DATE/RANGE PROMPTS *************************/
function runForDateMultiPrompt_() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt('Enter date (YYYY-MM-DD)', 'Example: 2025-12-13', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const dateStr = (resp.getResponseText() || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) { ui.alert('Invalid format. Use YYYY-MM-DD.'); return; }
  runForDateMulti(dateStr);
}

function runRangeMultiPrompt_() {
  const ui = SpreadsheetApp.getUi();
  const s = ui.prompt('Start date (YYYY-MM-DD)', '', ui.ButtonSet.OK_CANCEL);
  if (s.getSelectedButton() !== ui.Button.OK) return;
  const e = ui.prompt('End date (YYYY-MM-DD) inclusive', '', ui.ButtonSet.OK_CANCEL);
  if (e.getSelectedButton() !== ui.Button.OK) return;
  const start = (s.getResponseText()||'').trim();
  const end   = (e.getResponseText()||'').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(start) || !/^\d{4}-\d{2}-\d{2}$/.test(end)) {
    ui.alert('Invalid format. Use YYYY-MM-DD.');
    return;
  }
  runRangeMulti(start, end);
}

function runRangeAggregatePrompt_() {
  const ui = SpreadsheetApp.getUi();
  const s = ui.prompt('Start date (YYYY-MM-DD)', '', ui.ButtonSet.OK_CANCEL);
  if (s.getSelectedButton() !== ui.Button.OK) return;
  const e = ui.prompt('End date (YYYY-MM-DD) inclusive', '', ui.ButtonSet.OK_CANCEL);
  if (e.getSelectedButton() !== ui.Button.OK) return;
  const start = (s.getResponseText()||'').trim();
  const end   = (e.getResponseText()||'').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(start) || !/^\d{4}-\d{2}-\d{2}$/.test(end)) {
    ui.alert('Invalid format. Use YYYY-MM-DD.');
    return;
  }
  runRangeAggregateMulti(start, end);
}

/**************************** MULTI-ACCOUNT (GA4 + GMC + CallRail) ****************************/
function runDailyMulti() {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const d  = new Date(); d.setDate(d.getDate() - 1);
  const dateStr = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  runForDateMulti(dateStr);
}

function runRangeMulti(startDateStr, endDateStr) {
  const dates = enumerateDates_(startDateStr, endDateStr);
  dates.forEach(function(d) { runForDateMulti(d); });
}

/** Main daily runner (per date) – GA4 + GMC + CallRail + Monthly Tabs */
function runForDateMulti(dateStr) {
  const lock = LockService.getDocumentLock();
  try {
    lock.waitLock(30 * 1000);
  } catch(e) {
    SpreadsheetApp.getUi().alert('Another run is in progress. Try again shortly.');
    return;
  }

  try {
    ensureAccountsSheet_();
    const accounts = loadAccounts_();
    if (!accounts.length) {
      SpreadsheetApp.getUi().alert('No enabled rows in "Accounts".');
      return;
    }

    const ss = SpreadsheetApp.getActive();

    // Daily fact sheet (optional)
    let dailySheet = null, existingDailyIndex = null, rowsToAppend = [], rowsToUpdate = [];
    let dailyAppended = 0, dailyUpdated = 0, dailySkipped = 0;

    if (WRITE_DAILY_FACT_SHEET) {
      dailySheet = getOrCreateMultiSheet_(ss);
      existingDailyIndex = buildExistingMultiIndex_(dailySheet); // Map(key -> rowNumber)
    }

// Monthly: cache per-sheet info per date
    const monthlyCache = {}; // { sheetName: { sheet, col, projectMap } }

    for (var idx = 0; idx < accounts.length; idx++) {
      const ac = accounts[idx];
      try {
        if (!ac.enabled) continue;

        // --- daily fact sheet handling ---
        let existingRow = null;
        if (WRITE_DAILY_FACT_SHEET && existingDailyIndex) {
          const key = dateStr + '||' + ac.label;
          existingRow = existingDailyIndex.get(key) || null;
        }
        const alreadyExists = !!existingRow;

        // GA4 — sessions & bounce
        const ses = fetchSessionsAndBounce_(ac.propertyId, dateStr);

        // GA4 — leads (Calls + Forms kept separate; Advertising → Planning → All channels uses defaultChannelGroup)
        const callEventsRaw = (ac.callEvents && ac.callEvents.length)
          ? ac.callEvents
          : (ac.callEvent ? [ac.callEvent] : []);
        // Keep both raw tokens (for GA4 filtering) and normalized keys (for our internal sums)
        const callEvents = uniq_(callEventsRaw.map(normalizeEventNameForGA4_).filter(Boolean));
        const formEventsRaw = (ac.formEvents || []);
        const formEvents = uniq_(formEventsRaw.map(normalizeEventNameForGA4_).filter(Boolean));
// If this account has CallRail configured (CR_Account_IDs + CR_Company_IDs),
        // then calls come from CallRail only (GA4 call-event leads are ignored).
        const hasCallRailConfig = !!((ac.crAccountIds && ac.crAccountIds.length) && String(ac.crCompanyIds || '').trim());

        // For GA4, only request the events we actually need:
        const ga4Events = uniq_((hasCallRailConfig ? [] : callEventsRaw).concat(formEventsRaw).filter(Boolean));
const byChannel = fetchKeyEventsByChannelGroup_(ac.propertyId, dateStr, ga4Events);

        const org     = byChannel[CHANNELS.ORGANIC] || { total: 0, byEvent: {} };
        const direct  = byChannel[CHANNELS.DIRECT] || { total: 0, byEvent: {} };
        const refer   = byChannel[CHANNELS.REFERRAL] || { total: 0, byEvent: {} };
        const orgShop = byChannel[CHANNELS.ORGANIC_SHOPPING] || { total: 0, byEvent: {} };

        const ga4OrgCallLeads = hasCallRailConfig ? 0 : sum_(callEvents.map(function(ev){ return org.byEvent[ev] || 0; }));
        const ga4OrgFormLeads = sum_(formEvents.map(function(ev){ return org.byEvent[ev] || 0; }));
        const organicCallLeads = ga4OrgCallLeads;
        const organicFormLeads = ga4OrgFormLeads;
        const organicTotalLeads = ga4OrgCallLeads + ga4OrgFormLeads;

        const directTotalLeads = (hasCallRailConfig ? 0 : sum_(callEvents.map(function(ev){ return direct.byEvent[ev] || 0; })))
          + sum_(formEvents.map(function(ev){ return direct.byEvent[ev] || 0; }));

        const referralTotalLeads = (hasCallRailConfig ? 0 : sum_(callEvents.map(function(ev){ return refer.byEvent[ev] || 0; })))
          + sum_(formEvents.map(function(ev){ return refer.byEvent[ev] || 0; }));

        const organicShoppingLeads = (hasCallRailConfig ? 0 : sum_(callEvents.map(function(ev){ return orgShop.byEvent[ev] || 0; })))
          + sum_(formEvents.map(function(ev){ return orgShop.byEvent[ev] || 0; }));

        const convRateOrganic = ses.organicSessions > 0 ? (organicTotalLeads / ses.organicSessions) : 0;

// GMC — Organic clicks/impressions/ctr (skip if no merchantId)
        var gmcClicks = '', gmcImps = '', gmcCtr = '';
        if (ac.gmcMerchantId && /^\d+$/.test(ac.gmcMerchantId)) {
          try {
            const gm = GMCX_fetchDailyMetrics_(ac.gmcMerchantId, dateStr); // {clicks, impressions, ctr}
            gmcClicks = gm.clicks;
            gmcImps   = gm.impressions;
            gmcCtr    = gm.ctr; // 0–1
          } catch (ge) {
            appendError_(dateStr, ac.label, 'GMC:'+ac.gmcMerchantId, 'GMC fetch', ge);
          }
        }

        // CallRail – Custom sources exact-match; NA & global key fallback
        var crCalls = 'NA';
        try {
          const apiKey = (ac.crApiKey && ac.crApiKey.trim()) ? ac.crApiKey.trim() : CRX_getGlobalApiKey_();
          const sourceTokens = (ac.crSources && ac.crSources.length) ? ac.crSources : null;
          crCalls = CRX_fetchCallsDailyOrNA_(apiKey, ac.crAccountIds, ac.crCompanyIds, dateStr, sourceTokens);
        } catch (ce) {
          crCalls = '';
          appendError_(dateStr, ac.label, 'CR:' + ((ac.crAccountIds || []).join(',') || '(auto)'), 'CallRail fetch', ce);
        }

        // CallRail override rule:
        // If this account has CallRail configured (CR_Account_IDs + CR_Company_IDs),
        // then "Call Leads (Organic)" should come from CallRail (crCalls) and GA4 call-event leads are ignored.
        const crCallsNum = toNumberOrNull_(crCalls);

        const finalCallLeadsOrganic  = hasCallRailConfig ? (crCallsNum != null ? crCallsNum : crCalls) : organicCallLeads;
        const finalTotalLeadsOrganic = hasCallRailConfig ? (crCallsNum != null ? (organicFormLeads + crCallsNum) : crCalls) : organicTotalLeads;

        const finalConvRateOrganic = (ses.organicSessions > 0 && (typeof finalTotalLeadsOrganic === 'number'))
          ? (finalTotalLeadsOrganic / ses.organicSessions)
          : (hasCallRailConfig ? '' : convRateOrganic);

        // -------------------- WRITE TO DAILY FACT SHEET (optional) --------------------
        if (WRITE_DAILY_FACT_SHEET) {
          const rowValues = [
            dateStr,                 // 1
            ac.label,                // 2
            ses.organicSessions,     // 3
            ses.directSessions,      // 4
            ses.referralSessions,    // 5
            finalCallLeadsOrganic,   // 6
            organicFormLeads,        // 7
            finalTotalLeadsOrganic,  // 8
            organicShoppingLeads,    // 9
            directTotalLeads,        // 10
            referralTotalLeads,      // 11
            finalConvRateOrganic,    // 12
            ses.organicBounceRate,   // 13
            ac.propertyId,           // 14
            gmcClicks,               // 15
            gmcImps,                 // 16
            gmcCtr,                  // 17
            crCalls                  // 18
          ];

          if (!alreadyExists) {
            rowsToAppend.push(rowValues);
            dailyAppended++;
          } else if (UPSERT_DAILY_FACT_SHEET) {
            rowsToUpdate.push({ row: existingRow, values: rowValues });
            dailyUpdated++;
          } else {
            dailySkipped++;
          }
        }

// -------------------- WRITE TO MONTHLY SHEET --------------------
        try {
          const monthlySheetName = ac.monthlySheetName
            ? ac.monthlySheetName
            : getMonthlySheetNameFromDate_(dateStr);  // e.g. "December 2025"

          // lazy cache per sheet
          if (!monthlyCache[monthlySheetName]) {
            const mSheet = getOrCreateMonthlySheet_(ss, monthlySheetName);

            // IMPORTANT: now inserts missing date columns in the correct position (shifts existing)
            const col = getDailyColumnIndex_(mSheet, dateStr);

            const projectMap = buildProjectAnchorMap_(mSheet); // { projectKey → rowIndex }
            monthlyCache[monthlySheetName] = { sheet: mSheet, col: col, projectMap: projectMap };
          }

          const mc = monthlyCache[monthlySheetName];

          const projectKey = ac.monthlyProjectKey || ac.label;
          const baseRow = mc.projectMap[projectKey];
          if (!baseRow) {
            appendError_(dateStr, ac.label, monthlySheetName,
              'Monthly mapping: missing project block for key "' + projectKey + '"', '');
          } else {
            // build metric name → value map
            const metricsByName = {};

            // GA4 traffic & leads
            metricsByName['Organic Traffic'] = ses.organicSessions;
            metricsByName['Organic Sessions'] = ses.organicSessions;
            metricsByName['Referral Traffic'] = ses.referralSessions;
            metricsByName['Referral Sessions'] = ses.referralSessions;
            metricsByName['Direct Traffic'] = ses.directSessions;
            metricsByName['Direct Sessions'] = ses.directSessions;
            // Channel-specific leads (these were computed already, but weren’t mapped into Monthly before)
            metricsByName['Direct Leads'] = directTotalLeads;
            metricsByName['Direct Leads (Total)'] = directTotalLeads;
            metricsByName['Referral Leads'] = referralTotalLeads;
            metricsByName['Referral Leads (Total)'] = referralTotalLeads;



            metricsByName['Call Leads'] = finalCallLeadsOrganic;
            metricsByName['Form Leads'] = organicFormLeads;
            metricsByName['Total Leads'] = finalTotalLeadsOrganic;
            metricsByName['Organic Leads'] = finalTotalLeadsOrganic;
            metricsByName['Conversion Rate'] = finalConvRateOrganic;
            metricsByName['Conversion Rate (Organic)'] = finalConvRateOrganic;
            metricsByName['Bounce Rate'] = ses.organicBounceRate;
            metricsByName['Bounce Rate (Organic)'] = ses.organicBounceRate;

            // GMC
            metricsByName['GMC Clicks'] = gmcClicks;
            metricsByName['GMC - Clicks'] = gmcClicks;
            metricsByName['GMC Impressions'] = gmcImps;
            metricsByName['GMC Impression'] = gmcImps;
            metricsByName['GMC - Impressions'] = gmcImps;

            // ✅ NEW: GMC CTR mappings (fix)
            metricsByName['GMC CTR'] = gmcCtr;
            metricsByName['GMC CTR (Organic)'] = gmcCtr;
            metricsByName['GMC - CTR'] = gmcCtr;

            metricsByName['GMC Leads'] = organicShoppingLeads;
            metricsByName['GMC - Conversion (GA4)'] = organicShoppingLeads;

            // CallRail – optional "Calls" row
            metricsByName['Calls'] = crCalls;
            metricsByName['CallRail Calls'] = crCalls;

            writeMetricsForAccountToMonthly_(mc.sheet, baseRow, mc.col, metricsByName);
          }
        } catch (me) {
          appendError_(dateStr, ac.label, ac.propertyId, 'Monthly sheet write', me);
        }

        Utilities.sleep(BETWEEN_PROPERTY_PAUSE_MS);
      } catch (e) {
        appendError_(dateStr, ac.label, ac.propertyId, 'runForDateMulti loop (GA4+GMC+CR+Monthly)', e);
        try {
          const admin = adminPropertyExistsForUser_(ac.propertyId);
          const who = (Session.getEffectiveUser().getEmail() || '(unknown user)');
          if (!admin.exists) {
            const hint = (admin.code === 403)
              ? 'Property exists but this user has no access: ' + who + '. Add Viewer/Analyst at GA4 Property.'
              : (admin.code === 404)
                ? 'Not found for this user. Ensure GA4 Property ID (digits only) and grant access to ' + who + '.'
                : ('Admin API code ' + admin.code);
            _annotateAccountsNote_(ac.label, ac.propertyId, hint);
          }
        } catch (ee) {
          _annotateAccountsNote_(ac.label, ac.propertyId, 'Admin check failed: ' + ee);
        }
      }
    }

    if (WRITE_DAILY_FACT_SHEET) {
      if (rowsToAppend.length) {
        dailySheet.getRange(dailySheet.getLastRow() + 1, 1, rowsToAppend.length, 18).setValues(rowsToAppend);
      }
      if (rowsToUpdate.length) {
        // Update existing rows (Date + Account) so reruns actually refresh values.
        // Note: rows may be non-contiguous; we update them one-by-one for correctness.
        rowsToUpdate.forEach(function(u) {
          if (u && u.row && u.values) {
            dailySheet.getRange(u.row, 1, 1, 18).setValues([u.values]);
          }
        });
      }
      if (rowsToAppend.length || rowsToUpdate.length) {
        setNiceFormatsMulti_(dailySheet);
      }
    }

    const summaryMsg = 'Done for ' + dateStr + ': Daily appended=' + dailyAppended + ', updated=' + dailyUpdated + ', skipped=' + dailySkipped + '.';
    try { ss.toast(summaryMsg, 'SEO Automation', 8); } catch (t) {}
    Logger.log(summaryMsg);

    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

/*************** RANGE-AGGREGATE RUNNER (GA4 + GMC + CallRail) *********************/
function runRangeAggregateMulti(startDateStr, endDateStr) {
  const lock = LockService.getDocumentLock();
  try {
    lock.waitLock(30 * 1000);
  } catch(e){
    SpreadsheetApp.getUi().alert('Another run is in progress. Try again shortly.');
    return;
  }

  try {
    ensureAccountsSheet_();
    const accounts = loadAccounts_();
    if (!accounts.length) {
      SpreadsheetApp.getUi().alert('No enabled rows in "Accounts".');
      return;
    }

    const ss = SpreadsheetApp.getActive();
    const sheet = getOrCreateRangeSheet_(ss);
    const existing = buildExistingRangeIndex_(sheet); // Map(key -> rowNumber)
    const rowsToAppend = [];
    const rowsToUpdate = [];
    let rangeAppended = 0, rangeUpdated = 0, rangeSkipped = 0;

for (const ac of accounts) {
      try {
        if (!ac.enabled) continue;
        const key = startDateStr + '|' + endDateStr + '||' + ac.label;
        const existingRow = existing.get(key) || null;
        const alreadyExists = !!existingRow;
        if (alreadyExists && !UPSERT_RANGE_AGGREGATE_SHEET) { rangeSkipped++; continue; }

        // GA4 range
                // GA4 range
        const ses = fetchSessionsAndBounceRange_(ac.propertyId, startDateStr, endDateStr);

        const callEventsRaw = (ac.callEvents && ac.callEvents.length)
          ? ac.callEvents
          : (ac.callEvent ? [ac.callEvent] : []);
        // Keep both raw tokens (for GA4 filtering) and normalized keys (for our internal sums)
        const callEvents = uniq_(callEventsRaw.map(normalizeEventNameForGA4_).filter(Boolean));
        const formEventsRaw = (ac.formEvents || []);
        const formEvents = uniq_(formEventsRaw.map(normalizeEventNameForGA4_).filter(Boolean));
// If this account has CallRail configured (CR_Account_IDs + CR_Company_IDs),
        // then calls come from CallRail only (GA4 call-event leads are ignored).
        const hasCallRailConfig = !!((ac.crAccountIds && ac.crAccountIds.length) && String(ac.crCompanyIds || '').trim());
        const ga4Events = uniq_((hasCallRailConfig ? [] : callEventsRaw).concat(formEventsRaw).filter(Boolean));
const byChannel = fetchKeyEventsByChannelGroupRange_(ac.propertyId, startDateStr, endDateStr, ga4Events);

        const org     = byChannel[CHANNELS.ORGANIC] || { total: 0, byEvent: {} };
        const direct  = byChannel[CHANNELS.DIRECT] || { total: 0, byEvent: {} };
        const refer   = byChannel[CHANNELS.REFERRAL] || { total: 0, byEvent: {} };
        const orgShop = byChannel[CHANNELS.ORGANIC_SHOPPING] || { total: 0, byEvent: {} };

        const ga4OrgCallLeads = hasCallRailConfig ? 0 : sum_(callEvents.map(function(ev){ return org.byEvent[ev] || 0; }));
        const ga4OrgFormLeads = sum_(formEvents.map(function(ev){ return org.byEvent[ev] || 0; }));

        const organicCallLeads      = ga4OrgCallLeads;
        const organicFormLeads      = ga4OrgFormLeads;
        const organicTotalLeads     = ga4OrgCallLeads + ga4OrgFormLeads;

        const organicShoppingLeads  = (hasCallRailConfig ? 0 : sum_(callEvents.map(function(ev){ return orgShop.byEvent[ev] || 0; })))
          + sum_(formEvents.map(function(ev){ return orgShop.byEvent[ev] || 0; }));

        const directTotalLeads      = (hasCallRailConfig ? 0 : sum_(callEvents.map(function(ev){ return direct.byEvent[ev] || 0; })))
          + sum_(formEvents.map(function(ev){ return direct.byEvent[ev] || 0; }));

        const referralTotalLeads    = (hasCallRailConfig ? 0 : sum_(callEvents.map(function(ev){ return refer.byEvent[ev] || 0; })))
          + sum_(formEvents.map(function(ev){ return refer.byEvent[ev] || 0; }));

        const convRateOrganic       = ses.organicSessions > 0 ? (organicTotalLeads / ses.organicSessions) : 0;


        // GMC range
        var gmcClicks = '', gmcImps = '', gmcCtr = '';
        if (ac.gmcMerchantId && /^\d+$/.test(ac.gmcMerchantId)) {
          try {
            const gmRange = GMCX_fetchRangeMetrics_(ac.gmcMerchantId, startDateStr, endDateStr);
            gmcClicks = gmRange.clicks;
            gmcImps   = gmRange.impressions;
            gmcCtr    = gmRange.ctr;
          } catch (ge) {
            appendError_(startDateStr + '→' + endDateStr, ac.label, 'GMC:'+ac.gmcMerchantId, 'GMC range fetch', ge);
          }
        }

        // CallRail range
        var crCalls = 'NA';
        try {
          const apiKey = (ac.crApiKey && ac.crApiKey.trim()) ? ac.crApiKey.trim() : CRX_getGlobalApiKey_();
          const sourceTokens = (ac.crSources && ac.crSources.length) ? ac.crSources : null;
          crCalls = CRX_fetchCallsRangeOrNA_(apiKey, ac.crAccountIds, ac.crCompanyIds, startDateStr, endDateStr, sourceTokens);
        } catch (ce) {
          crCalls = '';
          appendError_(startDateStr + '→' + endDateStr, ac.label, 'CR:' + ((ac.crAccountIds || []).join(',') || '(auto)'), 'CallRail range fetch', ce);
        }

        // CallRail override rule (Range Aggregate):
        // If this account has CallRail configured (CR_Account_IDs + CR_Company_IDs),
        // then "Call Leads (Organic)" should come from CallRail (crCalls) and GA4 call-event leads are ignored.
        const crCallsNum = toNumberOrNull_(crCalls);

        const finalCallLeadsOrganic  = hasCallRailConfig ? (crCallsNum != null ? crCallsNum : crCalls) : organicCallLeads;
        const finalTotalLeadsOrganic = hasCallRailConfig ? (crCallsNum != null ? (organicFormLeads + crCallsNum) : crCalls) : organicTotalLeads;

        const finalConvRateOrganic = (ses.organicSessions > 0 && (typeof finalTotalLeadsOrganic === 'number'))
          ? (finalTotalLeadsOrganic / ses.organicSessions)
          : (hasCallRailConfig ? '' : convRateOrganic);

        const rowValues = [
          startDateStr, endDateStr,     // 1–2
          ac.label,                     // 3
          ses.organicSessions,          // 4
          ses.directSessions,           // 5
          ses.referralSessions,         // 6
          finalCallLeadsOrganic,        // 7
          organicFormLeads,             // 8
          finalTotalLeadsOrganic,       // 9
          organicShoppingLeads,         // 10
          directTotalLeads,             // 11
          referralTotalLeads,           // 12
          finalConvRateOrganic,         // 13
          ses.organicBounceRate,        // 14
          ac.propertyId,                // 15
          gmcClicks,                    // 16
          gmcImps,                      // 17
          gmcCtr,                       // 18
          crCalls                       // 19
        ];

        if (!alreadyExists) {
          rowsToAppend.push(rowValues);
          rangeAppended++;
        } else {
          rowsToUpdate.push({ row: existingRow, values: rowValues });
          rangeUpdated++;
        }

        Utilities.sleep(BETWEEN_PROPERTY_PAUSE_MS);
      } catch (e) {
        appendError_(startDateStr + '→' + endDateStr, ac.label, ac.propertyId, 'runRangeAggregateMulti loop', e);
      }
    }

    if (rowsToAppend.length) {
      sheet.getRange(sheet.getLastRow() + 1, 1, rowsToAppend.length, 19).setValues(rowsToAppend);
    }
    if (rowsToUpdate.length) {
      rowsToUpdate.forEach(function(u) {
        if (u && u.row && u.values) {
          sheet.getRange(u.row, 1, 1, 19).setValues([u.values]);
        }
      });
    }
    if (rowsToAppend.length || rowsToUpdate.length) {
      setNiceFormatsRange_(sheet);
    }

    const summaryMsg = 'Range ' + startDateStr + '→' + endDateStr + ': appended=' + rangeAppended + ', updated=' + rangeUpdated + ', skipped=' + rangeSkipped + '.';
    try { ss.toast(summaryMsg, 'SEO Automation', 8); } catch (t) {}
    Logger.log(summaryMsg);

    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

/************** GA4 DATA API (v1 with v1beta fallback, retries) **************/
function runReportV1_(propertyId, requestBody) {
  const url = 'https://analyticsdata.googleapis.com/v1/properties/' + propertyId + ':runReport';
  return httpJsonPost_(url, requestBody, 'v1');
}
function runReportV1beta_(propertyId, requestBody) {
  const url = 'https://analyticsdata.googleapis.com/v1beta/properties/' + propertyId + ':runReport';
  return httpJsonPost_(url, requestBody, 'v1beta');
}
function httpJsonPost_(url, body, tag) {
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true,
    payload: JSON.stringify(body)
  });
  const code = res.getResponseCode();
  if (code >= 200 && code < 300) return JSON.parse(res.getContentText());
  const e = new Error('GA4 API error ' + code + ' [' + tag + ']: ' + res.getContentText());
  e._httpCode = code;
  throw e;
}
function runReportForProperty_(propertyId, requestBody) {
  propertyId = normalizePropertyId_(propertyId);
  if (!/^\d+$/.test(propertyId)) throw new Error('Invalid GA4 Property ID (digits only).');

  return withRetries_(function() {
    try {
      return runReportV1_(propertyId, requestBody);
    } catch (e1) {
      if ((e1 && e1._httpCode === 404) || /not found/i.test(String(e1))) {
        return runReportV1beta_(propertyId, requestBody);
      }
      throw e1;
    }
  });
}
function withRetries_(fn) {
  let attempt = 0;
  while (true) {
    try { return fn(); }
    catch (e) {
      attempt++;
      const code = (e && e._httpCode) || 0;
      const retryable = (code === 429) || (code >= 500 && code < 600) || /quota|rate|internal|backend/i.test(String(e));
      if (!retryable || attempt >= MAX_RETRIES) throw e;
      const sleep = Math.floor(BASE_SLEEP_MS * Math.pow(2, attempt - 1) + Math.random() * 250);
      Utilities.sleep(sleep);
    }
  }
}

/******************** GA4 queries (Daily) ********************/
function fetchSessionsAndBounce_(propertyId, dateStr) {
  const req = {
    dateRanges: [{ startDate: dateStr, endDate: dateStr }],
    metrics: [{ name: 'sessions' }, { name: 'bounceRate' }],
    dimensions: [{ name: 'sessionDefaultChannelGroup' }]
  };
  const res = runReportForProperty_(propertyId, req);

  let organicSessions = 0, referralSessions = 0, directSessions = 0, organicBounce = 0;
  (res.rows || []).forEach(function(row) {
    const ch = safeDim_(row, 0);
    const sessions = toNumber_(safeMet_(row, 0));
    const br       = toNumber_(safeMet_(row, 1));
    if (/^organic search$/i.test(ch)) { organicSessions = sessions; organicBounce = br; }
    else if (/^referral$/i.test(ch))  { referralSessions = sessions; }
    else if (/^direct$/i.test(ch))    { directSessions = sessions; }
  });

  return {
    organicSessions: organicSessions,
    referralSessions: referralSessions,
    directSessions: directSessions,
    organicBounceRate: normalizePercentNumber_(organicBounce)
  };
}

function fetchKeyEventsForChannel_(propertyId, dateStr, events, channelName) {
  const cleanEvents = uniq_((events || []).filter(Boolean));
  if (!cleanEvents.length) return { total: 0, byEvent: {} };

  const req = {
    dateRanges: [{ startDate: dateStr, endDate: dateStr }],
    metrics: [{ name: 'keyEvents' }],
    dimensions: [{ name: 'eventName' }, { name: 'defaultChannelGroup' }],
    dimensionFilter: {
      andGroup: { expressions: [
        { filter: { fieldName: 'eventName', inListFilter: { values: cleanEvents, caseSensitive: false } } },
        { filter: { fieldName: 'defaultChannelGroup', stringFilter: { matchType: 'EXACT', value: String(channelName), caseSensitive: false } } }
      ] }
    },
    metricAggregations: ['TOTAL']
  };

  const res = runReportForProperty_(propertyId, req);

  const byEvent = {};
  (res.rows || []).forEach(function(row) {
    const ev = safeDim_(row, 0);
    const count = toNumber_(safeMet_(row, 0));
    if (ev) byEvent[ev] = (byEvent[ev] || 0) + count;
  });

  let total = 0;
  if (res.totals && res.totals.length && res.totals[0].metricValues && res.totals[0].metricValues.length) {
    total = toNumber_(res.totals[0].metricValues[0].value);
  } else {
    total = Object.values(byEvent).reduce(function(a,b){ return a + b; }, 0);
  }

  return { total: total, byEvent: byEvent };
}


/**
 * Fetch key events grouped by GA4 "defaultChannelGroup" (matches Advertising → Planning → All channels).
 * Returns an object keyed by channel group name, each value: { total:number, byEvent:{[normalizedEventName]:number} }.
 */
function expandEventNamesForFilter_(events) {
  const raw = (events || []).map(function(e){ return (e == null ? '' : String(e)).trim(); }).filter(Boolean);
  const out = [];
  raw.forEach(function(name){
    out.push(name);
    // Common variants: whitespace -> underscore, and normalized lower_snake
    out.push(name.replace(/\s+/g, '_'));
    out.push(normalizeEventNameForGA4_(name));
    out.push(String(name).toLowerCase());
  });

  // De-dupe case-insensitively
  const seen = {};
  const uniq = [];
  out.forEach(function(v){
    const k = String(v).toLowerCase();
    if (!seen[k]) { seen[k] = true; uniq.push(v); }
  });
  return uniq;
}

function fetchKeyEventsByChannelGroup_(propertyId, dateStr, events) {
  // IMPORTANT: do NOT normalize away spaces here; allow users to type labels like "Phone Call".
  // We expand the filter list to include both raw and normalized variants.
  const filterValues = expandEventNamesForFilter_(events);
  if (!filterValues.length) return {};

  const req = {
    dateRanges: [{ startDate: dateStr, endDate: dateStr }],
    metrics: [{ name: 'keyEvents' }],
    dimensions: [{ name: 'eventName' }, { name: 'defaultChannelGroup' }],
    dimensionFilter: {
      filter: { fieldName: 'eventName', inListFilter: { values: filterValues, caseSensitive: false } }
    }
  };

  const res = runReportForProperty_(propertyId, req);

  const out = {};
  (res.rows || []).forEach(function(row) {
    const evRaw = safeDim_(row, 0);
    const ch    = safeDim_(row, 1);
    const count = toNumber_(safeMet_(row, 0));
    if (!ch) return;

    // Normalize to our internal key format (lower_snake)
    const ev = normalizeEventNameForGA4_(evRaw);
    if (!out[ch]) out[ch] = { total: 0, byEvent: {} };
    out[ch].total += count;
    if (ev) out[ch].byEvent[ev] = (out[ch].byEvent[ev] || 0) + count;
  });

  return out;
}


/**
 * Range version of fetchKeyEventsByChannelGroup_ (startDateStr → endDateStr inclusive).
 */
function fetchKeyEventsByChannelGroupRange_(propertyId, startDateStr, endDateStr, events) {
  const cleanEvents = uniq_((events || []).map(normalizeEventNameForGA4_).filter(Boolean));
  if (!cleanEvents.length) return {};

  const req = {
    dateRanges: [{ startDate: startDateStr, endDate: endDateStr }],
    metrics: [{ name: 'keyEvents' }],
    dimensions: [{ name: 'eventName' }, { name: 'defaultChannelGroup' }],
    dimensionFilter: {
      filter: { fieldName: 'eventName', inListFilter: { values: cleanEvents, caseSensitive: false } }
    }
  };

  const res = runReportForProperty_(propertyId, req);

  const out = {};
  (res.rows || []).forEach(function(row) {
    const evRaw = safeDim_(row, 0);
    const ch    = safeDim_(row, 1);
    const count = toNumber_(safeMet_(row, 0));
    if (!ch) return;

    const ev = normalizeEventNameForGA4_(evRaw);
    if (!out[ch]) out[ch] = { total: 0, byEvent: {} };
    out[ch].total += count;
    if (ev) out[ch].byEvent[ev] = (out[ch].byEvent[ev] || 0) + count;
  });

  return out;
}

/**************** Range-level GA4 queries (Aggregate) ****************/
function fetchSessionsAndBounceRange_(propertyId, startDateStr, endDateStr) {
  const req = {
    dateRanges: [{ startDate: startDateStr, endDate: endDateStr }],
    metrics: [{ name: 'sessions' }, { name: 'bounceRate' }],
    dimensions: [{ name: 'sessionDefaultChannelGroup' }]
  };
  const res = runReportForProperty_(propertyId, req);

  let organicSessions = 0, referralSessions = 0, directSessions = 0, organicBounce = 0;
  (res.rows || []).forEach(function(row) {
    const ch = safeDim_(row, 0);
    const sessions = toNumber_(safeMet_(row, 0));
    const br       = toNumber_(safeMet_(row, 1));
    if (/^organic search$/i.test(ch)) { organicSessions = sessions; organicBounce = br; }
    else if (/^referral$/i.test(ch))  { referralSessions = sessions; }
    else if (/^direct$/i.test(ch))    { directSessions = sessions; }
  });

  return {
    organicSessions: organicSessions,
    referralSessions: referralSessions,
    directSessions: directSessions,
    organicBounceRate: normalizePercentNumber_(organicBounce)
  };
}

function fetchKeyEventsForChannelRange_(propertyId, startDateStr, endDateStr, events, channelName) {
  const cleanEvents = uniq_((events || []).filter(Boolean));
  if (!cleanEvents.length) return { total: 0, byEvent: {} };

  const req = {
    dateRanges: [{ startDate: startDateStr, endDate: endDateStr }],
    metrics: [{ name: 'keyEvents' }],
    dimensions: [{ name: 'eventName' }, { name: 'defaultChannelGroup' }],
    dimensionFilter: {
      andGroup: { expressions: [
        { filter: { fieldName: 'eventName', inListFilter: { values: cleanEvents, caseSensitive: false } } },
        { filter: { fieldName: 'defaultChannelGroup', stringFilter: { matchType: 'EXACT', value: String(channelName), caseSensitive: false } } }
      ] }
    },
    metricAggregations: ['TOTAL']
  };

  const res = runReportForProperty_(propertyId, req);
  const byEvent = {};
  (res.rows || []).forEach(function(row) {
    const ev = safeDim_(row, 0);
    const count = toNumber_(safeMet_(row, 0));
    if (ev) byEvent[ev] = (byEvent[ev] || 0) + count;
  });

  let total = 0;
  if (res.totals && res.totals.length && res.totals[0].metricValues && res.totals[0].metricValues.length) {
    total = toNumber_(res.totals[0].metricValues[0].value);
  } else {
    total = Object.values(byEvent).reduce(function(a,b){ return a + b; }, 0);
  }
  return { total: total, byEvent: byEvent };
}

/***************************** GMCX (ORGANIC) — namespaced *****************************/
function GMCX_fetchDailyMetrics_(merchantId, dateStr) {
  const query = [
    "SELECT segments.date, metrics.clicks, metrics.impressions, metrics.ctr",
    "FROM MerchantPerformanceView",
    "WHERE segments.date BETWEEN '" + dateStr + "' AND '" + dateStr + "'",
    "  AND segments.program IN ('FREE_PRODUCT_LISTING')",
    "ORDER BY segments.date ASC"
  ].join(' ');
  const rows = GMCX_reportsSearch_(merchantId, query);
  const byDate = GMCX_mapByDate_(rows);
  const v = byDate[dateStr] || { clicks: 0, impressions: 0, ctr: 0 };
  return v;
}

function GMCX_fetchRangeMetrics_(merchantId, startDateStr, endDateStr) {
  const query = [
    "SELECT segments.date, metrics.clicks, metrics.impressions, metrics.ctr",
    "FROM MerchantPerformanceView",
    "WHERE segments.date BETWEEN '" + startDateStr + "' AND '" + endDateStr + "'",
    "  AND segments.program IN ('FREE_PRODUCT_LISTING')",
    "ORDER BY segments.date ASC"
  ].join(' ');
  const rows = GMCX_reportsSearch_(merchantId, query);
  let clicks = 0, imps = 0;
  (rows || []).forEach(function(r) {
    const m = r.metrics || {};
    clicks += toNumber_(m.clicks);
    imps   += toNumber_(m.impressions);
  });
  const ctr = imps ? (clicks / imps) : 0;
  return { clicks: clicks, impressions: imps, ctr: ctr };
}

function GMCX_reportsSearch_(merchantId, query) {
  const token = ScriptApp.getOAuthToken();
  if (!/^\d+$/.test(merchantId)) throw new Error('Invalid Merchant ID (digits only).');

  const url = 'https://shoppingcontent.googleapis.com/content/v2.1/' + merchantId + '/reports/search';
  const doFetch = function(pageToken) {
    const body = { query: query, pageSize: 1000 };
    if (pageToken) body.pageToken = pageToken;
    return UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true,
      payload: JSON.stringify(body)
    });
  };

  let allRows = [], pageToken = '', attempts = 0;
  do {
    const res = GMCX_withRetries_(function(){ return doFetch(pageToken); });
    const code = res.getResponseCode();
    if (code < 200 || code >= 300) throw new Error('Content API reports.search ' + code + ': ' + res.getContentText());
    const data = JSON.parse(res.getContentText()) || {};
    (data.results || []).forEach(function(r){ allRows.push(r); });
    pageToken = data.nextPageToken || '';
    attempts++;
  } while (pageToken && attempts < 40);

  return allRows;
}

function GMCX_withRetries_(fn) {
  let attempt = 0;
  while (true) {
    try { return fn(); }
    catch (e) {
      attempt++;
      const msg = String((e && e.message) || e || '');
      const code = (e && e._httpCode) || 0;
      const retryable = (code === 429) || (code >= 500) || /quota|rate|timeout|internal|unavailable/i.test(msg);
      if (!retryable || attempt >= GMCX.MAX_RETRIES) throw e;
      const sleep = Math.floor(GMCX.BASE_SLEEP_MS * Math.pow(2, attempt - 1) + Math.random() * 220);
      Utilities.sleep(sleep);
    }
  }
}

function GMCX_mapByDate_(rows) {
  const out = {};
  for (let i=0; i<(rows||[]).length; i++) {
    const r = rows[i] || {};
    const seg = r.segments || r.segment || {};
    const dt  = seg.date || {};
    const ds  = GMCX_ymdFromParts_(dt.year, dt.month, dt.day);
    const m   = r.metrics || {};
    const clicks = toNumber_(m.clicks);
    const imps   = toNumber_(m.impressions);
    const ctr    = imps ? (clicks / imps) : 0;

    if (!out[ds]) out[ds] = { clicks: 0, impressions: 0, ctr: 0 };
    out[ds].clicks      += clicks;
    out[ds].impressions += imps;
    out[ds].ctr          = out[ds].impressions ? (out[ds].clicks / out[ds].impressions) : 0;
  }
  return out;
}

function GMCX_ymdFromParts_(y, m, d) {
  function pad(n){ return (n<10? '0':'') + n; }
  if (!y || !m || !d) return '';
  return String(y) + '-' + pad(m) + '-' + pad(d);
}

/************************ SHEET HELPERS ************************/
function getOrCreateMultiSheet_(ss) {
  const HEADER = [
    'Date','Account',
    'Organic Sessions','Direct Sessions','Referral Sessions',
    'Call Leads (Organic)','Form Leads (Organic)','Total Leads (Organic)',
    'Organic Shopping Leads (Total)',
    'Direct Leads (Total)','Referral Leads (Total)',
    'Conversion Rate (Organic)','Bounce Rate (Organic)',
    'Property ID',
    'GMC Clicks (Organic)','GMC Impressions (Organic)','GMC CTR (Organic)',
    'CallRail Calls (Organic / Custom Sources)'
  ];
  let sh = ss.getSheetByName(MULTI_SHEET_NAME);
  if (!sh) sh = ss.insertSheet(MULTI_SHEET_NAME);
  sh.getRange(1, 1, 1, HEADER.length).setValues([HEADER]);
  sh.setFrozenRows(1);
  return sh;
}

function getOrCreateErrorSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(ERR_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(ERR_SHEET_NAME);
    sh.appendRow(['Timestamp', 'Date', 'Account', 'Property ID / Merchant ID', 'Step', 'Error']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function getOrCreateRangeSheet_(ss) {
  const HEADER = [
    'Start Date','End Date','Account',
    'Organic Sessions','Direct Sessions','Referral Sessions',
    'Call Leads (Organic)','Form Leads (Organic)','Total Leads (Organic)',
    'Organic Shopping Leads (Total)',
    'Direct Leads (Total)','Referral Leads (Total)',
    'Conversion Rate (Organic)','Bounce Rate (Organic)',
    'Property ID',
    'GMC Clicks (Organic)','GMC Impressions (Organic)','GMC CTR (Organic)',
    'CallRail Calls (Organic / Custom Sources)'
  ];
  let sh = ss.getSheetByName(RANGE_SHEET_NAME);
  if (!sh) sh = ss.insertSheet(RANGE_SHEET_NAME);
  sh.getRange(1, 1, 1, HEADER.length).setValues([HEADER]);
  sh.setFrozenRows(1);
  return sh;
}

function fixHeadersNow_() {
  const ss = SpreadsheetApp.getActive();
  if (WRITE_DAILY_FACT_SHEET) {
    const multi = getOrCreateMultiSheet_(ss);
    setNiceFormatsMulti_(multi);
  }
  const range = getOrCreateRangeSheet_(ss);
  setNiceFormatsRange_(range);
  SpreadsheetApp.getUi().alert('Headers updated for Daily + Range sheets.');
}

function appendError_(dateStr, accountLabel, id, step, err) {
  const sh = getOrCreateErrorSheet_();
  const user = Session.getEffectiveUser().getEmail() || '';
  const taggedStep = (step || '') + (user ? ' [user: ' + user + ']' : '');
  sh.appendRow([
    new Date(),
    dateStr,
    accountLabel || '',
    id || '',
    taggedStep,
    (err && err.stack) ? String(err.stack) : String(err)
  ]);
}

function buildExistingMultiIndex_(sheet) {
  // Returns a map: "YYYY-MM-DD||Account" -> rowNumber (1-indexed in sheet)
  const map = new Map();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return map;
  const data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  data.forEach(function(r, i) {
    const d = (r[0] || '').toString().substring(0,10);
    const a = (r[1] || '').toString().trim();
    if (d && a) map.set(d + '||' + a, i + 2); // row number in sheet
  });
  return map;
}
function buildExistingRangeIndex_(sheet) {
  // Returns a map: "start|end||Account" -> rowNumber (1-indexed in sheet)
  const map = new Map();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return map;
  const data = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
  data.forEach(function(r, i) {
    const s = (r[0] || '').toString().substring(0,10);
    const e = (r[1] || '').toString().substring(0,10);
    const a = (r[2] || '').toString().trim();
    if (s && e && a) map.set(s + '|' + e + '||' + a, i + 2);
  });
  return map;
}

function setNiceFormatsMulti_(sheet) {
  sheet.getRange(1, 1, 1, 18).setFontWeight('bold');
  sheet.setFrozenRows(1);

  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    sheet.getRange(2, 12, lastRow - 1, 1).setNumberFormat('0.00%');

    const brRange = sheet.getRange(2, 13, lastRow - 1, 1);
    const brRaw = brRange.getValues().map(function(row){ return [normalizePercentNumber_(row[0])]; });
    brRange.setValues(brRaw);
    sheet.getRange(2, 13, lastRow - 1, 1).setNumberFormat('0.00%');

    const ctrRange = sheet.getRange(2, 17, lastRow - 1, 1);
    const ctrRaw = ctrRange.getValues().map(function(row){ return [normalizePercentNumber_(row[0])]; });
    ctrRange.setValues(ctrRaw);
    sheet.getRange(2, 17, lastRow - 1, 1).setNumberFormat('0.00%');

    sheet.autoResizeColumns(1, 18);
  }
}

function setNiceFormatsRange_(sheet) {
  sheet.getRange(1, 1, 1, 19).setFontWeight('bold');
  sheet.setFrozenRows(1);
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    sheet.getRange(2, 13, lastRow - 1, 1).setNumberFormat('0.00%');

    const brRange = sheet.getRange(2, 14, lastRow - 1, 1);
    const raw = brRange.getValues().map(function(row){ return [normalizePercentNumber_(row[0])]; });
    brRange.setValues(raw);
    sheet.getRange(2, 14, lastRow - 1, 1).setNumberFormat('0.00%');

    const ctrRange = sheet.getRange(2, 18, lastRow - 1, 1);
    const ctrRaw = ctrRange.getValues().map(function(row){ return [normalizePercentNumber_(row[0])]; });
    ctrRange.setValues(ctrRaw);
    sheet.getRange(2, 18, lastRow - 1, 1).setNumberFormat('0.00%');

    sheet.autoResizeColumns(1, 19);
  }
}

/*************** MONTHLY SHEET HELPERS ***************/
function normalizeMonthlySheetNameValue_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
    return Utilities.formatDate(v, tz, 'MMMM yyyy');
  }
  return String(v).trim();
}

function getMonthlySheetNameFromDate_(dateStr) {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const d = new Date(dateStr + 'T00:00:00');
  return Utilities.formatDate(d, tz, 'MMMM yyyy');
}

function getOrCreateMonthlySheet_(ss, sheetName) {
  sheetName = String(sheetName).trim();
  if (!sheetName) throw new Error('Monthly sheet name is empty.');

  let sh = ss.getSheetByName(sheetName);
  if (sh) return sh;

  const template = ss.getSheetByName(MONTHLY_TEMPLATE_SHEET_NAME);
  if (!template) {
    throw new Error(
      'Monthly sheet "' + sheetName + '" not found, and template "' +
      MONTHLY_TEMPLATE_SHEET_NAME + '" does not exist.'
    );
  }

  const copy = template.copyTo(ss);
  copy.setName(sheetName);
  return copy;
}

// --- NEW: parse "December 12" → Date object using year/month from dateStr
function parseMonthDayLabelToDate_(label, yearFromDateStr) {
  const s = String(label || '').trim();
  const m1 = s.match(/^([A-Za-z]+)\s+(\d{1,2})$/);
  if (!m1) return null;

  const monthName = m1[1].toLowerCase();
  const day = Number(m1[2]);

  const monthMap = {
    january:1, february:2, march:3, april:4, may:5, june:6,
    july:7, august:8, september:9, october:10, november:11, december:12
  };
  const monthNum = monthMap[monthName];
  if (!monthNum || !day) return null;

  return new Date(Date.UTC(Number(yearFromDateStr), monthNum - 1, day));
}

/********************** DATE COLUMN (MONTHLY SHEET) — FIX v2 **********************
 * Works when sheet headers are:
 *  - real Dates formatted as "December 12"
 *  - OR plain text like "December 12"
 *
 * Behavior:
 *  - If the date column exists but is in the WRONG place (e.g. created at G/H/I),
 *    it will MOVE that column to the correct position (so Dec12 shifts right).
 *  - If it doesn’t exist, it INSERTS at the correct position (not append).
 *******************************************************************************/

function getDailyColumnIndex_(sheet, dateStr) {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const targetDate = _midnightLocal_(new Date(dateStr + "T00:00:00"));
  const targetKey  = _ymdKey_(targetDate, tz);

  // Find the header row that contains the "December 12" style dates
  const headerRow = _findDateHeaderRow_(sheet, targetDate, tz);

  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) throw new Error('Sheet has no columns.');

  const headers = sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0];

  // Build list of existing date columns
  const dateCols = [];
  let existingCol = null;

  for (let c = 0; c < headers.length; c++) {
    const info = _headerToDateInfo_(headers[c], targetDate, tz);
    if (!info) continue;

    dateCols.push({ col: c + 1, key: info.key });
    if (info.key === targetKey) existingCol = c + 1;
  }

  // If no date columns exist yet -> append a new column and set header as Date
  if (!dateCols.length) {
    sheet.insertColumnAfter(lastCol); // append
    const newCol = lastCol + 1;
    sheet.getRange(headerRow, newCol).setValue(targetDate).setNumberFormat("mmmm d");
    return newCol;
  }

  // Determine whether the sheet is DESC (newest -> oldest) or ASC
  dateCols.sort((a, b) => a.col - b.col);
  const order = (dateCols.length >= 2 && dateCols[0].key < dateCols[1].key) ? "ASC" : "DESC";

  // Compute where this date SHOULD be (as if it didn't exist)
  const dateColsNoTarget = dateCols.filter(dc => dc.key !== targetKey);
  const desiredCol = _computeDesiredCol_(sheet, headerRow, dateColsNoTarget, targetKey, order);

  // If column already exists but at wrong location -> MOVE it to desiredCol
  if (existingCol && existingCol !== desiredCol) {
    _moveSingleColumn_(sheet, existingCol, desiredCol);
    // After moving, the column will now be at desiredCol
    sheet.getRange(headerRow, desiredCol).setValue(targetDate).setNumberFormat("mmmm d");
    return desiredCol;
  }

  // If column doesn't exist -> INSERT it at desiredCol
  if (!existingCol) {
    const currentLast = sheet.getLastColumn();
    if (desiredCol <= currentLast) {
      sheet.insertColumnBefore(desiredCol); // shifts right :contentReference[oaicite:1]{index=1}
      _copyFormatFromNeighbor_(sheet, headerRow, desiredCol);
      sheet.getRange(headerRow, desiredCol).setValue(targetDate).setNumberFormat("mmmm d");
      return desiredCol;
    } else {
      sheet.insertColumnAfter(currentLast);
      const newCol = currentLast + 1;
      sheet.getRange(headerRow, newCol).setValue(targetDate).setNumberFormat("mmmm d");
      return newCol;
    }
  }

  // Exists and is already in the right place
  sheet.getRange(headerRow, existingCol).setValue(targetDate).setNumberFormat("mmmm d");
  return existingCol;
}

/** Finds the row (within top 15 rows) that contains the most date-like headers. */
function _findDateHeaderRow_(sheet, targetDate, tz) {
  const maxScanRows = Math.min(15, Math.max(1, sheet.getLastRow()));
  const lastCol = sheet.getLastColumn();
  let bestRow = 1, bestCount = 0;

  for (let r = 1; r <= maxScanRows; r++) {
    const rowVals = sheet.getRange(r, 1, 1, lastCol).getValues()[0];
    let count = 0;
    for (let c = 0; c < rowVals.length; c++) {
      if (_headerToDateInfo_(rowVals[c], targetDate, tz)) count++;
    }
    if (count > bestCount) {
      bestCount = count;
      bestRow = r;
    }
  }
  return bestRow; // even if low, this is safest
}

/** Turns a header cell into a normalized date-key (yyyy-MM-dd) if possible. */
function _headerToDateInfo_(cellVal, targetDate, tz) {
  if (cellVal instanceof Date && !isNaN(cellVal.getTime())) {
    const d = _midnightLocal_(cellVal);
    return { key: _ymdKey_(d, tz), date: d };
  }

  const s = String(cellVal || "").trim();
  if (!s) return null;

  // Supports "December 12" or "Dec 12" or "12 Dec"
  const md1 = s.match(/^([A-Za-z]+)\s+(\d{1,2})$/);
  const md2 = s.match(/^(\d{1,2})\s+([A-Za-z]+)$/);
  let monthName = "", day = 0;

  if (md1) { monthName = md1[1]; day = Number(md1[2]); }
  else if (md2) { day = Number(md2[1]); monthName = md2[2]; }
  else return null;

  const month = _monthToNumber_(monthName);
  if (!month || !day) return null;

  const year = targetDate.getFullYear();
  const d = _midnightLocal_(new Date(year, month - 1, day));
  return { key: _ymdKey_(d, tz), date: d };
}

function _monthToNumber_(name) {
  const k = String(name || "").toLowerCase();
  const map = {
    jan:1,january:1,feb:2,february:2,mar:3,march:3,apr:4,april:4,may:5,
    jun:6,june:6,jul:7,july:7,aug:8,august:8,sep:9,september:9,oct:10,october:10,
    nov:11,november:11,dec:12,december:12
  };
  return map[k] || 0;
}

function _ymdKey_(d, tz) {
  return Utilities.formatDate(d, tz, "yyyy-MM-dd");
}

function _midnightLocal_(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

/** Compute desired insertion column based on existing date columns + order. */
function _computeDesiredCol_(sheet, headerRow, dateColsNoTarget, targetKey, order) {
  // No other date cols -> the first date column should be where that first existing date col is
  if (!dateColsNoTarget.length) return (sheet.getLastColumn() + 1);

  dateColsNoTarget.sort((a, b) => a.col - b.col);

  if (order === "DESC") {
    for (let i = 0; i < dateColsNoTarget.length; i++) {
      if (targetKey > dateColsNoTarget[i].key) return dateColsNoTarget[i].col;
    }
    return dateColsNoTarget[dateColsNoTarget.length - 1].col + 1;
  } else {
    for (let i = 0; i < dateColsNoTarget.length; i++) {
      if (targetKey < dateColsNoTarget[i].key) return dateColsNoTarget[i].col;
    }
    return dateColsNoTarget[dateColsNoTarget.length - 1].col + 1;
  }
}

/** Move a single column safely (copy -> delete) so destination becomes exact. */
function _moveSingleColumn_(sheet, fromCol, toCol) {
  const maxRows = sheet.getMaxRows();

  if (fromCol === toCol) return;

  if (fromCol > toCol) {
    // Insert before destination, source shifts right by +1
    sheet.insertColumnBefore(toCol);
    const shiftedFrom = fromCol + 1;
    sheet.getRange(1, shiftedFrom, maxRows, 1).copyTo(sheet.getRange(1, toCol, maxRows, 1), { contentsOnly: false });
    sheet.deleteColumn(shiftedFrom);
  } else {
    // fromCol < toCol
    // Insert before (toCol + 1), then copy, then delete original -> copied ends up at toCol
    sheet.insertColumnBefore(toCol + 1);
    const dest = toCol + 1;
    sheet.getRange(1, fromCol, maxRows, 1).copyTo(sheet.getRange(1, dest, maxRows, 1), { contentsOnly: false });
    sheet.deleteColumn(fromCol);
  }
}

/** Try to keep formatting consistent by copying from neighbor date column. */
function _copyFormatFromNeighbor_(sheet, headerRow, newCol) {
  try {
    const lastCol = sheet.getLastColumn();
    // copy from right neighbor if exists, else left
    if (newCol + 1 <= lastCol) {
      sheet.getRange(1, newCol + 1).copyTo(sheet.getRange(1, newCol), { formatOnly: true });
    } else if (newCol - 1 >= 1) {
      sheet.getRange(1, newCol - 1).copyTo(sheet.getRange(1, newCol), { formatOnly: true });
    }
  } catch (e) {}
}


function buildProjectAnchorMap_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};

  const values = sheet.getRange(2, 1, lastRow - 1, 3).getValues(); // POC, Project, Metrics
  const map = {};

  for (let i = 0; i < values.length; i++) {
    const proj   = String(values[i][1] || '').trim();
    const metric = String(values[i][2] || '').trim();
    if (!proj) continue;
    if (!metric || metric.toLowerCase() !== 'organic traffic') continue;

    map[proj] = 2 + i;
  }
  return map;
}

function writeMetricsForAccountToMonthly_(sheet, baseRow, col, metricsByName) {
  const blockHeight = 25;
  const metricsColValues = sheet.getRange(baseRow, 3, blockHeight, 1).getValues();

  for (let i = 0; i < metricsColValues.length; i++) {
    const metricName = String(metricsColValues[i][0] || '').trim();
    if (!metricName) break;

    if (Object.prototype.hasOwnProperty.call(metricsByName, metricName)) {
      sheet.getRange(baseRow + i, col).setValue(metricsByName[metricName]);
    }
  }
}

/*************** ACCOUNTS (header mapping; GA4 + optional GMC + CallRail + Monthly) ***************/
function ensureAccountsSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(ACCOUNTS_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(ACCOUNTS_SHEET_NAME);
    sh.appendRow([
      'Enabled','Label','Property_ID','Call_Event_Name','Form_Event_Names','GMC_Merchant_ID','Notes',
      'CR_API_Key','CR_Account_IDs','CR_Company_IDs','CR_Sources',
      'Monthly_Sheet_Name','Monthly_Project_Key'
    ]);
    return;
  }

  const header = sh.getRange(1,1,1, sh.getLastColumn()).getValues()[0].map(function(v){ return String(v || '').trim(); });
  const need = [
    'CR_API_Key','CR_Account_IDs','CR_Company_IDs','CR_Sources',
    'Monthly_Sheet_Name','Monthly_Project_Key'
  ];
  const lower = header.map(function(h){ return h.toLowerCase(); });
  need.forEach(function(col){
    if (lower.indexOf(col.toLowerCase()) < 0) {
      sh.getRange(1, sh.getLastColumn()+1).setValue(col);
    }
  });
  sh.autoResizeColumns(1, sh.getLastColumn());
}

function _mapAccountsHeader_(sh) {
  const top = sh.getRange(1,1,1, sh.getLastColumn()).getValues()[0]
    .map(function(v){ return (v||'').toString().trim().toLowerCase(); });
  const find = function(name) {
    const idx = top.indexOf(String(name || '').toLowerCase());
    return idx >= 0 ? idx : -1;
  };
  const findAny = function(names) {
    for (var i = 0; i < names.length; i++) {
      const idx = find(names[i]);
      if (idx >= 0) return idx;
    }
    return -1;
  };

  return {
    enabled: find('enabled'),
    label: find('label'),
    propertyId: (function(){
      const a = find('property_id');
      if (a >= 0) return a;
      const b = find('ga4_property_id');
      return b;
    })(),
    callEvent: find('call_event_name'),
    formEvents: find('form_event_names'),
    gmcMerchantId: find('gmc_merchant_id'),
    notes: find('notes'),
    crApiKey:      findAny(['cr_api_key','callrail_api_key']),
    crAccountIds:  findAny(['cr_account_ids','callrail_account_ids']),
    crCompanyIds:  findAny(['cr_company_ids','callrail_company_ids']),
    crSources:     findAny(['cr_sources','cr source','cr sources','cr source filter','cr_source','cr_source_filter','callrail_sources','callrail source','callrail_source']),
    monthlySheetName:  findAny(['monthly_sheet_name','sheet_name','monthly_sheet']),
    monthlyProjectKey: findAny(['monthly_project_key','project_key','monthly_project'])
  };
}

function loadAccounts_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(ACCOUNTS_SHEET_NAME);
  if (!sh) return [];
  const last = sh.getLastRow();
  if (last < 2) return [];

  const map = _mapAccountsHeader_(sh);
  if (map.enabled < 0 || map.label < 0 || map.propertyId < 0) return [];

  const width = sh.getLastColumn();
  const rows = sh.getRange(2, 1, last - 1, width).getValues();
  const out = [];

  rows.forEach(function(r) {
    const enabled   = parseBool_(r[map.enabled], false);
    let   label     = (r[map.label] || '').toString().trim();
    const property  = normalizePropertyId_((r[map.propertyId] || '').toString().trim());
    if (!label) label = property || '(missing property)';
    // Call event(s): allow single OR multiple (comma/newline/semicolon)
    const callEventsArr = (map.callEvent >= 0 ? parseEventList_((r[map.callEvent] || '')) : []);
    const callEvents = uniq_(callEventsArr.map(function(s){ return String(s).trim(); }).filter(Boolean));
    const callEv = callEvents[0] || ''; // backward-compatible (first call event)

    const formArr   = (map.formEvents  >= 0 ? parseEventList_((r[map.formEvents] || ''))    : []);
    const gmcId     = (map.gmcMerchantId >= 0 ? (r[map.gmcMerchantId] || '').toString().replace(/\D/g,'') : '');

    const crApiKey      = (map.crApiKey     >= 0 ? (r[map.crApiKey]     || '').toString().trim() : '');
    const crAccountIds  = (map.crAccountIds >= 0 ? parseEventList_((r[map.crAccountIds] || '')) : []);
    const crCompanyText = (map.crCompanyIds >= 0 ? (r[map.crCompanyIds] || '').toString() : '');
    const crSourcesArr  = (map.crSources    >= 0 ? parseEventList_((r[map.crSources] || '')) : [])
                            .map(function(s){ return String(s).trim(); }).filter(Boolean);

    const monthlySheetName  = (map.monthlySheetName  >= 0 ? normalizeMonthlySheetNameValue_(r[map.monthlySheetName])  : '');
    const monthlyProjectKey = (map.monthlyProjectKey >= 0 ? (r[map.monthlyProjectKey] || '').toString().trim() : '');

    const ok = enabled && /^\d+$/.test(property);
    if (ok) {
      out.push({
        enabled: true,
        label: label,
        propertyId: property,
        callEvent: callEv,
        callEvents: callEvents,
        formEvents: formArr,
        gmcMerchantId: gmcId,
        crApiKey: crApiKey,
        crAccountIds: crAccountIds.map(function(s){ return s.replace(/\D/g, ''); }).filter(Boolean),
        crCompanyIds: crCompanyText,
        crSources: crSourcesArr,
        monthlySheetName: monthlySheetName,
        monthlyProjectKey: monthlyProjectKey
      });
    }
  });
  return out;
}

/*********************** ADMIN / DIAGNOSTICS / TRIGGERS / CALLRAIL / UTILS ***********************/
/* (UNCHANGED from your working version — keeping full compile-safe script) */

function _annotateAccountsNote_(label, propertyId, msg) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(ACCOUNTS_SHEET_NAME);
  if (!sh) return;
  const last = sh.getLastRow();
  if (last < 2) return;

  const header = sh.getRange(1,1,1, sh.getLastColumn()).getValues()[0].map(function(v){ return (v||'').toString(); });
  const notesIdx = header.map(function(h){ return h.toLowerCase().trim(); }).indexOf('notes');
  const labels = sh.getRange(2, 2, last - 1, 1).getValues();
  const pids   = sh.getRange(2, 3, last - 1, 1).getValues();

  for (let i = 0; i < labels.length; i++) {
    const l = (labels[i][0] || '').toString().trim();
    const p = (pids[i][0] || '').toString().trim();
    if (l === label && normalizePropertyId_(p) === normalizePropertyId_(propertyId)) {
      const col = (notesIdx >= 0 ? notesIdx + 1 : sh.getLastColumn());
      sh.getRange(2 + i, col).setValue('NOTE: ' + msg);
      break;
    }
  }
}

function listMyGA4Properties_() {
  const base = 'https://analyticsadmin.googleapis.com/v1beta/accountSummaries?pageSize=200';
  const token = ScriptApp.getOAuthToken();
  const out = []; let pageToken = '';
  do {
    const url = base + (pageToken ? '&pageToken=' + encodeURIComponent(pageToken) : '');
    const res = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
    const code = res.getResponseCode();
    if (code < 200 || code >= 300) throw new Error('Admin API accountSummaries failed: ' + code + ' ' + res.getContentText());
    const data = JSON.parse(res.getContentText());
    (data.accountSummaries || []).forEach(function(acc) {
      (acc.propertySummaries || []).forEach(function(p) {
        out.push([acc.account, acc.displayName, p.property, p.displayName, normalizePropertyId_(p.property)]);
      });
    });
    pageToken = data.nextPageToken || '';
  } while (pageToken);

  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(GA4_INV_SHEET_NAME) || ss.insertSheet(GA4_INV_SHEET_NAME);
  sh.clear();
  sh.appendRow(['Account Resource', 'Account Name', 'Property Resource', 'Property Name', 'Property ID']);
  if (out.length) sh.getRange(2, 1, out.length, 5).setValues(out);
  sh.setFrozenRows(1);
  SpreadsheetApp.getUi().alert('Listed ' + out.length + ' properties visible to your user.');
}

function adminPropertyExistsForUser_(propertyId) {
  propertyId = normalizePropertyId_(propertyId);
  const url = 'https://analyticsadmin.googleapis.com/v1beta/properties/' + propertyId;
  const res = UrlFetchApp.fetch(url, { method: 'get', headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  const code = res.getResponseCode();
  if (code >= 200 && code < 300) return { exists: true, code: code, body: res.getContentText() };
  return { exists: false, code: code, body: res.getContentText() };
}

function testAccountsConfig_() {
  ensureAccountsSheet_();
  const accounts = loadAccounts_();
  if (!accounts.length) {
    SpreadsheetApp.getUi().alert('No enabled accounts found. Check the "Enabled" and "Property_ID" columns.');
    return;
  }
  const sample = accounts.slice(0, 10).map(function(a){
    return a.label + ' → ' + a.propertyId + (a.gmcMerchantId ? ' | GMC:' + a.gmcMerchantId : '');
  }).join('\n');
  SpreadsheetApp.getUi().alert('Found ' + accounts.length + ' enabled account(s).\n\nFirst few:\n' + sample);
}

function diagnoseAccountsDeep_() {
  ensureAccountsSheet_();
  const accounts = loadAccounts_();
  if (!accounts.length) {
    SpreadsheetApp.getUi().alert('No enabled accounts to diagnose.');
    return;
  }
  let ok = 0, bad = 0;
  accounts.forEach(function(ac){
    try {
      const res = adminPropertyExistsForUser_(ac.propertyId);
      if (res.exists) ok++;
      else {
        bad++;
        const who = (Session.getEffectiveUser().getEmail() || '(unknown user)');
        const hint = (res.code === 403)
          ? 'Property exists but this user has no access: ' + who + '. Add Viewer/Analyst at GA4 Property.'
          : (res.code === 404)
            ? 'Not found for this user. Ensure GA4 Property ID (digits only) and grant access to ' + who + '.'
            : ('Admin API code ' + res.code);
        _annotateAccountsNote_(ac.label, ac.propertyId, hint);
      }
    } catch (e) {
      bad++;
      _annotateAccountsNote_(ac.label, ac.propertyId, 'Admin check failed: ' + e);
    }
  });
  SpreadsheetApp.getUi().alert('Diagnostics complete.\nOK: ' + ok + '\nIssues: ' + bad + '\nSee "Accounts" → Notes column.');
}

/**
 * SINGLE DAILY TRIGGER HANDLER
 * Runs for "Day Before Yesterday" (Today - 2 days) in spreadsheet timezone.
 *
 * Example: if today is 2025-12-15, it runs for 2025-12-13.
 */
function runDailyDayBeforeYesterday() {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone() || 'Asia/Kolkata';

  const d = new Date();
  d.setDate(d.getDate() - 2); // Day before yesterday
  const dateStr = Utilities.formatDate(d, tz, 'yyyy-MM-dd');

  // Use your existing main runner (already in your script)
  runForDateMulti(dateStr);
}


function runDayBeforeYesterdayMulti() {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const d  = new Date(); d.setDate(d.getDate() - 2);
  const dateStr = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  runForDateMulti(dateStr);
}

function createMyDailyTrigger() {
  // Creates a daily trigger for yesterday's run (runDailyMulti) around 06:05 in spreadsheet timezone.
  ScriptApp.newTrigger('runDailyMulti').timeBased().everyDays(1).atHour(6).nearMinute(5).create();
  SpreadsheetApp.getUi().alert('Created daily trigger: runDailyMulti (~06:05).');
}

function createMySecondYesterdayTrigger() {
  // Creates a daily trigger for day-before-yesterday (runDayBeforeYesterdayMulti) around 10:00 in spreadsheet timezone.
  ScriptApp.newTrigger('runDayBeforeYesterdayMulti').timeBased().everyDays(1).atHour(10).nearMinute(0).create();
  SpreadsheetApp.getUi().alert('Created daily trigger: runDayBeforeYesterdayMulti (~10:00).');
}

function deleteMyTriggers() {
  const me = Session.getEffectiveUser().getEmail();
  const triggers = ScriptApp.getProjectTriggers() || [];
  let count = 0;
  triggers.forEach(function(t) {
    const h = t.getHandlerFunction ? t.getHandlerFunction() : '';
    if (/^runDailyMulti$|^runDayBeforeYesterdayMulti$|^runForDateMulti$/.test(h)) { ScriptApp.deleteTrigger(t); count++; }
  });
  SpreadsheetApp.getUi().alert('Deleted ' + count + ' trigger(s) for ' + (me || 'this user') + '.');
}

function whoAmI() {
  SpreadsheetApp.getUi().alert('Authorized as: ' + ((Session.getEffectiveUser() && Session.getEffectiveUser().getEmail()) || '(unknown)'));
}

function normalizePercentNumber_(v) {
  const n = Number(v);
  if (isNaN(n)) return 0;
  return (n > 1) ? (n / 100) : n;
}
function toNumber_(v) {
  if (typeof v === 'number') return v;
  const s = String(v==null ? '' : v).replace(/,/g,'').trim();
  const n = Number(s);
  return isNaN(n) ? 0 : n;
}

function toNumberOrNull_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  const s = String(v == null ? '' : v).replace(/,/g,'').trim();
  if (!s) return null;
  if (!/^-?\d+(\.\d+)?$/.test(s)) return null;
  const n = Number(s);
  return isNaN(n) ? null : n;
}

function sum_(arr) { return (arr || []).reduce(function(a,b){ return a + (Number(b)||0); }, 0); }
function uniq_(arr) { return Array.from(new Set(arr || [])); }
function safeDim_(row, i) { return (row && row.dimensionValues && row.dimensionValues[i] && row.dimensionValues[i].value) || ''; }
function safeMet_(row, i) { return (row && row.metricValues && row.metricValues[i] && row.metricValues[i].value) || 0; }

function enumerateDates_(start, end) {
  const res = [];
  const s = new Date(start+'T00:00:00Z'); const e = new Date(end+'T00:00:00Z');
  for (let d = new Date(s); d <= e; d.setUTCDate(d.getUTCDate()+1)) {
    const y = d.getUTCFullYear();
    const m = String(d.getUTCMonth()+1).padStart(2,'0');
    const da = String(d.getUTCDate()).padStart(2,'0');
    res.push(y + '-' + m + '-' + da);
  }
  return res;
}
function parseBool_(v, defVal) {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  const s = (v || '').toString().trim().toLowerCase();
  if (['true','yes','y','1','✓','✔'].indexOf(s) >= 0) return true;
  if (['false','no','n','0','✗','✕','x'].indexOf(s) >= 0) return false;
  return !!defVal;
}
function signOut_() {
  const ui = SpreadsheetApp.getUi();
  const who = (Session.getEffectiveUser() && Session.getEffectiveUser().getEmail()) || '(unknown user)';

  const msg =
    'Currently authorized as:\n' + who + '\n\n' +
    'This will remove this user’s authorization for this script.\n' +
    'Next time you run any SEO Automation menu action, Google will ask to authorize again.\n\n' +
    'To switch to a different account: open this spreadsheet while signed into that account ' +
    '(or use a different Chrome profile), then run any menu action and approve permissions.';

  const resp = ui.alert('Sign out / Switch account', msg, ui.ButtonSet.OK_CANCEL);
  if (resp !== ui.Button.OK) return;

  // Best-effort: revoke current access token (forces re-auth)
  try {
    const token = ScriptApp.getOAuthToken();
    UrlFetchApp.fetch('https://oauth2.googleapis.com/revoke?token=' + encodeURIComponent(token), {
      method: 'post',
      muteHttpExceptions: true
    });
  } catch (e) {
    // ignore
  }

  // Invalidate Apps Script authorization for this user (forces consent prompt next run)
  try {
    ScriptApp.invalidateAuth();
  } catch (e) {
    // ignore
  }

  ui.alert('Signed out.\nReload the sheet, then run any menu action to authorize again.');
}


/**
 * Normalize event names for GA4 matching in this sheet:
 * - trims
 * - converts spaces to underscores
 * - lowercases (GA4 matching is case-insensitive in our requests, but lookups need consistent keys)
 * NOTE: We intentionally do NOT collapse multiple underscores because some event names include ___.
 */
function normalizeEventNameForGA4_(s) {
  s = (s == null ? '' : String(s)).trim();
  if (!s) return '';
  // Convert whitespace and hyphens to underscores (common user input)
  s = s.replace(/\s+/g, '_').replace(/-/g, '_');
  return s.toLowerCase();
}

function parseEventList_(text) {
  const raw = (text || '').toString().trim();
  if (!raw) return [];
  try {
    const j = JSON.parse(raw);
    if (Array.isArray(j)) return j.map(function(s){ return String(s).trim(); }).filter(Boolean);
  } catch(e) {}
  return raw.split(/[\n,;]+/).map(function(s){ return s.trim(); }).filter(Boolean);
}
function normalizePropertyId_(pid) {
  pid = (pid || '').toString().trim();
  pid = pid.replace(/^properties\//i, '').replace(/^accounts\//i, '');
  const m = pid.match(/\d+/g);
  return m ? m.join('') : '';
}

/**************************** CallRail (unchanged, kept for compile) ****************************/
// (Keeping your CallRail implementation here — unchanged from the working version.)
function CRX_url_(path, params) {
  const q = Object.keys(params || {})
    .filter(function(k){ return params[k] !== undefined && params[k] !== null && params[k] !== ''; })
    .map(function(k){ return encodeURIComponent(k) + '=' + encodeURIComponent(params[k]); })
    .join('&');
  return CRX.BASE_URL + path + (q ? ('?' + q) : '');
}
function CRX_httpGet_(url, apiKey) {
  const doFetch = function() { return UrlFetchApp.fetch(url, {
    method: 'get',
    headers: { Authorization: 'Token token="' + apiKey + '"' },
    muteHttpExceptions: true
  }); };
  let attempt = 0;
  while (true) {
    try {
      const res = doFetch();
      const code = res.getResponseCode();
      if (code >= 200 && code < 300) return JSON.parse(res.getContentText() || '{}');
      const e = new Error('CallRail GET ' + code + ': ' + res.getContentText());
      e._httpCode = code; throw e;
    } catch (e) {
      attempt++;
      const code = (e && e._httpCode) || 0;
      const retryable = (code === 429) || (code >= 500 && code < 600) || /timeout|rate|unavailable|internal/i.test(String(e));
      if (!retryable || attempt >= CRX.MAX_RETRIES) throw e;
      const sleep = Math.floor(CRX.BASE_SLEEP_MS * Math.pow(2, attempt - 1) + Math.random() * 220);
      Utilities.sleep(sleep);
    }
  }
}
function CRX_getGlobalApiKey_() {
  try {
    const props = PropertiesService.getScriptProperties();
    const keys = ['CR_API_KEY', 'CALLRAIL_API_KEY', 'CALLRAIL_KEY', 'CALLRAIL_TOKEN'];
    for (var i = 0; i < keys.length; i++) {
      const v = (props.getProperty(keys[i]) || '').trim();
      if (v) return v;
    }
  } catch (e) {}
  return '';
}
function CRX_listAccountsNumeric_(apiKey) {
  const url = CRX_url_('/a.json', { per_page: 250, fields: 'numeric_id' });
  const data = CRX_httpGet_(url, apiKey) || {};
  const accs = (data.accounts || []);
  return accs.map(function(a){ return String(a.numeric_id || '').replace(/\D/g, ''); }).filter(Boolean);
}
function CRX_canon_(s) {
  return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '');
}
function CRX_isAllowedOrganicCanon_(canonKey) {
  // Default (when CR_Sources is blank): count ONLY organic / unpaid attribution sources.
  //
  // IMPORTANT: We intentionally DO NOT count everything that contains "google"/"bing"/"yahoo"
  // unless it is clearly not paid. This prevents over-counting Google Ads / Bing Ads sources.
  const key = String(canonKey || '');
  if (!key) return false;

  // Exclude common paid / campaign / click-id patterns
  const bad = [
    'paid', 'ppc', 'cpc', 'ads', 'adwords', 'gclid', 'fbclid',
    'facebook', 'instagram', 'tiktok', 'snap', 'display', 'remarket', 'retarget'
  ];
  for (var i = 0; i < bad.length; i++) {
    if (key.indexOf(bad[i]) !== -1) return false;
  }

  // Include organic-like sources / channels (Call Attribution-style)
  // - anything containing "organic"
  // - Google Business Profile / Google My Business
  // - common search engines if not excluded above
  // - common organic directories if not excluded above
  if (key.indexOf('organic') !== -1) return true;
  if (key.indexOf('my_business') !== -1 || key.indexOf('business_profile') !== -1 || key === 'gmb' || key === 'gbp') return true;
  if (key.indexOf('duckduckgo') !== -1 || key.indexOf('duck_duck_go') !== -1) return true;
  if (key === 'google' || key === 'bing' || key === 'yahoo') return true;

  // Directory-style "organic" (often contains organic already, but keep as safety)
  if (key.indexOf('yelp') !== -1 || key.indexOf('yellow_pages') !== -1) return true;

  return false;
}
function CRX_expandSourceToken_(t) {
  const k = String(t || '').trim().toLowerCase();
  if (k === 'ddg') return ['duckduckgo'];
  if (k === 'gmb' || k === 'gbp') return ['google my business', 'google business profile'];
  return [t];
}
function CRX_buildCanonTokenSet_(tokens) {
  // Returns an array of:
  //  - canon strings, OR
  //  - objects {parts:[canonPart1, canonPart2, ...]} when the original token contained "..."
  // This makes the Accounts sheet tolerant of visually-truncated tokens like:
  //   "Bing Organic & Loc...Search"
  var out = [];
  var seen = {};

  for (var i = 0; i < (tokens || []).length; i++) {
    var expanded = CRX_expandSourceToken_(tokens[i]);
    for (var j = 0; j < expanded.length; j++) {
      const raw = String(expanded[j] || '').trim();
      if (!raw) continue;

      if (raw.indexOf('...') !== -1) {
        const parts = raw.split('...').map(function(s){ return String(s || '').trim(); }).filter(Boolean);
        const canonParts = parts.map(function(s){ return CRX_canon_(s); }).filter(Boolean);
        if (!canonParts.length) continue;

        if (canonParts.length === 1) {
          const key = 'S:' + canonParts[0];
          if (!seen[key]) { seen[key] = true; out.push(canonParts[0]); }
        } else {
          const key = 'P:' + canonParts.join('|');
          if (!seen[key]) { seen[key] = true; out.push({ parts: canonParts }); }
        }
      } else {
        const c = CRX_canon_(raw);
        if (!c) continue;
        const key = 'S:' + c;
        if (!seen[key]) { seen[key] = true; out.push(c); }
      }
    }
  }
  return out;
}

function CRX_customSourceMatch_(canonKey, canonTokens) {
  // Supports:
  //  - plain canon strings (exact/contains)
  //  - wildcard tokens that contained "..." in the sheet (stored as {parts:[...]})
  for (var i = 0; i < (canonTokens || []).length; i++) {
    const t = canonTokens[i];
    if (!t) continue;

    if (typeof t === 'string') {
      if (canonKey === t) return true;
      if (canonKey.indexOf(t) !== -1) return true;
      continue;
    }

    // Wildcard-ish token: all parts must appear in order
    if (t.parts && t.parts.length) {
      var pos = 0;
      var ok = true;
      for (var p = 0; p < t.parts.length; p++) {
        const part = t.parts[p];
        if (!part) continue;
        const at = canonKey.indexOf(part, pos);
        if (at === -1) { ok = false; break; }
        pos = at + part.length;
      }
      if (ok) return true;
    }
  }
  return false;
}

function CRX_parseCompanyMapOrList_(text) {
  const raw = (text || '').toString().trim();
  const out = { map: {}, list: [] };
  if (!raw) return out;

  if (/^[\[{]/.test(raw)) {
    try {
      const j = JSON.parse(raw);
      if (Array.isArray(j)) {
        out.list = j.map(function(s){ return String(s).trim(); }).filter(Boolean);
        return out;
      }
      if (j && typeof j === 'object') {
        for (var acc in j) {
          if (!j.hasOwnProperty(acc)) continue;
          const arr = Array.isArray(j[acc]) ? j[acc] : String(j[acc] || '').split(/[,|\s;]+/);
          const accId = String(acc).replace(/\D/g, '');
          if (accId) out.map[accId] = arr.map(function(s){ return String(s).trim(); }).filter(Boolean);
        }
        return out;
      }
    } catch (e) {}
  }

  const tokens = raw.split(/[;\n]+/).map(function(s){ return s.trim(); }).filter(Boolean);
  for (var i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    if (/[=:]/.test(tok)) {
      const parts = tok.split(/[=:]/);
      const acc = String((parts[0] || '')).replace(/\D/g, '');
      const rhs = String(parts.slice(1).join(':')).trim();
      if (acc && rhs) {
        const ids = rhs.split(/[,|\s]+/).map(function(s){ return s.trim(); }).filter(Boolean);
        if (ids.length) out.map[acc] = (out.map[acc] || []).concat(ids);
      }
    } else {
      const ids = tok.split(/[,|\s]+/).map(function(s){ return s.trim(); }).filter(Boolean);
      out.list = out.list.concat(ids);
    }
  }

  out.list = out.list.filter(Boolean);
  return out;
}

function CRX_companyIdsForAccount_(accountId, companyMap, globalCompanyList) {
  const out = [];
  if (companyMap && companyMap[accountId] && companyMap[accountId].length) {
    out.push.apply(out, companyMap[accountId]);
  }
  if (globalCompanyList && globalCompanyList.length) {
    out.push.apply(out, globalCompanyList);
  }
  return uniq_(out.map(function(s){ return String(s).trim(); }).filter(Boolean));
}

function CRX_fetchDailyCallsFor_(apiKey, accountId, dateStr, companyId, sourceTokens) {
  const params = { start_date: dateStr, end_date: dateStr, group_by: 'source' };
  if (companyId) params.company_id = companyId;

  // IMPORTANT: don't force params.search='organic' here; it can legitimately filter out everything
  // depending on how CallRail names "source" in grouped results.
  const url = CRX_url_('/a/' + accountId + '/calls/summary.json', params);
  const data = CRX_httpGet_(url, apiKey) || {};
  const groups = data.grouped_results || [];

  const hasCustom = !!(sourceTokens && sourceTokens.length);
  const canonTokens = hasCustom ? CRX_buildCanonTokenSet_(sourceTokens) : null;

  var total = 0;
  for (var k = 0; k < groups.length; k++) {
    const g = groups[k] || {};
    const key = g.key || g.source || '';
    const canonKey = CRX_canon_(key);
    const calls = Number(g.total_calls || 0);

    if (hasCustom) {
      if (CRX_customSourceMatch_(canonKey, canonTokens)) total += calls;
    } else {
      if (CRX_isAllowedOrganicCanon_(canonKey)) total += calls;
    }
  }
  return total;
}

function CRX_fetchCallsDailyOrNA_(apiKey, accountIds, companyIdsOrText, dateStr, sourceTokens) {
  var companyMap = {}, globalCompanyList = [];
  if (typeof companyIdsOrText === 'string') {
    const parsed = CRX_parseCompanyMapOrList_(companyIdsOrText);
    companyMap = parsed.map || {};
    globalCompanyList = parsed.list || [];
  } else if (Array.isArray(companyIdsOrText)) {
    globalCompanyList = companyIdsOrText.map(function(s){ return String(s).trim(); }).filter(Boolean);
  }

  if (!apiKey) return 'NA';
  const accs = (accountIds && accountIds.length) ? accountIds : CRX_listAccountsNumeric_(apiKey);
  if (!accs.length) return 'NA';

  var sum = 0;
  for (var i = 0; i < accs.length; i++) {
    const accId = String(accs[i]).replace(/\D/g, '');
    if (!accId) continue;

    const companies = CRX_companyIdsForAccount_(accId, companyMap, globalCompanyList);
    if (companies.length) {
      for (var c = 0; c < companies.length; c++) {
        sum += CRX_fetchDailyCallsFor_(apiKey, accId, dateStr, companies[c], sourceTokens);
        Utilities.sleep(120);
      }
    } else {
      sum += CRX_fetchDailyCallsFor_(apiKey, accId, dateStr, '', sourceTokens);
      Utilities.sleep(120);
    }
  }
  return sum;
}

function CRX_fetchRangeCallsFor_(apiKey, accountId, startDateStr, endDateStr, companyId, sourceTokens) {
  const params = { start_date: startDateStr, end_date: endDateStr, group_by: 'source' };
  if (companyId) params.company_id = companyId;

  const url = CRX_url_('/a/' + accountId + '/calls/summary.json', params);
  const data = CRX_httpGet_(url, apiKey) || {};
  const groups = data.grouped_results || [];

  const hasCustom = !!(sourceTokens && sourceTokens.length);
  const canonTokens = hasCustom ? CRX_buildCanonTokenSet_(sourceTokens) : null;

  var total = 0;
  for (var k = 0; k < groups.length; k++) {
    const g = groups[k] || {};
    const key = g.key || g.source || '';
    const canonKey = CRX_canon_(key);
    const calls = Number(g.total_calls || 0);

    if (hasCustom) {
      if (CRX_customSourceMatch_(canonKey, canonTokens)) total += calls;
    } else {
      if (CRX_isAllowedOrganicCanon_(canonKey)) total += calls;
    }
  }
  return total;
}

function CRX_fetchCallsRangeOrNA_(apiKey, accountIds, companyIdsOrText, startDateStr, endDateStr, sourceTokens) {
  var companyMap = {}, globalCompanyList = [];
  if (typeof companyIdsOrText === 'string') {
    const parsed = CRX_parseCompanyMapOrList_(companyIdsOrText);
    companyMap = parsed.map || {};
    globalCompanyList = parsed.list || [];
  } else if (Array.isArray(companyIdsOrText)) {
    globalCompanyList = companyIdsOrText.map(function(s){ return String(s).trim(); }).filter(Boolean);
  }

  if (!apiKey) return 'NA';
  const accs = (accountIds && accountIds.length) ? accountIds : CRX_listAccountsNumeric_(apiKey);
  if (!accs.length) return 'NA';

  var sum = 0;
  for (var i = 0; i < accs.length; i++) {
    const accId = String(accs[i]).replace(/\D/g, '');
    if (!accId) continue;

    const companies = CRX_companyIdsForAccount_(accId, companyMap, globalCompanyList);
    if (companies.length) {
      for (var c = 0; c < companies.length; c++) {
        sum += CRX_fetchRangeCallsFor_(apiKey, accId, startDateStr, endDateStr, companies[c], sourceTokens);
        Utilities.sleep(120);
      }
    } else {
      sum += CRX_fetchRangeCallsFor_(apiKey, accId, startDateStr, endDateStr, '', sourceTokens);
      Utilities.sleep(120);
    }
  }
  return sum;
}

