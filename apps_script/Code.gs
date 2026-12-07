/**
 * Google Apps Script Web App API for "compaign_upos"
 * Tabs:
 *  - "opportunities": Business Name | Website | Email | Phone | City | Category | Query
 *  - "google map queries": Query | City | State | Population | Category | Batch | Status
 *
 * Setup:
 *  1. Open compaign_upos -> Extensions -> Apps Script
 *  2. Paste this file into Code.gs
 *  3. Change API_KEY below to your own secret string
 *  4. Deploy -> New deployment -> Web app
 *     - Execute as: Me
 *     - Who has access: Anyone
 *  5. Copy the Web App URL into your GitHub Actions secrets (APPS_SCRIPT_URL & APPS_SCRIPT_KEY)
 */

const SPREADSHEET_ID = '1kBLWavqNK1xdXsh9zXGRrXSH285fXu73SObI__0uLWA';
const OPPORTUNITIES_TAB = 'opportunities';
const QUERIES_TAB = 'google map queries';
const API_KEY = 'CHANGE_ME_TO_A_STRONG_SECRET';

function getSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_ID);
}

function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function isAuthorized_(key) {
  return Boolean(API_KEY && key && key === API_KEY);
}

/**
 * GET endpoint:
 *  ?key=YOUR_KEY&action=get_queries&batch=batch_01&limit=100
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (!isAuthorized_(params.key)) {
      return jsonResponse_({ ok: false, error: 'Unauthorized' });
    }

    const action = params.action || 'get_queries';
    if (action !== 'get_queries') {
      return jsonResponse_({ ok: false, error: 'Unsupported GET action: ' + action });
    }

    const batchFilter = (params.batch || '').trim();
    const limit = parseInt(params.limit || '0', 10);

    const sheet = getSpreadsheet_().getSheetByName(QUERIES_TAB);
    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) {
      return jsonResponse_({ ok: true, queries: [] });
    }

    const queries = [];
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const query = String(row[0] || '').trim();
      const city = String(row[1] || '').trim();
      const state = String(row[2] || '').trim();
      const population = row[3];
      const category = String(row[4] || '').trim();
      const batch = String(row[5] || '').trim();
      const status = String(row[6] || '').trim().toLowerCase();

      if (!query || status !== 'pending') continue;
      if (batchFilter && batch !== batchFilter) continue;

      queries.push({
        row_index: i + 1,
        query: query,
        city: city,
        state: state,
        population: population,
        category: category,
        batch: batch,
        status: status
      });

      if (limit > 0 && queries.length >= limit) break;
    }

    return jsonResponse_({ ok: true, count: queries.length, queries: queries });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
}

/**
 * POST endpoint (JSON body):
 *  1) { "key": "...", "action": "add_opportunities", "rows": [{ business_name, website, email, phone, city, category, query }] }
 *  2) { "key": "...", "action": "update_queries", "queries": ["..."], "status": "done" }
 *  3) { "key": "...", "action": "sync", "rows": [...], "queries": [...], "status": "done" }
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!isAuthorized_(body.key)) {
      return jsonResponse_({ ok: false, error: 'Unauthorized' });
    }

    const action = body.action || 'sync';
    const result = { ok: true };

    if (action === 'add_opportunities' || action === 'sync') {
      result.opportunities = appendOpportunities_(body.rows || []);
    }

    if (action === 'update_queries' || action === 'sync') {
      result.queries = updateQueryStatuses_(body.queries || [], body.status || 'done', body.counts || {});
    }

    if (action !== 'add_opportunities' && action !== 'update_queries' && action !== 'sync') {
      return jsonResponse_({ ok: false, error: 'Unsupported POST action: ' + action });
    }

    return jsonResponse_(result);
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function appendOpportunities_(rows) {
  if (!rows.length) {
    return { added: 0, skipped_duplicates: 0 };
  }

  const sheet = getSpreadsheet_().getSheetByName(OPPORTUNITIES_TAB);
  const existing = sheet.getDataRange().getValues();
  const seen = new Set();

  for (let i = 1; i < existing.length; i++) {
    const name = String(existing[i][0] || '').trim().toLowerCase();
    const phone = String(existing[i][3] || '').trim().toLowerCase();
    if (name) {
      seen.add(name + '|' + phone);
    }
  }

  const toAppend = [];
  let skipped = 0;

  for (const item of rows) {
    const name = String(item.business_name || item.title || '').trim();
    const website = String(item.website || '').trim();
    const email = String(item.email || item.emails || '').trim();
    const phone = String(item.phone || '').trim();
    const city = String(item.city || '').trim();
    const category = String(item.category || '').trim();
    const query = String(item.query || '').trim();

    if (!name) continue;

    const dedupeKey = name.toLowerCase() + '|' + phone.toLowerCase();
    if (seen.has(dedupeKey)) {
      skipped++;
      continue;
    }

    seen.add(dedupeKey);
    toAppend.push([name, website, email, phone, city, category, query]);
  }

  if (toAppend.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, toAppend.length, 7).setValues(toAppend);
  }

  return { added: toAppend.length, skipped_duplicates: skipped };
}

function updateQueryStatuses_(queries, newStatus, counts) {
  if (!queries.length) {
    return { updated: 0 };
  }

  const targetSet = new Set(queries.map(function (q) {
    return String(q || '').trim().toLowerCase();
  }));

  const countMap = {};
  if (counts) {
    Object.keys(counts).forEach(function (k) {
      countMap[String(k || '').trim().toLowerCase()] = counts[k];
    });
  }

  const sheet = getSpreadsheet_().getSheetByName(QUERIES_TAB);
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return { updated: 0 };
  }

  const queryRange = sheet.getRange(2, 1, lastRow - 1, 1);
  const statusAndCountRange = sheet.getRange(2, 7, lastRow - 1, 2);
  const queryVals = queryRange.getValues();
  const statusAndCountVals = statusAndCountRange.getValues();

  let updated = 0;
  for (let i = 0; i < queryVals.length; i++) {
    const q = String(queryVals[i][0] || '').trim().toLowerCase();
    if (targetSet.has(q)) {
      statusAndCountVals[i][0] = newStatus;
      if (Object.prototype.hasOwnProperty.call(countMap, q)) {
        statusAndCountVals[i][1] = countMap[q];
      }
      updated++;
    }
  }

  if (updated > 0) {
    statusAndCountRange.setValues(statusAndCountVals);
  }

  return { updated: updated };
}
