/**
 * Vish Contractors — Site Ledger Google Sheets API (Code.gs)
 *
 * Tabs auto-created: Sites, Transactions, Adjustments, Backup_New, Backup_Old, Backup_Old_Old
 * Features:
 * 1. Plain-text '@' formatting on non-numeric columns + Spreadsheet timezone date safety
 * 2. LockService in both doGet and doPost + CacheService speed boost
 * 3. 2-Stage Rotating DB Backup System (3 versions):
 *    - Backup_New     -> Current ("New / Edit")
 *    - Backup_Old     -> Previous version before latest edit ("Old")
 *    - Backup_Old_Old -> Version before Old ("Old Old")
 *    Rotation runs automatically BEFORE modifying Sites/Transactions/Adjustments.
 *
 * Setup: Extensions -> Apps Script -> Paste this -> Save -> Deploy -> Manage deployments -> Edit -> New version -> Deploy
 */

var SCHEMA = {
  Sites: ['id', 'name', 'clientName', 'address', 'quotation', 'status', 'createdAt', 'budget'],
  Transactions: ['id', 'siteId', 'date', 'type', 'category', 'paymentMode', 'amount', 'note', 'createdAt'],
  Adjustments: ['id', 'siteId', 'date', 'type', 'amount', 'reason', 'createdAt']
};

var NUMERIC_FIELDS = { quotation: true, amount: true, budget: true };
var CHUNK_SIZE = 45000;
var CACHE_KEY_PREFIX = 'sl_state_v2_';
var CACHE_TTL_SEC = 21600;
var CACHE_CHUNK_CHARS = 30000;
var PUSH_RELAY_URL = 'https://vish-push-relay.vish-contractors.workers.dev';
var PUSH_RELAY_SECRET = 'ww20NDHy_7HO7yi9sBeZT_h-1hKAhKCv';
var NTFY_TOPIC = '';

function getOrInitSheet_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground('#0f3d2e')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
  } else if (sheet.getLastRow() === 0 || sheet.getLastColumn() < headers.length) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readSheet_(ss, name, headers) {
  var sheet = getOrInitSheet_(ss, name, headers);
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  var tz = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  var rows = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();

  return rows
    .filter(function(row) {
      return row.some(function(cell) { return cell !== '' && cell !== null; });
    })
    .map(function(row) {
      var obj = {};
      headers.forEach(function(key, i) {
        var val = row[i];
        if (val instanceof Date) {
          val = Utilities.formatDate(val, tz, 'yyyy-MM-dd');
        } else if (NUMERIC_FIELDS[key]) {
          val = Number(val) || 0;
        } else {
          val = (val === null || val === undefined) ? '' : String(val);
        }
        obj[key] = val;
      });
      return obj;
    });
}

function writeSheet_(ss, name, headers, items) {
  var sheet = getOrInitSheet_(ss, name, headers);
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, headers.length).clearContent();
  }
  if (!Array.isArray(items) || items.length === 0) return;

  var rows = items.map(function(item) {
    return headers.map(function(key) {
      var val = item[key];
      if (val === null || val === undefined) return '';
      if (NUMERIC_FIELDS[key]) return Number(val) || 0;
      return String(val);
    });
  });

  var range = sheet.getRange(2, 1, rows.length, headers.length);
  headers.forEach(function(key, idx) {
    if (!NUMERIC_FIELDS[key]) {
      sheet.getRange(2, idx + 1, rows.length, 1).setNumberFormat('@');
    }
  });
  range.setValues(rows);
}

function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function readTabJson_(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet || sheet.getLastRow() === 0) return '';
  var vals = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
  return vals.map(function(r) { return r[0] || ''; }).join('');
}

function readTabSummary_(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet || sheet.getLastRow() === 0) return '';
  return String(sheet.getRange(1, 2).getValue() || '');
}

function writeTabJson_(ss, name, jsonStr, summary) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  sheet.clearContents();
  var chunks = [];
  for (var i = 0; i < jsonStr.length; i += CHUNK_SIZE) {
    chunks.push([jsonStr.slice(i, i + CHUNK_SIZE)]);
  }
  if (chunks.length > 0) {
    sheet.getRange(1, 1, chunks.length, 1).setValues(chunks);
  }
  if (summary) {
    sheet.getRange(1, 2).setValue(summary);
  }
}

function buildSummary_(tag, dbObj) {
  var sites = Array.isArray(dbObj && dbObj.sites) ? dbObj.sites.length : 0;
  var txs = Array.isArray(dbObj && dbObj.transactions) ? dbObj.transactions.length : 0;
  var ts = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss') + ' IST';
  return tag + ' | ' + ts + ' | ' + sites + ' sites • ' + txs + ' entries';
}

function readBackupMeta_(ss, name, label) {
  var raw = readTabJson_(ss, name);
  if (!raw) return { exists: false, label: label, summary: 'Empty', sitesCount: 0, txCount: 0 };
  var summary = readTabSummary_(ss, name);
  try {
    var parsed = JSON.parse(raw);
    return {
      exists: true,
      label: label,
      summary: summary || 'Saved',
      sitesCount: Array.isArray(parsed.sites) ? parsed.sites.length : 0,
      txCount: Array.isArray(parsed.transactions) ? parsed.transactions.length : 0
    };
  } catch (_) {
    return { exists: true, label: label, summary: summary || 'Corrupt JSON', sitesCount: 0, txCount: 0 };
  }
}

function clearCache_() {
  try {
    var cache = CacheService.getScriptCache();
    var count = Number(cache.get(CACHE_KEY_PREFIX + 'count') || 0);
    var keys = [CACHE_KEY_PREFIX + 'count'];
    for (var i = 0; i < Math.max(count, 8); i++) keys.push(CACHE_KEY_PREFIX + i);
    cache.removeAll(keys);
  } catch (_) {}
}

function readCache_() {
  try {
    var cache = CacheService.getScriptCache();
    var count = Number(cache.get(CACHE_KEY_PREFIX + 'count') || 0);
    if (!count || count < 1) return '';
    var keys = [];
    for (var i = 0; i < count; i++) keys.push(CACHE_KEY_PREFIX + i);
    var map = cache.getAll(keys);
    var out = '';
    for (var j = 0; j < count; j++) {
      if (!map[keys[j]]) return '';
      out += map[keys[j]];
    }
    return out;
  } catch (_) {
    return '';
  }
}

function writeCache_(jsonStr) {
  clearCache_();
  try {
    var cache = CacheService.getScriptCache();
    var count = Math.ceil(jsonStr.length / CACHE_CHUNK_CHARS);
    var entries = {};
    entries[CACHE_KEY_PREFIX + 'count'] = String(count);
    for (var i = 0; i < count; i++) {
      entries[CACHE_KEY_PREFIX + i] = jsonStr.slice(i * CACHE_CHUNK_CHARS, (i + 1) * CACHE_CHUNK_CHARS);
    }
    cache.putAll(entries, CACHE_TTL_SEC);
  } catch (_) {
    clearCache_();
  }
}

function resolveAndheriSiteFromDb_(ss, meta) {
  var sites = readSheet_(ss, 'Sites', SCHEMA.Sites);
  var targetId = (meta && meta.andheriSiteId) ? String(meta.andheriSiteId) : '';
  if (targetId) {
    var exact = sites.filter(function(s) { return String(s.id) === targetId; })[0];
    if (exact) return exact;
  }
  return sites.filter(function(s) {
    return /andheri/i.test(String(s.name || '') + ' ' + String(s.address || ''));
  })[0] || null;
}

function readMetaConfig_(ss) {
  var def = { workerSites: {}, workerDaySites: {}, andheriSiteId: '', andheriClientRates: { main: 800, bedroom: 800, bathroom: 750, frame: 500 } };
  try {
    var sheet = ss.getSheetByName('Config');
    if (!sheet || sheet.getLastRow() < 1) return def;
    var rows = sheet.getRange(1, 1, sheet.getLastRow(), 2).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]) === 'sl_meta_v1' && rows[i][1]) {
        var parsed = JSON.parse(String(rows[i][1]));
        if (parsed && typeof parsed === 'object') {
          return {
            workerSites: parsed.workerSites && typeof parsed.workerSites === 'object' ? parsed.workerSites : {},
            workerDaySites: parsed.workerDaySites && typeof parsed.workerDaySites === 'object' ? parsed.workerDaySites : {},
            andheriSiteId: String(parsed.andheriSiteId || ''),
            andheriClientRates: parsed.andheriClientRates && typeof parsed.andheriClientRates === 'object'
              ? parsed.andheriClientRates
              : { main: 800, bedroom: 800, bathroom: 750, frame: 500 }
          };
        }
      }
    }
  } catch (_) {}
  return def;
}

function writeMetaConfig_(ss, metaObj) {
  var sheet = ss.getSheetByName('Config');
  if (!sheet) {
    sheet = ss.insertSheet('Config');
    sheet.setFrozenRows(1);
  }
  var clean = metaObj && typeof metaObj === 'object' ? metaObj : {};
  sheet.clearContents();
  sheet.getRange(1, 1, 2, 2).setValues([
    ['Key', 'ValueJSON'],
    ['sl_meta_v1', JSON.stringify(clean)]
  ]);
  sheet.getRange(1, 1, 1, 2).setFontWeight('bold');
}

function commitWithBackups_(ss, dbObj) {
  var newJson = JSON.stringify(dbObj);
  var currentRaw = readTabJson_(ss, 'Backup_New');
  var prevObj = null;
  try { prevObj = currentRaw ? JSON.parse(currentRaw) : null; } catch (_) { prevObj = null; }

  // Rotate stage backups BEFORE modifying tables/Backup_New, only if valid & changed
  if (currentRaw && prevObj && currentRaw !== newJson) {
    var oldRaw = readTabJson_(ss, 'Backup_Old');
    var oldObj = null;
    try { oldObj = oldRaw ? JSON.parse(oldRaw) : null; } catch (_) { oldObj = null; }
    if (oldRaw && oldObj) {
      writeTabJson_(ss, 'Backup_Old_Old', oldRaw, buildSummary_('Old Old', oldObj));
    }
    writeTabJson_(ss, 'Backup_Old', currentRaw, buildSummary_('Old', prevObj));
  } else if (!currentRaw) {
    var existingLive = {
      sites: readSheet_(ss, 'Sites', SCHEMA.Sites),
      transactions: readSheet_(ss, 'Transactions', SCHEMA.Transactions),
      adjustments: readSheet_(ss, 'Adjustments', SCHEMA.Adjustments),
      meta: readMetaConfig_(ss)
    };
    var existingLiveJson = JSON.stringify(existingLive);
    if (existingLiveJson !== newJson && (existingLive.sites.length > 0 || existingLive.transactions.length > 0)) {
      writeTabJson_(ss, 'Backup_Old', existingLiveJson, buildSummary_('Old', existingLive));
    }
  }

  writeTabJson_(ss, 'Backup_New', newJson, buildSummary_('New / Edit', dbObj));
  writeSheet_(ss, 'Sites', SCHEMA.Sites, dbObj.sites);
  writeSheet_(ss, 'Transactions', SCHEMA.Transactions, dbObj.transactions);
  writeSheet_(ss, 'Adjustments', SCHEMA.Adjustments, dbObj.adjustments);
  if (dbObj.meta) writeMetaConfig_(ss, dbObj.meta);
  writeCache_(JSON.stringify({
    status: 'ok',
    sites: dbObj.sites,
    transactions: dbObj.transactions,
    adjustments: dbObj.adjustments,
    meta: dbObj.meta || readMetaConfig_(ss)
  }));
  return (prevObj && currentRaw !== newJson) ? prevObj : null;
}

function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : '';
  if (action !== 'backups') {
    var cached = readCache_();
    if (cached) {
      return ContentService.createTextOutput(cached).setMimeType(ContentService.MimeType.JSON);
    }
  }
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === 'backups') {
      return jsonResponse_({
        status: 'ok',
        backups: {
          newEdit: readBackupMeta_(ss, 'Backup_New', 'New / Edit'),
          old: readBackupMeta_(ss, 'Backup_Old', 'Old'),
          oldOld: readBackupMeta_(ss, 'Backup_Old_Old', 'Old Old')
        }
      });
    }

    var cachedAfterLock = readCache_();
    if (cachedAfterLock) {
      return ContentService.createTextOutput(cachedAfterLock).setMimeType(ContentService.MimeType.JSON);
    }

    var payload = {
      status: 'ok',
      sites: readSheet_(ss, 'Sites', SCHEMA.Sites),
      transactions: readSheet_(ss, 'Transactions', SCHEMA.Transactions),
      adjustments: readSheet_(ss, 'Adjustments', SCHEMA.Adjustments),
      meta: readMetaConfig_(ss)
    };
    writeCache_(JSON.stringify(payload));
    return jsonResponse_(payload);
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.message });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function doPost(e) {
  var body = null;
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ status: 'error', message: 'Empty POST body' });
    }
    body = JSON.parse(e.postData.contents);
  } catch (parseErr) {
    return jsonResponse_({ status: 'error', message: 'Invalid JSON: ' + parseErr.message });
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var prevForPush = null;
  var dbForPush = null;
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);

    if (body && body.action === 'subscribePush') {
      return jsonResponse_(saveSlPushSub_(ss, body));
    }

    if (body && body.action === 'testPush') {
      var props = PropertiesService.getScriptProperties();
      var secret = String(props.getProperty('PUSH_RELAY_SECRET') || PUSH_RELAY_SECRET || '').trim();
      if (secret && String(body.secret || '') !== secret) {
        return jsonResponse_({ status: 'error', message: 'Unauthorized' });
      }
      if (body.allKinds) {
        return jsonResponse_({ status: 'ok', results: sendAllSlSamples_(ss) });
      }
      var res = dispatchSlPush_(
        ss,
        body.title || 'SiteLedger Alerts Active',
        body.body || 'Background cashflow, budget, and site notifications are ready.',
        'sl-sample-' + Date.now()
      );
      return jsonResponse_({ status: 'ok', result: res });
    }

    if (body && body.action === 'hajiriEvent') {
      var propsH = PropertiesService.getScriptProperties();
      var secretH = String(propsH.getProperty('PUSH_RELAY_SECRET') || PUSH_RELAY_SECRET || '').trim();
      if (secretH && String(body.secret || '') !== secretH) {
        return jsonResponse_({ status: 'error', message: 'Unauthorized' });
      }
      var metaH = readMetaConfig_(ss);
      var wSitesH = metaH.workerSites || {};
      var added = Array.isArray(body.addedWorkers) ? body.addedWorkers : [];
      var attUp = Array.isArray(body.attUpdates) ? body.attUpdates : [];
      var unassignedMap = {};
      added.forEach(function(w) { if (w && w.id && !wSitesH[w.id]) unassignedMap[w.id] = w.name || 'Worker'; });
      attUp.forEach(function(w) { if (w && w.id && !wSitesH[w.id]) unassignedMap[w.id] = w.name || 'Worker'; });
      var unassignedNames = Object.keys(unassignedMap).map(function(id) { return unassignedMap[id]; });
      var resH = null;
      if (unassignedNames.length > 0) {
        resH = dispatchSlPush_(
          ss,
          'Assign Site',
          unassignedNames.join(', '),
          'sl-unassigned-site'
        );
      } else if (attUp.length > 0) {
        resH = dispatchSlPush_(
          ss,
          'Hajiri Synced',
          attUp.map(function(w) { return w.name || 'Worker'; }).join(', '),
          'sl-hj-sync'
        );
      }
      return jsonResponse_({ status: 'ok', unassignedCount: unassignedNames.length, push: resH });
    }

    if (body && body.action === 'andheriEvent') {
      var propsA = PropertiesService.getScriptProperties();
      var secretA = String(propsA.getProperty('PUSH_RELAY_SECRET') || PUSH_RELAY_SECRET || '').trim();
      if (secretA && String(body.secret || '') !== secretA) {
        return jsonResponse_({ status: 'error', message: 'Unauthorized' });
      }
      var metaA = readMetaConfig_(ss);
      var andSite = resolveAndheriSiteFromDb_(ss, metaA);
      var newPays = Array.isArray(body.newPayments) ? body.newPayments : [];
      var doneDelta = Number(body.doneDelta) || 0;
      var nDone = Number(body.nDone) || 0;
      var resA = null;
      if (newPays.length > 0) {
        var totalPayAmt = 0;
        var namesMap = {};
        newPays.forEach(function(p) {
          totalPayAmt += Number(p && p.amount) || 0;
          if (p && p.subName) namesMap[String(p.subName)] = true;
        });
        var who = Object.keys(namesMap).join(', ') || 'Subcontractor';
        var amtLabel = '₹' + Math.round(totalPayAmt).toLocaleString('en-IN');
        if (andSite) {
          resA = dispatchSlPush_(ss, amtLabel + ' Paid • ' + who, 'Assigned to ' + andSite.name, 'sl-and-pay');
        } else {
          resA = dispatchSlPush_(ss, 'Assign Site • ' + amtLabel + ' Paid', who + ' (Andheri Doors)', 'sl-and-assign');
        }
      } else if (doneDelta > 0) {
        resA = dispatchSlPush_(ss, 'Andheri Doors', nDone + ' / 652 done' + (andSite ? ' • ' + andSite.name : ''), 'sl-and-doors');
      }
      return jsonResponse_({ status: 'ok', assignedSite: andSite ? andSite.name : '', push: resA });
    }

    if (body && body.action === 'restore') {
      if (body.slot !== 'old' && body.slot !== 'oldOld') {
        return jsonResponse_({ status: 'error', message: 'Invalid restore slot' });
      }
      var targetTab = body.slot === 'oldOld' ? 'Backup_Old_Old' : 'Backup_Old';
      var rawRestore = readTabJson_(ss, targetTab);
      if (!rawRestore) {
        return jsonResponse_({ status: 'error', message: 'Backup tab empty: ' + targetTab });
      }
      var restored = JSON.parse(rawRestore);
      var cleanDb = {
        sites: Array.isArray(restored.sites) ? restored.sites : [],
        transactions: Array.isArray(restored.transactions) ? restored.transactions : [],
        adjustments: Array.isArray(restored.adjustments) ? restored.adjustments : [],
        meta: (restored.meta && typeof restored.meta === 'object') ? restored.meta : readMetaConfig_(ss)
      };
      commitWithBackups_(ss, cleanDb);
      return jsonResponse_({
        status: 'ok',
        restored: body.slot,
        sites: cleanDb.sites,
        transactions: cleanDb.transactions,
        adjustments: cleanDb.adjustments,
        meta: cleanDb.meta
      });
    }

    if (!body || !Array.isArray(body.sites) || !Array.isArray(body.transactions) || !Array.isArray(body.adjustments)) {
      return jsonResponse_({ status: 'error', message: 'Missing Sites/Transactions/Adjustments payload' });
    }

    var prevForPush = null;
    var dbForPush = null;
    var senderEp = (body && body.senderEndpoint) ? String(body.senderEndpoint) : '';
    var dbObj = {
      sites: body.sites,
      transactions: body.transactions,
      adjustments: body.adjustments,
      meta: (body.meta && typeof body.meta === 'object') ? body.meta : readMetaConfig_(ss)
    };
    prevForPush = commitWithBackups_(ss, dbObj);
    dbForPush = dbObj;
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.message });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }

  if (prevForPush && dbForPush) {
    try {
      var prevTx = Array.isArray(prevForPush.transactions) ? prevForPush.transactions.length : 0;
      var nextTx = Array.isArray(dbForPush.transactions) ? dbForPush.transactions.length : 0;
      if (nextTx > prevTx && dbForPush.transactions[0]) {
        var latest = dbForPush.transactions[0];
        var amtLabel = '₹' + (Number(latest.amount) || 0).toLocaleString('en-IN');
        var kindTitle = latest.type === 'payment'
          ? (amtLabel + ' Received')
          : (amtLabel + ' Expense');
        var siteMatch = (dbForPush.sites || []).filter(function(s) { return s.id === latest.siteId; })[0];
        var siteLabel = siteMatch ? siteMatch.name : 'Site';
        dispatchSlPush_(ss, kindTitle, siteLabel + ' • ' + (latest.category || 'Entry'), 'sl-tx', senderEp);
      } else {
        dispatchSlPush_(ss, 'Ledger Synced', dbForPush.sites.length + ' sites • ' + nextTx + ' entries', 'sl-sync', senderEp);
      }
    } catch (_) {}
  }
  return jsonResponse_({ status: 'ok', updatedAt: new Date().toISOString() });
}

function saveSlPushSub_(ss, body) {
  if (!body || !body.subscription || !body.subscription.endpoint) {
    return { status: 'error', message: 'Missing push subscription' };
  }
  var sheet = ss.getSheetByName('PushSubs');
  if (!sheet) {
    sheet = ss.insertSheet('PushSubs');
    sheet.getRange(1, 1, 1, 5).setValues([['Endpoint', 'Role', 'WorkerId', 'SubscriptionJSON', 'UpdatedAt']]);
    sheet.setFrozenRows(1);
  }
  var ep = String(body.subscription.endpoint);
  var subJson = JSON.stringify(body.subscription);
  var nowStr = new Date().toISOString();
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    var rows = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]) === ep) {
        sheet.getRange(i + 2, 1, 1, 5).setValues([[ep, 'owner', 'ledger', subJson, nowStr]]);
        return { status: 'ok', updated: true };
      }
    }
  }
  sheet.appendRow([ep, 'owner', 'ledger', subJson, nowStr]);
  return { status: 'ok', saved: true };
}

function dispatchSlPush_(ss, title, body, tag, excludeEndpoint) {
  var props = PropertiesService.getScriptProperties();
  var relayUrl = String(props.getProperty('PUSH_RELAY_URL') || PUSH_RELAY_URL || '').trim();
  var relaySecret = String(props.getProperty('PUSH_RELAY_SECRET') || PUSH_RELAY_SECRET || '').trim();
  var ntfyTopic = String(props.getProperty('NTFY_TOPIC') || NTFY_TOPIC || '').trim();
  if (ntfyTopic) {
    try {
      UrlFetchApp.fetch('https://ntfy.sh/' + encodeURIComponent(ntfyTopic), {
        method: 'post',
        payload: String(body || ''),
        headers: { 'Title': String(title || 'SiteLedger'), 'Tags': 'moneybag' },
        muteHttpExceptions: true
      });
    } catch (_) {}
  }
  if (!relayUrl) return { ok: false, error: 'Missing PUSH_RELAY_URL', totalSubs: 0 };
  var sheet = ss.getSheetByName('PushSubs');
  if (!sheet || sheet.getLastRow() <= 1) return { ok: true, totalSubs: 0, sent: 0 };
  var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
  var subs = [];
  rows.forEach(function(r) {
    if (!r[3]) return;
    if (excludeEndpoint && String(r[0] || '') === String(excludeEndpoint)) return;
    try { subs.push(JSON.parse(r[3])); } catch (_) {}
  });
  if (subs.length === 0) return { ok: true, totalSubs: 0, sent: 0 };
  try {
    var resp = UrlFetchApp.fetch(relayUrl, {
      method: 'post',
      contentType: 'application/json',
      headers: relaySecret ? { 'X-Relay-Secret': relaySecret } : {},
      payload: JSON.stringify({
        subscriptions: subs,
        payload: {
          title: title,
          body: body,
          tag: tag || 'sl-push',
          url: tag === 'sl-unassigned-site'
            ? 'https://rohit430.github.io/vish-contractors-ledger/?action=assign'
            : 'https://rohit430.github.io/vish-contractors-ledger/'
        }
      }),
      muteHttpExceptions: true
    });
    var code = resp.getResponseCode();
    var text = resp.getContentText();
    var parsed = null;
    try { parsed = JSON.parse(text); } catch (_) {}
    return { ok: code >= 200 && code < 300, totalSubs: subs.length, relayStatus: code, relay: parsed || text };
  } catch (err) {
    return { ok: false, totalSubs: subs.length, error: String(err) };
  }
}

function sendAllSlSamples_(ss) {
  var ts = Date.now();
  return [
    dispatchSlPush_(ss, '₹25,000 Client Payment Received', 'Sample Site • Running Bill (UPI)', 'sl-sample-pay-' + ts),
    dispatchSlPush_(ss, 'Budget Warning (90%) — Sample Site', 'Expenses reached ₹45,000 of ₹50,000 budget.', 'sl-sample-budget-' + ts),
    dispatchSlPush_(ss, 'Hajiri Approval Waiting', '2 worker attendance requests waiting for review.', 'sl-sample-hj-' + ts),
    dispatchSlPush_(ss, 'Andheri Doors Updated', '215 of 652 doors marked complete (33%).', 'sl-sample-and-' + ts)
  ];
}

function resetAuth() {
  ScriptApp.invalidateAuth();
}

function sendSampleNotification() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var res = sendAllSlSamples_(ss);
  Logger.log(JSON.stringify(res));
  return res;
}
