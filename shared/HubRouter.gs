/**
 * TrackerHub Universal Google Apps Script Router (Deploy ONCE, Reuse Forever)
 *
 * One-Time Setup (~60 seconds):
 * 1. Open your "TrackerHub Registry" Google Sheet.
 * 2. Click Extensions -> Apps Script.
 * 3. Delete any starter code in Code.gs and paste this entire file.
 * 4. Click Save (Ctrl+S / Cmd+S).
 * 5. Click Deploy -> New deployment -> Select type: Web app.
 *    - Description: TrackerHub Universal API v1
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 6. Click Deploy, authorize when prompted, and copy the Web App URL.
 *
 * Security:
 * - Every app has its own unique slug + access_pin row in the Registry tab.
 * - Requests must provide both a matching active slug AND that app's exact access_pin.
 * - No sheet IDs or PINs are ever returned in responses.
 */

var HUB_REGISTRY_TAB = 'Registry';
var CONFIG_TAB_NAME = 'Config';

function doGet(e) {
  try {
    var params = (e && e.parameter) || {};
    var action = String(params.action || 'state').trim();

    if (action === 'hubPing') {
      return jsonOut_({
        ok: true,
        service: 'TrackerHub',
        version: '1.0',
        serverTime: new Date().toISOString()
      });
    }

    var reg = authenticateApp_(params.slug, params.pin);
    if (!reg) {
      return jsonOut_({ ok: false, error: 'Unauthorized: invalid tracker slug or passcode.' });
    }

    if (action === 'ping') {
      return jsonOut_({
        ok: true,
        slug: reg.slug,
        title: reg.title,
        serverTime: new Date().toISOString()
      });
    }

    var targetSs = SpreadsheetApp.openById(reg.sheet_id);
    return jsonOut_(buildStatePayload_(targetSs, reg));
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var payload = JSON.parse(raw);

    var reg = authenticateApp_(payload.slug, payload.pin);
    if (!reg) {
      return jsonOut_({ ok: false, error: 'Unauthorized: invalid tracker slug or passcode.' });
    }

    var targetSs = SpreadsheetApp.openById(reg.sheet_id);
    var cfg = readConfigMap_(targetSs);
    var tz = cfg.timezone || targetSs.getSpreadsheetTimeZone() || 'America/New_York';

    if (payload.action === 'batch') {
      var ops = payload.ops || [];
      for (var i = 0; i < ops.length; i++) {
        executeOp_(targetSs, ops[i], tz);
      }
    } else {
      executeOp_(targetSs, payload, tz);
    }

    return jsonOut_(buildStatePayload_(targetSs, reg));
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

/* ---------- Registry Authentication ---------- */

function authenticateApp_(slug, pin) {
  var reqSlug = String(slug || '').trim().toLowerCase();
  var reqPin = String(pin || '').trim();
  if (!reqSlug || !reqPin) return null;

  var hubSs = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = hubSs.getSheetByName(HUB_REGISTRY_TAB);
  if (!sheet) throw new Error('Registry tab missing in TrackerHub spreadsheet.');

  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return null;
  var headers = data[0].map(function(h) { return String(h).trim().toLowerCase(); });
  var slugIdx = headers.indexOf('slug');
  var titleIdx = headers.indexOf('title');
  var sheetIdIdx = headers.indexOf('sheet_id');
  var pinIdx = headers.indexOf('access_pin');
  var statusIdx = headers.indexOf('status');

  for (var r = 1; r < data.length; r++) {
    var rowSlug = String(data[r][slugIdx] || '').trim().toLowerCase();
    if (rowSlug !== reqSlug) continue;
    var rowStatus = statusIdx >= 0 ? String(data[r][statusIdx] || 'active').trim().toLowerCase() : 'active';
    if (rowStatus && rowStatus !== 'active') return null;

    var rowPin = String(data[r][pinIdx] || '').trim();
    if (!rowPin || !safeEquals_(rowPin, reqPin)) return null;

    var targetId = String(data[r][sheetIdIdx] || '').trim();
    if (!targetId) throw new Error('Registered app is missing sheet_id.');

    return {
      slug: rowSlug,
      title: titleIdx >= 0 ? String(data[r][titleIdx] || '').trim() : rowSlug,
      sheet_id: targetId
    };
  }
  return null;
}

function safeEquals_(a, b) {
  if (a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) {
    diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  }
  return diff === 0;
}

/* ---------- Generic Table Mutations ---------- */

function executeOp_(ss, op, tz) {
  var action = String(op.action || '').trim();
  switch (action) {
    case 'append':
      handleAppend_(ss, op, tz);
      break;
    case 'update':
      handleUpdate_(ss, op, tz);
      break;
    case 'upsert':
      handleUpsert_(ss, op, tz);
      break;
    case 'softDelete':
      handleToggleDeleted_(ss, op, true);
      break;
    case 'restore':
      handleToggleDeleted_(ss, op, false);
      break;
    case 'hardDelete':
      handleHardDelete_(ss, op);
      break;
    case 'updateConfig':
      handleUpdateConfig_(ss, op);
      break;
    case 'ensureTab':
      handleEnsureTab_(ss, op);
      break;
    default:
      throw new Error('Unknown action: ' + action);
  }
}

function getTabOrThrow_(ss, tabName) {
  var name = String(tabName || '').trim();
  if (!name || name.toLowerCase() === CONFIG_TAB_NAME.toLowerCase()) {
    throw new Error('Invalid target tab: ' + name);
  }
  var sheet = ss.getSheetByName(name);
  if (!sheet) throw new Error('Tab not found: ' + name);
  return sheet;
}

function getHeaders_(sheet) {
  var lastCol = sheet.getLastColumn();
  if (lastCol < 1) throw new Error('Sheet has no header row: ' + sheet.getName());
  return sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h) {
    return String(h || '').trim();
  });
}

function handleAppend_(ss, op, tz) {
  var sheet = getTabOrThrow_(ss, op.tab);
  var headers = getHeaders_(sheet);
  var items = Array.isArray(op.rows) ? op.rows : (op.row ? [op.row] : []);
  if (!items.length) return;

  var valuesToAppend = [];
  for (var i = 0; i < items.length; i++) {
    valuesToAppend.push(buildRowArray_(headers, items[i], tz));
  }
  var startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, valuesToAppend.length, headers.length).setValues(valuesToAppend);
}

function handleUpdate_(ss, op, tz) {
  var sheet = getTabOrThrow_(ss, op.tab);
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) throw new Error('No rows in tab: ' + op.tab);
  var headers = data[0].map(function(h) { return String(h || '').trim(); });
  var idCol = findIdColumnIndex_(headers, op.idCol);
  var targetId = String(op.id || '').trim();
  var patch = op.patch || {};

  for (var r = 1; r < data.length; r++) {
    if (String(data[r][idCol] || '').trim() === targetId) {
      applyPatchToRow_(sheet, r + 1, headers, patch, tz);
      return;
    }
  }
  throw new Error('Row not found (' + targetId + ') in ' + op.tab);
}

function handleUpsert_(ss, op, tz) {
  var sheet = getTabOrThrow_(ss, op.tab);
  var data = sheet.getDataRange().getValues();
  var headers = data[0].map(function(h) { return String(h || '').trim(); });
  var idCol = findIdColumnIndex_(headers, op.idCol);
  var rowObj = op.row || {};
  var idHeader = headers[idCol];
  var targetId = String(rowObj[idHeader] || op.id || '').trim();

  if (targetId) {
    for (var r = 1; r < data.length; r++) {
      if (String(data[r][idCol] || '').trim() === targetId) {
        var rowArr = buildRowArray_(headers, rowObj, tz, data[r]);
        sheet.getRange(r + 1, 1, 1, headers.length).setValues([rowArr]);
        return;
      }
    }
  }
  var newArr = buildRowArray_(headers, rowObj, tz);
  sheet.appendRow(newArr);
}

function handleToggleDeleted_(ss, op, deletedBool) {
  var sheet = getTabOrThrow_(ss, op.tab);
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return;
  var headers = data[0].map(function(h) { return String(h || '').trim(); });
  var idCol = findIdColumnIndex_(headers, op.idCol);
  var delCol = headers.indexOf('deleted');
  if (delCol < 0) throw new Error('Tab "' + op.tab + '" has no "deleted" column.');
  var targetId = String(op.id || '').trim();

  for (var r = 1; r < data.length; r++) {
    if (String(data[r][idCol] || '').trim() === targetId) {
      sheet.getRange(r + 1, delCol + 1).setValue(deletedBool ? 'TRUE' : 'FALSE');
      return;
    }
  }
}

function handleHardDelete_(ss, op) {
  var sheet = getTabOrThrow_(ss, op.tab);
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return;
  var headers = data[0].map(function(h) { return String(h || '').trim(); });
  var idCol = findIdColumnIndex_(headers, op.idCol);
  var targetId = String(op.id || '').trim();

  for (var r = data.length - 1; r >= 1; r--) {
    if (String(data[r][idCol] || '').trim() === targetId) {
      sheet.deleteRow(r + 1);
      return;
    }
  }
}

function handleUpdateConfig_(ss, op) {
  var sheet = ss.getSheetByName(CONFIG_TAB_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG_TAB_NAME);
    sheet.appendRow(['key', 'value']);
  }
  var updates = op.updates || {};
  var data = sheet.getDataRange().getValues();
  var rowByKey = {};
  for (var r = 1; r < data.length; r++) {
    var k = String(data[r][0] || '').trim();
    if (k) rowByKey[k] = r + 1;
  }

  var keys = Object.keys(updates);
  for (var i = 0; i < keys.length; i++) {
    var key = keys[i];
    if (key === 'access_pin') continue;
    var val = formatForSheetWrite_(key, updates[key]);
    if (rowByKey[key]) {
      sheet.getRange(rowByKey[key], 2).setValue(val);
    } else {
      sheet.appendRow([key, val]);
    }
  }
}

function handleEnsureTab_(ss, op) {
  var name = String(op.tab || '').trim();
  if (!name) throw new Error('Missing tab name');
  if (ss.getSheetByName(name)) return;
  var sheet = ss.insertSheet(name);
  if (Array.isArray(op.headers) && op.headers.length) {
    sheet.appendRow(op.headers);
    sheet.setFrozenRows(1);
  }
}

/* ---------- Row Serialization & Normalization ---------- */

function findIdColumnIndex_(headers, preferred) {
  if (preferred) {
    var p = headers.indexOf(preferred);
    if (p >= 0) return p;
  }
  var i1 = headers.indexOf('id');
  if (i1 >= 0) return i1;
  var i2 = headers.indexOf('log_id');
  if (i2 >= 0) return i2;
  return 0;
}

function buildRowArray_(headers, obj, tz, existingRow) {
  var enriched = {};
  var keys = Object.keys(obj || {});
  for (var k = 0; k < keys.length; k++) {
    enriched[keys[k]] = obj[keys[k]];
  }

  // Auto-generate timestamp & local_display when timestamp_iso is used
  if (headers.indexOf('timestamp_iso') >= 0 && enriched.timestamp_iso !== undefined) {
    var iso = normalizeIso_(enriched.timestamp_iso, tz);
    enriched.timestamp_iso = iso;
    if (headers.indexOf('local_display') >= 0 && !enriched.local_display) {
      enriched.local_display = formatLocalDisplay_(iso, tz);
    }
  }

  var out = [];
  for (var c = 0; c < headers.length; c++) {
    var h = headers[c];
    var hasProp = Object.prototype.hasOwnProperty.call(enriched, h);
    var val;
    if (hasProp) {
      val = enriched[h];
    } else if (existingRow) {
      val = existingRow[c];
    } else if ((h === 'id' || h === 'log_id') && !hasProp) {
      val = 'row-' + Date.now() + '-' + Math.floor(Math.random() * 10000);
    } else if (h === 'deleted') {
      val = 'FALSE';
    } else {
      val = '';
    }
    out.push(formatForSheetWrite_(h, val));
  }
  return out;
}

function applyPatchToRow_(sheet, rowNum, headers, patch, tz) {
  var enriched = {};
  var keys = Object.keys(patch || {});
  for (var i = 0; i < keys.length; i++) {
    enriched[keys[i]] = patch[keys[i]];
  }
  if (enriched.timestamp_iso) {
    var iso = normalizeIso_(enriched.timestamp_iso, tz);
    enriched.timestamp_iso = iso;
    if (headers.indexOf('local_display') >= 0 && !enriched.local_display) {
      enriched.local_display = formatLocalDisplay_(iso, tz);
    }
  }
  var patchKeys = Object.keys(enriched);
  for (var j = 0; j < patchKeys.length; j++) {
    var colName = patchKeys[j];
    var colIdx = headers.indexOf(colName);
    if (colIdx >= 0) {
      sheet.getRange(rowNum, colIdx + 1).setValue(formatForSheetWrite_(colName, enriched[colName]));
    }
  }
}

function formatForSheetWrite_(header, val) {
  if (val === null || val === undefined || val === '') return '';
  if (typeof val === 'boolean') return val ? 'TRUE' : 'FALSE';
  if (typeof val === 'number') return isNaN(val) ? '' : val;
  var s = String(val);
  // Prevent Google Sheets from auto-converting dates, times, or leading-zero strings
  if (/^\d{4}-\d{2}-\d{2}/.test(s) || /^\d{1,2}:\d{2}/.test(s) || header === 'local_display' || header === 'fixed_times') {
    return s.charAt(0) === "'" ? s : "'" + s;
  }
  return s;
}

/* ---------- State Reader ---------- */

function buildStatePayload_(ss, reg) {
  var config = readConfigMap_(ss);
  var tz = config.timezone || ss.getSpreadsheetTimeZone() || 'America/New_York';
  var safeConfig = {};
  var cfgKeys = Object.keys(config);
  for (var i = 0; i < cfgKeys.length; i++) {
    if (cfgKeys[i] !== 'access_pin') {
      safeConfig[cfgKeys[i]] = config[cfgKeys[i]];
    }
  }

  var tables = {};
  var sheets = ss.getSheets();
  for (var s = 0; s < sheets.length; s++) {
    var sh = sheets[s];
    var name = sh.getName();
    if (name.toLowerCase() === CONFIG_TAB_NAME.toLowerCase()) continue;
    tables[name] = readTable_(sh, tz);
  }

  return {
    ok: true,
    serverTime: new Date().toISOString(),
    slug: reg.slug,
    title: reg.title,
    sheetUrl: ss.getUrl(),
    config: safeConfig,
    tables: tables
  };
}

function readConfigMap_(ss) {
  var sheet = ss.getSheetByName(CONFIG_TAB_NAME);
  if (!sheet) return {};
  var tz = ss.getSpreadsheetTimeZone() || 'America/New_York';
  var data = sheet.getDataRange().getValues();
  var map = {};
  for (var r = 1; r < data.length; r++) {
    var k = String(data[r][0] || '').trim();
    if (!k) continue;
    var v = data[r][1];
    map[k] = normalizeReadValue_(k, v, tz);
  }
  return map;
}

function readTable_(sheet, tz) {
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  var headers = data[0].map(function(h) { return String(h || '').trim(); });
  var rows = [];

  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    var nonEmpty = false;
    var obj = {};
    for (var c = 0; c < headers.length; c++) {
      var h = headers[c];
      if (!h) continue;
      var val = normalizeReadValue_(h, row[c], tz);
      if (val !== '' && val !== null && val !== undefined) nonEmpty = true;
      obj[h] = val;
    }
    if (nonEmpty) rows.push(obj);
  }
  return rows;
}

function normalizeReadValue_(header, val, tz) {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date) {
    if (val.getFullYear() < 1905) {
      return Utilities.formatDate(val, tz, 'HH:mm');
    }
    if (/date$/i.test(header) || header === 'start_date' || header === 'end_date') {
      return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
    }
    if (header === 'local_display') {
      return Utilities.formatDate(val, tz, 'M/d h:mm a');
    }
    return Utilities.formatDate(val, tz, "yyyy-MM-dd'T'HH:mm:ssXXX");
  }
  if (typeof val === 'boolean') return val;
  if (typeof val === 'number') return val;

  var str = String(val).trim();
  if (header === 'deleted' || header === 'active' || header === 'done' || header === 'settled' || header === 'completed') {
    var upper = str.toUpperCase();
    if (upper === 'TRUE') return true;
    if (upper === 'FALSE') return false;
  }
  return str;
}

function normalizeIso_(isoStr, tz) {
  var d = isoStr ? new Date(isoStr) : new Date();
  if (isNaN(d.getTime())) d = new Date();
  return Utilities.formatDate(d, tz, "yyyy-MM-dd'T'HH:mm:ssXXX");
}

function formatLocalDisplay_(isoStr, tz) {
  var d = new Date(isoStr);
  return Utilities.formatDate(d, tz, 'M/d h:mm a');
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Optional: Run once inside Apps Script editor to verify permissions & Registry tab.
 */
function testHubSetup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var reg = ss.getSheetByName(HUB_REGISTRY_TAB);
  Logger.log('TrackerHub Spreadsheet: ' + ss.getName());
  Logger.log('Registry rows: ' + (reg ? Math.max(0, reg.getLastRow() - 1) : 'MISSING'));
}
