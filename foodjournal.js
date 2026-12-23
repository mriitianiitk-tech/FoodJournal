/**
 * Food Journal - Two-Way Google Apps Script Sync API
 * Bound to Google Sheet: "Food Journal"
 * Spreadsheet ID: 1NJ7yhIi-ZeDPHzn0fcn8PANNZH2VRpxEplK81fBw-6E
 *
 * SETUP INSTRUCTIONS:
 * 1. Open your "Food Journal" Google Sheet.
 * 2. Go to Extensions -> Apps Script.
 * 3. Delete any starter code in Code.gs and paste this entire script.
 * 4. Click Save (Ctrl+S), then click Deploy -> New deployment.
 * 5. Select type: "Web app".
 *    - Description: Food Journal Sync API v1
 *    - Execute as: Me
 *    - Who has access: Anyone (or Anyone with Google Account if using same browser session)
 * 6. Click Deploy, authorize permissions, and copy the Web App URL (ends in /exec).
 * 7. Open the Food Journal Companion App -> Profile & Sync tab -> paste the URL and click Connect & Sync.
 */

const SHEET_NAMES = {
  FOOD_LOG: 'Food Log',
  PROFILE: 'Profile & Targets',
  WEIGHT_LOG: 'Weight Log',
  FAVORITES: 'Favorites'
};

/**
 * GET endpoint: returns all 4 tabs (or a single tab via ?source=food|profile|weight|favorites)
 * Optional query param: ?days=30 to limit Food Log rows returned.
 */
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const params = (e && e.parameter) ? e.parameter : {};
    const source = (params.source || 'all').toLowerCase();

    const payload = {
      status: 'ok',
      synced_at: new Date().toISOString(),
      spreadsheet_id: ss.getId()
    };

    if (source === 'all' || source === 'food') {
      let rows = readSheetAsObjects_(ss, SHEET_NAMES.FOOD_LOG);
      if (params.date) {
        rows = rows.filter(r => String(r.date) === String(params.date));
      } else if (params.days) {
        const days = parseInt(params.days, 10);
        if (!isNaN(days) && days > 0) {
          const cutoff = new Date();
          cutoff.setDate(cutoff.getDate() - days);
          const cutoffIso = Utilities.formatDate(cutoff, Session.getScriptTimeZone(), 'yyyy-MM-dd');
          rows = rows.filter(r => String(r.date) >= cutoffIso);
        }
      }
      payload.food_log = rows;
    }

    if (source === 'all' || source === 'profile') {
      const profiles = readSheetAsObjects_(ss, SHEET_NAMES.PROFILE);
      payload.profile = profiles.length > 0 ? profiles[0] : {};
    }

    if (source === 'all' || source === 'weight') {
      payload.weight_log = readSheetAsObjects_(ss, SHEET_NAMES.WEIGHT_LOG);
    }

    if (source === 'all' || source === 'favorites') {
      payload.favorites = readSheetAsObjects_(ss, SHEET_NAMES.FAVORITES);
    }

    return jsonResponse_(payload);
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.message });
  }
}

/**
 * POST endpoint: two-way mutations from the Companion Web App.
 * Accepts JSON string body (sent as text/plain to avoid browser CORS preflight).
 * Supported actions:
 *   - add_food       (payload: food item object)
 *   - update_food    (payload: { entry_id, ...fields })
 *   - delete_food    (payload: { entry_id })
 *   - update_profile (payload: profile fields object)
 *   - add_weight     (payload: { date, weight_kg, notes })
 *   - add_favorite   (payload: favorite item object)
 *   - delete_favorite(payload: { fav_id })
 */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const req = JSON.parse(raw);
    const action = req.action;
    const data = req.data || {};
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === 'add_food') {
      const created = appendObjectRow_(ss, SHEET_NAMES.FOOD_LOG, data, 'entry_id', 'FOOD');
      return jsonResponse_({ status: 'ok', action: action, record: created });
    }

    if (action === 'update_food') {
      const updated = updateRowByKey_(ss, SHEET_NAMES.FOOD_LOG, 'entry_id', data.entry_id, data);
      return jsonResponse_({ status: 'ok', action: action, updated: updated });
    }

    if (action === 'delete_food') {
      const deleted = deleteRowByKey_(ss, SHEET_NAMES.FOOD_LOG, 'entry_id', data.entry_id);
      return jsonResponse_({ status: 'ok', action: action, deleted: deleted });
    }

    if (action === 'update_profile') {
      const saved = upsertProfileRow_(ss, SHEET_NAMES.PROFILE, data);
      return jsonResponse_({ status: 'ok', action: action, profile: saved });
    }

    if (action === 'add_weight') {
      const created = appendObjectRow_(ss, SHEET_NAMES.WEIGHT_LOG, data, null, null);
      return jsonResponse_({ status: 'ok', action: action, record: created });
    }

    if (action === 'add_favorite') {
      const created = appendObjectRow_(ss, SHEET_NAMES.FAVORITES, data, 'fav_id', 'FAV');
      return jsonResponse_({ status: 'ok', action: action, record: created });
    }

    if (action === 'delete_favorite') {
      const deleted = deleteRowByKey_(ss, SHEET_NAMES.FAVORITES, 'fav_id', data.fav_id);
      return jsonResponse_({ status: 'ok', action: action, deleted: deleted });
    }

    return jsonResponse_({ status: 'error', message: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.message });
  }
}

/* ======================== HELPERS ======================== */

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function normalizeCellValue_(header, val) {
  if (val instanceof Date) {
    const tz = Session.getScriptTimeZone();
    if (header === 'time') {
      return Utilities.formatDate(val, tz, 'HH:mm');
    }
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  return val;
}

function readSheetAsObjects_(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map(h => String(h).trim());
  const out = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const hasData = row.some(cell => cell !== '' && cell !== null && cell !== undefined);
    if (!hasData) continue;

    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      if (!headers[c]) continue;
      obj[headers[c]] = normalizeCellValue_(headers[c], row[c]);
    }
    out.push(obj);
  }
  return out;
}

function appendObjectRow_(ss, sheetName, data, idKey, idPrefix) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('Sheet not found: ' + sheetName);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());

  const record = Object.assign({}, data);
  if (idKey && !record[idKey]) {
    const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd');
    const seq = String(sheet.getLastRow()).padStart(2, '0');
    record[idKey] = idPrefix + '-' + stamp + '-' + seq;
  }

  const row = headers.map(h => (record[h] !== undefined && record[h] !== null) ? record[h] : '');
  sheet.appendRow(row);
  return record;
}

function updateRowByKey_(ss, sheetName, keyHeader, keyValue, updates) {
  if (!keyValue) throw new Error('Missing key value for update: ' + keyHeader);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('Sheet not found: ' + sheetName);

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) return false;

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map(h => String(h).trim());
  const keyIdx = headers.indexOf(keyHeader);
  if (keyIdx === -1) throw new Error('Header not found: ' + keyHeader);

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][keyIdx]) === String(keyValue)) {
      const updatedRow = headers.map((h, colIdx) => {
        return (updates[h] !== undefined) ? updates[h] : values[i][colIdx];
      });
      sheet.getRange(i + 1, 1, 1, lastCol).setValues([updatedRow]);
      return true;
    }
  }
  return false;
}

function deleteRowByKey_(ss, sheetName, keyHeader, keyValue) {
  if (!keyValue) throw new Error('Missing key value for delete: ' + keyHeader);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('Sheet not found: ' + sheetName);

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) return false;

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map(h => String(h).trim());
  const keyIdx = headers.indexOf(keyHeader);
  if (keyIdx === -1) throw new Error('Header not found: ' + keyHeader);

  for (let i = values.length - 1; i >= 1; i--) {
    if (String(values[i][keyIdx]) === String(keyValue)) {
      sheet.deleteRow(i + 1);
      return true;
    }
  }
  return false;
}

function upsertProfileRow_(ss, sheetName, data) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('Sheet not found: ' + sheetName);

  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  const existingRow = sheet.getLastRow() >= 2 ? sheet.getRange(2, 1, 1, lastCol).getValues()[0] : headers.map(() => '');

  const updatedAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const merged = Object.assign({}, data, { updated_at: updatedAt });

  const newRow = headers.map((h, idx) => {
    if (h === 'bmr_kcal') {
      return '=IF(OR(A2="",B2="",C2=""),"",ROUND(10*B2+6.25*A2-5*C2+IF(D2="Female",-161,5),0))';
    }
    if (h === 'tdee_kcal') {
      return '=IF(G2="","",ROUND(G2*IF(E2="Sedentary",1.2,IF(E2="Lightly Active",1.375,IF(E2="Moderately Active",1.55,IF(E2="Very Active",1.725,1.375)))),0))';
    }
    return (merged[h] !== undefined) ? merged[h] : existingRow[idx];
  });

  sheet.getRange(2, 1, 1, lastCol).setValues([newRow]);
  return readSheetAsObjects_(ss, sheetName)[0] || merged;
}
