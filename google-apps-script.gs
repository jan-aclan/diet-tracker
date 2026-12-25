/**
 * Diet Tracker <-> Google Sheets "Inventory" Sync Bridge
 *
 * SETUP (one-time, ~3 minutes):
 * 1. Open your Diet Calculator Google Sheet.
 * 2. Make sure the "Inventory" tab has an "ID" column header in Row 1
 *    (anywhere in Row 1 works! e.g. Column H next to Calories).
 * 3. Click Extensions -> Apps Script.
 * 4. Delete any starter code, paste this entire file, and change SYNC_TOKEN
 *    below to your own secret passphrase.
 * 5. Click Save (disk icon).
 * 6. Click Deploy -> New deployment -> gear icon -> Web app:
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 7. Click Deploy -> Authorize access (if prompted: Advanced -> Go to project (unsafe) -> Allow).
 * 8. Copy the Web app URL and paste it + your SYNC_TOKEN into Diet Tracker -> Goals -> Google Sheet Sync.
 */

const SHEET_NAME = 'Inventory';
const SYNC_TOKEN = 'CHANGE_ME_TO_YOUR_PASSPHRASE';

const DEFAULT_HEADERS = ['ID', 'Amount', 'Name', 'Category', 'Protein', 'Fiber', 'Carbohydrates', 'Calories'];

function parseNum(val) {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  const cleaned = String(val || '').replace(/[^0-9.\-]/g, '');
  const n = parseFloat(cleaned);
  return isNaN(n) ? 0 : n;
}

function getHeaderMap(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), DEFAULT_HEADERS.length);
  const rawHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const map = {};
  rawHeaders.forEach((h, idx) => {
    const key = String(h || '').trim().toLowerCase();
    if (key) map[key] = idx;
  });
  return { rawHeaders, map };
}

function findCol(map, aliases) {
  for (const name of aliases) {
    if (map.hasOwnProperty(name)) return map[name];
  }
  return -1;
}

function jsonOutput(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getAuthorized(token) {
  return SYNC_TOKEN && SYNC_TOKEN !== 'CHANGE_ME_TO_YOUR_PASSPHRASE' && token === SYNC_TOKEN;
}

function doGet(e) {
  try {
    const token = (e && e.parameter && e.parameter.token) || '';
    if (!getAuthorized(token)) {
      return jsonOutput({ ok: false, error: 'Invalid passphrase (or SYNC_TOKEN not set in Apps Script).' });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      return jsonOutput({ ok: false, error: 'Sheet tab "' + SHEET_NAME + '" not found.' });
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return jsonOutput({ ok: true, foods: [], syncedAt: new Date().toISOString() });
    }

    const { map } = getHeaderMap(sheet);
    const idCol = findCol(map, ['id']);
    const amtCol = findCol(map, ['amount', 'serving', 'serving size']);
    const nameCol = findCol(map, ['name', 'item', 'food']);
    const catCol = findCol(map, ['category']);
    const proCol = findCol(map, ['protein']);
    const fibCol = findCol(map, ['fiber']);
    const carbCol = findCol(map, ['carbohydrates', 'carbs']);
    const calCol = findCol(map, ['calories', 'cal']);

    if (nameCol < 0) {
      return jsonOutput({ ok: false, error: 'Could not find a "Name" column header in Row 1.' });
    }

    const lastCol = sheet.getLastColumn();
    const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
    const foods = [];
    const generatedIds = [];

    values.forEach((row, i) => {
      const name = String(row[nameCol] || '').trim();
      if (!name) return; // skip empty/template rows

      let id = idCol >= 0 ? String(row[idCol] || '').trim() : '';
      if (!id) {
        id = 'food-' + Date.now() + '-' + Math.random().toString(36).slice(2, 6);
        if (idCol >= 0) generatedIds.push({ rowNum: i + 2, id });
      }

      foods.push({
        id: id,
        name: name,
        serving: amtCol >= 0 ? String(row[amtCol] || '').trim() : '',
        category: catCol >= 0 ? (String(row[catCol] || '').trim() || 'Uncategorized') : 'Uncategorized',
        protein: proCol >= 0 ? parseNum(row[proCol]) : 0,
        fiber: fibCol >= 0 ? parseNum(row[fibCol]) : 0,
        carbs: carbCol >= 0 ? parseNum(row[carbCol]) : 0,
        calories: calCol >= 0 ? parseNum(row[calCol]) : 0
      });
    });

    // Save auto-generated IDs back to the Sheet so future renames stay linked
    generatedIds.forEach((entry) => {
      sheet.getRange(entry.rowNum, idCol + 1).setValue(entry.id);
    });

    return jsonOutput({ ok: true, foods: foods, syncedAt: new Date().toISOString() });
  } catch (err) {
    return jsonOutput({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const bodyText = (e && e.postData && e.postData.contents) || '{}';
    const payload = JSON.parse(bodyText);

    if (!getAuthorized(payload.token || '')) {
      return jsonOutput({ ok: false, error: 'Invalid passphrase (or SYNC_TOKEN not set in Apps Script).' });
    }

    const foods = Array.isArray(payload.foods) ? payload.foods : null;
    if (!foods) {
      return jsonOutput({ ok: false, error: 'Missing foods list.' });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      return jsonOutput({ ok: false, error: 'Sheet tab "' + SHEET_NAME + '" not found.' });
    }

    let { rawHeaders, map } = getHeaderMap(sheet);

    // Ensure an ID column exists (adds it at the end if missing)
    let idCol = findCol(map, ['id']);
    if (idCol < 0) {
      idCol = rawHeaders.length;
      sheet.getRange(1, idCol + 1).setValue('ID');
      rawHeaders.push('ID');
      map['id'] = idCol;
    }

    const amtCol = findCol(map, ['amount', 'serving', 'serving size']);
    const nameCol = findCol(map, ['name', 'item', 'food']);
    const catCol = findCol(map, ['category']);
    const proCol = findCol(map, ['protein']);
    const fibCol = findCol(map, ['fiber']);
    const carbCol = findCol(map, ['carbohydrates', 'carbs']);
    const calCol = findCol(map, ['calories', 'cal']);

    const width = Math.max(sheet.getLastColumn(), rawHeaders.length);
    const outRows = foods.map((f) => {
      const row = new Array(width).fill('');
      if (idCol >= 0) row[idCol] = String(f.id || '');
      if (amtCol >= 0) row[amtCol] = String(f.serving || '');
      if (nameCol >= 0) row[nameCol] = String(f.name || '');
      if (catCol >= 0) row[catCol] = String(f.category || '');
      if (proCol >= 0) row[proCol] = Number(f.protein || 0);
      if (fibCol >= 0) row[fibCol] = Number(f.fiber || 0);
      if (carbCol >= 0) row[carbCol] = Number(f.carbs || 0);
      if (calCol >= 0) row[calCol] = Number(f.calories || 0);
      return row;
    });

    // Clear old data rows below Row 1 (keeps Row 1 headers & formatting!)
    const prevLastRow = sheet.getLastRow();
    if (prevLastRow > 1) {
      sheet.getRange(2, 1, prevLastRow - 1, width).clearContent();
    }

    // Write new rows
    if (outRows.length > 0) {
      sheet.getRange(2, 1, outRows.length, width).setValues(outRows);
    }

    return jsonOutput({
      ok: true,
      count: outRows.length,
      syncedAt: new Date().toISOString()
    });
  } catch (err) {
    return jsonOutput({ ok: false, error: String(err) });
  }
}
