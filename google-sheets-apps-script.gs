// Google Apps Script — deploy as Web App and set the URL in index.html (GOOGLE_SHEETS_WEBAPP_URL)
// Set SECRET_TOKEN below to match index.html's GOOGLE_SHEETS_SECRET
const SPREADSHEET_ID = "1WjbpUihF527RiBqkKDsXl5P2l9iWkHMiXMOsI_-QK3U"; // set to your Spreadsheet ID or leave placeholder to use Active Spreadsheet
const SHEET_NAME = "Sheet1"; // sheet/tab name to use

function getSecretToken() {
  try {
    const prop = PropertiesService.getScriptProperties().getProperty("GOOGLE_SHEETS_SECRET");
    return prop && prop.length ? prop : "replace_with_a_random_token";
  } catch (e) {
    return "replace_with_a_random_token";
  }
}

// add a small helper to safely decode URL-encoded params (handles '+' -> ' ' and ignores errors)
function decodeParam(val) {
  if (val === undefined || val === null) return "";
  try {
    return decodeURIComponent(String(val).replace(/\+/g, ' '));
  } catch (e) {
    return String(val);
  }
}

// helper to return JSON or JSONP (if callback provided)
function respond(obj, statusCode, callback) {
  const body = JSON.stringify(obj);
  if (callback && String(callback).trim()) {
    const js = (callback + "(" + body + ");");
    const resp = ContentService.createTextOutput(js);
    resp.setMimeType(ContentService.MimeType.JAVASCRIPT);
    return resp;
  } else {
    const resp = ContentService.createTextOutput(body);
    resp.setMimeType(ContentService.MimeType.JSON);
    if (statusCode) obj._status = statusCode; // keep status visible in JSON
    return resp;
  }
}

function doGet(e) {
  try {
    const action = (e.parameter.action || "").toLowerCase();
    const callback = e.parameter.callback || "";
    // decode secret in case client encoded it in URL
    const secret = decodeParam(e.parameter.secret || "");
    if (secret !== getSecretToken()) return respond({ isOk: false, error: "Unauthorized" }, 401, callback);

    // Support list via GET (same as before)
    if (action === "list") {
      const sheet = getSheet();
      const rows = sheet.getDataRange().getValues();
      const headers = rows.shift();
      const data = rows.map(r => rowToObject(headers, r));
      return respond(data, 200, callback);
    }

    // Support create/update via GET for JSONP clients (player passed as encoded JSON in 'player' param)
    if (action === "create" || action === "update") {
      const playerRaw = decodeParam(e.parameter.player || "");
      let player = {};
      try {
        player = playerRaw ? JSON.parse(playerRaw) : {};
      } catch (err) {
        return respond({ isOk: false, error: "Invalid player JSON" }, 400, callback);
      }

      if (!player || !player.player_name) return respond({ isOk: false, error: "Missing player_name" }, 400, callback);

      const sheet = getSheet();

      if (action === "create") {
        const row = [
          player.player_name,
          Number(player.completed_count || 0),
          Number(player.current_sloka || 0),
          player.last_updated || new Date().toISOString(),
          Number(player.total_sessions || 1)
        ];
        sheet.appendRow(row);
        return respond({ isOk: true, data: player }, 200, callback);
      } else if (action === "update") {
        const values = sheet.getDataRange().getValues();
        const headers = values.shift();
        const nameIdx = headers.indexOf("player_name");
        if (nameIdx === -1) return respond({ isOk: false, error: "Header 'player_name' not found" }, 500, callback);

        // find row
        let foundRow = -1;
        for (let i = 0; i < values.length; i++) {
          if (String(values[i][nameIdx]).toLowerCase() === String(player.player_name).toLowerCase()) {
            foundRow = i + 2; // +2 because header row shifted and sheet is 1-indexed
            break;
          }
        }

        if (foundRow === -1) {
          const newRow = [
            player.player_name,
            Number(player.completed_count || 0),
            Number(player.current_sloka || 0),
            player.last_updated || new Date().toISOString(),
            Number(player.total_sessions || 1)
          ];
          sheet.appendRow(newRow);
          return respond({ isOk: true, data: player, created: true }, 200, callback);
        } else {
          const updates = [
            player.player_name,
            Number(player.completed_count || 0),
            Number(player.current_sloka || 0),
            player.last_updated || new Date().toISOString(),
            Number(player.total_sessions || 1)
          ];
          sheet.getRange(foundRow, 1, 1, updates.length).setValues([updates]);
          return respond({ isOk: true, data: player, updated: true }, 200, callback);
        }
      }
    }

    return respond({ isOk: false, error: "Invalid action" }, 400, callback);
  } catch (err) {
    return respond({ isOk: false, error: String(err) }, 500, e.parameter.callback || "");
  }
}

function doPost(e) {
  try {
    const payload = e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
    const action = (payload.action || "").toLowerCase();
    // decode secret from payload (no-op if not encoded)
    const secret = decodeParam(payload.secret || "");
    if (secret !== getSecretToken()) return jsonResponse({ isOk: false, error: "Unauthorized" }, 401);

    if (action === "create") {
      const player = payload.player;
      if (!player || !player.player_name) return jsonResponse({ isOk: false, error: "Missing player_name" }, 400);
      const sheet = getSheet();
      const headers = getHeaders();
      // append row
      const row = [
        player.player_name,
        Number(player.completed_count || 0),
        Number(player.current_sloka || 0),
        player.last_updated || new Date().toISOString(),
        Number(player.total_sessions || 1)
      ];
      sheet.appendRow(row);
      return jsonResponse({ isOk: true, data: player });
    } else if (action === "update") {
      const player = payload.player;
      if (!player || !player.player_name) return jsonResponse({ isOk: false, error: "Missing player_name" }, 400);
      const sheet = getSheet();
      const values = sheet.getDataRange().getValues();
      const headers = values.shift();
      const nameIdx = headers.indexOf("player_name");
      if (nameIdx === -1) return jsonResponse({ isOk: false, error: "Header 'player_name' not found" }, 500);

      // find row
      let foundRow = -1;
      for (let i = 0; i < values.length; i++) {
        if (String(values[i][nameIdx]).toLowerCase() === String(player.player_name).toLowerCase()) {
          foundRow = i + 2; // +2 because header row shifted and sheet is 1-indexed
          break;
        }
      }

      if (foundRow === -1) {
        // create if not found
        const newRow = [
          player.player_name,
          Number(player.completed_count || 0),
          Number(player.current_sloka || 0),
          player.last_updated || new Date().toISOString(),
          Number(player.total_sessions || 1)
        ];
        sheet.appendRow(newRow);
        return jsonResponse({ isOk: true, data: player, created: true });
      } else {
        // update existing row cells
        const mapping = {
          player_name: 1,
          completed_count: 2,
          current_sloka: 3,
          last_updated: 4,
          total_sessions: 5
        };
        // prepare new values row by row
        const updates = [
          player.player_name,
          Number(player.completed_count || 0),
          Number(player.current_sloka || 0),
          player.last_updated || new Date().toISOString(),
          Number(player.total_sessions || 1)
        ];
        sheet.getRange(foundRow, 1, 1, updates.length).setValues([updates]);
        return jsonResponse({ isOk: true, data: player, updated: true });
      }
    }

    return jsonResponse({ isOk: false, error: "Invalid action" }, 400);
  } catch (err) {
    return jsonResponse({ isOk: false, error: String(err) }, 500);
  }
}

/* Helpers */
function getSheet() {
  // Open target spreadsheet by ID if provided, otherwise fallback to active spreadsheet
  const ss = (SPREADSHEET_ID && SPREADSHEET_ID !== "replace_with_spreadsheet_id")
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();

  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    // create the sheet/tab if it doesn't exist
    sheet = ss.insertSheet(SHEET_NAME);
  }

  // Ensure headers exist and are set in the first row
  const headers = getHeaders();
  const lastCol = headers.length;
  const maxCols = sheet.getMaxColumns();

  // Ensure the sheet has enough columns
  if (maxCols < lastCol) {
    const toAdd = lastCol - maxCols;
    if (maxCols === 0) {
      sheet.insertColumns(1, toAdd);
    } else {
      sheet.insertColumnsAfter(maxCols, toAdd);
    }
  }

  // Read current first row (safe now that we've ensured enough columns)
  const currentHeadersRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0] || [];

  // Compare and set headers if missing or different
  let needSet = false;
  if (!currentHeadersRow || currentHeadersRow.length === 0) {
    needSet = true;
  } else {
    for (let i = 0; i < lastCol; i++) {
      if (String((currentHeadersRow[i] || "")).trim() !== String(headers[i]).trim()) {
        needSet = true;
        break;
      }
    }
  }

  if (needSet) {
    sheet.getRange(1, 1, 1, lastCol).setValues([headers]);
  }

  return sheet;
}

function getHeaders() {
  return ["player_name", "completed_count", "current_sloka", "last_updated", "total_sessions"];
}

function rowToObject(headers, row) {
  const obj = {};
  for (let i = 0; i < headers.length; i++) {
    obj[headers[i]] = row[i];
  }
  return obj;
}

function jsonResponse(obj, statusCode) {
  // include returned status code in JSON so clients can inspect it (Apps Script ContentService can't set HTTP status)
  if (statusCode) obj._status = statusCode;
  const resp = ContentService.createTextOutput(JSON.stringify(obj));
  resp.setMimeType(ContentService.MimeType.JSON);
  return resp;
}

//deplymentid AKfycbyUfPRJ1ouRfFUl_Z9h9HTP9oLbbm9-zP8NztITIMKYBpRS3QoCyN3QvaaVa5ZJScaqkw
//web app url https://script.google.com/macros/s/AKfycbxGV6gZvFu1ZL-GGv9UXJl2ndKmXI-MxjquQ8ExOCaZQsbG4kwBREVm__Q_aaOsmTEpEw/exec
