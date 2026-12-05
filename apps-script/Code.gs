/**
 * Huffath Raw-Sheets Exporter & Firebase Firestore Sync
 * ----------------------------------------------------
 * Exports EVERY sheet tab in the spreadsheet as a clean 2D table to Cloud Firestore.
 * All parsing, grading, points, attendance, and settings logic runs in index.html,
 * so adding new sheets or changing formulas never requires editing Apps Script again.
 *
 * Authentication:
 * Uses a dedicated Firebase Auth sync account whose password is stored securely in
 * Apps Script Project Settings -> Script Properties as FIREBASE_SYNC_PASSWORD.
 * Firestore Security Rules restrict writes exclusively to that sync account UID.
 */

const SHEET_ID = "1ScgxyWtvpp3GLszXVMHVpUAEP59akTbVSErms8YfsCw";
const FIREBASE_PROJECT_ID = "huffath-forqan-2026";
const FIREBASE_WEB_API_KEY = "AIzaSyC4bbP3fhtTXADqHdPqS6WBxD-0G93hT64";
const FIREBASE_SYNC_EMAIL = "sync@huffath-forqan.app";
const FIRESTORE_BASE_URL =
  "https://firestore.googleapis.com/v1/projects/" +
  FIREBASE_PROJECT_ID +
  "/databases/(default)/documents";

let cachedFirebaseIdToken = null;

/* ==========================
   SPREADSHEET MENU
========================== */
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu("Huffath Sync")
      .addItem("Sync to Firebase Now", "forceSyncToFirebase")
      .addSeparator()
      .addItem("Enable Auto-Sync (every 5 min)", "setupAutoSync")
      .addItem("Disable Auto-Sync", "removeAutoSync")
      .addToUi();
  } catch (e) {
    // Ignore when executed outside container-bound UI context
  }
}

/* ==========================
   RAW TABLE EXTRACTION
========================== */
function normalizeCellValue(val, timeZone) {
  if (val === null || val === undefined || val === "") {
    return "";
  }
  if (val instanceof Date) {
    return Utilities.formatDate(val, timeZone, "yyyy-MM-dd");
  }
  if (typeof val === "boolean" || typeof val === "number") {
    return val;
  }
  return val.toString();
}

function trimTable(rows) {
  const trimmedRows = rows.map(function (row) {
    let end = row.length;
    while (end > 0 && (row[end - 1] === "" || row[end - 1] === null || row[end - 1] === undefined)) {
      end--;
    }
    return row.slice(0, end);
  });

  let rowEnd = trimmedRows.length;
  while (rowEnd > 0 && trimmedRows[rowEnd - 1].length === 0) {
    rowEnd--;
  }
  return trimmedRows.slice(0, rowEnd);
}

function exportAllSheetsRaw() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const timeZone = ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
  const sheets = ss.getSheets();
  const exported = [];

  sheets.forEach(function (sheet, index) {
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    let rows = [];

    if (lastRow > 0 && lastCol > 0) {
      const rawValues = sheet.getRange(1, 1, lastRow, lastCol).getValues();
      const normalized = rawValues.map(function (row) {
        return row.map(function (cell) {
          return normalizeCellValue(cell, timeZone);
        });
      });
      rows = trimTable(normalized);
    }

    const colCount = rows.reduce(function (max, r) {
      return Math.max(max, r.length);
    }, 0);

    exported.push({
      id: "sheet_" + sheet.getSheetId(),
      gid: sheet.getSheetId(),
      name: sheet.getName(),
      order: index,
      rowCount: rows.length,
      colCount: colCount,
      rows: rows
    });
  });

  return {
    generatedAt: new Date().toISOString(),
    version: 6,
    format: "raw-sheets-v1",
    sheets: exported
  };
}

/* ==========================
   HASHING (SKIP UNCHANGED)
========================== */
function computePayloadHash(sheets) {
  const canonical = JSON.stringify(
    sheets.map(function (s) {
      return { id: s.id, name: s.name, order: s.order, rows: s.rows };
    })
  );
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    canonical,
    Utilities.Charset.UTF_8
  );
  return digest
    .map(function (b) {
      const v = (b < 0 ? b + 256 : b).toString(16);
      return v.length === 1 ? "0" + v : v;
    })
    .join("");
}

/* ==========================
   FIREBASE AUTH & FIRESTORE REST
========================== */
function getFirebaseIdToken() {
  if (cachedFirebaseIdToken) {
    return cachedFirebaseIdToken;
  }

  const password = PropertiesService.getScriptProperties().getProperty("FIREBASE_SYNC_PASSWORD");
  if (!password) {
    throw new Error(
      "Missing Script Property FIREBASE_SYNC_PASSWORD. Add it in Project Settings -> Script Properties."
    );
  }

  const authUrl =
    "https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key=" +
    encodeURIComponent(FIREBASE_WEB_API_KEY);

  const response = UrlFetchApp.fetch(authUrl, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify({
      email: FIREBASE_SYNC_EMAIL,
      password: password,
      returnSecureToken: true
    }),
    muteHttpExceptions: true
  });

  const code = response.getResponseCode();
  const body = response.getContentText();
  if (code < 200 || code >= 300) {
    throw new Error("Firebase Auth sign-in failed (" + code + "): " + body);
  }

  const parsed = JSON.parse(body);
  cachedFirebaseIdToken = parsed.idToken;
  return cachedFirebaseIdToken;
}

function firestoreRequest(method, path, payload) {
  const token = getFirebaseIdToken();
  const options = {
    method: method,
    contentType: "application/json",
    headers: {
      Authorization: "Bearer " + token
    },
    muteHttpExceptions: true
  };
  if (payload !== undefined && payload !== null) {
    options.payload = JSON.stringify(payload);
  }

  const url = FIRESTORE_BASE_URL + "/" + path;
  const response = UrlFetchApp.fetch(url, options);
  const code = response.getResponseCode();
  const body = response.getContentText();

  if (code < 200 || code >= 300) {
    throw new Error("Firestore " + method + " " + path + " failed (" + code + "): " + body);
  }
  return body ? JSON.parse(body) : {};
}

function writeSheetDoc(sheetObj, generatedAt) {
  const doc = {
    fields: {
      gid: { integerValue: String(sheetObj.gid) },
      name: { stringValue: sheetObj.name },
      order: { integerValue: String(sheetObj.order) },
      rowCount: { integerValue: String(sheetObj.rowCount) },
      colCount: { integerValue: String(sheetObj.colCount) },
      rowsJson: { stringValue: JSON.stringify(sheetObj.rows) },
      updatedAt: { stringValue: generatedAt }
    }
  };
  firestoreRequest("patch", "sheets/" + encodeURIComponent(sheetObj.id), doc);
}

function writeMetaDoc(generatedAt, hash, sheets) {
  const sheetIds = sheets.map(function (s) {
    return { stringValue: s.id };
  });
  const sheetNames = sheets.map(function (s) {
    return { stringValue: s.name };
  });

  const doc = {
    fields: {
      generatedAt: { stringValue: generatedAt },
      version: { integerValue: "6" },
      format: { stringValue: "raw-sheets-v1" },
      hash: { stringValue: hash },
      sheetCount: { integerValue: String(sheets.length) },
      sheetIds: { arrayValue: { values: sheetIds } },
      sheetNames: { arrayValue: { values: sheetNames } }
    }
  };
  firestoreRequest("patch", "meta/latest", doc);
}

function cleanupRemovedSheets(currentSheetIds) {
  const props = PropertiesService.getScriptProperties();
  const prevRaw = props.getProperty("LAST_SYNC_SHEET_IDS");
  if (!prevRaw) return;

  let prevIds = [];
  try {
    prevIds = JSON.parse(prevRaw);
  } catch (e) {
    return;
  }

  const currentSet = {};
  currentSheetIds.forEach(function (id) {
    currentSet[id] = true;
  });

  prevIds.forEach(function (oldId) {
    if (!currentSet[oldId]) {
      try {
        firestoreRequest("delete", "sheets/" + encodeURIComponent(oldId), null);
      } catch (e) {
        Logger.log("Warning: failed deleting removed sheet doc " + oldId + ": " + e.message);
      }
    }
  });
}

/* ==========================
   SYNC ENTRYPOINTS
========================== */
function syncToFirebase(force) {
  cachedFirebaseIdToken = null;
  const exported = exportAllSheetsRaw();
  const hash = computePayloadHash(exported.sheets);
  const props = PropertiesService.getScriptProperties();
  const lastHash = props.getProperty("LAST_SYNC_HASH");

  if (!force && lastHash === hash) {
    Logger.log("No sheet changes detected; skipping Firestore write.");
    return { synced: false, reason: "unchanged", sheetCount: exported.sheets.length };
  }

  exported.sheets.forEach(function (sheetObj) {
    writeSheetDoc(sheetObj, exported.generatedAt);
  });

  const currentIds = exported.sheets.map(function (s) {
    return s.id;
  });

  cleanupRemovedSheets(currentIds);
  writeMetaDoc(exported.generatedAt, hash, exported.sheets);

  props.setProperty("LAST_SYNC_HASH", hash);
  props.setProperty("LAST_SYNC_SHEET_IDS", JSON.stringify(currentIds));

  Logger.log(
    "Synced " + exported.sheets.length + " sheets to Firestore (" + FIREBASE_PROJECT_ID + ") at " + exported.generatedAt
  );
  return { synced: true, sheetCount: exported.sheets.length, generatedAt: exported.generatedAt };
}

function syncIfChanged() {
  return syncToFirebase(false);
}

function forceSyncToFirebase() {
  const res = syncToFirebase(true);
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      "Synced " + res.sheetCount + " sheets to Firebase!",
      "Huffath Sync",
      5
    );
  } catch (e) {}
  return res;
}

/* ==========================
   TRIGGER MANAGEMENT
========================== */
function setupAutoSync() {
  removeAutoSync();
  ScriptApp.newTrigger("syncIfChanged")
    .timeBased()
    .everyMinutes(5)
    .create();
  Logger.log("Auto-sync trigger created (every 5 minutes).");
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      "Auto-sync enabled (checks every 5 minutes).",
      "Huffath Sync",
      5
    );
  } catch (e) {}
}

function removeAutoSync() {
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() === "syncIfChanged") {
      ScriptApp.deleteTrigger(trigger);
    }
  });
}

/* ==========================
   OPTIONAL HTTP FALLBACK
========================== */
function doGet() {
  return ContentService.createTextOutput(JSON.stringify(exportAllSheetsRaw()))
    .setMimeType(ContentService.MimeType.JSON);
}
