/**
 * Google Apps Script for Prashath & Isurika wedding invitation.
 * Sheet: https://docs.google.com/spreadsheets/d/1w1eQWZx3hCyS2x64FyS_FOXlwUQpnJA49GLq5n9SkJo
 *
 * Deploy: Extensions > Apps Script > paste this > Deploy > New deployment
 *   Type: Web app | Execute as: Me | Who has access: Anyone
 * Then paste the /exec URL into SCRIPT_URL in src/App.tsx.
 */
const SPREADSHEET_ID = "1w1eQWZx3hCyS2x64FyS_FOXlwUQpnJA49GLq5n9SkJo";

const SHEETS = {
  rsvp: { name: "RSVP", headers: ["Timestamp", "Name", "Guests", "Attending", "Wish"] },
  wish: { name: "Wishes", headers: ["Timestamp", "Name", "Message"] }
};

function doPost(e) { return handleRequest(e); }
function doGet(e) { return handleRequest(e); }

function getSheet(ss, cfg) {
  let sheet = ss.getSheetByName(cfg.name);
  if (!sheet) sheet = ss.insertSheet(cfg.name);
  const current = sheet.getRange(1, 1, 1, cfg.headers.length).getValues()[0];
  if (current.join("|") !== cfg.headers.join("|")) {
    sheet.getRange(1, 1, 1, cfg.headers.length).setValues([cfg.headers]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function handleRequest(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);
  try {
    const p = (e && e.parameter) || {};
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const now = new Date();

    if (p.formName === "rsvp") {
      const guests = p.Guests || "1";
      getSheet(ss, SHEETS.rsvp).appendRow([
        now, p.Name || "", guests, guests === "0" ? "No" : "Yes", p.Wish || ""
      ]);
      if (p.Wish) getSheet(ss, SHEETS.wish).appendRow([now, p.Name || "", p.Wish]);
    } else if (p.formName === "wish") {
      getSheet(ss, SHEETS.wish).appendRow([now, p.Name || "", p.Message || ""]);
    } else {
      return json({ result: "error", error: "Invalid formName" });
    }
    return json({ result: "success" });
  } catch (err) {
    return json({ result: "error", error: err.message });
  } finally {
    lock.releaseLock();
  }
}
