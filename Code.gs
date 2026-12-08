/* Lone Crafts admin backend (Google Apps Script).
   Setup: create/open the target Google Sheet, add this script from Extensions > Apps Script,
   save, run authorize(), grant the requested permissions, then deploy as a web app:
   Execute as: Me; Who has access: Anyone. Save the /exec URL in admin.html.
   For later code changes, deploy a new version of the existing deployment. */
const ADMIN_EMAIL = "lonesalis4@gmail.com";
const CLIENT_ID = "317204988789-vsh6i5hpuhkf7cgddthsuqs4tuvtq0g0.apps.googleusercontent.com";
const SPREADSHEET_PROPERTY = "SPREADSHEET_ID";
const FORM_PAYMENTS_SHEET_ID = "1z2oh4VZC_JlcGIUp0AI_p6OIsRfTaCous-4kEFL_s8o";

function authorize() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Open this Apps Script project from the Google Sheet that will store admin data.");
  PropertiesService.getScriptProperties().setProperty(SPREADSHEET_PROPERTY, ss.getId());
  ensureSheet_(ss, "Profile");
  ensureSheet_(ss, "Bills", ["Bill No", "Date", "Customer", "Phone", "Total", "Data"]);
  ensureSheet_(ss, "Payments", ["Payment ID", "Date", "Name", "Amount", "Mode", "Bill No", "Data"]);
  const response = UrlFetchApp.fetch("https://accounts.google.com/.well-known/openid-configuration");
  if (response.getResponseCode() !== 200) throw new Error("Could not verify UrlFetchApp access.");
  DriveApp.getRootFolder().getName();
  ss.getName();
}

function spreadsheet_() {
  const id = PropertiesService.getScriptProperties().getProperty(SPREADSHEET_PROPERTY);
  if (!id) throw new Error("Run authorize() from the target Google Sheet before deploying the web app.");
  return SpreadsheetApp.openById(id);
}

function ensureSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (headers && sheet.getLastRow() === 0) sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  return sheet;
}

function authed(key) {
  if (typeof key !== "string" || key.indexOf("g:") !== 0) return false;
  const token = key.slice(2);
  const cache = CacheService.getScriptCache();
  const hash = "a" + Utilities.base64Encode(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token)
  );
  if (cache.get(hash)) return true;

  const response = UrlFetchApp.fetch(
    "https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(token),
    { muteHttpExceptions: true }
  );
  if (response.getResponseCode() !== 200) return false;
  const claims = JSON.parse(response.getContentText());
  const expiry = Number(claims.exp);
  const remaining = Number.isFinite(expiry) ?
    expiry - Math.floor(Date.now() / 1000) : Number(claims.expires_in);
  const valid = claims.aud === CLIENT_ID &&
    String(claims.email || "").toLowerCase() === ADMIN_EMAIL.toLowerCase() &&
    String(claims.email_verified) === "true" &&
    remaining > 0;
  if (valid) cache.put(hash, "1", Math.min(300, Math.max(1, Math.floor(remaining - 30))));
  return valid;
}

function out(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}

function findRow(sheet, key) {
  const last = sheet.getLastRow();
  if (!key || last < 2) return -1;
  const index = sheet.getRange(2, 1, last - 1, 1).getValues()
    .map(row => String(row[0])).indexOf(String(key));
  return index < 0 ? -1 : index + 2;
}

function rowsAsJson_(sheet, column, label) {
  const last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, column, last - 1, 1).getValues().map((row, index) => {
    try {
      return JSON.parse(row[0]);
    } catch (error) {
      throw new Error("Invalid JSON in " + label + " row " + (index + 2) + ": " + error.message);
    }
  });
}

function formPayments_() {
  const spreadsheet = SpreadsheetApp.openById(FORM_PAYMENTS_SHEET_ID);
  const sheet = spreadsheet.getSheets().find(candidate => {
    const width = Math.max(1, candidate.getLastColumn());
    const headers = candidate.getRange(1, 1, 1, width).getDisplayValues()[0]
      .map(value => String(value).trim().toLowerCase());
    return headers.some(value => value.includes("amount")) && headers.some(value => value.includes("bill"));
  });
  if (!sheet) throw new Error("Could not find a response tab with Amount and Bill number columns.");
  return sheet.getDataRange().getDisplayValues();
}

function yy() {
  return Utilities.formatDate(new Date(), "Asia/Kolkata", "yy");
}

function doGet() {
  return ContentService.createTextOutput(
    "Lone Crafts admin backend is running. Sign in through the admin panel."
  ).setMimeType(ContentService.MimeType.TEXT);
}

function doPost(event) {
  try {
    if (!event || !event.postData || !event.postData.contents) throw new Error("Missing request body.");
    const request = JSON.parse(event.postData.contents);
    if (!authed(request.key)) return out({ error: "Not allowed" });

    const ss = spreadsheet_();
    const profileSheet = ensureSheet_(ss, "Profile");
    const billsSheet = ensureSheet_(ss, "Bills", ["Bill No", "Date", "Customer", "Phone", "Total", "Data"]);
    const paymentsSheet = ensureSheet_(ss, "Payments", ["Payment ID", "Date", "Name", "Amount", "Mode", "Bill No", "Data"]);
    const action = request.action;

    if (action === "ping") return out({ ok: 1 });
    if (action === "get") {
      const profile = profileSheet.getRange("A1").getValue();
      const verifications = profileSheet.getRange("B1").getValue();
      return out({
        profile: profile ? JSON.parse(profile) : {},
        ver: verifications ? JSON.parse(verifications) : {},
        bills: rowsAsJson_(billsSheet, 6, "Bills"),
        mpay: rowsAsJson_(paymentsSheet, 7, "Payments")
      });
    }
    if (action === "formPayments") return out({ rows: formPayments_() });
    if (action === "img") {
      if (!request.id) throw new Error("Missing Drive file ID.");
      const file = DriveApp.getFileById(String(request.id));
      let blob = request.big ? file.getBlob() : (file.getThumbnail() || file.getBlob());
      if (request.big && blob.getBytes().length > 6000000) blob = file.getThumbnail() || blob;
      return out({
        data: "data:" + blob.getContentType() + ";base64," + Utilities.base64Encode(blob.getBytes())
      });
    }
    if (action !== "saveProfile" && action !== "saveVer" &&
        action !== "saveBill" && action !== "saveMpay" && action !== "delMpay") {
      return out({ error: "Unknown action" });
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      if (action === "saveProfile") {
        if (!request.profile || typeof request.profile !== "object" || Array.isArray(request.profile)) {
          throw new Error("Invalid profile.");
        }
        profileSheet.getRange("A1").setValue(JSON.stringify(request.profile));
        return out({ ok: 1 });
      }
      if (action === "saveVer") {
        if (!request.ver || typeof request.ver !== "object" || Array.isArray(request.ver)) {
          throw new Error("Invalid payment verification data.");
        }
        profileSheet.getRange("B1").setValue(JSON.stringify(request.ver));
        return out({ ok: 1 });
      }
      if (action === "saveBill") {
        const bill = request.bill;
        if (!bill || !bill.cust || !bill.cust.name || !Array.isArray(bill.rows) ||
            !Number.isFinite(Number(bill.total))) throw new Error("Invalid bill data.");
        let row = findRow(billsSheet, bill.no);
        if (row < 0) {
          let sequence = Math.max(1, billsSheet.getLastRow());
          do {
            bill.no = (bill.prefix || "LC") + "-" + yy() + "-" + ("000" + sequence).slice(-4);
            sequence++;
          } while (findRow(billsSheet, bill.no) > 0);
        }
        const values = [bill.no, bill.date || "", bill.cust.name, bill.cust.phone || "",
          Number(bill.total), JSON.stringify(bill)];
        if (row < 0) billsSheet.appendRow(values);
        else billsSheet.getRange(row, 1, 1, values.length).setValues([values]);
        return out({ no: bill.no });
      }
      if (action === "saveMpay") {
        const payment = request.pay;
        if (!payment || !Number.isFinite(Number(payment.amt)) || Number(payment.amt) <= 0) {
          throw new Error("Invalid payment data.");
        }
        let row = findRow(paymentsSheet, payment.id);
        if (row < 0) {
          let sequence = Math.max(1, paymentsSheet.getLastRow());
          do {
            payment.id = "PAY-" + yy() + "-" + ("0000" + sequence).slice(-4);
            sequence++;
          } while (findRow(paymentsSheet, payment.id) > 0);
        }
        const values = [payment.id, payment.date || "", payment.name || "", Number(payment.amt),
          payment.mode || "", payment.bill || "", JSON.stringify(payment)];
        if (row < 0) paymentsSheet.appendRow(values);
        else paymentsSheet.getRange(row, 1, 1, values.length).setValues([values]);
        return out({ id: payment.id });
      }
      const row = findRow(paymentsSheet, request.id);
      if (row > 0) paymentsSheet.deleteRow(row);
      return out({ ok: 1 });
    } finally {
      lock.releaseLock();
    }
  } catch (error) {
    return out({ error: String(error.message || error) });
  }
}
