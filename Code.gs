/* LONE CRAFTS ADMIN BACKEND v3 (Google Apps Script) - Google login only
   UPDATE STEPS:
   1) Paste this whole file over the old code and tap Save.
   2) Pick the function "authorize" in the toolbar and tap Run. Allow ALL permissions
      (Advanced > Go to project > Allow). This lets the panel show photos without Drive prompts.
   3) Deploy > Manage deployments > pencil icon > Version: "New version" > Deploy.
      Never choose "New deployment", so your link stays the same.
   Tabs "Profile", "Bills" and "Payments" are created automatically in this sheet. */
const ADMIN_EMAIL = "lonesalis4@gmail.com";
const CLIENT_ID = "317204988789-vsh6i5hpuhkf7cgddthsuqs4tuvtq0g0.apps.googleusercontent.com";

function authorize() {
  UrlFetchApp.fetch("https://oauth2.googleapis.com/tokeninfo?id_token=x", { muteHttpExceptions: true });
  SpreadsheetApp.getActive().getName();
  DriveApp.getRootFolder().getName();
  CacheService.getScriptCache().put("t", "1", 5);
}
function authed(key) {
  if (!key || key.indexOf("g:") !== 0) return false;
  const tok = key.slice(2), cache = CacheService.getScriptCache();
  const h = "a" + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, tok));
  if (cache.get(h)) return true;
  const r = UrlFetchApp.fetch("https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(tok), { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) return false;
  const t = JSON.parse(r.getContentText());
  const ok = t.aud === CLIENT_ID && t.email === ADMIN_EMAIL && String(t.email_verified) === "true";
  if (ok) cache.put(h, "1", 300);
  return ok;
}
function sh(n, head) {
  const s = SpreadsheetApp.getActive();
  let x = s.getSheetByName(n);
  if (!x) { x = s.insertSheet(n); if (head) x.appendRow(head); }
  return x;
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function findRow(S, key) {
  const n = S.getLastRow();
  if (!key || n < 2) return -1;
  const i = S.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0])).indexOf(String(key));
  return i < 0 ? -1 : i + 2;
}
function yy() { return Utilities.formatDate(new Date(), "Asia/Kolkata", "yy"); }

function doPost(e) {
  try {
    const q = JSON.parse(e.postData.contents);
    if (!authed(q.key)) return out({ error: "Not allowed" });
    const P = sh("Profile"), B = sh("Bills", ["Bill No", "Date", "Customer", "Phone", "Total", "Data"]),
      M = sh("Payments", ["Payment ID", "Date", "Name", "Amount", "Mode", "Bill No", "Data"]);
    const a = q.action;
    if (a === "ping") return out({ ok: 1 });
    if (a === "get") {
      const nb = B.getLastRow(), nm = M.getLastRow(), p = P.getRange("A1").getValue(), v = P.getRange("B1").getValue();
      return out({
        profile: p ? JSON.parse(p) : {}, ver: v ? JSON.parse(v) : {},
        bills: nb > 1 ? B.getRange(2, 6, nb - 1, 1).getValues().map(r => JSON.parse(r[0])) : [],
        mpay: nm > 1 ? M.getRange(2, 7, nm - 1, 1).getValues().map(r => JSON.parse(r[0])) : []
      });
    }
    if (a === "saveProfile") { P.getRange("A1").setValue(JSON.stringify(q.profile)); return out({ ok: 1 }); }
    if (a === "saveVer") { P.getRange("B1").setValue(JSON.stringify(q.ver)); return out({ ok: 1 }); }
    if (a === "img") {
      const f = DriveApp.getFileById(q.id);
      let b = q.big ? f.getBlob() : (f.getThumbnail() || f.getBlob());
      if (q.big && b.getBytes().length > 6000000) b = f.getThumbnail() || b;
      return out({ data: "data:" + b.getContentType() + ";base64," + Utilities.base64Encode(b.getBytes()) });
    }
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      if (a === "saveBill") {
        const b = q.bill; let row = findRow(B, b.no);
        if (row < 0) { let n = B.getLastRow(); do { b.no = (b.prefix || "LC") + "-" + yy() + "-" + ("000" + n).slice(-4); n++; } while (findRow(B, b.no) > 0); }
        const vals = [b.no, b.date, b.cust.name, b.cust.phone, b.total, JSON.stringify(b)];
        if (row < 0) B.appendRow(vals); else B.getRange(row, 1, 1, 6).setValues([vals]);
        return out({ no: b.no });
      }
      if (a === "saveMpay") {
        const p = q.pay; let row = findRow(M, p.id);
        if (row < 0) { let n = M.getLastRow(); do { p.id = "PAY-" + yy() + "-" + ("0000" + n).slice(-4); n++; } while (findRow(M, p.id) > 0); }
        const vals = [p.id, p.date, p.name, p.amt, p.mode, p.bill, JSON.stringify(p)];
        if (row < 0) M.appendRow(vals); else M.getRange(row, 1, 1, 7).setValues([vals]);
        return out({ id: p.id });
      }
      if (a === "delMpay") { const row = findRow(M, q.id); if (row > 0) M.deleteRow(row); return out({ ok: 1 }); }
    } finally { lock.releaseLock(); }
    return out({ error: "Unknown action" });
  } catch (err) {
    return out({ error: String(err) });
  }
}
