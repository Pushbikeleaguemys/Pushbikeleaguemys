/**
 * CorePushBike League - Race Events backend (Google Apps Script web app)
 * Stores race events (name, date, location, link, poster) in a Google Sheet
 * and poster images in a Google Drive folder. Everyone can read; only the admin key can write.
 *
 * SETUP: 1) Set ADMIN_KEY below.  2) Run the function  authorize  once (Run button) and accept the permissions.
 *        3) Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone > Deploy.
 *        4) Copy the web app URL into EV_DB in the app's HTML.
 *        After any later code change: Deploy > Manage deployments > Edit > Version: New version > Deploy.
 */
var ADMIN_KEY = "CHANGE-THIS-TO-A-SECRET";
var SHEET_NAME = "events";
var FOLDER_NAME = "CPB Event Posters";

function authorize() { sheet_(); folder_(); return "ok"; }

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty("SSID"), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) { ss = SpreadsheetApp.create("CPB Race Events Data"); props.setProperty("SSID", ss.getId()); }
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) { sh = ss.insertSheet(SHEET_NAME); sh.appendRow(["id", "ts", "json"]); }
  return sh;
}

function folder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty("FOLDER"), f = null;
  if (id) { try { f = DriveApp.getFolderById(id); } catch (e) { f = null; } }
  if (!f) { f = DriveApp.createFolder(FOLDER_NAME); props.setProperty("FOLDER", f.getId()); }
  return f;
}

function readAll_() {
  var sh = sheet_(), last = sh.getLastRow(), res = {};
  if (last < 2) return res;
  var rows = sh.getRange(2, 1, last - 1, 3).getValues();
  for (var i = 0; i < rows.length; i++) {
    try { var rec = JSON.parse(rows[i][2]); rec.ts = rec.ts || rows[i][1]; res[rows[i][0]] = rec; } catch (e) {}
  }
  return res;
}

function findRow_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}

function clean_(rec) {
  var r = {};
  r.name = String(rec.name || "").slice(0, 200);
  r.date = String(rec.date || "").slice(0, 10);
  r.location = String(rec.location || "").slice(0, 200);
  r.ts = Number(rec.ts) || Date.now();
  var link = String(rec.link || "").trim();
  r.link = /^https?:\/\/[^\s"'<>]+$/i.test(link) ? link.slice(0, 500) : "";
  var ph = [];
  if (rec.photos && rec.photos.length) {
    for (var i = 0; i < rec.photos.length && i < 3; i++) {
      var u = String(rec.photos[i]);
      if (/^https:\/\//.test(u) && u.length < 1000) ph.push(u);
    }
  }
  if (ph.length) r.photos = ph;
  if (!r.name || !/^\d{4}-\d{2}-\d{2}$/.test(r.date)) throw new Error("invalid event");
  return r;
}

/* ---- "I'm going" list: public, one entry per device per race ---- */
function goingSheet_() {
  var ss = sheet_().getParent(), sh = ss.getSheetByName("going");
  if (!sh) { sh = ss.insertSheet("going"); sh.appendRow(["eventId", "token", "name", "time"]); }
  return sh;
}

function goingRows_(sh) {
  var last = sh.getLastRow();
  return last < 2 ? [] : sh.getRange(2, 1, last - 1, 3).getValues();
}

function going_(token) {
  var res = {}, mine = {};
  goingRows_(goingSheet_()).forEach(function (r) {
    (res[r[0]] = res[r[0]] || []).push(String(r[2]));
    if (token && String(r[1]) === token) mine[r[0]] = String(r[2]);
  });
  return { going: res, mine: mine };
}

function goingPost_(b) {
  var id = String(b.id || ""), token = String(b.token || "").slice(0, 80);
  // strip leading = + - @ so a name can never run as a Sheet formula
  var name = String(b.name || "").trim().replace(/^[=+\-@\s]+/, "").slice(0, 60);
  if (!id || !token || !findRow_(sheet_(), id)) return { error: "unknown race" };
  var sh = goingSheet_(), rows = goingRows_(sh), row = 0;
  for (var i = 0; i < rows.length; i++) if (String(rows[i][0]) === id && String(rows[i][1]) === token) { row = i + 2; break; }
  if (b.action === "ungoing") { if (row) sh.deleteRow(row); }
  else {
    if (!name) return { error: "name needed" };
    if (row) sh.getRange(row, 3).setValue(name);
    else {
      if (rows.filter(function (r) { return String(r[0]) === id; }).length >= 300) return { error: "list is full" };
      sh.appendRow([id, token, name, new Date()]);
    }
  }
  return { ok: true, list: going_("").going[id] || [] };
}

function doGet(e) {
  var kind = e && e.parameter && e.parameter.kind;
  if (kind === "events") return out_(readAll_());
  if (kind === "going") return out_(going_(String(e.parameter.token || "")));
  if (kind === "settings") {
    var raw = PropertiesService.getScriptProperties().getProperty("OPENTRACK"), ot = null;
    try { ot = raw ? JSON.parse(raw) : null; } catch (x) { ot = null; }
    return out_({ opentrack: ot });
  }
  return out_({ ok: true, service: "cpb-events" });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var b = JSON.parse(e.postData.contents);
    if (b.kind === "going") return out_(goingPost_(b));   // no admin key needed
    if (!b.key || b.key !== ADMIN_KEY) return out_({ error: "forbidden" });

    if (b.action === "upload") {
      var d = String(b.data || ""), c = d.indexOf(",");
      var head = d.substring(0, c);
      var m = /^data:(image\/(jpeg|png|webp|gif));base64$/.exec(head);
      if (c < 0 || !m) return out_({ error: "bad image" });
      var ext = m[2] === "jpeg" ? "jpg" : m[2];
      var blob = Utilities.newBlob(Utilities.base64Decode(d.substring(c + 1)), m[1], "poster-" + Date.now() + "." + ext);
      var file = folder_().createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return out_({ ok: true, url: "https://lh3.googleusercontent.com/d/" + file.getId() + "=w1000" });
    }

    if (b.kind === "settings" && b.name === "opentrack") {
      var props = PropertiesService.getScriptProperties();
      if (b.action === "delete") { props.deleteProperty("OPENTRACK"); return out_({ ok: true }); }
      if (b.action === "put" && b.rec) {
        var c = {}, f = ["title", "intro", "date", "time", "venue", "fee", "note"];
        for (var i = 0; i < f.length; i++) c[f[i]] = String(b.rec[f[i]] || "").slice(0, 400);
        var u = String(b.rec.url || "").trim();
        c.url = /^https:\/\/[^\s"'<>]+$/i.test(u) ? u.slice(0, 500) : "";
        c.on = b.rec.on !== false;
        props.setProperty("OPENTRACK", JSON.stringify(c));
        return out_({ ok: true });
      }
      return out_({ error: "missing data" });
    }

    if (b.kind !== "events") return out_({ error: "unknown kind" });
    var sh = sheet_(), row = b.id ? findRow_(sh, b.id) : 0;

    if (b.action === "put") {
      if (!b.id || !b.rec) return out_({ error: "missing data" });
      var rec = clean_(b.rec);
      if (row) sh.getRange(row, 1, 1, 3).setValues([[b.id, rec.ts, JSON.stringify(rec)]]);
      else sh.appendRow([b.id, rec.ts, JSON.stringify(rec)]);
      return out_({ ok: true });
    }
    if (b.action === "delete") {
      if (row) sh.deleteRow(row);
      return out_({ ok: true });
    }
    return out_({ error: "unknown action" });
  } catch (err) {
    return out_({ error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}
