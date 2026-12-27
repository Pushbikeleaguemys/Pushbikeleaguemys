/**
 * CorePushBike League: rider profile edits + race result submissions.
 * A NEW, separate Apps Script project. It does not touch your other scripts.
 *
 * Setup
 *  1. script.google.com > New project, paste this file.
 *  2. Run setup() once and accept the permissions (creates a Sheet and a Drive folder).
 *  3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 *  4. Paste the /exec URL into  var RIDER_DB=""  in index.html.
 */
var API_KEY = "AIzaSyCbnx37DZ_qn24snAHTptXkvkzh5nHNqdU";   // same public Firebase web key as the app
var REG_URL = "https://script.google.com/macros/s/AKfycbzpASg3w93J9zZh2YWd_6rHsoozg0EUCsiClXiNpJdw_QlIgLZjFWOx_gCdPnb2VcI/exec";
var RIDER_DOMAIN = "rider.pushbikeleague.my";
var LAST_PREISSUED = 35;                                    // CPB001..CPB035 were issued by the organiser
var SEASON = "2026";
var HASH = {                                                // same hashes the app uses
  admin: "cc0b7906c1de4708f8888a45850be22b430dcd643a3d082bb7c9ce15161512be",
  coach: "6cdd610fe93f8a300211543214c07d11734d23761c9d78dda8e9262d14d37616"
};
var P_HEAD = ["rid", "public", "private", "updated", "by"];
var S_HEAD = ["sid", "rid", "status", "data", "proofId", "sentAt", "reviewedAt", "email"];

function setup() { book_(); folder_(); }

function doGet() { return out_(publicData_()); }

function doPost(e) {
  try {
    var b = JSON.parse(e.postData.contents);
    var fn = { public: publicData_, mine: mine_, saveProfile: saveProfile_, submit: submit_,
      withdraw: withdraw_, adminList: adminList_, adminReview: adminReview_, proof: proof_ }[b.action];
    if (!fn) throw new Error("Unknown action");
    if (b.action === "public" || b.action === "mine" || b.action === "adminList" || b.action === "proof") return out_(fn(b));
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try { return out_(fn(b)); } finally { lock.releaseLock(); }
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  }
}

/* ---------- who is calling ---------- */
function role_(b) {
  var a = b.auth;
  if (!a || !HASH[a.id]) return "";
  var h = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, "cpb|" + a.id + "|" + a.pw, Utilities.Charset.UTF_8)
    .map(function (x) { return ("0" + (x & 255).toString(16)).slice(-2); }).join("");
  return h === HASH[a.id] ? a.id : "";
}
function needAdmin_(b) { if (role_(b) !== "admin") throw new Error("Admin login required"); }

function user_(b) {
  if (!b.idToken) throw new Error("Please log in again");
  var r = UrlFetchApp.fetch("https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=" + API_KEY,
    { method: "post", contentType: "application/json", payload: JSON.stringify({ idToken: b.idToken }), muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error("Please log in again");
  var u = JSON.parse(r.getContentText()).users[0];
  var email = String(u.email || "").toLowerCase();
  var m = email.match(/^cpb(\d{3})@(.+)$/);
  if (m && m[2] === RIDER_DOMAIN) {
    var n = Number(m[1]);
    if (n < 1 || n > LAST_PREISSUED) throw new Error("This Rider ID was not issued by the organiser");
    return { email: email, ids: ["CPB" + m[1]] };
  }
  if (!u.emailVerified) throw new Error("Please verify your email first");
  var res = JSON.parse(UrlFetchApp.fetch(REG_URL, { method: "post", contentType: "text/plain",
    payload: JSON.stringify({ action: "mystatus", idToken: b.idToken }) }).getContentText());
  if (String(res.status).toLowerCase() !== "approved") throw new Error("Your registration is not approved yet");
  var ids = (res.riders || []).map(function (x) { return x.riderId; }).concat([res.riderId])
    .filter(String).filter(Boolean).map(function (x) { return String(x).toUpperCase(); });
  if (!ids.length) throw new Error("No rider on this account yet");
  return { email: email, ids: ids };
}
function mustOwn_(u, rid) { if (u.ids.indexOf(rid) < 0) throw new Error("You can only change your own rider"); }

/* ---------- storage ---------- */
function book_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty("SHEET");
  if (id) return SpreadsheetApp.openById(id);
  var ss = SpreadsheetApp.create("CorePushBike rider edits and results");
  ss.getSheets()[0].setName("profiles").appendRow(P_HEAD);
  ss.insertSheet("submissions").appendRow(S_HEAD);
  p.setProperty("SHEET", ss.getId());
  return ss;
}
function folder_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty("FOLDER");
  if (id) return DriveApp.getFolderById(id);
  var f = DriveApp.createFolder("CorePushBike rider uploads");
  p.setProperty("FOLDER", f.getId());
  return f;
}
function rows_(name, head) {
  var sh = book_().getSheetByName(name), v = sh.getDataRange().getValues();
  return v.slice(1).map(function (r, i) {
    var o = { _row: i + 2 };
    head.forEach(function (k, j) { o[k] = r[j]; });
    return o;
  });
}
function put_(name, head, o) {
  var sh = book_().getSheetByName(name);
  var line = head.map(function (k) {
    var v = o[k] === undefined ? "" : o[k];
    return typeof v === "string" && /^[=+\-@]/.test(v) ? "'" + v : v;   // no formulas from user text
  });
  if (o._row) sh.getRange(o._row, 1, 1, line.length).setValues([line]); else sh.appendRow(line);
}
function json_(s) { try { return JSON.parse(s) || {}; } catch (_) { return {}; } }
function text_(v, n) { return String(v == null ? "" : v).replace(/\s+/g, " ").trim().slice(0, n); }
function image_(dataUrl, name, maxBytes) {
  var m = String(dataUrl || "").match(/^data:(image\/(png|jpeg));base64,(.+)$/);
  if (!m) throw new Error("Please attach a photo");
  if (m[3].length * 0.75 > maxBytes) throw new Error("That photo is too large");
  return folder_().createFile(Utilities.newBlob(Utilities.base64Decode(m[3]), m[1], name + "." + m[2]));
}
function sub_(r) {
  var d = json_(r.data);
  d.sid = String(r.sid); d.rid = r.rid; d.status = r.status; d.sentAt = Number(r.sentAt);
  return d;
}

/* ---------- actions ---------- */
function publicData_() {
  var profiles = {};
  rows_("profiles", P_HEAD).forEach(function (r) { profiles[r.rid] = json_(r.public); });
  var results = rows_("submissions", S_HEAD).filter(function (r) { return r.status === "approved"; }).map(function (r) {
    var s = sub_(r); delete s.note; delete s.link; delete s.reason; delete s.sentAt; return s;
  });
  return { ok: true, profiles: profiles, results: results };
}
function mine_(b) {
  var u = user_(b), priv = {};
  rows_("profiles", P_HEAD).forEach(function (r) { if (u.ids.indexOf(r.rid) >= 0) priv[r.rid] = json_(r.private); });
  return { ok: true, priv: priv, subs: rows_("submissions", S_HEAD).filter(function (r) { return u.ids.indexOf(r.rid) >= 0; }).map(sub_) };
}
function saveProfile_(b) {
  var rid = text_(b.rid, 12).toUpperCase(), who;
  if (b.auth) { needAdmin_(b); who = "admin"; }
  else { var u = user_(b); mustOwn_(u, rid); who = u.email; }
  var row = rows_("profiles", P_HEAD).filter(function (r) { return r.rid === rid; })[0] || { rid: rid };
  var pub = json_(row.public), r = b.rec || {};
  var born = text_(r.born, 4), bib = text_(r.bib, 4), year = new Date().getFullYear();
  if (born && !(Number(born) >= year - 18 && Number(born) <= year - 1)) throw new Error("Check the year of birth");
  if (bib && !/^\d+$/.test(bib)) throw new Error("Bib number must be digits");
  if (!text_(r.nick, 40)) throw new Error("Nickname is required");
  pub.nick = text_(r.nick, 40); pub.name = text_(r.name, 80); pub.bib = bib; pub.born = born;
  pub.bm = text_(r.bm, 2); pub.g = r.g === "Male" || r.g === "Female" ? r.g : "";
  if (b.photo) {
    var f = image_(b.photo, rid + "-" + Date.now(), 1500000);
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    pub.photo = "https://lh3.googleusercontent.com/d/" + f.getId(); pub.photoTs = Date.now();
  }
  if (b.removePhoto) { delete pub.photo; delete pub.photoTs; }
  row.public = JSON.stringify(pub);
  if (b.priv && !b.auth) {
    var m = {}, src = b.priv.measure || {};
    Object.keys(src).slice(0, 30).forEach(function (k) { m[text_(k, 60)] = text_(src[k], 60); });
    row.private = JSON.stringify({ pname: text_(b.priv.pname, 80), phone: text_(b.priv.phone, 20), measure: m });
  }
  row.updated = new Date().toISOString(); row.by = who;
  put_("profiles", P_HEAD, row);
  return { ok: true };
}
function submit_(b) {
  var u = user_(b), s = b.sub || {}, rid = text_(s.rid, 12).toUpperCase();
  mustOwn_(u, rid);
  var today = Utilities.formatDate(new Date(), "Asia/Kuala_Lumpur", "yyyy-MM-dd");
  var d = {
    event: text_(s.event, 120), date: text_(s.date, 10), country: text_(s.country, 40) || "Malaysia",
    cat: text_(s.cat, 60), open: !!s.open, grp: text_(s.grp, 4), half: Number(s.half) || 0,
    lvl: s.lvl === "novice" ? "novice" : "std", finish: text_(s.finish, 30), place: text_(s.place, 3),
    link: /^https:\/\//.test(s.link) ? text_(s.link, 200) : "", note: text_(s.note, 200)
  };
  d.ovs = d.country.toLowerCase() !== "malaysia";
  if (d.event.length < 4 || !d.cat) throw new Error("Event and category are required");
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d.date) || d.date.slice(0, 4) !== SEASON || d.date > today) throw new Error("Check the race date");
  if (!d.finish && !(Number(d.place) > 0)) throw new Error("Enter the finishing position");
  var all = rows_("submissions", S_HEAD).filter(function (r) { return r.rid === rid; });
  if (all.filter(function (r) { return r.status === "pending"; }).length >= 20) throw new Error("Too many results waiting. Please wait for the organiser");
  var key = function (x) { return [x.event, x.date, x.cat].join("|").toLowerCase(); };
  if (all.some(function (r) { return r.status !== "rejected" && key(json_(r.data)) === key(d); })) throw new Error("You have already sent this result");
  var sid = Utilities.getUuid().slice(0, 12);
  var proof = image_(b.proof, "proof-" + rid + "-" + sid, 2000000);      // kept private
  put_("submissions", S_HEAD, { sid: sid, rid: rid, status: "pending", data: JSON.stringify(d), proofId: proof.getId(), sentAt: Date.now(), email: u.email });
  return { ok: true, sid: sid };
}
function find_(sid) {
  var r = rows_("submissions", S_HEAD).filter(function (x) { return String(x.sid) === String(sid); })[0];
  if (!r) throw new Error("Submission not found");
  return r;
}
function withdraw_(b) {
  var u = user_(b), r = find_(b.sid);
  mustOwn_(u, r.rid);
  if (r.status !== "pending") throw new Error("Only waiting results can be withdrawn");
  DriveApp.getFileById(r.proofId).setTrashed(true);
  book_().getSheetByName("submissions").deleteRow(r._row);
  return { ok: true };
}
function adminList_(b) {
  var role = role_(b);
  if (!role) throw new Error("Admin login required");
  var priv = {};
  rows_("profiles", P_HEAD).forEach(function (r) {
    var p = json_(r.private);
    priv[r.rid] = role === "admin" ? p : { measure: p.measure };          // coach: measurements only
  });
  return { ok: true, priv: priv, subs: role === "admin" ? rows_("submissions", S_HEAD).map(sub_) : [] };
}
function adminReview_(b) {
  needAdmin_(b);
  var r = find_(b.sid), d = json_(r.data);
  if (b.decision !== "approved" && b.decision !== "rejected") throw new Error("Bad decision");
  if (b.place !== undefined) d.place = text_(b.place, 3);
  var e = b.edit;
  if (e) {   // admin edits a result from the rider profile
    var rid = text_(e.rid, 12).toUpperCase(), event = text_(e.event, 120), cat = text_(e.cat, 60), date = text_(e.date, 10);
    if (!rid || !event || !cat) throw new Error("Rider, event and category are required");
    if (date && !/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error("Check the race date");
    r.rid = rid; d.event = event; d.cat = cat; d.date = date;
    d.finish = text_(e.finish, 30); d.lvl = e.lvl === "novice" ? "novice" : "std";
    d.country = text_(e.country, 40) || "Malaysia"; d.ovs = d.country.toLowerCase() !== "malaysia";
    if (e.open !== undefined) { d.open = !!e.open; d.grp = text_(e.grp, 4); d.half = Number(e.half) || 0; }
  }
  d.reason = b.decision === "rejected" ? text_(b.reason, 200) : "";
  r.data = JSON.stringify(d); r.status = b.decision; r.reviewedAt = Date.now();
  put_("submissions", S_HEAD, r);
  return { ok: true };
}
function proof_(b) {
  var r = find_(b.sid);
  if (b.auth) needAdmin_(b); else mustOwn_(user_(b), r.rid);
  var blob = DriveApp.getFileById(r.proofId).getBlob();
  return { ok: true, data: "data:" + blob.getContentType() + ";base64," + Utilities.base64Encode(blob.getBytes()) };
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
