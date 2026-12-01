/**
 * REGISTRATIONS ADD-ON  (updated: several riders per parent email, RG Pro Selangor, pending count)
 * ---------------------------------------------------------------------
 * HOW TO INSTALL THIS UPDATE
 * 1. Open your existing "registrations" file in Apps Script, select everything, paste this whole file over it. Save.
 * 2. In your MARKETPLACE file, inside doPost, replace the whole  if (p && p.action === 'roster') { ... }  block with:
 *
 *      if (p && p.action === 'roster') return out_(rosterOut_());
 *
 * 3. Run  renameProSelangor()  ONCE (renames the sheet tab and the Team column to "RG Pro Selangor").
 * 4. Deploy > Manage deployments > Edit (pencil) > Version: New version > Deploy.  (Same web app URL.)
 *
 * ONE-TIME SETUP SO "DELETE RIDER" ALSO REMOVES THE EMAIL LOGIN (skip it and Delete still erases the sheet record, but the login stays)
 * a. Apps Script > Project Settings > Google Cloud Platform (GCP) Project > Change project, and enter the project NUMBER of your
 *    Firebase project (Firebase console > Project settings > General). The account running this script must be an Owner/Editor of it.
 * b. Project Settings > tick "Show appsscript.json manifest file in editor", open appsscript.json and make sure "oauthScopes" contains
 *    "https://www.googleapis.com/auth/cloud-platform" (see the example the developer sent), then Save.
 * c. Run  authorizeLoginDelete()  ONCE from the editor and accept the permission prompt. Then redeploy (step 4 above).
 *
 * HOW SEVERAL RIDERS ON ONE EMAIL WORK
 * - One parent = one email = one login. Every child gets their OWN row in "Sign up details".
 * - The first child keeps the plain UID. Extra children use UID + "#2", "#3", ...  (so nothing existing changes).
 * - Approve each child separately (Status = Approved); each gets their own Rider ID (e.g. PRS004, PRS005).
 * - When the parent logs in, the app shows all their approved children.
 */
var SHEET_ID = '1pF-kWBA4IkYBq76gwUF0t1wYSB2a5n_gRE5hlCJQ3w4';   // your "sign up details" Google Sheet
var FIREBASE_PROJECT_ID = 'pushbike-leaguemy';   // Firebase project id (used to remove a deleted rider's email login)
var FIREBASE_API_KEY = 'AIzaSyCbnx37DZ_qn24snAHTptXkvkzh5nHNqdU';
var REG_SHEET = 'Sign up details';   // tab name created inside that Sheet
var REG_HEAD = ['Timestamp','UID','Email','Email Verified','Rider Name','Nickname','Team','Team Code','Date of Birth','Bib','Parent Name','Phone','Status','Rider ID'];
var C = {TS:1,UID:2,EMAIL:3,VER:4,NAME:5,NICK:6,TEAM:7,CODE:8,DOB:9,BIB:10,PARENT:11,PHONE:12,STATUS:13,RID:14};
var TEAM_CODES = {CPB:'CorePushBike',KLR:'KL Rocket',ADD:'ADDA Cycle',JBR:'JB Rocket',RAF:'Rafa Kids',LIR:'Lion Rocket',M8:'M8',PRS:'RG Pro Selangor',FWN:'Fawn Speed',DKH:'Dark Horse',TOR:'Tornado Rider',SHK:'Sharkspeed',NT:'No team'};
var MAX_RIDERS_PER_EMAIL = 8;
var CPB_RESERVED = 40;   // highest CPB number already used by riders built into the app
var RIDER_DOMAIN = 'rider.pushbikeleague.my';
// Admin login used by the app's Admin tab (same ID / password hash as the app). Needed to list + approve riders from the app.
var REG_ADMIN_ID = 'admin';
var REG_ADMIN_HASH = 'cc0b7906c1de4708f8888a45850be22b430dcd643a3d082bb7c9ce15161512be';
// New-registration email goes here. Leave '' to email the Google account that owns this script.
var ADMIN_EMAIL = '';

function regSs_(){ return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet(); }
function regSheet_(){
  var ss = regSs_(), sh = ss.getSheetByName(REG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(REG_SHEET);
    sh.getRange(1,1,1,REG_HEAD.length).setValues([REG_HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange(2,C.STATUS,1000,1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['Pending','Approved','Rejected'],true).build());
  }
  return sh;
}
function setupRegistrations(){
  regSheet_();
  Object.keys(TEAM_CODES).forEach(function(c){ teamSheet_(c); });
  syncAllTeams();
}
// Run ONCE after switching to the new name: renames the "Pro Selangor" tab and fixes the Team column text.
function renameProSelangor(){
  var ss = regSs_(), NEW = 'RG Pro Selangor', OLD = 'Pro Selangor';
  var old = ss.getSheetByName(OLD);
  if (old && !ss.getSheetByName(NEW)) old.setName(NEW);
  [REG_SHEET, NEW].forEach(function(name){
    var sh = ss.getSheetByName(name); if (!sh) return;
    var last = sh.getLastRow(); if (last < 2) return;
    var rng = sh.getRange(2, C.TEAM, last-1, 1);
    rng.setValues(rng.getValues().map(function(r){ return [r[0] === OLD ? NEW : r[0]]; }));
  });
}

// Run ONCE: a sign-up that was given CPB036-CPB040 clashes with a rider already in the app (e.g. Emma Eng = CPB036),
// so their name never showed. This gives each of them the next free number (CPB041, CPB042 ...).
function fixClashingIds(){
  var sh = regSheet_(), last = sh.getLastRow(); if (last < 2) return;
  for (var r = 2; r <= last; r++) {
    var code = String(sh.getRange(r, C.CODE).getValue()).toUpperCase(), rid = String(sh.getRange(r, C.RID).getValue());
    var m = rid.match(/^CPB(\d+)$/);
    if (code === 'CPB' && m && +m[1] > 35 && +m[1] <= CPB_RESERVED) {
      sh.getRange(r, C.RID).clearContent();
      assignRid_(sh, r);
      try { mirrorRow_(sh, r); } catch (err) {}
    }
  }
}

// ---- One tab per team: automatic copy of the master list ----
function teamSheet_(code){
  var ss = regSs_(), name = TEAM_CODES[code], sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1,1,1,REG_HEAD.length).setValues([REG_HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
// Copy (insert or update) one master row into its team's tab; remove it from any other team tab (team changed).
function mirrorRow_(master, row){
  if (row < 2) return;
  var v = master.getRange(row, 1, 1, REG_HEAD.length).getValues()[0];
  var uid = v[C.UID-1], code = String(v[C.CODE-1]||'').toUpperCase();
  if (!uid || !TEAM_CODES[code]) return;
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    Object.keys(TEAM_CODES).forEach(function(c){
      if (c === code) return;
      var other = regSs_().getSheetByName(TEAM_CODES[c]);
      if (other) { var r0 = findRow_(other, uid); if (r0) other.deleteRow(r0); }
    });
    var t = teamSheet_(code), r = findRow_(t, uid);
    if (r) t.getRange(r, 1, 1, v.length).setValues([v]); else t.appendRow(v);
  } finally { lock.releaseLock(); }
}
// Rebuild every team tab from the master list (run manually if needed).
function syncAllTeams(){
  var m = regSheet_(), last = m.getLastRow();
  for (var r = 2; r <= last; r++) mirrorRow_(m, r);
}

// Verify a Firebase ID token with Google; returns {uid,email,verified} or null.
function verifyToken_(idToken){
  if (!idToken) return null;
  var res = UrlFetchApp.fetch('https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=' + FIREBASE_API_KEY, {
    method:'post', contentType:'application/json', muteHttpExceptions:true,
    payload: JSON.stringify({idToken: idToken})
  });
  if (res.getResponseCode() !== 200) return null;
  var u = (JSON.parse(res.getContentText()).users || [])[0];
  return u ? {uid:u.localId, email:String(u.email||'').toLowerCase(), verified:!!u.emailVerified} : null;
}
function findRow_(sh, uid){
  var last = sh.getLastRow(); if (last < 2) return 0;
  var ids = sh.getRange(2, C.UID, last-1, 1).getValues();
  for (var i=0;i<ids.length;i++) if (ids[i][0] === uid) return i+2;
  return 0;
}
// Every row that belongs to one parent account: the plain UID plus UID#2, UID#3 ...
function acctRows_(sh, uid){
  var last = sh.getLastRow(), out = []; if (last < 2 || !uid) return out;
  var ids = sh.getRange(2, C.UID, last-1, 1).getValues();
  for (var i=0;i<ids.length;i++){ var k = String(ids[i][0]); if (k === uid || k.indexOf(uid + '#') === 0) out.push(i+2); }
  return out;
}
function clean_(v, n){ return String(v==null?'':v).replace(/^[=+\-@]/,"'$&").slice(0, n||200); }  // block formula injection
// Sheets may turn "2021-05-10" into a real date; always hand the app a plain yyyy-MM-dd.
function iso_(v){
  if (v instanceof Date) return Utilities.formatDate(v, regSs_().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  return String(v == null ? '' : v);
}

function regHandle_(body){
  if (body && body.action === 'roster') return rosterOut_();   // public roster (also reachable here if doPost does not answer it first)
  if (body && (body.action === 'adminlist' || body.action === 'adminset' || body.action === 'admindelete')) return adminHandle_(body);
  if (!body || (body.action !== 'register' && body.action !== 'mystatus' && body.action !== 'addrider')) return null;
  var who = verifyToken_(body.idToken);
  if (!who) return {error:'bad token'};

  // addrider: an already-registered parent adds another child (own row, Pending until approved)
  if (body.action === 'addrider') {
    var k = body.rider || {};
    if (!TEAM_CODES[k.teamCode]) return {error:'bad team'};
    if (!clean_(k.riderName)) return {error:'name needed'};
    if (new RegExp('@'+RIDER_DOMAIN.replace(/\./g,'\\.')+'$','i').test(who.email)) return {error:'not allowed'};
    var lockA = LockService.getScriptLock(); lockA.waitLock(20000);
    var shA, mrA = 0, valsA = null, cntA = 0;
    try {
      shA = regSheet_();
      var rowsA = acctRows_(shA, who.uid);
      if (!rowsA.length) return {error:'register first'};
      if (rowsA.length >= MAX_RIDERS_PER_EMAIL) return {error:'limit reached'};
      var base = shA.getRange(rowsA[0], 1, 1, REG_HEAD.length).getValues()[0], maxN = 1;
      rowsA.forEach(function(r){ var m = String(shA.getRange(r, C.UID).getValue()).match(/#(\d+)$/); if (m) maxN = Math.max(maxN, +m[1]); });
      valsA = [new Date(), who.uid + '#' + (maxN+1), who.email, who.verified, clean_(k.riderName), clean_(k.nickname), TEAM_CODES[k.teamCode], k.teamCode,
               clean_(k.dob,20), clean_(k.bib,10), base[C.PARENT-1], base[C.PHONE-1]];
      shA.appendRow(valsA.concat(['Pending','']));
      mrA = shA.getLastRow(); cntA = rowsA.length + 1;
      shA.getRange(mrA, C.STATUS).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Pending','Approved','Rejected'],true).build());
    } finally { lockA.releaseLock(); }
    try { mirrorRow_(shA, mrA); } catch (err) {}
    if (who.verified) { try { notifyAdmin_(valsA, 1); } catch (err) {} }
    return {ok:true, status:'pending', count:cntA};
  }

  if (body.action === 'register') {
    var p = body.profile || {};
    // riders on this email: profile.riders[] from the new form, or the single rider of the old form
    var kids = (p.riders && p.riders.length) ? p.riders.slice(0, MAX_RIDERS_PER_EMAIL) : [p];
    for (var q = 0; q < kids.length; q++) if (!TEAM_CODES[kids[q].teamCode]) return {error:'bad team'};
    if (new RegExp('@'+RIDER_DOMAIN.replace(/\./g,'\\.')+'$','i').test(who.email)) return {error:'not allowed'};
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    var sh, mrows = [], firstVals = null, wasVerified = false;
    try {
      sh = regSheet_();
      var r0 = findRow_(sh, who.uid);
      wasVerified = r0 ? (sh.getRange(r0, C.VER).getValue() === true) : false;
      kids.forEach(function(k, i){
        var key = i === 0 ? who.uid : who.uid + '#' + (i+1);
        var row = findRow_(sh, key);
        var vals = [new Date(), key, who.email, who.verified, clean_(k.riderName), clean_(k.nickname), TEAM_CODES[k.teamCode], k.teamCode,
                    clean_(k.dob,20), clean_(k.bib,10), clean_(p.parentName), clean_(p.phone,30)];
        if (i === 0) firstVals = vals;
        if (row) { sh.getRange(row, 1, 1, vals.length).setValues([vals]); mrows.push(row); }   // re-submit keeps Status / Rider ID
        else {
          sh.appendRow(vals.concat(['Pending','']));
          var mr = sh.getLastRow();
          sh.getRange(mr, C.STATUS).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Pending','Approved','Rejected'],true).build());
          mrows.push(mr);
        }
      });
    } finally { lock.releaseLock(); }
    mrows.forEach(function(mr){ try { mirrorRow_(sh, mr); } catch (err) {} });   // copy into the team tabs (never blocks the sign-up)
    if (who.verified && !wasVerified) { try { notifyAdmin_(firstVals, kids.length); } catch (err) {} }
    return {ok:true, status:'pending', count:kids.length};
  }

  // mystatus: one parent may own several riders
  var m = who.email.match(/^cpb(\d{3})@/i);
  if (m && who.email.slice(-RIDER_DOMAIN.length-1) === '@'+RIDER_DOMAIN && +m[1] >= 1 && +m[1] <= 35)
    return {status:'approved', riderId:'CPB'+m[1], team:'CPB'};
  var sh2 = regSheet_(), rows = acctRows_(sh2, who.uid);
  if (!rows.length) return {status:'none'};
  var flipped = false;
  rows.forEach(function(r){
    if (who.verified && sh2.getRange(r, C.VER).getValue() !== true) { sh2.getRange(r, C.VER).setValue(true); flipped = true; try { mirrorRow_(sh2, r); } catch (err) {} }
  });
  // an Approved row that somehow has no Rider ID yet (e.g. approved by pasting into the Sheet): issue it now
  rows.forEach(function(r){
    if (String(sh2.getRange(r, C.STATUS).getValue()).toLowerCase() === 'approved' && !sh2.getRange(r, C.RID).getValue()) {
      try { assignRid_(sh2, r); mirrorRow_(sh2, r); } catch (err) {}
    }
  });
  var all = rows.map(function(r){ return sh2.getRange(r, 1, 1, REG_HEAD.length).getValues()[0]; });
  if (flipped) { try { notifyAdmin_(all[0], all.length); } catch (err) {} }
  var ok = all.filter(function(v){ return String(v[C.STATUS-1]).toLowerCase() === 'approved'; });
  var st = ok.length ? 'approved' : (all.every(function(v){ return String(v[C.STATUS-1]).toLowerCase() === 'rejected'; }) ? 'rejected' : 'pending');
  var first = ok[0] || all[0];
  return {status:st, riderId:String(first[C.RID-1]||''), team:String(first[C.CODE-1]||''),
          riders: ok.map(function(v){ return {riderId:String(v[C.RID-1]), team:String(v[C.CODE-1]||''), name:String(v[C.NAME-1]||'')}; })};
}

// Public list for the app: approved riders + how many verified sign-ups are still waiting (counted in the live total).
function rosterOut_(){
  var rs = regSheet_(), rl = rs.getLastRow(), outR = [], pend = 0;
  if (rl >= 2) rs.getRange(2, 1, rl-1, REG_HEAD.length).getValues().forEach(function(v){
    if (!v[C.UID-1]) return;
    var st = String(v[C.STATUS-1] || 'Pending').toLowerCase();
    if (st === 'approved' && v[C.RID-1]) {
      var d = iso_(v[C.DOB-1]);
      outR.push({rid:String(v[C.RID-1]), name:String(v[C.NAME-1]), nick:String(v[C.NICK-1]), bib:String(v[C.BIB-1]),
                 born:(d.match(/(19|20)\d{2}/) || [''])[0], dob:d});
    } else if (st === 'pending' && v[C.VER-1] === true) pend++;
  });
  return {ok:true, riders:outR, pending:pend};
}

// Installable "On edit" trigger: when Status becomes Approved, issue the next Rider ID for that team,
// then refresh the team-tab copy of every edited row.
function onRegEdit(e){
  var sh = e.range.getSheet();
  if (sh.getName() !== REG_SHEET || e.range.getRow() < 2) return;
  var r1 = e.range.getRow(), r2 = r1 + e.range.getNumRows() - 1;
  if (e.range.getColumn() <= C.STATUS && e.range.getLastColumn() >= C.STATUS && String(e.value).toLowerCase() === 'approved') assignRid_(sh, r1);
  for (var r = r1; r <= r2; r++) { try { mirrorRow_(sh, r); } catch (err) {} }
}

// Run ONCE: installs the "on edit" trigger on your sign-up Sheet (works for standalone and Sheet-bound scripts).
function installRegTrigger(){
  ScriptApp.getProjectTriggers().forEach(function(t){ if (t.getHandlerFunction() === 'onRegEdit') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onRegEdit').forSpreadsheet(SHEET_ID).onEdit().create();
}

// Issue the next Rider ID (team code + number) for an approved row, if it has none yet.
function assignRid_(sh, row){
  if (sh.getRange(row, C.RID).getValue()) return;
  var code = String(sh.getRange(row, C.CODE).getValue()).toUpperCase();
  if (!TEAM_CODES[code]) return;
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var last = sh.getLastRow(), ids = sh.getRange(2, C.RID, Math.max(last-1,1), 1).getValues(), max = 0;
    if (code === 'CPB') max = CPB_RESERVED;             // CPB001-CPB040 already exist in the app (35 pre-issued + CPB036-040), so new CorePushBike sign-ups start at CPB041
    ids.forEach(function(x){ var m = String(x[0]).match(new RegExp('^'+code+'(\\d+)$')); if (m) max = Math.max(max, +m[1]); });
    sh.getRange(row, C.RID).setValue(code + ('000' + (max+1)).slice(-3));
  } finally { lock.releaseLock(); }
}

// Remove one parent's email login (Firebase Authentication user). Needs the one-time setup described at the top of this file.
// Run ONCE: triggers the permission prompt for the Firebase / Cloud scope and tests that the project link works.
function authorizeLoginDelete(){
  var r = UrlFetchApp.fetch('https://identitytoolkit.googleapis.com/v1/projects/' + FIREBASE_PROJECT_ID + '/accounts:lookup', {
    method:'post', contentType:'application/json', muteHttpExceptions:true,
    headers:{Authorization:'Bearer ' + ScriptApp.getOAuthToken()}, payload: JSON.stringify({localId:['none']})
  });
  Logger.log('HTTP ' + r.getResponseCode() + ' (200 or 400 USER_NOT_FOUND = working; 403 = project not linked / no permission)');
  Logger.log(r.getContentText().replace(/\s+/g,' ').slice(0,700));
}
function deleteLogin_(uid){
  var res = UrlFetchApp.fetch('https://identitytoolkit.googleapis.com/v1/projects/' + FIREBASE_PROJECT_ID + '/accounts:delete', {
    method:'post', contentType:'application/json', muteHttpExceptions:true,
    headers:{Authorization:'Bearer ' + ScriptApp.getOAuthToken()},
    payload: JSON.stringify({localId: uid})
  });
  var code = res.getResponseCode(), txt = res.getContentText();
  if (code === 200 || /USER_NOT_FOUND/.test(txt)) return 'removed';
  throw new Error('HTTP ' + code + ' ' + txt.replace(/\s+/g,' '));
}

// ---- Admin tab in the app: list registrations + approve / reject ----
function regHash_(s){
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8);
  return d.map(function(b){ b = b < 0 ? b + 256 : b; return ('0' + b.toString(16)).slice(-2); }).join('');
}
function adminAuth_(a){
  var p = PropertiesService.getScriptProperties(), f = {};
  try { f = JSON.parse(p.getProperty('fail_regadmin') || '{}'); } catch (e) {}
  var now = Date.now();
  if (f.n >= 8 && now - f.t < 15*60000) return false;                       // locked after 8 wrong tries for 15 min
  var ok = a && a.id === REG_ADMIN_ID && regHash_('cpb|' + a.id + '|' + a.pw) === REG_ADMIN_HASH;
  if (ok) { p.deleteProperty('fail_regadmin'); return true; }
  var n = (f.n >= 8 && now - f.t >= 15*60000) ? 1 : (f.n || 0) + 1;
  p.setProperty('fail_regadmin', JSON.stringify({n:n, t:now}));
  return false;
}
function rowObj_(v){
  return {uid:String(v[C.UID-1]), email:String(v[C.EMAIL-1]), verified:v[C.VER-1] === true,
          name:String(v[C.NAME-1]), nick:String(v[C.NICK-1]), team:String(v[C.TEAM-1]), code:String(v[C.CODE-1]),
          dob:iso_(v[C.DOB-1]), bib:String(v[C.BIB-1]), parent:String(v[C.PARENT-1]), phone:String(v[C.PHONE-1]),
          status:String(v[C.STATUS-1] || 'Pending'), rid:String(v[C.RID-1] || ''),
          ts: v[C.TS-1] instanceof Date ? v[C.TS-1].toISOString() : String(v[C.TS-1])};
}
function adminHandle_(body){
  if (!adminAuth_(body.auth)) return {error:'Admin login required'};
  var sh = regSheet_();
  if (body.action === 'adminlist') {
    var last = sh.getLastRow(), rows = last < 2 ? [] : sh.getRange(2, 1, last-1, REG_HEAD.length).getValues();
    return {ok:true, rows: rows.filter(function(v){ return v[C.UID-1]; }).map(rowObj_).reverse()};   // newest first
  }
  // admindelete: {uid} erases the whole record of ONE rider (master row + its copy in every team tab)
  if (body.action === 'admindelete') {
    var duid = String(body.uid || '');
    if (!duid) return {error:'bad uid'};
    var lockD = LockService.getScriptLock(); lockD.waitLock(20000);
    try {
      var drow = findRow_(sh, duid);
      if (!drow) return {error:'registration not found'};
      sh.deleteRow(drow);
      Object.keys(TEAM_CODES).forEach(function(c){
        var t = regSs_().getSheetByName(TEAM_CODES[c]);
        if (t) { var tr = findRow_(t, duid); while (tr) { t.deleteRow(tr); tr = findRow_(t, duid); } }
      });
    } finally { lockD.releaseLock(); }
    // when this was the LAST rider on that email, also remove the parent's email login from Firebase
    var login = 'kept';
    try {
      var baseUid = duid.split('#')[0];
      if (!acctRows_(sh, baseUid).length) login = deleteLogin_(baseUid);
    } catch (err) { login = 'failed: ' + String(err && err.message || err).slice(0, 160); }
    return {ok:true, deleted:duid, login:login};
  }
  // adminset: {uid, status: Approved | Rejected | Pending}   (uid may be a sibling key such as "abc#2")
  var st = String(body.status || '');
  if (['Approved','Rejected','Pending'].indexOf(st) < 0) return {error:'bad status'};
  var row = findRow_(sh, String(body.uid || ''));
  if (!row) return {error:'registration not found'};
  sh.getRange(row, C.STATUS).setValue(st);
  if (st === 'Approved') assignRid_(sh, row);
  try { mirrorRow_(sh, row); } catch (err) {}
  return {ok:true, row: rowObj_(sh.getRange(row, 1, 1, REG_HEAD.length).getValues()[0])};
}

// ---- Email to the admin when a new rider has registered and verified their email ----
function notifyAdmin_(v, n){
  var to = ADMIN_EMAIL || Session.getEffectiveUser().getEmail();
  if (!to) return;
  var o = rowObj_(v);
  MailApp.sendEmail(to, 'New rider registration: ' + o.name + ' (' + o.team + ')' + (n > 1 ? ' + ' + (n-1) + ' more' : ''),
    'A new rider registered and verified their email. Open the Admin tab in the app to approve or reject.' +
    (n > 1 ? '\n\nThis parent registered ' + n + ' riders on one email (see each in the Admin tab).' : '') + '\n\n' +
    'Rider: ' + o.name + (o.nick ? ' (' + o.nick + ')' : '') + '\nTeam: ' + o.team + '\nDate of birth: ' + o.dob +
    '\nBib: ' + o.bib + '\nParent: ' + o.parent + '\nPhone: ' + o.phone + '\nEmail: ' + o.email + '\n\nSheet: ' + regSs_().getUrl());
}
// Run ONCE from the editor: grants the "send email" permission and sends you a test email.
function testAdminEmail(){
  MailApp.sendEmail(ADMIN_EMAIL || Session.getEffectiveUser().getEmail(), 'CorePushBike test email', 'Registration email alerts are working.');
}
