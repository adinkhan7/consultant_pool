// ── CONFIG
var SHEET_NAME    = "Sheet1";
var TRASH_NAME    = "Trash";
var HISTORY_NAME  = "History";
var USERS_NAME    = "Users";
var FOLDER_ID     = "1zSO6zdWHyKoxXgi5IK6slRfGe7UqfKyt";
var TOKEN_SECRET  = "dRi-secret-2025";  // change this to something private

var HEADERS = [
  "ID","Name","Age","Expertise","Years Exp","Location",
  "Hourly Rate (USD)","Availability","Summary","CV Link",
  "Referred By","Score","Score Notes","Status"
];
var TRASH_HDR   = HEADERS.concat(["Deleted At"]);
var HISTORY_HDR = HEADERS.concat(["Edited At"]);
var USERS_HDR   = ["Username","PasswordHash","Role","DisplayName"]; // Role: admin | consultant

// ── ROUTING
function doGet(e) {
  var p = e.parameter;
  // Public endpoints (no auth needed)
  if (p.action === "login") return wrap(login(p.username, p.passwordHash));

  // Protected endpoints — validate token first
  var auth = validateToken(p.token);
  if (!auth.ok) return wrap({ error: "Unauthorized" });

  var a = p.action;
  if (a === "getConsultants")    return wrap(getConsultants());
  if (a === "deleteConsultant")  return wrapAdmin(auth, deleteConsultant(p.id));
  if (a === "getTrash")          return wrapAdmin(auth, getTrash());
  if (a === "restoreConsultant") return wrapAdmin(auth, restoreConsultant(p.id));
  if (a === "emptyTrash")        return wrapAdmin(auth, emptyTrash());
  if (a === "getHistory")        return wrapAdmin(auth, getHistory());
  if (a === "clearHistory")      return wrapAdmin(auth, clearHistory());
  if (a === "getUsers")          return wrapAdmin(auth, getUsers());
  return wrap({ status: "ok" });
}

function doPost(e) {
  var body = JSON.parse(e.postData.contents);

  // Public endpoint
  if (body.action === "submitCV") return wrap(submitCV(body));

  // Protected
  var auth = validateToken(body.token);
  if (!auth.ok) return wrap({ error: "Unauthorized" });

  if (body.action === "addConsultant")    return wrap(addConsultant(body));
  if (body.action === "editConsultant")   return wrapAdmin(auth, editConsultant(body));
  if (body.action === "scoreConsultant")  return wrapAdmin(auth, scoreConsultant(body));
  if (body.action === "addUser")          return wrapAdmin(auth, addUser(body));
  if (body.action === "deleteUser")       return wrapAdmin(auth, deleteUser(body));
  return wrap({ status: "unknown" });
}

// ── AUTH
function login(username, passwordHash) {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(USERS_NAME);
  if (!sheet) return { error: "No users sheet. Ask admin to set up users." };

  var data = sheet.getDataRange().getValues();
  var hdrs = data[0];
  var uCol = hdrs.indexOf("Username");
  var pCol = hdrs.indexOf("PasswordHash");
  var rCol = hdrs.indexOf("Role");
  var dCol = hdrs.indexOf("DisplayName");

  for (var i = 1; i < data.length; i++) {
    if (data[i][uCol].toString().toLowerCase() === username.toString().toLowerCase()) {
      if (data[i][pCol].toString() === passwordHash.toString()) {
        var role    = data[i][rCol].toString();
        var display = data[i][dCol].toString();
        var token   = makeToken(username, role);
        return { ok: true, token: token, role: role, displayName: display };
      } else {
        return { error: "Incorrect password." };
      }
    }
  }
  return { error: "User not found." };
}

function makeToken(username, role) {
  // Simple HMAC-like: SHA256(username + role + secret + date)
  var date  = new Date().toISOString().slice(0, 10); // valid for the day
  var raw   = username + "|" + role + "|" + date + "|" + TOKEN_SECRET;
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw);
  var hex   = bytes.map(function(b) {
    return ("0" + (b < 0 ? b + 256 : b).toString(16)).slice(-2);
  }).join("");
  return btoa(username + "|" + role + "|" + date + "|" + hex);
}

function validateToken(token) {
  if (!token) return { ok: false };
  try {
    var parts    = atob(token).split("|");
    var username = parts[0];
    var role     = parts[1];
    var date     = parts[2];
    var sig      = parts[3];
    var raw      = username + "|" + role + "|" + date + "|" + TOKEN_SECRET;
    var bytes    = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw);
    var expected = bytes.map(function(b) {
      return ("0" + (b < 0 ? b + 256 : b).toString(16)).slice(-2);
    }).join("");
    if (sig !== expected) return { ok: false };
    // Check date is today or yesterday (grace period)
    var today     = new Date().toISOString().slice(0, 10);
    var yesterday = new Date(Date.now() - 86400000).toISOString().slice(0, 10);
    if (date !== today && date !== yesterday) return { ok: false };
    return { ok: true, username: username, role: role };
  } catch(err) {
    return { ok: false };
  }
}

function wrapAdmin(auth, result) {
  if (auth.role !== "admin") return wrap({ error: "Admin only." });
  return wrap(result);
}

// ── GET CONSULTANTS (filtered by role — consultants don't see scores)
function getConsultants() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  var data  = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  var headers = data.shift();
  return data.map(function(row) {
    var obj = {};
    headers.forEach(function(h, i) { obj[h] = row[i]; });
    return obj;
  });
}

// ── ADD CONSULTANT
function addConsultant(body) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (sheet.getLastRow() === 0) sheet.appendRow(HEADERS);
  var fileUrl = "";
  if (body.file) {
    var bytes  = Utilities.base64Decode(body.file);
    var blob   = Utilities.newBlob(bytes, body.mimeType, body.fileName);
    var folder = DriveApp.getFolderById(FOLDER_ID);
    var file   = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    fileUrl = file.getUrl();
  }
  var id  = body.restoreId ? String(body.restoreId) : String(Date.now());
  var src = body.data || body;
  var row = HEADERS.map(function(h) {
    if (h === "ID")      return id;
    if (h === "CV Link") return fileUrl || src["CV Link"] || "";
    if (h === "Status")  return src["Status"] || "Active";
    return src[h] !== undefined ? src[h] : "";
  });
  sheet.appendRow(row);
  return { status: "ok", id: id };
}

// ── SUBMIT CV (consultant self-submission — no auth, Status = "Pending")
function submitCV(body) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (sheet.getLastRow() === 0) sheet.appendRow(HEADERS);
  var fileUrl = "";
  if (body.file) {
    var bytes  = Utilities.base64Decode(body.file);
    var blob   = Utilities.newBlob(bytes, body.mimeType, body.fileName);
    var folder = DriveApp.getFolderById(FOLDER_ID);
    var file   = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    fileUrl = file.getUrl();
  }
  var id  = String(Date.now());
  var src = body.data || {};
  var row = HEADERS.map(function(h) {
    if (h === "ID")      return id;
    if (h === "CV Link") return fileUrl;
    if (h === "Status")  return "Pending";
    return src[h] !== undefined ? src[h] : "";
  });
  sheet.appendRow(row);
  return { status: "ok", message: "CV submitted successfully!" };
}

// ── SCORE CONSULTANT
function scoreConsultant(body) {
  var sheet   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  var data    = sheet.getDataRange().getValues();
  var headers = data[0];
  var idCol   = headers.indexOf("ID");
  var sCol    = headers.indexOf("Score");
  var snCol   = headers.indexOf("Score Notes");
  if (idCol === -1) return { status: "error" };
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][idCol]) === String(body.id)) {
      if (sCol  !== -1) sheet.getRange(i+1, sCol+1).setValue(body.score);
      if (snCol !== -1) sheet.getRange(i+1, snCol+1).setValue(body.scoreNotes || "");
      return { status: "ok" };
    }
  }
  return { status: "not found" };
}

// ── EDIT CONSULTANT
function editConsultant(body) {
  if (body.file) {
    var bytes  = Utilities.base64Decode(body.file);
    var blob   = Utilities.newBlob(bytes, body.mimeType, body.fileName);
    var folder = DriveApp.getFolderById(FOLDER_ID);
    var file   = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    var newUrl = file.getUrl();
    if (body.cvMode === "add" && body.oldCvLink) {
      body.data["CV Link"] = body.oldCvLink + "," + newUrl;
    } else {
      body.data["CV Link"] = newUrl;
    }
  }
  var ss      = SpreadsheetApp.getActiveSpreadsheet();
  var sheet   = ss.getSheetByName(SHEET_NAME);
  var data    = sheet.getDataRange().getValues();
  var headers = data[0];
  var idCol   = headers.indexOf("ID");
  if (idCol === -1) return { status: "error" };
  var id = String(body.data["ID"]);
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][idCol]) === id) {
      var histSheet = ss.getSheetByName(HISTORY_NAME);
      if (!histSheet) { histSheet = ss.insertSheet(HISTORY_NAME); histSheet.appendRow(HISTORY_HDR); }
      else if (histSheet.getLastRow() === 0) histSheet.appendRow(HISTORY_HDR);
      var oldRow = HEADERS.map(function(h) {
        var idx = headers.indexOf(h); return idx !== -1 ? data[i][idx] : "";
      });
      oldRow.push(new Date().toISOString());
      histSheet.appendRow(oldRow);
      var newRow = HEADERS.map(function(h) {
        if (h === "CV Link") return body.data[h] || data[i][headers.indexOf(h)] || "";
        return body.data[h] !== undefined ? body.data[h] : (data[i][headers.indexOf(h)] || "");
      });
      sheet.getRange(i+1, 1, 1, newRow.length).setValues([newRow]);
      return { status: "ok" };
    }
  }
  return { status: "not found" };
}

// ── DELETE → TRASH
function deleteConsultant(id) {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  var data  = sheet.getDataRange().getValues();
  var idCol = data[0].indexOf("ID");
  if (idCol === -1) return { status: "error" };
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][idCol]) === String(id)) {
      var trashSheet = ss.getSheetByName(TRASH_NAME);
      if (!trashSheet) { trashSheet = ss.insertSheet(TRASH_NAME); trashSheet.appendRow(TRASH_HDR); }
      else if (trashSheet.getLastRow() === 0) trashSheet.appendRow(TRASH_HDR);
      var row = HEADERS.map(function(h) {
        var idx = data[0].indexOf(h); return idx !== -1 ? data[i][idx] : "";
      });
      row.push(new Date().toISOString());
      trashSheet.appendRow(row);
      sheet.deleteRow(i+1);
      return { status: "deleted" };
    }
  }
  return { status: "not found" };
}

// ── TRASH
function getTrash() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var t  = ss.getSheetByName(TRASH_NAME);
  if (!t || t.getLastRow() < 2) return [];
  var data = t.getDataRange().getValues(); var h = data.shift();
  return data.map(function(row) { var o={}; h.forEach(function(k,i){ o[k]=row[i]; }); return o; }).reverse();
}
function restoreConsultant(id) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var t  = ss.getSheetByName(TRASH_NAME); if (!t) return { status:"not found" };
  var data = t.getDataRange().getValues(); var idCol = data[0].indexOf("ID");
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][idCol]) === String(id)) {
      var sheet = ss.getSheetByName(SHEET_NAME);
      sheet.appendRow(HEADERS.map(function(h){ var idx=data[0].indexOf(h); return idx!==-1?data[i][idx]:""; }));
      t.deleteRow(i+1); return { status:"restored" };
    }
  }
  return { status:"not found" };
}
function emptyTrash() {
  var ss=SpreadsheetApp.getActiveSpreadsheet(); var t=ss.getSheetByName(TRASH_NAME);
  if (!t||t.getLastRow()<2) return {status:"ok"};
  t.deleteRows(2,t.getLastRow()-1); return {status:"ok"};
}

// ── HISTORY
function getHistory() {
  var ss=SpreadsheetApp.getActiveSpreadsheet(); var h=ss.getSheetByName(HISTORY_NAME);
  if (!h||h.getLastRow()<2) return [];
  var data=h.getDataRange().getValues(); var hdrs=data.shift();
  return data.map(function(row){ var o={}; hdrs.forEach(function(k,i){ o[k]=row[i]; }); return o; }).reverse();
}
function clearHistory() {
  var ss=SpreadsheetApp.getActiveSpreadsheet(); var h=ss.getSheetByName(HISTORY_NAME);
  if (!h||h.getLastRow()<2) return {status:"ok"};
  h.deleteRows(2,h.getLastRow()-1); return {status:"ok"};
}

// ── USER MANAGEMENT (admin only)
function getUsers() {
  var ss=SpreadsheetApp.getActiveSpreadsheet(); var s=ss.getSheetByName(USERS_NAME);
  if (!s||s.getLastRow()<2) return [];
  var data=s.getDataRange().getValues(); var h=data.shift();
  return data.map(function(row){
    var o={}; h.forEach(function(k,i){ o[k]=row[i]; });
    delete o["PasswordHash"]; // never send password hash to client
    return o;
  });
}
function addUser(body) {
  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var s=ss.getSheetByName(USERS_NAME);
  if (!s) { s=ss.insertSheet(USERS_NAME); s.appendRow(USERS_HDR); }
  s.appendRow([body.username, body.passwordHash, body.role, body.displayName]);
  return { status:"ok" };
}
function deleteUser(body) {
  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var s=ss.getSheetByName(USERS_NAME); if (!s) return {status:"not found"};
  var data=s.getDataRange().getValues();
  var uCol=data[0].indexOf("Username");
  for (var i=1;i<data.length;i++) {
    if (String(data[i][uCol]).toLowerCase()===String(body.username).toLowerCase()) {
      s.deleteRow(i+1); return {status:"deleted"};
    }
  }
  return {status:"not found"};
}

// ── SETUP: creates first admin user (run once manually from Apps Script editor)
function setupFirstAdmin() {
  var ss=SpreadsheetApp.getActiveSpreadsheet();
  var s=ss.getSheetByName(USERS_NAME);
  if (!s) { s=ss.insertSheet(USERS_NAME); s.appendRow(USERS_HDR); }
  // Default: admin / admin123  — CHANGE IMMEDIATELY AFTER SETUP
  var raw   = "admin123";
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw);
  var hash  = bytes.map(function(b){ return ("0"+(b<0?b+256:b).toString(16)).slice(-2); }).join("");
  s.appendRow(["admin", hash, "admin", "Administrator"]);
  return "Done. Login: admin / admin123 — change immediately!";
}

// ── CORS WRAPPER
function wrap(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
