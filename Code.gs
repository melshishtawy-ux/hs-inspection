/**
 * Smart Inspection System - API backend (Google Apps Script)
 * Deploy as: Web app -> Execute as: Me -> Who has access: Anyone
 * The frontend (PWA) calls this with POST requests (JSON body, Content-Type text/plain).
 *
 * Sheets used: "Users" (A=username, B=password, C=role) + one sheet per category.
 */

var SESSION_TTL = 21600; // 6 hours (max allowed by CacheService)
var PHOTO_FOLDER_NAME = "HS Inspection Photos";

var DAILY_CATEGORIES = [
  "MHEs", "Docks", "Racks", "Fire System", "Electric Room",
  "Emergency Preparedness", "Elevator", "Pick Tower", "Cafeteria", "Open yard"
];
var ALLOWED_CATEGORIES = DAILY_CATEGORIES.concat([
  "Fire Fighting - CFC3", "Fire Fighting - CFC4", "Frist Aid Cases", "Facility",
  "Documentation", "Inspection"
]);

// ---------------------------------------------------------------- entry points
function doGet() {
  return json_({ ok: true, data: "Smart Inspection API is running" });
}

function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents);
    var action = req.action;

    if (action === "login") {
      return json_({ ok: true, data: login_(req.username, req.password) });
    }

    var session = getSession_(req.token); // throws "AUTH" if invalid/expired

    if (action === "getDashboardData") {
      requireRole_(session, "Manager");
      return json_({ ok: true, data: getDashboardData_() });
    }
    if (action === "getInspectorDashboard") {
      return json_({ ok: true, data: getInspectorDashboard_(session.username) });
    }
    if (action === "submitData") {
      return json_({ ok: true, data: submitData_(req.data, session.username) });
    }
    if (action === "logout") {
      CacheService.getScriptCache().remove("tok_" + req.token);
      return json_({ ok: true, data: "bye" });
    }
    throw new Error("Unknown action");
  } catch (err) {
    var msg = String(err && err.message ? err.message : err);
    if (msg === "AUTH") return json_({ ok: false, authError: true, message: "Session expired" });
    return json_({ ok: false, message: msg });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---------------------------------------------------------------- auth
function login_(username, password) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Users");
  if (!sheet) throw new Error("'Users' sheet not found!");
  var u = (username || "").toString().trim();
  var p = (password || "").toString().trim();
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var sheetUser = data[i][0].toString().trim();
    var sheetPass = data[i][1].toString().trim();
    if (sheetUser === u && sheetPass === p) {
      var role = data[i][2].toString().trim();
      var token = Utilities.getUuid() + Utilities.getUuid();
      CacheService.getScriptCache().put(
        "tok_" + token, JSON.stringify({ username: sheetUser, role: role }), SESSION_TTL);
      return { token: token, username: sheetUser, role: role };
    }
  }
  throw new Error("Invalid Username or Password!");
}

function getSession_(token) {
  if (!token) throw new Error("AUTH");
  var raw = CacheService.getScriptCache().get("tok_" + token);
  if (!raw) throw new Error("AUTH");
  return JSON.parse(raw);
}

function requireRole_(session, role) {
  if (session.role !== role) throw new Error("Not allowed");
}

// ---------------------------------------------------------------- manager dashboard
function getDashboardData_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets();
  var stats = {};

  for (var i = 0; i < sheets.length; i++) {
    var sheetName = sheets[i].getName();
    if (sheetName === "Users" || sheetName === "Inspections") continue;

    var data = sheets[i].getDataRange().getValues();
    var totalInspections = 0;
    var overallCompliant = 0;
    var overallTotal = 0;
    var questionsStats = [];

    if (data.length > 1) {
      totalInspections = data.length - 1;
      var headers = data[0];

      for (var c = 3; c < headers.length; c += 3) {
        var hText = headers[c];
        if (hText && hText.toString().indexOf("Q") === 0) {
          questionsStats.push({
            index: c,
            text: hText.toString().replace(/^Q\d+:\s*/, ""),
            compliant: 0,
            nonCompliant: 0,
            rate: -1
          });
        }
      }

      for (var r = 1; r < data.length; r++) {
        for (var q = 0; q < questionsStats.length; q++) {
          var ans = data[r][questionsStats[q].index];
          if (ans === "Compliant") {
            questionsStats[q].compliant++;
            overallCompliant++;
            overallTotal++;
          } else if (ans === "Not Compliant") {
            questionsStats[q].nonCompliant++;
            overallTotal++;
          }
        }
      }

      for (var q2 = 0; q2 < questionsStats.length; q2++) {
        var qTotal = questionsStats[q2].compliant + questionsStats[q2].nonCompliant;
        if (qTotal > 0) {
          questionsStats[q2].rate = Math.round((questionsStats[q2].compliant / qTotal) * 100);
        }
      }
    }

    stats[sheetName] = {
      total: totalInspections,
      rate: overallTotal > 0 ? Math.round((overallCompliant / overallTotal) * 100) : 0,
      questions: questionsStats
    };
  }
  return stats;
}

// ---------------------------------------------------------------- inspector dashboard
function getInspectorDashboard_(username) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tz = ss.getSpreadsheetTimeZone();
  var sheets = ss.getSheets();
  var todayStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  var targetUser = (username || "").toString().trim().toLowerCase();

  var todayCompletedSet = {};
  var historyByDate = {};

  for (var i = 0; i < sheets.length; i++) {
    var sheetName = sheets[i].getName();
    if (sheetName === "Users" || sheetName === "Inspections") continue;

    var data = sheets[i].getDataRange().getValues();
    if (data.length <= 1) continue;

    for (var r = 1; r < data.length; r++) {
      var rowUser = data[r][1] ? data[r][1].toString().trim().toLowerCase() : "";
      if (rowUser !== targetUser) continue;

      var rawDate = data[r][0];
      var dateObj = rawDate instanceof Date ? rawDate : new Date(rawDate);
      if (isNaN(dateObj.getTime())) continue;

      var dateStr = Utilities.formatDate(dateObj, tz, "yyyy-MM-dd");
      var timeStr = Utilities.formatDate(dateObj, tz, "hh:mm a");
      var freq = data[r][2] ? data[r][2].toString().trim() : "";

      if (!historyByDate[dateStr]) historyByDate[dateStr] = [];
      historyByDate[dateStr].push({ category: sheetName, frequency: freq, time: timeStr });

      if (dateStr === todayStr && freq === "Daily") todayCompletedSet[sheetName] = true;
    }
  }

  var completedDaily = [];
  var remainingDaily = [];
  for (var d = 0; d < DAILY_CATEGORIES.length; d++) {
    var cat = DAILY_CATEGORIES[d];
    if (todayCompletedSet[cat]) completedDaily.push(cat);
    else remainingDaily.push(cat);
  }

  var sortedDates = Object.keys(historyByDate).sort(function (a, b) {
    return a < b ? 1 : (a > b ? -1 : 0);
  });
  var history = sortedDates.map(function (dt) {
    return { date: dt, items: historyByDate[dt] };
  });

  return {
    todayDate: todayStr,
    totalDaily: DAILY_CATEGORIES.length,
    completedDaily: completedDaily,
    remainingDaily: remainingDaily,
    history: history
  };
}

// ---------------------------------------------------------------- submit
function photoFolder_() {
  var it = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER_NAME);
}

function submitData_(data, username) {
  if (!data || ALLOWED_CATEGORIES.indexOf(data.category) === -1) {
    throw new Error("Invalid category");
  }
  if (!data.answers || !data.answers.length) throw new Error("No answers");

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = data.category;
    var sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      var headers = ["Date & Time", "Inspector Name", "Frequency"];
      for (var j = 0; j < data.answers.length; j++) {
        headers.push("Q" + (j + 1) + ": " + data.answers[j].question);
        headers.push("Remarks (Q" + (j + 1) + ")");
        headers.push("Photo (Q" + (j + 1) + ")");
      }
      sheet.appendRow(headers);
      sheet.getRange(1, 1, 1, headers.length)
        .setFontWeight("bold").setBackground("#4776E6").setFontColor("white");
      sheet.setFrozenRows(1);
    }

    var rowData = [new Date(), username, data.frequency];
    var folder = null;
    for (var i = 0; i < data.answers.length; i++) {
      var ans = data.answers[i];
      rowData.push(ans.status);
      rowData.push(ans.remark || "");

      if (ans.photoData && ans.photoName) {
        if (!folder) folder = photoFolder_();
        var contentType = ans.photoData.substring(5, ans.photoData.indexOf(";"));
        var bytes = Utilities.base64Decode(ans.photoData.split(",")[1]);
        var blob = Utilities.newBlob(bytes, contentType, ans.photoName);
        var file = folder.createFile(blob);
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

        var fileId = file.getId();
        var viewLink = "https://drive.google.com/file/d/" + fileId + "/view";
        var imageLink = "https://drive.google.com/uc?export=view&id=" + fileId;
        rowData.push('=HYPERLINK("' + viewLink + '", IMAGE("' + imageLink + '"))');
      } else {
        rowData.push("");
      }
    }
    sheet.appendRow(rowData);
    sheet.setRowHeight(sheet.getLastRow(), 80);
    return "Report submitted successfully to [" + sheetName + "] tab!";
  } finally {
    lock.releaseLock();
  }
}
