/**
 * Indian Street Food survey - PUBLIC version for Google Apps Script.
 *
 * What it does
 *  - Receives finished answers from the survey page (hosted on GitHub Pages) and saves each one
 *    into a PRIVATE Google Sheet that is created in YOUR Drive.
 *  - (Optional) can also serve the survey page itself if you add an HTML file named "Index".
 *    Respondents never see the sheet, other answers or any Google screen. Only you can open it.
 *  - Builds a "Progress" tab with live counts for your quotas (students, working people, attention checks).
 *
 * Setup (about 3 minutes):
 *  1. script.google.com > New project > paste this whole file over the sample code > Save.
 *  2. Pick the function "setup" in the toolbar > Run > approve the permission prompt.
 *     The Execution log shows the link of your private results sheet.
 *  3. Deploy > New deployment > type: Web app > Execute as: Me, Who has access: Anyone > Deploy.
 *  4. Copy the Web app URL (ends in /exec) into config.js of the GitHub site.
 */

var SHEET_NAME = "Responses";
var TITLE = "Indian street food survey";

function doGet() {
  try {
    return HtmlService.createHtmlOutputFromFile("Index")
      .setTitle(TITLE)
      .addMetaTag("viewport", "width=device-width, initial-scale=1")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (e) {
    return ContentService.createTextOutput("Survey receiver is running.");   // GitHub Pages mode: no Index file needed
  }
}

/** Receives one finished answer posted by the survey page. Replies with {"ok":true/false} only. */
function doPost(e) {
  var res = saveResponse(e && e.postData ? e.postData.contents : "");
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

/** Run this once from the editor. It authorises the script and creates the private results sheet. */
function setup() {
  var ss = getSpreadsheet_();
  Logger.log("Your PRIVATE results sheet: " + ss.getUrl());
}

/** Called by the survey page when a respondent finishes. Returns only {ok: true/false}. */
function saveResponse(json) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    if (typeof json !== "string" || json.length > 80000) throw new Error("payload size");
    var p = JSON.parse(json);
    if (!p || typeof p.id !== "string" || p.id.length > 64 ||
        !Array.isArray(p.header) || !Array.isArray(p.row) ||
        p.header.length !== p.row.length || p.row.length < 10 || p.row.length > 300) throw new Error("payload shape");
    var a = p.raw && p.raw.answers;                    // basic sanity: must be a consented adult answer
    if (!a || !a.C0 || a.C0.i !== 0 || !a.Q1 || !(a.Q1.i >= 1)) throw new Error("not a completed consented answer");
    var sh = getSheet_(p.header);
    if (sh.getLastColumn() !== p.row.length + 1) throw new Error("column count changed");
    if (sh.getLastRow() > 1) {                       // a retry of an answer that is already stored
      var ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) if (ids[i][0] === p.id) return { ok: true, duplicate: true };
    }
    var row = p.row.map(clean_);
    row.push(JSON.stringify(p.raw || {}).slice(0, 45000));
    sh.appendRow(row);
    return { ok: true };
  } catch (e) {
    console.error(e);
    return { ok: false };
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function clean_(v) {
  if (typeof v === "number" || typeof v === "boolean") return v;
  if (v === null || v === undefined) return "";
  v = String(v).slice(0, 1000);
  return /^[=+\-@\t\r]/.test(v) ? "'" + v : v;     // a typed answer can never become a spreadsheet formula
}

function getSpreadsheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty("SHEET_ID");
  if (id) return SpreadsheetApp.openById(id);
  var ss = SpreadsheetApp.create("Indian street food survey - responses (PRIVATE)");
  props.setProperty("SHEET_ID", ss.getId());
  return ss;
}

function getSheet_(header) {
  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) { sh = ss.getSheets()[0]; sh.setName(SHEET_NAME); }
  if (sh.getLastRow() === 0) {
    var h = header.map(clean_);
    h.push("raw_json");
    sh.appendRow(h);
    sh.setFrozenRows(1);
    buildProgress_(ss, h);
  }
  return sh;
}

function col_(h, name) {
  var n = h.indexOf(name) + 1, s = "";
  while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function buildProgress_(ss, h) {
  var pr = ss.getSheetByName("Progress") || ss.insertSheet("Progress");
  var R = function (name) { return SHEET_NAME + "!" + col_(h, name) + "2:" + col_(h, name); };
  var q1 = R("Q1"), q2 = R("Q2");
  var young = ["18–24","25–35"], student = "Student", working = ["Employed","Self-employed"];
  function countYoung(extra) {
    return young.map(function (y) { return 'COUNTIFS(' + q1 + ',"' + y + '"' + (extra || '') + ')'; }).join("+");
  }
  var workingF = working.map(function (w) { return countYoung(',' + q2 + ',"' + w + '"'); }).join("+");
  var rows = [
    ["Completed answers", "=COUNTA(" + R("id") + ")", ""],
    ["Aged 18-35", "=" + countYoung(""), ""],
    ["Students aged 18-35", "=" + countYoung("," + q2 + ',"' + student + '"'), "target 80"],
    ["Working aged 18-35 (employed or self-employed)", "=" + workingF, "target 50"],
    ["Failed attention check (exclude)", "=COUNTIF(" + R("attention_ok") + ",0)", ""],
    ["Median minutes to finish", "=IFERROR(MEDIAN(" + R("minutes") + "),\"\")", ""]
  ];
  pr.clear();
  pr.getRange(1, 1, 1, 3).setValues([["Quota check (updates by itself)", "Now", "Goal"]]).setFontWeight("bold");
  rows.forEach(function (r, i) {
    pr.getRange(i + 2, 1).setValue(r[0]);
    pr.getRange(i + 2, 2).setFormula(r[1]);
    pr.getRange(i + 2, 3).setValue(r[2]);
  });
  pr.setColumnWidth(1, 340);
}
