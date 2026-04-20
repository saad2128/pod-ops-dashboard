// ============================================================
//  ISSUES DASHBOARD — Managed by Saad Aslam
//  v3.0 — Completed Task Details, Pod Leaderboard, Bulk Entry
// ============================================================

// ─── SHEET NAMES ─────────────────────────────────────────────
const SHEET_ISSUES           = "Issues";
const SHEET_DASHBOARD        = "Executive Dashboard";
const SHEET_WEEKLY_TASKS     = "Weekly Task Log";
const SHEET_WEEKLY_SUMMARY   = "Weekly Summary";
const SHEET_CONFIG           = "Config";
const SHEET_COMPLETED_TASKS  = "Completed Tasks";   // NEW
const SHEET_LEADERBOARD      = "Pod Leaderboard";   // NEW

// ─── PODS ────────────────────────────────────────────────────
const ALL_PODS = [
  "Pod-1","Pod-2","Pod-3","Pod-4","Pod-5","Pod-6",
  "Pod-7","Pod-8","Pod-9","Pod-10","Pod-11","Pod-12"
];

// ─── COLOURS ─────────────────────────────────────────────────
const COLOR = {
  BLOCKER:   "#FF4444",
  HEADER_BG: "#1A237E",
  HEADER_FG: "#FFFFFF",
  ALT_ROW:   "#E8EAF6",
  ACCENT:    "#283593",
};

// ─── COLUMN DEFINITIONS ──────────────────────────────────────
const ISSUE_HEADERS = [
  "Creator Name","Status","Pod","Issue Category",
  "Task ID","GitHub Task No","Issue Description",
  "Horizon Evaluation Link","Discord Thread",
  "Artifact (Screenshot/PDF)","Comments","Date Logged"
];

const TASK_HEADERS = [
  "Week Start (Mon)","Pod","Pod Lead Name",
  "Total Tasks Assigned","Total Tasks Completed",
  "Completion %","Blockers Count","Notes","Logged At"
];

// NEW — Completed Task detail columns
const COMPLETED_TASK_HEADERS = [
  "Week Start","Pod","Pod Lead Name",
  "GitHub Task No","GitHub Task Link",
  "Task Description","Start Date","End Date","Logged At"
];

// ============================================================
//  onOpen — menus
// ============================================================
function onOpen() {
  var ui = SpreadsheetApp.getUi();

  ui.createMenu("📋 Issues")
    .addItem("➕ Add New Issue",            "showAddIssueDialog")
    .addItem("📥 Import from CSV Paste",    "showCsvImportDialog")
    .addSeparator()
    .addItem("🔄 Refresh Dashboard",        "buildExecutiveDashboard")
    .addItem("🎨 Format Issues Sheet",      "formatIssuesSheet")
    .addToUi();

  ui.createMenu("📊 Pod Lead Portal")
    .addItem("➕ Log This Week's Tasks",       "showWeeklyTaskDialog")
    .addItem("📅 Log Previous Weeks (Bulk)",   "showBulkHistoryDialog")
    .addSeparator()
    .addItem("🔄 Refresh Weekly Summary",      "buildWeeklySummary")
    .addItem("🏆 Refresh Pod Leaderboard",     "buildLeaderboard")
    .addItem("📋 View Pod History",            "showPodHistoryDialog")
    .addToUi();

  ui.createMenu("📈 Reports")
    .addItem("📊 Rebuild Executive Dashboard", "buildExecutiveDashboard")
    .addItem("📅 Rebuild Weekly Summary",      "buildWeeklySummary")
    .addItem("🏆 Rebuild Pod Leaderboard",     "buildLeaderboard")
    .addToUi();

  ui.createMenu("⚙️ Setup")
    .addItem("🏗️ Initialize All Sheets",           "initializeAllSheets")
    .addItem("⏱️ Set Weekly Auto-Refresh Trigger", "setWeeklyTrigger")
    .addItem("❌ Remove All Triggers",             "removeAllTriggers")
    .addSeparator()
    .addItem("ℹ️ About", "showAbout")
    .addToUi();
}

// ============================================================
//  INITIALIZATION
// ============================================================
function initializeAllSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  _ensureSheet(ss, SHEET_ISSUES,          setupIssuesSheet);
  _ensureSheet(ss, SHEET_WEEKLY_TASKS,    setupWeeklyTaskSheet);
  _ensureSheet(ss, SHEET_COMPLETED_TASKS, setupCompletedTaskSheet);
  _ensureSheet(ss, SHEET_WEEKLY_SUMMARY,  function(){});
  _ensureSheet(ss, SHEET_DASHBOARD,       function(){});
  _ensureSheet(ss, SHEET_LEADERBOARD,     function(){});
  _ensureSheet(ss, SHEET_CONFIG,          setupConfigSheet);
  buildExecutiveDashboard();
  buildWeeklySummary();
  buildLeaderboard();
  SpreadsheetApp.getUi().alert("✅ All sheets initialized!\n\nManaged by Saad Aslam");
}

function _ensureSheet(ss, name, setupFn) {
  var sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); setupFn(sh); }
  return sh;
}

// ─── ISSUES SHEET ────────────────────────────────────────────
function setupIssuesSheet(sh) {
  sh = sh || SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ISSUES);
  sh.clearContents(); sh.clearFormats(); sh.clearConditionalFormatRules();
  var hdr = sh.getRange(1, 1, 1, ISSUE_HEADERS.length);
  hdr.setValues([ISSUE_HEADERS]);
  _styleHeader(hdr);
  sh.setFrozenRows(1);
  var widths = [140,100,80,150,260,110,320,180,180,200,220,130];
  widths.forEach(function(w, i){ sh.setColumnWidth(i + 1, w); });
  sh.getRange(2, 2, 1000, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(["Open","In Progress","Blocker","Resolved","Closed"], true).build());
  sh.getRange(2, 3, 1000, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(ALL_PODS, true).build());
  var statusRange = sh.getRange("B2:B1000");
  sh.setConditionalFormatRules([
    _cfRule(statusRange, "Blocker",     "#FF4444", "#FFFFFF"),
    _cfRule(statusRange, "Open",        "#BBDEFB", "#0D47A1"),
    _cfRule(statusRange, "In Progress", "#FFF9C4", "#F57F17"),
    _cfRule(statusRange, "Resolved",    "#C8E6C9", "#1B5E20"),
    _cfRule(statusRange, "Closed",      "#EEEEEE", "#424242"),
  ]);
}

// ─── WEEKLY TASK SHEET ───────────────────────────────────────
function setupWeeklyTaskSheet(sh) {
  sh = sh || SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_WEEKLY_TASKS);
  sh.clearContents(); sh.clearFormats(); sh.clearConditionalFormatRules();
  var hdr = sh.getRange(1, 1, 1, TASK_HEADERS.length);
  hdr.setValues([TASK_HEADERS]);
  _styleHeader(hdr);
  sh.setFrozenRows(1);
  [130,80,150,150,160,110,120,280,150].forEach(function(w, i){ sh.setColumnWidth(i + 1, w); });
  var pctRange = sh.getRange("F2:F1000");
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberLessThan(50).setBackground("#FFCDD2").setFontColor("#B71C1C").setBold(true)
      .setRanges([pctRange]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(50,79).setBackground("#FFF9C4").setFontColor("#E65100").setBold(true)
      .setRanges([pctRange]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThanOrEqualTo(80).setBackground("#C8E6C9").setFontColor("#1B5E20").setBold(true)
      .setRanges([pctRange]).build(),
  ]);
}

// ─── COMPLETED TASKS SHEET (NEW) ─────────────────────────────
function setupCompletedTaskSheet(sh) {
  sh = sh || SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_COMPLETED_TASKS);
  sh.clearContents(); sh.clearFormats(); sh.clearConditionalFormatRules();
  var hdr = sh.getRange(1, 1, 1, COMPLETED_TASK_HEADERS.length);
  hdr.setValues([COMPLETED_TASK_HEADERS]);
  _styleHeader(hdr, 11, "#1B5E20");
  sh.setFrozenRows(1);
  [120,80,140,130,260,280,110,110,140].forEach(function(w, i){ sh.setColumnWidth(i + 1, w); });
  sh.setTabColor("#1B5E20");
}

// ─── CONFIG SHEET ────────────────────────────────────────────
function setupConfigSheet(sh) {
  sh = sh || SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CONFIG);
  sh.clearContents();
  sh.getRange(1,1,3,2).setValues([
    ["Setting","Value"],
    ["Organization Name","Your Organization"],
    ["Managed By","Saad Aslam"],
  ]);
  _styleHeader(sh.getRange(1, 1, 1, 2));
  sh.setColumnWidth(1, 240); sh.setColumnWidth(2, 360);
}

// ============================================================
//  FORMAT ISSUES
// ============================================================
function formatIssuesSheet() {
  var sh = _getSheet(SHEET_ISSUES);
  if (!sh) return;
  var last = Math.max(sh.getLastRow(), 2);
  for (var r = 2; r <= last; r++) {
    sh.getRange(r, 1, 1, ISSUE_HEADERS.length)
      .setBackground(r % 2 === 0 ? COLOR.ALT_ROW : "#FFFFFF")
      .setVerticalAlignment("middle").setWrap(true);
  }
  SpreadsheetApp.getActiveSpreadsheet().toast("Issues sheet formatted.", "Done", 3);
}

// ============================================================
//  ADD ISSUE DIALOG
// ============================================================
function showAddIssueDialog() {
  var podOptions = ALL_PODS.map(function(p){ return '<option value="'+p+'">'+p+'</option>'; }).join("");
  var html = HtmlService.createHtmlOutput(
'<!DOCTYPE html><html><head><style>' +
'*{box-sizing:border-box}body{font-family:Arial,sans-serif;margin:0;padding:16px;background:#f8f9fa;font-size:13px;}' +
'h2{color:#1A237E;margin:0 0 14px;font-size:15px;border-bottom:2px solid #1A237E;padding-bottom:7px;}' +
'label{display:block;font-size:11px;font-weight:700;color:#37474F;margin:9px 0 3px;text-transform:uppercase;}' +
'input,select,textarea{width:100%;padding:8px 10px;border:1px solid #CFD8DC;border-radius:4px;font-size:13px;background:#fff;}' +
'textarea{height:76px;resize:vertical;}.g2{display:grid;grid-template-columns:1fr 1fr;gap:10px;}' +
'.btn{background:#1A237E;color:#fff;border:none;padding:11px;border-radius:5px;cursor:pointer;font-size:14px;font-weight:600;width:100%;margin-top:14px;}' +
'.req{color:#D32F2F;}' +
'</style></head><body>' +
'<h2>&#10133; Log New Issue</h2>' +
'<label>Creator Name <span class="req">*</span></label><input id="creator" placeholder="e.g. Rajat Joshi">' +
'<div class="g2"><div><label>Status <span class="req">*</span></label><select id="status"><option>Open</option><option>In Progress</option><option>Blocker</option><option>Resolved</option><option>Closed</option></select></div>' +
'<div><label>Pod <span class="req">*</span></label><select id="pod">'+podOptions+'</select></div></div>' +
'<label>Issue Category <span class="req">*</span></label><input id="category" placeholder="e.g. Teapot Backend, UI Bug">' +
'<div class="g2"><div><label>Task ID</label><input id="taskid" placeholder="UUID or Task Ref"></div>' +
'<div><label>GitHub Task No</label><input id="github" type="number" placeholder="e.g. 895"></div></div>' +
'<label>Issue Description <span class="req">*</span></label><textarea id="desc" placeholder="Describe the issue..."></textarea>' +
'<div class="g2"><div><label>Horizon Evaluation Link</label><input id="horizon" placeholder="https://..."></div>' +
'<div><label>Discord Thread</label><input id="discord" placeholder="https://..."></div></div>' +
'<label>Artifact (Screenshot / PDF URL)</label><input id="artifact" placeholder="https://drive.google.com/...">' +
'<label>Comments</label><textarea id="comments" placeholder="Any additional context..."></textarea>' +
'<button class="btn" onclick="submit()">Submit Issue</button>' +
'<script>function submit(){var d={creator:document.getElementById("creator").value.trim(),status:document.getElementById("status").value,pod:document.getElementById("pod").value,category:document.getElementById("category").value.trim(),taskid:document.getElementById("taskid").value.trim(),github:document.getElementById("github").value.trim(),desc:document.getElementById("desc").value.trim(),horizon:document.getElementById("horizon").value.trim(),discord:document.getElementById("discord").value.trim(),artifact:document.getElementById("artifact").value.trim(),comments:document.getElementById("comments").value.trim()};if(!d.creator||!d.category||!d.desc){alert("Please fill all required fields (*)");return;}google.script.run.withSuccessHandler(function(){alert("Issue logged!");google.script.host.close();}).withFailureHandler(function(e){alert("Error: "+e.message);}).addIssueFromDialog(d);}<\/script>' +
'</body></html>'
  ).setWidth(530).setHeight(640).setTitle("Log New Issue");
  SpreadsheetApp.getUi().showModalDialog(html, "Log New Issue");
}

function addIssueFromDialog(data) {
  var sh = _getOrCreateSheet(SHEET_ISSUES, setupIssuesSheet);
  sh.appendRow([data.creator, data.status, data.pod, data.category, data.taskid,
    data.github ? Number(data.github) : "", data.desc, data.horizon, data.discord,
    data.artifact, data.comments, new Date()]);
  _applyAlternatingRow(sh);
  buildExecutiveDashboard();
}

// ============================================================
//  CSV IMPORT
// ============================================================
function showCsvImportDialog() {
  var html = HtmlService.createHtmlOutput(
'<!DOCTYPE html><html><head><style>body{font-family:Arial,sans-serif;padding:16px;font-size:13px;}h2{color:#1A237E;font-size:14px;border-bottom:2px solid #1A237E;padding-bottom:6px;}label{font-size:11px;font-weight:700;color:#37474F;display:block;margin:8px 0 3px;text-transform:uppercase;}textarea{width:100%;height:200px;font-family:monospace;font-size:11px;border:1px solid #CFD8DC;border-radius:4px;padding:8px;box-sizing:border-box;}.btn{background:#1A237E;color:#fff;border:none;padding:10px;border-radius:4px;cursor:pointer;font-size:13px;font-weight:600;width:100%;margin-top:10px;}p{font-size:11px;color:#546E7A;line-height:1.6;}</style></head><body>' +
'<h2>&#128229; Import Issues from CSV</h2>' +
'<p>Columns: Creator Name, Status, Pod, Issue Category, Task ID, GitHub Task No, Issue Description, Horizon Link, Discord Thread, Artifact, Comments</p>' +
'<label>Paste CSV rows below</label><textarea id="csv" placeholder="Paste CSV rows here..."></textarea>' +
'<button class="btn" onclick="submit()">Import</button>' +
'<script>function submit(){var csv=document.getElementById("csv").value.trim();if(!csv){alert("Please paste CSV content.");return;}google.script.run.withSuccessHandler(function(msg){alert(msg);google.script.host.close();}).withFailureHandler(function(e){alert("Error: "+e.message);}).importCsvData(csv);}<\/script>' +
'</body></html>'
  ).setWidth(500).setHeight(400).setTitle("Import CSV");
  SpreadsheetApp.getUi().showModalDialog(html, "Import Issues from CSV");
}

function importCsvData(csvText) {
  var sh = _getOrCreateSheet(SHEET_ISSUES, setupIssuesSheet);
  var lines = csvText.split("\n").filter(function(l){ return l.trim(); });
  var now = new Date(), imported = 0;
  lines.forEach(function(line, idx){
    var cols = _parseCsvLine(line);
    if (cols.length < 7) return;
    if (idx === 0 && cols[0].toLowerCase().indexOf("creator") !== -1) return;
    sh.appendRow([cols[0]||"", cols[1]||"Open", cols[2]||"", cols[3]||"",
      cols[4]||"", cols[5] ? Number(cols[5]) : "", cols[6]||"",
      cols[7]||"", cols[8]||"", cols[9]||"", cols[10]||"", now]);
    imported++;
  });
  _applyAlternatingRow(sh);
  buildExecutiveDashboard();
  return "✅ Imported " + imported + " issue(s).";
}

// ============================================================
//  WEEKLY TASK DIALOG — CURRENT WEEK (with completed task details)
// ============================================================
function showWeeklyTaskDialog() {
  var podOptions = ALL_PODS.map(function(p){ return '<option value="'+p+'">'+p+'</option>'; }).join("");
  var weekStart  = _getMondayOfCurrentWeek();
  var tz         = Session.getScriptTimeZone();
  var weekStr    = Utilities.formatDate(weekStart, tz, "yyyy-MM-dd");

  // Use array join to build HTML — avoids <\/script> closing the block prematurely
  var lines = [
    '<!DOCTYPE html><html><head><meta charset="utf-8"><style>',
    '*{box-sizing:border-box}',
    'body{font-family:Arial,sans-serif;margin:0;padding:16px;background:#f0f2f5;font-size:13px;}',
    'h2{color:#1A237E;margin:0 0 12px;font-size:15px;border-bottom:2px solid #283593;padding-bottom:7px;}',
    'label{font-size:11px;font-weight:700;color:#37474F;display:block;margin:8px 0 3px;text-transform:uppercase;}',
    'input,select,textarea{width:100%;padding:8px 10px;border:1px solid #CFD8DC;border-radius:4px;font-size:13px;background:#fff;}',
    'input[type=date]{cursor:pointer;}',
    'textarea{height:60px;resize:vertical;}',
    '.g2{display:grid;grid-template-columns:1fr 1fr;gap:10px;}',
    '.pct{font-size:28px;font-weight:800;color:#1A237E;text-align:center;padding:8px;background:#E8EAF6;border-radius:8px;margin:10px 0 4px;}',
    '.info{background:#E3F2FD;border-left:4px solid #1976D2;padding:8px 10px;border-radius:4px;font-size:12px;color:#0D47A1;margin-bottom:10px;}',
    '.sec-title{font-size:13px;font-weight:700;color:#1A237E;margin:16px 0 8px;padding:8px 12px;background:#E8EAF6;border-radius:6px;border-left:4px solid #1A237E;display:none;}',
    '.task-card{background:#fff;border:1px solid #CFD8DC;border-radius:8px;padding:12px;margin-bottom:8px;box-shadow:0 1px 3px rgba(0,0,0,.07);}',
    '.task-num{font-size:11px;font-weight:700;color:#283593;text-transform:uppercase;margin-bottom:8px;}',
    '.req-badge{display:inline-block;font-size:9px;background:#FFEBEE;color:#C62828;padding:2px 5px;border-radius:3px;margin-left:4px;font-weight:700;}',
    '.btn{background:#283593;color:#fff;border:none;padding:11px;border-radius:5px;cursor:pointer;font-size:14px;font-weight:600;width:100%;margin-top:14px;}',
    '.req{color:#D32F2F;}',
    '#tasks-wrap{max-height:360px;overflow-y:auto;padding-right:4px;}',
    '</style></head><body>',
    '<h2>&#128202; Log This Week\'s Tasks</h2>',
    '<div class="info">&#128197; Week of <strong>' + weekStr + '</strong> (auto-filled)</div>',
    '<div class="g2">',
    '<div><label>Pod <span class="req">*</span></label><select id="pod">' + podOptions + '</select></div>',
    '<div><label>Pod Lead Name <span class="req">*</span></label><input id="lead" placeholder="Your full name"></div>',
    '</div>',
    '<div class="g2">',
    '<div><label>Tasks Assigned <span class="req">*</span></label><input id="assigned" type="number" min="0" placeholder="e.g. 20"></div>',
    '<div><label>Tasks Completed <span class="req">*</span></label><input id="completed" type="number" min="0" placeholder="e.g. 17"></div>',
    '</div>',
    '<div class="pct" id="pct">0%</div>',
    '<label>Blockers Count</label><input id="blockers" type="number" min="0" value="0">',
    '<label>Notes / Key Highlights</label><textarea id="notes" placeholder="Achievements, blocker details..."></textarea>',
    '<div class="sec-title" id="tasks-section">&#9989; Completed Task Details <span class="req-badge">GitHub No &amp; Link required per task</span></div>',
    '<div id="tasks-wrap"><div id="tasks-container"></div></div>',
    '<button class="btn" id="submitBtn">&#9989; Submit</button>',
    '<script>',
    '(function(){',
    '  var WEEK = "' + weekStr + '";',
    '  function v(id){ return document.getElementById(id); }',
    '',
    '  function calc(){',
    '    var a = parseFloat(v("assigned").value)||0;',
    '    var c = parseFloat(v("completed").value)||0;',
    '    var p = a>0 ? Math.round((c/a)*100) : 0;',
    '    var el = v("pct");',
    '    el.textContent = p+"%";',
    '    el.style.color = p>=80?"#1B5E20":p>=50?"#E65100":"#B71C1C";',
    '  }',
    '',
    '  function renderCards(count){',
    '    var sec = v("tasks-section");',
    '    var con = v("tasks-container");',
    '    if(count<=0){ sec.style.display="none"; con.innerHTML=""; return; }',
    '    sec.style.display="block";',
    '    // preserve existing entered values',
    '    var saved = {};',
    '    con.querySelectorAll(".task-card").forEach(function(card){',
    '      var i = card.dataset.idx;',
    '      saved[i] = {',
    '        gno:   (v("gno-"+i)||{value:""}).value,',
    '        glink: (v("glink-"+i)||{value:""}).value,',
    '        desc:  (v("tdesc-"+i)||{value:""}).value,',
    '        sdate: (v("sdate-"+i)||{value:""}).value,',
    '        edate: (v("edate-"+i)||{value:""}).value',
    '      };',
    '    });',
    '    con.innerHTML = "";',
    '    for(var i=1; i<=count; i++){',
    '      var ex = saved[i]||{};',
    '      var card = document.createElement("div");',
    '      card.className = "task-card";',
    '      card.dataset.idx = i;',
    '      var h = "<div class=\\"task-num\\">Task #"+i+"</div>";',
    '      h += "<div class=\\"g2\\">";',
    '      h += "<div><label>GitHub Task No <span class=\\"req\\">*</span></label>";',
    '      h += "<input id=\\"gno-"+i+"\\" type=\\"number\\" placeholder=\\"e.g. 895\\" value=\\""+(ex.gno||"")+"\\"\\></div>";',
    '      h += "<div><label>GitHub Task Link <span class=\\"req\\">*</span></label>";',
    '      h += "<input id=\\"glink-"+i+"\\" placeholder=\\"https://github.com/...\\" value=\\""+(ex.glink||"")+"\\"\\></div>";',
    '      h += "</div>";',
    '      h += "<label>Task Description</label>";',
    '      h += "<textarea id=\\"tdesc-"+i+"\\" placeholder=\\"Brief description...\\">"+(ex.desc||"")+"</textarea>";',
    '      h += "<div class=\\"g2\\">";',
    '      h += "<div><label>Start Date</label><input id=\\"sdate-"+i+"\\" type=\\"date\\" value=\\""+(ex.sdate||"")+"\\"\\></div>";',
    '      h += "<div><label>End Date</label><input id=\\"edate-"+i+"\\" type=\\"date\\" value=\\""+(ex.edate||"")+"\\"\\></div>";',
    '      h += "</div>";',
    '      card.innerHTML = h;',
    '      con.appendChild(card);',
    '    }',
    '  }',
    '',
    '  v("assigned").addEventListener("input", calc);',
    '  v("completed").addEventListener("input", function(){',
    '    calc();',
    '    renderCards(parseInt(v("completed").value)||0);',
    '  });',
    '',
    '  v("submitBtn").addEventListener("click", function(){',
    '    var lead     = v("lead").value.trim();',
    '    var assigned = v("assigned").value;',
    '    var completed = v("completed").value;',
    '    if(!lead||!assigned||!completed){ alert("Please fill all required fields."); return; }',
    '    var c = parseInt(completed)||0;',
    '    var tasks = [];',
    '    for(var i=1; i<=c; i++){',
    '      var gno   = (v("gno-"+i)||{value:""}).value.trim();',
    '      var glink = (v("glink-"+i)||{value:""}).value.trim();',
    '      if(!gno||!glink){ alert("Task #"+i+": GitHub Task No and Link are required."); return; }',
    '      tasks.push({',
    '        gno:   gno,',
    '        glink: glink,',
    '        desc:  (v("tdesc-"+i)||{value:""}).value,',
    '        sdate: (v("sdate-"+i)||{value:""}).value,',
    '        edate: (v("edate-"+i)||{value:""}).value',
    '      });',
    '    }',
    '    var data = {',
    '      pod:       v("pod").value,',
    '      lead:      lead,',
    '      assigned:  Number(assigned),',
    '      completed: Number(completed),',
    '      blockers:  Number(v("blockers").value)||0,',
    '      notes:     v("notes").value.trim(),',
    '      weekStart: WEEK,',
    '      tasks:     tasks',
    '    };',
    '    v("submitBtn").textContent = "Saving...";',
    '    v("submitBtn").disabled = true;',
    '    google.script.run',
    '      .withSuccessHandler(function(){ alert("Weekly log submitted! \\u2705"); google.script.host.close(); })',
    '      .withFailureHandler(function(e){ alert("Error: "+e.message); v("submitBtn").textContent="\\u2705 Submit"; v("submitBtn").disabled=false; })',
    '      .saveWeeklyTaskLog(data);',
    '  });',
    '})();',
    '</sc' + 'ript>',   // split tag so GAS string parser does not misread it
    '</body></html>'
  ];

  var html = HtmlService.createHtmlOutput(lines.join("\n"))
    .setWidth(520).setHeight(660).setTitle("Log Weekly Tasks");
  SpreadsheetApp.getUi().showModalDialog(html, "Log This Week's Tasks");
}

function saveWeeklyTaskLog(data) {
  var sh  = _getOrCreateSheet(SHEET_WEEKLY_TASKS, setupWeeklyTaskSheet);
  var pct = data.assigned > 0 ? Math.round((data.completed / data.assigned) * 100) : 0;
  sh.appendRow([
    new Date(data.weekStart), data.pod, data.lead,
    data.assigned, data.completed, pct,
    data.blockers, data.notes, new Date()
  ]);
  var last = sh.getLastRow();
  sh.getRange(last, 1).setNumberFormat("yyyy-MM-dd");
  sh.getRange(last, 6).setNumberFormat('0"%"');
  sh.getRange(last, 9).setNumberFormat("yyyy-MM-dd HH:mm");

  // Save individual completed task details
  if (data.tasks && data.tasks.length > 0) {
    _saveCompletedTasks(data.weekStart, data.pod, data.lead, data.tasks);
  }

  buildWeeklySummary();
  buildLeaderboard();
}

// ============================================================
//  BULK HISTORICAL ENTRY (with completed task details)
// ============================================================
function showBulkHistoryDialog() {
  var podOptions = ALL_PODS.map(function(p){ return '<option value="'+p+'">'+p+'</option>'; }).join("");
  var tz    = Session.getScriptTimeZone();
  var today = _getMondayOfCurrentWeek();
  var weekOptions = "";
  for (var i = 1; i <= 20; i++) {
    var d = new Date(today);
    d.setDate(today.getDate() - i * 7);
    var wStr = Utilities.formatDate(d, tz, "yyyy-MM-dd");
    weekOptions += '<option value="'+wStr+'">'+wStr+'</option>';
  }

  // Encode pod/week options as JSON so JS can read them safely without string escaping issues
  var podJson  = JSON.stringify(podOptions);
  var weekJson = JSON.stringify(weekOptions);

  var lines = [
    '<!DOCTYPE html><html><head><meta charset="utf-8"><style>',
    '*{box-sizing:border-box}',
    'body{font-family:Arial,sans-serif;margin:0;padding:16px;background:#f0f2f5;font-size:13px;}',
    'h2{color:#1A237E;margin:0 0 4px;font-size:15px;border-bottom:2px solid #283593;padding-bottom:7px;}',
    '.subtitle{font-size:11px;color:#546E7A;margin-bottom:10px;}',
    'label{font-size:11px;font-weight:700;color:#37474F;display:block;margin:7px 0 3px;text-transform:uppercase;letter-spacing:.3px;}',
    'input,select,textarea{width:100%;padding:7px 9px;border:1px solid #CFD8DC;border-radius:4px;font-size:13px;background:#fff;}',
    'input[type=date]{cursor:pointer;}',
    'textarea{height:50px;resize:vertical;}',
    '.g2{display:grid;grid-template-columns:1fr 1fr;gap:8px;}',
    '.g3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:8px;}',
    '.entry-card{background:#fff;border:1px solid #CFD8DC;border-radius:10px;padding:14px;margin-bottom:12px;position:relative;box-shadow:0 1px 4px rgba(0,0,0,.09);}',
    '.entry-title{margin:0 0 8px;font-size:12px;color:#283593;font-weight:700;text-transform:uppercase;letter-spacing:.5px;}',
    '.remove-btn{position:absolute;top:10px;right:10px;background:#FFEBEE;color:#C62828;border:none;border-radius:4px;padding:3px 8px;cursor:pointer;font-size:12px;font-weight:700;}',
    '.task-sub-card{background:#F1F8E9;border:1px solid #C5E1A5;border-radius:6px;padding:10px;margin-bottom:6px;}',
    '.task-sub-title{font-size:10px;font-weight:700;color:#1B5E20;text-transform:uppercase;margin-bottom:6px;}',
    '.tasks-section{margin-top:10px;display:none;}',
    '.tasks-label{font-size:11px;font-weight:700;color:#1B5E20;background:#E8F5E9;padding:6px 10px;border-radius:5px;margin-bottom:8px;display:block;}',
    '.req-note{font-size:9px;background:#FFEBEE;color:#C62828;padding:2px 5px;border-radius:3px;margin-left:4px;font-weight:700;}',
    '.pct-badge{display:inline-block;font-size:20px;font-weight:800;color:#1A237E;background:#E8EAF6;border-radius:6px;padding:4px 12px;margin:6px 0 2px;}',
    '.add-btn{background:#E8F5E9;color:#1B5E20;border:2px dashed #4CAF50;border-radius:6px;padding:10px;width:100%;cursor:pointer;font-size:13px;font-weight:700;margin-bottom:10px;}',
    '.submit-btn{background:#283593;color:#fff;border:none;padding:12px;border-radius:5px;cursor:pointer;font-size:14px;font-weight:700;width:100%;margin-top:4px;}',
    '.submit-btn:disabled{background:#9E9E9E;cursor:default;}',
    '.info{background:#FFF8E1;border-left:4px solid #FFC107;padding:8px 10px;border-radius:4px;font-size:11px;color:#5D4037;margin-bottom:10px;}',
    '#scroll-area{max-height:480px;overflow-y:auto;padding-right:3px;margin-bottom:8px;}',
    '.req{color:#D32F2F;}',
    '</style></head><body>',
    '<h2>&#128197; Log Previous Weeks (Bulk Entry)</h2>',
    '<p class="subtitle">Log completed tasks for past weeks. One card per pod per week.</p>',
    '<div class="info">&#128161; Enter completed count — that many task rows appear. GitHub No &amp; Link required per task.</div>',
    '<div id="scroll-area"></div>',
    '<button class="add-btn" id="addBtn">&#65291; Add Another Entry</button>',
    '<button class="submit-btn" id="submitBtn">&#9989; Submit All Entries</button>',
    '<script>',
    '(function(){',
    '  var PO = ' + podJson + ';',
    '  var WO = ' + weekJson + ';',
    '  var cnt = 0;',
    '',
    '  function g(id){ return document.getElementById(id); }',
    '',
    '  function addCard(){',
    '    cnt++;',
    '    var id = cnt;',
    '    var div = document.createElement("div");',
    '    div.className = "entry-card";',
    '    div.id = "card-" + id;',
    '    var h = "<p class=\\"entry-title\\">Entry #" + id + "</p>";',
    '    if(id > 1) h += "<button class=\\"remove-btn\\" data-id=\\""+id+"\\">&#10005; Remove</button>";',
    '    h += "<div class=\\"g2\\">";',
    '    h += "<div><label>Week (Monday) <span class=\\"req\\">*</span></label><select id=\\"w-"+id+"\\">"+WO+"</select></div>";',
    '    h += "<div><label>Pod <span class=\\"req\\">*</span></label><select id=\\"p-"+id+"\\">"+PO+"</select></div>";',
    '    h += "</div>";',
    '    h += "<label>Pod Lead Name <span class=\\"req\\">*</span></label>";',
    '    h += "<input id=\\"l-"+id+"\\" placeholder=\\"Full name of pod lead\\">";',
    '    h += "<div class=\\"g3\\">";',
    '    h += "<div><label>Assigned <span class=\\"req\\">*</span></label><input id=\\"a-"+id+"\\" type=\\"number\\" min=\\"0\\" placeholder=\\"e.g. 25\\"></div>";',
    '    h += "<div><label>Completed <span class=\\"req\\">*</span></label><input id=\\"c-"+id+"\\" type=\\"number\\" min=\\"0\\" placeholder=\\"e.g. 22\\"></div>";',
    '    h += "<div><label>Blockers</label><input id=\\"b-"+id+"\\" type=\\"number\\" min=\\"0\\" value=\\"0\\"></div>";',
    '    h += "</div>";',
    '    h += "<div class=\\"pct-badge\\" id=\\"pct-"+id+"\\">0%</div>";',
    '    h += "<label>Notes</label>";',
    '    h += "<textarea id=\\"n-"+id+"\\" placeholder=\\"Brief summary...\\"></textarea>";',
    '    h += "<div class=\\"tasks-section\\" id=\\"tsec-"+id+"\\"><span class=\\"tasks-label\\">&#9989; Completed Task Details <span class=\\"req-note\\">GitHub No &amp; Link required</span></span><div id=\\"tcards-"+id+"\\"></div></div>";',
    '    div.innerHTML = h;',
    '    g("scroll-area").appendChild(div);',
    '    // wire up events for this card',
    '    g("a-"+id).addEventListener("input", function(){ pctCalc(id); });',
    '    g("c-"+id).addEventListener("input", function(){ pctCalc(id); renderSubs(id, parseInt(this.value)||0); });',
    '    var rb = div.querySelector(".remove-btn");',
    '    if(rb) rb.addEventListener("click", function(){ div.remove(); });',
    '    div.scrollIntoView({behavior:"smooth", block:"nearest"});',
    '  }',
    '',
    '  function pctCalc(id){',
    '    var a = parseFloat((g("a-"+id)||{value:0}).value)||0;',
    '    var c = parseFloat((g("c-"+id)||{value:0}).value)||0;',
    '    var p = a>0 ? Math.round((c/a)*100) : 0;',
    '    var el = g("pct-"+id);',
    '    if(!el) return;',
    '    el.textContent = p+"%";',
    '    el.style.color = p>=80?"#1B5E20":p>=50?"#E65100":"#B71C1C";',
    '  }',
    '',
    '  function renderSubs(eid, count){',
    '    var sec = g("tsec-"+eid);',
    '    var con = g("tcards-"+eid);',
    '    if(!sec||!con) return;',
    '    if(count<=0){ sec.style.display="none"; con.innerHTML=""; return; }',
    '    sec.style.display = "block";',
    '    // save existing values',
    '    var saved = {};',
    '    con.querySelectorAll(".task-sub-card").forEach(function(card){',
    '      var i = card.dataset.idx;',
    '      saved[i] = {',
    '        gno:   (g("gno-"+eid+"-"+i)||{value:""}).value,',
    '        glink: (g("glink-"+eid+"-"+i)||{value:""}).value,',
    '        desc:  (g("tdesc-"+eid+"-"+i)||{value:""}).value,',
    '        sdate: (g("sdate-"+eid+"-"+i)||{value:""}).value,',
    '        edate: (g("edate-"+eid+"-"+i)||{value:""}).value',
    '      };',
    '    });',
    '    con.innerHTML = "";',
    '    for(var i=1; i<=count; i++){',
    '      var ex = saved[i]||{};',
    '      var sc = document.createElement("div");',
    '      sc.className = "task-sub-card";',
    '      sc.dataset.idx = i;',
    '      var sh = "<div class=\\"task-sub-title\\">Task #"+i+"</div>";',
    '      sh += "<div class=\\"g2\\">";',
    '      sh += "<div><label>GitHub Task No <span class=\\"req\\">*</span></label><input id=\\"gno-"+eid+"-"+i+"\\" type=\\"number\\" placeholder=\\"e.g. 895\\" value=\\""+(ex.gno||"")+"\\"\\></div>";',
    '      sh += "<div><label>GitHub Task Link <span class=\\"req\\">*</span></label><input id=\\"glink-"+eid+"-"+i+"\\" placeholder=\\"https://github.com/...\\" value=\\""+(ex.glink||"")+"\\"\\></div>";',
    '      sh += "</div>";',
    '      sh += "<label>Description</label>";',
    '      sh += "<textarea id=\\"tdesc-"+eid+"-"+i+"\\" placeholder=\\"What was completed...\\">"+(ex.desc||"")+"</textarea>";',
    '      sh += "<div class=\\"g2\\">";',
    '      sh += "<div><label>Start Date</label><input id=\\"sdate-"+eid+"-"+i+"\\" type=\\"date\\" value=\\""+(ex.sdate||"")+"\\"\\></div>";',
    '      sh += "<div><label>End Date</label><input id=\\"edate-"+eid+"-"+i+"\\" type=\\"date\\" value=\\""+(ex.edate||"")+"\\"\\></div>";',
    '      sh += "</div>";',
    '      sc.innerHTML = sh;',
    '      con.appendChild(sc);',
    '    }',
    '  }',
    '',
    '  g("addBtn").addEventListener("click", addCard);',
    '',
    '  g("submitBtn").addEventListener("click", function(){',
    '    var cards = document.querySelectorAll(".entry-card");',
    '    if(!cards.length){ alert("No entries to submit."); return; }',
    '    var rows = [], errs = [];',
    '    cards.forEach(function(card){',
    '      var id = card.id.replace("card-","");',
    '      var wk       = (g("w-"+id)||{value:""}).value;',
    '      var pod      = (g("p-"+id)||{value:""}).value;',
    '      var lead     = (g("l-"+id)||{value:""}).value.trim();',
    '      var assigned = Number((g("a-"+id)||{value:0}).value)||0;',
    '      var completed= Number((g("c-"+id)||{value:0}).value)||0;',
    '      var blockers = Number((g("b-"+id)||{value:0}).value)||0;',
    '      var notes    = (g("n-"+id)||{value:""}).value.trim();',
    '      if(!lead||!assigned){ errs.push("Entry #"+id+": Lead Name and Tasks Assigned required."); return; }',
    '      var tasks = [];',
    '      for(var i=1; i<=completed; i++){',
    '        var gno   = (g("gno-"+id+"-"+i)||{value:""}).value.trim();',
    '        var glink = (g("glink-"+id+"-"+i)||{value:""}).value.trim();',
    '        if(!gno||!glink){ errs.push("Entry #"+id+", Task #"+i+": GitHub No & Link required."); return; }',
    '        tasks.push({gno:gno, glink:glink, desc:(g("tdesc-"+id+"-"+i)||{value:""}).value, sdate:(g("sdate-"+id+"-"+i)||{value:""}).value, edate:(g("edate-"+id+"-"+i)||{value:""}).value});',
    '      }',
    '      rows.push({weekStart:wk, pod:pod, lead:lead, assigned:assigned, completed:completed, blockers:blockers, notes:notes, tasks:tasks});',
    '    });',
    '    if(errs.length){ alert("Please fix:\\n"+errs.join("\\n")); return; }',
    '    if(!rows.length){ alert("No valid entries found."); return; }',
    '    var btn = g("submitBtn");',
    '    btn.textContent = "Saving..."; btn.disabled = true;',
    '    google.script.run',
    '      .withSuccessHandler(function(msg){ alert(msg); google.script.host.close(); })',
    '      .withFailureHandler(function(e){ alert("Error: "+e.message); btn.textContent="\u2705 Submit All Entries"; btn.disabled=false; })',
    '      .saveBulkHistoricalLogs(rows);',
    '  });',
    '',
    '  // auto-add first card on load',
    '  addCard();',
    '})();',
    '</sc' + 'ript>',
    '</body></html>'
  ];

  var html = HtmlService.createHtmlOutput(lines.join("\n"))
    .setWidth(600).setHeight(720).setTitle("Bulk Historical Log");
  SpreadsheetApp.getUi().showModalDialog(html, "Log Previous Weeks (Bulk)");
}

function saveBulkHistoricalLogs(rows) {
  var sh  = _getOrCreateSheet(SHEET_WEEKLY_TASKS, setupWeeklyTaskSheet);
  var now = new Date();
  var saved = 0;
  rows.forEach(function(data){
    var pct = data.assigned > 0 ? Math.round((data.completed / data.assigned) * 100) : 0;
    sh.appendRow([
      new Date(data.weekStart), data.pod, data.lead,
      data.assigned, data.completed, pct,
      data.blockers, data.notes, now
    ]);
    var last = sh.getLastRow();
    sh.getRange(last, 1).setNumberFormat("yyyy-MM-dd");
    sh.getRange(last, 6).setNumberFormat('0"%"');
    sh.getRange(last, 9).setNumberFormat("yyyy-MM-dd HH:mm");

    // Save task details
    if (data.tasks && data.tasks.length > 0) {
      _saveCompletedTasks(data.weekStart, data.pod, data.lead, data.tasks);
    }
    saved++;
  });
  buildWeeklySummary();
  buildLeaderboard();
  return "✅ Saved " + saved + " entr" + (saved===1?"y":"ies") + " with task details successfully!";
}

// ============================================================
//  SAVE COMPLETED TASKS HELPER
// ============================================================
function _saveCompletedTasks(weekStart, pod, lead, tasks) {
  var sh  = _getOrCreateSheet(SHEET_COMPLETED_TASKS, setupCompletedTaskSheet);
  var now = new Date();
  tasks.forEach(function(t){
    var sdate = t.sdate ? new Date(t.sdate) : "";
    var edate = t.edate ? new Date(t.edate) : "";
    sh.appendRow([
      new Date(weekStart), pod, lead,
      t.gno ? Number(t.gno) : "", t.glink,
      t.desc, sdate, edate, now
    ]);
    var last = sh.getLastRow();
    sh.getRange(last, 1).setNumberFormat("yyyy-MM-dd");
    if (sdate !== "") sh.getRange(last, 7).setNumberFormat("yyyy-MM-dd");
    if (edate !== "") sh.getRange(last, 8).setNumberFormat("yyyy-MM-dd");
    sh.getRange(last, 9).setNumberFormat("yyyy-MM-dd HH:mm");
  });
}

// ============================================================
//  POD HISTORY DIALOG
// ============================================================
function showPodHistoryDialog() {
  var podOptions = ALL_PODS.map(function(p){ return '<option value="'+p+'">'+p+'</option>'; }).join("");
  var html = HtmlService.createHtmlOutput(
'<!DOCTYPE html><html><head><style>*{box-sizing:border-box}body{font-family:Arial,sans-serif;padding:14px;font-size:13px;}label{font-size:11px;font-weight:700;color:#37474F;display:block;margin-bottom:4px;text-transform:uppercase;}select{width:100%;padding:8px;border:1px solid #CFD8DC;border-radius:4px;font-size:13px;}.btn{background:#283593;color:#fff;border:none;padding:9px;border-radius:4px;cursor:pointer;font-size:13px;font-weight:600;width:100%;margin-top:9px;}table{width:100%;border-collapse:collapse;margin-top:12px;font-size:12px;}th{background:#1A237E;color:#fff;padding:7px;text-align:left;}td{padding:6px 7px;border-bottom:1px solid #E0E0E0;}tr:nth-child(even) td{background:#F5F5F5;}.tot td{background:#E8EAF6!important;font-weight:700;}#result{max-height:380px;overflow-y:auto;margin-top:4px;}</style></head><body>' +
'<label>Select Pod</label><select id="pod">'+podOptions+'</select>' +
'<button class="btn" onclick="load()">Load History</button>' +
'<div id="result"></div>' +
'<script>function load(){var pod=document.getElementById("pod").value;document.getElementById("result").innerHTML="<p style=\'color:#9E9E9E\'>Loading...</p>";google.script.run.withSuccessHandler(function(h){document.getElementById("result").innerHTML=h;}).withFailureHandler(function(e){document.getElementById("result").innerHTML="Error: "+e.message;}).getPodHistory(pod);}<\/script>' +
'</body></html>'
  ).setWidth(660).setHeight(560).setTitle("Pod History");
  SpreadsheetApp.getUi().showModalDialog(html, "Pod Task History");
}

function getPodHistory(pod) {
  var sh = _getSheet(SHEET_WEEKLY_TASKS);
  if (!sh || sh.getLastRow() < 2) return "<p style='color:#9E9E9E'>No data found.</p>";
  var tz   = Session.getScriptTimeZone();
  var data = sh.getDataRange().getValues();
  var rows = data.slice(1).filter(function(r){ return r[1] === pod; })
    .sort(function(a,b){ return new Date(a[0]) - new Date(b[0]); });
  if (!rows.length) return "<p style='color:#9E9E9E'>No entries for <b>"+pod+"</b>.</p>";

  var totA=0,totC=0,totB=0;
  var html='<table><tr><th>Week</th><th>Lead</th><th>Assigned</th><th>Completed</th><th>%</th><th>Blockers</th><th>Notes</th></tr>';
  rows.forEach(function(r){
    var wk=r[0] instanceof Date?Utilities.formatDate(r[0],tz,"yyyy-MM-dd"):r[0];
    var p=Number(r[5])||0;
    var col=p>=80?"#1B5E20":p>=50?"#E65100":"#B71C1C";
    totA+=Number(r[3])||0; totC+=Number(r[4])||0; totB+=Number(r[6])||0;
    html+='<tr><td>'+wk+'</td><td>'+r[2]+'</td><td>'+r[3]+'</td><td>'+r[4]+'</td>'+
      '<td style="color:'+col+';font-weight:700">'+p+'%</td><td>'+r[6]+'</td><td style="font-size:11px">'+_truncate(r[7],60)+'</td></tr>';
  });
  var op=totA>0?Math.round((totC/totA)*100):0;
  var oc=op>=80?"#1B5E20":op>=50?"#E65100":"#B71C1C";
  html+='<tr class="tot"><td colspan="2">TOTAL ('+rows.length+' weeks)</td><td>'+totA+'</td><td>'+totC+'</td>'+
    '<td style="color:'+oc+'">'+op+'%</td><td>'+totB+'</td><td></td></tr>';
  return html+'</table>';
}

// ============================================================
//  EXECUTIVE DASHBOARD
// ============================================================
function buildExecutiveDashboard() {
  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var sh  = _getOrCreateSheet(SHEET_DASHBOARD, function(){});
  var ish = _getOrCreateSheet(SHEET_ISSUES, setupIssuesSheet);

  sh.clearContents(); sh.clearFormats(); sh.clearConditionalFormatRules();

  var issuesData = ish.getLastRow() > 1
    ? ish.getRange(2, 1, ish.getLastRow()-1, ISSUE_HEADERS.length).getValues() : [];

  var tz    = Session.getScriptTimeZone();
  var today = Utilities.formatDate(new Date(), tz, "MMMM dd, yyyy HH:mm");
  var org   = _getConfigValue("Organization Name") || "Organization";

  var r = 1;
  sh.setRowHeight(r, 14); r++;

  sh.setRowHeight(r, 58);
  sh.getRange(r,1,1,10).merge().setValue(org+" — Executive Issues Dashboard")
    .setFontSize(22).setFontWeight("bold").setFontColor("#FFFFFF")
    .setBackground(COLOR.HEADER_BG).setHorizontalAlignment("center").setVerticalAlignment("middle");
  r++;

  sh.setRowHeight(r, 26);
  sh.getRange(r,1,1,10).merge().setValue("Last Refreshed: "+today+"   |   Managed by Saad Aslam")
    .setFontSize(11).setFontColor("#FFFFFF").setBackground(COLOR.ACCENT)
    .setHorizontalAlignment("center").setVerticalAlignment("middle").setFontStyle("italic");
  r++;
  sh.setRowHeight(r, 14); r++;

  var counts = {Blocker:0,Open:0,"In Progress":0,Resolved:0,Closed:0};
  issuesData.forEach(function(row){
    var st=(row[1]||"").toString().trim();
    if(counts[st]!==undefined) counts[st]++;
  });
  var total=issuesData.length;

  var kpis=[
    {label:"Total Issues",  val:total,                bg:"#37474F"},
    {label:"🔴 Blockers",   val:counts["Blocker"],    bg:"#C62828"},
    {label:"🔵 Open",       val:counts["Open"],       bg:"#1565C0"},
    {label:"🟡 In Progress",val:counts["In Progress"],bg:"#E65100"},
    {label:"🟢 Resolved",   val:counts["Resolved"],   bg:"#2E7D32"},
  ];

  sh.setRowHeight(r,20); var lRow=r; r++;
  sh.setRowHeight(r,50); var vRow=r; r++;
  kpis.forEach(function(k,i){
    var col=i*2+1;
    sh.getRange(lRow,col,1,2).merge().setValue(k.label).setFontSize(10).setFontWeight("bold")
      .setBackground(k.bg).setFontColor("#FFFFFF").setHorizontalAlignment("center").setVerticalAlignment("middle");
    sh.getRange(vRow,col,1,2).merge().setValue(k.val).setFontSize(30).setFontWeight("bold")
      .setBackground(k.bg).setFontColor("#FFFFFF").setHorizontalAlignment("center").setVerticalAlignment("middle");
  });
  sh.setRowHeight(r,14); r++;

  var podMap={};
  issuesData.forEach(function(row){
    var pod=(row[2]||"Unknown").toString().trim();
    var st=(row[1]||"").toString().trim();
    if(!podMap[pod]) podMap[pod]={Blocker:0,Open:0,"In Progress":0,Resolved:0,Closed:0,total:0};
    podMap[pod].total++;
    if(podMap[pod][st]!==undefined) podMap[pod][st]++;
  });

  sh.setRowHeight(r,26);
  sh.getRange(r,1,1,10).merge().setValue("📊  Issues by Pod")
    .setFontSize(13).setFontWeight("bold").setBackground("#E8EAF6").setFontColor(COLOR.ACCENT).setVerticalAlignment("middle");
  r++;

  var podHdrs=["Pod","Total","🔴 Blockers","🔵 Open","🟡 In Progress","🟢 Resolved","⚫ Closed"];
  sh.setRowHeight(r,22); _styleHeader(sh.getRange(r,1,1,podHdrs.length),11);
  sh.getRange(r,1,1,podHdrs.length).setValues([podHdrs]); r++;

  var podKeys=Object.keys(podMap).sort();
  if(!podKeys.length){
    sh.getRange(r,1,1,7).merge().setValue("No issues logged yet.").setFontColor("#9E9E9E").setHorizontalAlignment("center"); r++;
  } else {
    podKeys.forEach(function(pod,idx){
      var pm=podMap[pod];
      var bg=idx%2===0?"#FFFFFF":COLOR.ALT_ROW;
      var row=[pod,pm.total,pm["Blocker"],pm["Open"],pm["In Progress"],pm["Resolved"],pm["Closed"]];
      sh.setRowHeight(r,20);
      sh.getRange(r,1,1,row.length).setValues([row]).setBackground(bg).setHorizontalAlignment("center").setVerticalAlignment("middle");
      sh.getRange(r,1).setHorizontalAlignment("left").setFontWeight("bold");
      if(pm["Blocker"]>0) sh.getRange(r,3).setBackground("#FFCDD2").setFontColor("#B71C1C").setFontWeight("bold");
      r++;
    });
  }
  sh.setRowHeight(r,14); r++;

  var blockers=issuesData.filter(function(row){return row[1]==="Blocker";});
  sh.setRowHeight(r,26);
  sh.getRange(r,1,1,10).merge().setValue("🚨  Active Blockers — Requires Immediate Attention")
    .setFontSize(13).setFontWeight("bold").setBackground("#FFEBEE").setFontColor("#B71C1C").setVerticalAlignment("middle");
  r++;
  if(!blockers.length){
    sh.setRowHeight(r,24);
    sh.getRange(r,1,1,10).merge().setValue("✅  No active blockers — All clear!")
      .setBackground("#E8F5E9").setFontColor("#1B5E20").setFontWeight("bold").setHorizontalAlignment("center"); r++;
  } else {
    var bCols=["Creator","Pod","Category","Task ID","GitHub #","Description","Comments","Date Logged"];
    sh.setRowHeight(r,22); _styleHeader(sh.getRange(r,1,1,bCols.length),10,"#B71C1C");
    sh.getRange(r,1,1,bCols.length).setValues([bCols]); r++;
    blockers.forEach(function(row,idx){
      var bg=idx%2===0?"#FFF9F9":"#FFEBEE";
      var bRow=[row[0],row[2],row[3],row[4],row[5],_truncate(row[6],80),_truncate(row[10],60),
                row[11] instanceof Date?Utilities.formatDate(row[11],tz,"yyyy-MM-dd"):row[11]];
      sh.setRowHeight(r,20);
      sh.getRange(r,1,1,bRow.length).setValues([bRow]).setBackground(bg).setWrap(true).setVerticalAlignment("middle"); r++;
    });
  }
  sh.setRowHeight(r,14); r++;

  var catMap={};
  issuesData.forEach(function(row){
    var cat=(row[3]||"Uncategorized").toString().trim();
    catMap[cat]=(catMap[cat]||0)+1;
  });
  var catEntries=Object.entries(catMap).sort(function(a,b){return b[1]-a[1];});

  sh.setRowHeight(r,26);
  sh.getRange(r,1,1,10).merge().setValue("📂  Issues by Category")
    .setFontSize(13).setFontWeight("bold").setBackground("#E8EAF6").setFontColor(COLOR.ACCENT).setVerticalAlignment("middle");
  r++;
  sh.setRowHeight(r,22); _styleHeader(sh.getRange(r,1,1,2),11);
  sh.getRange(r,1,1,2).setValues([["Category","Count"]]); r++;
  catEntries.forEach(function(entry,idx){
    sh.setRowHeight(r,20);
    sh.getRange(r,1,1,2).setValues([[entry[0],entry[1]]]).setBackground(idx%2===0?"#FFFFFF":COLOR.ALT_ROW).setVerticalAlignment("middle");
    sh.getRange(r,2).setHorizontalAlignment("center"); r++;
  });
  sh.setRowHeight(r,14); r++;

  sh.setRowHeight(r,30);
  sh.getRange(r,1,1,10).merge()
    .setValue("CONFIDENTIAL — For C-Level Management Use Only  |  Managed by Saad Aslam  |  Auto-refreshed on issue submission")
    .setFontSize(9).setFontColor("#FFFFFF").setBackground("#37474F")
    .setHorizontalAlignment("center").setVerticalAlignment("middle").setFontStyle("italic");

  [140,80,100,130,200,80,80,80,80,80].forEach(function(w,i){sh.setColumnWidth(i+1,w);});
  sh.setTabColor("#1A237E");
  SpreadsheetApp.getActiveSpreadsheet().toast("Executive Dashboard refreshed.","✅ Done",4);
}

// ============================================================
//  WEEKLY SUMMARY
// ============================================================
function buildWeeklySummary() {
  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var sh  = _getOrCreateSheet(SHEET_WEEKLY_SUMMARY, function(){});
  var wsh = _getOrCreateSheet(SHEET_WEEKLY_TASKS, setupWeeklyTaskSheet);

  sh.clearContents(); sh.clearFormats();
  var tz    = Session.getScriptTimeZone();
  var today = Utilities.formatDate(new Date(), tz, "MMMM dd, yyyy HH:mm");

  var r=1;
  sh.setRowHeight(r,52);
  sh.getRange(r,1,1,8).merge().setValue("📅  Weekly Task Completion Summary")
    .setFontSize(20).setFontWeight("bold").setBackground(COLOR.HEADER_BG).setFontColor("#FFFFFF")
    .setHorizontalAlignment("center").setVerticalAlignment("middle");
  r++;
  sh.setRowHeight(r,24);
  sh.getRange(r,1,1,8).merge().setValue("Refreshed: "+today+"   |   Managed by Saad Aslam")
    .setFontSize(10).setBackground(COLOR.ACCENT).setFontColor("#FFFFFF")
    .setHorizontalAlignment("center").setFontStyle("italic");
  r++;
  sh.setRowHeight(r,12); r++;

  if(wsh.getLastRow()<2){
    sh.getRange(r,1,1,8).merge().setValue("No weekly task data logged yet.").setFontColor("#9E9E9E").setHorizontalAlignment("center");
    return;
  }

  var raw=wsh.getRange(2,1,wsh.getLastRow()-1,TASK_HEADERS.length).getValues();
  var weekMap={};
  raw.forEach(function(row){
    var wk=row[0] instanceof Date?Utilities.formatDate(row[0],tz,"yyyy-MM-dd"):row[0].toString();
    if(!weekMap[wk]) weekMap[wk]=[];
    weekMap[wk].push(row);
  });

  var weeks=Object.keys(weekMap).sort().reverse();
  weeks.forEach(function(wk){
    var entries=weekMap[wk];
    var totA=entries.reduce(function(s,e){return s+(Number(e[3])||0);},0);
    var totC=entries.reduce(function(s,e){return s+(Number(e[4])||0);},0);
    var totB=entries.reduce(function(s,e){return s+(Number(e[6])||0);},0);
    var pct=totA>0?Math.round((totC/totA)*100):0;
    var col=pct>=80?"#2E7D32":pct>=50?"#E65100":"#B71C1C";

    sh.setRowHeight(r,28);
    sh.getRange(r,1,1,8).merge().setValue("Week of "+wk+"   |   Overall: "+pct+"%   |   Blockers: "+totB)
      .setFontSize(12).setFontWeight("bold").setBackground("#283593").setFontColor("#FFFFFF").setVerticalAlignment("middle");
    r++;

    var cols=["Pod","Pod Lead","Assigned","Completed","% Done","Blockers","Notes"];
    sh.setRowHeight(r,22); _styleHeader(sh.getRange(r,1,1,cols.length),10);
    sh.getRange(r,1,1,cols.length).setValues([cols]); r++;

    entries.sort(function(a,b){return a[1].localeCompare(b[1]);});
    entries.forEach(function(e,idx){
      var bg=idx%2===0?"#FFFFFF":COLOR.ALT_ROW;
      var p=Number(e[5])||0;
      sh.setRowHeight(r,20);
      sh.getRange(r,1,1,7).setValues([[e[1],e[2],e[3],e[4],p+"%",e[6],_truncate(e[7],100)]])
        .setBackground(bg).setVerticalAlignment("middle");
      var pctBg=p>=80?"#C8E6C9":p>=50?"#FFF9C4":"#FFCDD2";
      var pctFg=p>=80?"#1B5E20":p>=50?"#E65100":"#B71C1C";
      sh.getRange(r,5).setBackground(pctBg).setFontColor(pctFg).setFontWeight("bold").setHorizontalAlignment("center");
      r++;
    });

    sh.setRowHeight(r,22);
    sh.getRange(r,1,1,7).setValues([["TOTAL","",totA,totC,pct+"%",totB,""]])
      .setBackground("#E8EAF6").setFontWeight("bold").setVerticalAlignment("middle");
    sh.getRange(r,5).setFontColor(col).setHorizontalAlignment("center");
    r++;
    sh.setRowHeight(r,12); r++;
  });

  [90,160,90,100,80,80,320].forEach(function(w,i){sh.setColumnWidth(i+1,w);});
  sh.setTabColor("#283593");
  SpreadsheetApp.getActiveSpreadsheet().toast("Weekly Summary refreshed.","✅ Done",3);
}

// ============================================================
//  POD LEADERBOARD (NEW)
// ============================================================
function buildLeaderboard() {
  var ss  = SpreadsheetApp.getActiveSpreadsheet();
  var sh  = _getOrCreateSheet(SHEET_LEADERBOARD, function(){});
  var wsh = _getSheet(SHEET_WEEKLY_TASKS);
  var csh = _getSheet(SHEET_COMPLETED_TASKS);

  sh.clearContents(); sh.clearFormats(); sh.clearConditionalFormatRules();

  var tz    = Session.getScriptTimeZone();
  var today = Utilities.formatDate(new Date(), tz, "MMMM dd, yyyy HH:mm");

  // ── Header ──
  var r=1;
  sh.setRowHeight(r,60);
  sh.getRange(r,1,1,8).merge().setValue("🏆  Pod Performance Leaderboard")
    .setFontSize(24).setFontWeight("bold").setFontColor("#FFFFFF")
    .setBackground("#1B5E20").setHorizontalAlignment("center").setVerticalAlignment("middle");
  r++;
  sh.setRowHeight(r,24);
  sh.getRange(r,1,1,8).merge().setValue("Refreshed: "+today+"   |   Managed by Saad Aslam")
    .setFontSize(10).setBackground("#2E7D32").setFontColor("#FFFFFF")
    .setHorizontalAlignment("center").setFontStyle("italic");
  r++;
  sh.setRowHeight(r,12); r++;

  if (!wsh || wsh.getLastRow() < 2) {
    sh.getRange(r,1,1,8).merge().setValue("No task data available yet.").setFontColor("#9E9E9E").setHorizontalAlignment("center");
    SpreadsheetApp.getActiveSpreadsheet().toast("Leaderboard built.","✅ Done",3);
    return;
  }

  // ── Aggregate per pod from Weekly Task Log ──
  var raw = wsh.getRange(2, 1, wsh.getLastRow()-1, TASK_HEADERS.length).getValues();
  var podStats = {};
  ALL_PODS.forEach(function(p){
    podStats[p] = { assigned:0, completed:0, blockers:0, weeks:0, tasksWithDetails:0 };
  });

  raw.forEach(function(row){
    var pod = (row[1]||"").toString().trim();
    if (!podStats[pod]) podStats[pod] = { assigned:0, completed:0, blockers:0, weeks:0, tasksWithDetails:0 };
    podStats[pod].assigned   += Number(row[3])||0;
    podStats[pod].completed  += Number(row[4])||0;
    podStats[pod].blockers   += Number(row[6])||0;
    podStats[pod].weeks++;
  });

  // Count tasks with full details from Completed Tasks sheet
  if (csh && csh.getLastRow() > 1) {
    var ctRaw = csh.getRange(2, 1, csh.getLastRow()-1, COMPLETED_TASK_HEADERS.length).getValues();
    ctRaw.forEach(function(row){
      var pod = (row[1]||"").toString().trim();
      if (podStats[pod]) podStats[pod].tasksWithDetails++;
    });
  }

  // ── Build ranked list ──
  var ranked = Object.keys(podStats).map(function(pod){
    var s = podStats[pod];
    var pct = s.assigned > 0 ? Math.round((s.completed / s.assigned) * 100) : 0;
    return { pod:pod, assigned:s.assigned, completed:s.completed, pct:pct,
             blockers:s.blockers, weeks:s.weeks, details:s.tasksWithDetails };
  }).filter(function(x){ return x.weeks > 0; })
    .sort(function(a,b){
      // Primary: tasks completed; ties: completion %, then fewer blockers
      if (b.completed !== a.completed) return b.completed - a.completed;
      if (b.pct !== a.pct) return b.pct - a.pct;
      return a.blockers - b.blockers;
    });

  // ── Overall KPI summary row ──
  var totA=0, totC=0, totB=0;
  ranked.forEach(function(x){ totA+=x.assigned; totC+=x.completed; totB+=x.blockers; });
  var overallPct = totA>0 ? Math.round((totC/totA)*100) : 0;

  var kpis = [
    {label:"Active Pods",       val:ranked.length,  bg:"#37474F"},
    {label:"Total Assigned",    val:totA,            bg:"#1565C0"},
    {label:"Total Completed",   val:totC,            bg:"#2E7D32"},
    {label:"Overall Rate",      val:overallPct+"%",  bg:overallPct>=80?"#1B5E20":overallPct>=50?"#E65100":"#B71C1C"},
    {label:"Total Blockers",    val:totB,            bg:"#C62828"},
  ];

  sh.setRowHeight(r,20); var lRow=r; r++;
  sh.setRowHeight(r,48); var vRow=r; r++;
  kpis.forEach(function(k,i){
    var col = i * 2 + 1; // 1,3,5,7,9 (matches Executive Dashboard KPI layout)
    sh.getRange(lRow, col, 1, 2).merge().setValue(k.label).setFontSize(10).setFontWeight("bold")
      .setBackground(k.bg).setFontColor("#FFFFFF").setHorizontalAlignment("center").setVerticalAlignment("middle");
    sh.getRange(vRow, col, 1, 2).merge().setValue(k.val).setFontSize(26).setFontWeight("bold")
      .setBackground(k.bg).setFontColor("#FFFFFF").setHorizontalAlignment("center").setVerticalAlignment("middle");
  });
  sh.setRowHeight(r,14); r++;

  // ── Leaderboard table ──
  sh.setRowHeight(r,26);
  sh.getRange(r,1,1,8).merge().setValue("🥇  All-Time Rankings (sorted by Tasks Completed)")
    .setFontSize(13).setFontWeight("bold").setBackground("#E8F5E9").setFontColor("#1B5E20").setVerticalAlignment("middle");
  r++;

  var hdrs = ["Rank","Pod","Weeks Logged","Tasks Assigned","Tasks Completed","Completion %","Task Details Logged","Total Blockers"];
  sh.setRowHeight(r,24); _styleHeader(sh.getRange(r,1,1,hdrs.length),11,"#1B5E20");
  sh.getRange(r,1,1,hdrs.length).setValues([hdrs]); r++;

  var medals = ["🥇","🥈","🥉"];

  ranked.forEach(function(x, idx){
    var rank = idx < 3 ? medals[idx]+" "+(idx+1) : idx+1;
    var pctBg = x.pct>=80?"#C8E6C9":x.pct>=50?"#FFF9C4":"#FFCDD2";
    var pctFg = x.pct>=80?"#1B5E20":x.pct>=50?"#E65100":"#B71C1C";
    var rowBg = idx%2===0?"#FFFFFF":COLOR.ALT_ROW;

    sh.setRowHeight(r,22);
    sh.getRange(r,1,1,8).setValues([[rank, x.pod, x.weeks, x.assigned, x.completed, x.pct+"%", x.details, x.blockers]])
      .setBackground(rowBg).setHorizontalAlignment("center").setVerticalAlignment("middle");
    sh.getRange(r,1).setFontWeight("bold").setFontSize(idx<3?13:12);
    sh.getRange(r,2).setHorizontalAlignment("left").setFontWeight("bold");
    sh.getRange(r,6).setBackground(pctBg).setFontColor(pctFg).setFontWeight("bold");
    if (x.blockers > 0) sh.getRange(r,8).setBackground("#FFCDD2").setFontColor("#B71C1C").setFontWeight("bold");
    r++;
  });

  if (!ranked.length) {
    sh.getRange(r,1,1,8).merge().setValue("No pods have logged tasks yet.").setFontColor("#9E9E9E").setHorizontalAlignment("center"); r++;
  }

  sh.setRowHeight(r,14); r++;

  // ── Weekly breakdown section ──
  sh.setRowHeight(r,26);
  sh.getRange(r,1,1,8).merge().setValue("📅  Per-Week Rankings (sorted by Tasks Completed)")
    .setFontSize(13).setFontWeight("bold").setBackground("#E8EAF6").setFontColor(COLOR.ACCENT).setVerticalAlignment("middle");
  r++;

  var weekMap = {};
  raw.forEach(function(row){
    var wk = row[0] instanceof Date ? Utilities.formatDate(row[0],tz,"yyyy-MM-dd") : row[0].toString();
    if (!weekMap[wk]) weekMap[wk] = [];
    weekMap[wk].push(row);
  });
  var weeks = Object.keys(weekMap).sort().reverse().slice(0,8); // last 8 weeks

  weeks.forEach(function(wk){
    var entries = weekMap[wk].slice().sort(function(a,b){
      var cA = Number(a[4])||0, cB = Number(b[4])||0;
      if (cB !== cA) return cB - cA;
      var pA = Number(a[3])>0 ? Math.round((Number(a[4])/Number(a[3]))*100) : 0;
      var pB = Number(b[3])>0 ? Math.round((Number(b[4])/Number(b[3]))*100) : 0;
      return pB - pA;
    });

    sh.setRowHeight(r,24);
    sh.getRange(r,1,1,8).merge().setValue("Week of "+wk)
      .setFontSize(11).setFontWeight("bold").setBackground("#283593").setFontColor("#FFFFFF").setVerticalAlignment("middle");
    r++;

    var wHdrs=["Rank","Pod","Lead","Assigned","Completed","%","Blockers","Notes"];
    sh.setRowHeight(r,20); _styleHeader(sh.getRange(r,1,1,wHdrs.length),10);
    sh.getRange(r,1,1,wHdrs.length).setValues([wHdrs]); r++;

    entries.forEach(function(e, idx){
      var p = Number(e[3])>0 ? Math.round((Number(e[4])/Number(e[3]))*100) : 0;
      var pBg=p>=80?"#C8E6C9":p>=50?"#FFF9C4":"#FFCDD2";
      var pFg=p>=80?"#1B5E20":p>=50?"#E65100":"#B71C1C";
      var rnk = idx<3 ? medals[idx]+" "+(idx+1) : idx+1;
      sh.setRowHeight(r,20);
      sh.getRange(r,1,1,8).setValues([[rnk, e[1], e[2], e[3], e[4], p+"%", e[6], _truncate(e[7],50)]])
        .setBackground(idx%2===0?"#FFFFFF":COLOR.ALT_ROW).setHorizontalAlignment("center").setVerticalAlignment("middle");
      sh.getRange(r,2).setHorizontalAlignment("left");
      sh.getRange(r,6).setBackground(pBg).setFontColor(pFg).setFontWeight("bold");
      r++;
    });
    sh.setRowHeight(r,10); r++;
  });

  // ── Footer ──
  sh.setRowHeight(r,28);
  sh.getRange(r,1,1,8).merge()
    .setValue("CONFIDENTIAL — C-Level Management Use Only  |  Managed by Saad Aslam  |  Auto-refreshed on task submission")
    .setFontSize(9).setFontColor("#FFFFFF").setBackground("#37474F")
    .setHorizontalAlignment("center").setVerticalAlignment("middle").setFontStyle("italic");

  [60,80,140,130,140,100,140,100].forEach(function(w,i){sh.setColumnWidth(i+1,w);});
  sh.setTabColor("#1B5E20");
  SpreadsheetApp.getActiveSpreadsheet().toast("Pod Leaderboard refreshed.","🏆 Done",3);
}

// ============================================================
//  TRIGGERS
// ============================================================
function setWeeklyTrigger() {
  removeAllTriggers();
  ScriptApp.newTrigger("weeklyAutoRun").timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8).create();
  SpreadsheetApp.getUi().alert("✅ Weekly trigger set!\nDashboards auto-refresh every Monday at 8:00 AM.");
}
function weeklyAutoRun() { buildExecutiveDashboard(); buildWeeklySummary(); buildLeaderboard(); }
function removeAllTriggers() { ScriptApp.getProjectTriggers().forEach(function(t){ScriptApp.deleteTrigger(t);}); }

// ============================================================
//  ABOUT
// ============================================================
function showAbout() {
  SpreadsheetApp.getUi().alert(
"📊 Issues Dashboard  v3.0\n" +
"─────────────────────────\n" +
"What's New in v3.0:\n" +
"• ✅ Completed Task Details — GitHub No, Link, Description, Start/End Dates\n" +
"• 📋 Completed Tasks sheet — full per-task log\n" +
"• 🏆 Pod Leaderboard — all-time & per-week rankings\n" +
"• 📅 Calendar date pickers for task start/end dates\n" +
"• Bulk entry also captures task details (GitHub No & Link required)\n\n" +
"Existing Features:\n" +
"• Executive Issues Dashboard (C-Level)\n" +
"• Issues Tracker — colour-coded status\n" +
"• Pod Lead — Log This Week's Tasks\n" +
"• Pod Lead — Bulk Log Previous Weeks (up to 20 weeks)\n" +
"• Weekly KPI Summary & Pod History\n" +
"• Auto-refresh trigger (every Monday 8AM)\n\n" +
"Pods: Pod-1 through Pod-12\n" +
"Managed by Saad Aslam\n" +
"─────────────────────────\n" +
"CONFIDENTIAL — C-Level Management Use Only"
  );
}

// ============================================================
//  HELPERS
// ============================================================
function _getSheet(name){ return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); }
function _getOrCreateSheet(name,setupFn){
  var ss=SpreadsheetApp.getActiveSpreadsheet(), sh=ss.getSheetByName(name);
  if(!sh){sh=ss.insertSheet(name);setupFn(sh);}
  return sh;
}
function _styleHeader(range,size,bg){
  range.setBackground(bg||COLOR.HEADER_BG).setFontColor(COLOR.HEADER_FG)
    .setFontWeight("bold").setFontSize(size||11)
    .setHorizontalAlignment("center").setVerticalAlignment("middle");
}
function _cfRule(range,text,bg,fg){
  return SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(text).setBackground(bg).setFontColor(fg).setBold(true)
    .setRanges([range]).build();
}
function _applyAlternatingRow(sh){
  var last=sh.getLastRow(); if(last<2) return;
  sh.getRange(last,1,1,ISSUE_HEADERS.length).setBackground(last%2===0?COLOR.ALT_ROW:"#FFFFFF");
}
function _getMondayOfCurrentWeek(){
  var now=new Date(), day=now.getDay(), diff=day===0?-6:1-day, mon=new Date(now);
  mon.setDate(now.getDate()+diff); mon.setHours(0,0,0,0); return mon;
}
function _getConfigValue(key){
  var sh=_getSheet(SHEET_CONFIG); if(!sh) return "";
  var data=sh.getDataRange().getValues();
  for(var i=0;i<data.length;i++){if(data[i][0]===key) return data[i][1]?data[i][1].toString():"";}
  return "";
}
function _truncate(str,len){
  str=str?str.toString():""; return str.length>len?str.substring(0,len)+"…":str;
}
function _parseCsvLine(line){
  var result=[],cur="",inQ=false;
  for(var i=0;i<line.length;i++){
    var ch=line[i];
    if(ch==='"'){inQ=!inQ;}
    else if(ch===','&&!inQ){result.push(cur.trim());cur="";}
    else{cur+=ch;}
  }
  result.push(cur.trim()); return result;
}