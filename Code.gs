// Google Apps Script backend: receives daily-log jobs, overtime entries, and utility readings from phones.
const SECRET = "GST12345";   // must match KEY in config.js
const SCRIPT_VERSION = "2026-12-05-archive-v1";   // open YOUR_SCRIPT_URL?key=...&action=version to check which version is deployed
const APPROVALS_REQUIRED_FROM = "2026-12-02T00:00:00.000Z";
let REASONS = {};                      // why an item was refused: id -> "pin" | "name" | "notfound" | "invalid"
const COLS = ["id","submittedAt","building","logDate","supervisor","shift","wo","location","complaint","technician","action","category","priority","received","start","finish","materials","status","pending","remarks","approval_status","reviewed_by","reviewed_at","rejection_reason"];
const KEEP_BACKUPS = 14;      // how many daily backup copies to keep
const U_COLS = ["id","submittedAt","technician","date","type","area","meter","account","reading"];
const DEFAULT_METERS = [["Electricity","Common","21172699","2888542999"],["Electricity","101","21135023","4254023806"],["Electricity","205","21135492","20000282308"],
  ["Water","Common","10W708361","2888542999"],["Water","101","12A009001","4254023806"],["Water","205","12A009016","20000282308"],["Water","Fire Water","110194605","7004047472"]];
const OT_COLS = ["id","submittedAt","technician","otDate","from","to","type","location","work","otCategoryType","approval_status","reviewed_by","reviewed_at","rejection_reason"];
const S_COLS = ["id","createdAt","technician","date","location","category","desc","status","updatedAt","start","finish","observations","remarks"];

function tab_(name, cols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight("bold");
    sh.getRange(2, 1, sh.getMaxRows() - 1, cols.length).setNumberFormat("@"); // keep times/dates as text
    sh.setFrozenRows(1);
  } else {
    if (sh.getMaxColumns() < cols.length) sh.insertColumnsAfter(sh.getMaxColumns(), cols.length - sh.getMaxColumns());
    const have = sh.getRange(1, 1, 1, cols.length).getValues()[0];
    have.forEach((v, i) => {                      // fill in headers for columns added in newer versions
      if (String(v).trim() === "") {
        sh.getRange(1, i + 1).setValue(cols[i]).setFontWeight("bold");
        sh.getRange(2, i + 1, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat("@");
      }
    });
  }
  return sh;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function append_(sh, cols, items) {            // adds new items only (by id); returns ids now stored
  const last = sh.getLastRow();
  const have = new Set(last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : []);
  const rows = [], saved = [];
  (items || []).forEach(en => {
    if (!have.has(en.id)) { en.submittedAt = new Date().toISOString(); rows.push(cols.map(c => en[c] == null ? "" : String(en[c]))); have.add(en.id); }
    saved.push(en.id);
  });
  if (rows.length) sh.getRange(last + 1, 1, rows.length, cols.length).setNumberFormat("@").setValues(rows);
  return saved;
}

function workHours_(fromTime, toTime) {
  if (!/^\d{1,2}:\d{2}$/.test(String(fromTime || "")) || !/^\d{1,2}:\d{2}$/.test(String(toTime || ""))) return 0;
  const [fH, fM] = String(fromTime).split(":").map(Number);
  const [tH, tM] = String(toTime).split(":").map(Number);
  if (fH > 23 || tH > 23 || fM > 59 || tM > 59) return 0;
  let diff = (tH * 60 + tM) - (fH * 60 + fM);
  if (diff < 0) diff += 24 * 60;
  return Math.round((diff / 60) * 100) / 100;
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: "bad request" }); }
  if (d.key !== SECRET) return out_({ ok: false, error: "wrong key" });
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    REASONS = {};
    if (d.archiveRecords) return out_({ ok: true, archive: archiveRecords_(d.archiveRecords, d) });
    const pins = readLists_().pins, rejected = [];
    const allow = en => { const chk = pinCheck_(pins, en.technician, d.pin); if (chk !== "ok") { rejected.push(en.id); REASONS[en.id] = chk; } return chk === "ok"; };
    const pending = item => Object.assign({}, item, { approval_status: "pending", reviewed_by: "", reviewed_at: "", rejection_reason: "" });
    const saved = append_(tab_("Logs", COLS), COLS, (d.entries || []).filter(allow).map(pending));
    const savedOt = append_(tab_("Overtime", OT_COLS), OT_COLS, (d.overtime || []).filter(allow).map(pending));
    const savedU = append_(tab_("Readings", U_COLS), U_COLS, (d.readings || []).filter(allow));
    const sres = applySchedOps_(d.schedOps, d, pins);
    const tres = applyTechOps_(d.techOps, d);
    const lres = applyLogOps_(d.logOps, d, pins);
    const apres = applyApprovalOps_(d.approvalOps, d);
    return out_({ ok: true, approvalReady: true, saved: saved, savedOt: savedOt, savedU: savedU, rejected: rejected, schedDone: sres.done, schedRejected: sres.rejected, techDone: tres.done, techRejected: tres.rejected, logDone: lres.done, logRejected: lres.rejected, approvalDone: apres.done, approvalRejected: apres.rejected, approvalReasons: apres.reasons, reasons: REASONS });
  } finally { lock.releaseLock(); }
}

function validDate_(value) {
  const date = String(value || "");
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return false;
  const parsed = new Date(date + "T00:00:00Z");
  return !isNaN(parsed.getTime()) && parsed.toISOString().slice(0, 10) === date;
}
function validTime_(value) { return /^(?:[01]?\d|2[0-3]):[0-5]\d$/.test(String(value || "")); }

const ARCHIVE_SOURCES_ = [
  { source: "Logs", backup: "Job Logs", cols: COLS, date: "logDate", approval: "approval_status", submitted: "submittedAt" },
  { source: "Overtime", backup: "Overtime", cols: OT_COLS, date: "otDate", approval: "approval_status", submitted: "submittedAt" },
  { source: "Readings", backup: "Utilities", cols: U_COLS, date: "date", automaticApproval: true }
];

function archiveDate_(value, timezone) {
  if (value instanceof Date) return Utilities.formatDate(value, timezone, "yyyy-MM-dd");
  const date = String(value == null ? "" : value).trim().split("T")[0];
  return validDate_(date) ? date : "";
}

function archiveCell_(value) {
  return value instanceof Date ? "date:" + value.toISOString() : String(value == null ? "" : value);
}

function collectArchiveRows_(cutoff) {
  ensureApprovalStatuses_("Logs", COLS);
  ensureApprovalStatuses_("Overtime", OT_COLS);
  const timezone = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  const plan = {};
  ARCHIVE_SOURCES_.forEach(cfg => {
    const sh = tab_(cfg.source, cfg.cols), last = sh.getLastRow(), records = [];
    if (last > 1) {
      const dateIndex = cfg.cols.indexOf(cfg.date);
      const approvalIndex = cfg.approval ? cfg.cols.indexOf(cfg.approval) : -1;
      const submittedIndex = cfg.submitted ? cfg.cols.indexOf(cfg.submitted) : -1;
      const idIndex = cfg.cols.indexOf("id");
      const workStatusIndex = cfg.source === "Logs" ? cfg.cols.indexOf("status") : -1;
      const values = sh.getRange(2, 1, last - 1, cfg.cols.length).getValues();
      values.forEach((row, index) => {
        const rowDate = archiveDate_(row[dateIndex], timezone);
        if (!rowDate || rowDate >= cutoff) return;
        if (approvalIndex < 0 && !cfg.automaticApproval) return;
        if (workStatusIndex >= 0 && ["pending", "open", "in progress", "on hold"].indexOf(String(row[workStatusIndex] || "").trim().toLowerCase()) >= 0) return;
        if (approvalIndex >= 0) {
          const status = String(row[approvalIndex] || "").trim().toLowerCase();
          if (status === "pending" || status === "rejected") return;
          if (status !== "approved") {
            const submittedAt = Date.parse(String(row[submittedIndex] || ""));
            if (Number.isFinite(submittedAt) && submittedAt >= Date.parse(APPROVALS_REQUIRED_FROM)) return;
          }
        }
        const id = String(row[idIndex] || "").trim();
        if (!id) throw new Error(cfg.source + " contains an eligible record without an ID; nothing was archived.");
        records.push({ id: id, rowNumber: index + 2, values: row });
      });
    }
    const ids = new Set();
    records.forEach(record => {
      if (ids.has(record.id)) throw new Error(cfg.source + " contains duplicate eligible record IDs; nothing was archived.");
      ids.add(record.id);
    });
    plan[cfg.backup] = { config: cfg, records: records };
  });
  return plan;
}

function archiveCounts_(plan) {
  const counts = {};
  let total = 0;
  Object.keys(plan).forEach(name => { counts[name] = plan[name].records.length; total += counts[name]; });
  return { counts: counts, total: total };
}

function archiveBackupSpreadsheet_() {
  // Set Script Property BACKUP_SHEET_ID to use an existing backup spreadsheet.
  const properties = PropertiesService.getScriptProperties();
  const configuredId = properties.getProperty("BACKUP_SHEET_ID");
  if (configuredId) return SpreadsheetApp.openById(configuredId);
  const year = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy");
  const spreadsheet = SpreadsheetApp.create("GST_Backup_" + year);
  const tabs = spreadsheet.getSheets();
  if (tabs.length) tabs[0].setName("Job Logs");
  properties.setProperty("BACKUP_SHEET_ID", spreadsheet.getId());
  return spreadsheet;
}

function ensureArchiveTab_(spreadsheet, name, headers) {
  let sh = spreadsheet.getSheetByName(name);
  if (!sh) sh = spreadsheet.insertSheet(name);
  if (sh.getMaxColumns() < headers.length) sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  const actual = sh.getRange(1, 1, 1, headers.length).getValues()[0].map(value => String(value || "").trim());
  const blank = actual.every(value => !value);
  if (blank && sh.getLastRow() <= 1) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
    sh.setFrozenRows(1);
    sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), headers.length).setNumberFormat("@");
  } else if (headers.some((header, index) => actual[index] !== header)) {
    throw new Error('Backup tab "' + name + '" has unexpected headers; no active records were deleted.');
  }
  return sh;
}

function archiveDeleteGroups_(records) {
  const rows = records.map(record => record.rowNumber).sort((a, b) => b - a);
  const groups = [];
  let start = 0, end = 0;
  rows.forEach(row => {
    if (!start) { start = row; end = row; }
    else if (row === start - 1) start = row;
    else { groups.push({ start: start, count: end - start + 1 }); start = row; end = row; }
  });
  if (start) groups.push({ start: start, count: end - start + 1 });
  return groups;
}

function archiveRecords_(request, data) {
  // doPost invokes this while holding the script lock.
  if (!data.apin || !adminOk_(data.apin)) return { ok: false, error: "admin PIN required" };
  const cutoff = String(request.cutoff || "");
  if (!validDate_(cutoff)) return { ok: false, error: "A valid cutoff date is required." };
  let plan, backup, backupUrl = "";
  try {
    plan = collectArchiveRows_(cutoff);
    const actual = archiveCounts_(plan);
    const expected = request.expectedCounts || {};
    if (Object.keys(actual.counts).some(name => Number(expected[name]) !== actual.counts[name])) {
      return { ok: false, stalePreview: true, error: "Eligible record counts changed since preview. Preview again before archiving.", counts: actual.counts, total: actual.total };
    }
    if (!actual.total) return { ok: false, error: "There are no approved records older than the selected date." };
    backup = archiveBackupSpreadsheet_();
    backupUrl = backup.getUrl();
    const destinations = {};
    Object.keys(plan).forEach(name => {
      destinations[name] = ensureArchiveTab_(backup, name, plan[name].config.cols);
      const target = destinations[name], last = target.getLastRow();
      const existingRows = last > 1 ? target.getRange(2, 1, last - 1, plan[name].config.cols.length).getValues() : [];
      const existing = new Map();
      existingRows.forEach((row, index) => {
        const id = String(row[0] || "").trim();
        if (!id) return;
        if (existing.has(id)) throw new Error('Backup tab "' + name + '" contains duplicate IDs; no active records were deleted.');
        existing.set(id, { rowNumber: index + 2, values: row });
      });
      const append = [];
      plan[name].records.forEach(record => {
        const prior = existing.get(record.id);
        if (prior) {
          if (record.values.some((value, index) => archiveCell_(value) !== archiveCell_(prior.values[index]))) {
            throw new Error('Record ' + record.id + ' already exists in the backup with different contents; no active records were deleted.');
          }
        } else append.push(record.values);
      });
      if (append.length) target.getRange(target.getLastRow() + 1, 1, append.length, plan[name].config.cols.length).setNumberFormat("@").setValues(append);
    });
    Object.keys(plan).forEach(name => {
      const target = destinations[name], last = target.getLastRow();
      const rows = last > 1 ? target.getRange(2, 1, last - 1, plan[name].config.cols.length).getValues() : [];
      const byId = new Map(rows.map(row => [String(row[0] || "").trim(), row]));
      plan[name].records.forEach(record => {
        const saved = byId.get(record.id);
        if (!saved || record.values.some((value, index) => archiveCell_(value) !== archiveCell_(saved[index]))) {
          throw new Error('Backup verification failed for record ' + record.id + '; active records were not deleted.');
        }
      });
    });
  } catch (error) {
    return { ok: false, error: String(error.message || error), url: backupUrl };
  }
  let archivedCount = 0;
  for (const name of Object.keys(plan)) {
    try {
      const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(plan[name].config.source);
      for (const group of archiveDeleteGroups_(plan[name].records)) {
        sh.deleteRows(group.start, group.count);
        archivedCount += group.count;
      }
    } catch (error) {
      return { ok: false, partial: archivedCount > 0, archivedCount: archivedCount, url: backupUrl, error: "Backup verified. " + archivedCount + " record(s) were removed before a deletion error: " + String(error.message || error) };
    }
  }
  return { ok: true, archivedCount: archivedCount, url: backupUrl, counts: archiveCounts_(plan).counts, message: "Archived " + archivedCount + " records to " + backup.getName() + "." };
}

function ensureApprovalStatuses_(name, cols) {
  const sh = tab_(name, cols), last = sh.getLastRow();
  if (last < 2) return;
  const statusCol = cols.indexOf("approval_status") + 1, submittedCol = cols.indexOf("submittedAt") + 1;
  const statuses = sh.getRange(2, statusCol, last - 1, 1).getValues();
  const submitted = sh.getRange(2, submittedCol, last - 1, 1).getValues();
  let changed = false;
  statuses.forEach((row, i) => {
    const timestamp = Date.parse(String(submitted[i][0] || ""));
    if (!String(row[0] || "").trim() && Number.isFinite(timestamp) && timestamp >= Date.parse(APPROVALS_REQUIRED_FROM)) {
      row[0] = "pending";
      changed = true;
    }
  });
  if (changed) sh.getRange(2, statusCol, statuses.length, 1).setNumberFormat("@").setValues(statuses);
}

// Admin-only finalization of pending job and overtime entries.
function applyApprovalOps_(ops, d) {
  const done = [], rejected = [], reasons = {};
  if (!ops || !ops.length) return { done: done, rejected: rejected, reasons: reasons };
  if (!d.apin || !adminOk_(d.apin)) {
    ops.forEach(op => { const id = String(op && op.id || ""); if (id) { rejected.push(id); reasons[id] = "admin PIN required"; } });
    return { done: done, rejected: rejected, reasons: reasons };
  }
  const technicians = readLists_().technicians;
  const sheets = { job: { name: "Logs", cols: COLS, date: "logDate" }, overtime: { name: "Overtime", cols: OT_COLS, date: "otDate" } };
  const editable = {
    job: ["technician", "logDate", "start", "finish", "location", "complaint", "action"],
    overtime: ["technician", "otDate", "from", "to", "type", "location", "work"]
  };
  ops.forEach(op => {
    const id = String(op && op.id || ""), type = String(op && op.type || ""), decision = String(op && op.decision || "");
    const cfg = sheets[type];
    if (!id || !cfg || ["approve", "reject"].indexOf(decision) < 0) {
      if (id) { rejected.push(id); reasons[id] = "invalid"; }
      return;
    }
    ensureApprovalStatuses_(cfg.name, cfg.cols);
    const sh = tab_(cfg.name, cfg.cols), last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(row => String(row[0])) : [];
    const pos = ids.indexOf(id);
    if (pos < 0) { rejected.push(id); reasons[id] = "notfound"; return; }
    const rowNo = pos + 2, row = sh.getRange(rowNo, 1, 1, cfg.cols.length).getValues()[0];
    const statusIndex = cfg.cols.indexOf("approval_status");
    if (String(row[statusIndex] || "").toLowerCase() !== "pending") {
      rejected.push(id); reasons[id] = "not pending"; return;
    }
    const item = op.item || {}, updated = row.slice();
    if (decision === "approve") {
      let invalid = "";
      editable[type].forEach(field => {
        if (item[field] === undefined) return;
        const value = String(item[field] == null ? "" : item[field]).trim();
        if (field === "technician") {
          const canonical = technicians.find(name => normName_(name) === normName_(value));
          if (!canonical) invalid = "technician";
          else updated[cfg.cols.indexOf(field)] = canonical;
        } else if (field === cfg.date) {
          if (!validDate_(value)) invalid = "date";
          else updated[cfg.cols.indexOf(field)] = value;
        } else if (["start", "finish", "from", "to"].indexOf(field) >= 0) {
          if (value && !validTime_(value)) invalid = "time";
          else updated[cfg.cols.indexOf(field)] = value;
        } else updated[cfg.cols.indexOf(field)] = value;
      });
      if (!invalid && type === "job") {
        const start = String(updated[cfg.cols.indexOf("start")] || ""), finish = String(updated[cfg.cols.indexOf("finish")] || "");
        if (start && finish && (!validTime_(start) || !validTime_(finish) || workHours_(start, finish) > 10)) invalid = "job duration exceeds 10 hours or contains invalid times";
      }
      if (!invalid && type === "overtime") {
        const from = String(updated[cfg.cols.indexOf("from")] || ""), to = String(updated[cfg.cols.indexOf("to")] || "");
        if (!validTime_(from) || !validTime_(to)) invalid = "valid overtime start and finish times are required";
      }
      if (invalid) { rejected.push(id); reasons[id] = invalid; return; }
    }
    const now = new Date().toISOString();
    updated[statusIndex] = decision === "approve" ? "approved" : "rejected";
    updated[cfg.cols.indexOf("reviewed_by")] = "Admin";
    updated[cfg.cols.indexOf("reviewed_at")] = now;
    updated[cfg.cols.indexOf("rejection_reason")] = decision === "reject" ? String(op.reason || "").trim() : "";
    sh.getRange(rowNo, 1, 1, cfg.cols.length).setNumberFormat("@").setValues([updated.map(value => String(value == null ? "" : value))]);
    done.push(id);
  });
  return { done: done, rejected: rejected, reasons: reasons };
}

// ---- Schedules: admin can assign to anyone (apin); a technician can only change their own (name + PIN) ----
function applySchedOps_(ops, d, pins) {
  const done = [], rejected = [];
  if (!ops || !ops.length) return { done: done, rejected: rejected };
  const sh = tab_("Schedules", S_COLS);
  const adminMode = !!d.apin && adminOk_(d.apin);
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  ops.forEach(op => {
    const it = op.item || {};
    const id = String(op.id || it.id || "");
    if (!id) return;
    const last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : [];
    const pos = ids.indexOf(id), rowNo = pos >= 0 ? pos + 2 : -1;
    const existing = rowNo > 0 ? sh.getRange(rowNo, 1, 1, S_COLS.length).getValues()[0] : null;
    const owner = existing ? String(existing[2]) : String(it.technician || "");
    let allowed = adminMode || pinOk_(pins, owner, d.pin);
    if (allowed && !adminMode && op.op !== "delete" && normName_(it.technician) !== normName_(owner)) allowed = false;   // a technician cannot reassign
    if (!allowed) {
      const chk = adminMode ? "ok" : pinCheck_(pins, owner, d.pin);
      REASONS[id] = chk !== "ok" ? chk : "invalid";
      rejected.push(id); return;
    }

    if (op.op === "delete") {
      if (rowNo > 0) sh.deleteRow(rowNo);
      done.push(id);
      return;
    }
    const now = new Date().toISOString();
    const completedWithTimes = String(it.status || existing && existing[7] || "Pending") === "Completed";
    if (completedWithTimes && it.start !== undefined && it.finish !== undefined && (!workHours_(it.start, it.finish))) {
      REASONS[id] = "invalid";
      rejected.push(id);
      return;
    }
    const rec = {
      id: id, createdAt: existing ? existing[1] : now, technician: owner,
      date: String(it.date || ""), location: String(it.location || ""), category: String(it.category || ""),
      desc: String(it.desc || ""), status: String(it.status || "Pending"), updatedAt: now,
      start: String(it.start || ""), finish: String(it.finish || ""),
      observations: String(it.observations || ""), remarks: String(it.remarks || "")
    };
    const row = S_COLS.map(c => rec[c] == null ? "" : String(rec[c]));
    if (rowNo > 0) sh.getRange(rowNo, 1, 1, S_COLS.length).setNumberFormat("@").setValues([row]);
    else sh.getRange(last + 1, 1, 1, S_COLS.length).setNumberFormat("@").setValues([row]);
    done.push(id);
  });
  return { done: done, rejected: rejected };
}

// ---- Technician management (admin only). Works on the Lists sheet but NEVER touches the Admin PIN column. ----
function colFor_(sh, header) {                   // finds a header column in row 1, creating it at the end if missing
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const head = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(x => String(x).trim().toLowerCase());
  const i = head.indexOf(header.toLowerCase());
  if (i >= 0) return i + 1;
  const col = lastCol + 1;
  sh.getRange(1, col).setValue(header).setFontWeight("bold");
  sh.getRange(2, col, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat("@");
  return col;
}
function applyTechOps_(ops, d) {
  const done = [], rejected = [];
  if (!ops || !ops.length) return { done: done, rejected: rejected };
  if (!(d.apin && adminOk_(d.apin))) { ops.forEach(o => rejected.push(normName_(o && o.name))); return { done: done, rejected: rejected }; }
  const sh = listsSheet_();
  const cName = colFor_(sh, "Technicians"), cPin = colFor_(sh, "PIN"), cEmp = colFor_(sh, "Emp Code"), cDes = colFor_(sh, "Designation");
  ops.forEach(op => {
    const name = normName_(op.name);
    if (!name) return;
    const last = Math.max(sh.getLastRow(), 2);
    const names = sh.getRange(2, cName, last - 1, 1).getValues().map(r => normName_(r[0]));
    const pos = names.indexOf(name), rowNo = pos >= 0 ? pos + 2 : -1;

    if (op.op === "delete") {
      if (rowNo > 0) [cName, cPin, cEmp, cDes].forEach(c => sh.getRange(rowNo, c).clearContent());   // clear cells only: row 2 also holds the Admin PIN
      done.push(name);
      return;
    }
    const pin = String(op.pin == null ? "" : op.pin).trim();
    if (pin && (pin.length < 4 || pin.length > 10 || /\s/.test(pin))) { rejected.push(name); return; }
    let target = rowNo;
    if (target < 0) {
      if (!pin) { rejected.push(name); return; }                      // a new technician needs a PIN
      const blank = names.indexOf("");                                 // reuse an emptied row, else add at the end
      let lastName = 0; names.forEach((n, k) => { if (n) lastName = k + 1; });
      target = blank >= 0 && blank + 1 <= lastName ? blank + 2 : lastName + 2;
      sh.getRange(target, cName).setNumberFormat("@").setValue(name);
    }
    if (pin) sh.getRange(target, cPin).setNumberFormat("@").setValue(pin);
    if (op.empCode !== undefined) sh.getRange(target, cEmp).setNumberFormat("@").setValue(String(op.empCode || "").trim());
    if (op.designation !== undefined) sh.getRange(target, cDes).setNumberFormat("@").setValue(String(op.designation || "").trim());
    done.push(name);
  });
  return { done: done, rejected: rejected };
}

// ---- Update an existing job log (e.g. Pending / On Hold -> Completed). Admin: any job. Technician: only their own. ----
const LOG_EDITABLE = ["status", "action", "finish", "pending", "materials"];
function applyLogOps_(ops, d, pins) {
  const done = [], rejected = [];
  if (!ops || !ops.length) return { done: done, rejected: rejected };
  const sh = tab_("Logs", COLS);
  const adminMode = !!d.apin && adminOk_(d.apin);
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  const iTech = COLS.indexOf("technician"), iStatus = COLS.indexOf("status"), iRem = COLS.indexOf("remarks");
  ops.forEach(op => {
    const id = String(op.id || "");
    if (!id) return;
    const last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : [];
    const pos = ids.indexOf(id);
    if (pos < 0) { REASONS[id] = "notfound"; rejected.push(id); return; }                       // not on the server (yet)
    const rowNo = pos + 2;
    const row = sh.getRange(rowNo, 1, 1, COLS.length).getValues()[0];
    const owner = String(row[iTech]);
    if (!adminMode) { const chk = pinCheck_(pins, owner, d.pin); if (chk !== "ok") { REASONS[id] = chk; rejected.push(id); return; } }
    const u = op.updates || {};
    if (u.status !== undefined && ["Completed", "Pending", "On Hold"].indexOf(String(u.status)) < 0) { REASONS[id] = "invalid"; rejected.push(id); return; }

    const oldStatus = String(row[iStatus] || "Pending");
    const newStatus = u.status !== undefined ? String(u.status) : oldStatus;
    LOG_EDITABLE.forEach(c => {
      if (u[c] !== undefined) sh.getRange(rowNo, COLS.indexOf(c) + 1).setNumberFormat("@").setValue(String(u[c]));
    });
    if (newStatus === "Completed" && u.pending === undefined) sh.getRange(rowNo, COLS.indexOf("pending") + 1).setValue("");
    if (newStatus !== oldStatus) {                                     // audit trail in the Remarks column
      const note = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm") + " " + (adminMode ? "Admin" : owner) + ": " + oldStatus + " -> " + newStatus;
      const prev = String(row[iRem] || "");
      sh.getRange(rowNo, iRem + 1).setNumberFormat("@").setValue(prev ? prev + " | " + note : note);
    }
    done.push(id);
  });
  return { done: done, rejected: rejected };
}

function listsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName("Lists");
  if (!sh) {
    sh = ss.insertSheet("Lists");
    sh.getRange(1, 1, 1, 2).setValues([["Technicians", "PIN"]]).setFontWeight("bold");
    sh.getRange("B:B").setNumberFormat("@");               // keep PINs as text (e.g. 0123)
    sh.setColumnWidth(1, 200);
  }
  return sh;
}
function metersSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName("Meters");
  if (!sh) {
    sh = ss.insertSheet("Meters");
    sh.getRange(1, 1, 1, 4).setValues([["Type", "Unit/Area", "Meter No", "Account No"]]).setFontWeight("bold");
    sh.getRange("A2:D300").setNumberFormat("@");
    sh.getRange(2, 1, DEFAULT_METERS.length, 4).setValues(DEFAULT_METERS);
    sh.setColumnWidths(1, 4, 140);
  }
  return sh;
}
function readMeters_() {
  return metersSheet_().getDataRange().getValues().slice(1).filter(r => String(r[2]).trim())
    .map(r => ({ type: String(r[0]).trim(), area: String(r[1]).trim(), meter: String(r[2]).trim(), account: String(r[3]).trim() }));
}
function lastReadings_() {                       // latest reading per meter, so phones can warn about typos
  const out = {};
  read_("Readings", U_COLS, {}).forEach(r => {
    const o = out[r.meter];
    if (!o || r.date > o.date || (r.date === o.date && String(r.submittedAt) > o.s)) out[r.meter] = { date: r.date, reading: r.reading, s: String(r.submittedAt) };
  });
  return out;
}
function normPin_(v) { let s = String(v == null ? "" : v).trim(); if (/^\d+$/.test(s) && s.length < 4) s = s.padStart(4, "0"); return s; }
function normName_(v) { return String(v == null ? "" : v).replace(/\s+/g, " ").trim().toUpperCase(); }
function readLists_() {
  const v = listsSheet_().getDataRange().getValues();
  const head = v[0].map(x => String(x).trim().toLowerCase()), i = head.indexOf("technicians"), p = head.indexOf("pin");
  const rows = i < 0 ? [] : v.slice(1).filter(r => String(r[i] || "").trim());
  const pins = {}; if (p >= 0) rows.forEach(r => { const x = normPin_(r[p]); if (x) pins[String(r[i]).trim()] = x; });
  const ap = head.indexOf("admin pin"), admin = (ap >= 0 && v.length > 1) ? normPin_(v[1][ap]) : "";
  const ec = head.indexOf("emp code"), ds = head.indexOf("designation"), profiles = {};
  rows.forEach(r => { profiles[String(r[i]).trim()] = { empCode: ec >= 0 ? String(r[ec] || "").trim() : "", designation: ds >= 0 ? String(r[ds] || "").trim() : "" }; });
  return { technicians: rows.map(r => String(r[i]).trim()), pins: pins, admin: admin, profiles: profiles };
}

// SECURITY: both checks FAIL CLOSED. A missing/blank PIN or an unknown technician name is never accepted.
function adminOk_(pin) {
  const a = readLists_().admin;
  return a !== "" && a === normPin_(pin);
}
function pinCheck_(pins, tech, pin) {            // "ok" | "name" (not in the Lists sheet) | "pin" (wrong or missing PIN)
  const key = normName_(tech);
  if (!key) return "name";
  const given = normPin_(pin);
  for (const name in pins) {
    if (normName_(name) === key) return (given && pins[name] === given) ? "ok" : "pin";
  }
  return "name";
}
function pinOk_(pins, tech, pin) { return pinCheck_(pins, tech, pin) === "ok"; }

// ---- run ONCE from the Apps Script editor: writes the technician list, their PINs and the admin PIN ----
// !! Before running, replace CHANGE-ME below with your NEW admin PIN. Running this overwrites the whole Lists sheet.
function setupPins() {
  const sh = listsSheet_();
  sh.clear();
  const rows = [["Technicians", "PIN"], ["MEHEDI HASAN LIYAKAT ALI", "3765"], ["MOHAMMAD KAUSHAR ALI", "711312"], ["AJEESH MOHANKUMAR GEETHA", "712371"],
    ["NAGENDRA VISHWAKARMA", "712892"], ["RAM JATAN MAHADEV", "713052"], ["MUHAMMAD JAHANGEER", "713150"], ["ALI HASSAN", "713502"],
    ["IMTIYAZ KAMRUDDIN", "713520"], ["MADHAB CHARAN", "713542"]];
  sh.getRange("B:B").setNumberFormat("@"); sh.getRange("D:D").setNumberFormat("@");
  sh.getRange(1, 1, rows.length, 2).setValues(rows);
  sh.getRange(1, 4, 2, 1).setValues([["Admin PIN"], ["CHANGE-ME"]]);
  sh.getRange("A1:D1").setFontWeight("bold"); sh.setColumnWidth(1, 200);
}

// ---- ONE-TIME REPAIR for readings saved with a different area / meter spelling than the Meters sheet ----
// (for example area "Common Area" where the Meters sheet says "Common").
// The Meters sheet is the source of truth. A reading is matched to a meter by meter number, then by a meter number
// that starts with the other, then by area name ignoring the word "Area".
// Step 1: run previewMeterFix() and read the log (View -> Logs). Nothing is changed.
// Step 2: if every line looks right, run applyMeterFix().
function meterFix_(apply) {
  const meters = readMeters_();
  if (!meters.length) { Logger.log("The Meters sheet is empty - nothing to match against."); return; }
  const sh = tab_("Readings", U_COLS), last = sh.getLastRow();
  if (last < 2) { Logger.log("No readings found."); return; }
  const iType = U_COLS.indexOf("type"), iArea = U_COLS.indexOf("area"), iMeter = U_COLS.indexOf("meter"), iAcc = U_COLS.indexOf("account");
  const normArea = v => String(v || "").toLowerCase().replace(/\barea\b/g, "").replace(/\s+/g, " ").trim();
  const match = (type, meter, area) => {
    const cands = meters.filter(m => m.type === type);
    const mm = String(meter).trim().toUpperCase(), a = normArea(area);
    return cands.find(m => m.meter.toUpperCase() === mm)
      || cands.find(m => { const t = m.meter.toUpperCase(); return mm.length >= 6 && t.length >= 6 && (mm.indexOf(t) === 0 || t.indexOf(mm) === 0); })
      || cands.find(m => normArea(m.area) === a);
  };
  const data = sh.getRange(2, 1, last - 1, U_COLS.length).getValues();
  const changes = {}, unmatched = {};
  let changed = 0;
  data.forEach(row => {
    const type = String(row[iType]).trim(), area = String(row[iArea]).trim(), meter = String(row[iMeter]).trim(), acc = String(row[iAcc]).trim();
    const m = match(type, meter, area);
    if (!m) { const k = type + ' | area "' + area + '" | meter ' + meter; unmatched[k] = (unmatched[k] || 0) + 1; return; }
    if (area !== m.area || meter !== m.meter || acc !== m.account) {
      const k = type + ': area "' + area + '" / meter ' + meter + ' / account ' + acc + '   ->   area "' + m.area + '" / meter ' + m.meter + ' / account ' + m.account;
      changes[k] = (changes[k] || 0) + 1;
      changed++;
      row[iArea] = m.area; row[iMeter] = m.meter; row[iAcc] = m.account;
    }
  });
  Object.keys(changes).forEach(k => Logger.log((apply ? "FIXED " : "WOULD FIX ") + changes[k] + " row(s): " + k));
  Object.keys(unmatched).forEach(k => Logger.log("NOT MATCHED (left as is) " + unmatched[k] + " row(s): " + k));
  if (!changed) Logger.log("Nothing to fix: every reading already matches the Meters sheet.");
  if (apply && changed) {
    const block = data.map(r => [r[iArea], r[iMeter], r[iAcc]]);
    sh.getRange(2, iArea + 1, data.length, 3).setNumberFormat("@").setValues(block);   // area, meter, account are neighbouring columns
  }
}
function previewMeterFix() { meterFix_(false); }
function applyMeterFix() { meterFix_(true); }

// ---- daily backup: run setupBackup ONCE from the Apps Script editor ----
function backupNow() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), it = DriveApp.getFoldersByName("Technician Log Backups");
  const dir = it.hasNext() ? it.next() : DriveApp.createFolder("Technician Log Backups");
  const name = ss.getName() + " backup " + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  const same = dir.getFilesByName(name); while (same.hasNext()) same.next().setTrashed(true);
  DriveApp.getFileById(ss.getId()).makeCopy(name, dir);
  const files = [], all = dir.getFiles(); while (all.hasNext()) files.push(all.next());
  files.sort((a, b) => b.getDateCreated() - a.getDateCreated()).slice(KEEP_BACKUPS).forEach(f => f.setTrashed(true));
}
function setupBackup() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "backupNow").forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("backupNow").timeBased().everyDays(1).atHour(2).create();
  backupNow();
}

function read_(name, cols, p) {                // rows as objects; dates/times turned back into text if Sheets converted them
  const sh = tab_(name, cols), last = sh.getLastRow();
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  const dateCols = ["logDate", "otDate", "date"], timeCols = ["received", "start", "finish", "from", "to"];
  const fix = (c, v) => !(v instanceof Date) ? v :
    Utilities.formatDate(v, tz, dateCols.indexOf(c) >= 0 ? "yyyy-MM-dd" : timeCols.indexOf(c) >= 0 ? "HH:mm" : "yyyy-MM-dd'T'HH:mm:ss");
  let rows = last > 1 ? sh.getRange(2, 1, last - 1, cols.length).getValues() : [];
  rows = rows.map(r => { const o = {}; cols.forEach((c, i) => o[c] = fix(c, r[i])); return o; });
  const dc = cols.indexOf("logDate") >= 0 ? "logDate" : cols.indexOf("otDate") >= 0 ? "otDate" : "date";
  if (p.from) rows = rows.filter(r => String(r[dc]) >= p.from);
  if (p.to) rows = rows.filter(r => String(r[dc]) <= p.to);
  return rows;
}

function doGet(e) {
  const p = e.parameter || {};
  if (p.key !== SECRET) return out_({ ok: false, error: "wrong key" });
  if (p.action === "lists") { const l = readLists_(); return out_({ ok: true, lists: { technicians: l.technicians, pinRequired: true, meters: readMeters_(), last: lastReadings_() } }); }
  if (p.action === "version") return out_({ ok: true, version: SCRIPT_VERSION, approvalReady: true, archiveReady: true });
  if (p.action === "meters") return out_({ ok: true, meters: readMeters_() });                  // meter list from the Meters sheet
  if (p.action === "techs") return out_({ ok: true, technicians: readLists_().technicians });   // names only, no PINs
  if (p.action === "adminlogin") return out_({ ok: true, valid: adminOk_(p.apin) });
  if (p.action === "login") return out_({ ok: true, valid: pinOk_(readLists_().pins, p.name, p.pin) });
  if (p.action === "mydaily") {                  // a technician's own logs + overtime for one day
    if (!pinOk_(readLists_().pins, p.name, p.pin)) return out_({ ok: false, error: "login required" });
    const day = p.date || Utilities.formatDate(new Date(), SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), "yyyy-MM-dd");
    const key = normName_(p.name), q = { from: day, to: day };
    const mine = r => normName_(r.technician) === key;
    const tz0 = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    const since = Utilities.formatDate(new Date(Date.now() - 90 * 86400000), tz0, "yyyy-MM-dd");
    const recent = read_("Logs", COLS, { from: since, to: day }).filter(mine);
    return out_({ ok: true,
      logs: recent.filter(r => String(r.logDate) === day),
      open: recent.filter(r => String(r.status || "Pending") !== "Completed"),
      overtime: read_("Overtime", OT_COLS, q).filter(mine) });
  }
  if (p.action === "myrecords") {                // a technician's OWN logs, overtime and meter readings for a date range
    if (!pinOk_(readLists_().pins, p.name, p.pin)) return out_({ ok: false, error: "login required" });
    const tzR = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    const fmtR = t => Utilities.formatDate(new Date(t), tzR, "yyyy-MM-dd");
    const MAX_DAYS = 180;                        // cap the range so one request stays small
    let toR = /^\d{4}-\d{2}-\d{2}$/.test(p.to || "") ? p.to : fmtR(Date.now());
    let fromR = /^\d{4}-\d{2}-\d{2}$/.test(p.from || "") ? p.from : fmtR(Date.now() - 30 * 86400000);
    const earliest = fmtR(new Date(toR).getTime() - MAX_DAYS * 86400000);
    if (fromR < earliest) fromR = earliest;
    const keyR = normName_(p.name), qR = { from: fromR, to: toR };
    const mineR = r => normName_(r.technician) === keyR;      // never return anyone else's rows
    return out_({ ok: true, from: fromR, to: toR,
      logs: read_("Logs", COLS, qR).filter(mineR),
      overtime: read_("Overtime", OT_COLS, qR).filter(mineR),
      readings: read_("Readings", U_COLS, qR).filter(mineR) });
  }
  if (p.action === "myschedules") {
    if (!pinOk_(readLists_().pins, p.name, p.pin)) return out_({ ok: false, error: "login required" });
    const key = normName_(p.name);
    return out_({ ok: true, rows: read_("Schedules", S_COLS, {}).filter(r => normName_(r.technician) === key) });
  }
  // everything below returns data, so it requires the admin PIN
  if (!adminOk_(p.apin)) return out_({ ok: false, error: "admin PIN required" });
  if (p.action === "techlist") {                 // admin only: names + profile, never the PINs
    const l = readLists_();
    return out_({ ok: true, rows: l.technicians.map(n => ({ name: n, hasPin: !!l.pins[n], empCode: (l.profiles[n] || {}).empCode || "", designation: (l.profiles[n] || {}).designation || "" })) });
  }
  if (p.action === "allschedules") return out_({ ok: true, rows: read_("Schedules", S_COLS, {}) });
  if (p.action === "approvals") {
    ensureApprovalStatuses_("Logs", COLS);
    ensureApprovalStatuses_("Overtime", OT_COLS);
    const pending = r => String(r.approval_status || "approved").toLowerCase() === "pending";
    return out_({ ok: true, logs: read_("Logs", COLS, {}).filter(pending), overtime: read_("Overtime", OT_COLS, {}).filter(pending) });
  }
  if (p.action === "archivePreview") {
    const cutoff = String(p.cutoff || "");
    if (!validDate_(cutoff)) return out_({ ok: false, error: "A valid cutoff date is required." });
    const lock = LockService.getScriptLock();
    try { lock.waitLock(30000); } catch (error) { return out_({ ok: false, error: "Could not lock the database for preview. Try again shortly." }); }
    try {
      const counts = archiveCounts_(collectArchiveRows_(cutoff));
      return out_({ ok: true, counts: counts.counts, total: counts.total });
    } catch (error) {
      return out_({ ok: false, error: String(error.message || error) });
    } finally {
      lock.releaseLock();
    }
  }
  if (p.action === "readings") return out_({ ok: true, rows: read_("Readings", U_COLS, p) });
  if (p.action === "overtime") return out_({ ok: true, rows: read_("Overtime", OT_COLS, p) });
  return out_({ ok: true, rows: read_("Logs", COLS, p) });
}
