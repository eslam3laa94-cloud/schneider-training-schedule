/**
 * Schneider Electric Training Schedule — Google Sheets Backend (Apps Script)
 * -------------------------------------------------------------------------
 * 1) Create a new Google Sheet.
 * 2) Extensions -> Apps Script -> paste this entire file into Code.gs.
 * 3) Select function `setupSheet` from the top bar and click Run (grant permissions).
 * 4) Deploy -> New deployment -> Web app:
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5) Copy the Web App URL (ends with /exec) and paste it inside the app:
 *    Admin Login (default PIN: 1234) -> Admin tab -> Google Sheets Sync.
 */

const SHEET_TRAININGS = "Trainings";
const SHEET_MEMBERS = "Members";
const SHEET_ROOMS = "Rooms";
const SHEET_SETTINGS = "Settings";
const DEFAULT_ADMIN_PIN = "1234";

function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const tSheet = getOrCreateSheet_(ss, SHEET_TRAININGS, [
    "id", "title", "room", "start", "end", "client", "audience",
    "count", "status", "includeWeekend", "dailyInstructors",
    "checklist", "notes", "updatedAt", "updatedBy"
  ]);
  tSheet.getRange("D:E").setNumberFormat("@");

  const mSheet = getOrCreateSheet_(ss, SHEET_MEMBERS, [
    "id", "name", "deviceId", "status", "role", "requestedAt", "note"
  ]);

  const rSheet = getOrCreateSheet_(ss, SHEET_ROOMS, ["id", "capacity"]);
  const sSheet = getOrCreateSheet_(ss, SHEET_SETTINGS, ["key", "value"]);
  sSheet.getRange("B:B").setNumberFormat("@");

  // Seed default rooms if empty
  if (rSheet.getLastRow() === 1) {
    rSheet.getRange(2, 1, 3, 2).setValues([
      ["G10", 14],
      ["G4", 12],
      ["G1", 10]
    ]);
  }

  // Seed default settings if empty
  if (sSheet.getLastRow() === 1) {
    sSheet.getRange(2, 1, 2, 2).setValues([
      ["adminPin", "'" + DEFAULT_ADMIN_PIN],
      ["appTitle", "Schneider Training Schedule"]
    ]);
  }

  // Seed Admin row in Members if empty
  if (mSheet.getLastRow() === 1) {
    mSheet.appendRow([
      "u-admin",
      "Admin",
      "",
      "approved",
      "admin",
      todayISO_(),
      "Owner / Admin"
    ]);
  }

  // Seed generic sample data if empty (actual schedule lives in your private Google Sheet)
  if (tSheet.getLastRow() === 1) {
    const now = new Date().toISOString();
    const seeds = [
      [
        "tr-sample-1", "Protection Relay Basics", "G4",
        "'2026-12-06", "'2026-12-10", "Sample Client", "مهندسين", 8, "confirmed", false,
        JSON.stringify({ "2026-12-06": "Instructor A", "2026-12-07": "Instructor A" }),
        JSON.stringify({ lab: true, material: false, names: false, certs: false }),
        "Sample row — replace or delete after connecting the app.", now, "Admin"
      ]
    ];
    tSheet.getRange(2, 1, seeds.length, seeds[0].length).setValues(seeds);
  }

  return "Setup completed successfully!";
}

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = params.action || "ping";
    if (action === "ping") {
      return json_({ ok: true, service: "schneider-training-sheet", time: new Date().toISOString() });
    }
    if (action === "bootstrap") {
      return json_(handleBootstrap_(params.deviceId || "", params.adminPin || ""));
    }
    return json_({ ok: false, error: "Unknown action" });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const body = JSON.parse(raw);
    const action = body.action || "";
    const deviceId = String(body.deviceId || "").trim();
    const adminPin = String(body.adminPin || "").trim();

    switch (action) {
      case "bootstrap":
        return json_(handleBootstrap_(deviceId, adminPin));
      case "verifyAdmin":
        return json_(handleVerifyAdmin_(adminPin));
      case "requestAccess":
        return json_(handleRequestAccess_(String(body.name || "").trim(), deviceId));
      case "saveTraining":
        return json_(handleSaveTraining_(body.training, deviceId, adminPin));
      case "deleteTraining":
        return json_(handleDeleteTraining_(String(body.id || ""), deviceId, adminPin));
      case "approveMember":
        requireAdmin_(adminPin);
        return json_(handleSetMemberStatus_(body.memberId, "approved", body.role || "viewer"));
      case "rejectMember":
        requireAdmin_(adminPin);
        return json_(handleSetMemberStatus_(body.memberId, "rejected", null));
      case "toggleRole":
        requireAdmin_(adminPin);
        return json_(handleToggleRole_(body.memberId));
      case "removeMember":
        requireAdmin_(adminPin);
        return json_(handleRemoveMember_(body.memberId));
      case "addMemberDirect":
        requireAdmin_(adminPin);
        return json_(handleAddMemberDirect_(String(body.name || "").trim(), body.role || "viewer"));
      case "addRoom":
        requireAdmin_(adminPin);
        return json_(handleAddRoom_(String(body.id || "").trim().toUpperCase(), Number(body.capacity) || 12));
      case "deleteRoom":
        requireAdmin_(adminPin);
        return json_(handleDeleteRoom_(String(body.id || "").trim().toUpperCase()));
      case "setAdminPin":
        requireAdmin_(adminPin);
        return json_(handleSetAdminPin_(String(body.newPin || "").trim()));
      default:
        return json_({ ok: false, error: "Unknown action: " + action });
    }
  } catch (err) {
    return json_({ ok: false, error: err.message || String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Core Handlers ---------- */

function handleBootstrap_(deviceId, adminPin) {
  const settings = readSettings_();
  const isAdminUser = !!(adminPin && settings.adminPin && adminPin === settings.adminPin);
  const members = readMembers_();
  let member = null;

  if (isAdminUser) {
    member = members.find(m => m.role === "admin") || {
      id: "u-admin", name: "Admin", status: "approved", role: "admin"
    };
  } else if (deviceId) {
    member = members.find(m => m.deviceId === deviceId) || null;
  }

  const approved = !!(isAdminUser || (member && member.status === "approved"));
  if (!approved) {
    return {
      ok: true,
      approved: false,
      isAdmin: false,
      member: member ? sanitizeMemberPublic_(member) : null
    };
  }

  const res = {
    ok: true,
    approved: true,
    isAdmin: isAdminUser,
    member: sanitizeMemberPublic_(member),
    rooms: readRooms_(),
    trainings: readTrainings_()
  };

  if (isAdminUser) {
    res.members = members.map(m => ({
      id: m.id,
      name: m.name,
      bound: !!m.deviceId,
      status: m.status,
      role: m.role,
      requestedAt: m.requestedAt,
      note: m.note
    }));
  }
  return res;
}

function handleVerifyAdmin_(adminPin) {
  const settings = readSettings_();
  if (!adminPin || adminPin !== settings.adminPin) {
    return { ok: false, error: "INVALID_PIN" };
  }
  return handleBootstrap_("", adminPin);
}

function handleRequestAccess_(name, deviceId) {
  if (!name) return { ok: false, error: "NAME_REQUIRED" };
  if (!deviceId) return { ok: false, error: "DEVICE_REQUIRED" };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_MEMBERS);
  const members = readMembers_();

  // 1) Already bound to this device
  const byDevice = members.find(m => m.deviceId === deviceId);
  if (byDevice) {
    return { ok: true, member: sanitizeMemberPublic_(byDevice), approved: byDevice.status === "approved" };
  }

  // 2) Pre-approved directly by Admin (no device bound yet) matching exact name
  const preAdded = members.find(m =>
    !m.deviceId &&
    m.role !== "admin" &&
    m.name.trim().toLowerCase() === name.toLowerCase()
  );
  if (preAdded) {
    sheet.getRange(preAdded._row, 3).setValue(deviceId);
    preAdded.deviceId = deviceId;
    return { ok: true, member: sanitizeMemberPublic_(preAdded), approved: preAdded.status === "approved" };
  }

  // 3) Create new pending request (NO member cap!)
  const newRow = [
    "u-" + Date.now(),
    name,
    deviceId,
    "pending",
    "viewer",
    todayISO_(),
    ""
  ];
  sheet.appendRow(newRow);
  return {
    ok: true,
    approved: false,
    member: { id: newRow[0], name: newRow[1], status: "pending", role: "viewer", requestedAt: newRow[5] }
  };
}

function handleSaveTraining_(t, deviceId, adminPin) {
  const actor = requireEditorOrAdmin_(deviceId, adminPin);
  if (!t || !t.title || !t.room || !t.start || !t.end) {
    throw new Error("MISSING_FIELDS");
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_TRAININGS);
  const rows = readTrainings_();
  const id = String(t.id || ("tr-" + Date.now()));
  const existing = rows.find(r => r.id === id);

  const values = [
    id,
    String(t.title).trim(),
    String(t.room).trim(),
    "'" + String(t.start).trim(),
    "'" + String(t.end).trim(),
    String(t.client || "").trim(),
    String(t.audience || "").trim(),
    t.count !== "" && t.count !== null && t.count !== undefined ? Number(t.count) : "",
    String(t.status || "confirmed"),
    !!t.includeWeekend,
    JSON.stringify(t.dailyInstructors || {}),
    JSON.stringify(t.checklist || {}),
    String(t.notes || "").trim(),
    new Date().toISOString(),
    actor.name
  ];

  if (existing) {
    sheet.getRange(existing._row, 1, 1, values.length).setValues([values]);
  } else {
    sheet.appendRow(values);
  }
  return { ok: true, id: id, trainings: readTrainings_() };
}

function handleDeleteTraining_(id, deviceId, adminPin) {
  requireEditorOrAdmin_(deviceId, adminPin);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_TRAININGS);
  const existing = readTrainings_().find(r => r.id === id);
  if (existing) {
    sheet.deleteRow(existing._row);
  }
  return { ok: true, trainings: readTrainings_() };
}

function handleSetMemberStatus_(memberId, status, role) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_MEMBERS);
  const m = readMembers_().find(x => x.id === memberId);
  if (!m) throw new Error("MEMBER_NOT_FOUND");
  if (m.role === "admin") throw new Error("CANNOT_MODIFY_ADMIN");
  sheet.getRange(m._row, 4).setValue(status);
  if (role && (role === "viewer" || role === "editor")) {
    sheet.getRange(m._row, 5).setValue(role);
  }
  return { ok: true, members: readMembersSafe_() };
}

function handleToggleRole_(memberId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_MEMBERS);
  const m = readMembers_().find(x => x.id === memberId);
  if (!m) throw new Error("MEMBER_NOT_FOUND");
  if (m.role === "admin") throw new Error("CANNOT_MODIFY_ADMIN");
  const nextRole = m.role === "editor" ? "viewer" : "editor";
  sheet.getRange(m._row, 5).setValue(nextRole);
  return { ok: true, members: readMembersSafe_() };
}

function handleRemoveMember_(memberId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_MEMBERS);
  const m = readMembers_().find(x => x.id === memberId);
  if (!m) return { ok: true, members: readMembersSafe_() };
  if (m.role === "admin") throw new Error("CANNOT_DELETE_ADMIN");
  sheet.deleteRow(m._row);
  return { ok: true, members: readMembersSafe_() };
}

function handleAddMemberDirect_(name, role) {
  if (!name) throw new Error("NAME_REQUIRED");
  const validRole = role === "editor" ? "editor" : "viewer";
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_MEMBERS);
  sheet.appendRow([
    "u-" + Date.now(),
    name,
    "", // binds automatically when this person enters their exact name
    "approved",
    validRole,
    todayISO_(),
    "Added directly by Admin"
  ]);
  return { ok: true, members: readMembersSafe_() };
}

function handleAddRoom_(roomId, capacity) {
  if (!roomId) throw new Error("ROOM_REQUIRED");
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_ROOMS);
  if (readRooms_().some(r => r.id === roomId)) throw new Error("ROOM_EXISTS");
  sheet.appendRow([roomId, capacity || 12]);
  return { ok: true, rooms: readRooms_() };
}

function handleDeleteRoom_(roomId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_ROOMS);
  const rooms = readRooms_();
  if (rooms.length <= 1) throw new Error("LAST_ROOM");
  if (readTrainings_().some(t => t.room === roomId)) throw new Error("ROOM_IN_USE");
  const target = rooms.find(r => r.id === roomId);
  if (target) sheet.deleteRow(target._row);
  return { ok: true, rooms: readRooms_() };
}

function handleSetAdminPin_(newPin) {
  if (!newPin || newPin.length < 4) throw new Error("PIN_TOO_SHORT");
  const normalized = String(newPin)
    .replace(/[\u0660-\u0669]/g, d => String(d.charCodeAt(0) - 0x0660))
    .replace(/[\u06F0-\u06F9]/g, d => String(d.charCodeAt(0) - 0x06F0))
    .trim();
  if (normalized.length < 4) throw new Error("PIN_TOO_SHORT");
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_SETTINGS);
  const data = sheet.getDataRange().getValues();
  let updated = false;
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][0]).trim() === "adminPin") {
      if (!updated) {
        sheet.getRange(i + 1, 2).setNumberFormat("@").setValue("'" + normalized);
        updated = true;
      } else {
        sheet.deleteRow(i + 1);
      }
    }
  }
  if (!updated) {
    const r = sheet.getLastRow() + 1;
    sheet.getRange(r, 1, 1, 2).setValues([["adminPin", "'" + normalized]]);
    sheet.getRange(r, 2).setNumberFormat("@");
  }
  return { ok: true, changed: true };
}

/* ---------- Auth Helpers ---------- */

function requireAdmin_(adminPin) {
  const settings = readSettings_();
  if (!adminPin || adminPin !== settings.adminPin) {
    throw new Error("UNAUTHORIZED_ADMIN");
  }
}

function requireEditorOrAdmin_(deviceId, adminPin) {
  const settings = readSettings_();
  if (adminPin && adminPin === settings.adminPin) {
    return { name: "Admin", role: "admin" };
  }
  const m = readMembers_().find(x => x.deviceId === deviceId && x.status === "approved");
  if (!m || (m.role !== "editor" && m.role !== "admin")) {
    throw new Error("UNAUTHORIZED_EDIT");
  }
  return m;
}

/* ---------- Sheet Readers ---------- */

function getOrCreateSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readSettings_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_SETTINGS);
  const out = { adminPin: DEFAULT_ADMIN_PIN };
  if (!sheet) return out;
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const k = String(rows[i][0] || "").trim();
    const v = String(rows[i][1] || "").replace(/^'/, "").trim();
    if (k) out[k] = v;
  }
  return out;
}

function readRooms_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_ROOMS);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const rows = sheet.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const id = String(rows[i][0] || "").trim();
    if (!id) continue;
    out.push({ id: id, capacity: Number(rows[i][1]) || 12, _row: i + 1 });
  }
  return out;
}

function readMembers_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_MEMBERS);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const rows = sheet.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const id = String(rows[i][0] || "").trim();
    if (!id) continue;
    out.push({
      id: id,
      name: String(rows[i][1] || "").trim(),
      deviceId: String(rows[i][2] || "").trim(),
      status: String(rows[i][3] || "pending").trim(),
      role: String(rows[i][4] || "viewer").trim(),
      requestedAt: normalizeDate_(rows[i][5]),
      note: String(rows[i][6] || "").trim(),
      _row: i + 1
    });
  }
  return out;
}

function readMembersSafe_() {
  return readMembers_().map(m => ({
    id: m.id,
    name: m.name,
    bound: !!m.deviceId,
    status: m.status,
    role: m.role,
    requestedAt: m.requestedAt,
    note: m.note
  }));
}

function sanitizeMemberPublic_(m) {
  return { id: m.id, name: m.name, status: m.status, role: m.role, requestedAt: m.requestedAt };
}

function readTrainings_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_TRAININGS);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const rows = sheet.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const id = String(rows[i][0] || "").trim();
    if (!id) continue;
    out.push({
      id: id,
      title: String(rows[i][1] || "").trim(),
      room: String(rows[i][2] || "").trim(),
      start: normalizeDate_(rows[i][3]),
      end: normalizeDate_(rows[i][4]),
      client: String(rows[i][5] || "").trim(),
      audience: String(rows[i][6] || "").trim(),
      count: rows[i][7] === "" || rows[i][7] === null ? "" : Number(rows[i][7]),
      status: String(rows[i][8] || "confirmed").trim(),
      includeWeekend: rows[i][9] === true || String(rows[i][9]).toLowerCase() === "true",
      dailyInstructors: safeParseJSON_(rows[i][10], {}),
      checklist: safeParseJSON_(rows[i][11], {}),
      notes: String(rows[i][12] || "").trim(),
      _row: i + 1
    });
  }
  return out;
}

function safeParseJSON_(val, fallback) {
  if (!val) return fallback;
  if (typeof val === "object") return val;
  try { return JSON.parse(String(val)); } catch (e) { return fallback; }
}

function normalizeDate_(val) {
  if (!val) return "";
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone() || "Africa/Cairo", "yyyy-MM-dd");
  }
  return String(val).replace(/^'/, "").trim().slice(0, 10);
}

function todayISO_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Africa/Cairo", "yyyy-MM-dd");
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
