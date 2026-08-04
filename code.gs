/*************************************************************************************************
 *  THEATRE TRACKER — Google Apps Script backend (code.gs)
 *  Serverless backend for the Shift & Surgical Activity Tracker (Salford Royal / NCA).
 *
 *  WHAT THIS FILE DOES
 *  -------------------
 *  - Serves a JSON API from a single Web App deployment (doPost / doGet).
 *  - Multi-user auth with per-user salted password hashing + expiring session tokens.
 *  - Provisions an isolated log tab (LOG_<username>) for every registered user.
 *  - Read/write shifts, and a shared "Procedures" autocomplete library.
 *
 *  ONE-TIME SETUP  (see full steps in the message that accompanied this file)
 *  ------------------------------------------------------------------------
 *  1. Create a Google Sheet. Extensions ▸ Apps Script. Paste this file in.
 *  2. (Optional) Put the Sheet's ID in SPREADSHEET_ID below. Leave "" to use the bound Sheet.
 *  3. Run initializeDatabase() once from the editor (authorise when prompted).
 *  4. Run adminCreateUser() once to create your first account (edit the values inside it).
 *  5. Deploy ▸ New deployment ▸ Web app ▸ Execute as: Me ▸ Who has access: Anyone.
 *  6. Copy the /exec URL into SCRIPT_URL at the top of index.html.
 *************************************************************************************************/

// ============================== CONFIG ==============================
const SPREADSHEET_ID   = "";            // "" = use the Sheet this script is bound to
const USERS_TAB        = "Users";
const PROC_TAB         = "Procedures";
const SESSIONS_TAB     = "Sessions";
const SESSION_TTL_DAYS = 365;           // how long a login stays valid (remember-this-device)

// Column layout for each user's private log tab
const LOG_HEADERS = [
  "entryId", "date", "planStatus", "shiftType", "startTime", "finishTime",
  "suite", "theatre", "specialty", "sessions", "surgeons", "scrubNurses",
  "supportWorkers", "cases", "numCases", "hoursWorked", "notes",
  "createdAt", "updatedAt"
];

// ============================== ROUTING ==============================
function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents || "{}");
    return jsonOut(route(req));
  } catch (err) {
    return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function doGet(e) {
  // Lightweight connectivity check: open the /exec URL in a browser to confirm it's live.
  const action = e && e.parameter ? e.parameter.action : null;
  if (action === "ping") return jsonOut({ ok: true, service: "Theatre Tracker API", time: new Date().toISOString() });
  return jsonOut({ ok: true, service: "Theatre Tracker API", hint: "POST actions to this endpoint." });
}

function route(req) {
  switch (req.action) {
    // public
    case "ping":           return { ok: true, time: new Date().toISOString() };
    case "register":       return handleRegister(req);
    case "login":          return handleLogin(req);
    // authenticated
    case "getBootstrap":   return handleGetBootstrap(req);
    case "saveShift":      return handleSaveShift(req);
    case "getShifts":      return handleGetShifts(req);
    case "deleteShift":    return handleDeleteShift(req);
    case "getProcedures":  return handleGetProcedures(req);
    case "addProcedure":   return handleAddProcedure(req);
    case "updateProfile":  return handleUpdateProfile(req);
    case "changePassword": return handleChangePassword(req);
    default:               return { ok: false, error: "Unknown action: " + req.action };
  }
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================== DB HELPERS ==============================
function getDB() {
  return SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID)
                        : SpreadsheetApp.getActiveSpreadsheet();
}

function ensureTab(name, headers) {
  const ss = getDB();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight("bold");
  }
  return sh;
}

// Read a whole tab as an array of objects keyed by its header row.
function readObjects(sh) {
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return { headers: values[0] || [], rows: [] };
  const headers = values[0];
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const o = { _row: i + 1 };
    headers.forEach((h, c) => { o[h] = values[i][c]; });
    rows.push(o);
  }
  return { headers, rows };
}

function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); }
  finally { lock.releaseLock(); }
}

// ============================== ADMIN / INIT ==============================
/**
 * Run ONCE from the editor to create the core tabs. Safe to re-run (won't duplicate).
 */
function initializeDatabase() {
  ensureTab(USERS_TAB,   ["userId","username","salt","passwordHash","logTab","role","weeklyPattern","defaultShiftType","createdAt"]);
  ensureTab(PROC_TAB,    ["procId","name","specialty","createdBy","createdAt"]);
  ensureTab(SESSIONS_TAB,["token","username","expiresAt"]);
  Logger.log("Initialised: Users, Procedures, Sessions tabs are ready.");
}

/**
 * Run from the editor to create an account without going through the web UI.
 * Edit the three values below, run once, then delete/blank them again.
 */
function adminCreateUser() {
  const username = "yasar";        // <-- change me
  const password = "ChangeMe!123"; // <-- change me, then change again in-app after first login
  const role     = "admin";        // "admin" or "user"
  const res = createUserInternal(username, password, role);
  Logger.log(JSON.stringify(res));
}

// ============================== AUTH ==============================
function makeSalt() {
  return Utilities.getUuid().replace(/-/g, "");
}

function hashPassword(salt, password) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, salt + "::" + password, Utilities.Charset.UTF_8);
  return bytes.map(b => ((b < 0 ? b + 256 : b).toString(16).padStart(2, "0"))).join("");
}

function userTabName(username) {
  const safe = String(username).replace(/[^A-Za-z0-9]/g, "_").slice(0, 40);
  return "LOG_" + safe;
}

function findUser(username) {
  const sh = ensureTab(USERS_TAB, []);
  const { rows } = readObjects(sh);
  const uname = String(username).trim().toLowerCase();
  return rows.find(r => String(r.username).trim().toLowerCase() === uname) || null;
}

function createUserInternal(username, password, role) {
  username = String(username || "").trim();
  if (!username || !password) return { ok: false, error: "Username and password are required." };
  if (username.length < 3)    return { ok: false, error: "Username must be at least 3 characters." };
  if (String(password).length < 6) return { ok: false, error: "Password must be at least 6 characters." };

  return withLock(function () {
    if (findUser(username)) return { ok: false, error: "That username is already taken." };

    const usersSh = ensureTab(USERS_TAB, []);
    const salt = makeSalt();
    const logTab = userTabName(username);
    const user = {
      userId: Utilities.getUuid(),
      username: username,
      salt: salt,
      passwordHash: hashPassword(salt, password),
      logTab: logTab,
      role: role === "admin" ? "admin" : "user",
      weeklyPattern: JSON.stringify(defaultWeeklyPattern()),
      defaultShiftType: "Standard Day",
      createdAt: new Date().toISOString()
    };
    const headers = usersSh.getRange(1, 1, 1, usersSh.getLastColumn()).getValues()[0];
    usersSh.appendRow(headers.map(h => user[h] !== undefined ? user[h] : ""));

    // Provision the user's isolated log tab
    ensureTab(logTab, LOG_HEADERS);

    return { ok: true, username: username };
  });
}

function defaultWeeklyPattern() {
  // 0=Sun ... 6=Sat. Which days are normally worked + default shift type.
  return { days: { "1": true, "2": true, "3": true }, shiftType: "Standard Day" };
}

function issueToken(username) {
  const sh = ensureTab(SESSIONS_TAB, ["token","username","expiresAt"]);
  const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, "");
  const expiresAt = new Date(Date.now() + SESSION_TTL_DAYS * 86400000).toISOString();
  sh.appendRow([token, username, expiresAt]);
  return token;
}

function validateToken(token) {
  if (!token) return null;
  const sh = ensureTab(SESSIONS_TAB, ["token","username","expiresAt"]);
  const { rows } = readObjects(sh);
  const now = Date.now();
  const hit = rows.find(r => r.token === token);
  if (!hit) return null;
  if (new Date(hit.expiresAt).getTime() < now) return null;
  return String(hit.username);
}

// Returns the authenticated user object, or throws.
function requireAuth(req) {
  const username = validateToken(req.token);
  if (!username) throw new Error("Session expired. Please sign in again.");
  const user = findUser(username);
  if (!user) throw new Error("Account not found.");
  return user;
}

function publicUser(user) {
  return {
    username: user.username,
    role: user.role,
    weeklyPattern: safeParse(user.weeklyPattern, defaultWeeklyPattern()),
    defaultShiftType: user.defaultShiftType || "Standard Day"
  };
}

// ============================== AUTH HANDLERS ==============================
function handleRegister(req) {
  const res = createUserInternal(req.username, req.password, "user");
  if (!res.ok) return res;
  // auto-login after successful registration
  return handleLogin({ username: req.username, password: req.password });
}

function handleLogin(req) {
  const user = findUser(req.username);
  if (!user) return { ok: false, error: "Incorrect username or password." };
  const attempt = hashPassword(user.salt, req.password || "");
  if (attempt !== user.passwordHash) return { ok: false, error: "Incorrect username or password." };
  const token = issueToken(user.username);
  // Return the full bootstrap in the SAME response so the app needs only one
  // round-trip to sign in (Apps Script requests are slow, so this matters).
  return {
    ok: true,
    token: token,
    user: publicUser(user),
    procedures: readProcedures(),
    shifts: readShifts(user)
  };
}

function handleChangePassword(req) {
  const user = requireAuth(req);
  const current = hashPassword(user.salt, req.currentPassword || "");
  if (current !== user.passwordHash) return { ok: false, error: "Current password is incorrect." };
  if (String(req.newPassword || "").length < 6) return { ok: false, error: "New password must be at least 6 characters." };
  return withLock(function () {
    const sh = ensureTab(USERS_TAB, []);
    const { headers, rows } = readObjects(sh);
    const row = rows.find(r => r.username === user.username);
    const newSalt = makeSalt();
    setCell(sh, headers, row._row, "salt", newSalt);
    setCell(sh, headers, row._row, "passwordHash", hashPassword(newSalt, req.newPassword));
    return { ok: true };
  });
}

// ============================== BOOTSTRAP ==============================
// One call the app makes on load: profile + procedures + all shifts.
function handleGetBootstrap(req) {
  const user = requireAuth(req);
  return {
    ok: true,
    user: publicUser(user),
    procedures: readProcedures(),
    shifts: readShifts(user)
  };
}

// ============================== SHIFTS ==============================
function readShifts(user) {
  const sh = ensureTab(user.logTab, LOG_HEADERS);
  const { rows } = readObjects(sh);
  return rows.map(rowToShift);
}

function rowToShift(r) {
  return {
    entryId: r.entryId,
    date: fmtDate(r.date),
    planStatus: r.planStatus || "Worked",
    shiftType: r.shiftType,
    startTime: r.startTime,
    finishTime: r.finishTime,
    suite: r.suite,
    theatre: r.theatre,
    specialty: r.specialty,
    sessions: safeParse(r.sessions, []),
    surgeons: safeParse(r.surgeons, []),
    scrubNurses: safeParse(r.scrubNurses, []),
    supportWorkers: safeParse(r.supportWorkers, []),
    cases: safeParse(r.cases, []),
    numCases: Number(r.numCases) || 0,
    hoursWorked: Number(r.hoursWorked) || 0,
    notes: r.notes || ""
  };
}

function shiftToRow(headers, s, existing) {
  const now = new Date().toISOString();
  const rec = {
    entryId: s.entryId || Utilities.getUuid(),
    date: s.date,
    planStatus: s.planStatus || "Worked",
    shiftType: s.shiftType || "",
    startTime: s.startTime || "",
    finishTime: s.finishTime || "",
    suite: s.suite || "",
    theatre: s.theatre || "",
    specialty: s.specialty || "",
    sessions: JSON.stringify(s.sessions || []),
    surgeons: JSON.stringify(s.surgeons || []),
    scrubNurses: JSON.stringify(s.scrubNurses || []),
    supportWorkers: JSON.stringify(s.supportWorkers || []),
    cases: JSON.stringify(s.cases || []),
    numCases: (s.cases && s.cases.length) || Number(s.numCases) || 0,
    hoursWorked: Number(s.hoursWorked) || 0,
    notes: s.notes || "",
    createdAt: existing && existing.createdAt ? existing.createdAt : now,
    updatedAt: now
  };
  return headers.map(h => rec[h] !== undefined ? rec[h] : "");
}

function handleGetShifts(req) {
  const user = requireAuth(req);
  return { ok: true, shifts: readShifts(user) };
}

function handleSaveShift(req) {
  const user = requireAuth(req);
  const s = req.shift || {};
  if (!s.date) return { ok: false, error: "A date is required for every shift." };

  return withLock(function () {
    const sh = ensureTab(user.logTab, LOG_HEADERS);
    const { headers, rows } = readObjects(sh);
    const existing = s.entryId ? rows.find(r => r.entryId === s.entryId) : null;

    if (existing) {
      const rowVals = shiftToRow(headers, s, existing);
      sh.getRange(existing._row, 1, 1, headers.length).setValues([rowVals]);
      return { ok: true, entryId: s.entryId, mode: "updated" };
    } else {
      const rowVals = shiftToRow(headers, s, null);
      sh.appendRow(rowVals);
      return { ok: true, entryId: rowVals[headers.indexOf("entryId")], mode: "created" };
    }
  });
}

function handleDeleteShift(req) {
  const user = requireAuth(req);
  if (!req.entryId) return { ok: false, error: "No entry specified." };
  return withLock(function () {
    const sh = ensureTab(user.logTab, LOG_HEADERS);
    const { rows } = readObjects(sh);
    const hit = rows.find(r => r.entryId === req.entryId);
    if (!hit) return { ok: false, error: "That shift no longer exists." };
    sh.deleteRow(hit._row);
    return { ok: true };
  });
}

// ============================== PROCEDURES (shared library) ==============================
function readProcedures() {
  const sh = ensureTab(PROC_TAB, ["procId","name","specialty","createdBy","createdAt"]);
  const { rows } = readObjects(sh);
  return rows.map(r => ({ name: r.name, specialty: r.specialty || "" }))
             .filter(p => p.name);
}

function handleGetProcedures(req) {
  requireAuth(req);
  return { ok: true, procedures: readProcedures() };
}

function handleAddProcedure(req) {
  const user = requireAuth(req);
  const name = String(req.name || "").trim();
  if (!name) return { ok: false, error: "Procedure name is required." };
  return withLock(function () {
    const sh = ensureTab(PROC_TAB, ["procId","name","specialty","createdBy","createdAt"]);
    const { rows } = readObjects(sh);
    const exists = rows.some(r => String(r.name).trim().toLowerCase() === name.toLowerCase());
    if (!exists) {
      sh.appendRow([Utilities.getUuid(), name, req.specialty || "", user.username, new Date().toISOString()]);
    }
    return { ok: true, added: !exists };
  });
}

// ============================== PROFILE ==============================
function handleUpdateProfile(req) {
  const user = requireAuth(req);
  return withLock(function () {
    const sh = ensureTab(USERS_TAB, []);
    const { headers, rows } = readObjects(sh);
    const row = rows.find(r => r.username === user.username);
    if (req.weeklyPattern !== undefined)
      setCell(sh, headers, row._row, "weeklyPattern", JSON.stringify(req.weeklyPattern));
    if (req.defaultShiftType !== undefined)
      setCell(sh, headers, row._row, "defaultShiftType", req.defaultShiftType);
    const fresh = findUser(user.username);
    return { ok: true, user: publicUser(fresh) };
  });
}

// ============================== SMALL UTILITIES ==============================
function setCell(sh, headers, rowNum, header, value) {
  const col = headers.indexOf(header);
  if (col >= 0) sh.getRange(rowNum, col + 1).setValue(value);
}

function safeParse(v, fallback) {
  if (v === null || v === undefined || v === "") return fallback;
  if (typeof v === "object") return v;
  try { return JSON.parse(v); } catch (e) { return fallback; }
}

function fmtDate(v) {
  if (!v) return "";
  if (v instanceof Date) {
    const y = v.getFullYear(), m = String(v.getMonth() + 1).padStart(2, "0"), d = String(v.getDate()).padStart(2, "0");
    return y + "-" + m + "-" + d;
  }
  return String(v).slice(0, 10);
}
