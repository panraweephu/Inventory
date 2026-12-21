/**
 * Inventory (BMA West FTTH dashboard) -- Google Sheets backend.
 *
 * The hosted page (GitHub Pages, no data in it) signs the user in with Google and calls this web app.
 * This script checks the ID token, looks the email up in the Users tab and returns only the data
 * packages that role may see. Packages are cut by sync/push.py before upload, so nothing here
 * filters fields: it only chooses packages.
 *
 *   ADMIN, RH, RO  meta + region + full:<every PBH> + bounds:<every PBH>   (ADMIN also: adminLog)
 *   PBH, CM        meta + region + full:<own PBH>   + bounds:<own PBH>   (CM = under a PBH, same data)
 *   SALE           meta + sale:<own PBH> + bounds:<own PBH>   (no MKS, fault, churn, trends, grades)
 *
 * ── Tabs ────────────────────────────────────────────────────────────────────
 *   Users  email | role | pbh | name | active | note   (you edit this; created with a sample row on first use)
 *          or the HR roster as is: GMAIL (and GMAIL 2) | Geo Function (PBH, Cluster Manager -> CM) | First Name |
 *          Last Name, with pbh / active / role columns added. Gmail addresses match ignoring dots and capitals.
 *          role: ADMIN, RH, RO, PBH, CM or SALE. pbh: the PBH short name (e.g. Pak Kret) or its number 1-8,
 *          needed for PBH, CM and SALE. active: FALSE blocks the person without deleting the row.
 *          area (optional): where the page opens, e.g. "ปากเกร็ด: คลองเกลือ, บางพูด; บางบัวทอง" (";" between districts,
 *          ":" then the subdistricts; a district alone = all of it). Only a starting view: the data is still the PBH.
 *   Data   key | part | data   (written by push.py: gzip+base64 chunks, each prefixed "b")
 *   Meta   last upload: built / pushed time, PBH list
 *   Log    time | email | role | result   (one row per page open; ADMIN can read it in the page). Keeps this
 *          month and last month (Bangkok time): when a third month starts, the oldest month is deleted.
 *
 * ── Setup (once) ────────────────────────────────────────────────────────────
 *   1. In the Google Sheet: Extensions > Apps Script, paste this file as Code.gs.
 *   2. Project Settings > Script Properties:
 *        OAUTH_CLIENT_ID = the Google Sign-In client ID used in src/template.html
 *        SYNC_SECRET     = the text in Dashboard/Config/inventory_sync_secret.txt (push.py creates it)
 *   3. Deploy > New deployment > Web app: Execute as "Me", Who has access "Anyone". Put the URL in
 *      src/template.html (SYNC_URL) and sync/push.py (SYNC_URL).
 *   "Anyone" only means the URL answers; every data request still needs a valid Google sign-in of a Users row.
 *
 * ── Speed ───────────────────────────────────────────────────────────────────
 *   The page keeps the last data on the device, encrypted with a key only this script can give (deviceKey_),
 *   and sends its tag ("have"); when nothing changed the reply is a few bytes. Every open still needs a
 *   verified Google sign-in: without one the page gets no key and no data. Packages are served from CacheService (filled on upload), the Data tab is only the
 *   fallback. Verified tokens and the Users tab are cached briefly.
 */

var ALL_ROLES = ["ADMIN", "RH", "RO"];
var ROLES = ["ADMIN", "RH", "RO", "PBH", "CM", "SALE"];
var PBH_ROLES = ["PBH", "CM"]; // CM works under a PBH and sees exactly what that PBH sees
var CACHE_SECONDS = 21600; // CacheService maximum (6 h); refilled from the Data tab on a miss
var USERS_SECONDS = 60; // a Users tab edit takes effect within a minute
var KEY_RE = /^(meta|region|(full|sale|bounds):\d{1,2})$/;

function doGet() {
  return json_({ ok: true });
}

var pushCaller_ = false;
function doPost(e) {
  try {
    if (!e || !e.postData || e.postData.contents.length > 2000000) throw new Error("bad_request");
    var b = JSON.parse(e.postData.contents);
    if (!b || typeof b !== "object") throw new Error("bad_request");
    if (b.action === "getData") return json_(getData_(b));
    if (b.action === "adminLog") return json_(adminLog_(b));
    if (b.action === "pushBegin" || b.action === "pushRows" || b.action === "pushCommit") {
      requireSecret_(b.secret);
      pushCaller_ = true;
      return json_(withLock_(function () {
        if (b.action === "pushBegin") return pushBegin_();
        if (b.action === "pushRows") return pushRows_(b.rows);
        return pushCommit_(b.parts, b.meta || {});
      }));
    }
    return json_({ ok: false, error: "bad_action" });
  } catch (err) {
    return errorResponse_(err);
  }
}

// ---------- reading ----------

function getData_(b) {
  if (b.have != null && (typeof b.have !== "string" || b.have.length > 200)) throw new Error("bad_request");
  var email = verifyIdToken_(b.idToken);
  if (!email) throw new Error("not_signed_in");
  var u = findUser_(email);
  if (!u.ok) {
    log_(email, u.role || "", u.error);
    throw new Error(u.error);
  }
  var props = PropertiesService.getScriptProperties();
  var version = props.getProperty("DATA_VERSION");
  if (!version) throw new Error("no_data");
  var n = JSON.parse(props.getProperty("PBH_SHORT") || "[]").length;
  var scope = ALL_ROLES.indexOf(u.role) !== -1 ? "all" : u.role.toLowerCase() + ":" + u.pbh;
  var tag = version + "|" + scope;
  var me = { email: email, name: u.name, role: u.role, pbh: u.pbh, area: u.area };
  var key = deviceKey_(tag, email);
  if (b.have === tag) {
    log_(email, u.role, "ok (device copy)");
    return { ok: true, same: true, tag: tag, me: me, key: key };
  }
  var keys = ["meta"];
  if (scope === "all") {
    keys.push("region");
    for (var p = 0; p < n; p++) keys.push("full:" + p, "bounds:" + p);
  } else if (PBH_ROLES.indexOf(u.role) !== -1) keys.push("region", "full:" + u.pbh, "bounds:" + u.pbh);
  else keys.push("sale:" + u.pbh, "bounds:" + u.pbh);
  var blobs = readBlobs_(keys, version);
  log_(email, u.role, "ok");
  return { ok: true, tag: tag, me: me, key: key, blobs: blobs };
}

// The page keeps its last data on the device encrypted (AES-GCM) with this key and only gets the key after a
// verified sign-in, so the stored copy is unreadable once the person is signed out or removed. Per person and
// per data version; the secret it is derived from never leaves this script.
function deviceKey_(tag, email) {
  var props = PropertiesService.getScriptProperties(), s = props.getProperty("DEVICE_KEY_SECRET");
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty("DEVICE_KEY_SECRET", s);
  }
  return Utilities.base64Encode(Utilities.computeHmacSha256Signature(tag + "|" + email, s));
}

function adminLog_(b) {
  var email = verifyIdToken_(b.idToken);
  if (!email) throw new Error("not_signed_in");
  var u = findUser_(email);
  if (!u.ok || u.role !== "ADMIN") throw new Error("forbidden");
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Log");
  var log = [];
  if (sh && sh.getLastRow() > 1) {
    var from = Math.max(2, sh.getLastRow() - 499);
    log = sh.getRange(from, 1, sh.getLastRow() - from + 1, 4).getValues().reverse().map(function (r) {
      return [r[0] instanceof Date ? r[0].toISOString() : String(r[0]), String(r[1]), String(r[2]), String(r[3])];
    });
  }
  var props = PropertiesService.getScriptProperties();
  return { ok: true, log: log, users: readUsers_(), builtAt: props.getProperty("BUILT_AT"), pushedAt: props.getProperty("PUSHED_AT") };
}

// Packages from the cache; any missing part is read from the Data tab once and put back.
function readBlobs_(keys, version) {
  var parts = JSON.parse(PropertiesService.getScriptProperties().getProperty("PARTS") || "{}");
  var cache = CacheService.getScriptCache(), names = [];
  keys.forEach(function (k) {
    for (var i = 0; i < (parts[k] || 0); i++) names.push(cacheName_(version, k, i));
  });
  var got = cache.getAll(names);
  if (Object.keys(got).length < names.length) {
    var all = readDataTab_("Data");
    var fill = {};
    names.forEach(function (nm) {
      if (got[nm] == null && all[nm.slice(version.length + 1)] != null) got[nm] = fill[nm] = all[nm.slice(version.length + 1)];
    });
    putAll_(cache, fill);
  }
  var out = {};
  keys.forEach(function (k) {
    var s = "";
    for (var i = 0; i < (parts[k] || 0); i++) {
      var c = got[cacheName_(version, k, i)];
      if (c == null) throw new Error("data_incomplete: " + k);
      s += c.slice(1); // drop the "b" guard
    }
    if (s) out[k] = s;
  });
  return out;
}
function cacheName_(version, key, part) {
  return version + "|" + key + "|" + part;
}
function readDataTab_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name), out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) {
    out[r[0] + "|" + Number(r[1])] = String(r[2]);
  });
  return out;
}
function putAll_(cache, obj) {
  // putAll fails as a whole past its size limit, so go in small groups
  var batch = {}, size = 0;
  Object.keys(obj).forEach(function (k) {
    batch[k] = obj[k];
    size += obj[k].length;
    if (size > 400000) {
      cache.putAll(batch, CACHE_SECONDS);
      batch = {};
      size = 0;
    }
  });
  if (size) cache.putAll(batch, CACHE_SECONDS);
}

// ---------- uploading (push.py only, SYNC_SECRET) ----------
// Rows go to DataNew; commit swaps it in, so a page open during an upload still gets the old, complete set.

function pushBegin_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var old = ss.getSheetByName("DataNew");
  if (old) ss.deleteSheet(old);
  var sh = ss.insertSheet("DataNew");
  sh.appendRow(["key", "part", "data"]);
  sh.getRange("C:C").setNumberFormat("@");
  return { ok: true };
}

function pushRows_(rows) {
  if (!Array.isArray(rows) || !rows.length || rows.length > 200) throw new Error("bad_rows");
  rows.forEach(function (r) {
    if (!Array.isArray(r) || r.length !== 3 || !KEY_RE.test(String(r[0])) || !(r[1] >= 0) || typeof r[2] !== "string" || r[2].charAt(0) !== "b" || r[2].length > 49000)
      throw new Error("bad_rows");
  });
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DataNew");
  if (!sh) throw new Error("bad_rows: call pushBegin first");
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, 3).setValues(rows);
  return { ok: true, rows: rows.length };
}

// parts = {key: number of cells} from push.py. Every key must have cells 0..n-1 in DataNew; a cell that arrived
// twice (a retried request) is harmless because cells are read by key|part.
function pushCommit_(parts, meta) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName("DataNew");
  if (!sh) throw new Error("bad_rows: no DataNew tab, call pushBegin first");
  if (!parts || typeof parts !== "object") throw new Error("bad_rows: no parts list");
  var data = readDataTab_("DataNew"), missing = [];
  Object.keys(parts).forEach(function (key) {
    if (!KEY_RE.test(key)) throw new Error("bad_rows: bad key " + key);
    for (var i = 0; i < parts[key]; i++) if (data[key + "|" + i] == null) missing.push(key + "|" + i);
  });
  if (missing.length) throw new Error("bad_rows: " + missing.length + " cells missing (" + missing.slice(0, 5).join(", ") + "), DataNew has " + (sh.getLastRow() - 1) + " rows");
  var count = sh.getLastRow() - 1;
  var old = ss.getSheetByName("Data");
  if (old) ss.deleteSheet(old);
  sh.setName("Data");
  var version = String(Date.now());
  var props = PropertiesService.getScriptProperties();
  props.setProperties({
    DATA_VERSION: version,
    PARTS: JSON.stringify(parts),
    PBH_SHORT: JSON.stringify(meta.pbhShort || []),
    BUILT_AT: String(meta.builtAt || ""),
    PUSHED_AT: new Date().toISOString(),
  });
  var warm = {};
  Object.keys(data).forEach(function (k) {
    warm[version + "|" + k] = data[k];
  });
  putAll_(CacheService.getScriptCache(), warm);
  var m = ss.getSheetByName("Meta") || ss.insertSheet("Meta");
  m.clear();
  m.getRange(1, 1, 4, 2).setValues([
    ["built", String(meta.builtAt || "")],
    ["pushed", new Date().toISOString()],
    ["cells", count],
    ["pbh", (meta.pbhShort || []).map(function (s, i) { return i + 1 + " " + s; }).join(", ")],
  ]);
  return { ok: true, version: version };
}

// ---------- users ----------

function readUsers_() {
  var cache = CacheService.getScriptCache(), hit = cache.get("users");
  if (hit) return JSON.parse(hit);
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName("Users");
  if (!sh) {
    sh = ss.insertSheet("Users");
    sh.appendRow(["email", "role", "pbh", "name", "active", "note"]);
    sh.appendRow(["example@gmail.com", "SALE", "Pak Kret", "ชื่อตัวอย่าง", false, "ตัวอย่าง: role = ADMIN, RH, RO, PBH, CM หรือ SALE. pbh ใส่ชื่อ PBH (เช่น Pak Kret) หรือเลข 1-8 สำหรับ PBH, CM และ SALE. ลบแถวนี้ได้"]);
  }
  // Works with the short layout (email | role | pbh | name | active) or the HR roster as pasted:
  // GMAIL (+ GMAIL 2) | Geo Function | First Name | Last Name ... plus role / pbh / active columns added by hand.
  var v = sh.getDataRange().getValues(), h = v[0].map(function (x) { return String(x).trim().toLowerCase(); });
  var col = function () { for (var i = 0; i < arguments.length; i++) { var k = h.indexOf(arguments[i]); if (k !== -1) return k; } return -1; };
  var c = { email: col("email", "gmail"), email2: col("email 2", "gmail 2"), role: col("role"), func: col("geo function"), pbh: col("pbh"),
            name: col("name"), first: col("first name"), last: col("last name"), active: col("active"), area: col("area", "พื้นที่") };
  var cell = function (r, k) { return c[k] === -1 ? "" : String(r[c[k]] == null ? "" : r[c[k]]).trim(); };
  var users = [];
  v.slice(1).forEach(function (r) {
    var role = cell(r, "role") || roleFromFunction_(cell(r, "func")), active = c.active === -1 ? "" : r[c.active];
    var u = {
      role: role.toUpperCase(),
      pbh: cell(r, "pbh"),
      name: cell(r, "name") || (cell(r, "first") + " " + cell(r, "last")).trim(),
      active: active === "" || active === true || String(active).trim().toUpperCase() === "TRUE",
      area: cell(r, "area").slice(0, 3000), // "district: sub, sub; district" the page opens on; the data scope is still the PBH
    };
    [cell(r, "email"), cell(r, "email2")].forEach(function (e) {
      if (/@/.test(e)) users.push({ email: e.toLowerCase(), key: emailKey_(e), role: u.role, pbh: u.pbh, name: u.name, active: u.active, area: u.area });
    });
  });
  cache.put("users", JSON.stringify(users), USERS_SECONDS);
  return users;
}

// HR "Geo Function" -> role. A value in the role column always wins.
function roleFromFunction_(f) {
  if (/^pbh$/i.test(f)) return "PBH";
  if (/cluster\s*manager/i.test(f)) return "CM";
  return f; // anything else must be a role name (ADMIN, RH, RO, SALE) or the person is refused
}
// Gmail ignores dots and anything after "+" in the name part, and capitals everywhere.
function emailKey_(e) {
  e = String(e).trim().toLowerCase();
  var m = /^([^@]+)@(gmail\.com|googlemail\.com)$/.exec(e);
  return m ? m[1].split("+")[0].replace(/\./g, "") + "@gmail.com" : e;
}

function findUser_(email) {
  var e = emailKey_(email), u = readUsers_().filter(function (x) { return x.key === e; })[0];
  if (!u || !u.active) return { ok: false, error: "no_access" };
  if (ROLES.indexOf(u.role) === -1) return { ok: false, error: "bad_role", role: u.role };
  var out = { ok: true, role: u.role, name: u.name, pbh: null, area: u.area || "" };
  if (ALL_ROLES.indexOf(u.role) !== -1) return out;
  var list = JSON.parse(PropertiesService.getScriptProperties().getProperty("PBH_SHORT") || "[]");
  var want = u.pbh.toLowerCase(), i = -1;
  if (/^\d+$/.test(want)) i = Number(want) - 1;
  else list.forEach(function (s, k) { if (String(s).toLowerCase() === want) i = k; });
  if (!(i >= 0 && i < list.length)) return { ok: false, error: "no_pbh", role: u.role };
  out.pbh = i;
  return out;
}

// Keep this month and last month: everything before the 1st of last month (Bangkok, UTC+7) is deleted.
// Runs once per new month, on the first page open of that month.
function trimLog_(sh) {
  var ym = Utilities.formatDate(new Date(), "Asia/Bangkok", "yyyy-MM"), props = PropertiesService.getScriptProperties();
  if (props.getProperty("LOG_MONTH") === ym) return;
  props.setProperty("LOG_MONTH", ym);
  if (sh.getLastRow() < 2) return;
  var y = Number(ym.slice(0, 4)), m = Number(ym.slice(5, 7));
  var cut = Date.UTC(y, m - 2, 1) - 7 * 3600e3, t = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues(), old = 0;
  while (old < t.length && new Date(t[old][0]).getTime() < cut) old++;
  if (old) sh.deleteRows(2, old);
}

function log_(email, role, result) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName("Log");
    if (!sh) {
      sh = ss.insertSheet("Log");
      sh.appendRow(["time", "email", "role", "result"]);
    }
    trimLog_(sh);
    sh.appendRow([new Date(), email, role, result]);
  } catch (e) {
    console.error(e); // a log failure never blocks the page
  }
}

// ---------- auth ----------

function requireSecret_(secret) {
  var expected = PropertiesService.getScriptProperties().getProperty("SYNC_SECRET");
  if (!expected) throw new Error("SYNC_SECRET script property is not set");
  if (secret !== expected) throw new Error("forbidden");
}

// Google's tokeninfo answer, cached per token (by hash) until shortly before it expires, at most 10 minutes.
// Junk is refused before calling Google (not a JWT for our client, expired), and Google calls are capped per minute,
// so nobody can burn this script's quota with fake tokens. The signature itself is checked by tokeninfo.
var TOKENINFO_PER_MINUTE = 300;
function verifyIdToken_(idToken) {
  if (!idToken || typeof idToken !== "string" || idToken.length > 4096) return null;
  var parts = idToken.split(".");
  if (parts.length !== 3) return null;
  var clientId0 = PropertiesService.getScriptProperties().getProperty("OAUTH_CLIENT_ID"), pl;
  try {
    var b = parts[1] + "===".slice((parts[1].length + 3) % 4);
    pl = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(b)).getDataAsString());
  } catch (e) {
    return null;
  }
  if (!pl || pl.aud !== clientId0 || !(Number(pl.exp) * 1000 > Date.now()) || ["accounts.google.com", "https://accounts.google.com"].indexOf(pl.iss) === -1) return null;
  var cache = CacheService.getScriptCache();
  var h = "t|" + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, idToken));
  var hit = cache.get(h);
  if (hit) return hit;
  var slot = "q|" + Math.floor(Date.now() / 60000), used = Number(cache.get(slot) || 0);
  if (used >= TOKENINFO_PER_MINUTE) throw new Error("busy");
  cache.put(slot, String(used + 1), 120);
  var resp = UrlFetchApp.fetch("https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(idToken), { muteHttpExceptions: true });
  if (resp.getResponseCode() !== 200) return null;
  var d = JSON.parse(resp.getContentText());
  var clientId = PropertiesService.getScriptProperties().getProperty("OAUTH_CLIENT_ID");
  if (!clientId) throw new Error("OAUTH_CLIENT_ID script property is not set");
  if (d.aud !== clientId || ["accounts.google.com", "https://accounts.google.com"].indexOf(d.iss) === -1 || !d.email || String(d.email_verified) !== "true") return null;
  var left = Number(d.exp) - Math.floor(Date.now() / 1000) - 60;
  if (left <= 0) return null;
  var email = String(d.email).toLowerCase();
  cache.put(h, email, Math.min(600, left));
  return email;
}

// ---------- plumbing ----------

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Only our own error codes go back to the caller; anything else is logged for the owner.
var CALLER_ERROR_RE = /^(forbidden|not_signed_in|no_access|no_pbh|bad_role|bad_rows|bad_action|bad_request|busy|no_data|data_incomplete)/;
function errorResponse_(err) {
  var msg = String((err && err.message) || err);
  // the details of an upload error only go to push.py (it holds the secret); everyone else gets the bare code
  if (/^bad_rows/.test(msg) && pushCaller_) return json_({ ok: false, error: msg });
  if (CALLER_ERROR_RE.test(msg)) return json_({ ok: false, error: msg.split(":")[0] });
  console.error(msg);
  return json_({ ok: false, error: "server_error" });
}
