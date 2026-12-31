/*  Health Track — Apps Script backend (SINGLE USER)
 *
 *  The multi-user login has been removed. Everything reads and writes as
 *  OWNER_UID. Rows in the sheet tagged with any other uid (e.g. old Sarthak
 *  rows) are ignored and left untouched. Rows with a blank uid count as yours.
 *
 *  Script Properties (Project Settings → Script properties):
 *    ANTHROPIC_KEY = your Claude key
 *    APP_TOKEN     = your app token (must match APP_TOKEN in index.html)
 *
 *  SPEED-UP (one-time, in this order):
 *    1) Save, then run installWarmUp() from the editor and approve the prompt.
 *       It refreshes a ready-made copy of your startup data every 10 minutes,
 *       so opening the app doesn't have to read six sheets.
 *    2) Deploy: Manage deployments → pencil → New version → Deploy.
 *
 *  Optional one-off tidy-up: run removeOtherUsers() from the editor to delete
 *  rows belonging to other uids. The app works fine without running it.
 */

var OWNER_UID = "psk31";

// ---- helpers -------------------------------------------------------------
function isMine_(v) {                           // blank or OWNER_UID = yours
  var s = String(v == null ? "" : v).trim();
  return !s || s === OWNER_UID;
}
function apiKey_() {
  var p = PropertiesService.getScriptProperties();
  return p.getProperty("APIKEY_" + OWNER_UID) || p.getProperty("ANTHROPIC_KEY");
}
function tokenOK_(t) {
  return t === PropertiesService.getScriptProperties().getProperty("APP_TOKEN");
}
function fmtDate_(d, tz) {
  return (d instanceof Date) ? Utilities.formatDate(d, tz, "yyyy-MM-dd") : String(d == null ? "" : d);
}
function text_(s) { return ContentService.createTextOutput(s); }
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function jsonp_(cb, obj) {
  var payload = JSON.stringify(obj);
  return ContentService
    .createTextOutput(cb ? cb + "(" + payload + ")" : payload)
    .setMimeType(cb ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
}

// =========================================================================
// Writes are serialised with a lock, and the startup cache is rebuilt after
// each one, so the next app open gets fresh data without touching the sheets.
// The rebuild happens after the app has already moved on (writes are
// fire-and-forget), so it never makes the app wait.
function doPost(e) {
  var data;
  try { data = JSON.parse(e.postData.contents); } catch (err) { data = {}; }

  // Photo detection only touches the short-lived cache — no lock, no rebuild.
  if (data.action === "detectMeal") return handleDetect_(data);

  var lock = LockService.getScriptLock();
  var locked = false;
  try { lock.waitLock(25000); locked = true; } catch (err) { /* proceed anyway */ }
  try {
    var out = handlePost_(data);
    try { refreshBootCache_(); } catch (err) { Logger.log("cache rebuild failed: " + err); }
    return out;
  } finally {
    if (locked) lock.releaseLock();
  }
}

function handlePost_(data) {
  // ---- Meal actions ----
  if (data.action === "finalizeMeal") return handleFinalize_(data);
  if (data.action === "deleteMeal")   return handleDeleteMeal_(data);

  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // ---- Bodyweight upsert (one row per date) ----
  if (data.action === "saveWeight") {
    if (!tokenOK_(data.token)) return text_("bad token");
    var wsh = ss.getSheetByName("Weight") || ss.insertSheet("Weight");
    if (wsh.getLastRow() === 0) wsh.appendRow(["date", "kg", "uid"]);
    var tz = ss.getSpreadsheetTimeZone();
    var date = String(data.date), kg = Number(data.kg), row = -1;
    if (wsh.getLastRow() > 1) {
      var col = wsh.getRange(2, 1, wsh.getLastRow() - 1, 3).getValues();
      for (var i = 0; i < col.length; i++) {
        if (fmtDate_(col[i][0], tz) === date && isMine_(col[i][2])) { row = i + 2; break; }
      }
    }
    if (row > 0) wsh.getRange(row, 2).setValue(kg);
    else wsh.appendRow([date, kg, OWNER_UID]);
    return text_("ok");
  }

  // ---- Daily nutrition targets (calories, protein, added sugar, sat fat) ----
  if (data.action === "saveTargets") {
    if (!tokenOK_(data.token)) return text_("bad token");
    saveTargets_(ss, data.targets || {});
    return text_("ok");
  }

  // ---- Target weight ----
  if (data.action === "saveGoal") {
    if (!tokenOK_(data.token)) return text_("bad token");
    saveGoalForUid_(ss, OWNER_UID, Number(data.kg));
    return text_("ok");
  }

  // ---- Workout log (full replace of your rows; other uids' rows kept) ----
  // App rows arrive as [date, day, exercise, set, weight_kg, reps, warmup, unit, distance_km].
  // uid stays in column G so older rows still line up; warmup ("W") is H, the
  // unit the weight was entered in ("lb", blank = kg) is I, and distance in km
  // (timed cardio only) is J. weight_kg is always kg; timed cardio stores seconds
  // in reps_or_sec.
  if (data.rows) {
    var sheet = ss.getSheetByName("Log") || ss.insertSheet("Log");
    var LOGW = 10;
    var header = ["date", "day", "exercise", "set", "weight_kg", "reps_or_sec", "uid", "warmup", "unit", "distance_km"];
    var all = (sheet.getLastRow() > 0) ? sheet.getDataRange().getValues() : [];
    var kept = [];
    for (var li = 1; li < all.length; li++) {
      if (isMine_(all[li][6])) continue;                       // drop your old rows
      var r = all[li].slice(0, LOGW);
      while (r.length < LOGW) r.push("");
      kept.push(r);
    }
    var mine = data.rows.map(function (r) {
      var row = r.slice(0, 6);
      while (row.length < 6) row.push("");
      row.push(OWNER_UID);
      row.push(r[6] == null ? "" : r[6]);                      // warmup
      row.push(r[7] == null ? "" : r[7]);                      // unit
      row.push(r[8] == null ? "" : r[8]);                      // distance_km
      return row;
    });
    var out = kept.concat(mine);
    sheet.clearContents();
    sheet.getRange(1, 1, 1, LOGW).setValues([header]);
    if (out.length) sheet.getRange(2, 1, out.length, LOGW).setValues(out);
  }

  // ---- Routine definition ----
  if (data.plan) writePlanForUid_(ss, OWNER_UID, data.plan);

  return text_("ok");
}

function handleDeleteMeal_(data) {
  try {
    if (!tokenOK_(data.token)) return text_("bad token");
    var target = String(data.ts).trim();
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Meals");
    var deleted = 0;
    if (sh) {
      var vals = sh.getDataRange().getValues();
      for (var i = vals.length - 1; i >= 1; i--) {             // i >= 1 skips header
        var cell = vals[i][0];
        var cellStr = (cell instanceof Date) ? String(cell.getTime()) : String(cell).trim();
        var tsMatch = (cellStr === target || Number(cell) === Number(target));
        if (tsMatch && isMine_(vals[i][7])) { sh.deleteRow(i + 1); deleted++; }   // col H
      }
    }
    return json_({ ok: true, deleted: deleted });
  } catch (err) {
    Logger.log("deleteMeal failed: " + err);
    return json_({ ok: false, error: String(err) });
  }
}

// =========================================================================
function doGet(e) {
  var p = (e && e.parameter) ? e.parameter : {};
  var action = p.action || "";
  var cb = p.callback || "";

  // Everything the app needs on startup, in one round trip. Served from the
  // ready-made cache when possible (no sheet reads at all).
  if (action === "boot") {
    var cached = getBootCache_();
    if (cached) return jsonp_(cb, cached);
    return jsonp_(cb, refreshBootCache_());
  }
  if (action === "getPending")   return jsonp_(cb, { items: readPending_(p.ts) });

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (action === "getMeals")     { var md = readMealsAndDaily_(ss); return jsonp_(cb, { meals: md.meals, daily: md.daily, mealsFrom: md.mealsFrom }); }
  if (action === "getMealsDay")  { var dd = String(p.date || "").slice(0, 10); return jsonp_(cb, { date: dd, meals: readMealsForDate_(ss, dd) }); }
  if (action === "getWeights")   return jsonp_(cb, { weights: readWeights_(ss) });
  if (action === "getGoal")      return jsonp_(cb, { goal: goalForUid_(ss, OWNER_UID) });
  if (action === "getExercises") return jsonp_(cb, { exercises: readExercises_(ss) });

  // Default: log + plan
  return jsonp_(cb, { rows: readLog_(ss), plan: readPlanForUid_(ss, OWNER_UID) });
}

// ===================== STARTUP CACHE =====================================
// The startup payload is gzipped + base64'd into the script cache (max ~100KB
// per entry). If it ever grows too big, caching is skipped and boot simply
// reads the sheets as before — slower, but never wrong.
var BOOT_KEY = "boot_v1";

function buildBoot_(ss) {
  var md = readMealsAndDaily_(ss);
  return {
    boot: true,
    rows: readLog_(ss),
    plan: readPlanForUid_(ss, OWNER_UID),
    meals: md.meals,
    daily: md.daily,
    mealsFrom: md.mealsFrom,
    weights: readWeights_(ss),
    goal: goalForUid_(ss, OWNER_UID),
    exercises: readExercises_(ss),
    targets: readTargets_(ss)
  };
}
function putBootCache_(obj) {
  var cache = CacheService.getScriptCache();
  try {
    var gz = Utilities.gzip(Utilities.newBlob(JSON.stringify(obj), "application/json"));
    var s = Utilities.base64Encode(gz.getBytes());
    if (s.length < 95000) cache.put(BOOT_KEY, s, 21600);   // 6h max; refreshed every 10 min
    else cache.remove(BOOT_KEY);
  } catch (err) {
    Logger.log("boot cache put failed: " + err);
    try { cache.remove(BOOT_KEY); } catch (e2) {}
  }
}
function getBootCache_() {
  try {
    var s = CacheService.getScriptCache().get(BOOT_KEY);
    if (!s) return null;
    var blob = Utilities.newBlob(Utilities.base64Decode(s), "application/x-gzip");
    return JSON.parse(Utilities.ungzip(blob).getDataAsString());
  } catch (err) {
    return null;
  }
}
function refreshBootCache_() {
  var obj = buildBoot_(SpreadsheetApp.getActiveSpreadsheet());
  putBootCache_(obj);
  return obj;
}

// Runs every 10 minutes (see installWarmUp). Keeps the cache fresh — this also
// picks up anything you edit by hand directly in the sheet.
function warmUp() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;               // a write is mid-flight; it rebuilds anyway
  try { refreshBootCache_(); } finally { lock.releaseLock(); }
}

// Run ONCE from the editor. Safe to re-run — it replaces any existing one.
function installWarmUp() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "warmUp") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("warmUp").timeBased().everyMinutes(10).create();
  warmUp();
  var hit = getBootCache_();
  Logger.log("Warm-up installed (every 10 min). Cache " + (hit ? "is ready." : "was skipped — data too large; boot will read the sheets."));
}

// ===================== READERS ===========================================
function readLog_(ss) {
  var rows = [["date", "day", "exercise", "set", "weight_kg", "reps_or_sec", "warmup", "unit", "distance_km"]];
  var log = ss.getSheetByName("Log");
  if (!log || log.getLastRow() < 2) return rows;
  var lv = log.getDataRange().getValues();
  var tz = ss.getSpreadsheetTimeZone();
  var cell = function (v) { return v == null ? "" : v; };
  for (var i = 1; i < lv.length; i++) {
    if (!isMine_(lv[i][6])) continue;
    rows.push([fmtDate_(lv[i][0], tz), lv[i][1], lv[i][2], lv[i][3], lv[i][4], lv[i][5],
               cell(lv[i][7]), cell(lv[i][8]), cell(lv[i][9])]);
  }
  return rows;
}

function readWeights_(ss) {
  var sh = ss.getSheetByName("Weight");
  if (!sh || sh.getLastRow() < 2) return [];
  var tz = ss.getSpreadsheetTimeZone();
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues()
    .filter(function (r) { return isMine_(r[2]); })
    .map(function (r) { return [fmtDate_(r[0], tz), Number(r[1])]; })
    .filter(function (r) { return r[0] && !isNaN(r[1]); });
}

// Columns: Name | Type (kg, bw, sec or time) | Sets | Rep Low | Rep High | Notes | Focus | Distance (km, m or blank)
// For "time" exercises Rep Low / Rep High are minutes.
function readExercises_(ss) {                    // shared exercise library
  var esh = ss.getSheetByName("Exercises");
  if (!esh || esh.getLastRow() < 2) return [];
  return esh.getRange(2, 1, esh.getLastRow() - 1, 8).getValues().map(function (r) {
    var dist = String(r[7] == null ? "" : r[7]).trim().toLowerCase();
    return {
      name: String(r[0] == null ? "" : r[0]).trim(),
      type: String(r[1] == null ? "kg" : r[1]).trim().toLowerCase() || "kg",
      sets: Number(r[2]) || 3,
      lo: Number(r[3]) || 8,
      hi: Number(r[4]) || 12,
      note: String(r[5] == null ? "" : r[5]),
      muscle: String(r[6] == null ? "" : r[6]).trim(),
      dist: (dist === "km" || dist === "m") ? dist : ""
    };
  }).filter(function (x) { return x.name; });
}

function readMeals_(ss) { return readMealsAndDaily_(ss).meals; }

// One pass over the Meals tab:
//   meals:     every meal dated within the last MEAL_WINDOW_DAYS days, in full. The window
//              is complete, so the app can total those days itself (edits show at once).
//   mealsFrom: the first date of that window ("yyyy-MM-dd").
//   daily:     per-day totals for ALL history, so the Nutrition screen can show any week:
//              [date, kcal, protein, addedSugar|"", satFat|""]  ("" = no meal that day had that figure)
// Meals on days older than the window load on demand via ?action=getMealsDay&date=.
var MEAL_WINDOW_DAYS = 21;

// [ts, date, label, kcal, protein, itemsJson (col I), added sugar g (col J), sat fat g (col K)]
// J and K are blank on meals logged before they were tracked
function mealRow_(v, date) {
  return [v[0], date, v[2], v[3], v[4],
          String(v[8] == null ? "" : v[8]),
          v[9] == null ? "" : v[9], v[10] == null ? "" : v[10]];
}
function mealCutoff_(tz) {
  return Utilities.formatDate(new Date(Date.now() - (MEAL_WINDOW_DAYS - 1) * 86400000), tz, "yyyy-MM-dd");
}

function readMealsAndDaily_(ss) {
  var tz = ss.getSpreadsheetTimeZone();
  var cutoff = mealCutoff_(tz);
  var sh = ss.getSheetByName("Meals");
  if (!sh || sh.getLastRow() < 2) return { meals: [], daily: [], mealsFrom: cutoff };
  var vals = sh.getDataRange().getValues();
  var mine = [], days = {}, order = [];
  var has = function (v) { return v !== "" && v != null && !isNaN(Number(v)); };
  for (var i = 1; i < vals.length; i++) {
    if (!isMine_(vals[i][7])) continue;                        // col H
    var date = fmtDate_(vals[i][1], tz);
    if (!date) continue;
    if (date >= cutoff) mine.push(mealRow_(vals[i], date));
    if (!days[date]) { days[date] = { k: 0, p: 0, s: 0, f: 0, hs: false, hf: false }; order.push(date); }
    var d = days[date];
    d.k += Number(vals[i][3]) || 0;
    d.p += Number(vals[i][4]) || 0;
    if (has(vals[i][9]))  { d.s += Number(vals[i][9]);  d.hs = true; }
    if (has(vals[i][10])) { d.f += Number(vals[i][10]); d.hf = true; }
  }
  order.sort();
  var daily = order.map(function (dt) {
    var d = days[dt];
    return [dt, Math.round(d.k), Math.round(d.p),
            d.hs ? Math.round(d.s * 10) / 10 : "", d.hf ? Math.round(d.f * 10) / 10 : ""];
  });
  return { meals: mine, daily: daily, mealsFrom: cutoff };
}

// Every meal on one date (for days older than the window above)
function readMealsForDate_(ss, date) {
  var sh = ss.getSheetByName("Meals");
  if (!date || !sh || sh.getLastRow() < 2) return [];
  var tz = ss.getSpreadsheetTimeZone();
  var vals = sh.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < vals.length; i++) {
    if (!isMine_(vals[i][7])) continue;
    var d = fmtDate_(vals[i][1], tz);
    if (d === date) out.push(mealRow_(vals[i], d));
  }
  return out;
}

// ===================== NUTRITION TARGETS =================================
// Stored in a "Targets" tab as  key | value  rows (kcal, protein, sugar, satfat).
var TARGET_KEYS = ["kcal", "protein", "sugar", "satfat"];
function readTargets_(ss) {
  var sh = ss.getSheetByName("Targets");
  var out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    var k = String(r[0] == null ? "" : r[0]).trim(), v = Number(r[1]);
    if (TARGET_KEYS.indexOf(k) >= 0 && v > 0) out[k] = v;
  });
  return out;
}
function saveTargets_(ss, t) {
  var cur = readTargets_(ss);
  TARGET_KEYS.forEach(function (k) { var v = Number(t[k]); if (v > 0) cur[k] = Math.round(v * 10) / 10; });
  var sh = ss.getSheetByName("Targets") || ss.insertSheet("Targets");
  sh.clearContents();
  sh.getRange(1, 1, 1, 2).setValues([["key", "value"]]);
  var rows = TARGET_KEYS.filter(function (k) { return cur[k] != null; }).map(function (k) { return [k, cur[k]]; });
  if (rows.length) sh.getRange(2, 1, rows.length, 2).setValues(rows);
}

// ===================== PLAN (stored as uid | plan rows) ==================
function planState_(psheet) {
  if (!psheet || psheet.getLastRow() < 1) return { legacy: null, rows: [] };
  var a1 = String(psheet.getRange(1, 1).getValue() == null ? "" : psheet.getRange(1, 1).getValue()).trim();
  if (a1.charAt(0) === "{") return { legacy: a1, rows: [] };   // old single-cell format
  var rows = [];
  var vals = psheet.getRange(1, 1, psheet.getLastRow(), 2).getValues();
  for (var i = 0; i < vals.length; i++) {
    var u = String(vals[i][0] == null ? "" : vals[i][0]).trim();
    if (!u || u.toLowerCase() === "uid") continue;
    rows.push([u, String(vals[i][1] == null ? "" : vals[i][1])]);
  }
  return { legacy: null, rows: rows };
}
function readPlanForUid_(ss, uid) {
  var psheet = ss.getSheetByName("Plan");
  if (!psheet) return "";
  var st = planState_(psheet);
  if (st.legacy != null) return (uid === OWNER_UID) ? st.legacy : "";
  for (var i = 0; i < st.rows.length; i++) if (st.rows[i][0] === uid) return st.rows[i][1];
  return "";
}
function writePlanForUid_(ss, uid, planJson) {
  var psheet = ss.getSheetByName("Plan") || ss.insertSheet("Plan");
  var st = planState_(psheet);
  var map = {}, order = [];
  if (st.legacy != null) { map[OWNER_UID] = st.legacy; order.push(OWNER_UID); }
  else st.rows.forEach(function (r) { if (!(r[0] in map)) order.push(r[0]); map[r[0]] = r[1]; });
  if (!(uid in map)) order.push(uid);
  map[uid] = planJson;
  psheet.clearContents();
  psheet.getRange(1, 1, 1, 2).setValues([["uid", "plan"]]);
  var out = order.map(function (u) { return [u, map[u]]; });
  if (out.length) psheet.getRange(2, 1, out.length, 2).setValues(out);
}

// ===================== GOAL (stored as uid | kg rows) ====================
function goalState_(gsh) {
  if (!gsh || gsh.getLastRow() < 1) return { legacy: null, rows: [] };
  var a1 = gsh.getRange(1, 1).getValue();
  var b1 = gsh.getRange(1, 2).getValue();
  var a1n = Number(a1);
  var isLegacy = (b1 === "" || b1 == null) && a1 !== "" && a1 != null &&
                 !isNaN(a1n) && String(a1).trim().charAt(0) !== "u";
  if (isLegacy) return { legacy: a1n, rows: [] };
  var rows = [];
  var vals = gsh.getRange(1, 1, gsh.getLastRow(), 2).getValues();
  for (var i = 0; i < vals.length; i++) {
    var u = String(vals[i][0] == null ? "" : vals[i][0]).trim();
    if (!u || u.toLowerCase() === "uid") continue;
    rows.push([u, Number(vals[i][1])]);
  }
  return { legacy: null, rows: rows };
}
function goalForUid_(ss, uid) {
  var gsh = ss.getSheetByName("Goal");
  if (!gsh) return "";
  var st = goalState_(gsh);
  if (st.legacy != null) return (uid === OWNER_UID) ? st.legacy : "";
  for (var i = 0; i < st.rows.length; i++) if (st.rows[i][0] === uid) return st.rows[i][1];
  return "";
}
function saveGoalForUid_(ss, uid, kg) {
  var gsh = ss.getSheetByName("Goal") || ss.insertSheet("Goal");
  var st = goalState_(gsh);
  var map = {}, order = [];
  if (st.legacy != null) { map[OWNER_UID] = st.legacy; order.push(OWNER_UID); }
  else st.rows.forEach(function (r) { if (!(r[0] in map)) order.push(r[0]); map[r[0]] = r[1]; });
  if (!(uid in map)) order.push(uid);
  map[uid] = Number(kg);
  gsh.clearContents();
  gsh.getRange(1, 1, 1, 2).setValues([["uid", "kg"]]);
  var out = order.map(function (u) { return [u, map[u]]; });
  if (out.length) gsh.getRange(2, 1, out.length, 2).setValues(out);
}

// ===================== MEALS =============================================
// Models are tried in order; if one fails (outage, retired name), the next is used.
// Both photo detection and calorie estimates use Opus 5.5, falling back to
// Sonnet 5.5, then Haiku 5.5.
var MODELS_ESTIMATE = ["claude-opus-5-5", "claude-sonnet-5-5", "claude-haiku-5-5"];
var MODELS_DETECT   = ["claude-opus-5-5", "claude-sonnet-5-5", "claude-haiku-5-5"];

function callClaude_(content, maxTokens, models) {
  var key = apiKey_();
  if (!key) throw new Error("No ANTHROPIC_KEY set");
  models = models || MODELS_DETECT;
  var lastErr = null;
  for (var m = 0; m < models.length; m++) {
    try {
      var resp = UrlFetchApp.fetch("https://api.anthropic.com/v1/messages", {
        method: "post", contentType: "application/json", muteHttpExceptions: true,
        headers: { "x-api-key": key, "anthropic-version": "2023-06-01" },
        payload: JSON.stringify({
          model: models[m], max_tokens: maxTokens,
          messages: [{ role: "user", content: content }]
        })
      });
      if (resp.getResponseCode() !== 200) {
        throw new Error(models[m] + " API " + resp.getResponseCode() + ": " + resp.getContentText().slice(0, 300));
      }
      var data = JSON.parse(resp.getContentText());
      var text = (data.content || []).filter(function (b) { return b.type === "text"; })
        .map(function (b) { return b.text; }).join("").trim();
      if (!text) throw new Error(models[m] + " empty response");
      return { parsed: parseJsonLoose_(text), raw: text, model: models[m] };
    } catch (err) {
      lastErr = err;
      Logger.log("Claude call failed: " + err);
    }
  }
  throw lastErr;
}
function parseJsonLoose_(text) {                  // tolerate stray prose/markdown around the JSON
  var t = text.replace(/```json|```/g, "").trim();
  var a = t.indexOf("{"), z = t.lastIndexOf("}");
  if (a >= 0 && z > a) t = t.slice(a, z + 1);
  return JSON.parse(t);
}

function handleDetect_(b) {
  if (!tokenOK_(b.token)) return text_("bad token");
  var items;
  try {
    var prompt = "Identify the distinct foods and drinks in this meal photo. For each, give a short name and your " +
      "best estimate of the amount the person is eating: grams (g) for food, millilitres (ml) for drinks. " +
      "Always use g or ml, never cups, slices or pieces. Judge portion size from the plate, cutlery, hands " +
      "and packaging. List sauces, dressings and visible oil as their own items. " +
      "Reply with ONE JSON object and nothing else: {\"items\":[{\"name\":\"...\",\"qty\":number,\"unit\":\"g\"}]}. No markdown, no prose.";
    items = callClaude_([
      { type: "image", source: { type: "base64", media_type: "image/jpeg", data: b.image } },
      { type: "text", text: prompt }
    ], 500, MODELS_DETECT).parsed.items || [];
  } catch (err) {
    Logger.log("detect failed: " + err);
    items = [{ name: "couldn't read photo", qty: 1, unit: "" }];
  }
  CacheService.getScriptCache().put("pend_" + b.ts, JSON.stringify(items), 600);
  return text_("ok");
}

var OIL_TEXT_ = {
  none:   "No added oil, butter or sauce beyond anything already listed as an item.",
  little: "Cooked with a little oil or butter (about 1 teaspoon per serving). Add it as its own item.",
  lot:    "Cooked with a lot of oil or butter (fried, or a curry/stir-fry with visible oil). Add it as its own item with a realistic amount.",
  unsure: "Cooking method unknown. Assume typical home or takeaway cooking for these dishes and add any likely oil or butter as its own item."
};

// Is this meal already in the sheet? The app re-sends a meal it couldn't confirm,
// so the same ts must never be added twice.
function mealExists_(ts) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Meals");
  if (!sh || sh.getLastRow() < 2) return false;
  var col = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = col.length - 1; i >= 0; i--) {
    var c = col[i][0];
    if ((c instanceof Date ? c.getTime() : Number(c)) === Number(ts)) return true;
  }
  return false;
}

// b.known = { label, kcal, protein, sugar, satfat, items }: a meal logged again.
// Its figures are saved as they are, with no Claude call.
function handleFinalize_(b) {
  if (!tokenOK_(b.token)) return text_("bad token");
  if (mealExists_(b.ts)) return text_("ok");
  var list = (b.items || []).map(function (it) {
    return "- " + it.qty + " " + (it.unit || "") + " " + it.name;
  }).join("\n");
  var oil = OIL_TEXT_[b.oil] || OIL_TEXT_.unsure;
  var est, items = [], kcal = "", protein = "", sugar = "", satfat = "", label = "couldn't estimate";
  var known = (b.known && Number(b.known.kcal) > 0) ? b.known : null;
  if (known) {
    var fig = function (v) { return (v === "" || v == null || isNaN(Number(v))) ? "" : Number(v); };
    items = Array.isArray(known.items) ? known.items : [];
    kcal = fig(known.kcal); protein = fig(known.protein); sugar = fig(known.sugar); satfat = fig(known.satfat);
    label = String(known.label || "meal");
    est = { raw: "logged again, no new estimate", model: "none" };
  } else try {
    var prompt = "You are a careful nutrition estimator. Estimate calories, protein, added sugar and saturated fat for each item in this meal.\n" +
      "Items:\n" + list + "\n\nRules:\n" +
      "- Amounts in g or ml are measured: use them exactly as given.\n" +
      "- For any other unit (slices, cups, pieces, servings), convert to grams using a typical size and report those grams.\n" +
      "- Use standard reference values (e.g. USDA) for the food as eaten (cooked weight for cooked foods).\n" +
      "- Added sugar means sugars and syrups added during processing or preparation: table sugar, honey, syrups, " +
      "sweetened drinks, sauces, dressings, sweets and baked goods. Do NOT count sugars naturally present in whole fruit, " +
      "vegetables or plain milk/yoghurt. Use 0 when there is none.\n" +
      "- Saturated fat: grams of saturated fat in the item as eaten, including any oil, butter, ghee or coconut used " +
      "in cooking (butter, ghee, coconut oil/milk, cheese, cream and fatty meat are high; most plant oils are low).\n" +
      "- Cooking: " + oil + "\n" +
      (b.note ? "- Notes from the person: " + b.note + "\n" : "") +
      "\nReply with ONE JSON object and nothing else: " +
      "{\"label\":\"short meal name\",\"items\":[{\"name\":\"...\",\"grams\":number,\"kcal\":integer,\"protein_g\":number,\"added_sugar_g\":number,\"sat_fat_g\":number}]}";
    est = callClaude_(prompt, 1200, MODELS_ESTIMATE);
    items = (est.parsed.items || []).map(function (it) {
      return { name: String(it.name || ""), grams: Math.round(Number(it.grams) || 0),
               kcal: Math.round(Number(it.kcal) || 0), protein_g: Math.round((Number(it.protein_g) || 0) * 10) / 10,
               added_sugar_g: Math.round((Number(it.added_sugar_g) || 0) * 10) / 10,
               sat_fat_g: Math.round((Number(it.sat_fat_g) || 0) * 10) / 10 };
    });
    if (items.length) {                           // totals always = sum of the lines shown
      kcal = items.reduce(function (a, it) { return a + it.kcal; }, 0);
      protein = Math.round(items.reduce(function (a, it) { return a + it.protein_g; }, 0));
      sugar = Math.round(items.reduce(function (a, it) { return a + it.added_sugar_g; }, 0) * 10) / 10;
      satfat = Math.round(items.reduce(function (a, it) { return a + it.sat_fat_g; }, 0) * 10) / 10;
    } else {
      kcal = Math.round(Number(est.parsed.kcal) || 0);
      protein = Math.round(Number(est.parsed.protein_g) || 0);
      sugar = Math.round((Number(est.parsed.added_sugar_g) || 0) * 10) / 10;
      satfat = Math.round((Number(est.parsed.sat_fat_g) || 0) * 10) / 10;
    }
    label = est.parsed.label || "meal";
  } catch (err) {
    Logger.log("finalize failed: " + err);
    est = { raw: String(err), model: "none" };
  }

  if (mealExists_(b.ts)) return text_("ok");      // a second copy landed while Claude was thinking
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName("Meals");
  if (!sh) { sh = ss.insertSheet("Meals"); sh.appendRow(["timestamp", "date", "label", "kcal", "protein_g", "photo_url", "raw", "uid", "items", "added_sugar_g", "sat_fat_g"]); }
  if (String(sh.getRange(1, 9).getValue() || "") === "") sh.getRange(1, 9).setValue("items");
  if (String(sh.getRange(1, 10).getValue() || "") === "") sh.getRange(1, 10).setValue("added_sugar_g");
  if (String(sh.getRange(1, 11).getValue() || "") === "") sh.getRange(1, 11).setValue("sat_fat_g");

  // Editing an existing meal: replace it — but only once the new estimate worked
  if (b.replaceTs && items.length) {
    var target = String(b.replaceTs);
    var vals = sh.getDataRange().getValues();
    for (var i = vals.length - 1; i >= 1; i--) {
      var c = vals[i][0];
      var cs = (c instanceof Date) ? String(c.getTime()) : String(c).trim();
      if ((cs === target || Number(c) === Number(target)) && isMine_(vals[i][7])) sh.deleteRow(i + 1);
    }
  }

  // Note for the sheet: no leading "-" (Sheets would read that as a formula and show #ERROR!)
  var note = (b.items || []).map(function (it) { return it.qty + " " + (it.unit || "") + " " + it.name; }).join("; ");
  sh.appendRow([b.ts, b.date, label, kcal, protein, "",
                note + " | " + (est.model || "") + " | " + est.raw,
                OWNER_UID, items.length ? JSON.stringify(items) : "", sugar, satfat]);
  CacheService.getScriptCache().remove("pend_" + b.ts);
  return text_("ok");
}

function readPending_(ts) {
  var v = CacheService.getScriptCache().get("pend_" + ts);
  return v ? JSON.parse(v) : null;
}

// ===================== OPTIONAL ONE-OFF CLEANUP ==========================
// Run from the editor to delete rows that belong to any uid other than yours.
// Not required — the app already ignores those rows.
function removeOtherUsers() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var report = [];
  [["Log", 6], ["Meals", 7], ["Weight", 2]].forEach(function (t) {   // [tab, uid column index]
    var sh = ss.getSheetByName(t[0]);
    if (!sh || sh.getLastRow() < 2) return;
    var vals = sh.getDataRange().getValues();
    var head = vals[0];
    var keep = vals.slice(1).filter(function (r) { return isMine_(r[t[1]]); });
    var removed = vals.length - 1 - keep.length;
    if (!removed) return;
    sh.clearContents();
    sh.getRange(1, 1, 1, head.length).setValues([head]);
    if (keep.length) sh.getRange(2, 1, keep.length, head.length).setValues(keep);
    report.push(t[0] + ": removed " + removed + " row(s)");
  });

  var psh = ss.getSheetByName("Plan");
  if (psh && planState_(psh).legacy == null) {
    var plan = readPlanForUid_(ss, OWNER_UID);
    psh.clearContents();
    psh.getRange(1, 1, 1, 2).setValues([["uid", "plan"]]);
    if (plan) psh.getRange(2, 1, 1, 2).setValues([[OWNER_UID, plan]]);
    report.push("Plan: kept only yours");
  }

  var gsh = ss.getSheetByName("Goal");
  if (gsh && goalState_(gsh).legacy == null) {
    var g = goalForUid_(ss, OWNER_UID);
    gsh.clearContents();
    gsh.getRange(1, 1, 1, 2).setValues([["uid", "kg"]]);
    if (g !== "" && g != null) gsh.getRange(2, 1, 1, 2).setValues([[OWNER_UID, g]]);
    report.push("Goal: kept only yours");
  }

  Logger.log(report.length ? report.join("\n") : "Nothing to remove.");
}

// ---- diagnostics ---------------------------------------------------------
function testClaudeKey() {
  var key = apiKey_();
  Logger.log("Key present: " + (key ? "yes, length " + key.length : "NO — missing!"));
  [["Calorie estimates", MODELS_ESTIMATE], ["Photo detection", MODELS_DETECT]].forEach(function (t) {
    try {
      var r = callClaude_("Reply with ONE JSON object and nothing else: {\"ok\":true}", 50, t[1]);
      Logger.log(t[0] + ": OK using " + r.model + (r.model === t[1][0] ? "" : " (fell back — " + t[1][0] + " failed)"));
    } catch (err) {
      Logger.log(t[0] + ": FAILED — " + err);
    }
  });
}