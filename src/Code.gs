/**
 * 出席ノート — Google Apps Script 版
 *
 * データは、使う人本人の Google ドライブにある
 * スプレッドシート「出席ノート データ」に保存されます。
 * 初めて開いたときに自動で作られます。
 */

const TABLES = {
  courses: ["id", "name", "room", "teacher", "total", "slots", "color", "createdAt"],
  records: ["id", "courseId", "date", "status", "at", "note"],
  settings: ["key", "value"],
};
const SS_NAME = "出席ノート データ";
const PROP_KEY = "ATTENDANCE_SSID";

/** Web アプリを開いたときに画面を返す */
function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("出席ノート")
    .addMetaTag("viewport", "width=device-width, initial-scale=1, viewport-fit=cover");
}

/* ---------- スプレッドシート ---------- */

function ss_() {
  const props = PropertiesService.getUserProperties();
  const id = props.getProperty(PROP_KEY);
  if (id) {
    try {
      return SpreadsheetApp.openById(id);
    } catch (e) {
      // 削除された・ゴミ箱に入れたなど。新しく作り直す。
    }
  }
  const ss = SpreadsheetApp.create(SS_NAME);
  Object.keys(TABLES).forEach((name, i) => {
    const sh = i === 0 ? ss.getSheets()[0].setName(name) : ss.insertSheet(name);
    const head = TABLES[name];
    sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat("@");
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold");
    sh.setFrozenRows(1);
  });
  props.setProperty(PROP_KEY, ss.getId());
  return ss;
}

function sheet_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, TABLES[name].length).setValues([TABLES[name]]).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}

function cell_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd");
  return v == null ? "" : String(v);
}

function enc_(v) {
  if (v == null) return "";
  if (typeof v === "object") return JSON.stringify(v);
  return String(v);
}

function json_(s, fallback) {
  try {
    return s === "" ? fallback : JSON.parse(s);
  } catch (e) {
    return fallback;
  }
}

function readRows_(ss, name) {
  const values = sheet_(ss, name).getDataRange().getValues();
  const head = TABLES[name];
  return values
    .slice(1)
    .filter((r) => cell_(r[0]) !== "")
    .map((r) => {
      const o = {};
      head.forEach((h, i) => (o[h] = cell_(r[i])));
      return o;
    });
}

function writeRows_(ss, name, rows) {
  const sh = sheet_(ss, name);
  const head = TABLES[name];
  const out = [head].concat(rows.map((r) => head.map((_, i) => (r[i] == null ? "" : r[i]))));
  sh.clearContents();
  sh.getRange(1, 1, out.length, head.length).setNumberFormat("@").setValues(out);
  sh.getRange(1, 1, 1, head.length).setFontWeight("bold");
}

function toRow_(name, obj) {
  return TABLES[name].map((h) => enc_(obj[h]));
}

/* ---------- 画面から呼ばれる関数 ---------- */

/** 全データを読む */
function getAll() {
  const ss = ss_();
  const courses = readRows_(ss, "courses").map((c) => ({
    id: c.id,
    name: c.name,
    room: c.room,
    teacher: c.teacher,
    total: Number(c.total) || 15,
    slots: json_(c.slots, []),
    color: Number(c.color) || 0,
    createdAt: c.createdAt,
  }));
  const records = readRows_(ss, "records");
  const settings = {};
  readRows_(ss, "settings").forEach((r) => (settings[r.key] = json_(r.value, r.value)));
  return { courses: courses, records: records, settings: settings, sheetUrl: ss.getUrl() };
}

/**
 * まとめて保存する。
 * ops: [{ t: "courses" | "records", op: "put", obj } | { t, op: "delete", id } | { t: "settings", op: "put", obj }]
 */
function applyOps(ops) {
  if (!Array.isArray(ops) || !ops.length) return { ok: true };
  const lock = LockService.getUserLock();
  lock.waitLock(20000);
  try {
    const ss = ss_();
    ["courses", "records"].forEach((t) => {
      const mine = ops.filter((o) => o.t === t);
      if (!mine.length) return;
      const values = sheet_(ss, t).getDataRange().getValues().slice(1).map((r) => r.map(cell_));
      const rows = values.filter((r) => r[0] !== "");
      const index = {};
      rows.forEach((r, i) => (index[r[0]] = i));
      mine.forEach((o) => {
        if (o.op === "delete") {
          const i = index[String(o.id)];
          if (i != null) {
            rows[i] = null;
            delete index[String(o.id)];
          }
        } else if (o.op === "put" && o.obj && o.obj.id) {
          const row = toRow_(t, o.obj);
          const i = index[String(o.obj.id)];
          if (i != null && rows[i]) rows[i] = row;
          else {
            rows.push(row);
            index[String(o.obj.id)] = rows.length - 1;
          }
        }
      });
      writeRows_(ss, t, rows.filter(Boolean));
    });
    const settingOps = ops.filter((o) => o.t === "settings" && o.op === "put" && o.obj);
    if (settingOps.length) {
      const s = settingOps[settingOps.length - 1].obj;
      writeRows_(ss, "settings", Object.keys(s).map((k) => [k, JSON.stringify(s[k])]));
    }
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/**
 * バックアップ（JSON）から全部読み込む。今あるデータは置き換わる。
 * data: { courses: [], records: [], settings: {} }
 */
function importAll(data) {
  if (!data || !Array.isArray(data.courses) || !Array.isArray(data.records)) {
    throw new Error("ファイルの形式が違います");
  }
  const lock = LockService.getUserLock();
  lock.waitLock(20000);
  try {
    const ss = ss_();
    writeRows_(ss, "courses", data.courses.filter((c) => c && c.id).map((c) => toRow_("courses", c)));
    writeRows_(ss, "records", data.records.filter((r) => r && r.id).map((r) => toRow_("records", r)));
    const s = data.settings || {};
    writeRows_(ss, "settings", Object.keys(s).map((k) => [k, JSON.stringify(s[k])]));
    return { courses: data.courses.length, records: data.records.length };
  } finally {
    lock.releaseLock();
  }
}
