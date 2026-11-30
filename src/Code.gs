// 出席ノート：データは自分の Google ドライブの「出席ノート データ」に保存する。
const HEAD = {
  courses: ["id", "name", "room", "teacher", "total", "slots", "color"],
  records: ["id", "courseId", "date", "status", "at", "note"],
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("出席ノート")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function book_() {
  const props = PropertiesService.getUserProperties();
  const id = props.getProperty("SSID");
  if (id) try { return SpreadsheetApp.openById(id); } catch (e) {}
  const ss = SpreadsheetApp.create("出席ノート データ");
  ss.getSheets()[0].setName("courses");
  props.setProperty("SSID", ss.getId());
  return ss;
}

function sheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function load() {
  const ss = book_();
  const out = { url: ss.getUrl() };
  for (const [name, head] of Object.entries(HEAD)) {
    out[name] = sheet_(ss, name).getDataRange().getDisplayValues().slice(1)
      .filter((r) => r[0])
      .map((r) => Object.fromEntries(head.map((h, i) => [h, r[i]])));
  }
  out.courses.forEach((c) => {
    c.total = Number(c.total) || 15;
    c.color = Number(c.color) || 0;
    c.slots = JSON.parse(c.slots || "[]");
  });
  const s = sheet_(ss, "settings").getRange("A1").getDisplayValue();
  out.settings = s ? JSON.parse(s) : {};
  return out;
}

function save(state) {
  const lock = LockService.getUserLock();
  lock.waitLock(20000);
  try {
    const ss = book_();
    for (const [name, head] of Object.entries(HEAD)) {
      const rows = [head].concat(state[name].map((o) =>
        head.map((h) => (typeof o[h] === "object" ? JSON.stringify(o[h]) : String(o[h] ?? "")))));
      const sh = sheet_(ss, name);
      sh.clearContents();
      sh.getRange(1, 1, rows.length, head.length).setNumberFormat("@").setValues(rows);
    }
    sheet_(ss, "settings").getRange("A1").setNumberFormat("@").setValue(JSON.stringify(state.settings));
  } finally {
    lock.releaseLock();
  }
}
