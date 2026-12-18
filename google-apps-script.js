const KEY = "غيّر-الباسورد-هنا";

function sheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName("Orders") || ss.insertSheet("Orders");
  if (s.getLastRow() === 0) s.appendRow(["id", "date", "customer", "phone", "city", "items", "total", "status"]);
  return s;
}
function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function safe(v) {
  v = String(v || "").slice(0, 200);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
function doGet(e) {
  if (e.parameter.key !== KEY) return out({ error: "forbidden" });
  const v = sheet().getDataRange().getValues().slice(1);
  return out({ orders: v.map(r => ({
    id: r[0],
    d: r[1] instanceof Date ? Utilities.formatDate(r[1], "Africa/Cairo", "yyyy-MM-dd") : r[1],
    cu: r[2], ph: String(r[3]), ct: r[4], it: JSON.parse(r[5] || "[]"), tot: r[6], st: r[7]
  })) });
}
function doPost(e) {
  const b = JSON.parse(e.postData.contents), s = sheet();
  if (b.action === "order") {
    const o = b.order, it = (o.it || []).slice(0, 30).map(x => ({ n: safe(x.n), c: safe(x.c), p: +x.p || 0, q: +x.q || 1 }));
    const tot = it.reduce((a, x) => a + x.p * x.q, 0);
    s.appendRow([1000 + s.getLastRow(), Utilities.formatDate(new Date(), "Africa/Cairo", "yyyy-MM-dd"),
      safe(o.cu), safe(o.ph), safe(o.ct), JSON.stringify(it), tot, "New"]);
    return out({ ok: true });
  }
  if (b.key !== KEY) return out({ error: "forbidden" });
  if (b.action === "status" && s.getLastRow() > 1) {
    const ids = s.getRange(2, 1, s.getLastRow() - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) if (ids[i][0] == b.id) s.getRange(i + 2, 8).setValue(b.st);
    return out({ ok: true });
  }
  return out({ error: "bad request" });
}
