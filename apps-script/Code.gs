/**
 * Kòb mwen: Google Sheet back end (free, runs in your own Google account).
 * 1. Open the Kòb mwen Google Sheet, then Extensions > Apps Script, and paste this file.
 * 2. Run setup() once and allow it. The log shows the token for the app.
 * 3. Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 *    Paste the web app address and the token in the app's Settings.
 * HTG and USD are never added together.
 * After an update of this file: paste it again, save, then Deploy > Manage deployments >
 * edit (pencil) > Version: New version > Deploy. The web app address stays the same.
 */
const TABS = {
  sources: ["id", "name", "logo", "currency", "active"],
  income: ["id", "date", "source", "amount", "currency", "status", "note", "name", "split"],
  expenses: ["id", "date", "category", "description", "amount", "currency", "method", "ref"],
  subscriptions: ["id", "name", "logo", "amount", "currency", "cycle", "day", "month", "category", "method", "active", "paid"],
  budgets: ["id", "month", "category", "currency", "amount"],
  goals: ["id", "name", "logo", "target", "currency", "saved", "active"],
  allocations: ["id", "date", "income", "goal", "amount", "currency"], // money given to a goal from one payment
  settings: ["id", "value"],
};
const DATE_COLS = ["date"];
const REMIND_DAYS = [3, 0];          // subscription emails 3 days before and on the due day
const EXPENSE_CHECK_HOUR = 20;       // 8 PM: email if no spending was logged today
const NOTHING = "Nothing spent";

function setup() {
  const ss = SpreadsheetApp.getActive();
  for (const [name, head] of Object.entries(TABS)) {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  ss.getSheetByName("budgets").getRange("B2:B").setNumberFormat("@");
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty("TOKEN")) props.setProperty("TOKEN", Utilities.getUuid());
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("dailyReminders").timeBased().everyDays(1).atHour(7).create();
  ScriptApp.newTrigger("expenseCheck").timeBased().everyDays(1).atHour(EXPENSE_CHECK_HOUR).create();
  ScriptApp.newTrigger("monthlySummary").timeBased().onMonthDay(1).atHour(8).create();
  Logger.log("Token for the app: " + props.getProperty("TOKEN"));
}

const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const tz = () => Session.getScriptTimeZone();
const isoOf = v => v instanceof Date ? Utilities.formatDate(v, tz(), "yyyy-MM-dd") : String(v);
const ymOf = v => v instanceof Date ? Utilities.formatDate(v, tz(), "yyyy-MM") : String(v).slice(0, 7);
const toDate = s => { const [y, m, d] = String(s).slice(0, 10).split("-").map(Number); return new Date(y, m - 1, d); };
const isOn = v => v !== false && String(v).toUpperCase() !== "FALSE";

function rows(kind) {
  const sh = SpreadsheetApp.getActive().getSheetByName(kind), head = TABS[kind];
  const vals = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, head.length).getValues() : [];
  return vals.filter(r => r[0] !== "").map(r => Object.fromEntries(head.map((h, i) => [h,
    DATE_COLS.includes(h) ? isoOf(r[i]) : h === "month" && kind === "budgets" ? ymOf(r[i]) : r[i]])));
}

function doGet() { return out({ ok: false, error: "Use POST" }); }

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out({ ok: false, error: "Bad request" }); }
  if (!b.token || b.token !== PropertiesService.getScriptProperties().getProperty("TOKEN")) return out({ ok: false, error: "Wrong token" });
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (b.op === "list") { const all = { ok: true }; for (const k of Object.keys(TABS)) all[k] = rows(k); return out(all); }
    if (!TABS[b.kind]) return out({ ok: false, error: "Unknown tab" });
    const sh = SpreadsheetApp.getActive().getSheetByName(b.kind), head = TABS[b.kind];
    const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : [];
    const id = String(b.op === "remove" ? b.id : b.item.id), at = ids.indexOf(id);
    if (b.op === "upsert") {
      const row = head.map(h => { const v = b.item[h] ?? ""; return DATE_COLS.includes(h) && v ? toDate(v) : h === "month" && b.kind === "budgets" ? "'" + v : v; });
      if (at >= 0) sh.getRange(at + 2, 1, 1, head.length).setValues([row]); else sh.appendRow(row);
    } else if (b.op === "remove" && at >= 0) sh.deleteRow(at + 2);
    return out({ ok: true });
  } finally { lock.releaseLock(); }
}

/* ---------- emails, to the owner of this Sheet ---------- */
const fmt = (n, c) => Number(n).toLocaleString("en-US", { maximumFractionDigits: c === "USD" ? 2 : 0 }) + " " + c;
const mail = (subject, body) => MailApp.sendEmail(Session.getEffectiveUser().getEmail(), "Kòb mwen: " + subject, body);
function dueThisMonth(s, d) {
  if (!isOn(s.active) || !Number(s.day)) return null;
  if (s.cycle === "Yearly" && Number(s.month) !== d.getMonth() + 1) return null;
  const last = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate();
  return new Date(d.getFullYear(), d.getMonth(), Math.min(Number(s.day), last));
}
const period = (s, d) => s.cycle === "Yearly" ? String(d.getFullYear()) : Utilities.formatDate(d, tz(), "yyyy-MM");
const paid = (s, d) => String(s.paid || "").split(",").includes(period(s, d));
const sumBy = (arr, keyFn) => { const o = {}; arr.forEach(x => { const k = keyFn(x); o[k] = (o[k] || 0) + Number(x.amount || 0); }); return o; };

function dailyReminders() {
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const lines = [];
  for (const s of rows("subscriptions")) for (const k of [0, 1]) {
    const d = dueThisMonth(s, new Date(today.getFullYear(), today.getMonth() + k, 1));
    if (!d || paid(s, d)) continue;
    const days = Math.round((d - today) / 864e5);
    if (REMIND_DAYS.includes(days)) lines.push(`${s.category === "Optional" ? "" : "[Mandatory] "}${s.name}: ${fmt(s.amount, s.currency)} ${days ? "due in " + days + " days" : "due today"} (${s.method || "no method set"})`);
  }
  lines.sort((a, b) => (b.startsWith("[M") ? 1 : 0) - (a.startsWith("[M") ? 1 : 0));
  if (lines.length) mail("subscriptions coming up", lines.join("\n") + "\n\nMark them paid in the app once done.");
}

function expenseCheck() {
  const today = Utilities.formatDate(new Date(), tz(), "yyyy-MM-dd");
  if (rows("expenses").some(e => e.date === today)) return;
  mail("log today's spending", "Nothing is logged for today yet.\nOpen Kòb mwen and add what you spent, or tap Nothing spent.");
}

function monthlySummary() {
  const now = new Date(), prev = new Date(now.getFullYear(), now.getMonth() - 1, 1), key = Utilities.formatDate(prev, tz(), "yyyy-MM");
  const nowKey = Utilities.formatDate(now, tz(), "yyyy-MM"), label = Utilities.formatDate(prev, tz(), "MMMM yyyy");
  const got = rows("income").filter(p => p.status === "Received" && p.date.startsWith(key));
  const spent = rows("expenses").filter(e => e.date.startsWith(key) && e.category !== NOTHING);
  const budgets = rows("budgets");
  const lines = [label, "", "Received:"];
  const inBy = sumBy(got, p => p.currency + "|" + p.source);
  Object.keys(inBy).sort().forEach(k => { const [c, s] = k.split("|"); lines.push(`  ${s}: ${fmt(inBy[k], c)}`); });
  if (!got.length) lines.push("  nothing logged");
  lines.push("", "Spent:");
  const outBy = sumBy(spent, e => e.currency + "|" + e.category);
  Object.keys(outBy).sort().forEach(k => { const [c, s] = k.split("|"); lines.push(`  ${s}: ${fmt(outBy[k], c)}`); });
  if (!spent.length) lines.push("  nothing logged");
  lines.push("", "Balance and budget:");
  for (const c of ["HTG", "USD"]) {
    const i = got.filter(p => p.currency === c).reduce((a, p) => a + Number(p.amount), 0), o = spent.filter(e => e.currency === c).reduce((a, e) => a + Number(e.amount), 0);
    const b = budgets.find(x => x.month === key && x.category === "All" && x.currency === c);
    if (i || o || b) lines.push(`  ${c}: received ${fmt(i, c)}, spent ${fmt(o, c)}, left ${fmt(i - o, c)}${b ? `, budget ${fmt(b.amount, c)} (${o > b.amount ? "over by " + fmt(o - b.amount, c) : fmt(b.amount - o, c) + " under"})` : ""}`);
  }
  const days = new Set(rows("expenses").filter(e => e.date.startsWith(key)).map(e => e.date)).size;
  lines.push(`  Spending logged on ${days} of ${new Date(prev.getFullYear(), prev.getMonth() + 1, 0).getDate()} days`);
  lines.push("", "Subscriptions to cover this month:");
  for (const cat of ["Mandatory", "Optional"]) {
    const need = sumBy(rows("subscriptions").filter(s => (s.category || "Mandatory") === cat && dueThisMonth(s, now)), s => s.currency);
    lines.push(`  ${cat}: ${Object.entries(need).map(([c, n]) => fmt(n, c)).join(", ") || "none"}`);
  }
  if (!budgets.some(b => b.month === nowKey)) lines.push("", "No budget is set for this month yet. Set one in the app.");
  mail("monthly summary", lines.join("\n"));
}
