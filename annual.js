// Annual Overview (Reports tab): income and expenses of one year by purpose, main category -> sub-categories.
// Sources: "פירוט הוצאות לפי מטרה" (each expense in the period it belongs to, not when it was charged) and
// "תקבולים לפי מקור". "סיכום הוצאות לפי מטרה" is only compared against, never added. The bank and card tables are not
// used here at all, so a purchase and its card charge can't both count.
// Nothing is guessed: a row that can't be placed is listed under "לבירור" with the reason and stays out of the totals.
const ann = { year: "2026", open: new Set(), data: null, last: null };
const AN_UNKNOWN = "לבירור", AN_NONE = "לא משויך";
const cents = (n) => Math.round(n * 100);
const anText = (v) => (v == null ? "" : String(v).replace(/\s+/g, " ").trim());
const anIsTotal = (v) => /^(סה["״']{0,2}כ|סך\s|total|sum\b)/i.test(anText(v));
// a payment method standing where a purpose should be = the card's lump charge, not an expense
const CARD_LUMP = /^(חיוב\s+)?(כרטיס\s+)?(אשראי\s+)?(לאומי\s+|ל\.\s*)?(ויזה|מאסטרקארד|מסטרקארד|דביט|אשראי|visa|master\s*card|debit(\s*card)?|[ck]redit\s*card.*)(\s*\d{4})?$/i;
const NOT_NEW_MONEY = /המר(ה|ת|ות)(\s|$|[-:,.])|העבר(ה|ות)\s+פנימי|בין\s+(ה)?חשבונות|currency\s+(conversion|exchange)|conversion|internal\s+transfer/i;
const UNSURE = /לבירור|לברר|לא\s+מאומת|לא\s+אומת|ממתין|unverified|not\s+verified|pending|unclear/i;

const anCol = (cols, ...res) => { for (const re of res) { const c = cols.find((x) => re.test(x.label)); if (c) return c; } return null; };
function anColumns(ds, type) {
  const cols = ds.columns, num = cols.filter((c) => c.type === "number");
  const free = cols.filter((c) => !/תשלום|חיוב|payment|charge|paid/i.test(c.label));
  const nis = /(ש["״']{0,2}ח|₪|nis|ils|שקל)/i;
  const money = num.filter((c) => /סכום|amount|ש["״']ח|₪|nis|ils/i.test(c.label) && !/מקורי|מטבע|orig|foreign/i.test(c.label));
  const amount = money.find((c) => nis.test(c.label)) || money[0] || null;
  return {
    sub: type === "in" ? anCol(cols, /מקור(?!י)|source/i, /תורם|משלם|donor|payer/i, SUB_RE) : anCol(cols, /מטרה|purpose/i, /תת/i, SUB_RE),
    amount, isNis: !!amount && nis.test(amount.label),
    period: anCol(free, /תקופ|period/i, /חודש|month/i), year: anCol(cols, /^\s*(שנה|year)\s*$/i),
    paid: anCol(cols.filter((c) => c.type === "date"), /תשלום|חיוב|paid|payment|charge/i, /תאריך|date/i),
    currency: anCol(cols, /^\s*(סוג\s+)?מטבע\s*$|currency/i),
    ref: anCol(cols, /אסמכת|קבלה|חשבונית|מסמך|reference|receipt|invoice/i),
    status: anCol(cols, /סטטוס|status|אימות|מאומת|verified/i),
    desc: anCol(cols, /תיאור|תאור|פירוט|הערות|description|details|notes/i), who: anCol(cols, /ספק|מוטב|בית\s*ה?עסק|שם|supplier|recipient|name/i),
    kind: anCol(cols, /^\s*סוג|^\s*type/i),
  };
}
// one table -> { facts: counted rows, open: rows to clarify, moved: conversions / internal transfers, notes }
async function anFacts(table, type) {
  const ds = state.datasets.find((d) => d.name === table);
  const res = { type, table, ds, facts: [], open: [], moved: [], notes: [], dupes: [] };
  if (!ds) return { ...res, missing: true };
  const C = anColumns(ds, type), rows = await loadRows(ds.id);
  if (!rows.length) return { ...res, missing: true };
  if (!C.amount || !C.sub) { res.notes.push(`בטבלה "${table}" לא זוהתה עמודת ${!C.amount ? "סכום" : type === "in" ? "מקור" : "מטרה"}`); return { ...res, missing: true }; }
  if (!C.period && type === "out") res.notes.push(`בטבלה "${table}" אין עמודת תקופה, ולכן אי אפשר לשייך הוצאות לחודש`);
  if (type === "in" && !C.status) res.notes.push(`בטבלה "${table}" אין עמודת אימות: כל השורות בה נחשבות למאומתות`);
  const at = (r, c) => (c ? r.data[c.key] ?? null : null);
  // a file may write expenses as negative numbers: then the whole table is flipped (single negatives stay refunds)
  const sign = type === "out" && rows.reduce((s, r) => s + (Number(at(r, C.amount)) || 0), 0) < 0 ? -1 : 1;
  const seen = new Map();
  for (const r of rows) {
    const sub = anText(at(r, C.sub)), raw = at(r, C.amount), desc = anText(at(r, C.desc)), who = anText(at(r, C.who));
    if (raw == null && !sub) continue;
    if ([sub, desc, who].some(anIsTotal) || Object.values(r.data).some((v) => typeof v === "string" && anIsTotal(v) && !sub)) continue; // the file's own total line
    const paid = anText(at(r, C.paid)).slice(0, 10) || null;
    const ym = periodYM(at(r, C.period), at(r, C.year)) || (type === "in" && !C.period && paid ? paid.slice(0, 7) : null);
    const x = { type, sub: sub || AN_UNKNOWN, ym, amt: sign * (typeof raw === "number" ? raw : 0), paid, ref: anText(at(r, C.ref)), text: [...new Set([who, desc])].filter(Boolean).join(" · "), id: r.id };
    const open = (why) => res.open.push({ ...x, why });
    const words = [sub, desc, anText(at(r, C.kind))].join(" | "), cur = anText(at(r, C.currency)), st = anText(at(r, C.status));
    if (typeof raw !== "number") { open("חסר סכום"); continue; }
    const sig = JSON.stringify(Object.entries(r.data).sort());
    if (seen.has(sig)) res.dupes.push(x); seen.set(sig, 1);
    if (NOT_NEW_MONEY.test(words)) { res.moved.push(x); continue; }
    if (type === "out" && (CARD_LUMP.test(sub) || (!sub && CARD_LUMP.test(desc)))) { open("חיוב מרוכז של כרטיס, לא מטרה"); continue; }
    if (cur && !C.isNis && !/^(ש["״']{0,2}ח|₪|nis|ils|שקל.*)$/i.test(cur)) { open(`סכום ב-${cur} בלי סכום בשקלים`); continue; }
    if (UNSURE.test(`${st} | ${sub}`) || (type === "in" && C.status && /^(|לא|no|false|0)$/i.test(st))) { open(type === "in" ? "תקבול שלא אומת" : "מסומן לבירור בקובץ"); continue; }
    if (!ym) { open(type === "in" ? "חסר תאריך או תקופה" : "חסרה תקופה (חודש ושנה)"); continue; }
    // December paid in the next year counts only with a reference
    if (type === "out" && !x.ref && (paid ? paid.slice(0, 4) > ym.slice(0, 4) : ym.endsWith("-12"))) { open(paid ? "שולם בשנה הבאה, בלי אסמכתה" : "דצמבר בלי תאריך תשלום ובלי אסמכתה"); continue; }
    res.facts.push(x);
  }
  return res;
}
// the summary file, for comparison only -> Map(year -> Map(sub -> amount))
async function anControl() {
  const ds = state.datasets.find((d) => d.name === AN_TABLES.control);
  const rows = ds ? await loadRows(ds.id) : [];
  if (!rows.length) return null;
  const C = anColumns(ds, "out"), num = ds.columns.filter((c) => c.type === "number");
  const months = num.filter((c) => monthOf(c.label)), total = anCol(num, /סה["״']{0,2}כ|total|שנתי|annual/i) || C.amount;
  if (!C.sub || (months.length < 3 && !total)) return { error: true };
  const out = new Map();
  for (const r of rows) {
    const sub = anText(r.data[C.sub.key]);
    if (!sub || anIsTotal(sub)) continue;
    const y = String((C.period && periodYM(r.data[C.period.key], C.year && r.data[C.year.key])?.slice(0, 4)) || (C.year && r.data[C.year.key]) || "");
    const v = months.length >= 3 ? months.reduce((s, c) => s + (Number(r.data[c.key]) || 0), 0) : Number(r.data[total.key]) || 0;
    if (!out.has(y)) out.set(y, new Map());
    const m = out.get(y), k = subKey(sub);
    m.set(k, { name: sub, amt: (m.get(k)?.amt || 0) + v });
  }
  return { years: out };
}
async function loadAnnual() {
  const [out, inc, control, cats] = await Promise.all([anFacts(AN_TABLES.detail, "out"), anFacts(AN_TABLES.income, "in"), anControl(), loadMainCategories()]);
  return { out, inc, control, cats };
}

const zero12 = () => Array(12).fill(0);
const sum = (arr) => arr.reduce((s, v) => s + v, 0);
// all amounts in agorot (whole numbers), so main categories, sub-categories and totals agree exactly
function buildAnnual(D, year) {
  const side = (src) => {
    const mains = new Map(), tot = zero12(), has = Array(12).fill(false);
    for (const x of src.facts) {
      if (!x.ym.startsWith(year + "-")) continue;
      const i = +x.ym.slice(5) - 1, a = cents(x.amt), k = subKey(x.sub);
      const main = x.sub === AN_UNKNOWN ? AN_UNKNOWN : D.cats.mainOf(src.type, x.sub) || AN_NONE;
      if (!mains.has(main)) mains.set(main, { name: main, m: zero12(), subs: new Map() });
      const g = mains.get(main); if (!g.subs.has(k)) g.subs.set(k, { name: x.sub, m: zero12() });
      g.m[i] += a; g.subs.get(k).m[i] += a; tot[i] += a; has[i] = true;
    }
    const rank = (n) => (n === AN_UNKNOWN ? 1e6 : n === AN_NONE ? 1e5 : D.cats.groups.indexOf(n));
    return { list: [...mains.values()].sort((a, b) => rank(a.name) - rank(b.name) || a.name.localeCompare(b.name)), tot, has, missing: !!src.missing };
  };
  const inn = side(D.inc), out = side(D.out);
  // the difference is only shown where both sides have data, so it never compares a full side with an empty one
  const both = inn.has.map((v, i) => v && out.has[i]), net = inn.tot.map((v, i) => (both[i] ? v - out.tot[i] : null));
  // rows to clarify: this year's, and those whose year can't be known
  const inYear = (x) => !x.ym || x.ym.startsWith(year + "-");
  const open = [...D.inc.open, ...D.out.open].filter(inYear), moved = [...D.inc.moved, ...D.out.moved].filter(inYear), dupes = [...D.inc.dupes, ...D.out.dupes].filter(inYear);
  let diffs = null;
  const ctl = D.control?.years && (D.control.years.get(year) || D.control.years.get(""));
  if (ctl) {
    const mine = new Map(out.list.flatMap((g) => [...g.subs].map(([k, s]) => [k, { name: s.name, amt: sum(s.m) }])));
    diffs = [...new Set([...mine.keys(), ...ctl.keys()])].map((k) => ({ name: mine.get(k)?.name || ctl.get(k).name, mine: mine.get(k)?.amt || 0, ctl: cents(ctl.get(k)?.amt || 0) })).filter((d) => Math.abs(d.mine - d.ctl) > 100);
  }
  const names = (s) => MONTHS.filter((_, i) => !s.has[i]).join(", ");
  const issues = [];
  if (out.missing) issues.push(`לא נטען "${AN_TABLES.detail}"`); else if (names(out)) issues.push(`אין הוצאות בחודשים: ${names(out)}`);
  if (inn.missing) issues.push(`לא נטען "${AN_TABLES.income}"`); else if (names(inn)) issues.push(`אין הכנסות בחודשים: ${names(inn)}`);
  if (!D.control) issues.push(`לא נטען "${AN_TABLES.control}", ולכן לא בוצעה בקרה מול הסיכום`);
  else if (D.control.error) issues.push(`לא זוהו עמודות מטרה וסכום ב-"${AN_TABLES.control}"`);
  else if (!ctl) issues.push(`בסיכום אין נתונים לשנת ${year}`);
  else if (diffs.length) issues.push(`${diffs.length} מטרות לא תואמות לסיכום (פירוט למטה)`);
  if (open.length) issues.push(`${open.length} שורות לבירור שלא נכללו בסכומים (פירוט למטה)`);
  if (dupes.length) issues.push(`${dupes.length} שורות זהות לגמרי לשורה אחרת, בסך ${anMoney(sum(dupes.map((x) => cents(x.amt))))} ₪. הן נספרו. ייתכן שקובץ נטען פעמיים`);
  if ([...inn.list, ...out.list].some((g) => g.name === AN_UNKNOWN)) issues.push("יש סכומים בלי מטרה או מקור (שורת לבירור)");
  issues.push(...D.out.notes, ...D.inc.notes);
  return { year, inn, out, net, both, open, moved, dupes, diffs, issues };
}
const anMoney = (c) => (c == null ? "" : Math.round(c / 100).toLocaleString("en-US"));
const anExact = (c) => (c == null ? "" : (c / 100).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }));

async function renderAnnual(el, head) {
  if (!rep.cache.annual) {
    el.innerHTML = head + `<p class="muted">טוען…</p>`;
    try { rep.cache.annual = await loadAnnual(); }
    catch (err) { console.error(err); el.innerHTML = head + `<p class="warn">שגיאה בטעינת הדוח</p>`; return; }
    if (rep.id !== "annual") return; // another report was opened meanwhile
  }
  const D = rep.cache.annual;
  const years = [...new Set(["2026", ann.year, ...[...D.out.facts, ...D.inc.facts].map((x) => x.ym.slice(0, 4))])].sort();
  const A = ann.last = buildAnnual(D, ann.year);
  const cell = (v, miss) => `<td class="num${miss ? " future" : ""}" title="${anExact(v)}">${v ? anMoney(v) : miss ? "" : v === 0 ? "0" : ""}</td>`;
  const cells = (m, has) => m.map((v, i) => cell(v, !has[i])).join("");
  const pick = (type, s, main) => s.name === AN_UNKNOWN ? "<td></td>" : `<td class="an-pick"><select data-an-sub="${esc(s.name)}" data-an-type="${type}" aria-label="Main Category: ${esc(s.name)}">
    <option value="">${AN_NONE}</option>${D.cats.groups.map((g) => `<option${g === main ? " selected" : ""}>${esc(g)}</option>`).join("")}<option value="+">+ קבוצה חדשה…</option></select></td>`;
  const section = (title, type, S, table) => `<tr class="sec"><td class="lbl">${title}</td><td colspan="14"></td></tr>` + (S.missing
    ? `<tr><td class="lbl warn">${AN_UNKNOWN}</td><td colspan="14" class="an-miss" dir="rtl">עדיין לא נטען "${esc(table)}"</td></tr>`
    : S.list.map((g) => {
      const key = `${type}:${g.name}`, open = ann.open.has(key);
      return `<tr class="catrow${[AN_NONE, AN_UNKNOWN].includes(g.name) ? " uncat" : ""}"><td class="lbl"><button type="button" class="an-toggle" data-an-open="${esc(key)}" aria-expanded="${open}"><span aria-hidden="true">${open ? "▾" : "▸"}</span> <bdi>${esc(g.name)}</bdi></button></td>${cells(g.m, S.has)}<td class="num ytot" title="${anExact(sum(g.m))}">${anMoney(sum(g.m))}</td><td></td></tr>`
        + (open ? [...g.subs.values()].sort((a, b) => sum(b.m) - sum(a.m)).map((s) => `<tr class="namerow"><td class="lbl"><bdi>${esc(s.name)}</bdi></td>${cells(s.m, S.has)}<td class="num ytot" title="${anExact(sum(s.m))}">${anMoney(sum(s.m))}</td>${pick(type, s, g.name)}</tr>`).join("") : "");
    }).join("")) + `<tr class="total"><td class="lbl">Total ${title.toLowerCase()}</td>${S.missing ? `<td colspan="12"></td><td class="num ytot">—</td>` : `${cells(S.tot, S.has)}<td class="num ytot" title="${anExact(sum(S.tot))}">${anMoney(sum(S.tot))}</td>`}<td></td></tr>`;
  const nBoth = A.both.filter(Boolean).length;
  const list = (title, rows, cols) => rows.length ? `<details class="card an-list"><summary>${title}</summary><div class="table-wrap"><table class="data"><tbody>${rows.map((r) => `<tr>${cols(r).map((c, i) => `<td${i === 0 ? ' class="num"' : ""}>${esc(c)}</td>`).join("")}</tr>`).join("")}</tbody></table></div></details>` : "";
  const line = (x) => [anExact(cents(x.amt)), x.type === "in" ? "הכנסה" : "הוצאה", x.ym || "בלי תקופה", x.sub, x.text];
  const need = [["detail", D.out.missing], ["income", D.inc.missing], ["control", !D.control]].filter(([, m]) => m).map(([k]) => TOPICS.find((t) => t.table === AN_TABLES[k]));
  el.innerHTML = head + `<div class="toolbar">
      <label>Year <select id="an-year">${years.map((y) => `<option${y === ann.year ? " selected" : ""}>${y}</option>`).join("")}</select></label>
      <button class="btn" id="an-groups">קבוצות ראשיות</button>
      <span class="grow"></span>
      <button class="btn" id="an-xlsx-sum">⬇ Excel סיכום</button><button class="btn" id="an-xlsx-det">⬇ Excel פירוט</button>
    </div>
    ${A.issues.length ? `<div class="blocked an-status"><b>⚠ דוח חלקי, לא סופי</b><ul>${A.issues.map((x) => `<li>${esc(x)}</li>`).join("")}</ul>
      ${need.length ? `<div class="toolbar">${need.map((t) => `<button class="btn primary" data-an-load="${t.id}">⬆ ${esc(t.label)}</button>`).join("")}</div>` : ""}</div>` : `<div class="ok an-status">✓ הבדיקות האוטומטיות עברו: כל החודשים מלאים, אין שורות לבירור, והפירוט תואם לסיכום.</div>`}
    <div class="table-wrap an-wrap" dir="ltr"><table class="data report annual-report"><thead><tr><th class="lbl">₪ · ${esc(ann.year)}</th>${MONTHS.map((m) => `<th>${m}</th>`).join("")}<th>Total</th><th>Main Category</th></tr></thead><tbody>
      ${section("Income", "in", A.inn, AN_TABLES.income)}
      ${section("Expenses", "out", A.out, AN_TABLES.detail)}
      <tr class="total net"><td class="lbl">Difference</td>${A.net.map((v) => cell(v, v == null)).join("")}<td class="num ytot">${nBoth ? anMoney(sum(A.net.map((v) => v || 0))) : "—"}</td><td></td></tr>
    </tbody></table></div>
    <p class="muted">ההפרש מחושב רק בחודשים שיש בהם גם הכנסות וגם הוצאות (${nBoth} מתוך 12). כל הוצאה נספרת בתקופה שהיא שייכת אליה, לא בחודש החיוב. טבלאות הבנק והכרטיסים לא נכנסות לדוח הזה.</p>
    ${list(`לבירור, לא נכלל בסכומים (${A.open.length})`, A.open, (x) => [...line(x), x.why])}
    ${list(`המרות מטבע והעברות פנימיות, לא נכללו (${A.moved.length})`, A.moved, line)}
    ${list(`הפרשים מול הסיכום (${A.diffs?.length || 0})`, A.diffs || [], (d) => [anExact(d.mine - d.ctl), d.name, `פירוט: ${anExact(d.mine)}`, `סיכום: ${anExact(d.ctl)}`])}`;
}

function annualExcel(detail) {
  const A = ann.last, n = (c) => (c == null ? null : c / 100), wb = XLSX.utils.book_new();
  const add = (name, aoa, widths) => {
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    for (const k of Object.keys(ws)) if (k[0] !== "!" && ws[k].t === "n" && XLSX.utils.decode_cell(k).r > 0) ws[k].z = "#,##0.00";
    ws["!cols"] = widths.map((wch) => ({ wch })); XLSX.utils.book_append_sheet(wb, ws, name);
  };
  const aoa = [["Annual Overview", Number(A.year)], [A.issues.length ? "דוח חלקי, לא סופי" : "הבדיקות האוטומטיות עברו"], ["Main Category", ...(detail ? ["Sub-category"] : []), ...MONTHS, "Total"]];
  const push = (a, b, m) => aoa.push([a, ...(detail ? [b] : []), ...m.map(n), n(sum(m.map((v) => v || 0)))]);
  for (const [title, S] of [["Income", A.inn], ["Expenses", A.out]]) {
    aoa.push([title]);
    if (S.missing) { aoa.push([AN_UNKNOWN, "לא נטען"]); continue; }
    for (const g of S.list) if (detail) for (const s of g.subs.values()) push(g.name, s.name, s.m); else push(g.name, "", g.m);
    push(`Total ${title.toLowerCase()}`, "", S.tot);
  }
  if (A.both.some(Boolean)) push("Difference (months with both)", "", A.net);
  add(detail ? "Detail" : "Summary", aoa, [30, ...(detail ? [30] : []), ...Array(13).fill(12)]);
  if (detail) {
    const D = rep.cache.annual, H = ["Type", "Main Category", "Sub-category", "Period", "Paid", "Amount", "Details", "Reference"];
    const row = (x) => [x.type === "in" ? "Income" : "Expenses", x.sub === AN_UNKNOWN ? AN_UNKNOWN : D.cats.mainOf(x.type, x.sub) || AN_NONE, x.sub, x.ym, x.paid, x.amt, x.text, x.ref];
    const w = [10, 28, 28, 10, 12, 12, 40, 16];
    add("Transactions", [H, ...[...D.inc.facts, ...D.out.facts].filter((x) => x.ym.startsWith(A.year + "-")).map(row)], w);
    add("לבירור", [[...H, "Reason"], ...A.open.map((x) => [...row(x), x.why]), ...A.moved.map((x) => [...row(x), "המרה או העברה פנימית"])], [...w, 34]);
  }
  XLSX.writeFile(wb, `Annual Overview ${A.year} - ${detail ? "Detail" : "Summary"}.xlsx`);
}

$("view-reports").addEventListener("click", (e) => {
  const o = e.target.closest("[data-an-open]");
  if (o) {
    const k = o.dataset.anOpen; ann.open.has(k) ? ann.open.delete(k) : ann.open.add(k);
    const wrap = document.querySelector(".an-wrap"), x = wrap.scrollLeft, y = wrap.scrollTop;
    return renderReports().then(() => { const w = document.querySelector(".an-wrap"); w.scrollLeft = x; w.scrollTop = y; document.querySelector(`[data-an-open="${CSS.escape(k)}"]`)?.focus({ preventScroll: true }); });
  }
  if (e.target.closest("#an-groups")) return openGroups();
  if (e.target.closest("#an-xlsx-sum")) return annualExcel(false);
  if (e.target.closest("#an-xlsx-det")) return annualExcel(true);
  const l = e.target.closest("[data-an-load]"); if (l) { document.querySelector('.tab[data-tab="tables"]').click(); return openUpload(TOPICS.find((t) => t.id === l.dataset.anLoad)); }
});
$("view-reports").addEventListener("change", async (e) => {
  if (e.target.id === "an-year") { ann.year = e.target.value; return renderReports(); }
  const s = e.target.closest("[data-an-sub]");
  if (!s) return;
  let main = s.value;
  s.disabled = true;
  try {
    if (main === "+") main = await addGroup(prompt("שם הקבוצה החדשה:"));
    if (main !== null) await setMainCategory(s.dataset.anType, s.dataset.anSub, main);
    if (main) ann.open.add(`${s.dataset.anType}:${main}`); // keep the moved sub-category in sight
  } catch (err) { console.error(err); toast("השמירה נכשלה, השיוך לא השתנה", 5000); }
  if (rep.cache.annual) rep.cache.annual.cats = await loadMainCategories();
  renderReports();
});
