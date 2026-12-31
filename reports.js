// Reports tab (English, like the "CashFlow Projection" sheet):
//  - Cash Flow: bank transactions (Cash Flow table) -> month x Category matrix, opening/closing balance, drill-down to names
//  - Cash Flow Outflow Uptoday: rows of category / month / type / amount -> the same matrix + the sheet's R:X annual panel
const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const REPORTS = [
  { id: "cashflow", title: "Monthly I&O Cycle", table: "Cash Flow", defaultType: "out" }, // report renamed 2026-11-17; the table stays "Cash Flow"
  // built from the bank + the cards (categories from Movement Mapping); the card details replace the bank's single
  // monthly card charge in every month that card has details for (otherwise the money would count twice)
  // (was "Cash Flow Outflow Uptoday", renamed 2026-11-17)
  { id: "outflow", title: "FC Monthly", avgPage: true, details: true, sources: ["Cash Flow", "לאומי ויזה", "ל.מאסטרקארד", "לאומי דביט"], defaultType: "out" },
  { id: "annual", title: "Annual Overview", annual: true }, // its own sources and code: annual.js
];
// "Annual Sections Cost" (CashFlow Projection V:W). Category names are matched loosely (case, spaces, "(Test)").
const SECTIONS = [
  { label: "Cost of current worker combine", parts: [["wages"], ["tax"], ["butuach leumi"], ["pension", "pensia"]] },
  { label: "Food expenses total", parts: [["food yadhashmona"], ["credit card visa", "kredit card visa", 0.6]] }, // 60% of Visa is food
  { label: "Rent Facilities", parts: [["rent baptist village", "rent kfar habaptistim"]] },
  { label: "Insurance", parts: [["insurance"]] },
  { label: "Vehicle Cost", parts: [["insurance car"], ["vehilcles repair", "vehicles repair"], ["leasing"], ["gas"], ["roade 6", "road 6"], ["car license renawal fee", "car license renewal fee"]] },
  { label: "Bank fees and bookkeeping", parts: [["bank"], ["bookkeeping"]] },
];
const UNCAT = "Uncategorized", NONAME = "(no name)";
const rep = { id: "cashflow", year: null, open: new Set(), cache: {} };

const norm = (s) => String(s ?? "").toLowerCase().replace(/\(.*?\)/g, " ").replace(/[^a-z0-9֐-׿]+/g, " ").trim();
const money = (n) => (n == null || n === 0 ? "" : Math.round(n).toLocaleString("en-US"));
const exact = (n) => (n == null ? "" : n.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }));
const toYM = (v) => {
  if (typeof v === "number" && v > 190000 && v < 300000) return `${Math.floor(v / 100)}-${String(v % 100).padStart(2, "0")}`;
  const m = String(v ?? "").match(/^(\d{4})-?(\d{2})/);
  return m ? `${m[1]}-${m[2]}` : null;
};
const typeOf = (v) => (/^\s*in|הכנס|inflow/i.test(String(v ?? "")) ? "in" : /^\s*out|הוצא|outflow/i.test(String(v ?? "")) ? "out" : null);

// Category Mapping table -> order + Inflows/Outflows type per category
async function loadCategoryInfo() {
  const ds = state.datasets.find((d) => d.name === CATEGORIES_TABLE);
  const info = new Map();
  if (!ds) return info;
  const nameCol = ds.columns.find((c) => /category|קטגורי|סיווג/i.test(c.label)) || ds.columns[0];
  const typeCol = ds.columns.find((c) => /type|סוג/i.test(c.label));
  (await loadRows(ds.id)).forEach((r, i) => {
    if (r.data.ao) return; // a sub-category that only Annual Overview uses
    const name = r.data[nameCol?.key];
    if (name != null) info.set(norm(name), { name: String(name).trim(), type: typeCol ? typeOf(r.data[typeCol.key]) : null, order: i });
  });
  return info;
}

// bank balance before/after each transaction, in time order (Leumi lists the newest first)
function balanceTimeline(ds, rows, dateCol, balCol, debit, credit) {
  // by date; rows of the same day keep the bank's posting order, rebuilt from the balances (postingOrder in app.js,
  // never from row ids: a second upload mixes them up and the month would close on the wrong same-day balance).
  // Sorting by date means one misdated row can only affect its own month, never every month after it.
  const pts = postingOrder(ds, rows.filter((r) => typeof r.data[balCol.key] === "number" && r.data[dateCol.key]));
  if (!pts.length) return null;
  const pos = new Map(pts.map((r, i) => [r, i]));
  pts.sort((a, b) => String(a.data[dateCol.key]).slice(0, 10).localeCompare(String(b.data[dateCol.key]).slice(0, 10)) || pos.get(a) - pos.get(b));
  return pts.map((r) => {
    const close = r.data[balCol.key];
    const open = close - (Number(credit && r.data[credit.key]) || 0) + (Number(debit && r.data[debit.key]) || 0);
    return { day: String(r.data[dateCol.key]).slice(0, 10), open, close };
  });
}
// the bank's own balance at the start / end of a month (null when the bank data doesn't cover that month)
const tlRange = (tl) => tl.range || (tl.range = tl.reduce((r, p) => [p.day < r[0] ? p.day : r[0], p.day > r[1] ? p.day : r[1]], [tl[0].day, tl[0].day]));
const covers = (tl, ym) => !!tl && tlRange(tl)[0].slice(0, 7) <= ym && tlRange(tl)[1].slice(0, 7) >= ym;
const prevYM = (ym) => { const [y, m] = ym.split("-").map(Number); return m === 1 ? `${y - 1}-12` : `${y}-${String(m - 1).padStart(2, "0")}`; };
// balance after the last posting dated in (or before) this month
function closingAt(tl, ym) {
  if (!covers(tl, ym)) return null;
  for (let j = tl.length - 1; j >= 0; j--) if (tl[j].day <= `${ym}-99`) return tl[j].close;
  return null;
}
// = last month's closing, so the two rows always agree; the very first month starts from its first posting
function openingAt(tl, ym) {
  if (!covers(tl, ym)) return null;
  return closingAt(tl, prevYM(ym)) ?? tl.find((p) => p.day >= `${ym}-01`)?.open ?? null;
}

// a report -> facts [{ym, cat, type, amt, name, det}] + optional balance timeline.
// det = one transaction behind the number ({day, label, amt}), shown when hovering a cell.
async function loadFacts(r) {
  const names = r.sources || [r.table];
  const dss = names.map((n) => state.datasets.find((d) => d.name === n));
  if (!dss[0]) return { error: `הטבלה "${names[0]}" עדיין לא נטענה. טענו אותה מלשונית הטבלאות.` };
  const [cats, mmap] = await Promise.all([loadCategoryInfo(), loadMovementMap()]);
  const parts = await Promise.all(dss.map((ds) => (ds ? tableFacts(r, ds, cats, mmap) : null)));
  const main = parts[0];
  if (!r.sources) return { ...main, cats };
  // card details replace the bank's charge line for that card, month by month (only where the card has details)
  // (a debit card is charged purchase by purchase, so it is paired line by line instead: mergeDebit)
  const cards = parts.slice(1).filter((p) => p && !p.debit), debits = parts.filter((p) => p?.debit);
  const cardMonths = new Map(cards.map((p) => [p.ds.name, new Set(p.facts.map((x) => x.ym))]));
  let facts = [
    ...main.facts.filter((x) => !(x.card && cardMonths.get(x.card)?.has(x.ym))),
    ...cards.flatMap((p) => p.facts),
  ];
  const unpaired = [];
  for (const p of debits) facts = mergeDebit(facts, p, main, unpaired);
  return { ...main, facts, cats, hasNames: parts.some((p) => p?.hasNames), merged: true, unpaired,
    missing: names.filter((n, i) => !dss[i]) };
}
// Debit card: the bank has one line per purchase, a few days after it and usually in the month before the statement's
// month. So each purchase in the statement is paired with its bank line (same amount; same purchase date when the bank
// gives it, else posted within 10 days): the bank keeps the month and the money, the statement gives business + category.
// A purchase without a bank line counts only where the bank data doesn't reach yet; otherwise it goes to `unpaired`
// (the bank already holds all the money that left the account, so adding it could count it twice).
function mergeDebit(facts, p, main, unpaired) {
  const cents = (x) => Math.round((x.type === "in" ? -x.amt : x.amt) * 100);
  const dayNo = (s) => Date.parse(String(s).slice(0, 10)) / 864e5;
  const bank = facts.filter((x) => x.card === p.ds.name);
  const pair = new Map(), left = [];
  const byDay = [...p.facts].sort((a, b) => dayNo(a.det.day) - dayNo(b.det.day));
  const claim = (list, fits) => list.filter((x) => {
    const hit = bank.find((b) => !pair.has(b) && cents(b) === cents(x) && fits(b, dayNo(x.det.day)));
    if (hit) pair.set(hit, x);
    return !hit;
  });
  // exact purchase dates first, so a loose match never takes a line that belongs to another purchase
  const rest = claim(claim(byDay, (b, d) => b.buy && dayNo(b.buy) === d), (b, d) => !b.buy && dayNo(b.det.day) >= d && dayNo(b.det.day) - d <= 10);
  // what the bank data covers (minus 5 days: late purchases may not be posted yet). While the table still holds swapped
  // day/month dates its range is wrong, so the purchase dates written in the debit lines are used instead.
  const buys = bank.filter((b) => b.buy).map((b) => dayNo(b.buy));
  const range = main.swapped ? buys.length && [Math.min(...buys), Math.max(...buys)] : main.tl && tlRange(main.tl).map((d, i) => dayNo(d) - i * 5);
  for (const x of rest) (range && dayNo(x.det.day) >= range[0] && dayNo(x.det.day) <= range[1] ? unpaired : left).push(x);
  return [...facts.map((b) => {
    const x = pair.get(b);
    return x ? { ...x, ym: b.ym, cat: x.cat === UNCAT ? b.cat : x.cat } : b;
  }), ...left];
}
async function tableFacts(r, ds, cats, mmap) {
  const rows = await loadRows(ds.id);
  const debitCard = !!topicOf(ds)?.debit;
  const acct = topicOf(ds)?.kind; // bank / card table: the category comes from Movement Mapping by the movement's description
  const cols = ds.columns;
  const moveCol = acct ? movementCol(ds) : null, moveCats = mmap?.get(ds.name) || new Map();
  const catCol = acct ? null : cols.find((c) => CAT_RE.test(c.label));
  const monthCol = debitCard ? null : acct === "card" ? periodCol(cols) : cols.find((c) => /^\s*month\s*$|חודש/i.test(c.label)); // card: the statement month
  const amountCol = acct === "card" ? cols.find((c) => /סכום\s*ה?חיוב|charge/i.test(c.label)) || cols.find((c) => /סכום|amount/i.test(c.label) && c.type === "number")
    : cols.find((c) => /amount|סכום/i.test(c.label));
  const typeCol = acct ? null : cols.find((c) => /^\s*type\s*$|סוג/i.test(c.label));
  const dateCol = cols.find((c) => c.type === "date");
  const debit = cols.find((c) => /חובה|debit/i.test(c.label));
  const credit = cols.find((c) => /זכות|credit/i.test(c.label));
  const balCol = cols.find((c) => /יתרה|balance/i.test(c.label) && c.type === "number");
  const nameCol = cols.find((c) => c.label === NAME_LABEL);
  const catName = (v) => (v == null || v === "" ? UNCAT : cats.get(norm(v))?.name || String(v).trim());
  // bank lines that are a card's monthly charge ("לאומי ויזה", "ל.מאסטרקארד")
  const cardOf = (desc) => acct === "bank" ? accountTopics().find((tp) => tp.kind === "card" && (descKey(desc) === tp.table || descKey(desc) === accountOf(tp).name))?.table : null;
  const facts = [];
  for (const row of rows) {
    const d = row.data;
    const desc = moveCol ? d[moveCol.key] : null;
    const cat = catName(acct ? moveCol && moveCats.get(descKey(desc)) : catCol && d[catCol.key]);
    const name = nameCol ? d[nameCol.key] ?? NONAME : null;
    const ym = toYM(monthCol ? d[monthCol.key] : dateCol && d[dateCol.key]);
    const label = [name !== NONAME && name, desc != null && descKey(desc) !== descKey(name) && desc].filter(Boolean).join(" · ") || NONAME;
    const card = cardOf(desc);
    // the bank's extended text of a debit line: "מתאריך 28/10/26 12:46 בכרטיס המסתיים ב-4045 ..." -> the purchase date
    const bm = card && cols.map((c) => String(d[c.key] ?? "").match(/מתאריך\s+(\d\d)\/(\d\d)\/(\d\d)(?!\d)/)).find(Boolean);
    const buy = bm ? `20${bm[3]}-${bm[2]}-${bm[1]}` : null;
    const add = (type, amt) => { if (ym && amt) facts.push({ ym, cat, type, amt, name, card, buy, det: { day: dateCol ? d[dateCol.key] : null, label, amt } }); };
    if (debit || credit) { // bank style: separate debit / credit columns
      add("in", Number(credit && d[credit.key]) || 0);
      add("out", Number(debit && d[debit.key]) || 0);
    } else if (acct === "card") { // card: an outflow; a refund (negative) lowers its category
      add("out", Number(amountCol && d[amountCol.key]) || 0);
    } else if (amountCol) { // one amount column: the type comes from the row, else the Categories table, else the report default
      let amt = Number(d[amountCol.key]) || 0;
      let type = (typeCol && typeOf(d[typeCol.key])) || cats.get(norm(d[catCol?.key]))?.type || r.defaultType;
      if (amt < 0) { amt = -amt; type = type === "in" ? "out" : "in"; }
      add(type, amt);
    }
  }
  const tl = dateCol && balCol ? balanceTimeline(ds, rows, dateCol, balCol, debit, credit) : null;
  const swapped = balCol ? findSwappedDates(ds, rows).length : 0; // dates stored with day/month swapped (old XLS reads)
  return { facts, tl, hasNames: !!nameCol, rows: rows.length, swapped, ds, mapped: !!acct, debit: debitCard };
}

// facts for one year -> matrix
function buildMatrix(f, year, opening0, tl) {
  const yms = MONTHS.map((_, i) => `${year}-${String(i + 1).padStart(2, "0")}`);
  const sec = { in: new Map(), out: new Map() };
  const blank = () => Array(12).fill(0);
  for (const x of f.facts) {
    const i = yms.indexOf(x.ym); if (i < 0) continue;
    const g = sec[x.type];
    if (!g.has(x.cat)) g.set(x.cat, { cat: x.cat, m: blank(), names: new Map(), det: Array.from({ length: 12 }, () => []) });
    const c = g.get(x.cat); c.m[i] += x.amt;
    if (x.det) c.det[i].push(x.det);
    if (x.name != null) { if (!c.names.has(x.name)) c.names.set(x.name, blank()); c.names.get(x.name)[i] += x.amt; }
  }
  const order = (a, b) => (a.cat === UNCAT) - (b.cat === UNCAT) || (f.cats.get(norm(a.cat))?.order ?? 1e9) - (f.cats.get(norm(b.cat))?.order ?? 1e9) || a.cat.localeCompare(b.cat);
  const list = (t) => [...sec[t].values()].sort(order);
  const sumCols = (arr) => blank().map((_, i) => arr.reduce((s, c) => s + c.m[i], 0));
  const ins = list("in"), outs = list("out");
  const tin = sumCols(ins), tout = sumCols(outs), net = tin.map((v, i) => v - tout[i]);
  const has = yms.map((ym) => f.facts.some((x) => x.ym === ym));
  const last = has.lastIndexOf(true);
  // opening / ending balance: the bank's real balance wherever the bank data covers the month,
  // otherwise carried forward from the previous month + this month's net (projection months)
  const open = Array(12).fill(null), close = Array(12).fill(null), mismatch = [];
  const lastBal = Math.max(last, ...yms.map((ym, i) => (covers(tl, ym) ? i : -1)));
  for (let i = 0; i <= lastBal; i++) {
    const bo = openingAt(tl, yms[i]), bc = closingAt(tl, yms[i]);
    open[i] = i === 0 && opening0 != null ? opening0 : bo ?? (i > 0 ? close[i - 1] : opening0);
    if (open[i] == null) continue;
    close[i] = bc ?? open[i] + net[i];
    // (not for the merged report: card details are booked by statement month, the bank charge may fall in another)
    if (f.tl && !f.merged && bo != null && bc != null && Math.abs(bo + net[i] - bc) > 0.5) mismatch.push({ i, diff: bc - (bo + net[i]) });
  }
  // a posting dated in one month but booked in the next shows as +x / -x in two months: that's timing, not missing rows
  if (Math.abs(mismatch.reduce((s, x) => s + x.diff, 0)) <= 0.5) mismatch.length = 0;
  const active = has.filter(Boolean).length || 1;
  const yearOf = (m) => m.reduce((s, v) => s + v, 0);
  // R:X annual panel
  const byNorm = new Map(outs.map((c) => [norm(c.cat), yearOf(c.m)]));
  const sections = SECTIONS.map((s) => ({
    label: s.label,
    value: s.parts.reduce((sum, p) => {
      const share = typeof p[p.length - 1] === "number" ? p[p.length - 1] : 1;
      const names = p.filter((x) => typeof x === "string");
      const hit = [...byNorm.keys()].find((k) => names.some((n) => k === n || k.startsWith(n + " ")));
      return sum + (hit ? byNorm.get(hit) * share : 0);
    }, 0),
  }));
  return { yms, ins, outs, tin, tout, net, open, close, has, last, yearOf, mismatch,
    annual: { avgIn: yearOf(tin) / active, avgOut: yearOf(tout) / active, months: has.filter(Boolean).length, sections } };
}

// "AVG Pase" (Uriya's name for it, 2026-11-17): how many months the current bank balance covers
// = the bank's latest balance / ((the shown year's Total Outflow - its Partisipans Paymant inflow) / 12)
const PARTICIPANTS = ["partisipans paymant", "participants payment", "partisipants payment"];
// The box shows the result and the month the money lasts until; double-click opens the calculation (avgPageDrill).
function avgPageCalc(f, M) {
  if (!f.tl?.length) return null;
  const last = f.tl[f.tl.length - 1], out = M.yearOf(M.tout);
  const pc = M.ins.find((c) => PARTICIPANTS.includes(norm(c.cat)));
  const part = pc ? M.yearOf(pc.m) : 0, monthly = (out - part) / 12;
  if (!monthly) return null;
  const v = last.close / monthly;
  // the balance's date + v average months (30.44 days each)
  const until = new Date(new Date(`${last.day}T12:00:00`).getTime() + v * 30.44 * 864e5);
  return { last, out, pc, part, monthly, v, until: v > 0 ? `${MONTHS[until.getMonth()]} ${until.getFullYear()}` : null };
}
function avgPage(r, f, M) {
  const a = r.avgPage && avgPageCalc(f, M);
  if (!a) return "";
  return `<span class="avg-page" dir="ltr" id="avg-page" title="Double-click: how it's calculated">AVG Pase <b>${a.v.toFixed(2)}</b>${a.until ? ` <span class="muted">until ${a.until}</span>` : ""}${a.pc ? "" : ` <span class="warn" title="No movement is mapped to Partisipans Paymant this year - nothing was subtracted">⚠</span>`}</span>`;
}
function avgPageDrill() {
  const { f, M } = rep.last, a = avgPageCalc(f, M);
  if (!a) return;
  const n2 = (n) => n.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const day = a.last.day.split("-").reverse().join("/");
  const acct = accountOf(TOPICS.find((t) => t.table === f.ds.name)).name;
  const outs = [...M.outs].map((c) => [c.cat, M.yearOf(c.m)]).filter(([, v]) => v).sort((x, y) => y[1] - x[1]);
  const row = (label, v, cls = "") => `<tr class="${cls}"><td>${label}</td><td class="num">${v}</td></tr>`;
  let dlg = $("avg-dlg");
  if (!dlg) {
    dlg = document.createElement("dialog"); dlg.id = "avg-dlg"; dlg.className = "dlg avg-dlg"; document.body.appendChild(dlg);
    dlg.addEventListener("click", (e) => { if (e.target === dlg || e.target.closest(".avg-close")) dlg.close(); });
  }
  dlg.innerHTML = `<div dir="ltr">
    <h3>AVG Pase ${rep.year}: ${a.v.toFixed(2)}${a.until ? ` <span class="muted">(until ${a.until})</span>` : ""}</h3>
    <p class="muted formula">Current bank balance / ((Total Outflow − Partisipans Paymant) / 12)</p>
    ${a.pc ? "" : `<p class="blocked" dir="rtl">⚠ אף תאור תנועה ב-${MOVEMENT_TABLE} לא משויך עדיין לקטגוריה Partisipans Paymant, ולכן לא הופחת כלום והתוצאה נמוכה מדי. שייכו את תשלומי המשתתפים ב-${MOVEMENT_TABLE}.</p>`}
    <table class="data avg-calc"><tbody>
      ${row(`<b>Numerator</b>: current bank balance <span class="muted">(<bdi>${esc(acct)}</bdi>, ${day})</span>`, n2(a.last.close), "key")}
      ${row(`Total Outflow ${rep.year}`, n2(a.out))}
      ${row(`− ${a.pc ? esc(a.pc.cat) : "Partisipans Paymant"} ${rep.year} <span class="muted">(inflow)</span>`, a.pc ? `−${n2(a.part)}` : `<span class="warn" title="No movement is mapped to Partisipans Paymant in ${rep.year}">0.00 ⚠</span>`)}
      ${row(`= Net outflow`, n2(a.out - a.part), "sub")}
      ${row(`<b>Denominator</b>: ÷ 12 = average month`, n2(a.monthly), "key")}
      ${row(`<b>AVG Pase</b> = ${n2(a.last.close)} / ${n2(a.monthly)}`, `<b>${a.v.toFixed(2)}</b>`, "total")}
      ${a.until ? row(`${day} + ${a.v.toFixed(2)} months`, a.until) : ""}
    </tbody></table>
    <details><summary>Total Outflow ${rep.year} by category (${outs.length})</summary>
      <table class="data avg-calc"><tbody>${outs.map(([c, v]) => row(esc(c), n2(v))).join("")}${row("Total Outflow", n2(a.out), "total")}</tbody></table>
    </details>
    ${a.pc ? `<details><summary>${esc(a.pc.cat)} ${rep.year} by month</summary>
      <table class="data avg-calc"><tbody>${a.pc.m.map((v, i) => (v ? row(MONTHS[i], n2(v)) : "")).join("")}${row("Total", n2(a.part), "total")}</tbody></table>
    </details>` : ""}
    <div class="dlg-actions"><button type="button" class="btn avg-close">Close</button></div>
  </div>`;
  dlg.showModal();
}
$("view-reports").addEventListener("dblclick", (e) => { if (e.target.closest("#avg-page")) { window.getSelection()?.removeAllRanges(); avgPageDrill(); } });
function openingFor(r, f, year) {
  try { const v = localStorage.getItem(`mb_open_${r.id}_${year}`); if (v !== null && v !== "") return { value: Number(v), manual: true }; } catch {}
  const tl = f.tl || rep.cache.cashflow?.tl; // the outflow sheet has no balance: take it from the bank (Cash Flow table)
  return { value: openingAt(tl, `${year}-01`), manual: false };
}

async function renderReports() {
  const el = $("view-reports");
  const r = REPORTS.find((x) => x.id === rep.id);
  const head = `<div class="toolbar"><h2>Reports</h2>
    ${REPORTS.map((x) => `<button class="btn ${x.id === rep.id ? "primary" : ""}" data-report="${x.id}">${esc(x.title)}</button>`).join("")}</div>`;
  if (r.annual) return renderAnnual(el, head);
  if (!rep.cache[r.id]) {
    el.innerHTML = head + `<p class="muted">טוען…</p>`;
    try {
      rep.cache[r.id] = await loadFacts(r);
    } catch (err) { console.error(err); el.innerHTML = head + `<p class="warn">שגיאה בטעינת הדוח</p>`; return; }
  }
  const f = rep.cache[r.id];
  if (f.error) { el.innerHTML = head + `<div class="card empty">${esc(f.error)}</div>`; return; }
  const years = [...new Set(f.facts.map((x) => x.ym.slice(0, 4)))].sort();
  if (!years.length) { el.innerHTML = head + `<div class="card empty">אין בטבלה נתונים עם תאריך/חודש וסכום.</div>`; return; }
  if (!years.includes(rep.year)) rep.year = years[years.length - 1];
  const op = openingFor(r, f, rep.year);
  const M = buildMatrix(f, rep.year, op.manual ? op.value : null, f.tl || rep.cache.cashflow?.tl);
  rep.last = { r, M, f };
  const uncats = [...M.ins, ...M.outs].filter((c) => c.cat === UNCAT).reduce((s, c) => s + M.yearOf(c.m), 0);

  const cells = (arr, cls = "") => arr.map((v, i) => `<td class="num ${cls}${M.has[i] ? "" : " future"}" title="${exact(v)}">${money(v)}</td>`).join("");
  const line = (label, arr, cls, total = true) => `<tr class="${cls}"><td class="lbl">${label}</td>${cells(arr)}<td class="num ytot">${total ? money(M.yearOf(arr.map((v) => v || 0))) : ""}</td></tr>`;
  // FC Monthly (details): categories only, and hovering a category's month lists the transactions behind it (see showTip).
  // Monthly I&O Cycle: no hover; a category opens into names instead.
  const tipCells = (c, type) => !r.details ? cells(c.m) : c.m.map((v, i) => `<td class="num${M.has[i] ? "" : " future"}${c.det[i].length ? " has-tip" : ""}"${c.det[i].length ? ` data-tip="${type}:${i}:${esc(c.cat)}"` : ` title="${exact(v)}"`}>${money(v)}</td>`).join("");
  const catRows = (list, type) => list.map((c) => {
    const key = `${type}:${c.cat}`, isOpen = rep.open.has(key), canOpen = !r.details && f.hasNames && c.names.size;
    const names = isOpen ? [...c.names.entries()].sort((a, b) => M.yearOf(b[1]) - M.yearOf(a[1]))
      .map(([n, m]) => `<tr class="namerow"><td class="lbl">${esc(n)}</td>${cells(m)}<td class="num ytot">${money(M.yearOf(m))}</td></tr>`).join("") : "";
    return `<tr class="catrow${canOpen ? " drill" : ""}${c.cat === UNCAT ? " uncat" : ""}" ${canOpen ? `data-drill="${esc(key)}"` : ""}>
      <td class="lbl">${canOpen ? (isOpen ? "▾ " : "▸ ") : ""}${esc(c.cat)}</td>${tipCells(c, type)}<td class="num ytot">${money(M.yearOf(c.m))}</td></tr>${names}`;
  }).join("");
  const balRow = (label, arr) => `<tr class="bal"><td class="lbl">${label}</td>${arr.map((v, i) => `<td class="num" title="${exact(v)}">${v == null ? "" : Math.round(v).toLocaleString("en-US")}</td>`).join("")}<td></td></tr>`;

  el.innerHTML = head + `<div class="toolbar">
      <label>Year <select id="rep-year">${years.map((y) => `<option${y === rep.year ? " selected" : ""}>${y}</option>`).join("")}</select></label>
      <label title="יתרת הפתיחה של ינואר. ריק = לפי חשבון הבנק (טבלת Cash Flow)">Opening balance
        <input type="text" id="rep-open" dir="ltr" size="12" value="${op.value == null ? "" : exact(op.value)}" placeholder="${op.value == null ? "enter" : ""}">
        <span class="muted">${op.manual ? "(manual)" : op.value == null ? "" : "(from bank)"}</span></label>
      ${avgPage(r, f, M)}
      <span class="grow"></span>
      ${f.hasNames && !r.details ? `<button class="btn" id="rep-expand">${rep.open.size ? "Collapse all" : "Expand all"}</button>` : ""}
      <button class="btn" id="rep-xlsx">⬇ Excel</button>
    </div>
    ${f.swapped ? `<div class="blocked">⚠ בטבלה ${esc(f.ds.name)} יש <b>${f.swapped}</b> שורות שהתאריך שלהן נשמר הפוך (יום וחודש התחלפו, מטעינה ישנה), ולכן היתרות לפי חודש לא נכונות.
      <button class="btn primary" id="rep-fix-dates">🛠 תיקון התאריכים</button></div>` : ""}
    ${M.mismatch.length ? `<p class="warn">⚠ בחודשים ${M.mismatch.map((x) => `${MONTHS[x.i]} (הפרש ${money(x.diff)})`).join(", ")} התנועות בטבלה לא מסתכמות ליתרה של הבנק. ייתכן שיש שורות כפולות או חסרות (למשל קובץ שנטען פעמיים עם "הוספה בלבד"). היתרות בדוח לקוחות מהבנק עצמו.</p>` : ""}
    ${uncats ? `<p class="warn">⚠ ${money(uncats)} ₪ בשנה הזאת בלי Category (שורת Uncategorized). אפשר לסווג אותן בטבלה ${esc(f.mapped ? MOVEMENT_TABLE : r.table)}${f.mapped ? " (קטגוריה לכל תאור תנועה)" : ""}.</p>` : ""}
    ${f.merged ? `<p class="muted">מקור: ${r.sources.map((n) => esc(n === "Cash Flow" ? accountOf(TOPICS.find((t) => t.table === n)).name : n)).join(" + ")}. פירוט הכרטיס מחליף את שורת החיוב של הכרטיס בבנק בכל חודש שיש לכרטיס פירוט, והוא נספר לפי תקופת החיוב. בדביט כל קנייה מותאמת לשורה שלה בבנק ונספרת בחודש החיוב בבנק.${f.unpaired.length ? ` ${f.unpaired.length} עסקאות דביט (${money(f.unpaired.reduce((s, x) => s + x.amt, 0))} ₪) לא נמצאו בתנועות הבנק ולכן לא נספרו: ${f.unpaired.slice(0, 5).map((x) => `${esc(x.det.label)} ${money(x.amt)}`).join(", ")}${f.unpaired.length > 5 ? "…" : ""}.` : ""}${f.missing.length ? ` עדיין לא נטען: ${f.missing.map(esc).join(", ")}.` : ""} ריחוף מעל תא מציג את התנועות שלו.</p>` : ""}
    <div class="report-grid" dir="ltr">
      <div class="table-wrap"><table class="data report"><thead><tr><th class="lbl">Category</th>${MONTHS.map((m) => `<th>${m}</th>`).join("")}<th>Total</th></tr></thead><tbody>
        ${balRow("Opening bank balance", M.open)}
        <tr class="sec"><td class="lbl">Inflows</td><td colspan="13"></td></tr>
        ${catRows(M.ins, "in")}
        ${line("Total inflows", M.tin, "total")}
        <tr class="sec"><td class="lbl">Outflows</td><td colspan="13"></td></tr>
        ${catRows(M.outs, "out")}
        ${line("Total outflows", M.tout, "total")}
        ${line("Net Cashflows", M.net, "total net")}
        ${balRow("Ending bank account balance", M.close)}
      </tbody></table></div>
      <aside class="annual card" dir="ltr">
        <h3>Annual Numbers ${rep.year}</h3>
        <div class="muted">${M.annual.months} months with data</div>
        <h4>Inflow</h4>
        <div class="kv"><span>Average Inflow Monthly</span><b>${money(M.annual.avgIn)}</b></div>
        ${M.ins.map((c) => `<div class="kv"><span>${esc(c.cat)}</span><b>${money(M.yearOf(c.m))}</b></div>`).join("")}
        <h4>Outflow</h4>
        <div class="kv"><span>Average Outflow Monthly</span><b>${money(M.annual.avgOut)}</b></div>
        ${M.outs.map((c) => `<div class="kv"><span>${esc(c.cat)}</span><b>${money(M.yearOf(c.m))}</b></div>`).join("")}
        <div class="kv total"><span>Total Outflow</span><b>${money(M.yearOf(M.tout))}</b></div>
        <h4>Annual Sections Cost</h4>
        ${M.annual.sections.map((s) => `<div class="kv"><span>${esc(s.label)}</span><b>${money(s.value) || "0"}</b></div>`).join("")}
      </aside>
    </div>`;
}

function reportToExcel() {
  const { r, M, f } = rep.last;
  const aoa = [[r.title, rep.year], [], ["Category", ...MONTHS, "Total"]];
  const nums = (arr) => arr.map((v) => (v == null || v === 0 ? null : Math.round(v * 100) / 100));
  const push = (label, arr, total = true) => aoa.push([label, ...nums(arr), total ? Math.round(M.yearOf(arr.map((v) => v || 0)) * 100) / 100 : null]);
  const notes = []; // [row, category] -> each month cell gets a note listing its transactions (like the hover)
  const cats = (list) => list.forEach((c) => {
    notes.push([aoa.length, c]);
    push(c.cat, c.m);
    if (f.hasNames && !r.details) [...c.names.entries()].forEach(([n, m]) => push(`    ${n}`, m));
  });
  push("Opening bank balance", M.open, false);
  aoa.push(["Inflows"]); cats(M.ins); push("Total inflows", M.tin);
  aoa.push(["Outflows"]); cats(M.outs); push("Total outflows", M.tout);
  push("Net Cashflows", M.net); push("Ending bank account balance", M.close, false);
  aoa.push([], ["Annual Numbers"], ["Average Inflow Monthly", Math.round(M.annual.avgIn * 100) / 100], ["Average Outflow Monthly", Math.round(M.annual.avgOut * 100) / 100]);
  aoa.push(["Total Outflow", Math.round(M.yearOf(M.tout) * 100) / 100], [], ["Annual Sections Cost"]);
  M.annual.sections.forEach((s) => aoa.push([s.label, Math.round(s.value * 100) / 100]));
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  for (const k of Object.keys(ws)) { // amounts with thousands separators (row 1 holds the year: leave it)
    if (k[0] === "!" || ws[k].t !== "n" || XLSX.utils.decode_cell(k).r === 0) continue;
    ws[k].z = "#,##0";
  }
  if (r.details) for (const [row, c] of notes) c.det?.forEach((list, i) => { // cell notes: FC Monthly only
    const cell = ws[XLSX.utils.encode_cell({ r: row, c: i + 1 })];
    if (!cell || !list.length) return;
    cell.c = [{ a: "MakomBalev", t: [...list].sort((a, b) => b.amt - a.amt).map((x) => `${x.label} - ${Math.round(x.amt * 100) / 100}`).join("\n") }];
    cell.c.hidden = true;
  });
  ws["!cols"] = [{ wch: 34 }, ...MONTHS.map(() => ({ wch: 11 })), { wch: 12 }];
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, r.title.slice(0, 31));
  XLSX.writeFile(wb, `${r.title} ${rep.year}.xlsx`);
}

$("view-reports").addEventListener("click", (e) => {
  const b = e.target.closest("[data-report]");
  if (b) { rep.id = b.dataset.report; rep.open.clear(); return renderReports(); }
  const d = e.target.closest("[data-drill]");
  if (d) { const k = d.dataset.drill; rep.open.has(k) ? rep.open.delete(k) : rep.open.add(k); return renderReports(); }
  if (e.target.closest("#rep-expand")) {
    const { M } = rep.last;
    if (rep.open.size) rep.open.clear();
    else { M.ins.forEach((c) => rep.open.add(`in:${c.cat}`)); M.outs.forEach((c) => rep.open.add(`out:${c.cat}`)); }
    return renderReports();
  }
  if (e.target.closest("#rep-xlsx")) return reportToExcel();
  const fix = e.target.closest("#rep-fix-dates");
  if (fix) {
    const f = rep.cache[rep.id];
    fix.disabled = true;
    return fixSwappedDates(f.ds).then((n) => { toast(`תוקנו ${n} שורות`); rep.cache = {}; renderReports(); });
  }
});
// hover a category's month: the transactions behind the number (like the cell notes in the Excel)
function showTip(td) {
  const [type, i, ...rest] = td.dataset.tip.split(":");
  const cat = rest.join(":"), M = rep.last?.M;
  const c = M && (type === "in" ? M.ins : M.outs).find((x) => x.cat === cat);
  if (!c) return hideTip();
  const list = [...c.det[+i]].sort((a, b) => b.amt - a.amt); // biggest first, no dates
  const MAX = 25;
  const fmt = (n) => n.toLocaleString("en-US", { maximumFractionDigits: 2 });
  let tip = $("rep-tip");
  if (!tip) { tip = document.createElement("div"); tip.id = "rep-tip"; tip.className = "rep-tip"; document.body.appendChild(tip); }
  tip.innerHTML = `<div class="tip-head">${esc(cat)} · ${MONTHS[+i]} ${esc(rep.year)} · <span dir="ltr">${fmt(c.m[+i])}</span></div>`
    + list.slice(0, MAX).map((x) => `<div class="tip-line"><span class="tip-name">${esc(x.label)}</span><span class="tip-amt" dir="ltr">${fmt(x.amt)}</span></div>`).join("")
    + (list.length > MAX ? `<div class="muted">ועוד ${list.length - MAX} תנועות</div>` : "");
  tip.hidden = false;
  const r = td.getBoundingClientRect(), w = tip.offsetWidth, h = tip.offsetHeight;
  const left = Math.min(Math.max(8, r.left + r.width / 2 - w / 2), innerWidth - w - 8);
  const top = r.bottom + 6 + h > innerHeight ? Math.max(8, r.top - h - 6) : r.bottom + 6;
  tip.style.left = `${left}px`; tip.style.top = `${top}px`;
}
function hideTip() { const t = $("rep-tip"); if (t) t.hidden = true; }
$("view-reports").addEventListener("mouseover", (e) => { const td = e.target.closest("td[data-tip]"); td ? showTip(td) : hideTip(); });
$("view-reports").addEventListener("mouseleave", hideTip);
window.addEventListener("scroll", hideTip, true);
$("view-reports").addEventListener("change", (e) => {
  if (e.target.id === "rep-year") { rep.year = e.target.value; return renderReports(); }
  if (e.target.id === "rep-open") {
    const v = e.target.value.replace(/,/g, "").trim();
    try { if (v === "" || isNaN(Number(v))) localStorage.removeItem(`mb_open_${rep.id}_${rep.year}`); else localStorage.setItem(`mb_open_${rep.id}_${rep.year}`, v); } catch {}
    return renderReports();
  }
});
