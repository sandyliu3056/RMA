/* 採購報表分頁的 Web Worker：AAP PO to ODM（PAP PO Amount／AAP PO Purchase Report）。
 * 讀 Supplier PO 明細（主檔或系統匯出，Excel／CSV／TXT 皆可）、AAP Critical Report、Customer Order Details，
 * 依主檔「公式」工作表的分類規則重算 PO Graph，並依期間列出供應商、專案、PO-Type、料號。
 * 不需要 Pyodide；檔案只在瀏覽器裡處理，不會上傳。
 * 訊息：主畫面 → {id, cmd, args}；回覆 {id, ok, result | error}；進度 {type:"log", msg}
 * cmd：init {xlsxUrl, v}｜load {kind, files:[{name, buf}]}｜clear {kind}｜compute {period}｜export {period} */
let READY = false;
const S = { po: null, crit: null, cust: null };

// ------------------------------------------------------------ 規則（與主檔一致）
// 階段分類：主檔「公式」工作表的 IFS，依序判斷；比對不分大小寫（Excel 的 = 也不分）
const SUB_MP = new Set(["bs-npi", "bs-f", "bs-n", "bs-nr", "bs-obs", "fcst-r", "non-fcst", "npro-bml", "npro-npi", "pro-monthly", "pro-npi"]);
const SUB_AFTER = new Set(["ltb", "npro-aml", "npro-ppb1", "npro-ppb2", "poreturn", "pro-last"]);
const SUB_TNG = new Set(["tng", "tng-last", "tng-ltb", "tng-monthly", "tng-npi"]);
function category(status, sub, wh, price) {
  const s = sub.toLowerCase(), w = wh.toLowerCase().replace(/\s+/g, "");
  if (status.toUpperCase() === "CANCELLED") return "CANCELLED";
  if (s === "tng" && w === "hubfoc") return "FOC";
  if (s === "tng" && w === "hubquality") return "Quality FOC";
  if (s === "special support" && w === "hubcte") return "CTE";
  if (SUB_TNG.has(s)) return "CTE";
  if (s === "foc") return "FOC";
  if (s === "quality") return "Quality FOC";
  if (SUB_MP.has(s)) return "MP";
  if (SUB_AFTER.has(s)) return "After MP";
  if (s === "special support") return price !== 0 ? "After MP" : "Check";
  return "?";
}
// Central：三家 ODM（依供應商名稱，與 PO Graph 公式相同）；料號前三碼 NB. = 主機板（MBO）、6M. = 面板模組（LCM）
const CENTRAL = new Set(["compal electronics inc.", "quanta computer inc.", "hua qin telecom hong kong ltd"]);
const COLS = ["Central MBO MP", "Central MBO After MP", "Central LCM MP", "Central LCM After MP", "Central MBO", "Central LCM",
              "Central Total", "CTE", "Others", "AAP PO To ODM", "CTE %", "Central %"];
const MON = ["Jan.", "Feb.", "Mar.", "Apr.", "May.", "Jun.", "Jul.", "Aug.", "Sep.", "Oct.", "Nov.", "Dec."];

function log(msg) { self.postMessage({ type: "log", msg }); }

self.onmessage = (ev) => {
  const { id, cmd, args } = ev.data;
  try {
    if (cmd === "init") {
      if (!READY) { importScripts(args.xlsxUrl); importScripts("tabular.js?v=" + (args.v || "")); READY = true; }
      self.postMessage({ id, ok: true, result: true }); return;
    }
    let result;
    if (cmd === "load") result = load(args);
    else if (cmd === "clear") { S[args.kind] = null; result = true; }
    else if (cmd === "compute") result = compute(args);
    else if (cmd === "export") result = exportXlsx(args);
    else throw new Error("unknown command " + cmd);
    self.postMessage({ id, ok: true, result }, result && result.buf ? [result.buf] : []);
  } catch (e) {
    self.postMessage({ id, ok: false, error: (e && e.message) || String(e) });
  }
};

// ------------------------------------------------------------ 共用
const norm = (s) => String(s == null ? "" : s).toLowerCase().replace(/[^a-z0-9]/g, "");
const str = (v) => (v == null ? "" : String(v).trim());
const num = (v) => {
  if (typeof v === "number") return isFinite(v) ? v : 0;
  if (v == null || v === "") return 0;
  let s = String(v).trim().replace(/[,$\s]/g, "");
  if (/^\(.*\)$/.test(s)) s = "-" + s.slice(1, -1);
  const n = Number(s); return isFinite(n) ? n : 0;
};
function ymdOf(v) {
  if (v == null || v === "") return null;
  if (typeof v === "number") { if (v < 20000 || v > 80000) return null; const d = XLSX.SSF.parse_date_code(v); return d ? [d.y, d.m, d.d] : null; }
  if (v instanceof Date) return isNaN(v) ? null : [v.getFullYear(), v.getMonth() + 1, v.getDate()];
  const s = String(v).trim();
  let m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (m) return [+m[1], +m[2], +m[3]];
  m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})/);
  if (m) { const a = +m[1], b = +m[2]; return a > 12 ? [+m[3], b, a] : [+m[3], a, b]; }
  m = s.match(/^(\d{4})(\d{2})(\d{2})$/);
  if (m) return [+m[1], +m[2], +m[3]];
  return null;
}
const dayNo = (y, m, d) => Math.round(Date.UTC(y, m - 1, d) / 864e5);
const ofDay = (n) => { const d = new Date(n * 864e5); return [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()]; };
const iso = (n) => { const [y, m, d] = ofDay(n); return `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`; };
const md = (n) => { const [, m, d] = ofDay(n); return `${m}/${d}`; };
const dow = (n) => (new Date(n * 864e5).getUTCDay() + 6) % 7;   // 0 = 週一 … 6 = 週日

function sheetRows(wb, name) {
  return XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: null, blankrows: false });
}
function findHeader(rows, need) {
  for (let i = 0; i < Math.min(rows.length, 30); i++) {
    const keys = new Set((rows[i] || []).map(norm));
    if (need.every((k) => keys.has(k))) return i;
  }
  return -1;
}
function colMap(row) { const m = {}; (row || []).forEach((h, i) => { const k = norm(h); if (k && !(k in m)) m[k] = i; }); return m; }

/* 讀一個檔案：文字檔交給 tabular.js；Excel 先用前 30 列找含必要欄位的工作表（prefer 的工作表名稱優先），再讀整張 */
function readAny(buf, name, need, prefer) {
  const u8 = new Uint8Array(buf);
  if (TAB.isText(u8)) {
    const t = TAB.readText(u8);
    const hr = findHeader(t.rows, need);
    if (hr < 0) throw new Error(`${name}：找不到欄位 ${need.join("、")}（請確認是正確的檔案）`);
    return { rows: t.rows, hr, sheet: "", fmt: `${t.encoding}／${TAB.DELIM_NAME[t.delim] || t.delim}` };
  }
  const probe = XLSX.read(u8, { type: "array", bookSheets: true });
  const names = probe.SheetNames;
  const first = names.filter((n) => prefer.some((re) => re.test(n)));
  for (const n of [...first, ...names.filter((n) => !first.includes(n))]) {
    const head = XLSX.read(u8, { type: "array", sheets: [n], sheetRows: 30, dense: true });
    if (!head.Sheets[n]) continue;
    const hr = findHeader(sheetRows(head, n), need);
    if (hr < 0) continue;
    const wb = XLSX.read(u8, { type: "array", sheets: [n], dense: true });
    return { rows: sheetRows(wb, n), hr, sheet: n, fmt: "Excel", names, u8 };
  }
  throw new Error(`${name}：每張工作表都找不到欄位 ${need.join("、")}`);
}

// ------------------------------------------------------------ 讀檔
function load({ kind, files }) {
  if (kind === "po") return loadPo(files);
  if (kind === "crit") return loadCrit(files[0]);
  if (kind === "cust") return loadCust(files[0]);
  throw new Error("unknown kind " + kind);
}

const PO_NEED = ["ponbr", "partno", "poorderdate", "totalpocost", "suppliername", "subtype", "postatus"];
function loadPo(files) {
  const parts = [];
  let graph = null;
  for (const f of files) {
    log(`讀取 ${f.name}…`);
    const r = readAny(f.buf, f.name, PO_NEED, [/supplier\s*po/i, /to\s*today/i]);
    const c = colMap(r.rows[r.hr]);
    const g = (row, k) => (c[k] == null ? null : row[c[k]]);
    const out = [];
    let dmin = Infinity, dmax = -Infinity, noDate = 0, noDateAmt = 0;
    for (let i = r.hr + 1; i < r.rows.length; i++) {
      const row = r.rows[i]; if (!row) continue;
      const po = str(g(row, "ponbr")); if (!po) continue;
      const amt = num(g(row, "totalpocost"));
      const ymd = ymdOf(g(row, "poorderdate"));
      if (!ymd) { noDate++; noDateAmt += amt; continue; }
      const day = dayNo(...ymd);
      if (day < dmin) dmin = day; if (day > dmax) dmax = day;
      const part = str(g(row, "partno")), sup = str(g(row, "suppliername")), sub = str(g(row, "subtype"));
      const status = str(g(row, "postatus")), wh = str(g(row, "warehouse")), price = num(g(row, "pocost"));
      out.push({
        day, po, line: str(g(row, "lineitem")), part, sup, code: str(g(row, "suppliercode")), sub, status, wh, price, amt,
        item: str(g(row, "itemtype")), desc: str(g(row, "shortdescription")), qty: num(g(row, "orderqtyinpo")), bal: num(g(row, "balanceqtyinpo")),
        cat: category(status, sub, wh, price), cen: CENTRAL.has(sup.toLowerCase()), rank: part.slice(0, 3).toUpperCase(),
      });
    }
    // 主檔的 PO Graph 工作表（有的話）：拿來核對
    if (r.names && !graph) {
      const gname = r.names.find((n) => /^PO\s*Graph/i.test(n) && !/舊/.test(n)) || r.names.find((n) => /^PO\s*Graph/i.test(n));
      if (gname) {
        try {
          const wb = XLSX.read(r.u8, { type: "array", sheets: [gname], dense: true });
          graph = parseGraph(sheetRows(wb, gname), gname, f.name);
        } catch (e) { log(`PO Graph 讀取失敗：${e.message}`); }
      }
    }
    parts.push({ name: f.name, sheet: r.sheet, fmt: r.fmt, hr: r.hr + 1, rows: out, dmin, dmax, noDate, noDateAmt });
  }
  // 多個檔案：同一 PO、同一 LineItem、同一料號只留一筆，以資料日期較新的檔案為準
  parts.sort((a, b) => a.dmax - b.dmax);
  const map = new Map();
  let dup = 0, idx = 0;
  for (const p of parts) for (const row of p.rows) {
    const k = row.line ? `${row.po}|${row.line}|${row.part}` : `${row.po}|${row.part}|${row.day}|${row.qty}|${row.amt}|${idx++}`;
    if (map.has(k)) dup++;
    map.set(k, row);
  }
  const rows = [...map.values()];
  if (!rows.length) throw new Error("沒有讀到任何 PO 明細列");
  S.po = { rows, files: parts.map(({ rows: rr, ...x }) => Object.assign(x, { n: rr.length })), dup: files.length > 1 ? dup : 0, graph };
  const dmax = Math.max(...parts.map((p) => p.dmax)), dmin = Math.min(...parts.map((p) => p.dmin));
  return { files: S.po.files.map((p) => ({ name: p.name, sheet: p.sheet, fmt: p.fmt, hr: p.hr, n: p.n, from: iso(p.dmin), to: iso(p.dmax) })),
           rows: rows.length, from: iso(dmin), to: iso(dmax), dup: S.po.dup, graph: graph ? graph.sheet : "", periods: periods(dmax, dmin) };
}

function parseGraph(rows, sheet, file) {
  const hr = rows.findIndex((r) => r && r.some((v) => norm(v) === "aappotoodm"));
  if (hr < 0) return null;
  const c = colMap(rows[hr]);
  const out = {};
  for (let i = hr + 1; i < rows.length; i++) {
    const r = rows[i] || [];
    const lab = str(r[0]); if (!lab) continue;
    const rec = {};
    for (const k of COLS) { const j = c[norm(k)]; if (j != null && typeof r[j] === "number") rec[k] = r[j]; }
    if (rec["AAP PO To ODM"] != null) out[lab] = rec;
  }
  return { sheet, file, rows: out };
}

const CRIT_NEED = ["partnumber", "topmostpn", "project"];
function loadCrit(f) {
  log(`讀取 ${f.name}…`);
  const r = readAny(f.buf, f.name, CRIT_NEED, [/critical/i]);
  const c = colMap(r.rows[r.hr]);
  const g = (row, k) => (c[k] == null ? null : str(row[c[k]]));
  const map = new Map();
  for (let i = r.hr + 1; i < r.rows.length; i++) {
    const row = r.rows[i]; if (!row) continue;
    const part = g(row, "partnumber"); if (!part) continue;
    const rec = { top: g(row, "topmostpn"), proj: g(row, "project"), odm: g(row, "odm"), stage: g(row, "stagecurrent"), desc: g(row, "description") };
    const old = map.get(part);
    if (!old || (!old.proj && rec.proj)) map.set(part, rec);
  }
  S.crit = { name: f.name, fmt: r.fmt, sheet: r.sheet, map };
  return { name: f.name, fmt: r.fmt, sheet: r.sheet, parts: map.size };
}

const CUST_NEED = ["customercode", "ordernumber", "partnumber", "linetotal"];
function loadCust(f) {
  log(`讀取 ${f.name}…`);
  const r = readAny(f.buf, f.name, CUST_NEED, [/customer\s*order/i]);
  const c = colMap(r.rows[r.hr]);
  const g = (row, k) => (c[k] == null ? null : row[c[k]]);
  const out = [];
  let dmin = Infinity, dmax = -Infinity;
  for (let i = r.hr + 1; i < r.rows.length; i++) {
    const row = r.rows[i]; if (!row) continue;
    const ns = str(g(row, "customercode")); if (!ns) continue;
    const ymd = ymdOf(g(row, "orderdate")); const day = ymd ? dayNo(...ymd) : null;
    if (day != null) { if (day < dmin) dmin = day; if (day > dmax) dmax = day; }
    out.push({ ns, nsName: str(g(row, "customername")), order: str(g(row, "ordernumber")), day, type: str(g(row, "ordertype")),
               part: str(g(row, "partnumber")), desc: str(g(row, "partdescription")), item: str(g(row, "itemtype")), qty: num(g(row, "orderqty")),
               amt: num(g(row, "linetotal")), status: str(g(row, "orderstatus")), subject: str(g(row, "subject")), src: str(g(row, "sourcing")) });
  }
  S.cust = { name: f.name, fmt: r.fmt, sheet: r.sheet, rows: out, from: isFinite(dmin) ? iso(dmin) : "", to: isFinite(dmax) ? iso(dmax) : "" };
  return { name: f.name, fmt: r.fmt, sheet: r.sheet, rows: out.length, from: S.cust.from, to: S.cust.to };
}

// ------------------------------------------------------------ 期間
/* 選單：最近 8 個完整週（週一到週日）、今年與去年的月份、季、年；預設是資料日期之前最後一個完整週 */
function periods(dmax, dmin) {
  const list = [];
  const lastSun = dmax - ((dow(dmax) + 1) % 7);   // 資料日期當天或之前的週日
  for (let i = 0; i < 8; i++) {
    const to = lastSun - 7 * i, from = to - 6;
    if (to < dmin) break;
    list.push({ key: `${from}:${to}`, label: `${md(from)}-${md(to)}`, group: "week" });
  }
  // 本週到目前為止（資料日期不是週日時）
  if (dow(dmax) !== 6) list.unshift({ key: `${lastSun + 1}:${dmax}`, label: lastSun + 1 === dmax ? md(dmax) : `${md(lastSun + 1)}-${md(dmax)}`, group: "week", partial: true });
  const [y1] = ofDay(dmax), [y0] = ofDay(dmin);
  for (let y = y1; y >= Math.max(y0, y1 - 1); y--) {
    for (let m = 12; m >= 1; m--) {
      const from = dayNo(y, m, 1), to = dayNo(y, m + 1, 1) - 1;
      if (from > dmax || to < dmin) continue;
      list.push({ key: `${from}:${Math.min(to, dmax)}`, label: `${y} ${MON[m - 1]}`, group: "month" });
    }
  }
  for (let y = y1; y >= Math.max(y0, y1 - 1); y--) {
    for (let q = 4; q >= 1; q--) {
      const from = dayNo(y, q * 3 - 2, 1), to = dayNo(y, q * 3 + 1, 1) - 1;
      if (from > dmax || to < dmin) continue;
      list.push({ key: `${from}:${Math.min(to, dmax)}`, label: `${y} Q${q}`, group: "quarter" });
    }
  }
  for (let y = y1; y >= y0; y--) list.push({ key: `${Math.max(dayNo(y, 1, 1), dmin)}:${Math.min(dayNo(y, 12, 31), dmax)}`, label: `${y}`, group: "year" });
  const def = list.find((p) => p.group === "week" && !p.partial) || list[0];
  return { list, def: def.key };
}

// ------------------------------------------------------------ 計算
function blank() { return { mboMP: 0, mboAMP: 0, lcmMP: 0, lcmAMP: 0, cte: 0, tot: 0 }; }
function add(v, r) {
  v.tot += r.amt;
  if (r.cat === "CTE") v.cte += r.amt;
  if (r.cen && (r.cat === "MP" || r.cat === "After MP")) {
    if (r.rank === "NB.") { if (r.cat === "MP") v.mboMP += r.amt; else v.mboAMP += r.amt; }
    else if (r.rank === "6M.") { if (r.cat === "MP") v.lcmMP += r.amt; else v.lcmAMP += r.amt; }
  }
}
function full(v, div) {
  const k = div || 1;
  const a = { mboMP: v.mboMP / k, mboAMP: v.mboAMP / k, lcmMP: v.lcmMP / k, lcmAMP: v.lcmAMP / k, cte: v.cte / k, tot: v.tot / k };
  a.mbo = a.mboMP + a.mboAMP; a.lcm = a.lcmMP + a.lcmAMP; a.cen = a.mbo + a.lcm; a.oth = a.tot - a.cen - a.cte;
  a.ctePct = a.tot ? a.cte / a.tot : 0; a.cenPct = a.tot ? a.cen / a.tot : 0;
  return a;
}
const asCols = (a) => [a.mboMP, a.mboAMP, a.lcmMP, a.lcmAMP, a.mbo, a.lcm, a.cen, a.cte, a.oth, a.tot, a.ctePct, a.cenPct];

function compute({ period }) {
  if (!S.po) throw new Error("請先選 Supplier PO 明細檔");
  const rows = S.po.rows;
  const byDay = new Map();
  let dmin = Infinity, dmax = -Infinity;
  for (const r of rows) {
    let v = byDay.get(r.day); if (!v) byDay.set(r.day, (v = blank()));
    add(v, r);
    if (r.day < dmin) dmin = r.day; if (r.day > dmax) dmax = r.day;
  }
  const sum = (from, to) => { const v = blank(); for (const [d, x] of byDay) if (d >= from && d <= to) for (const k in v) v[k] += x[k]; return v; };
  const [cy, cm] = ofDay(dmax), [y0] = ofDay(dmin);

  // PO Graph：歷年 TTL／季平均／月平均，今年的季、月，與本月（月初幾天時含上月）的週
  const graph = [];
  const push = (label, kind, from, to, v, div) => graph.push({ label, kind, from: iso(from), to: iso(to), v: full(v, div) });
  for (let y = y0; y < cy; y++) {
    const from = dayNo(y, 1, 1), to = dayNo(y, 12, 31), v = sum(from, to);
    push(`${y} TTL`, "year", from, to, v); push(`${y} Average (Q)`, "avgq", from, to, v, 4); push(`${y} Average (M)`, "avgm", from, to, v, 12);
  }
  push(`${cy} TTL`, "ytd", dayNo(cy, 1, 1), dmax, sum(dayNo(cy, 1, 1), dmax));
  for (let q = 1; q <= Math.ceil(cm / 3); q++) { const from = dayNo(cy, q * 3 - 2, 1), to = Math.min(dayNo(cy, q * 3 + 1, 1) - 1, dmax); push(`${cy} Q${q}`, "q", from, to, sum(from, to)); }
  const weeksOf = (y, m) => {
    const first = dayNo(y, m, 1), last = Math.min(dayNo(y, m + 1, 1) - 1, dmax);
    const out = [];
    let s = first;
    // 月初若是週六、週日，併入下一週（例：11/1 週日 → 11/1-11/8）
    let e = s + (6 - dow(s)); if (dow(s) >= 5) e += 7;
    while (s <= last) { const to = Math.min(e, last); out.push([s, to]); s = to + 1; e = s + 6; }
    return out;
  };
  const showPrev = dmax - dayNo(cy, cm, 1) < 7;
  for (let m = 1; m <= cm; m++) {
    const from = dayNo(cy, m, 1), to = Math.min(dayNo(cy, m + 1, 1) - 1, dmax);
    push(`${cy} ${MON[m - 1]}`, "m", from, to, sum(from, to));
    if (m === cm || (showPrev && m === cm - 1)) for (const [a, b] of weeksOf(cy, m)) push(a === b ? md(a) : `${md(a)}-${md(b)}`, "w", a, b, sum(a, b));
  }
  if (showPrev && cm === 1) for (const [a, b] of weeksOf(cy - 1, 12)) graph.splice(graph.findIndex((g) => g.label === `${cy} TTL`), 0, { label: `${md(a)}-${md(b)}`, kind: "w", from: iso(a), to: iso(b), v: full(sum(a, b)) });

  // 選定期間
  const P = periods(dmax, dmin);
  const sel = P.list.find((p) => p.key === period) || P.list.find((p) => p.key === P.def);
  const [pf, pt] = sel.key.split(":").map(Number);
  const len = pt - pf + 1;
  const pv = full(sum(pf, pt));
  let prevKey = null, prevLabel = "";
  if (sel.group === "week") { prevKey = [pf - 7, pt - 7]; prevLabel = `${md(pf - 7)}-${md(pt - 7)}`; }
  else if (sel.group === "month") { const [y, m] = ofDay(pf); const a = dayNo(y, m - 1, 1); prevKey = [a, a + (pt - pf)]; prevLabel = `${ofDay(a)[0]} ${MON[ofDay(a)[1] - 1]}`; }
  else if (sel.group === "quarter") { const [y, m] = ofDay(pf); const a = dayNo(y, m - 3, 1); prevKey = [a, a + (pt - pf)]; const [ay, am] = ofDay(a); prevLabel = `${ay} Q${Math.ceil(am / 3)}`; }
  else if (sel.group === "year") { const [y] = ofDay(pf); const a = dayNo(y - 1, 1, 1); prevKey = [a, a + (pt - pf)]; prevLabel = `${y - 1}`; }
  const prev = prevKey && prevKey[1] >= dmin ? full(sum(prevKey[0], prevKey[1])).tot : null;

  // KPI：本月累計 vs 去年月平均、年累計 vs 去年同期
  const mtdFrom = dayNo(cy, cm, 1), mtd = full(sum(mtdFrom, dmax));
  const ly = cy - 1 >= y0 ? full(sum(dayNo(cy - 1, 1, 1), dayNo(cy - 1, 12, 31))).tot : null;
  const ytd = full(sum(dayNo(cy, 1, 1), dmax)).tot;
  const lyYtd = cy - 1 >= y0 ? full(sum(dayNo(cy - 1, 1, 1), dayNo(cy - 1, 1, 1) + (dmax - dayNo(cy, 1, 1)))).tot : null;

  // 期間明細：供應商、專案、PO-Type、料號
  const crit = S.crit && S.crit.map;
  const projOf = (part) => {
    if (!crit) return null;
    const a = crit.get(part);
    if (a && a.proj) return a.proj;
    if (a && a.top && crit.get(a.top) && crit.get(a.top).proj) return crit.get(a.top).proj;
    return "";
  };
  const topOf = (part) => { const a = crit && crit.get(part); return a && a.top ? a.top : part; };
  const inP = rows.filter((r) => r.day >= pf && r.day <= pt);
  const group = (list, keyFn, extra) => {
    const m = new Map();
    for (const r of list) {
      const k = keyFn(r);
      const o = m.get(k) || { key: k, amt: 0, lines: 0, sup: new Map() };
      o.amt += r.amt; if (r.amt) o.lines++;
      o.sup.set(r.sup, (o.sup.get(r.sup) || 0) + r.amt);
      if (extra) extra(o, r);
      m.set(k, o);
    }
    return [...m.values()].sort((a, b) => b.amt - a.amt).map((o) => {
      const s = [...o.sup.entries()].sort((a, b) => b[1] - a[1])[0];
      return Object.assign(o, { mainSup: s ? s[0] : "", sup: undefined });
    });
  };
  const tot = pv.tot;
  const sup = group(inP, (r) => r.sup || "(blank)", (o, r) => { o.cen = r.cen; });
  const proj = crit ? group(inP, (r) => projOf(r.part) || "", null) : null;
  const sub = group(inP, (r) => r.sub || "(blank)", (o, r) => { o.cat = r.cat; });
  const partsG = group(inP, (r) => r.part, (o, r) => { o.qty = (o.qty || 0) + r.qty; o.desc = o.desc || r.desc; o.item = o.item || r.item; });
  for (const p of partsG) p.proj = crit ? projOf(p.key) : null;

  // Q_Project：最近一個已結束的季，前 6 大專案
  let qp = null;
  if (crit) {
    const q = Math.ceil(cm / 3) - 1;
    const qy = q === 0 ? cy - 1 : cy, qq = q === 0 ? 4 : q;
    const from = dayNo(qy, qq * 3 - 2, 1), to = dayNo(qy, qq * 3 + 1, 1) - 1;
    const list = rows.filter((r) => r.day >= from && r.day <= to);
    const qt = list.reduce((s, r) => s + r.amt, 0);
    const g = group(list, (r) => projOf(r.part) || "", null);
    const found = g.filter((x) => x.key);
    const missing = g.find((x) => !x.key);
    qp = { label: `${qy} Q${qq}`, from: iso(from), to: iso(to), total: qt, top: found.slice(0, 6), found: found.reduce((s, x) => s + x.amt, 0), missing: missing ? missing.amt : 0 };
  }

  // 檢查
  const checks = [];
  for (const f of S.po.files) checks.push({ level: "info", key: "chk_file", args: [f.name, f.sheet || f.fmt, f.n.toLocaleString(), iso(f.dmin), iso(f.dmax)] });
  if (S.po.dup) checks.push({ level: "info", key: "chk_dup", args: [S.po.dup.toLocaleString()] });
  const nd = S.po.files.reduce((s, f) => s + f.noDate, 0);
  if (nd) checks.push({ level: "warn", key: "chk_nodate", args: [nd, fmt0(S.po.files.reduce((s, f) => s + f.noDateAmt, 0))] });
  const unk = {}, chk = { n: 0, amt: 0 };
  for (const r of rows) {
    if (r.cat === "?") unk[r.sub || "(blank)"] = (unk[r.sub || "(blank)"] || 0) + r.amt;
    if (r.cat === "Check") { chk.n++; chk.amt += r.amt; }
  }
  if (Object.keys(unk).length) checks.push({ level: "warn", key: "chk_unknown", args: [Object.entries(unk).map(([k, v]) => `${k}（${fmt0(v)}）`).join("、")] });
  if (chk.n) checks.push({ level: "warn", key: "chk_special0", args: [chk.n] });
  const cenNames = new Set(rows.filter((r) => r.cen).map((r) => r.sup));
  checks.push({ level: "info", key: "chk_central", args: [[...cenNames].join("、") || "-"] });
  if (crit) {
    const hit = inP.filter((r) => projOf(r.part)).reduce((s, r) => s + r.amt, 0);
    checks.push({ level: hit / (tot || 1) < 0.8 ? "warn" : "info", key: "chk_crit", args: [S.crit.name, S.crit.map.size.toLocaleString(), pct1(tot ? hit / tot : 0)] });
  }

  // 與主檔 PO Graph 核對（同一列名）
  let cmp = null;
  const G = S.po.graph;
  if (G) {
    cmp = graph.filter((g) => G.rows[g.label]).map((g) => {
      const m = G.rows[g.label];
      return { label: g.label, kind: g.kind, mine: g.v.tot, master: m["AAP PO To ODM"], mineCte: g.v.cte, masterCte: m.CTE, mineCen: g.v.cen, masterCen: m["Central Total"] };
    });
    // 週列不一致才警示（週報用的數字）；月、年列多為系統轉換前貼上的數值，不一致屬正常
    const bad = cmp.filter((x) => Math.abs(x.mine - x.master) >= 1);
    const badW = bad.filter((x) => x.kind === "w");
    checks.push({ level: badW.length ? "warn" : bad.length ? "info" : "ok", key: bad.length ? "chk_graph_diff" : "chk_graph_ok", args: [G.sheet.trim(), cmp.length, bad.length] });
  }

  // Customer Order Details
  let cust = null;
  if (S.cust) {
    const C = S.cust.rows;
    const g = (keyFn, extra) => {
      const m = new Map();
      for (const r of C) { const k = keyFn(r); const o = m.get(k) || { key: k, amt: 0, lines: 0, orders: new Set(), qty: 0 }; o.amt += r.amt; o.lines++; o.qty += r.qty; o.orders.add(r.order); if (extra) extra(o, r); m.set(k, o); }
      return [...m.values()].sort((a, b) => b.amt - a.amt || b.lines - a.lines).map((o) => Object.assign(o, { orders: o.orders.size }));
    };
    const total = C.reduce((s, r) => s + r.amt, 0);
    cust = {
      name: S.cust.name, from: S.cust.from, to: S.cust.to, total, lines: C.length, orders: new Set(C.map((r) => r.order)).size,
      foc: C.filter((r) => /foc/i.test(r.type)).length,
      ns: g((r) => r.ns, (o, r) => { o.name = o.name || r.nsName; }),
      subject: g((r) => r.subject || "(blank)"),
      type: g((r) => r.type || "(blank)"),
      item: g((r) => r.item || "(blank)").slice(0, 10),
      parts: g((r) => r.part, (o, r) => { o.desc = o.desc || r.desc; o.proj = crit ? projOf(r.part) : null; }).slice(0, 15),
      proj: crit ? g((r) => projOf(r.part) || "").slice(0, 10) : null,
    };
  }

  return {
    from: iso(dmin), to: iso(dmax), rows: rows.length, graph, cols: COLS,
    period: { key: sel.key, label: sel.label, group: sel.group, partial: !!sel.partial, from: iso(pf), to: iso(pt), days: len, v: pv, prev, prevLabel },
    periods: P,
    kpi: { mtd: mtd.tot, mtdLabel: `${cy} ${MON[cm - 1]}`, lyAvgM: ly != null ? ly / 12 : null, ly: cy - 1, ytd, lyYtd },
    sup, proj, sub, parts: partsG.slice(0, 15), qp, checks, cmp, cust,
    hasCrit: !!crit, critName: S.crit ? S.crit.name : "",
  };
}
const fmt0 = (v) => Math.round(v).toLocaleString("en-US");
const pct1 = (v) => (v * 100).toFixed(1) + "%";

// ------------------------------------------------------------ 匯出 Excel
function exportXlsx({ sheets, name, detail }) {
  const wb = XLSX.utils.book_new();
  for (const s of sheets) {
    const ws = XLSX.utils.aoa_to_sheet(s.rows);
    ws["!cols"] = (s.rows[0] || []).map((h, i) => ({ wch: Math.min(50, Math.max(10, ...s.rows.slice(0, 80).map((r) => String(r[i] == null ? "" : r[i]).length + 2))) }));
    if (s.pctCols) for (let r = 1; r < s.rows.length; r++) for (const c of s.pctCols) { const cell = ws[XLSX.utils.encode_cell({ r, c })]; if (cell && typeof cell.v === "number") cell.z = "0.0%"; }
    if (s.numCols) for (let r = 1; r < s.rows.length; r++) for (const c of s.numCols) { const cell = ws[XLSX.utils.encode_cell({ r, c })]; if (cell && typeof cell.v === "number") cell.z = "#,##0"; }
    XLSX.utils.book_append_sheet(wb, ws, s.name.slice(0, 31));
  }
  if (detail && S.po) {
    const crit = S.crit && S.crit.map;
    const head = ["POOrderDate", "PONbr", "LineItem", "PartNo", "SupplierName", "SubType", "Warehouse", "POStatus", "Category", "Central", "Part Rank", "Topmost PN", "Project", "Total PO Cost"];
    const aoa = [head];
    for (const r of [...S.po.rows].sort((a, b) => a.day - b.day || (a.po < b.po ? -1 : 1))) {
      const c = crit && crit.get(r.part);
      const top = c && c.top ? c.top : r.part;
      const proj = crit ? (c && c.proj) || (c && c.top && crit.get(c.top) && crit.get(c.top).proj) || "" : "";
      aoa.push([iso(r.day), r.po, r.line, r.part, r.sup, r.sub, r.wh, r.status, r.cat, r.cen ? "Y" : "", r.rank, top, proj, Math.round(r.amt * 100) / 100]);
    }
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws["!cols"] = head.map((h) => ({ wch: Math.max(12, h.length + 2) }));
    ws["!autofilter"] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: aoa.length - 1, c: head.length - 1 } }) };
    XLSX.utils.book_append_sheet(wb, ws, detail.slice(0, 31));
  }
  const out = XLSX.write(wb, { type: "array", bookType: "xlsx", compression: true });
  return { buf: out.buffer || out, name };
}
