/* 採購報表分頁的 Web Worker：AAP PO to ODM（PAP PO Amount／AAP PO Purchase Report）。
 * 匯入 Supplier PO 明細（主檔或系統匯出）、AAP Critical Report、Customer Order Details，Excel／CSV／TXT 皆可，
 * 依欄位自動辨識檔案類型；每次匯入存進這台電腦瀏覽器的 IndexedDB（不會上傳），下次開啟自動載入。
 * 合併規則：同一份檔案（內容相同）不重複匯入；PO 明細以 PO＋LineItem＋料號為鍵、Customer Order 以訂單號＋料號為鍵，
 * 重複的列只算一次，以資料日期較新的匯入為準；Critical Report 只保留最新一份。
 * 依主檔「公式」工作表的分類規則重算 PO Graph，並依期間列出供應商、專案、PO-Type、料號。不需要 Pyodide。
 * 訊息：主畫面 → {id, cmd, args}；回覆 {id, ok, result | error}；進度 {type:"log", msg}
 * cmd：init {xlsxUrl, v}｜import {files:[{name, buf, size}]}｜remove {id}｜clear {}｜compute {period}｜export {sheets, name, detail} */
let READY = false;
const S = { po: null, crit: null, cust: null };
let IMP = [];          // 所有匯入（含列資料）
let STORE_OK = true;   // IndexedDB 可用

// ------------------------------------------------------------ 規則（預設與主檔一致；畫面上可新增、刪除、修改，存在 localStorage，每次計算時傳進來）
// 階段規則：主檔「公式」工作表的 IFS，依序判斷，第一條符合的為準；比對不分大小寫（Excel 的 = 也不分）。
// PO Graph 用到的階段名稱：MP、After MP（Central 只算這兩種）、CTE；其他名稱都計入 Others。
const DEFAULT_RULES = {
  stage: [
    { status: "CANCELLED", sub: "", wh: "", price: "", cat: "CANCELLED" },
    { status: "", sub: "TnG", wh: "HUBFOC", price: "", cat: "FOC" },
    { status: "", sub: "TnG", wh: "HUBQuality", price: "", cat: "Quality FOC" },
    { status: "", sub: "Special Support", wh: "HUBCTE", price: "", cat: "CTE" },
    { status: "", sub: "TnG、TnG-Last、TnG-LTB、TnG-Monthly、TnG-NPI", wh: "", price: "", cat: "CTE" },
    { status: "", sub: "FOC", wh: "", price: "", cat: "FOC" },
    { status: "", sub: "Quality", wh: "", price: "", cat: "Quality FOC" },
    { status: "", sub: "BS-NPI、BS-F、BS-N、BS-NR、BS-OBS、FCST-R、Non-FCST、Npro-BML、Npro-NPI、Pro-Monthly、Pro-NPI", wh: "", price: "", cat: "MP" },
    { status: "", sub: "LTB、Npro-AML、Npro-PPB1、Npro-PPB2、PORETURN、Pro-last", wh: "", price: "", cat: "After MP" },
    { status: "", sub: "Special Support", wh: "", price: "nz", cat: "After MP" },
    { status: "", sub: "Special Support", wh: "", price: "z", cat: "Check" },
  ],
  // Central：三家 ODM（依供應商名稱，與 PO Graph 公式相同）
  central: ["COMPAL ELECTRONICS INC.", "QUANTA COMPUTER INC.", "HUA QIN TELECOM HONG KONG LTD"],
  // 料號開頭：NB. = 主機板（MBO）、6M. = 面板模組（LCM）
  mbo: ["NB."], lcm: ["6M."],
};
const listOf = (v) => (Array.isArray(v) ? v : String(v || "").split(/[、,，;；]/)).map((x) => String(x).trim()).filter(Boolean);
let RULES = null, RULES_KEY = null;
function setRules(rules) {
  const R = rules && rules.stage ? rules : DEFAULT_RULES;
  const key = JSON.stringify(R);
  if (key === RULES_KEY) return false;
  RULES_KEY = key;
  RULES = {
    stage: R.stage.map((x) => ({ status: str(x.status).toUpperCase(), subs: new Set(listOf(x.sub).map((s) => s.toLowerCase())),
                                 wh: str(x.wh).toLowerCase().replace(/\s+/g, ""), price: x.price || "", cat: str(x.cat) })).filter((x) => x.cat),
    central: new Set((R.central || []).map((s) => String(s).trim().toLowerCase()).filter(Boolean)),
    mbo: listOf(R.mbo).map((s) => s.toUpperCase()), lcm: listOf(R.lcm).map((s) => s.toUpperCase()),
  };
  return true;
}
function category(status, sub, wh, price) {
  const st = status.toUpperCase(), s = sub.toLowerCase(), w = wh.toLowerCase().replace(/\s+/g, "");
  for (const r of RULES.stage) {
    if (r.status && r.status !== st) continue;
    if (r.subs.size && !r.subs.has(s)) continue;
    if (r.wh && r.wh !== w) continue;
    if (r.price === "z" && price !== 0) continue;
    if (r.price === "nz" && price === 0) continue;
    return r.cat;
  }
  return "?";
}
function classify(rows) {
  for (const r of rows) {
    r.cat = category(r.status, r.sub, r.wh, r.price);
    r.cen = RULES.central.has(r.sup.toLowerCase());
    const p = r.part.toUpperCase();
    r.rank = p.slice(0, 3);
    r.grp = RULES.mbo.some((x) => p.startsWith(x)) ? "MBO" : RULES.lcm.some((x) => p.startsWith(x)) ? "LCM" : "";
  }
}
const COLS = ["Central MBO MP", "Central MBO After MP", "Central LCM MP", "Central LCM After MP", "Central MBO", "Central LCM",
              "Central Total", "CTE", "Others", "AAP PO To ODM", "CTE %", "Central %"];
const MON = ["Jan.", "Feb.", "Mar.", "Apr.", "May.", "Jun.", "Jul.", "Aug.", "Sep.", "Oct.", "Nov.", "Dec."];

function log(msg) { self.postMessage({ type: "log", msg }); }

self.onmessage = async (ev) => {
  const { id, cmd, args } = ev.data;
  try {
    let result;
    if (cmd === "init") {
      if (!READY) { importScripts(args.xlsxUrl); importScripts("tabular.js?v=" + (args.v || "")); setRules(args.rules); READY = true; await restore(); }
      result = state();
    }
    else if (cmd === "import") result = await doImport(args.files);
    else if (cmd === "remove") { await removeImport(args.id); result = state(); }
    else if (cmd === "clear") { await clearAll(); result = state(); }
    else if (cmd === "compute") result = compute(args);
    else if (cmd === "export") result = exportXlsx(args);
    else throw new Error("unknown command " + cmd);
    self.postMessage({ id, ok: true, result }, result && result.buf ? [result.buf] : []);
  } catch (e) {
    self.postMessage({ id, ok: false, error: (e && e.message) || String(e) });
  }
};

// ------------------------------------------------------------ 儲存（IndexedDB：只在這台電腦的這個瀏覽器）
const DB_NAME = "rma_po_report", STORE = "imports";
let DB = null;
function idb() {
  if (DB) return Promise.resolve(DB);
  return new Promise((res, rej) => {
    const r = indexedDB.open(DB_NAME, 1);
    r.onupgradeneeded = () => { r.result.createObjectStore(STORE, { keyPath: "id", autoIncrement: true }); };
    r.onsuccess = () => res((DB = r.result));
    r.onerror = () => rej(r.error);
  });
}
function tx(mode, fn) {
  return idb().then((db) => new Promise((res, rej) => {
    const t = db.transaction(STORE, mode);
    let out;
    const r = fn(t.objectStore(STORE));
    if (r) r.onsuccess = () => { out = r.result; };
    t.oncomplete = () => res(out);
    t.onerror = () => rej(t.error);
    t.onabort = () => rej(t.error || new Error("abort"));
  }));
}
let memId = 0;
async function restore() {
  try { IMP = (await tx("readonly", (st) => st.getAll())) || []; }
  catch (e) { STORE_OK = false; IMP = []; log("瀏覽器不允許儲存資料（可能是無痕模式），這次匯入的資料關掉頁面就會消失。"); }
  rebuild();
}
async function saveImport(rec) {
  if (STORE_OK) {
    try { rec.id = await tx("readwrite", (st) => st.add(rec)); return; }
    catch (e) {
      if (e && /quota/i.test(e.name + e.message)) throw new Error("瀏覽器儲存空間不足：請刪掉不需要的匯入再試");
      STORE_OK = false;
    }
  }
  rec.id = "m" + ++memId;
}
async function removeImport(id) {
  IMP = IMP.filter((x) => x.id !== id);
  if (STORE_OK && typeof id === "number") await tx("readwrite", (st) => st.delete(id));
  rebuild();
}
async function clearAll() {
  IMP = [];
  if (STORE_OK) await tx("readwrite", (st) => st.clear());
  rebuild();
}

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

// ------------------------------------------------------------ 辨識檔案類型
const PO_NEED = ["ponbr", "partno", "poorderdate", "totalpocost", "suppliername", "subtype", "postatus"];
const CRIT_NEED = ["partnumber", "topmostpn", "project"];
const CUST_NEED = ["customercode", "ordernumber", "partnumber", "linetotal"];
const KINDS = [
  { kind: "po", need: PO_NEED, prefer: [/supplier\s*po/i, /to\s*today/i] },
  { kind: "cust", need: CUST_NEED, prefer: [/customer\s*order/i] },
  { kind: "crit", need: CRIT_NEED, prefer: [/critical/i] },
];
/* 文字檔交給 tabular.js；Excel 先用每張工作表的前 30 列找表頭（名稱像 Supplier PO、Critical 的工作表優先），找到才讀整張 */
function detect(buf, name) {
  const u8 = new Uint8Array(buf);
  if (TAB.isText(u8)) {
    const t = TAB.readText(u8);
    for (const K of KINDS) {
      const hr = findHeader(t.rows, K.need);
      if (hr >= 0) return { kind: K.kind, rows: t.rows, hr, sheet: "", fmt: `${t.encoding}／${TAB.DELIM_NAME[t.delim] || t.delim}` };
    }
    throw new Error("unknown");
  }
  let probe;
  try { probe = XLSX.read(u8, { type: "array", bookSheets: true }); } catch (e) { throw new Error("unknown"); }
  const names = probe.SheetNames;
  const pref = names.filter((n) => KINDS.some((K) => K.prefer.some((re) => re.test(n))));
  for (const n of [...pref, ...names.filter((n) => !pref.includes(n))]) {
    const head = XLSX.read(u8, { type: "array", sheets: [n], sheetRows: 30, dense: true });
    if (!head.Sheets[n]) continue;
    const hrows = sheetRows(head, n);
    for (const K of KINDS) {
      const hr = findHeader(hrows, K.need);
      if (hr < 0) continue;
      const wb = XLSX.read(u8, { type: "array", sheets: [n], dense: true });
      return { kind: K.kind, rows: sheetRows(wb, n), hr, sheet: n, fmt: "Excel", names, u8 };
    }
  }
  throw new Error("unknown");
}

// ------------------------------------------------------------ 解析
function parsePo(r, fileName) {
  const c = colMap(r.rows[r.hr]);
  const g = (row, k) => (c[k] == null ? null : row[c[k]]);
  const rows = [], seen = new Map();
  let dmin = Infinity, dmax = -Infinity, noDate = 0, noDateAmt = 0;
  for (let i = r.hr + 1; i < r.rows.length; i++) {
    const row = r.rows[i]; if (!row) continue;
    const po = str(g(row, "ponbr")); if (!po) continue;
    const amt = num(g(row, "totalpocost"));
    const ymd = ymdOf(g(row, "poorderdate"));
    if (!ymd) { noDate++; noDateAmt += amt; continue; }
    const day = dayNo(...ymd);
    if (day < dmin) dmin = day; if (day > dmax) dmax = day;
    const part = str(g(row, "partno")), line = str(g(row, "lineitem")), qty = num(g(row, "orderqtyinpo"));
    // 鍵：PO＋LineItem＋料號；沒有 LineItem 欄時用 PO＋料號＋日期＋數量＋金額，同一檔案內相同的列再加序號
    let k = line ? `${po}|${line}|${part}` : `${po}|${part}|${day}|${qty}|${amt}`;
    const n = seen.get(k) || 0; seen.set(k, n + 1); if (n) k += "#" + n;
    rows.push({ k, day, po, line, part, sup: str(g(row, "suppliername")), code: str(g(row, "suppliercode")), sub: str(g(row, "subtype")),
                status: str(g(row, "postatus")), wh: str(g(row, "warehouse")), price: num(g(row, "pocost")), amt,
                item: str(g(row, "itemtype")), desc: str(g(row, "shortdescription")), qty, bal: num(g(row, "balanceqtyinpo")) });
  }
  if (!rows.length) throw new Error("empty");
  // 主檔的 PO Graph 工作表（有的話）：拿來核對
  let graph = null;
  if (r.names) {
    const gname = r.names.find((n) => /^PO\s*Graph/i.test(n) && !/舊/.test(n)) || r.names.find((n) => /^PO\s*Graph/i.test(n));
    if (gname) {
      try { graph = parseGraph(sheetRows(XLSX.read(r.u8, { type: "array", sheets: [gname], dense: true }), gname), gname, fileName); }
      catch (e) { log(`PO Graph 讀取失敗：${e.message}`); }
    }
  }
  return { rows, dmin, dmax, noDate, noDateAmt, graph };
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
  return { sheet: sheet.trim(), file, rows: out };
}

function parseCrit(r) {
  const c = colMap(r.rows[r.hr]);
  const g = (row, k) => (c[k] == null ? "" : str(row[c[k]]));
  const rows = [], idx = new Map();
  for (let i = r.hr + 1; i < r.rows.length; i++) {
    const row = r.rows[i]; if (!row) continue;
    const part = g(row, "partnumber"); if (!part) continue;
    const rec = { part, top: g(row, "topmostpn"), proj: g(row, "project"), odm: g(row, "odm"), stage: g(row, "stagecurrent"), desc: g(row, "description") };
    // 同一料號有多列（不同 Location）時，留第一個有 Project 的
    const j = idx.get(part);
    if (j == null) { idx.set(part, rows.length); rows.push(rec); }
    else if (!rows[j].proj && rec.proj) rows[j] = rec;
  }
  if (!rows.length) throw new Error("empty");
  return { rows };
}

function parseCust(r) {
  const c = colMap(r.rows[r.hr]);
  const g = (row, k) => (c[k] == null ? null : row[c[k]]);
  const rows = [], seen = new Map();
  let dmin = Infinity, dmax = -Infinity;
  for (let i = r.hr + 1; i < r.rows.length; i++) {
    const row = r.rows[i]; if (!row) continue;
    const ns = str(g(row, "customercode")); if (!ns) continue;
    const ymd = ymdOf(g(row, "orderdate")); const day = ymd ? dayNo(...ymd) : null;
    if (day != null) { if (day < dmin) dmin = day; if (day > dmax) dmax = day; }
    const order = str(g(row, "ordernumber")), part = str(g(row, "partnumber"));
    let k = `${order}|${part}`;
    const n = seen.get(k) || 0; seen.set(k, n + 1); if (n) k += "#" + n;
    rows.push({ k, ns, nsName: str(g(row, "customername")), order, day, type: str(g(row, "ordertype")),
                part, desc: str(g(row, "partdescription")), item: str(g(row, "itemtype")), qty: num(g(row, "orderqty")),
                amt: num(g(row, "linetotal")), status: str(g(row, "orderstatus")), subject: str(g(row, "subject")), src: str(g(row, "sourcing")) });
  }
  if (!rows.length) throw new Error("empty");
  return { rows, dmin: isFinite(dmin) ? dmin : null, dmax: isFinite(dmax) ? dmax : null };
}

// ------------------------------------------------------------ 匯入
async function sha256(buf) {
  const h = await crypto.subtle.digest("SHA-256", buf);
  return [...new Uint8Array(h)].map((b) => b.toString(16).padStart(2, "0")).join("");
}
const same = (a, b) => a.amt === b.amt && a.qty === b.qty && a.status === b.status && a.day === b.day && a.sub === b.sub;

async function doImport(files) {
  const results = [];
  for (const f of files) {
    log(`讀取 ${f.name}…`);
    const res = { name: f.name };
    results.push(res);
    try {
      const hash = await sha256(f.buf);
      const dupe = IMP.find((x) => x.hash === hash);
      if (dupe) { res.status = "dup"; res.kind = dupe.kind; res.of = dupe.name; res.at = dupe.at; continue; }
      let r;
      try { r = detect(f.buf, f.name); } catch (e) { res.status = "unknown"; continue; }
      res.kind = r.kind;
      const rec = { kind: r.kind, name: f.name, size: f.size || f.buf.byteLength, hash, at: Date.now(), fmt: r.fmt, sheet: r.sheet };
      if (r.kind === "po") {
        const p = parsePo(r, f.name);
        // 和目前已匯入的資料比：新增幾列、更新幾列、完全相同幾列
        const cur = S.po ? S.po.byKey : new Map();
        let add = 0, upd = 0, eq = 0;
        for (const x of p.rows) { const o = cur.get(x.k); if (!o) add++; else if (same(o, x)) eq++; else upd++; }
        Object.assign(rec, { rows: p.rows, n: p.rows.length, dmin: p.dmin, dmax: p.dmax, noDate: p.noDate, noDateAmt: p.noDateAmt, graph: p.graph, stats: { add, upd, eq } });
      } else if (r.kind === "cust") {
        const p = parseCust(r);
        const cur = S.cust ? S.cust.byKey : new Map();
        let add = 0, upd = 0, eq = 0;
        for (const x of p.rows) { const o = cur.get(x.k); if (!o) add++; else if (o.amt === x.amt && o.qty === x.qty && o.status === x.status) eq++; else upd++; }
        Object.assign(rec, { rows: p.rows, n: p.rows.length, dmin: p.dmin, dmax: p.dmax, stats: { add, upd, eq } });
      } else {
        const p = parseCrit(r);
        Object.assign(rec, { rows: p.rows, n: p.rows.length, stats: { parts: p.rows.length } });
      }
      await saveImport(rec);
      IMP.push(rec);
      // Critical Report 只留最新一份
      if (rec.kind === "crit") {
        const old = IMP.filter((x) => x.kind === "crit" && x !== rec);
        for (const o of old) await removeImport(o.id);
        res.replaced = old.map((o) => o.name);
      }
      rebuild();
      res.status = "ok"; res.stats = rec.stats; res.n = rec.n; res.sheet = rec.sheet; res.fmt = rec.fmt;
    } catch (e) {
      res.status = "error"; res.msg = e.message === "empty" ? "" : e.message;
      if (e.message === "empty") res.status = "empty";
    }
  }
  return Object.assign(state(), { results });
}

/* 由全部匯入重建合併後的資料：同一鍵以資料日期較新（同日期則較晚匯入）的為準 */
function rebuild() {
  const order = (a, b) => (a.dmax || 0) - (b.dmax || 0) || a.at - b.at;
  const po = IMP.filter((x) => x.kind === "po").sort(order);
  if (po.length) {
    const byKey = new Map(); let total = 0;
    for (const imp of po) for (const r of imp.rows) { total++; byKey.set(r.k, r); }
    const rows = [...byKey.values()];
    classify(rows);
    let dmin = Infinity, dmax = -Infinity;
    for (const r of rows) { if (r.day < dmin) dmin = r.day; if (r.day > dmax) dmax = r.day; }
    const g = [...po].reverse().find((x) => x.graph);
    S.po = { rows, byKey, imports: po, dup: total - rows.length, graph: g ? g.graph : null, dmin, dmax,
             noDate: po.reduce((s, x) => s + (x.noDate || 0), 0), noDateAmt: po.reduce((s, x) => s + (x.noDateAmt || 0), 0) };
  } else S.po = null;
  const crit = IMP.filter((x) => x.kind === "crit").sort((a, b) => a.at - b.at).pop();
  if (crit) {
    if (!S.crit || S.crit.id !== crit.id) S.crit = { id: crit.id, name: crit.name, fmt: crit.fmt, map: new Map(crit.rows.map((r) => [r.part, r])) };
  } else S.crit = null;
  const cust = IMP.filter((x) => x.kind === "cust").sort(order);
  if (cust.length) {
    const byKey = new Map(); let total = 0;
    for (const imp of cust) for (const r of imp.rows) { total++; byKey.set(r.k, r); }
    const rows = [...byKey.values()];
    const days = rows.map((r) => r.day).filter((d) => d != null);
    S.cust = { rows, byKey, dup: total - rows.length, n: cust.length, from: days.length ? iso(Math.min(...days)) : "", to: days.length ? iso(Math.max(...days)) : "" };
  } else S.cust = null;
}

/* 給畫面的摘要：匯入清單（不含列資料）、合併後的筆數與期間 */
function state() {
  const list = IMP.slice().sort((a, b) => a.at - b.at).map((x) => ({
    id: x.id, kind: x.kind, name: x.name, at: x.at, n: x.n, sheet: x.sheet, fmt: x.fmt, stats: x.stats,
    from: x.dmin != null ? iso(x.dmin) : "", to: x.dmax != null ? iso(x.dmax) : "", graph: x.graph ? x.graph.sheet : "",
  }));
  return {
    imports: list, stored: STORE_OK,
    po: S.po ? { rows: S.po.rows.length, dup: S.po.dup, from: iso(S.po.dmin), to: iso(S.po.dmax), periods: periods(S.po.dmax, S.po.dmin) } : null,
    crit: S.crit ? { name: S.crit.name, parts: S.crit.map.size } : null,
    cust: S.cust ? { rows: S.cust.rows.length, dup: S.cust.dup, from: S.cust.from, to: S.cust.to } : null,
  };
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
    if (r.grp === "MBO") { if (r.cat === "MP") v.mboMP += r.amt; else v.mboAMP += r.amt; }
    else if (r.grp === "LCM") { if (r.cat === "MP") v.lcmMP += r.amt; else v.lcmAMP += r.amt; }
  }
}
function full(v, div) {
  const k = div || 1;
  const a = { mboMP: v.mboMP / k, mboAMP: v.mboAMP / k, lcmMP: v.lcmMP / k, lcmAMP: v.lcmAMP / k, cte: v.cte / k, tot: v.tot / k };
  a.mbo = a.mboMP + a.mboAMP; a.lcm = a.lcmMP + a.lcmAMP; a.cen = a.mbo + a.lcm; a.oth = a.tot - a.cen - a.cte;
  a.cenMP = a.mboMP + a.lcmMP; a.cenAMP = a.mboAMP + a.lcmAMP;
  a.ctePct = a.tot ? a.cte / a.tot : 0; a.cenPct = a.tot ? a.cen / a.tot : 0;
  return a;
}
const asCols = (a) => [a.mboMP, a.mboAMP, a.lcmMP, a.lcmAMP, a.mbo, a.lcm, a.cen, a.cte, a.oth, a.tot, a.ctePct, a.cenPct];

function compute({ period, rules }) {
  if (!S.po) throw new Error("請先匯入 Supplier PO 明細");
  if (setRules(rules)) classify(S.po.rows);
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

  // Q_Project：報告期間選的是季就用那一季，否則用最近一個已結束的季；依專案加總 PO 金額，取前 6 名
  let qp = null;
  if (crit) {
    let qy, qq, from, to, picked = false;
    if (sel.group === "quarter") { [qy] = ofDay(pf); qq = Math.ceil(ofDay(pf)[1] / 3); from = pf; to = pt; picked = true; }
    else { const q = Math.ceil(cm / 3) - 1; qy = q === 0 ? cy - 1 : cy; qq = q === 0 ? 4 : q; from = dayNo(qy, qq * 3 - 2, 1); to = dayNo(qy, qq * 3 + 1, 1) - 1; }
    const list = rows.filter((r) => r.day >= from && r.day <= to);
    const qt = list.reduce((s, r) => s + r.amt, 0);
    const g = group(list, (r) => projOf(r.part) || "", (o, r) => { (o.ps || (o.ps = new Set())).add(r.part); });
    for (const x of g) { x.nParts = x.ps.size; delete x.ps; }
    const found = g.filter((x) => x.key);
    const missing = g.find((x) => !x.key);
    const top = found.slice(0, 6), rest = found.slice(6);
    qp = { label: `${qy} Q${qq}`, from: iso(from), to: iso(to), picked, total: qt, top, nProj: found.length,
           rest: rest.reduce((s, x) => s + x.amt, 0), restN: rest.length, missing: missing ? missing.amt : 0, missingLines: missing ? missing.lines : 0 };
  }

  // 檢查
  const checks = [];
  checks.push({ level: "info", key: "chk_po", args: [S.po.imports.length, rows.length.toLocaleString(), iso(dmin), iso(dmax)] });
  if (S.po.dup) checks.push({ level: "info", key: "chk_dup", args: [S.po.dup.toLocaleString()] });
  if (S.po.noDate) checks.push({ level: "warn", key: "chk_nodate", args: [S.po.noDate, fmt0(S.po.noDateAmt)] });
  const unk = {}, chk = { n: 0, amt: 0 };
  for (const r of rows) {
    if (r.cat === "?") unk[r.sub || "(blank)"] = (unk[r.sub || "(blank)"] || 0) + r.amt;
    if (/^check/i.test(r.cat)) { chk.n++; chk.amt += r.amt; }
  }
  if (Object.keys(unk).length) checks.push({ level: "warn", key: "chk_unknown", args: [Object.entries(unk).map(([k, v]) => `${k}（${fmt0(v)}）`).join("、")] });
  if (chk.n) checks.push({ level: "warn", key: "chk_check", args: [chk.n, fmt0(chk.amt)] });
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
      from: S.cust.from, to: S.cust.to, total, lines: C.length, orders: new Set(C.map((r) => r.order)).size,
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
const fmt0 = (v) => (v < 0 ? "−$" : "$") + Math.abs(v).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const pct1 = (v) => (v * 100).toFixed(1) + "%";

// ------------------------------------------------------------ 匯出 Excel
function exportXlsx({ sheets, name, detail }) {
  const wb = XLSX.utils.book_new();
  for (const s of sheets) {
    const ws = XLSX.utils.aoa_to_sheet(s.rows);
    ws["!cols"] = (s.rows[0] || []).map((h, i) => ({ wch: Math.min(50, Math.max(10, ...s.rows.slice(0, 80).map((r) => String(r[i] == null ? "" : r[i]).length + 2))) }));
    if (s.pctCols) for (let r = 1; r < s.rows.length; r++) for (const c of s.pctCols) { const cell = ws[XLSX.utils.encode_cell({ r, c })]; if (cell && typeof cell.v === "number") cell.z = "0.00%"; }
    if (s.numCols) for (let r = 1; r < s.rows.length; r++) for (const c of s.numCols) { const cell = ws[XLSX.utils.encode_cell({ r, c })]; if (cell && typeof cell.v === "number") cell.z = "$#,##0.00"; }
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
      aoa.push([iso(r.day), r.po, r.line, r.part, r.sup, r.sub, r.wh, r.status, r.cat, r.cen ? "Y" : "", r.grp || r.rank, top, proj, Math.round(r.amt * 100) / 100]);
    }
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    for (let r = 1; r < aoa.length; r++) { const cell = ws[XLSX.utils.encode_cell({ r, c: 13 })]; if (cell) cell.z = "$#,##0.00"; }
    ws["!cols"] = head.map((h) => ({ wch: Math.max(12, h.length + 2) }));
    ws["!autofilter"] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: aoa.length - 1, c: head.length - 1 } }) };
    XLSX.utils.book_append_sheet(wb, ws, detail.slice(0, 31));
  }
  const out = XLSX.write(wb, { type: "array", bookType: "xlsx", compression: true });
  return { buf: out.buffer || out, name };
}
