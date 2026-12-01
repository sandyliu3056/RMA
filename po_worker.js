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
let PPC_NS = null;     // 辨識 NS 欄用的 NS 清單（畫面傳來）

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
    else if (cmd === "import") { if (args.ns) PPC_NS = args.ns; result = await doImport(args.files); }
    else if (cmd === "remove") { await removeImport(args.id); result = state(); }
    else if (cmd === "clear") { await clearAll(); result = state(); }
    else if (cmd === "compute") result = compute(args);
    else if (cmd === "raised") result = computeRaised(args);
    else if (cmd === "ppc") result = computePpc(args);
    else if (cmd === "detail") result = detailRows(args);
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
  for (let i = 0; i < Math.min(rows.length, 80); i++) {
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
const PPC_NEED = ["caseid", "numberofusedparts"];
const KINDS = [
  { kind: "po", need: PO_NEED, prefer: [/supplier\s*po/i, /to\s*today/i] },
  { kind: "cust", need: CUST_NEED, prefer: [/customer\s*order/i] },
  { kind: "crit", need: CRIT_NEED, prefer: [/critical/i] },
  { kind: "ppc", need: PPC_NEED, prefer: [/^data$/i, /allinone/i, /part\s*per/i] },
];
/* 文字檔交給 tabular.js；Excel 先用每張工作表的前 30 列找表頭（名稱像 Supplier PO、Critical 的工作表優先），找到才讀整張 */
/* 辨識失敗時記下最接近的類型與缺的欄位，畫面上告訴使用者差在哪裡 */
function closest(rows, sheet, best) {
  for (let i = 0; i < Math.min(rows.length, 80); i++) {
    const keys = new Set((rows[i] || []).map(norm));
    for (const K of KINDS) {
      const hit = K.need.filter((k) => keys.has(k)).length;
      if (hit >= 2 && (!best.k || hit > best.hit)) Object.assign(best, { k: K.kind, hit, sheet, missing: K.need.filter((k) => !keys.has(k)) });
    }
  }
}
function unknown(best) { const e = new Error("unknown"); e.best = best && best.k ? best : null; return e; }
function isEncrypted(u8) {
  if (!(u8[0] === 0xd0 && u8[1] === 0xcf && u8[2] === 0x11 && u8[3] === 0xe0)) return false;
  try { const c = XLSX.CFB.read(u8, { type: "array" }); return c.FullPaths.some((p) => /EncryptedPackage|DRMEncrypted/i.test(p)); } catch (e) { return false; }
}
function detect(buf, name) {
  const u8 = new Uint8Array(buf);
  const best = {};
  if (TAB.isText(u8)) {
    const t = TAB.readText(u8);
    for (const K of KINDS) {
      const hr = findHeader(t.rows, K.need);
      if (hr >= 0) return { kind: K.kind, rows: t.rows, hr, sheet: "", fmt: `${t.encoding}／${TAB.DELIM_NAME[t.delim] || t.delim}` };
    }
    closest(t.rows, "", best);
    throw unknown(best);
  }
  if (isEncrypted(u8)) throw new Error("encrypted");
  let probe;
  try { probe = XLSX.read(u8, { type: "array", bookSheets: true }); }
  catch (e) { throw new Error(/password|encrypt|protect/i.test(e.message) ? "encrypted" : "unknown"); }
  const names = probe.SheetNames;
  const pref = names.filter((n) => KINDS.some((K) => K.prefer.some((re) => re.test(n))));
  for (const n of [...pref, ...names.filter((n) => !pref.includes(n))]) {
    const head = XLSX.read(u8, { type: "array", sheets: [n], sheetRows: 80, dense: true });
    if (!head.Sheets[n]) continue;
    const hrows = sheetRows(head, n);
    for (const K of KINDS) {
      const hr = findHeader(hrows, K.need);
      if (hr < 0) continue;
      const wb = XLSX.read(u8, { type: "array", sheets: [n], dense: true });
      return { kind: K.kind, rows: sheetRows(wb, n), hr, sheet: n, fmt: "Excel", names, u8 };
    }
    closest(hrows, n, best);
  }
  throw unknown(best);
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
                amt: num(g(row, "linetotal")), status: str(g(row, "orderstatus")), subject: str(g(row, "subject")), src: str(g(row, "sourcing")),
                sys: str(g(row, "sourcesystems")), price: num(g(row, "unitprice")), proj0: str(g(row, "project")) });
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
      try { r = detect(f.buf, f.name); }
      catch (e) {
        if (e.message === "encrypted") res.status = "encrypted";
        else { res.status = "unknown"; if (e.best) res.best = { kind: e.best.k, sheet: e.best.sheet, missing: e.best.missing }; }
        continue;
      }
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
        if (r.names) { try { rec.hist = parseRaisedHistory(r.u8, r.names); } catch (e) { log(`Raised Amount 主檔歷史讀取失敗：${e.message}`); } }
        rec.range = rec.hist ? null : rangeFromName(f.name);
      } else if (r.kind === "ppc") {
        const p = parsePpc(r, listOf((PPC_NS || DEFAULT_RAISED.ns)).map((x) => x.toUpperCase()));
        Object.assign(rec, { rows: p.rows, n: p.cases, dmin: p.dmin, dmax: p.dmax, cols: p.cols, stats: { cases: p.cases, noDate: p.noDate } });
        if (r.names) { try { rec.hist = parsePpcHistory(r.u8, r.names); } catch (e) { log(`Part Per Case 主檔 Summary 讀取失敗：${e.message}`); } }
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
      if (rec.hist) res.hist = rec.hist.sheets ? rec.hist.sheets.join("、") : rec.hist.sheet;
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
    const h = [...cust].sort((a, b) => a.at - b.at).reverse().find((x) => x.hist);
    S.cust = { rows, byKey, dup: total - rows.length, n: cust.length, from: days.length ? iso(Math.min(...days)) : "", to: days.length ? iso(Math.max(...days)) : "",
               hist: h ? h.hist : null, histName: h ? h.name : "", ranges: cust.filter((x) => !x.hist).map((x) => (x.range ? [x.range[0], x.range[1], x.name] : x.dmin != null && x.dmax != null ? [x.dmin, x.dmax, x.name] : null)).filter(Boolean) };
  } else S.cust = null;
}

/* 給畫面的摘要：匯入清單（不含列資料）、合併後的筆數與期間 */
function state() {
  const list = IMP.slice().sort((a, b) => a.at - b.at).map((x) => ({
    id: x.id, kind: x.kind, name: x.name, at: x.at, n: x.n, sheet: x.sheet, fmt: x.fmt, stats: x.stats,
    from: x.dmin != null ? iso(x.dmin) : "", to: x.dmax != null ? iso(x.dmax) : "", graph: x.graph ? x.graph.sheet : "", hist: x.hist ? (x.hist.sheets ? x.hist.sheets.join("、") : x.hist.sheet) : "",
  }));
  return {
    imports: list, stored: STORE_OK,
    po: S.po ? { rows: S.po.rows.length, dup: S.po.dup, from: iso(S.po.dmin), to: iso(S.po.dmax), periods: periods(S.po.dmax, S.po.dmin) } : null,
    crit: S.crit ? { name: S.crit.name, parts: S.crit.map.size } : null,
    cust: S.cust ? { rows: S.cust.rows.length, dup: S.cust.dup, from: S.cust.from, to: S.cust.to } : null,
    ppc: IMP.some((x) => x.kind === "ppc") ? { n: IMP.filter((x) => x.kind === "ppc").length } : null,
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

  return {
    from: iso(dmin), to: iso(dmax), rows: rows.length, graph, cols: COLS,
    period: { key: sel.key, label: sel.label, group: sel.group, partial: !!sel.partial, from: iso(pf), to: iso(pt), days: len, v: pv, prev, prevLabel },
    periods: P,
    kpi: { mtd: mtd.tot, mtdLabel: `${cy} ${MON[cm - 1]}`, lyAvgM: ly != null ? ly / 12 : null, ly: cy - 1, ytd, lyYtd },
    sup, proj, sub, parts: partsG.slice(0, 15), qp, checks, cmp,
    hasCrit: !!crit, critName: S.crit ? S.crit.name : "",
  };
}
const fmt0 = (v) => (v < 0 ? "−$" : "$") + Math.abs(v).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const pct1 = (v) => (v * 100).toFixed(1) + "%";

// ------------------------------------------------------------ 匯出 Excel
function exportXlsx({ sheets, name, detail, kind }) {
  const args_detailKind = kind || "po";
  const wb = XLSX.utils.book_new();
  for (const s of sheets) {
    const ws = XLSX.utils.aoa_to_sheet(s.rows);
    ws["!cols"] = (s.rows[0] || []).map((h, i) => ({ wch: Math.min(50, Math.max(10, ...s.rows.slice(0, 80).map((r) => String(r[i] == null ? "" : r[i]).length + 2))) }));
    if (s.pctCols) for (let r = 1; r < s.rows.length; r++) for (const c of s.pctCols) { const cell = ws[XLSX.utils.encode_cell({ r, c })]; if (cell && typeof cell.v === "number") cell.z = "0.00%"; }
    if (s.numCols) for (let r = 1; r < s.rows.length; r++) for (const c of s.numCols) { const cell = ws[XLSX.utils.encode_cell({ r, c })]; if (cell && typeof cell.v === "number") cell.z = "$#,##0.00"; }
    XLSX.utils.book_append_sheet(wb, ws, s.name.slice(0, 31));
  }
  if (detail && args_detailKind === "raised") {
    const aoa = raisedDetail();
    if (aoa) {
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      for (let r = 1; r < aoa.length; r++) { const cell = ws[XLSX.utils.encode_cell({ r, c: 9 })]; if (cell) cell.z = "$#,##0.00"; }
      ws["!cols"] = aoa[0].map((h) => ({ wch: Math.max(12, h.length + 2) }));
      ws["!autofilter"] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: aoa.length - 1, c: aoa[0].length - 1 } }) };
      XLSX.utils.book_append_sheet(wb, ws, detail.slice(0, 31));
    }
  } else if (detail && S.po) {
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

// ------------------------------------------------------------ PO Raised Amount（NS 向 HUB 下單；來源 PLS CustomerOrderDetails）
/* 依《PO Raised Amount》作業說明：
 *  - 只留 NS 清單內的 Customer Code（非 NS 的列刪除）
 *  - PO Type 由 Subject 判斷（原檔 Z 欄 IFS：先比「等於」HUB DR／HUB Active，再依序比「包含」關鍵字；不分大小寫）
 *  - Project：料號在 AAP Critical Report 的 Project（沒有匯入 Critical Report 時用明細本身的 Project 欄）
 *  - 月：各 NS、各 PO Type 與去年月平均比較，高於平均標紅，並找出原因（最高的專案、Subject、訂單）；週只看金額，不比較
 *  - 歷史月份：匯入 Raised Amount 主檔時，讀 by NS、by PO-Type、Flow chart 工作表的各月數字；明細有完整涵蓋的月份改用明細重算
 *  - Q_Project：最近一個已結束的季（或報告期間選的季），專用料（只屬一個專案）＋共用料（屬多個專案，每個專案都計入），取合計前 6 名 */
const DEFAULT_RAISED = {
  ns: ["ABD", "ACA", "ACS", "AFE", "AIL", "AIN", "AJC", "AKC", "APHI", "ATH", "AVN", "ASSB"],
  potype: [
    { m: "eq", text: "HUB DR", type: "DR/BML Central" }, { m: "eq", text: "HUB Active", type: "Central" },
    { m: "has", text: "forecast", type: "FCST" }, { m: "has", text: "lt", type: "LTB" }, { m: "has", text: "BML", type: "BML" },
    { m: "has", text: "AML", type: "AML" }, { m: "has", text: "PPB1", type: "PPB1" }, { m: "has", text: "ppb2", type: "PPB2" },
    { m: "has", text: "rppc", type: "Pro-monthly" }, { m: "has", text: "NPI", type: "NPI" }, { m: "has", text: "quality", type: "Quality Support" },
    { m: "has", text: "normal", type: "non-FCST" }, { m: "has", text: "cte", type: "CTE" }, { m: "has", text: "tng", type: "CTE" },
    { m: "has", text: "special support", type: "Special Support" }, { m: "has", text: "ss", type: "Special Support" },
    { m: "has", text: "hub hoc", type: "Special Support" }, { m: "has", text: "hub foc", type: "Special Support" },
    { m: "has", text: "foc f/g", type: "FOC" }, { m: "has", text: "sepcial", type: "Special Support" }, { m: "has", text: "speical", type: "Special Support" },
    { m: "has", text: "ARH", type: "BML" }, { m: "has", text: "SKF", type: "AML" },
  ],
};
let RZ = null, RZ_KEY = null;
function setRaisedRules(r) {
  const R = r && r.potype ? r : DEFAULT_RAISED;
  const key = JSON.stringify(R);
  if (key === RZ_KEY) return;
  RZ_KEY = key;
  RZ = { ns: listOf(R.ns).map((x) => x.toUpperCase()), potype: R.potype.filter((x) => str(x.text) && str(x.type)).map((x) => ({ m: x.m === "eq" ? "eq" : "has", t: str(x.text).toLowerCase(), type: str(x.type) })) };
}
function poTypeOf(subject) {
  const s = str(subject).toLowerCase();
  if (!s) return "";
  for (const r of RZ.potype) if (r.m === "eq" ? s === r.t : s.includes(r.t)) return r.type;
  return "";
}
const MON3 = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
const mkey = (y, m) => `${y}-${String(m).padStart(2, "0")}`;
/* Raised Amount 主檔的歷史月份：by NS（列＝「May,2025」、欄＝NS）、by PO-Type（欄＝月份日期、列＝PO Type）、Flow chart（欄＝「Jan21」） */
function parseRaisedHistory(u8, names) {
  const H = { ns: {}, type: {}, sheets: [] };
  const read = (n) => sheetRows(XLSX.read(u8, { type: "array", sheets: [n], dense: true }), n);
  const nsName = names.find((n) => /^by\s*NS$/i.test(n.trim()));
  // 工作表的範圍不一定從 A 欄開始（SheetJS 從第一個有資料的欄算起），所以表頭列與月份欄都用內容找
  const isCode = (v) => { const k = str(v).toUpperCase(); return k !== "TOTAL" && /^[A-Z]{2,5}$/.test(k); };
  const monthOf = (r) => { for (const v of (r || []).slice(0, 4)) { const m = str(v).match(/^([A-Za-z]{3})[a-z]*\s*,\s*(\d{4})$/); if (m && MON3[m[1].toLowerCase()]) return m; } return null; };
  if (nsName) {
    const rows = read(nsName);
    const hi = rows.findIndex((r) => r && r.filter(isCode).length >= 3);
    const hdr = rows[hi] || [];
    const cols = []; hdr.forEach((h, i) => { if (isCode(h)) cols.push([str(h).toUpperCase(), i]); });
    for (const r of rows.slice(hi + 1)) {
      const m = monthOf(r);
      if (!m) continue;
      const k = mkey(+m[2], MON3[m[1].toLowerCase()]); const o = {};
      let any = false; for (const [ns, i] of cols) if (typeof r[i] === "number") { o[ns] = r[i]; any = true; }
      if (any) H.ns[k] = o;
    }
    H.sheets.push(nsName.trim());
  }
  const put = (k, type, v) => { (H.type[k] = H.type[k] || {}); if (!(type in H.type[k])) H.type[k][type] = v; };
  const tName = names.find((n) => /^by\s*PO-?\s*Type$/i.test(n.trim()));
  if (tName) {
    const rows = read(tName), hdr = rows[0] || [];
    const li = Math.max(0, hdr.findIndex((v) => /^po\s*-?\s*type$/i.test(str(v))));
    const seen = new Set();
    hdr.forEach((h, i) => {
      let k = null;
      if (typeof h === "number" && h > 20000) { const d = XLSX.SSF.parse_date_code(h); if (d && d.d === 1) k = mkey(d.y, d.m); }
      if (!k || seen.has(k)) return;
      const vals = rows.slice(1).filter((r) => r && str(r[li]) && !/^total$/i.test(str(r[li])) && typeof r[i] === "number");
      if (!vals.length) return;
      seen.add(k);
      for (const r of vals) put(k, str(r[li]), r[i]);
    });
    H.sheets.push(tName.trim());
  }
  const fName = names.find((n) => /^flow\s*chart$/i.test(n.trim()));
  if (fName) {
    const rows = read(fName), hdr = rows[0] || [];
    const li = Math.max(0, hdr.findIndex((v) => /^po\s*-?\s*type$/i.test(str(v))));
    hdr.forEach((h, i) => {
      const m = str(h).match(/^([A-Za-z]{3})(\d{2})$/); if (!m || !MON3[m[1].toLowerCase()]) return;
      const k = mkey(2000 + +m[2], MON3[m[1].toLowerCase()]);
      for (const r of rows.slice(1)) if (r && str(r[li]) && !/^total$/i.test(str(r[li])) && typeof r[i] === "number") put(k, str(r[li]), r[i]);
    });
    H.sheets.push(fName.trim());
  }
  return Object.keys(H.ns).length || Object.keys(H.type).length ? H : null;
}
// 檔名裡的期間（例：CustomerOrderDetailsReport - 112326-112926 → 2026-11-23 至 2026-11-29）
function rangeFromName(name) {
  const m = String(name).match(/(\d{2})(\d{2})(\d{2})\s*-\s*(\d{2})(\d{2})(\d{2})/);
  if (!m) return null;
  const a = dayNo(2000 + +m[3], +m[1], +m[2]), b = dayNo(2000 + +m[6], +m[4], +m[5]);
  return a <= b && +m[1] <= 12 && +m[4] <= 12 ? [a, b] : null;
}

function computeRaised({ period, rules }) {
  if (!S.cust) throw new Error("請先匯入 Customer Order Details");
  setRaisedRules(rules && rules.raised);
  const NS = RZ.ns, nsSet = new Set(NS);
  const crit = S.crit && S.crit.map;
  const projOf = (r) => (crit ? ((crit.get(r.part) || {}).proj || "") : r.proj0 || "");
  const allRows = S.cust.rows;
  const excl = {}; let exclAmt = 0, noDate = 0;
  const rows = [];
  for (const r of allRows) {
    const ns = r.ns.toUpperCase();
    if (!nsSet.has(ns)) { excl[r.ns] = (excl[r.ns] || 0) + 1; exclAmt += r.amt; continue; }
    if (r.day == null) { noDate++; continue; }
    rows.push({ r, ns, day: r.day, amt: r.amt, type: poTypeOf(r.subject) });
  }
  if (!rows.length) throw new Error("Customer Order Details 沒有 NS 清單內、有 Order Date 的列");
  let dmin = Infinity, dmax = -Infinity;
  for (const x of rows) { if (x.day < dmin) dmin = x.day; if (x.day > dmax) dmax = x.day; }
  const [cy, cm] = ofDay(dmax);
  const H = S.cust.hist;
  const CANON = new Map(RZ.potype.map((x) => [x.type.toLowerCase(), x.type]));
  const canon = (k) => CANON.get(String(k).toLowerCase()) || k;
  const canonObj = (o) => { const r = {}; for (const [k, v] of Object.entries(o || {})) { const c = canon(k); r[c] = (r[c] || 0) + v; } return r; };

  // 各月：明細涵蓋整個月（第一筆明細在月初 3 天內或更早）用明細，否則用主檔歷史
  const lineMonth = {};
  for (const x of rows) {
    const [y, m] = ofDay(x.day), k = mkey(y, m);
    const o = lineMonth[k] || (lineMonth[k] = { tot: 0, ns: {}, type: {} });
    o.tot += x.amt; o.ns[x.ns] = (o.ns[x.ns] || 0) + x.amt; const t = x.type || "(blank)"; o.type[t] = (o.type[t] || 0) + x.amt;
  }
  const [fy, fm] = ofDay(dmin); const firstFull = dmin - dayNo(fy, fm, 1) <= 2 ? mkey(fy, fm) : mkey(fm === 12 ? fy + 1 : fy, fm === 12 ? 1 : fm + 1);
  const keys = new Set([...Object.keys(lineMonth), ...(H ? Object.keys(H.ns) : []), ...(H ? Object.keys(H.type) : [])]);
  const months = [...keys].filter((k) => k <= mkey(cy, cm)).sort().map((k) => {
    const L = lineMonth[k];
    if (L && k >= firstFull) return { key: k, src: "lines", tot: L.tot, ns: L.ns, type: L.type };
    if (H && (H.ns[k] || H.type[k])) {
      const ns = H.ns[k] || {}, type = canonObj(H.type[k]);
      const tot = Object.keys(ns).length ? NS.reduce((s, n) => s + (ns[n] || 0), 0) : Object.values(type).reduce((s, v) => s + v, 0);
      return { key: k, src: "hist", tot, ns, type, hasNs: !!H.ns[k], hasType: !!H.type[k] };
    }
    return L ? { key: k, src: "partial", tot: L.tot, ns: L.ns, type: L.type } : null;
  }).filter(Boolean);
  const mLabel = (k) => `${k.slice(0, 4)} ${MON[+k.slice(5) - 1]}`;
  for (const m of months) m.label = mLabel(m.key);

  // 年：合計與月平均（去年＝全年 ÷ 有資料的月數；今年＝累計 ÷ 已過月數）
  const yearsSet = [...new Set(months.map((m) => +m.key.slice(0, 4)))].sort();
  const years = yearsSet.map((y) => {
    const ms = months.filter((m) => +m.key.slice(0, 4) === y);
    const n = y === cy ? cm : ms.length;
    const ns = {}, type = {};
    for (const m of ms) { for (const [k, v] of Object.entries(m.ns)) ns[k] = (ns[k] || 0) + v; for (const [k, v] of Object.entries(m.type)) type[k] = (type[k] || 0) + v; }
    const tot = ms.reduce((s, m) => s + m.tot, 0);
    const avg = (o) => Object.fromEntries(Object.entries(o).map(([k, v]) => [k, v / n]));
    return { y, n, months: ms.length, tot, avg: tot / n, ns, type, nsAvg: avg(ns), typeAvg: avg(type) };
  });
  const LY = years.find((y) => y.y === cy - 1) || null, CY = years.find((y) => y.y === cy) || null;

  // 期間選單：每次匯入的期間（檔名有日期就用檔名）、週、月、季、年
  const P = periods(dmax, dmin);
  const impRanges = (S.cust.ranges || []).filter((x) => x[1] >= dmin).map(([a, b, name]) => ({ key: `${a}:${b}`, label: `${md(a)}-${md(b)}`, group: "import", file: name }));
  const seenK = new Set(); P.list = [...impRanges, ...P.list].filter((p) => (seenK.has(p.key) ? false : seenK.add(p.key)));
  if (impRanges.length) P.def = impRanges.sort((a, b) => +b.key.split(":")[1] - +a.key.split(":")[1])[0].key;
  const sel = P.list.find((p) => p.key === period) || P.list.find((p) => p.key === P.def);
  const [pf, pt] = sel.key.split(":").map(Number);
  const inP = rows.filter((x) => x.day >= pf && x.day <= pt);
  const isMonth = sel.group === "month";
  const selMonthKey = isMonth ? mkey(...ofDay(pf).slice(0, 2)) : null;
  const sumBy = (list, f) => { const o = {}; for (const x of list) { const k = f(x); o[k] = (o[k] || 0) + x.amt; } return o; };
  const pTot = inP.reduce((s, x) => s + x.amt, 0);
  const pNs = sumBy(inP, (x) => x.ns), pType = sumBy(inP, (x) => x.type || "(blank)");
  let prevKey = null, prevLabel = "";
  if (sel.group === "week" || sel.group === "import") { const len = pt - pf + 1; prevKey = [pf - len, pf - 1]; prevLabel = `${md(pf - len)}-${md(pf - 1)}`; }
  else if (isMonth) { const [y, m] = ofDay(pf); const a = dayNo(y, m - 1, 1); prevKey = [a, dayNo(y, m, 1) - 1]; prevLabel = mLabel(mkey(...ofDay(a).slice(0, 2))); }
  const prev = prevKey ? (() => { if (isMonth) { const m = months.find((x) => x.key === mkey(...ofDay(prevKey[0]).slice(0, 2))); return m ? m.tot : null; } return prevKey[1] >= dmin ? rows.filter((x) => x.day >= prevKey[0] && x.day <= prevKey[1]).reduce((s, x) => s + x.amt, 0) : null; })() : null;

  // 原因：每個 NS、每個 PO Type 在期間內金額最高的專案、Subject、訂單
  const top = (list, f) => { const o = sumBy(list, f); let best = null; for (const [k, v] of Object.entries(o)) if (k && (!best || v > best[1])) best = [k, v]; return best; };
  const nsRows = NS.map((n) => {
    const l = inP.filter((x) => x.ns === n), amt = l.reduce((s, x) => s + x.amt, 0);
    const avg = LY ? LY.nsAvg[n] || 0 : null;
    const tp = top(l, (x) => projOf(x.r)), ts = top(l, (x) => x.r.subject), to = top(l, (x) => x.r.order);
    return { ns: n, amt, lines: l.length, lyAvg: avg, diff: avg != null ? amt - avg : null, rate: avg ? amt / avg - 1 : null, high: isMonth && avg != null && amt > avg,
             topProj: tp, topSubj: ts, topOrder: to };
  });
  const typeNames = [...new Set([...RZ.potype.map((x) => x.type), ...Object.keys(pType).filter((k) => k !== "(blank)")])];
  if (pType["(blank)"]) typeNames.push("(blank)");
  const typeRows = typeNames.map((t) => {
    const l = inP.filter((x) => (x.type || "(blank)") === t), amt = l.reduce((s, x) => s + x.amt, 0);
    const avg = LY ? LY.typeAvg[t] || 0 : null, cyAvg = CY ? CY.typeAvg[t] || 0 : null;
    const ts = top(l, (x) => x.r.subject);
    return { type: t, amt, lines: l.length, lyAvg: avg, cyAvg, rate: avg ? amt / avg - 1 : null, high: isMonth && avg != null && amt > avg, topSubj: ts };
  }).filter((x) => x.amt || x.lyAvg);

  // 期間內的訂單、料號、Subject
  const grp = (list, f, extra) => {
    const m = new Map();
    for (const x of list) { const k = f(x); const o = m.get(k) || { key: k, amt: 0, lines: 0, qty: 0 }; o.amt += x.amt; o.lines++; o.qty += x.r.qty; if (extra) extra(o, x); m.set(k, o); }
    return [...m.values()].sort((a, b) => b.amt - a.amt);
  };
  const orders = grp(inP, (x) => x.r.order, (o, x) => { o.ns = x.ns; o.day = o.day == null ? x.day : Math.min(o.day, x.day); o.subject = o.subject || x.r.subject; o.type = o.type || x.type; }).slice(0, 20).map((o) => Object.assign(o, { date: iso(o.day) }));
  const parts = grp(inP, (x) => x.r.part, (o, x) => { o.desc = o.desc || x.r.desc; o.proj = projOf(x.r); }).slice(0, 15);
  const subjects = grp(inP, (x) => x.r.subject || "(blank)", (o, x) => { o.type = o.type || x.type; }).slice(0, 15);

  // 本月的週（週一到週日，切在月底）
  const weeks = [];
  { const first = dayNo(cy, cm, 1); let s = first, e = s + (6 - dow(s)); if (dow(s) >= 5) e += 7;
    while (s <= dmax) { const to = Math.min(e, dmax, dayNo(cy, cm + 1, 1) - 1); const l = rows.filter((x) => x.day >= s && x.day <= to);
      weeks.push({ label: s === to ? md(s) : `${md(s)}-${md(to)}`, from: iso(s), to: iso(to), tot: l.reduce((a, x) => a + x.amt, 0), ns: sumBy(l, (x) => x.ns), type: sumBy(l, (x) => x.type || "(blank)") });
      s = to + 1; e = s + 6; } }

  // Q_Project
  let qp = null;
  {
    let qy, qq, a, b, picked = false;
    if (sel.group === "quarter") { [qy] = ofDay(pf); qq = Math.ceil(ofDay(pf)[1] / 3); a = pf; b = pt; picked = true; }
    else { const q = Math.ceil(cm / 3) - 1; qy = q === 0 ? cy - 1 : cy; qq = q === 0 ? 4 : q; a = dayNo(qy, qq * 3 - 2, 1); b = dayNo(qy, qq * 3 + 1, 1) - 1; }
    const l = rows.filter((x) => x.day >= a && x.day <= b);
    if (l.length) {
      const P2 = new Map();
      let none = 0;
      for (const x of l) {
        const pr = projOf(x.r);
        const toks = pr ? pr.split(/\s*;\s*/).filter(Boolean) : [];
        if (!toks.length) { none += x.amt; continue; }
        for (const tk of toks) {
          const o = P2.get(tk) || { proj: tk, ded: 0, com: 0, byNs: {} };
          if (toks.length === 1) { o.ded += x.amt; o.byNs[x.ns] = (o.byNs[x.ns] || 0) + x.amt; } else o.com += x.amt;
          P2.set(tk, o);
        }
      }
      const list = [...P2.values()].map((o) => Object.assign(o, { tot: o.ded + o.com })).sort((x, y) => y.tot - x.tot);
      const tot = l.reduce((s, x) => s + x.amt, 0);
      const top6 = list.slice(0, 6).map((o) => { let mx = null; for (const n of NS) if (o.byNs[n] && (!mx || o.byNs[n] > mx[1])) mx = [n, o.byNs[n]]; return Object.assign(o, { maxNs: mx }); });
      qp = { label: `${qy} Q${qq}`, from: iso(a), to: iso(b), picked, total: tot, top: top6, nProj: list.length, none, src: crit ? "crit" : "file" };
    }
  }

  // 檢查
  const checks = [];
  checks.push({ level: "info", key: "rz_lines", args: [S.cust.n, rows.length.toLocaleString(), iso(dmin), iso(dmax)] });
  const ex = Object.entries(excl);
  if (ex.length) checks.push({ level: "info", key: "rz_excl", args: [ex.map(([k, v]) => `${k}（${v}）`).join("、"), fmt0(exclAmt)] });
  if (noDate) checks.push({ level: "warn", key: "rz_nodate", args: [noDate] });
  const blank = rows.filter((x) => !x.type);
  if (blank.length) checks.push({ level: "warn", key: "rz_blank", args: [blank.length, fmt0(blank.reduce((s, x) => s + x.amt, 0)), [...new Set(blank.map((x) => x.r.subject || "(blank)"))].slice(0, 5).join("、")] });
  if (H) checks.push({ level: "info", key: "rz_hist", args: [S.cust.histName, H.sheets.join("、"), months.filter((m) => m.src === "hist").length, firstFull] });
  else checks.push({ level: "warn", key: "rz_nohist", args: [] });
  checks.push({ level: LY ? (LY.months < 12 ? "warn" : "info") : "warn", key: LY ? "rz_base" : "rz_nobase", args: [cy - 1, LY ? LY.months : 0, LY ? fmt0(LY.avg) : ""] });
  if (H) {
    const diffs = Object.keys(lineMonth).filter((k) => k >= firstFull && H.ns[k]).map((k) => [k, lineMonth[k].tot - NS.reduce((s, n) => s + (H.ns[k][n] || 0), 0)]).filter(([, d]) => Math.abs(d) >= 1);
    if (diffs.length) checks.push({ level: "info", key: "rz_histdiff", args: [diffs.map(([k, d]) => `${mLabel(k)}（${d > 0 ? "+" : "−"}${fmt0(Math.abs(d)).slice(1)}）`).join("、")] });
  }
  if (!crit) checks.push({ level: "info", key: "rz_nocrit", args: [] });

  return {
    from: iso(dmin), to: iso(dmax), NS, months, years, ly: cy - 1, cy, LY: LY && { avg: LY.avg, nsAvg: LY.nsAvg, typeAvg: LY.typeAvg, months: LY.months, tot: LY.tot },
    CY: CY && { avg: CY.avg, nsAvg: CY.nsAvg, n: CY.n, tot: CY.tot }, periods: P,
    period: { key: sel.key, label: sel.label, group: sel.group, from: iso(pf), to: iso(pt), tot: pTot, ns: pNs, type: pType, lines: inP.length, orders: new Set(inP.map((x) => x.r.order)).size, prev, prevLabel, isMonth, monthKey: selMonthKey, file: sel.file || "" },
    nsRows, typeRows, orders, parts, subjects, weeks, qp, checks,
  };
}
function raisedDetail() {
  if (!S.cust) return null;
  const crit = S.crit && S.crit.map, nsSet = new Set((RZ || {}).ns || DEFAULT_RAISED.ns);
  if (!RZ) setRaisedRules(null);
  const head = ["Order Date", "Source Systems", "Customer Code", "Customer Name", "Order Number", "Order Type", "Part Number", "Part Description", "Item Type", "Order Qty", "Unit Price", "Line Total", "Order Status", "Subject", "PO Type", "Project", "NS"];
  const aoa = [head];
  for (const r of [...S.cust.rows].sort((a, b) => (a.day || 0) - (b.day || 0) || (a.order < b.order ? -1 : 1))) {
    const proj = crit ? ((crit.get(r.part) || {}).proj || "") : r.proj0 || "";
    aoa.push([r.day != null ? iso(r.day) : "", r.sys, r.ns, r.nsName, r.order, r.type, r.part, r.desc, r.item, r.qty, r.price, Math.round(r.amt * 100) / 100, r.status, r.subject, poTypeOf(r.subject), proj, nsSet.has(r.ns.toUpperCase()) ? "Y" : ""]);
  }
  return aoa;
}

// ------------------------------------------------------------ AIO Part Per Case（每個保固內維修 Case 平均用幾個零件）
/* 依《Part Per Case Report SOP》：
 *  - Total Part Used＝NumberOfUsedParts 加總；Total Case Closed（Incident）＝Case 數；Part Per Case（Incident）＝前者 ÷ 後者
 *  - Case Require Part：只算 NumberOfUsedParts ≠ 0 的 Case（樞紐的 slicer 不選 0）
 *  - 只算 WarrantyClassification＝In Warranty；ProposalStatus 可在分類規則排除
 *  - M/去年 AVG＝今年 Total Case Closed（Incident）的月平均 ÷ 去年月平均 − 1（主檔 Summary 的 I 欄）
 * AIO 匯出很大（一年約 70 萬個 Case），匯入時就依 NS × 年月 × 保固 × ProposalStatus × 是否用料 加總，只存加總；
 * 新的匯入取代舊匯入裡相同年月的資料。主檔 Summary 工作表的各年數字當歷史。 */
const NS_COLS = ["ns", "nscode", "serviceentity", "entity", "finreventity", "company", "customercode", "servicecenter", "ownerns"];
const CLOSE_COLS = ["closedate", "closeddate", "caseclosedate", "caseclosedate", "repaircompletedate", "completedate"];
function parsePpc(r, nsList) {
  const hdr = r.rows[r.hr] || [], c = colMap(hdr);
  const nsSet = new Set(nsList);
  const sample = r.rows.slice(r.hr + 1, r.hr + 2001);
  // NS 欄：先找常見欄名，找不到就找「值大多是 NS 代碼」的欄
  let nsCol = NS_COLS.map((k) => c[k]).find((i) => i != null);
  if (nsCol == null) {
    let best = -1, bestHit = 0;
    hdr.forEach((_, i) => { const hit = sample.filter((row) => row && nsSet.has(str(row[i]).toUpperCase())).length; if (hit > bestHit) { best = i; bestHit = hit; } });
    if (bestHit >= sample.length * 0.5) nsCol = best;
  }
  if (nsCol == null) throw new Error("找不到 NS 欄（欄名 NS、ServiceEntity…，或值是 NS 代碼的欄）");
  let dCol = CLOSE_COLS.map((k) => c[k]).find((i) => i != null);
  if (dCol == null) dCol = Object.entries(c).filter(([k]) => /close/.test(k) && /date/.test(k)).map(([, i]) => i)[0];
  const yCol = c.year, mCol = c.month;
  if (dCol == null && yCol == null) throw new Error("找不到結案日（CloseDate）或 Year 欄");
  const wCol = c.warrantyclassification, pCol = c.proposalstatus, uCol = c.numberofusedparts, idCol = c.caseid;
  const agg = new Map(); let n = 0, noDate = 0, dmin = Infinity, dmax = -Infinity;
  const seen = new Set();
  for (let i = r.hr + 1; i < r.rows.length; i++) {
    const row = r.rows[i]; if (!row) continue;
    const id = str(row[idCol]); if (!id) continue;
    if (seen.has(id)) continue; seen.add(id);
    let y, m;
    if (dCol != null) { const d = ymdOf(row[dCol]); if (d) { [y, m] = d; const dn = dayNo(...d); if (dn < dmin) dmin = dn; if (dn > dmax) dmax = dn; } }
    if (y == null && yCol != null) { y = +num(row[yCol]) || null; m = mCol != null ? +num(row[mCol]) || 0 : 0; }
    if (!y) { noDate++; continue; }
    const parts = num(row[uCol]);
    const k = [str(row[nsCol]).toUpperCase(), y, m || 0, wCol != null ? str(row[wCol]) : "", pCol != null ? str(row[pCol]) : "", parts !== 0 ? 1 : 0].join("|");
    const o = agg.get(k) || { cases: 0, parts: 0 }; o.cases++; o.parts += parts; agg.set(k, o);
    n++;
  }
  if (!n) throw new Error("empty");
  const rows = [...agg.entries()].map(([k, v]) => { const [ns, y, m, w, ps, req] = k.split("|"); return { ns, y: +y, m: +m, w, ps, req: +req, cases: v.cases, parts: v.parts }; });
  return { rows, cases: n, noDate, dmin: isFinite(dmin) ? dmin : null, dmax: isFinite(dmax) ? dmax : null,
           cols: { ns: str(hdr[nsCol]), date: dCol != null ? str(hdr[dCol]) : "", year: yCol != null ? "Year" : "", warranty: wCol != null, status: pCol != null } };
}
/* 主檔 Summary：NS（合併儲存格，往下沿用）、Year、Total Part Used、Total Case Closed (Incident)、…、Total Case Closed (Case Require Part) */
function parsePpcHistory(u8, names) {
  const name = names.find((n) => /^summary$/i.test(n.trim()));
  if (!name) return null;
  const rows = sheetRows(XLSX.read(u8, { type: "array", sheets: [name], dense: true }), name);
  const hi = rows.findIndex((r) => r && r.some((v) => norm(v) === "year") && r.some((v) => norm(v) === "totalpartused"));
  if (hi < 0) return null;
  const h = rows[hi].map(norm);
  const idx = (re, nth) => { let k = -1; for (let i = 0; i < h.length; i++) if (re.test(h[i])) { k++; if (k === (nth || 0)) return i; } return -1; };
  const iNs = h.indexOf("ns"), iY = h.indexOf("year");
  const iP1 = idx(/^totalpartused$/, 0), iC1 = idx(/^totalcaseclosed/, 0), iP2 = idx(/^totalpartused$/, 1), iC2 = idx(/^totalcaseclosed/, 1);
  const out = {}; let ns = "";
  for (const r of rows.slice(hi + 1)) {
    if (!r) continue;
    if (iNs >= 0 && str(r[iNs])) ns = str(r[iNs]).toUpperCase();
    const y = +num(r[iY]); if (!ns || !(y > 2000)) continue;
    (out[ns] = out[ns] || {})[y] = { parts: num(r[iP1]), cases: num(r[iC1]), partsReq: iP2 >= 0 ? num(r[iP2]) : null, casesReq: iC2 >= 0 ? num(r[iC2]) : null };
  }
  return Object.keys(out).length ? { sheet: name.trim(), ns: out } : null;
}

function computePpc({ rules }) {
  const imps = IMP.filter((x) => x.kind === "ppc").sort((a, b) => a.at - b.at);
  if (!imps.length) throw new Error("請先匯入 AIO Part Per Case 資料");
  const R = (rules && rules.ppc) || {};
  const NS = listOf((rules && rules.raised && rules.raised.ns) || DEFAULT_RAISED.ns).map((x) => x.toUpperCase());
  const warranty = str(R.warranty == null ? "In Warranty" : R.warranty).toLowerCase();
  const exclPs = new Set(listOf(R.excludeStatus || []).map((x) => x.toLowerCase()));
  // 每個年月以最新一次匯入為準
  const owner = {};
  for (const imp of imps) for (const r of imp.rows) owner[`${r.y}-${r.m}`] = imp.id;
  const lines = [];
  for (const imp of imps) for (const r of imp.rows) if (owner[`${r.y}-${r.m}`] === imp.id) lines.push(r);
  const psCount = {}, wCount = {};
  for (const r of lines) { psCount[r.ps || "(blank)"] = (psCount[r.ps || "(blank)"] || 0) + r.cases; wCount[r.w || "(blank)"] = (wCount[r.w || "(blank)"] || 0) + r.cases; }
  const use = lines.filter((r) => NS.includes(r.ns) && (!warranty || !r.w || r.w.toLowerCase() === warranty) && !exclPs.has((r.ps || "").toLowerCase()));
  // NS × 年
  const yr = {}, months = {};
  for (const r of use) {
    const o = ((yr[r.ns] = yr[r.ns] || {})[r.y] = yr[r.ns][r.y] || { parts: 0, cases: 0, partsReq: 0, casesReq: 0, src: "data" });
    o.parts += r.parts; o.cases += r.cases; if (r.req) { o.partsReq += r.parts; o.casesReq += r.cases; }
    if (r.m) { (months[r.y] = months[r.y] || new Set()).add(r.m); }
  }
  const H = [...imps].reverse().find((x) => x.hist);
  if (H) for (const [ns, ys] of Object.entries(H.hist.ns)) for (const [y, v] of Object.entries(ys)) {
    if (!NS.includes(ns)) continue;
    if (!(yr[ns] && yr[ns][y])) (yr[ns] = yr[ns] || {})[y] = Object.assign({ src: "hist" }, v);
  }
  const years = [...new Set(Object.values(yr).flatMap((o) => Object.keys(o).map(Number)))].sort();
  const cy = years[years.length - 1], ly = cy - 1;
  const nMonths = months[cy] ? Math.max(...months[cy]) : 12;
  const ppc = (p, c) => (c ? p / c : null);
  const table = NS.filter((n) => yr[n]).map((n) => {
    const rows = years.filter((y) => yr[n][y]).map((y) => { const v = yr[n][y]; return { y, src: v.src, parts: v.parts, cases: v.cases, ppc: ppc(v.parts, v.cases), partsReq: v.partsReq, casesReq: v.casesReq, ppcReq: ppc(v.partsReq, v.casesReq) }; });
    const c = rows.find((x) => x.y === cy), l = rows.find((x) => x.y === ly), l2 = rows.find((x) => x.y === ly - 1);
    const mAvg = c && l && l.cases ? (c.cases / nMonths) / (l.cases / 12) - 1 : null;
    // 趨勢判斷（SOP 第 3 點）：連續上升／突然上升／連續下降
    let trend = "";
    const p0 = l2 && l2.ppcReq, p1 = l && l.ppcReq, p2 = c && c.ppcReq;
    if (p0 != null && p1 != null && p2 != null) {
      if (p2 > p1 && p1 > p0) trend = "up2"; else if (p2 < p1 && p1 < p0) trend = "down2";
      else if (p1 && p2 / p1 - 1 > 0.1) trend = "jump";
    } else if (p1 && p2 && p2 / p1 - 1 > 0.1) trend = "jump";
    return { ns: n, rows, cur: c || null, last: l || null, mAvg, ppcChg: c && l && l.ppc ? c.ppc / l.ppc - 1 : null, ppcReqChg: c && l && l.ppcReq ? c.ppcReq / l.ppcReq - 1 : null, trend };
  });
  const tot = (y) => { const o = { parts: 0, cases: 0, partsReq: 0, casesReq: 0 }; for (const n of NS) { const v = yr[n] && yr[n][y]; if (v) { o.parts += v.parts; o.cases += v.cases; o.partsReq += v.partsReq || 0; o.casesReq += v.casesReq || 0; } } o.ppc = ppc(o.parts, o.cases); o.ppcReq = ppc(o.partsReq, o.casesReq); return o; };
  const totals = years.map((y) => Object.assign({ y }, tot(y)));
  const C = tot(cy), L = tot(ly);
  // 今年各月（有月份的資料才有）
  const monthly = [];
  for (let m = 1; m <= 12; m++) {
    const sel = use.filter((r) => r.y === cy && r.m === m), prev = use.filter((r) => r.y === ly && r.m === m);
    if (!sel.length && !prev.length) continue;
    const s = (l, f) => l.reduce((a, r) => a + f(r), 0);
    monthly.push({ m, label: MON[m - 1], cases: s(sel, (r) => r.cases), parts: s(sel, (r) => r.parts), casesReq: s(sel, (r) => (r.req ? r.cases : 0)), partsReq: s(sel, (r) => (r.req ? r.parts : 0)),
                   lyCases: prev.length ? s(prev, (r) => r.cases) : null, lyPartsReq: prev.length ? s(prev, (r) => (r.req ? r.parts : 0)) : null, lyCasesReq: prev.length ? s(prev, (r) => (r.req ? r.cases : 0)) : null });
  }
  const rising = table.filter((x) => x.ppcReqChg != null && x.ppcReqChg > 0);
  const checks = [];
  const last = imps[imps.length - 1];
  checks.push({ level: "info", key: "ppc_imp", args: [imps.length, use.reduce((s, r) => s + r.cases, 0).toLocaleString(), cy, nMonths, last.cols ? `${last.cols.ns}／${last.cols.date || last.cols.year}` : ""] });
  if (!lines.some((r) => r.w)) checks.push({ level: "warn", key: "ppc_now", args: [] });
  checks.push({ level: "info", key: "ppc_ps", args: [Object.entries(psCount).sort((a, b) => b[1] - a[1]).map(([k, v]) => `${k} ${v.toLocaleString()}`).join("、"), exclPs.size ? [...exclPs].join("、") : "—"] });
  const other = [...new Set(lines.filter((r) => !NS.includes(r.ns)).map((r) => r.ns))];
  if (other.length) checks.push({ level: "info", key: "ppc_other", args: [other.slice(0, 12).join("、")] });
  if (H) checks.push({ level: "info", key: "ppc_hist", args: [H.name, H.hist.sheet] }); else checks.push({ level: "warn", key: "ppc_nohist", args: [] });
  if (rising.length >= Math.ceil(table.length / 2)) checks.push({ level: "warn", key: "ppc_many", args: [rising.length, table.length] });
  return { NS, years, cy, ly, nMonths, table, totals, C, L, monthly, checks, ps: psCount };
}

/* 匯出用的明細（含圖表的 Excel 由主畫面交給瀏覽器版 Python 寫）：PO 明細或 Raised Amount 的 raw data */
function detailRows({ kind }) {
  if (kind === "raised") {
    const aoa = raisedDetail(); if (!aoa) return null;
    return { name: "raw data", head: aoa[0], rows: aoa.slice(1), fmt: ["text", "text", "text", "text", "text", "text", "text", "text", "text", "int", "money", "money", "text", "text", "text", "text", "text"] };
  }
  if (!S.po) return null;
  const crit = S.crit && S.crit.map;
  const head = ["POOrderDate", "PONbr", "LineItem", "PartNo", "SupplierName", "SubType", "Warehouse", "POStatus", "Category", "Central", "Part Rank", "Topmost PN", "Project", "Total PO Cost"];
  const rows = [...S.po.rows].sort((a, b) => a.day - b.day || (a.po < b.po ? -1 : 1)).map((r) => {
    const c = crit && crit.get(r.part);
    const top = c && c.top ? c.top : r.part;
    const proj = crit ? (c && c.proj) || (c && c.top && crit.get(c.top) && crit.get(c.top).proj) || "" : "";
    return [iso(r.day), r.po, r.line, r.part, r.sup, r.sub, r.wh, r.status, r.cat, r.cen ? "Y" : "", r.grp || r.rank, top, proj, Math.round(r.amt * 100) / 100];
  });
  return { name: "PO detail", head, rows, fmt: ["text", "text", "text", "text", "text", "text", "text", "text", "text", "text", "text", "text", "text", "money"] };
}
