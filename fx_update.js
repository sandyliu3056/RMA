/* 「NS Exchange Rate in CSS」活頁簿：讀趨勢、把新的月份寫進去（給 inv_worker.js 用，importScripts）。
 * 直接改 xlsx 裡的 XML（用 SheetJS 內建的 CFB 讀寫 zip），所以原本的圖表、表格、格式都會保留：
 *   - Trend_Exchange Rate：填入新月份那一欄（已有空白欄就直接填、沒有就在最後一個月後面插一欄），「2025 End Vs. Latest Month%」改用新月份
 *   - Trend_Local：在最後一個月後面插一欄新月份，「Latest Month Vs. 2025 End %」與 MOM 改用新月份
 *   - Raw Data_Currency：最左邊插一個新月份區塊（NS、Total Std Cost、Total Std Cost USD、Ex. Rate in CSS）
 *   - 兩張趨勢表的每張圖都延伸到新月份（沿用 Excel 預設的配色順序）
 * 讀：FX.read(buf) → { months, rate:{ns:{label:v}}, local:{...}, rawLatest }
 * 寫：FX.update(buf, { month:"2026-11", data:{ NS:{ loc, usd } } }) → Uint8Array */
(function (root) {
  "use strict";
  const td = new TextDecoder(), te = new TextEncoder();

  // ---------------------------------------------------------------- zip
  const zOpen = (buf) => XLSX.CFB.read(buf instanceof Uint8Array ? buf : new Uint8Array(buf), { type: "array" });
  const zGet = (z, p) => { const e = XLSX.CFB.find(z, "/" + p); return e && e.content ? td.decode(e.content) : null; };
  const zSet = (z, p, s) => { const e = XLSX.CFB.find(z, "/" + p); e.content = te.encode(s); e.size = e.content.length; };
  const zDel = (z, p) => { if (XLSX.CFB.find(z, "/" + p)) XLSX.CFB.utils.cfb_del(z, "/" + p); };
  const zList = (z) => z.FullPaths.map((p) => p.replace(/^Root Entry\//, "")).filter((p) => p && !p.endsWith("/") && !p.startsWith("\u0001"));

  // ---------------------------------------------------------------- 欄位
  const c2n = (c) => { let n = 0; for (const ch of c) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
  const n2c = (n) => { let s = ""; while (n) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = (n - 1 - r) / 26; } return s; };
  const splitRef = (ref) => { const m = /^(\$?)([A-Z]+)(\$?)(\d+)$/.exec(ref); return m && { ca: m[1], col: c2n(m[2]), ra: m[3], row: +m[4] }; };
  const xmlEsc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const unEsc = (s) => s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
  const num = (v) => (typeof v === "number" ? v : Number(v));
  const fmtNum = (v) => (Number.isInteger(v) ? String(v) : String(+v.toPrecision(17)));

  // 月份標籤："2026-11" ↔ "2026. 11"（匯率表）／"2026.11"（當地幣表）／202611（Raw Data）
  const keyOf = (label) => { const m = /^\s*(\d{4})\s*[.\-/]\s*(\d{1,2})\s*$/.exec(String(label)); return m ? `${m[1]}-${m[2].padStart(2, "0")}` : (/^\d{6}$/.test(String(label)) ? `${String(label).slice(0, 4)}-${String(label).slice(4)}` : null); };

  // ---------------------------------------------------------------- 活頁簿結構
  function book(z) {
    const wb = zGet(z, "xl/workbook.xml"), rels = zGet(z, "xl/_rels/workbook.xml.rels");
    const target = {};
    for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) { const id = /Id="([^"]+)"/.exec(m[0])[1], t = /Target="([^"]+)"/.exec(m[0])[1]; target[id] = t.replace(/^\/?xl\//, "").replace(/^\//, ""); }
    const sheets = [];
    for (const m of wb.matchAll(/<sheet\b[^>]*>/g)) {
      const name = unEsc(/name="([^"]*)"/.exec(m[0])[1]), rid = /r:id="([^"]+)"/.exec(m[0])[1];
      const path = "xl/" + target[rid];
      const relPath = path.replace(/([^/]+)$/, "_rels/$1.rels");
      const srels = zGet(z, relPath) || "";
      const tables = [...srels.matchAll(/<Relationship\b[^>]*Target="([^"]*tables\/[^"]+)"[^>]*>/g)].map((x) => "xl/tables/" + x[1].split("/").pop());
      sheets.push({ name, path, tables });
    }
    const sstXml = zGet(z, "xl/sharedStrings.xml") || '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"></sst>';
    const sst = [...sstXml.matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) => unEsc([...m[1].matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map((x) => x[1]).join("")));
    return { sheets, sst, sstXml };
  }
  function sstIndex(B, s) {
    const i = B.sst.indexOf(s); if (i >= 0) return i;
    B.sst.push(s);
    B.sstXml = B.sstXml.replace(/<\/sst>\s*$/, `<si><t xml:space="preserve">${xmlEsc(s)}</t></si></sst>`);
    return B.sst.length - 1;
  }

  // 工作表的儲存格：{ ref → {xml, s, t, f, v} }
  function cells(xml) {
    const out = {};
    for (const m of xml.matchAll(/<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const attrs = m[2], inner = m[3] || "";
      const v = /<v>([\s\S]*?)<\/v>/.exec(inner), f = /<f\b[^>]*>([\s\S]*?)<\/f>|<f\b[^>]*\/>/.exec(inner);
      out[m[1]] = { s: (/\bs="(\d+)"/.exec(attrs) || [])[1], t: (/\bt="(\w+)"/.exec(attrs) || [])[1], v: v ? unEsc(v[1]) : null, f: f ? f[0] : null };
    }
    return out;
  }
  const cellVal = (B, c) => (!c || c.v == null ? null : c.t === "s" ? B.sst[+c.v] : c.t === "str" || c.t === "inlineStr" ? c.v : num(c.v));

  // 取代或新增一格（保留原本的樣式）
  function putCell(xml, ref, inner, opts) {
    const o = opts || {};
    const re = new RegExp(`<c r="${ref}"([^>]*?)(?:\\/>|>[\\s\\S]*?<\\/c>)`);
    const m = re.exec(xml);
    const sOld = m ? (/\bs="(\d+)"/.exec(m[1]) || [])[1] : null;
    const s = o.s != null ? o.s : sOld;
    const cell = `<c r="${ref}"${s != null ? ` s="${s}"` : ""}${o.t ? ` t="${o.t}"` : ""}>${inner}</c>`;
    if (m) return xml.slice(0, m.index) + cell + xml.slice(m.index + m[0].length);
    // 新增：放進該列、依欄位順序
    const { col, row } = splitRef(ref);
    const rre = new RegExp(`<row r="${row}"([^>]*?)(?:\\/>|>([\\s\\S]*?)<\\/row>)`);
    const rm = rre.exec(xml);
    if (!rm) {
      // 該列不存在：插在下一列之前
      const rows = [...xml.matchAll(/<row r="(\d+)"/g)];
      const nx = rows.find((x) => +x[1] > row);
      const rowXml = `<row r="${row}">${cell}</row>`;
      const at = nx ? nx.index : xml.indexOf("</sheetData>");
      return xml.slice(0, at) + rowXml + xml.slice(at);
    }
    const body = rm[2] || "";
    const parts = [...body.matchAll(/<c r="([A-Z]+)\d+"[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g)];
    const after = parts.find((p) => c2n(p[1]) > col);
    const newBody = after ? body.slice(0, after.index) + cell + body.slice(after.index) : body + cell;
    const rowOpen = `<row r="${row}"${rm[1].replace(/\/$/, "")}>`;
    return xml.slice(0, rm.index) + rowOpen + newBody + "</row>" + xml.slice(rm.index + rm[0].length);
  }
  const numInner = (v) => `<v>${fmtNum(v)}</v>`;

  // ---------------------------------------------------------------- <cols>：展開成每欄、插欄、取消隱藏
  function colsExpand(xml) {
    const m = /<cols>([\s\S]*?)<\/cols>/.exec(xml); if (!m) return null;
    const list = [];
    for (const c of m[1].matchAll(/<col\b([^>]*)\/>/g)) {
      const a = c[1], mn = +/min="(\d+)"/.exec(a)[1], mx = +/max="(\d+)"/.exec(a)[1];
      list.push({ mn, mx, a: a.replace(/\s*min="\d+"/, "").replace(/\s*max="\d+"/, "") });
    }
    return { m, list };
  }
  function colsWrite(xml, C) {
    const s = C.list.filter((x) => x.mn <= x.mx).sort((a, b) => a.mn - b.mn).map((x) => `<col min="${x.mn}" max="${x.mx}"${x.a}/>`).join("");
    return xml.slice(0, C.m.index) + `<cols>${s}</cols>` + xml.slice(C.m.index + C.m[0].length);
  }
  function colsInsert(xml, at, n, likeCol) {
    const C = colsExpand(xml); if (!C) return xml;
    const out = [];
    for (const x of C.list) {
      if (x.mx < at) out.push(x);
      else if (x.mn >= at) out.push({ mn: Math.min(16384, x.mn + n), mx: Math.min(16384, x.mx + n), a: x.a });
      else { out.push({ mn: x.mn, mx: at - 1, a: x.a }); out.push({ mn: at + n, mx: Math.min(16384, x.mx + n), a: x.a }); }
    }
    const attrOf = (c) => { const x = C.list.find((o) => c >= o.mn && c <= o.mx); return x ? x.a : null; };
    for (let i = 0; i < n; i++) { const a = attrOf(likeCol + (n > 1 ? i : 0)); if (a != null) out.push({ mn: at + i, mx: at + i, a: a.replace(/\s*hidden="1"/, "").replace(/\s*outlineLevel="\d+"/, "").replace(/\s*collapsed="1"/, "") }); }
    C.list = out;
    return colsWrite(xml, C);
  }
  function colsUnhide(xml, col) {
    const C = colsExpand(xml); if (!C) return xml;
    const out = [];
    for (const x of C.list) {
      if (col < x.mn || col > x.mx || !/hidden="1"/.test(x.a)) { out.push(x); continue; }
      if (x.mn < col) out.push({ mn: x.mn, mx: col - 1, a: x.a });
      out.push({ mn: col, mx: col, a: x.a.replace(/\s*hidden="1"/, "").replace(/\s*outlineLevel="\d+"/, "") });
      if (x.mx > col) out.push({ mn: col + 1, mx: x.mx, a: x.a });
    }
    C.list = out;
    return colsWrite(xml, C);
  }

  // ---------------------------------------------------------------- 插欄（工作表、表格、其他工作表與圖表裡指向它的參照）
  const shiftCol = (col, at, n) => (col >= at ? col + n : col);
  function shiftA1(s, at, n) {   // 一般儲存格參照（不含工作表名稱）
    return s.replace(/(^|[^A-Za-z0-9_\[!'.])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])/g, (all, pre, ca, c, ra, r) => `${pre}${ca}${n2c(shiftCol(c2n(c), at, n))}${ra}${r}`);
  }
  function shiftSheetRefs(s, sheet, at, n) {   // 'Sheet'!A1、'Sheet'!$A$1:$B$2、'Sheet'!K:K
    const nm = sheet.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    return s.replace(new RegExp(`('${nm}'|${/^[A-Za-z0-9_]+$/.test(sheet) ? nm : "(?!)"})!([$A-Z0-9:]+)`, "g"), (all, pre, refs) =>
      pre + "!" + refs.replace(/(\$?)([A-Z]{1,3})(?=\$?\d|:|$)/g, (x, d, c) => d + n2c(shiftCol(c2n(c), at, n))));
  }
  function insertCols(z, B, sh, at, n, likeCol) {
    let x = zGet(z, sh.path);
    x = x.replace(/<c r="([A-Z]+)(\d+)"/g, (a, c, r) => `<c r="${n2c(shiftCol(c2n(c), at, n))}${r}"`);
    x = x.replace(/(<f\b[^>]*>)([^<]*)(<\/f>)/g, (a, o, f, cl) => o + shiftA1(f, at, n) + cl);
    x = x.replace(/(<f\b[^>]*\bref=")([A-Z]+\d+(?::[A-Z]+\d+)?)"/g, (a, o, r) => o + shiftA1(r, at, n) + '"');
    x = x.replace(/(<(?:dimension|autoFilter|mergeCell|selection)\b[^>]*\b(?:ref|sqref)=")([^"]+)"/g, (a, o, r) => o + shiftA1(r, at, n) + '"');
    x = x.replace(/(<(?:conditionalFormatting|dataValidation)\b[^>]*\bsqref=")([^"]+)"/g, (a, o, r) => o + shiftA1(r, at, n) + '"');
    x = x.replace(/ spans="[^"]*"/g, "");
    x = colsInsert(x, at, n, likeCol);
    zSet(z, sh.path, x);
    // 表格
    for (const tp of sh.tables) {
      let t = zGet(z, tp);
      const ref = /<table\b[^>]*\bref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/.exec(t);
      const c1 = c2n(ref[1]), c2 = c2n(ref[3]);
      if (at > c2) continue;
      if (at <= c1) { t = t.replace(/(\bref=")([^"]+)"/g, (a, o, r) => o + shiftA1(r, at, n) + '"'); zSet(z, tp, t); continue; }
      // 表格中間插欄：加 tableColumn
      const nr = `${ref[1]}${ref[2]}:${n2c(c2 + n)}${ref[4]}`;
      t = t.replace(/(<(?:table|autoFilter)\b[^>]*\bref=")[^"]+"/g, (a, o) => o + nr + '"');
      const colsXml = /<tableColumns count="(\d+)">([\s\S]*?)<\/tableColumns>/.exec(t);
      const items = [...colsXml[2].matchAll(/<tableColumn\b[\s\S]*?(?:\/>|<\/tableColumn>)/g)].map((m) => m[0]);
      let maxId = Math.max(...items.map((s) => +/\bid="(\d+)"/.exec(s)[1]));
      const like = items[likeCol - c1] || items[at - 1 - c1];
      const dxf = (/dataDxfId="(\d+)"/.exec(like) || [])[1];
      const adds = [];
      for (let i = 0; i < n; i++) adds.push({ id: ++maxId, dxf });
      sh._newTableCols = (sh._newTableCols || []).concat(adds.map((a) => ({ tp, id: a.id })));
      const mk = (a, name) => `<tableColumn id="${a.id}" name="${xmlEsc(name)}"${a.dxf != null ? ` dataDxfId="${a.dxf}"` : ""}/>`;
      const placeholder = adds.map((a) => mk(a, `__NEW_${a.id}__`));
      items.splice(at - c1, 0, ...placeholder);
      t = t.slice(0, colsXml.index) + `<tableColumns count="${items.length}">${items.join("")}</tableColumns>` + t.slice(colsXml.index + colsXml[0].length);
      zSet(z, tp, t);
    }
    // 其他工作表、表格、圖表裡指向這張工作表的參照
    for (const p of zList(z)) {
      if (!/\.xml$/.test(p) || !/^xl\/(worksheets|tables|charts)\//.test(p)) continue;
      const s = zGet(z, p); if (!s || s.indexOf(sh.name) < 0) continue;
      const s2 = shiftSheetRefs(s, sh.name, at, n); if (s2 !== s) zSet(z, p, s2);
    }
  }
  function nameTableCol(z, sh, label) {
    for (const nc of sh._newTableCols || []) {
      const t = zGet(z, nc.tp); const re = new RegExp(`name="__NEW_${nc.id}__"`);
      if (re.test(t)) { zSet(z, nc.tp, t.replace(re, `name="${xmlEsc(label)}"`)); }
    }
    sh._newTableCols = [];
  }

  // ---------------------------------------------------------------- 讀一張趨勢表：表頭列、NS 欄、月份欄
  function readTrend(z, B, sh) {
    const x = zGet(z, sh.path), C = cells(x);
    // 表頭列：第一列裡至少有兩個月份標籤
    let hdrRow = 0, months = [];
    for (let r = 1; r <= 10 && !hdrRow; r++) {
      const ms = Object.entries(C).filter(([ref]) => splitRef(ref).row === r).map(([ref, c]) => ({ col: splitRef(ref).col, label: cellVal(B, c) })).filter((o) => o.label != null && keyOf(o.label));
      if (ms.length >= 2) { hdrRow = r; months = ms.sort((a, b) => a.col - b.col).map((o) => ({ col: o.col, label: String(o.label), key: keyOf(o.label) })); }
    }
    if (!hdrRow) return null;
    const firstM = months[0].col;
    // NS 欄：月份欄左邊、表頭列下方大多是文字的那一欄
    let nsCol = firstM - 1;
    const rows = {};
    for (const [ref, c] of Object.entries(C)) {
      const { col, row } = splitRef(ref);
      if (row <= hdrRow) continue;
      if (col === nsCol) { const v = cellVal(B, c); if (typeof v === "string" && v.trim()) (rows[row] = rows[row] || { row }).ns = v.trim(); }
    }
    for (const [ref, c] of Object.entries(C)) {
      const { col, row } = splitRef(ref);
      if (!rows[row]) continue;
      const m = months.find((o) => o.col === col);
      if (m) { const v = cellVal(B, c); (rows[row].vals = rows[row].vals || {})[m.key] = typeof v === "number" ? v : null; }
    }
    const list = Object.values(rows).filter((r) => r.ns).sort((a, b) => a.row - b.row);
    // 已填資料的最後一個月
    const filled = months.filter((m) => list.some((r) => r.vals && r.vals[m.key] != null));
    // 標題右邊的計算欄（Latest… %、MOM、NS）
    const extra = Object.entries(C).filter(([ref]) => splitRef(ref).row === hdrRow).map(([ref, c]) => ({ col: splitRef(ref).col, label: String(cellVal(B, c) == null ? "" : cellVal(B, c)) })).filter((o) => o.col > months[months.length - 1].col && o.label.trim());
    return { sh, hdrRow, nsCol, months, filled, rows: list, extra, cells: C, xml: x };
  }

  // ---------------------------------------------------------------- 圖表：延伸到新月份
  const PAL_VAR = ["", '<a:lumMod val="60000"/>', '<a:lumMod val="80000"/><a:lumOff val="20000"/>', '<a:lumMod val="80000"/>', '<a:lumMod val="60000"/><a:lumOff val="40000"/>', '<a:lumMod val="50000"/>'];
  const autoColor = (idx) => `<a:schemeClr val="accent${(idx % 6) + 1}">${PAL_VAR[Math.floor(idx / 6) % PAL_VAR.length]}</a:schemeClr>`;
  function sheetRefRe(name) { const nm = name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"); return `(?:'${nm}'|${nm})!`; }
  function extendCharts(z, sheetName, prevCol, newCol, hdrRow, label, valueOfRow, uid) {
    const SR = sheetRefRe(sheetName);
    const P = n2c(prevCol), N = n2c(newCol);
    let changed = 0;
    for (const p of zList(z)) {
      if (!/^xl\/charts\/chart\d+\.xml$/.test(p)) continue;
      let t = zGet(z, p);
      if (!new RegExp(SR).test(t)) continue;
      const sers = [...t.matchAll(/<c:ser>[\s\S]*?<\/c:ser>/g)].map((m) => m[0]);
      const valCol = (s) => { const m = new RegExp(`<c:val>[\\s\\S]*?<c:f>${SR}\\$?([A-Z]+)\\$?(\\d+)<\\/c:f>`).exec(s); return m ? { col: c2n(m[1]), row: +m[2] } : null; };
      let target = sers.find((s) => { const v = valCol(s); return v && v.col === newCol; });
      if (!target) {
        const src = sers.find((s) => { const v = valCol(s); return v && v.col === prevCol; });
        if (!src) continue;
        const mx = Math.max(...[...t.matchAll(/<c:idx val="(\d+)"\/>/g)].map((m) => +m[1]));
        let n = src.replace(new RegExp(`(${SR})\\$${P}\\$(\\d+)(?::\\$${P}\\$(\\d+))?`, "g"), (a, pre, r1, r2) => `${pre}$${N}$${r1}` + (r2 ? `:$${N}$${r2}` : ""));
        n = n.replace(/<c:idx val="\d+"\/>/, `<c:idx val="${mx + 1}"/>`).replace(/<c:order val="\d+"\/>/, `<c:order val="${mx + 1}"/>`);
        n = n.replace(/(<\/c:tx><c:spPr>[\s\S]*?<a:solidFill>)[\s\S]*?(<\/a:solidFill>)/, `$1${autoColor(mx + 1)}$2`);
        n = n.replace(/<c16:uniqueId val="\{[^}]*\}"\/>/g, () => `<c16:uniqueId val="{${uid()}}"/>`);
        t = t.replace(src, src + n);
        target = n;
      }
      // 快取：標題與數值
      // 數列名稱一律連到表頭儲存格（原檔有些數列的名稱是寫死的文字，複製後會顯示成上個月）
      const q = /^[A-Za-z0-9_]+$/.test(sheetName) ? sheetName : `'${sheetName}'`;
      let s2 = target.replace(/<c:tx>[\s\S]*?<\/c:tx>/, `<c:tx><c:strRef><c:f>${q}!$${N}$${hdrRow}</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${xmlEsc(label)}</c:v></c:pt></c:strCache></c:strRef></c:tx>`);
      const vc = valCol(s2);
      const v = vc ? valueOfRow(vc.row) : null;
      s2 = s2.replace(/(<c:val>[\s\S]*?<c:numCache>)([\s\S]*?)(<\/c:numCache>)/, (a, o, body, cl) => {
        const fc = (/<c:formatCode>[\s\S]*?<\/c:formatCode>/.exec(body) || [""])[0];
        return o + fc + `<c:ptCount val="1"/>` + (v != null ? `<c:pt idx="0"><c:v>${fmtNum(v)}</c:v></c:pt>` : "") + cl;
      });
      t = t.replace(target, s2);
      zSet(z, p, t); changed++;
    }
    return changed;
  }

  // ---------------------------------------------------------------- 公式：簡單算術的快取值
  function evalFormula(f, getRef, getStruct) {
    let e = f.replace(/\w+\[\[#This Row\],\[([^\]]+)\]\]/g, (a, lab) => { const v = getStruct(lab); return v == null ? "NaN" : `(${v})`; });
    e = e.replace(/\$?([A-Z]{1,3})\$?(\d+)/g, (a, c, r) => { const v = getRef(c2n(c), +r); return v == null ? "NaN" : `(${v})`; });
    if (!/^[\d.eE+\-*/() NaN]+$/.test(e)) return null;
    try { const v = Function(`"use strict";return (${e});`)(); return isFinite(v) ? v : null; } catch (err) { return null; }
  }

  // ---------------------------------------------------------------- 讀
  function read(buf) {
    const z = zOpen(buf), B = book(z);
    const shRate = B.sheets.find((s) => /exchange\s*rate/i.test(s.name) && !/raw/i.test(s.name));
    const shLoc = B.sheets.find((s) => /local/i.test(s.name));
    const shRaw = B.sheets.find((s) => /raw/i.test(s.name));
    if (!shRate || !shLoc) throw new Error("找不到 Trend_Exchange Rate／Trend_Local 工作表");
    const R = readTrend(z, B, shRate), L = readTrend(z, B, shLoc);
    if (!R || !L) throw new Error("趨勢表找不到月份表頭");
    const pack = (T) => Object.fromEntries(T.rows.map((r) => [r.ns, r.vals || {}]));
    const months = [...new Set([...R.filled, ...L.filled].map((m) => m.key))].sort();
    return { sheets: { rate: shRate.name, local: shLoc.name, raw: shRaw && shRaw.name }, months, latest: months[months.length - 1] || "",
             rate: pack(R), local: pack(L), ns: R.rows.map((r) => r.ns) };
  }

  // ---------------------------------------------------------------- 寫入新月份
  function update(buf, { month, data }) {
    const z = zOpen(buf), B = book(z);
    let uidN = 0; const uid = () => { const h = (n) => (Date.now() + n + Math.random() * 1e9).toString(16).replace(".", "").padStart(12, "0").slice(-12).toUpperCase(); uidN++; return `${h(1).slice(0, 8)}-${h(2).slice(0, 4)}-4${h(3).slice(0, 3)}-A${h(4).slice(0, 3)}-${h(5)}`; };
    const [yy, mm] = month.split("-");
    const notes = [];
    const rateOf = (ns) => { const d = data[ns]; return d && d.usd ? d.loc / d.usd : null; };

    // ---- 1. 匯率表
    const shRate = B.sheets.find((s) => /exchange\s*rate/i.test(s.name) && !/raw/i.test(s.name));
    let R = readTrend(z, B, shRate);
    if (R.filled.some((m) => m.key === month)) throw new Error(`這個檔案已經有 ${month}`);
    const lastR = R.filled[R.filled.length - 1];
    let col = (R.months.find((m) => m.key === month) || {}).col;
    const rLabel = lastR.label.includes(". ") ? `${yy}. ${mm}` : `${yy}.${mm}`;
    if (!col) {
      col = lastR.col + 1;
      // 最後一個已填月份右邊若是空白的月份欄（例如預留的下個月），就插在它前面
      insertCols(z, B, shRate, col, 1, lastR.col);
      zSet(z, shRate.path, putCell(zGet(z, shRate.path), `${n2c(col)}${R.hdrRow}`, `<v>${sstIndex(B, rLabel)}</v>`, { t: "s", s: R.cells[`${n2c(lastR.col)}${R.hdrRow}`].s }));
      nameTableCol(z, shRate, rLabel);
    }
    R = readTrend(z, B, shRate); // 重新讀（欄位可能已移動）
    let x = colsUnhide(zGet(z, shRate.path), col);
    for (const r of R.rows) {
      const v = rateOf(r.ns);
      const sty = (R.cells[`${n2c(col - 1)}${r.row}`] || {}).s;
      x = putCell(x, `${n2c(col)}${r.row}`, v == null ? "" : numInner(v), { s: (R.cells[`${n2c(col)}${r.row}`] || {}).s || sty });
      if (v == null) notes.push(`${r.ns}：沒有 ${month} 的匯率`);
    }
    // 「… Latest Month%」：公式裡指向上一個最新月份的欄改成新月份
    x = retargetFormulas(x, R, lastR.col, col, B);
    zSet(z, shRate.path, x);
    for (const tp of shRate.tables) zSet(z, tp, zGet(z, tp).replace(/(<calculatedColumnFormula>)([^<]*)(<\/calculatedColumnFormula>)/g, (a, o, f, c) => o + f.replace(new RegExp(`\\b${n2c(lastR.col)}(\\d+)\\b`, "g"), `${n2c(col)}$1`) + c));
    extendCharts(z, shRate.name, lastR.col, col, R.hdrRow, rLabel, (row) => { const r = R.rows.find((o) => o.row === row); return r ? rateOf(r.ns) : null; }, uid);

    // ---- 2. 當地幣表：最後一個月後面插一欄
    const shLoc = B.sheets.find((s) => /local/i.test(s.name));
    let L = readTrend(z, B, shLoc);
    const lastL = L.filled[L.filled.length - 1];
    const lLabel = lastL.label.includes(". ") ? `${yy}. ${mm}` : `${yy}.${mm}`;
    let lcol = (L.months.find((m) => m.key === month) || {}).col;
    if (!lcol) {
      lcol = lastL.col + 1;
      insertCols(z, B, shLoc, lcol, 1, lastL.col);
      zSet(z, shLoc.path, putCell(zGet(z, shLoc.path), `${n2c(lcol)}${L.hdrRow}`, `<v>${sstIndex(B, lLabel)}</v>`, { t: "s", s: L.cells[`${n2c(lastL.col)}${L.hdrRow}`].s }));
      nameTableCol(z, shLoc, lLabel);
    }
    L = readTrend(z, B, shLoc);
    x = zGet(z, shLoc.path);
    for (const r of L.rows) {
      const d = data[r.ns];
      x = putCell(x, `${n2c(lcol)}${r.row}`, d ? numInner(d.loc) : "", { s: (L.cells[`${n2c(lastL.col)}${r.row}`] || {}).s });
    }
    x = retargetFormulas(x, L, lastL.col, lcol, B, { [lastL.label]: lLabel, [(L.filled[L.filled.length - 2] || {}).label]: lastL.label });
    zSet(z, shLoc.path, x);
    for (const tp of shLoc.tables) {
      const prev2 = (L.filled[L.filled.length - 2] || {}).label;
      zSet(z, tp, zGet(z, tp).replace(/(<calculatedColumnFormula>)([^<]*)(<\/calculatedColumnFormula>)/g, (a, o, f, c) =>
        o + swapLabels(f.replace(new RegExp(`\\b${n2c(lastL.col)}(\\d+)\\b`, "g"), `${n2c(lcol)}$1`), { [xmlEsc(lastL.label)]: lLabel, [xmlEsc(prev2 || "")]: lastL.label }) + c));
    }
    extendCharts(z, shLoc.name, lastL.col, lcol, L.hdrRow, lLabel, (row) => { const r = L.rows.find((o) => o.row === row); const d = r && data[r.ns]; return d ? d.loc : null; }, uid);

    // ---- 3. Raw Data：最左邊插一個區塊
    const shRaw = B.sheets.find((s) => /raw/i.test(s.name));
    if (shRaw) {
      const x0 = zGet(z, shRaw.path), C0 = cells(x0);
      const r1 = Object.entries(C0).filter(([ref]) => splitRef(ref).row === 1 && cellVal(B, C0[ref]) != null).map(([ref]) => splitRef(ref).col).sort((a, b) => a - b);
      const blockStarts = r1.filter((c) => keyOf(cellVal(B, C0[`${n2c(c)}1`])));
      const width = blockStarts.length > 1 ? blockStarts[1] - blockStarts[0] : 5;
      const first = blockStarts[0] || 1;
      insertCols(z, B, shRaw, first, width, first);
      let y = zGet(z, shRaw.path);
      const C = cells(y);
      const old = (c, r) => C[`${n2c(first + width + c)}${r}`];
      const lastRow = Math.max(...Object.keys(C).map((k) => splitRef(k).row).filter((r) => old(0, r) && cellVal(B, old(0, r))));
      y = putCell(y, `${n2c(first)}1`, `<v>${yy}${mm}</v>`, { s: (old(0, 1) || {}).s });
      for (let c = 1; c < width - 1; c++) { const o = old(c, 1); if (o && o.v != null) y = putCell(y, `${n2c(first + c)}1`, `<v>${o.v}</v>`, { t: o.t, s: o.s }); }
      const L1 = n2c(first + 1), L2 = n2c(first + 2), L3 = n2c(first + 3);
      let si = Math.max(-1, ...[...y.matchAll(/\bsi="(\d+)"/g)].map((m) => +m[1])) + 1;
      let fr = 0;
      for (let r = 2; r <= lastRow; r++) {
        const o = old(0, r); const ns = o && cellVal(B, o); if (!ns) continue;
        const d = data[ns];
        y = putCell(y, `${n2c(first)}${r}`, `<v>${o.v}</v>`, { t: o.t, s: o.s });
        if (!d) continue;
        y = putCell(y, `${L1}${r}`, numInner(d.loc), { s: (old(1, r) || {}).s });
        y = putCell(y, `${L2}${r}`, numInner(d.usd), { s: (old(2, r) || {}).s });
        const f = fr === 0 ? `<f t="shared" ref="${L3}${r}:${L3}${lastRow}" si="${si}">${L1}${r}/${L2}${r}</f>` : `<f t="shared" si="${si}"/>`;
        fr++;
        y = putCell(y, `${L3}${r}`, f + numInner(d.loc / d.usd), { s: (old(3, r) || {}).s });
      }
      zSet(z, shRaw.path, y);
    }

    // ---- 收尾：共用字串、計算鏈（儲存格移動過，刪掉讓 Excel 重建）、開檔時重算
    zSet(z, "xl/sharedStrings.xml", B.sstXml.replace(/uniqueCount="\d+"/, `uniqueCount="${B.sst.length}"`));
    if (XLSX.CFB.find(z, "/xl/calcChain.xml")) {
      zDel(z, "xl/calcChain.xml");
      zSet(z, "xl/_rels/workbook.xml.rels", zGet(z, "xl/_rels/workbook.xml.rels").replace(/<Relationship\b[^>]*calcChain[^>]*\/>/, ""));
      zSet(z, "[Content_Types].xml", zGet(z, "[Content_Types].xml").replace(/<Override\b[^>]*calcChain[^>]*\/>/, ""));
    }
    let wb = zGet(z, "xl/workbook.xml");
    wb = /<calcPr\b[^>]*fullCalcOnLoad/.test(wb) ? wb : wb.replace(/<calcPr\b/, '<calcPr fullCalcOnLoad="1"');
    zSet(z, "xl/workbook.xml", wb);
    const out = XLSX.CFB.write(z, { type: "array", fileType: "zip", compression: true });
    return { buf: out instanceof Uint8Array ? out : new Uint8Array(out), notes };
  }
  function swapLabels(f, map) {
    // 一次取代（避免 2026.10→2026.11 之後又被 2026.09→2026.10 改到）
    const keys = Object.keys(map).filter((k) => k);
    if (!keys.length) return f;
    const re = new RegExp(`\\[(${keys.map((k) => k.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).join("|")})\\]`, "g");
    return f.replace(re, (a, k) => `[${map[k]}]`);
  }
  // 趨勢表右邊計算欄的公式：上一個最新月份 → 新月份；重算快取值
  function retargetFormulas(x, T, oldCol, newCol, B, labelMap) {
    const lastMonthCol = Math.max(...T.months.map((m) => m.col));
    const C = cells(x);
    const getRef = (c, r) => { const v = cellVal(B, C[`${n2c(c)}${r}`]); return typeof v === "number" ? v : null; };
    const lab2col = Object.fromEntries(T.months.map((m) => [m.label, m.col]));
    return x.replace(/<c r="([A-Z]+)(\d+)"([^>]*?)>(<f\b[^>]*>)([^<]*)(<\/f>)(?:<v>[^<]*<\/v>)?<\/c>|<c r="([A-Z]+)(\d+)"([^>]*?)>(<f\b[^>]*\/>)(?:<v>[^<]*<\/v>)?<\/c>/g, (all, c, r, at, fo, f, fc, c2, r2, at2, fself) => {
      const colN = c2n(c || c2), row = +(r || r2);
      if (colN <= lastMonthCol) return all;
      let formula = f;
      if (c) {
        formula = f.replace(new RegExp(`(^|[^A-Z$])(\\$?)${n2c(oldCol)}(\\$?\\d+)`, "g"), `$1$2${n2c(newCol)}$3`);
        if (labelMap) formula = swapLabels(formula, labelMap);
      }
      // 快取值：自己有公式文字就用自己的；共用公式從頭那格推算
      let ftext = formula;
      if (!c) {
        const si = (/\bsi="(\d+)"/.exec(fself) || [])[1];
        const head = new RegExp(`<f t="shared" ref="([A-Z]+)(\\d+):[A-Z]+\\d+" si="${si}">([^<]*)<\\/f>`).exec(x);
        if (head) {
          const dr = row - +head[2];
          ftext = head[3].replace(new RegExp(`(^|[^A-Z$])(\\$?)${n2c(oldCol)}(\\$?\\d+)`, "g"), `$1$2${n2c(newCol)}$3`).replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)/g, (a, ca, cc, ra, rr) => `${ca}${cc}${ra}${ra ? rr : +rr + dr}`);
        }
      }
      const v = evalFormula(ftext, (cc, rr) => (cc === newCol ? getRef(newCol, rr) : getRef(cc, rr)), (lab) => { const cc = lab2col[lab]; return cc ? getRef(cc, row) : null; });
      const vx = v == null ? "" : `<v>${fmtNum(v)}</v>`;
      return c ? `<c r="${c}${r}"${at}>${fo}${formula}${fc}${vx}</c>` : `<c r="${c2}${r2}"${at2}>${fself}${vx}</c>`;
    });
  }

  root.FX = { read, update, keyOf };
})(typeof self !== "undefined" ? self : this);
