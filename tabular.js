/* 文字檔讀取（CSV／TXT）：給 worker.js、inv_worker.js、po_worker.js 共用（importScripts）。
 * Excel 檔（xlsx／xlsm／xlsb／xls）仍交給 SheetJS；這裡只處理文字檔：
 *   - 編碼：UTF-8（含 BOM）、UTF-16（有 BOM 或每隔一個位元組是 0）；不是合法 UTF-8 時改用 Big5，再退回 windows-1252
 *   - 分隔符號：自動判斷逗號、Tab、直線 |、分號；欄位可用雙引號包住（內含分隔符號、換行、"" 跳脫）
 *   - 「整列塞在第一格」的 CSV：例如 AAP Critical Report 是用 | 分隔、整列放在 CSV 第一格、後面接一串空逗號，
 *     這種會先拆 CSV、再把第一格用 | 拆開
 * 回傳 rows：二維陣列，字串已去頭尾空白，空字串改成 null（和 SheetJS 的 defval:null 一致）。 */
(function (root) {
  "use strict";

  function isText(u8) {
    if (!u8 || !u8.length) return false;
    if (u8[0] === 0x50 && u8[1] === 0x4b) return false;                                      // zip：xlsx／xlsm／xlsb
    if (u8[0] === 0xd0 && u8[1] === 0xcf && u8[2] === 0x11 && u8[3] === 0xe0) return false;  // OLE：xls
    if ((u8[0] === 0xff && u8[1] === 0xfe) || (u8[0] === 0xfe && u8[1] === 0xff)) return true; // UTF-16 BOM
    const n = Math.min(u8.length, 8192);
    let ctrl = 0;
    for (let i = 0; i < n; i++) { const b = u8[i]; if (b < 9 || (b > 13 && b < 32 && b !== 27)) ctrl++; }
    if (ctrl === 0) return true;
    // UTF-16 沒有 BOM：每隔一個位元組是 0
    let z = 0; for (let i = 1; i < n; i += 2) if (u8[i] === 0) z++;
    return z > n / 4;
  }

  function decode(u8) {
    if (u8[0] === 0xff && u8[1] === 0xfe) return { text: new TextDecoder("utf-16le").decode(u8.subarray(2)), encoding: "UTF-16LE" };
    if (u8[0] === 0xfe && u8[1] === 0xff) return { text: new TextDecoder("utf-16be").decode(u8.subarray(2)), encoding: "UTF-16BE" };
    const n = Math.min(u8.length, 8192);
    let z = 0; for (let i = 1; i < n; i += 2) if (u8[i] === 0) z++;
    if (z > n / 4) return { text: new TextDecoder("utf-16le").decode(u8), encoding: "UTF-16LE" };
    const body = u8[0] === 0xef && u8[1] === 0xbb && u8[2] === 0xbf ? u8.subarray(3) : u8;
    try { return { text: new TextDecoder("utf-8", { fatal: true }).decode(body), encoding: "UTF-8" }; } catch (e) { /* 不是 UTF-8 */ }
    for (const enc of ["big5", "windows-1252"]) {
      try { return { text: new TextDecoder(enc).decode(body), encoding: enc }; } catch (e) { /* 瀏覽器不支援這個編碼 */ }
    }
    return { text: new TextDecoder("utf-8").decode(body), encoding: "UTF-8?" };
  }

  // 依分隔符號拆欄；雙引號只在欄位開頭才算「包住」，欄位中間的引號照字面保留
  function parse(text, delim) {
    const rows = [];
    let row = [], f = "", i = 0, q = false, start = true;
    const L = text.length;
    while (i < L) {
      const c = text[i];
      if (q) {
        if (c === '"') {
          if (text[i + 1] === '"') { f += '"'; i += 2; continue; }
          q = false; i++; continue;
        }
        f += c; i++; continue;
      }
      if (start && c === '"') { q = true; start = false; i++; continue; }
      if (c === delim) { row.push(f); f = ""; start = true; i++; continue; }
      if (c === "\r" || c === "\n") {
        row.push(f); rows.push(row); row = []; f = ""; start = true;
        i += c === "\r" && text[i + 1] === "\n" ? 2 : 1; continue;
      }
      f += c; start = false; i++;
    }
    if (f !== "" || row.length) { row.push(f); rows.push(row); }
    return rows;
  }

  // 每列在引號外出現幾次分隔符號；取前 200 個非空白列的中位數
  function countOutside(line, d) {
    let n = 0, q = false;
    for (let i = 0; i < line.length; i++) {
      const c = line[i];
      if (c === '"') q = !q; else if (!q && c === d) n++;
    }
    return n;
  }
  function median(a) { if (!a.length) return 0; const s = [...a].sort((x, y) => x - y); return s[Math.floor(s.length / 2)]; }
  function sniff(lines) {
    let best = ",", bestN = -1;
    for (const d of ["\t", "|", ";", ","]) {
      const m = median(lines.map((l) => countOutside(l, d)));
      if (m > bestN) { best = d; bestN = m; }
    }
    return best;
  }

  function clean(rows) {
    for (const r of rows) for (let j = 0; j < r.length; j++) { const v = r[j].trim(); r[j] = v === "" ? null : v; }
    // 去掉整列空白
    return rows.filter((r) => r.some((v) => v != null));
  }

  function readText(u8) {
    const { text, encoding } = decode(u8);
    const sample = text.split(/\r\n|\n|\r/, 400).filter((l) => l.trim()).slice(0, 200);
    if (!sample.length) return { rows: [], delim: ",", encoding };
    const d = sniff(sample);
    // 「整列塞在第一格」：用 | 或 Tab 分隔，但每列後面補了一串逗號（AAP Critical Report）。
    // 內容本身的逗號沒有加引號，所以不能先拆 CSV：每列先去掉尾端逗號，整列被引號包住的再拆掉引號，最後用 | 拆欄
    if (d !== "," && sample.filter((l) => /,\s*$/.test(l)).length / sample.length >= 0.8) {
      const rows = [];
      for (let line of text.split(/\r\n|\n|\r/)) {
        line = line.replace(/,+\s*$/, "");
        if (!line.trim()) continue;
        if (line.length > 1 && line[0] === '"' && line[line.length - 1] === '"') line = line.slice(1, -1).replace(/""/g, '"');
        rows.push(line.split(d));
      }
      return { rows: clean(rows), delim: d, encoding, wrapped: true };
    }
    return { rows: clean(parse(text, d)), delim: d, encoding };
  }

  // 在前 maxScan 列找表頭：含有 cols 全部欄名（不分大小寫、去空白）的第一列
  function findHeader(rows, cols, maxScan) {
    const want = cols.map((c) => c.toLowerCase());
    const lim = Math.min(rows.length, maxScan || 30);
    for (let i = 0; i < lim; i++) {
      const r = rows[i] || [];
      const names = new Set(r.map((v) => (v == null ? "" : String(v).trim().toLowerCase())));
      if (want.every((c) => names.has(c))) return i;
    }
    return -1;
  }

  const DELIM_NAME = { ",": "逗號", "\t": "Tab", "|": "|", ";": "分號" };
  root.TAB = { isText, decode, parse, readText, findHeader, DELIM_NAME };
})(typeof self !== "undefined" ? self : this);
