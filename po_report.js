/* 「採購報表」分頁：AAP PO to ODM（PAP PO Amount／AAP PO Purchase Report 週報）。
 * 讀 Supplier PO 明細（主檔或系統匯出）、AAP Critical Report、Customer Order Details，Excel／CSV／TXT 都可以；
 * 在 po_worker.js 裡用 SheetJS 與 tabular.js 計算，不需要等瀏覽器版 Python；檔案不會上傳。
 * 介面字串用 data-p="中文" 標示，英文在下方 EN（獨立於 i18n.py 與 inventory.js 的字典）。 */
(function () {
  "use strict";
  const $ = (id) => document.getElementById(id);
  const V = "2026-12-01c";
  const XLSX_URL = (window.APP_CONFIG && window.APP_CONFIG.xlsxUrl) || "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";

  // ------------------------------------------------------------ 語言
  const EN = {
    "採購報表": "PO report",
    "AAP PO 採購報表（AAP PO to ODM）": "AAP PO purchase report (AAP PO to ODM)",
    "Supplier PO 明細（必填，可多選）": "Supplier PO detail (required, multiple allowed)",
    "AAP Critical Report（選填）": "AAP Critical Report (optional)",
    "Customer Order Details（選填）": "Customer Order Details (optional)",
    "報告期間": "Period",
    "匯出 Excel": "Export Excel",
    "Supplier PO 明細可放主檔（PAP PO Amount 的 Supplier PO order details 工作表）或系統匯出的 Supplier PO Detail Report；兩個都選時，同一 PO、同一 LineItem 以資料日期較新的檔案為準。Excel、CSV、TXT 都可以，分隔符號與編碼自動判斷。計算在瀏覽器裡進行，不會上傳。":
      "Supplier PO detail can be the master file (the Supplier PO order details sheet of PAP PO Amount) or the system's Supplier PO Detail Report; with both, the same PO line is taken from the file with the later data. Excel, CSV and TXT all work; the delimiter and encoding are detected automatically. Everything runs in your browser; nothing is uploaded.",
    "規則（與主檔 PO Graph 相同）：金額＝Total PO Cost，依 POOrderDate 歸期；Central＝COMPAL、QUANTA、HUA QIN 三家，料號 NB. 為 MBO、6M. 為 LCM，只算 MP 與 After MP；CTE 依主檔「公式」工作表的 PO-Type 規則；Others＝總額－Central－CTE。":
      "Rules (same as the master PO Graph): amount = Total PO Cost, dated by POOrderDate; Central = COMPAL, QUANTA and HUA QIN, part NB. = MBO and 6M. = LCM, MP and After MP only; CTE follows the PO-Type rules on the master's formula sheet; Others = total − Central − CTE.",
    "讀取中…": "Reading…", "計算中…": "Calculating…", "完成": "Done",
    "列": "rows", "個檔案": "files", "料號": "Part number", "個料號": "parts", "資料": "Data",
    "資料檢查": "Data checks", "PO Graph（重算）": "PO Graph (recalculated)",
    "AAP PO to ODM：年度總額": "AAP PO to ODM: Yearly Total", "AAP PO to ODM：季與月": "AAP PO to ODM: Quarterly and Monthly", "AAP PO to ODM：週": "AAP PO to ODM: Weekly",
    "期間金額": "Period amount", "本月累計": "Month to date", "年累計": "Year to date", "CTE 占比": "CTE share", "Central 占比": "Central share",
    "比 {0}：{1}": "vs {0}: {1}", "無資料": "no data", "另 {0} 個專案": "+{0} more projects", "{0} 年月平均 {1}（{2}）": "{0} monthly avg {1} ({2})", "去年同期 {0}（{1}）": "Same period last year {0} ({1})",
    "期間：{0}（{1} 至 {2}）": "Period: {0} ({1} to {2})", "（本週至今）": " (week to date)",
    "依供應商": "By supplier", "依專案": "By project", "依 PO-Type": "By PO-Type", "前 15 大料號": "Top 15 parts",
    "供應商": "Supplier", "專案": "Project", "金額": "Amount", "占比": "Share", "列數": "Lines", "主要供應商": "Main supplier",
    "階段": "Stage", "數量": "Qty", "說明": "Description", "其他": "Others", "合計": "Total", "查無專案": "No project found",
    "選 AAP Critical Report 後，才看得到專案。": "Pick the AAP Critical Report to see projects.",
    "Q_Project（{0}，前 6 大專案）": "Q_Project ({0}, top 6 projects)",
    "前 6 大專案合計 {0}，占該季 {1}；查無專案的料號 {2}。": "The top 6 projects total {0}, {1} of the quarter; parts with no project {2}.",
    "與主檔 PO Graph 核對": "Check against the master PO Graph", "列名": "Row", "重算": "Recalculated", "主檔": "Master", "差異": "Difference",
    "主檔的 PO Graph 多為貼上的數值；系統轉換前貼上的月份，因之後取消未交部分而與目前明細不同，屬正常。": "The master PO Graph mostly holds pasted values; months pasted before the system conversion differ from today's detail because undelivered quantities were cancelled later. That is expected.",
    "Customer Order Details（NS 向 HUB 下單）": "Customer Order Details (NS orders to the hub)",
    "訂單金額": "Order amount", "訂單數": "Orders", "料號列": "Lines", "FOC 列": "FOC lines",
    "依 NS": "By NS", "依 Subject": "By subject", "依 Order Type": "By order type", "依 Item Type": "By item type",
    "請先選 Supplier PO 明細檔": "Pick the Supplier PO detail file first",
    "週": "Weeks", "月": "Months", "季": "Quarters", "年": "Years",
    "還缺 Supplier PO 明細，報表才會產生：請匯入 PAP PO Amount 主檔（含 Supplier PO order details 工作表），或系統的 Supplier PO Detail Report。":
      "The Supplier PO detail is still missing, so no report yet: import the PAP PO Amount master (with the Supplier PO order details sheet) or the system's Supplier PO Detail Report.",
    "全選": "Select all", "全部取消": "Clear selection", "只選 Central": "Central only", "只顯示勾選的": "Show selected only",
    "勾選要看的供應商：表格列出每一家的金額與占期間總額的比例，圖表顯示勾選的供應商（沒有勾選時顯示前 15 家）；勾選結果會記住。":
      "Tick the suppliers you want: the table lists every supplier's amount and share of the period; the chart shows the ticked ones (the top 15 when none is ticked). Your selection is remembered.",
    "已勾選 {0} 家：{1}，占期間總額 {2}": "{0} selected: {1}, {2} of the period", "勾選供應商可看合計與占比": "Tick suppliers to see their total and share",
    "勾選合計（{0} 家）": "Selected ({0})", "全部（{0} 家）": "All ({0})", "勾選": "Selected",
    "其他 {0} 個專案": "Other {0} projects", "匯入 AAP Critical Report 後，才看得到專案。": "Import the AAP Critical Report to see projects.", "未分類": "Unclassified",
    "Q_Project：{0}（{1} 至 {2}）前 6 大專案": "Q_Project: top 6 projects, {0} ({1} to {2})",
    "Q_Project：把該季每一筆 PO 的料號，用 AAP Critical Report 對到專案（料號本身沒有專案時用 Topmost PN 的專案），依專案加總金額，取前 6 名。":
      "Q_Project: every PO line in the quarter is matched to a project through the AAP Critical Report (using the Topmost PN's project when the part has none), summed by project, and the top 6 are listed.",
    "依報告期間選的季計算。": "Based on the quarter chosen in Period.",
    "報告期間不是季時，用最近一個已結束的季；在「報告期間」選某一季可改看那一季。": "When Period is not a quarter, the last completed quarter is used; pick a quarter in Period to see that one.",
    "{0} 季總額": "{0} total", "{0} 個專案": "{0} projects", "前 6 大專案合計": "Top 6 projects", "占該季 {0}": "{0} of the quarter",
    "查無專案的料號": "Parts with no project", "{0} 列，占該季 {1}": "{0} lines, {1} of the quarter", "占該季": "Share of quarter", "累計占比": "Cumulative", "料號數": "Parts",
    chk_po: "Supplier PO detail: {0} import(s), {1} lines after merging, PO dates {2} to {3}.",
    chk_check: "{0} lines are classified as Check ({1}); confirm whether they are FOC or Quality.",
    log_ok: "{0} → {1}: {2} lines; new {3}, updated {4}, unchanged {5}.",
    log_crit: "{0} → AAP Critical Report: {1} parts.{2}",
    log_replaced: " Replaced the older report: {0}.",
    log_dup: "{0}: same content as {1} (imported {2}); skipped.",
    log_unknown: "{0}: not recognised. Supplier PO detail, AAP Critical Report and Customer Order Details are supported.",
    log_empty: "{0}: recognised as {1} but has no data rows.",
    stat_line: "new {0} · updated {1} · unchanged {2}",
    sum_po: "Supplier PO: {0} lines, {1} to {2} (duplicates counted once: {3})",
    sum_crit: "Critical Report in use: {0} ({1} parts)",
    sum_cust: "Customer Order: {0} lines, {1} to {2}",
    "{0} 個料號": "{0} parts", "類型": "Type", "檔名": "File", "匯入時間": "Imported", "資料期間": "Data period", "匯入結果": "Result", "刪除": "Delete",
    "確定刪除「{0}」？這次匯入的資料會從計算中移除。": "Delete \"{0}\"? Its data will be removed from the calculation.",
    "確定清除全部已匯入的資料？": "Clear all imported data?",
    "請先匯入 Supplier PO 明細": "Import the Supplier PO detail first",
    "（這個瀏覽器不允許儲存，關掉頁面後要重新匯入）": "(this browser does not allow storage; import again after closing the page)",
    "匯入檔案（可多選，自動辨識類型）": "Import files (multiple allowed, type detected automatically)",
    "已匯入的資料": "Imported data", "全部清除": "Clear all",
    "可一次選多個檔案或直接拖進來，Excel、CSV、TXT 都可以；系統依欄位自動辨識：Supplier PO 明細（HUB 向供應商下的 PO 明細，主檔的 Supplier PO order details 工作表或系統的 Supplier PO Detail Report）、AAP Critical Report、Customer Order Details（NS 向 HUB 下的訂單）。":
      "Pick several files at once or drag them in; Excel, CSV and TXT all work. The type is detected from the columns: Supplier PO detail (the hub's PO lines to suppliers: the master's Supplier PO order details sheet or the system's Supplier PO Detail Report), AAP Critical Report, Customer Order Details (NS orders to the hub).",
    "匯入的資料存在這台電腦的瀏覽器裡（不會上傳），下次開啟自動載入。同一份檔案不會重複匯入；同一 PO＋LineItem＋料號只算一次，以資料日期較新的匯入為準；Critical Report 只保留最新一份。傳錯的檔案在下方按「刪除」即可。":
      "Imported data stays in this computer's browser (nothing is uploaded) and loads automatically next time. The same file is never imported twice; each PO + LineItem + part counts once, taking the import with the later data; only the latest Critical Report is kept. Delete a wrong file in the list below.",
    "分類規則（可新增、刪除、修改）": "Classification rules (add, delete, edit)",
    "階段規則：由上往下判斷，第一條符合的為準；欄位留白＝不限，比對不分大小寫。PO Graph 用到的階段名稱是 MP、After MP（Central 只算這兩種）與 CTE，其他名稱都計入 Others。":
      "Stage rules are checked from the top; the first match wins. A blank field matches anything; case is ignored. PO Graph uses the stage names MP and After MP (the only ones counted in Central) and CTE; any other name goes to Others.",
    "PO 狀態": "PO status", "PO-Type（多個用、分隔）": "PO-Type (separate with 、 or ,)", "倉別": "Warehouse", "單價": "Unit price",
    "不限": "Any", "單價為 0": "Price is 0", "單價不是 0": "Price is not 0", "上移": "Move up", "下移": "Move down",
    "新增一條": "Add rule", "儲存並重算": "Save and recalculate", "取消變更": "Discard changes", "恢復預設": "Restore defaults",
    "Central 供應商（每行一家，依供應商名稱）": "Central suppliers (one per line, by supplier name)",
    "MBO 料號開頭（多個用、分隔）": "MBO part prefixes (separate with 、 or ,)", "LCM 料號開頭（多個用、分隔）": "LCM part prefixes (separate with 、 or ,)",
    "有尚未儲存的變更": "Unsaved changes", "目前使用預設規則（與主檔相同）": "Using the default rules (same as the master)", "目前使用自訂規則": "Using custom rules",
    "恢復成與主檔相同的預設規則？（按「儲存並重算」後才會套用）": "Restore the default rules (same as the master)? They apply after Save and recalculate.",
    chk_dup: "{0} duplicated PO lines across files; the later file was kept.",
    chk_nodate: "{0} rows have no POOrderDate and are left out (amount {1}).",
    chk_unknown: "PO-Types not in the rules (counted in Others): {0}",
    chk_central: "Central suppliers found: {0}",
    chk_crit: "{0}: {1} parts; projects found for {2} of the period amount.",
    chk_graph_ok: "Master {0}: all {1} matching rows agree.",
    chk_graph_diff: "Master {0}: {2} of {1} matching rows differ (see the check table below).",
  };
  const ZH = {
    chk_po: "Supplier PO 明細：{0} 次匯入，合併後 {1} 列，下單日 {2} 至 {3}。",
    chk_check: "有 {0} 列分類結果為 Check（{1}），需確認是 FOC 或 Quality。",
    log_ok: "{0} → {1}：{2} 列；新增 {3}、更新 {4}、相同 {5}。",
    log_crit: "{0} → AAP Critical Report：{1} 個料號。{2}",
    log_replaced: "已取代舊的 Critical Report：{0}。",
    log_dup: "{0}：與 {1}（{2} 匯入）內容相同，已略過。",
    log_unknown: "{0}：無法辨識。可匯入 Supplier PO 明細、AAP Critical Report、Customer Order Details。",
    log_empty: "{0}：辨識為 {1}，但沒有資料列。",
    stat_line: "新增 {0}・更新 {1}・相同 {2}",
    sum_po: "Supplier PO：{0} 列，{1} 至 {2}（重複只算一次：{3} 列）",
    sum_crit: "使用中的 Critical Report：{0}（{1} 個料號）",
    sum_cust: "Customer Order：{0} 列，{1} 至 {2}",
    chk_dup: "多個檔案有 {0} 筆相同 PO 明細，以資料較新的檔案為準。",
    chk_nodate: "有 {0} 列沒有 POOrderDate，未計入（金額 {1}）。",
    chk_unknown: "規則以外的 PO-Type（計入 Others）：{0}",
    chk_central: "Central 供應商：{0}",
    chk_crit: "{0}：{1} 個料號；本期金額有 {2} 對到專案。",
    chk_graph_ok: "主檔 {0}：{1} 個相同列名全部一致。",
    chk_graph_diff: "主檔 {0}：{1} 個相同列名中有 {2} 個不同（見下方核對表）。",
  };
  const lang = () => { try { return localStorage.getItem("rma_lang") === "en" ? "en" : "zh"; } catch (e) { return "zh"; } };
  const t = (k) => (lang() === "en" ? (EN[k] || k) : (ZH[k] || k));
  const tf = (k, ...a) => t(k).replace(/\{(\d+)\}/g, (_, i) => (lang() === "en" ? String(a[+i]).replace(/、/g, ", ") : a[+i]));
  function applyText() { document.querySelectorAll("[data-p]").forEach((el) => { el.textContent = t(el.dataset.p); }); }

  // ------------------------------------------------------------ 格式
  const esc = (s) => String(s == null ? "" : s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  // 表格：金額 $ 兩位小數、百分比兩位小數；重點（KPI）與圖表：$M／$K 兩位小數
  const n0 = (v) => (v == null || isNaN(v) ? "" : Math.round(v).toLocaleString("en-US"));
  const usd = (v) => (v == null || isNaN(v) ? "" : (v < 0 ? "−$" : "$") + Math.abs(v).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }));
  const pct = (v) => (v == null || !isFinite(v) ? "" : (v * 100).toFixed(2) + "%");
  const spct = (v) => (v == null || !isFinite(v) ? "" : (v > 0 ? "+" : "") + (v * 100).toFixed(2) + "%");
  const mk = (v) => { if (v == null || isNaN(v)) return ""; const a = Math.abs(v), s = v < 0 ? "−$" : "$"; return a >= 1e6 ? s + (a / 1e6).toFixed(2) + "M" : a >= 1e3 ? s + (a / 1e3).toFixed(2) + "K" : s + a.toFixed(2); };
  const cls = (v) => (v > 0.005 ? "up" : v < -0.005 ? "down" : "");
  // Critical Report 的 Project 可能是一長串（共用料號）；畫面只顯示前 3 個
  const proj = (s) => { if (!s) return s; const a = String(s).split(/\s*;\s*/).filter(Boolean); return a.length > 3 ? `${a.slice(0, 3).join("; ")}（${tf("另 {0} 個專案", a.length - 3)}）` : s; };

  // ------------------------------------------------------------ worker
  let worker = null, seq = 0, inited = null;
  const pending = new Map();
  function getWorker() {
    if (worker) return worker;
    worker = new Worker("po_worker.js?v=" + V);
    worker.onmessage = (ev) => {
      const m = ev.data;
      if (m.type === "log") { status(m.msg); return; }
      const p = pending.get(m.id); if (!p) return;
      pending.delete(m.id); m.ok ? p.resolve(m.result) : p.reject(new Error(m.error));
    };
    worker.onerror = (e) => { status("✕ " + (e.message || e)); };
    return worker;
  }
  // init 由 boot() 送出（含已存的規則），之後的指令都等 boot 完成
  function call(cmd, args, transfer) {
    const w = getWorker();
    return boot().then(() => new Promise((resolve, reject) => {
      const id = ++seq; pending.set(id, { resolve, reject }); w.postMessage({ id, cmd, args }, transfer || []);
    }));
  }
  function status(msg) { $("poa-status").textContent = msg; }

  // ------------------------------------------------------------ 分類規則（存在這台電腦的瀏覽器；每次計算時交給 worker）
  // 預設值與主檔「公式」工作表相同；price：""＝不限、"z"＝單價為 0、"nz"＝單價不是 0
  const RULE_KEY = "poa_rules_v1";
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
    central: ["COMPAL ELECTRONICS INC.", "QUANTA COMPUTER INC.", "HUA QIN TELECOM HONG KONG LTD"],
    mbo: ["NB."], lcm: ["6M."],
  };
  const clone = (o) => JSON.parse(JSON.stringify(o));
  function loadRules() { try { const r = JSON.parse(localStorage.getItem(RULE_KEY)); if (r && Array.isArray(r.stage)) return r; } catch (e) { /* 沒有存過 */ } return clone(DEFAULT_RULES); }
  let RULES = loadRules();       // 目前套用的規則
  let DRAFT = clone(RULES);      // 編輯中的規則
  const isDefault = () => JSON.stringify(RULES) === JSON.stringify(DEFAULT_RULES);

  // ------------------------------------------------------------ 匯入與已匯入的資料
  let ST = null, result = null, busy = false, booted = null;
  function boot() {
    if (!booted) {
      booted = new Promise((res, rej) => {
        const w = getWorker(); const id = ++seq;
        pending.set(id, { resolve: res, reject: rej });
        w.postMessage({ id, cmd: "init", args: { xlsxUrl: XLSX_URL, v: V, rules: RULES } });
      }).then((st) => { inited = Promise.resolve(); applyState(st); if (ST.po) run(); return st; })
        .catch((err) => { status("✕ " + err.message); booted = null; throw err; });
      try { if (navigator.storage && navigator.storage.persist) navigator.storage.persist(); } catch (e) { /* 不支援 */ }
    }
    return booted;
  }
  // 第一次打開這個分頁才啟動（載入 SheetJS 與已存的資料）
  const tabs = $("tabs");
  if (tabs) tabs.addEventListener("click", (e) => { const b = e.target.closest("button[data-tab]"); if (b && b.dataset.tab === "poa") boot().catch(() => {}); });
  if ($("tab-poa").classList.contains("active")) boot().catch(() => {});

  const KIND = { po: "Supplier PO 明細", crit: "AAP Critical Report", cust: "Customer Order Details" };
  $("poa-files").addEventListener("change", async (e) => {
    const list = [...(e.target.files || [])];
    if (!list.length) return;
    setBusy(true);
    try {
      await boot();
      status(t("讀取中…") + " " + list.map((f) => f.name).join("、"));
      const files = [];
      for (const f of list) files.push({ name: f.name, size: f.size, buf: await f.arrayBuffer() });
      const st = await call("import", { files }, files.map((f) => f.buf));
      renderLog(st.results);
      applyState(st);
      status(t("完成"));
      if (ST.po) await run();
    } catch (err) { status("✕ " + err.message); }
    finally {
      e.target.value = "";
      const wrap = e.target.closest(".file"), fn = wrap.querySelector(".fname");
      wrap.classList.remove("has"); fn.textContent = t("尚未選擇檔案"); fn.title = "";
      setBusy(false);
    }
  });
  function renderLog(results) {
    const icon = { ok: "✔", dup: "ℹ", unknown: "⚠", empty: "⚠", error: "⚠" };
    const lv = { ok: "ok", dup: "info", unknown: "warn", empty: "warn", error: "warn" };
    $("poa-log").innerHTML = results.map((r) => {
      let msg;
      if (r.status === "ok") {
        const s = r.stats || {};
        msg = r.kind === "crit" ? tf("log_crit", r.name, n0(r.n), (r.replaced || []).length ? tf("log_replaced", r.replaced.join("、")) : "")
          : tf("log_ok", r.name, t(KIND[r.kind]), n0(r.n), n0(s.add), n0(s.upd), n0(s.eq));
      } else if (r.status === "dup") msg = tf("log_dup", r.name, r.of, when(r.at));
      else if (r.status === "unknown") msg = tf("log_unknown", r.name);
      else if (r.status === "empty") msg = tf("log_empty", r.name, t(KIND[r.kind] || ""));
      else msg = `${r.name}：${r.msg || ""}`;
      return `<li class="inv-${lv[r.status]}"><span>${icon[r.status]}</span> ${esc(msg)}</li>`;
    }).join("");
  }
  const when = (ms) => { const d = new Date(ms), p = (n) => String(n).padStart(2, "0"); return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`; };
  function applyState(st) {
    ST = st;
    renderImports();
    if (ST.po) fillPeriods(ST.po.periods, !!result);
    else { result = null; $("poa-result").style.display = "none"; $("poa-period").innerHTML = ""; }
    $("poa-need").style.display = ST.po || !ST.imports.length ? "none" : "";
    setBusy(busy);
  }
  function renderImports() {
    const L = ST ? ST.imports : [];
    $("poa-imp-wrap").style.display = L.length ? "" : "none";
    if (!L.length) { $("poa-imports").innerHTML = ""; return; }
    const order = { po: 0, crit: 1, cust: 2 };
    const rows = [...L].sort((a, b) => order[a.kind] - order[b.kind] || b.at - a.at).map((x) => {
      const s = x.stats || {};
      const res = x.kind === "crit" ? tf("{0} 個料號", n0(x.n)) : tf("stat_line", n0(s.add), n0(s.upd), n0(s.eq));
      return { cells: [t(KIND[x.kind]), x.name + (x.sheet ? `（${x.sheet.trim()}）` : ""), when(x.at), x.from ? `${x.from} – ${x.to}` : "", n0(x.n), res,
                       { h: `<button class="btn sm poa-del" data-del="${esc(x.id)}" title="${esc(x.name)}">${esc(t("刪除"))}</button>` }] };
    });
    const sum = [];
    if (ST.po) sum.push(tf("sum_po", n0(ST.po.rows), ST.po.from, ST.po.to, n0(ST.po.dup)));
    if (ST.crit) sum.push(tf("sum_crit", ST.crit.name, n0(ST.crit.parts)));
    if (ST.cust) sum.push(tf("sum_cust", n0(ST.cust.rows), ST.cust.from, ST.cust.to));
    $("poa-imports").innerHTML = table([t("類型"), t("檔名"), t("匯入時間"), t("資料期間"), t("列數"), t("匯入結果"), ""], rows, { num: [4] }) +
      `<div class="caption" style="margin-top:4px">${esc(sum.join("　｜　"))}${ST.stored ? "" : "　" + esc(t("（這個瀏覽器不允許儲存，關掉頁面後要重新匯入）"))}</div>`;
  }
  $("poa-imports").addEventListener("click", async (e) => {
    const b = e.target.closest("button[data-del]"); if (!b || busy) return;
    const id = /^\d+$/.test(b.dataset.del) ? Number(b.dataset.del) : b.dataset.del;
    const x = ST.imports.find((i) => String(i.id) === String(id));
    if (!x || !confirm(tf("確定刪除「{0}」？這次匯入的資料會從計算中移除。", x.name))) return;
    setBusy(true);
    try { applyState(await call("remove", { id })); $("poa-log").innerHTML = ""; if (ST.po) await run(); status(t("完成")); }
    catch (err) { status("✕ " + err.message); }
    finally { setBusy(false); }
  });
  $("poa-clear").addEventListener("click", async () => {
    if (busy || !ST || !ST.imports.length || !confirm(t("確定清除全部已匯入的資料？"))) return;
    setBusy(true);
    try { applyState(await call("clear", {})); $("poa-log").innerHTML = ""; status(t("完成")); }
    catch (err) { status("✕ " + err.message); }
    finally { setBusy(false); }
  });

  const GROUPS = [["week", "週"], ["month", "月"], ["quarter", "季"], ["year", "年"]];
  function fillPeriods(P, keep) {
    const sel = $("poa-period");
    const cur = keep ? sel.value : P.def;
    sel.innerHTML = GROUPS.map(([g, name]) => {
      const opts = P.list.filter((p) => p.group === g);
      return opts.length ? `<optgroup label="${esc(t(name))}">${opts.map((p) => `<option value="${esc(p.key)}">${esc(p.label)}${p.partial ? esc(t("（本週至今）")) : ""}</option>`).join("")}</optgroup>` : "";
    }).join("");
    sel.value = P.list.some((p) => p.key === cur) ? cur : P.def;
  }
  function setBusy(b) {
    busy = b;
    $("poa-xlsx").disabled = b || !result; $("poa-period").disabled = b || !(ST && ST.po);
    $("poa-clear").disabled = b; $("poa-rules-save").disabled = b;
    document.querySelectorAll("#poa-imports .poa-del").forEach((x) => { x.disabled = b; });
  }

  async function run() {
    if (!ST || !ST.po) { status(t("請先匯入 Supplier PO 明細")); return; }
    setBusy(true); status(t("計算中…"));
    try { result = await call("compute", { period: $("poa-period").value, rules: RULES }); render(); status(t("完成")); }
    catch (err) { status("✕ " + err.message); }
    finally { setBusy(false); }
  }
  $("poa-period").addEventListener("change", run);

  // ------------------------------------------------------------ 分類規則編輯
  const PRICE = [["", "不限"], ["z", "單價為 0"], ["nz", "單價不是 0"]];
  function renderRules() {
    const D = DRAFT;
    const rows = D.stage.map((r, i) => ({ cells: [
      i + 1,
      { h: `<input data-r="${i}" data-f="status" value="${esc(r.status)}" size="10" placeholder="${esc(t("不限"))}">` },
      { h: `<input data-r="${i}" data-f="sub" value="${esc(r.sub)}" size="34" placeholder="${esc(t("不限"))}">` },
      { h: `<input data-r="${i}" data-f="wh" value="${esc(r.wh)}" size="10" placeholder="${esc(t("不限"))}">` },
      { h: `<select data-r="${i}" data-f="price">${PRICE.map(([v, l]) => `<option value="${v}"${r.price === v ? " selected" : ""}>${esc(t(l))}</option>`).join("")}</select>` },
      { h: `<input data-r="${i}" data-f="cat" value="${esc(r.cat)}" size="11" list="poa-cats">` },
      { h: `<span class="poa-ops"><button class="btn sm" data-op="up" data-r="${i}" title="${esc(t("上移"))}"${i ? "" : " disabled"}>↑</button><button class="btn sm" data-op="down" data-r="${i}" title="${esc(t("下移"))}"${i < D.stage.length - 1 ? "" : " disabled"}>↓</button><button class="btn sm" data-op="del" data-r="${i}" title="${esc(t("刪除"))}">✕</button></span>` },
    ] }));
    $("poa-rules-stage").innerHTML = table(["#", t("PO 狀態"), t("PO-Type（多個用、分隔）"), t("倉別"), t("單價"), t("階段"), ""], rows, { num: [0] });
    $("poa-rules-central").value = (D.central || []).join("\n");
    $("poa-rules-mbo").value = (D.mbo || []).join("、");
    $("poa-rules-lcm").value = (D.lcm || []).join("、");
    const dirty = JSON.stringify(DRAFT) !== JSON.stringify(RULES);
    $("poa-rules-state").textContent = dirty ? t("有尚未儲存的變更") : isDefault() ? t("目前使用預設規則（與主檔相同）") : t("目前使用自訂規則");
    $("poa-rules-state").className = "small" + (dirty ? " up" : "");
  }
  $("poa-rules-stage").addEventListener("input", (e) => {
    const el = e.target.closest("[data-f]"); if (!el) return;
    DRAFT.stage[+el.dataset.r][el.dataset.f] = el.value;
    const dirty = JSON.stringify(DRAFT) !== JSON.stringify(RULES);
    $("poa-rules-state").textContent = dirty ? t("有尚未儲存的變更") : "";
    $("poa-rules-state").className = "small" + (dirty ? " up" : "");
  });
  $("poa-rules-stage").addEventListener("change", (e) => { if (e.target.matches("select[data-f]")) DRAFT.stage[+e.target.dataset.r].price = e.target.value; });
  $("poa-rules-stage").addEventListener("click", (e) => {
    const b = e.target.closest("button[data-op]"); if (!b) return;
    const i = +b.dataset.r, S = DRAFT.stage;
    if (b.dataset.op === "up" && i > 0) [S[i - 1], S[i]] = [S[i], S[i - 1]];
    else if (b.dataset.op === "down" && i < S.length - 1) [S[i + 1], S[i]] = [S[i], S[i + 1]];
    else if (b.dataset.op === "del") S.splice(i, 1);
    renderRules();
  });
  const readLists = () => {
    DRAFT.central = $("poa-rules-central").value.split(/\n/).map((s) => s.trim()).filter(Boolean);
    DRAFT.mbo = $("poa-rules-mbo").value.split(/[、,，;；]/).map((s) => s.trim()).filter(Boolean);
    DRAFT.lcm = $("poa-rules-lcm").value.split(/[、,，;；]/).map((s) => s.trim()).filter(Boolean);
  };
  for (const id of ["poa-rules-central", "poa-rules-mbo", "poa-rules-lcm"]) $(id).addEventListener("input", () => {
    readLists();
    $("poa-rules-state").textContent = t("有尚未儲存的變更"); $("poa-rules-state").className = "small up";
  });
  $("poa-rules-add").addEventListener("click", () => { DRAFT.stage.push({ status: "", sub: "", wh: "", price: "", cat: "" }); renderRules(); });
  $("poa-rules-save").addEventListener("click", async () => {
    readLists();
    DRAFT.stage = DRAFT.stage.filter((r) => String(r.cat).trim());
    RULES = clone(DRAFT);
    try { localStorage.setItem(RULE_KEY, JSON.stringify(RULES)); } catch (e) { /* 無法儲存：這次仍套用 */ }
    renderRules();
    if (ST && ST.po) await run();
  });
  $("poa-rules-cancel").addEventListener("click", () => { DRAFT = clone(RULES); renderRules(); });
  $("poa-rules-reset").addEventListener("click", () => {
    if (!confirm(t("恢復成與主檔相同的預設規則？（按「儲存並重算」後才會套用）"))) return;
    DRAFT = clone(DEFAULT_RULES); renderRules();
    $("poa-rules-state").textContent = t("有尚未儲存的變更"); $("poa-rules-state").className = "small up";
  });

  // ------------------------------------------------------------ 畫面
  function kpis(items) {
    return items.filter(Boolean).map(([k, v, sub, c]) => `<div class="kpi"><div class="k">${esc(k)}</div><div class="v ${c || ""}">${esc(v)}</div>${sub ? `<div class="caption ${c || ""}">${esc(sub)}</div>` : ""}</div>`).join("");
  }
  function table(head, rows, opt) {
    const o = opt || {};
    return `<div class="tbl${o.tall ? " tall" : ""}"><table><thead><tr>${head.map((h, i) => `<th class="${o.num && o.num.includes(i) ? "num" : ""}">${esc(h)}</th>`).join("")}</tr></thead><tbody>` +
      rows.map((r) => `<tr class="${r.cls || ""}">${r.cells.map((c, i) => `<td class="${o.num && o.num.includes(i) ? "num" : ""} ${c && c.c ? c.c : ""}">${c && c.h != null ? c.h : esc(c && c.v != null ? c.v : c)}</td>`).join("")}</tr>`).join("") +
      `</tbody></table></div>`;
  }
  const C = (v, c) => ({ v, c });
  const H = (h) => ({ h });
  // 長字串（共用料號的專案清單）：格子裡只顯示前 3 個，滑鼠停上去看全部
  const projCell = (s) => (s ? H(`<span title="${esc(s)}">${esc(proj(s))}</span>`) : t("查無專案"));

  // 圖表一律英文、M／K、不要格線與外框；顏色：MP 藍、After MP 橘、CTE 綠、其他灰
  const BLUE = "#5B9BD5", ORANGE = "#ED7D31", GREEN = "#70AD47", GREY = "#A5A5A5";
  const STAGE_COLOR = { "MP": BLUE, "After MP": ORANGE, "CTE": GREEN };
  const SER = [["Central MP", BLUE, "cenMP"], ["Central After MP", ORANGE, "cenAMP"], ["CTE", GREEN, "cte"], ["Others", GREY, "oth"]];

  // 堆疊直條（時間序列）：Central MP、Central After MP、CTE、Others，上方標總額
  function stack(title, list) {
    if (!list.length) return "";
    const max = Math.max(1, ...list.map((g) => g.v.tot));
    const HT = 220;
    return `<div class="ch-title">${esc(title)}</div>` +
      `<div class="hb-legend">${SER.map(([n, c]) => `<span><i style="background:${c}"></i>${esc(n)}</span>`).join("")}</div>` +
      `<div class="bars tall">` + list.map((g) => {
        const segs = SER.slice().reverse().map(([n, c, k]) => {
          const v = Math.max(0, g.v[k] || 0); if (!v) return "";
          const px = v / max * HT;
          return `<i style="height:${px}px;background:${c}" title="${esc(n)}: ${esc(mk(v))}">${px >= 16 ? esc(mk(v)) : ""}</i>`;
        }).join("");
        return `<div class="b"><b>${esc(mk(g.v.tot))}</b><div class="segs">${segs}</div><span title="${esc(g.label)}">${esc(g.label)}</span></div>`;
      }).join("") + `</div>`;
  }
  // 橫條（類別，由高到低）：items = [{label, value, color, share}]
  function hbar(title, items, opt) {
    const o = opt || {};
    if (!items.length) return `<div class="ch-title">${esc(title)}</div><div class="caption">No data</div>`;
    const max = Math.max(1e-9, ...items.map((x) => Math.abs(x.value)));
    const legend = o.legend ? `<div class="hb-legend">${o.legend.map(([n, c]) => `<span><i style="background:${c}"></i>${esc(n)}</span>`).join("")}</div>` : "";
    return `<div class="ch-title">${esc(title)}</div>${legend}<div class="poa-hb">` + items.map((x) => {
      const w = Math.abs(x.value) / max * 100;
      const val = (o.diff ? (x.value > 0 ? "+" : x.value < 0 ? "−" : "") + mk(Math.abs(x.value)).replace("−", "") : mk(x.value)) + (x.share != null ? ` · ${pct(x.share)}` : "");
      return `<div class="poa-hb-row"><span class="l" title="${esc(x.full || x.label)}">${esc(x.label)}</span><span class="b"><i style="width:${w}%;background:${x.color || BLUE}"></i></span><span class="v">${esc(val)}</span></div>`;
    }).join("") + `</div>`;
  }
  const short = (s, n) => { s = String(s || ""); return s.length > (n || 28) ? s.slice(0, (n || 28) - 1) + "…" : s; };
  const projLabel = (s) => (s ? short(String(s).split(/\s*;\s*/)[0] + (String(s).split(/\s*;\s*/).length > 1 ? ` +${String(s).split(/\s*;\s*/).length - 1}` : ""), 30) : "No project");

  // 供應商勾選（存在這台電腦的瀏覽器）
  const SEL_KEY = "poa_sup_sel";
  let SEL = new Set(); try { SEL = new Set(JSON.parse(localStorage.getItem(SEL_KEY)) || []); } catch (e) { /* 沒有存過 */ }
  const saveSel = () => { try { localStorage.setItem(SEL_KEY, JSON.stringify([...SEL])); } catch (e) { /* 無法儲存 */ } };
  let onlySel = false;
  function renderSup() {
    const R = result; if (!R) return;
    const tot = R.period.v.tot || 0;
    const all = R.sup;
    const picked = all.filter((s) => SEL.has(s.key));
    const shown = onlySel && picked.length ? picked : all;
    const pAmt = picked.reduce((s, x) => s + x.amt, 0);
    $("poa-sup-sum").textContent = picked.length ? tf("已勾選 {0} 家：{1}，占期間總額 {2}", picked.length, mk(pAmt), pct(tot ? pAmt / tot : 0)) : t("勾選供應商可看合計與占比");
    const rows = shown.map((s) => ({ cls: SEL.has(s.key) ? "poa-sel" : "", cells: [
      H(`<input type="checkbox" data-sup="${esc(s.key)}"${SEL.has(s.key) ? " checked" : ""} aria-label="${esc(s.key)}">`),
      s.key, usd(s.amt), pct(tot ? s.amt / tot : 0), n0(s.lines), s.cen ? "✔" : ""] }));
    if (picked.length) rows.push({ cls: "grp", cells: ["", tf("勾選合計（{0} 家）", picked.length), usd(pAmt), pct(tot ? pAmt / tot : 0), n0(picked.reduce((s, x) => s + x.lines, 0)), ""] });
    rows.push({ cls: "grp", cells: ["", tf("全部（{0} 家）", all.length), usd(tot), pct(tot ? 1 : 0), n0(all.reduce((s, x) => s + x.lines, 0)), ""] });
    $("poa-sup").innerHTML = table(["", t("供應商"), t("金額"), t("占比"), t("列數"), "Central"], rows, { num: [2, 3, 4], tall: true });
    const chartList = (picked.length ? picked : all.slice(0, 15));
    $("poa-sup-ch").innerHTML = hbar(picked.length ? `Selected Suppliers: Share of ${R.period.label}` : `Top ${chartList.length} Suppliers: Share of ${R.period.label}`,
      chartList.map((s) => ({ label: short(s.key, 30), full: s.key, value: s.amt, share: tot ? s.amt / tot : 0, color: s.cen ? BLUE : GREY })),
      { legend: [["Central supplier", BLUE], ["Other supplier", GREY]] });
  }
  $("poa-sup").addEventListener("change", (e) => {
    const cb = e.target.closest("input[data-sup]"); if (!cb) return;
    if (cb.checked) SEL.add(cb.dataset.sup); else SEL.delete(cb.dataset.sup);
    saveSel(); renderSup();
  });
  $("poa-sup-all").addEventListener("click", () => { if (!result) return; result.sup.forEach((s) => SEL.add(s.key)); saveSel(); renderSup(); });
  $("poa-sup-none").addEventListener("click", () => { SEL.clear(); saveSel(); renderSup(); });
  $("poa-sup-central").addEventListener("click", () => { if (!result) return; SEL.clear(); result.sup.filter((s) => s.cen).forEach((s) => SEL.add(s.key)); saveSel(); renderSup(); });
  $("poa-sup-only").addEventListener("change", (e) => { onlySel = e.target.checked; renderSup(); });

  function render() {
    const R = result; if (!R) return;
    const P = R.period, v = P.v, K = R.kpi;
    fillPeriods(R.periods, true);
    $("poa-kpis").innerHTML = kpis([
      [`${t("期間金額")} · ${P.label}${P.partial ? t("（本週至今）") : ""}`, mk(v.tot), P.prev != null ? tf("比 {0}：{1}", P.prevLabel, P.prev ? spct(v.tot / P.prev - 1) : t("無資料")) : "", P.prev ? cls(v.tot / P.prev - 1) : ""],
      [`${t("本月累計")} · ${K.mtdLabel}`, mk(K.mtd), K.lyAvgM ? tf("{0} 年月平均 {1}（{2}）", K.ly, mk(K.lyAvgM), pct(K.mtd / K.lyAvgM)) : ""],
      [t("CTE 占比"), pct(v.ctePct), mk(v.cte)],
      [t("Central 占比"), pct(v.cenPct), mk(v.cen)],
      [`${t("年累計")} · ${R.to.slice(0, 4)}`, mk(K.ytd), K.lyYtd ? tf("去年同期 {0}（{1}）", mk(K.lyYtd), spct(K.ytd / K.lyYtd - 1)) : ""],
    ]);

    const icon = { ok: "✔", warn: "⚠", info: "ℹ" };
    $("poa-checks").innerHTML = R.checks.map((c) => `<li class="inv-${c.level}"><span>${icon[c.level]}</span> ${esc(tf(c.key, ...c.args))}</li>`).join("");

    // PO Graph：圖在上、表在下
    const yr = R.graph.filter((g) => g.kind === "year" || g.kind === "ytd");
    const avgq = R.graph.filter((g) => g.kind === "avgq").slice(-2);
    const qs = R.graph.filter((g) => g.kind === "q");
    const ms = R.graph.filter((g) => g.kind === "m").slice(-4);
    const ws = R.graph.filter((g) => g.kind === "w");
    $("poa-ch1").innerHTML = stack("AAP PO to ODM: Yearly Total", yr);
    $("poa-ch2").innerHTML = stack("AAP PO to ODM: Quarterly and Monthly", [...avgq, ...qs, ...ms]);
    $("poa-ch3").innerHTML = stack("AAP PO to ODM: Weekly", ws);
    $("poa-ch3").style.display = ws.length ? "" : "none";
    // 色塊太窄放不下金額時不寫字（滑鼠停上去仍看得到）
    requestAnimationFrame(() => document.querySelectorAll("#tab-poa .bars .segs i").forEach((i) => { if (i.scrollWidth > i.clientWidth + 1) i.textContent = ""; }));
    const head = ["", ...R.cols];
    const rows = R.graph.map((g) => {
      const a = g.v, sel = g.from === P.from && g.to === P.to;
      const vals = [a.mboMP, a.mboAMP, a.lcmMP, a.lcmAMP, a.mbo, a.lcm, a.cen, a.cte, a.oth, a.tot].map(usd).concat([pct(a.ctePct), pct(a.cenPct)]);
      return { cls: (sel ? "poa-sel " : "") + (g.kind === "year" || g.kind === "ytd" ? "grp" : g.kind === "avgq" || g.kind === "avgm" ? "poa-avg" : ""), cells: [g.kind === "w" ? "　" + g.label : g.label, ...vals] };
    });
    $("poa-graph").innerHTML = table(head, rows, { num: head.map((_, i) => i).filter((i) => i > 0), tall: true });

    // 期間明細
    $("poa-sel-title").textContent = tf("期間：{0}（{1} 至 {2}）", P.label + (P.partial ? t("（本週至今）") : ""), P.from, P.to) + "　" + mk(v.tot);
    const tot = v.tot || 0, sh = (a) => (tot ? a / tot : 0);
    renderSup();

    // 專案
    if (R.proj) {
      const top = R.proj.slice(0, 10), rest = R.proj.slice(10);
      const prow = top.map((s) => ({ cls: s.key ? "" : "warn", cells: [projCell(s.key), usd(s.amt), pct(sh(s.amt)), n0(s.lines), s.mainSup] }));
      if (rest.length) { const a = rest.reduce((s, x) => s + x.amt, 0); prow.push({ cls: "poa-avg", cells: [tf("其他 {0} 個專案", rest.length), usd(a), pct(sh(a)), n0(rest.reduce((s, x) => s + x.lines, 0)), ""] }); }
      prow.push({ cls: "grp", cells: [t("合計"), usd(tot), pct(tot ? 1 : 0), n0(R.proj.reduce((s, x) => s + x.lines, 0)), ""] });
      $("poa-proj").innerHTML = table([t("專案"), t("金額"), t("占比"), t("列數"), t("主要供應商")], prow, { num: [1, 2, 3] });
      $("poa-proj-ch").innerHTML = hbar(`Top ${top.length} Projects: Share of ${P.label}`, top.map((s) => ({ label: projLabel(s.key), full: s.key || "No project", value: s.amt, share: sh(s.amt), color: s.key ? BLUE : GREY })));
    } else {
      $("poa-proj").innerHTML = `<div class="caption pad">${esc(t("匯入 AAP Critical Report 後，才看得到專案。"))}</div>`;
      $("poa-proj-ch").innerHTML = "";
    }

    // PO-Type（顏色依階段）
    $("poa-sub").innerHTML = table(["PO-Type", t("階段"), t("金額"), t("占比"), t("列數")],
      R.sub.map((s) => ({ cls: s.cat === "?" ? "warn" : "", cells: [s.key, s.cat === "?" ? t("未分類") : s.cat, usd(s.amt), pct(sh(s.amt)), n0(s.lines)] }))
        .concat([{ cls: "grp", cells: [t("合計"), "", usd(tot), pct(tot ? 1 : 0), n0(R.sub.reduce((s, x) => s + x.lines, 0))] }]), { num: [2, 3, 4] });
    $("poa-sub-ch").innerHTML = hbar(`PO Amount by PO-Type: ${P.label}`, R.sub.filter((s) => s.amt).map((s) => ({ label: s.key, value: s.amt, share: sh(s.amt), color: STAGE_COLOR[s.cat] || GREY })),
      { legend: [["MP", BLUE], ["After MP", ORANGE], ["CTE", GREEN], ["Other stages", GREY]] });

    // 前 15 大料號
    $("poa-parts").innerHTML = table([t("料號"), t("說明"), t("金額"), t("占比"), t("數量"), t("專案"), t("供應商")],
      R.parts.map((p) => ({ cells: [p.key, short(p.desc, 40), usd(p.amt), pct(sh(p.amt)), n0(p.qty), p.proj == null ? "" : projCell(p.proj), p.mainSup] })), { num: [2, 3, 4] });
    $("poa-parts-ch").innerHTML = hbar(`Top ${R.parts.length} Parts: ${P.label}`, R.parts.map((p) => ({ label: p.key, full: `${p.key} ${p.desc || ""}`, value: p.amt, share: sh(p.amt) })));

    // Q_Project
    if (R.qp) {
      const Q = R.qp, qt = Q.total || 0, qs2 = (a) => (qt ? a / qt : 0);
      const topSum = Q.top.reduce((s, p) => s + p.amt, 0);
      $("poa-qp-title").textContent = tf("Q_Project：{0}（{1} 至 {2}）前 6 大專案", Q.label, Q.from, Q.to);
      $("poa-qp-note").textContent = Q.picked ? t("依報告期間選的季計算。") : t("報告期間不是季時，用最近一個已結束的季；在「報告期間」選某一季可改看那一季。");
      $("poa-qp-kpis").innerHTML = kpis([
        [tf("{0} 季總額", Q.label), mk(qt), tf("{0} 個專案", n0(Q.nProj))],
        [t("前 6 大專案合計"), mk(topSum), tf("占該季 {0}", pct(qs2(topSum)))],
        [tf("其他 {0} 個專案", n0(Q.restN)), mk(Q.rest), tf("占該季 {0}", pct(qs2(Q.rest)))],
        [t("查無專案的料號"), mk(Q.missing), tf("{0} 列，占該季 {1}", n0(Q.missingLines), pct(qs2(Q.missing))), Q.missing ? "up" : ""],
      ]);
      let cum = 0;
      const qrows = Q.top.map((p, i) => { cum += p.amt; return { cells: [i + 1, projCell(p.key), usd(p.amt), pct(qs2(p.amt)), pct(qs2(cum)), n0(p.nParts), n0(p.lines), p.mainSup] }; });
      qrows.push({ cls: "poa-avg", cells: ["", tf("其他 {0} 個專案", n0(Q.restN)), usd(Q.rest), pct(qs2(Q.rest)), "", "", "", ""] });
      if (Q.missing) qrows.push({ cls: "warn", cells: ["", t("查無專案"), usd(Q.missing), pct(qs2(Q.missing)), "", "", n0(Q.missingLines), ""] });
      qrows.push({ cls: "grp", cells: ["", t("合計"), usd(qt), pct(qt ? 1 : 0), "", "", "", ""] });
      $("poa-qp").innerHTML = table(["#", t("專案"), t("金額"), t("占該季"), t("累計占比"), t("料號數"), t("列數"), t("主要供應商")], qrows, { num: [0, 2, 3, 4, 5, 6] });
      $("poa-qp-ch").innerHTML = hbar(`Q_Project ${Q.label}: Top 6 Projects (Share of Quarter)`,
        Q.top.map((p, i) => ({ label: `${i + 1}. ${projLabel(p.key)}`, full: p.key, value: p.amt, share: qs2(p.amt) })));
      $("poa-qp-wrap").style.display = "";
    } else $("poa-qp-wrap").style.display = "none";

    // 主檔核對
    if (R.cmp && R.cmp.length) {
      $("poa-cmp").innerHTML = table([t("列名"), `AAP PO To ODM ${t("重算")}`, t("主檔"), t("差異"), `CTE ${t("重算")}`, t("主檔"), `Central ${t("重算")}`, t("主檔")],
        R.cmp.map((x) => { const d = x.mine - x.master; return { cells: [x.label, usd(x.mine), usd(x.master), C(Math.abs(d) < 1 ? "✔" : (d > 0 ? "+" : "−") + usd(Math.abs(d)), Math.abs(d) < 1 ? "" : "up"), usd(x.mineCte), usd(x.masterCte), usd(x.mineCen), usd(x.masterCen)] }; }),
        { num: [1, 2, 3, 4, 5, 6, 7], tall: true });
      const diffs = R.cmp.map((x) => ({ label: x.label, value: x.mine - x.master })).filter((x) => Math.abs(x.value) >= 1).sort((a, b) => Math.abs(b.value) - Math.abs(a.value));
      $("poa-cmp-ch").innerHTML = diffs.length ? hbar("Recalculated minus Master: AAP PO To ODM", diffs.map((x) => Object.assign(x, { color: x.value > 0 ? BLUE : ORANGE })), { diff: true, legend: [["Higher than master", BLUE], ["Lower than master", ORANGE]] })
        : `<div class="ch-title">Recalculated vs Master</div><div class="caption">All rows match.</div>`;
      $("poa-cmp-wrap").style.display = "";
    } else $("poa-cmp-wrap").style.display = "none";

    // Customer Order Details
    if (R.cust) {
      const U = R.cust, ut = U.total || 0, us = (a) => (ut ? a / ut : 0);
      $("poa-cust-kpis").innerHTML = kpis([
        [`${t("訂單金額")} · ${U.from}～${U.to}`, mk(U.total)], [t("訂單數"), n0(U.orders)], [t("料號列"), n0(U.lines)], [t("FOC 列"), n0(U.foc)],
      ]);
      const g = (head0, list, nameFn) => table([head0, t("金額"), t("占比"), t("訂單數"), t("列數")],
        list.map((x) => ({ cells: [nameFn ? nameFn(x) : x.key, usd(x.amt), pct(us(x.amt)), n0(x.orders), n0(x.lines)] }))
          .concat([{ cls: "grp", cells: [t("合計"), usd(ut), pct(ut ? 1 : 0), n0(U.orders), n0(U.lines)] }]), { num: [1, 2, 3, 4] });
      const ch = (title, list, nameFn) => hbar(title, list.filter((x) => x.amt).slice(0, 15).map((x) => ({ label: short(nameFn ? nameFn(x) : x.key, 30), full: nameFn ? nameFn(x) : x.key, value: x.amt, share: us(x.amt) })));
      const nsName = (x) => `${x.key}${x.name ? " " + x.name : ""}`;
      $("poa-cust-ns").innerHTML = g("NS", U.ns, nsName);            $("poa-cust-ns-ch").innerHTML = ch("Customer Orders by NS", U.ns, nsName);
      $("poa-cust-subject").innerHTML = g("Subject", U.subject);     $("poa-cust-subject-ch").innerHTML = ch("Customer Orders by Subject", U.subject);
      $("poa-cust-type").innerHTML = g("Order Type", U.type);        $("poa-cust-type-ch").innerHTML = ch("Customer Orders by Order Type", U.type);
      $("poa-cust-item").innerHTML = g("Item Type", U.item);         $("poa-cust-item-ch").innerHTML = ch("Customer Orders by Item Type (Top 10)", U.item);
      $("poa-cust-parts").innerHTML = table([t("料號"), t("說明"), t("金額"), t("占比"), t("數量"), t("專案")],
        U.parts.map((p) => ({ cells: [p.key, short(p.desc, 40), usd(p.amt), pct(us(p.amt)), n0(p.qty), p.proj == null ? "" : projCell(p.proj)] })), { num: [2, 3, 4] });
      $("poa-cust-parts-ch").innerHTML = hbar(`Customer Orders: Top ${U.parts.length} Parts`, U.parts.filter((x) => x.amt).map((p) => ({ label: p.key, full: `${p.key} ${p.desc || ""}`, value: p.amt, share: us(p.amt) })));
      $("poa-cust-wrap").style.display = "";
    } else $("poa-cust-wrap").style.display = "none";

    $("poa-result").style.display = "";
    $("poa-xlsx").disabled = false;
  }

  // ------------------------------------------------------------ 匯出（金額 $ 兩位小數、百分比兩位小數）
  $("poa-xlsx").addEventListener("click", async () => {
    const R = result; if (!R) return;
    const r2 = (x) => (x == null ? null : Math.round(x * 100) / 100);
    const sheets = [];
    sheets.push({ name: "PO Graph", rows: [["", ...R.cols], ...R.graph.map((g) => { const a = g.v; return [g.label, ...[a.mboMP, a.mboAMP, a.lcmMP, a.lcmAMP, a.mbo, a.lcm, a.cen, a.cte, a.oth, a.tot].map(r2), a.ctePct, a.cenPct]; })], pctCols: [11, 12], numCols: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10] });
    // 期間明細：每段都是「名稱、補充、金額、占比、列數」，金額在第 3 欄、占比在第 4 欄
    const P = R.period, tot = P.v.tot || 0, sh = (a) => (tot ? a / tot : 0);
    const per = [[tf("期間：{0}（{1} 至 {2}）", P.label, P.from, P.to), "", r2(tot)], [],
      [t("依供應商")], [t("供應商"), "Central", t("金額"), t("占比"), t("列數"), t("勾選")], ...R.sup.map((s) => [s.key, s.cen ? "Y" : "", r2(s.amt), sh(s.amt), s.lines, SEL.has(s.key) ? "Y" : ""])];
    if (R.proj) per.push([], [t("依專案")], [t("專案"), t("主要供應商"), t("金額"), t("占比"), t("列數")], ...R.proj.map((s) => [s.key || t("查無專案"), s.mainSup, r2(s.amt), sh(s.amt), s.lines]));
    per.push([], [t("依 PO-Type")], ["PO-Type", t("階段"), t("金額"), t("占比"), t("列數")], ...R.sub.map((s) => [s.key, s.cat, r2(s.amt), sh(s.amt), s.lines]));
    per.push([], [t("前 15 大料號")], [t("料號"), t("說明"), t("金額"), t("占比"), t("數量"), t("專案"), t("供應商")], ...R.parts.map((p) => [p.key, p.desc, r2(p.amt), sh(p.amt), p.qty, p.proj || "", p.mainSup]));
    sheets.push({ name: P.label.replace(/[\\/?*[\]:]/g, "-"), rows: per, numCols: [2], pctCols: [3] });
    if (R.qp) {
      const Q = R.qp, qs2 = (a) => (Q.total ? a / Q.total : 0);
      let cum = 0;
      sheets.push({ name: "Q_Project " + Q.label, rows: [["#", t("專案"), t("金額"), t("占該季"), t("累計占比"), t("料號數"), t("列數"), t("主要供應商")],
        ...Q.top.map((p, i) => { cum += p.amt; return [i + 1, p.key, r2(p.amt), qs2(p.amt), qs2(cum), p.nParts, p.lines, p.mainSup]; }),
        ["", tf("其他 {0} 個專案", Q.restN), r2(Q.rest), qs2(Q.rest)], ["", t("查無專案"), r2(Q.missing), qs2(Q.missing)], ["", t("合計"), r2(Q.total), Q.total ? 1 : 0],
        [], [`${Q.from} – ${Q.to}`]], numCols: [2], pctCols: [3, 4] });
    }
    if (R.cmp && R.cmp.length) sheets.push({ name: t("與主檔 PO Graph 核對").slice(0, 31), rows: [[t("列名"), t("重算"), t("主檔"), t("差異"), "CTE " + t("重算"), "CTE " + t("主檔"), "Central " + t("重算"), "Central " + t("主檔")], ...R.cmp.map((x) => [x.label, r2(x.mine), r2(x.master), r2(x.mine - x.master), r2(x.mineCte), r2(x.masterCte), r2(x.mineCen), r2(x.masterCen)])], numCols: [1, 2, 3, 4, 5, 6, 7] });
    if (R.cust) {
      const U = R.cust, ut = U.total || 0, us = (a) => (ut ? a / ut : 0);
      const rows = [[`Customer Order Details ${U.from}～${U.to}`], [t("訂單金額"), r2(U.total)], [t("訂單數"), null, null, U.orders], [t("料號列"), null, null, null, U.lines], []];
      for (const [title, list] of [[t("依 NS"), U.ns], [t("依 Subject"), U.subject], [t("依 Order Type"), U.type], [t("依 Item Type"), U.item]]) {
        rows.push([title], ["", t("金額"), t("占比"), t("訂單數"), t("列數")], ...list.map((x) => [x.key + (x.name ? " " + x.name : ""), r2(x.amt), us(x.amt), x.orders, x.lines]), []);
      }
      sheets.push({ name: "Customer Orders", rows, numCols: [1], pctCols: [2] });
    }
    sheets.push({ name: t("資料檢查"), rows: [[t("說明")], ...R.checks.map((c) => [tf(c.key, ...c.args)])] });
    try {
      status(t("計算中…"));
      const out = await call("export", { sheets, name: `AAP_PO_to_ODM_${R.to}.xlsx`, detail: lang() === "en" ? "PO detail" : "PO 明細" });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(new Blob([out.buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
      a.download = out.name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
      status(t("完成"));
    } catch (err) { status("✕ " + err.message); }
  });

  // 語言切換：app.js 改完 localStorage 後再套用
  const ls = $("lang-sel");
  if (ls) ls.addEventListener("change", () => setTimeout(() => { applyText(); renderImports(); renderRules(); $("poa-log").innerHTML = ""; if (ST && ST.po) fillPeriods(ST.po.periods, true); if (result) render(); }, 60));
  applyText();
  renderRules();
  setBusy(false);
})();
