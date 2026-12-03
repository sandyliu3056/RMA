/* 「庫存報告」分頁：月底庫存報告（Stock Holding by Ageing）的自動計算。
 * 讀 auto mail 的 CSS Inventory、PLS Picklist、PLS Stock，與（選填）主檔 Stock Holding by Ageing，
 * 在 inv_worker.js 裡用 SheetJS 計算，不需要等瀏覽器版 Python 啟動；檔案不會上傳。
 * 介面字串用 data-i="中文" 標示，英文在下方 EN 對照表（獨立於 i18n.py，不影響 RMA 分析的字典）。 */
(function () {
  "use strict";
  const $ = (id) => document.getElementById(id);
  const V = "2026-12-03b";
  const XLSX_URL = (window.APP_CONFIG && window.APP_CONFIG.xlsxUrl) || "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";

  // ------------------------------------------------------------ 語言
  const EN = {
    "庫存報告": "Inventory report",
    "勾選 NS 可看合計與占比": "Tick NS to see their total and share", "已勾選 {0} 個 NS：{1}，占 AAP 庫存 {2}；舊庫存 {3}（占勾選 {4}）": "{0} NS selected: {1}, {2} of AAP inventory; aged stock {3} ({4} of the selection)",
    "勾選合計（{0}）": "Selected ({0})", "全選": "Select all", "全部取消": "Clear selection", "只顯示勾選的": "Show selected only", "勾選": "Selected", "占舊庫存": "Share of aged",
    "勾選要看的 NS：表格列出每個 NS 的金額與占 AAP 庫存的比例，圖表只顯示勾選的 NS（沒有勾選時顯示全部）；勾選結果會記住。圖中的直線是年度目標或舊庫存目標，超過的標紅。":
      "Tick the NS you want: the table lists each NS's amount and share of AAP inventory; the charts show the ticked NS (all when none is ticked). Your selection is remembered. The marker in each bar is the 2026 target or the aged-stock target; bars above it are red.",
    "庫齡分布": "Ageing mix", "本月比上月": "Change vs last month", "Feili（HUB）與 Open picklist": "Feili (HUB) and open picklist",

    "月底庫存報告（Stock Holding by Ageing）": "Month-end inventory report (Stock Holding by Ageing)",
    "CSS Inventory（必填）": "CSS Inventory (required)",
    "PLS Picklist（選填）": "PLS Picklist (optional)",
    "PLS Stock（選填）": "PLS Stock (optional)",
    "主檔 Stock Holding by Ageing（選填）": "Master Stock Holding by Ageing (optional)",
    "資料月份": "Data month",
    "計算": "Calculate",
    "匯出 Excel": "Export Excel",
    "選擇 auto mail 的三個檔案（AAP_Inventory_CSS_Inventory、PLS_Picklist、PLS_Stock）後按「計算」。主檔可放上個月的（用來算增減）或同一個月的（用來核對數字）。計算在你的瀏覽器裡進行，不會上傳。":
      "Pick the three auto-mail files (AAP_Inventory_CSS_Inventory, PLS_Picklist, PLS_Stock) and press Calculate. Add last month's master to see month-over-month changes, or this month's master to cross-check it. Everything runs in your browser; nothing is uploaded.",
    "規則：AAP 不含 AKC、ABD；只算 Good、FG、Defective（Scrap 不算）；open picklist 另外排除 RO、Others，FOC 不計金額；數字全部從明細（View）加總，不使用檔案裡的樞紐快取。":
      "Rules: AAP excludes AKC and ABD; only Good, FG and Defective count (Scrap does not); the open picklist also excludes RO and Others, and FOC carries no value. All figures are summed from the detail rows (View), not from the files' cached pivots.",
    "讀取中…": "Reading…", "計算中…": "Calculating…", "完成": "Done",
    "列": "rows", "月份": "months", "開單日": "Picklist dates", "主檔月份": "Master month",
    "AAP 庫存": "AAP inventory", "比上月": "vs last month", "舊庫存": "Aged stock", "舊庫存占比": "Aged share",
    "不良品占比": "Defective share", "超出年度目標": "Over 2026 target", "Feili 總庫存": "Feili inventory", "AAP 含 Feili": "AAP incl. Feili",
    "各 NS 庫存": "Inventory by NS", "各 NS 庫齡分布": "Ageing mix by NS", "本月比上月增減": "Change vs last month",
    "依倉別": "By warehouse", "依倉性質": "By nature", "舊庫存前 20 料號": "Top 20 aged parts",
    "Feili（HUB）": "Feili (HUB)", "Open picklist 依 NS": "Open picklist by NS", "資料檢查": "Data checks",
    "本月": "This month", "上月": "Last month", "增減": "Change", "增減%": "Change %", "季底": "Quarter end",
    "比去年底": "vs last Dec", "年度目標": "2026 target", "比目標": "vs target", "主檔數字": "Master",
    "差異": "Difference", "比季底": "vs quarter end", "舊庫存目標": "Aged target", "還要減": "Still to cut", "匯率": "Ex. rate", "當地幣": "Local currency",
    "倉別": "Warehouse", "性質": "Nature", "金額": "Amount", "占比": "Share", "合計": "Total",
    "料號": "Part number", "數量": "Qty", "項目": "Item", "說明": "Note",
    "以前": "& older", "（沒有資料）": "(no data)",
    "放在 HUB、還沒被揀走（HUB LTB、ACTDRPSHIP、HUB Returns WH）": "In the hub, not yet picked (HUB LTB, ACTDRPSHIP, HUB Returns WH)",
    "總部統一規劃的備料（HUB Active、HUB DR）": "Planned centrally for all NS (HUB Active, HUB DR)",
    "Take and Go 料件（HUB CTE）": "Take-and-go parts (HUB CTE)",
    "已開揀貨單、還沒出貨給 NS": "Picked for an NS but not yet shipped",
    "沒有選 PLS Stock 檔": "No PLS Stock file", "沒有選 PLS Picklist 檔": "No PLS Picklist file",
    "前 10 料號合計 {0}，占舊庫存 {1}；處理掉的話，舊庫存占比會從 {2} 降到 {3}。":
      "The top 10 parts hold {0}, {1} of aged stock; clearing them would cut the aged share from {2} to {3}.",
    "{0} 年（含）以前": "{0} & older",
    "請先選 CSS Inventory 檔": "Pick the CSS Inventory file first",
    "這個檔案看起來不是 {0}，確定要用嗎？": "This file doesn't look like {0}. Use it anyway?",
    "NS Exchange Rate in CSS（上個月的，選填）": "NS Exchange Rate in CSS (last month's, optional)",
    "Monthly Update Format（TBG，選填）": "Monthly Update Format (TBG, optional)",
    "匯率與當地幣": "Exchange rate and local currency",
    "匯率 = CSS 當地幣 Total_Std_Cost ÷ Total_Std_Cost_USD（每個 NS 所有倉性質加總，與 Exchange Rate 檔相同）；TBG 用 Monthly Update Format 的 Grand Total 與 Rate。選了上個月的 Exchange Rate 檔，就能下載補上這個月的新檔（圖表、格式都保留）。":
      "Exchange rate = CSS local Total_Std_Cost ÷ Total_Std_Cost_USD (all natures per NS, same as the Exchange Rate file); TBG uses Grand Total and Rate from the Monthly Update Format. Add last month's Exchange Rate file to download a copy with this month filled in (charts and formatting kept).",
    "下載更新後的 Exchange Rate 檔": "Download updated Exchange Rate file",
    "上月匯率": "Last month rate", "本月匯率": "This month rate", "匯率變動": "Rate change", "比去年底匯率": "vs last Dec rate",
    "上月當地幣": "Last month local", "本月當地幣": "This month local", "當地幣增減%": "Local change %", "本月 USD": "This month USD",
    "Exchange Rate 檔最新月份": "Exchange Rate file latest", "Monthly Update Format 最新月份": "Monthly Update Format latest",
    "含 TBG": "incl. TBG", "已下載 {0}": "Downloaded {0}", "Exchange Rate 檔已經有 {0}": "The Exchange Rate file already has {0}",
    chk_tbg_mu: "TBG for {0} comes from the Monthly Update Format: {1}, rate {2}. Warehouse, nature and part tables do not include TBG.",
    chk_tbg_missing: "The Monthly Update Format has no {0} row; TBG is not included.",
    chk_fx_one: "{0}: the CSS rate is exactly 1 in {1} (USD equals local currency, so it may not have been converted).",
    chk_fx_jump: "{0}: the rate moved more than 5% from {1} to {2} ({3} → {4}).",
    chk_fx_ok: "The Exchange Rate file's {0} local amounts match CSS.",
    chk_fx_bad: "The Exchange Rate file's {0} local amounts differ from CSS for: {1}",
    chk_fx_missing: "CSS has no {0} data for: {1}; those cells are left blank in the updated Exchange Rate file.",
    chk_master_ok: "Master ({0}) matches the CSS totals for every NS.",
    chk_master_bad: "Master differs from CSS for: {0}",
    chk_master_prev: "Master is for {0}; it is used as last month for the comparisons.",
    chk_master_later: "Master month {0} is later than the data month {1}; comparisons are skipped.",
    chk_pick_unmapped: "Picklist sub-types not in the mapping (counted as After MP): {0}",
    chk_pick_dates: "Picklist dates run from {0} to {1}. Make sure this is the month-end picklist.",
    chk_stock_unmapped: "PLS Stock warehouses not in the mapping: {0} (not counted)",
    chk_months: "The CSS file holds months {0}; only {1} is used.",
    chk_excl_ns: "Excluded entities: {0}",
    chk_excl_nat: "Excluded natures (Scrap, Equipment): {0}",
    chk_no_date: "{0} rows have no Date_Created; they are counted as aged stock.",
  };
  const ZH_CHK = {
    chk_tbg_mu: "TBG {0} 取自 Monthly Update Format：{1}，匯率 {2}；倉別、倉性質、料號明細不含 TBG。",
    chk_tbg_missing: "Monthly Update Format 沒有 {0} 那一列，TBG 未計入。",
    chk_fx_one: "{0}：{1} 的 CSS 匯率剛好是 1（USD 等於當地幣，可能沒有換算）。",
    chk_fx_jump: "{0}：匯率從 {1} 到 {2} 變動超過 5%（{3} → {4}）。",
    chk_fx_ok: "Exchange Rate 檔 {0} 各 NS 的當地幣與 CSS 一致。",
    chk_fx_bad: "Exchange Rate 檔 {0} 的當地幣與 CSS 不一致：{1}",
    chk_fx_missing: "CSS 沒有 {0} 的 {1}，更新後的 Exchange Rate 檔這幾格會空白。",
    chk_master_ok: "主檔（{0}）各 NS 金額與 CSS 加總一致。",
    chk_master_bad: "主檔與 CSS 加總不一致：{0}",
    chk_master_prev: "主檔是 {0} 的，當作上月來比較。",
    chk_master_later: "主檔月份 {0} 比資料月份 {1} 晚，不做比較。",
    chk_pick_unmapped: "Picklist 有對照表沒有的 SubType（先算在 After MP）：{0}",
    chk_pick_dates: "Picklist 開單日從 {0} 到 {1}，請確認是月底那一份。",
    chk_stock_unmapped: "PLS Stock 有對照表沒有的倉別：{0}（未計入）",
    chk_months: "CSS 檔裡有 {0} 這幾個月份，只用 {1}。",
    chk_excl_ns: "排除的 NS：{0}",
    chk_excl_nat: "排除的倉性質（Scrap、Equipment）：{0}",
    chk_no_date: "有 {0} 列沒有 Date_Created，算進舊庫存。",
  };
  const lang = () => { try { return localStorage.getItem("rma_lang") === "en" ? "en" : "zh"; } catch (e) { return "zh"; } };
  const t = (k) => (lang() === "en" ? (EN[k] || k) : (ZH_CHK[k] || k));
  const tf = (k, ...a) => t(k).replace(/\{(\d+)\}/g, (_, i) => a[+i]);
  function applyText() { document.querySelectorAll("[data-i]").forEach((el) => { el.textContent = t(el.dataset.i); }); }

  // ------------------------------------------------------------ 格式
  const esc = (s) => String(s == null ? "" : s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const n0 = (v) => (v == null || isNaN(v) ? "" : Math.round(v).toLocaleString("en-US"));
  const sgn = (v) => (v == null || isNaN(v) ? "" : (v > 0 ? "+" : v < 0 ? "−" : "") + Math.abs(Math.round(v)).toLocaleString("en-US"));
  const pct = (v, d) => (v == null || !isFinite(v) ? "" : (v * 100).toFixed(d == null ? 1 : d) + "%");
  const spct = (v) => (v == null || !isFinite(v) ? "" : (v > 0 ? "+" : "") + (v * 100).toFixed(1) + "%");
  const m2 = (v) => (v == null ? "" : "$" + (v / 1e6).toFixed(2) + "M");
  const cls = (v) => (v > 0.5 ? "up" : v < -0.5 ? "down" : "");

  // ------------------------------------------------------------ worker
  let worker = null, seq = 0;
  const pending = new Map();
  function getWorker() {
    if (worker) return worker;
    worker = new Worker("inv_worker.js?v=" + V);
    worker.onmessage = (ev) => {
      const m = ev.data;
      if (m.type === "log") { status(m.msg); return; }
      const p = pending.get(m.id); if (!p) return;
      pending.delete(m.id); m.ok ? p.resolve(m.result) : p.reject(new Error(m.error));
    };
    worker.onerror = (e) => { status("✕ " + (e.message || e)); };
    return worker;
  }
  let inited = null;
  function call(cmd, args, transfer) {
    const w = getWorker();
    if (!inited) inited = new Promise((res, rej) => { const id = ++seq; pending.set(id, { resolve: res, reject: rej }); w.postMessage({ id, cmd: "init", args: { xlsxUrl: XLSX_URL, v: V } }); });
    return inited.then(() => new Promise((resolve, reject) => {
      const id = ++seq; pending.set(id, { resolve, reject }); w.postMessage({ id, cmd, args }, transfer || []);
    }));
  }
  function status(msg) { $("inv-status").textContent = msg; }

  // ------------------------------------------------------------ 檔案
  const SLOTS = { css: "inv-css", pick: "inv-pick", stock: "inv-stock", master: "inv-master", fx: "inv-fx", mu: "inv-mu" };
  const LOOKS = { css: /CSS|Inventory/i, pick: /Picklist/i, stock: /PLS.*Stock|Stock/i, master: /Stock Holding|Ageing|Aging/i, fx: /Exchange|Rate/i, mu: /Monthly|Update|Format/i };
  const LOOK_NAME = { master: "Stock Holding by Ageing", fx: "NS Exchange Rate in CSS", mu: "Monthly Update Format" };
  const info = {};
  let result = null;
  for (const [kind, id] of Object.entries(SLOTS)) {
    $(id).addEventListener("change", async (e) => {
      const f = e.target.files && e.target.files[0];
      delete info[kind];
      if (!f) { call("clear", { kind }).catch(() => {}); renderInfo(); return; }
      if (!LOOKS[kind].test(f.name) && !confirm(tf("這個檔案看起來不是 {0}，確定要用嗎？", LOOK_NAME[kind] || kind.toUpperCase()))) { e.target.value = ""; e.target.dispatchEvent(new Event("change")); return; }
      status(t("讀取中…") + " " + f.name);
      setBusy(true);
      try {
        const buf = await f.arrayBuffer();
        info[kind] = await call("load", { kind, buf, name: f.name }, [buf]);
        if (kind === "css") fillMonths(info.css.months);
        status(t("完成"));
      } catch (err) { status("✕ " + err.message); e.target.value = ""; }
      finally { setBusy(false); renderInfo(); }
    });
  }
  function fillMonths(months) {
    const sel = $("inv-month");
    sel.innerHTML = months.map((m) => `<option value="${esc(m.key)}">${esc(m.key)}（${m.rows.toLocaleString()} ${esc(t("列"))}）</option>`).join("");
    // 檔案同時有兩個月時（例如 12/01 的檔案有 10 月、11 月兩份快照），預設最新的那個月；
    // 最新月份的筆數不到前一個月一半時，表示只帶到下個月的前幾天，改用前一個月
    if (months.length) {
      const last = months[months.length - 1], prev = months[months.length - 2];
      sel.value = prev && last.rows < prev.rows * 0.5 ? prev.key : last.key;
    }
  }
  function renderInfo() {
    const parts = [];
    if (info.css) parts.push(`CSS：${info.css.rows.toLocaleString()} ${t("列")}`);
    if (info.pick) parts.push(`Picklist：${info.pick.rows.toLocaleString()} ${t("列")}，${t("開單日")} ${info.pick.dmin}～${info.pick.dmax}`);
    if (info.stock) parts.push(`PLS Stock：${info.stock.rows.toLocaleString()} ${t("列")}`);
    if (info.master) parts.push(`${t("主檔月份")}：${info.master.month || "?"}`);
    if (info.fx) parts.push(`${t("Exchange Rate 檔最新月份")}：${info.fx.latest || "?"}`);
    if (info.mu) parts.push(`${t("Monthly Update Format 最新月份")}：${info.mu.latest || "?"}`);
    $("inv-info").textContent = parts.join("　｜　");
    $("inv-run").disabled = !info.css;
  }
  function setBusy(b) { $("inv-run").disabled = b || !info.css; $("inv-xlsx").disabled = b || !result; }

  $("inv-run").addEventListener("click", async () => {
    if (!info.css) { status(t("請先選 CSS Inventory 檔")); return; }
    setBusy(true); status(t("計算中…"));
    try { result = await call("compute", { month: $("inv-month").value }); render(); status(t("完成")); }
    catch (err) { status("✕ " + err.message); }
    finally { setBusy(false); }
  });

  // ------------------------------------------------------------ 畫面（與採購報表同樣的呈現：每段圖＋表、可勾選 NS、表格 $ 兩位小數、百分比兩位小數、重點與圖表用 M／K）
  const CH = () => window.RMA_CHARTS;
  const SEL_KEY = "inv_ns_sel";
  let SEL = new Set(); try { SEL = new Set(JSON.parse(localStorage.getItem(SEL_KEY)) || []); } catch (e) { /* 沒有存過 */ }
  const saveSel = () => { try { localStorage.setItem(SEL_KEY, JSON.stringify([...SEL])); } catch (e) { /* 無法儲存 */ } };
  let onlySel = false;
  const AGE_PAL = ["#C0392B", "#ED7D31", "#F4B183", "#A9D18E", "#5B9BD5", "#1F4E9A"];
  const NAT_COLOR = { Good: "#5B9BD5", FG: "#70AD47", Defective: "#C0392B" };

  function renderNs() {
    const R = result; if (!R) return;
    const { hbar, table, usd, pct, spct, mk, esc } = CH();
    const prev = R.mode === "prev", chk = R.mode === "check";
    const all = R.nsTable;
    const picked = all.filter((r) => SEL.has(r.ns));
    const shown = onlySel && picked.length ? picked : all;
    const pAmt = picked.reduce((s, r) => s + r.total, 0), pOld = picked.reduce((s, r) => s + r.old, 0);
    $("inv-ns-sum").textContent = picked.length ? tf("已勾選 {0} 個 NS：{1}，占 AAP 庫存 {2}；舊庫存 {3}（占勾選 {4}）", picked.length, mk(pAmt), pct(R.total ? pAmt / R.total : 0), mk(pOld), pct(pAmt ? pOld / pAmt : 0)) : t("勾選 NS 可看合計與占比");
    // 表
    const head = ["", "NS", t("本月"), t("占比")];
    if (prev) head.push(t("上月"), t("增減"), t("增減%"));
    if (chk) head.push(t("主檔數字"), t("差異"));
    const hasQ = R.nsTable.some((r) => r.q);
    if (hasQ) head.push(t("季底"), t("比季底"));
    head.push(t("比去年底"), t("年度目標"), t("比目標"), t("舊庫存"), t("舊庫存占比"), t("舊庫存目標"), t("還要減"), t("匯率"));
    const C = (v, c) => ({ v, c });
    const sg = (v) => (v == null || isNaN(v) ? "" : (v > 0 ? "+" : v < 0 ? "−" : "") + usd(Math.abs(v)));
    const row = (r, cls) => {
      const cells = [{ h: `<input type="checkbox" data-ns="${esc(r.ns)}"${SEL.has(r.ns) ? " checked" : ""} aria-label="${esc(r.ns)}">` }, r.ns, usd(r.total), pct(R.total ? r.total / R.total : 0)];
      if (prev) cells.push(usd(r.prev), C(sg(r.prev != null ? r.total - r.prev : null), cls2(r.total - (r.prev || r.total))), r.prev ? spct(r.total / r.prev - 1) : "");
      if (chk) { const d = r.master != null ? r.total - r.master : null; cells.push(usd(r.master), C(d == null ? "" : Math.abs(d) < 1 ? "✔" : sg(d), d != null && Math.abs(d) >= 1 ? "up" : "")); }
      if (hasQ) cells.push(usd(r.q), C(r.q ? sg(r.total - r.q) : "", r.q ? cls2(r.total - r.q) : ""));
      const reduce = r.longTarget != null ? r.longTarget - r.old : null;
      cells.push(r.dec ? spct(r.total / r.dec - 1) : "", usd(r.target), C(r.target ? spct(r.total / r.target - 1) : "", r.target && r.total > r.target ? "up" : ""),
        usd(r.old), C(pct(r.oldPct), r.oldPct > 0.2 ? "up" : ""), usd(r.longTarget), C(reduce == null ? "" : sg(reduce), reduce < 0 ? "up" : "down"), r.rate ? r.rate.toFixed(4) : "");
      return { cls: (SEL.has(r.ns) ? "poa-sel " : "") + (cls || ""), cells };
    };
    const rows = shown.map((r) => row(r));
    const sum = (list, k) => list.reduce((s, r) => s + (r[k] || 0), 0);
    const totRow = (list, label) => {
      const tot = sum(list, "total"), old = sum(list, "old");
      const tr = ["", label, usd(tot), pct(R.total ? tot / R.total : 0)];
      if (prev) { const pv = sum(list, "prev"); tr.push(usd(pv), sg(tot - pv), pv ? spct(tot / pv - 1) : ""); }
      if (chk) { const m = sum(list, "master"); tr.push(usd(m), Math.abs(tot - m) < 1 ? "✔" : sg(tot - m)); }
      if (hasQ) { const q = sum(list, "q"); tr.push(usd(q), sg(tot - q)); }
      const decT = sum(list, "dec"), tgT = sum(list, "target"), ltT = sum(list, "longTarget");
      tr.push(decT ? spct(tot / decT - 1) : "", usd(tgT || null), tgT ? spct(tot / tgT - 1) : "", usd(old), pct(tot ? old / tot : 0), usd(ltT || null), ltT ? sg(ltT - old) : "", "");
      return { cls: "grp", cells: tr };
    };
    if (picked.length) rows.push(totRow(picked, tf("勾選合計（{0}）", picked.length)));
    rows.push(totRow(all, "AAP"));
    $("inv-ns").innerHTML = table(head, rows, { num: head.map((_, i) => i).filter((i) => i > 1), tall: true });
    // 圖：庫存 vs 年度目標；舊庫存 vs 舊庫存目標
    const list = (picked.length ? picked : all).slice().sort((a, b) => b.total - a.total);
    const hasTarget = list.some((r) => r.target);
    $("inv-ns-ch").innerHTML = hbar(`Inventory by NS: ${R.month}` + (hasTarget ? " vs 2026 Target" : ""), list.map((r) => ({ label: r.ns, value: r.total, share: R.total ? r.total / R.total : 0, ref: r.target || null, color: r.target && r.total > r.target ? CH().RED : CH().BLUE })),
      { legend: hasTarget ? [["Above target", CH().RED], ["Within target", CH().BLUE], ["│ Target", "transparent"]] : null, refName: "Target" });
    const ol = list.slice().sort((a, b) => b.old - a.old);
    const hasLong = ol.some((r) => r.longTarget != null);
    $("inv-old-ch").innerHTML = hbar(`Aged Stock by NS (${R.oldYear} & older)` + (hasLong ? " vs Target" : ""), ol.map((r) => ({ label: r.ns, value: r.old, note: pct(r.oldPct), ref: r.longTarget || null, color: r.longTarget != null && r.old > r.longTarget ? CH().RED : CH().ORANGE })),
      { legend: hasLong ? [["Above aged target", CH().RED], ["Within target", CH().ORANGE], ["│ Aged target", "transparent"]] : null, refName: "Aged target" });
  }
  function cls2(v) { return v > 0.5 ? "up" : v < -0.5 ? "down" : ""; }
  $("inv-ns").addEventListener("change", (e) => { const cb = e.target.closest("input[data-ns]"); if (!cb) return; if (cb.checked) SEL.add(cb.dataset.ns); else SEL.delete(cb.dataset.ns); saveSel(); renderNs(); });
  $("inv-ns-all").addEventListener("click", () => { if (!result) return; result.nsTable.forEach((r) => SEL.add(r.ns)); saveSel(); renderNs(); });
  $("inv-ns-none").addEventListener("click", () => { SEL.clear(); saveSel(); renderNs(); });
  $("inv-ns-only").addEventListener("change", (e) => { onlySel = e.target.checked; renderNs(); });

  // 匯率與當地幣
  function renderFx() {
    const R = result, X = R && R.fx;
    if (!X || !X.rows.length) { $("inv-fx-wrap").style.display = "none"; return; }
    const { hbar, table, usd, spct } = CH();
    const rows = X.rows.filter((x) => x.rate != null || x.prevRate != null);
    const d = rows.filter((x) => x.rate && x.prevRate).map((x) => ({ ns: x.ns, v: x.rate / x.prevRate - 1 })).sort((a, b) => b.v - a.v);
    $("inv-fx-ch").innerHTML = hbar(`Exchange Rate Change: ${X.prev} → ${X.mon}`, d.map((x) => ({ label: x.ns, value: x.v, color: Math.abs(x.v) > 0.05 ? CH().RED : x.v > 0 ? CH().ORANGE : CH().BLUE })),
      { diff: true, fmt: (v) => (v * 100).toFixed(2) + "%", legend: [["Local currency weaker", CH().ORANGE], ["Local currency stronger", CH().BLUE], ["Over 5%", CH().RED]] });
    const r4 = (v) => (v == null ? "" : v.toFixed(4));
    const lc = (v) => (v == null ? "" : Math.round(v).toLocaleString("en-US"));
    $("inv-fx-t").innerHTML = table(["NS", X.yEnd, `${t("上月匯率")} ${X.prev}`, `${t("本月匯率")} ${X.mon}`, t("匯率變動"), t("比去年底匯率"), t("上月當地幣"), t("本月當地幣"), t("當地幣增減%"), t("本月 USD")],
      rows.map((x) => {
        const ch = x.rate && x.prevRate ? x.rate / x.prevRate - 1 : null, one = x.rate != null && Math.abs(x.rate - 1) < 1e-9 || x.prevRate != null && Math.abs(x.prevRate - 1) < 1e-9;
        return { cls: one ? "warn" : "", cells: [x.ns, r4(x.endRate), r4(x.prevRate), r4(x.rate), { v: ch == null ? "" : spct(ch), c: ch != null && Math.abs(ch) > 0.05 ? "up" : "" },
          x.rate && x.endRate ? spct(x.rate / x.endRate - 1) : "", lc(x.prevLoc), lc(x.loc), x.loc && x.prevLoc ? spct(x.loc / x.prevLoc - 1) : "", usd(x.usd)] };
      }), { num: [1, 2, 3, 4, 5, 6, 7, 8, 9], tall: true });
    const f = X.file, btn = $("inv-fx-dl");
    btn.style.display = f ? "" : "none";
    btn.disabled = !(f && f.canUpdate);
    btn.title = f && f.has ? tf("Exchange Rate 檔已經有 {0}", X.mon) : "";
    $("inv-fx-wrap").style.display = "";
  }
  $("inv-fx-dl").addEventListener("click", async () => {
    if (!result || !result.fx) return;
    setBusy(true); status(t("計算中…"));
    try {
      const out = await call("fxfile", { month: result.month });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(new Blob([out.buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
      a.download = out.name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
      status(tf("已下載 {0}", out.name));
    } catch (err) { status("✕ " + err.message); }
    finally { setBusy(false); }
  });

  function render() {
    const R = result; if (!R || !CH()) return;
    const { hbar, table, kpis, usd, pct, spct, mk, n0, esc, short } = CH();
    const prev = R.mode === "prev";
    const F = R.feili && R.feili.summary;
    $("inv-kpis").innerHTML = kpis([
      [t("AAP 庫存") + " · " + R.month, mk(R.total), R.hasTbg ? t("含 TBG") : ""],
      prev && R.prevTotal ? [t("比上月"), (R.total - R.prevTotal > 0 ? "+" : "−") + mk(Math.abs(R.total - R.prevTotal)), spct(R.total / R.prevTotal - 1), cls2(R.total - R.prevTotal)] : null,
      [t("舊庫存") + " · " + tf("{0} 年（含）以前", R.oldYear), mk(R.old), t("舊庫存占比") + " " + pct(R.oldPct)],
      [t("不良品占比"), pct(R.defPct)],
      R.targetTotal ? [t("超出年度目標"), spct(R.total / R.targetTotal - 1), mk(R.targetTotal), cls2(R.total - R.targetTotal)] : null,
      F ? [t("Feili 總庫存"), mk(F.total), F.hasPick ? "" : t("沒有選 PLS Picklist 檔")] : null,
      F ? [t("AAP 含 Feili"), mk(R.total + F.total)] : null,
    ]);
    renderNs();

    // 庫齡分布（每個 NS 一條，舊→新）
    const segNames = [tf("{0} 年（含）以前", R.oldYear), ...R.yrs.map(String)];
    const segEn = [`${R.oldYear} & older`, ...R.yrs.map(String)];
    const ageRows = [...R.nsTable].sort((a, b) => b.oldPct - a.oldPct);
    $("inv-age").innerHTML = hbar("Ageing Mix by NS (share of each NS)", ageRows.map((r) => {
      const vals = [r.old, ...R.yrs.map((y) => r.years[y] || 0)];
      return { label: r.ns, value: 1, note: `${segEn[0]} ${pct(r.oldPct)}`, segs: vals.map((v, i) => ({ name: segEn[i], value: r.total ? v / r.total : 0, color: AGE_PAL[i % AGE_PAL.length] })) };
    }), { fmt: () => "", legend: segEn.map((n, i) => [n, AGE_PAL[i % AGE_PAL.length]]) });
    $("inv-age-t").innerHTML = table(["NS", ...segNames, t("合計")], ageRows.map((r) => ({ cells: [r.ns, pct(r.oldPct), ...R.yrs.map((y) => pct(r.total ? (r.years[y] || 0) / r.total : 0)), usd(r.total)] })), { num: [...Array(segNames.length + 2).keys()].slice(1) });

    // 本月比上月
    if (prev) {
      const d = R.nsTable.filter((r) => r.prev != null).map((r) => ({ ns: r.ns, v: r.total - r.prev, p: r.prev ? r.total / r.prev - 1 : null, prev: r.prev, total: r.total })).sort((a, b) => b.v - a.v);
      $("inv-mom").innerHTML = hbar(`Change vs Last Month: ${R.month}`, d.map((x) => ({ label: x.ns, value: x.v, note: x.p != null ? spct(x.p) : "", color: x.v > 0 ? CH().RED : "#2E8B57" })), { diff: true, legend: [["Increase", CH().RED], ["Decrease", "#2E8B57"]] });
      $("inv-mom-t").innerHTML = table(["NS", t("上月"), t("本月"), t("增減"), t("增減%")], d.map((x) => ({ cells: [x.ns, usd(x.prev), usd(x.total), { v: (x.v > 0 ? "+" : x.v < 0 ? "−" : "") + usd(Math.abs(x.v)), c: cls2(x.v) }, x.p != null ? spct(x.p) : ""] })), { num: [1, 2, 3, 4] });
      $("inv-mom-wrap").style.display = "";
    } else $("inv-mom-wrap").style.display = "none";

    // 依倉別、依倉性質
    const wh = [...R.whTable].sort((a, b) => b.total - a.total);
    const cT = R.cssTotal || R.total;
    $("inv-wh-ch").innerHTML = hbar(`Inventory by Warehouse: ${R.month}`, wh.map((w) => ({ label: w.wh, value: w.total, share: cT ? w.total / cT : 0, color: NAT_COLOR[w.nat] || CH().GREY })),
      { legend: Object.entries(NAT_COLOR) });
    $("inv-wh").innerHTML = table([t("倉別"), t("性質"), t("金額"), t("占比")],
      wh.map((w) => ({ cells: [w.wh, w.nat, usd(w.total), pct(cT ? w.total / cT : 0)] })).concat([{ cls: "grp", cells: [t("合計"), "", usd(cT), pct(1)] }]), { num: [2, 3], tall: true });
    $("inv-nat-ch").innerHTML = hbar(`Inventory by Nature: ${R.month}`, R.natTable.map((n) => ({ label: n.nat, value: n.total, share: n.pct, color: NAT_COLOR[n.nat] || CH().GREY })));
    $("inv-nat").innerHTML = table([t("性質"), t("金額"), t("占比")], R.natTable.map((n) => ({ cls: n.nat === "Defective" ? "warn" : "", cells: [n.nat, usd(n.total), pct(n.pct)] })).concat([{ cls: "grp", cells: [t("合計"), usd(cT), pct(1)] }]), { num: [1, 2] });

    renderFx();

    // 舊庫存前 20 料號
    const after = R.total ? (R.old - R.top10) / R.total : 0;
    $("inv-top-note").textContent = tf("前 10 料號合計 {0}，占舊庫存 {1}；處理掉的話，舊庫存占比會從 {2} 降到 {3}。", mk(R.top10), pct(R.old ? R.top10 / R.old : 0), pct(R.oldPct), pct(after));
    $("inv-top-ch").innerHTML = hbar(`Top 20 Aged Parts (${R.oldYear} & older)`, R.topOld.map((o) => ({ label: `${o.part} (${o.ns})`, value: o.usd, share: R.old ? o.usd / R.old : 0, color: CH().ORANGE })));
    $("inv-top").innerHTML = table(["NS", t("料號"), t("倉別"), t("數量"), t("金額"), t("占舊庫存")],
      R.topOld.map((o) => ({ cells: [o.ns, o.part, o.wh, n0(o.qty), usd(o.usd), pct(R.old ? o.usd / R.old : 0)] })), { num: [3, 4, 5], tall: true });

    // Feili
    if (R.feili) {
      const f = R.feili, s = f.summary;
      const pickRows = Object.entries(f.pick).filter(([k]) => !k.includes("FOC")).sort((a, b) => b[1] - a[1]);
      const comp = [["Hold in Feili", s.hold, s.hasStock], ["Central", s.central, s.hasStock], ["CTE", s.cte, s.hasStock], ["Open Picklist", s.pick, s.hasPick]];
      $("inv-feili-ch").innerHTML = hbar("Feili (HUB) Inventory", comp.filter((c) => c[2]).sort((a, b) => b[1] - a[1]).map(([k, v]) => ({ label: k, value: v, share: s.total ? v / s.total : 0, color: k === "CTE" ? CH().GREEN : k === "Central" ? CH().BLUE : k === "Open Picklist" ? CH().ORANGE : CH().GREY })));
      $("inv-feili").innerHTML = table([t("項目"), t("說明"), t("金額"), t("占比")], [
        { cells: ["Hold in Feili", t("放在 HUB、還沒被揀走（HUB LTB、ACTDRPSHIP、HUB Returns WH）"), s.hasStock ? usd(s.hold) : t("沒有選 PLS Stock 檔"), s.hasStock ? pct(s.total ? s.hold / s.total : 0) : ""] },
        { cells: ["Central", t("總部統一規劃的備料（HUB Active、HUB DR）"), s.hasStock ? usd(s.central) : "", s.hasStock ? pct(s.total ? s.central / s.total : 0) : ""] },
        { cells: ["CTE", t("Take and Go 料件（HUB CTE）"), s.hasStock ? usd(s.cte) : "", s.hasStock ? pct(s.total ? s.cte / s.total : 0) : ""] },
        { cells: ["Open Picklist", t("已開揀貨單、還沒出貨給 NS"), s.hasPick ? usd(s.pick) : t("沒有選 PLS Picklist 檔"), s.hasPick ? pct(s.total ? s.pick / s.total : 0) : ""] },
        ...pickRows.map(([k, v]) => ({ cls: "poa-avg", cells: ["", k.replace("Open Picklist ", ""), usd(v), pct(s.total ? v / s.total : 0)] })),
        { cls: "grp", cells: [t("合計"), "", usd(s.total), pct(1)] },
      ], { num: [2, 3] });
      const pn = Object.entries(f.pickNs).sort((a, b) => b[1] - a[1]);
      $("inv-pickns-ch").innerHTML = pn.length ? hbar("Open Picklist by NS", pn.map(([k, v]) => ({ label: k, value: v, share: s.pick ? v / s.pick : 0, color: CH().ORANGE }))) : "";
      $("inv-pickns").innerHTML = pn.length ? table(["NS", t("金額"), t("占比")], pn.map(([k, v]) => ({ cells: [k, usd(v), pct(s.pick ? v / s.pick : 0)] })).concat([{ cls: "grp", cells: [t("合計"), usd(s.pick), pct(1)] }]), { num: [1, 2] }) : "";
      $("inv-feili-wrap").style.display = "";
    } else $("inv-feili-wrap").style.display = "none";

    const icon = { ok: "✔", warn: "⚠", info: "ℹ" };
    $("inv-checks").innerHTML = R.checks.map((c) => `<li class="inv-${c.level}"><span>${icon[c.level]}</span> ${esc(tf(c.key, ...c.args))}</li>`).join("");
    $("inv-result").style.display = "";
    $("inv-xlsx").disabled = false;
  }

  // ------------------------------------------------------------ 匯出（金額 $ 兩位小數、百分比兩位小數）
  const exportInvPlain = async () => {
    const R = result; if (!R) return;
    const r0 = (v) => (v == null ? null : Math.round(v * 100) / 100);
    const nsHead = ["NS", t("本月"), t("占比"), t("上月"), t("主檔數字"), t("比去年底"), t("年度目標"), t("舊庫存"), t("舊庫存占比"), t("舊庫存目標"), t("當地幣"), t("匯率"), tf("{0} 年（含）以前", R.oldYear), ...R.yrs.map(String), t("勾選")];
    const nsRows = R.nsTable.map((r) => [r.ns, r0(r.total), R.total ? r.total / R.total : null, r0(r.prev), r0(r.master), r.dec ? r.total / r.dec - 1 : null, r0(r.target), r0(r.old), r.oldPct, r0(r.longTarget), r0(r.loc), r.rate ? Math.round(r.rate * 1e4) / 1e4 : null, r0(r.old), ...R.yrs.map((y) => r0(r.years[y] || 0)), SEL.has(r.ns) ? "Y" : ""]);
    const yrCols = R.yrs.map((_, i) => 13 + i);
    const sheets = [
      { name: t("各 NS 庫存"), rows: [nsHead, ...nsRows, ["AAP", r0(R.total), 1, r0(R.prevTotal), null, null, r0(R.targetTotal), r0(R.old), R.oldPct]], numCols: [1, 3, 4, 6, 7, 9, 12, ...yrCols], pctCols: [2, 5, 8] },
      { name: t("依倉別"), rows: [[t("倉別"), t("性質"), t("金額"), t("占比"), ...R.nsTable.map((r) => r.ns)], ...R.whTable.map((w) => [w.wh, w.nat, r0(w.total), R.total ? w.total / R.total : null, ...R.nsTable.map((r) => r0(w.byNs[r.ns] || 0))])], numCols: [2, ...R.nsTable.map((_, i) => 4 + i)], pctCols: [3] },
      { name: t("依倉性質"), rows: [[t("性質"), t("金額"), t("占比")], ...R.natTable.map((n) => [n.nat, r0(n.total), n.pct])], numCols: [1], pctCols: [2] },
      { name: t("舊庫存前 20 料號"), rows: [["NS", t("料號"), t("倉別"), t("數量"), t("金額"), t("占舊庫存")], ...R.topOld.map((o) => [o.ns, o.part, o.wh, o.qty, r0(o.usd), R.old ? o.usd / R.old : null])], numCols: [4], pctCols: [5] },
    ];
    if (R.feili) {
      const s = R.feili.summary;
      sheets.push({ name: "Feili", rows: [[t("項目"), t("金額"), t("占比")], ["Hold in Feili", r0(s.hold), s.total ? s.hold / s.total : null], ["Central", r0(s.central), s.total ? s.central / s.total : null], ["CTE", r0(s.cte), s.total ? s.cte / s.total : null],
        ...Object.entries(R.feili.pick).map(([k, v]) => [k, r0(v), s.total ? v / s.total : null]), [t("合計"), r0(s.total), 1], [], ["Open picklist by NS"], ...Object.entries(R.feili.pickNs).map(([k, v]) => [k, r0(v), s.pick ? v / s.pick : null])], numCols: [1], pctCols: [2] });
    }
    if (R.fx) {
      const X = R.fx;
      sheets.push({ name: t("匯率與當地幣"), rows: [["NS", X.yEnd, `${t("上月匯率")} ${X.prev}`, `${t("本月匯率")} ${X.mon}`, t("匯率變動"), t("比去年底匯率"), t("上月當地幣"), t("本月當地幣"), t("當地幣增減%"), t("本月 USD")],
        ...X.rows.map((x) => [x.ns, x.endRate, x.prevRate, x.rate, x.rate && x.prevRate ? x.rate / x.prevRate - 1 : null, x.rate && x.endRate ? x.rate / x.endRate - 1 : null, r0(x.prevLoc), r0(x.loc), x.loc && x.prevLoc ? x.loc / x.prevLoc - 1 : null, r0(x.usd)])], numCols: [9], pctCols: [4, 5, 8] });
    }
    sheets.push({ name: t("資料檢查"), rows: [[t("說明")], ...R.checks.map((c) => [tf(c.key, ...c.args)])] });
    try {
      const out = await call("export", { sheets, name: `Inventory_${R.month}.xlsx` });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(new Blob([out.buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
      a.download = out.name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
    } catch (err) { status("✕ " + err.message); }
  };


  // 含圖表的 Excel（與採購報表相同：每段表格右邊一張 Excel 圖表；瀏覽器版 Python 還沒就緒或失敗時改匯出只有表格的檔案）
  async function invSpec() {
    const R = result, X = window.RMA_XLSX, { XB, barChart, r2n, BLUE, ORANGE, GREEN, GREY, RED } = X;
    const blocks = [];
    const ns = [...R.nsTable].sort((a, b) => b.total - a.total);
    const prev = R.mode === "prev";
    blocks.push(XB(t("各 NS 庫存") + " · " + R.month, ["NS", t("本月"), t("年度目標"), t("占比"), t("上月"), t("增減"), t("增減%"), t("比去年底"), t("比目標"), t("舊庫存"), t("舊庫存占比"), t("舊庫存目標"), t("還要減"), t("勾選")],
      ns.map((r) => [r.ns, r0(r.total), r0(r.target), R.total ? r.total / R.total : null, prev ? r0(r.prev) : null, prev && r.prev != null ? r0(r.total - r.prev) : null, prev && r.prev ? r.total / r.prev - 1 : null,
        r.dec ? r.total / r.dec - 1 : null, r.target ? r.total / r.target - 1 : null, r0(r.old), r.oldPct, r0(r.longTarget), r.longTarget != null ? r0(r.longTarget - r.old) : null, SEL.has(r.ns) ? "Y" : ""])
        .concat([["AAP", r0(R.total), r0(R.targetTotal), 1, prev ? r0(R.prevTotal) : null, prev && R.prevTotal ? r0(R.total - R.prevTotal) : null, prev && R.prevTotal ? R.total / R.prevTotal - 1 : null, null, R.targetTotal ? R.total / R.targetTotal - 1 : null, r0(R.old), R.oldPct, null, null, ""]]),
      ["text", "money", "money", "pct", "money", "money", "pct", "pct", "pct", "money", "pct", "money", "money", "text"],
      { row_style: [...ns.map((r) => (SEL.has(r.ns) ? "sel" : null)), "total"],
        cells: ns.flatMap((r, i) => [[i, 1, r.target && r.total > r.target ? "high" : null], [i, 5, prev && r.prev != null ? (r.total > r.prev ? "high" : "low") : null], [i, 8, r.target ? (r.total > r.target ? "high" : "low") : null], [i, 10, r.oldPct > 0.2 ? "high" : null], [i, 12, r.longTarget != null ? (r.longTarget - r.old < 0 ? "high" : "low") : null]]).filter((c) => c[2]),
        chart: barChart(`Inventory by NS: ${R.month}` + (R.targetTotal ? " vs 2026 Target" : ""), [{ col: 1, name: R.month, points: ns.map((r) => (r.target && r.total > r.target ? RED : BLUE)) }].concat(R.targetTotal ? [{ col: 2, name: "2026 Target", color: GREY, labels: false }] : []), { rows: ns.length, legend: true }) }));
    const old = [...R.nsTable].sort((a, b) => b.old - a.old);
    blocks.push(XB(`${t("舊庫存")}（${tf("{0} 年（含）以前", R.oldYear)}）`, ["NS", t("舊庫存"), t("舊庫存目標"), t("舊庫存占比")], old.map((r) => [r.ns, r0(r.old), r0(r.longTarget), r.oldPct]), ["text", "money", "money", "pct"],
      { cells: old.map((r, i) => [i, 1, r.longTarget != null && r.old > r.longTarget ? "high" : null]).filter((c) => c[2]),
        chart: barChart(`Aged Stock by NS (${R.oldYear} & older)`, [{ col: 1, name: "Aged stock", points: old.map((r) => (r.longTarget != null && r.old > r.longTarget ? RED : ORANGE)) }].concat(old.some((r) => r.longTarget != null) ? [{ col: 2, name: "Aged target", color: GREY, labels: false }] : []), { legend: true }) }));
    const segEn = [`${R.oldYear} & older`, ...R.yrs.map(String)];
    const age = [...R.nsTable].sort((a, b) => b.oldPct - a.oldPct);
    blocks.push(XB(t("庫齡分布"), ["NS", ...segEn, t("合計")], age.map((r) => [r.ns, r.oldPct, ...R.yrs.map((y) => (r.total ? (r.years[y] || 0) / r.total : 0)), r0(r.total)]), ["text", ...segEn.map(() => "pct"), "money"],
      { chart: { type: "bar", stacked: true, percent: true, title: "Ageing Mix by NS", fmt: "pct", series: segEn.map((n, i) => ({ col: i + 1, name: n, color: AGE_PAL[i % AGE_PAL.length], labels: false })) } }));
    if (prev) {
      const d = R.nsTable.filter((r) => r.prev != null).map((r) => ({ ns: r.ns, v: r.total - r.prev, p: r.prev ? r.total / r.prev - 1 : null, prev: r.prev, total: r.total })).sort((a, b) => b.v - a.v);
      blocks.push(XB(t("本月比上月"), ["NS", t("增減"), t("增減%"), t("上月"), t("本月")], d.map((x) => [x.ns, r0(x.v), x.p, r0(x.prev), r0(x.total)]), ["text", "money", "pct", "money", "money"],
        { cells: d.map((x, i) => [i, 1, x.v > 0 ? "high" : "low"]), chart: barChart(`Change vs Last Month: ${R.month}`, [{ col: 1, name: "Change", points: d.map((x) => (x.v > 0 ? RED : "#2E8B57")) }]) }));
    }
    const wh = [...R.whTable].sort((a, b) => b.total - a.total);
    blocks.push(XB(t("依倉別"), [t("倉別"), t("金額"), t("占比"), t("性質"), ...R.nsTable.map((r) => r.ns)], wh.map((w) => [w.wh, r0(w.total), R.total ? w.total / R.total : null, w.nat, ...R.nsTable.map((r) => r0(w.byNs[r.ns] || 0))]),
      ["text", "money", "pct", "text", ...R.nsTable.map(() => "money")], { chart: barChart(`Inventory by Warehouse: ${R.month}`, [{ col: 1, name: "Amount", points: wh.map((w) => NAT_COLOR[w.nat] || GREY) }]) }));
    blocks.push(XB(t("依倉性質"), [t("性質"), t("金額"), t("占比")], R.natTable.map((n) => [n.nat, r0(n.total), n.pct]), ["text", "money", "pct"],
      { chart: barChart(`Inventory by Nature: ${R.month}`, [{ col: 1, name: "Amount", points: R.natTable.map((n) => NAT_COLOR[n.nat] || GREY) }]) }));
    blocks.push(XB(t("舊庫存前 20 料號"), [`${t("料號")} (NS)`, t("金額"), t("占舊庫存"), t("數量"), t("倉別")], R.topOld.map((o) => [`${o.part} (${o.ns})`, r0(o.usd), R.old ? o.usd / R.old : null, o.qty, o.wh]),
      ["text", "money", "pct", "int", "text"], { note: $("inv-top-note").textContent, chart: barChart(`Top 20 Aged Parts (${R.oldYear} & older)`, [{ col: 1, name: "Amount", color: ORANGE }]) }));
    if (R.feili) {
      const f = R.feili, s = f.summary;
      const comp = [["Hold in Feili", s.hold, s.hasStock], ["Central", s.central, s.hasStock], ["CTE", s.cte, s.hasStock], ["Open Picklist", s.pick, s.hasPick]].filter((c) => c[2]).sort((a, b) => b[1] - a[1]);
      blocks.push(XB("Feili（HUB）", [t("項目"), t("金額"), t("占比")], comp.map(([k, v]) => [k, r0(v), s.total ? v / s.total : null]).concat([[t("合計"), r0(s.total), 1]]), ["text", "money", "pct"],
        { row_style: [...comp.map(() => null), "total"], chart: barChart("Feili (HUB) Inventory", [{ col: 1, name: "Amount", points: comp.map(([k]) => (k === "CTE" ? GREEN : k === "Central" ? BLUE : k === "Open Picklist" ? ORANGE : GREY)) }]) }));
      const pn = Object.entries(f.pickNs).sort((a, b) => b[1] - a[1]);
      if (pn.length) blocks.push(XB(t("Open picklist 依 NS"), ["NS", t("金額"), t("占比")], pn.map(([k, v]) => [k, r0(v), s.pick ? v / s.pick : null]), ["text", "money", "pct"],
        { chart: barChart("Open Picklist by NS", [{ col: 1, name: "Amount", color: ORANGE }]) }));
    }
    if (R.fx) {
      const X = R.fx, fr = X.rows.filter((x) => x.rate != null || x.prevRate != null);
      blocks.push(XB(t("匯率與當地幣"), ["NS", t("匯率變動"), X.yEnd, `${t("上月匯率")} ${X.prev}`, `${t("本月匯率")} ${X.mon}`, t("比去年底匯率"), t("上月當地幣"), t("本月當地幣"), t("當地幣增減%"), t("本月 USD")],
        fr.map((x) => [x.ns, x.rate && x.prevRate ? x.rate / x.prevRate - 1 : null, x.endRate, x.prevRate, x.rate, x.rate && x.endRate ? x.rate / x.endRate - 1 : null, x.prevLoc, x.loc, x.loc && x.prevLoc ? x.loc / x.prevLoc - 1 : null, r0(x.usd)]),
        ["text", "pct", "rate", "rate", "rate", "pct", "int", "int", "pct", "money"],
        { cells: fr.map((x, i) => [i, 1, x.rate && x.prevRate && Math.abs(x.rate / x.prevRate - 1) > 0.05 ? "high" : null]).filter((c) => c[2]),
          chart: barChart(`Exchange Rate Change: ${X.prev} → ${X.mon}`, [{ col: 1, name: "Rate change", color: BLUE }], { fmt: "pct" }) }));
    }
    blocks.push(XB(t("資料檢查"), [t("說明")], R.checks.map((c) => [tf(c.key, ...c.args)]), ["text"]));
    const kp = [...document.querySelectorAll("#inv-kpis .kpi")].map((k) => [k.querySelector(".k").textContent, k.querySelector(".v").textContent, (k.querySelector(".caption") || {}).textContent || ""]);
    return { name: `Inventory_${R.month}.xlsx`, sheets: [{ name: "Inventory " + R.month, title: `${t("月底庫存報告（Stock Holding by Ageing）")} ${R.month}`, kpis: kp, blocks }] };
  }
  const r0 = (v) => (v == null || isNaN(v) ? null : Math.round(v * 100) / 100);
  $("inv-xlsx").addEventListener("click", () => {
    if (!result) return;
    if (window.RMA_XLSX) window.RMA_XLSX.run(invSpec, exportInvPlain, status); else exportInvPlain();
  });

  // 語言切換：app.js 改完 localStorage 後再套用
  const ls = $("lang-sel");
  if (ls) ls.addEventListener("change", () => setTimeout(() => { applyText(); renderInfo(); status(""); if (result) { render(); fillMonthsKeep(); } }, 50));
  function fillMonthsKeep() { if (info.css) { const v = $("inv-month").value; fillMonths(info.css.months); $("inv-month").value = v; } }
  applyText();
  renderInfo();
})();
