/* 「採購報表」分頁：AAP PO to ODM（PAP PO Amount／AAP PO Purchase Report 週報）。
 * 讀 Supplier PO 明細（主檔或系統匯出）、AAP Critical Report、Customer Order Details，Excel／CSV／TXT 都可以；
 * 在 po_worker.js 裡用 SheetJS 與 tabular.js 計算，不需要等瀏覽器版 Python；檔案不會上傳。
 * 介面字串用 data-p="中文" 標示，英文在下方 EN（獨立於 i18n.py 與 inventory.js 的字典）。 */
(function () {
  "use strict";
  const $ = (id) => document.getElementById(id);
  const V = "2026-12-01a";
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
    chk_file: "{0} · {1}: {2} rows, PO dates {3} to {4}.",
    chk_dup: "{0} duplicated PO lines across files; the later file was kept.",
    chk_nodate: "{0} rows have no POOrderDate and are left out (amount {1}).",
    chk_unknown: "PO-Types not in the rules (counted in Others): {0}",
    chk_special0: "{0} Special support lines have a zero unit price (the master marks them \"Check if FOC or Quality\").",
    chk_central: "Central suppliers found: {0}",
    chk_crit: "{0}: {1} parts; projects found for {2} of the period amount.",
    chk_graph_ok: "Master {0}: all {1} matching rows agree.",
    chk_graph_diff: "Master {0}: {2} of {1} matching rows differ (see the check table below).",
  };
  const ZH = {
    chk_file: "{0}・{1}：{2} 列，下單日 {3} 至 {4}。",
    chk_dup: "多個檔案有 {0} 筆相同 PO 明細，以資料較新的檔案為準。",
    chk_nodate: "有 {0} 列沒有 POOrderDate，未計入（金額 {1}）。",
    chk_unknown: "規則以外的 PO-Type（計入 Others）：{0}",
    chk_special0: "有 {0} 列 Special support 單價為 0（主檔標為 Check if FOC or Quality）。",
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
  const n0 = (v) => (v == null || isNaN(v) ? "" : Math.round(v).toLocaleString("en-US"));
  const pct = (v, d) => (v == null || !isFinite(v) ? "" : (v * 100).toFixed(d == null ? 1 : d) + "%");
  const spct = (v) => (v == null || !isFinite(v) ? "" : (v > 0 ? "+" : "") + (v * 100).toFixed(1) + "%");
  const mk = (v) => { if (v == null || isNaN(v)) return ""; const a = Math.abs(v), s = v < 0 ? "−$" : "$"; return a >= 1e6 ? s + (a / 1e6).toFixed(2) + "M" : a >= 1e3 ? s + Math.round(a / 1e3) + "K" : s + Math.round(a); };
  const mk1 = (v) => { const a = Math.abs(v); return a >= 1e6 ? "$" + (a / 1e6).toFixed(1) + "M" : a >= 1e3 ? "$" + Math.round(a / 1e3) + "K" : "$" + Math.round(a); };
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
  function call(cmd, args, transfer) {
    const w = getWorker();
    if (!inited) inited = new Promise((res, rej) => { const id = ++seq; pending.set(id, { resolve: res, reject: rej }); w.postMessage({ id, cmd: "init", args: { xlsxUrl: XLSX_URL, v: V } }); });
    return inited.then(() => new Promise((resolve, reject) => {
      const id = ++seq; pending.set(id, { resolve, reject }); w.postMessage({ id, cmd, args }, transfer || []);
    }));
  }
  function status(msg) { $("poa-status").textContent = msg; }

  // ------------------------------------------------------------ 檔案
  const SLOTS = { po: "poa-po", crit: "poa-crit", cust: "poa-cust" };
  const info = {};
  let result = null, busy = false;
  for (const [kind, id] of Object.entries(SLOTS)) {
    $(id).addEventListener("change", async (e) => {
      const list = [...(e.target.files || [])];
      delete info[kind];
      if (!list.length) { call("clear", { kind }).catch(() => {}); if (kind === "po") { result = null; $("poa-result").style.display = "none"; } renderInfo(); if (info.po) run(); return; }
      if (list.length > 1) { const fn = e.target.closest(".file").querySelector(".fname"); fn.textContent = `${list.length} ${t("個檔案")}：${list.map((f) => f.name).join("、")}`; fn.title = list.map((f) => f.name).join("\n"); }
      status(t("讀取中…") + " " + list.map((f) => f.name).join("、"));
      setBusy(true);
      try {
        const files = [];
        for (const f of list) files.push({ name: f.name, buf: await f.arrayBuffer() });
        info[kind] = await call("load", { kind, files }, files.map((f) => f.buf));
        if (kind === "po") fillPeriods(info.po.periods);
        status(t("完成"));
      } catch (err) { status("✕ " + err.message); e.target.value = ""; }
      finally { setBusy(false); renderInfo(); }
      if (info.po) run();
    });
  }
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
  function renderInfo() {
    const parts = [];
    const en = lang() === "en", co = en ? ": " : "：", cm = en ? ", " : "，", to = en ? " to " : "～", fmt = (s) => (en ? ` (${s.replace("／", " / ")})` : `（${s}）`);
    if (info.po) parts.push(`Supplier PO${co}${info.po.rows.toLocaleString()} ${t("列")}${cm}${info.po.from}${to}${info.po.to}`);
    if (info.crit) parts.push(`Critical Report${co}${info.crit.parts.toLocaleString()} ${t("個料號")}${fmt(info.crit.fmt)}`);
    if (info.cust) parts.push(`Customer Order${co}${info.cust.rows.toLocaleString()} ${t("列")}${info.cust.from ? `${cm}${info.cust.from}${to}${info.cust.to}` : ""}${fmt(info.cust.fmt)}`);
    $("poa-info").textContent = parts.join("　｜　");
  }
  function setBusy(b) { busy = b; $("poa-xlsx").disabled = b || !result; $("poa-period").disabled = b || !info.po; }

  async function run() {
    if (!info.po) { status(t("請先選 Supplier PO 明細檔")); return; }
    setBusy(true); status(t("計算中…"));
    try { result = await call("compute", { period: $("poa-period").value }); render(); status(t("完成")); }
    catch (err) { status("✕ " + err.message); }
    finally { setBusy(false); }
  }
  $("poa-period").addEventListener("change", run);

  // ------------------------------------------------------------ 畫面
  function kpis(items) {
    return items.filter(Boolean).map(([k, v, sub, c]) => `<div class="kpi"><div class="k">${esc(k)}</div><div class="v ${c || ""}">${esc(v)}</div>${sub ? `<div class="caption ${c || ""}">${esc(sub)}</div>` : ""}</div>`).join("");
  }
  function table(head, rows, opt) {
    const o = opt || {};
    return `<div class="tbl${o.tall ? " tall" : ""}"><table><thead><tr>${head.map((h, i) => `<th class="${o.num && o.num.includes(i) ? "num" : ""}">${esc(h)}</th>`).join("")}</tr></thead><tbody>` +
      rows.map((r) => `<tr class="${r.cls || ""}">${r.cells.map((c, i) => `<td class="${o.num && o.num.includes(i) ? "num" : ""} ${c && c.c ? c.c : ""}">${esc(c && c.v != null ? c.v : c)}</td>`).join("")}</tr>`).join("") +
      `</tbody></table></div>`;
  }
  const C = (v, c) => ({ v, c });
  const SER = [["Central MBO", "#4472C4", "mbo"], ["Central LCM", "#70AD47", "lcm"], ["CTE", "#FFC000", "cte"], ["Others", "#A5A5A5", "oth"]];

  // 堆疊直條：Central MBO、Central LCM、CTE、Others，上方標總額
  function stack(title, list) {
    if (!list.length) return "";
    const max = Math.max(1, ...list.map((g) => g.v.tot));
    const H = 220;
    return `<div class="ch-title">${esc(title)} <span class="ch-unit">(USD)</span></div>` +
      `<div class="hb-legend">${SER.map(([n, c]) => `<span><i style="background:${c}"></i>${esc(n)}</span>`).join("")}</div>` +
      `<div class="bars tall">` + list.map((g) => {
        const segs = SER.slice().reverse().map(([n, c, k]) => {
          const v = Math.max(0, g.v[k] || 0); if (!v) return "";
          const px = v / max * H;
          return `<i class="${k === "cte" || k === "oth" ? "dark" : ""}" style="height:${px}px;background:${c}" title="${esc(n)}：${n0(v)}">${px >= 16 ? esc(mk1(v)) : ""}</i>`;
        }).join("");
        return `<div class="b"><b>${esc(mk1(g.v.tot))}</b><div class="segs">${segs}</div><span title="${esc(g.label)}">${esc(g.label)}</span></div>`;
      }).join("") + `</div>`;
  }

  function render() {
    const R = result; if (!R) return;
    const P = R.period, v = P.v, K = R.kpi;
    fillPeriods(R.periods, true);
    $("poa-kpis").innerHTML = kpis([
      [`${t("期間金額")} · ${P.label}${P.partial ? t("（本週至今）") : ""}`, mk(v.tot), P.prev != null ? tf("比 {0}：{1}", P.prevLabel, P.prev ? spct(v.tot / P.prev - 1) : t("無資料")) : "", P.prev ? cls(v.tot / P.prev - 1) : ""],
      [`${t("本月累計")} · ${K.mtdLabel}`, mk(K.mtd), K.lyAvgM ? tf("{0} 年月平均 {1}（{2}）", K.ly, mk(K.lyAvgM), pct(K.mtd / K.lyAvgM, 0)) : ""],
      [t("CTE 占比"), pct(v.ctePct), mk(v.cte)],
      [t("Central 占比"), pct(v.cenPct), mk(v.cen)],
      [`${t("年累計")} · ${R.to.slice(0, 4)}`, mk(K.ytd), K.lyYtd ? tf("去年同期 {0}（{1}）", mk(K.lyYtd), spct(K.ytd / K.lyYtd - 1)) : ""],
    ]);

    const icon = { ok: "✔", warn: "⚠", info: "ℹ" };
    $("poa-checks").innerHTML = R.checks.map((c) => `<li class="inv-${c.level}"><span>${icon[c.level]}</span> ${esc(tf(c.key, ...c.args))}</li>`).join("");

    // PO Graph
    const head = ["", ...R.cols];
    const rows = R.graph.map((g) => {
      const a = g.v, sel = g.from === P.from && g.to === P.to;
      const vals = [a.mboMP, a.mboAMP, a.lcmMP, a.lcmAMP, a.mbo, a.lcm, a.cen, a.cte, a.oth, a.tot].map(n0).concat([pct(a.ctePct), pct(a.cenPct)]);
      return { cls: (sel ? "poa-sel " : "") + (g.kind === "year" || g.kind === "ytd" ? "grp" : g.kind === "avgq" || g.kind === "avgm" ? "poa-avg" : ""), cells: [g.kind === "w" ? "　" + g.label : g.label, ...vals] };
    });
    $("poa-graph").innerHTML = table(head, rows, { num: head.map((_, i) => i).filter((i) => i > 0), tall: true });

    // 圖：年度、季與月、週
    const yr = R.graph.filter((g) => g.kind === "year" || g.kind === "ytd");
    const avgq = R.graph.filter((g) => g.kind === "avgq").slice(-2);
    const qs = R.graph.filter((g) => g.kind === "q");
    const ms = R.graph.filter((g) => g.kind === "m").slice(-4);
    const ws = R.graph.filter((g) => g.kind === "w");
    $("poa-ch1").innerHTML = stack(t("AAP PO to ODM：年度總額"), yr);
    $("poa-ch2").innerHTML = stack(t("AAP PO to ODM：季與月"), [...avgq, ...qs, ...ms]);
    $("poa-ch3").innerHTML = stack(t("AAP PO to ODM：週"), ws);
    $("poa-ch3").style.display = ws.length ? "" : "none";

    // 期間明細
    $("poa-sel-title").textContent = tf("期間：{0}（{1} 至 {2}）", P.label + (P.partial ? t("（本週至今）") : ""), P.from, P.to);
    const tot = v.tot || 1;
    // 前 n 名＋「其他」＋合計（五欄：名稱、金額、占比、列數、最後一欄）
    const topN = (list, n, f) => {
      const out = list.slice(0, n).map(f), rest = list.slice(n);
      const lines = (l) => l.reduce((s, x) => s + x.lines, 0);
      if (rest.length) { const a = rest.reduce((s, x) => s + x.amt, 0); out.push({ cls: "poa-avg", cells: [`${t("其他")}（${rest.length}）`, n0(a), pct(a / tot), lines(rest), ""] }); }
      out.push({ cls: "grp", cells: [t("合計"), n0(v.tot), pct(1), lines(list), ""] });
      return out;
    };
    $("poa-sup").innerHTML = table([t("供應商"), t("金額"), t("占比"), t("列數"), "Central"],
      topN(R.sup, 10, (s) => ({ cells: [s.key, n0(s.amt), pct(s.amt / tot), s.lines, s.cen ? "✔" : ""] })), { num: [1, 2, 3] });
    $("poa-proj").innerHTML = R.proj ? table([t("專案"), t("金額"), t("占比"), t("列數"), t("主要供應商")],
      topN(R.proj, 10, (s) => ({ cls: s.key ? "" : "warn", cells: [proj(s.key) || t("查無專案"), n0(s.amt), pct(s.amt / tot), s.lines, s.mainSup] })), { num: [1, 2, 3] })
      : `<div class="caption pad">${esc(t("選 AAP Critical Report 後，才看得到專案。"))}</div>`;
    $("poa-sub").innerHTML = table(["PO-Type", t("階段"), t("金額"), t("占比"), t("列數")],
      R.sub.map((s) => ({ cls: s.cat === "?" ? "warn" : "", cells: [s.key, s.cat, n0(s.amt), pct(s.amt / tot), s.lines] })), { num: [2, 3, 4] });
    $("poa-parts").innerHTML = table([t("料號"), t("說明"), t("專案"), t("供應商"), t("數量"), t("金額")],
      R.parts.map((p) => ({ cells: [p.key, (p.desc || "").slice(0, 40), p.proj == null ? "" : proj(p.proj) || "—", p.mainSup, n0(p.qty), n0(p.amt)] })), { num: [4, 5] });

    // Q_Project
    if (R.qp) {
      $("poa-qp-title").textContent = tf("Q_Project（{0}，前 6 大專案）", `${R.qp.label} ${R.qp.from} – ${R.qp.to}`);
      $("poa-qp").innerHTML = table(["#", t("專案"), t("金額"), t("占比"), t("列數"), t("主要供應商")],
        R.qp.top.map((p, i) => ({ cells: [i + 1, proj(p.key), n0(p.amt), pct(R.qp.total ? p.amt / R.qp.total : 0), p.lines, p.mainSup] })), { num: [0, 2, 3, 4] }) +
        `<div class="caption">${esc(tf("前 6 大專案合計 {0}，占該季 {1}；查無專案的料號 {2}。", mk(R.qp.top.reduce((s, p) => s + p.amt, 0)), pct(R.qp.total ? R.qp.top.reduce((s, p) => s + p.amt, 0) / R.qp.total : 0), mk(R.qp.missing)))}</div>`;
      $("poa-qp-wrap").style.display = "";
    } else $("poa-qp-wrap").style.display = "none";

    // 主檔核對
    if (R.cmp && R.cmp.length) {
      $("poa-cmp").innerHTML = table([t("列名"), `AAP PO To ODM ${t("重算")}`, t("主檔"), t("差異"), `CTE ${t("重算")}`, t("主檔"), `Central ${t("重算")}`, t("主檔")],
        R.cmp.map((x) => { const d = x.mine - x.master; return { cells: [x.label, n0(x.mine), n0(x.master), C(Math.abs(d) < 1 ? "✔" : (d > 0 ? "+" : "−") + n0(Math.abs(d)), Math.abs(d) < 1 ? "" : "up"), n0(x.mineCte), n0(x.masterCte), n0(x.mineCen), n0(x.masterCen)] }; }),
        { num: [1, 2, 3, 4, 5, 6, 7], tall: true });
      $("poa-cmp-wrap").style.display = "";
    } else $("poa-cmp-wrap").style.display = "none";

    // Customer Order Details
    if (R.cust) {
      const U = R.cust, ut = U.total || 1;
      $("poa-cust-kpis").innerHTML = kpis([
        [`${t("訂單金額")} · ${U.from}～${U.to}`, mk(U.total)], [t("訂單數"), n0(U.orders)], [t("料號列"), n0(U.lines)], [t("FOC 列"), n0(U.foc)],
      ]);
      const g = (head0, list, nameFn) => table([head0, t("金額"), t("占比"), t("訂單數"), t("列數")],
        list.map((x) => ({ cells: [nameFn ? nameFn(x) : x.key, n0(x.amt), pct(x.amt / ut), x.orders, x.lines] })), { num: [1, 2, 3, 4] });
      $("poa-cust-ns").innerHTML = g("NS", U.ns, (x) => `${x.key}${x.name ? "　" + x.name : ""}`);
      $("poa-cust-subject").innerHTML = g("Subject", U.subject);
      $("poa-cust-type").innerHTML = g("Order Type", U.type);
      $("poa-cust-item").innerHTML = g("Item Type", U.item);
      $("poa-cust-parts").innerHTML = table([t("料號"), t("說明"), t("專案"), t("數量"), t("金額")],
        U.parts.map((p) => ({ cells: [p.key, (p.desc || "").slice(0, 40), p.proj == null ? "" : proj(p.proj) || "—", n0(p.qty), n0(p.amt)] })), { num: [3, 4] });
      $("poa-cust-wrap").style.display = "";
    } else $("poa-cust-wrap").style.display = "none";

    $("poa-result").style.display = "";
    $("poa-xlsx").disabled = false;
  }

  // ------------------------------------------------------------ 匯出
  $("poa-xlsx").addEventListener("click", async () => {
    const R = result; if (!R) return;
    const r2 = (x) => (x == null ? null : Math.round(x * 100) / 100);
    const sheets = [];
    sheets.push({ name: "PO Graph", rows: [["", ...R.cols, "From", "To"], ...R.graph.map((g) => { const a = g.v; return [g.label, ...[a.mboMP, a.mboAMP, a.lcmMP, a.lcmAMP, a.mbo, a.lcm, a.cen, a.cte, a.oth, a.tot].map(r2), a.ctePct, a.cenPct, g.from, g.to]; })], pctCols: [11, 12], numCols: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10] });
    const P = R.period, tot = P.v.tot || 1;
    const per = [[tf("期間：{0}（{1} 至 {2}）", P.label, P.from, P.to)], [], [t("依供應商")], [t("供應商"), t("金額"), t("占比"), t("列數"), "Central"], ...R.sup.map((s) => [s.key, r2(s.amt), s.amt / tot, s.lines, s.cen ? "Y" : ""])];
    if (R.proj) per.push([], [t("依專案")], [t("專案"), t("金額"), t("占比"), t("列數"), t("主要供應商")], ...R.proj.map((s) => [s.key || t("查無專案"), r2(s.amt), s.amt / tot, s.lines, s.mainSup]));
    per.push([], [t("依 PO-Type")], ["PO-Type", t("階段"), t("金額"), t("占比"), t("列數")], ...R.sub.map((s) => [s.key, s.cat, r2(s.amt), s.amt / tot, s.lines]));
    per.push([], [t("前 15 大料號")], [t("料號"), t("說明"), t("專案"), t("供應商"), t("數量"), t("金額")], ...R.parts.map((p) => [p.key, p.desc, p.proj || "", p.mainSup, p.qty, r2(p.amt)]));
    sheets.push({ name: P.label.replace(/[\\/?*[\]:]/g, "-"), rows: per });
    if (R.qp) sheets.push({ name: "Q_Project " + R.qp.label, rows: [["#", t("專案"), t("金額"), t("占比"), t("列數"), t("主要供應商")], ...R.qp.top.map((p, i) => [i + 1, p.key, r2(p.amt), R.qp.total ? p.amt / R.qp.total : 0, p.lines, p.mainSup]), [], [t("合計"), "", r2(R.qp.total)], [t("查無專案"), "", r2(R.qp.missing)]], pctCols: [3] });
    if (R.cmp && R.cmp.length) sheets.push({ name: t("與主檔 PO Graph 核對").slice(0, 31), rows: [[t("列名"), t("重算"), t("主檔"), t("差異"), "CTE " + t("重算"), "CTE " + t("主檔"), "Central " + t("重算"), "Central " + t("主檔")], ...R.cmp.map((x) => [x.label, r2(x.mine), r2(x.master), r2(x.mine - x.master), r2(x.mineCte), r2(x.masterCte), r2(x.mineCen), r2(x.masterCen)])] });
    if (R.cust) {
      const U = R.cust, ut = U.total || 1;
      const rows = [[`Customer Order Details ${U.from}～${U.to}`], [t("訂單金額"), r2(U.total)], [t("訂單數"), U.orders], [t("料號列"), U.lines], []];
      for (const [title, list] of [[t("依 NS"), U.ns], [t("依 Subject"), U.subject], [t("依 Order Type"), U.type], [t("依 Item Type"), U.item]]) {
        rows.push([title], ["", t("金額"), t("占比"), t("訂單數"), t("列數")], ...list.map((x) => [x.key + (x.name ? " " + x.name : ""), r2(x.amt), x.amt / ut, x.orders, x.lines]), []);
      }
      sheets.push({ name: "Customer Orders", rows });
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
  if (ls) ls.addEventListener("change", () => setTimeout(() => { applyText(); renderInfo(); if (info.po) fillPeriods(info.po.periods, true); if (result) render(); }, 60));
  applyText();
  setBusy(false);
})();
