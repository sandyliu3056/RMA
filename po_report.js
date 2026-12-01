/* 「採購報表」分頁：AAP PO to ODM（PAP PO Amount／AAP PO Purchase Report 週報）。
 * 讀 Supplier PO 明細（主檔或系統匯出）、AAP Critical Report、Customer Order Details，Excel／CSV／TXT 都可以；
 * 在 po_worker.js 裡用 SheetJS 與 tabular.js 計算，不需要等瀏覽器版 Python；檔案不會上傳。
 * 介面字串用 data-p="中文" 標示，英文在下方 EN（獨立於 i18n.py 與 inventory.js 的字典）。 */
(function () {
  "use strict";
  const $ = (id) => document.getElementById(id);
  const V = "2026-12-01h";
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
    "比 {0}：{1}": "vs {0}: {1}", "前期 {0}：{1}（資料不完整，不比較）": "{0}: {1} (incomplete data, not compared)", "無資料": "no data", "另 {0} 個專案": "+{0} more projects", "{0} 年月平均 {1}（{2}）": "{0} monthly avg {1} ({2})", "去年同期 {0}（{1}）": "Same period last year {0} ({1})",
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
    log_encrypted: "{0}: the file is encrypted (sensitivity label or password). In Excel, remove the label or Save As a new file, then import it.",
    log_unknown2: "{0}: not recognised. Closest: {1} (sheet {2}), missing columns: {3}.",
    log_hist: " History read from {0}.",
    rz_lines: "Customer Order Details: {0} import(s), {1} NS lines, order dates {2} to {3}.",
    rz_excl: "Customer codes not in the NS list were left out: {0} (amount {1}).",
    rz_nodate: "{0} lines have no Order Date and are left out.",
    rz_blank: "{0} lines ({1}) got no PO Type from the Subject (the master says PO Type must not be blank): {2}. Add a rule under Classification rules.",
    rz_hist: "History from {0} ({1}): {2} month(s) of this year use the master's figures; from {3} on, figures are recalculated from the lines.",
    rz_nohist: "No Raised Amount master imported: months before the order lines and last year's average are missing. Import the master (with the by NS sheet).",
    rz_base: "{0} monthly average {2} (from {1} months).",
    rz_nobase: "No {0} data, so no comparison with last year's monthly average.",
    rz_histdiff: "Months where the recalculated lines differ from the master's by NS: {0}.",
    rz_nocrit: "No AAP Critical Report imported: projects come from the Project column in the lines.",
    "比對方式": "Match", "Subject 的文字": "Subject text", "等於": "Equals", "包含": "Contains", "匯入檔的期間": "Imported file periods",
    "沒有去年資料": "No data for last year", "今年月平均 {0}": "This year's monthly avg {0}", "高於去年月平均的 NS": "NS above last year's average", "{0} 列": "{0} lines",
    "* 這個月份用 Raised Amount 主檔的數字（明細沒有涵蓋整個月）。": "* Figures for this month come from the Raised Amount master (the order lines do not cover the whole month).",
    "去年月平均": "Last year's monthly avg", "差異": "Difference", "差異率": "Difference rate", "最高專案": "Top project", "最高 Subject": "Top subject", "最高訂單": "Top order",
    "月平均": "monthly avg", "by PO-Type：今年各月": "by PO-Type: this year by month", "訂單號": "Order", "下單日": "Order date",
    "前 6 大專案合計（專用＋共用）": "Top 6 projects (dedicated + common)", "專用料": "Dedicated parts", "共用料": "Common parts", "最高的 NS": "Top NS",
    "專案依 AAP Critical Report 對應。": "Projects come from the AAP Critical Report.", "沒有匯入 Critical Report，專案用明細本身的 Project 欄。": "No Critical Report imported; projects come from the Project column in the lines.",
    "前 6 大專案：各 NS 的專用料金額（每個專案最高的 NS 標紅）": "Top 6 projects: dedicated-part amount by NS (each project's top NS in red)",
    "採購報表（AAP PO to ODM／PO Raised Amount）": "Purchase reports (AAP PO to ODM / PO Raised Amount)",
    "可一次選多個檔案或直接拖進來，Excel、CSV、TXT 都可以；系統依欄位自動辨識檔案類型。AAP PO to ODM 用 Supplier PO 明細（主檔的 Supplier PO order details 工作表或系統的 Supplier PO Detail Report）；PO Raised Amount 用 Customer Order Details（PLS 的 NS 訂單），歷史月份請匯入 Raised Amount 主檔；兩份報表都用 AAP Critical Report 對專案。":
      "Pick several files at once or drag them in; Excel, CSV and TXT all work, and the type is detected from the columns. AAP PO to ODM uses the Supplier PO detail (the master's Supplier PO order details sheet or the system's Supplier PO Detail Report). PO Raised Amount uses Customer Order Details (NS orders from PLS); import the Raised Amount master for earlier months. Both use the AAP Critical Report for projects.",
    "匯入的資料存在這台電腦的瀏覽器裡（不會上傳），下次開啟自動載入。同一份檔案不會重複匯入；重複的明細列只算一次，以資料日期較新的匯入為準；Critical Report 只保留最新一份。傳錯的檔案在下方按「刪除」即可。":
      "Imported data stays in this computer's browser (nothing is uploaded) and loads automatically next time. The same file is never imported twice; duplicated lines count once, taking the import with the later data; only the latest Critical Report is kept. Delete a wrong file in the list below.",
    "還缺 Customer Order Details，報表才會產生：請匯入 PLS 的 Customer order details（Report → Common Reports），或 Raised Amount 主檔（含 raw data、by NS 工作表）。":
      "Customer Order Details is still missing, so no report yet: import PLS Customer order details (Report → Common Reports) or the Raised Amount master (with the raw data and by NS sheets).",
    "PO Type 規則：依 Subject 判斷，由上往下第一條符合的為準；「等於」要整句相同，「包含」只要含有這幾個字，不分大小寫。預設與 Raised Amount 主檔 Z 欄公式相同。":
      "PO Type rules: taken from the Subject, checked from the top; the first match wins. Equals needs the whole Subject to match; Contains needs the text anywhere; case is ignored. The defaults match column Z of the Raised Amount master.",
    "NS 清單（只算這些 Customer Code，多個用、分隔）": "NS list (only these customer codes count; separate with 、 or ,)", "新增一條 PO Type 規則": "Add PO Type rule",
    "by NS：各月金額": "by NS: monthly amounts",
    "柱狀是今年各月金額，兩條虛線是去年與今年的月平均。下表月份列中，高於該 NS 去年月平均的格子標紅；目前選的期間標藍。週只看金額，不比較。":
      "Bars are this year's monthly amounts; the two dashed lines are last year's and this year's monthly averages. In the table, month cells above that NS's monthly average of last year are red; the chosen period is blue. Weeks show amounts only, with no comparison.",
    "各 NS：本期與去年月平均比較，及原因": "Each NS: this period vs last year's monthly average, and why",
    "選「月」時，高於去年月平均的 NS 標紅，並列出該 NS 金額最高的專案、Subject 與訂單，作為說明原因的依據。": "With a month chosen, NS above last year's monthly average are red, with that NS's top project, subject and order as the reason.",
    "Difference Rate＝本期 ÷ 去年月平均 − 1；高於去年月平均標紅；Remark 是該 PO Type 金額最高的 Subject。": "Difference Rate = this period ÷ last year's monthly average − 1; above average is red; Remark is the PO Type's top subject.",
    "金額最高的訂單（前 20）": "Top 20 orders", "金額最高的 Subject（前 15）": "Top 15 subjects", "金額最高的料號（前 15）": "Top 15 parts",
    "Q_Project：專用料（料號只屬一個專案）與共用料（屬多個專案，每個專案都計入）合計，取前 6 名；各 NS 金額為專用料，標出每個專案金額最高的 NS。":
      "Q_Project: dedicated parts (one project only) plus common parts (several projects, counted in each), top 6; NS amounts are dedicated parts, with each project's top NS marked.",
    log_ppc: "{0} → AIO Part Per Case: {1} cases.",
    ppc_imp: "AIO Part Per Case: {0} import(s), {1} cases counted; this year {2} has data for {3} month(s). NS / date columns: {4}.",
    ppc_now: "No WarrantyClassification column: all cases are counted.",
    ppc_ps: "ProposalStatus in the data: {0}. Excluded: {1} (change under Classification rules).",
    ppc_other: "Codes not in the NS list (left out): {0}.",
    ppc_hist: "Earlier years from {0} ({1} sheet).",
    ppc_nohist: "No master Summary imported: only the years in the data are shown. Import the AIOPartPerCase file with its Summary sheet for earlier years.",
    ppc_many: "{0} of {1} NS show a higher Part Per Case than last year: check for a common cause (product quality or overall repair demand).",
    "{0} 個 Case": "{0} cases", "{0} Part Per Case（Case Require Part）": "{0} Part Per Case (Case Require Part)", "{0} Part Per Case（Incident）": "{0} Part Per Case (Incident)",
    "{0} 年 {1}（{2}）": "{0}: {1} ({2})", "{0} Total Case Closed": "{0} Total Case Closed", "月平均比去年 {0}（{1} 個月）": "Monthly avg vs last year {0} ({1} months)",
    "{0} Total Part Used": "{0} Total Part Used", "Case Require Part：{0} 個 Case": "Case Require Part: {0} cases", "Part Per Case 上升的 NS": "NS with a higher Part Per Case",
    "變化": "Change", "判斷": "Reading", "* 這一年用主檔 Summary 的數字。": "* Figures for this year come from the master Summary.",
    "連續上升：深入調查該 NS（品質或維修問題）": "Rising two years in a row: investigate this NS (quality or repair issues)",
    "突然上升超過 10%：確認是否更換 Engineer 或維修團隊": "Sudden rise over 10%: check for an engineer or team change",
    "連續下降：觀察維修方式是否改善": "Falling two years in a row: check whether repair practice improved",
    "還缺 AIO Part Per Case 資料：請匯入 PAP Report Center 的 AIO Part Per Case Report（AIOPartPerCase_YYYYMM），或含 CaseID、NumberOfUsedParts 的 AIO 匯出檔；歷史年份請匯入含 Summary 工作表的主檔。":
      "AIO Part Per Case data is still missing: import the AIO Part Per Case Report from PAP Report Center (AIOPartPerCase_YYYYMM) or an AIO export with CaseID and NumberOfUsedParts; for earlier years import the file with its Summary sheet.",
    "各 NS：今年與去年比較": "Each NS: this year vs last year", "Summary：各 NS 各年": "Summary: each NS by year", "全部 NS 合計：各年": "All NS by year", "今年各月": "This year by month",
    "判斷原則（SOP）：單一 NS 持續上升 → 深入調查該 NS（品質或維修問題）；多個 NS 同時上升 → 檢查產品品質或整體維修需求；單一 NS 突然上升 → 確認是否更換 Engineer 或維修團隊；持續下降 → 觀察維修方式是否改善。數值高不一定代表效率差，也可能與故障類型、維修方式、更換政策有關。":
      "How to read it (SOP): one NS rising steadily → investigate that NS (quality or repair issues); several NS rising together → check product quality or overall repair demand; one NS rising suddenly → check for an engineer or team change; falling steadily → check whether repair practice improved. A high value is not necessarily poor efficiency; failure types, repair methods and replacement policy matter too.",
    "Part Per Case＝Total Part Used ÷ Total Case Closed。Incident 算全部 In Warranty 的 Case；Case Require Part 只算有用料（NumberOfUsedParts 不是 0）的 Case。M/去年 AVG＝今年 Total Case Closed 的月平均 ÷ 去年月平均 − 1（紅色＝增加、綠色＝減少）。今年那一列標色。":
      "Part Per Case = Total Part Used ÷ Total Case Closed. Incident counts every In Warranty case; Case Require Part counts only cases that used parts (NumberOfUsedParts not 0). M/last-year AVG = this year's monthly average of cases closed ÷ last year's − 1 (red = up, green = down). This year's row is highlighted.",
    "WarrantyClassification 只算（留白＝全部）": "Count only WarrantyClassification (blank = all)", "排除的 ProposalStatus（多個用、分隔）": "Exclude ProposalStatus (separate with 、 or ,)",
    "NS 清單與 PO Raised Amount 相同。": "The NS list is the same as for PO Raised Amount.",
    "產生含圖表的 Excel（第一次要等瀏覽器版 Python 準備好）…": "Building the Excel file with charts (the first time waits for the in-browser Python)…",
    "含圖表的 Excel 產生失敗（{0}），改匯出只有表格的檔案。": "Could not build the Excel file with charts ({0}); exporting tables only.",
    "瀏覽器版 Python 無法啟動，改匯出只有表格的檔案。": "The in-browser Python could not start; exporting tables only.", "勾選的供應商": "Selected suppliers",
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
    log_encrypted: "{0}：檔案有加密（敏感度標籤或密碼），請在 Excel 移除標籤或另存新檔後再匯入。",
    log_unknown2: "{0}：無法辨識。最接近 {1}（工作表 {2}），缺少欄位：{3}。",
    log_hist: "另讀到歷史資料：{0}。",
    rz_lines: "Customer Order Details：{0} 次匯入，NS 訂單 {1} 列，下單日 {2} 至 {3}。",
    rz_excl: "不在 NS 清單的 Customer Code 已排除：{0}（金額 {1}）。",
    rz_nodate: "有 {0} 列沒有 Order Date，未計入。",
    rz_blank: "有 {0} 列（{1}）的 Subject 對不到 PO Type（主檔要求 PO Type 不可空白）：{2}。請在「分類規則」新增規則。",
    rz_hist: "歷史月份來自 {0}（{1}）：今年有 {2} 個月用主檔數字；{3} 起改用明細重算。",
    rz_nohist: "尚未匯入 Raised Amount 主檔：明細以前的月份與去年月平均會缺少，請匯入主檔（含 by NS 工作表）。",
    rz_base: "{0} 年月平均 {2}（{1} 個月的平均）。",
    rz_nobase: "沒有 {0} 年資料，無法和去年月平均比較。",
    rz_histdiff: "明細重算與主檔 by NS 不同的月份：{0}。",
    rz_nocrit: "尚未匯入 AAP Critical Report：專案用明細本身的 Project 欄。",
    log_ppc: "{0} → AIO Part Per Case：{1} 個 Case。",
    ppc_imp: "AIO Part Per Case：{0} 次匯入，計入 {1} 個 Case；今年 {2} 有 {3} 個月的資料。NS／日期欄：{4}。",
    ppc_now: "資料沒有 WarrantyClassification 欄：全部 Case 都計入。",
    ppc_ps: "資料中的 ProposalStatus：{0}。排除：{1}（可在分類規則修改）。",
    ppc_other: "不在 NS 清單的代碼（未計入）：{0}。",
    ppc_hist: "以前的年份來自 {0}（{1} 工作表）。",
    ppc_nohist: "尚未匯入含 Summary 工作表的主檔：只顯示資料裡有的年份。請匯入 AIOPartPerCase 檔（含 Summary 工作表）以取得以前年份。",
    ppc_many: "{1} 個 NS 中有 {0} 個 Part Per Case 比去年高：請檢查共同因素（產品品質或整體維修需求）。",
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
  // 表格：金額 $ 兩位小數、百分比兩位小數；重點（KPI）與圖表：$M／$K 兩位小數；Part Per Case 兩位小數
  const n0 = (v) => (v == null || isNaN(v) ? "" : Math.round(v).toLocaleString("en-US"));
  const usd = (v) => (v == null || isNaN(v) ? "" : (v < 0 ? "−$" : "$") + Math.abs(v).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }));
  const pct = (v) => (v == null || !isFinite(v) ? "" : (v * 100).toFixed(2) + "%");
  const spct = (v) => (v == null || !isFinite(v) ? "" : (v > 0 ? "+" : "") + (v * 100).toFixed(2) + "%");
  const mk = (v) => { if (v == null || isNaN(v)) return ""; const a = Math.abs(v), s = v < 0 ? "−$" : "$"; return a >= 1e6 ? s + (a / 1e6).toFixed(2) + "M" : a >= 1e3 ? s + (a / 1e3).toFixed(2) + "K" : s + a.toFixed(2); };
  const mkM = mk;
  const f2 = (v) => (v == null || isNaN(v) ? "" : (+v).toFixed(2));
  const cls = (v) => (v > 0.005 ? "up" : v < -0.005 ? "down" : "");
  // 和前一期比較：前期幾乎沒有資料（例：系統轉換的 10 月）時百分比沒有意義，改顯示前期金額
  const vsPrev = (cur, prev, label) => (prev == null ? "" : !prev ? tf("比 {0}：{1}", label, t("無資料")) : cur / prev > 20 ? tf("前期 {0}：{1}（資料不完整，不比較）", label, mk(prev)) : tf("比 {0}：{1}", label, spct(cur / prev - 1)));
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
    // PO Raised Amount：NS 清單（Raised Amount 主檔的 NS Codes）與 Subject → PO Type（主檔 raw data Z 欄公式；eq＝等於、has＝包含）
    raised: {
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
    },
    // AIO Part Per Case：只算 In Warranty；可排除特定 ProposalStatus
    ppc: { warranty: "In Warranty", excludeStatus: [] },
  };
  const clone = (o) => JSON.parse(JSON.stringify(o));
  function loadRules() {
    try { const r = JSON.parse(localStorage.getItem(RULE_KEY)); if (r && Array.isArray(r.stage)) { if (!r.raised) r.raised = clone(DEFAULT_RULES.raised); if (!r.ppc) r.ppc = clone(DEFAULT_RULES.ppc); return r; } } catch (e) { /* 沒有存過 */ }
    return clone(DEFAULT_RULES);
  }
  let RULES = loadRules();       // 目前套用的規則
  let DRAFT = clone(RULES);      // 編輯中的規則
  const isDefault = () => JSON.stringify(RULES) === JSON.stringify(DEFAULT_RULES);

  // ------------------------------------------------------------ 匯入與已匯入的資料
  let ST = null, result = null, rzResult = null, ppcResult = null, busy = false, booted = null;
  function boot() {
    if (!booted) {
      booted = new Promise((res, rej) => {
        const w = getWorker(); const id = ++seq;
        pending.set(id, { resolve: res, reject: rej });
        w.postMessage({ id, cmd: "init", args: { xlsxUrl: XLSX_URL, v: V, rules: RULES } });
      }).then((st) => { inited = Promise.resolve(); applyState(st); runAll(); return st; })
        .catch((err) => { status("✕ " + err.message); booted = null; throw err; });
      try { if (navigator.storage && navigator.storage.persist) navigator.storage.persist(); } catch (e) { /* 不支援 */ }
    }
    return booted;
  }
  // 第一次打開這個分頁才啟動（載入 SheetJS 與已存的資料）
  const tabs = $("tabs");
  if (tabs) tabs.addEventListener("click", (e) => { const b = e.target.closest("button[data-tab]"); if (b && b.dataset.tab === "poa") boot().catch(() => {}); });
  if ($("tab-poa").classList.contains("active")) boot().catch(() => {});

  const KIND = { po: "Supplier PO 明細", crit: "AAP Critical Report", cust: "Customer Order Details", ppc: "AIO Part Per Case" };
  $("poa-files").addEventListener("change", async (e) => {
    const list = [...(e.target.files || [])];
    if (!list.length) return;
    setBusy(true);
    try {
      await boot();
      status(t("讀取中…") + " " + list.map((f) => f.name).join("、"));
      const files = [];
      for (const f of list) files.push({ name: f.name, size: f.size, buf: await f.arrayBuffer() });
      const st = await call("import", { files, ns: RULES.raised.ns }, files.map((f) => f.buf));
      renderLog(st.results);
      applyState(st, st.results.filter((r) => r.status === "ok").map((r) => r.kind));
      status(t("完成"));
      await runAll();
    } catch (err) { status("✕ " + err.message); }
    finally {
      e.target.value = "";
      const wrap = e.target.closest(".file"), fn = wrap.querySelector(".fname");
      wrap.classList.remove("has"); fn.textContent = t("尚未選擇檔案"); fn.title = "";
      setBusy(false);
    }
  });
  function renderLog(results) {
    const icon = { ok: "✔", dup: "ℹ", unknown: "⚠", empty: "⚠", error: "⚠", encrypted: "⚠" };
    const lv = { ok: "ok", dup: "info", unknown: "warn", empty: "warn", error: "warn", encrypted: "warn" };
    $("poa-log").innerHTML = results.map((r) => {
      let msg;
      if (r.status === "ok") {
        const s = r.stats || {};
        msg = r.kind === "crit" ? tf("log_crit", r.name, n0(r.n), (r.replaced || []).length ? tf("log_replaced", r.replaced.join("、")) : "")
          : r.kind === "ppc" ? tf("log_ppc", r.name, n0(r.n)) + (r.hist ? tf("log_hist", r.hist) : "")
          : tf("log_ok", r.name, t(KIND[r.kind]), n0(r.n), n0(s.add), n0(s.upd), n0(s.eq)) + (r.hist ? tf("log_hist", r.hist) : "");
      } else if (r.status === "dup") msg = tf("log_dup", r.name, r.of, when(r.at));
      else if (r.status === "encrypted") msg = tf("log_encrypted", r.name);
      else if (r.status === "unknown" && r.best) msg = tf("log_unknown2", r.name, t(KIND[r.best.kind]), r.best.sheet || "-", r.best.missing.join("、"));
      else if (r.status === "unknown") msg = tf("log_unknown", r.name);
      else if (r.status === "empty") msg = tf("log_empty", r.name, t(KIND[r.kind] || ""));
      else msg = `${r.name}：${r.msg || ""}`;
      return `<li class="inv-${lv[r.status]}"><span>${icon[r.status]}</span> ${esc(msg)}</li>`;
    }).join("");
  }
  const when = (ms) => { const d = new Date(ms), p = (n) => String(n).padStart(2, "0"); return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`; };
  function applyState(st, justImported) {
    ST = st;
    renderImports();
    if (ST.po) fillPeriods(ST.po.periods, !!result);
    else { result = null; $("poa-result").style.display = "none"; $("poa-period").innerHTML = ""; }
    if (!ST.cust) { rzResult = null; $("rz-result").style.display = "none"; $("rz-period").innerHTML = ""; }
    if (!ST.ppc) { ppcResult = null; $("ppc-result").style.display = "none"; }
    $("ppc-need").style.display = ST.ppc ? "none" : "";
    $("poa-need").style.display = ST.po ? "none" : "";
    $("rz-need").style.display = ST.cust ? "none" : "";
    // 剛匯入的是哪一種資料，就切到那份報表；第一次開啟時依有資料的報表決定
    const want = justImported && justImported.length ? (justImported.includes("po") ? "po" : justImported.includes("cust") ? "raised" : justImported.includes("ppc") ? "ppc" : VIEW) : VIEW || (ST.po ? "po" : ST.cust ? "raised" : ST.ppc ? "ppc" : "po");
    setView(want || "po", true);
    setBusy(busy);
  }
  // ------------------------------------------------------------ 兩份報表：AAP PO to ODM／PO Raised Amount
  let VIEW = ""; try { VIEW = localStorage.getItem("poa_view") || ""; } catch (e) { /* 沒有存過 */ }
  function setView(v, quiet) {
    VIEW = v; try { localStorage.setItem("poa_view", v); } catch (e) { /* 無法儲存 */ }
    document.querySelectorAll(".poa-views .btn").forEach((b) => { b.classList.toggle("active", b.dataset.view === v); b.setAttribute("aria-selected", b.dataset.view === v); });
    $("poa-view-po").style.display = v === "po" ? "" : "none";
    $("poa-view-raised").style.display = v === "raised" ? "" : "none";
    $("poa-view-ppc").style.display = v === "ppc" ? "" : "none";
    if (!quiet) runAll();
  }
  document.querySelector(".poa-views").addEventListener("click", (e) => { const b = e.target.closest("button[data-view]"); if (b) setView(b.dataset.view); });
  async function runAll() { if (ST && ST.po && !result) await run(); if (ST && ST.cust) await runRaised(); if (ST && ST.ppc) await runPpc(); }
  function renderImports() {
    const L = ST ? ST.imports : [];
    $("poa-imp-wrap").style.display = L.length ? "" : "none";
    if (!L.length) { $("poa-imports").innerHTML = ""; return; }
    const order = { po: 0, crit: 1, cust: 2, ppc: 3 };
    const rows = [...L].sort((a, b) => order[a.kind] - order[b.kind] || b.at - a.at).map((x) => {
      const s = x.stats || {};
      const res = x.kind === "crit" ? tf("{0} 個料號", n0(x.n)) : x.kind === "ppc" ? tf("{0} 個 Case", n0(x.n)) + (x.hist ? `；${x.hist}` : "") : tf("stat_line", n0(s.add), n0(s.upd), n0(s.eq));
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
    try { applyState(await call("remove", { id })); $("poa-log").innerHTML = ""; if (ST.po) await run(); if (ST.cust) await runRaised(); if (ST.ppc) await runPpc(); status(t("完成")); }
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
    $("rz-xlsx").disabled = b || !rzResult; $("rz-period").disabled = b || !(ST && ST.cust);
    $("ppc-xlsx").disabled = b || !ppcResult;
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
    const RZD = D.raised || (D.raised = clone(DEFAULT_RULES.raised));
    $("rz-rules-potype").innerHTML = table(["#", t("比對方式"), t("Subject 的文字"), "PO Type", ""], RZD.potype.map((r, i) => ({ cells: [
      i + 1,
      { h: `<select data-z="${i}" data-f="m"><option value="eq"${r.m === "eq" ? " selected" : ""}>${esc(t("等於"))}</option><option value="has"${r.m !== "eq" ? " selected" : ""}>${esc(t("包含"))}</option></select>` },
      { h: `<input data-z="${i}" data-f="text" value="${esc(r.text)}" size="22">` },
      { h: `<input data-z="${i}" data-f="type" value="${esc(r.type)}" size="16" list="rz-types">` },
      { h: `<span class="poa-ops"><button class="btn sm" data-zop="up" data-z="${i}" title="${esc(t("上移"))}"${i ? "" : " disabled"}>↑</button><button class="btn sm" data-zop="down" data-z="${i}" title="${esc(t("下移"))}"${i < RZD.potype.length - 1 ? "" : " disabled"}>↓</button><button class="btn sm" data-zop="del" data-z="${i}" title="${esc(t("刪除"))}">✕</button></span>` },
    ] })), { num: [0] }) + `<datalist id="rz-types">${[...new Set(DEFAULT_RULES.raised.potype.map((x) => x.type))].map((x) => `<option value="${esc(x)}">`).join("")}</datalist>`;
    $("rz-rules-ns").value = (RZD.ns || []).join("、");
    const PPD = D.ppc || (D.ppc = clone(DEFAULT_RULES.ppc));
    $("ppc-rules-w").value = PPD.warranty || ""; $("ppc-rules-ps").value = (PPD.excludeStatus || []).join("、");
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
  const markDirty = () => { $("poa-rules-state").textContent = t("有尚未儲存的變更"); $("poa-rules-state").className = "small up"; };
  $("rz-rules-potype").addEventListener("input", (e) => { const el = e.target.closest("[data-z][data-f]"); if (!el) return; DRAFT.raised.potype[+el.dataset.z][el.dataset.f] = el.value; markDirty(); });
  $("rz-rules-potype").addEventListener("change", (e) => { const el = e.target.closest("select[data-z]"); if (!el) return; DRAFT.raised.potype[+el.dataset.z].m = el.value; markDirty(); });
  $("rz-rules-potype").addEventListener("click", (e) => {
    const b = e.target.closest("button[data-zop]"); if (!b) return;
    const i = +b.dataset.z, Z = DRAFT.raised.potype;
    if (b.dataset.zop === "up" && i > 0) [Z[i - 1], Z[i]] = [Z[i], Z[i - 1]];
    else if (b.dataset.zop === "down" && i < Z.length - 1) [Z[i + 1], Z[i]] = [Z[i], Z[i + 1]];
    else if (b.dataset.zop === "del") Z.splice(i, 1);
    renderRules(); markDirty();
  });
  $("rz-rules-add").addEventListener("click", () => { DRAFT.raised.potype.push({ m: "has", text: "", type: "" }); renderRules(); markDirty(); });
  $("rz-rules-ns").addEventListener("input", () => { DRAFT.raised.ns = $("rz-rules-ns").value.split(/[、,，;；\s]+/).map((x) => x.trim().toUpperCase()).filter(Boolean); markDirty(); });
  $("ppc-rules-w").addEventListener("input", () => { DRAFT.ppc.warranty = $("ppc-rules-w").value.trim(); markDirty(); });
  $("ppc-rules-ps").addEventListener("input", () => { DRAFT.ppc.excludeStatus = $("ppc-rules-ps").value.split(/[、,，;；]/).map((x) => x.trim()).filter(Boolean); markDirty(); });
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
    DRAFT.raised.potype = DRAFT.raised.potype.filter((r) => String(r.text).trim() && String(r.type).trim());
    RULES = clone(DRAFT);
    try { localStorage.setItem(RULE_KEY, JSON.stringify(RULES)); } catch (e) { /* 無法儲存：這次仍套用 */ }
    renderRules();
    if (ST && ST.po) await run();
    if (ST && ST.cust) await runRaised();
    if (ST && ST.ppc) await runPpc();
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
    const F = o.fmt || mk;
    if (!items.length) return `<div class="ch-title">${esc(title)}</div><div class="caption">No data</div>`;
    const max = Math.max(1e-9, ...items.map((x) => Math.max(Math.abs(x.value), x.ref || 0)));
    const legend = o.legend ? `<div class="hb-legend">${o.legend.map(([n, c]) => `<span><i style="background:${c}"></i>${esc(n)}</span>`).join("")}</div>` : "";
    return `<div class="ch-title">${esc(title)}</div>${legend}<div class="poa-hb">` + items.map((x) => {
      const w = Math.abs(x.value) / max * 100;
      const val = [o.diff ? (x.value > 0 ? "+" : x.value < 0 ? "−" : "") + F(Math.abs(x.value)).replace("−", "") : F(x.value), x.note, x.share != null ? pct(x.share) : ""].filter(Boolean).join(" · ");
      const segs = x.segs ? x.segs.map((g) => `<i class="seg" style="width:${g.value / max * 100}%;background:${g.color}" title="${esc(g.name)}: ${esc(mk(g.value))}"></i>`).join("") : `<i style="width:${w}%;background:${x.color || BLUE}"></i>`;
      const ref = x.ref ? `<i class="ref" style="left:${x.ref / max * 100}%" title="${esc(o.refName || "")}: ${esc(F(x.ref))}"></i>` : "";
      return `<div class="poa-hb-row"><span class="l" title="${esc(x.full || x.label)}">${esc(x.label)}</span><span class="b" style="display:flex">${segs}${ref}</span><span class="v">${esc(val)}</span></div>`;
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
      [`${t("期間金額")} · ${P.label}${P.partial ? t("（本週至今）") : ""}`, mk(v.tot), vsPrev(v.tot, P.prev, P.prevLabel), P.prev && v.tot / P.prev <= 20 ? cls(v.tot / P.prev - 1) : ""],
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

    $("poa-result").style.display = "";
    $("poa-xlsx").disabled = false;
  }

  // ------------------------------------------------------------ 匯出（金額 $ 兩位小數、百分比兩位小數）
  const exportPoPlain = async () => {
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
    sheets.push({ name: t("資料檢查"), rows: [[t("說明")], ...R.checks.map((c) => [tf(c.key, ...c.args)])] });
    try {
      status(t("計算中…"));
      const out = await call("export", { sheets, name: `AAP_PO_to_ODM_${R.to}.xlsx`, detail: lang() === "en" ? "PO detail" : "PO 明細" });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(new Blob([out.buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
      a.download = out.name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
      status(t("完成"));
    } catch (err) { status("✕ " + err.message); }
  };


  // ------------------------------------------------------------ PO Raised Amount
  const RED = "#C0392B", NAVY = "#1F4E9A";
  // 直條＋虛線（例：今年各月金額，與去年、今年的月平均）
  function vbars(title, items, lines, legend, fmt) {
    if (!items.length) return "";
    const mk = fmt || mkM;
    const HT = 200, max = Math.max(1, ...items.map((x) => x.value), ...lines.map((l) => l.value || 0));
    let h = `<div class="ch-title">${esc(title)}</div>`;
    if (legend) h += `<div class="hb-legend">${legend.map(([n, c, dash]) => `<span><i style="background:${dash ? "transparent" : c};${dash ? `border-top:2px dashed ${c};height:0;margin-top:6px` : ""}"></i>${esc(n)}</span>`).join("")}</div>`;
    h += `<div class="poa-vb">` + items.map((x) => `<div class="c"><b>${esc(mk(x.value))}</b><div class="a"><i style="height:${x.value / max * HT}px;background:${x.color || BLUE}" title="${esc(x.label)}: ${esc(mk(x.value))}"></i></div><span>${esc(x.label)}</span></div>`).join("");
    h += lines.filter((l) => l.value).map((l, i) => `<div class="base" style="top:${4 + 18 + (HT - l.value / max * HT)}px;border-top-color:${l.color}"><em style="color:${l.color};${i % 2 ? "left:0" : "right:0"}">${esc(l.label)} ${esc(mk(l.value))}</em></div>`).join("");
    return h + `</div>`;
  }
  const rzLabel = (k) => `${k.slice(0, 4)} ${["Jan.", "Feb.", "Mar.", "Apr.", "May.", "Jun.", "Jul.", "Aug.", "Sep.", "Oct.", "Nov.", "Dec."][+k.slice(5) - 1]}`;
  const RZ_GROUPS = [["import", "匯入檔的期間"], ["week", "週"], ["month", "月"], ["quarter", "季"], ["year", "年"]];
  function fillRzPeriods(P, keep) {
    const sel = $("rz-period"), cur = keep ? sel.value : P.def;
    sel.innerHTML = RZ_GROUPS.map(([g, name]) => {
      const opts = P.list.filter((p) => p.group === g);
      return opts.length ? `<optgroup label="${esc(t(name))}">${opts.map((p) => `<option value="${esc(p.key)}" title="${esc(p.file || "")}">${esc(p.label)}${p.partial ? esc(t("（本週至今）")) : ""}</option>`).join("")}</optgroup>` : "";
    }).join("");
    sel.value = P.list.some((p) => p.key === cur) ? cur : P.def;
  }
  async function runRaised() {
    if (!ST || !ST.cust) return;
    setBusy(true); status(t("計算中…"));
    try { rzResult = await call("raised", { period: $("rz-period").value, rules: RULES }); renderRaised(); status(t("完成")); }
    catch (err) { status("✕ " + err.message); }
    finally { setBusy(false); }
  }
  $("rz-period").addEventListener("change", runRaised);

  function renderRaised() {
    const R = rzResult; if (!R) return;
    const P = R.period, LY = R.LY, CY = R.CY, NS = R.NS;
    fillRzPeriods(R.periods, true);
    const lyAvg = LY ? LY.avg : null;
    const mtdKey = R.to.slice(0, 7), mtd = (R.months.find((m) => m.key === mtdKey) || {}).tot || 0;
    const ytd = R.months.filter((m) => m.key.slice(0, 4) === String(R.cy)).reduce((s, m) => s + m.tot, 0);
    const highNs = R.nsRows.filter((x) => x.high);
    $("rz-kpis").innerHTML = kpis([
      [`${t("期間金額")} · ${P.label}`, mk(P.tot), vsPrev(P.tot, P.prev, P.prevLabel), P.prev && P.tot / P.prev <= 20 ? cls(P.tot / P.prev - 1) : ""],
      [`${t("本月累計")} · ${rzLabel(mtdKey)}`, mk(mtd), lyAvg ? tf("{0} 年月平均 {1}（{2}）", R.ly, mk(lyAvg), pct(mtd / lyAvg)) : t("沒有去年資料"), lyAvg && mtd > lyAvg ? "up" : ""],
      [`${t("年累計")} · ${R.cy}`, mk(ytd), CY ? tf("今年月平均 {0}", mk(CY.avg)) : ""],
      P.isMonth ? [t("高於去年月平均的 NS"), `${highNs.length} / ${NS.length}`, highNs.map((x) => x.ns).join("、") || "—", highNs.length ? "up" : ""] : [t("訂單數"), n0(P.orders), tf("{0} 列", n0(P.lines))],
    ]);
    const icon = { ok: "✔", warn: "⚠", info: "ℹ" };
    $("rz-checks").innerHTML = R.checks.map((c) => `<li class="inv-${c.level}"><span>${icon[c.level]}</span> ${esc(tf(c.key, ...c.args))}</li>`).join("");
    $("rz-sel-title").textContent = tf("期間：{0}（{1} 至 {2}）", P.label, P.from, P.to) + "　" + mk(P.tot) + (P.file ? `　｜　${P.file}` : "");

    // 趨勢圖：今年各月（高於去年月平均標紅）＋去年、今年月平均
    const cyMonths = R.months.filter((m) => m.key.slice(0, 4) === String(R.cy));
    $("rz-trend").innerHTML = vbars(`PO Raised Amount: ${R.cy} Monthly`, cyMonths.map((m) => ({ label: rzLabel(m.key).slice(5), value: m.tot, color: lyAvg && m.tot > lyAvg ? RED : BLUE })),
      [{ value: lyAvg, label: `${R.ly} monthly avg`, color: RED }, { value: CY ? CY.avg : 0, label: `${R.cy} monthly avg`, color: NAVY }],
      [[`${R.cy} monthly amount`, BLUE], ["Above last year's average", RED], [`${R.ly} monthly avg`, RED, true], [`${R.cy} monthly avg`, NAVY, true]]);

    // by NS 矩陣：去年合計與月平均、今年各月、今年合計與月平均、本月各週
    const cell = (v, avg, isM, cur) => ({ v: v ? usd(v) : "", c: [isM && avg != null && v > avg ? "rz-high" : "", cur ? "rz-cur" : ""].join(" ") });
    const head = ["", ...NS, t("合計")];
    const rows = [];
    for (const y of R.years) {
      if (y.y < R.ly) continue;
      if (y.y === R.ly) {
        rows.push({ cls: "grp", cells: [`${y.y} TTL`, ...NS.map((n) => usd(y.ns[n] || 0)), usd(y.tot)] });
        rows.push({ cls: "poa-avg", cells: [`${y.y} Monthly Average`, ...NS.map((n) => usd(y.nsAvg[n] || 0)), usd(y.avg)] });
      }
    }
    for (const m of cyMonths) {
      const cur = P.isMonth && P.monthKey === m.key;
      rows.push({ cells: [rzLabel(m.key) + (m.src === "hist" ? " *" : ""), ...NS.map((n) => cell(m.ns[n] || 0, LY ? LY.nsAvg[n] || 0 : null, true, cur)), cell(m.tot, lyAvg, true, cur)] });
    }
    if (CY) {
      const cyNs = {}; for (const m of cyMonths) for (const [k, v] of Object.entries(m.ns)) cyNs[k] = (cyNs[k] || 0) + v;
      rows.push({ cls: "grp", cells: [`${R.cy} TTL`, ...NS.map((n) => usd(cyNs[n] || 0)), usd(CY.tot)] });
      rows.push({ cls: "poa-avg", cells: [`${R.cy} Monthly Average`, ...NS.map((n) => usd((cyNs[n] || 0) / CY.n)), usd(CY.avg)] });
    }
    for (const w of R.weeks) {
      const cur = !P.isMonth && P.from === w.from && P.to === w.to;
      rows.push({ cls: cur ? "rz-cur" : "", cells: ["　" + w.label, ...NS.map((n) => (w.ns[n] ? usd(w.ns[n]) : "")), usd(w.tot)] });
    }
    $("rz-nsmat").innerHTML = `<div class="rz-mat">${table(head, rows, { num: head.map((_, i) => i).filter((i) => i > 0), tall: true })}</div>` +
      (cyMonths.some((m) => m.src === "hist") ? `<div class="caption">${esc(t("* 這個月份用 Raised Amount 主檔的數字（明細沒有涵蓋整個月）。"))}</div>` : "");

    // 各 NS：本期 vs 去年月平均，與原因
    const nsList = [...R.nsRows].sort((a, b) => b.amt - a.amt);
    const reason = (p) => (p ? `${proj(p[0])}（${mk(p[1])}）` : "");
    $("rz-ns").innerHTML = table(["NS", t("金額"), t("去年月平均"), t("差異"), t("差異率"), t("最高專案"), t("最高 Subject"), t("最高訂單")],
      nsList.map((x) => ({ cls: x.high ? "rz-high" : "", cells: [x.ns, usd(x.amt), x.lyAvg != null ? usd(x.lyAvg) : "", x.diff != null ? (x.diff > 0 ? "+" : "−") + usd(Math.abs(x.diff)) : "", x.rate != null ? spct(x.rate) : "",
        x.topProj ? H(`<span title="${esc(x.topProj[0])}">${esc(reason(x.topProj))}</span>`) : "", x.topSubj ? `${x.topSubj[0]}（${mk(x.topSubj[1])}）` : "", x.topOrder ? `${x.topOrder[0]}（${mk(x.topOrder[1])}）` : ""] }))
        .concat([{ cls: "grp", cells: [t("合計"), usd(P.tot), lyAvg != null ? usd(lyAvg) : "", lyAvg != null ? (P.tot - lyAvg > 0 ? "+" : "−") + usd(Math.abs(P.tot - lyAvg)) : "", lyAvg ? spct(P.tot / lyAvg - 1) : "", "", "", ""] }]),
      { num: [1, 2, 3, 4] });
    $("rz-ns-ch").innerHTML = hbar(`NS Orders: ${P.label}` + (P.isMonth ? " vs Last Year's Monthly Average" : ""), nsList.filter((x) => x.amt || x.lyAvg).map((x) => ({ label: x.ns, value: x.amt, share: P.tot ? x.amt / P.tot : 0, color: x.high ? RED : BLUE, ref: P.isMonth ? x.lyAvg : null })),
      { legend: P.isMonth ? [["Above last year's average", RED], ["Not above", BLUE], ["│ Last year's monthly average", "transparent"]] : null, refName: `${R.ly} monthly avg` });

    // by PO-Type
    const tl = [...R.typeRows].sort((a, b) => b.amt - a.amt);
    $("rz-type").innerHTML = table(["PO Type", `${R.ly} ${t("月平均")}`, `${R.cy} ${t("月平均")}`, t("金額"), "Difference Rate", "Remark"],
      tl.map((x) => ({ cls: x.high ? "rz-high" : "", cells: [x.type === "(blank)" ? t("未分類") : x.type, x.lyAvg != null ? usd(x.lyAvg) : "", x.cyAvg != null ? usd(x.cyAvg) : "", usd(x.amt), x.rate != null && P.isMonth ? spct(x.rate) : "", x.topSubj ? `${x.topSubj[0]}  ${mk(x.topSubj[1])}` : ""] }))
        .concat([{ cls: "grp", cells: [t("合計"), lyAvg != null ? usd(lyAvg) : "", CY ? usd(CY.avg) : "", usd(P.tot), lyAvg && P.isMonth ? spct(P.tot / lyAvg - 1) : "", ""] }]), { num: [1, 2, 3, 4] });
    $("rz-type-ch").innerHTML = hbar(`PO Raised Amount by PO Type: ${P.label}`, tl.filter((x) => x.amt).map((x) => ({ label: x.type === "(blank)" ? "Unclassified" : x.type, value: x.amt, share: P.tot ? x.amt / P.tot : 0, color: x.high ? RED : BLUE, ref: P.isMonth ? x.lyAvg : null })),
      { legend: P.isMonth ? [["Above last year's average", RED], ["Not above", BLUE]] : null, refName: `${R.ly} monthly avg` });
    // PO Type × 今年各月
    const types = [...new Set([...tl.map((x) => x.type), ...cyMonths.flatMap((m) => Object.keys(m.type))])];
    $("rz-typemat").innerHTML = `<div class="section" style="font-size:.95rem">${esc(t("by PO-Type：今年各月"))}</div><div class="rz-mat">` + table(["PO Type", `${R.ly} ${t("月平均")}`, ...cyMonths.map((m) => rzLabel(m.key).slice(5)), `${R.cy} ${t("月平均")}`],
      types.map((ty) => ({ cells: [ty === "(blank)" ? t("未分類") : ty, LY ? usd(LY.typeAvg[ty] || 0) : "", ...cyMonths.map((m) => cell(m.type[ty] || 0, LY ? LY.typeAvg[ty] || 0 : null, true, P.isMonth && P.monthKey === m.key)),
        CY ? usd(cyMonths.reduce((s, m) => s + (m.type[ty] || 0), 0) / CY.n) : ""] })), { num: [...Array(cyMonths.length + 3).keys()].slice(1), tall: true }) + `</div>`;

    // 訂單、Subject、料號
    $("rz-orders").innerHTML = table([t("訂單號"), "NS", t("下單日"), "Subject", "PO Type", t("列數"), t("金額"), t("占比")],
      R.orders.map((o) => ({ cells: [o.key, o.ns, o.date, short(o.subject, 40), o.type || t("未分類"), n0(o.lines), usd(o.amt), pct(P.tot ? o.amt / P.tot : 0)] })), { num: [5, 6, 7] });
    $("rz-orders-ch").innerHTML = hbar(`Top ${R.orders.length} Orders: ${P.label}`, R.orders.map((o) => ({ label: `${o.key} (${o.ns})`, value: o.amt, share: P.tot ? o.amt / P.tot : 0 })));
    $("rz-subj").innerHTML = table(["Subject", "PO Type", t("列數"), t("金額"), t("占比")],
      R.subjects.map((o) => ({ cells: [o.key, o.type || t("未分類"), n0(o.lines), usd(o.amt), pct(P.tot ? o.amt / P.tot : 0)] })), { num: [2, 3, 4] });
    $("rz-subj-ch").innerHTML = hbar(`Top ${R.subjects.length} Subjects: ${P.label}`, R.subjects.map((o) => ({ label: short(o.key, 32), full: o.key, value: o.amt, share: P.tot ? o.amt / P.tot : 0 })));
    $("rz-parts").innerHTML = table([t("料號"), t("說明"), t("數量"), t("金額"), t("占比"), t("專案")],
      R.parts.map((o) => ({ cells: [o.key, short(o.desc, 36), n0(o.qty), usd(o.amt), pct(P.tot ? o.amt / P.tot : 0), projCell(o.proj)] })), { num: [2, 3, 4] });
    $("rz-parts-ch").innerHTML = hbar(`Top ${R.parts.length} Parts: ${P.label}`, R.parts.map((o) => ({ label: o.key, full: `${o.key} ${o.desc || ""}`, value: o.amt, share: P.tot ? o.amt / P.tot : 0 })));

    // Q_Project
    if (R.qp) {
      const Q = R.qp, qt = Q.total || 0;
      $("rz-qp-title").textContent = tf("Q_Project：{0}（{1} 至 {2}）前 6 大專案", Q.label, Q.from, Q.to);
      $("rz-qp-note").textContent = (Q.picked ? t("依報告期間選的季計算。") : t("報告期間不是季時，用最近一個已結束的季；在「報告期間」選某一季可改看那一季。")) + " " + (Q.src === "crit" ? t("專案依 AAP Critical Report 對應。") : t("沒有匯入 Critical Report，專案用明細本身的 Project 欄。"));
      const top6 = Q.top.reduce((s, x) => s + x.tot, 0);
      $("rz-qp-kpis").innerHTML = kpis([[tf("{0} 季總額", Q.label), mk(qt), tf("{0} 個專案", n0(Q.nProj))], [t("前 6 大專案合計（專用＋共用）"), mk(top6)], [t("查無專案的料號"), mk(Q.none), "", Q.none ? "up" : ""]]);
      $("rz-qp").innerHTML = table(["#", t("專案"), t("專用料"), t("共用料"), t("合計"), t("最高的 NS")],
        Q.top.map((x, i) => ({ cells: [i + 1, x.proj, usd(x.ded), usd(x.com), usd(x.tot), x.maxNs ? `${x.maxNs[0]}，${mk(x.maxNs[1])}` : ""] })), { num: [0, 2, 3, 4] });
      $("rz-qp-ch").innerHTML = hbar(`Q_Project ${Q.label}: Top 6 Projects`, Q.top.map((x, i) => ({ label: `${i + 1}. ${x.proj}`, value: x.tot, segs: [{ name: "Dedicated", value: x.ded, color: BLUE }, { name: "Common", value: x.com, color: GREY }] })),
        { legend: [["Dedicated parts", BLUE], ["Common parts", GREY]] });
      $("rz-qp-ns").innerHTML = `<div class="section" style="font-size:.95rem">${esc(t("前 6 大專案：各 NS 的專用料金額（每個專案最高的 NS 標紅）"))}</div><div class="rz-mat">` +
        table([t("專案"), ...NS, t("合計")], Q.top.map((x) => ({ cells: [x.proj, ...NS.map((n) => ({ v: x.byNs[n] ? usd(x.byNs[n]) : "", c: x.maxNs && x.maxNs[0] === n ? "rz-high" : "" })), usd(x.ded)] })), { num: [...Array(NS.length + 2).keys()].slice(1) }) + `</div>`;
      $("rz-qp-wrap").style.display = "";
    } else $("rz-qp-wrap").style.display = "none";
    $("rz-result").style.display = "";
    $("rz-xlsx").disabled = false;
  }

  const exportRzPlain = async () => {
    const R = rzResult; if (!R) return;
    const r2 = (x) => (x == null ? null : Math.round(x * 100) / 100), P = R.period, NS = R.NS;
    const cyMonths = R.months.filter((m) => m.key.slice(0, 4) === String(R.cy));
    const sheets = [];
    const nsRows = [["", ...NS, "Total"]];
    for (const y of R.years) if (y.y === R.ly) { nsRows.push([`${y.y} TTL`, ...NS.map((n) => r2(y.ns[n] || 0)), r2(y.tot)], [`${y.y} Monthly Average`, ...NS.map((n) => r2(y.nsAvg[n] || 0)), r2(y.avg)]); }
    for (const m of cyMonths) nsRows.push([rzLabel(m.key), ...NS.map((n) => r2(m.ns[n] || 0)), r2(m.tot)]);
    for (const w of R.weeks) nsRows.push([w.label, ...NS.map((n) => r2(w.ns[n] || 0)), r2(w.tot)]);
    sheets.push({ name: "by NS", rows: nsRows, numCols: [...Array(NS.length + 2).keys()].slice(1) });
    sheets.push({ name: "NS vs LY avg", rows: [[tf("期間：{0}（{1} 至 {2}）", P.label, P.from, P.to)], ["NS", t("金額"), t("去年月平均"), t("差異"), t("差異率"), t("最高專案"), t("最高 Subject"), t("最高訂單")],
      ...R.nsRows.map((x) => [x.ns, r2(x.amt), r2(x.lyAvg), r2(x.diff), x.rate, x.topProj ? `${x.topProj[0]} ${mk(x.topProj[1])}` : "", x.topSubj ? `${x.topSubj[0]} ${mk(x.topSubj[1])}` : "", x.topOrder ? `${x.topOrder[0]} ${mk(x.topOrder[1])}` : ""])], numCols: [1, 2, 3], pctCols: [4] });
    sheets.push({ name: "by PO-Type", rows: [["PO Type", `${R.ly} Monthly Average`, `${R.cy} Monthly Average`, P.label, "Difference Rate", "Remark"],
      ...R.typeRows.map((x) => [x.type, r2(x.lyAvg), r2(x.cyAvg), r2(x.amt), x.rate, x.topSubj ? `${x.topSubj[0]}  ${mk(x.topSubj[1])}` : ""])], numCols: [1, 2, 3], pctCols: [4] });
    sheets.push({ name: "Orders", rows: [["Order Number", "NS", "Order Date", "Subject", "PO Type", "Lines", "Amount"], ...R.orders.map((o) => [o.key, o.ns, o.date, o.subject, o.type, o.lines, r2(o.amt)])], numCols: [6] });
    if (R.qp) sheets.push({ name: "Q_Project " + R.qp.label, rows: [["#", "Project", "Dedicated Part", "Common Part", "Total", ...NS, "Max NS"],
      ...R.qp.top.map((x, i) => [i + 1, x.proj, r2(x.ded), r2(x.com), r2(x.tot), ...NS.map((n) => r2(x.byNs[n] || 0)), x.maxNs ? `${x.maxNs[0]}, ${mk(x.maxNs[1])}` : ""])], numCols: [...Array(NS.length + 3).keys()].slice(2) });
    sheets.push({ name: t("資料檢查"), rows: [[t("說明")], ...R.checks.map((c) => [tf(c.key, ...c.args)])] });
    try {
      status(t("計算中…"));
      const out = await call("export", { sheets, name: `PO_Raised_Amount_${R.to}.xlsx`, detail: "raw data", kind: "raised" });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(new Blob([out.buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
      a.download = out.name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
      status(t("完成"));
    } catch (err) { status("✕ " + err.message); }
  };


  // ------------------------------------------------------------ AIO Part Per Case
  const GREEN2 = "#2E8B57";
  const TREND = { up2: "連續上升：深入調查該 NS（品質或維修問題）", jump: "突然上升超過 10%：確認是否更換 Engineer 或維修團隊", down2: "連續下降：觀察維修方式是否改善" };
  async function runPpc() {
    if (!ST || !ST.ppc) return;
    setBusy(true); status(t("計算中…"));
    try { ppcResult = await call("ppc", { rules: RULES }); renderPpc(); status(t("完成")); }
    catch (err) { status("✕ " + err.message); }
    finally { setBusy(false); }
  }
  const chgCell = (v) => (v == null ? "" : { v: spct(v), c: v > 0 ? "rz-high" : v < 0 ? "ppc-down" : "" });
  function renderPpc() {
    const R = ppcResult; if (!R) return;
    const C = R.C, L = R.L;
    const chg = (a, b) => (a != null && b ? a / b - 1 : null);
    const mAvg = L.cases ? (C.cases / R.nMonths) / (L.cases / 12) - 1 : null;
    $("ppc-kpis").innerHTML = kpis([
      [tf("{0} Part Per Case（Case Require Part）", R.cy), f2(C.ppcReq), L.ppcReq ? tf("{0} 年 {1}（{2}）", R.ly, f2(L.ppcReq), spct(chg(C.ppcReq, L.ppcReq))) : "", chg(C.ppcReq, L.ppcReq) > 0 ? "up" : "down"],
      [tf("{0} Part Per Case（Incident）", R.cy), f2(C.ppc), L.ppc ? tf("{0} 年 {1}（{2}）", R.ly, f2(L.ppc), spct(chg(C.ppc, L.ppc))) : "", chg(C.ppc, L.ppc) > 0 ? "up" : "down"],
      [tf("{0} Total Case Closed", R.cy), n0(C.cases), mAvg != null ? tf("月平均比去年 {0}（{1} 個月）", spct(mAvg), R.nMonths) : "", mAvg > 0 ? "up" : "down"],
      [tf("{0} Total Part Used", R.cy), n0(C.parts), tf("Case Require Part：{0} 個 Case", n0(C.casesReq))],
      [t("Part Per Case 上升的 NS"), `${R.table.filter((x) => x.ppcReqChg > 0).length} / ${R.table.length}`, R.table.filter((x) => x.ppcReqChg > 0).map((x) => x.ns).join("、") || "—"],
    ]);
    const icon = { ok: "✔", warn: "⚠", info: "ℹ" };
    $("ppc-checks").innerHTML = R.checks.map((c) => `<li class="inv-${c.level}"><span>${icon[c.level]}</span> ${esc(tf(c.key, ...c.args))}</li>`).join("");

    // 各 NS：今年 vs 去年
    const tl = [...R.table].sort((a, b) => (b.cur ? b.cur.ppcReq || 0 : 0) - (a.cur ? a.cur.ppcReq || 0 : 0));
    $("ppc-ch").innerHTML = hbar(`Part Per Case (Case Require Part): ${R.cy} vs ${R.ly}`, tl.filter((x) => x.cur).map((x) => ({ label: x.ns, value: x.cur.ppcReq || 0, ref: x.last ? x.last.ppcReq : null, color: x.ppcReqChg > 0 ? RED : BLUE, note: x.ppcReqChg != null ? spct(x.ppcReqChg) : "" })),
      { fmt: f2, legend: [["Higher than last year", RED], ["Not higher", BLUE], ["│ Last year", "transparent"]], refName: String(R.ly) });
    const ml = [...R.table].filter((x) => x.mAvg != null).sort((a, b) => b.mAvg - a.mAvg);
    $("ppc-ch2").innerHTML = hbar(`Monthly Average Cases Closed: ${R.cy} vs ${R.ly}`, ml.map((x) => ({ label: x.ns, value: x.mAvg, color: x.mAvg > 0 ? RED : GREEN2 })), { fmt: (v) => spct(v), diff: false, legend: [["Increase", RED], ["Decrease", GREEN2]] });
    $("ppc-trend").innerHTML = table(["NS", `PPC Req ${R.ly}`, `PPC Req ${R.cy}`, t("變化"), `PPC Incident ${R.ly}`, `PPC Incident ${R.cy}`, t("變化"), `M/${R.ly} AVG`, t("判斷")],
      tl.map((x) => ({ cls: x.trend === "up2" || x.trend === "jump" ? "rz-high" : "", cells: [x.ns, x.last ? f2(x.last.ppcReq) : "", x.cur ? f2(x.cur.ppcReq) : "", chgCell(x.ppcReqChg), x.last ? f2(x.last.ppc) : "", x.cur ? f2(x.cur.ppc) : "", chgCell(x.ppcChg), chgCell(x.mAvg), TREND[x.trend] ? t(TREND[x.trend]) : ""] }))
        .concat([{ cls: "grp", cells: [t("合計"), f2(L.ppcReq), f2(C.ppcReq), chgCell(chg(C.ppcReq, L.ppcReq)), f2(L.ppc), f2(C.ppc), chgCell(chg(C.ppc, L.ppc)), chgCell(mAvg), ""] }]), { num: [1, 2, 3, 4, 5, 6, 7] });

    // Summary（與主檔同樣的欄位）
    const head = ["NS", "Year", "Total Part Used", "Total Case Closed (Incident)", "Part Per Case (Incident)", "Total Part Used", "Total Case Closed (Case Require Part)", "Part Per Case (Case Require Part)", `M/${R.ly} AVG`];
    const rows = [];
    for (const x of R.table) x.rows.forEach((r, i) => rows.push({ cls: r.y === R.cy ? "ppc-cur" : "", cells: [i === 0 ? x.ns : "", r.y + (r.src === "hist" ? " *" : ""), n0(r.parts), n0(r.cases), f2(r.ppc), r.partsReq != null ? n0(r.partsReq) : "", r.casesReq != null ? n0(r.casesReq) : "", f2(r.ppcReq), r.y === R.cy ? chgCell(x.mAvg) : ""] }));
    $("ppc-sum").innerHTML = `<div class="rz-mat">${table(head, rows, { num: [2, 3, 4, 5, 6, 7, 8], tall: true })}</div>` + (rows.some((r) => / \*$/.test(r.cells[1])) ? `<div class="caption">${esc(t("* 這一年用主檔 Summary 的數字。"))}</div>` : "");

    // 合計各年
    $("ppc-tot-ch").innerHTML = vbars("Part Per Case (Case Require Part): All NS by Year", R.totals.map((x) => ({ label: String(x.y), value: x.ppcReq || 0, color: x.y === R.cy ? RED : BLUE })), [], null, f2);
    $("ppc-tot").innerHTML = table(["Year", "Total Part Used", "Total Case Closed", "PPC Incident", "Case Require Part", "PPC Req"],
      R.totals.map((x) => ({ cls: x.y === R.cy ? "ppc-cur" : "", cells: [x.y, n0(x.parts), n0(x.cases), f2(x.ppc), n0(x.casesReq), f2(x.ppcReq)] })), { num: [1, 2, 3, 4, 5] });

    // 今年各月
    if (R.monthly.length) {
      $("ppc-mon-ch").innerHTML = vbars(`Part Per Case (Case Require Part): ${R.cy} by Month`, R.monthly.map((m) => ({ label: m.label, value: m.casesReq ? m.partsReq / m.casesReq : 0, color: m.lyCasesReq && m.casesReq && m.partsReq / m.casesReq > m.lyPartsReq / m.lyCasesReq ? RED : BLUE })),
        [{ value: L.ppcReq, label: `${R.ly}`, color: RED }], [[`${R.cy}`, BLUE], ["Higher than same month last year", RED], [`${R.ly} average`, RED, true]], f2);
      $("ppc-mon").innerHTML = table([t("月"), "Total Case Closed", "Case Require Part", "PPC Req", `PPC Req ${R.ly}`],
        R.monthly.map((m) => ({ cells: [m.label, n0(m.cases), n0(m.casesReq), f2(m.casesReq ? m.partsReq / m.casesReq : null), m.lyCasesReq ? f2(m.lyPartsReq / m.lyCasesReq) : ""] })), { num: [1, 2, 3, 4] });
      $("ppc-mon-wrap").style.display = "";
    } else $("ppc-mon-wrap").style.display = "none";
    $("ppc-result").style.display = "";
    $("ppc-xlsx").disabled = false;
  }
  const exportPpcPlain = async () => {
    const R = ppcResult; if (!R) return;
    const r4 = (x) => (x == null ? null : Math.round(x * 100) / 100);
    const sum = [["NS", "Year", "Total Part Used", "Total Case Closed (Incident)", "Part Per Case (Incident)", "Total Part Used", "Total Case Closed (Case Require Part)", "Part Per Case (Case Require Part)", `M/${R.ly} AVG`]];
    for (const x of R.table) x.rows.forEach((r, i) => sum.push([i === 0 ? x.ns : "", r.y, r.parts, r.cases, r4(r.ppc), r.partsReq, r.casesReq, r4(r.ppcReq), r.y === R.cy ? x.mAvg : null]));
    const sheets = [{ name: "Summary", rows: sum, pctCols: [8] },
      { name: `${R.cy} vs ${R.ly}`, rows: [["NS", `PPC Req ${R.ly}`, `PPC Req ${R.cy}`, "Change", `PPC Incident ${R.ly}`, `PPC Incident ${R.cy}`, "Change", `M/${R.ly} AVG`, "Note"],
        ...R.table.map((x) => [x.ns, x.last ? r4(x.last.ppcReq) : null, x.cur ? r4(x.cur.ppcReq) : null, x.ppcReqChg, x.last ? r4(x.last.ppc) : null, x.cur ? r4(x.cur.ppc) : null, x.ppcChg, x.mAvg, TREND[x.trend] ? t(TREND[x.trend]) : ""])], pctCols: [3, 6, 7] },
      { name: "All NS", rows: [["Year", "Total Part Used", "Total Case Closed", "PPC Incident", "Case Require Part", "PPC Req"], ...R.totals.map((x) => [x.y, x.parts, x.cases, r4(x.ppc), x.casesReq, r4(x.ppcReq)])] },
      { name: t("資料檢查"), rows: [[t("說明")], ...R.checks.map((c) => [tf(c.key, ...c.args)])] }];
    if (R.monthly.length) sheets.splice(3, 0, { name: `${R.cy} by Month`, rows: [["Month", "Total Case Closed", "Total Part Used", "Case Require Part", "Parts (Require Part)", "PPC Req", `PPC Req ${R.ly}`], ...R.monthly.map((m) => [m.label, m.cases, m.parts, m.casesReq, m.partsReq, m.casesReq ? r4(m.partsReq / m.casesReq) : null, m.lyCasesReq ? r4(m.lyPartsReq / m.lyCasesReq) : null])] });
    try {
      status(t("計算中…"));
      const out = await call("export", { sheets, name: `AIO_Part_Per_Case_${R.cy}.xlsx` });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(new Blob([out.buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
      a.download = out.name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
      status(t("完成"));
    } catch (err) { status("✕ " + err.message); }
  };


  // ------------------------------------------------------------ 含圖表的 Excel（瀏覽器版 Python 的 xlsxwriter 寫原生圖表；還沒就緒或失敗時改匯出只有表格的檔案）
  const STAGE_HEX = { "MP": BLUE, "After MP": ORANGE, "CTE": GREEN };
  const XB = (title, head, rows, fmt, extra) => Object.assign({ title, head, rows, fmt }, extra || {});
  const barChart = (title, series, extra) => Object.assign({ type: "bar", title, cat: 0, series }, extra || {});
  const r2n = (x) => (x == null || isNaN(x) ? null : Math.round(x * 100) / 100);
  function b64Download(b64, name) {
    const bin = atob(b64), u8 = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([u8], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
    a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  }
  async function xlsxCharts(makeSpec, fallback, setStatus) {
    const say = setStatus || status;
    const P = window.RMA_PY;
    if (P && !P.failed()) {
      try {
        say(t("產生含圖表的 Excel（第一次要等瀏覽器版 Python 準備好）…"));
        const spec = await makeSpec();
        const r = await P.build(spec, spec.name);
        b64Download(r.data, spec.name); say(t("完成"));
        return;
      } catch (err) { say(tf("含圖表的 Excel 產生失敗（{0}），改匯出只有表格的檔案。", err.message)); }
    } else say(t("瀏覽器版 Python 無法啟動，改匯出只有表格的檔案。"));
    await fallback();
  }
  window.RMA_XLSX = { run: xlsxCharts, XB, barChart, r2n, BLUE, ORANGE, GREEN, GREY, RED };
  const kpiRows = (id) => [...document.querySelectorAll(`#${id} .kpi`)].map((k) => [k.querySelector(".k").textContent, k.querySelector(".v").textContent, (k.querySelector(".caption") || {}).textContent || ""]);
  const graphRows = (list) => list.map((g) => { const a = g.v; return [g.label, r2n(a.cenMP), r2n(a.cenAMP), r2n(a.cte), r2n(a.oth), r2n(a.tot)]; });
  const stackSpec = (title) => ({ type: "column", stacked: true, title, series: [{ col: 1, name: "Central MP", color: BLUE }, { col: 2, name: "Central After MP", color: ORANGE }, { col: 3, name: "CTE", color: GREEN }, { col: 4, name: "Others", color: GREY }], total: 5, total_name: "AAP PO To ODM" });
  const GH = ["", "Central MP", "Central After MP", "CTE", "Others", "AAP PO To ODM"], GF = ["text", "money", "money", "money", "money", "money"];

  async function poSpec() {
    const R = result, P = R.period, tot = P.v.tot || 0, sh = (a) => (tot ? a / tot : 0);
    const yr = R.graph.filter((g) => g.kind === "year" || g.kind === "ytd"), avgq = R.graph.filter((g) => g.kind === "avgq").slice(-2),
      qs = R.graph.filter((g) => g.kind === "q"), ms = R.graph.filter((g) => g.kind === "m").slice(-4), ws = R.graph.filter((g) => g.kind === "w");
    const blocks = [
      XB("AAP PO to ODM: Yearly Total", GH, graphRows(yr), GF, { chart: stackSpec("AAP PO to ODM: Yearly Total") }),
      XB("AAP PO to ODM: Quarterly and Monthly", GH, graphRows([...avgq, ...qs, ...ms]), GF, { chart: stackSpec("AAP PO to ODM: Quarterly and Monthly") }),
    ];
    if (ws.length) blocks.push(XB("AAP PO to ODM: Weekly", GH, graphRows(ws), GF, { chart: stackSpec("AAP PO to ODM: Weekly") }));
    blocks.push(XB("PO Graph", ["", ...R.cols], R.graph.map((g) => { const a = g.v; return [g.label, ...[a.mboMP, a.mboAMP, a.lcmMP, a.lcmAMP, a.mbo, a.lcm, a.cen, a.cte, a.oth, a.tot].map(r2n), a.ctePct, a.cenPct]; }),
      ["text", ...Array(10).fill("money"), "pct", "pct"], { row_style: R.graph.map((g) => (g.from === P.from && g.to === P.to ? "sel" : g.kind === "year" || g.kind === "ytd" ? "total" : g.kind === "avgq" || g.kind === "avgm" ? "sub" : null)) }));
    const per = `${P.label} (${P.from} – ${P.to})`;
    const sup = R.sup;
    blocks.push(XB(`${t("依供應商")}：${per}`, [t("供應商"), t("金額"), t("占比"), t("列數"), "Central", t("勾選")], sup.map((s) => [s.key, r2n(s.amt), sh(s.amt), s.lines, s.cen ? "Y" : "", SEL.has(s.key) ? "Y" : ""]),
      ["text", "money", "pct", "int", "text", "text"], { row_style: sup.map((s) => (SEL.has(s.key) ? "sel" : null)),
        chart: barChart(`Top ${Math.min(15, sup.length)} Suppliers: ${P.label}`, [{ col: 1, name: "Amount", points: sup.slice(0, 15).map((s) => (s.cen ? BLUE : GREY)) }], { rows: 15 }) }));
    const picked = sup.filter((s) => SEL.has(s.key));
    if (picked.length) blocks.push(XB(`${t("勾選的供應商")}：${per}`, [t("供應商"), t("金額"), t("占比"), t("列數")], picked.map((s) => [s.key, r2n(s.amt), sh(s.amt), s.lines]).concat([[t("合計"), r2n(picked.reduce((a, s) => a + s.amt, 0)), sh(picked.reduce((a, s) => a + s.amt, 0)), picked.reduce((a, s) => a + s.lines, 0)]]),
      ["text", "money", "pct", "int"], { row_style: [...picked.map(() => null), "total"], chart: barChart(`Selected Suppliers: ${P.label}`, [{ col: 1, name: "Amount", points: picked.map((s) => (s.cen ? BLUE : GREY)) }]) }));
    if (R.proj) blocks.push(XB(`${t("依專案")}：${per}`, [t("專案"), t("金額"), t("占比"), t("列數"), t("主要供應商")], R.proj.map((s) => [s.key || t("查無專案"), r2n(s.amt), sh(s.amt), s.lines, s.mainSup]),
      ["text", "money", "pct", "int", "text"], { chart: barChart(`Top 10 Projects: ${P.label}`, [{ col: 1, name: "Amount", points: R.proj.slice(0, 10).map((s) => (s.key ? BLUE : GREY)) }], { rows: 10 }) }));
    blocks.push(XB(`${t("依 PO-Type")}：${per}`, ["PO-Type", t("階段"), t("金額"), t("占比"), t("列數")], R.sub.map((s) => [s.key, s.cat, r2n(s.amt), sh(s.amt), s.lines]),
      ["text", "text", "money", "pct", "int"], { chart: barChart(`PO Amount by PO-Type: ${P.label}`, [{ col: 2, name: "Amount", points: R.sub.map((s) => STAGE_HEX[s.cat] || GREY) }]) }));
    blocks.push(XB(`${t("前 15 大料號")}：${per}`, [t("料號"), t("金額"), t("占比"), t("數量"), t("說明"), t("專案"), t("供應商")], R.parts.map((p) => [p.key, r2n(p.amt), sh(p.amt), p.qty, p.desc, p.proj || "", p.mainSup]),
      ["text", "money", "pct", "int", "text", "text", "text"], { chart: barChart(`Top 15 Parts: ${P.label}`, [{ col: 1, name: "Amount" }]) }));
    if (R.qp) {
      const Q = R.qp; let cum = 0;
      blocks.push(XB(`Q_Project ${Q.label}（${Q.from} – ${Q.to}）`, [t("專案"), t("金額"), t("占該季"), t("累計占比"), t("料號數"), t("列數"), t("主要供應商")],
        Q.top.map((p) => { cum += p.amt; return [p.key, r2n(p.amt), Q.total ? p.amt / Q.total : 0, Q.total ? cum / Q.total : 0, p.nParts, p.lines, p.mainSup]; })
          .concat([[tf("其他 {0} 個專案", Q.restN), r2n(Q.rest), Q.total ? Q.rest / Q.total : 0], [t("查無專案"), r2n(Q.missing), Q.total ? Q.missing / Q.total : 0], [t("合計"), r2n(Q.total), 1]]),
        ["text", "money", "pct", "pct", "int", "int", "text"], { row_style: [...Q.top.map(() => null), "sub", "sub", "total"], chart: barChart(`Q_Project ${Q.label}: Top 6 Projects`, [{ col: 1, name: "Amount" }], { rows: Q.top.length }) }));
    }
    if (R.cmp && R.cmp.length) {
      const c = [...R.cmp].sort((a, b) => Math.abs(b.mine - b.master) - Math.abs(a.mine - a.master));
      blocks.push(XB(t("與主檔 PO Graph 核對"), [t("列名"), t("差異"), `AAP PO To ODM ${t("重算")}`, t("主檔"), `CTE ${t("重算")}`, `CTE ${t("主檔")}`, `Central ${t("重算")}`, `Central ${t("主檔")}`],
        c.map((x) => [x.label, r2n(x.mine - x.master), r2n(x.mine), r2n(x.master), r2n(x.mineCte), r2n(x.masterCte), r2n(x.mineCen), r2n(x.masterCen)]), ["text", ...Array(7).fill("money")],
        { cells: c.map((x, i) => [i, 1, Math.abs(x.mine - x.master) >= 1 ? "high" : "low"]), chart: barChart("Recalculated minus Master", [{ col: 1, name: "Difference", points: c.map((x) => (x.mine - x.master > 0 ? BLUE : ORANGE)) }]) }));
    }
    blocks.push(XB(t("資料檢查"), [t("說明")], R.checks.map((c) => [tf(c.key, ...c.args)]), ["text"]));
    const detail = await call("detail", { kind: "po" });
    return { name: `AAP_PO_to_ODM_${R.to}.xlsx`, sheets: [{ name: "AAP PO to ODM", title: `AAP PO to ODM（${R.from} – ${R.to}）`, kpis: kpiRows("poa-kpis"), blocks }], detail };
  }

  async function rzSpec() {
    const R = rzResult, P = R.period, NS = R.NS, LY = R.LY, CY = R.CY, lyAvg = LY ? LY.avg : null;
    const cyMonths = R.months.filter((m) => m.key.slice(0, 4) === String(R.cy));
    const blocks = [];
    blocks.push(XB(`PO Raised Amount: ${R.cy} Monthly`, [t("月"), t("金額"), `${R.ly} ${t("月平均")}`, `${R.cy} ${t("月平均")}`], cyMonths.map((m) => [rzLabel(m.key), r2n(m.tot), r2n(lyAvg), r2n(CY ? CY.avg : null)]),
      ["text", "money", "money", "money"], { cells: cyMonths.map((m, i) => [i, 1, lyAvg && m.tot > lyAvg ? "high" : null]).filter((x) => x[2]),
        chart: { type: "column", title: `PO Raised Amount: ${R.cy} Monthly`, series: [{ col: 1, name: `${R.cy}`, points: cyMonths.map((m) => (lyAvg && m.tot > lyAvg ? RED : BLUE)) }], lines: [{ col: 2, name: `${R.ly} monthly avg`, color: RED }, { col: 3, name: `${R.cy} monthly avg`, color: NAVY }] } }));
    // by NS 矩陣
    const mrows = [], mstyle = [], mcells = [];
    for (const y of R.years) if (y.y === R.ly) { mrows.push([`${y.y} TTL`, ...NS.map((n) => r2n(y.ns[n] || 0)), r2n(y.tot)]); mstyle.push("total"); mrows.push([`${y.y} Monthly Average`, ...NS.map((n) => r2n(y.nsAvg[n] || 0)), r2n(y.avg)]); mstyle.push("sub"); }
    for (const m of cyMonths) {
      const i = mrows.length, cur = P.isMonth && P.monthKey === m.key;
      mrows.push([rzLabel(m.key), ...NS.map((n) => r2n(m.ns[n] || 0)), r2n(m.tot)]); mstyle.push(cur ? "cur" : null);
      NS.forEach((n, j) => { if (LY && (m.ns[n] || 0) > (LY.nsAvg[n] || 0)) mcells.push([i, j + 1, "high"]); });
      if (lyAvg && m.tot > lyAvg) mcells.push([i, NS.length + 1, "high"]);
    }
    if (CY) { const cyNs = {}; for (const m of cyMonths) for (const [k, v] of Object.entries(m.ns)) cyNs[k] = (cyNs[k] || 0) + v;
      mrows.push([`${R.cy} TTL`, ...NS.map((n) => r2n(cyNs[n] || 0)), r2n(CY.tot)]); mstyle.push("total"); mrows.push([`${R.cy} Monthly Average`, ...NS.map((n) => r2n((cyNs[n] || 0) / CY.n)), r2n(CY.avg)]); mstyle.push("sub"); }
    for (const w of R.weeks) { mrows.push([w.label, ...NS.map((n) => r2n(w.ns[n] || 0)), r2n(w.tot)]); mstyle.push(!P.isMonth && P.from === w.from && P.to === w.to ? "cur" : null); }
    blocks.push(XB("by NS", ["", ...NS, "Total"], mrows, ["text", ...NS.map(() => "money"), "money"], { row_style: mstyle, cells: mcells }));
    const nl = [...R.nsRows].sort((a, b) => b.amt - a.amt);
    blocks.push(XB(`${t("各 NS：本期與去年月平均比較，及原因")}：${P.label}`, ["NS", t("金額"), t("去年月平均"), t("差異"), t("差異率"), t("最高專案"), t("最高 Subject"), t("最高訂單")],
      nl.map((x) => [x.ns, r2n(x.amt), r2n(x.lyAvg), r2n(x.diff), x.rate, x.topProj ? `${x.topProj[0]} ${mk(x.topProj[1])}` : "", x.topSubj ? `${x.topSubj[0]} ${mk(x.topSubj[1])}` : "", x.topOrder ? `${x.topOrder[0]} ${mk(x.topOrder[1])}` : ""]),
      ["text", "money", "money", "money", "pct", "text", "text", "text"], { row_style: nl.map((x) => (x.high ? "high" : null)),
        chart: barChart(`NS Orders: ${P.label}` + (P.isMonth ? " vs Last Year's Monthly Average" : ""), [{ col: 1, name: P.label, points: nl.map((x) => (x.high ? RED : BLUE)) }].concat(P.isMonth ? [{ col: 2, name: `${R.ly} monthly avg`, color: GREY, labels: false }] : []), { legend: true }) }));
    const tl = [...R.typeRows].sort((a, b) => b.amt - a.amt);
    blocks.push(XB(`by PO-Type：${P.label}`, ["PO Type", t("金額"), `${R.ly} ${t("月平均")}`, `${R.cy} ${t("月平均")}`, "Difference Rate", "Remark"],
      tl.map((x) => [x.type, r2n(x.amt), r2n(x.lyAvg), r2n(x.cyAvg), P.isMonth ? x.rate : null, x.topSubj ? `${x.topSubj[0]}  ${mk(x.topSubj[1])}` : ""]),
      ["text", "money", "money", "money", "pct", "text"], { row_style: tl.map((x) => (x.high ? "high" : null)),
        chart: barChart(`PO Raised Amount by PO Type: ${P.label}`, [{ col: 1, name: P.label, points: tl.map((x) => (x.high ? RED : BLUE)) }].concat(P.isMonth ? [{ col: 2, name: `${R.ly} monthly avg`, color: GREY, labels: false }] : []), { legend: true }) }));
    const types = [...new Set([...tl.map((x) => x.type), ...cyMonths.flatMap((m) => Object.keys(m.type))])];
    const tcells = [];
    types.forEach((ty, i) => cyMonths.forEach((m, j) => { if (LY && (m.type[ty] || 0) > (LY.typeAvg[ty] || 0)) tcells.push([i, j + 2, "high"]); }));
    blocks.push(XB(t("by PO-Type：今年各月"), ["PO Type", `${R.ly} ${t("月平均")}`, ...cyMonths.map((m) => rzLabel(m.key)), `${R.cy} ${t("月平均")}`],
      types.map((ty) => [ty, r2n(LY ? LY.typeAvg[ty] || 0 : null), ...cyMonths.map((m) => r2n(m.type[ty] || 0)), r2n(CY ? cyMonths.reduce((s, m) => s + (m.type[ty] || 0), 0) / CY.n : null)]),
      ["text", "money", ...cyMonths.map(() => "money"), "money"], { cells: tcells }));
    blocks.push(XB(`${t("金額最高的訂單（前 20）")}：${P.label}`, [t("訂單號"), t("金額"), "NS", t("下單日"), "Subject", "PO Type", t("列數")], R.orders.map((o) => [o.key, r2n(o.amt), o.ns, o.date, o.subject, o.type, o.lines]),
      ["text", "money", "text", "text", "text", "text", "int"], { chart: barChart(`Top ${R.orders.length} Orders: ${P.label}`, [{ col: 1, name: "Amount" }]) }));
    blocks.push(XB(`${t("金額最高的 Subject（前 15）")}：${P.label}`, ["Subject", t("金額"), "PO Type", t("列數")], R.subjects.map((o) => [o.key, r2n(o.amt), o.type, o.lines]),
      ["text", "money", "text", "int"], { chart: barChart(`Top ${R.subjects.length} Subjects: ${P.label}`, [{ col: 1, name: "Amount" }]) }));
    blocks.push(XB(`${t("金額最高的料號（前 15）")}：${P.label}`, [t("料號"), t("金額"), t("數量"), t("說明"), t("專案")], R.parts.map((o) => [o.key, r2n(o.amt), o.qty, o.desc, o.proj || ""]),
      ["text", "money", "int", "text", "text"], { chart: barChart(`Top ${R.parts.length} Parts: ${P.label}`, [{ col: 1, name: "Amount" }]) }));
    if (R.qp) {
      const Q = R.qp;
      blocks.push(XB(`Q_Project ${Q.label}（${Q.from} – ${Q.to}）`, [t("專案"), t("專用料"), t("共用料"), t("合計"), t("最高的 NS")], Q.top.map((x) => [x.proj, r2n(x.ded), r2n(x.com), r2n(x.tot), x.maxNs ? `${x.maxNs[0]}, ${mk(x.maxNs[1])}` : ""]),
        ["text", "money", "money", "money", "text"], { chart: { type: "bar", stacked: true, title: `Q_Project ${Q.label}: Top 6 Projects`, series: [{ col: 1, name: "Dedicated parts", color: BLUE }, { col: 2, name: "Common parts", color: GREY }] } }));
      const qcells = []; Q.top.forEach((x, i) => { const j = x.maxNs ? NS.indexOf(x.maxNs[0]) : -1; if (j >= 0) qcells.push([i, j + 1, "high"]); });
      blocks.push(XB(t("前 6 大專案：各 NS 的專用料金額（每個專案最高的 NS 標紅）"), [t("專案"), ...NS, t("合計")], Q.top.map((x) => [x.proj, ...NS.map((n) => r2n(x.byNs[n] || 0)), r2n(x.ded)]), ["text", ...NS.map(() => "money"), "money"], { cells: qcells }));
    }
    blocks.push(XB(t("資料檢查"), [t("說明")], R.checks.map((c) => [tf(c.key, ...c.args)]), ["text"]));
    const detail = await call("detail", { kind: "raised" });
    return { name: `PO_Raised_Amount_${R.to}.xlsx`, sheets: [{ name: "PO Raised Amount", title: `PO Raised Amount（${P.label}：${P.from} – ${P.to}）`, kpis: kpiRows("rz-kpis"), blocks }], detail };
  }

  async function ppcSpec() {
    const R = ppcResult, C = R.C, L = R.L;
    const tl = [...R.table].sort((a, b) => (b.cur ? b.cur.ppcReq || 0 : 0) - (a.cur ? a.cur.ppcReq || 0 : 0));
    const blocks = [];
    blocks.push(XB(t("各 NS：今年與去年比較"), ["NS", `PPC Req ${R.ly}`, `PPC Req ${R.cy}`, t("變化"), `PPC Incident ${R.ly}`, `PPC Incident ${R.cy}`, t("變化"), `M/${R.ly} AVG`, t("判斷")],
      tl.map((x) => [x.ns, x.last ? r2n(x.last.ppcReq) : null, x.cur ? r2n(x.cur.ppcReq) : null, x.ppcReqChg, x.last ? r2n(x.last.ppc) : null, x.cur ? r2n(x.cur.ppc) : null, x.ppcChg, x.mAvg, TREND[x.trend] ? t(TREND[x.trend]) : ""]),
      ["text", "dec2", "dec2", "pct", "dec2", "dec2", "pct", "pct", "text"], {
        cells: tl.flatMap((x, i) => [[i, 3, x.ppcReqChg > 0 ? "high" : "low"], [i, 6, x.ppcChg > 0 ? "high" : "low"], [i, 7, x.mAvg > 0 ? "high" : "low"]]),
        chart: barChart(`Part Per Case (Case Require Part): ${R.cy} vs ${R.ly}`, [{ col: 2, name: String(R.cy), points: tl.map((x) => (x.ppcReqChg > 0 ? RED : BLUE)) }, { col: 1, name: String(R.ly), color: GREY }], { fmt: "dec2", legend: true }) }));
    const ml = [...R.table].filter((x) => x.mAvg != null).sort((a, b) => b.mAvg - a.mAvg);
    blocks.push(XB(`Monthly Average Cases Closed: ${R.cy} vs ${R.ly}`, ["NS", `M/${R.ly} AVG`], ml.map((x) => [x.ns, x.mAvg]), ["text", "pct"],
      { cells: ml.map((x, i) => [i, 1, x.mAvg > 0 ? "high" : "low"]), chart: barChart(`Monthly Average Cases Closed: ${R.cy} vs ${R.ly}`, [{ col: 1, name: "Change", points: ml.map((x) => (x.mAvg > 0 ? RED : "#2E8B57")) }], { fmt: "pct" }) }));
    const srows = [], sst = [], scells = [];
    for (const x of R.table) x.rows.forEach((r, i) => { const k = srows.length; srows.push([i === 0 ? x.ns : "", r.y, r.parts, r.cases, r2n(r.ppc), r.partsReq, r.casesReq, r2n(r.ppcReq), r.y === R.cy ? x.mAvg : null]); sst.push(r.y === R.cy ? "sel" : null); if (r.y === R.cy && x.mAvg != null) scells.push([k, 8, x.mAvg > 0 ? "high" : "low"]); });
    blocks.push(XB("Summary", ["NS", "Year", "Total Part Used", "Total Case Closed (Incident)", "Part Per Case (Incident)", "Total Part Used", "Total Case Closed (Case Require Part)", "Part Per Case (Case Require Part)", `M/${R.ly} AVG`],
      srows, ["text", "int", "int", "int", "dec2", "int", "int", "dec2", "pct"], { row_style: sst, cells: scells }));
    blocks.push(XB(t("全部 NS 合計：各年"), ["Year", "PPC Req", "PPC Incident", "Total Part Used", "Total Case Closed", "Case Require Part"], R.totals.map((x) => [String(x.y), r2n(x.ppcReq), r2n(x.ppc), x.parts, x.cases, x.casesReq]),
      ["text", "dec2", "dec2", "int", "int", "int"], { chart: { type: "column", title: "Part Per Case (Case Require Part): All NS by Year", fmt: "dec2", series: [{ col: 1, name: "PPC Req", points: R.totals.map((x) => (x.y === R.cy ? RED : BLUE)) }] } }));
    if (R.monthly.length) blocks.push(XB(t("今年各月"), [t("月"), "PPC Req", `PPC Req ${R.ly}`, "Total Case Closed", "Case Require Part"],
      R.monthly.map((m) => [m.label, m.casesReq ? r2n(m.partsReq / m.casesReq) : null, r2n(L.ppcReq), m.cases, m.casesReq]), ["text", "dec2", "dec2", "int", "int"],
      { chart: { type: "column", title: `Part Per Case (Case Require Part): ${R.cy} by Month`, fmt: "dec2", series: [{ col: 1, name: String(R.cy), color: BLUE }], lines: [{ col: 2, name: `${R.ly}`, color: RED }] } }));
    blocks.push(XB(t("資料檢查"), [t("說明")], R.checks.map((c) => [tf(c.key, ...c.args)]), ["text"]));
    return { name: `AIO_Part_Per_Case_${R.cy}.xlsx`, sheets: [{ name: "Part Per Case", title: `AIO Part Per Case ${R.cy}`, kpis: kpiRows("ppc-kpis"), blocks }] };
  }
  $("poa-xlsx").addEventListener("click", () => { if (result) xlsxCharts(poSpec, exportPoPlain); });
  $("rz-xlsx").addEventListener("click", () => { if (rzResult) xlsxCharts(rzSpec, exportRzPlain); });
  $("ppc-xlsx").addEventListener("click", () => { if (ppcResult) xlsxCharts(ppcSpec, exportPpcPlain); });

  // 語言切換：app.js 改完 localStorage 後再套用
  const ls = $("lang-sel");
  if (ls) ls.addEventListener("change", () => setTimeout(() => { applyText(); renderImports(); renderRules(); $("poa-log").innerHTML = ""; if (ST && ST.po) fillPeriods(ST.po.periods, true); if (result) render(); if (rzResult) renderRaised(); if (ppcResult) renderPpc(); }, 60));
  // 圖表與格式的共用函式，給庫存報告分頁（inventory.js）用，兩個分頁的呈現方式一致
  window.RMA_CHARTS = { hbar, vbars, table, kpis, mk, usd, pct, spct, n0, esc, short, f2, BLUE, ORANGE, GREEN, GREY, RED, NAVY };
  applyText();
  renderRules();
  setBusy(false);
})();
