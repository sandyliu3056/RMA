# 售後零件規劃平台

一套引擎、三種用法：桌面程式（Windows exe 或 Python）、瀏覽器版（Vercel／GitHub Pages）、指令列。
介面可切換**中文／English**，畫面上標 ⓘ 的欄位與指標滑鼠停上去會顯示定義，「名詞說明」列出全部名詞。

| 檔案 | 用途 |
|---|---|
| `rma_engine.py` | 分析引擎。讀 AIO 匯出檔、清理、輔助欄位、11 項分析、零件明細解析，匯出 Excel／PNG／PPTX。可獨立以指令執行。 |
| `i18n.py` | 語言字典與名詞定義。內部欄名一律中文，顯示時才轉成目前語言（中文模式套用白話用詞）。 |
| `零件規劃平台.py` | 桌面程式（tkinter）。七個分頁對應工作架構的模組，所有數字來自引擎。 |
| `index.html`、`app.js`、`worker.js`、`web_glue.py`、`ui_strings.js` | 瀏覽器版。用 Pyodide 把同一個引擎搬進瀏覽器執行；`ui_strings.js` 由 `make_ui_strings.py` 從 `i18n.py` 產生。 |
| `countries.js`、`flags/`、`world.js` | 國旗與世界地圖：`countries.js` 是 AIO 國家寫法 → ISO 代碼與座標的對照表（新國家加在這裡，旗子放到 `flags/<iso2>.svg`，取自 lipis/flag-icons，MIT）；`world.js` 是各國輪廓（Natural Earth 110m，公有領域）；`earth.png` 是插畫風的地形底圖（沙漠沙色、植被綠色、雪白，海透明），由 `make_earth.py` 從 NASA Blue Marble 衛星影像（公有領域）產生。 |
| `db.js`、`config.js`、`supabase/schema.sql` | 資料庫（Supabase）：留存每次匯入，才看得到多期趨勢。`config.js` 填專案網址與 anon key；`supabase/schema.sql` 在 Supabase 的 SQL Editor 執行一次（見下面「資料庫（Supabase）」）。 |
| `web_app.py` | Streamlit 版（需要能跑 Python 的主機），只有中文介面。 |
| `tabular.js` | 文字檔（CSV／TXT）讀取，給三個 worker 共用：自動判斷編碼（UTF-8／UTF-16／Big5）與分隔符號（逗號、Tab、`|`、分號）。Python 端同樣規則在 `rma_engine.read_table`。 |
| `inventory.js`、`inv_worker.js`、`fx_update.js` | 庫存報告分頁（見下方）；`fx_update.js` 讀寫 NS Exchange Rate in CSS 活頁簿。 |
| `po_report.js`、`po_worker.js` | 採購報表分頁（見下方）：匯入的資料存在瀏覽器的 IndexedDB，分類規則可在畫面上編輯。 |

## 安裝（Python 版）

Python 3.9 以上（Windows 內建 tkinter）。

```
pip install -r requirements.txt
```

Windows 也可以直接雙擊 `install_packages.bat`。

## 執行

桌面程式：`python 零件規劃平台.py`（Windows 可直接雙擊 `執行平台.bat`）。右上角可切換中文／English，設定存在程式旁的 `settings.json`。

指令列一次產出整份報告：

```
python rma_engine.py "0820-0921 AIO data.xlsx" 輸出資料夾
python rma_engine.py "0820-0921 AIO data.xlsx" 輸出資料夾 --start 2026-08-01
python rma_engine.py "0820-0921 AIO data.xlsx" 輸出資料夾 --lang en
```

輸出資料夾會有 `RMA分析結果.xlsx`（每項分析的表格、KPI 總表、投影片文字）、`RMA分析報告.pptx`（每項分析一頁：重點、圖、結論，段落在備忘稿）、`charts/`（11 張 PNG）。`--lang en` 時檔名與內容都是英文。

## 不用裝 Python：單一 exe

每次推送到 GitHub，`.github/workflows/build-exe.yml` 會在 GitHub 的 Windows 機器上自動打包成 `RMA_PartsPlanner.exe`：

- 到 repo 的 **Actions** 頁 → 點最新一次「Build Windows exe」→ 最下方 **Artifacts** 下載 `RMA_PartsPlanner-windows`。
- 推送 `v1.0` 這類標籤時，會另外建立 **Release**，exe 直接掛在 Releases 頁面，不用登入也能下載。

把 exe 複製到任何 Windows 電腦雙擊即可，第一次啟動約 10–20 秒。`協調待辦.json`、`settings.json` 和 `_charts/` 會存在 exe 旁邊。
啟動失敗時，exe 旁邊會出現 `啟動錯誤.log`。

也可以在自己電腦打包：雙擊 `build_exe.bat`，完成後在 `dist/` 資料夾。

## 網頁版：任何裝置開瀏覽器就能用（Vercel／GitHub Pages）

`index.html` + `app.js` + `worker.js` + `web_glue.py` 是純靜態的網頁版：用 Pyodide 把 Python 搬進瀏覽器，
`rma_engine.py` 與 `i18n.py` 直接在使用者的瀏覽器裡執行，**AIO 檔案不會上傳到任何伺服器**（除非你設定了下面的資料庫並按「存入資料庫」）。所以只要能放靜態檔案的地方都能架：Vercel、GitHub Pages、Netlify 都可以。

- 標題列的下拉選單：**中文／English**、縮放（90–125%）、字型（手寫風／正黑體／等寬）、主題（棕金／深藍／墨綠）、時區（時鐘顯示）。選擇都記在瀏覽器裡，下次開啟沿用。
- 語言切換與 **名詞說明** 立即生效，不必等瀏覽器版 Python 啟動（介面字典預先產生在 `ui_strings.js`）；資料載入後切換語言，表格、KPI、分析文字、匯出的 Excel／PPT 會重新以該語言產生（幾秒）。
- 欄名或 KPI 旁有 ⓘ 的，滑鼠停上去會顯示定義。
- 出貨分頁「放超過 7 天有 10 件以上的維修站」與「保固已過期的在途案」以紅字標示，和桌面版相同。

**部署到 Vercel（一次就好）**

1. 到 https://vercel.com 用 GitHub 帳號登入 → **Add New → Project** → 選 `sandyliu3056/RMA` → **Import**。
2. Framework Preset 選 **Other**，Build Command 留空，Output Directory 留空（根目錄就是網站），按 **Deploy**。
3. 完成後會給你 `https://rma-xxxx.vercel.app`，之後每次推到 GitHub 會自動更新。
4. 想限制只有自己能看：Project → Settings → **Deployment Protection** 開啟（需要 Vercel 帳號登入才能開）。

GitHub Pages 也一樣能用：同一份檔案已經由 `.github/workflows/static.yml` 發布到 https://sandyliu3056.github.io/RMA/ 。

**第一次開網頁**會下載瀏覽器版 Python 和 pandas 等套件（約 30 MB，之後瀏覽器會快取），啟動約 20–60 秒；載入 AIO 檔分析約 1 分鐘。手機也能開，但建議用電腦。
openpyxl、python-pptx 等純 Python 套件放在 `wheels/`，網頁自己載入，不連 PyPI。

**本機試跑**：在這個資料夾執行 `python -m http.server 8000`，開 http://localhost:8000 。

**改版時要記得的兩件事**

- 改了 `i18n.py`（字典、名詞定義）或 `web_glue.py` 的 `WEB_EN` 之後，執行 `python make_ui_strings.py` 重新產生 `ui_strings.js` 並一起提交（`python make_ui_strings.py --check` 可檢查是否過期）。
- 改了 `app.js`、`worker.js`、`ui_strings.js` 或 `.py` 之後，請一併改 `app.js` 開頭的 `V` 與 `index.html` 最後兩行的 `?v=`，使用者的瀏覽器才不會用舊快取。

**和桌面版的差別**

- 每次開網頁都要重新選 AIO 檔（檔案只在瀏覽器裡，關掉就沒了）。
- 「跨單位協調」的待辦存在那台電腦的瀏覽器裡；要帶到別台電腦，用「下載待辦」存成 JSON 再「還原待辦」（格式與桌面版的 `協調待辦.json` 相同）。
- Excel／PPT／圖都是按鈕下載。

另外還有一個 Streamlit 版 `web_app.py`（需要能跑 Python 的主機，例如 Streamlit Community Cloud：`streamlit run web_app.py`），功能相同但只有中文介面，給有伺服器的情況用。

## 資料庫（Supabase）：留存每次匯入，看多期趨勢

一份 AIO 匯出檔只有「目前未結案 ＋ 最近一個月結案」的案件，單檔最多看一個多月。把每次匯入存進 Supabase 之後，「從資料庫載入」就能選本季、最近 6 個月、全部歷史；同一個案件以最新一次匯出的狀態為準，當時未結案、卻沒再出現在最新匯出裡的案件視為已結案（結案日不明，維修還沒完成的不算 SLA），畫面會標出件數。

要讓這個規則成立，**請至少每 3～4 週存一次完整的 AIO 匯出檔**（每週更保險）：中間漏掉的結案視窗，裡面的案件會被當成「已結案但結案日不明」。分析期間最早只到最舊一次匯入的前一個月 1 日（更早結案的案件不在任何檔案裡），畫面會提示。重複維修（同序號）在資料庫模式只算分析期間內的案件。

設定一次即可（約十分鐘）：

1. 到 [supabase.com](https://supabase.com) 建立專案（免費方案即可），記下資料庫密碼。
2. 左側 **SQL Editor** → New query → 貼上 `supabase/schema.sql` 的全部內容 → Run。這會建立 `imports`（匯入紀錄）與 `case_snapshots`（案件快照）兩張表、列級安全規則，以及 `upsert_cases`、`get_cases` 兩個函式。
3. **Authentication → Sign In / Providers**：在 User Signups 關閉「Allow new users to sign up」與「Allow anonymous sign-ins」；再到 **Authentication → Users → Add user** 建立同事的 email 與密碼（也可以之後再加）。忘記密碼由管理員在同一頁重設；**Authentication → URL Configuration** 的 Site URL 填網站網址。
4. **Project Settings → Data API**（舊版叫 API）：複製 Project URL；**Project Settings → API Keys** 複製 anon public key（新版叫 publishable key，用法相同），填進 `config.js` 的 `supabaseUrl`、`supabaseKey`，推上 GitHub（Pages／Vercel 會自動重新部署）。這把 key 本來就是公開的，資料靠列級安全規則保護：沒登入的人什麼都讀不到。

之後的流程：「資料庫」分頁登入（config.js 填好後這個分頁才會出現）→ 在「資料來源」照常載入檔案 → 回到「資料庫」分頁按「把這份檔案存入資料庫」（兩萬件約一分鐘，分批上傳，進度在步驟面板；全部上傳完才算數，中途斷線的匯入會標成「未完成」、不會被讀取，刪掉重存即可）→ 下次直接在「資料庫」分頁選分析期間、按「從資料庫載入」，完成後自動跳到「資料來源」看摘要。「匯入紀錄」列出每次匯入的資料日期、案件數、未結案與缺料件數，旁邊的圖是歷次匯入的未結案件數；同一個資料日期再存一次會先問要不要覆蓋（新檔上傳完成後才換掉舊的）；刪除某一次匯入只會刪掉那次的案件版本，更早匯入的版本不受影響。

容量與方案：每次匯入約兩萬列、資料庫裡約 30～40 MB；免費方案的 500 MB 大約可放一年的月匯入，不夠時升級方案或刪掉最舊的匯入。每次「從資料庫載入」會下載該期間全部案件（約每萬件 15 MB），免費方案每月 5 GB 流量夠一個小團隊用。注意：**免費方案的專案一週沒有任何請求就會被暫停**，要到 Supabase 後台按 Restore 才能再用；團隊共用建議用付費方案。以後若更新 `supabase/schema.sql`，再到 SQL Editor 重跑一次即可（內容可以重複執行）。

## 資料規則

- 讀取工作表 `AllInOneData`（沒有時取第一張），自動找 `CaseID` 所在列當標題，略過中文說明列。
- 分析期間預設為資料最後建案日的前一個月 1 日起（9/21 的檔案 → 8/1 起）；可在畫面或 `--start` 指定。
- 「資料日期」＝最後建案日，停留天數與保固到期都以此為基準。
- 完整週：週一到週日都在期間內、至少 6 天有案件、週量不低於中位數的七成；週趨勢與需求預估只用完整週。
- 狀態分類：25 個系統狀態歸為 維修中／待料／待客戶／待收壞件／待出貨／已結案（對照在 `STATUS_MAP`）。
- TAT 採 `TATInNetworkDays`（收件至維修完成，工作天）；SLA 門檻 5 個工作天，只算 Status = Closed。
- 缺料＝Status = Awaiting Spares；Part In Transit、Allocated 等視為零件已配貨或在途，不算缺料。
- 零件去向只算 Status = Closed 的案件；WPB 極少，另列不計入合計。
- 零件明細由 `PartsRequested` 解析，狀態碼：C 已使用、U 未使用退回、D 零件 DOA、W WPB、R 已申請待供貨、I 運送中、A 已配貨、H 保留中。
- 國家名稱去掉方括號代碼；國家比較只列案件量前六名。
- 顯示規則：欄名以「率、比例、占比」等結尾的以百分比顯示；整張都是比例的表（占比、組成）全部以百分比顯示。中文模式會把「在途」「缺料」「待出貨」等換成白話（未結案、等零件、修好待寄回）；名詞定義都在 `i18n.py` 的 `GLOSSARY`。

## 七個模組

| 分頁 | 內容 | 資料來源 |
|---|---|---|
| 資料來源 | 選檔、指定起日、載入並分析、六個總覽 KPI | AIO |
| 需求規劃 | 完整週申請零件顆數（依國家或類型）、未來 N 週需求推估、Top 30 料號（申請量、未使用率、待供貨） | AIO、零件明細 |
| 庫存與缺料 | 缺料 KPI、待供貨料號清單、可調天數門檻的催料案件清單 | AIO、零件明細 |
| 訂單與交期 | 匯入訂單檔算準交率、平均交期、逾期與未交清單；提供範本（中英文欄名都接受） | 自行匯入（AIO 無採購資料） |
| 出貨與到貨 | 待出貨積壓（依據點）、零件運送中／已配貨（依國家）、保固即將到期的在途案，附兩張重點圖 | AIO、零件明細 |
| 報表與分析 | 11 項分析的重點、段落、結論、圖與表格；匯出 Excel／PPT／PNG | 引擎 |
| 跨單位協調 | 待辦追蹤（對象單位、議題、負責人、到期日、狀態），可由分析結論一鍵產生；存於 `協調待辦.json` | 本機 |

## 匯出 Excel（含圖表）

採購報表（三份）與庫存報告的「匯出 Excel」都會產生含原生 Excel 圖表的活頁簿：每段表格右邊一張以那張表為資料來源的圖（可在 Excel 直接編輯）。格式與網站相同：表頭深色底、合計列粗體、高於目標或去年平均紅字、減少綠字、目前期間藍底；金額 `$#,##0.00`、百分比 `0.00%`；圖表資料標籤與座標軸用 $M／$K，標題英文、沒有格線與外框，顏色 MP 藍、After MP 橘、CTE 綠、其他灰，類別圖由高到低。明細（PO detail、raw data）另放一張工作表並加篩選。

寫檔用 `xlsx_report.py`（xlsxwriter），由瀏覽器版 Python 執行；畫面把要匯出的內容組成 spec 交給它。瀏覽器版 Python 還沒準備好時會等它（第一次約 20–60 秒）；啟動失敗時改匯出只有表格的檔案（SheetJS）。

## 檔案格式

每個選檔的地方都接受 Excel（.xlsx／.xlsm／.xlsb／.xls）、CSV 與文字檔（.txt／.tsv）。文字檔自動判斷編碼與分隔符號，欄位可用雙引號包住；表頭不必在第一列（會用必要欄位找）。AAP Critical Report 這種「用 `|` 分隔、每列尾端補一串逗號」的 CSV 也能正確拆欄（內容裡的逗號不會被拆開）。庫存報告的主檔（Stock Holding by Ageing）是多張工作表的報表，只接受 Excel。

## 庫存報告分頁（月底 Stock Holding by Ageing）

和 RMA 分析無關的獨立分頁，不必等瀏覽器版 Python 啟動。程式在 `inventory.js`（畫面）與 `inv_worker.js`（用 SheetJS 讀檔、計算）。

- 檔案：auto mail 的 `AAP_Inventory_CSS_Inventory`（必填）、`PLS_Picklist`、`PLS_Stock`；主檔 `Stock Holding by Ageing`（選填，只讀「include … with TBG」工作表）；上個月的 `NS Exchange Rate in CSS`（選填）；`Monthly Update Format`（選填，讀「Latest 3 months」工作表）。主檔是上個月的就算本月比上月；是同一個月的就逐一核對各 NS 金額。
- 資料月份：CSS 檔同時有兩個月份時預設最新的月份；最新月份的筆數不到前一個月一半（只帶到月初幾天）時改用前一個月。
- TBG：CSS 沒有 TBG，選了 Monthly Update Format 就用同一個月那一列的 Grand Total（依年份分帳齡）與 Rate 併入各 NS、AAP 合計與本月比上月；倉別、倉性質、舊庫存料號不含 TBG。主檔的 TWN 視為 TBG。
- 匯率與當地幣：匯率＝CSS 當地幣 `Total_Std_Cost` ÷ `Total_Std_Cost_USD`，每個 NS 所有倉性質加總（與 Exchange Rate 檔相同，AKC、ABD 不列）；TBG 用 Monthly Update Format 的 Rate。表格列出去年底、上月、本月匯率與當地幣增減。匯率剛好是 1（USD 沒換算）或比上月變動超過 5% 會列在資料檢查。
- 更新 Exchange Rate 檔：選了上個月的檔案就能下載補上本月的新檔，原本的表格、格式與圖表都保留：Trend_Exchange Rate 填入本月欄（沒有預留欄就插一欄）並取消隱藏，Trend_Local 在最後一個月後插一欄，兩張表的「Latest Month」百分比與 MOM 改用本月，Raw Data_Currency 最左邊插入本月區塊，每張圖延伸到本月；檔名改成本月。CSS 沒有某個 NS 的本月資料時，那幾格留白並列在資料檢查。
- 規則：AAP 不含 AKC、ABD；只算 Good、FG、Defective；舊庫存＝服務起始年在「資料年份 − 5」（含）以前（2026 年 → 2021 年以前）；open picklist 另外排除 RO、Others，FOC 不計金額，SubType 與料號開頭（NB.／6M.）依 Mapping (3) 分類；PLS Stock 倉別依檔案內的 Mapping (3)，HUB DR 歸入 Central。
- 數字一律從明細（View）加總，不用檔案裡的樞紐（auto mail 附檔的樞紐快取常常是舊的）。
- 畫面（與採購報表相同的呈現：每段圖＋表、圖表英文、沒有外框與格線；表格金額 `$` 兩位小數、百分比兩位小數，KPI 與圖表用 $M／$K）：KPI、資料檢查、各 NS（可勾選 NS 看合計與占比，勾選會記住；圖中直線是年度目標與舊庫存目標，超過標紅）、庫齡分布、本月比上月、依倉別、依倉性質、舊庫存前 20 料號、Feili（Hold、Central、CTE、open picklist）；「匯出 Excel」下載全部表格（`$#,##0.00`、`0.00%`）。
- 本機測試若連不到 SheetJS 的 CDN，可在 `config.local.js` 設定 `xlsxUrl`。

## 採購報表分頁（AAP PO to ODM）

和 RMA 分析無關的獨立分頁，不必等瀏覽器版 Python 啟動。程式在 `po_report.js`（畫面、分類規則編輯）與 `po_worker.js`（讀檔、儲存、計算）。

- 匯入：一個選檔框，可多選或拖放，Excel／CSV／TXT 皆可；依欄位自動辨識三種檔案：Supplier PO 明細（HUB 向供應商下的 PO 明細：PAP PO Amount 主檔的 `Supplier PO order details` 工作表，或系統的 Supplier PO Detail Report；必要欄位 PONbr、PartNo、POOrderDate、Total PO Cost、SupplierName、SubType、POStatus）、AAP Critical Report（Part Number、Topmost PN、Project）、Customer Order Details（NS 向 HUB 下的訂單：Customer Code、Order Number、Part Number、Line Total）。
- 儲存：每次匯入存在這台電腦瀏覽器的 IndexedDB（資料庫 `rma_po_report`，不會上傳），下次開啟自動載入；「已匯入的資料」列出每次匯入（檔名、時間、資料期間、列數、新增／更新／相同筆數），可逐筆刪除或全部清除。
- 不重複：內容相同的檔案（SHA-256 相同）不會再匯入；PO 明細以 PO＋LineItem＋料號為鍵（沒有 LineItem 欄時用 PO＋料號＋日期＋數量＋金額），Customer Order 以訂單號＋料號為鍵，重複的列只算一次，以資料日期較新（同日期則較晚匯入）的為準；Critical Report 只保留最新一份。
- 分類規則（畫面上「分類規則」可新增、刪除、修改、調整順序，存在瀏覽器 localStorage；「恢復預設」回到與主檔相同的規則）：
  - 階段：依序判斷 PO 狀態、PO-Type（多個用、分隔）、倉別、單價（不限／為 0／不是 0），第一條符合的為準，比對不分大小寫。預設即主檔「公式」工作表的 IFS（CANCELLED → TnG＋HUBFOC → TnG＋HUBQuality → Special Support＋HUBCTE 算 CTE → TnG 系列算 CTE → FOC → Quality → MP 清單 → After MP 清單 → Special Support 依單價）。PO Graph 用到的階段名稱是 MP、After MP（Central 只算這兩種）與 CTE，其他名稱計入 Others。
  - Central 供應商：每行一家，依供應商名稱（預設 COMPAL ELECTRONICS INC.、QUANTA COMPUTER INC.、HUA QIN TELECOM HONG KONG LTD）。
  - MBO／LCM 料號開頭：預設 NB.／6M.。
- 計算與主檔 PO Graph 相同：金額＝Total PO Cost，依 POOrderDate 歸期；Others＝總額－Central－CTE。以 2026/11/9 的主檔驗算：2024 TTL 的四個 Central 欄與 11/1–11/8 整列都與主檔一致。
- 專案：料號在 Critical Report 的 Project；料號本身沒有時用 Topmost PN 的 Project。
- 週：週一到週日，切在月底；月初若是週六、週日併入下一週（例：11/1–11/8）。報告期間選單有最近 8 個完整週、各月、各季、各年。
- 畫面（每一段都有圖與表）：KPI、資料檢查、PO Graph 三張堆疊圖與重算表、期間的供應商（可勾選要看的供應商，每家都有占比，勾選會記住）、專案、PO-Type、前 15 大料號、Q_Project（報告期間選季就用那一季，否則用最近一個已結束的季；前 6 大專案的金額、占該季、累計占比、料號數）、與主檔 PO Graph 核對、Customer Order Details 摘要。
- 格式：表格金額 `$` 兩位小數、百分比兩位小數；KPI 與圖表用 $M／$K（兩位小數）。圖表文字一律英文、沒有外框與格線，顏色 MP 藍 (91,155,213)、After MP 橘 (237,125,49)、CTE 綠 (112,173,71)、其他灰，類別圖由高到低排序。
- 匯出 Excel：PO Graph、期間明細、Q_Project、主檔核對、Customer Orders、資料檢查，以及加上 Category、Central、MBO／LCM、Topmost PN、Project 的 PO 明細；金額格式 `$#,##0.00`、百分比 `0.00%`。

## 採購報表分頁：PO Raised Amount（NS 向 HUB 下單）

和 AAP PO to ODM 共用同一個匯入區，在分頁上方切換。依《PO Raised Amount》作業說明重做主檔的計算：

- 資料：Customer Order Details（PLS → Report → Common Reports → Customer order details；Excel／CSV／TXT）。匯入 Raised Amount 主檔時，讀 `raw data` 當明細，並讀 `by NS`、`by PO-Type`、`Flow chart` 工作表的各月數字當歷史；明細完整涵蓋的月份改用明細重算（有差異會列在資料檢查）。檔名有期間（例：`112326-112926`）時，報告期間多一個「匯入檔的期間」選項，預設選最新一份。
- NS 清單：只算清單內的 Customer Code（預設主檔 NS Codes 的 12 個），其他列排除並列在資料檢查。
- PO Type：依 Subject 判斷，規則同主檔 raw data Z 欄的 IFS（先比「等於」HUB DR、HUB Active，再依序比「包含」forecast、lt、BML…），可在「分類規則」新增、刪除、修改、排序；對不到的列列在資料檢查。
- 比較：去年月平均＝去年各月平均；今年月平均＝今年累計 ÷ 已過月數。選「月」時，各 NS、各 PO Type 高於去年月平均標紅，並列出金額最高的專案、Subject、訂單（by PO-Type 的 Remark）；週只看金額，不比較。
- Q_Project：最近一個已結束的季（或報告期間選的季）；專用料（料號只屬一個專案）＋共用料（屬多個專案，每個專案都計入）合計取前 6 名；各 NS 為專用料金額，標出每個專案最高的 NS。專案依 AAP Critical Report（沒有匯入時用明細本身的 Project 欄）。
- 以 2026/11 主檔驗算：11 月各 NS 金額、各 PO Type 金額、Difference Rate 與 Remark 都與主檔一致；2025 年各 NS 月平均與主檔 by NS 相同。
- 匯出 Excel：by NS、NS vs LY avg、by PO-Type、Orders、Q_Project、資料檢查，以及加上 PO Type、Project 的 raw data。

## 採購報表分頁：AIO Part Per Case

第三份報表，同樣在分頁上方切換。依《Part Per Case Report SOP》：

- 資料：PAP Report Center 的 AIO Part Per Case Report（`AIOPartPerCase_YYYYMM`），或任何含 CaseID、NumberOfUsedParts 的 AIO 匯出；NS 欄自動找（NS、ServiceEntity…，或值是 NS 代碼的欄），日期用 CloseDate（或 Year 欄）。檔案很大，匯入時就依 NS × 年月 × 保固 × ProposalStatus × 是否用料 加總，只存加總；新的匯入取代舊匯入裡相同年月的資料。含 `Summary` 工作表時讀各 NS 各年的數字當歷史。
- 計算：Total Part Used＝NumberOfUsedParts 加總；Total Case Closed（Incident）＝Case 數；Case Require Part 只算 NumberOfUsedParts 不是 0 的 Case；Part Per Case＝兩者相除。只算 WarrantyClassification＝In Warranty，可在「分類規則」改，或排除特定 ProposalStatus。NS 清單與 PO Raised Amount 相同。
- M/去年 AVG＝今年 Total Case Closed 的月平均 ÷ 去年月平均 − 1（與主檔 Summary 的 I 欄相同）。
- 判斷：連續兩年上升、今年突然上升超過 10%、連續兩年下降，依 SOP 的判斷原則註記；過半 NS 同時上升時提示檢查共同因素。
- 以 2025/10 主檔截圖的數字驗算：ACA、ACS、AJC 的 2025 列（Part Per Case 與 M/2024 AVG ＋1.1%、−4.5%、−37.9%）一致。
- 匯出 Excel：Summary（與主檔同欄位）、今年 vs 去年、全部 NS 各年、今年各月、資料檢查。

## 訂單檔格式

欄位：訂單號、料號、供應商、數量、下單日、承諾交期、實際到貨日（未到貨留空）、目的國（選填）。以「產生訂單範本」取得樣板；英文欄名（PO Number、Part No.…）也可以。

## 常見問題

- 找不到標題列：確認匯出檔第一欄有 `CaseID`。
- 圖上中文變方塊：系統需有中文字型（Windows 的微軟正黑體即可）；網頁版已內附字型。
- 數字與人工樞紐略有差異：多半是期間起日或 Closed／Rejected 是否併入的差別，依上面的資料規則對齊即可。
- 網頁版切換語言後要等幾秒：分析文字依語言重新產生，不必重新選檔。
