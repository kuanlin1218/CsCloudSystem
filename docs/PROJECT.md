# 詮栩 CNC 雲端系統－系統架構及功能說明

> 本文件供協作開發的 AI 與維護者快速掌握系統架構、檔案職責、安全機制與核心模組，無須重新掃描整個專案。

---

## 一、專案定位與執行模式

本專案為單人使用的 CNC 雲端管理系統，整合「加工管理系統」、「庫存管理系統」與「資料備份／還原／操作紀錄」。依環境設定與登入狀態區分為四種執行模式（邏輯位於 `src/lib/supabase.ts` 與 `src/App.tsx`）：

1. **雲端正式模式（管理員）**：設定 `VITE_SUPABASE_URL` 與 `VITE_SUPABASE_ANON_KEY` 並登入指定管理員帳號，具備完整讀寫、盤點、匯出與還原權限。
2. **訪客唯讀模式**：免登入即可開啟，僅可讀取 `products`、`stock_movements`、`production_records`、`production_options` 四張業務資料表；所有新增、修改、刪除、盤點、匯出與還原皆停用。
3. **本機示範模式（`isDemoMode`）**：未設定有效 Supabase 環境變數時自動啟用，資料儲存於瀏覽器 `localStorage`。
4. **測試模式（`isTestMode`）**：可由系統側邊導覽列切換，使用 `sessionStorage` 儲存目前分頁獨立測試資料，並停用 Supabase 連線與即時同步，離開分頁不影響雲端資料。

---

## 二、技術堆疊

- **前端框架**：React 18（`18.3.1`）、TypeScript、Vite 6（`base: './'` 相對路徑建置）
- **圖示與掃碼／匯出套件**：
  - `lucide-react`：全站 UI 圖示
  - `@zxing/browser`、`@zxing/library`、`zxing-wasm`：手機相機一維／二維條碼解碼
  - `qrcode`：刀具條碼 QR Code 預覽與手機登入 QR Code 產生
  - `exceljs`、`xlsx`（SheetJS）：Excel 活頁簿匯出、標籤產生與完整備份解析
- **後端與資料庫**：Supabase（PostgreSQL、Auth、Passkey、RLS、RPC、Realtime、Edge Functions）
- **部署**：GitHub Actions（`.github/workflows/deploy.yml`）自動建置並部署至 GitHub Pages

---

## 三、專案目錄與核心檔案職責

| 檔案／目錄 | 職責說明 |
|---|---|
| `index.html` | HTML 入口、PWA 設定檔連結、Google Fonts（Noto Sans TC、Roboto Mono、JetBrains Mono） |
| `src/main.tsx` | React 掛載入口；包含全站 `number` 輸入框滾輪防誤觸處理 |
| `src/App.tsx` | 全站頁面導覽（Hash 路由）、狀態管理、Realtime 訂閱與大部分 UI 元件，可依下節元件名稱定位 |
| `src/PhoneLogin.tsx` | 手機掃碼登入電腦流程（`PhoneLoginPanel`、`PhoneLoginScanner`） |
| `src/types.ts` | 全站共用型別定義（`Page`、`Product`、`Movement`、`ProductionRecord`、`ProductionOption`、`ToolChangeRecord`、`OperationLogEntry` 等） |
| `src/styles.css` | 全站唯一樣式檔，依「裝置 → 系統 → 畫面 → 元件」分區，以繁體中文註解對應畫面位置 |
| `src/lib/supabase.ts` | Supabase Client 建立、示範／測試模式判斷與 `sessionStorage` 登入階段保存 |
| `src/lib/auth.ts` | 單一管理員常數（`OWNER_USER_ID`、`OWNER_USERNAME`、`OWNER_EMAIL`）、Passkey 登入／註冊、密碼重驗 |
| `src/lib/repository.ts` | 雲端與本機資料讀寫層（刀具、出入庫、盤點、加工紀錄、派工、訂單／機台管理、換刀、操作紀錄） |
| `src/lib/format.ts` | 日期、數字、品名自動組合等共用格式化函式 |
| `src/lib/barcode.ts` | 內部 13 位條碼產生與條碼規格工具 |
| `src/lib/scanQr.ts` | 條碼／QR Code 掃描輔助工具 |
| `src/lib/taiwanHolidays.ts` | 台灣國定假日與補假資料（目前包含 2026、2027 年） |
| `src/lib/toolChanges.ts` | 換刀快速／批次輸入解析與欄位驗證 |
| `src/lib/exportProductionXlsx.ts` | 加工數量查詢與匯出頁之 `.xlsx` 活頁簿產生 |
| `src/lib/adminData.ts` | 完整資料匯出／檢核／覆蓋還原流程控制 |
| `src/lib/adminDataWorkbook.ts` | 完整備份 Excel 多工作表產生與解析（含 QR Code 標籤工作表） |
| `scripts/check-css.mjs` | `npm run css:check` 檢查腳本（驗證單一 CSS、裝置斷點、`:root` 字型與庫存三表獨立欄位規則） |
| `supabase/*.sql` | 資料庫 Schema、單一使用者安全升級、訪客唯讀及各項功能擴充 SQL 腳本 |
| `supabase/functions/phone-qr-login/index.ts` | 手機掃碼登入電腦的 Supabase Edge Function |
| `public/` | 公司 Logo、PWA Manifest、網站與桌面圖示、XB-6208-RB iOS 鍵盤切換 QR Code |

---

## 四、頁面架構與資料流

### 1. 導覽分頁（`Page` 型別）

- **系統首頁**：`home`、操作紀錄 `operation-log`（管理員專屬）
- **加工管理系統**（側邊欄入口）：
  - `production-entry`：加工總覽（點標題可切換全寬唯讀加工看板）與加工登記／派工
  - `production-query`：加工數量查詢與單筆編輯／刪除
  - `production-tool-changes`：換刀紀錄（刀具配置、快速／批次／單筆登記、歷史查詢匯出、壽命分析；訪客停用）
  - `production-forecast`：訂單完工預估（含同產品歷史訂單參考與電腦版 Excel 同步）
  - `production-settings`：基礎資料設定（訂單管理拖曳排序與鎖定、機台基本資料與保養維修紀錄；訪客停用）
  - `production-delete`：資料匯出與永久刪除（訪客停用）
- **庫存管理系統**（側邊欄入口）：
  - `dashboard`：庫存總覽與近 14 天出入庫圖表
  - `movements`：出入庫登記、歷史搜尋與安全刪除
  - `stocktake`：庫存盤點、批次待儲存差異確認與單件歷史查看（訪客停用）
  - `products`：刀具資料管理、新增／編輯／複製、價格歷史與條碼／QR Code 產生
  - `scanner` / `scanner-settings`：條碼掃描（相機／藍牙掃描槍）與 XB-6208-RB 設定碼

### 2. 資料載入與即時同步

- 首頁不預先讀取加工與庫存資料；進入特定頁面後由 `usePageRows` 依 `needsProducts`、`needsMovements`、`needsProductionRecords`、`isProduction` 條件按需載入。
- 雲端模式下，`AuthenticatedApp` 透過 Supabase Realtime 訂閱 `products`、`stock_movements`、`production_records`、`production_options`，並在瀏覽器分頁切回可見（`visibilitychange`）時自動重新抓取目前頁面資料。
- 刀具、出入庫及加工紀錄按 ID 分批讀取。刀具與出入庫讀到空批次才算完成，可相容低於請求筆數的 API 回傳上限。刷新失敗保留上次成功資料並提供重試。
- 換刀會讀刀具清單供刀片、刀柄規格選擇，也以加工紀錄估計壽命對應工時。盤點只在開啟單件歷史時另讀該刀具的出入庫與操作紀錄。

### 3. 功能定位

| 要修改的畫面 | 優先搜尋的元件、函式或選擇器 |
|---|---|
| 加工總覽、唯讀看板、機台圖卡 | `ProductionEntryPage`、`summarizeMachineDailyReports`、`summarizeMachineProductionAverages`、`.production-entry-latest`、`.production-machine-daily-row` |
| 派工、登記、查詢編輯 | `ProductionMachineSetup`、`ProductionMachineReport`、`ProductionQueryPage`、`ProductionRecordEditor`、`saveMachineDispatch` |
| 訂單管理、機台保養 | `ProductionOptionModal`、`MachineProfileModal`、`MachineServiceModal` |
| 訂單完工預估 | `ProductionForecastPage`、`OrderForecastPanel`、`forecastDailyCapacity`、`src/lib/taiwanHolidays.ts` |
| 換刀登記、配置、壽命 | `ToolChangesPage`、`ToolChangeEntry`、`ToolLifeAnalysis`、`src/lib/toolChanges.ts` |
| 出入庫、盤點、刀具資料 | `MovementsPage`／`.movement-table`、`StocktakePage`／`.stocktake-table`、`ProductsPage`／`.product-table`、`StockModal` |
| 刀具條碼、掃描與綁定 | `BarcodeScanner`、`ScannerSettings`、`SearchField`、`ProductModal` |
| 完整備份、還原、操作紀錄 | `AdminDataModal`、`OperationLogPage`、`src/lib/adminData.ts`、`src/lib/adminDataWorkbook.ts` |

---

## 五、安全、權限與資料庫設計原則

1. **登入與工作階段**：
   - 管理員綁定 `src/lib/auth.ts` 的 `OWNER_USER_ID` 與 `OWNER_EMAIL`。此份本機程式的 `OWNER_USERNAME` 為 `admin`。密碼重設前必須核對輸入的 Email。
   - 支援帳號密碼（至少 6 位數字）、WebAuthn 通行密鑰（Face ID）、手機掃碼登入電腦與 Email 驗證後重設密碼。
   - 登入工作階段固定存於 `sessionStorage`，重整頁面維持登入，關閉分頁或瀏覽器後須重新登入。
2. **資料庫 RLS 與安全 RPC**：
   - 建立期初庫存、出入庫、差異盤點與出入庫歷史刪除由 PostgreSQL RPC 處理；出入庫與盤點使用 `request_key` 防止重複送出。一般加工紀錄的新增與編輯可透過受 RLS 保護的資料表操作，完工及取消完工使用專用 RPC。
   - 雲端刪除及完整 Excel 備份／覆蓋還原需再次驗證管理員密碼。訪客端隱藏或停用的操作仍受後端權限限制。
   - 已啟用單一帳號安全模式的資料庫，**嚴禁重新執行舊版 `supabase/schema.sql` 或 `supabase/admin_data.sql`**，以免覆蓋現行安全政策。

### 主要資料表與依賴

| 資料表 | 用途與關聯 | 對應 SQL |
|---|---|---|
| `products`、`stock_movements` | 刀具主檔與以 `product_id` 關聯的庫存流水。出入庫歷史供庫存總覽、刀具價格及盤點歷史使用 | [基礎結構](../supabase/schema.sql)、[單一管理員](../supabase/secure_single_user.sql)、[條碼欄位](../supabase/enable-product-barcodes.sql) |
| `production_options`、`production_records` | 前者保存訂單、機台、訂單數量／交期／完工與派工；後者記加工日期、機台、訂單、成品／半成品、數量與工時。總覽、查詢、完工預估、換刀壽命分析共用加工紀錄 | [訂單](../supabase/enable-production-orders.sql)、[加工類型](../supabase/enable-production-stages.sql)、[完工編輯](../supabase/enable-production-edit-completion.sql)、[加班欄位](../supabase/enable-production-overtime.sql)、[派工](../supabase/enable-machine-dispatch-sync.sql) |
| `machine_profiles`、`machine_service_records` | 依機台選項關聯基本資料及保養維修史 | [機台管理](../supabase/enable-machine-management.sql) |
| `tool_change_products`、`tool_positions`、`tool_change_records` | 換刀獨立產品選項、依產品／機台／刀號設定的配置，以及換刀歷史 | [換刀紀錄](../supabase/enable-tool-changes.sql)、[換刀產品](../supabase/enable-tool-change-products.sql) |
| `forecast_excel_orders` | 以管理員和完整訂單編號儲存預估用 Excel 樣本，與正式加工紀錄及完整備份資料分開。移除後留空資料標記，防止舊本機副本帶回 | [預估 Excel 同步](../supabase/enable-forecast-excel-sync.sql) |
| `operation_log`、`phone_qr_login_requests` | 前者供操作時間軸及庫存歷史查詢。後者保存掃碼登入的短期請求，經專用 Edge Function 處理 | [操作紀錄](../supabase/enable-operation-log.sql)、[登入登出紀錄](../supabase/enable-operation-log-auth.sql)、[手機 QR 登入](../supabase/enable-phone-qr-login.sql) |

訪客唯讀授權見 [enable-guest-readonly.sql](../supabase/enable-guest-readonly.sql)。上表反映本機原始碼中的資料設計。各 SQL 的前置條件與適用環境見 [系統操作手冊.md](系統操作手冊.md)，已確認的遠端狀態見 [PROGRESS.md](PROGRESS.md)。

---

## 六、CSS 與響應式設計架構

- **加工總覽資料卡**：機台資料卡、綜合資訊卡及唯讀看板使用 `--ocean-data-card`（12/22 查核實際 CSS 為 `#232323`，12/21 歷史紀錄為 `#2B4353`）與 `--ocean-data-card-hover`（`#34566B`）管理較深色的表面，局部欄位採較亮色以保持可讀性；不影響加工登記等淺色表單。本次庫存改版保留實際加工配色，未恢復歷史色碼。
- **單一檔案**：全站只使用 `src/styles.css`，禁止拆檔或在檔尾隨意追加覆蓋規則。
- **兩種裝置斷點**：僅允許 `@media (min-width: 621px)`（電腦版）與 `@media (max-width: 620px)`（手機版），嚴禁新增平板專用斷點。
- **字型集中管理**：一般文字 `--font-family-site`、等寬數字 `--font-family-monospace` 與斜線 0 `--font-feature-slashed-zero` 集中於 `:root`。
- **色彩集中管理**：`src/styles.css` 最上方 `:root` 保留原共同配色，並依十三個功能區新增 `--color-*` 功能色，名稱包含元件、用途及適用裝置，繁體中文註解標明畫面位置。下方固定 HEX、RGB／RGBA、透明色與漸層色階改以 `var(...)` 引用，維持原本的色值。`currentColor`、`color-mix()`、壽命分析動態色相及既有區域變數保留原行為；動態色相的預設值、飽和度、亮度集中於上方。
- **庫存三表獨立控制**：`.movement-table`、`.stocktake-table`、`.product-table` 分開維護每欄 `th:nth-child(...)` 與 `td:nth-child(...)` 的欄寬、字級、顏色、粗細與對齊，並由 `npm run css:check` 自動驗證。
- **加工管理深海藍主題（2026-12-21）**：在 CSS 根層集中 `--color-dark`、`--color-primary`、`--color-accent`、`--color-light` 及 `--ocean-*` 衍生色；加工專屬功能色改為引用這些變數，利用 `:root:has(.app-shell > .production-sidebar)` 切換加工系統的共用色及原生表單 `--control-color-scheme`。現行頁面背景 `--ocean-page` 為深墨海藍 `#22343F`，卡片／表單 `--ocean-surface` 為冷白 `#F4F8FB`，深色占比高於初版主題。登入、首頁自 12/23 使用獨立石板藍灰主題，庫存同日改為柔霧綠淺色主題。既有 React、資料流程、路由、雙裝置斷點不變。
- **庫存管理柔霧綠淺色主題（2026-12-23，取代 12/22 深色背景）**：沿用 `App.tsx` 既有 `inventory-shell`，在樣式檔頂部以 `:root:has(.app-shell.inventory-shell)` 集中 `--kelp-*` 核心／衍生色與各功能色。側欄與手機標題列 `#123B36`、主按鈕 `#3E8E7E`、頁面 `#A9CDB8`、卡片／表格／彈窗 `#C5DCCD`、內嵌表單 `#E4EEEA`、主要文字 `#18372F`。系統名稱旁識別圖示及編號保留原金黃 `#FCC00A`，編號不描邊，各表的編號色仍獨立；一般圖示不統一染金，掃描條碼按鈕圖示保留原青綠 `#71B59B`。獨立管理共用導覽、表單、彈窗、庫存三表、圖表、掃描和掃描槍設定，維持入庫、出庫、警告等語意色、淺色原生表單及黑白 QR Code；加工及首頁／登入分別使用各自獨立色彩。只修改 CSS，所有版面、欄寬、字級、掃描、權限及資料流程不變。

- **系統首頁與登入石板藍灰主題（2026-12-23）**：在 `src/styles.css` 最上方集中 `--slate-*` 色彩，沿用 `.portal-shell`、`.auth-screen` 及安全登入載入畫面判定主題；掃碼全頁局部套用，避免覆蓋加工及庫存。主要頁面 `#2C3E50`、主視覺／內嵌表單 `#34495E`、主要入口／所有登入方式按鈕及深底主要文字 `#ECF0F1`、返回按鈕與輔助文字 `#BDC3C7`，按鈕內文字及圖示使用深石板藍灰。保留原 Logo、功能、權限、版面、斷點、黑白 QR Code 與語意提示；操作紀錄及全站 PWA 系統外框保持原設定。

## 七、已確認的操作與計算方式

### 加工總覽、訂單與派工

- 一般加工總覽以機台圖卡進入加工設定或報工，點「加工總覽」標題切換唯讀看板。看板圖卡只顯示資料與進度，高度不足時保留垂直捲動。電腦圖卡跨列等高，手機依內容排列。手機加工登記及查詢編輯用獨立表單，電腦用彈窗。
- 依機台與日期帶入所選訂單的已登記資料。同一機台同日可報不同訂單，對同一機台、日期、訂單的既有資料使用編輯流程。完工日期沿用加工日期，取消完工須儲存後才清除。
- 派工及「目前無派工」可跨裝置保存，並納入完整備份。加工設定與加工查詢的產品選單隱藏鎖定的訂單，機台圖卡仍可顯示既有歷史與「已鎖定」標記。移除選項與永久刪除歷史是不同操作。
- 「綜合資訊」在總覽、看板共用，依最近加工日列各產品及加工類型合計、同日有報工的在用機台稼動率排名。並列依畫面顯示百分比判定，超過 100% 保留數字，進度條填滿。
- 機台當日稼動率為同日報工總分鐘除以排定分鐘。以 08:00 起班且不扣午休，依當天最晚加班時段採 540、600、660 或 720 分鐘。電腦版另列實際／排定工時、最近最多五個有報工日期的整數平均日產量及總報工秒數除以總顆數，總顆數為零時單顆秒數顯示「—」。手機版保留本機累計下方的稼動率。

### 訂單完工預估

- 「全部歷史資料」或「指定歷史日期區間」、「加班條件」及勾選的參考訂單只影響產能樣本。剩餘量按目前訂單與所選加工類型的全部實績計算，最低顯示零。預計機台數接受正整數，優先取同機台數的日產量，缺樣本時按平均單台產量換算。
- 產能、排程及達交以週一至週五扣除台灣國定假日與補假計算。同產品歷史訂單仍呈現休假日實績。指定日期時，結束日預設台灣今天，開始日取今天以前最多五個有加工紀錄的工作日，依目前選擇的訂單、加工類型及參考訂單決定。
- 選填「上工日期」僅改變完工排程與交期可用工作日的起算點，指定當日若為工作日則計入，否則順延；留空或清除時從台灣明天起算。依訂單及加工類型沿用既有本機草稿保存，舊草稿預設空白。
- 電腦並排顯示條件與結果，手機依序排列。「計算依據」與「同產品歷史訂單」預設收合。Excel 參考訂單的匯入與移除在電腦操作，雲端管理員可在不同裝置勾選已同步的資料。保留交期與達交評估，已取消的手填預估加班工時欄與三種排程比較依 [AGENTS.md](../AGENTS.md) 維護。

### 換刀、盤點與掃碼

- 換刀依產品、機台、刀號帶入刀片與刀柄規格。保留快速輸入、批次填入、單筆輸入及待儲存清單。必填驗證通過才可入列，原因「其他」須填說明。壽命分析可用同產品與同機台的實績估計加工時間。換刀拍照辨識與 iPhone 捷徑回填已撤除，手機掃碼登入仍有獨立入口。
- 盤點實際數量預設空白，零庫存須輸入 `0`。確認差異後保留原單價並寫入調整紀錄。批次更新失敗時保留失敗和未送出的草稿，已成功的品項清除草稿。掃碼結果開啟盤點後，取消差異確認會保留輸入，關閉或完成表單回到同一掃描結果。
- 刀具購入更正由 `PriceHistoryModal` → `updateInboundMovement` → `correct_inbound_movement` RPC 處理（[SQL](../supabase/enable-inbound-movement-edit.sql)）。鎖定刀具、驗證管理員及原始數量／單價，數量更正依日期、建立時間與 ID 重算流水餘額；保留既有盤點差額與其他紀錄，拒絕負庫存和主檔流水不一致。更正目前採購日期對應最後購入價才更新主檔單價。沿用現有操作紀錄、備份欄位及測試模式儲存。
- 三個庫存搜尋頁可用空格組合關鍵字，品名搜尋相容省略半形連字號。連續掃碼自動清空輸入文字時保留上一筆結果，手動按 X 清除搜尋後應能維持清空。期初庫存的新舊備註需相容，顯示日期時間使用台灣時區。
