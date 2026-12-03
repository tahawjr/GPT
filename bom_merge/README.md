# BOM 資料整併報表 (MDT_BC4 SD1)

把多個機種 BOM 整併成一份報表，呈現 email 中要求的資料條件：

| # | 欄位 | 來源 |
|---|------|------|
| 1 | LT (周) | BOM（BOM 內為**天數**，程式自動 ÷7 換算為周） |
| 2 | MOQ (pcs) | BOM |
| 3 | Cost M1, M2, M3… 或 S1~S4 | `--cost` 成本資料檔 |
| 4 | Unit Price (客戶報價) | BOM |
| 5 | QTY (= Usage) | BOM，每個機種一欄；同一 BOM 內重複料號會加總 |
| 6 | Vendor code | `--master` 物料主檔 |
| 7 | Stock (在庫良品庫存) | `--master` 物料主檔 |
| 8 | Status (EOL / Uncertain / MP) | `--master` 物料主檔 |
| 9 | Whereused (LLC7813, LLC7816, LLC7817, LLC7818) | 由各 BOM 自動判斷 |

> BOM 裡沒有成本歷史、Vendor code、庫存與 Status，需由 ERP 匯出後提供（格式見下方）。
> 沒提供時，報表仍會產生，相關欄位留空。

## 安裝

```bash
pip install -r requirements.txt
```

## 同料號不同成本報告 (Mail 需求)

依 email 欄位（P/N、description、LT、MOQ、Cost M1…、Unit Price、QTY、Vendor code、Stock、Status、Whereused）
輸出，**只列出同一料號有多個不同成本的料號**，依「價差影響」由大到小排序：

- **BOM 間**：同料號在不同 BOM 的單價不同
- **期別間**：成本資料中同料號在 M1 / M2 / M3（或 S1~S4）的成本不同
- **價差影響 (USD/台)** = Σ 各機種 QTY × (該機種單價 − 最低單價)，即統一採最低價時每台可降低的成本

| 工作表 | 內容 |
|--------|------|
| 報告摘要 | 統計、各機種影響（統一最低價可降多少）、前 10 大料號、**Mail 回覆草稿** |
| 同料號不同成本 | Mail 格式欄位 + 差異分析 + 各 BOM 單價並列（綠 = 最低、紅 = 最高） |
| 成本明細 | 每個料號 × 每個來源（機種 / 期別）一列，方便篩選與追查 |

命令列執行時會與整併報表一起產出（`--cost-report 檔名` 可指定檔名）；
儀表板的「同料號不同成本」分頁可看圖表、篩選並下載同一份報告。

## 視覺化儀表板 (建議)

```bash
streamlit run app.py
```

Windows 可直接雙擊 `start_app.bat`（第一次會自動安裝套件）。瀏覽器會開啟 `http://localhost:8501`，
資料只在本機處理，不會上傳到外部。

1. 左側拖曳**任意數量**的 BOM（或選「本機資料夾」指定 BOM 資料夾，新 BOM 丟進去重新整理即可）
2. （選用）上傳成本資料、物料主檔
3. 「要比較的機種」可勾選要納入分析的機種

| 分頁 | 內容 |
|------|------|
| 同料號不同成本 | 價差影響前 15 大料號、各 BOM 單價落點、各機種可降成本、Mail 格式清單與報告下載 |
| 總覽 | 各機種 BOM 成本（依物料大類堆疊）、料號被幾個機種共用、類別成本明細 |
| 共用性 | 機種 × 機種共用料熱圖（數量 / 相似度）、Where-used 矩陣、各機種獨有料 |
| 機種比較 | 任選兩機種：成本差多少、差在哪個大類、逐料號差異（僅 A / 僅 B / 用量不同 / 價格不同） |
| 料號查詢 | 搜尋料號或描述，看該料在各機種的用量、價格、LT、MOQ、Status、庫存與成本趨勢 |
| 交期與風險 | 交期分布、長交期料佔 BOM 成本比例、EOL / Uncertain 料（需物料主檔） |
| 差異與缺漏 | 各 BOM 不一致（含 Unit Price 差距最大的料號）、資料缺漏統計 |
| 資料表與下載 | 可篩選的整併總表；下載 Excel 整併報表、成本 / 物料主檔範本 |

- 同機種多個版本（例如 `LLC7813 ... v2.xlsx`）會自動命名為 `LLC7813 (v2)`，各自獨立一欄
- 無法讀取的檔案會在左側顯示並略過，不影響其他 BOM
- 物料大類（IC、被動元件、主動/連接元件、PCB、機構件、包材/標籤、製程耗材）的判斷規則在
  `bom_merge.py` 的 `GROUP_RULES`，可自行增修關鍵字

## 命令列 (批次產出 Excel)

1. 把 BOM 檔（`.xlsx` / `.xls`）放到 `BOM` 資料夾。
2. （選用）先產生預填好料號的空白範本，交給 ERP / 採購填寫：

```bash
python bom_merge.py BOM --make-templates 範本
```

會產生 `範本/成本資料_範本.xlsx`、`範本/物料主檔_範本.xlsx`（Status 欄有 EOL / Uncertain / MP 下拉選單）。

3. 產生報表：

```bash
python bom_merge.py BOM -o BOM整併報表.xlsx --cost 成本資料.xlsx --master 物料主檔.xlsx
```

成本以季呈現時加 `--period S`；BOM 的 LT 已是周時加 `--lt-unit week`。
Windows 使用者也可直接雙擊 `run.bat`（會自動使用同目錄下的 `成本資料.xlsx`、`物料主檔.xlsx`，若存在）。

## 輸入格式

程式依**表頭名稱**辨識欄位（不依欄位順序），可接受各 BOM 不同的寫法，例如
`P/N` / `MiTAC PN`、`LT` / `L/T`、`Unit Price` / `Unit Price USD` / `Unit Ptice`、`AMT` / `Amount USD`。
機種名稱取自檔名中的 `LLCxxxx`。

**成本資料**（擇一）：

- 寬表：`P/N | M1 | M2 | M3 …`（或 `S1 … S4`、`2026-01` 等；P/N 與 Description 以外的欄位都視為期別）
- 長表：`P/N | Period | Cost`（Period 可為文字或日期；日期會轉成 `2026-M01` 或 `2026-S1`，同期多筆取平均）

**物料主檔**：`P/N | Vendor code | Stock | Status`（可額外加 `LT`、`MOQ` 欄，會覆蓋 BOM 的值）

## 輸出報表的工作表

| 工作表 | 內容 |
|--------|------|
| 彙整報表 | 一個料號一列，含上述 9 項條件及各機種 QTY |
| 明細 | 每個機種、每個料號一列（與 email 範例格式相同），含 AMT |
| 差異檢查 | 同料號在不同 BOM 的 LT / MOQ / Unit Price 不一致者 |
| 資料缺漏 | LT、MOQ、價格、Vendor code、Stock、Status 空白或異常的料號 |
| BOM摘要 | 各 BOM 料號數、表頭總成本與明細 AMT 合計的核對 |
| 說明 | 欄位定義、顏色標示、取值規則 |

**不一致時的取值規則**：取出現最多次的值，同票時取較大值（較保守）；0 視為未填。
這些儲存格在「彙整報表」中標黃底，並附註解列出各機種的值。

## Windows 安裝檔 (給使用單位, 免安裝 Python)

每次推送 `bom_merge/` 的變更, GitHub Actions (`.github/workflows/build-exe.yml`) 會在 Windows 上自動:

1. 用 PyInstaller 打包 (`bom_app.spec`, 進入點 `run_app.py`), 執行 `--selftest`
   (以假 BOM 跑完儀表板所有分頁與兩份報表) 及啟動測試
2. 用 Inno Setup (`installer.iss`) 產生安裝檔 `BOM_Analyzer_Setup_<版本>.exe`
3. 測試安裝檔: 靜默安裝 → 從安裝位置執行 selftest → 解除安裝
4. 產出原始碼 `BOM_Analyzer_source_<版本>.zip`

兩個檔案在 Actions 頁面 → 該次執行 → Artifacts `BOM_Analyzer_release` 下載 (保留 30 天)。
版本號取自 `app.py` 的 `APP_VERSION`, 發新版時請一併修改。

安裝檔特性:
- 不需系統管理員權限 (安裝到 `%LOCALAPPDATA%\Programs\BOM整併分析`)
- 開始功能表: 程式、使用說明、BOM 資料夾、解除安裝; 可選桌面捷徑
- BOM 預設資料夾為 `文件\BOM整併分析\BOM`; 解除安裝不會刪除使用者的 BOM 與報表
- 程式只接受本機連線 (`localhost`), 資料不會外流到網路或同網段其他電腦

本機自行打包 (Windows, 需安裝 [Inno Setup 6](https://jrsoftware.org/isinfo.php)):

```bash
pip install -r requirements.txt pyinstaller
pyinstaller --noconfirm bom_app.spec
"C:\Program Files (x86)\Inno Setup 6\ISCC.exe" installer.iss
```
