---
name: gsheet-format-fix
description: Use when a Google Sheets file looks correct in the cloud but breaks when downloaded as .xlsx — text not wrapping, notes showing only their first line, cells cut off mid-character, hundreds of blank print pages. Takes a Google Sheets URL (or a local .xlsx) and produces a repaired workbook plus an evidence-based before/after verification. Requires Windows with Microsoft Excel installed — it refuses to run elsewhere rather than emit an untrustworthy file. Triggers on 跑版、沒有換行、文字被切掉、下載的 excel 格式壞掉、google sheet 下載跑版、xlsx 排版修正、格式修正. Do not use for editing spreadsheet values, formulas, or building new spreadsheets.
---

# Google Sheets → xlsx 版面修正

## 根因（先讀這段，決定要修什麼）

Google Sheets 匯出 xlsx 時，把儲存格的「自動換行」寫成 **關閉**（`wrapStrategy: OVERFLOW_CELL` → `wrap_text=False`）。

- **Google Sheets**：儲存格裡有換行字元 `\n` 就一定斷行，而且列高自動長高。
- **Excel**：`wrap_text=False` 時**完全忽略** `\n`，把多行接成一長行，超出欄寬就被切掉。

於是雲端看起來完全正常的檔案，下載後在 Excel 會大量掉字。**這不是人為排版失誤，是格式轉換的系統性缺陷 — 同一份檔重下載一次會 100% 重現。**

四種表現型（`detect.py` 的分類代號）：

| 代號 | 情況 | 修法 |
|---|---|---|
| `1_` | 有 `\n` 但自動換行關閉 | 開自動換行 + 列高自動（**通常佔 2/3 以上**）|
| `2_` | 有自動換行但列高被鎖死 | 用 Excel 實測列高後放大 |
| `3_` | 合併儲存格 + 多行文字 | Excel **永遠不會**對合併格 AutoFit，必須手動算高度 |
| `4_` | 未換行、文字比欄寬長且右邊有內容 | 開自動換行 |
| `4_` | 未換行、目前靠溢出到右邊空白欄才看得到 | 開自動換行（**設列印範圍後會被切**）|

延伸的第二層：Google 存的列高是用 Google 的字型算的；Excel 換成 Microsoft JhengHei 後字更寬、需要更多行 → 固定列高裝不下。

## 兩種模式

| | 模式 A（修源頭） | 模式 B（修下載檔） |
|---|---|---|
| 動作 | 在 Google Sheets 上把那些格設成 `WRAP` | 下載 xlsx → Excel COM 修 → 另存新檔 |
| 解決 | 只解 `1_`（通常 ~2/3） | **全部 4 類** |
| 效力 | 永久，之後每次下載都乾淨 | 每下載一次要跑一次 |
| 風險 | **會改動正式雲端檔** | 零風險，原檔不動 |

**預設只跑 B。A 會寫入使用者的正式 Google Sheet，必須先取得明確同意才執行。**

## 執行流程

設一個 ASCII 工作目錄（scratchpad 底下），例如 `WORK`。
以下 `$SK` 代表 `${CLAUDE_PLUGIN_ROOT}/skills/gsheet-format-fix`。

### 0. 環境檢查（不可跳過）

```bash
pwsh -NoProfile -ExecutionPolicy Bypass -File "$SK/scripts/preflight.ps1" -Force
```

`pwsh` 不存在改用 `powershell`。缺少的 Python 套件會自動補裝。

**離開碼 1 就停在這裡**，把腳本輸出照實給使用者，不要往下做。
沒有 Excel 就無法取得真實字型度量，估算列高誤差 13% 以上，產出的檔案不能信 —
**交一份壞檔案比什麼都不交更糟。**

### 1. 取得檔案

Google Sheets 連結 → 從 URL 取 `spreadsheetId`（`/d/` 與 `/edit` 之間那段）。

**先做前置查詢**（如果有任何 Drive 類 MCP 可用）。這一步很便宜，而且能提早判斷後面哪一層走得通：

```
mcp__<drive-connector>__get_file_metadata(fileId=<id>, excludeContentSnippets=true)
```

拿到 `title`、`fileSize`、`owner`、`mimeType`。`mimeType` 不是
`application/vnd.google-apps.spreadsheet` 就不是 Google 試算表，停下來問使用者。

**然後依序嘗試四層，成功就往下走。順序的原則是「能直接寫檔的優先」——
把檔案內容拉進對話會吃掉大量上下文。**

**第 1 層：能直接寫檔到磁碟的 Drive MCP**（最佳，支援私有檔）

```
mcp__google-workspace__export_file(fileId=<id>, format='xlsx', outputPath=<WORK 下的資料夾>)
```

- 目標資料夾**必須先建立**，否則會 ENOENT。
- 這個工具**常常回傳 schema 錯誤但檔案其實已經寫成功**。不要盲目重試，先去看檔案在不在。

**第 2 層：公開匯出網址**（零設定，但只適用於「知道連結的人皆可檢視」的檔案）

```bash
curl -L -o "WORK/src.xlsx" "https://docs.google.com/spreadsheets/d/<ID>/export?format=xlsx"
```

拿到的若是 HTML 登入頁（開頭是 `<`、或小於 10KB），代表檔案不是公開的 → 進第 3 層。

**第 3 層：只能回傳 base64 的 Drive 連接器**（例如 Claude 內建的 Google Drive 連接器）

```
mcp__<drive-connector>__download_file_content(
    fileId=<id>,
    exportMimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
```

**先看大小再決定要不要用。** 這類工具把整個檔案以 base64 塞進對話，
不是寫到磁碟。base64 會膨脹 4/3，而 Google Sheet 匯出成 xlsx 之後通常是
原始 `fileSize` 的 **3～6 倍**。

判斷式：`fileSize × 5 × 1.33 > 400KB` 就**不要用這一層**，直接進第 4 層。
（實例：一份 `fileSize=166KB` 的試算表匯出後是 828KB，base64 約 1.1MB —
 灌進上下文約 28 萬 tokens，完全不划算。）

真的走這一層時，把回傳的 base64 存檔後解碼：

```bash
python -c "import base64,sys; open(sys.argv[2],'wb').write(base64.b64decode(open(sys.argv[1],encoding='utf-8').read()))" b64.txt "WORK/src.xlsx"
```

**第 4 層：請使用者自己下載**

請他在瀏覽器開檔 →「檔案 › 下載 › Microsoft Excel (.xlsx)」→ 把本機路徑給你。
這一層永遠可行，不要因為前三層失敗就放棄。**大檔案時這其實是最好的選擇，
不是退而求其次** —— 使用者點三下，比灌 28 萬 tokens 進上下文快得多。

**共同收尾**：檢查檔案大小 **> 10KB**；檔名含中文立刻改成 ASCII（`WORK\src.xlsx`）。
本機 xlsx 輸入也是先複製一份成 `WORK\src.xlsx`。**原始檔全程不動。**

### 2. 基準渲染 + 偵測

```bash
pwsh -File "$SK/scripts/render.ps1" -Xlsx "WORK\src.xlsx" -Out "WORK\render_before"
python "$SK/scripts/detect.py" "WORK\src.xlsx" "WORK"
python "$SK/scripts/verify.py" "WORK\src.xlsx" "WORK\render_before" --label "修正前" --json "WORK\before.json"
```

`render.ps1` 不加 `-FitWide`，用檔案自己的列印設定 — 這才是使用者實際按下列印會看到的結果。
（加了 `-FitWide` 會讓更多字擠得進去，低估問題數量。）

`verify.py` 找到問題時離開碼是 1，**這是預期的**，不要當成錯誤。

### 3. 模式 A（選用，需明確同意）

`WORK\gs_ranges.csv` 是要設成 WRAP 的 A1 範圍。先把**筆數**告訴使用者（每筆一次 API 呼叫），確認後才逐筆：

```
mcp__google-workspace__format_google_sheet_cells(
    spreadsheetId=<id>, range="<Sheet>!<A1Range>", wrapStrategy='WRAP')
```

跑完提醒使用者：雲端的列高會變高，版面會比之前鬆。

### 4. 模式 B — 修正

```bash
cp "WORK\src.xlsx" "WORK\fixed.xlsx"
pwsh -File "$SK/scripts/fix_excel.ps1" -Work "WORK" -Xlsx "WORK\fixed.xlsx"
```

依序做：開自動換行 → 一般列 AutoFit → 合併格量測補高 → 同列有合併格的多行格補高 → 刪空白列欄、設列印範圍與分頁。

耗時取決於合併儲存格數量（每個要量測一次）。13 張表、170 個合併格約 3~8 分鐘。
**用 `run_in_background` 跑，不要用前景等**。

### 5. 驗證（不可跳過）

```bash
pwsh -File "$SK/scripts/render.ps1" -Xlsx "WORK\fixed.xlsx" -Out "WORK\render_after"
python "$SK/scripts/verify.py" "WORK\fixed.xlsx" "WORK\render_after" --label "修正後" --json "WORK\after.json"
python "$SK/scripts/integrity.py" "WORK\src.xlsx" "WORK\fixed.xlsx"
```

兩個都必須通過：

- `verify.py` 離開碼 **0**（沒有任何文字看不見）
- `integrity.py` 離開碼 **0**（內容差異 0、合併格/圖片/超連結數量不變）

**驗證的已知盲點**：`verify.py` 比對的是**列印渲染**。Excel 的螢幕排版引擎斷行點
跟列印引擎不同，所以「列印正常、螢幕上被切」這種情況渲染比對抓不到。
`fix_excel.ps1` 用「欄寬 − 1.5」的安全邊界量測來從源頭避免，
但**交付前值得請使用者實際打開看一眼**。

`verify.py` 還沒歸零 → 看它列出的儲存格，把它們加進 `wrap_targets.csv` 再跑一次第 4 步。
最常見原因：**設了列印範圍之後，原本靠「溢出到右邊空白欄」才看得到的字被切了。**

### 6. 交付

```bash
python "$SK/scripts/report.py" "WORK" "<Downloads>\<原檔名>_版面問題清單.xlsx"
```

把修正版複製到 Downloads，命名 `<原檔名>_版面修正版.xlsx`，連同報告一起用 SendUserFile 給使用者，並附上前後對照數字表。

## 回報格式

一定要給這張表（數字全部來自 `before.json` / `after.json`，不要自己編）：

| 指標 | 修正前 | 修正後 |
|---|---|---|
| 看不見的文字（段） | | |
| 受影響儲存格（格） | | |
| 列印總頁數 | | |
| 全空白頁 | | |

外加完整性檢查結果（比對幾格、差異數、合併/圖片/超連結是否保留）。

## 這個 skill 修不了什麼（要主動講）

- **內容錯誤**：標題複製後忘了改、目錄漏列、連結標籤與目標不符、項次編號重複。這些只能人工判斷 — 偵測時若順手看到要另外列出來，但不要自己改。
- **欄位語意問題**：百分比混在金額欄之類。
- **圖片型內容**：整張表是截圖時，只能讓它不要被分頁切斷，無法變成可搜尋的表格。
- **字型不在目標機器上**：列高是依實際字型算的。收檔方沒有 Microsoft JhengHei 會再跑掉一次。

## 已知地雷

- **`.ps1` 不要寫中文**。Windows PowerShell 以 ANSI 讀 `.ps1`，中文路徑或字串會變亂碼導致找不到檔案。工作表名稱一律透過 UTF-8 CSV 傳遞。本目錄的 `.ps1` 都是純 ASCII，維持這樣。
- Excel COM 讀混合字級儲存格時 `Font.Size` / `Font.Bold` 回傳 `DBNull`，直接指派會炸。`fix_excel.ps1` 已處理（改用複製整格量測）。
- 每次跑 COM 前先 `Get-Process EXCEL | Stop-Process -Force`，避免前一次殘留的行程鎖住檔案。
- 有圖片的工作表**不要刪列**，只設縮放成一頁。
- 估算公式會低估中文寬度約 13%，**只能拿來粗篩，不能拿來決定列高**。列高一律用 Excel 的 AutoFit 實測。
- **不要用 `python x.py | Select-Object -First N` 讀離開碼**。`-First` 會提前中止管線，
  害上游行程被砍，`$LASTEXITCODE` 變成 1，看起來像驗證失敗。
  正確寫法：`$out = python x.py 2>&1; $code = $LASTEXITCODE; $out | Select-Object -First N`

## 回歸基準

`references/worked-example.md` 有第一個真實案例的完整數字。同一份檔重跑應該得到：
偵測 123 格 → 修正後看不見的文字 0 段、20 頁、0 空白頁、內容差異 0。
