# gsheet-format-fix

Google Sheets 的檔案在雲端看起來完全正常，下載成 `.xlsx` 之後在 Excel 打開卻跑版：該換行的沒換行、註解只剩第一行、文字斷在半個字上、列印噴出上百頁空白。

這個 Claude Code plugin 自動找出所有出問題的儲存格、修好，並且**用渲染比對證明修好了**。

> **Windows only。需要已安裝 Microsoft Excel。** 原因見下方「為什麼一定要 Excel」。

## 安裝

```bash
/plugin marketplace add Think4U-Tech/gsheet-format-fix
```

```bash
/plugin install gsheet-format-fix@gsheet-format-fix
```

重啟 Claude Code。重啟時會自動檢查環境並補裝缺少的 Python 套件，只跑一次。

想手動確認環境：

```bash
/gsheet-doctor
```

## 使用

```bash
/gsheet-format-fix https://docs.google.com/spreadsheets/d/<你的檔案ID>/edit
```

本機檔案也可以：

```bash
/gsheet-format-fix "C:\Users\you\Downloads\某個檔案.xlsx"
```

產出兩個檔案放到 `Downloads`：

- `<原檔名>_版面修正版.xlsx` — 修好的檔案
- `<原檔名>_版面問題清單.xlsx` — 每一格問題的位置、原因、建議修法

**原始檔全程不動。**

## 這個問題到底是什麼

Google Sheets 匯出 xlsx 時，把儲存格的「自動換行」寫成**關閉**（`wrapStrategy: OVERFLOW_CELL` → `wrap_text=False`）。

- **Google Sheets**：儲存格裡有換行字元就一定斷行，列高自動長高。
- **Excel**：`wrap_text=False` 時**完全忽略**換行字元，把多行接成一長行，超出欄寬就切掉。

```
雲端正常  →  匯出 xlsx（換行設定=關）  →  Excel 擠成一行  →  被欄寬切掉
```

**這不是有人排版排壞，是格式轉換的系統性缺陷。同一份檔重下載一次會 100% 重現。**

第二層問題：Google 存的列高是用 Google 的字型算的。Excel 換成 Microsoft JhengHei 之後字更寬、需要更多行，固定列高就裝不下。

第三層問題：合併儲存格。**Excel 永遠不會對合併儲存格自動調整列高**，Google Sheets 會。所以雲端看得到的多行註解，在 Excel 只剩第一行。

## 實測結果

第一個真實案例：13 張工作表、1,281 個有值儲存格、170 個合併儲存格的報價文件。

| 指標 | 修正前 | 修正後 |
|---|---|---|
| 看不見的文字 | **123 段** | **0** |
| 受影響儲存格 | **78 格** | **0** |
| 列印總頁數 | 78 頁 | **20 頁** |
| 全空白頁 | 18 頁（26%） | **0** |
| 內容差異 | — | **0**（1,281 格逐格比對） |

原因分佈：沒開自動換行 67%、列高被鎖死 18%、合併格 13%、欄寬不夠 2%。

**欄寬幾乎不是問題** — 看起來像欄寬不夠的，實際是兩行被接成一長行才撐爆。開自動換行就好，不要動欄寬。

## 驗證方式（為什麼可以信）

不用「看起來對了」當標準。流程是：

1. 把每張工作表用 Excel 匯出成 PDF
2. 從 PDF 抽出**實際被畫出來**的文字
3. 拿每個儲存格的每一段文字去比對，**找不到就是看不見**

修正後這個數字必須是 **0**，加上內容完整性檢查（1,281 格逐格比對、合併格/圖片/超連結數量不變）也必須通過，才算完成。

## 為什麼一定要 Excel

列高必須用 Excel 自己的 `AutoFit` 量測。用公式估算中文寬度會**低估約 13%**，算出來的列高在 Excel 打開還是會被切。

換成 LibreOffice 也不行 —— 它的字型度量跟 Excel 不同，算出的高度給 Excel 用還是會偏。

所以沒有 Excel 時，這個 plugin 會**直接拒絕執行**，而不是產出一份看起來修好、其實不能信的檔案。

## 相依需求

安裝後第一次啟動會自動檢查。能自動補的就自動補：

| 需求 | 自動處理？ |
|---|---|
| Windows | ❌ OS 限制 |
| Microsoft Excel | ❌ 商業授權軟體，無法隨 plugin 散布 |
| Python 3 | ❌ 需自行安裝（會告訴你去哪裝） |
| `openpyxl`、`pymupdf` | ✅ 自動 `pip install` |
| Google Sheets 下載權限 | ✅ 四層降級，多數情況零設定 |

Google Sheets 下載的四層降級（順序原則：**能直接寫檔的優先**，把檔案內容拉進對話會吃掉大量上下文）：

1. 能**直接寫檔**的 Drive MCP（如 `google-workspace`）→ 支援私有檔，最佳
2. 公開匯出網址 → **零設定**，但需「知道連結的人皆可檢視」
3. 只能回傳 base64 的 Drive 連接器（如 Claude 內建 Google Drive）→ 小檔案才划算，有大小護欄
4. 請你自己在瀏覽器下載，貼本機路徑 → **大檔案時這其實是最好的選擇**，點三下比灌 28 萬 tokens 進上下文快

## 兩種修法

| | 模式 A（修源頭） | 模式 B（修下載檔，預設） |
|---|---|---|
| 動作 | 在 Google Sheets 上把那些格設成自動換行 | 下載 → 修 → 另存新檔 |
| 解決 | ~67% | **全部** |
| 效力 | **永久，之後每次下載都乾淨** | 每次下載要跑一次 |
| 風險 | 會改動正式雲端檔 | 零風險 |

**預設只跑 B。A 會寫入你的正式 Google Sheet，一定會先問過你才執行。**

如果一份母檔會被很多人下載，**建議對母檔跑一次 A**，之後所有人拿到的都是乾淨的；剩下的合併儲存格問題（Google Sheets 端無法解）再用 B 處理。

## 修不了什麼

只修**格式**，不動**內容**：

- 標題複製後忘了改、目錄漏列、連結標籤與目標不符 → 會列出來給你，但不會自己改
- 百分比混在金額欄之類的欄位語意問題
- 整張表是截圖的情況 → 只能讓它不被分頁切斷，無法變成可搜尋的表格
- 收檔方沒有 Microsoft JhengHei → 列高是依實際字型算的，換字型還是會偏

## 維護：發版流程

**改了東西一定要升版號並打 tag，否則使用者拿不到。** Claude Code 安裝時抓的是
版號對應的 git tag，不是 `main`。曾經踩過：改完內容直接推 `main` 卻沒升版，
使用者裝到的還是舊 tag 的內容。

```bash
# 1. 三處版號要一致
#    .claude-plugin/plugin.json
#    .claude-plugin/marketplace.json
#    skills/gsheet-format-fix/scripts/preflight.ps1  ($VERSION)

# 2. 驗證 manifest
claude plugin validate .

# 3. 提交、打 tag、推上去
git add -A && git commit -m "vX.Y.Z: ..."
git tag vX.Y.Z && git push origin main && git push origin vX.Y.Z

# 4. 本機驗收
claude plugin marketplace update gsheet-format-fix
claude plugin update gsheet-format-fix@gsheet-format-fix
```

驗收時檢查 `~/.claude/plugins/installed_plugins.json` 的 `gitCommitSha`
是否等於你剛打的 tag 指向的 commit。不一致就是版號沒升。

## 授權

MIT
