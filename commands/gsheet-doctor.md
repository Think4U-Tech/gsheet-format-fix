---
description: Check whether this machine can run gsheet-format-fix, and auto-install the missing Python packages
---

執行環境檢查並自動補裝可以補的相依套件。

```bash
pwsh -NoProfile -ExecutionPolicy Bypass -File "${CLAUDE_PLUGIN_ROOT}/skills/gsheet-format-fix/scripts/preflight.ps1" -Force
```

`pwsh` 不存在時改用 `powershell`。

把腳本輸出原樣呈現給使用者，然後用一句話說明結論：

- 離開碼 **0** → 環境就緒，可以直接用 `/gsheet-format-fix <Google Sheets 連結或本機 xlsx 路徑>`
- 離開碼 **1** → 明確告訴使用者缺什麼、怎麼補。**不要**提議用估算的方式硬做 —
  沒有 Excel 就無法取得真實字型度量，算出來的列高會有 13% 以上誤差，產出的檔案不能信。

若使用者要跑的是 Google Sheets 連結，順便說明下載會怎麼降級：

1. 有 google-workspace MCP → 直接讀（支援私有檔）
2. 沒有，但連結是「知道連結的人皆可檢視」→ 走公開匯出網址，零設定
3. 都不行 → 請使用者自己在瀏覽器下載 xlsx，再把本機路徑給我
