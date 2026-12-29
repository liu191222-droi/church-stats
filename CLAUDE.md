# 永靖教會 2027 聚會統計

使用者以繁體中文溝通，回覆與介面文字一律用繁體中文。架構與部署步驟見 `README.md`。

- 不可把密碼、試算表網址或試算表代號寫進儲存庫；它們只存在 Apps Script 的指令碼屬性。
- 改了 `Code.gs`，要提醒使用者到 Apps Script 貼上並以「新版本」更新原部署，網址才不會變。
- 原始版本在 claude.ai Artifact「聚會統計輸入」，用 Google Sheets 連接器；這裡改成呼叫 Apps Script，同步時要保留登入與 `api()` 段落。
