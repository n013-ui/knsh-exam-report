# 康軒試務用品清點表・線上回報

115學年度桃連區免試入學模擬測驗（第1-4冊）試務用品清點表的線上回報系統。

**填寫網址：https://n013-ui.github.io/knsh-exam-report/**（免登入 Google）

## 架構

```
GitHub Pages（docs/index.html）  ──POST──▶  Google Apps Script（gas/Code.gs）
   回報表單網頁                               ├─ 附件 → 雲端硬碟「康軒試務清點表_上傳附件」
                                             ├─ 資料 → Google Sheets「回報紀錄」
                                             └─ 統計 → Google Sheets「統計」
```

| 檔案 | 說明 |
|---|---|
| `docs/index.html` | 回報表單網頁（放 GitHub Pages）：填回報人、15 品項打 V／填增補、上傳照片或 PDF |
| `gas/Code.gs` | GAS 後端 API：`doGet` 回傳品項設定、`doPost` 接收回報並寫入試算表 |
| `gas/appsscript.json` | GAS 專案設定（台北時區、網頁應用程式：執行身分我、所有人免登入） |

表單不帶任何 Google 登入資訊送出，所以填寫的人不用登入，瀏覽器登入多個 Google 帳號也不受影響。

## 試算表內容

- **回報紀錄**：每次送出一列，含 15 個品項的「數量正確」與「需增補」、附件連結
- **統計**：回報筆數、單位數、各品項勾選數與需增補合計、各單位最新回報
- 試算表選單「清點回報 → 重新計算統計」可手動重算

## 第一次部署

1. 試算表 → 擴充功能 → Apps Script，貼上 `gas/Code.gs`（或用 `clasp push`）
2. 執行 `setup` → 授權（建立工作表與附件資料夾）
3. 部署 → 新增部署作業 → 網頁應用程式：執行身分「我」、存取權「所有人」
4. 把部署網址填到 `docs/index.html` 的 `const API = '...'`

## 修改品項

改 `gas/Code.gs` 最上方的 `CONFIG.ITEMS`，然後重新部署同一個部署作業（網址不變）：

```bash
cd gas
clasp push
clasp deploy -i <部署ID> -d "更新說明"
```

GitHub 上的表單會自動讀取新品項，不用改網頁。

> 修改品項後，舊的「回報紀錄」欄位不會自動調整，建議改名舊工作表後再執行 `setup()`。
