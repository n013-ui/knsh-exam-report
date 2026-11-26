# 康軒試務用品清點表・線上回報

115學年度桃連區免試入學模擬測驗（第1-4冊）試務用品清點表的線上回報系統。

**填寫網址：https://n013-ui.github.io/knsh-exam-report/**（免登入 Google）

## 架構

```
GitHub Pages（docs/index.html）  ──POST──▶  Google Apps Script（gas/Code.gs）
   收表網頁                                  ├─ 上傳的清點表 → 雲端硬碟「康軒試務清點表_上傳附件」
                                             └─ 回報資料     → Google Sheets「回報紀錄」
```

網站只是收表的媒介：填寫人勾選「不需增補／需要增補」（需要時填增補說明），並上傳清點表照片或 PDF。
實際清點內容以上傳的表件為準，供康軒承辦人員確認。

| 檔案 | 說明 |
|---|---|
| `docs/index.html` | 收表網頁（放 GitHub Pages） |
| `gas/Code.gs` | GAS 後端：`doGet` 回傳標題設定、`doPost` 收件 |
| `gas/appsscript.json` | GAS 專案設定（台北時區、網頁應用程式：執行身分我、所有人免登入） |

## 試算表「回報紀錄」欄位

送出時間｜學校代碼｜學校名稱｜承辦人姓名｜承辦人職稱｜聯絡電話｜分機｜是否需增補｜增補說明｜附件數｜附件連結

「需增補」的列會自動標紅。

## 第一次部署

1. 試算表 → 擴充功能 → Apps Script，貼上 `gas/Code.gs`（或用 `clasp push`）
2. 執行 `setup` → 授權（建立工作表與附件資料夾）
3. 部署 → 新增部署作業 → 網頁應用程式：執行身分「我」、存取權「所有人」
4. 把部署網址填到 `docs/index.html` 的 `const API = '...'`

## 修改標題或日期

改 `gas/Code.gs` 最上方的 `CONFIG`，然後重新部署同一個部署作業（網址不變）：

```bash
cd gas
clasp push
clasp deploy -i <部署ID> -d "更新說明"
```
