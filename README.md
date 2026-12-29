# Financial_Review

個人台美股盤前投研儀表板。

## 專案結構

```text
Financial_Review/
├── index.html       # 前端儀表板（GitHub Pages 會讀取這個檔案）
├── gas/
│   └── 程式碼.gs    # Google Apps Script 後端程式碼備份
└── README.md        # 專案說明與部署流程
```

## 日常發布流程（前端）

修改 `index.html` 後，在終端機執行：

```bash
git add .
git commit -m "更新儀表板功能或修正 bug"
git push origin main
```

約 1 分鐘後，GitHub Pages 會自動更新。

## 後端資訊（選填）

- **GAS Web App 部署網址**：（可自行填入備忘）
- **主要功能**：投行報告摘要、MoneyDJ 台股上市/上櫃資金流向去重與差異計算、Google News RSS 新聞轉接
- **維護原則**：修改時保持前後端 API 欄位格式一致，保留現有的 `localStorage` 持股管理與離線備援邏輯

## 進階（選配）：使用 `clasp` 同步 GAS

若之後想直接從終端機更新 Google Apps Script：

1. 安裝 Node.js 與 `clasp`：`npm install -g @google/clasp`
2. 登入 Google 帳號：`clasp login`
3. 前往 https://script.google.com/home/usersettings 開啟 **Google Apps Script API**
4. 切換至 `gas/` 綁定專案：`clasp clone <你的_Script_ID>`
5. 之後更新可執行 `clasp push` 與 `clasp deploy --deploymentId <你的部署ID>`
