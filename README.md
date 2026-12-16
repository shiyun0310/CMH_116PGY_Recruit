# CMH_116PGY_Recruit

奇美醫療財團法人奇美醫院 116 年度 PGY 甄試報名平台（單一靜態頁面）。

- `index.html`：招考資訊（甄試時程、應備資料；聯絡資訊在頁尾）＋ 4 步驟線上報名表（基本資料／學歷與家庭／自傳／上傳與確認）
  （履歷表、自傳表線上填寫；一吋照片與「檢附資料合併 PDF」上傳；送出後可列印／另存履歷自傳表 PDF）。
- 院徽已內嵌於 HTML，單一檔案即可開啟。

## 部署前設定

`index.html` 內 `CONFIG.submitEndpoint` 已設定為 Google Apps Script 部署網址。
收件程式（Google 試算表＋雲端硬碟）在 `backend/`：`Code.gs` 為程式，`backend/README.md` 為逐步設定教學。部署後把網址填入 `CONFIG.submitEndpoint`。

截止時間設定於 `CONFIG.deadline`（116/1/12 12:00，台灣時間），時間到自動關閉表單；後端也會拒收逾期資料。
