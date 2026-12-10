# CMH_116PGY_Recruit

奇美醫療財團法人奇美醫院 116 年度 PGY 甄試報名平台（單一靜態頁面）。

- `index.html`：招考資訊（時程、資格、待遇福利、應備資料、注意事項、聯絡資訊）＋ 5 步驟線上報名表
  （履歷表、自傳表線上填寫；一吋照片與「檢附資料合併 PDF」上傳；送出後可列印／另存履歷自傳表 PDF）。
- 院徽已內嵌於 HTML，單一檔案即可開啟。

## 部署前設定

`index.html` 內 `CONFIG.submitEndpoint` 目前為空白（示範模式，資料不會上傳）。
收件程式（Google 試算表＋雲端硬碟）在 `backend/`：`Code.gs` 為程式，`backend/README.md` 為逐步設定教學。部署後把網址填入 `CONFIG.submitEndpoint`。

開放與截止時間設定於 `CONFIG.openAt`（115/12/18 09:00）與 `CONFIG.deadline`（116/1/7 17:00，台灣時間）：開放前可瀏覽與暫存但不能送出，截止後自動關閉表單。
