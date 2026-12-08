# CMH_116PGY_Recruit

奇美醫療財團法人奇美醫院 116 年度 PGY 甄試報名平台（單一靜態頁面）。

- `index.html`：招考資訊（時程、資格、待遇福利、應備資料、注意事項、聯絡資訊）＋ 5 步驟線上報名表
  （履歷表、自傳表線上填寫；一吋照片與「檢附資料合併 PDF」上傳；送出後可列印／另存履歷自傳表 PDF）。
- `assets/logo.png`：院徽。

## 部署前設定

`index.html` 內 `CONFIG.submitEndpoint` 目前為空白（示範模式，資料不會上傳）。
請填入可接收 `multipart/form-data` 的後端收件網址；送出內容包含所有欄位、`photo`（照片）、`pdf`（檢附資料）、`serial`（報名序號）。

報名截止時間設定於 `CONFIG.deadline`（116/1/2 17:00 台灣時間），時間到會自動關閉表單。
