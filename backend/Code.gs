/**
 * 奇美醫療財團法人奇美醫院 116 年度 PGY 甄試報名平台 — 收件程式（Google Apps Script）
 *
 * 功能：
 *   1. 接收報名網頁送出的資料，寫入本試算表「報名總表」（每人一列）
 *   2. 照片與檢附資料 PDF 存到 Google 雲端硬碟（每位報名者一個資料夾），大檔案分段上傳
 *   3. 以「履歷自傳表公版」（藍色系 Google 文件，可自行修改）自動產生每位報名者的履歷自傳表 PDF（含大頭照）
 *   4. 背景將「履歷自傳表 + 檢附資料」合併成一份「完整報名資料.pdf」，與照片、原始檔案存在同一資料夾
 *   5. （選用，目前關閉）寄送新報名通知給教學部、報名完成確認信給報名者
 *   6. 伺服器端再檢查一次截止時間
 *
 * 設定方式請見 backend/README.md。一般只需要修改下方 SETTINGS。
 */

const SETTINGS = {
  ADMIN_EMAIL: '',                       // 新報名通知信收件者：建議改在「專案設定 → 指令碼屬性」新增 ADMIN_EMAIL（可用逗號分隔多個信箱），此處留空即可
  SEND_APPLICANT_CONFIRMATION: true,     // 寄「報名完成確認信」給報名者（寄件者＝部署此程式的 Google 帳號；改成 false 即停止）
  REPLY_TO: 'cmhm4240@chimei.org.tw',    // 報名者回覆確認信時寄到哪裡
  SENDER_NAME: '奇美醫院教學部',

  OPEN_AT: '2026-12-01T00:00:00+08:00',  // 【已關閉開放時間限制，現在即可填寫】原設定：'2026-12-18T09:00:00+08:00'
  DEADLINE: '2027-01-12T12:00:00+08:00', // 院內履歷收件截止：116/01/12（二）12:00
  GRACE_MINUTES: 60,                     // 截止前已開始上傳者，允許完成上傳的寬限時間

  TEST_KEY: '',                          // 測試密碼（選填）：建議改在「專案設定 → 指令碼屬性」新增 TEST_KEY，此處留空即可
                                         // 網址加上 ?test=密碼 送出的資料會標示為測試（序號 TEST-xxx）

  SHEET_NAME: '報名總表',
  ROOT_FOLDER_NAME: '116 PGY 報名資料',
  PHOTO_MAX_MB: 5,
  PDF_MAX_MB: 50,
  CHUNK_BYTES: 8 * 1024 * 1024,          // 每段上傳大小（須為 256KB 的倍數）
  MERGE_MAX_MB: 30,                      // 檢附資料超過此大小就不合併（Apps Script 記憶體有限），改為分開存放
  TEMPLATE_VERSION: '2026-12-17',       // 公版版本：欄位改版時更新此值，系統會自動以新版公版取代舊的
  TEMPLATE_URL: 'https://raw.githubusercontent.com/shiyun0310/CMH_116PGY_Recruit/main/backend/template/resume-template.docx',
  PDFLIB_URL: 'https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.min.js',
  CONTACT: '教學部 陳詩芸 教學行政管理員｜電話 06-2812811 分機 57439｜信箱 cmhm4240@chimei.org.tw'
};

/* 試算表欄位（順序即欄位順序） */
const HEADERS = [
  ['serial', '報名序號'], ['nameZh', '姓名'], ['submittedAt', '送出時間'], ['status', '審核狀態'], ['note', '備註'],
  ['full', '完整報名資料'], ['resume', '履歷自傳表'], ['pdf', '檢附資料'], ['photo', '照片'], ['folder', '資料夾'],
  ['nameEn', '英文姓名'], ['gender', '性別'], ['marital', '婚姻'], ['birth', '出生日（民國）'], ['birthplace', '出生地'],
  ['mobile', '手機'], ['email', 'E-mail'], ['telContact', '連絡電話'], ['addrMail', '通訊地址'],
  ['father', '父親'], ['mother', '母親'], ['spouse', '配偶'], ['relative', '親屬在本院服務'],
  ['school', '畢業學校'], ['dept', '科系'], ['grad', '畢業年月（民國）'], ['years', '年制'], ['trainType', '訓練制度'], ['publicFunded', '公費生'],
  ['military', '兵役狀況'], ['identity', '報考身分別'], ['session', '甄試時段'],
  ['bioHosp', '實見習醫院／期間'], ['bioFamily', '家庭狀況及個人興趣及專長'], ['bioClub', '參與學校社團活動及擔任幹部經歷'],
  ['bioIntern', '實習階段之學習心得'], ['bioReason', '選擇本院為 PGY 訓練醫院考量原因'], ['bioFuture', '將來選擇住院醫師訓練醫院、科別及其考量因素'], ['bioSpecial', '特殊事蹟']
];
const STATUS_OPTIONS = ['待審核', '資格符合', '資料待補', '不符資格'];
const ESSAYS = [
  ['bioFamily', '家庭狀況及個人興趣及專長'],
  ['bioClub', '參與學校社團活動及擔任幹部經歷'],
  ['bioIntern', '實習階段之學習心得（含參加校內或實習醫院服務事蹟）'],
  ['bioReason', '選擇本院為 PGY 訓練醫院考量原因'],
  ['bioFuture', '將來選擇住院醫師訓練醫院、科別及其考量因素'],
  ['bioSpecial', '特殊事蹟']
];

/* =========================================================
   一次性設定：在 Apps Script 編輯器選擇 setup 後按「執行」
   ========================================================= */
function setup() {
  sheet_();
  const root = rootFolder_();
  // 測試雲端硬碟分段上傳（建立後立即刪除一個小檔）
  const url = createSession_(root.getId(), '_設定測試.txt', 'text/plain', 5);
  const res = UrlFetchApp.fetch(url, {
    method: 'put', payload: Utilities.newBlob('hello').getBytes(), contentType: 'text/plain',
    headers: { 'Content-Range': 'bytes 0-4/5' }, muteHttpExceptions: true, followRedirects: false
  });
  if (res.getResponseCode() !== 200 && res.getResponseCode() !== 201) throw new Error('雲端硬碟上傳測試失敗：' + res.getContentText());
  DriveApp.getFileById(JSON.parse(res.getContentText()).id).setTrashed(true);
  // 履歷自傳表公版（第一次會從 GitHub 下載並轉成可編輯的 Google 文件）
  const tpl = template_();
  // 背景合併工作：每 5 分鐘檢查一次待整理的報名資料
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'processQueue').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('processQueue').timeBased().everyMinutes(5).create();
  console.log('設定完成。\n資料夾：' + root.getUrl() + '\n履歷自傳表公版：' + tpl.getUrl());
}

/* =========================================================
   網頁呼叫入口
   ========================================================= */
function doGet() {
  return json_({ ok: true, service: '奇美醫院 116 PGY 報名收件', deadline: SETTINGS.DEADLINE });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    let out;
    if (req.action === 'start') out = start_(req);
    else if (req.action === 'chunk') out = chunk_(req);
    else if (req.action === 'status') out = status_(req);
    else if (req.action === 'finish') out = finish_(req);
    else if (req.action === 'lookup') out = lookup_(req);
    else throw userError_('未知的動作');
    return json_(Object.assign({ ok: true }, out));
  } catch (err) {
    console.error(err && err.stack ? err.stack : err);
    return json_({ ok: false, error: err && err.userMessage ? err.userMessage : '系統忙碌或發生錯誤，請稍後再試；若持續失敗請聯絡教學部。' });
  }
}

/* ---------- 1. 開始：檢查檔案、建立資料夾與上傳工作階段 ---------- */
function start_(req) {
  checkWindow_(req, false);
  const files = req.files || {};
  const photo = files.photo, pdf = files.pdf;
  if (!photo || !pdf) throw userError_('缺少照片或檢附資料 PDF。');
  if (!/^image\/(jpeg|png)$/.test(photo.type)) throw userError_('照片僅接受 JPG 或 PNG 格式。');
  if (!(photo.size > 0 && photo.size <= SETTINGS.PHOTO_MAX_MB * 1048576)) throw userError_('照片大小需在 ' + SETTINGS.PHOTO_MAX_MB + ' MB 以內。');
  if (!(pdf.size > 0 && pdf.size <= SETTINGS.PDF_MAX_MB * 1048576)) throw userError_('檢附資料 PDF 大小需在 ' + SETTINGS.PDF_MAX_MB + ' MB 以內。');

  const name = fileSafe_(clean_(req.nameZh, 20)) || '未具名';
  const token = Utilities.getUuid();
  const folder = rootFolder_().createFolder('處理中_' + token.slice(0, 8) + '_' + name);
  const ext = photo.type === 'image/png' ? 'png' : 'jpg';
  const origin = /^https?:\/\/[A-Za-z0-9.-]+(:\d+)?$/.test(String(req.origin || '')) ? String(req.origin) : '';
  const sess = {
    folderId: folder.getId(),
    test: isTest_(req),
    files: {
      photo: { url: createSession_(folder.getId(), '照片_' + name + '.' + ext, photo.type, photo.size, origin), size: photo.size, mime: photo.type, received: 0, fileId: '' },
      pdf: { url: createSession_(folder.getId(), '檢附資料_' + name + '.pdf', 'application/pdf', pdf.size, origin), size: pdf.size, mime: 'application/pdf', received: 0, fileId: '' }
    }
  };
  sess.files.pdf.origName = fileSafe_(clean_(pdf.name, 120));
  saveSess_(token, sess);
  // 照片與 PDF 各自記錄上傳進度（兩個檔案同時上傳時不會互相覆蓋）
  ['photo', 'pdf'].forEach(k => saveFile_(token, k, { received: 0, fileId: '' }));
  // direct：瀏覽器可直接上傳到雲端硬碟的網址（只能寫入這一個檔案、固定大小）；不通時網頁會改用分段上傳
  return { token: token, chunkSize: SETTINGS.CHUNK_BYTES,
    direct: origin ? { photo: sess.files.photo.url, pdf: sess.files.pdf.url } : null };
}

/* ---------- 2. 分段上傳 ---------- */
function chunk_(req) {
  const sess = loadSess_(req.token);
  const meta = sess.files[req.kind];
  if (!meta) throw userError_('檔案類別錯誤。');
  const f = Object.assign({}, meta, loadFile_(req.token, req.kind));
  const offset = Number(req.offset);
  if (f.fileId || offset < f.received) return { received: f.received, done: !!f.fileId }; // 重送的片段：已收到，略過
  if (offset !== f.received) throw userError_('上傳順序錯誤，請重新按「確認送出報名」。');

  const bytes = Utilities.base64Decode(req.data);
  const end = offset + bytes.length - 1;
  if (bytes.length === 0 || end >= f.size) throw userError_('檔案大小不符，請重新選擇檔案。');

  const res = UrlFetchApp.fetch(f.url, {
    method: 'put', payload: bytes, contentType: f.mime,
    headers: { 'Content-Range': 'bytes ' + offset + '-' + end + '/' + f.size },
    muteHttpExceptions: true, followRedirects: false
  });
  const code = res.getResponseCode();
  if (code === 308) {
    const h = res.getAllHeaders();
    const range = h['Range'] || h['range'];
    f.received = range ? Number(String(range).split('-')[1]) + 1 : 0;
  } else if (code === 200 || code === 201) {
    f.received = f.size;
    f.fileId = JSON.parse(res.getContentText()).id;
  } else {
    throw new Error('上傳片段失敗：' + code + ' ' + res.getContentText());
  }
  saveFile_(req.token, req.kind, { received: f.received, fileId: f.fileId });
  return { received: f.received, done: !!f.fileId };
}

/* ---------- 2b. 查詢上傳進度（瀏覽器直接上傳後確認是否完成） ---------- */
function status_(req) {
  const sess = loadSess_(req.token);
  const out = {};
  ['photo', 'pdf'].forEach(k => {
    const meta = sess.files[k], st = loadFile_(req.token, k);
    if (!st.fileId) {
      const res = UrlFetchApp.fetch(meta.url, {
        method: 'put', headers: { 'Content-Range': 'bytes */' + meta.size }, muteHttpExceptions: true, followRedirects: false
      });
      const code = res.getResponseCode();
      if (code === 200 || code === 201) { st.received = meta.size; st.fileId = JSON.parse(res.getContentText()).id; }
      else if (code === 308) { const h = res.getAllHeaders(); const range = h['Range'] || h['range']; st.received = range ? Number(String(range).split('-')[1]) + 1 : 0; }
      else throw new Error('查詢上傳進度失敗：' + code + ' ' + res.getContentText());
      saveFile_(req.token, k, st);
    }
    out[k] = { received: st.received, done: !!st.fileId };
  });
  return out;
}

/* ---------- 3. 完成：寫入試算表、產生履歷自傳表、寄信 ---------- */
function finish_(req) {
  checkWindow_(req, true);
  const sess = loadSess_(req.token);
  ['photo', 'pdf'].forEach(k => Object.assign(sess.files[k], loadFile_(req.token, k)));
  if (!sess.files.photo.fileId || !sess.files.pdf.fileId) throw userError_('檔案尚未上傳完成，請重新按「確認送出報名」。');
  const r = buildRecord_(req.data || {});
  if (!r.nameZh || !r.email) throw userError_('必填資料不完整，請檢查後再送出。');
  if (!(req.data || {}).mohwDone) throw userError_('請先至衛生福利部一般醫學訓練選配系統完成報名，並勾選「本人已於衛福部選配系統完成報名」。');

  const folder = DriveApp.getFolderById(sess.folderId);
  const photoFile = DriveApp.getFileById(sess.files.photo.fileId);
  const pdfFile = DriveApp.getFileById(sess.files.pdf.fileId);
  const sh = sheet_();
  const col = k => HEADERS.findIndex(h => h[0] === k) + 1;

  // 取得序號並寫入一列（鎖定避免同時送出時序號重複）
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let row;
  try {
    const props = PropertiesService.getScriptProperties();
    const key = sess.test ? 'testCounter' : 'serialCounter';
    const n = Number(props.getProperty(key) || 0) + 1;
    props.setProperty(key, String(n));
    r.serial = (sess.test ? 'TEST-' : '') + serialBase_(req.data || {}) + ('00' + n).slice(-3);

    const notes = [];
    if (sess.test) notes.push('測試資料');
    const last = sh.getLastRow();
    if (last > 1) {
      // 重複報名：同一 E-mail，或同姓名＋同出生日
      const get = k => sh.getRange(2, col(k), last - 1, 1).getValues().map(x => String(x[0]).replace(/^'/, ''));
      const serials = get('serial'), emails = get('email'), names = get('nameZh'), births = get('birth');
      const prev = [];
      serials.forEach((sn, i) => {
        const same = emails[i].toLowerCase() === r.email.toLowerCase() || (names[i] === r.nameZh && births[i] === r.birth);
        if (same && (sess.test || !/^TEST-/.test(sn))) prev.push(sn); // 正式報名不與測試資料比對
      });
      if (prev.length) notes.push('重複報名（前次：' + prev.join('、') + '）');
    }
    r.note = notes.join('；');
    r.status = '待審核';
    r.submittedAt = new Date();
    r.photo = link_(photoFile.getUrl());
    r.pdf = link_(pdfFile.getUrl());
    r.folder = link_(folder.getUrl());
    r.resume = '產生中…';
    r.full = '整理中…';

    row = last + 1;
    sh.getRange(row, 1, 1, HEADERS.length).setValues([HEADERS.map(h => cellValue_(h[0], r[h[0]]))]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  folder.setName(r.serial + '_' + fileSafe_(r.nameZh));
  // 照片、檢附資料改名：姓名_序號_照片.jpg／姓名_序號_檢附資料.pdf
  const base = fileBase_(r);
  try {
    photoFile.setName(base + '_照片' + ((photoFile.getName().match(/\.[A-Za-z0-9]+$/) || ['.jpg'])[0]));
    pdfFile.setName(base + '_檢附資料.pdf');
  } catch (err) { console.error(err && err.stack ? err.stack : err); }

  // 履歷自傳表 PDF 與合併改由背景工作處理（約 5 分鐘內完成），報名者不必等待
  r.pdfName = sess.files.pdf.origName || pdfFile.getName();
  r.pdfSize = (sess.files.pdf.size / 1048576).toFixed(1) + ' MB';
  const rec = folder.createFile('_系統處理中（完成後自動刪除）.json', JSON.stringify(r), 'application/json');
  PropertiesService.getScriptProperties().setProperty('q_' + r.serial, JSON.stringify({
    serial: r.serial, name: fileSafe_(r.nameZh), folderId: folder.getId(), recId: rec.getId(),
    photoId: photoFile.getId(), pdfId: pdfFile.getId(), resumeId: '', tries: 0, session: r.session || ''
  }));
  kickQueue_();   // 約 1 分鐘內開始產生履歷自傳表與合併，不必等定時的 5 分鐘

  // 報名完成確認信（寄給報名者）
  try { sendMails_(r, folder, null, 'applicant'); } catch (err) { console.error(err && err.stack ? err.stack : err); }

  ['', '_photo', '_pdf'].forEach(x => CacheService.getScriptCache().remove('s_' + req.token + x));
  return { serial: r.serial };
}

/* =========================================================
   資料整理
   ========================================================= */
// 檔名前段：姓名_序號，例：王大明_W0278E001
function fileBase_(r) { return fileSafe_(r.nameZh) + '_' + r.serial; }
// 甄試時段 → 「上午場」「下午場」（未填則不加）
function sessionTag_(s) {
  s = String(s || '').trim();
  if (!s) return [];
  return [fileSafe_(/場$/.test(s) ? s : s + '場')];
}

// 送出後排一個「約 1 分鐘後執行」的一次性工作，並確保每 5 分鐘的定時工作存在（萬一沒執行 setup 也能自動補上）
function kickQueue_() {
  try {
    const ts = ScriptApp.getProjectTriggers();
    if (!ts.some(t => t.getHandlerFunction() === 'processQueue')) ScriptApp.newTrigger('processQueue').timeBased().everyMinutes(5).create();
    if (!ts.some(t => t.getHandlerFunction() === 'kickQueue')) ScriptApp.newTrigger('kickQueue').timeBased().after(20 * 1000).create();
  } catch (err) { console.error('排程失敗（仍會由每 5 分鐘的定時工作處理）：' + (err && err.stack ? err.stack : err)); }
}
async function kickQueue() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'kickQueue').forEach(t => ScriptApp.deleteTrigger(t));
  await processQueue();
}
// 報名序號前段：英文姓氏第一個字母＋出生月份（2 碼）＋手機末 2 碼＋E，例：W0278E
// 後面再接依送出順序的流水號 001、002…，完整序號例：W0278E001
function serialBase_(d) {
  const letter = (String(d.nameEn || '').toUpperCase().match(/[A-Z]/) || ['X'])[0];
  const month = ('0' + (parseInt(d.birthM, 10) || 0)).slice(-2);
  const tail = ('00' + String(d.mobile || '').replace(/\D/g, '')).slice(-2);
  return letter + month + tail + 'E';
}

function buildRecord_(d) {
  const v = k => clean_(d[k], 3000);
  const r = {};
  ['nameZh', 'nameEn', 'gender', 'marital', 'birthplace', 'mobile', 'email', 'telContact', 'addrMail',
    'school', 'dept', 'trainType', 'publicFunded', 'session', 'bioHosp'].forEach(k => r[k] = v(k));
  ESSAYS.forEach(e => r[e[0]] = v(e[0]));
  if (/國外/.test(r.birthplace) && v('birthplaceOther')) r.birthplace = '國外（' + v('birthplaceOther') + '）';
  if (r.school === '國外') r.school = '國外：' + v('schoolOther');
  else if (r.school === '其他') r.school = v('schoolOther');
  r.birth = v('birthY') ? v('birthY') + ' 年 ' + v('birthM') + ' 月 ' + v('birthD') + ' 日' : '';
  r.grad = v('gradY') ? v('gradY') + ' 年 ' + v('gradM') + ' 月' : '';
  r.years = v('years') ? (isNaN(v('years')) ? v('years') : v('years') + ' 年制') : '';
  const person = (n, j, o) => [v(n), v(j) && '職業：' + v(j), v(o) && '服務單位：' + v(o)].filter(String).join('　');
  r.father = person('fatherName', 'fatherJob', 'fatherOrg');
  r.mother = person('motherName', 'motherJob', 'motherOrg');
  r.spouse = r.marital === '已婚' ? person('spouseName', 'spouseJob', 'spouseOrg') : '';
  r.relative = v('relative') === '有'
    ? '有｜關係：' + v('relRelation') + '　單位：' + v('relUnit') + '　姓名：' + v('relName')
    : v('relative');
  if (r.gender === '女') r.military = '（女性免填）';
  else {
    let m = v('military');
    if (m === '現役中' && v('dischargeDate')) m += '（預計退伍：' + v('dischargeDate') + '）';
    if (m === '已收到入伍通知' && v('enlistDate')) m += '（預計入伍：' + v('enlistDate') + '）';
    r.military = m;
  }
  const id = v('identity');
  if (id) {
    const sub = v('identitySub' + (parseInt(id, 10) - 1));
    r.identity = id + '：' + sub + (sub === '其他' && v('identityOther') ? '（' + v('identityOther') + '）' : '');
  } else r.identity = '';
  return r;
}

function cellValue_(key, val) {
  if (val instanceof Date) return val;
  const s = val == null ? '' : String(val);
  if (/^=HYPERLINK\(/.test(s) && /^(full|resume|pdf|photo|folder)$/.test(key)) return s;
  return s ? "'" + s : '';   // 一律以文字存入：保留手機開頭的 0，並避免被當成公式
}

/* =========================================================
   履歷自傳表 PDF：複製公版 → 填入資料與照片 → 轉 PDF
   ========================================================= */
function makeResumePdf_(r, photoBlob, folder) {
  let copy = null;
  try {
    copy = template_().makeCopy('履歷自傳表_暫存_' + r.serial, folder);
    const doc = DocumentApp.openById(copy.getId());
    const sections = [doc.getBody(), doc.getHeader(), doc.getFooter()].filter(Boolean);
    const map = Object.assign({}, r, {
      submittedAt: rocTime_(r.submittedAt),
      session: r.session ? '116.01.24（日）' + r.session : '',
      nameEn: r.nameEn
    });
    // 照片
    const ph = doc.getBody().findText('\\{\\{photo\\}\\}');
    if (ph) {
      const t = ph.getElement().asText();
      t.deleteText(ph.getStartOffset(), ph.getEndOffsetInclusive());
      const para = t.getParent();
      const img = (para.getType() === DocumentApp.ElementType.PARAGRAPH ? para.asParagraph() : para.asListItem()).appendInlineImage(photoBlob);
      const w = img.getWidth(), h = img.getHeight();
      let nw = 92, nh = Math.round(h * 92 / w);
      if (nh > 122) { nh = 122; nw = Math.round(w * 122 / h); }
      img.setWidth(nw).setHeight(nh);
    }
    // 文字欄位：{{key}} → 值（空白顯示 —）
    sections.forEach(sec => {
      let found;
      const pat = '\\{\\{[A-Za-z]+\\}\\}';
      let guard = 0;
      while ((found = sec.findText(pat)) && guard++ < 500) {
        const t = found.getElement().asText();
        const s = found.getStartOffset(), e = found.getEndOffsetInclusive();
        const key = t.getText().slice(s + 2, e - 1);
        const val = String(map[key] == null || map[key] === '' ? '—' : map[key]).replace(/\r\n?/g, '\n').replace(/[{}]/g, '');
        t.insertText(e + 1, val);
        t.deleteText(s, e);
      }
    });
    doc.saveAndClose();
    const pdf = copy.getAs('application/pdf').setName(fileBase_(r) + '_履歷自傳表.pdf');
    return folder.createFile(pdf);
  } catch (err) {
    console.error('公版產生失敗，改用簡易版：' + (err && err.stack ? err.stack : err));
    return makeResumePdfBasic_(r, photoBlob, folder);
  } finally {
    if (copy) try { copy.setTrashed(true); } catch (e) { }
  }
}

/* 公版：Google 文件（存在「116 PGY 報名資料」資料夾，可直接在雲端修改樣式與文字，{{欄位}} 請保留） */
function template_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('TEMPLATE_DOC_ID');
  if (id) {
    let f = null;
    try { f = DriveApp.getFileById(id); if (f.isTrashed()) f = null; } catch (e) { /* 已被刪除則重建 */ }
    if (f && props.getProperty('TEMPLATE_VER') === SETTINGS.TEMPLATE_VERSION) return f;
    if (f) {   // 舊版公版（欄位已不同）：改名後移到垃圾桶（30 天內可還原），再匯入新版
      f.setName('履歷自傳表公版_舊版_' + Utilities.formatDate(new Date(), 'Asia/Taipei', 'MMdd_HHmm'));
      f.setTrashed(true);
    }
  }
  const docx = UrlFetchApp.fetch(SETTINGS.TEMPLATE_URL, { muteHttpExceptions: true });
  if (docx.getResponseCode() !== 200) throw new Error('下載履歷自傳表公版失敗：' + docx.getResponseCode());
  const boundary = 'b' + Utilities.getUuid().replace(/-/g, '');
  const meta = JSON.stringify({ name: '履歷自傳表公版（可編輯）', mimeType: 'application/vnd.google-apps.document', parents: [rootFolder_().getId()] });
  const head = '--' + boundary + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + meta + '\r\n--' + boundary +
    '\r\nContent-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document\r\n\r\n';
  const payload = Utilities.newBlob(head).getBytes().concat(docx.getContent(), Utilities.newBlob('\r\n--' + boundary + '--').getBytes());
  const res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&supportsAllDrives=true', {
    method: 'post', contentType: 'multipart/related; boundary=' + boundary, payload: payload,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) throw new Error('建立履歷自傳表公版失敗：' + res.getResponseCode() + ' ' + res.getContentText());
  const newId = JSON.parse(res.getContentText()).id;
  props.setProperty('TEMPLATE_DOC_ID', newId);
  props.setProperty('TEMPLATE_VER', SETTINGS.TEMPLATE_VERSION);
  return DriveApp.getFileById(newId);
}

function rocTime_(d) {
  if (!(d instanceof Date)) return d || '';
  const tz = 'Asia/Taipei';
  return (Number(Utilities.formatDate(d, tz, 'yyyy')) - 1911) + Utilities.formatDate(d, tz, '/MM/dd HH:mm');
}

/* 簡易版（公版無法使用時的備案） */
function makeResumePdfBasic_(r, photoBlob, folder) {
  const doc = DocumentApp.create('履歷自傳表_暫存_' + r.serial);
  const body = doc.getBody();
  body.setMarginTop(36).setMarginBottom(36).setMarginLeft(40).setMarginRight(40);
  const center = DocumentApp.HorizontalAlignment.CENTER;
  const dash = s => s ? String(s) : '—';

  const title = (p, size) => { p.setAlignment(center); p.editAsText().setFontSize(size).setBold(true); return p; };
  title(body.getParagraphs()[0].setText('116年度奇美醫院二年期醫師畢業後一般醫學訓練甄試'), 13);
  title(body.appendParagraph('履 歷 表'), 18);

  const t1 = body.appendTable([
    ['照片', ' '],
    ['報名序號', r.serial],
    ['姓名', r.nameZh + (r.nameEn ? '（' + r.nameEn + '）' : '')],
    ['性別／婚姻', dash(r.gender) + '／' + dash(r.marital)],
    ['出生日（民國）', dash(r.birth)],
    ['出生地', dash(r.birthplace)],
    ['通訊地址', dash(r.addrMail)],
    ['連絡電話', dash(r.telContact)],
    ['手機', dash(r.mobile)],
    ['E-mail', dash(r.email)],
    ['父親', dash(r.father)],
    ['母親', dash(r.mother)],
    ['配偶', dash(r.spouse)],
    ['親屬在本院服務', dash(r.relative)],
    ['畢業學校／科系', dash(r.school) + '　' + dash(r.dept)],
    ['畢業年月／年制', dash(r.grad) + '／' + dash(r.years)],
    ['訓練制度', dash(r.trainType)],
    ['公費生', dash(r.publicFunded)],
    ['兵役狀況', dash(r.military)],
    ['報考身分別', dash(r.identity)],
    ['甄試時段', r.session ? '116 年 1 月 24 日（日）' + r.session : '—']
  ]);
  styleTable_(t1);
  const img = t1.getCell(0, 1).getChild(0).asParagraph().appendInlineImage(photoBlob);
  const w = img.getWidth(), h = img.getHeight();
  img.setWidth(90).setHeight(Math.round(h * 90 / w));

  body.appendParagraph('本人聲明依誠信原則確實填寫資料，並願意接受貴院查證；如有虛偽陳述，願無條件接受取消錄取資格。（已於線上勾選同意）')
    .editAsText().setFontSize(9).setBold(false);
  body.appendPageBreak();

  title(body.appendParagraph('116年度奇美醫院二年期醫師畢業後一般醫學訓練甄試'), 13);
  title(body.appendParagraph('自 傳 表'), 18);
  const t2 = body.appendTable([
    ['姓名', r.nameZh],
    ['畢業學校', dash(r.school) + '　' + dash(r.dept)],
    ['實見習醫院／期間', dash(r.bioHosp)]
  ].concat(ESSAYS.map(e => [e[1], dash(r[e[0]])])));
  styleTable_(t2);
  body.appendParagraph('報名序號：' + r.serial).setAlignment(DocumentApp.HorizontalAlignment.RIGHT).editAsText().setFontSize(9).setBold(false);

  doc.saveAndClose();
  const tmp = DriveApp.getFileById(doc.getId());
  const pdf = tmp.getAs('application/pdf').setName(fileBase_(r) + '_履歷自傳表.pdf');
  const file = folder.createFile(pdf);
  tmp.setTrashed(true);
  return file;
}

function styleTable_(t) {
  t.setBorderColor('#000000');
  for (let i = 0; i < t.getNumRows(); i++) {
    const a = t.getCell(i, 0), b = t.getCell(i, 1);
    a.setBackgroundColor('#EEF3FA').setWidth(130);
    a.editAsText().setFontSize(10).setBold(true);
    b.editAsText().setFontSize(10).setBold(false);
  }
}

/* =========================================================
   背景合併：履歷自傳表 + 檢附資料 → 完整報名資料.pdf
   （由 setup 建立的定時觸發，每 5 分鐘執行；也可在編輯器手動執行 processQueue）
   ========================================================= */
// 背景：產生履歷自傳表 PDF、寄管理者通知；成功回傳 true（接著合併），否則 false
function makeResumeForJob_(job, key, props) {
  job.rtries = (job.rtries || 0) + 1;
  props.setProperty(key, JSON.stringify(job));
  const folder = DriveApp.getFolderById(job.folderId);
  let rec;
  try {
    rec = JSON.parse(DriveApp.getFileById(job.recId).getBlob().getDataAsString());
    rec.submittedAt = new Date(rec.submittedAt);
    const resumeFile = makeResumePdf_(rec, DriveApp.getFileById(job.photoId).getBlob(), folder);
    setCellBySerial_(job.serial, 'resume', link_(resumeFile.getUrl()));
    try { sendMails_(rec, folder, resumeFile, 'admin'); } catch (e) { console.error(e && e.stack ? e.stack : e); }
    try { DriveApp.getFileById(job.recId).setTrashed(true); } catch (e) { /* 已刪除 */ }
    job.resumeId = resumeFile.getId();
    props.setProperty(key, JSON.stringify(job));
    return true;
  } catch (err) {
    console.error('履歷自傳表產生失敗 ' + job.serial + '：' + (err && err.stack ? err.stack : err));
    if (job.rtries < 3) return false;
    setCellBySerial_(job.serial, 'resume', '產生失敗，請手動處理');
    setCellBySerial_(job.serial, 'full', '未合併（履歷自傳表產生失敗）');
    if (rec) { try { sendMails_(rec, folder, null, 'admin'); } catch (e) { /* 略過 */ } }
    props.deleteProperty(key);
    return false;
  }
}

async function processQueue() {
  const lock = LockService.getDocumentLock();          // 與送出報名用的鎖分開，不會卡住報名
  if (!lock.tryLock(1000)) return;
  try {
    const props = PropertiesService.getScriptProperties();
    const t0 = Date.now();
    let lib = null;
    const seen = {};
    for (let round = 0; round < 10; round++) {
    const all = props.getProperties();
    const keys = Object.keys(all).filter(k => /^q_/.test(k) && !seen[k]).sort();
    if (!keys.length || Date.now() - t0 > 4 * 60000) break;
    for (const k of keys) {
      seen[k] = true;
      if (Date.now() - t0 > 4 * 60000) break;           // 留時間給下一輪
      const job = JSON.parse(all[k]);
      if (!job.resumeId && !makeResumeForJob_(job, k, props)) continue;
      // 先記錄嘗試次數（若執行中途被系統中止，下次仍會計數，不會卡住後面的人）
      job.tries = (job.tries || 0) + 1;
      if (job.tries > 3) {
        setCellBySerial_(job.serial, 'full', '未合併（檢附資料 PDF 無法處理，請分別開啟履歷自傳表與檢附資料）');
        props.deleteProperty(k);
        continue;
      }
      props.setProperty(k, JSON.stringify(job));
      let result;
      try {
        const pdfFile = DriveApp.getFileById(job.pdfId);
        const mb = pdfFile.getSize() / 1048576;
        if (mb > SETTINGS.MERGE_MAX_MB) {
          result = '未合併（檢附資料 ' + mb.toFixed(1) + ' MB，請分別開啟履歷自傳表與檢附資料）';
        } else {
          lib = lib || loadPdfLib_();
          const resumeFile = DriveApp.getFileById(job.resumeId);
          const out = await lib.PDFDocument.create();
          for (const f of [resumeFile, pdfFile]) {
            const src = await lib.PDFDocument.load(new Uint8Array(f.getBlob().getBytes()), { ignoreEncryption: true });
            (await out.copyPages(src, src.getPageIndices())).forEach(p => out.addPage(p));
          }
          out.setTitle('116 PGY 甄試報名資料 ' + job.serial + ' ' + job.name);
          const bytes = await out.save();
          const blob = Utilities.newBlob(Array.from(new Int8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength)), 'application/pdf',
            [job.name, job.serial].concat(sessionTag_(job.session)).join('_') + '.pdf');
          const file = DriveApp.getFolderById(job.folderId).createFile(blob);
          result = link_(file.getUrl());
        }
      } catch (err) {
        console.error('合併失敗 ' + job.serial + '：' + (err && err.stack ? err.stack : err));
        if (job.tries < 3) continue;
        result = '未合併（檢附資料 PDF 無法讀取，可能有加密或格式問題，請分別開啟）';
      }
      setCellBySerial_(job.serial, 'full', result);
      props.deleteProperty(k);
    }
    }
  } finally {
    lock.releaseLock();
  }
}

function loadPdfLib_() {
  if (globalThis.PDFLib) return globalThis.PDFLib;
  if (typeof globalThis.setTimeout !== 'function') globalThis.setTimeout = (f) => { f(); return 0; };
  const res = UrlFetchApp.fetch(SETTINGS.PDFLIB_URL, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('下載 PDF 合併元件失敗：' + res.getResponseCode());
  (0, eval)(res.getContentText());
  return globalThis.PDFLib;
}

/* ---------- 報名查詢：序號＋E-mail 相符才回覆，只告知已收件，不回傳填寫內容 ---------- */
function lookup_(req) {
  const serial = String(req.serial || '').trim().toUpperCase().slice(0, 20);
  const email = String(req.email || '').trim().toLowerCase().slice(0, 120);
  if (!serial || !email) throw userError_('請輸入報名序號及 E-mail。');
  // 防止大量嘗試：同一序號 10 分鐘內最多查 10 次
  const cache = CacheService.getScriptCache(), ck = 'lk_' + serial;
  const n = Number(cache.get(ck) || 0) + 1;
  cache.put(ck, String(n), 600);
  if (n > 10) throw userError_('查詢次數過多，請 10 分鐘後再試。');
  const sh = sheet_(), last = sh.getLastRow();
  if (last < 2) return { found: false };
  const col = k => HEADERS.findIndex(h => h[0] === k);
  const rows = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  const row = rows.find(x => String(x[col('serial')]).replace(/^'/, '').toUpperCase() === serial &&
    String(x[col('email')]).replace(/^'/, '').trim().toLowerCase() === email);
  if (!row) return { found: false };
  const name = String(row[col('nameZh')]).replace(/^'/, '');
  const chars = [...name];
  const masked = chars.length <= 1 ? name : chars.length === 2 ? chars[0] + 'Ｏ' : chars[0] + 'Ｏ'.repeat(chars.length - 2) + chars[chars.length - 1];
  const t = row[col('submittedAt')], tz = 'Asia/Taipei';
  const time = t instanceof Date ? (Number(Utilities.formatDate(t, tz, 'yyyy')) - 1911) + Utilities.formatDate(t, tz, '.MM.dd HH:mm') : String(t);
  return { found: true, serial: String(row[col('serial')]).replace(/^'/, ''), name: masked, time: time, session: String(row[col('session')] || '').replace(/^'/, '') };
}

function setCellBySerial_(serial, key, value) {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return;
  const sc = HEADERS.findIndex(h => h[0] === 'serial') + 1, c = HEADERS.findIndex(h => h[0] === key) + 1;
  const vals = sh.getRange(2, sc, last - 1, 1).getValues();
  const i = vals.findIndex(v => String(v[0]).replace(/^'/, '') === serial);
  if (i < 0) return;
  const cell = sh.getRange(i + 2, c);
  if (/^=HYPERLINK\(/.test(value)) cell.setFormula(value); else cell.setValue(value);
}

/* =========================================================
   通知信
   ========================================================= */
function sendMails_(r, folder, resumeFile, which) {   // which：'applicant' 只寄報名者、'admin' 只寄管理者
  const esc = s => String(s || '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const admin = adminEmail_();
  if (admin && which !== 'applicant') {
    const row = (k, v) => '<tr><td style="padding:9px 14px;background:#f3f8fe;color:#0a2f5c;font-weight:700;width:120px;border-bottom:1px solid #e3ecf7;white-space:nowrap">' + k +
      '</td><td style="padding:9px 14px;color:#1b2a3d;border-bottom:1px solid #e3ecf7">' + (esc(v) || '—') + '</td></tr>';
    const btn = (url, text, solid) => '<a href="' + url + '" style="display:inline-block;margin:0 8px 8px 0;padding:10px 18px;border-radius:8px;text-decoration:none;font-weight:700;font-size:14px;' +
      (solid ? 'background:#1565c0;color:#ffffff' : 'background:#ffffff;color:#1565c0;border:1px solid #1565c0') + '">' + text + '</a>';
    const tz = 'Asia/Taipei';
    const when = (Number(Utilities.formatDate(r.submittedAt, tz, 'yyyy')) - 1911) + Utilities.formatDate(r.submittedAt, tz, '/MM/dd HH:mm');
    const warn = r.note ? '<div style="margin:0 0 16px;padding:12px 14px;border-radius:8px;background:#fff7e6;border-left:4px solid #f0a020;color:#7a4a00;font-size:14px"><b>備註：</b>' + esc(r.note) + '</div>' : '';
    MailApp.sendEmail({
      to: admin,
      subject: (/^TEST-/.test(r.serial) ? '【測試】' : '') + '【116 PGY 甄試報名】' + r.serial + '　' + r.nameZh + (r.note && !/^測試資料$/.test(r.note) ? '（' + r.note + '）' : ''),
      name: SETTINGS.SENDER_NAME,
      htmlBody:
        '<div style="background:#eef3fa;padding:24px 12px;font-family:Arial,\'Microsoft JhengHei\',sans-serif">' +
        '<div style="max-width:620px;margin:0 auto;background:#ffffff;border-radius:12px;overflow:hidden;box-shadow:0 2px 10px rgba(10,47,92,.08)">' +
        '<div style="background:#0a2f5c;padding:20px 24px;color:#ffffff">' +
        '<div style="font-size:12px;color:#9ec5f0;letter-spacing:1px">奇美醫療財團法人奇美醫院｜教學部</div>' +
        '<div style="font-size:19px;font-weight:700;margin-top:4px">116年度 PGY 醫師甄試｜新報名通知</div></div>' +
        '<div style="padding:22px 24px">' +
        '<div style="margin:0 0 14px;font-size:15px;color:#1b2a3d">收到一筆新的報名資料，報名序號 <b style="color:#1565c0;font-size:17px">' + esc(r.serial) + '</b>。</div>' + warn +
        '<table cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse;font-size:14px;border:1px solid #e3ecf7;border-radius:8px">' +
        row('姓名', r.nameZh + (r.nameEn ? '（' + r.nameEn + '）' : '')) + row('性別', r.gender) +
        row('畢業學校', [r.school, r.dept].filter(String).join('　')) + row('畢業年月', r.grad) +
        row('報考身分別', r.identity) + row('兵役狀況', r.military) + row('甄試時段', r.session) +
        row('手機', r.mobile) + row('E-mail', r.email) + row('送出時間', when) +
        '</table>' +
        '<div style="margin:20px 0 6px">' + btn(folder.getUrl(), '開啟報名資料夾', true) +
        (resumeFile ? btn(resumeFile.getUrl(), '履歷自傳表 PDF', false) : '') +
        btn(SpreadsheetApp.getActiveSpreadsheet().getUrl(), '報名總表', false) + '</div>' +
        '<div style="font-size:13px;color:#5b6b80;line-height:1.7">合併檔「姓名_序號_場次.pdf」（履歷自傳表＋檢附資料）約 1～2 分鐘內會產生於同一資料夾。<br>請至報名總表更新「審核狀態」。</div>' +
        '</div><div style="padding:12px 24px;background:#f7fafe;color:#8a99ad;font-size:12px;border-top:1px solid #e3ecf7">本信件由 116 PGY 甄試報名平台自動寄出，請勿直接回覆。</div>' +
        '</div></div>'
    });
  }
  if (which !== 'admin' && SETTINGS.SEND_APPLICANT_CONFIRMATION && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(r.email)) {
    const tz = 'Asia/Taipei';
    const when = (Number(Utilities.formatDate(r.submittedAt, tz, 'yyyy')) - 1911) + Utilities.formatDate(r.submittedAt, tz, '/MM/dd HH:mm');
    const row = (k, v) => '<tr><td style="padding:9px 14px;background:#f3f8fe;color:#0a2f5c;font-weight:700;width:110px;border-bottom:1px solid #e3ecf7;white-space:nowrap">' + k +
      '</td><td style="padding:9px 14px;color:#1b2a3d;border-bottom:1px solid #e3ecf7">' + (esc(v) || '—') + '</td></tr>';
    MailApp.sendEmail({
      to: r.email,
      subject: (/^TEST-/.test(r.serial) ? '【測試】' : '') + '奇美醫院 116年度 PGY 醫師甄試｜報名完成通知（' + r.serial + '）',
      // 純文字版本：同時提供 HTML 與純文字內容，可降低被判為垃圾郵件的機率
      body: [
        r.nameZh + ' 醫師 您好：', '',
        '感謝您報名參與奇美醫療財團法人奇美醫院 116 年度畢業後一般醫學訓練（PGY）醫師甄試，本院已收到您於本平台填寫之履歷資料及檢附資料。', '',
        '您的報名序號：' + r.serial,
        '姓名：' + r.nameZh,
        '甄試日期：116 年 1 月 24 日（星期日）',
        '甄試時段：' + (r.session || '—'),
        '送出時間：' + when, '',
        '重要提醒',
        '1. 申請人須同時於衛生福利部一般醫學訓練選配系統（https://match.mohw.gov.tw/Login）完成報名，才算完成本院甄試報名。',
        '2. 報名資料送出後即不再開放修改。', '',
        '甄試相關通知將寄送至本信箱，請留意收信。如有任何問題，請聯絡教學部 陳詩芸 教學行政管理員｜電話 06-2812811 分機 57439', '',
        '奇美醫院 教學部PGY訓練組 敬上', '',
        '本信件由系統自動寄出。請勿回信。'
      ].join('\n'),
      htmlBody:
        '<div style="background:#eef3fa;padding:24px 12px;font-family:Arial,\'Microsoft JhengHei\',sans-serif">' +
        '<div style="max-width:620px;margin:0 auto;background:#ffffff;border-radius:12px;overflow:hidden;box-shadow:0 2px 10px rgba(10,47,92,.08)">' +
        '<div style="background:#0a2f5c;padding:20px 24px;color:#ffffff">' +
        '<div style="font-size:12px;color:#9ec5f0;letter-spacing:1px">奇美醫療財團法人奇美醫院</div>' +
        '<div style="font-size:19px;font-weight:700;margin-top:4px">116年度 PGY 醫師甄試｜報名完成通知</div></div>' +
        '<div style="padding:22px 24px;font-size:15px;color:#1b2a3d;line-height:1.75">' +
        '<p style="margin:0 0 12px">' + esc(r.nameZh) + ' 醫師 您好：</p>' +
        '<p style="margin:0 0 16px">感謝您報名參與奇美醫療財團法人奇美醫院 116 年度畢業後一般醫學訓練（PGY）醫師甄試，本院已收到您於本平台填寫之履歷資料及檢附資料。</p>' +
        '<div style="margin:0 0 18px;padding:14px 16px;border-radius:10px;background:#eaf3fd;text-align:center">' +
        '<div style="font-size:13px;color:#5b6b80">您的報名序號</div>' +
        '<div style="font-size:24px;font-weight:800;color:#1565c0;letter-spacing:1px">' + esc(r.serial) + '</div></div>' +
        '<table cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse;font-size:14px;border:1px solid #e3ecf7">' +
        row('姓名', r.nameZh) + row('甄試日期', '116 年 1 月 24 日（星期日）') + row('甄試時段', r.session) + row('送出時間', when) +
        '</table>' +
        '<div style="margin:18px 0 0;padding:12px 14px;border-radius:8px;background:#fff7e6;border-left:4px solid #f0a020;color:#7a4a00;font-size:14px;line-height:1.75">' +
        '<b>重要提醒</b><br>' +
        '1. 申請人須同時於衛生福利部一般醫學訓練選配系統（<a href="https://match.mohw.gov.tw/Login" style="color:#1565c0">match.mohw.gov.tw</a>）完成報名，才算完成本院甄試報名。<br>' +
        '2. 報名資料送出後即不再開放修改。</div>' +
        '<p style="margin:16px 0 0;font-size:14px;color:#3a4a5e">甄試相關通知將寄送至本信箱，請留意收信。如有任何問題，請聯絡教學部 陳詩芸 教學行政管理員｜電話 06-2812811 分機 57439</p>' +
        '<p style="margin:16px 0 0">奇美醫院 教學部PGY訓練組 敬上</p></div>' +
        '<div style="padding:12px 24px;background:#f7fafe;color:#8a99ad;font-size:12px;border-top:1px solid #e3ecf7">本信件由系統自動寄出。請勿回信。</div>' +
        '</div></div>'
    });
  }
}

/* =========================================================
   工具函式
   ========================================================= */
function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SETTINGS.SHEET_NAME);
  if (sh && sh.getLastRow() > 0) {
    // 欄位與本版不同（舊版程式建立的總表）：舊表改名保留，另建新表
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    if (head.join('|') !== HEADERS.map(h => h[1]).join('|')) {
      sh.setName(SETTINGS.SHEET_NAME + '_舊版_' + Utilities.formatDate(new Date(), 'Asia/Taipei', 'MMdd_HHmm'));
      sh = null;
    }
  }
  if (!sh) sh = ss.insertSheet(SETTINGS.SHEET_NAME, 0);
  if (sh.getLastRow() === 0) {
    const n = HEADERS.length;
    sh.getRange(1, 1, 1, n).setValues([HEADERS.map(h => h[1])])
      .setFontWeight('bold').setBackground('#0d3d75').setFontColor('#ffffff').setVerticalAlignment('middle');
    sh.setFrozenRows(1);
    sh.setFrozenColumns(2);
    sh.setRowHeight(1, 32);
    sh.getRange(2, 1, sh.getMaxRows() - 1, n).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP).setVerticalAlignment('top');
    const statusCol = HEADERS.findIndex(h => h[0] === 'status') + 1;
    sh.getRange(2, statusCol, sh.getMaxRows() - 1, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(STATUS_OPTIONS, true).setAllowInvalid(false).build());
    sh.getRange(2, HEADERS.findIndex(h => h[0] === 'submittedAt') + 1, sh.getMaxRows() - 1, 1).setNumberFormat('yyyy/mm/dd hh:mm');
    HEADERS.forEach((h, i) => sh.setColumnWidth(i + 1, /^bio/.test(h[0]) ? 260 : /addr|note|identity|military|relative|father|mother|spouse/.test(h[0]) ? 200 : 110));
  }
  return sh;
}

function rootFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('rootFolderId');
  if (id) { try { const f0 = DriveApp.getFolderById(id); if (!f0.isTrashed()) return f0; } catch (e) { /* 已被刪除則重建 */ } }
  const lock = LockService.getDocumentLock();   // 避免同時執行時重複建立資料夾
  lock.waitLock(20000);
  try {
    const again = props.getProperty('rootFolderId');
    if (again && again !== id) return DriveApp.getFolderById(again);
    const same = DriveApp.getRootFolder().getFoldersByName(SETTINGS.ROOT_FOLDER_NAME);
    const f = same.hasNext() ? same.next() : DriveApp.createFolder(SETTINGS.ROOT_FOLDER_NAME);
    props.setProperty('rootFolderId', f.getId());
    return f;
  } finally { lock.releaseLock(); }
}

function createSession_(folderId, name, mime, size, origin) {
  const headers = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': mime, 'X-Upload-Content-Length': String(size) };
  if (origin) headers.Origin = origin;   // 允許報名網頁直接上傳（CORS）
  const opt = {
    method: 'post',
    contentType: 'application/json; charset=UTF-8',
    payload: JSON.stringify({ name: name, parents: [folderId], mimeType: mime }),
    headers: headers,
    muteHttpExceptions: true
  };
  let res;
  try { res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true', opt); }
  catch (e) {   // 若不允許帶 Origin，改用一般方式（網頁會走分段上傳）
    if (!origin) throw e;
    delete headers.Origin;
    res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true', opt);
  }
  const h = res.getAllHeaders();
  const loc = h['Location'] || h['location'];
  if (res.getResponseCode() !== 200 || !loc) throw new Error('建立上傳工作階段失敗：' + res.getResponseCode() + ' ' + res.getContentText());
  return loc;
}

function checkWindow_(req, allowGrace) {
  if (isTest_(req)) return;
  const now = Date.now();
  if (now < new Date(SETTINGS.OPEN_AT).getTime()) throw userError_('履歷填寫尚未開放，將於 115 年 12 月 18 日（星期五）09:00 開放。');
  const end = new Date(SETTINGS.DEADLINE).getTime() + (allowGrace ? SETTINGS.GRACE_MINUTES * 60000 : 0);
  if (now >= end) throw userError_('院內履歷收件已於 116 年 1 月 12 日（星期二）中午 12:00 截止。');
}

function adminEmail_() { return PropertiesService.getScriptProperties().getProperty('ADMIN_EMAIL') || SETTINGS.ADMIN_EMAIL || ''; }
function testKey_() { return PropertiesService.getScriptProperties().getProperty('TEST_KEY') || SETTINGS.TEST_KEY || ''; }
function isTest_(req) { const k = testKey_(); return !!k && req.testKey === k; }
function saveSess_(t, s) { CacheService.getScriptCache().put('s_' + t, JSON.stringify(s), 21600); }
function saveFile_(t, kind, st) { CacheService.getScriptCache().put('s_' + t + '_' + kind, JSON.stringify(st), 21600); }
function loadFile_(t, kind) {
  const v = t && CacheService.getScriptCache().get('s_' + t + '_' + kind);
  if (!v) throw userError_('上傳工作階段已逾時，請重新按「確認送出報名」。');
  return JSON.parse(v);
}
function loadSess_(t) {
  const v = t && CacheService.getScriptCache().get('s_' + t);
  if (!v) throw userError_('上傳工作階段已逾時，請重新按「確認送出報名」。');
  return JSON.parse(v);
}
function clean_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, max || 3000); }
function fileSafe_(s) { return String(s || '').replace(/[\\/:*?"<>|]/g, '').trim(); }
function link_(url) { return '=HYPERLINK("' + url + '","開啟")'; }
function userError_(msg) { const e = new Error(msg); e.userMessage = msg; return e; }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
