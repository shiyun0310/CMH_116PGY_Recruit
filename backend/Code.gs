/**
 * 奇美醫療財團法人奇美醫院 116 年度 PGY 甄試報名平台 — 收件程式（Google Apps Script）
 *
 * 功能：
 *   1. 接收報名網頁送出的資料，寫入本試算表「報名總表」（每人一列）
 *   2. 照片與檢附資料 PDF 存到 Google 雲端硬碟（每位報名者一個資料夾），大檔案分段上傳
 *   3. 自動產生「履歷自傳表 PDF」（含照片），存入同一資料夾
 *   4. （選用，目前關閉）寄送新報名通知給教學部、報名完成確認信給報名者
 *   5. 伺服器端再檢查一次截止時間
 *
 * 設定方式請見 backend/README.md。一般只需要修改下方 SETTINGS。
 */

const SETTINGS = {
  ADMIN_EMAIL: '',                       // 新報名通知教學部：目前不寄（如日後需要，填入信箱即可）
  SEND_APPLICANT_CONFIRMATION: false,    // 是否寄「報名完成確認信」給報名者：目前不寄（改成 true 即可開啟）
  REPLY_TO: 'cmhm4240@chimei.org.tw',    // 報名者回覆確認信時寄到哪裡
  SENDER_NAME: '奇美醫院教學部',

  DEADLINE: '2027-01-07T17:00:00+08:00', // 截止：116/01/07（四）17:00
  GRACE_MINUTES: 60,                     // 截止前已開始上傳者，允許完成上傳的寬限時間

  TEST_KEY: '',                          // 測試密碼（選填）：建議改在「專案設定 → 指令碼屬性」新增 TEST_KEY，此處留空即可
                                         // 網址加上 ?test=密碼 送出的資料會標示為測試（序號 TEST-xxx）

  SHEET_NAME: '報名總表',
  ROOT_FOLDER_NAME: '116 PGY 報名資料',
  SERIAL_PREFIX: 'PGY116-',
  PHOTO_MAX_MB: 5,
  PDF_MAX_MB: 50,
  CHUNK_BYTES: 4 * 1024 * 1024,          // 每段上傳大小（須為 256KB 的倍數）
  CONTACT: '教學部 陳詩芸 教學行政管理員｜電話 06-2812811 分機 57439｜信箱 cmhm4240@chimei.org.tw'
};

/* 試算表欄位（順序即欄位順序） */
const HEADERS = [
  ['serial', '報名序號'], ['nameZh', '姓名'], ['submittedAt', '送出時間'], ['status', '審核狀態'], ['note', '備註'],
  ['resume', '履歷自傳表'], ['pdf', '檢附資料'], ['photo', '照片'], ['folder', '資料夾'],
  ['nameEn', '英文姓名'], ['gender', '性別'], ['marital', '婚姻'], ['birth', '出生日（民國）'], ['birthplace', '出生地'], ['idNo', '身分證字號'],
  ['mobile', '手機'], ['email', 'E-mail'], ['telContact', '連絡電話'], ['telHome', '戶籍電話'], ['addrMail', '通訊地址'], ['addrHome', '戶籍地址'],
  ['father', '父親'], ['mother', '母親'], ['spouse', '配偶'], ['relative', '親屬在本院服務'],
  ['school', '畢業學校'], ['dept', '科系'], ['grad', '畢業年月（民國）'], ['years', '年制'], ['trainType', '訓練制度'], ['internHosp', '實習醫院'], ['publicFunded', '公費生'],
  ['military', '兵役狀況'], ['identity', '身分別'], ['session', '甄選時段'],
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
  // 測試建立文件（產生履歷自傳表需要）
  const d = DocumentApp.create('_設定測試'); DriveApp.getFileById(d.getId()).setTrashed(true);
  console.log('設定完成。資料夾：' + root.getUrl());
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
    else if (req.action === 'finish') out = finish_(req);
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
  const sess = {
    folderId: folder.getId(),
    test: isTest_(req),
    files: {
      photo: { url: createSession_(folder.getId(), '照片_' + name + '.' + ext, photo.type, photo.size), size: photo.size, mime: photo.type, received: 0, fileId: '' },
      pdf: { url: createSession_(folder.getId(), '檢附資料_' + name + '.pdf', 'application/pdf', pdf.size), size: pdf.size, mime: 'application/pdf', received: 0, fileId: '' }
    }
  };
  saveSess_(token, sess);
  return { token: token, chunkSize: SETTINGS.CHUNK_BYTES };
}

/* ---------- 2. 分段上傳 ---------- */
function chunk_(req) {
  const sess = loadSess_(req.token);
  const f = sess.files[req.kind];
  if (!f) throw userError_('檔案類別錯誤。');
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
  saveSess_(req.token, sess);
  return { received: f.received, done: !!f.fileId };
}

/* ---------- 3. 完成：寫入試算表、產生履歷自傳表、寄信 ---------- */
function finish_(req) {
  checkWindow_(req, true);
  const sess = loadSess_(req.token);
  if (!sess.files.photo.fileId || !sess.files.pdf.fileId) throw userError_('檔案尚未上傳完成，請重新按「確認送出報名」。');
  const r = buildRecord_(req.data || {});
  if (!r.nameZh || !r.idNo || !r.email) throw userError_('必填資料不完整，請檢查後再送出。');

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
    r.serial = (sess.test ? 'TEST-' : SETTINGS.SERIAL_PREFIX) + ('00' + n).slice(-3);

    const notes = [];
    if (sess.test) notes.push('測試資料');
    const last = sh.getLastRow();
    if (last > 1) {
      const ids = sh.getRange(2, col('idNo'), last - 1, 1).getValues();
      const serials = sh.getRange(2, col('serial'), last - 1, 1).getValues();
      const prev = [];
      const plain = x => String(x).replace(/^'/, '');
      ids.forEach((v, i) => {
        const sn = plain(serials[i][0]);
        if (plain(v[0]).toUpperCase() === r.idNo && (sess.test || !/^TEST-/.test(sn))) prev.push(sn); // 正式報名不與測試資料比對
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

    row = last + 1;
    sh.getRange(row, 1, 1, HEADERS.length).setValues([HEADERS.map(h => cellValue_(h[0], r[h[0]]))]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  folder.setName(r.serial + '_' + fileSafe_(r.nameZh));

  // 履歷自傳表 PDF
  let resumeFile = null;
  try {
    resumeFile = makeResumePdf_(r, photoFile.getBlob(), folder);
    sh.getRange(row, col('resume')).setFormula(link_(resumeFile.getUrl()));
  } catch (err) {
    console.error(err && err.stack ? err.stack : err);
    sh.getRange(row, col('resume')).setValue('產生失敗，請手動處理');
  }

  // 通知信
  try { sendMails_(r, folder, resumeFile); } catch (err) { console.error(err && err.stack ? err.stack : err); }

  CacheService.getScriptCache().remove('s_' + req.token);
  return { serial: r.serial };
}

/* =========================================================
   資料整理
   ========================================================= */
function buildRecord_(d) {
  const v = k => clean_(d[k], 3000);
  const r = {};
  ['nameZh', 'nameEn', 'gender', 'marital', 'birthplace', 'mobile', 'email', 'telContact', 'telHome', 'addrMail', 'addrHome',
    'school', 'dept', 'trainType', 'internHosp', 'publicFunded', 'session', 'bioHosp'].forEach(k => r[k] = v(k));
  ESSAYS.forEach(e => r[e[0]] = v(e[0]));
  r.idNo = v('idNo').toUpperCase();
  r.birth = v('birthY') ? v('birthY') + ' 年 ' + v('birthM') + ' 月 ' + v('birthD') + ' 日' : '';
  r.grad = v('gradY') ? v('gradY') + ' 年 ' + v('gradM') + ' 月' : '';
  r.years = v('years') ? (isNaN(v('years')) ? v('years') : v('years') + ' 年制') : '';
  const person = (n, j, o) => [v(n), v(j) && '職業：' + v(j), v(o) && '服務單位：' + v(o)].filter(String).join('　');
  r.father = person('fatherName', 'fatherJob', 'fatherOrg');
  r.mother = person('motherName', 'motherJob', 'motherOrg');
  r.spouse = r.marital === '已婚' ? person('spouseName', 'spouseJob', 'spouseOrg') : '';
  r.relative = v('relative') === '有'
    ? '有｜關係：' + v('relRelation') + '　親等：' + v('relDegree') + '　單位：' + v('relUnit') + '　姓名：' + v('relName')
    : v('relative');
  if (r.gender === '女') r.military = '（女性免填）';
  else {
    let m = [v('birthGroup'), v('military')].filter(String).join('／');
    if (v('military') === '現役' && v('dischargeDate')) m += '（預計退伍：' + v('dischargeDate') + '）';
    if (/體位判定中|其他/.test(v('military')) && v('militaryNote')) m += '：' + v('militaryNote');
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
  if (/^=HYPERLINK\(/.test(s) && /^(resume|pdf|photo|folder)$/.test(key)) return s;
  return s ? "'" + s : '';   // 一律以文字存入：保留手機開頭的 0，並避免被當成公式
}

/* =========================================================
   履歷自傳表 PDF（以 Google 文件產生後轉 PDF）
   ========================================================= */
function makeResumePdf_(r, photoBlob, folder) {
  const doc = DocumentApp.create('履歷自傳表_暫存_' + r.serial);
  const body = doc.getBody();
  body.setMarginTop(36).setMarginBottom(36).setMarginLeft(40).setMarginRight(40);
  const center = DocumentApp.HorizontalAlignment.CENTER;
  const dash = s => s ? String(s) : '—';

  const title = (p, size) => { p.setAlignment(center); p.editAsText().setFontSize(size).setBold(true); return p; };
  title(body.getParagraphs()[0].setText('116年度奇美醫院二年期醫師畢業後一般醫學訓練甄選'), 13);
  title(body.appendParagraph('履 歷 表'), 18);

  const t1 = body.appendTable([
    ['照片', ' '],
    ['報名序號', r.serial],
    ['應徵科別', '一般科PGY醫師'],
    ['姓名', r.nameZh + (r.nameEn ? '（' + r.nameEn + '）' : '')],
    ['性別／婚姻', dash(r.gender) + '／' + dash(r.marital)],
    ['出生日（民國）', dash(r.birth)],
    ['出生地', dash(r.birthplace)],
    ['身分證字號', dash(r.idNo)],
    ['通訊地址', dash(r.addrMail)],
    ['戶籍地址', dash(r.addrHome)],
    ['連絡電話／戶籍電話', dash(r.telContact) + '／' + dash(r.telHome)],
    ['手機', dash(r.mobile)],
    ['E-mail', dash(r.email)],
    ['父親', dash(r.father)],
    ['母親', dash(r.mother)],
    ['配偶', dash(r.spouse)],
    ['親屬在本院服務', dash(r.relative)],
    ['畢業學校／科系', dash(r.school) + '　' + dash(r.dept)],
    ['畢業年月／年制', dash(r.grad) + '／' + dash(r.years)],
    ['訓練制度', dash(r.trainType)],
    ['實習醫院', dash(r.internHosp)],
    ['公費生', dash(r.publicFunded)],
    ['兵役狀況', dash(r.military)],
    ['身分別', dash(r.identity)],
    ['甄選時段', r.session ? '116 年 1 月 24 日（日）' + r.session : '—']
  ]);
  styleTable_(t1);
  const img = t1.getCell(0, 1).getChild(0).asParagraph().appendInlineImage(photoBlob);
  const w = img.getWidth(), h = img.getHeight();
  img.setWidth(90).setHeight(Math.round(h * 90 / w));

  body.appendParagraph('本人聲明依誠信原則確實填寫資料，並願意接受貴院查證；如有虛偽陳述，願無條件接受取消錄取資格。（已於線上勾選同意）')
    .editAsText().setFontSize(9).setBold(false);
  body.appendPageBreak();

  title(body.appendParagraph('116年度奇美醫院二年期醫師畢業後一般醫學訓練甄選'), 13);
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
  const pdf = tmp.getAs('application/pdf').setName('履歷自傳表_' + fileSafe_(r.nameZh) + '.pdf');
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
   通知信
   ========================================================= */
function sendMails_(r, folder, resumeFile) {
  const esc = s => String(s || '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  if (SETTINGS.ADMIN_EMAIL) {
    MailApp.sendEmail({
      to: SETTINGS.ADMIN_EMAIL,
      subject: '【116 PGY 新報名】' + r.serial + ' ' + r.nameZh + (r.note ? '（' + r.note + '）' : ''),
      name: SETTINGS.SENDER_NAME,
      htmlBody:
        '<p>收到一筆新報名：</p><ul>' +
        '<li>報名序號：' + esc(r.serial) + '</li><li>姓名：' + esc(r.nameZh) + '</li>' +
        '<li>畢業學校：' + esc(r.school + ' ' + r.dept) + '</li><li>身分別：' + esc(r.identity) + '</li>' +
        '<li>甄選時段：' + esc(r.session) + '</li>' + (r.note ? '<li>備註：' + esc(r.note) + '</li>' : '') + '</ul>' +
        '<p><a href="' + folder.getUrl() + '">開啟報名資料夾</a>' +
        (resumeFile ? '｜<a href="' + resumeFile.getUrl() + '">履歷自傳表</a>' : '') +
        '｜<a href="' + SpreadsheetApp.getActiveSpreadsheet().getUrl() + '">報名總表</a></p>'
    });
  }
  if (SETTINGS.SEND_APPLICANT_CONFIRMATION && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(r.email)) {
    MailApp.sendEmail({
      to: r.email,
      subject: '奇美醫院 116 年度 PGY 甄試報名完成通知（' + r.serial + '）',
      name: SETTINGS.SENDER_NAME,
      replyTo: SETTINGS.REPLY_TO,
      htmlBody:
        '<p>' + esc(r.nameZh) + ' 您好：</p>' +
        '<p>感謝您報名奇美醫療財團法人奇美醫院 116 年度畢業後一般醫學訓練（PGY）甄試，本院已收到您的報名資料。</p>' +
        '<p><b>報名序號：' + esc(r.serial) + '</b><br>甄試日期：116 年 1 月 24 日（星期日）' + (r.session ? '，您選擇的時段：' + esc(r.session) : '') + '</p>' +
        '<p>提醒您：須同時於衛生福利部一般醫學訓練選配系統（https://match.mohw.gov.tw/Login）完成報名，才算完成甄試報名。</p>' +
        '<p>如有任何問題，請聯絡' + esc(SETTINGS.CONTACT) + '。</p>' +
        '<p>奇美醫院 教學部 敬上</p><p style="color:#888;font-size:12px">本信件由系統自動寄出。</p>'
    });
  }
}

/* =========================================================
   工具函式
   ========================================================= */
function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SETTINGS.SHEET_NAME);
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
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* 已被刪除則重建 */ } }
  const f = DriveApp.createFolder(SETTINGS.ROOT_FOLDER_NAME);
  props.setProperty('rootFolderId', f.getId());
  return f;
}

function createSession_(folderId, name, mime, size) {
  const res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true', {
    method: 'post',
    contentType: 'application/json; charset=UTF-8',
    payload: JSON.stringify({ name: name, parents: [folderId], mimeType: mime }),
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': mime, 'X-Upload-Content-Length': String(size) },
    muteHttpExceptions: true
  });
  const h = res.getAllHeaders();
  const loc = h['Location'] || h['location'];
  if (res.getResponseCode() !== 200 || !loc) throw new Error('建立上傳工作階段失敗：' + res.getResponseCode() + ' ' + res.getContentText());
  return loc;
}

function checkWindow_(req, allowGrace) {
  if (isTest_(req)) return;
  const now = Date.now();
  const end = new Date(SETTINGS.DEADLINE).getTime() + (allowGrace ? SETTINGS.GRACE_MINUTES * 60000 : 0);
  if (now >= end) throw userError_('報名已於 116 年 1 月 7 日（星期四）17:00 截止。');
}

function testKey_() { return PropertiesService.getScriptProperties().getProperty('TEST_KEY') || SETTINGS.TEST_KEY || ''; }
function isTest_(req) { const k = testKey_(); return !!k && req.testKey === k; }
function saveSess_(t, s) { CacheService.getScriptCache().put('s_' + t, JSON.stringify(s), 21600); }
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
