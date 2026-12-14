/**
 * 劇繪 AI 實驗室｜五科共備鷹架 — Google Apps Script 後端
 *
 * 試算表會自動建立兩個工作表：
 *   「修改紀錄」：每次儲存都新增一列，保留完整歷程
 *   「最新版本」：每個欄位只保留最新一筆，作為送審版本
 *
 * 兩種使用方式（擇一即可）：
 *   A. 網頁由 GAS 提供（建議）：把 index.html 的內容貼到專案中名為 Index 的 HTML 檔，
 *      部署後直接開啟網頁應用程式網址即可，不必設定網址。
 *   B. 網頁放在其他地方：在 index.html 的 GAS_URL 填入部署後的 /exec 網址，
 *      網頁會用 doGet / doPost 讀寫。
 */

const SHEET_LOG = '修改紀錄';
const SHEET_LATEST = '最新版本';
const HEADERS = ['時間', '老師', '科目', '欄位代碼', '區塊', '欄位名稱', '內容', '狀態', '備註'];
const SUBJECT_NAMES = { host: '主持人', chinese: '國文', info: '資訊科技', civics: '公民', arts: '表演藝術', scout: '童軍' };

/* ---------- 試算表 ---------- */
function getSpreadsheet_() {
  // 若此專案是從試算表「擴充功能 > Apps Script」建立，會直接使用該試算表。
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  // 否則第一次執行時自動建立一份新的試算表，並記住它的 ID。
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID');
  if (!id) {
    id = SpreadsheetApp.create('劇繪AI實驗室_共備紀錄').getId();
    props.setProperty('SHEET_ID', id);
  }
  return SpreadsheetApp.openById(id);
}

function getSheet_(name) {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#dff1ff');
    sh.setColumnWidth(7, 480);
  }
  return sh;
}

/** 第一次部署前可手動執行一次，建立工作表並授權。 */
function setup() {
  getSheet_(SHEET_LOG);
  getSheet_(SHEET_LATEST);
  Logger.log('試算表網址：' + getSpreadsheet_().getUrl());
}

/* ---------- 網頁進入點 ---------- */
function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  try {
    if (action === 'latest') return json_(getLatest());
    if (action === 'history') return json_(getHistory(e.parameter.field));
    if (action === 'ping') return json_({ ok: true });
  } catch (err) {
    // 出錯也回傳 JSON，避免瀏覽器只看到 CORS 錯誤
    return json_({ ok: false, error: String(err) });
  }
  // 沒有 action：提供網頁本身（方式 A）
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('劇繪 AI 實驗室｜五科共備鷹架')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    return json_(saveRecords(payload));
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 讀寫（google.script.run 也呼叫這些函式） ---------- */
function saveRecords(payload) {
  if (!payload || !payload.teacher || !Array.isArray(payload.items)) {
    return { ok: false, error: '資料格式不正確' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const now = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm:ss');
    const subject = String(payload.subject || '');
    const rows = payload.items.map(function (it) {
      return [now, String(payload.teacher), subject, String(it.fieldId), String(it.section || ''),
              String(it.label || ''), String(it.content || ''), String(it.status || ''), String(it.note || '')];
    });
    if (!rows.length) return { ok: true, saved: 0 };

    // 1) 修改紀錄：全部新增
    const log = getSheet_(SHEET_LOG);
    log.getRange(log.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);

    // 2) 最新版本：依欄位代碼更新或新增
    const latest = getSheet_(SHEET_LATEST);
    const last = latest.getLastRow();
    const ids = last > 1 ? latest.getRange(2, 4, last - 1, 1).getValues().map(function (r) { return r[0]; }) : [];
    rows.forEach(function (row) {
      const idx = ids.indexOf(row[3]);
      if (idx >= 0) {
        latest.getRange(idx + 2, 1, 1, HEADERS.length).setValues([row]);
      } else {
        latest.appendRow(row);
        ids.push(row[3]);
      }
    });
    return { ok: true, saved: rows.length, time: now };
  } finally {
    lock.releaseLock();
  }
}

function getLatest() {
  const sh = getSheet_(SHEET_LATEST);
  const last = sh.getLastRow();
  if (last < 2) return { ok: true, data: [] };
  const values = sh.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues();
  return { ok: true, data: values.map(rowToObj_) };
}

function getHistory(fieldId) {
  const sh = getSheet_(SHEET_LOG);
  const last = sh.getLastRow();
  if (last < 2) return { ok: true, data: [] };
  const values = sh.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues();
  const data = values.filter(function (r) { return r[3] === fieldId; }).map(rowToObj_).reverse();
  return { ok: true, data: data };
}

function rowToObj_(r) {
  return { time: r[0], teacher: r[1], subject: r[2], fieldId: r[3], section: r[4], label: r[5], content: r[6], status: r[7], note: r[8] };
}

/* ---------- 選用：在試算表加上選單，一鍵查看各科進度 ---------- */
function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu('劇繪實驗室').addItem('統計各科確認進度', 'summarize').addToUi();
  } catch (e) { /* 不是從試算表開啟時略過 */ }
}

function summarize() {
  const data = getLatest().data;
  const counts = {};
  data.forEach(function (d) {
    const k = SUBJECT_NAMES[d.subject] || d.subject;
    counts[k] = counts[k] || { 沿用範例: 0, 已修改: 0, 待討論: 0 };
    if (counts[k][d.status] !== undefined) counts[k][d.status]++;
  });
  const lines = Object.keys(counts).map(function (k) {
    const c = counts[k];
    return k + '：沿用 ' + c['沿用範例'] + '、修改 ' + c['已修改'] + '、待討論 ' + c['待討論'];
  });
  SpreadsheetApp.getUi().alert(lines.join('\n') || '尚無資料');
}
