/**
 * 2027 攝影場景排程 — Google Apps Script 版
 *
 * 第一次使用：在編輯器選 setup 函式 → 執行 → 授權 → 到「執行記錄」複製試算表網址。
 * 之後：部署 → 新增部署作業 → 網頁應用程式。
 */

var PLAN_SHEET = '排程';
var PHOTO_SHEET = '照片';
var STUDIOS = [
  {id: 's1f1', name: '店一一樓'},
  {id: 's1f2', name: '店一二樓'},
  {id: 's2', name: '店二'}
];

var SEED_PLAN = [
  ['2026-08-11', '換秋季＆中秋場景', '秋季場景', '2026-08-12', '2027-02-16', ''],
  ['2026-10-13', '換冬季聖誕景', '冬季聖誕景', '2026-10-13', '2027-01-05', ''],
  ['2026-12-09', '佈置新年景（移動式）', '新年景', '2026-12-10', '2027-02-20', ''],
  ['2027-02-17', '換春季＆母親節場景', '春季＋母親節場景', '2027-02-18', '2027-08-10', ''],
  ['2027-05-12', '換夏季場景', '夏季場景', '2027-05-13', '2027-10-06', ''],
  ['2027-06-08', '佈置情人節場景（移動式）', '情人節場景', '2027-06-09', '2027-10-06', ''],
  ['2027-08-11', '換秋季＆中秋場景', '秋季＋中秋場景', '2027-08-12', '2028-01-10', ''],
  ['2027-10-07', '換冬季聖誕景', '冬季聖誕景', '2027-10-08', '2028-01-04', ''],
  ['2027-12-08', '佈置新年景（移動式）', '新年景', '2027-12-09', '2028-02-09', '2028 春節較早（1/26），新年景提前佈置'],
  ['', '換春季場景', '春季場景', '2028-01-12', '', '2028 年 2 月，日期待確認']
];

/* ---------- 一次性設定 ---------- */
function setup() {
  var props = PropertiesService.getScriptProperties();

  var ss;
  var ssId = props.getProperty('SHEET_ID');
  if (ssId) {
    ss = SpreadsheetApp.openById(ssId);
  } else {
    ss = SpreadsheetApp.create('2027 攝影場景排程資料');
    props.setProperty('SHEET_ID', ss.getId());
  }

  var plan = ss.getSheetByName(PLAN_SHEET) || ss.insertSheet(PLAN_SHEET);
  if (plan.getLastRow() === 0) {
    var head = [['換景日', '換景內容', '場景（客人可拍）', '可拍起日', '可拍迄日', '備註']];
    plan.getRange(1, 1, 1, 6).setValues(head).setFontWeight('bold');
    plan.getRange(2, 1, SEED_PLAN.length, 6).setNumberFormat('@').setValues(SEED_PLAN);
    plan.setFrozenRows(1);
    plan.autoResizeColumns(1, 6);
  }

  var photo = ss.getSheetByName(PHOTO_SHEET) || ss.insertSheet(PHOTO_SHEET);
  if (photo.getLastRow() === 0) {
    photo.getRange(1, 1, 1, 6)
      .setValues([['id', 'studio', 'sceneKey', 'note', 'createdMs', 'fileId']])
      .setFontWeight('bold');
    photo.setFrozenRows(1);
  }
  var def = ss.getSheetByName('Sheet1') || ss.getSheetByName('工作表1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);

  if (!props.getProperty('FOLDER_ID')) {
    var folder = DriveApp.createFolder('2027 攝影場景照片');
    props.setProperty('FOLDER_ID', folder.getId());
  }

  Logger.log('試算表：' + ss.getUrl());
  Logger.log('照片資料夾：https://drive.google.com/drive/folders/' + props.getProperty('FOLDER_ID'));
}

/* ---------- 網頁入口 ---------- */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('2027 攝影場景排程')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- 讀取 ---------- */
function getData() {
  var ss = openSheet_();
  return {plan: readPlan_(ss), photos: readPhotos_(ss), studios: STUDIOS};
}

function cellDate_(v) {
  if (v === '' || v === null || v === undefined) return null;
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, 'Asia/Taipei', 'yyyy-MM-dd');
  }
  var s = String(v).trim().replace(/\//g, '-');
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (!m) return null;
  return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
}

function readPlan_(ss) {
  var sh = ss.getSheetByName(PLAN_SHEET);
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var rows = sh.getRange(2, 1, n, 6).getValues();
  var out = [];
  rows.forEach(function (r) {
    if (!r[1] && !r[2]) return;
    var item = {
      date: cellDate_(r[0]),
      title: String(r[1]),
      scene: String(r[2]),
      start: cellDate_(r[3]),
      end: cellDate_(r[4])
    };
    if (r[5]) item.note = String(r[5]);
    out.push(item);
  });
  return out;
}

function readPhotos_(ss) {
  var sh = ss.getSheetByName(PHOTO_SHEET);
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 6).getValues().map(function (r) {
    return {
      id: String(r[0]), studio: String(r[1]), sceneKey: cellDate_(r[2]) || '',
      note: String(r[3]), createdMs: Number(r[4]) || 0, fileId: String(r[5]),
      src: 'https://drive.google.com/thumbnail?id=' + r[5] + '&sz=w900'
    };
  });
}

/* ---------- 編輯 ---------- */
function uploadPhoto(studio, sceneKey, note, dataUrl) {
  if (!STUDIOS.some(function (s) { return s.id === studio; })) throw new Error('棚別錯誤');
  var m = String(dataUrl).match(/^data:image\/(jpeg|png|webp);base64,([A-Za-z0-9+\/=]+)$/);
  if (!m) throw new Error('圖片格式不支援');

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var props = PropertiesService.getScriptProperties();
    var id = 'p' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
    var blob = Utilities.newBlob(Utilities.base64Decode(m[2]), 'image/' + m[1], id + '.' + (m[1] === 'jpeg' ? 'jpg' : m[1]));
    var file = DriveApp.getFolderById(props.getProperty('FOLDER_ID')).createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    var sh = openSheet_().getSheetByName(PHOTO_SHEET);
    sh.getRange(sh.getLastRow() + 1, 1, 1, 6).setNumberFormat('@')
      .setValues([[id, studio, sceneKey || '', String(note || '').slice(0, 200), String(Date.now()), file.getId()]]);
    return id;
  } finally {
    lock.releaseLock();
  }
}

function replacePhoto(id, dataUrl) {
  var m = String(dataUrl).match(/^data:image\/(jpeg|png|webp);base64,([A-Za-z0-9+\/=]+)$/);
  if (!m) throw new Error('圖片格式不支援');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = openSheet_().getSheetByName(PHOTO_SHEET);
    var n = sh.getLastRow() - 1;
    if (n < 1) throw new Error('找不到這張照片');
    var rows = sh.getRange(2, 1, n, 6).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]) !== String(id)) continue;
      var folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
      var blob = Utilities.newBlob(Utilities.base64Decode(m[2]), 'image/' + m[1], id + '-' + Date.now() + '.' + (m[1] === 'jpeg' ? 'jpg' : m[1]));
      var file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      sh.getRange(i + 2, 6).setNumberFormat('@').setValue(file.getId());
      try { DriveApp.getFileById(rows[i][5]).setTrashed(true); } catch (e) {}
      return file.getId();
    }
    throw new Error('找不到這張照片（可能已被刪除，請重新整理）');
  } finally {
    lock.releaseLock();
  }
}

function updatePhoto(id, studio, sceneKey, note, dataUrl) {
  if (!STUDIOS.some(function (s) { return s.id === studio; })) throw new Error('棚別錯誤');
  var m = null;
  if (dataUrl) {
    m = String(dataUrl).match(/^data:image\/(jpeg|png|webp);base64,([A-Za-z0-9+\/=]+)$/);
    if (!m) throw new Error('圖片格式不支援');
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = openSheet_().getSheetByName(PHOTO_SHEET);
    var n = sh.getLastRow() - 1;
    if (n < 1) throw new Error('找不到這張照片');
    var rows = sh.getRange(2, 1, n, 6).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]) !== String(id)) continue;
      var fileId = rows[i][5];
      if (m) {
        var folder = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
        var blob = Utilities.newBlob(Utilities.base64Decode(m[2]), 'image/' + m[1], id + '-' + Date.now() + '.' + (m[1] === 'jpeg' ? 'jpg' : m[1]));
        var file = folder.createFile(blob);
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {}
        fileId = file.getId();
      }
      sh.getRange(i + 2, 2, 1, 5).setNumberFormat('@')
        .setValues([[studio, sceneKey || '', String(note || '').slice(0, 200), String(rows[i][4]), fileId]]);
      return;
    }
    throw new Error('找不到這張照片（可能已被刪除，請重新整理）');
  } finally {
    lock.releaseLock();
  }
}

function deletePhoto(id) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = openSheet_().getSheetByName(PHOTO_SHEET);
    var n = sh.getLastRow() - 1;
    if (n < 1) return;
    var rows = sh.getRange(2, 1, n, 6).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id)) {
        try { DriveApp.getFileById(rows[i][5]).setTrashed(true); } catch (e) {}
        sh.deleteRow(i + 2);
        return;
      }
    }
  } finally {
    lock.releaseLock();
  }
}

function openSheet_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('尚未執行 setup()');
  return SpreadsheetApp.openById(id);
}
