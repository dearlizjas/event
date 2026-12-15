/**
 * Dear Liz 羊年紅包抽抽樂 — Google 試算表後台
 *
 * 使用方式：
 * 1. 在 Google 試算表選單「擴充功能 → Apps Script」，把這整份程式貼上並儲存
 * 2. 上方函式選單選「setup」→ 按「執行」，第一次會要求授權，請允許
 * 3. 「部署 → 新增部署作業 → 類型：網頁應用程式」
 *    執行身分：我；誰可以存取：所有人 → 部署，複製網址貼到 config.js 的 apiUrl
 */

const SHEET = {
  RECORDS: '抽獎紀錄',
  GUESTS: '客人名單',
  PRIZES: '獎項設定',
  SETTINGS: '系統設定',
  ADDS: '加次紀錄',
};
const TZ = 'Asia/Taipei';
const WISHES = ['喜氣羊羊', '羊羊得意', '吉羊如意', '三羊開泰', '幸福羊溢', '甜蜜羊溢', '福氣羊羊', '羊來運轉', '美滿羊光'];

/* ===================== 初始化（只需執行一次） ===================== */
function setup() {
  const ss = SpreadsheetApp.getActive();

  const records = ensureSheet_(ss, SHEET.RECORDS, ['時間', '序號', '姓名', '電話', '獎項', '類別', '補充說明', '祝福語', '兌換狀態']);
  records.getRange('A:D').setNumberFormat('@'); // 時間、序號、姓名、電話都存成文字，避免被自動轉成日期或數字
  records.getRange('I2:I').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['未兌換', '已兌換'], true).build());

  const guests = ensureSheet_(ss, SHEET.GUESTS, ['電話', '姓名', '可抽總次數', '已抽次數', '建立時間', '最後更新']);
  guests.getRange('A:B').setNumberFormat('@');
  guests.getRange('E:F').setNumberFormat('@');

  const adds = ensureSheet_(ss, SHEET.ADDS, ['時間', '電話', '姓名', '增加次數']);
  adds.getRange('A:C').setNumberFormat('@');

  const prizes = ensureSheet_(ss, SHEET.PRIZES, ['獎項名稱', '類別標籤', '補充說明', '機率權重', '啟用', '目前機率（自動計算）']);
  if (prizes.getLastRow() < 2) {
    const rows = [
      ['免費升等加價禮服', '禮服升等', '價值 $3,000', 3, '是'],
      ['週末假日不加價', '拍攝日期', '假日拍攝免加價', 8, '是'],
      ['免費租借西裝一套', '新郎禮服', '', 5, '是'],
      ['精修檔案加贈 3 組', '精修加贈', '', 12, '是'],
      ['升等花瓣妝容', '妝髮升等', '', 12, '是'],
      ['手機動態錄影五折', '動態錄影', '', 12, '是'],
      ['贈 The Only 相框', '相框好禮', '', 14, '是'],
      ['贈北歐客製三格相框', '相框好禮', '', 16, '是'],
      ['贈四宮格相框', '相框好禮', '三色可選一', 18, '是'],
    ];
    prizes.getRange(2, 1, rows.length, 5).setValues(rows);
  }
  const n = Math.max(prizes.getLastRow() - 1, 9);
  const f = [];
  for (let r = 2; r < 2 + n; r++) f.push([`=IF(AND(A${r}<>"",E${r}="是"),D${r}/SUMIF($E$2:$E,"是",$D$2:$D),"")`]);
  prizes.getRange(2, 6, n, 1).setFormulas(f).setNumberFormat('0.0%');
  prizes.getRange('E2:E').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['是', '否'], true).build());

  const settings = ensureSheet_(ss, SHEET.SETTINGS, ['設定項目', '值', '說明']);
  if (settings.getLastRow() < 2) {
    // 先設成文字格式再寫入，密碼 0000 才不會變成數字 0
    settings.getRange('B2').setNumberFormat('@');
    settings.getRange('B4:B5').setNumberFormat('@');
    settings.getRange(2, 1, 4, 3).setValues([
      ['員工密碼', '0000', '工作人員幫客人加抽次數時輸入，請改成你們自己的密碼'],
      ['新客人預設次數', 1, '第一次填資料的客人可以抽幾次'],
      ['活動結束時間', '2027/02/28 23:59', '超過這個時間就不能再抽（格式：年/月/日 時:分）'],
      ['序號前綴', 'DL', '中獎序號開頭，例如 DL-0001'],
    ]);
  }
  settings.setColumnWidth(3, 380);

  const def = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  SpreadsheetApp.flush();
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#A8162E').setFontColor('#FFF8EC');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ===================== 網頁 API ===================== */
function doGet() {
  return json_({ ok: true, message: 'Dear Liz 紅包抽獎 API 運作中' });
}

function doPost(e) {
  let req;
  try {
    req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return json_({ ok: false, error: '資料格式錯誤' });
  }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    switch (req.action) {
      case 'login': return json_(login_(req));
      case 'draw': return json_(draw_(req));
      case 'add': return json_(addChances_(req));
      default: return json_({ ok: false, error: '未知的操作' });
    }
  } catch (err) {
    return json_({ ok: false, error: err && err.userMessage ? err.userMessage : '系統忙碌中，請稍後再試一次' });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function login_(req) {
  const name = String(req.name || '').trim().slice(0, 20);
  const phone = normPhone_(req.phone);
  if (!name) throw userErr_('請輸入姓名');
  if (!/^09\d{8}$/.test(phone)) throw userErr_('請輸入正確的手機號碼');

  const cfg = settings_();
  const ended = isEnded_(cfg);
  let g = findGuest_(phone);
  if (!g) {
    if (ended) throw userErr_('本活動已結束，感謝您的參與！');
    const sh = sheet_(SHEET.GUESTS);
    const now = now_();
    sh.appendRow([phone, name, Number(cfg['新客人預設次數']) || 1, 0, now, now]);
    g = findGuest_(phone);
  }
  return { ok: true, name: g.name, remaining: g.total - g.used, history: history_(phone), ended: ended };
}

function draw_(req) {
  const phone = normPhone_(req.phone);
  const cfg = settings_();
  if (isEnded_(cfg)) throw userErr_('本活動已結束，感謝您的參與！');
  const g = findGuest_(phone);
  if (!g) throw userErr_('找不到資料，請重新填寫');
  if (g.total - g.used <= 0) throw userErr_('抽獎次數已用完囉');

  const prize = pickPrize_();
  const records = sheet_(SHEET.RECORDS);
  const serial = (cfg['序號前綴'] || 'DL') + '-' + String(records.getLastRow()).padStart(4, '0');
  const time = now_();
  const wish = WISHES[Math.floor(Math.random() * WISHES.length)];
  records.appendRow([time, serial, g.name, phone, prize.name, prize.kind, prize.note, wish, '未兌換']);

  const gs = sheet_(SHEET.GUESTS);
  gs.getRange(g.row, 4).setValue(g.used + 1);
  gs.getRange(g.row, 6).setValue(time);

  return {
    ok: true,
    remaining: g.total - g.used - 1,
    record: { time: time, serial: serial, prize: prize.name, kind: prize.kind, note: prize.note, wish: wish, status: '未兌換' },
  };
}

function addChances_(req) {
  const phone = normPhone_(req.phone);
  const count = Math.floor(Number(req.count));
  const cfg = settings_();
  if (String(req.password || '').trim() !== String(cfg['員工密碼']).trim()) throw userErr_('員工密碼錯誤');
  if (!(count >= 1 && count <= 10)) throw userErr_('次數需介於 1～10 次');
  const g = findGuest_(phone);
  if (!g) throw userErr_('找不到這位客人');

  const gs = sheet_(SHEET.GUESTS);
  const time = now_();
  gs.getRange(g.row, 3).setValue(g.total + count);
  gs.getRange(g.row, 6).setValue(time);
  sheet_(SHEET.ADDS).appendRow([time, phone, g.name, count]);
  return { ok: true, remaining: g.total + count - g.used };
}

/* ===================== 工具函式 ===================== */
function pickPrize_() {
  const rows = sheet_(SHEET.PRIZES).getDataRange().getValues().slice(1)
    .filter(r => r[0] !== '' && String(r[4]).trim() !== '否' && Number(r[3]) > 0)
    .map(r => ({ name: String(r[0]), kind: String(r[1] || ''), note: String(r[2] || ''), weight: Number(r[3]) }));
  if (!rows.length) throw userErr_('獎項尚未設定，請洽工作人員');
  const sum = rows.reduce((a, p) => a + p.weight, 0);
  let x = Math.random() * sum;
  for (const p of rows) {
    x -= p.weight;
    if (x < 0) return p;
  }
  return rows[rows.length - 1];
}

function findGuest_(phone) {
  const sh = sheet_(SHEET.GUESTS);
  const last = sh.getLastRow();
  if (last < 2) return null;
  const vals = sh.getRange(2, 1, last - 1, 4).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (normPhone_(vals[i][0]) === phone) {
      return { row: i + 2, name: String(vals[i][1]), total: Number(vals[i][2]) || 0, used: Number(vals[i][3]) || 0 };
    }
  }
  return null;
}

function history_(phone) {
  const sh = sheet_(SHEET.RECORDS);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 9).getDisplayValues()
    .filter(r => normPhone_(r[3]) === phone)
    .reverse()
    .map(r => ({ time: r[0], serial: r[1], prize: r[4], kind: r[5], note: r[6], wish: r[7], status: r[8] || '未兌換' }));
}

function settings_() {
  const vals = sheet_(SHEET.SETTINGS).getDataRange().getValues();
  const out = {};
  vals.slice(1).forEach(r => { if (r[0] !== '') out[String(r[0]).trim()] = r[1]; });
  return out;
}

function isEnded_(cfg) {
  const v = cfg['活動結束時間'];
  if (!v) return false;
  let end;
  if (v instanceof Date) {
    end = v;
  } else {
    const m = String(v).trim().match(/^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})(?:\s+(\d{1,2}):(\d{2}))?/);
    if (!m) return false;
    const p = n => String(n).padStart(2, '0');
    end = new Date(`${m[1]}-${p(m[2])}-${p(m[3])}T${p(m[4] || 23)}:${m[5] || '59'}:59+08:00`);
  }
  return new Date() > end;
}

function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw userErr_('試算表尚未初始化，請先執行 setup');
  return sh;
}
function normPhone_(v) { const d = String(v || '').replace(/\D/g, ''); return /^9\d{8}$/.test(d) ? '0' + d : d; }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd HH:mm'); }
function userErr_(msg) { const e = new Error(msg); e.userMessage = msg; return e; }
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
