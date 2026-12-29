/*******************************************************************
 * 運動處方評量系統 — 後端（Google Apps Script）
 * 資料儲存在綁定的 Google 試算表：題庫 / 學生 / 考試 / 作答 / 逐題
 * 答案與抽題結果只存在試算表與伺服器，不會傳給學生端。
 *******************************************************************/

const TEACHER_PASSWORD = '12345'; // 預設老師密碼；只在執行一次 setup() 時使用，之後老師可在系統內「修改密碼」
const SESSION_SECONDS = 6 * 60 * 60;      // 登入有效 6 小時
const LOCK_FAILS = 5;                     // 連續錯誤幾次後暫時鎖定
const LOCK_SECONDS = 10 * 60;             // 鎖定 10 分鐘
const TZ = 'Asia/Taipei';

const SHEET = { BANK: '題庫', STU: '學生', EXAM: '考試', ATT: '作答', ITEM: '逐題' };
const HEAD = {
  STU:  ['學號', '姓名', '密碼雜湊', '鹽', '建立時間'],
  EXAM: ['考試ID', '名稱', '分類規格', '可作答次數', '開放', '建立時間', '開始時間', '結束時間', '作答時限', '滿分', '及格分數', '隨機排序', '出題方式', '固定題目', '視窗控制', 'Email提醒', '呈現樣式', '配分方式', '分類配分', '顯示分數', '作答記錄', '公布答案', '統計結果'],
  ATT:  ['作答ID', '考試ID', '學號', '姓名', '次數序', '開始時間', '交卷時間', '狀態', '題目JSON', '作答JSON', '分數', '答對', '題數', '切換次數'],
  ITEM: ['作答ID', '考試ID', '學號', '姓名', '題目ID', '分類', '答對']
};

/* ============ 初始化（只執行一次） ============ */
function setup() {
  if (!ss_().getSheetByName(SHEET.BANK)) {
    throw new Error('請先建立「題庫」工作表並匯入 question_bank.csv');
  }
  const salt = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperties({
    TEACHER_SALT: salt,
    TEACHER_HASH: hash_(TEACHER_PASSWORD, salt)
  });
  const stuSh = getSheet_(SHEET.STU, HEAD.STU);
  stuSh.getRange('A:A').setNumberFormat('@'); // 學號保持文字格式（避免前導 0 消失）
  // 預設學生帳號：學號 001、密碼 123456（之後可自行修改）；已存在則略過
  if (!table_(SHEET.STU).rows.some(r => sid_(r['學號']) === '001')) {
    const dsalt = Utilities.getUuid();
    stuSh.appendRow(['001', '預設學生', hash_('123456', dsalt), dsalt, nowStr_()]);
  }
  const examSh = getSheet_(SHEET.EXAM, HEAD.EXAM);
  ensureHeaders_(examSh, HEAD.EXAM);
  textCols_(examSh, ['開始時間', '結束時間']);
  // 作答、逐題的學號欄（C 欄）也要是文字格式，否則學號會被存成數字，之後比對失敗
  getSheet_(SHEET.ATT, HEAD.ATT).getRange('C:C').setNumberFormat('@');
  getSheet_(SHEET.ITEM, HEAD.ITEM).getRange('C:C').setNumberFormat('@');
  return '設定完成';
}

/* ============ JSON 介面（給 GitHub Pages 上的 PWA 使用） ============ */
// 只開放前端會呼叫的函式；setup() 等管理用函式不對外
const API_MAP = {
  loginTeacher: loginTeacher,
  loginStudent: loginStudent,
  changeTeacherPassword: changeTeacherPassword,
  importStudents: importStudents,
  listStudents: listStudents,
  addStudent: addStudent,
  deleteStudent: deleteStudent,
  setAllStudentPasswords: setAllStudentPasswords,
  resetStudentPassword: resetStudentPassword,
  bankSummary: bankSummary,
  createExam: createExam,
  listExams: listExams,
  previewExam: previewExam,
  setExamTime: setExamTime,
  deleteExam: deleteExam,
  setExamOpen: setExamOpen,
  listExamsForStudent: listExamsForStudent,
  startExam: startExam,
  saveAnswers: saveAnswers,
  submitExam: submitExam,
  reportViolation: reportViolation,
  myResults: myResults,
  attemptReview: attemptReview,
  examStatsForStudent: examStatsForStudent,
  stats: stats,
};
function doPost(e) {
  let out;
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = String(body.fn || '');
    if (!Object.prototype.hasOwnProperty.call(API_MAP, fn)) throw new Error('不支援的操作');
    const args = Array.isArray(body.args) ? body.args : [];
    out = { ok: true, data: API_MAP[fn].apply(null, args) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// 網頁介面放在 GitHub Pages；這裡只提供後端，直接開啟時導向前端網址
const FRONTEND_URL = 'https://yuchikuo-a11y.github.io/law-1/sportsrx/';
function doGet() {
  return HtmlService.createHtml(
    '<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<meta http-equiv="refresh" content="0;url=' + FRONTEND_URL + '"></head><body style="font-family:sans-serif;padding:24px">' +
    '<p>運動處方評量系統後端運作中。請前往 <a href="' + FRONTEND_URL + '">' + FRONTEND_URL + '</a> 使用系統。</p></body></html>'
  ).setTitle('運動處方評量系統');
}

/* ============ 基礎工具 ============ */
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function getSheet_(name, head) {
  let sh = ss_().getSheetByName(name);
  if (!sh) {
    sh = ss_().insertSheet(name);
    if (head) sh.appendRow(head);
  }
  return sh;
}

// 讀取整張表：回傳 {head, rows}，每列是 {欄名: 值, _row: 試算表列號}
function table_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) return { head: [], rows: [] };
  const v = sh.getDataRange().getValues();
  const head = (v[0] || []).map(String);
  const rows = v.slice(1).map((r, i) => {
    const o = { _row: i + 2 };
    head.forEach((h, j) => { o[h] = r[j]; });
    return o;
  });
  return { head: head, rows: rows };
}

function updateRow_(name, rowNum, head, patch) {
  const sh = ss_().getSheetByName(name);
  const cur = sh.getRange(rowNum, 1, 1, head.length).getValues()[0];
  Object.keys(patch).forEach(k => {
    const idx = head.indexOf(k);
    if (idx >= 0) cur[idx] = patch[k];
  });
  sh.getRange(rowNum, 1, 1, head.length).setValues([cur]);
}

// 舊的工作表若缺少新欄位，補上標題列
function ensureHeaders_(sh, head) {
  const cur = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(String);
  head.forEach(h => {
    if (cur.indexOf(h) < 0) { cur.push(h); sh.getRange(1, cur.length).setValue(h); }
  });
}
// 指定欄位設為文字格式，避免日期時間字串被自動轉成日期物件
function textCols_(sh, names) {
  const hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  names.forEach(n => {
    const idx = hdr.indexOf(n);
    if (idx >= 0) sh.getRange(1, idx + 1, sh.getMaxRows(), 1).setNumberFormat('@');
  });
}
// 把試算表讀到的時間值統一成 yyyy-MM-dd HH:mm:ss 字串
function timeStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm:ss');
  return String(v == null ? '' : v).trim();
}
// 前端 datetime-local 的值（yyyy-MM-ddTHH:mm）轉成 yyyy-MM-dd HH:mm:ss；空白代表不限制
function normTime_(s) {
  s = String(s || '').trim();
  if (!s) return '';
  s = s.replace('T', ' ');
  if (/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(s)) s += ':00';
  if (!/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/.test(s)) throw new Error('時間格式錯誤');
  return s;
}
// 回傳考試目前的時間狀態：'' 代表可以開始作答，否則為原因
function examWindow_(e) {
  const st = timeStr_(e['開始時間']), en = timeStr_(e['結束時間']), now = nowStr_();
  if (st && now < st) return '尚未開始';
  if (en && now > en) return '已結束';
  return '';
}
function nowStr_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
function hash_(pw, salt) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw));
}
function shuffle_(a) {
  const r = a.slice();
  for (let i = r.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    const t = r[i]; r[i] = r[j]; r[j] = t;
  }
  return r;
}
function sid_(s) { return String(s == null ? '' : s).trim(); }
// 作答紀錄的學號比對：舊資料可能把學號存成數字（如 00000 → 0），所以純數字時以數值相等比對
// 舊資料沒有的欄位取預設值
function numOr_(v, d) { return (v === '' || v == null) ? d : Number(v); }
function examOpts_(e) {
  const flag = (v, d) => (v === '' || v == null) ? d : String(v).trim().toUpperCase() === 'Y';
  const sel = (v, d) => (v === '' || v == null) ? d : String(v).trim();
  let catPts = {};
  try { catPts = JSON.parse(String(e['分類配分'] || '{}')) || {}; } catch (err) { catPts = {}; }
  return {
    maxScore: numOr_(e['滿分'], 100),
    passScore: numOr_(e['及格分數'], 60),
    shuffle: String(e['隨機排序'] == null ? '' : e['隨機排序']).trim().toUpperCase() !== 'N',
    fixed: String(e['出題方式'] || '').trim() === '固定',
    lock: flag(e['視窗控制'], false),
    notify: flag(e['Email提醒'], false),
    layout: sel(e['呈現樣式'], '一頁一題'),
    scoring: sel(e['配分方式'], '平均配分'),
    catPts: catPts,
    showScore: flag(e['顯示分數'], true),
    record: sel(e['作答記錄'], '交卷後'),
    answers: sel(e['公布答案'], '交卷後'),
    stats: sel(e['統計結果'], '不開放')
  };
}
const VIOLATION_LIMIT = 2; // 視窗控制：切換視窗達此次數即自動交卷

function attSid_(stored, sid) {
  const a = sid_(stored);
  if (a === sid) return true;
  return /^\d+$/.test(a) && /^\d+$/.test(sid) && Number(a) === Number(sid);
}
function csvCell_(v) {
  const s = String(v == null ? '' : v);
  return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}

/* ============ 工作階段 ============ */
function newSession_(obj) {
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('s_' + token, JSON.stringify(obj), SESSION_SECONDS);
  return token;
}
function session_(token, role) {
  const raw = CacheService.getScriptCache().get('s_' + String(token || ''));
  if (!raw) throw new Error('登入已過期，請重新登入');
  const s = JSON.parse(raw);
  if (role && s.role !== role) throw new Error('權限不足');
  return s;
}

/* ============ 題庫 ============ */
function bank_() {
  return table_(SHEET.BANK).rows
    .filter(r => String(r['id'] || '').trim() !== '')
    .map(r => ({
      id: String(r['id']),
      // 題庫範圍（例如「期中考範圍」）與分類合併為代碼，出題時即可分開挑選
      range: String(r['range'] || '').trim() || '未分類範圍',
      code: (String(r['range'] || '').trim() || '未分類範圍') + '|' + String(r['category_code']),
      cat: String(r['category']),
      subject: String(r['subject']),
      stem: String(r['stem']),
      opts: ['option1', 'option2', 'option3', 'option4', 'option5'].map(k => String(r[k] == null ? '' : r[k])).filter(o => o !== ''),
      ans: Number(r['answer']),
      img: String(r['needs_image'] || '').trim().toUpperCase() === 'Y',
      calc: String(r['calc_type'] || '').trim() !== ''
    }));
}
// 可出題：排除需附圖、選項不完整的題目
function pool_() {
  return bank_().filter(q => !q.img && q.opts.length >= 2);
}
// 教師端：各分類名稱與可出題數
function bankSummary(token) {
  session_(token, 'teacher');
  const pool = pool_();
  const order = [];
  const seen = {};
  bank_().forEach(q => {
    if (!seen[q.code]) { seen[q.code] = { code: q.code, range: q.range, name: q.cat, subject: q.subject, pool: 0, calcMid: 0, calcFin: 0 }; order.push(seen[q.code]); }
  });
  pool.forEach(q => {
    seen[q.code].pool++;
    // 計算題：依題庫範圍分為期中計算題、期末計算題
    if (q.calc && q.range.indexOf('期中') >= 0) seen[q.code].calcMid++;
    if (q.calc && q.range.indexOf('期末') >= 0) seen[q.code].calcFin++;
  });
  return order;
}

/* ============ 教師登入與密碼 ============ */
function loginTeacher(pw) {
  const cache = CacheService.getScriptCache();
  const fk = 'f_T';
  if (Number(cache.get(fk) || 0) >= LOCK_FAILS) throw new Error('錯誤次數過多，請稍後再試');
  const p = PropertiesService.getScriptProperties();
  const salt = p.getProperty('TEACHER_SALT');
  const hash = p.getProperty('TEACHER_HASH');
  if (!salt) throw new Error('尚未執行 setup()');
  if (hash_(String(pw || ''), salt) !== hash) {
    cache.put(fk, String(Number(cache.get(fk) || 0) + 1), LOCK_SECONDS);
    throw new Error('老師密碼錯誤');
  }
  cache.remove(fk);
  return { token: newSession_({ role: 'teacher' }) };
}
function changeTeacherPassword(token, oldPw, newPw) {
  session_(token, 'teacher');
  const p = PropertiesService.getScriptProperties();
  if (hash_(String(oldPw || ''), p.getProperty('TEACHER_SALT')) !== p.getProperty('TEACHER_HASH')) {
    throw new Error('原密碼錯誤');
  }
  if (String(newPw || '').length < 6) throw new Error('新密碼至少 6 碼');
  const salt = Utilities.getUuid();
  p.setProperties({ TEACHER_SALT: salt, TEACHER_HASH: hash_(String(newPw), salt) });
  return '已更新';
}

/* ============ 學生登入與帳號 ============ */
function loginStudent(sid, pw) {
  sid = sid_(sid);
  const cache = CacheService.getScriptCache();
  const fk = 'f_' + sid;
  if (Number(cache.get(fk) || 0) >= LOCK_FAILS) throw new Error('錯誤次數過多，請 10 分鐘後再試或請老師重設密碼');
  const t = table_(SHEET.STU);
  const st = t.rows.find(r => sid_(r['學號']) === sid);
  if (!st || hash_(String(pw || ''), String(st['鹽'])) !== String(st['密碼雜湊'])) {
    cache.put(fk, String(Number(cache.get(fk) || 0) + 1), LOCK_SECONDS);
    throw new Error('學號或密碼錯誤');
  }
  cache.remove(fk);
  const name = String(st['姓名']);
  return { token: newSession_({ role: 'student', sid: sid, name: name }), name: name };
}

/* ============ 學生管理（教師） ============ */
// 每行格式：學號,姓名,初始密碼（逗號、全形逗號或 Tab 分隔）
function importStudents(token, text) {
  session_(token, 'teacher');
  const sh = getSheet_(SHEET.STU, HEAD.STU);
  const existing = {};
  table_(SHEET.STU).rows.forEach(r => { existing[sid_(r['學號'])] = true; });
  const out = [];
  const skipped = [];
  String(text || '').split(/\r?\n/).forEach(line => {
    if (!line.trim()) return;
    const parts = line.split(/[,，\t]/).map(s => s.trim());
    const sid = parts[0], name = parts[1], pw = parts[2];
    if (!sid || !name || !pw) { skipped.push(line.trim() + '（格式錯誤）'); return; }
    if (existing[sid]) { skipped.push(sid + '（已存在）'); return; }
    const salt = Utilities.getUuid();
    out.push([sid, name, hash_(pw, salt), salt, nowStr_()]);
    existing[sid] = true;
  });
  if (out.length) sh.getRange(sh.getLastRow() + 1, 1, out.length, HEAD.STU.length).setValues(out);
  return { added: out.length, skipped: skipped };
}
function listStudents(token) {
  session_(token, 'teacher');
  return table_(SHEET.STU).rows.map(r => ({ sid: sid_(r['學號']), name: String(r['姓名']), created: String(r['建立時間'] || '') }));
}
// 單一新增學生（老師端）
function addStudent(token, sid, name, pw) {
  session_(token, 'teacher');
  sid = sid_(sid); name = String(name || '').trim(); pw = String(pw || '');
  if (!sid || !name) throw new Error('請輸入學號與姓名');
  if (pw.length < 6) throw new Error('密碼至少 6 碼');
  const t = table_(SHEET.STU);
  if (t.rows.some(r => sid_(r['學號']) === sid)) throw new Error('學號 ' + sid + ' 已存在');
  const sh = getSheet_(SHEET.STU, HEAD.STU);
  sh.getRange('A:A').setNumberFormat('@');
  const salt = Utilities.getUuid();
  sh.appendRow([sid, name, hash_(pw, salt), salt, nowStr_()]);
  return '已新增';
}
// 刪除學生帳號（不刪除既有的作答紀錄，以保留成績統計）
function deleteStudent(token, sid) {
  session_(token, 'teacher');
  const t = table_(SHEET.STU);
  const st = t.rows.find(r => sid_(r['學號']) === sid_(sid));
  if (!st) throw new Error('找不到此學生');
  ss_().getSheetByName(SHEET.STU).deleteRow(st._row);
  return '已刪除';
}
// 全體學生設定相同密碼
function setAllStudentPasswords(token, pw) {
  session_(token, 'teacher');
  pw = String(pw || '');
  if (pw.length < 6) throw new Error('密碼至少 6 碼');
  const t = table_(SHEET.STU);
  t.rows.forEach(st => {
    const salt = Utilities.getUuid();
    updateRow_(SHEET.STU, st._row, t.head, { '密碼雜湊': hash_(pw, salt), '鹽': salt });
  });
  return t.rows.length;
}
function resetStudentPassword(token, sid, newPw) {
  session_(token, 'teacher');
  if (String(newPw || '').length < 6) throw new Error('密碼至少 6 碼');
  const t = table_(SHEET.STU);
  const st = t.rows.find(r => sid_(r['學號']) === sid_(sid));
  if (!st) throw new Error('找不到此學生');
  const salt = Utilities.getUuid();
  updateRow_(SHEET.STU, st._row, t.head, { '密碼雜湊': hash_(String(newPw), salt), '鹽': salt });
  return '已重設';
}

/* ============ 考試管理（教師） ============ */
// spec: {name, cats: {分類代碼: 題數}, attempts}
function createExam(token, spec) {
  session_(token, 'teacher');
  const name = String(spec.name || '').trim();
  if (!name) throw new Error('請輸入考試名稱');
  const pool = pool_();
  const cats = spec.cats || {};
  const clean = {};
  let total = 0;
  Object.keys(cats).forEach(code => {
    const n = Math.floor(Number(cats[code]) || 0);
    if (n <= 0) return;
    const have = pool.filter(q => q.code === code).length;
    if (n > have) throw new Error('分類 ' + code + ' 可出題數只有 ' + have + ' 題');
    clean[code] = n;
    total += n;
  });
  if (!total) throw new Error('請至少選擇一個分類並設定題數');
  const attempts = Math.max(1, Math.floor(Number(spec.attempts) || 1));
  const start = normTime_(spec.start), end = normTime_(spec.end);
  if (start && end && end <= start) throw new Error('結束時間必須晚於開始時間');
  const maxScore = Math.floor(numOr_(spec.maxScore, 100));
  const passScore = numOr_(spec.passScore, 60);
  if (maxScore <= 0) throw new Error('滿分必須大於 0');
  if (passScore < 0 || passScore > maxScore) throw new Error('及格分數必須介於 0 到滿分之間');
  // 固定出題：建立時就抽定題目，所有學生看到相同的題目
  const layout = spec.layout || '一頁一題';
  const scoring = spec.scoring || '平均配分';
  const record = spec.record || '交卷後';
  const answersRule = spec.answers || '交卷後';
  const statRule = spec.stats || '不開放';
  const allowed = (v, list, msg) => { if (list.indexOf(v) < 0) throw new Error(msg); };
  allowed(layout, ['一頁一題', '全部一頁'], '呈現樣式設定錯誤');
  allowed(scoring, ['平均配分', '自訂'], '配分方式設定錯誤');
  allowed(record, ['不顯示', '交卷後', '批改後顯示', '測驗截止後'], '作答記錄設定錯誤');
  allowed(answersRule, ['不公布', '交卷後', '及格後', '測驗截止後'], '公布答案設定錯誤');
  allowed(statRule, ['不開放', '開放', '及格後開放', '結束後開放'], '統計結果設定錯誤');
  // 自訂配分：依分類設定每題分數（題目隨機抽出，無法逐題設定）
  let catPtsJson = '';
  if (scoring === '自訂') {
    const cp = {};
    Object.keys(clean).forEach(code => {
      const p = Number((spec.catPoints || {})[code]);
      if (!(p > 0)) throw new Error('自訂配分：分類 ' + code + ' 的每題分數必須大於 0');
      cp[code] = p;
    });
    catPtsJson = JSON.stringify(cp);
  }
  // 固定出題：建立時就抽定題目，所有學生看到相同的題目
  let fixedIds = '';
  if (spec.fixed) {
    const ids = [];
    Object.keys(clean).forEach(code => {
      shuffle_(pool.filter(q => q.code === code)).slice(0, clean[code]).forEach(q => ids.push(q.id));
    });
    fixedIds = JSON.stringify(shuffle_(ids));
  }
  const id = 'E' + Utilities.getUuid().slice(0, 8);
  const sh = getSheet_(SHEET.EXAM, HEAD.EXAM);
  ensureHeaders_(sh, HEAD.EXAM);
  textCols_(sh, ['開始時間', '結束時間']);
  const minutes = Math.max(0, Math.floor(Number(spec.minutes) || 0));
  sh.appendRow([id, name, JSON.stringify(clean), attempts, 'Y', nowStr_(), start, end, minutes,
    maxScore, passScore, spec.shuffle === false ? 'N' : 'Y', spec.fixed ? '固定' : '隨機', fixedIds,
    spec.lock ? 'Y' : 'N', spec.notify ? 'Y' : 'N',
    layout, scoring, catPtsJson, spec.showScore === false ? 'N' : 'Y', record, answersRule, statRule]);
  return { id: id, total: total };
}
function attemptsSubmitted_(examId, sid) {
  return table_(SHEET.ATT).rows.filter(r =>
    String(r['考試ID']) === examId && attSid_(r['學號'], sid) && r['狀態'] === '已交卷').length;
}
// 依分類規格統計各題庫範圍的題數（分類代碼格式為「範圍|分類」）
function rangesOf_(specText) {
  const out = {};
  try {
    const spec = JSON.parse(String(specText || '{}'));
    Object.keys(spec).forEach(k => {
      const r = k.indexOf('|') >= 0 ? k.split('|')[0] : '未分類範圍';
      out[r] = (out[r] || 0) + Number(spec[k] || 0);
    });
  } catch (err) { /* 格式錯誤時不顯示範圍 */ }
  return Object.keys(out).map(r => ({ range: r, count: out[r] }));
}
// 教師預覽試卷（含解答）：固定出題使用建立時抽定的題目；隨機出題則抽取一組樣本
// 選項依題庫原始順序列出，解答以題庫的正確選項標示
function previewExam(token, examId) {
  session_(token, 'teacher');
  const ex = table_(SHEET.EXAM).rows.find(r => String(r['考試ID']) === String(examId));
  if (!ex) throw new Error('找不到考試');
  const o = examOpts_(ex);
  let picked = [];
  if (o.fixed) {
    const byId = {};
    bank_().forEach(q => { byId[q.id] = q; });
    picked = JSON.parse(String(ex['固定題目'] || '[]')).map(id => {
      if (!byId[id]) throw new Error('固定題目已不在題庫中，請重新建立測驗');
      return byId[id];
    });
  } else {
    const pool = pool_();
    const spec = JSON.parse(String(ex['分類規格']));
    Object.keys(spec).forEach(code => {
      const cands = shuffle_(pool.filter(q => q.code === code));
      if (cands.length < spec[code]) throw new Error('分類 ' + code + ' 題庫不足');
      cands.slice(0, spec[code]).forEach(q => picked.push(q));
    });
    picked = shuffle_(picked);
  }
  return {
    name: String(ex['名稱']), fixed: o.fixed, maxScore: o.maxScore, count: picked.length,
    questions: picked.map((q, i) => ({
      no: i + 1, cat: q.cat, range: q.range, calc: !!q.calc, stem: q.stem, opts: q.opts, ans: q.ans
    }))
  };
}
function listExams(token) {
  session_(token, 'teacher');
  const att = table_(SHEET.ATT).rows;
  return table_(SHEET.EXAM).rows.map(e => {
    const id = String(e['考試ID']);
    const done = att.filter(a => String(a['考試ID']) === id && a['狀態'] === '已交卷');
    const avg = done.length ? Math.round(done.reduce((s, a) => s + Number(a['分數'] || 0), 0) / done.length) : null;
    return {
      id: id, name: String(e['名稱']), spec: String(e['分類規格']), ranges: rangesOf_(e['分類規格']),
      attempts: Number(e['可作答次數']), open: String(e['開放']).toUpperCase() === 'Y',
      submitted: done.length, avg: avg,
      start: timeStr_(e['開始時間']), end: timeStr_(e['結束時間']), timeState: examWindow_(e),
      minutes: Math.floor(Number(e['作答時限']) || 0)
    };
  });
}
// 修改既有考試的開始／結束時間；兩者皆留空＝不限時間
function setExamTime(token, examId, start, end, minutes) {
  session_(token, 'teacher');
  const st = normTime_(start), en = normTime_(end);
  if (st && en && en <= st) throw new Error('結束時間必須晚於開始時間');
  const t = table_(SHEET.EXAM);
  const ex = t.rows.find(r => String(r['考試ID']) === String(examId));
  if (!ex) throw new Error('找不到考試');
  ensureHeaders_(ss_().getSheetByName(SHEET.EXAM), HEAD.EXAM);
  const t2 = table_(SHEET.EXAM);
  const row = t2.rows.find(r => String(r['考試ID']) === String(examId));
  textCols_(ss_().getSheetByName(SHEET.EXAM), ['開始時間', '結束時間']);
  const patch = { '開始時間': st, '結束時間': en };
  if (minutes !== undefined && minutes !== null && minutes !== '') patch['作答時限'] = Math.max(0, Math.floor(Number(minutes) || 0));
  updateRow_(SHEET.EXAM, row._row, t2.head, patch);
  return '已更新';
}
// 刪除考試：連同該考試的作答與逐題紀錄一併刪除（需先在前端確認）
function deleteExam(token, examId) {
  session_(token, 'teacher');
  examId = String(examId || '');
  const ex = table_(SHEET.EXAM);
  const exRow = ex.rows.find(r => String(r['考試ID']) === examId);
  if (!exRow) throw new Error('找不到考試');
  let removedAtt = 0;
  [SHEET.ATT, SHEET.ITEM].forEach(name => {
    const t = table_(name);
    const rows = t.rows.filter(r => String(r['考試ID']) === examId);
    if (name === SHEET.ATT) removedAtt = rows.length;
    const sh = ss_().getSheetByName(name);
    rows.map(r => r._row).sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
  });
  ss_().getSheetByName(SHEET.EXAM).deleteRow(exRow._row);
  return { removedAttempts: removedAtt };
}
function setExamOpen(token, examId, open) {
  session_(token, 'teacher');
  const t = table_(SHEET.EXAM);
  const e = t.rows.find(r => String(r['考試ID']) === String(examId));
  if (!e) throw new Error('找不到考試');
  updateRow_(SHEET.EXAM, e._row, t.head, { '開放': open ? 'Y' : 'N' });
  return '已更新';
}

/* ============ 學生考試 ============ */
// 考試結束後，仍在「作答中」的紀錄依已保存的答案自動交卷
function autoSubmitExpired_(me) {
  const now = nowStr_();
  const exams = {};
  table_(SHEET.EXAM).rows.forEach(e => { exams[String(e['考試ID'])] = e; });
  table_(SHEET.ATT).rows.forEach(a => {
    if (a['狀態'] !== '作答中' || !attSid_(a['學號'], me.sid)) return;
    const ex = exams[String(a['考試ID'])];
    const end = ex ? attemptDeadline_(ex, a['開始時間']) : '';
    if (end && now > end) {
      try { gradeAttempt_(me, String(a['作答ID']), null); } catch (e) { /* 忽略單筆錯誤 */ }
    }
  });
}
function listExamsForStudent(token) {
  const me = session_(token, 'student');
  autoSubmitExpired_(me);
  return table_(SHEET.EXAM).rows
    .filter(e => String(e['開放']).toUpperCase() === 'Y')
    .map(e => {
      const spec = JSON.parse(String(e['分類規格']));
      const count = Object.keys(spec).reduce((s, k) => s + spec[k], 0);
      const done = attemptsSubmitted_(String(e['考試ID']), me.sid);
      const maxA = Number(e['可作答次數']);
      // 次數用完後一律停止作答，即使有殘留的「作答中」紀錄也不能再進入
      const inProg = done < maxA && table_(SHEET.ATT).rows.some(a =>
        String(a['考試ID']) === String(e['考試ID']) && attSid_(a['學號'], me.sid) && a['狀態'] === '作答中');
      return {
        id: String(e['考試ID']), name: String(e['名稱']), count: count,
        maxAttempts: maxA, used: done, inProgress: inProg,
        start: timeStr_(e['開始時間']), end: timeStr_(e['結束時間']), timeState: examWindow_(e),
        minutes: Math.floor(Number(e['作答時限']) || 0),
        maxScore: examOpts_(e).maxScore, passScore: examOpts_(e).passScore, lock: examOpts_(e).lock
      };
    });
}
// 發題：隨機出題時每次作答都重新抽題；固定出題則使用建立時抽定的題目。答案只存在試算表中
function buildKey_(exam, pool) {
  const o = examOpts_(exam);
  let picked = [];
  if (o.fixed) {
    const byId = {};
    pool.forEach(q => { byId[q.id] = q; });
    picked = JSON.parse(String(exam['固定題目'] || '[]')).map(id => {
      if (!byId[id]) throw new Error('固定題目已不在題庫中，請老師重新建立測驗');
      return byId[id];
    });
  } else {
    const spec = JSON.parse(String(exam['分類規格']));
    Object.keys(spec).forEach(code => {
      const cands = shuffle_(pool.filter(q => q.code === code));
      if (cands.length < spec[code]) throw new Error('分類 ' + code + ' 題庫不足');
      cands.slice(0, spec[code]).forEach(q => picked.push(q));
    });
    picked = shuffle_(picked);
  }
  return picked.map(q => {
    const idx = q.opts.map((_, i) => i);
    const perm = o.shuffle ? shuffle_(idx) : idx;
    return {
      id: q.id, code: q.code, cat: q.cat, stem: q.stem,
      opts: perm.map(k => q.opts[k]),
      correct: perm.indexOf(q.ans - 1)
    };
  });
}
function startExam(token, examId) {
  const me = session_(token, 'student');
  examId = String(examId || '');
  const exam = table_(SHEET.EXAM).rows.find(r => String(r['考試ID']) === examId);
  if (!exam) throw new Error('找不到考試');
  if (String(exam['開放']).toUpperCase() !== 'Y') throw new Error('此考試目前未開放');

  const mine = table_(SHEET.ATT).rows.filter(a => String(a['考試ID']) === examId && attSid_(a['學號'], me.sid));
  const done = mine.filter(a => a['狀態'] === '已交卷').length;
  if (done >= Number(exam['可作答次數'])) throw new Error('已達作答次數上限');
  const lock = examOpts_(exam).lock;
  const inProg = mine.find(a => a['狀態'] === '作答中');
  if (inProg) {
    return { attemptId: String(inProg['作答ID']), questions: publicQs_(JSON.parse(String(inProg['題目JSON']))), timing: timingOf_(exam, inProg['開始時間']), lock: lock, layout: examOpts_(exam).layout };
  }
  const win = examWindow_(exam);
  if (win) throw new Error('此考試' + win);

  const key = buildKey_(exam, pool_());

  const attId = 'A' + Utilities.getUuid().slice(0, 8);
  const sh = getSheet_(SHEET.ATT, HEAD.ATT);
  ensureHeaders_(sh, HEAD.ATT);
  sh.appendRow([
    attId, examId, me.sid, me.name, done + 1, nowStr_(), '', '作答中',
    JSON.stringify(key), '', '', '', key.length, 0
  ]);
  return { attemptId: attId, questions: publicQs_(key), timing: timingOf_(exam, nowStr_()), lock: lock, layout: examOpts_(exam).layout };
}
// 每位學生的截止時間：開始作答 + 作答時限，與考試結束時間取較早者；都沒有則回傳空字串
function attemptDeadline_(exam, attemptStart) {
  const end = timeStr_(exam['結束時間']);
  const mins = Math.floor(Number(exam['作答時限']) || 0);
  let byDur = '';
  if (mins > 0 && attemptStart) {
    const ms = Date.parse(timeStr_(attemptStart).replace(' ', 'T') + '+08:00') + mins * 60000;
    byDur = Utilities.formatDate(new Date(ms), TZ, 'yyyy-MM-dd HH:mm:ss');
  }
  if (end && byDur) return byDur < end ? byDur : end;
  return end || byDur;
}
// 伺服器現在時間與該次作答的截止時間，供前端倒數（以伺服器時間為準）
function timingOf_(exam, attemptStart) {
  return { nowAt: nowStr_(), endAt: attemptDeadline_(exam, attemptStart || nowStr_()) };
}
function publicQs_(key) {
  return key.map(q => ({ id: q.id, cat: q.cat, stem: q.stem, opts: q.opts }));
}

// 作答過程中即時保存答案，時間到或瀏覽器關閉時仍可依此評分
function saveAnswers(token, attemptId, answers) {
  const me = session_(token, 'student');
  const t = table_(SHEET.ATT);
  const att = t.rows.find(a => String(a['作答ID']) === String(attemptId));
  if (!att || !attSid_(att['學號'], me.sid)) throw new Error('找不到作答紀錄');
  if (att['狀態'] !== '作答中') return 'closed';
  updateRow_(SHEET.ATT, att._row, t.head, { '作答JSON': JSON.stringify(answers || {}) });
  return 'saved';
}

// answers: {題目ID: 顯示的選項序號 0–3}
function submitExam(token, attemptId, answers) {
  const me = session_(token, 'student');
  return gradeAttempt_(me, attemptId, answers);
}
// 視窗控制：作答中切換到其他視窗就累計一次，達上限即自動交卷（以已保存的答案評分）
function reportViolation(token, attemptId) {
  const me = session_(token, 'student');
  const sh = ss_().getSheetByName(SHEET.ATT);
  if (sh) ensureHeaders_(sh, HEAD.ATT);
  const t = table_(SHEET.ATT);
  const att = t.rows.find(a => String(a['作答ID']) === String(attemptId));
  if (!att || !attSid_(att['學號'], me.sid)) throw new Error('找不到作答紀錄');
  if (att['狀態'] !== '作答中') return { count: 0, closed: true };
  const exam = table_(SHEET.EXAM).rows.find(r => String(r['考試ID']) === String(att['考試ID']));
  if (!exam || !examOpts_(exam).lock) return { count: 0, closed: false };
  const count = (Number(att['切換次數']) || 0) + 1;
  updateRow_(SHEET.ATT, att._row, t.head, { '切換次數': count });
  if (count >= VIOLATION_LIMIT) {
    return { count: count, closed: true, result: gradeAttempt_(me, attemptId, null) };
  }
  return { count: count, closed: false, limit: VIOLATION_LIMIT };
}
function notifyTeacher_(examName, me, score, passed) {
  try {
    const to = Session.getEffectiveUser().getEmail();
    if (!to) return;
    MailApp.sendEmail(to, '【測驗交卷】' + examName,
      me.sid + ' ' + me.name + ' 已交卷，分數 ' + score + '（' + (passed ? '及格' : '不及格') + '）\n交卷時間：' + nowStr_());
  } catch (e) { /* 寄信失敗不影響交卷 */ }
}
// 目前是否結束作答（有結束時間且已過）
function ended_(exam) { const en = timeStr_(exam['結束時間']); return !!en && nowStr_() > en; }
// 該學生在此考試是否曾經及格（含本次之前已交卷的紀錄）
function anyPassed_(examId, sid, passScore) {
  return table_(SHEET.ATT).rows.some(a => String(a['考試ID']) === String(examId) && attSid_(a['學號'], sid)
    && a['狀態'] === '已交卷' && Number(a['分數']) >= passScore);
}
// 依設定判斷目前可以看到哪些內容：分數、作答記錄、公布答案、統計結果
function visibility_(o, exam, passed, passedAny) {
  const ended = ended_(exam || {});
  const pick = (map, k) => (Object.prototype.hasOwnProperty.call(map, k) ? map[k] : false);
  return {
    score: !!o.showScore,
    record: pick({ '不顯示': false, '交卷後': true, '批改後顯示': true, '測驗截止後': ended }, o.record),
    answers: pick({ '不公布': false, '交卷後': true, '及格後': !!passed, '測驗截止後': ended }, o.answers),
    stats: pick({ '不開放': false, '開放': true, '及格後開放': !!passedAny, '結束後開放': ended }, o.stats)
  };
}
// 題目檢討：依可見範圍組出每題內容（不可見的欄位不回傳）
function reviewItems_(key, ans, vis) {
  if (!vis.record && !vis.answers) return [];
  return key.map(q => {
    const raw = ans[q.id];
    const sel = (raw === undefined || raw === null || raw === '') ? null : Number(raw);
    const item = { stem: q.stem, opts: q.opts };
    if (vis.record) { item.selected = sel; item.ok = sel === q.correct; }
    if (vis.answers) item.correct = q.correct;
    return item;
  });
}
// 學生回頭查看某次作答的檢討（依設定決定能否看到）
function attemptReview(token, attemptId) {
  const me = session_(token, 'student');
  const att = table_(SHEET.ATT).rows.find(a => String(a['作答ID']) === String(attemptId));
  if (!att || !attSid_(att['學號'], me.sid)) throw new Error('找不到作答紀錄');
  if (att['狀態'] !== '已交卷') throw new Error('尚未交卷');
  const exam = table_(SHEET.EXAM).rows.find(r => String(r['考試ID']) === String(att['考試ID'])) || {};
  const o = examOpts_(exam);
  const passed = Number(att['分數']) >= o.passScore;
  const vis = visibility_(o, exam, passed, passed || anyPassed_(att['考試ID'], me.sid, o.passScore));
  let ans = {};
  try { ans = JSON.parse(String(att['作答JSON'] || '{}')) || {}; } catch (e) { ans = {}; }
  return { review: reviewItems_(JSON.parse(String(att['題目JSON'])), ans, vis), reviewOk: vis.record || vis.answers };
}
// 學生查看全班統計（不含姓名與學號）
function examStatsForStudent(token, examId) {
  const me = session_(token, 'student');
  examId = String(examId || '');
  const exam = table_(SHEET.EXAM).rows.find(r => String(r['考試ID']) === examId);
  if (!exam) throw new Error('找不到考試');
  const o = examOpts_(exam);
  if (!visibility_(o, exam, false, anyPassed_(examId, me.sid, o.passScore)).stats) throw new Error('目前尚未開放統計結果');
  const s = statsCore_(examId);
  return {
    categories: s.categories,
    questions: s.questions.map(q => ({ stem: q.stem, cat: q.cat, rate: q.rate, total: q.total }))
  };
}

function gradeAttempt_(me, attemptId, answers) {
  const t = table_(SHEET.ATT);
  const att = t.rows.find(a => String(a['作答ID']) === String(attemptId));
  if (!att || !attSid_(att['學號'], me.sid)) throw new Error('找不到作答紀錄');
  if (att['狀態'] !== '作答中') throw new Error('此次作答已交卷');

  const key = JSON.parse(String(att['題目JSON']));
  let saved = {};
  try { saved = JSON.parse(String(att['作答JSON'] || '{}')) || {}; } catch (e) { saved = {}; }
  const ans = (answers && Object.keys(answers).length) ? answers : saved;
  const exam = table_(SHEET.EXAM).rows.find(r => String(r['考試ID']) === String(att['考試ID'])) || {};
  const o = examOpts_(exam);
  let correct = 0, earned = 0, possible = 0;
  const byCat = {};
  const itemRows = [];
  key.forEach(q => {
    const raw = ans[q.id];
    const sel = (raw === undefined || raw === null || raw === '') ? null : Number(raw);
    const ok = sel === q.correct;
    const w = o.scoring === '自訂' ? (Number(o.catPts[q.code]) || 0) : 1;
    if (ok) { correct++; earned += w; }
    possible += w;
    byCat[q.cat] = byCat[q.cat] || { ok: 0, total: 0 };
    byCat[q.cat].total++;
    if (ok) byCat[q.cat].ok++;
    itemRows.push([String(attemptId), String(att['考試ID']), me.sid, me.name, q.id, q.cat, ok ? 'Y' : 'N']);
  });
  const total = key.length;
  const ratio = o.scoring === '自訂' ? (possible ? earned / possible : 0) : (total ? correct / total : 0);
  const score = Math.round(ratio * o.maxScore);
  const passed = score >= o.passScore;
  const anyPass = passed || anyPassed_(att['考試ID'], me.sid, o.passScore);

  if (itemRows.length) {
    const ish = getSheet_(SHEET.ITEM, HEAD.ITEM);
    ish.getRange(ish.getLastRow() + 1, 1, itemRows.length, HEAD.ITEM.length).setValues(itemRows);
  }
  updateRow_(SHEET.ATT, att._row, t.head, {
    '交卷時間': nowStr_(), '狀態': '已交卷', '分數': score, '答對': correct, '題數': total,
    '作答JSON': JSON.stringify(ans)
  });
  if (o.notify) notifyTeacher_(String(exam['名稱'] || ''), me, score, passed);

  const vis = visibility_(o, exam, passed, anyPass);
  return {
    score: vis.score ? score : null,
    passed: vis.score ? passed : null,
    correct: vis.score ? correct : null,
    total: total, maxScore: o.maxScore, passScore: o.passScore,
    byCat: vis.score ? byCat : {},
    review: reviewItems_(key, ans, vis),
    reviewOk: vis.record || vis.answers,
    statsOk: vis.stats
  };
}

function myResults(token) {
  const me = session_(token, 'student');
  autoSubmitExpired_(me);
  const exams = {};
  table_(SHEET.EXAM).rows.forEach(e => { exams[String(e['考試ID'])] = { name: String(e['名稱']), o: examOpts_(e), row: e }; });
  return table_(SHEET.ATT).rows
    .filter(a => attSid_(a['學號'], me.sid) && a['狀態'] === '已交卷')
    .map(a => {
      const ex = exams[String(a['考試ID'])] || { name: '', o: examOpts_({}), row: {} };
      const score = Number(a['分數']);
      const passed = score >= ex.o.passScore;
      const vis = visibility_(ex.o, ex.row, passed, passed || anyPassed_(a['考試ID'], me.sid, ex.o.passScore));
      return {
        attemptId: String(a['作答ID']), examId: String(a['考試ID']), exam: ex.name,
        no: Number(a['次數序']), time: String(a['交卷時間']),
        score: vis.score ? score : null, maxScore: ex.o.maxScore,
        passed: vis.score ? passed : null,
        correct: vis.score ? Number(a['答對']) : null, total: Number(a['題數']),
        reviewOk: vis.record || vis.answers, statsOk: vis.stats
      };
    })
    .sort((x, y) => (y.time > x.time ? 1 : -1));
}

/* ============ 統計（教師） ============ */
// examId 留空代表全部考試
function stats(token, examId) {
  session_(token, 'teacher');
  return statsCore_(examId);
}
function statsCore_(examId) {
  examId = String(examId || '');
  const examNames = {}, examPass = {};
  table_(SHEET.EXAM).rows.forEach(e => {
    examNames[String(e['考試ID'])] = String(e['名稱']);
    examPass[String(e['考試ID'])] = examOpts_(e).passScore;
  });
  const atts = table_(SHEET.ATT).rows
    .filter(a => a['狀態'] === '已交卷' && (!examId || String(a['考試ID']) === examId));
  const attIds = {};
  atts.forEach(a => { attIds[String(a['作答ID'])] = true; });
  const items = table_(SHEET.ITEM).rows.filter(r => attIds[String(r['作答ID'])]);

  // 每題正確率
  const q = {};
  items.forEach(r => {
    const k = String(r['題目ID']);
    q[k] = q[k] || { id: k, cat: String(r['分類']), total: 0, ok: 0 };
    q[k].total++;
    if (r['答對'] === 'Y') q[k].ok++;
  });
  const stemOf = {};
  bank_().forEach(b => { stemOf[b.id] = b.stem; });
  const questions = Object.keys(q).map(k => {
    const x = q[k];
    return { id: x.id, cat: x.cat, stem: stemOf[x.id] || '', total: x.total, ok: x.ok, rate: Math.round(x.ok / x.total * 100) };
  }).sort((a, b) => a.rate - b.rate || b.total - a.total);

  // 每次作答各分類正確率，再依分類取平均
  const per = {};
  items.forEach(r => {
    const k = String(r['作答ID']) + '|' + String(r['分類']);
    per[k] = per[k] || { cat: String(r['分類']), ok: 0, total: 0 };
    per[k].total++;
    if (r['答對'] === 'Y') per[k].ok++;
  });
  const catAgg = {};
  Object.keys(per).forEach(k => {
    const p = per[k];
    catAgg[p.cat] = catAgg[p.cat] || { cat: p.cat, sum: 0, n: 0 };
    catAgg[p.cat].sum += p.ok / p.total * 100;
    catAgg[p.cat].n++;
  });
  const categories = Object.keys(catAgg).sort().map(c => ({
    cat: c, avg: Math.round(catAgg[c].sum / catAgg[c].n), n: catAgg[c].n
  }));

  const attempts = atts.map(a => ({
    attemptId: String(a['作答ID']), sid: sid_(a['學號']), name: String(a['姓名']),
    exam: examNames[String(a['考試ID'])] || '', no: Number(a['次數序']), time: String(a['交卷時間']),
    score: Number(a['分數']), correct: Number(a['答對']), total: Number(a['題數']),
    passed: Number(a['分數']) >= (examPass[String(a['考試ID'])] == null ? 60 : examPass[String(a['考試ID'])]),
    violations: Number(a['切換次數']) || 0
  })).sort((x, y) => (x.sid > y.sid ? 1 : x.sid < y.sid ? -1 : (y.time > x.time ? 1 : -1)));

  return { attempts: attempts, questions: questions, categories: categories, csv: buildCsv_(atts, per, examNames) };
}

function buildCsv_(atts, per, examNames) {
  const cats = Object.keys(per).map(k => per[k].cat).filter((c, i, arr) => arr.indexOf(c) === i).sort();
  const lines = [['學號', '姓名', '考試', '次數序', '交卷時間', '分數', '答對', '題數'].concat(cats.map(c => c + '(%)'))];
  atts.forEach(a => {
    const row = [a['學號'], a['姓名'], examNames[String(a['考試ID'])] || '', a['次數序'], a['交卷時間'], a['分數'], a['答對'], a['題數']];
    cats.forEach(c => {
      const p = per[String(a['作答ID']) + '|' + c];
      row.push(p ? Math.round(p.ok / p.total * 100) : '');
    });
    lines.push(row);
  });
  return '﻿' + lines.map(r => r.map(csvCell_).join(',')).join('\r\n');
}
