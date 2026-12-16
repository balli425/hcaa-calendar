/**
 * 新竹縣建築師公會行事曆｜後台程式（綁在「新竹縣建築師公會行事曆」試算表上）
 *
 * 網頁讀取：doGet → 回傳公開活動、報名人數與報名名單（只有姓名、同行人數）、公告、假日節慶（JSON），不含會員編號、電話、用餐、備註
 * 幹部操作：試算表上方選單「公會行事曆」→ 新增活動、幹部代為報名、報名名單與統計、檢查活動資料、更新網頁資料
 *           幹部＝這份試算表的共用編輯者，用自己的 Google 帳號登入
 * 修改紀錄：在「活動」分頁改任何格子，自動補編號、更新時間，並記到「修改紀錄」
 *
 * 程式碼裡沒有任何密碼，可以放上 GitHub。
 */
const 時區 = 'Asia/Taipei';
const 快取秒數 = 300;
const 網頁網址 = 'https://balli425.github.io/hcaa-calendar/'; // 上線網址（第 5 階段開放）

const 欄 = ['編號', '狀態', '類別', '開始日', '開始時間', '結束時間', '結束日', '標題', '縣市', '新竹標示', '地點', '主辦', '說明',
  '期限事項', '報名方式', '報名說明', '報名連結', '報名截止', '名額', '公文文號', '公文連結', '資料來源', '更新者', '更新時間', '非會員報名'];
/** 報名分頁欄位（第 13 欄電話只有來賓才填，不公開） */
const 報名欄 = ['活動編號', '會員編號', '報名序號', '姓名', '事務所', '同行人數', '葷素', '備註', '狀態', '報名時間', '更新時間', '活動標題', '電話'];
const 報名方式代碼 = { '本網頁': 'internal', '外部': 'external', 'Google 表單': 'form' };

/* ───────── 共用小工具 ───────── */
function 試算表_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function 現在_() { return Utilities.formatDate(new Date(), 時區, 'yyyy-MM-dd HH:mm'); }
function 今天_() { return Utilities.formatDate(new Date(), 時區, 'yyyy-MM-dd'); }
function 回應_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function 清快取_() { CacheService.getScriptCache().remove('data'); }
function 誰_() { try { return Session.getActiveUser().getEmail() || ''; } catch (e) { return ''; } }

function 日期_(v) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, 時區, 'yyyy-MM-dd');
  const m = String(v || '').trim().match(/^(\d{2,4})\s*[\/\-.年]\s*(\d{1,2})\s*[\/\-.月]\s*(\d{1,2})/);
  if (!m) return '';
  let y = +m[1]; if (y < 1911) y += 1911;          // 民國年
  const mo = +m[2], d = +m[3];
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return '';
  return y + '-' + ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2);
}
function 時間_(v) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, 時區, 'HH:mm');
  const m = String(v || '').trim().match(/^(\d{1,2})\s*[:：]\s*(\d{2})/);
  if (!m || +m[1] > 23 || +m[2] > 59) return '';
  return ('0' + m[1]).slice(-2) + ':' + m[2];
}
function 字_(v) { return String(v == null ? '' : v).trim(); }
/** 會員編號統一成 3 碼（試算表可能把 070 自動轉成數字 70） */
function 編號_(v) { const s = 字_(v).replace(/\D/g, ''); return s ? ('000' + s).slice(-3) : ''; }

/* ───────── 網頁讀取 ───────── */
function doGet(e) {
  const c = CacheService.getScriptCache();
  const hit = c.get('data');
  if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
  const data = 讀資料_();
  const s = JSON.stringify(data);
  try { c.put('data', s, 快取秒數); } catch (err) { /* 資料太大就不快取 */ }
  return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON);
}

function 讀資料_() {
  const ss = 試算表_();
  const sh = ss.getSheetByName('活動');
  const 值 = sh.getDataRange().getValues();
  const 頭 = 值[0].map(字_);
  const ix = {}; 欄.forEach(k => ix[k] = 頭.indexOf(k));
  const g = (r, k) => ix[k] >= 0 ? r[ix[k]] : '';

  const events = [];
  for (let i = 1; i < 值.length; i++) {
    const r = 值[i];
    if (字_(g(r, '狀態')) !== '公開') continue;
    const id = 字_(g(r, '編號')), title = 字_(g(r, '標題')), date = 日期_(g(r, '開始日'));
    const cat = 字_(g(r, '類別'));
    if (!id || !title || !date || ['公會', '社團', '公文'].indexOf(cat) < 0) continue;
    const ev = { id, date, cat, title, city: 字_(g(r, '縣市')) || '地點待補', region: 字_(g(r, '新竹標示')) || '外縣市',
      org: 字_(g(r, '主辦')), place: 字_(g(r, '地點')) };
    const t1 = 時間_(g(r, '開始時間')), t2 = 時間_(g(r, '結束時間')), d2 = 日期_(g(r, '結束日'));
    if (t1) ev.time = t1;
    if (t2) ev.end_time = t2;
    if (d2 && d2 > date) ev.end_date = d2;
    const note = 字_(g(r, '說明')); if (note) ev.note = note;
    if (字_(g(r, '期限事項')) === '是') ev.due = true;
    const type = 報名方式代碼[字_(g(r, '報名方式'))];
    if (type) {
      ev.signup = { type, text: 字_(g(r, '報名說明')) || (type === 'internal' ? '本網頁報名' : '依主辦單位說明報名') };
      const url = 字_(g(r, '報名連結')); if (/^https:\/\//.test(url)) ev.signup.url = url;
      const q = parseInt(g(r, '名額'), 10); if (q > 0) ev.signup.quota = q;
      if (type === 'internal' && 字_(g(r, '非會員報名')) === '是') ev.signup.guest = true;
    }
    const regEnd = 日期_(g(r, '報名截止')); if (regEnd) ev.reg_end = regEnd;
    const doc = 字_(g(r, '公文文號')); if (doc) ev.doc = doc;
    const docUrl = 字_(g(r, '公文連結')); if (/^https:\/\/hccarch\.org\.tw\//.test(docUrl)) ev.doc_url = docUrl;
    events.push(ev);
  }
  events.sort((a, b) => (a.date + (a.time || '')).localeCompare(b.date + (b.time || '')));

  // 報名人數與名單（公開姓名、同行人數、是否候補；不公開編號、電話、用餐、備註）
  const counts = {}, signups = {};
  const rs = ss.getSheetByName('報名');
  if (rs && rs.getLastRow() > 1) {
    const v = rs.getRange(2, 1, rs.getLastRow() - 1, 9).getValues();
    v.forEach(r => {
      const id = 字_(r[0]), st = 字_(r[8]);
      if (st === '取消' || !id) return;
      const x = parseInt(r[5], 10) || 0, s = { n: 字_(r[3]), x };
      if (字_(r[1]) === '來賓') s.g = 1;
      if (st === '候補') s.w = 1; else counts[id] = (counts[id] || 0) + 1 + x;
      (signups[id] = signups[id] || []).push(s);
    });
  }

  // 國定假日與節慶（「假日節慶」分頁；放假、補班依人事行政總處辦公日曆表）
  const holidays = [];
  const hs = ss.getSheetByName('假日節慶');
  if (hs && hs.getLastRow() > 1) hs.getRange(2, 1, hs.getLastRow() - 1, 3).getValues().forEach(r => {
    const d = 日期_(r[0]), n = 字_(r[1]); if (d && n) holidays.push({ d, n, t: 字_(r[2]) || '節慶' });
  });

  // 公告：顯示到今天以後、狀態不是「隱藏」
  const notices = [];
  const ns = ss.getSheetByName('公告');
  if (ns && ns.getLastRow() > 1) {
    const today = 今天_();
    ns.getRange(2, 1, ns.getLastRow() - 1, 6).getValues().forEach(r => {
      const title = 字_(r[1]); if (!title || 字_(r[5]) === '隱藏') return;
      const until = 日期_(r[3]); if (until && until < today) return;
      notices.push({ date: 日期_(r[0]), title, body: 字_(r[2]), until, pin: 字_(r[4]) === '是' });
    });
  }
  return { ok: true, events, counts, signups, notices, holidays, updatedAt: 現在_() };
}

/* ───────── 會員報名、取消、我的報名、人次 ───────── */
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return 回應_({ ok: false, error: '資料格式錯誤' }); }
  try {
    if (b.action === 'hit') return 回應_(記人次_(b));
    if (b.action === 'whoami') return 回應_(認人_(b));
    if (b.action === 'signup') return 回應_(報名_(b));
    if (b.action === 'guest') return 回應_(來賓報名_(b));
    if (b.action === 'cancel') return 回應_(取消報名_(b));
    if (b.action === 'mine') return 回應_(我的報名_(b));
    return 回應_({ ok: false, error: '不明的操作' });
  } catch (err) { return 回應_({ ok: false, error: String(err.message || err) }); }
}

/** 姓名＋名錄 3 碼編號比對；同一姓名 15 分鐘內錯 5 次就暫停 15 分鐘 */
function 驗證會員_(name, no) {
  name = 字_(name); no = 字_(no).replace(/\D/g, '');
  if (!name) throw new Error('請選擇姓名');
  const c = CacheService.getScriptCache(), key = 'f_' + Utilities.base64EncodeWebSafe(name);
  const n = Number(c.get(key) || 0);
  if (n >= 5) throw new Error('編號輸入錯誤太多次，請 15 分鐘後再試，或洽公會幹部');
  const v = 試算表_().getSheetByName('名冊').getDataRange().getValues();
  const r = v.slice(1).find(x => 字_(x[1]) === name && 字_(x[3]) !== '否');
  if (!r) throw new Error('名冊上找不到這個姓名');
  const 正確 = 編號_(r[0]);
  if (!正確) throw new Error('名錄上沒有您的編號，請洽公會幹部代為報名');
  if (!no || 編號_(no) !== 正確) {
    c.put(key, String(n + 1), 900); Utilities.sleep(800);
    throw new Error('編號不符，請再確認（公會網站建築師名錄上的 3 碼編號）');
  }
  c.remove(key);
  return { no: 正確, name: 字_(r[1]), office: 字_(r[2]) };
}

/** 用名錄 3 碼編號認人（第一次進網頁輸入一次，之後裝置記住）；10 分鐘內全站錯 30 次就暫停 */
function 認人_(b) {
  const no = 編號_(b.no);
  if (!no) throw new Error('請輸入 3 碼編號');
  const c = CacheService.getScriptCache();
  const n = Number(c.get('who_fail') || 0);
  if (n >= 30) throw new Error('輸入錯誤太多次，請 10 分鐘後再試');
  const r = 試算表_().getSheetByName('名冊').getDataRange().getValues().slice(1)
    .find(x => 編號_(x[0]) === no && 字_(x[3]) !== '否');
  if (!r) { c.put('who_fail', String(n + 1), 600); Utilities.sleep(800); throw new Error('查無此編號，請確認公會網站建築師名錄上的 3 碼編號'); }
  return { ok: true, me: { no, name: 字_(r[1]), office: 字_(r[2]) } };
}

function 報名表_() { return 試算表_().getSheetByName('報名'); }

/** 活動是否還能從網頁報名 */
function 可報名活動_(id) {
  const ev = 讀資料_().events.find(x => x.id === 字_(id));
  if (!ev || !ev.signup || ev.signup.type !== 'internal') throw new Error('這個活動沒有開放網頁報名');
  const today = 今天_();
  if (ev.date < today) throw new Error('活動已經結束');
  if (ev.reg_end && ev.reg_end < today) throw new Error('報名已經截止');
  return ev;
}

/**
 * 寫入一筆報名（會員、來賓、幹部代報共用）
 * who：{ no, name, office, phone, match(r) }；o：{ extra, diet, note, wait }
 * 名額已滿：o.wait 為 true 就登記「候補」，否則回 full
 */
function 寫報名_(ev, who, o) {
  const extra = Math.max(0, Math.min(20, parseInt(o.extra, 10) || 0));
  const diet = ['葷', '素', '不用餐'].indexOf(字_(o.diet)) >= 0 ? 字_(o.diet) : '';
  const note = 字_(o.note).slice(0, 200);
  const quota = ev.signup && ev.signup.quota || 0;
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = 報名表_();
    const last = sh.getLastRow();
    const v = last > 1 ? sh.getRange(2, 1, last - 1, 13).getValues() : [];
    let 已報 = 0, 我的列 = -1, 序 = 0;
    v.forEach((r, i) => {
      if (字_(r[0]) !== ev.id) return;
      序++;
      const st = 字_(r[8]);
      if (st === '取消') return;
      if (who.match(r)) 我的列 = i;
      else if (st !== '候補') 已報 += 1 + (parseInt(r[5], 10) || 0);
    });
    const need = 1 + extra, 剩 = quota ? quota - 已報 : 999;
    const full = quota && need > 剩;
    const now = new Date();
    let st;
    if (我的列 >= 0) {
      st = 字_(v[我的列][8]);
      if (st === '報名' && full) return { ok: false, error: '名額不足，無法增加同行人數（目前剩 ' + Math.max(0, 剩 - 1) + ' 位可同行）' };
      if (st === '候補' && !full) st = '報名';
      sh.getRange(我的列 + 2, 6, 1, 4).setValues([[extra, diet, note, st]]);
      sh.getRange(我的列 + 2, 11).setValue(now);
    } else {
      if (full && !o.wait) return { ok: false, full: true, error: '名額已滿（名額 ' + quota + ' 人），可以登記候補，有人取消時依序遞補' };
      st = full ? '候補' : '報名';
      const row = sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, 3).setNumberFormat('@');
      sh.getRange(row, 13).setNumberFormat('@');
      sh.getRange(row, 1, 1, 13).setValues([[ev.id, who.no, String(序 + 1), who.name, who.office || '', extra, diet, note, st, now, now, ev.title, who.phone || '']]);
    }
    try { 清快取_(); } catch (err) {}
    return { ok: true, updated: 我的列 >= 0, status: st, count: 已報 + (st === '報名' ? need : 0), me: { name: who.name, no: who.no } };
  } finally { lock.releaseLock(); }
}

function 會員身分_(m) { return { no: m.no, name: m.name, office: m.office, match: r => 編號_(r[1]) === m.no }; }

function 報名_(b) {
  const m = 驗證會員_(b.name, b.no);
  return 寫報名_(可報名活動_(b.ev), 會員身分_(m), b);
}

/** 非會員（事務所同仁、來賓）報名：活動要勾「非會員報名」；填姓名、單位、手機；網頁上不能自己取消，由幹部處理 */
function 來賓報名_(b) {
  const ev = 可報名活動_(b.ev);
  if (!ev.signup.guest) throw new Error('這個活動只開放會員報名');
  const name = 字_(b.name).slice(0, 20), org = 字_(b.org).slice(0, 40), phone = 字_(b.phone).replace(/\D/g, '');
  if (name.length < 2) throw new Error('請填姓名');
  if (!/^0\d{7,9}$/.test(phone)) throw new Error('請填正確的電話（例：0912345678）');
  const c = CacheService.getScriptCache(), n = Number(c.get('guest_n') || 0);
  if (n >= 60) throw new Error('目前報名人數太多，請 10 分鐘後再試，或洽公會');
  c.put('guest_n', String(n + 1), 600);
  return 寫報名_(ev, { no: '來賓', name, office: org, phone, match: r => 字_(r[1]) === '來賓' && 字_(r[3]) === name && 字_(r[12]).replace(/\D/g, '') === phone }, b);
}

/** 有人取消後，候補依登記順序遞補（名額夠才補）；回傳遞補的姓名 */
function 遞補_(evId) {
  const ev = 讀資料_().events.find(x => x.id === evId);
  const quota = ev && ev.signup && ev.signup.quota;
  if (!quota) return [];
  const sh = 報名表_(), last = sh.getLastRow();
  if (last < 2) return [];
  const v = sh.getRange(2, 1, last - 1, 9).getValues();
  let 已報 = 0; const 補 = [];
  v.forEach(r => { if (字_(r[0]) === evId && 字_(r[8]) === '報名') 已報 += 1 + (parseInt(r[5], 10) || 0); });
  v.forEach((r, i) => {
    if (字_(r[0]) !== evId || 字_(r[8]) !== '候補') return;
    const need = 1 + (parseInt(r[5], 10) || 0);
    if (已報 + need > quota) return;
    已報 += need; 補.push(字_(r[3]));
    sh.getRange(i + 2, 9).setValue('報名'); sh.getRange(i + 2, 11).setValue(new Date());
  });
  if (補.length) 記錄_('報名', ev.title + '：候補遞補 ' + 補.join('、'));
  return 補;
}

function 取消報名_(b) {
  const m = 驗證會員_(b.name, b.no);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = 報名表_(), last = sh.getLastRow();
    if (last < 2) throw new Error('找不到報名紀錄');
    const v = sh.getRange(2, 1, last - 1, 9).getValues();
    const i = v.findIndex(r => 字_(r[0]) === 字_(b.ev) && 編號_(r[1]) === m.no && 字_(r[8]) !== '取消');
    if (i < 0) throw new Error('找不到報名紀錄');
    sh.getRange(i + 2, 9).setValue('取消');
    sh.getRange(i + 2, 11).setValue(new Date());
    const 補 = 遞補_(字_(b.ev));
    try { 清快取_(); } catch (err) {}
    return { ok: true, promoted: 補 };
  } finally { lock.releaseLock(); }
}

function 我的報名_(b) {
  const m = 驗證會員_(b.name, b.no);
  const sh = 報名表_(), last = sh.getLastRow();
  const evs = {}; 讀資料_().events.forEach(x => evs[x.id] = x);
  const list = [];
  if (last > 1) sh.getRange(2, 1, last - 1, 12).getValues().forEach(r => {
    if (編號_(r[1]) !== m.no || 字_(r[8]) === '取消') return;
    const ev = evs[字_(r[0])] || {};
    list.push({ ev: 字_(r[0]), title: ev.title || 字_(r[11]), date: ev.date || '', time: ev.time || '', city: ev.city || '',
      extra: parseInt(r[5], 10) || 0, diet: 字_(r[6]), note: 字_(r[7]), wait: 字_(r[8]) === '候補',
      at: r[9] instanceof Date ? Utilities.formatDate(r[9], 時區, 'yyyy-MM-dd HH:mm') : 字_(r[9]) });
  });
  list.sort((a, b2) => (a.date + a.time).localeCompare(b2.date + b2.time));
  return { ok: true, me: { name: m.name, no: m.no, office: m.office }, list };
}

/** 網頁人次：存在「人次」分頁（交接時跟著試算表一起帶走）；同一台裝置 30 分鐘內只算一次（由網頁判斷是否 inc） */
function 記人次_(b) {
  const ss = 試算表_();
  let sh = ss.getSheetByName('人次');
  if (!sh) { sh = ss.insertSheet('人次'); sh.getRange('A1:C1').setValues([['累計人次', '今日日期', '今日人次']]); sh.getRange('A2:C2').setValues([[0, '', 0]]); sh.getRange('B2').setNumberFormat('@'); }
  const today = 今天_();
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const v = sh.getRange('A2:C2').getValues()[0];
    let total = Number(v[0]) || 0, dayN = 字_(v[1]) === today ? (Number(v[2]) || 0) : 0;
    if (b.inc === true) { total++; dayN++; sh.getRange('A2:C2').setValues([[total, today, dayN]]); }
    return { ok: true, total, today: dayN };
  } finally { lock.releaseLock(); }
}

/* ───────── 幹部選單 ───────── */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('公會行事曆')
    .addItem('新增活動（表單）', '開新增活動表單')
    .addItem('幹部代為報名', '開代為報名表單')
    .addItem('報名名單與統計', '開報名名單')
    .addSeparator()
    .addItem('檢查活動資料', '檢查活動資料')
    .addSeparator()
    .addItem('立刻更新網頁資料', '立刻更新網頁資料')
    .addItem('開啟行事曆網頁', '開啟行事曆網頁')
    .addToUi();
}

function 開新增活動表單() {
  const h = HtmlService.createHtmlOutputFromFile('新增活動').setWidth(560).setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(h, '新增活動');
}

/** 表單送出：新增一列到「活動」 */
function 新增活動(f) {
  const title = 字_(f.title), date = 日期_(f.date);
  if (!title) throw new Error('請填活動標題');
  if (!date) throw new Error('請填開始日');
  if (['公會', '社團', '公文'].indexOf(f.cat) < 0) throw new Error('請選類別');
  const lock = LockService.getDocumentLock(); lock.waitLock(20000);
  try {
    const sh = 試算表_().getSheetByName('活動');
    const 頭 = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(字_);
    const id = '新' + Utilities.formatDate(new Date(), 時區, 'yyMMddHHmmss');
    const 值 = {
      '編號': id, '狀態': f.draft ? '草稿' : '公開', '類別': f.cat, '開始日': new Date(date + 'T00:00:00+08:00'),
      '開始時間': 時間_(f.time), '結束時間': 時間_(f.end_time), '結束日': 日期_(f.end_date) ? new Date(日期_(f.end_date) + 'T00:00:00+08:00') : '',
      '標題': title, '縣市': 字_(f.city), '新竹標示': 字_(f.region) || '外縣市', '地點': 字_(f.place), '主辦': 字_(f.org),
      '說明': 字_(f.note), '期限事項': f.due ? '是' : '', '報名方式': 字_(f.signup) || '無', '報名說明': 字_(f.signup_text),
      '報名連結': 字_(f.signup_url), '報名截止': 日期_(f.reg_end) ? new Date(日期_(f.reg_end) + 'T00:00:00+08:00') : '',
      '名額': parseInt(f.quota, 10) > 0 ? parseInt(f.quota, 10) : '', '公文文號': 字_(f.doc), '公文連結': 字_(f.doc_url),
      '資料來源': '幹部新增', '更新者': 誰_(), '更新時間': new Date(), '非會員報名': f.guest ? '是' : ''
    };
    const row = 頭.map(k => k in 值 ? 值[k] : '');
    sh.appendRow(row);
    記錄_('活動', '新增活動 ' + id + '：' + date + ' ' + title);
    清快取_();
    return id;
  } finally { lock.releaseLock(); }
}

function 檢查活動資料() {
  const sh = 試算表_().getSheetByName('活動');
  const 值 = sh.getDataRange().getValues();
  const 頭 = 值[0].map(字_);
  const g = (r, k) => r[頭.indexOf(k)];
  const 問題 = []; const ids = {};
  let 公開數 = 0;
  for (let i = 1; i < 值.length; i++) {
    const r = 值[i], 列 = i + 1;
    if (!字_(g(r, '標題')) && !字_(g(r, '開始日'))) continue;
    const 狀態 = 字_(g(r, '狀態'));
    if (狀態 === '公開') 公開數++;
    const id = 字_(g(r, '編號'));
    if (!id) 問題.push([列, '沒有編號']);
    else if (ids[id]) 問題.push([列, '編號 ' + id + ' 與第 ' + ids[id] + ' 列重複']); else ids[id] = 列;
    if (!日期_(g(r, '開始日'))) 問題.push([列, '開始日看不懂']);
    if (['公會', '社團', '公文'].indexOf(字_(g(r, '類別'))) < 0) 問題.push([列, '類別要選 公會／社團／公文']);
    if (字_(g(r, '開始時間')) && !時間_(g(r, '開始時間'))) 問題.push([列, '開始時間看不懂（請寫 14:00）']);
    if (字_(g(r, '結束時間')) && !時間_(g(r, '結束時間'))) 問題.push([列, '結束時間看不懂（請寫 15:30）']);
    if (!字_(g(r, '縣市'))) 問題.push([列, '沒有填縣市（網頁會顯示「地點待補」）']);
    if (字_(g(r, '報名方式')) === 'Google 表單' && !/^https:\/\//.test(字_(g(r, '報名連結')))) 問題.push([列, '報名方式是 Google 表單，但沒有表單連結']);
    if (['公開', '草稿', '取消'].indexOf(狀態) < 0) 問題.push([列, '狀態要選 公開／草稿／取消']);
  }
  const ui = SpreadsheetApp.getUi();
  const 表 = 問題.length
    ? '<table style="border-collapse:collapse;font:14px sans-serif">' +
      '<tr><th style="border:1px solid #333;background:#F3EADF;padding:4px 8px">列</th><th style="border:1px solid #333;background:#F3EADF;padding:4px 8px">問題</th></tr>' +
      問題.map(p => '<tr><td style="border:1px solid #333;padding:4px 8px">' + p[0] + '</td><td style="border:1px solid #333;padding:4px 8px">' + p[1] + '</td></tr>').join('') + '</table>'
    : '<p style="font:15px sans-serif">沒有發現問題。</p>';
  ui.showModalDialog(HtmlService.createHtmlOutput('<div style="font:15px sans-serif;color:#222"><p>公開活動 ' + 公開數 + ' 筆，發現問題 ' + 問題.length + ' 項。</p>' + 表 + '</div>').setWidth(520).setHeight(420), '檢查活動資料');
}

function 立刻更新網頁資料() {
  清快取_();
  const d = 讀資料_();
  SpreadsheetApp.getUi().alert('網頁資料已更新：公開活動 ' + d.events.length + ' 筆。手機上的網頁重新整理就會看到。');
}

function 開啟行事曆網頁() {
  const h = HtmlService.createHtmlOutput('<p style="font:15px sans-serif"><a href="' + 網頁網址 + '" target="_blank">開啟公會行事曆網頁</a></p>').setWidth(320).setHeight(90);
  SpreadsheetApp.getUi().showModalDialog(h, '公會行事曆網頁');
}

/* ───────── 修改紀錄 ───────── */
function 記錄_(分頁, 內容) {
  const sh = 試算表_().getSheetByName('修改紀錄');
  if (sh) sh.appendRow([new Date(), 誰_() || '（未取得帳號）', 分頁, String(內容).slice(0, 300)]);
}

/** 直接在試算表改格子：「活動」分頁自動補編號、狀態、更新時間，並寫修改紀錄 */
function onEdit(e) {
  try {
    const sh = e.range.getSheet(), name = sh.getName();
    if (['活動', '名冊', '報名', '公告'].indexOf(name) < 0 || e.range.getRow() < 2) return;
    try { 清快取_(); } catch (err) { /* 快取 5 分鐘後自然更新 */ }
    if (name === '活動') {
      const 頭 = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(字_);
      const c = k => 頭.indexOf(k) + 1;
      for (let r = e.range.getRow(); r < e.range.getRow() + e.range.getNumRows(); r++) {
        const 標題 = 字_(sh.getRange(r, c('標題')).getValue());
        if (!標題) continue;
        const idCell = sh.getRange(r, c('編號'));
        if (!字_(idCell.getValue())) idCell.setValue('新' + Utilities.formatDate(new Date(), 時區, 'yyMMddHHmmss') + (r % 10));
        const st = sh.getRange(r, c('狀態'));
        if (!字_(st.getValue())) st.setValue('公開');
        sh.getRange(r, c('更新時間')).setValue(new Date());
        const who = 誰_(); if (who) sh.getRange(r, c('更新者')).setValue(who);
      }
    }
    // 幹部在「報名」分頁把狀態改成「取消」：候補自動遞補
    if (name === '報名' && 字_(e.value) === '取消' && e.range.getColumn() === 9) 遞補_(字_(sh.getRange(e.range.getRow(), 1).getValue()));
    const v = e.range.getNumRows() * e.range.getNumColumns() === 1 ? '改為「' + 字_(e.value) + '」' : '（多格）';
    記錄_(name, e.range.getA1Notation() + ' ' + v);
  } catch (err) { /* 紀錄失敗不影響編輯 */ }
}

/* ───────── 幹部代為報名、報名名單與統計 ───────── */
function 開代為報名表單() {
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('代為報名').setWidth(560).setHeight(620), '幹部代為報名');
}
function 開報名名單() {
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('報名名單').setWidth(720).setHeight(680), '報名名單與統計');
}

/** 代報表單用：還沒結束、開放本網頁報名的活動，以及名冊（含沒有編號的會員） */
function 代報資料() {
  const today = 今天_(), d = 讀資料_();
  const events = d.events.filter(e => e.signup && e.signup.type === 'internal' && (e.end_date || e.date) >= today)
    .map(e => ({ id: e.id, label: e.date.slice(5).replace('-', '/') + ' ' + e.title, quota: e.signup.quota || 0, count: d.counts[e.id] || 0 }));
  const members = 試算表_().getSheetByName('名冊').getDataRange().getValues().slice(1)
    .filter(r => 字_(r[1]) && 字_(r[3]) !== '否').map(r => ({ no: 編號_(r[0]), name: 字_(r[1]), office: 字_(r[2]) }));
  return { events, members };
}

/** 幹部代報：會員（含沒有編號的）或非會員；報名截止後幹部仍可代報 */
function 幹部代報名(f) {
  const ev = 讀資料_().events.find(x => x.id === 字_(f.ev));
  if (!ev || !ev.signup || ev.signup.type !== 'internal') throw new Error('請選活動');
  let who;
  if (f.kind === 'guest') {
    const name = 字_(f.name), phone = 字_(f.phone).replace(/\D/g, '');
    if (name.length < 2) throw new Error('請填來賓姓名');
    who = { no: '來賓', name, office: 字_(f.org), phone, match: r => 字_(r[1]) === '來賓' && 字_(r[3]) === name };
  } else {
    const m = 代報資料().members.find(x => x.name === 字_(f.member));
    if (!m) throw new Error('請選會員');
    who = m.no ? 會員身分_(m) : { no: '代報', name: m.name, office: m.office, match: r => 字_(r[1]) === '代報' && 字_(r[3]) === m.name };
  }
  const note = 字_(f.note);
  const r = 寫報名_(ev, who, { extra: f.extra, diet: f.diet, note: note ? note + '（幹部代報）' : '幹部代報', wait: !!f.wait });
  if (!r.ok) throw new Error(r.full ? r.error.replace('可以登記候補', '要登記候補請勾「額滿時登記候補」') : r.error);
  記錄_('報名', '幹部代報 ' + ev.title + '：' + who.name + '（' + r.status + '）');
  return who.name + (r.updated ? ' 的報名已更新' : ' 已' + (r.status === '候補' ? '登記候補' : '報名')) + '（' + ev.title + '）';
}

/** 某活動的報名名單、人數與用餐統計，另附可貼到 LINE 的文字 */
function 名單資料(id) {
  const ev = 讀資料_().events.find(x => x.id === 字_(id));
  if (!ev) throw new Error('找不到這個活動');
  const sh = 報名表_(), last = sh.getLastRow();
  const v = last > 1 ? sh.getRange(2, 1, last - 1, 13).getValues() : [];
  const rows = [], wait = [];
  const st = { 本人: 0, 同行: 0, 葷: 0, 素: 0, 不用餐: 0, 未填: 0 };
  v.forEach(r => {
    if (字_(r[0]) !== ev.id || 字_(r[8]) === '取消') return;
    const x = parseInt(r[5], 10) || 0, d = 字_(r[6]);
    const o = { name: 字_(r[3]), office: 字_(r[4]), extra: x, diet: d, note: 字_(r[7]),
      kind: 字_(r[1]) === '來賓' ? '來賓' : (字_(r[1]) === '代報' ? '會員（代報）' : '會員'), phone: 字_(r[12]) };
    if (字_(r[8]) === '候補') { wait.push(o); return; }
    rows.push(o); st.本人++; st.同行 += x;
    st[d && st[d] != null ? d : '未填'] += 1 + x;
  });
  const 總 = st.本人 + st.同行;
  let txt = '【' + ev.title + '】報名名單\n日期：' + ev.date.replace(/-/g, '/') + (ev.time ? ' ' + ev.time : '') + (ev.place ? '\n地點：' + ev.place : '') +
    '\n已報名 ' + st.本人 + ' 位，含同行共 ' + 總 + ' 人' + (ev.signup && ev.signup.quota ? '（名額 ' + ev.signup.quota + ' 人）' : '') + '\n';
  rows.forEach((o, i) => { txt += (i + 1) + '. ' + o.name + (o.office ? '（' + o.office + '）' : '') + (o.extra ? '＋' + o.extra : '') + '\n'; });
  if (wait.length) txt += '候補：' + wait.map(o => o.name + (o.extra ? '＋' + o.extra : '')).join('、') + '\n';
  if (ev.cat === '公會') txt += '用餐：葷 ' + st.葷 + '、素 ' + st.素 + '、不用餐 ' + st.不用餐 + (st.未填 ? '、未填 ' + st.未填 : '') + '\n';
  return { title: ev.title, date: ev.date, time: ev.time || '', place: ev.place || '', quota: ev.signup && ev.signup.quota || 0, cat: ev.cat, rows, wait, st, total: 總, text: txt.trim() };
}

function 名單活動清單() {
  return 讀資料_().events.filter(e => e.signup && e.signup.type === 'internal')
    .map(e => ({ id: e.id, label: e.date.slice(5).replace('-', '/') + ' ' + e.title, past: (e.end_date || e.date) < 今天_() }));
}

/** 把名單寫到「報名名單」分頁，方便列印 */
function 名單寫入分頁(id) {
  const d = 名單資料(id), ss = 試算表_();
  const sh = ss.getSheetByName('報名名單') || ss.insertSheet('報名名單');
  sh.clear();
  const out = [[d.title, '', '', '', '', '', ''], ['日期：' + d.date + ' ' + d.time + (d.place ? '　地點：' + d.place : ''), '', '', '', '', '', ''],
    ['序', '姓名', '事務所／單位', '身分', '同行', '用餐', '備註']];
  d.rows.forEach((o, i) => out.push([i + 1, o.name, o.office, o.kind, o.extra, o.diet, o.note]));
  d.wait.forEach(o => out.push(['候補', o.name, o.office, o.kind, o.extra, o.diet, o.note]));
  out.push(['', '', '', '', '', '', '']);
  out.push(['合計', '已報名 ' + d.st.本人 + ' 位，含同行共 ' + d.total + ' 人' + (d.quota ? '（名額 ' + d.quota + ' 人）' : ''), '', '', '', '', '']);
  if (d.cat === '公會') out.push(['用餐', '葷 ' + d.st.葷 + '、素 ' + d.st.素 + '、不用餐 ' + d.st.不用餐 + (d.st.未填 ? '、未填 ' + d.st.未填 : ''), '', '', '', '', '']);
  sh.getRange(1, 1, out.length, 7).setValues(out);
  sh.getRange(1, 1).setFontSize(14).setFontWeight('bold');
  const n = 1 + d.rows.length + d.wait.length;
  sh.getRange(3, 1, 1, 7).setBackground('#F3EADF').setFontWeight('bold');
  sh.getRange(3, 1, n, 7).setBorder(true, true, true, true, true, true, '#333333', SpreadsheetApp.BorderStyle.SOLID);
  sh.setColumnWidths(1, 7, 110); sh.setColumnWidth(2, 120); sh.setColumnWidth(3, 200); sh.setColumnWidth(7, 220);
  ss.setActiveSheet(sh);
  return '已寫到「報名名單」分頁（' + d.title + '）';
}
