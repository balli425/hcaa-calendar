/**
 * 新竹縣建築師公會行事曆｜後台程式（綁在「新竹縣建築師公會行事曆」試算表上）
 *
 * 網頁讀取：doGet → 回傳公開活動、報名人數與報名名單（只有姓名、同行人數）、公告、假日節慶（JSON），不含會員編號、電話、用餐、備註
 * 幹部操作：①網頁「幹部專區」用 名錄編號＋個人幹部密碼 登入：新增／修改／取消活動、報名名單、代為報名
 *           ②試算表上方選單「公會行事曆」：同上功能，另有設定幹部密碼、檢查活動資料、更新網頁資料
 *           幹部＝這份試算表的共用編輯者，用自己的 Google 帳號登入
 * 修改紀錄：在「活動」分頁改任何格子，自動補編號、更新時間，並記到「修改紀錄」
 *
 * 程式碼裡沒有任何密碼，可以放上 GitHub。
 */
const 時區 = 'Asia/Taipei';
const 快取秒數 = 300;
const 網頁網址 = 'https://balli425.github.io/hcaa-calendar/'; // 上線網址（第 5 階段開放）

const 欄 = ['編號', '狀態', '類別', '開始日', '開始時間', '結束時間', '結束日', '標題', '縣市', '新竹標示', '地點', '主辦', '說明',
  '期限事項', '報名方式', '報名說明', '報名連結', '報名截止', '名額', '公文文號', '公文連結', '資料來源', '更新者', '更新時間', '非會員報名', '可取消報名', '可修改報名'];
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

/** 一筆報名裡吃素的人數：選「素」＝全部；選「葷」但備註寫「N 位素食」＝其中 N 位 */
function 素食數_(餐, 備註, 人數) {
  if (餐 === '素') return 人數;
  const m = 餐 === '葷' && 字_(備註).match(/(\d+)\s*位素食/);
  return m ? Math.min(人數, +m[1]) : 0;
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
      // 報名後會員能不能自己取消、修改：由建立活動的幹部決定（空白＝可以）
      if (type === 'internal' && 字_(g(r, '可取消報名')) === '否') ev.signup.nocancel = true;
      if (type === 'internal' && 字_(g(r, '可修改報名')) === '否') ev.signup.nomodify = true;
    }
    const regEnd = 日期_(g(r, '報名截止')); if (regEnd) ev.reg_end = regEnd;
    const doc = 字_(g(r, '公文文號')); if (doc) ev.doc = doc;
    const docUrl = 字_(g(r, '公文連結')); if (/^https:\/\/hccarch\.org\.tw\//.test(docUrl)) ev.doc_url = docUrl;
    events.push(ev);
  }
  events.sort((a, b) => (a.date + (a.time || '')).localeCompare(b.date + (b.time || '')));

  // 報名人數與名單（公開姓名、同行人數、是否候補；葷素自 2026-12-31 起公開，供會員核對；不公開編號、電話、備註）
  const counts = {}, signups = {};
  const rs = ss.getSheetByName('報名');
  if (rs && rs.getLastRow() > 1) {
    const v = rs.getRange(2, 1, rs.getLastRow() - 1, 9).getValues();
    v.forEach(r => {
      const id = 字_(r[0]), st = 字_(r[8]);
      if (st === '取消' || !id) return;
      const x = parseInt(r[5], 10) || 0, s = { n: 字_(r[3]), x };
      if (字_(r[1]) === '來賓') s.g = 1;
      const 餐 = 字_(r[6]), 素 = 素食數_(餐, r[7], 1 + x);
      if (餐) s.d = 餐;
      if (餐 === '葷' && 素) s.v = 素;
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
    if (b.action === 'staffLogin') return 回應_(幹部登入_(b));
    if (String(b.action).indexOf('staff') === 0) return 回應_(幹部操作_(b));
    if (b.action === 'whoami') return 回應_(認人_(b));
    if (b.action === 'signup') return 回應_(報名_(b));
    if (b.action === 'guest') return 回應_(來賓報名_(b));
    if (b.action === 'cancel') return 回應_(取消報名_(b));
    if (b.action === 'mine') return 回應_(我的報名_(b));
    if (b.action === 'pushSub') return 回應_(訂閱推播_(b));
    if (b.action === 'pushUnsub') return 回應_(取消推播_(b));
    if (b.action === 'pushTest') return 回應_(測試推播_(b));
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
      if (who.self && ev.signup && ev.signup.nomodify) return { ok: false, error: '這個活動報名後不能自行修改，要更改請洽公會幹部' };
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
  return 寫報名_(可報名活動_(b.ev), Object.assign(會員身分_(m), { self: true }), b);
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
  return 寫報名_(ev, { self: true, no: '來賓', name, office: org, phone, match: r => 字_(r[1]) === '來賓' && 字_(r[3]) === name && 字_(r[12]).replace(/\D/g, '') === phone }, b);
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
    // 幹部設定「不可取消報名」：已報名的不能自己取消（候補可以取消，不影響名額）
    const ev = 讀資料_().events.find(x => x.id === 字_(b.ev));
    if (字_(v[i][8]) === '報名' && ev && ev.signup && ev.signup.nocancel) throw new Error('這個活動報名後不能自行取消，要取消請洽公會幹部');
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
    .addItem('設定幹部密碼', '開幹部密碼')
    .addSeparator()
    .addItem('檢查活動資料', '檢查活動資料')
    .addSeparator()
    .addItem('立刻更新網頁資料', '立刻更新網頁資料')
    .addItem('開啟行事曆網頁', '開啟行事曆網頁')
    .addSeparator()
    .addItem('授權每日早報通知（第一次使用）', '授權推播')
    .addItem('啟用上班日早上 8 點早報', '啟用每日早報')
    .addItem('停用每天早報', '停用每日早報')
    .addToUi();
}

function 開新增活動表單() {
  const h = HtmlService.createHtmlOutputFromFile('新增活動').setWidth(560).setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(h, '新增活動');
}

/** 試算表選單的表單送出：新增一列到「活動」 */
function 新增活動(f) { return 存活動_(Object.assign({}, f, { id: '', status: f.draft ? '草稿' : '公開' }), 誰_()).id; }

/**
 * 新增或修改活動（網頁幹部專區、試算表表單共用）
 * f.id 有值且找得到 → 修改那一列（沒給的欄位保留原值）；否則新增
 */
function 存活動_(f, who) {
  const title = 字_(f.title), date = 日期_(f.date);
  if (!title) throw new Error('請填活動標題');
  if (!date) throw new Error('請填開始日');
  if (['公會', '社團', '公文'].indexOf(f.cat) < 0) throw new Error('請選類別');
  const signup = ['無', '本網頁', '外部', 'Google 表單'].indexOf(字_(f.signup)) >= 0 ? 字_(f.signup) : '無';
  if (signup === 'Google 表單' && !/^https:\/\//.test(字_(f.signup_url))) throw new Error('報名方式是 Google 表單，請貼上表單網址（https:// 開頭）');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = 試算表_().getSheetByName('活動');
    // 新欄位（可取消報名、可修改報名）若試算表還沒有，補在最後面
    const 有頭 = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(字_);
    欄.filter(k => 有頭.indexOf(k) < 0).forEach(k => { const c = sh.getLastColumn() + 1; if (sh.getMaxColumns() < c) sh.insertColumnAfter(sh.getMaxColumns()); sh.getRange(1, c).setValue(k).setFontWeight('bold'); });
    const 頭 = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(字_);
    let row = -1, 舊 = null;
    if (字_(f.id) && sh.getLastRow() > 1) {
      const v = sh.getRange(2, 1, sh.getLastRow() - 1, 頭.length).getValues();
      const i = v.findIndex(r => 字_(r[頭.indexOf('編號')]) === 字_(f.id));
      if (i >= 0) { row = i + 2; 舊 = v[i]; }
    }
    const id = row > 0 ? 字_(f.id) : '新' + Utilities.formatDate(new Date(), 時區, 'yyMMddHHmmss');
    const d = s => 日期_(s) ? new Date(日期_(s) + 'T00:00:00+08:00') : '';
    const 值 = {
      '編號': id, '狀態': ['公開', '草稿', '取消'].indexOf(f.status) >= 0 ? f.status : '公開', '類別': f.cat, '開始日': d(date),
      '開始時間': 時間_(f.time), '結束時間': 時間_(f.end_time), '結束日': d(f.end_date),
      '標題': title, '縣市': 字_(f.city), '新竹標示': 字_(f.region) || '外縣市', '地點': 字_(f.place), '主辦': 字_(f.org),
      '說明': 字_(f.note), '期限事項': f.due ? '是' : '', '報名方式': signup, '報名說明': 字_(f.signup_text),
      '報名連結': 字_(f.signup_url), '報名截止': d(f.reg_end),
      '名額': parseInt(f.quota, 10) > 0 ? parseInt(f.quota, 10) : '', '公文文號': 字_(f.doc), '公文連結': 字_(f.doc_url),
      '更新者': who || '', '更新時間': new Date(), '非會員報名': f.guest ? '是' : ''
    };
    // 沒給這兩項（舊版網頁、試算表表單）就保留原值；新增時空白＝可以
    if (typeof f.can_cancel === 'boolean') 值['可取消報名'] = f.can_cancel ? '是' : '否';
    if (typeof f.can_modify === 'boolean') 值['可修改報名'] = f.can_modify ? '是' : '否';
    if (row < 0) 值['資料來源'] = f.source || '幹部新增';
    const out = 頭.map((k, j) => k in 值 ? 值[k] : (舊 ? 舊[j] : ''));
    if (row > 0) sh.getRange(row, 1, 1, out.length).setValues([out]);
    else { row = sh.getLastRow() + 1; sh.getRange(row, 1).setNumberFormat('@'); sh.getRange(row, 1, 1, out.length).setValues([out]); }
    記錄_('活動', (舊 ? '修改活動 ' : '新增活動 ') + id + '：' + date + ' ' + title + '（' + 值['狀態'] + '）', who);
    try { 清快取_(); } catch (err) {}
    return { id, updated: !!舊 };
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
function 記錄_(分頁, 內容, who) {
  const sh = 試算表_().getSheetByName('修改紀錄');
  if (sh) sh.appendRow([new Date(), who || 誰_() || '（未取得帳號）', 分頁, String(內容).slice(0, 300)]);
}

/** 直接在試算表改格子：「活動」分頁自動補編號、狀態、更新時間，並寫修改紀錄 */
function onEdit(e) {
  try {
    const sh = e.range.getSheet(), name = sh.getName();
    // 「幹部」分頁直接打密碼：馬上改成加密，舊的登入憑證作廢；密碼不寫進修改紀錄
    if (name === '幹部' && e.range.getRow() >= 2 && e.range.getColumn() <= 5 && e.range.getLastColumn() >= 5) {
      for (let r = e.range.getRow(); r <= e.range.getLastRow(); r++) {
        const p = 字_(sh.getRange(r, 5).getValue());
        if (p && !已加密_(p)) sh.getRange(r, 5, 1, 2).setValues([[加密密碼_(p), '']]);
      }
      記錄_('幹部', '第 ' + e.range.getRow() + ' 列設定幹部密碼（已加密）');
      return;
    }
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
  記錄_('報名', '幹部代報 ' + ev.title + '：' + who.name + '（' + r.status + '）', f._who);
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
    const 素 = d === '葷' ? 素食數_(d, r[7], 1 + x) : 0;
    st[d && st[d] != null ? d : '未填'] += 1 + x - 素; st.素 += 素;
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

/* ───────── 網頁幹部專區：名錄編號＋個人幹部密碼 ───────── */
// 「幹部」分頁：編號、姓名、職稱、啟用、密碼（加鹽雜湊，看不到原密碼）、登入憑證（雜湊＋到期，最多 5 台裝置）、最後登入
const 幹部頭 = ['編號', '姓名', '職稱', '啟用', '密碼（打完或登入後會自動加密成一串亂碼，原密碼不變）', '登入憑證（系統自動填，勿改）', '最後登入'];
const 幹部登入天數 = 30;

function 幹部表_() {
  const ss = 試算表_();
  let sh = ss.getSheetByName('幹部');
  if (!sh) {
    sh = ss.insertSheet('幹部');
    sh.getRange(1, 1, 1, 幹部頭.length).setValues([幹部頭]).setFontWeight('bold').setBackground('#F3EADF');
    sh.setFrozenRows(1);
  }
  // 編號、密碼一律純文字，0 開頭的編號或密碼才不會被吃掉
  if (sh.getRange('E2').getNumberFormat() !== '@') { sh.getRange('A:A').setNumberFormat('@'); sh.getRange('E:E').setNumberFormat('@'); }
  return sh;
}
function 雜湊_(s) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)); }
function 加密密碼_(pw) { const salt = Utilities.getUuid(); return salt + '$' + 雜湊_(salt + pw); }
function 已加密_(s) { return /^[0-9a-f-]{36}\$[A-Za-z0-9+\/=]{44}$/.test(字_(s)); }
function 幹部列_(no) {
  const sh = 幹部表_(), v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (編號_(v[i][0]) === no) return { sh, row: i + 1, r: v[i] };
  return null;
}
function 有效憑證_(s) { return 字_(s).split(' ').filter(x => { const q = x.split('|'); return q.length === 2 && +q[1] > Date.now(); }); }

/** 登入：同一編號 15 分鐘內錯 5 次就暫停 */
function 幹部登入_(b) {
  const no = 編號_(b.no), pw = 字_(b.pw);
  const c = CacheService.getScriptCache(), key = 'sf_' + no, n = Number(c.get(key) || 0);
  if (n >= 5) throw new Error('密碼錯誤太多次，請 15 分鐘後再試');
  const x = no ? 幹部列_(no) : null;
  const 存 = x ? 字_(x.r[4]) : '';
  // 管理員直接在「幹部」分頁打的密碼（還沒加密）也接受，登入成功後立刻改成加密
  const ok = x && 字_(x.r[3]) !== '否' && 存 && pw &&
    (已加密_(存) ? 雜湊_(存.split('$')[0] + pw) === 存.split('$')[1] : 存 === pw);
  if (!ok) { c.put(key, String(n + 1), 900); Utilities.sleep(800); throw new Error(x && !存 ? '這個編號還沒有幹部密碼，請洽管理員設定' : '編號或幹部密碼不對'); }
  c.remove(key);
  if (!已加密_(存)) x.sh.getRange(x.row, 5).setValue(加密密碼_(pw));
  const tok = Utilities.getUuid() + Utilities.getUuid();
  const list = 有效憑證_(x.r[5]).slice(-4);
  list.push(雜湊_(tok) + '|' + (Date.now() + 幹部登入天數 * 864e5));
  x.sh.getRange(x.row, 6, 1, 2).setValues([[list.join(' '), new Date()]]);
  return { ok: true, staff: { no, name: 字_(x.r[1]), title: 字_(x.r[2]) }, token: no + '.' + tok };
}

function 驗證幹部_(token) {
  const s = 字_(token), i = s.indexOf('.');
  const no = i > 0 ? 編號_(s.slice(0, i)) : '', x = no ? 幹部列_(no) : null;
  const h = i > 0 ? 雜湊_(s.slice(i + 1)) : '';
  if (!x || 字_(x.r[3]) === '否' || !有效憑證_(x.r[5]).some(p => p.split('|')[0] === h)) throw new Error('請重新登入幹部專區');
  return { no, name: 字_(x.r[1]), title: 字_(x.r[2]), x, h };
}

function 幹部操作_(b) {
  const st = 驗證幹部_(b.token), who = st.name + (st.title ? '（' + st.title + '）' : '');
  switch (b.action) {
    case 'staffMe': return { ok: true, staff: { no: st.no, name: st.name, title: st.title } };
    case 'staffEvents': return { ok: true, events: 幹部活動清單_() };
    case 'staffSave': return Object.assign({ ok: true }, 存活動_(b.ev || {}, who));
    case 'staffList': return Object.assign({ ok: true }, 名單資料(b.id));
    case 'staffMembers': return { ok: true, members: 代報資料().members };
    case 'staffProxy': return { ok: true, msg: 幹部代報名(Object.assign({}, b.f, { _who: who })) };
    case 'staffCancel': return Object.assign({ ok: true }, 幹部取消報名_(b, who));
    case 'staffPw': {
      if (字_(b.pw).length < 3) throw new Error('新密碼至少 3 個字');
      const salt = Utilities.getUuid();
      st.x.sh.getRange(st.x.row, 5, 1, 2).setValues([[salt + '$' + 雜湊_(salt + 字_(b.pw)), 有效憑證_(st.x.r[5]).filter(p => p.split('|')[0] === st.h).join(' ')]]);
      記錄_('幹部', '更改自己的幹部密碼', who);
      return { ok: true };
    }
    case 'staffLogout':
      st.x.sh.getRange(st.x.row, 6).setValue(有效憑證_(st.x.r[5]).filter(p => p.split('|')[0] !== st.h).join(' '));
      return { ok: true };
  }
  throw new Error('不明的操作');
}

/** 幹部專區的活動清單：近 60 天起的所有活動（含草稿、取消），欄位照表單 */
function 幹部活動清單_() {
  const sh = 試算表_().getSheetByName('活動'), v = sh.getDataRange().getValues(), 頭 = v[0].map(字_);
  const g = (r, k) => 頭.indexOf(k) >= 0 ? r[頭.indexOf(k)] : '';
  const from = Utilities.formatDate(new Date(Date.now() - 60 * 864e5), 時區, 'yyyy-MM-dd');
  const 數 = 讀資料_().counts;
  const out = [];
  v.slice(1).forEach(r => {
    const id = 字_(g(r, '編號')), date = 日期_(g(r, '開始日'));
    if (!id || !date || (日期_(g(r, '結束日')) || date) < from) return;
    out.push({ id, status: 字_(g(r, '狀態')) || '公開', cat: 字_(g(r, '類別')), date, time: 時間_(g(r, '開始時間')), end_time: 時間_(g(r, '結束時間')),
      end_date: 日期_(g(r, '結束日')), title: 字_(g(r, '標題')), city: 字_(g(r, '縣市')), region: 字_(g(r, '新竹標示')), place: 字_(g(r, '地點')),
      org: 字_(g(r, '主辦')), note: 字_(g(r, '說明')), due: 字_(g(r, '期限事項')) === '是', signup: 字_(g(r, '報名方式')) || '無',
      signup_text: 字_(g(r, '報名說明')), signup_url: 字_(g(r, '報名連結')), reg_end: 日期_(g(r, '報名截止')), quota: parseInt(g(r, '名額'), 10) || '',
      guest: 字_(g(r, '非會員報名')) === '是', can_cancel: 字_(g(r, '可取消報名')) !== '否', can_modify: 字_(g(r, '可修改報名')) !== '否', doc: 字_(g(r, '公文文號')), doc_url: 字_(g(r, '公文連結')), count: 數[id] || 0 });
  });
  return out.sort((a, b) => (a.date + a.time).localeCompare(b.date + b.time));
}

/** 幹部取消某人的報名（依名單上的姓名），候補自動遞補 */
function 幹部取消報名_(b, who) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = 報名表_(), last = sh.getLastRow();
    const v = last > 1 ? sh.getRange(2, 1, last - 1, 9).getValues() : [];
    const i = v.findIndex(r => 字_(r[0]) === 字_(b.id) && 字_(r[3]) === 字_(b.name) && 字_(r[8]) !== '取消');
    if (i < 0) throw new Error('找不到這筆報名');
    sh.getRange(i + 2, 9).setValue('取消'); sh.getRange(i + 2, 11).setValue(new Date());
    記錄_('報名', '幹部取消報名 ' + 字_(b.id) + '：' + 字_(b.name), who);
    const promoted = 遞補_(字_(b.id));
    try { 清快取_(); } catch (err) {}
    return { promoted };
  } finally { lock.releaseLock(); }
}

/* 試算表選單：設定幹部密碼（管理員替幹部設定或重設；幹部也可以在網頁自己改） */
function 開幹部密碼() {
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('幹部密碼').setWidth(560).setHeight(560), '設定幹部密碼');
}
function 幹部密碼資料() {
  const v = 幹部表_().getDataRange().getValues().slice(1);
  return { staff: v.filter(r => 字_(r[1])).map(r => ({ no: 編號_(r[0]), name: 字_(r[1]), title: 字_(r[2]), on: 字_(r[3]) !== '否', hasPw: 字_(r[4]).indexOf('$') > 0 })),
    members: 代報資料().members.filter(m => m.no) };
}
function 設定幹部(f) {
  const m = 代報資料().members.find(x => x.no === 編號_(f.no));
  if (!m) throw new Error('請選會員（名冊上要有 3 碼編號）');
  const pw = 字_(f.pw);
  if (pw && pw.length < 3) throw new Error('密碼至少 3 個字');
  const x = 幹部列_(m.no), sh = 幹部表_();
  const row = x ? x.row : sh.getLastRow() + 1;
  if (!x) { sh.getRange(row, 1).setNumberFormat('@'); sh.getRange(row, 1, 1, 2).setValues([[m.no, m.name]]); }
  sh.getRange(row, 3, 1, 2).setValues([[字_(f.title), f.on === false ? '否' : '是']]);
  if (pw) sh.getRange(row, 5, 1, 2).setValues([[加密密碼_(pw), '']]);
  if (f.on === false) sh.getRange(row, 6).setValue('');
  記錄_('幹部', (x ? '更新幹部 ' : '新增幹部 ') + m.name + (pw ? '，設定密碼' : '') + (f.on === false ? '，停用' : ''));
  return m.name + (pw ? ' 的幹部密碼已設定' : ' 已更新') + (f.on === false ? '（已停用）' : '');
}

/* ───────── 每日早報通知（第 5 階段；Firebase 雲端訊息 FCM HTTP v1） ─────────
 * 會員在網頁按「開啟通知」→ 網頁取得通知識別碼 → 存到「推播訂閱」分頁
 * 發送：用部署者（試用期為匠）的 Google 授權呼叫 FCM，不需要任何私密金鑰
 * 轉移到公會帳號：改下面的 推播專案，並由公會帳號重新部署、授權 */
const 推播專案 = 'hcaa-calendar';   // Firebase 專案 ID（公開值）
const 訂閱欄 = ['識別碼', '會員編號', '姓名', '裝置', '狀態', '訂閱時間', '最後發送', '發送結果'];

function 訂閱表_() {
  const ss = 試算表_();
  let sh = ss.getSheetByName('推播訂閱');
  if (!sh) {
    sh = ss.insertSheet('推播訂閱');
    sh.getRange(1, 1, 1, 訂閱欄.length).setValues([訂閱欄]).setFontWeight('bold').setBackground('#F3E9DC');
    sh.setFrozenRows(1);
    sh.getRange('B:B').setNumberFormat('@');
    sh.setColumnWidth(1, 160); sh.setColumnWidth(8, 260);
  }
  return sh;
}
function 合法識別碼_(t) { return /^[A-Za-z0-9_:\-]{100,500}$/.test(字_(t)); }
function 找訂閱_(sh, token) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const v = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (字_(v[i][0]) === token) return i + 2;
  return -1;
}

function 訂閱推播_(b) {
  const token = 字_(b.token);
  if (!合法識別碼_(token)) return { ok: false, error: '通知識別碼不正確' };
  const c = CacheService.getScriptCache(), n = Number(c.get('sub_n') || 0);
  if (n > 120) return { ok: false, error: '目前訂閱的人很多，請 10 分鐘後再試' };
  c.put('sub_n', String(n + 1), 600);
  let no = 編號_(b.no), name = '';
  if (no) {
    const r = 試算表_().getSheetByName('名冊').getDataRange().getValues().slice(1).find(x => 編號_(x[0]) === no && 字_(x[3]) !== '否');
    if (r) name = 字_(r[1]); else no = '';
  }
  const dev = 字_(b.dev).slice(0, 30);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = 訂閱表_(), row = 找訂閱_(sh, token);
    if (row > 0) sh.getRange(row, 2, 1, 5).setValues([[no, name, dev, '訂閱', new Date()]]);
    else {
      const r = sh.getLastRow() + 1;
      sh.getRange(r, 2).setNumberFormat('@');
      sh.getRange(r, 1, 1, 6).setValues([[token, no, name, dev, '訂閱', new Date()]]);
    }
  } finally { lock.releaseLock(); }
  記錄_('推播訂閱', (name || '未登入會員') + ' 訂閱早報通知（' + dev + '）', name || '網頁');
  return { ok: true };
}

function 取消推播_(b) {
  const token = 字_(b.token);
  if (!合法識別碼_(token)) return { ok: true };
  const sh = 訂閱表_(), row = 找訂閱_(sh, token);
  if (row > 0) sh.getRange(row, 5).setValue('取消');
  return { ok: true };
}

/** 會員自己按「傳一則測試通知給我」：只發給這個識別碼，10 分鐘內最多 3 次 */
function 測試推播_(b) {
  const token = 字_(b.token);
  if (!合法識別碼_(token)) return { ok: false, error: '這支裝置還沒訂閱，請先按「開啟通知」' };
  const sh = 訂閱表_(), row = 找訂閱_(sh, token);
  if (row < 0 || 字_(sh.getRange(row, 5).getValue()) !== '訂閱') return { ok: false, error: '這支裝置還沒訂閱，請先按「開啟通知」' };
  const c = CacheService.getScriptCache(), key = 't_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token)).slice(0, 20);
  const n = Number(c.get(key) || 0);
  if (n >= 3) return { ok: false, error: '測試太多次了，請 10 分鐘後再試' };
  c.put(key, String(n + 1), 600);
  const m = 早報通知內容_(今天_());
  const r = 發推播_(token, '（測試）' + m.title, m.body, 'hcaa-test-' + Date.now());
  sh.getRange(row, 7, 1, 2).setValues([[new Date(), r.ok ? '成功（測試）' : (r.gone ? '失效：' : '失敗：') + r.error]]);
  if (r.gone) sh.getRange(row, 5).setValue('失效');
  return r.ok ? { ok: true } : { ok: false, error: r.gone ? '這支裝置的訂閱已失效，請先「取消訂閱」再重新「開啟通知」' : '通知服務暫時無法傳送，請稍後再試' };
}

/** 呼叫 FCM 發一則通知；識別碼失效時 gone = true
 * 2026-12-21 改：①tag 每則不同（早報用日期），新通知不會把手機上前一則「靜靜換掉」而不響不跳；
 * ②標成緊急（Urgency: high），iPhone 省電時也準時送；12 小時內送不到就不送（過時的早報沒用）；
 * ③連線錯誤、通知服務忙碌（429、5xx）自動重試，最多 3 次 */
function 發推播_(token, title, body, tag) {
  if (!推播專案 || 推播專案.indexOf('__') === 0) return { ok: false, error: '通知功能尚未設定' };
  const msg = { message: { token, notification: { title, body },
    webpush: { headers: { Urgency: 'high', TTL: '43200' },
      notification: { icon: 網頁網址 + 'icons/icon-192.png', tag: tag || ('hcaa-' + Date.now()), renotify: true },
      fcm_options: { link: 網頁網址 } } } };
  let code = 0, txt = '';
  for (let i = 0; i < 3; i++) {
    if (i) Utilities.sleep(i * 3000);
    try {
      const res = UrlFetchApp.fetch('https://fcm.googleapis.com/v1/projects/' + 推播專案 + '/messages:send', {
        method: 'post', contentType: 'application/json', payload: JSON.stringify(msg), muteHttpExceptions: true,
        headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'x-goog-user-project': 推播專案 } });
      code = res.getResponseCode(); txt = res.getContentText();
    } catch (e) { code = 0; txt = String(e && e.message || e); }
    if (code === 200) return { ok: true };
    if (code && code !== 429 && code < 500) break;   // 識別碼失效、格式錯誤這類，重試也不會好
  }
  const gone = code === 404 || /UNREGISTERED|not a valid FCM registration token/i.test(txt);
  return { ok: false, gone, code, error: code + ' ' + txt.replace(/\s+/g, ' ').slice(0, 250) };
}
function 短碼_(token) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token)).slice(0, 12); }

/** 通知內容：標題＝日期；內文＝今天、7 天內、快到期（與網頁早報同一套規則） */
function 早報通知內容_(t) {
  const d = 讀資料_(), WK = '日一二三四五六';
  const day = s => new Date(s + 'T12:00:00+08:00');
  const add = (s, n) => { const x = day(s); x.setDate(x.getDate() + n); return Utilities.formatDate(x, 時區, 'yyyy-MM-dd'); };
  const md = s => { const x = day(s); return (x.getMonth() + 1) + '/' + x.getDate() + '（' + WK[x.getDay()] + '）'; };
  const cut = s => s.length > 26 ? s.slice(0, 26) + '…' : s;
  const ev = d.events.filter(e => !(e.cat === '公文' && (e.date < t || (e.reg_end && e.reg_end < t))));
  const 可報 = e => e.signup && e.signup.type === 'internal' && e.date >= t && (!e.reg_end || e.reg_end >= t);
  const today = ev.filter(e => e.date === t);
  const week = ev.filter(e => e.date > t && e.date <= add(t, 7) && !e.due);
  const dead = ev.filter(e => (e.due && e.date >= t && e.date <= add(t, 7)) || (可報(e) && e.reg_end && e.reg_end <= add(t, 7)));
  const hol = (d.holidays || []).filter(h => h.d === t).map(h => h.n);
  const L = [];
  if (hol.length) L.push('今天是' + hol.join('、'));
  L.push('今天：' + (today.length ? today.slice(0, 3).map(e => (e.time ? e.time + ' ' : '') + cut(e.title)).join('；') + (today.length > 3 ? ' 等 ' + today.length + ' 項' : '') : '沒有排定的活動'));
  if (week.length) L.push('7 天內 ' + week.length + ' 項，最近：' + md(week[0].date) + ' ' + cut(week[0].title));
  if (dead.length) L.push('快到期：' + dead.slice(0, 2).map(e => md(e.due ? e.date : e.reg_end) + ' ' + cut(e.due ? e.title : '報名截止 ' + e.title)).join('；'));
  return { title: '公會每日早報 ' + md(t), body: L.join('\n') };
}

/** 選單「授權每日早報通知」：第一次使用時讓部署者授權，並用「只驗證不發送」確認通知服務連得上 */
function 授權推播() {
  // Google 授權畫面可逐項勾選；這行要求一次取得程式需要的全部權限（沒勾齊會再問一次）
  ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  const res = UrlFetchApp.fetch('https://fcm.googleapis.com/v1/projects/' + 推播專案 + '/messages:send', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ validate_only: true, message: { topic: 'hcaa-check', notification: { title: '檢查', body: '檢查' } } }),
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'x-goog-user-project': 推播專案 } });
  const code = res.getResponseCode();
  // 記下這次授權實際拿到的權限（只記權限名稱，不記權杖）
  let 權限 = '';
  try { 權限 = (JSON.parse(UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?access_token=' + ScriptApp.getOAuthToken(), { muteHttpExceptions: true }).getContentText()).scope || '').split(' ').map(s => s.replace('https://www.googleapis.com/auth/', '')).join('、'); } catch (e) {}
  const msg = (code === 200 ? '授權完成，通知服務連線正常。' : '已授權，但通知服務回應 ' + code + '：' + res.getContentText().slice(0, 200)) + (權限 ? '\n\n目前取得的權限：' + 權限 : '');
  記錄_('推播訂閱', '授權每日早報通知：' + (code === 200 ? '正常' : code) + (權限 ? '；權限：' + 權限 : ''));
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
  return msg;
}

/* ───────── 每天早上 8 點自動發早報（第 5 階段第 2 步） ─────────
 * Apps Script 的「每天幾點」排程會在那一個小時內隨機執行，不準時；
 * 所以每天 7 點多先跑「安排今天早報」，由它排一個今天 8:00 整的單次排程，到點發送 */
const 早報對象 = '幹部';   // '幹部'＝只發給「幹部」分頁啟用的人（試用期）；'全體'＝所有訂閱的會員
const 早報時刻 = '08:00';
const 補發時刻 = '08:20';   // 2026-12-21 加：8:00 沒送成功的裝置（或 8:00 排程沒跑），8:20 再送一次；已成功的不重送
const 早報排程函式 = ['安排今天早報', '每日早報推播', '補發早報'];

function 啟用每日早報() {
  ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  清除早報排程_();
  ScriptApp.newTrigger('安排今天早報').timeBased().everyDays(1).atHour(7).inTimezone(時區).create();
  const t = 今天_(), now = Utilities.formatDate(new Date(), 時區, 'HH:mm');
  if (now < 早報時刻) 安排今天早報();
  const 名單 = 早報名單_(), 幹部 = 早報對象 === '幹部' ? 啟用幹部_() : null;
  const 已訂 = {}; 名單.forEach(x => 已訂[x.no] = (已訂[x.no] || 0) + 1);
  let msg = '已啟用：上班日（星期一到五，國定假日不發）早上 8 點自動發「公會每日早報」通知。\n\n發送對象：' + (早報對象 === '幹部' ? '幹部（試用期）' : '全體訂閱會員') + '，目前 ' + 名單.length + ' 支裝置。';
  if (幹部) msg += '\n' + 幹部.map(x => x.name + '：' + (已訂[x.no] ? '已訂閱 ' + 已訂[x.no] + ' 支裝置' : '尚未訂閱（請在手機網頁登入後按「訂閱每日早報通知」）')).join('\n');
  const 首發 = 下個早報日_(now < 早報時刻 ? t : Utilities.formatDate(new Date(Date.now() + 86400000), 時區, 'yyyy-MM-dd'));
  msg += '\n\n第一次發送：' + 首發.slice(5).replace('-', '/') + ' ' + 早報時刻 + '。';
  記錄_('推播訂閱', '啟用上班日早報（' + 早報時刻 + '，週一到五、國定假日不發，對象：' + 早報對象 + '）');
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
  return msg;
}
function 停用每日早報() {
  清除早報排程_();
  記錄_('推播訂閱', '停用每天早報');
  try { SpreadsheetApp.getUi().alert('已停用每天早報。要再開始，按「啟用每天早上 8 點早報」。'); } catch (e) {}
}
function 清除早報排程_() {
  ScriptApp.getProjectTriggers().forEach(g => { if (早報排程函式.indexOf(g.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(g); });
}
/** 每天 7 點多執行：排今天 8:00 整的發送與 8:20 的補發（觸發器呼叫，名稱不可加底線） */
function 安排今天早報() {
  ScriptApp.getProjectTriggers().forEach(g => { if (['每日早報推播', '補發早報'].indexOf(g.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(g); });
  const 休 = 不發早報原因_(今天_());
  if (休) { 記錄_('推播訂閱', '每日早報 ' + 今天_().slice(5).replace('-', '/') + '：' + 休 + '，不發', '自動排程'); return; }
  const at = new Date(今天_() + 'T' + 早報時刻 + ':00+08:00'), at2 = new Date(今天_() + 'T' + 補發時刻 + ':00+08:00');
  if (at2.getTime() - Date.now() >= 60 * 1000) ScriptApp.newTrigger('補發早報').timeBased().at(at2).create();
  if (at.getTime() - Date.now() < 60 * 1000) return 每日早報推播();   // 已經過 8 點（或剩不到 1 分鐘）就直接發
  ScriptApp.newTrigger('每日早報推播').timeBased().at(at).create();
}
/** 早報只在上班日發：星期六、日不發；「假日節慶」分頁類型為「放假」的日子不發（依人事行政總處辦公日曆表）。回傳不發的原因，上班日回傳空字串 */
function 不發早報原因_(t) {
  const w = new Date(t + 'T12:00:00+08:00').getUTCDay();
  if (w === 0) return '星期日';
  if (w === 6) return '星期六';
  const hs = 試算表_().getSheetByName('假日節慶');
  if (!hs || hs.getLastRow() < 2) return '';
  const r = hs.getRange(2, 1, hs.getLastRow() - 1, 3).getValues().find(r => 日期_(r[0]) === t && 字_(r[2]) === '放假');
  return r ? 字_(r[1]) + '放假' : '';
}
/** 從 t 起算（含當天）下一個發早報的日子 */
function 下個早報日_(t) {
  let d = new Date(t + 'T12:00:00+08:00');
  for (let i = 0; i < 30; i++, d = new Date(d.getTime() + 86400000)) {
    const s = Utilities.formatDate(d, 時區, 'yyyy-MM-dd');
    if (!不發早報原因_(s)) return s;
  }
  return t;
}
function 啟用幹部_() {
  const sh = 試算表_().getSheetByName('幹部');
  if (!sh) return [];
  return sh.getDataRange().getValues().slice(1).filter(r => 編號_(r[0]) && 字_(r[3]) !== '否').map(r => ({ no: 編號_(r[0]), name: 字_(r[1]) }));
}
/** 這次要發的裝置：狀態「訂閱」；試用期只取幹部；同一識別碼只發一次 */
function 早報名單_() {
  const sh = 訂閱表_(), last = sh.getLastRow();
  if (last < 2) return [];
  const ok = 早報對象 === '幹部' ? 啟用幹部_().map(x => x.no) : null, seen = {};
  return sh.getRange(2, 1, last - 1, 5).getValues().map((r, i) => ({ row: i + 2, token: 字_(r[0]), no: 編號_(r[1]), name: 字_(r[2]), st: 字_(r[4]) }))
    .filter(x => x.st === '訂閱' && 合法識別碼_(x.token) && (!ok || ok.indexOf(x.no) >= 0) && !seen[x.token] && (seen[x.token] = 1));
}
/** 8:00 執行：發今天的早報 */
function 每日早報推播() { return 發早報_(false); }
/** 8:20 執行：8:00 沒送成功的裝置再送一次（8:00 排程沒跑時，這裡會全部送） */
function 補發早報() { return 發早報_(true); }
/** 每支裝置每天只送成功一次：成功的裝置記在指令碼屬性「早報成功」（日期＋裝置短碼），重跑不會重複送 */
function 發早報_(補發) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const t = 今天_(), P = PropertiesService.getScriptProperties();
    const 休 = 不發早報原因_(t);
    if (休) return '今天' + 休 + '，不發';
    let 已發 = {};
    try { const o = JSON.parse(P.getProperty('早報成功') || '{}'); if (o.d === t) 已發 = o.k || {}; } catch (e) {}
    if (!Object.keys(已發).length && P.getProperty('早報已發') === t) return '今天已發過';   // 2026-12-21 改版前的舊程式已經發過
    const 名單 = 早報名單_().filter(x => !已發[短碼_(x.token)]);
    if (!名單.length) return '今天的早報都已送成功';
    const m = 早報通知內容_(t), sh = 訂閱表_();
    let 成功 = 0; const 錯 = [];
    名單.forEach(x => {
      const r = 發推播_(x.token, m.title, m.body, 'hcaa-daily-' + t);
      sh.getRange(x.row, 7, 1, 2).setValues([[new Date(), r.ok ? '成功（早報）' : (r.gone ? '失效：' : '失敗：') + r.error]]);
      if (r.gone) sh.getRange(x.row, 5).setValue('失效');
      if (r.ok) { 成功++; 已發[短碼_(x.token)] = 1; } else 錯.push((x.name || '未登入會員') + (r.gone ? '（訂閱已失效，要重新開啟通知）' : '（' + (r.code || '連線錯誤') + '）'));
    });
    P.setProperty('早報成功', JSON.stringify({ d: t, k: 已發 }));
    const s = (補發 ? '補發早報 ' : '每日早報 ') + t.slice(5).replace('-', '/') + '：發送 ' + 名單.length + ' 支裝置，成功 ' + 成功 +
      (錯.length ? '、失敗 ' + 錯.length + '：' + 錯.join('、') + (補發 ? '' : '；' + 補發時刻 + ' 會再補發') : '');
    記錄_('推播訂閱', s, '自動排程');
    return s;
  } finally { lock.releaseLock(); }
}
