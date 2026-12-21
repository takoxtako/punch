/**
 * 門市打卡系統（Google Apps Script 後端）
 * - iPad 顯示每 30 秒更新的動態 QR Code（kiosk 頁）
 * - 員工用手機相機掃描 → 在 LINE 裡開啟 LIFF 頁 → 驗證 LINE 身分 + QR 時效 → 寫入「打卡紀錄」
 * - 選單「產生月報」：依班表計算工時、遲到、早退、加班與兼職薪資
 */

const SH = {
  SET: '設定', STORE: '門市', EMP: '員工', PUNCH: '打卡紀錄',
  FIX: '補登', SCHED: '班表', HOLI: '國定假日'
};
const TZ = 'Asia/Taipei';

/* ───────────── 選單與初始化 ───────────── */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('打卡系統')
    .addItem('1. 初始化（只要做一次）', 'setup')
    .addItem('2. 顯示 iPad 打卡網址', 'showKioskUrls')
    .addSeparator()
    .addItem('產生月報', 'promptReport')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);

  ensure_(ss, SH.SET, [
    ['項目', '值', '說明'],
    ['LINE_LOGIN_CHANNEL_ID', '', 'LINE Developers → LINE Login 頻道的 Channel ID'],
    ['LIFF_ID', '', 'LIFF ID，例如 1234567890-AbCdEfGh'],
    ['QR_SECRET', Utilities.getUuid() + Utilities.getUuid(), '自動產生，請勿外流'],
    ['QR_WINDOW_SEC', 30, 'QR Code 幾秒換一次'],
    ['GRACE_MIN', 0, '遲到寬限分鐘數（0 = 晚 1 分鐘就算遲到）'],
    ['PAY_MODE', 'schedule', 'schedule = 有班表時以班表為上限（早到、晚退不計薪）；actual = 依實際打卡計薪'],
    ['BREAK_AFTER_MIN', 240, '沒有班表時：工作超過幾分鐘自動扣休息'],
    ['BREAK_MIN', 30, '沒有班表時：自動扣幾分鐘休息'],
    ['MIN_WAGE', 205, '最低時薪（2027/1/1 起 205），低於此數月報會警示'],
    ['DUP_SEC', 120, '幾秒內重複打卡視為誤觸，不記錄']
  ]);
  ensure_(ss, SH.STORE, [
    ['門市代碼', '門市名稱', 'iPad 金鑰（自動產生，勿外流）'],
    ['S1', '一店', randKey_()],
    ['S2', '二店', randKey_()]
  ]);
  ensure_(ss, SH.EMP, [[
    'LINE userId（自動）', 'LINE 名稱（自動）', '姓名', '類型（正職/兼職）',
    '時薪', '月薪', '啟用（TRUE/FALSE）', '建立時間'
  ]]);
  ensure_(ss, SH.PUNCH, [[
    '伺服器時間', '日期', '時間', '門市代碼', '門市', 'LINE userId', '姓名', '上班/下班', '來源'
  ]]);
  ensure_(ss, SH.FIX, [[
    '日期（2027-01-05）', '時間（09:00）', '姓名', '門市代碼', '上班/下班', '原因', '核准人'
  ]]);
  ensure_(ss, SH.SCHED, [[
    '日期（2027-01-05）', '姓名', '門市代碼', '上班（09:00）', '下班（17:30）', '休息分鐘'
  ]]);
  ensure_(ss, SH.HOLI, [['日期（2027-01-01）', '名稱']]);

  // 讓手動輸入的日期、時間保持純文字，避免被自動轉格式
  [SH.FIX, SH.SCHED, SH.HOLI].forEach(n => ss.getSheetByName(n).getRange('A:F').setNumberFormat('@'));
  ss.getSheetByName(SH.PUNCH).getRange('B:C').setNumberFormat('@');
  ss.getSheetByName(SH.EMP).getRange('G2:G').insertCheckboxes();

  // 打卡原始紀錄只有擁有者可改（勞基法：出勤紀錄須逐日記載至分鐘、保存 5 年）
  const prot = ss.getSheetByName(SH.PUNCH).protect().setDescription('打卡原始紀錄，請勿修改；更正請用「補登」');
  prot.removeEditors(prot.getEditors());
  if (prot.canDomainEdit()) prot.setDomainEdit(false);

  SpreadsheetApp.getUi().alert('初始化完成。\n請到「設定」填入 LINE_LOGIN_CHANNEL_ID 與 LIFF_ID，並到「門市」修改兩家店的名稱。');
}

function ensure_(ss, name, rows) {
  if (ss.getSheetByName(name)) return;
  const sh = ss.insertSheet(name);
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, rows[0].length).setFontWeight('bold').setBackground('#f1f3f4');
}

function randKey_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 16); }

function showKioskUrls() {
  const base = ScriptApp.getService().getUrl();
  if (!base) { SpreadsheetApp.getUi().alert('請先「部署 → 新增部署作業 → 網頁應用程式」後再執行。'); return; }
  const lines = stores_().map(s => `${s.name}：\n${base}?mode=kiosk&store=${s.id}&key=${s.key}`);
  SpreadsheetApp.getUi().alert('請在各店 iPad 的 Safari 開啟對應網址：\n\n' + lines.join('\n\n'));
}

/* ───────────── 共用工具 ───────────── */

function sh_(name) { return SpreadsheetApp.getActive().getSheetByName(name); }
function fmt_(d, p) { return Utilities.formatDate(d, TZ, p); }

function settings_() {
  const v = sh_(SH.SET).getDataRange().getValues().slice(1);
  const o = {};
  v.forEach(r => { if (r[0]) o[String(r[0]).trim()] = r[1]; });
  return o;
}

function stores_() {
  return sh_(SH.STORE).getDataRange().getValues().slice(1)
    .filter(r => r[0])
    .map(r => ({ id: String(r[0]).trim(), name: String(r[1]).trim(), key: String(r[2]).trim() }));
}

function findStore_(id) { return stores_().find(s => s.id === String(id || '').trim()); }

function tokenFor_(store, win, secret) {
  const sig = Utilities.computeHmacSha256Signature(store + ':' + win, String(secret));
  return sig.slice(0, 6).map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');
}

function curWin_(s) { return Math.floor(Date.now() / 1000 / Number(s.QR_WINDOW_SEC || 30)); }

/** 「2027-01-05」「2027/1/5」→「2027-01-05」 */
function dstr_(v) {
  if (v instanceof Date) return fmt_(v, 'yyyy-MM-dd');
  const m = String(v || '').trim().match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/);
  return m ? `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}` : '';
}

/** 「09:00」「9:00:30」「下午 2:00」→ 從 0 點起算的分鐘數（可含小數）；無法解析回傳 null */
function tmin_(v) {
  if (v instanceof Date) return v.getHours() * 60 + v.getMinutes() + v.getSeconds() / 60;
  const s = String(v || '').trim();
  const m = s.match(/(\d{1,2}):(\d{2})(?::(\d{2}))?/);
  if (!m) return null;
  let h = Number(m[1]);
  if (/下午|PM/i.test(s) && h < 12) h += 12;
  if (/上午|AM/i.test(s) && h === 12) h = 0;
  return h * 60 + Number(m[2]) + Number(m[3] || 0) / 60;
}

function hhmm_(min) {
  if (min == null) return '';
  const m = Math.floor(min);
  return String(Math.floor(m / 60)).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0');
}

/* ───────────── iPad Kiosk ───────────── */

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.mode === 'kiosk') {
    const st = findStore_(p.store);
    if (!st || st.key !== p.key) return HtmlService.createHtmlOutput('網址錯誤，請從試算表選單「顯示 iPad 打卡網址」重新複製。');
    const t = HtmlService.createTemplateFromFile('kiosk');
    t.storeId = st.id; t.storeName = st.name; t.key = st.key;
    return t.evaluate()
      .setTitle(st.name + ' 打卡')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return HtmlService.createHtmlOutput('打卡系統運作中');
}

/** kiosk 頁每幾秒呼叫一次，取得目前的 QR 內容 */
function getKioskPayload(storeId, key) {
  const st = findStore_(storeId);
  if (!st || st.key !== key) throw new Error('金鑰錯誤');
  const s = settings_();
  if (!s.LIFF_ID) throw new Error('「設定」尚未填入 LIFF_ID');
  const win = curWin_(s);
  return {
    url: `https://liff.line.me/${s.LIFF_ID}?s=${encodeURIComponent(st.id)}&t=${tokenFor_(st.id, win, s.QR_SECRET)}`,
    win: win
  };
}

/* ───────────── 打卡 API（LIFF 頁呼叫） ───────────── */

function doPost(e) {
  let out;
  try {
    out = handlePunch_(JSON.parse(e.postData.contents));
  } catch (err) {
    out = { ok: false, msg: '系統錯誤：' + err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function handlePunch_(req) {
  const s = settings_();
  const st = findStore_(req.s);
  if (!st) return { ok: false, msg: 'QR Code 無效，請重新掃描店內 iPad 上的 QR Code' };

  const w = curWin_(s);
  const fresh = [w, w - 1, w - 2].some(x => tokenFor_(st.id, x, s.QR_SECRET) === req.t);
  if (!fresh) return { ok: false, msg: 'QR Code 已過期，請重新掃描店內 iPad 上的 QR Code' };

  const who = verifyIdToken_(req.idToken, s.LINE_LOGIN_CHANNEL_ID);
  if (!who) return { ok: false, code: 'AUTH', msg: 'LINE 身分驗證失敗，請重新掃描' };

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const emp = findOrRegister_(who.sub, who.name || '');
    if (!emp.active) return { ok: false, msg: `已收到你的註冊（${who.name || ''}），請通知老闆開通後再掃一次。` };

    const now = new Date();
    const d = fmt_(now, 'yyyy-MM-dd');
    const today = sh_(SH.PUNCH).getDataRange().getValues().slice(1)
      .filter(r => r[5] === who.sub && dstr_(r[1]) === d)
      .map(r => new Date(r[0]));

    if (today.length) {
      const last = today[today.length - 1];
      if ((now - last) / 1000 < Number(s.DUP_SEC || 120)) {
        return { ok: false, msg: `剛剛已經打過卡了（${fmt_(last, 'HH:mm')}），不用重複打。` };
      }
    }
    const type = today.length % 2 === 0 ? '上班' : '下班';
    sh_(SH.PUNCH).appendRow([now, d, fmt_(now, 'HH:mm:ss'), st.id, st.name, who.sub, emp.name, type, 'QR']);
    return { ok: true, type: type, time: fmt_(now, 'HH:mm'), store: st.name, msg: `${emp.name}　${type}打卡成功` };
  } finally {
    lock.releaseLock();
  }
}

function verifyIdToken_(idToken, channelId) {
  if (!idToken || !channelId) return null;
  const r = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
    method: 'post',
    payload: { id_token: idToken, client_id: String(channelId).trim() },
    muteHttpExceptions: true
  });
  if (r.getResponseCode() !== 200) return null;
  const j = JSON.parse(r.getContentText());
  return j.sub ? j : null;
}

function findOrRegister_(userId, lineName) {
  const sh = sh_(SH.EMP);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === userId) {
      return { name: String(rows[i][2] || rows[i][1]).trim(), active: rows[i][6] === true || String(rows[i][6]).toUpperCase() === 'TRUE' };
    }
  }
  sh.appendRow([userId, lineName, '', '兼職', '', '', false, new Date()]);
  sh.getRange(sh.getLastRow(), 7).insertCheckboxes();
  return { name: lineName, active: false };
}

/* ───────────── 月報 ───────────── */

function promptReport() {
  const ui = SpreadsheetApp.getUi();
  const def = fmt_(new Date(new Date().getFullYear(), new Date().getMonth() - 1, 1), 'yyyy-MM');
  const r = ui.prompt('產生月報', `請輸入月份（例如 ${def}）`, ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const ym = (r.getResponseText().trim() || def).replace('/', '-');
  if (!/^\d{4}-\d{2}$/.test(ym)) { ui.alert('格式錯誤，請輸入像 2027-01 這樣的月份'); return; }
  buildReport(ym);
  ui.alert(`已產生「工時明細 ${ym}」與「薪資 ${ym}」。`);
}

function buildReport(ym) {
  const ss = SpreadsheetApp.getActive();
  const s = settings_();
  const grace = Number(s.GRACE_MIN || 0);
  const minWage = Number(s.MIN_WAGE || 0);
  const payBySched = String(s.PAY_MODE || 'schedule').trim() === 'schedule';

  // 員工
  const emps = {};
  const idToName = {};
  sh_(SH.EMP).getDataRange().getValues().slice(1).forEach(r => {
    const name = String(r[2] || r[1]).trim();
    if (!name) return;
    idToName[r[0]] = name;
    emps[name] = {
      name: name, type: String(r[3] || '兼職').trim(),
      rate: Number(r[4] || 0), monthly: Number(r[5] || 0),
      active: r[6] === true || String(r[6]).toUpperCase() === 'TRUE'
    };
  });

  // 打卡事件：key = 姓名|日期
  const ev = {};
  const push = (name, d, min, type, store, src) => {
    if (!name || !d || min == null || d.slice(0, 7) !== ym) return;
    (ev[name + '|' + d] = ev[name + '|' + d] || []).push({ min, type, store, src });
  };
  sh_(SH.PUNCH).getDataRange().getValues().slice(1).forEach(r => {
    if (!r[0]) return;
    const ts = new Date(r[0]);
    push(idToName[r[5]] || String(r[6]).trim(), fmt_(ts, 'yyyy-MM-dd'), tmin_(ts), String(r[7]).trim(), String(r[3]).trim(), 'QR');
  });
  sh_(SH.FIX).getDataRange().getDisplayValues().slice(1).forEach(r => {
    push(String(r[2]).trim(), dstr_(r[0]), tmin_(r[1]), String(r[4]).trim(), String(r[3]).trim(), '補登');
  });

  // 班表
  const sched = {};
  sh_(SH.SCHED).getDataRange().getDisplayValues().slice(1).forEach(r => {
    const d = dstr_(r[0]); const name = String(r[1]).trim();
    if (!d || !name || d.slice(0, 7) !== ym) return;
    sched[name + '|' + d] = { store: String(r[2]).trim(), start: tmin_(r[3]), end: tmin_(r[4]), brk: Number(r[5] || 0) };
  });

  // 國定假日
  const holi = {};
  sh_(SH.HOLI).getDataRange().getDisplayValues().slice(1).forEach(r => { const d = dstr_(r[0]); if (d) holi[d] = String(r[1]).trim() || '國定假日'; });

  const keys = Array.from(new Set(Object.keys(ev).concat(Object.keys(sched)))).sort((a, b) => {
    const [na, da] = a.split('|'); const [nb, db] = b.split('|');
    return na === nb ? (da < db ? -1 : 1) : (na < nb ? -1 : 1);
  });

  const detail = [[
    '日期', '姓名', '門市', '班表', '實際打卡', '計薪工時(時)', '扣休息(分)',
    '遲到(分)', '早退(分)', '加班1(前2時)', '加班2(再2時)', '國定假日', '異常／備註'
  ]];
  const sum = {};

  keys.forEach(k => {
    const [name, d] = k.split('|');
    const list = (ev[k] || []).sort((a, b) => a.min - b.min);
    const sc = sched[k];
    const notes = [];

    // 配對 上班→下班
    const pairs = []; let open = null;
    list.forEach(x => {
      if (x.type === '上班') { if (open) notes.push('連續兩次上班卡'); open = x; }
      else if (x.type === '下班') { if (open) { pairs.push([open.min, x.min]); open = null; } else notes.push('有下班卡沒有上班卡'); }
    });
    if (open) notes.push('缺下班卡');
    if (list.some(x => x.src === '補登')) notes.push('含補登');

    let worked = 0;
    pairs.forEach(([a, b]) => {
      let s0 = a, e0 = b;
      if (sc && payBySched && sc.start != null && sc.end != null) { s0 = Math.max(a, sc.start); e0 = Math.min(b, sc.end); }
      worked += Math.max(0, e0 - s0);
    });

    // 休息：有班表依班表（扣掉已自行打卡休息的時間），沒班表依設定自動扣
    let brk = 0;
    if (sc) {
      let gaps = 0;
      for (let i = 1; i < pairs.length; i++) gaps += Math.max(0, pairs[i][0] - pairs[i - 1][1]);
      brk = Math.max(0, (sc.brk || 0) - gaps);
    } else if (pairs.length === 1 && worked > Number(s.BREAK_AFTER_MIN || 240)) {
      brk = Number(s.BREAK_MIN || 30);
    }
    const paid = Math.max(0, Math.round(worked - brk));

    let late = 0, early = 0;
    if (sc && sc.start != null) {
      if (!list.length) notes.push('有排班但沒打卡（缺勤？）');
      else if (pairs.length) {
        const lt = Math.floor(pairs[0][0] - sc.start);
        if (lt > grace) late = lt;
        const ed = Math.floor(sc.end - pairs[pairs.length - 1][1]);
        if (sc.end != null && ed > 0) early = ed;
      }
    } else if (list.length) notes.push('無班表');

    const reg = Math.min(paid, 480);
    const ot1 = Math.min(120, Math.max(0, paid - 480));
    const ot2 = Math.min(120, Math.max(0, paid - 600));
    if (paid > 720) notes.push('單日超過 12 小時，違反勞基法上限');

    const e = emps[name] || { name, type: '未登錄', rate: 0, monthly: 0 };
    if (!emps[name]) notes.push('「員工」表找不到此姓名');
    const isHoli = !!holi[d];

    detail.push([
      d, name, (sc && sc.store) || (list[0] && list[0].store) || '',
      sc ? `${hhmm_(sc.start)}~${hhmm_(sc.end)}${sc.brk ? `（休${sc.brk}分）` : ''}` : '',
      list.map(x => `${x.type === '上班' ? '上' : '下'}${hhmm_(x.min)}${x.src === '補登' ? '*' : ''}`).join(' '),
      +(paid / 60).toFixed(2), brk || '', late || '', early || '',
      ot1 ? +(ot1 / 60).toFixed(2) : '', ot2 ? +(ot2 / 60).toFixed(2) : '',
      isHoli ? holi[d] : '', notes.join('；')
    ]);

    const t = sum[name] = sum[name] || { e, days: 0, reg: 0, ot1: 0, ot2: 0, holi: 0, lateN: 0, lateM: 0, earlyN: 0, issues: 0 };
    if (paid > 0) t.days++;
    t.reg += reg; t.ot1 += ot1; t.ot2 += ot2;
    if (isHoli) t.holi += reg;
    if (late) { t.lateN++; t.lateM += late; }
    if (early) t.earlyN++;
    if (notes.some(n => n !== '含補登' && n !== '無班表')) t.issues++;
  });

  const pay = [[
    '姓名', '類型', '出勤天數', '正常工時(時)', '加班1(時)', '加班2(時)', '國定假日工時(時)',
    '遲到次數', '遲到總分鐘', '早退次數', '異常天數', '時薪', '應發薪資（未扣勞健保）',
    '勞保自付（手填）', '健保自付（手填）', '實發', '提醒'
  ]];
  Object.keys(sum).sort().forEach(name => {
    const t = sum[name]; const e = t.e; const warn = [];
    let gross = '';
    if (e.type === '正職') {
      gross = e.monthly || '';
      if (!e.monthly) warn.push('請在「員工」填月薪');
      if (t.ot1 || t.ot2) warn.push('正職有加班時數，加班費請另計');
    } else {
      const r = e.rate;
      if (!r) warn.push('請在「員工」填時薪');
      if (r && minWage && r < minWage) warn.push(`時薪 ${r} 低於最低工資 ${minWage}`);
      gross = Math.round(r * (t.reg / 60 + t.ot1 / 60 * 4 / 3 + t.ot2 / 60 * 5 / 3 + t.holi / 60));
    }
    if (t.issues) warn.push('有異常打卡，請看明細');
    pay.push([
      name, e.type, t.days, +(t.reg / 60).toFixed(2), +(t.ot1 / 60).toFixed(2), +(t.ot2 / 60).toFixed(2),
      +(t.holi / 60).toFixed(2), t.lateN, t.lateM, t.earlyN, t.issues, e.type === '正職' ? '' : e.rate,
      gross, '', '', '', warn.join('；')
    ]);
  });

  writeSheet_(ss, '工時明細 ' + ym, detail);
  const ps = writeSheet_(ss, '薪資 ' + ym, pay);
  for (let i = 2; i <= pay.length; i++) ps.getRange(i, 16).setFormula(`=IF(M${i}="","",M${i}-N(N${i})-N(O${i}))`);
  ps.getRange(pay.length + 2, 1).setValue('說明：加班1 = 單日超過 8 小時的前 2 小時（×4/3）；加班2 = 再 2 小時（×5/3）；國定假日出勤加發 1 倍工資。打卡時間後面有 * 代表補登。');
}

function writeSheet_(ss, name, rows) {
  let sh = ss.getSheetByName(name);
  if (sh) sh.clear(); else sh = ss.insertSheet(name);
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, rows[0].length).setFontWeight('bold').setBackground('#f1f3f4');
  sh.autoResizeColumns(1, rows[0].length);
  return sh;
}
