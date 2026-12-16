/**
 * 介護施設 記録アプリ(試作版) — Google Apps Script
 *
 * 使い方: Googleスプレッドシートを新規作成 →「拡張機能」→「Apps Script」に、
 *         このファイル(Code.gs)と Index.html を貼り付けます。
 *         最初に setup() を1回だけ実行してください(手順書を参照)。
 *
 * 方針: 氏名など個人を特定する情報は保存しません。「居室-ベッド」の記号だけで管理します。
 *       この版の数値(基準値など)は仮の値です。必ず施設の看護師・責任者が決めた値に変えてください。
 */

const TZ = 'Asia/Tokyo';
const N = {
  CONFIG: '設定', STAFF: '職員', RES: '利用者', VITAL: 'バイタル',
  BATH: '入浴', EVAC: '避難記録', EVT: '避難イベント', LOG: 'ログ'
};
const H = {};
H[N.CONFIG] = ['項目', '値', '説明'];
H[N.STAFF] = ['職員ID', '氏名', '役割', 'PINハッシュ', '有効'];
H[N.RES] = ['ベッド', '居室', '入浴対象', '入浴曜日', '注意メモ', '在室状態'];
H[N.VITAL] = ['日時', 'ベッド', '体温', '最高血圧', '最低血圧', '脈拍', '姿勢', '測定腕', '要確認', '職員ID', 'メモ', '取消'];
H[N.BATH] = ['日時', 'ベッド', '状態', '職員ID', 'メモ', '取消'];
H[N.EVAC] = ['日時', '避難ID', 'ベッド', '状態', '職員ID'];
H[N.EVT] = ['避難ID', '開始日時', '種別', '終了日時', '開始職員ID'];
H[N.LOG] = ['日時', '職員ID', '操作', '対象', '結果'];

const ROLES = ['職員', '責任者', '応援'];
const BATH_STATUS = ['済', '見合わせ', '清拭'];
const EVAC_STATUS = ['避難完了', '不在', '未確認'];
const EVAC_TYPES = ['地震', '火災', '水害', 'その他', '訓練'];
const POSTURES = ['', '座位', '臥位', '立位'];
const ARMS = ['', '左', '右'];

// 仮の初期値。「入力範囲」は入力ミス防止用、「要確認」は印を付ける基準(医療的な判断ではありません)。
const DEFAULT_CFG = [
  ['体温_入力下限', 34.0, '入力できる最小値(誤入力防止)'],
  ['体温_入力上限', 42.0, '入力できる最大値(誤入力防止)'],
  ['体温_要確認以上', 37.5, '仮。この値以上で「要確認」の印を付ける(看護師が決める)'],
  ['体温_要確認未満', 35.5, '仮。この値未満で「要確認」の印を付ける(看護師が決める)'],
  ['最高血圧_入力下限', 50, '入力できる最小値'],
  ['最高血圧_入力上限', 260, '入力できる最大値'],
  ['最高血圧_要確認以上', 160, '仮。(看護師が決める)'],
  ['最高血圧_要確認未満', 90, '仮。(看護師が決める)'],
  ['最低血圧_入力下限', 30, '入力できる最小値'],
  ['最低血圧_入力上限', 160, '入力できる最大値'],
  ['最低血圧_要確認以上', 100, '仮。(看護師が決める)'],
  ['脈拍_入力下限', 30, '入力できる最小値'],
  ['脈拍_入力上限', 200, '入力できる最大値'],
  ['脈拍_要確認以上', 110, '仮。(看護師が決める)'],
  ['脈拍_要確認未満', 50, '仮。(看護師が決める)'],
  ['前回差_体温', 1.5, '前回の値との差がこれ以上なら、確認メッセージを出す'],
  ['前回差_最高血圧', 40, '前回の値との差がこれ以上なら、確認メッセージを出す'],
  ['施設名', '○○施設(仮)', '画面の上部に表示する名前']
];

/* ============ 画面を返す ============ */

function doGet(e) {
  let bed = String((e && e.parameter && e.parameter.bed) || '').toUpperCase();
  if (!/^[0-9A-Z\-]{1,12}$/.test(bed)) bed = '';
  const t = HtmlService.createTemplateFromFile('Index');
  t.bed = bed;
  return t.evaluate()
    .setTitle('介護記録(試作)')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/* ============ 共通の小さな道具 ============ */

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sh_(name) {
  const s = ss_().getSheetByName(name);
  if (!s) throw new Error('シートがありません: ' + name + '(先に setup を実行してください)');
  return s;
}
function fmt_(d, f) { return Utilities.formatDate(d, TZ, f); }
function cell_(v) { return v instanceof Date ? fmt_(v, 'yyyy-MM-dd HH:mm:ss') : v; }
function today_() { return fmt_(new Date(), 'yyyy-MM-dd'); }

function rows_(name, limit) {
  const sh = sh_(name), head = H[name], last = sh.getLastRow();
  if (last < 2) return [];
  const start = limit ? Math.max(2, last - limit + 1) : 2;
  const vals = sh.getRange(start, 1, last - start + 1, head.length).getValues();
  return vals.map(function (r, i) {
    const o = { _row: start + i };
    head.forEach(function (h, j) { o[h] = cell_(r[j]); });
    return o;
  });
}

// 表計算の「数式」として解釈されないようにし、長さを制限する
function safeText_(s, max) {
  s = String(s == null ? '' : s).replace(/[\r\n\t]+/g, ' ').trim().slice(0, max || 200);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function num_(v) {
  if (v === '' || v === null || v === undefined) return null;
  const n = Number(v);
  return isFinite(n) ? n : NaN;
}

let CFG_ = null;
function cfg_() {
  if (CFG_) return CFG_;
  const o = {};
  DEFAULT_CFG.forEach(function (r) { o[r[0]] = r[1]; });
  rows_(N.CONFIG).forEach(function (r) {
    const k = r['項目'];
    if (k in o && r['値'] !== '') o[k] = (typeof o[k] === 'number') ? Number(r['値']) : r['値'];
  });
  CFG_ = o;
  return o;
}

function log_(staffId, op, target, result) {
  try {
    sh_(N.LOG).appendRow([new Date(), staffId || '', op, target || '', result || '']);
  } catch (e) { /* ログ失敗で本処理を止めない */ }
}

/* ============ 認証(職員ID + PIN) ============ */

function hashPin_(id, pin) {
  const salt = PropertiesService.getScriptProperties().getProperty('SALT') || '';
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + id + ':' + pin);
  return d.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function login(id, pin) {
  id = String(id || '').trim();
  pin = String(pin || '').trim();
  const cache = CacheService.getScriptCache();
  const key = 'fail_' + id.slice(0, 30);
  const fails = Number(cache.get(key) || 0);
  if (fails >= 5) {
    log_(id, 'ログイン', '', 'ロック中');
    return { ok: false, error: '試行回数が多すぎます。15分後にやり直してください。' };
  }
  const st = rows_(N.STAFF).filter(function (s) {
    return String(s['職員ID']) === id && String(s['有効']) !== '×';
  })[0];
  if (!st || String(st['PINハッシュ']) !== hashPin_(id, pin)) {
    cache.put(key, String(fails + 1), 900);
    log_(id, 'ログイン', '', '失敗');
    return { ok: false, error: '職員IDまたはPINが違います。' };
  }
  cache.remove(key);
  const token = Utilities.getUuid() + Utilities.getUuid();
  const user = { id: id, name: String(st['氏名']), role: String(st['役割']) };
  cache.put('sess_' + token, JSON.stringify(user), 21600); // 6時間
  log_(id, 'ログイン', '', '成功');
  return { ok: true, token: token, user: user };
}

function logout(token) {
  const u = session_(token);
  if (u) log_(u.id, 'ログアウト', '', '');
  CacheService.getScriptCache().remove('sess_' + token);
  return { ok: true };
}

function session_(token) {
  if (!token) return null;
  const v = CacheService.getScriptCache().get('sess_' + String(token));
  return v ? JSON.parse(v) : null;
}

const AUTH_NG = { ok: false, auth: true };

/* ============ 画面用データ ============ */

function getInit(token) {
  const u = session_(token);
  if (!u) return AUTH_NG;
  const beds = rows_(N.RES).map(function (r) { return { bed: String(r['ベッド']), room: String(r['居室']) }; });
  const st = evacState_();
  return {
    ok: true, user: u, beds: beds, facility: cfg_()['施設名'],
    evacTypes: EVAC_TYPES,
    evac: { active: !!st.event, id: st.event ? st.event['避難ID'] : '', type: st.event ? st.event['種別'] : '' }
  };
}

function weekday_() { return '月火水木金土日'.charAt(Number(fmt_(new Date(), 'u')) - 1); }

function bathInfo_(res) {
  const target = String(res['入浴対象']) === '○';
  const days = String(res['入浴曜日'] || '').replace(/[,、\s]/g, '');
  const todayIs = days === '' || days.indexOf(weekday_()) >= 0;
  return { target: target, days: String(res['入浴曜日'] || ''), todayIs: todayIs };
}

function findRes_(bed) {
  return rows_(N.RES).filter(function (r) { return String(r['ベッド']) === bed; })[0] || null;
}

function getBed(token, bed) {
  const u = session_(token);
  if (!u) return AUTH_NG;
  bed = String(bed || '').toUpperCase();
  const res = findRes_(bed);
  if (!res) return { ok: false, error: 'その居室・ベッドは登録されていません: ' + bed };
  const today = today_();
  const vit = rows_(N.VITAL, 1500).filter(function (r) { return r['ベッド'] === bed && !r['取消']; });
  const bath = rows_(N.BATH, 1500).filter(function (r) { return r['ベッド'] === bed && !r['取消']; });
  const st = evacState_();
  const bi = bathInfo_(res);
  const bathToday = bath.filter(function (r) { return String(r['日時']).slice(0, 10) === today; });
  log_(u.id, '閲覧', bed, '');
  return {
    ok: true, bed: bed, room: String(res['居室']), present: String(res['在室状態']),
    memo: String(res['注意メモ'] || ''), bath: bi,
    vitalsToday: vit.filter(function (r) { return String(r['日時']).slice(0, 10) === today; }).slice(-5).map(slimVital_),
    lastVital: vit.length ? slimVital_(vit[vit.length - 1]) : null,
    bathToday: bathToday.slice(-3).map(function (r) { return { time: String(r['日時']).slice(11, 16), status: r['状態'] }; }),
    evac: st.event ? { active: true, status: bedEvacStatus_(st, bed, res) } : { active: false }
  };
}

function slimVital_(r) {
  return {
    time: String(r['日時']).slice(11, 16), date: String(r['日時']).slice(0, 10),
    temp: r['体温'], sys: r['最高血圧'], dia: r['最低血圧'], pulse: r['脈拍'], flag: r['要確認']
  };
}

/* ============ バイタルの保存 ============ */

function saveVital(token, p) {
  const u = session_(token);
  if (!u) return AUTH_NG;
  p = p || {};
  const bed = String(p.bed || '').toUpperCase();
  const res = findRes_(bed);
  if (!res) return { ok: false, error: '居室・ベッドを選んでください。' };
  const c = cfg_();
  const t = num_(p.temp), sys = num_(p.sys), dia = num_(p.dia), pul = num_(p.pulse);
  const errors = [];
  [['体温', t], ['最高血圧', sys], ['最低血圧', dia], ['脈拍', pul]].forEach(function (x) {
    if (x[1] !== null && isNaN(x[1])) errors.push(x[0] + 'は数字で入力してください。');
  });
  if (!errors.length) {
    if (t === null && sys === null && dia === null && pul === null) errors.push('測定値を1つ以上入力してください。');
    if (t !== null && (t < c['体温_入力下限'] || t > c['体温_入力上限'])) errors.push('体温は ' + c['体温_入力下限'] + ' 〜 ' + c['体温_入力上限'] + ' の範囲で入力してください。');
    if ((sys === null) !== (dia === null)) errors.push('血圧は、最高と最低の両方を入力してください。');
    if (sys !== null && (sys < c['最高血圧_入力下限'] || sys > c['最高血圧_入力上限'])) errors.push('最高血圧の値を確認してください。');
    if (dia !== null && (dia < c['最低血圧_入力下限'] || dia > c['最低血圧_入力上限'])) errors.push('最低血圧の値を確認してください。');
    if (sys !== null && dia !== null && sys <= dia) errors.push('最低血圧が最高血圧以上になっています。入力を確認してください。');
    if (pul !== null && (pul < c['脈拍_入力下限'] || pul > c['脈拍_入力上限'])) errors.push('脈拍の値を確認してください。');
  }
  if (errors.length) return { ok: false, error: errors.join('\n') };

  // 確認メッセージ(はい、で保存できる)
  const warns = [];
  if (String(res['在室状態']) !== '在室') warns.push('この方は「' + res['在室状態'] + '」になっています。');
  const prev = rows_(N.VITAL, 1500).filter(function (r) { return r['ベッド'] === bed && !r['取消']; });
  const last = prev[prev.length - 1];
  if (last) {
    const ago = (new Date().getTime() - new Date(String(last['日時']).replace(' ', 'T') + '+09:00').getTime()) / 60000;
    if (ago >= 0 && ago < 2) warns.push('2分以内に、同じ居室・ベッドの記録があります。二重の入力ではありませんか。');
  }
  const pt = lastNum_(prev, '体温'), ps = lastNum_(prev, '最高血圧');
  if (t !== null && pt !== null && Math.abs(t - pt) >= c['前回差_体温']) warns.push('前回の体温(' + pt + ')と ' + c['前回差_体温'] + ' 以上違います。');
  if (sys !== null && ps !== null && Math.abs(sys - ps) >= c['前回差_最高血圧']) warns.push('前回の最高血圧(' + ps + ')と ' + c['前回差_最高血圧'] + ' 以上違います。');
  if (warns.length && !p.confirmed) return { ok: false, needConfirm: true, warnings: warns };

  const reasons = [];
  if (t !== null && t >= c['体温_要確認以上']) reasons.push('体温が基準以上');
  if (t !== null && t < c['体温_要確認未満']) reasons.push('体温が基準未満');
  if (sys !== null && sys >= c['最高血圧_要確認以上']) reasons.push('最高血圧が基準以上');
  if (sys !== null && sys < c['最高血圧_要確認未満']) reasons.push('最高血圧が基準未満');
  if (dia !== null && dia >= c['最低血圧_要確認以上']) reasons.push('最低血圧が基準以上');
  if (pul !== null && pul >= c['脈拍_要確認以上']) reasons.push('脈拍が基準以上');
  if (pul !== null && pul < c['脈拍_要確認未満']) reasons.push('脈拍が基準未満');

  const posture = POSTURES.indexOf(p.posture) >= 0 ? p.posture : '';
  const arm = ARMS.indexOf(p.arm) >= 0 ? p.arm : '';
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sh_(N.VITAL).appendRow([new Date(), bed, t === null ? '' : t, sys === null ? '' : sys, dia === null ? '' : dia,
      pul === null ? '' : pul, posture, arm, reasons.length ? '要確認' : '', u.id, safeText_(p.memo, 200), '']);
  } finally { lock.releaseLock(); }
  log_(u.id, 'バイタル保存', bed, reasons.length ? '要確認' : '通常');
  return { ok: true, flag: reasons.length > 0, reasons: reasons };
}

function lastNum_(recs, key) {
  for (let i = recs.length - 1; i >= 0; i--) {
    const v = recs[i][key];
    if (v !== '' && v !== null && !isNaN(Number(v))) return Number(v);
  }
  return null;
}

/* ============ 入浴の保存 ============ */

function saveBath(token, p) {
  const u = session_(token);
  if (!u) return AUTH_NG;
  p = p || {};
  const bed = String(p.bed || '').toUpperCase();
  const res = findRes_(bed);
  if (!res) return { ok: false, error: '居室・ベッドを選んでください。' };
  if (BATH_STATUS.indexOf(p.status) < 0) return { ok: false, error: '状態が正しくありません。' };
  const bi = bathInfo_(res);
  const warns = [];
  if (!bi.target) warns.push('この方は「入浴の対象外」になっています。');
  else if (!bi.todayIs) warns.push('今日は入浴日(' + bi.days + ')ではありません。');
  if (String(res['在室状態']) !== '在室') warns.push('この方は「' + res['在室状態'] + '」になっています。');
  if (warns.length && !p.confirmed) return { ok: false, needConfirm: true, warnings: warns };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sh_(N.BATH).appendRow([new Date(), bed, p.status, u.id, safeText_(p.memo, 200), '']);
  } finally { lock.releaseLock(); }
  log_(u.id, '入浴保存', bed, p.status);
  return { ok: true };
}

/* ============ 直前の記録の取り消し(消さずに印を付ける) ============ */

function voidLast(token, kind, bed) {
  const u = session_(token);
  if (!u) return AUTH_NG;
  const name = kind === 'bath' ? N.BATH : N.VITAL;
  bed = String(bed || '').toUpperCase();
  const today = today_();
  const recs = rows_(name, 1500).filter(function (r) {
    return r['ベッド'] === bed && !r['取消'] && String(r['日時']).slice(0, 10) === today;
  });
  const r = recs[recs.length - 1];
  if (!r) return { ok: false, error: '今日の取り消せる記録がありません。' };
  if (String(r['職員ID']) !== u.id && u.role !== '責任者') {
    return { ok: false, error: '他の職員の記録は、責任者だけが取り消せます。' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sh_(name).getRange(r._row, H[name].indexOf('取消') + 1).setValue('○');
  } finally { lock.releaseLock(); }
  log_(u.id, '記録の取消', bed + ' ' + (kind === 'bath' ? '入浴' : 'バイタル'), '元の記録者:' + r['職員ID']);
  return { ok: true };
}

/* ============ 避難 ============ */

function evacState_() {
  const events = rows_(N.EVT, 50);
  const active = events.filter(function (e) { return !e['終了日時']; }).pop() || null;
  const latest = {};
  if (active) {
    rows_(N.EVAC, 3000).forEach(function (r) {
      if (r['避難ID'] === active['避難ID']) latest[r['ベッド']] = r['状態'];
    });
  }
  return { event: active, latest: latest };
}

function bedEvacStatus_(st, bed, res) {
  const s = st.latest[bed];
  if (s) return s;
  return String(res['在室状態']) !== '在室' ? '不在' : '未確認';
}

function startEvac(token, type) {
  const u = session_(token);
  if (!u) return AUTH_NG;
  if (EVAC_TYPES.indexOf(type) < 0) return { ok: false, error: '種別を選んでください。' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (evacState_().event) return { ok: false, error: 'すでに避難モードです。' };
    const id = 'E' + fmt_(new Date(), 'yyyyMMddHHmmss');
    sh_(N.EVT).appendRow([id, new Date(), type, '', u.id]);
  } finally { lock.releaseLock(); }
  log_(u.id, '避難モード開始', type, '');
  return { ok: true };
}

function endEvac(token) {
  const u = session_(token);
  if (!u) return AUTH_NG;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ev = evacState_().event;
    if (!ev) return { ok: false, error: '避難モードではありません。' };
    sh_(N.EVT).getRange(ev._row, H[N.EVT].indexOf('終了日時') + 1).setValue(new Date());
  } finally { lock.releaseLock(); }
  log_(u.id, '避難モード終了', '', '');
  return { ok: true };
}

function saveEvac(token, bed, status) {
  const u = session_(token);
  if (!u) return AUTH_NG;
  bed = String(bed || '').toUpperCase();
  if (EVAC_STATUS.indexOf(status) < 0) return { ok: false, error: '状態が正しくありません。' };
  if (!findRes_(bed)) return { ok: false, error: '居室・ベッドが見つかりません。' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ev = evacState_().event;
    if (!ev) return { ok: false, error: '避難モードではありません。' };
    sh_(N.EVAC).appendRow([new Date(), ev['避難ID'], bed, status, u.id]);
  } finally { lock.releaseLock(); }
  log_(u.id, '避難確認', bed, status);
  return { ok: true };
}

/* ============ 一覧(職員室用) ============ */

function getDashboard(token) {
  const u = session_(token);
  if (!u) return AUTH_NG;
  const today = today_();
  const res = rows_(N.RES);
  const vit = rows_(N.VITAL, 1500).filter(function (r) { return !r['取消'] && String(r['日時']).slice(0, 10) === today; });
  const bath = rows_(N.BATH, 1500).filter(function (r) { return !r['取消'] && String(r['日時']).slice(0, 10) === today; });
  const st = evacState_();
  const rooms = [], byRoom = {};
  res.forEach(function (r) {
    const bed = String(r['ベッド']), room = String(r['居室']);
    const vs = vit.filter(function (x) { return x['ベッド'] === bed; });
    const bs = bath.filter(function (x) { return x['ベッド'] === bed; });
    const bi = bathInfo_(r);
    let bathLabel;
    if (!bi.target) bathLabel = '対象外';
    else if (bs.length) bathLabel = bs[bs.length - 1]['状態'];
    else bathLabel = bi.todayIs ? '未' : '今日なし';
    const b = {
      bed: bed, present: String(r['在室状態']),
      vital: vs.length ? '済' : '未', flag: vs.some(function (x) { return x['要確認']; }),
      bath: bathLabel, bathDue: bi.target && bi.todayIs,
      evac: st.event ? bedEvacStatus_(st, bed, r) : ''
    };
    if (!byRoom[room]) { byRoom[room] = { room: room, beds: [] }; rooms.push(byRoom[room]); }
    byRoom[room].beds.push(b);
  });
  rooms.forEach(function (rm) {
    const n = rm.beds.length;
    const d = rm.beds.filter(function (b) { return b.evac === '避難完了' || b.evac === '不在'; }).length;
    rm.evacDone = d; rm.evacTotal = n;
    rm.evacLabel = !st.event ? '' : (d === n ? '避難完了' : (d === 0 ? '未確認 0/' + n : '確認中 ' + d + '/' + n));
  });
  log_(u.id, '一覧閲覧', '', '');
  return {
    ok: true, date: today, rooms: rooms,
    evac: { active: !!st.event, id: st.event ? st.event['避難ID'] : '', type: st.event ? st.event['種別'] : '', since: st.event ? String(st.event['開始日時']).slice(11, 16) : '' }
  };
}

/* ============ 初期設定(エディタから1回だけ実行) ============ */

function setup() {
  const book = ss_();
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SALT')) props.setProperty('SALT', Utilities.getUuid());

  Object.keys(H).forEach(function (name) {
    let sh = book.getSheetByName(name);
    if (!sh) sh = book.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, H[name].length).setValues([H[name]]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
  ['シート1', 'Sheet1'].forEach(function (n) {
    const s = book.getSheetByName(n);
    if (s && s.getLastRow() === 0 && book.getSheets().length > 1) book.deleteSheet(s);
  });

  const conf = sh_(N.CONFIG);
  if (conf.getLastRow() < 2) conf.getRange(2, 1, DEFAULT_CFG.length, 3).setValues(DEFAULT_CFG);

  const res = sh_(N.RES);
  if (res.getLastRow() < 2) {
    // 試作用の仮データ(実在の人物ではありません)。本番は、居室・ベッドの記号だけを登録します。
    const demo = [
      ['201-A', '201', '○', '月,木', '', '在室'], ['201-B', '201', '○', '月,木', '', '在室'],
      ['202-A', '202', '○', '火,金', '', '在室'], ['202-B', '202', '○', '火,金', '', '入院'],
      ['203-A', '203', '○', '水,土', '食形態:きざみ(例)', '在室'], ['203-B', '203', '×', '', '', '在室'],
      ['204-A', '204', '○', '', '', '在室'], ['204-B', '204', '○', '', '', '外泊']
    ];
    res.getRange(2, 1, demo.length, 6).setValues(demo);
  }

  const staff = sh_(N.STAFF);
  if (staff.getLastRow() < 2) {
    const p1 = randomPin_(), p2 = randomPin_(), p3 = randomPin_();
    staff.getRange(2, 1, 3, 5).setValues([
      ['S001', '試験用の責任者', '責任者', hashPin_('S001', p1), '○'],
      ['S002', '試験用の職員', '職員', hashPin_('S002', p2), '○'],
      ['S003', '試験用の応援職員', '応援', hashPin_('S003', p3), '○']
    ]);
    Logger.log('試験用の職員ID と PIN(本番の前に必ず変更・削除してください)');
    Logger.log('S001 / ' + p1 + '  (責任者)');
    Logger.log('S002 / ' + p2 + '  (職員)');
    Logger.log('S003 / ' + p3 + '  (応援職員)');
  } else {
    Logger.log('職員シートには、すでにデータがあります。PINは変更していません。');
  }
  Logger.log('setup が終わりました。次に「デプロイ」→「新しいデプロイ」でウェブアプリとして公開してください。');
}

function randomPin_() {
  let s = '';
  for (let i = 0; i < 6; i++) s += Math.floor(Math.random() * 10);
  return s;
}

/** 職員を追加・PINを変更する(エディタから実行)。例: addStaff('S010', '氏名', '職員', '123456') */
function addStaff(id, name, role, pin) {
  id = String(id).trim(); pin = String(pin);
  if (!/^[A-Za-z0-9]{2,20}$/.test(id)) throw new Error('職員IDは英数字2〜20文字にしてください。');
  if (!/^[0-9]{6,12}$/.test(pin)) throw new Error('PINは数字6桁以上にしてください。');
  if (ROLES.indexOf(role) < 0) throw new Error('役割は 職員・責任者・応援 のどれかです。');
  const sh = sh_(N.STAFF);
  const hit = rows_(N.STAFF).filter(function (r) { return String(r['職員ID']) === id; })[0];
  const row = [id, name, role, hashPin_(id, pin), '○'];
  if (hit) sh.getRange(hit._row, 1, 1, 5).setValues([row]);
  else sh.appendRow(row);
  log_('管理者', '職員の追加・変更', id, role);
}
