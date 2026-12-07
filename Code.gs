/** @OnlyCurrentDoc */
/**
 * DIAMOND LIVE 社会人野球版 — ライブ速報（Google Apps Script サーバー側）
 * 少年野球版（v16）から複製。球種・コースはスコア係と管理者だけに渡す（閲覧者には渡さない）。
 *
 * 管理者の合言葉はコードに書きません。
 * 公開後、最初に「管理者ログイン」を開いた人が画面から設定します（8文字以上・ひらがな/カタカナ/漢字OK）。
 * ひらがなとカタカナ、全角と半角の英数字は同じものとして扱います。
 * 合言葉を忘れたとき：Apps Script の「プロジェクトの設定」→「スクリプト プロパティ」で
 * ADMIN_HASH を削除すると、もう一度最初から設定できます。
 */

/* ===== ここから下は変更不要 ===== */
const SHEET_NAME = 'games';
const HEAD = ['id', 'rev', 'updated', 'pin', 'meta', 'events', 'summary', 'ep'];
const CACHE = CacheService.getScriptCache();
const TTL = 21600; // 6時間

// 画面を返すときに、試合一覧（とリンク先の試合）を最初から埋め込む。
// 開いた直後の通信1〜2回分（GASでは1回1〜2秒）を省く。
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.ics) return ContentService.createTextOutput(ics_()).setMimeType(ContentService.MimeType.ICAL);
  const boot = { idx: getIndex(0) };
  if (p.g) { const g = getGame(String(p.g), 0, ''); if (g && !g.missing) boot.g = g; }
  const s = JSON.stringify(boot).replace(/</g, '\\u003c').replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
  const html = HtmlService.createHtmlOutputFromFile('Index').getContent().replace('/*BOOT*/null', function () { return s; });
  return HtmlService.createHtmlOutput(html)
    .setTitle('DIAMOND LIVE')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}


/* ---------- 画面を GitHub Pages に置いたときの窓口（JSON） ----------
 * iPhone の Safari は、script.google.com の中に表示される画面の保存データ（ログイン・未送信の入力）を
 * ブラウザ終了時に消してしまう。画面を別サイト（GitHub Pages）に置き、データのやり取りだけをここで受ける。 */
const API_ = { getIndex: getIndex, getGame: getGame, checkKey: checkKey, saveEvents: saveEvents, saveMeta: saveMeta,
  createGame: createGame, deleteGame: deleteGame, adminPins: adminPins, setPin: setPin, saveTeam: saveTeam,
  addPlayer: addPlayer, getAllGames: getAllGames, setupAdmin: setupAdmin, changeAdmin: changeAdmin,
  saveSchedule: saveSchedule, deleteSchedule: deleteSchedule,
  setAiKey: setAiKey, aiStatus: aiStatus, readLineup: readLineup };
function doPost(e) {
  let out;
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const f = Object.prototype.hasOwnProperty.call(API_, b.fn) ? API_[b.fn] : null;
    if (!f) throw new Error('unknown function');
    out = { ok: 1, r: f.apply(null, Array.isArray(b.args) ? b.args : []) };
  } catch (err) {
    out = { ok: 0, e: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- スマホのカレンダー用（iCal）。日程表とアプリの試合をまとめて配る ---------- */
const PAGES_URL = 'https://yuutkd.github.io/bigkaihatsu-live/';
function icsEsc_(s) { return String(s == null ? '' : s).replace(/\\/g, '\\\\').replace(/;/g, '\\;').replace(/,/g, '\\,').replace(/\r?\n/g, '\\n'); }
function ics_() {
  const tm = team_(), pad = function (n) { return ('0' + n).slice(-2); };
  const stamp = Utilities.formatDate(new Date(), 'UTC', "yyyyMMdd'T'HHmmss'Z'");
  const L = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//DIAMOND LIVE//JA', 'CALSCALE:GREGORIAN', 'METHOD:PUBLISH',
    'X-WR-CALNAME:' + icsEsc_((tm.name || 'チーム') + ' 試合日程'), 'X-WR-TIMEZONE:Asia/Tokyo', 'REFRESH-INTERVAL;VALUE=DURATION:PT6H', 'X-PUBLISHED-TTL:PT6H'];
  const items = schedule_().map(function (s) { return { uid: s.id, date: s.date, time: s.time, opp: s.opp, venue: s.venue, title: [s.title, s.round].filter(String).join(' '), us: s.us, them: s.them, res: s.res, gid: s.gameId }; });
  const nk = function (x) { return String(x || '').replace(/\s+/g, ''); };
  readAll_().forEach(function (r) {
    const m = j_(r.meta, {}); if (!m.date || (m.our !== 'away' && m.our !== 'home')) return;
    const opp = (m[m.our === 'away' ? 'home' : 'away'] || {}).name || '';
    if (items.some(function (x) { return x.gid === r.id || (x.date === m.date && nk(opp).indexOf(nk(x.opp)) >= 0); })) return;
    items.push({ uid: 'g' + r.id, date: m.date, time: m.time || '', opp: opp, venue: m.venue || '', title: m.title || '', gid: r.id });
  });
  items.forEach(function (x) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(x.date)) return;
    const d = x.date.replace(/-/g, ''), ev = ['BEGIN:VEVENT', 'UID:' + x.uid + '@diamond-live', 'DTSTAMP:' + stamp];
    if (/^\d{1,2}:\d{2}$/.test(x.time)) {
      const hm = x.time.split(':'), h = +hm[0], end = new Date(Date.UTC(+x.date.slice(0, 4), +x.date.slice(5, 7) - 1, +x.date.slice(8, 10), h + 3, +hm[1]));
      ev.push('DTSTART;TZID=Asia/Tokyo:' + d + 'T' + pad(h) + pad(+hm[1]) + '00');
      ev.push('DTEND;TZID=Asia/Tokyo:' + end.getUTCFullYear() + pad(end.getUTCMonth() + 1) + pad(end.getUTCDate()) + 'T' + pad(end.getUTCHours()) + pad(end.getUTCMinutes()) + '00');
    } else {
      const n = new Date(Date.UTC(+x.date.slice(0, 4), +x.date.slice(5, 7) - 1, +x.date.slice(8, 10) + 1));
      ev.push('DTSTART;VALUE=DATE:' + d, 'DTEND;VALUE=DATE:' + n.getUTCFullYear() + pad(n.getUTCMonth() + 1) + pad(n.getUTCDate()));
    }
    const res = x.res === '勝' || x.res === '敗' || x.res === '負' || x.res === '分' ? '【' + x.res.replace('負', '敗') + ' ' + x.us + '-' + x.them + '】' : x.res ? '【' + x.res + '】' : '';
    ev.push('SUMMARY:' + icsEsc_(res + 'vs ' + x.opp + (x.title ? '（' + x.title + '）' : '')));
    if (x.venue) ev.push('LOCATION:' + icsEsc_(x.venue));
    const url = PAGES_URL + (x.gid ? '?g=' + x.gid : '');
    ev.push('DESCRIPTION:' + icsEsc_((x.title ? x.title + '\n' : '') + 'ライブ速報・日程：' + url), 'URL:' + url, 'END:VEVENT');
    Array.prototype.push.apply(L, ev);
  });
  L.push('END:VCALENDAR');
  return L.join('\r\n');
}

/* ---------- 日程・結果（誰でも見られる。登録・変更は管理者だけ） ---------- */
const SCH_SHEET = 'schedule';
const SCH_HEAD = ['id', 'date', 'time', 'opp', 'venue', 'title', 'round', 'side', 'us', 'them', 'res', 'gameId', 'updated'];
function d2s_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd');
  return String(v == null ? '' : v).trim();
}
function t2s_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Tokyo', 'HH:mm');
  return String(v == null ? '' : v).trim();
}
function schSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SCH_SHEET);
  if (sh) return sh;
  sh = ss.insertSheet(SCH_SHEET);
  sh.getRange(1, 1, 1000, SCH_HEAD.length).setNumberFormat('@');
  sh.getRange(1, 1, 1, SCH_HEAD.length).setValues([SCH_HEAD]);
  sh.setFrozenRows(1);
  // 最初の1回だけ、取り込み済みの「参考_2026試合結果」を日程・結果に入れる
  const ref = ss.getSheetByName('参考_2026試合結果');
  if (ref && ref.getLastRow() > 1) {
    const v = ref.getRange(2, 1, ref.getLastRow() - 1, 9).getValues();
    const rows = v.filter(function (r) { return r[0] && r[4]; }).map(function (r, i) {
      const us = r[6] === '' ? '' : String(r[6]), them = r[7] === '' ? '' : String(r[7]);
      return ['s' + (1000 + i), d2s_(r[0]), '', String(r[4]), String(r[3] || ''), String(r[1] || ''), String(r[2] || ''),
        r[5] === '先攻' ? 'away' : r[5] === '後攻' ? 'home' : '', us, them, String(r[8] || ''), '', String(Date.now())];
    });
    if (rows.length) sh.getRange(2, 1, rows.length, SCH_HEAD.length).setValues(rows);
  }
  return sh;
}
function schedule_() {
  const sh = schSheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, SCH_HEAD.length).getValues().filter(function (r) { return r[0]; }).map(function (r) {
    return { id: String(r[0]), date: d2s_(r[1]), time: t2s_(r[2]), opp: String(r[3]), venue: String(r[4]), title: String(r[5]),
      round: String(r[6]), side: String(r[7]), us: String(r[8]), them: String(r[9]), res: String(r[10]).replace('負', '敗'), gameId: String(r[11]) };
  });
}
function clip_(v, n) { return String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, n); }
function saveSchedule(key, it) {
  if (!isAdmin_(key)) return { ok: false, error: 'auth' };
  it = it || {};
  const date = clip_(it.date, 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { ok: false, error: 'date' };
  const opp = clip_(it.opp, 40);
  if (!opp) return { ok: false, error: 'opp' };
  const num = function (x) { x = clip_(x, 3); return /^\d{1,3}$/.test(x) ? String(+x) : ''; };
  const us = num(it.us), them = num(it.them);
  let res = clip_(it.res, 4);
  if (res !== '中止' && res !== '延期') res = us !== '' && them !== '' ? (+us > +them ? '勝' : +us < +them ? '敗' : '分') : '';
  const time = /^\d{1,2}:\d{2}$/.test(clip_(it.time, 5)) ? clip_(it.time, 5) : '';
  const side = it.side === 'away' || it.side === 'home' ? it.side : '';
  return withLock_(function () {
    const sh = schSheet_();
    const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    let id = clip_(it.id, 20), at = id ? ids.indexOf(id) : -1;
    if (id && at < 0) return { ok: false, error: 'missing' };
    if (!id) {
      if (ids.length >= 500) return { ok: false, error: 'full' };
      id = 's' + Date.now().toString(36) + Math.floor(Math.random() * 1296).toString(36);
    }
    const row = [id, date, time, opp, clip_(it.venue, 40), clip_(it.title, 60), clip_(it.round, 20), side, us, them, res, clip_(it.gameId, 40), String(Date.now())];
    const r = at < 0 ? sh.getLastRow() + 1 : at + 2;
    sh.getRange(r, 1, 1, SCH_HEAD.length).setNumberFormat('@').setValues([row]);
    bumpIndex_();
    return { ok: true, id: id };
  });
}
function deleteSchedule(key, id) {
  if (!isAdmin_(key)) return { ok: false, error: 'auth' };
  return withLock_(function () {
    const sh = schSheet_();
    if (sh.getLastRow() < 2) return { ok: true };
    const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); });
    const at = ids.indexOf(String(id));
    if (at >= 0) sh.deleteRow(at + 2);
    bumpIndex_();
    return { ok: true };
  });
}

/* ---------- 内部ヘルパー ---------- */
// 合言葉の表記ゆれをそろえる（全角英数→半角、カタカナ→ひらがな、空白を除く）
function normKey_(k) {
  k = String(k || '');
  try { k = k.normalize('NFKC'); } catch (e) {}
  return k.replace(/\s+/g, '').replace(/[\u30a1-\u30f6]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 96); });
}
function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'diamond-live:' + String(s), Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
function adminHash_() {
  const c = CACHE.get('ah');
  if (c !== null) return c === '-' ? '' : c;
  const h = PropertiesService.getScriptProperties().getProperty('ADMIN_HASH') || '';
  CACHE.put('ah', h || '-', 600);
  return h;
}
function adminOn_() { return !!adminHash_(); }
function isAdmin_(k) {
  const h = adminHash_();
  if (!h || !k) return false;
  return hash_(normKey_(k)) === h || hash_(k) === h; // 後者は変更前に設定した合言葉との互換
}
function adminCall_(k) {
  const fails = Number(CACHE.get('f:admin') || 0);
  if (fails >= 15) return false;
  if (isAdmin_(k)) return true;
  CACHE.put('f:admin', String(fails + 1), 600);
  return false;
}
function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) { sh = ss.insertSheet(SHEET_NAME); sh.appendRow(HEAD); sh.setFrozenRows(1); }
  return sh;
}
function readAll_() {
  const sh = sheet_(), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, HEAD.length).getValues()
    .map(function (r, i) {
      return { row: i + 2, id: String(r[0]), rev: Number(r[1]) || 0, pin: String(r[3] || ''), meta: r[4], events: r[5], summary: r[6], ep: Number(r[7]) || 0 };
    })
    .filter(function (r) { return r.id !== ''; });
}
function find_(id) {
  id = String(id || '');
  const all = readAll_();
  for (var i = 0; i < all.length; i++) if (all[i].id === id) return all[i];
  return null;
}
function j_(s, d) { try { return s ? JSON.parse(s) : d; } catch (e) { return d; } }
function auth_(r, key) { return isAdmin_(key) || (!!r.pin && 'p' + String(key || '') === r.pin); }
// 書き込み時の認証。失敗回数も数え、総当たりを防ぐ
function authWrite_(r, key) {
  const fk = 'f:' + r.id, fails = Number(CACHE.get(fk) || 0);
  if (fails >= 15) return false;
  if (auth_(r, key)) return true;
  CACHE.put(fk, String(fails + 1), 600);
  return false;
}
function gameOut_(r) { return { id: r.id, rev: r.rev, ep: r.ep || 0, meta: j_(r.meta, {}), events: j_(r.events, []) }; }
function cacheGame_(o, pin) {
  const s = JSON.stringify(o);
  if (s.length < 95000) CACHE.put('g:' + o.id, s, TTL); else CACHE.remove('g:' + o.id);
  CACHE.put('gr:' + o.id, String(o.rev), TTL);
  if (pin != null) CACHE.put('gp:' + o.id, String(pin), TTL);
}

/* ---------- 詳細データ（球種・コース）の切り分け ---------- */
// 閲覧者には球種(ty)・コース(z)を渡さない。コースだけの記録 {t:'z'} は中身を消して形だけ残す（件数をそろえるため）
function strip_(evs) {
  return (evs || []).map(function (e) {
    if (!e || typeof e !== 'object') return e;
    if (e.t === 'z') return { t: 'z' };
    if (!('ty' in e) && !('z' in e) && !('zp' in e) && !('v' in e)) return e;
    const o = {};
    Object.keys(e).forEach(function (k) { if (k !== 'ty' && k !== 'z' && k !== 'zp' && k !== 'v') o[k] = e[k]; });
    return o;
  });
}
// 暗証番号（その試合）か合言葉で、詳細を見てよいか。間違いは総当たり対策の回数に数える
function canSee_(id, key) {
  if (!key) return false;
  const fk = 'f:' + id, fails = Number(CACHE.get(fk) || 0);
  if (fails >= 15) return false;
  if (isAdmin_(key)) return true;
  let pin = CACHE.get('gp:' + id);
  if (pin === null) { const r = find_(id); pin = r ? r.pin : ''; if (r) CACHE.put('gp:' + id, pin, TTL); }
  if (pin && 'p' + key === pin) return true;
  CACHE.put(fk, String(fails + 1), 600);
  return false;
}
// 閲覧側が持っている件数(n)と版(ep)が合えば、増えた分だけ返す
function shape_(o, det, n, ep) {
  // 管理者が「観戦画面に配球を公開」にした試合は、誰にでも球種・コースを渡す
  if (o.meta && o.meta.pub) det = true;
  const evs = o.events || [];
  if (typeof n === 'number' && ep != null && ep !== '' && Number(ep) === (o.ep || 0) && n >= 0 && n <= evs.length) {
    const add = evs.slice(n);
    return { d: 1, id: o.id, rev: o.rev, ep: o.ep || 0, from: n, add: det ? add : strip_(add), det: det };
  }
  return { id: o.id, rev: o.rev, ep: o.ep || 0, meta: o.meta, events: det ? evs : strip_(evs), det: det };
}
// 文字列 a（JSON配列）が b の先頭部分か（＝追記だけの変更か）
function isPrefixStr_(a, b) {
  a = String(a || '[]'); b = String(b || '[]');
  if (a === '[]' || a === '' || a === b) return true;
  return b.length > a.length && b.charAt(a.length - 1) === ',' && b.slice(0, a.length - 1) === a.slice(0, -1);
}
function bumpIndex_() { CACHE.put('ir', String(Date.now()), TTL); CACHE.remove('ix'); }
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- チーム（選手登録） ---------- */
function team_() { return j_(PropertiesService.getScriptProperties().getProperty('TEAM'), { name: '', short: '', players: [] }); }

/* ---------- 閲覧（誰でも） ---------- */
function getIndex(rev) {
  const ir = CACHE.get('ir');
  if (rev && ir && String(rev) === ir) return { same: true, rev: Number(ir) };
  const cx = CACHE.get('ix');
  if (cx && ir) { const o = JSON.parse(cx); if (String(o.rev) === ir && o.sch) return o; }
  let cur = ir, created = false;
  if (!cur) { cur = String(Date.now()); CACHE.put('ir', cur, TTL); created = true; }
  const games = readAll_().map(function (r) {
    const m = j_(r.meta, {});
    const t = function (x) { return { name: (x || {}).name || '', short: (x || {}).short || '' }; };
    return { id: r.id, rev: r.rev, title: m.title || '', date: m.date || '', time: m.time || '', venue: m.venue || '',
      away: t(m.away), home: t(m.home), our: m.our || '', kind: m.kind || '', summary: j_(r.summary, {}) };
  });
  const o = { rev: Number(cur), games: games, url: ScriptApp.getService().getUrl(), adminReady: adminOn_(), team: team_(), sch: schedule_() };
  const s = JSON.stringify(o);
  if (!created && s.length < 95000) CACHE.put('ix', s, TTL);
  return o;
}

// key：スコア係の暗証番号か管理者の合言葉（空なら閲覧者）。n・ep：手元の件数と版（差分取得用）
function getGame(id, rev, key, n, ep) {
  id = String(id || ''); key = String(key || '');
  const det = canSee_(id, key);
  const gr = CACHE.get('gr:' + id);
  if (rev && gr && String(rev) === gr) return { same: true, rev: Number(gr), det: det };
  const cg = CACHE.get('g:' + id);
  if (cg) { const o = JSON.parse(cg); if (!gr || String(o.rev) === gr) return shape_(o, det, n, ep); }
  const lock = LockService.getScriptLock();
  const locked = lock.tryLock(5000);
  try {
    const r = find_(id);
    if (!r) return { missing: true };
    const o = gameOut_(r);
    if (locked) cacheGame_(o, r.pin);
    return shape_(o, det, n, ep);
  } finally { if (locked) lock.releaseLock(); }
}

/* ---------- 暗証番号・合言葉の確認 ---------- */
function checkKey(id, key) {
  id = String(id || ''); key = String(key || '');
  const fk = 'f:' + (id || 'admin');
  const fails = Number(CACHE.get(fk) || 0);
  if (fails >= 15) return { ok: false, locked: true };
  if (isAdmin_(key)) return { ok: true, admin: true };
  if (id) { const r = find_(id); if (r && r.pin && 'p' + key === r.pin) return { ok: true, admin: false }; }
  CACHE.put(fk, String(fails + 1), 600);
  return { ok: false, adminReady: adminOn_() };
}

/* ---------- スコア係・管理者の書き込み ---------- */
// events：全件の配列、または追記分だけ { from: 送る前の件数, add: [...] }（通常はこちら。送る量が数十バイトで済む）
function saveEvents(id, key, baseRev, events, summary) {
  return withLock_(function () {
    const r = find_(id);
    if (!r) return { error: 'missing' };
    if (!authWrite_(r, key)) return { error: 'auth' };
    if (Number(baseRev) !== r.rev) return { conflict: true, game: gameOut_(r) };
    let ev, append = false;
    if (Array.isArray(events)) ev = JSON.stringify(events);
    else if (events && Array.isArray(events.add)) {
      const cur = j_(r.events, []);
      if (Number(events.from) !== cur.length) return { conflict: true, game: gameOut_(r) };
      ev = JSON.stringify(cur.concat(events.add)); append = true;
    } else ev = '[]';
    if (ev.length > 49000) return { error: 'too_big' };
    const sm = JSON.stringify(summary || {});
    const ep = append || isPrefixStr_(r.events, ev) ? r.ep : r.ep + 1;
    const rev = r.rev + 1, sh = sheet_();
    sh.getRange(r.row, 2, 1, 2).setValues([[rev, new Date()]]);
    sh.getRange(r.row, 6, 1, 3).setValues([[ev, sm, ep]]);
    if (sm !== String(r.summary)) bumpIndex_();
    cacheGame_({ id: r.id, rev: rev, ep: ep, meta: j_(r.meta, {}), events: j_(ev, []) }, r.pin);
    return { ok: true, rev: rev, ep: ep };
  });
}

function saveMeta(id, key, baseRev, meta) {
  return withLock_(function () {
    const r = find_(id);
    if (!r) return { error: 'missing' };
    if (!authWrite_(r, key)) return { error: 'auth' };
    if (Number(baseRev) !== r.rev) return { conflict: true, game: gameOut_(r) };
    const m = JSON.stringify(meta || {});
    if (m.length > 20000) return { error: 'too_big' };
    const rev = r.rev + 1, ep = r.ep + 1, sh = sheet_();
    sh.getRange(r.row, 2, 1, 2).setValues([[rev, new Date()]]);
    sh.getRange(r.row, 5).setValue(m);
    sh.getRange(r.row, 8).setValue(ep);
    bumpIndex_();
    cacheGame_({ id: r.id, rev: rev, ep: ep, meta: j_(m, {}), events: j_(r.events, []) }, r.pin);
    return { ok: true, rev: rev, ep: ep };
  });
}

/* ---------- 管理者だけ ---------- */
function createGame(key, meta, pin) {
  if (!adminCall_(key)) return { error: 'auth' };
  pin = String(pin || '').trim();
  if (!/^\d{4,8}$/.test(pin)) return { error: 'pin' };
  return withLock_(function () {
    const id = 'g' + Utilities.getUuid().replace(/-/g, '').slice(0, 10);
    sheet_().appendRow([id, 1, new Date(), 'p' + pin, JSON.stringify(meta || {}), '[]', '{}', 0]);
    bumpIndex_();
    return { ok: true, id: id };
  });
}

function deleteGame(key, id) {
  if (!adminCall_(key)) return { error: 'auth' };
  return withLock_(function () {
    const r = find_(id);
    if (!r) return { error: 'missing' };
    sheet_().deleteRow(r.row);
    CACHE.removeAll(['g:' + r.id, 'gr:' + r.id, 'gp:' + r.id]);
    bumpIndex_();
    return { ok: true };
  });
}

function adminPins(key) {
  if (!adminCall_(key)) return { error: 'auth' };
  const pins = {};
  readAll_().forEach(function (r) { pins[r.id] = r.pin.slice(1); });
  return { ok: true, pins: pins };
}

function setPin(key, id, pin) {
  if (!adminCall_(key)) return { error: 'auth' };
  pin = String(pin || '').trim();
  if (!/^\d{4,8}$/.test(pin)) return { error: 'pin' };
  return withLock_(function () {
    const r = find_(id);
    if (!r) return { error: 'missing' };
    sheet_().getRange(r.row, 4).setValue('p' + pin);
    CACHE.put('gp:' + r.id, 'p' + pin, TTL);
    return { ok: true };
  });
}

// 選手登録の保存（管理者のみ）
function saveTeam(key, team) {
  if (!adminCall_(key)) return { error: 'auth' };
  const t = team || {};
  const players = (Array.isArray(t.players) ? t.players : []).slice(0, 80).map(function (p) {
    const o = { id: String(p.id || '').slice(0, 20), no: String(p.no || '').slice(0, 4), name: String(p.name || '').slice(0, 30),
      bats: String(p.bats || '右').slice(0, 1), throws: String(p.throws || '右').slice(0, 1), pos: String(p.pos || '').slice(0, 1) };
    if (Array.isArray(p.pt)) { const pt = p.pt.map(function (x) { return String(x).slice(0, 20); }).filter(function (x) { return /^(FB|SL|CB|FK|CH|SI|CT|x_.+)$/.test(x); }).slice(0, 16); if (pt.length) o.pt = pt; }
    if (p.ret) o.ret = 1;
    return o;
  }).filter(function (p) { return p.id && p.name; });
  const o = { name: String(t.name || '').slice(0, 30), short: String(t.short || '').slice(0, 2), sort: t.sort === 'custom' ? 'custom' : 'no', players: players };
  const s = JSON.stringify(o);
  if (s.length > 8500) return { error: 'too_big' };
  return withLock_(function () { PropertiesService.getScriptProperties().setProperty('TEAM', s); bumpIndex_(); return { ok: true }; });
}

// 試合の暗証番号（または合言葉）で、選手を1人だけ追加登録（既存選手の変更・削除はできない）
function addPlayer(id, key, p) {
  return withLock_(function () {
    const r = find_(id);
    if (!r) return { error: 'missing' };
    if (!authWrite_(r, key)) return { error: 'auth' };
    p = p || {};
    const name = String(p.name || '').trim().slice(0, 30), no = String(p.no || '').trim().slice(0, 4);
    if (!name) return { error: 'noname' };
    const t = team_(); t.players = t.players || [];
    const same = t.players.filter(function (q) { return q.name === name; })[0];
    if (same) return { ok: true, player: same, team: t, existed: true };
    if (no && t.players.some(function (q) { return q.no === no; })) return { error: 'dupno' };
    if (t.players.length >= 60) return { error: 'too_many' };
    const np = { id: 'p' + Date.now().toString(36) + Math.floor(Math.random() * 1296).toString(36), no: no, name: name,
      bats: String(p.bats || '右').slice(0, 1), throws: '右', pos: String(p.pos || '').slice(0, 1) };
    t.players.push(np);
    const s = JSON.stringify(t);
    if (s.length > 8500) return { error: 'too_big' };
    PropertiesService.getScriptProperties().setProperty('TEAM', s); bumpIndex_();
    return { ok: true, player: np, team: t };
  });
}

// 記録（大会／練習試合の集計）用：全試合のデータ。球種・コースは管理者にだけ渡す
function getAllGames(key) {
  const det = !!key && adminCall_(String(key));
  const games = readAll_().map(function (r) { const ev = j_(r.events, []); return { id: r.id, meta: j_(r.meta, {}), events: det ? ev : strip_(ev) }; });
  return { games: games, det: det };
}


/* ---------- 写真から相手のオーダーを読み取る（Anthropic API） ----------
 * 利用キーは「スクリプト プロパティ」にだけ置く（GitHub や画面のファイルには入れない）。管理者だけが使える。 */
const AI_MODEL = 'claude-sonnet-5-5';
const AI_PROMPT = [
  'この画像は野球のスタメン表（オーダー表）、スコアボード、または選手名簿の写真です。写っている情報を読み取り、次のJSONだけを返してください。説明文やコードブロックは不要です。',
  '{"team":"チーム名（読めなければ空）","pitcher":{"name":"先発投手の名前","no":"背番号","throws":"右か左（不明なら空）"},"lineup":[{"order":1,"pos":"中","name":"姓 名","no":"8","bats":"右か左か両（不明なら空）","unsure":false}],"note":"気づいたこと（任意）"}',
  '決まり：',
  '・lineup は打順（1番から）の順。打順が書かれていなければ上から順に。写っている人数ぶんだけ。',
  '・pos は 投 捕 一 二 三 遊 左 中 右 指 のいずれか1文字。数字表記は 1=投 2=捕 3=一 4=二 5=三 6=遊 7=左 8=中 9=右、DH・指名打者は 指。守備が読めなければ空。',
  '・name は書かれたとおりに。姓と名の間に半角スペースを入れる。名前が姓だけなら姓だけ。',
  '・読み取りに自信がない文字（かすれ・手書き・難しい漢字）がある行は unsure を true にする。',
  '・写っていない情報を作らない。空欄は空文字にする。',
  '・オーダーや名簿でない画像なら lineup を空配列にして note に理由を書く。'
].join('\n');
function setAiKey(key, apiKey) {
  if (!adminCall_(key)) return { error: 'auth' };
  apiKey = String(apiKey || '').trim();
  const p = PropertiesService.getScriptProperties();
  if (!apiKey) { p.deleteProperty('AI_KEY'); return { ok: true, has: false }; }
  if (!/^sk-ant-[A-Za-z0-9_\-]{20,}$/.test(apiKey)) return { error: 'format' };
  p.setProperty('AI_KEY', apiKey);
  return { ok: true, has: true };
}
function aiStatus(key) {
  if (!adminCall_(key)) return { error: 'auth' };
  return { ok: true, has: !!PropertiesService.getScriptProperties().getProperty('AI_KEY') };
}
function readLineup(key, b64, mime) {
  if (!adminCall_(key)) return { error: 'auth' };
  const ak = PropertiesService.getScriptProperties().getProperty('AI_KEY');
  if (!ak) return { error: 'nokey' };
  b64 = String(b64 || '');
  if (b64.length < 200 || b64.length > 7000000) return { error: 'size' };
  mime = /^image\/(jpeg|png|webp|gif)$/.test(mime) ? mime : 'image/jpeg';
  let res;
  try {
    res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'x-api-key': ak, 'anthropic-version': '2023-06-01' },
      payload: JSON.stringify({ model: AI_MODEL, max_tokens: 2000, messages: [{ role: 'user', content: [
        { type: 'image', source: { type: 'base64', media_type: mime, data: b64 } },
        { type: 'text', text: AI_PROMPT }] }] })
    });
  } catch (e) { return { error: 'net' }; }
  const code = res.getResponseCode(), body = res.getContentText();
  if (code === 401 || code === 403) return { error: 'badkey' };
  if (code === 429 || code === 529) return { error: 'busy' };
  if (code !== 200) return { error: 'api', code: code };
  let text = '';
  try { const o = JSON.parse(body); text = ((o.content || []).filter(function (c) { return c.type === 'text'; })[0] || {}).text || ''; } catch (e) { return { error: 'parse' }; }
  const a = text.indexOf('{'), z = text.lastIndexOf('}');
  let d; try { d = JSON.parse(text.slice(a, z + 1)); } catch (e) { return { error: 'parse' }; }
  const POS = { '1': '投', '2': '捕', '3': '一', '4': '二', '5': '三', '6': '遊', '7': '左', '8': '中', '9': '右', 'DH': '指', 'P': '投', 'C': '捕' };
  const pos = function (v) { v = String(v || '').trim(); v = POS[v.toUpperCase()] || v; return '投捕一二三遊左中右指'.indexOf(v) >= 0 && v.length === 1 ? v : ''; };
  const side = function (v) { v = String(v || '').trim().charAt(0); return v === '右' || v === '左' || v === '両' ? v : ''; };
  const str = function (v, n) { return String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, n); };
  const lineup = (Array.isArray(d.lineup) ? d.lineup : []).slice(0, 18).map(function (r) {
    r = r || {};
    return { order: Math.max(0, Math.min(18, parseInt(r.order, 10) || 0)), pos: pos(r.pos), name: str(r.name, 24), no: str(r.no, 4).replace(/[^0-9]/g, ''), bats: side(r.bats), unsure: !!r.unsure };
  }).filter(function (r) { return r.name; });
  const pt = d.pitcher || {};
  return { ok: true, data: { team: str(d.team, 30), pitcher: { name: str(pt.name, 24), no: str(pt.no, 4).replace(/[^0-9]/g, ''), throws: side(pt.throws) === '左' ? '左' : (side(pt.throws) === '右' ? '右' : '') }, lineup: lineup, note: str(d.note, 200) } };
}

/* ---------- 管理者の合言葉（初回設定・変更） ---------- */
function setupAdmin(key) {
  key = normKey_(key);
  if (key.length < 8) return { error: 'short' };
  return withLock_(function () {
    if (PropertiesService.getScriptProperties().getProperty('ADMIN_HASH')) return { error: 'exists' };
    const h = hash_(key);
    PropertiesService.getScriptProperties().setProperty('ADMIN_HASH', h);
    CACHE.put('ah', h, 600);
    bumpIndex_();
    return { ok: true };
  });
}

function changeAdmin(oldKey, newKey) {
  if (!adminCall_(oldKey)) return { error: 'auth' };
  newKey = normKey_(newKey);
  if (newKey.length < 8) return { error: 'short' };
  const h = hash_(newKey);
  PropertiesService.getScriptProperties().setProperty('ADMIN_HASH', h);
  CACHE.put('ah', h, 600);
  return { ok: true };
}
