/* 外注管理アプリ  v1.0.4
 * - 外注した 作業・修理・発注・見積もり依頼（通常の薬品や物品などを除く特殊なもの）を登録し、全部署で見えるようにする
 * - 登録：入力者・部署・依頼業者・種類・依頼内容・完了予定日・メモ
 * - 途中：外注をタップすると途中報告を書ける。完了予定日もここで変えられる（名前は必須）
 * - 完了：終わったら「完了にする」（名前は必須）
 * - 完了予定日を過ぎた外注は、最初の画面の上に赤く出る
 * - 修理完了アプリを基に作った。システム・更新のしかたは同じ（公開URL＋Dropbox での共有＋招待リンク）
 *   ・端末ごとに自分の記録ファイル records/<端末ID>.json だけを書くので、同時に使っても上書き事故が起きない
 *   ・業者の一覧は shared.json（パソコンの tools/gaichu_sync.py で更新）。このファイルには業者名・人の名前を書かない
 * - 共通ロジックは core.js（検証・統合・外注の状態・CSV）。このファイルは画面と保存・同期の制御
 *
 * v1.0.2（2026-12-16）登録の「依頼業者」に、業者の担当者名・連絡先（どちらも任意）を足した。前の登録はそのまま
 * v1.0.1（2026-12-09）写真を付けられるようにした（撮影・保存した写真から選ぶ。登録と途中報告）。入場申請が必要かを登録でえらび、事務所が「入場申請書を確認した」を押すと申請済みと出る
 * v1.0.0（2026-12-06）最初の版。Excel「外注ワークシート」のとおり
 */
(() => {
'use strict';

const APP_VERSION = '1.0.4';
const C = window.GCCore;
const { DEPTS, KINDS, ENTRY, MAX_PHOTOS, entryWaitList, entryWaiting, STATUS_LABEL, DONE_DAYS, DUE_TBD, fingerprint, validateEvents, validateShared, emptyShared, mergeEvents, orderEvents,
  buildTickets, countsByDept, overdueList, isOverdue, cmpDue, buildCsv, apiArg, b64url, unb64url, deptOf, deptLabel, kindOf, kindLabel, dateOK, ymd, dueLabel, dueState, vendorGroups, purgeEvents } = C;
const LS = { events: 'gc_events', cfg: 'gc_cfg', device: 'gc_device', shared: 'gc_shared', revs: 'gc_revs', sent: 'gc_sent', dismiss: 'gc_dismiss', quarantine: 'gc_quarantine', alert: 'gc_alert', photoq: 'gc_photoq' };
const HASH_KEY = 'gaichu';                      // 招待リンクの目印（#gaichu=…）。在庫（#setup=…）・洗浄（#senjo=…）・修理（#shuri=…）と取り違えないよう別の名前
const DIR = '/records', SHARED_FILE = '/shared.json';

// ---------- 保存まわり ----------
let storageOK = true;
try { localStorage.setItem('gc_test', '1'); localStorage.removeItem('gc_test'); } catch (e) { storageOK = false; }
const load = (k, d) => { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch (e) { return d; } };
/** 失敗したら例外。呼び出し側が「保存できなかった」と扱えるようにする */
const writeLS = (k, v) => { localStorage.setItem(k, JSON.stringify(v)); };
/** 失敗を通知だけして続ける版（設定など、記録以外に使う） */
const save = (k, v) => { try { writeLS(k, v); return true; } catch (e) { toast('端末への保存に失敗しました: ' + e.message, 4000); return false; } };
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const SAVE_FAIL_MSG = '端末に保存できませんでした（空き容量を確認してください）。入力はそのまま残しています';

// ---------- 端末の種類（iPhone のホーム画面アプリは Safari と保存領域が別なので扱いを分ける） ----------
const DBG = load('gc_debug', null) || {};      // 検証用の上書き { ios: true, standalone: true }
const UA = navigator.userAgent;
const IS_IOS = DBG.ios != null ? !!DBG.ios : (/iPhone|iPad|iPod/.test(UA) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1));
const IS_STANDALONE = DBG.standalone != null ? !!DBG.standalone : (window.matchMedia('(display-mode: standalone)').matches || navigator.standalone === true);
const IS_LINE = /\bLine\//i.test(UA);

let deviceId = load(LS.device, null);
if (!deviceId || !C.ID_RE.test(deviceId)) { deviceId = 'd' + uid(); save(LS.device, deviceId); }

const DBX_DEFAULT = { appKey: '', basePath: '', refreshToken: '', accessToken: '', expiresAt: 0 };
const state = {
  events: [], shared: emptyShared(),
  cfg: Object.assign({ lastName: '', lastDept: '', pollSec: 30, revoked: '' }, load(LS.cfg, {})),   // lastName・lastDept＝このスマホで前回使った名前・部署
  revs: load(LS.revs, {}),                      // Dropbox上のファイルrev（変更のないファイルは再取得しない）
  sent: Object.assign({ fp: '', ids: [], base: null }, load(LS.sent, {})),   // 最後に送信した自分の記録（指紋とID）
  photoq: (() => { const q = load(LS.photoq, []); return Array.isArray(q) ? q.filter((x) => typeof x === 'string' && C.ID_RE.test(x)) : []; })(),   // まだ送っていない写真のID
  tab: 'home', boardDept: '', logStatus: '', logDept: '', logVendor: '', logLimit: 50,
  sync: { status: 'off', last: 0, msg: '', busy: false },
  installPrompt: null, swWaiting: null, updateRequested: false,
};
state.cfg.dropbox = Object.assign({}, DBX_DEFAULT, state.cfg.dropbox || {});
// 起動時の読み込み（壊れていても落ちないように検証つき。不正な記録だけ隔離して残りを使う）
let eventsDamaged = false;      // 端末に保存した記録を読めなかった（一部でも）
{
  const text = (() => { try { return localStorage.getItem(LS.events); } catch (e) { return null; } })();
  const raw = load(LS.events, []);
  if (text === null ? Object.keys(state.revs).length > 0 : !Array.isArray(load(LS.events, null))) {
    eventsDamaged = true;
    if (text) { try { writeLS(LS.quarantine, load(LS.quarantine, []).concat([{ at: Date.now(), why: '記録の全体を読めない', text }]).slice(-200)); } catch (e2) { } }
  }
  try { state.events = validateEvents(raw); }
  catch (e) {
    console.warn('記録の一部を読めませんでした。不正な記録だけ隔離します', e);
    const good = [], bad = [], seen = new Set();
    for (const x of (Array.isArray(raw) ? raw : [])) {
      try { validateEvents([x]); if (seen.has(x.id)) throw new Error('ID重複'); seen.add(x.id); good.push(x); }
      catch (err) { bad.push({ at: Date.now(), why: err.message, item: x }); }
    }
    state.events = good;
    if (bad.length) eventsDamaged = true;
    if (bad.length) { try { writeLS(LS.quarantine, load(LS.quarantine, []).concat(bad).slice(-200)); } catch (e2) { } }
  }
}
// 壊れた記録のまま送ると、Dropbox にあるこの端末の記録を少ない内容で上書きしてしまう。全部読み直すまで送らない（読み直しは次の同期。通信できるまで覚えておく）
if (eventsDamaged) { state.revs = {}; state.cfg.reread = true; save(LS.revs, state.revs); save(LS.cfg, state.cfg); }
try { state.shared = validateShared(load(LS.shared, {})); } catch (e) { state.shared = emptyShared(); }
/** 消した記録（共有設定の purged。練習で入れたものなど）を、この端末の記録から除く。除いた件数を返す。保存に失敗したら例外 */
function applyPurge() {
  const m = purgeEvents(state.events, state.shared.purged);
  if (!m.removed) return 0;
  writeLS(LS.events, m.events); state.events = m.events;
  return m.removed;
}
try { applyPurge(); } catch (e) { console.warn('消した記録を端末から除けませんでした', e); }

const persistMeta = () => { save(LS.cfg, state.cfg); save(LS.revs, state.revs); save(LS.sent, state.sent); try { syncAddressBar(); } catch (e) { } };

/** 別タブなどが先に保存した記録を取り込んでから書く（上書き事故の防止） */
function reloadEventsFromStorage() {
  let stored; try { stored = validateEvents(load(LS.events, [])); } catch (e) { return 0; }
  const m = mergeEvents(state.events, purgeEvents(stored, state.shared.purged).events);
  if (m.added) state.events = m.events;
  return m.added;
}
window.addEventListener('storage', (e) => { if (e.key === LS.events && reloadEventsFromStorage()) refreshView(); });

// ---------- 記録から導くもの（記録が変わるまで使い回す） ----------
let derivedCache = null;
function derived() {
  const key = state.events.length + ':' + (state.events.length ? state.events[state.events.length - 1].id : '');
  if (!derivedCache || derivedCache.key !== key) { const tickets = buildTickets(state.events); derivedCache = { key, tickets, byId: new Map(tickets.map((t) => [t.id, t])) }; }
  return derivedCache;
}
const pad = (n) => String(n).padStart(2, '0');
const todayStr = () => ymd(new Date());
const overdue = () => overdueList(derived().tickets, todayStr());
const overdueCount = () => overdue().length;
const connected = () => !!state.cfg.dropbox.refreshToken;
const basePath = () => String(state.cfg.dropbox.basePath || '').replace(/\/+$/, '');
const ownEvents = () => orderEvents(state.events.filter((e) => e.dev === deviceId));
/** 送るものがあるか。記録が消されて自分の分が0件になったときも、空のファイルを送り直す */
const eventsPending = () => { const own = ownEvents(); if (!own.length && !(state.sent.ids || []).length) return false; return fingerprint(JSON.stringify(own)) !== state.sent.fp || state.sent.base !== basePath(); };
function unsentIds() {
  const own = state.events.filter((e) => e.dev === deviceId);
  if (!connected() || state.sent.base !== basePath()) return new Set(own.map((e) => e.id));
  const sent = new Set(state.sent.ids || []);
  return new Set(own.filter((e) => !sent.has(e.id)).map((e) => e.id));
}
const unsentCount = () => unsentIds().size;

/** 記録を追加（複数まとめて）。端末に保存できたときだけ state に反映する。失敗時は例外 */
function addEvents(list) {
  const now = Date.now();
  const evs = list.map((ev, i) => Object.assign({ id: uid(), ts: now + i, dev: deviceId }, ev));
  validateEvents(evs);
  reloadEventsFromStorage();
  const next = state.events.concat(evs);
  validateEvents(next);
  writeLS(LS.events, next);               // ← ここで失敗したら例外。state は変えない
  state.events = next;
  scheduleSync(); updateHeader();
  return evs;
}

// ---------- 写真（端末の IndexedDB に置き、同期のとき Dropbox の photos/<ID>.jpg へ送る。記録には写真のIDだけを書く） ----------
const photoOK = typeof indexedDB !== 'undefined' && storageOK;
let photoDbP = null;
function photoDb() {
  if (!photoDbP) photoDbP = new Promise((res, rej) => {
    const r = indexedDB.open('gc_photos', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('photos', { keyPath: 'id' });
    r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error || new Error('写真の保存場所を開けません'));
  });
  return photoDbP;
}
async function photoTx(mode, fn) {
  const db = await photoDb();
  return new Promise((res, rej) => { const t = db.transaction('photos', mode); const rq = fn(t.objectStore('photos')); t.oncomplete = () => res(rq && rq.result); t.onerror = t.onabort = () => rej(t.error || new Error('写真を保存できません')); });
}
const photoGet = (id) => photoTx('readonly', (st) => st.get(id));
const photoPut = (id, blob, up) => photoTx('readwrite', (st) => st.put({ id, blob, up: !!up, ts: Date.now() }));
const photoDel = (id) => photoTx('readwrite', (st) => st.delete(id)).catch(() => { });
const photoPath = (id) => `${basePath()}/photos/${id}.jpg`;
/** 写真を小さくする（長い辺 1600 まで・JPEG）。スマホの写真をそのまま送ると重いため */
async function shrinkPhoto(file) {
  const url = URL.createObjectURL(file);
  try {
    const img = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = () => rej(new Error('写真を読めませんでした')); i.src = url; });
    const k = Math.min(1, 1600 / Math.max(img.naturalWidth, img.naturalHeight, 1));
    const c = document.createElement('canvas'); c.width = Math.max(1, Math.round(img.naturalWidth * k)); c.height = Math.max(1, Math.round(img.naturalHeight * k));
    c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
    return await new Promise((res, rej) => c.toBlob((b) => (b ? res(b) : rej(new Error('写真を変換できませんでした'))), 'image/jpeg', 0.8));
  } finally { URL.revokeObjectURL(url); }
}
const photoUrls = new Map();                   // 写真ID → 画面に出すためのURL
const photoWait = new Map();                   // 取りに行っている最中の写真
/** 写真のURL。端末に無ければ Dropbox から取ってきて端末に置く。無い・取れないときは null */
function photoUrl(id) {
  if (photoUrls.has(id)) return Promise.resolve(photoUrls.get(id));
  if (photoWait.has(id)) return photoWait.get(id);
  const job = (async () => {
    let rec = null; try { rec = await photoGet(id); } catch (e) { }
    let blob = rec && rec.blob;
    if (!blob && connected() && navigator.onLine !== false) { blob = await net.downloadBlob(photoPath(id)); if (blob) { try { await photoPut(id, blob, true); } catch (e) { } } }
    if (!blob) return null;
    const u = URL.createObjectURL(blob); photoUrls.set(id, u); return u;
  })();
  photoWait.set(id, job);
  job.then((u) => { if (u) photoWait.delete(id); else setTimeout(() => photoWait.delete(id), 20000); }, () => setTimeout(() => photoWait.delete(id), 20000));
  return job;
}
/** 画面の中の写真の枠（img[data-photo]）に、写真を入れていく */
function hydratePhotos(root) {
  (root || document).querySelectorAll('img[data-photo]:not([src])').forEach((img) => {
    const mark = (cls) => { const b = img.closest('.thumb'); if (b) b.classList.add(cls); };
    photoUrl(img.dataset.photo).then((u) => { if (u) { img.src = u; mark('ok'); } else mark('miss'); }, () => mark('miss'));
  });
}
const thumbsHtml = (ids) => (ids && ids.length ? `<div class="thumbs">${ids.map((id) => `<button class="thumb" data-act="photo" data-id="${esc(id)}" aria-label="写真を大きく見る"><img data-photo="${esc(id)}" alt="写真"></button>`).join('')}</div>` : '');
/** 写真をえらぶ部品（登録フォームと途中報告で共通）。「撮影する」はカメラ、「保存した写真からえらぶ」は端末の写真 */
function photoPickHtml(st) {
  if (!photoOK) return '<p class="note">この端末・このブラウザでは写真を保存できないため、写真は付けられません。</p>';
  const pick = (label, attr) => `<label class="btn sm secondary photo-in">${label}<input type="file" accept="image/*" ${attr} data-photo-in="1" hidden></label>`;
  return `${st.photos.length ? `<div class="thumbs edit">${st.photos.map((id) => `<span class="thumb ok"><img data-photo="${esc(id)}" alt="写真"><button class="tx" data-act="photo-del" data-id="${esc(id)}" aria-label="この写真を外す">×</button></span>`).join('')}</div>` : ''}
    ${st.photos.length < MAX_PHOTOS ? `<div class="row wrap">${pick('📷 撮影する', 'capture="environment"')}${pick('🖼 保存した写真からえらぶ', 'multiple')}</div>` : ''}
    <p class="note" style="margin-top:8px">${st.photoBusy ? '<b>⏳ 写真を準備しています…</b>' : st.photos.length ? `写真 ${st.photos.length}枚` : '現場・こわれた所・見積書などの写真'}（${MAX_PHOTOS}枚まで）</p>`;
}
const PHOTO_BUSY_MSG = '写真を準備しています。写真が出てから、もう一度押してください';
/** 入力をやめたとき、付けかけた写真を端末から消す */
function dropDraftPhotos(st) { if (st && st.photos) { for (const id of st.photos) photoDel(id); st.photos = []; } }
function queuePhotos(ids) { if (ids && ids.length) { state.photoq = state.photoq.concat(ids.filter((x) => !state.photoq.includes(x))); save(LS.photoq, state.photoq); } }
/** まだ送っていない写真を Dropbox へ送る（同期の中で、記録より先に送る） */
async function uploadPhotos() {
  for (const id of [...state.photoq]) {
    let rec = null; try { rec = await photoGet(id); } catch (e) { }
    if (rec && rec.blob) { await net.upload(photoPath(id), rec.blob); try { await photoPut(id, rec.blob, true); } catch (e) { } }
    state.photoq = state.photoq.filter((x) => x !== id); save(LS.photoq, state.photoq);
  }
}
function showPhoto(id) {
  let v = document.getElementById('viewer');
  if (!v) { v = document.createElement('div'); v.id = 'viewer'; v.className = 'viewer hidden'; v.dataset.act = 'viewer-close'; v.innerHTML = '<img alt="写真"><span class="vx">× 閉じる</span>'; document.body.appendChild(v); }
  photoUrl(id).then((u) => { if (!u) { toast('この写真はまだ届いていません（電波のあるところで開き直してください）', 3500); return; } v.querySelector('img').src = u; v.classList.remove('hidden'); }, () => toast('写真を表示できませんでした'));
}

// ---------- 画面部品 ----------
const $ = (sel, el = document) => el.querySelector(sel);
const view = $('#view');
let toastTimer; let viewStale = false;
function toast(msg, ms = 2400) {
  const t = document.getElementById('toast'); if (!t) return; t.textContent = msg; t.classList.remove('hidden');
  clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.add('hidden'), ms);
}
let S = null;                                  // シートで入力中の操作（途中報告・完了・取消）
function openSheet(html) { const s = $('#sheet'); $('.sheet-body', s).innerHTML = html; s.classList.remove('hidden'); hydratePhotos(s); return $('.sheet-body', s); }
function closeSheet() { dropDraftPhotos(S); S = null; $('#sheet').classList.add('hidden'); if (viewStale) setTimeout(() => { if (viewStale && !sheetOpen()) refreshView(); }, 0); }
const sheetOpen = () => !$('#sheet').classList.contains('hidden');
let sheetLocked = false;                       // 送信中は背景タップで閉じない
$('.sheet-bg').addEventListener('click', () => { if (!sheetLocked) closeSheet(); });
document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && sheetOpen() && !sheetLocked) closeSheet(); });

const dateJa = (d) => (d.getMonth() + 1) + '月' + d.getDate() + '日（' + '日月火水木金土'[d.getDay()] + '）';
const fmtTime = (ts) => { const d = new Date(ts); return pad(d.getHours()) + ':' + pad(d.getMinutes()); };
/** 例: 12/6 09:15（年が違うときは 2025/12/30 09:15） */
const dt = (ts) => { const d = new Date(ts); return (d.getFullYear() !== new Date().getFullYear() ? d.getFullYear() + '/' : '') + (d.getMonth() + 1) + '/' + d.getDate() + ' ' + fmtTime(ts); };
const MARK = { open: '🕒 進行中', over: '⚠️ 予定日すぎ', done: '✅ 完了', cancel: '取消済み' };
const deptIcon = (k) => { const p = deptOf(k); return p ? p.icon : '📍'; };
/** 知らない部署（あとの版で足されたもの）は「その他」として数える・しぼる */
const deptKey = (t) => (deptOf(t.dept) ? t.dept : 'other');
/** 完了予定日の札。進行中は、過ぎたら赤・きょう／3日以内はオレンジ。終わったものは色を落とす */
function dueText(due) {
  const s = dueState(due, todayStr());
  return s.state === 'over' ? `${s.days}日すぎ` : s.state === 'today' ? 'きょう' : s.state === 'soon' ? `あと${-s.days}日` : '';
}
function dueHtml(t) {
  const today = todayStr();
  if (!t.due) return `<span class="prio ${t.status === 'open' ? 'p-free' : 'off'}">📅 予定日 未定</span>`;
  const lab = esc(dueLabel(t.due, today));
  if (t.status !== 'open') return `<span class="prio off">📅 予定 ${lab}</span>`;
  const tail = dueText(t.due);
  return `<span class="prio p-day ${dueState(t.due, today).state}">📅 予定 ${lab}${tail ? `（${tail}）` : ''}</span>`;
}
/** 入場申請の札：必要で未確認＝オレンジ、事務所が確認済み＝緑、不要＝灰色。v1.0.0 の登録（えらんでいない）は何も出さない */
function entryHtml(t) {
  const e = t.req.entry;
  if (e === 'need') return t.entry ? '<span class="prio p-ok">🪪 入場申請済み</span>' : `<span class="prio ${t.status === 'open' ? 'p-wait' : 'off'}">🪪 入場申請 未確認</span>`;
  return e === 'none' ? '<span class="prio off">入場申請 不要</span>' : '';
}
const dueShort = (due) => (due ? dueLabel(due, todayStr()) : '未定');
function rememberName(name) { if (name && name !== state.cfg.lastName) { state.cfg.lastName = name; persistMeta(); } }
const nameInput = (id, val) => `<input type="text" class="inp" id="${id}" data-f="name" maxlength="20" placeholder="名前を入力" autocomplete="off" value="${esc(val)}">`;

// ---------- 完了予定日を過ぎた外注のお知らせ（最初の画面の上と、開いたときの画面） ----------
function alertItems(list) {
  return list.map((t) => `<button class="alert-item" data-act="ticket" data-id="${esc(t.id)}">
    <span class="av">${esc(t.req.vendor)}</span><span class="ad">${esc(t.req.detail)}</span>
    <span class="am">📅 予定 ${esc(dueShort(t.due))}・<b>${esc(dueText(t.due))}</b>　${deptIcon(t.dept)} ${esc(deptLabel(t.dept))}・${esc(kindLabel(t.req.kind))}</span></button>`).join('');
}
const ALERT_NOTE = '業者に確認して、「途中報告」で状況を書くか、完了予定日を変更してください。終わっていれば「完了にする」を押してください。';
/** アプリを開いたとき、予定日すぎがあれば知らせる（1日1回。最初の画面の赤い枠はいつも出る） */
function showOverdueAlert() {
  const list = overdue();
  if (!list.length || sheetOpen() || state.tab === 'form' || load(LS.alert, '') === todayStr()) return;
  save(LS.alert, todayStr());
  openSheet(`<h2>⚠️ 完了予定日を過ぎた外注が ${list.length}件 あります</h2>
    <div class="alert-list" id="alert-sheet">${alertItems(list)}</div>
    <p class="note" style="margin-top:10px">${ALERT_NOTE}</p>
    <button class="btn secondary" data-act="close-sheet">閉じる</button>`);
}

/** 開いたまま日付が変わったら、画面を今日の日付で描き直し、予定日すぎを知らせる。
 *  お知らせは、きのうのうちに完了した分を出さないよう、同期してから出す。入力中なら終わるまで待つ */
let shownDay = todayStr(), dayAlertDue = false;
function flushDayAlert() {
  if (!dayAlertDue || state.sync.busy || document.visibilityState !== 'visible' || sheetOpen() || state.tab === 'form') return;
  dayAlertDue = false; showOverdueAlert();
}
function checkDay() {
  if (document.visibilityState !== 'visible') return;
  if (todayStr() !== shownDay) { shownDay = todayStr(); dayAlertDue = true; refreshView(); syncNow(false).finally(flushDayAlert); }
  else flushDayAlert();
}
document.addEventListener('visibilitychange', checkDay);
window.addEventListener('focus', checkDay);
setInterval(checkDay, 60 * 1000);

// ---------- タブ：登録（ホーム） ----------
function homeHtml() {
  const n = unsentCount(); const { tickets } = derived(); const today = todayStr();
  const over = overdueList(tickets, today); const open = tickets.filter((t) => t.status === 'open');
  const wait = entryWaitList(tickets);
  const soon = open.filter((t) => ['today', 'soon'].includes(dueState(t.due, today).state)).length;
  return `
  ${storageOK ? '' : '<div class="errmsg">⚠️ このブラウザでは記録を保存できません（プライベートモードなど）。ふつうの画面で開き直してください。</div>'}
  <div class="today">📅 今日は ${dateJa(new Date())}</div>
  ${over.length ? `<div class="card alert" id="alert-card">
    <h2>⚠️ 完了予定日を過ぎた外注が <b>${over.length}</b>件 あります</h2>
    <div class="alert-list">${alertItems(over)}</div>
    <p class="note" style="margin-top:10px">${ALERT_NOTE}</p></div>` : ''}
  ${wait.length ? `<div class="card entry" id="entry-card">
    <h2>🪪 入場申請書の確認待ち <b>${wait.length}</b>件</h2>
    <div class="alert-list">${wait.map((t) => `<button class="alert-item" data-act="ticket" data-id="${esc(t.id)}">
      <span class="av">${esc(t.req.vendor)}</span><span class="ad">${esc(t.req.detail)}</span>
      <span class="am">📅 予定 ${esc(dueShort(t.due))}　${deptIcon(t.dept)} ${esc(deptLabel(t.dept))}・入力者 ${esc(t.req.name)}</span></button>`).join('')}</div>
    <p class="note" style="margin-top:10px"><b>事務所の方へ</b>：業者から入場申請書が届いたら、外注をタップして「入場申請書を確認した」を押してください。</p></div>` : ''}
  <div class="card">
    <h2>📝 外注を登録する</h2>
    <p class="note">業者に頼んだ <b>作業・修理・発注・見積もり依頼</b> を登録します（通常の薬品や物品の発注は入れません。特殊なものだけ）。</p>
    <button class="btn" id="start-btn" data-act="start">📝 外注を登録する</button>
  </div>
  <div class="card send-card ${n ? 'has' : ''}">
    <h2>📤 送信</h2>
    <div class="unsent">まだ送っていない記録<b id="unsent-n">${n}</b>件${state.photoq.length ? `<span class="tagb un" id="photo-n">写真 ${state.photoq.length}枚</span>` : ''}</div>
    <button class="btn green" id="send-btn" data-act="send" ${n || state.photoq.length ? '' : 'disabled'}>📤 送信する</button>
    <div class="signal">📶 電波が届いていれば<b>自動で送られます</b>。<br>電波が届かない場所で入力したときは、<b>電波の届くところ</b>で「送信する」を押してください。</div>
  </div>
  <div class="card">
    <h2>📊 いまの外注の状況</h2>
    <div class="now"><span class="mark open">進行中<b id="open-n">${open.length}</b>件</span>${over.length ? `<span class="mark over">予定日すぎ<b>${over.length}</b>件</span>` : ''}${soon ? `<span class="mark soon" id="soon-n">予定日が近い<b>${soon}</b>件</span>` : ''}</div>
    <button class="btn outline" data-act="goto-board">進捗を見る（途中報告・完了はこちら）</button>
  </div>`;
}

// ---------- 外注の登録フォーム ----------
let D = null;          // 入力中の下書き
function startEntry() {
  D = { name: state.cfg.lastName || '', dept: deptOf(state.cfg.lastDept) ? state.cfg.lastDept : '', vendor: '', vendorOther: '', vendorOtherOn: false,
    person: '', contact: '', kind: '', detail: '', due: '', dueNone: false, entry: '', photos: [], memo: '', err: '', errSec: '' };
  state.tab = 'form'; render(); window.scrollTo(0, 0);
}
const formVendor = () => String(D.vendorOtherOn || !state.shared.vendors.length ? D.vendorOther : D.vendor || '').trim();
function leaveForm() {
  if (D && (String(D.detail || '').trim() || formVendor() || String(D.memo || '').trim() || String(D.person || '').trim() || String(D.contact || '').trim() || D.photos.length) &&!confirm('入力した内容は消えます。やめますか？')) return;
  dropDraftPhotos(D); D = null; state.tab = 'home'; render(); window.scrollTo(0, 0);
}
function rerenderKeep() { const y = window.scrollY; render(); window.scrollTo(0, y); }
/** 依頼業者：一覧（50音順・行ごと）からえらぶ。一覧に無い業者は「その他」で入力。えらんだあとは一覧をたたむ */
function vendorHtml() {
  const vs = state.shared.vendors;
  const inp = (mt) => `<input type="text" class="inp" id="f-vendor" data-f="vendorOther" ${mt ? 'style="margin-top:10px"' : ''} maxlength="60" placeholder="業者の名前を入力" autocomplete="off" value="${esc(D.vendorOther)}">`;
  if (!vs.length) return inp(false) + `<p class="note" style="margin-top:8px">${connected() ? '業者の一覧がまだ届いていません。' : '共有の設定をすると、'}いつもの業者は一覧からえらべるようになります。</p>`;
  if (D.vendor && !D.vendorOtherOn) return `<div class="chosen" id="vendor-chosen">🏭 <b>${esc(D.vendor)}</b></div><button class="pick sub" data-act="vendor-clear">業者をえらび直す</button>`;
  return `<div class="vlist" id="vendor-list">${vendorGroups(vs).map((g) => `<div class="vrow">${g.row === '他' ? 'そのほか' : g.row + '行'}</div>${g.items.map((v) => `<button class="pick vend" data-act="vendor" data-v="${esc(v.n)}">${esc(v.n)}</button>`).join('')}`).join('')}
    <div class="vrow">一覧に無いとき</div><button class="pick vend ${D.vendorOtherOn ? 'sel' : ''}" data-act="vendor-other">✏️ その他（業者の名前を入力）</button></div>${D.vendorOtherOn ? inp(true) : ''}`;
}
function formHtml() {
  const e = (k) => (D.errSec === k ? ' err' : '');
  const plus = (n, label) => `<button class="chip" data-act="due-plus" data-v="${n}">${label}</button>`;
  return `
  <div class="card${e('name')}" id="sec-name">
    <h2><span class="num">1</span>入力者<span class="opt">あなたの名前</span></h2>
    ${nameInput('f-name', D.name)}
  </div>
  <div class="card${e('dept')}" id="sec-dept">
    <h2><span class="num">2</span>部署</h2>
    <div class="grid g2">${DEPTS.map((p) => `<button class="pick wide ${D.dept === p.key ? 'sel' : ''}" data-act="dept" data-v="${p.key}">${p.icon} ${p.label}${p.sub ? `<small>（${p.sub}）</small>` : ''}</button>`).join('')}</div>
  </div>
  <div class="card${e('vendor')}" id="sec-vendor">
    <h2><span class="num">3</span>依頼業者</h2>
    ${vendorHtml()}
    <div class="sublabel">業者の担当者名<span class="opt">分かれば</span></div>
    <input type="text" class="inp" id="f-person" data-f="person" maxlength="${C.MAX_NAME}" placeholder="例：佐藤さん" autocomplete="off" value="${esc(D.person)}">
    <div class="sublabel">連絡先<span class="opt">分かれば（電話番号など）</span></div>
    <input type="text" class="inp" id="f-contact" data-f="contact" maxlength="${C.MAX_CONTACT}" placeholder="例：090-1234-5678" autocomplete="off" value="${esc(D.contact)}">
  </div>
  <div class="card${e('kind')}" id="sec-kind">
    <h2><span class="num">4</span>依頼内容</h2>
    <div class="grid g3">${KINDS.map((p) => `<button class="pick wide ${D.kind === p.key ? 'sel' : ''}" data-act="kind" data-v="${p.key}">${p.icon} ${p.label}</button>`).join('')}</div>
    <div class="sublabel" id="sec-detail">なにを頼んだか</div>
    <textarea class="inp" id="f-detail" data-f="detail" rows="3" maxlength="300" placeholder="例：浄化槽ブロワーの交換&#10;例：飼料ラインのモーターの見積もり">${esc(D.detail)}</textarea>
    <p class="note" style="margin-top:8px">通常の薬品や物品の発注は入れません（特殊なものだけ）。</p>
  </div>
  <div class="card${e('due')}" id="sec-due">
    <h2><span class="num">5</span>完了予定日<span class="opt">おおよそでOK</span></h2>
    <p class="note" style="margin-bottom:8px">業者から聞いた 納入日・修理完了日・見積もりの回答日 など。</p>
    <input type="date" class="inp" id="f-due" data-f="due" value="${esc(D.due)}">
    <div class="chips" style="margin:8px 0 0">${plus(7, '1週間後')}${plus(14, '2週間後')}${plus(30, '1か月後')}</div>
    <button class="pick sub ${D.dueNone ? 'sel' : ''}" id="f-due-none" data-act="due-none">まだ分からない（未定）</button>
  </div>
  <div class="card${e('entry')}" id="sec-entry">
    <h2><span class="num">6</span>入場申請<span class="opt">業者が農場に入るとき</span></h2>
    <div class="grid g2">${ENTRY.map((x) => `<button class="pick wide ${D.entry === x.key ? 'sel' : ''}" data-act="entry-pick" data-v="${x.key}">${x.key === 'need' ? '🪪 必要' : '不要'}</button>`).join('')}</div>
    <p class="note" style="margin-top:8px">「必要」にすると、事務所が入場申請書を受け取って確認するまで「入場申請 未確認」と出ます。</p>
  </div>
  <div class="card" id="sec-photo">
    <h2><span class="num">7</span>写真<span class="opt">付けなくてもOK</span></h2>
    ${photoPickHtml(D)}
  </div>
  <div class="card" id="sec-memo">
    <h2><span class="num">8</span>メモ<span class="opt">書かなくてもOK</span></h2>
    <textarea class="inp" id="f-memo" data-f="memo" rows="3" maxlength="300" placeholder="業者との打ち合わせメモなど&#10;例：部品は取り寄せ。来週の水曜に来場">${esc(D.memo)}</textarea>
  </div>
  ${D.err ? `<div class="errmsg" id="errmsg">⚠️ ${esc(D.err)}</div>` : ''}
  <button class="btn" id="save-btn" data-act="save">📝 登録する</button>
  <button class="btn secondary" data-act="leave">やめる</button>`;
}
/** 業者の担当者名・連絡先（v1.0.2 から。どちらも無ければ空） */
function contactHtml(req) {
  const p = String(req.person || '').trim(), c = String(req.contact || '').trim();
  if (!p && !c) return '';
  return `<div class="vcontact">${p ? `👤 担当：${esc(p)}` : ''}${p && c ? '　' : ''}${c ? `📞 ${esc(c)}` : ''}</div>`;
}
function ticketSum(t) {
  return `<div class="tksum"><b>${esc(t.req.vendor)}</b>　${deptIcon(t.dept)} ${esc(deptLabel(t.dept))}・${esc(kindLabel(t.req.kind))}${contactHtml(t.req)}<br>${esc(t.req.detail)}<br>${dueHtml(t)} ${entryHtml(t)}${t.req.photos && t.req.photos.length ? ` <span class="prio off">📷 写真 ${t.req.photos.length}枚</span>` : ''}</div>`;
}
function saveEntry() {
  const fail = (sec, msg) => { D.errSec = sec; D.err = msg; render(); const el = document.getElementById('sec-' + sec); if (el) el.scrollIntoView({ block: 'center' }); toast(msg); };
  const name = String(D.name || '').trim(); const p = deptOf(D.dept); const vendor = formVendor(); const k = kindOf(D.kind);
  const detail = String(D.detail || '').trim(); const memo = String(D.memo || '').trim();
  if (!name) return fail('name', '入力者の名前を書いてください');
  if (!p) return fail('dept', '部署をえらんでください');
  if (!vendor) return fail('vendor', state.shared.vendors.length && !D.vendorOtherOn ? '依頼業者をえらんでください' : '依頼業者の名前を書いてください');
  if (!k) return fail('kind', '依頼内容の種類（作業・修理・発注・見積もり依頼・その他）をえらんでください');
  if (!detail) return fail('kind', 'なにを頼んだかを書いてください');
  if (!D.dueNone && !D.due) return fail('due', '完了予定日をえらんでください（分からないときは「未定」）');
  if (!D.dueNone && !dateOK(D.due)) return fail('due', '完了予定日をえらび直してください');
  if (!ENTRY.some((x) => x.key === D.entry)) return fail('entry', '入場申請が必要か、不要かをえらんでください');
  if (D.photoBusy) return fail('photo', PHOTO_BUSY_MSG);
  const ev = { type: 'req', dept: p.key, vendor, kind: k.key, detail, name, entry: D.entry }; if (!D.dueNone) ev.due = D.due; if (memo) ev.memo = memo;
  const person = String(D.person || '').trim(), contact = String(D.contact || '').trim();
  if (person) ev.person = person.slice(0, C.MAX_NAME); if (contact) ev.contact = contact.slice(0, C.MAX_CONTACT);
  if (D.photos.length) ev.photos = D.photos.slice(0, MAX_PHOTOS);
  try { addEvents([ev]); }
  catch (e) { console.error(e); toast(SAVE_FAIL_MSG + '（' + e.message + '）', 6000); return; }
  queuePhotos(ev.photos); scheduleSync();
  rememberName(name); if (state.cfg.lastDept !== p.key) { state.cfg.lastDept = p.key; persistMeta(); }
  D = null; state.tab = 'home'; render(); window.scrollTo(0, 0);
  openSheet(`<h2>✅ 外注を登録しました</h2>
    ${ticketSum({ req: ev, dept: ev.dept, due: ev.due || '', status: 'open', entry: null })}
    ${ev.entry === 'need' ? '<p class="note" style="margin-top:10px">🪪 入場申請が必要です。業者に入場申請書を出してもらってください（事務所が確認すると「入場申請済み」になります）。</p>' : ''}
    <p class="note" style="margin-top:10px">「進捗」に出ます。状況が変わったら、外注をタップして「途中報告」を書いてください。終わったら「完了にする」を押します。</p>
    <button class="btn green" data-act="send">📤 いま送信する</button>
    <div class="signal">📶 電波が届いていれば自動で送られます</div>
    <button class="btn outline" data-act="start">✏️ 続けて登録する</button>
    <button class="btn secondary" data-act="close-sheet">閉じる</button>`);
}

// ---------- 外注のカード（進捗・履歴・くわしい内容で共通） ----------
const UNDO_TEXT = C.UNDO_TEXT;
function ticketHtml(t, unsent, actions = true) {
  const id = esc(t.id); const today = todayStr(); const over = isOverdue(t, today);
  const un = (e) => (unsent.has(e.id) ? ' <span class="tagb un">未送信</span>' : '');
  const memo = (e) => (e.memo ? `<div class="mm">📝 ${esc(e.memo)}</div>` : '');
  const step = (e) => {
    if (e.type === 'done') return `<div class="step done">✅ <b>${esc(e.name)}</b> が完了にした　<span class="dt">${dt(e.ts)}</span>${un(e)}${memo(e)}</div>`;
    if (e.type === 'entry') return `<div class="step entry">🪪 <b>${esc(e.name)}</b> が入場申請書を確認（申請済み）　<span class="dt">${dt(e.ts)}</span>${un(e)}${memo(e)}</div>`;
    const moved = e.due != null ? `<div class="mv">📅 完了予定日：${esc(dueShort(t.dueFrom[e.id]))} → <b>${esc(e.due === DUE_TBD ? '未定' : dueShort(e.due))}</b></div>` : '';
    return `<div class="step report">💬 <b>${esc(e.name)}</b> の途中報告　<span class="dt">${dt(e.ts)}</span>${un(e)}${e.memo ? `<div class="mm">${esc(e.memo)}</div>` : ''}${moved}${thumbsHtml(e.photos)}</div>`;
  };
  const line = (e) => (e.type === 'undo' ? `<div class="step note">↩ ${UNDO_TEXT[e.of] || '記録'}を取り消した　<span class="dt">${dt(e.ts)}</span>${un(e)}${memo(e)}</div>` : step(e));
  const steps = (t.undos.length ? C.orderEvents(t.steps.concat(t.undos)) : t.steps).map(line).join('');
  const cls = t.status === 'open' && over ? 'over' : t.status;
  return `<div class="tk ${cls}" data-tk="${id}" ${actions ? `data-act="ticket" data-id="${id}"` : ''}>
    <div class="top"><span class="mark ${cls}">${MARK[cls]}</span><span class="pl">${deptIcon(t.dept)} ${esc(deptLabel(t.dept))}</span><span class="kind">${esc(kindLabel(t.req.kind))}</span>${dueHtml(t)}${entryHtml(t)}</div>
    <div class="vendor">🏭 ${esc(t.req.vendor)}</div>
    ${contactHtml(t.req)}
    <div class="detail">${esc(t.req.detail)}</div>
    ${thumbsHtml(t.req.photos)}
    <div class="meta">入力者：${esc(t.req.name)}　<span class="dt">${dt(t.req.ts)} 登録</span>${un(t.req)}</div>
    ${t.req.memo ? `<div class="step note">📝 ${esc(t.req.memo)}</div>` : ''}
    ${steps}
    ${t.cancel ? `<div class="step cancel">🗑 この外注は取り消されました　<span class="dt">${dt(t.cancel.ts)}</span>${un(t.cancel)}${memo(t.cancel)}</div>` : ''}
    ${t.unknown ? '<div class="step newer">ℹ️ この外注には、新しい版のアプリで入力された記録があります。<b>アプリを更新</b>すると表示されます（右上の ⟳ を押すか、開き直してください）</div>' : ''}
    ${actions && t.status === 'open' ? `<div class="acts two"><button class="btn accept" data-act="report" data-id="${id}">💬 途中報告<small>予定日の変更も</small></button><button class="btn green" data-act="done" data-id="${id}">✅ 完了にする</button>${entryWaiting(t) ? `<button class="btn entry wide" data-act="entry" data-id="${id}">🪪 入場申請書を確認した<small>事務所が押します</small></button>` : ''}</div>` : ''}
  </div>`;
}
/** くわしい内容（外注をタップすると開く。途中報告・完了・取消はここから） */
function showTicket(id) {
  const t = derived().byId.get(id); if (!t) return; const i = esc(t.id);
  openSheet(`<h2>外注のくわしい内容</h2>
    ${ticketHtml(t, unsentIds(), false)}
    ${t.status === 'open' ? `<button class="btn accept" data-act="report" data-id="${i}">💬 途中報告を書く（完了予定日の変更も）</button><button class="btn green" data-act="done" data-id="${i}">✅ 完了にする</button>` : ''}
    ${entryWaiting(t) ? `<button class="btn entry" data-act="entry" data-id="${i}">🪪 入場申請書を確認した（事務所が押します）</button>` : ''}
    ${t.status === 'open' && t.entry ? `<button class="btn secondary" data-act="undo-entry" data-id="${i}">↩ 入場申請の確認を取り消す（未確認にもどす）</button>` : ''}
    ${t.status === 'done' ? `<button class="btn secondary" data-act="undo-done" data-id="${i}">↩ 完了を取り消す（進行中にもどす）</button>` : ''}
    ${t.status === 'open' ? `<button class="btn secondary red" data-act="cancel" data-id="${i}">🗑 この外注を取り消す（まちがえて登録したとき）</button>` : ''}
    <button class="btn secondary" data-act="close-sheet">閉じる</button>`);
}

// ---------- ボタンを押したときのシート（名前とメモ） ----------
const ACTS = {
  entry: { from: ['open'], title: '🪪 入場申請書を確認する', hint: '事務所で、この業者の入場申請書を受け取ったことを確認したら押します。押すと「入場申請済み」と出ます。', nameLabel: '確認した人の名前（事務所）',
    memoPh: '例：12/15 入場分の申請書を受け取った', btn: '🪪 入場申請書を確認した（申請済みにする）', cls: 'entry', ok: '入場申請済みにしました' },
  'undo-entry': { from: ['open'], title: '↩ 入場申請の確認を取り消す', noName: true, memoPh: '例：まちがえて押した', btn: '↩ 確認を取り消す（未確認にもどす）', cls: '', ok: '入場申請の確認を取り消しました' },
  report: { photos: true, from: ['open'], title: '💬 途中報告を書く', hint: '業者から聞いた状況を書きます。完了予定日が変わるときは、下で日にちを直してください。', nameLabel: '報告する人の名前', due: true,
    memoLabel: '途中報告', chips: ['品切れで納入が延期', '作業が予定より遅れている', '業者に確認した', '見積もりが届いた'], memoPh: '例：部品が品切れで、入荷は来週になるとのこと', btn: '💬 途中報告を登録する', cls: 'accept', ok: '途中報告を登録しました' },
  done: { from: ['open'], title: '✅ 完了にする', hint: '頼んだことがすべて終わったら押します。', nameLabel: '完了にする人の名前', memoPh: '例：納品された／修理が終わり動作を確認した', btn: '✅ 完了にする', cls: 'green', ok: '完了にしました' },
  cancel: { from: ['open'], title: '🗑 この外注を取り消す', noName: true, memoLabel: '取り消す理由', memoPh: '例：まちがえて登録した／頼むのをやめた', btn: '🗑 外注を取り消す', cls: 'danger', ok: '外注を取り消しました' },
  'undo-done': { from: ['done'], title: '↩ 完了を取り消す', noName: true, memoPh: '例：まちがえて押した／まだ終わっていなかった', btn: '↩ 完了を取り消す（進行中にもどす）', cls: '', ok: '完了を取り消しました（進行中にもどりました）' },
};
/** 状態が合っているか（同期で、ほかの人が先にボタンを押していることがある） */
function actTicket(kind, id) {
  const t = derived().byId.get(id); const a = ACTS[kind];
  if (!t || !a) return null;
  if (!a.from.includes(t.status)) { closeSheet(); rerenderKeep(); toast('この外注は、すでに「' + STATUS_LABEL[t.status] + '」になっています', 3500); return null; }
  if (kind === 'entry' && !entryWaiting(t)) { closeSheet(); rerenderKeep(); toast(t.entry ? 'この外注は、すでに入場申請済みです' : 'この外注は、入場申請が不要です', 3500); return null; }
  if (kind === 'undo-entry' && !t.entry) { closeSheet(); rerenderKeep(); toast('入場申請の確認は、すでに取り消されています', 3500); return null; }
  return t;
}
function openAct(kind, id) {
  if (!actTicket(kind, id)) return;
  closeSheet();
  S = { kind, id, name: state.cfg.lastName || '', memo: '', due: '', dueTbd: false, photos: [], err: '' };
  renderAct();
}
function renderAct() {
  const a = ACTS[S.kind]; const t = derived().byId.get(S.id); if (!t) { closeSheet(); return; }
  const keep = S; const body = $('#sheet .sheet-body'); const y = sheetOpen() ? body.scrollTop : 0;
  const opt = '<span class="opt">書かなくてもOK</span>';
  openSheet(`<h2>${a.title}</h2>
    ${a.hint ? `<p class="note" style="margin:-4px 0 10px">${a.hint}</p>` : ''}
    ${ticketSum(t)}
    ${a.noName ? '' : `<div class="sublabel">${a.nameLabel}</div>${nameInput('a-name', S.name)}`}
    <div class="sublabel">${a.memoLabel || 'メモ'}${a.due ? '' : opt}</div>
    ${a.chips ? `<div class="chips">${a.chips.map((c) => `<button class="chip" data-act="memo-chip" data-v="${esc(c)}">＋ ${esc(c)}</button>`).join('')}</div>` : ''}
    <textarea class="inp" id="a-memo" data-f="memo" rows="3" maxlength="300" placeholder="${esc(a.memoPh)}">${esc(S.memo)}</textarea>
    ${a.due ? `<div class="sublabel">完了予定日を変える<span class="opt">変わるときだけ</span></div>
      <div class="duebox"><div class="duenow">いまの完了予定日：<b>${esc(dueShort(t.due))}</b></div>
      <input type="date" class="inp" id="a-due" data-f="due" value="${esc(S.due)}">
      ${t.due ? `<button class="pick sub ${S.dueTbd ? 'sel' : ''}" id="a-due-tbd" data-act="act-due-tbd">予定日が分からなくなった（未定にする）</button>` : ''}</div>` : ''}
    ${a.photos ? `<div class="sublabel">写真<span class="opt">付けなくてもOK</span></div><div id="a-photo">${photoPickHtml(S)}</div>` : ''}
    ${S.err ? `<div class="errmsg" id="a-err" style="margin:10px 0 0">⚠️ ${esc(S.err)}</div>` : ''}
    <button class="btn ${a.cls}" id="act-btn" data-act="act-go">${a.btn}</button>
    <button class="btn secondary" data-act="close-sheet">やめる</button>`);
  S = keep; body.scrollTop = y;
}
function actGo() {
  if (!S) return;
  const kind = S.kind; const a = ACTS[kind]; const t = actTicket(kind, S.id); if (!t) return;
  const name = a.noName ? (state.cfg.lastName || '') : String(S.name || '').trim(); const memo = String(S.memo || '').trim();
  const err = (m) => { S.err = m; renderAct(); };
  if (!a.noName && !name) return err('名前を入力してください');
  if (S.photoBusy) return err(PHOTO_BUSY_MSG);
  const ev = (type, ref) => { const x = { type, ref }; if (name) x.name = name; if (memo) x.memo = memo; return x; };
  let list;
  if (kind === 'report') {
    const x = ev('report', t.id);
    if (S.dueTbd) { if (t.due) x.due = DUE_TBD; }
    else if (S.due) { if (!dateOK(S.due)) return err('完了予定日をえらび直してください'); if (S.due !== t.due) x.due = S.due; }
    if (!memo && x.due == null && !S.photos.length) return err('途中報告を書くか、完了予定日を変えるか、写真を付けてください');
    if (S.photos.length) { x.photos = S.photos.slice(0, MAX_PHOTOS); if (!memo && x.due == null) x.memo = '写真を追加'; }   // 古い版（v1.0.0）は、メモも予定日も無い報告を読めないため
    list = [x];
  } else if (kind === 'cancel') list = [ev('void', t.id)];
  else if (kind === 'undo-done') list = t.dones.map((x) => ev('void', x.id));
  else if (kind === 'undo-entry') list = t.entries.map((x) => ev('void', x.id));
  else list = [ev(kind, t.id)];
  try { addEvents(list); }
  catch (e) { console.error(e); return err(SAVE_FAIL_MSG); }
  if (!a.noName) rememberName(name);
  if (kind === 'report' && S.photos.length) { queuePhotos(S.photos); S.photos = []; scheduleSync(); }      // 記録に入ったので、閉じても写真は消さない
  closeSheet(); rerenderKeep(); toast(a.ok, 3000);
}

// ---------- タブ：進捗（部署ごとの件数と、予定日すぎ・進行中・完了の一覧） ----------
function boardHtml() {
  const { tickets } = derived(); const now = Date.now(); const today = todayStr(); const cnt = countsByDept(tickets, now, today); const unsent = unsentIds();
  const f = deptOf(state.boardDept) ? state.boardDept : ''; const from = now - DONE_DAYS * 86400e3; const SHOW_DONE = 20;
  const list = tickets.filter((t) => !f || deptKey(t) === f);
  const over = overdueList(list, today);
  // 進行中は完了予定日の早い順（未定は最後）。同じなら登録の新しい順
  const open = list.filter((t) => t.status === 'open' && !isOverdue(t, today)).sort((a, b) => cmpDue(a, b) || b.req.ts - a.req.ts);
  const done = list.filter((t) => t.status === 'done' && t.done.ts >= from).sort((a, b) => b.done.ts - a.done.ts);
  const c = (k, label, n) => `<span class="c ${n ? k : 'zero'}">${label}<b>${n}</b></span>`;
  const sec = (key, arr, sub, empty, more = '') => `<div class="card" id="sec-${key}">
    <h2><span class="mark ${key}">${MARK[key]}</span><span class="opt">${sub}</span><span class="opt">${arr.length}件</span></h2>
    ${arr.length ? arr.map((t) => ticketHtml(t, unsent)).join('') + more : `<p class="note">${empty}</p>`}</div>`;
  return `<div class="card">
    <h2>📊 部署ごとの外注${f ? `<span class="opt">${deptOf(f).label}だけ表示中</span>` : ''}</h2>
    <div class="pgrid">${DEPTS.map((p) => `<button class="pcell ${f === p.key ? 'sel' : ''}" data-act="board" data-dept="${p.key}"><span class="pn">${p.icon} ${p.label}</span>
      ${c('open', '進行中', cnt[p.key].open)}${c('over', '予定日すぎ', cnt[p.key].over)}${c('done', '完了', cnt[p.key].done)}</button>`).join('')}</div>
    ${f ? '<button class="pick sub" data-act="board" data-dept="">すべての部署を表示する</button>' : ''}
    <p class="note" style="margin-top:10px">部署を押すと、その部署の外注だけを表示します。「予定日すぎ」は進行中のうち完了予定日を過ぎた件数、「完了」は最近${DONE_DAYS}日に完了した件数です。<br>
    外注をタップすると、途中報告・完了予定日の変更・写真の追加・完了ができます。「🪪 入場申請 未確認」は、事務所が入場申請書を確認すると「入場申請済み」になります。<br>
    ${connected() ? '全部署の外注が自動で集まります（右上の ⟳ で今すぐ更新）。' : '※まだ共有されていないので、この端末で入力した分だけが表示されます。'}</p>
  </div>
  ${sec('over', over, '完了予定日を過ぎている', '完了予定日を過ぎたものはありません。')}
  ${sec('open', open, '完了予定日の早い順', '進行中のものはありません。')}
  ${sec('done', done.slice(0, SHOW_DONE), `最近${DONE_DAYS}日`, `最近${DONE_DAYS}日に完了したものはありません。`, done.length > SHOW_DONE ? `<p class="note" style="margin-top:10px">ほか ${done.length - SHOW_DONE}件 は「履歴」で見られます。</p>` : '')}`;
}

// ---------- タブ：履歴（全部の外注。取り消したものも残る。状態・部署・業者でしぼれる） ----------
function logHtml() {
  const { tickets } = derived(); const unsent = unsentIds();
  const all = tickets.slice().sort((a, b) => b.req.ts - a.req.ts || (a.id < b.id ? 1 : -1));
  if (!all.length) return `<div class="card"><h2>📋 外注の履歴</h2><p class="note">まだ外注の登録がありません。「登録」から入力してください。</p></div>`;
  const fs = C.STATUS_KEYS.includes(state.logStatus) ? state.logStatus : '';
  const fd = deptOf(state.logDept) ? state.logDept : '';
  const vendors = [...new Set(all.map((t) => t.req.vendor))].sort((a, b) => a.localeCompare(b, 'ja'));
  const fv = vendors.includes(state.logVendor) ? state.logVendor : '';
  const base = all.filter((t) => (!fd || deptKey(t) === fd) && (!fv || t.req.vendor === fv));
  const list = base.filter((t) => !fs || t.status === fs);
  const chip = (k, label) => `<button class="pick ${fs === k ? 'sel' : ''}" data-act="log-status" data-v="${k}">${label}（${k ? base.filter((t) => t.status === k).length : base.length}）</button>`;
  return `<div class="card"><h2>📋 外注の履歴<span class="opt">${connected() ? '全部署' : 'この端末の分'}・新しい順</span></h2>
    <div class="selrow">
      <select class="inp" id="log-dept" data-sel="logDept" aria-label="部署でしぼる"><option value="">すべての部署</option>${DEPTS.map((p) => `<option value="${p.key}" ${fd === p.key ? 'selected' : ''}>${p.label}</option>`).join('')}</select>
      <select class="inp" id="log-vendor" data-sel="logVendor" aria-label="業者でしぼる"><option value="">すべての業者</option>${vendors.map((v) => `<option value="${esc(v)}" ${fv === v ? 'selected' : ''}>${esc(v)}</option>`).join('')}</select>
    </div>
    <div class="filters">${chip('', 'すべて')}${C.STATUS_KEYS.map((k) => chip(k, STATUS_LABEL[k])).join('')}</div>
    ${list.length ? list.slice(0, state.logLimit).map((t) => ticketHtml(t, unsent)).join('') : '<p class="note">あてはまる外注はありません。</p>'}
    ${list.length > state.logLimit ? `<button class="btn secondary" data-act="more">続きを表示（残り ${list.length - state.logLimit}件）</button>` : ''}
  </div>`;
}

// ---------- タブ：設定 ----------
const redirectUri = () => (location.origin + location.pathname).replace(/index\.html$/, '');
function settingsHtml() {
  const dbx = state.cfg.dropbox; const on = connected(); const url = redirectUri(); const n = unsentCount(); const vs = state.shared.vendors;
  return `
    <div class="card">
      <h2>🔄 みんなで共有する</h2>
      <div class="kv">
        <div>状態</div><div><span class="dot ${on ? state.sync.status : 'off'}"></span> ${esc(syncLabel())}</div>
        <div>未送信</div><div>${n}件</div>
        <div>この端末ID</div><div class="mono small">${esc(deviceId)}</div>
      </div>
      <details ${on ? '' : 'open'} style="margin-top:8px"><summary>招待リンクを貼り付けて接続${on ? 'し直す' : 'する'}</summary>
        <p class="note">LINEで届いた外注管理アプリのメッセージ（またはリンク）をコピーして、ここに貼り付けてください。ホーム画面のアプリで「端末のみ（未共有）」と出るときに使います。</p>
        <div class="row" style="margin-top:6px"><input id="paste-link" class="inp grow" placeholder="ここに貼り付け" autocapitalize="off" autocomplete="off"><button class="btn sm" data-act="paste-go">接続</button></div>
      </details>
      <details style="margin-top:8px"><summary>他の人のスマホ・パソコンを設定する（招待リンク）</summary>
        <p class="note">この端末の接続設定を入れたリンクを作ります。LINEで送って開いてもらうと、同じ設定になります。<b>リンクを持っている人はこのアプリの記録を読み書きできる</b>ので、社内の該当者だけに送ってください。</p>
        <button class="btn sm" data-act="invite" ${on ? '' : 'disabled'} style="margin-top:6px">招待リンクを作る</button>
        ${on ? '<button class="btn sm secondary" data-act="disconnect" style="margin-top:6px">この端末の接続を切る</button>' : ''}
      </details>
    </div>

    <div class="card">
      <h2>🏭 業者の一覧<span class="opt">全員共通・50音順</span></h2>
      ${vs.length ? `<details><summary>${vs.length}社（押すと開きます）</summary><div class="vnames">${vendorGroups(vs).map((g) => `<div><b>${g.row === '他' ? 'そのほか' : g.row + '行'}</b>　${g.items.map((v) => esc(v.n)).join('／')}</div>`).join('')}</div></details>` : '<p class="note">（まだ届いていません）</p>'}
      <p class="note" style="margin-top:8px">一覧に無い業者は、登録のときに「その他」で名前を入力できます。一覧への追加・変更は管理者へ。</p>
      <div class="kv" style="margin-top:8px"><div>このスマホの名前</div><div>${state.cfg.lastName ? esc(state.cfg.lastName) + '<span class="muted">（前回使った名前。次も最初から入ります）</span>' : '<span class="muted">（まだありません）</span>'}</div></div>
    </div>

    <div class="card">
      <h2>📱 ホーム画面に入れる</h2>
      <p class="note">ホーム画面に入れると、次から1タップで開けます。パソコンでは、この画面をお気に入り（ブックマーク）に入れてください。</p>
      <div class="row wrap" style="margin-top:8px"><button class="btn sm secondary" data-act="copy-url">アプリのURLをコピー／共有</button>${state.installPrompt ? '<button class="btn sm green" data-act="install">この端末にインストール</button>' : ''}</div>
      <details style="margin-top:8px"><summary>ホーム画面への入れ方</summary>
        <b>iPhone（Safari）</b><ol class="steps"><li>画面下の「共有」ボタン（□に↑）をタップ</li><li>「ホーム画面に追加」をタップ</li><li>右上の「追加」</li></ol>
        <b>Android（Chrome）</b><ol class="steps"><li>右上の「⋮」をタップ</li><li>「ホーム画面に追加」または「アプリをインストール」</li></ol>
      </details>
    </div>

    <div class="card">
      <h2>📂 データ</h2>
      <div class="row wrap">
        <button class="btn sm secondary" data-act="csv">CSVで保存（${on ? '全部署' : 'この端末の分'}）</button>
        <button class="btn sm danger" data-act="wipe">この端末のデータを消す</button>
      </div>
      <p class="note" style="margin-top:8px">記録はこの端末のブラウザにも保存されています。ブラウザの「閲覧データの削除」をすると消えるので、その前に必ず送信してください。</p>
    </div>

    <div class="card small muted">
      外注管理アプリ v${APP_VERSION} ／ <button class="sbtn" data-act="check-update" style="padding:4px 10px;font-size:12px">更新を確認</button><br>
      ${on ? '共有中' + (dbx.basePath ? '：' + esc(dbx.basePath) : '') : '未共有：この端末の中だけに記録されています'}　<span class="mono">${esc(url)}</span>
    </div>`;
}
async function shareText(text, title) {
  try { if (navigator.share) { await navigator.share({ title, text }); return; } } catch (e) { if (e && e.name === 'AbortError') return; }
  try { await navigator.clipboard.writeText(text); toast('コピーしました。LINEなどに貼り付けて送ってください', 3500); }
  catch (e) { openSheet(`<h2>${esc(title)}</h2><textarea class="inp" rows="8" readonly>${esc(text)}</textarea><button class="btn secondary" data-act="close-sheet">閉じる</button>`); }
}
async function downloadFile(name, text, type) {
  try { const f = new File([text], name, { type }); if (IS_IOS && navigator.canShare && navigator.canShare({ files: [f] })) { await navigator.share({ files: [f], title: name }); return; } }
  catch (e) { if (e && e.name === 'AbortError') return; }
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([text], { type })); a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}

// ---------- 画面切替 ----------
const VIEWS = { home: homeHtml, board: boardHtml, log: logHtml, settings: settingsHtml };
function render() {
  viewStale = false;
  if (state.tab === 'form' && !D) state.tab = 'home';
  const isForm = state.tab === 'form';
  document.body.classList.toggle('form', isForm);
  $('#back-btn').classList.toggle('hidden', !isForm);
  $('#tabs').classList.toggle('hidden', isForm);
  $('.logo').classList.toggle('hidden', isForm);
  $('#title').textContent = isForm ? '外注の登録' : '外注管理アプリ';
  document.querySelectorAll('#tabs button').forEach((b) => b.classList.toggle('active', b.dataset.tab === state.tab));
  view.innerHTML = isForm ? formHtml() : VIEWS[state.tab]();
  hydratePhotos(view);
  updateHeader();
}
/** 同期で内容が変わったときの描き直し。入力中（フォーム・設定・シート表示中）は邪魔せず、スクロール位置も保つ */
function refreshView() {
  const a = document.activeElement;
  const typing = a && view.contains(a) && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName);
  if (state.tab === 'form' || state.tab === 'settings' || sheetOpen() || typing) { viewStale = true; updateHeader(); return; }
  rerenderKeep();
}
document.querySelectorAll('#tabs button').forEach((b) => b.addEventListener('click', () => { state.tab = b.dataset.tab; state.logLimit = 50; render(); window.scrollTo(0, 0); }));
$('#back-btn').addEventListener('click', leaveForm);

// ---------- 操作の受け口（data-act） ----------
const formSet = (o) => { Object.assign(D, o, { err: '', errSec: '' }); rerenderKeep(); };
const ACT = {
  start: () => { closeSheet(); startEntry(); },
  send: () => sendNow(),
  'close-sheet': () => closeSheet(),
  'goto-settings': () => { closeSheet(); state.tab = 'settings'; render(); window.scrollTo(0, 0); },
  'goto-board': () => { state.tab = 'board'; state.boardDept = ''; render(); window.scrollTo(0, 0); },
  leave: () => leaveForm(),
  save: () => saveEntry(),
  dept: (d) => formSet({ dept: d.v }),
  kind: (d) => formSet({ kind: d.v }),
  vendor: (d) => formSet({ vendor: d.v, vendorOtherOn: false }),
  'vendor-clear': () => formSet({ vendor: '' }),
  'vendor-other': () => { formSet({ vendorOtherOn: !D.vendorOtherOn, vendor: '' }); const el = document.getElementById('f-vendor'); if (el) el.focus(); },
  'due-plus': (d) => { const x = new Date(); x.setDate(x.getDate() + (+d.v || 0)); formSet({ due: ymd(x), dueNone: false }); },
  'due-none': () => formSet({ dueNone: !D.dueNone, due: '' }),
  'entry-pick': (d) => formSet({ entry: d.v }),
  entry: (d) => openAct('entry', d.id),
  'undo-entry': (d) => openAct('undo-entry', d.id),
  photo: (d) => showPhoto(d.id),
  'viewer-close': () => { const v = document.getElementById('viewer'); if (v) v.classList.add('hidden'); },
  'photo-del': (d, el) => { const st = el.closest('#sheet') ? S : D; if (!st) return; st.photos = st.photos.filter((x) => x !== d.id); photoDel(d.id); if (st === D) rerenderKeep(); else renderAct(); },
  'act-due-tbd': () => { if (!S) return; S.dueTbd = !S.dueTbd; S.due = ''; S.err = ''; renderAct(); },
  ticket: (d) => showTicket(d.id),
  report: (d) => openAct('report', d.id),
  done: (d) => openAct('done', d.id),
  cancel: (d) => openAct('cancel', d.id),
  'undo-done': (d) => openAct('undo-done', d.id),
  'memo-chip': (d) => { if (!S) return; const cur = String(S.memo || '').trim(); if (!cur.includes(d.v)) S.memo = cur ? cur + '。' + d.v : d.v; S.err = ''; renderAct(); },
  'act-go': () => actGo(),
  board: (d) => { state.boardDept = state.boardDept === d.dept ? '' : d.dept; rerenderKeep(); },
  'log-status': (d) => { state.logStatus = d.v; state.logLimit = 50; rerenderKeep(); },
  more: () => { state.logLimit += 100; rerenderKeep(); },
  'paste-go': () => {
    const m = $('#paste-link').value.match(new RegExp(HASH_KEY + '=([A-Za-z0-9_-]{20,})'));
    if (!m) { toast('招待リンクが見つかりません。LINEのメッセージをコピーして貼り付けてください', 4000); return; }
    let r; try { r = applySetup(m[1], true); } catch (e) { toast('招待リンクの読み込みに失敗：' + e.message, 5000); return; }
    if (r === 'same') { toast('すでに同じ設定で接続されています'); return; }
    if (r !== 'applied') return;
    toast('接続しました。同期します'); setupBanners(); startPolling();
    syncNow(true, true).then(() => { if (state.tab === 'settings') render(); });
  },
  invite: () => {
    const link = redirectUri() + '?openExternalBrowser=1' + setupHash(false);
    shareText(`外注管理アプリの招待リンクです。タップして開き、「ホーム画面に追加」してください。\n${link}`, '外注管理アプリ 招待リンク');
  },
  disconnect: () => {
    const n = unsentCount();
    if (!confirm('この端末の接続を切りますか？（記録は端末に残ります）' + (n ? `\n※ 未送信が ${n}件 あります。切ると共有されません。` : ''))) return;
    Object.assign(state.cfg.dropbox, { refreshToken: '', accessToken: '', expiresAt: 0 }); state.revs = {}; persistMeta(); setSync('off'); setupBanners(); startPolling(); render();
  },
  'copy-url': () => shareText(`外注管理アプリ\n${redirectUri()}?openExternalBrowser=1\n開いたら「ホーム画面に追加」してください。`, '外注管理アプリ'),
  install: async () => { if (!state.installPrompt) return; state.installPrompt.prompt(); await state.installPrompt.userChoice; state.installPrompt = null; render(); },
  csv: () => {
    if (!state.events.some((e) => e.type === 'req')) { toast('記録がありません'); return; }
    downloadFile(`外注管理_記録_${todayStr()}.csv`, buildCsv(state.events), 'text/csv'); toast('CSVを保存しました');
  },
  wipe: () => {
    const n = unsentCount();
    if (!confirm('この端末のデータ（記録・設定）を全て消します。送信済みの記録は共有先に残ります。よろしいですか？' + (n ? `\n※ 未送信が ${n}件 あります。消すと共有されません。先に送信してください。` : ''))) return;
    for (const k of Object.values(LS)) localStorage.removeItem(k);
    try { indexedDB.deleteDatabase('gc_photos'); } catch (e) { }
    location.replace(redirectUri());
  },
  'check-update': async () => {
    const reg = navigator.serviceWorker && await navigator.serviceWorker.getRegistration();
    if (reg) { await reg.update(); toast(state.swWaiting ? '新しい版があります。上の「更新」を押してください' : '最新版です'); } else toast('オフライン対応は https で開いたときに有効になります');
  },
};
document.addEventListener('click', (ev) => {
  const el = ev.target.closest('[data-act]'); if (!el || el.disabled) return;
  const fn = ACT[el.dataset.act]; if (fn) fn(el.dataset, el, ev);
});
/** 入力欄（data-f）。開いているシート（S）か登録フォーム（D）のどちらかに入れる。描き直さない（入力中のカーソルを保つ） */
function onField(ev) {
  const el = ev.target; const f = el && el.dataset && el.dataset.f; if (!f) return;
  const st = el.closest('#sheet') ? S : D; if (!st) return;
  if (['name', 'vendorOther', 'person', 'contact', 'detail', 'memo', 'due'].includes(f)) st[f] = el.value;
  if (f === 'due' && el.value) {                // 日にちを入れたら「未定」は外す
    st.dueNone = false; st.dueTbd = false;
    for (const id of ['f-due-none', 'a-due-tbd']) { const b = document.getElementById(id); if (b) b.classList.remove('sel'); }
  }
  st.err = ''; if (st === D) D.errSec = '';
}
document.addEventListener('input', onField); document.addEventListener('change', onField);
/** 写真をえらんだとき（撮影・保存した写真）。小さくして端末に置き、入力中の下書きに足す */
document.addEventListener('change', async (ev) => {
  const inp = ev.target; if (!inp || !inp.dataset || !inp.dataset.photoIn || !inp.files || !inp.files.length) return;
  const inSheet = !!inp.closest('#sheet'); const st = inSheet ? S : D; if (!st) return;
  const files = [...inp.files].slice(0, Math.max(0, MAX_PHOTOS - st.photos.length - (st.photoBusy || 0))); const over = inp.files.length > files.length; inp.value = '';
  let bad = 0;
  const redraw = () => { if (st === D) rerenderKeep(); else if (st === S) renderAct(); };
  st.photoBusy = (st.photoBusy || 0) + files.length; if (files.length) redraw();      // 準備が終わるまで「登録する」を止める
  for (const f of files) {
    try { const blob = await shrinkPhoto(f); const id = 'p' + uid(); await photoPut(id, blob, false); if ((inSheet ? S : D) !== st) { photoDel(id); return; } st.photos.push(id); }
    catch (e) { console.warn('写真を付けられませんでした', e); bad++; }
    finally { st.photoBusy--; }
  }
  if (!st.photoBusy) { st.err = ''; if (st.errSec === 'photo') st.errSec = ''; }
  redraw();
  if (bad) toast(`写真 ${bad}枚 を付けられませんでした（写真のファイルか確かめてください）`, 4000);
  else if (over) toast(`写真は${MAX_PHOTOS}枚までです`, 3000);
});
/** 履歴のしぼりこみ（部署・業者） */
document.addEventListener('change', (ev) => { const k = ev.target && ev.target.dataset && ev.target.dataset.sel; if (k) { state[k] = ev.target.value; state.logLimit = 50; rerenderKeep(); } });

// ---------- 同期の表示 ----------
function syncLabel() {
  const s = state.sync;
  if (!connected()) return '端末のみ（未共有）';
  return { ok: '同期済み ' + (s.last ? fmtTime(s.last) : ''), busy: '同期中…', pending: '未送信あり', err: 'エラー: ' + s.msg, off: eventsPending() ? 'オフライン（未送信あり）' : 'オフライン' }[s.status] || s.status;
}
function setSync(status, msg = '') { state.sync.status = status; state.sync.msg = msg; if (status === 'ok') state.sync.last = Date.now(); updateHeader(); }
function setBadge(tabName, n, cls) {
  const tb = document.querySelector(`#tabs button[data-tab="${tabName}"]`); let badge = tb.querySelector('.badge');
  if (n) { if (!badge) { badge = document.createElement('span'); badge.className = 'badge' + (cls ? ' ' + cls : ''); tb.appendChild(badge); } badge.textContent = n; } else if (badge) badge.remove();
}
function updateHeader() {
  $('#sync-label').textContent = syncLabel();
  $('#sync-dot').className = 'dot ' + (connected() ? state.sync.status : 'off');
  $('#sync-btn').classList.toggle('spin', state.sync.busy);
  const n = unsentCount();
  setBadge('home', n, 'un');                    // 未送信の件数
  setBadge('board', overdueCount());            // 完了予定日を過ぎた外注の件数
  // ホームの「未送信 n件」は入力の邪魔にならないので、その場で数字だけ直す
  const un = $('#unsent-n'); if (un && state.tab === 'home') { un.textContent = n; const btn = $('#send-btn'); if (btn) btn.disabled = !(n || state.photoq.length); const pn = $('#photo-n'); if (pn && !state.photoq.length) pn.remove(); const card = un.closest('.send-card'); if (card) card.classList.toggle('has', !!n); }
}
/** アプリの新しい版が出ていないかを確かめる（出ていれば画面上に「更新」が出る） */
const checkAppUpdate = () => { try { if (navigator.serviceWorker) navigator.serviceWorker.getRegistration().then((r) => r && r.update()).catch(() => { }); } catch (e) { } };
$('#sync-btn').onclick = () => { if (!connected()) { if (state.tab === 'form') return; state.tab = 'settings'; render(); toast('招待リンクで接続すると全員で共有できます'); } else { syncNow(true); checkAppUpdate(); } };

// ---------- バナー（LINE内ブラウザ／インストール／更新） ----------
function showBanner(html, cls = '') { const b = $('#banner'); b.className = 'banner ' + cls; b.innerHTML = html; }
function hideBanner() { $('#banner').className = 'banner hidden'; }
function setupBanners() {
  const dismissed = load(LS.dismiss, 0);
  if (state.swWaiting) {
    showBanner(`<span>新しいバージョンがあります（入力中の内容は先に記録してください）</span><button id="b-upd">更新</button>`, 'info');
    $('#b-upd').onclick = () => {
      if ((state.tab === 'form' || sheetOpen()) && !confirm('入力画面が開いています。記録していない内容は消えますが、更新しますか？')) return;
      state.updateRequested = true; state.swWaiting.postMessage('SKIP_WAITING');
    };
    return;
  }
  if (!connected()) {
    showBanner(`<span><b>まだ共有されていません。</b>LINEで届いた招待リンクを開くか、設定に貼り付けてください</span><button id="b-setup">設定を開く</button>`);
    $('#b-setup').onclick = () => { if (state.tab === 'form') { leaveForm(); if (state.tab === 'form') return; } state.tab = 'settings'; render(); window.scrollTo(0, 0); };
    return;
  }
  if (IS_STANDALONE || Date.now() - dismissed < 7 * 86400e3) { hideBanner(); return; }
  const dismiss = `<button class="x" id="b-x" aria-label="閉じる">×</button>`;
  if (IS_LINE) {
    const href = redirectUri() + '?openExternalBrowser=1' + setupHash(true);     // 接続設定ごと通常のブラウザへ渡す
    showBanner(`<span>LINEの中では「ホーム画面に追加」ができません。<b>通常のブラウザで開いて</b>ください。</span><a href="${esc(href)}" target="_blank" rel="noopener"><button>ブラウザで開く</button></a>`);
  } else if (state.installPrompt) {
    showBanner(`<span>アプリとしてホーム画面に入れると次から1タップで開けます</span><button id="b-inst">インストール</button>${dismiss}`, 'info');
    $('#b-inst').onclick = async () => { state.installPrompt.prompt(); await state.installPrompt.userChoice; state.installPrompt = null; hideBanner(); };
  } else if (IS_IOS) {
    showBanner(`<span>Safariの <b>共有</b>（□↑）→「<b>ホーム画面に追加</b>」でアプリとして使えます</span>${dismiss}`, 'info');
  } else { hideBanner(); return; }
  const x = $('#b-x'); if (x) x.onclick = () => { save(LS.dismiss, Date.now()); hideBanner(); };
}
window.addEventListener('beforeinstallprompt', (e) => { e.preventDefault(); state.installPrompt = e; setupBanners(); });

// ---------- Dropbox（アプリ専用フォルダの中だけを読み書きする鍵。招待リンクで受け取る） ----------
class NetError extends Error { }
class DbxError extends Error { constructor(status, body) { let m = body; try { const j = JSON.parse(body); m = j.error_summary || (j.error && j.error['.tag']) || body; } catch (e) { } super(`${status} ${m}`); this.status = status; this.body = body; } }
async function tfetch(url, opt, ms = 30000) {
  const ac = typeof AbortController !== 'undefined' ? new AbortController() : null; const tm = ac ? setTimeout(() => ac.abort(), ms) : null;
  try { return await fetch(url, ac ? Object.assign({}, opt, { signal: ac.signal }) : opt); }
  catch (e) { throw new NetError(e && e.name === 'AbortError' ? '時間内に応答がありませんでした' : 'インターネットにつながりません'); }
  finally { if (tm) clearTimeout(tm); }
}
async function ensureToken() {
  const d = state.cfg.dropbox;
  if (!d.refreshToken) throw new Error('未接続');
  if (d.accessToken && Date.now() < d.expiresAt) return d.accessToken;
  const r = await tfetch('https://api.dropboxapi.com/oauth2/token', { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: new URLSearchParams({ grant_type: 'refresh_token', refresh_token: d.refreshToken, client_id: d.appKey }) });
  let j = {}; try { j = await r.json(); } catch (e) { }
  if (!r.ok) {
    if (j.error === 'invalid_grant') {         // 招待リンクが無効にされた：同じリンクを取り込み直さないよう覚えておき、未接続に戻す
      state.cfg.revoked = fingerprint(d.refreshToken); d.refreshToken = ''; d.accessToken = ''; persistMeta(); setupBanners();
      throw new Error('接続が無効になりました。新しい招待リンクをもらってください');
    }
    throw new Error(j.error_description || j.error || '認証の更新に失敗（' + r.status + '）');
  }
  d.accessToken = j.access_token; d.expiresAt = Date.now() + (j.expires_in - 60) * 1000; persistMeta();
  return d.accessToken;
}
// 通信は差し替え可能にしておく（テスト用）
const net = {
  async rpc(path, arg) {
    const token = await ensureToken();
    const r = await tfetch('https://api.dropboxapi.com/2/' + path, { method: 'POST', headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' }, body: JSON.stringify(arg) });
    if (!r.ok) throw new DbxError(r.status, await r.text());
    return r.json();
  },
  async download(path) {
    const token = await ensureToken();
    const r = await tfetch('https://content.dropboxapi.com/2/files/download', { method: 'POST', headers: { Authorization: 'Bearer ' + token, 'Dropbox-API-Arg': apiArg({ path }) } });
    if (r.status === 409) { const t = await r.text(); if (t.includes('not_found')) return null; throw new DbxError(409, t); }
    if (!r.ok) throw new DbxError(r.status, await r.text());
    const meta = JSON.parse(r.headers.get('dropbox-api-result') || '{}');
    return { text: await r.text(), rev: meta.rev };
  },
  /** 写真などのファイルをそのまま取る。無ければ null */
  async downloadBlob(path) {
    const token = await ensureToken();
    const r = await tfetch('https://content.dropboxapi.com/2/files/download', { method: 'POST', headers: { Authorization: 'Bearer ' + token, 'Dropbox-API-Arg': apiArg({ path }) } }, 60000);
    if (r.status === 409) { const t = await r.text(); if (t.includes('not_found')) return null; throw new DbxError(409, t); }
    if (!r.ok) throw new DbxError(r.status, await r.text());
    return new Blob([await r.arrayBuffer()], { type: 'image/jpeg' });
  },
  async upload(path, text) {
    const token = await ensureToken();
    const r = await tfetch('https://content.dropboxapi.com/2/files/upload', { method: 'POST', headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/octet-stream', 'Dropbox-API-Arg': apiArg({ path, mode: 'overwrite', autorename: false, mute: true }) }, body: text instanceof Blob ? text : new Blob([text]) });
    if (!r.ok) throw new DbxError(r.status, await r.text());
    return r.json();
  },
};
async function dbxList(path) {
  try {
    let r = await net.rpc('files/list_folder', { path, recursive: false });
    let entries = r.entries;
    while (r.has_more) { r = await net.rpc('files/list_folder/continue', { cursor: r.cursor }); entries = entries.concat(r.entries); }
    return entries.filter((e) => e['.tag'] === 'file');
  } catch (e) { if (e.status === 409 && /not_found/.test(e.body)) return []; throw e; }
}

// ---------- 同期 ----------
let syncTimer, pollTimer;
function scheduleSync() { if (!connected()) return; clearTimeout(syncTimer); syncTimer = setTimeout(() => syncNow(false), 1200); }

/**
 * 同期の本体。戻り値 true = 取込・送信とも完了（エラーなし）。
 * 「同期済み」は「読込・検証・端末保存・必要な送信が全て完了し、未送信がない」ときだけ。
 */
async function syncNow(manual, quiet) {
  if (!connected() || state.sync.busy) return false;
  if (navigator.onLine === false) { setSync('off'); return false; }
  const firstSync = !state.sync.last;             // 開いた直後の取り込みでは「新しい外注が登録されました」を出さない
  state.sync.busy = true; setSync('busy');
  const errors = []; let got = 0, newReq = 0, sharedChanged = false, sentNow = false, purged = 0;
  try {
    const base = basePath();
    reloadEventsFromStorage();
    // 0) 共有設定（業者の一覧・消した記録）。読むだけ。更新はパソコンのツールから。消した記録は、取り込み・送信の前に除く
    const sharedPath = (base + SHARED_FILE).toLowerCase();
    const meta = (await dbxList(base)).find((f) => f.path_lower === sharedPath);
    if (meta && state.revs[sharedPath] !== meta.rev) {
      try {
        const dl = await net.download(sharedPath);
        if (dl) {
          const v = validateShared(JSON.parse(dl.text));
          writeLS(LS.shared, v);                       // 同じ内容でも保存し直す（古い版が保存した形を新しい形にする）
          if (JSON.stringify(v) !== JSON.stringify(state.shared)) { state.shared = v; sharedChanged = true; }
          state.revs[sharedPath] = dl.rev;
        }
      } catch (e) { if (e instanceof NetError) throw e; errors.push(`shared.json: ${e.message}`); }
    }
    if (sharedChanged) purged = applyPurge();
    // 1) 他端末の記録を取り込む（変更のあったファイルだけ。全件検証して通ったものだけ反映し、rev は保存成功後に進める）
    const files = (await dbxList(base + DIR)).filter((f) => /\.json$/i.test(f.name));
    for (const f of files) {
      if (state.revs[f.path_lower] === f.rev) continue;
      try {
        const dl = await net.download(f.path_lower); if (!dl) continue;
        const arr = purgeEvents(validateEvents(JSON.parse(dl.text)), state.shared.purged).events;      // 消した記録は取り込まない
        const before = state.events.length;
        const m = mergeEvents(state.events, arr);
        if (m.added) {                                                    // 保存できてから反映
          validateEvents(m.events); writeLS(LS.events, m.events); state.events = m.events; got += m.added;
          const fresh = m.events.slice(before).filter((e) => e.type === 'req' && e.dev !== deviceId);
          newReq += fresh.length;
        }
        const nextRevs = Object.assign({}, state.revs, { [f.path_lower]: dl.rev }); writeLS(LS.revs, nextRevs); state.revs = nextRevs;
      } catch (e) { if (e instanceof NetError) throw e; errors.push(`${f.name}: ${e.message}`); }
    }
    // 1.5) まだ送っていない写真を送る（記録より先。ほかの端末が記録を読んだとき、写真がもうあるように）
    if (state.photoq.length) await uploadPhotos();
    // 2) この端末の記録を書く（自分のファイルだけ）。送った内容の指紋とIDを記録し、送信中に増えた分は未送信として残す
    const myPath = `${base}${DIR}/${deviceId}.json`;
    const remoteMine = files.find((f) => f.path_lower === myPath.toLowerCase());
    const own = ownEvents();
    // 端末の記録が壊れていたときは、Dropbox にある自分の記録を読み直せるまで上書きしない
    if (state.cfg.reread && (!remoteMine || state.revs[remoteMine.path_lower] === remoteMine.rev)) state.cfg.reread = false;
    if (!state.cfg.reread && (own.length || (state.sent.ids || []).length) && (eventsPending() || !remoteMine)) {
      const text = JSON.stringify(own);
      const up = await net.upload(myPath, text);
      state.revs[myPath.toLowerCase()] = up.rev; state.sent = { fp: fingerprint(text), ids: own.map((e) => e.id), base }; sentNow = true;
    }
    persistMeta();
    if (errors.length) { setSync('err', errors[0] + (errors.length > 1 ? ` 他${errors.length - 1}件` : '')); checkAppUpdate(); }   // 新しい版の記録かもしれないので、更新が出ていないか確かめる
    else if (eventsPending() || state.photoq.length) { setSync('pending'); scheduleSync(); }
    else setSync('ok');
    if (manual && !quiet) toast(errors.length ? '一部のファイルを取り込めませんでした：' + errors[0] : (got ? `他の端末の記録 ${got}件 を取り込みました` : (state.sync.status === 'pending' ? '送信待ちがあります。もう一度同期します' : '最新の状態です')), errors.length ? 6000 : 2400);
    else if (!manual && newReq && !firstSync) toast(`📝 新しい外注が ${newReq}件 登録されました`, 4000);
    if (purged && !(manual && !quiet)) toast(`🗑 消された記録（練習など）${purged}件 を、この端末からも消しました`, 4000);
    if (got || sharedChanged || sentNow) refreshView();        // 変化があったとき・送り終えて「未送信」の札を外すときだけ描き直す（入力中は邪魔しない）
    if (firstSync) showOverdueAlert();              // 開いた直後に届いた分もふくめて、予定日すぎを知らせる（1日1回）
    if (got && derived().tickets.some((t) => t.unknown)) checkAppUpdate();      // 新しい版の記録が届いた：アプリの更新が出ていないか確かめる
    return errors.length === 0 && state.sync.status === 'ok';
  } catch (e) {
    console.warn('同期できませんでした', e);
    if (e instanceof NetError) setSync('off', e.message); else setSync('err', e.message);
    if (manual && !quiet) toast((e instanceof NetError ? '' : '同期エラー：') + e.message, 6000);
    return false;
  } finally { state.sync.busy = false; updateHeader(); }
}
function startPolling() {
  clearInterval(pollTimer);
  if (!connected()) return;
  pollTimer = setInterval(() => { if (document.visibilityState === 'visible') syncNow(false); }, Math.max(10, state.cfg.pollSec) * 1000);
}
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') { syncNow(false); if (navigator.serviceWorker) navigator.serviceWorker.getRegistration().then((r) => r && r.update()).catch(() => { }); } });
window.addEventListener('online', () => syncNow(false));
window.addEventListener('offline', () => { if (connected()) setSync('off'); });

/** 「送信する」ボタン：結果をはっきり画面に出す */
const waitIdle = async () => { for (let i = 0; i < 400 && state.sync.busy; i++) await new Promise((r) => setTimeout(r, 100)); };
let sending = false;
async function sendNow() {
  if (sending) return;
  const stay = '記録はこの端末に残っています。';
  const fail = (msg, extra = '') => openSheet(`<h2>📤 送信</h2><div class="errmsg">⚠️ まだ送信できていません</div><p>${msg}</p>${extra}<button class="btn secondary" data-act="close-sheet">閉じる（あとで送信）</button>`);
  if (!connected()) { fail('この端末は、まだ共有の設定がされていません。LINEで届いた<b>招待リンク</b>を開くか、設定に貼り付けてください。' + stay, '<button class="btn" data-act="goto-settings">設定を開く</button>'); return; }
  sending = true; sheetLocked = true;
  try {
    openSheet(`<h2>📤 送信</h2><p>送信しています…</p>`);
    await waitIdle();
    const before = unsentCount();
    await syncNow(true, true);
    const n = unsentCount(); const s = state.sync;
    const retry = '<button class="btn green" data-act="send">📤 もう一度送信する</button>';
    if (n === 0 && !state.photoq.length && s.status !== 'off') {
      openSheet(`<h2>📤 送信</h2><p style="font-size:18px;">✅ <b>送信しました${before ? `（${before}件）` : ''}</b></p><p>全部署の端末に届きます。</p>${s.status === 'err' ? `<p class="note">※ 他の端末の記録の取り込みでエラーがありました：${esc(s.msg)}</p>` : ''}<button class="btn secondary" data-act="close-sheet">閉じる</button>`);
    } else if (!connected()) fail(esc(s.msg || '接続が無効になりました。新しい招待リンクをもらってください') + '。' + stay);
    else if (s.status === 'off') fail('電波が届いていないため、送信できませんでした。<b>電波の届くところ</b>で、もう一度「送信」を押してください。' + stay, retry);
    else fail('送信できませんでした（' + esc(s.msg || '原因不明') + '）。少し待って、もう一度「送信」を押してください。' + stay, retry);
    if (state.tab !== 'form') { viewStale = false; const y = window.scrollY; view.innerHTML = VIEWS[state.tab](); window.scrollTo(0, y); updateHeader(); }
  } finally { sending = false; sheetLocked = false; }
}

// ---------- 招待リンク（#gaichu=...） ----------
/** 接続設定の中身。personal=true は「同じ人の別の保存領域」へ渡す用（前回の名前も入れる） */
function setupPayload(personal) {
  const d = state.cfg.dropbox;
  const p = { v: 1, app: HASH_KEY, appKey: d.appKey, basePath: d.basePath || '', refreshToken: d.refreshToken, pollSec: state.cfg.pollSec };
  if (personal) p.me = state.cfg.lastName || '';
  return p;
}
const setupHash = (personal) => (connected() ? '#' + HASH_KEY + '=' + b64url(new TextEncoder().encode(JSON.stringify(setupPayload(personal)))) : '');

/** 招待リンクの中身を取り込む。戻り値 'applied'（取り込んだ）/ 'same'（すでに同じ設定）/ 'skipped'（上書きを断った）。不正なら例外 */
function applySetup(encoded, manual) {
  let p; try { p = JSON.parse(new TextDecoder().decode(unb64url(encoded))); } catch (e) { throw new Error('リンクが途中で切れているか、内容が不正です'); }
  if (!p || p.app !== HASH_KEY) throw new Error('外注管理アプリの招待リンクではありません');
  if (typeof p.appKey !== 'string' || typeof p.refreshToken !== 'string' || !p.appKey || !p.refreshToken) throw new Error('リンクの内容が不正です');
  const d = state.cfg.dropbox;
  const base = typeof p.basePath === 'string' && (p.basePath === '' || p.basePath.startsWith('/')) ? p.basePath.replace(/\/+$/, '') : '';
  if (d.refreshToken === p.refreshToken && d.appKey === p.appKey && basePath() === base) return 'same';
  // 無効になったリンクを起動URLから自動で取り込み直さない（手で貼り付けた場合は試せる）
  if (!manual && state.cfg.revoked && state.cfg.revoked === fingerprint(p.refreshToken)) throw new Error('この招待リンクは無効になっています。新しいリンクをもらってください');
  if (d.refreshToken && !confirm('すでに接続があります。招待リンクの設定で上書きしますか？')) return 'skipped';
  Object.assign(d, { appKey: p.appKey, basePath: base, refreshToken: p.refreshToken, accessToken: '', expiresAt: 0 });
  if (Number.isInteger(p.pollSec) && p.pollSec >= 10) state.cfg.pollSec = p.pollSec;
  if (typeof p.me === 'string' && p.me && p.me.length <= 50 && !state.cfg.lastName) state.cfg.lastName = p.me;
  state.cfg.revoked = ''; state.revs = {}; persistMeta();
  return 'applied';
}
function handleSetupLink() {
  const m = location.hash.match(new RegExp('^#' + HASH_KEY + '=([A-Za-z0-9_-]+)')); if (!m) return;
  // iPhone のホーム画面アプリは、起動URLに接続設定が付いたまま毎回開く。接続済みなら何もしない
  if (IS_IOS && IS_STANDALONE && connected()) { history.replaceState(null, '', redirectUri()); return; }
  try { if (applySetup(m[1]) === 'applied') toast('共有の設定を取り込みました', 3500); }
  catch (e) { toast('招待リンクの読み込みに失敗：' + e.message, 5000); }
  history.replaceState(null, '', redirectUri());
}
/**
 * iPhone/iPad の Safari では、接続設定を URL（#gaichu=…）に残しておく。
 * 「ホーム画面に追加」で作られるアプリは Safari と保存領域が別なので、起動URLから設定を引き継がせるため。
 * manifest があると起動URLが固定されるので、接続済みのときは外す（＝今のURLがホーム画面に登録される）。
 */
function syncAddressBar() {
  if (!IS_IOS || IS_STANDALONE) return;
  const hash = setupHash(true);
  const want = redirectUri() + hash;
  if (location.href !== want) history.replaceState(null, '', want);
  const link = document.querySelector('link[rel="manifest"]');
  if (hash && link) link.remove();
}

// サービスワーカー（オフライン対応＋更新は「更新」ボタンを押したときだけ）
async function initSW() {
  if (!('serviceWorker' in navigator) || location.protocol === 'file:') return;
  try {
    const hadController = !!navigator.serviceWorker.controller;      // 以前の版がこの画面を制御していたか（初回インストールと更新を区別する）
    const reg = await navigator.serviceWorker.register('sw.js');
    const track = (w) => { if (!w) return; w.addEventListener('statechange', () => { if (w.state === 'installed' && navigator.serviceWorker.controller) { state.swWaiting = w; setupBanners(); } }); };
    if (reg.waiting && navigator.serviceWorker.controller) { state.swWaiting = reg.waiting; setupBanners(); }
    track(reg.installing); reg.addEventListener('updatefound', () => track(reg.installing));
    let reloading = false;
    navigator.serviceWorker.addEventListener('controllerchange', () => {
      if (reloading) return;
      if (state.updateRequested) { reloading = true; location.reload(); return; }
      if (!hadController) return;                                  // 初めて開いたときのオフライン準備。更新ではないので案内しない
      showBanner(`<span>アプリが更新されました。画面を読み込み直してください</span><button id="b-reload">再読込</button>`, 'info');
      $('#b-reload').onclick = () => { if ((state.tab !== 'form' && !sheetOpen()) || confirm('入力画面が開いています。読み込み直しますか？')) location.reload(); };
    });
    setInterval(() => reg.update().catch(() => { }), 30 * 60 * 1000);
  } catch (e) { console.warn('SW登録失敗', e); }
}

// ---------- 起動 ----------
(function main() {
  handleSetupLink();
  syncAddressBar();
  render();
  setupBanners();
  initSW();
  showOverdueAlert();
  if (connected()) { syncNow(false); startPolling(); }
})();

// デバッグ・検証用（tools/ のテストとブラウザのコンソールから使う）
window.GC = { photoGet, photoUrl, state, syncNow, sendNow, addEvents, derived, unsentCount, overdueCount, eventsPending, net, deviceId, version: APP_VERSION, setupHash, applySetup, env: { IS_IOS, IS_STANDALONE, IS_LINE } };
})();
