/* 外注管理アプリ  共通ロジック（画面に依存しない部分）
 * ブラウザでは window.GCCore、Node では module.exports として使える。tools/test_core.js で単体テストする。
 * 修理完了アプリの core.js を基に作った（記録の持ち方・同期・消し方は同じ）。
 *
 * 記録は「足していくだけ」。1件の外注は、次の記録の積み重ねで状態が決まる。
 *   req    外注の登録（入力者・部署・依頼業者・種類・依頼内容・完了予定日・メモ）
 *   report 途中報告（名前は必須。メモ と 完了予定日の変更 のどちらか、または両方）
 *   done   完了（名前は必須・メモは任意）
 *   entry  入場申請書の確認（事務所が、入場申請書が届いたことを確認した。名前は必須・メモは任意）。v1.0.1 で追加
 *   ※ req・report には photos（写真のID。写真そのものは Dropbox の photos/<ID>.jpg）を付けられる。v1.0.1 で追加
 *   ※ req の entry は 入場申請が need（必要）／none（不要）。v1.0.0 の登録には無い
 *   ※ req の person（業者の担当者名）・contact（連絡先）は任意。v1.0.2 で追加。それより前の登録には無い（古い版は読み飛ばす）
 *   void   取消（外注そのもの、または 途中報告・完了 を取り消す）
 */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  root.GCCore = api;
})(typeof self !== 'undefined' ? self : globalThis, function () {
  'use strict';

  // ---------- 部署・種類・状態（Excel「外注ワークシート」のとおり） ----------
  const DEPTS = [
    { key: 'office', label: '事務所', sub: '社長含む', icon: '🏢' },
    { key: 'sharyo', label: '車両課', sub: '浄化槽含む', icon: '🚛' },
    { key: 'cm', label: 'CM農場', sub: '', icon: '🐖' },
    { key: 'gp', label: 'GP農場', sub: '', icon: '🐷' },
    { key: 'other', label: 'その他', sub: '', icon: '📍' },
  ];
  const KINDS = [
    { key: 'work', label: '作業', icon: '🛠' },
    { key: 'repair', label: '修理', icon: '🔧' },
    { key: 'order', label: '発注', icon: '📦' },
    { key: 'quote', label: '見積もり依頼', icon: '🧾' },
    { key: 'other', label: 'その他', icon: '🗂' },
  ];
  /** 入場申請（業者が農場に入るときの申請書）が要るかどうか。登録のときにえらぶ */
  const ENTRY = [{ key: 'need', label: '必要' }, { key: 'none', label: '不要' }];
  const MAX_PHOTOS = 6;                 // 1つの記録に付けられる写真の数
  /** 状態：進行中 → 完了。まちがえて登録したものは 取消済み */
  const STATUS_KEYS = ['open', 'done', 'cancel'];
  const STATUS_LABEL = { open: '進行中', done: '完了', cancel: '取消済み' };
  /** あとの版で足されるかもしれない 記録の種類・部署・種類 の名前（英小文字で始まる短い名前）。知らないものでも同期をエラーにしない */
  const UNKNOWN_TYPE_RE = /^[a-z][a-z0-9_]{0,19}$/;
  const DONE_DAYS = 30;                 // 進捗に「完了」を出しておく日数
  const DUE_TBD = 'tbd';                // 途中報告で「完了予定日を未定にする」とき、due に入れる目印
  const MAX_DETAIL = 500, MAX_MEMO = 500, MAX_NAME = 50, MAX_VENDOR = 100, MAX_CONTACT = 100, MAX_VENDORS = 300, MAX_PURGED = 5000;

  const ID_RE = /^[A-Za-z0-9_-]{1,100}$/;
  const isId = (v) => typeof v === 'string' && ID_RE.test(v);
  const isInt = (v) => Number.isSafeInteger(v);
  const isStr = (v, max) => typeof v === 'string' && v.length <= max;
  const has = (o, k) => Object.prototype.hasOwnProperty.call(o, k);

  const deptOf = (k) => DEPTS.find((p) => p.key === k) || null;
  const deptLabel = (k) => { const p = deptOf(k); return p ? p.label : String(k || ''); };
  const kindOf = (k) => KINDS.find((p) => p.key === k) || null;
  const kindLabel = (k) => { const p = kindOf(k); return p ? p.label : String(k || ''); };

  // ---------- 日付（完了予定日は YYYY-MM-DD） ----------
  const pad = (n) => String(n).padStart(2, '0');
  const ymd = (d) => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
  function dateOK(s) {
    if (typeof s !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
    const d = new Date(s + 'T00:00:00Z'); return !isNaN(d.getTime()) && d.toISOString().slice(0, 10) === s;
  }
  /** a から b までの日数（b が後なら正） */
  const daysBetween = (a, b) => Math.round((Date.parse(b + 'T00:00:00Z') - Date.parse(a + 'T00:00:00Z')) / 86400e3);
  /** 例: 12/10（木）。年が today と違うときは 2027/1/5（火） */
  function dueLabel(due, today) {
    if (!dateOK(due)) return '';
    const wd = '日月火水木金土'[new Date(due + 'T00:00:00Z').getUTCDay()];
    return (today && due.slice(0, 4) !== today.slice(0, 4) ? due.slice(0, 4) + '/' : '') + (+due.slice(5, 7)) + '/' + (+due.slice(8)) + '（' + wd + '）';
  }
  /** 完了予定日の状態：over＝過ぎた（days＝何日すぎたか）／today＝きょう／soon＝3日以内／''。未定は none */
  function dueState(due, today) {
    if (!due) return { state: 'none', days: 0 };
    const d = daysBetween(due, today);
    return { state: d > 0 ? 'over' : d === 0 ? 'today' : d >= -3 ? 'soon' : '', days: d };
  }
  /** 完了予定日の早い順。未定はいちばん後ろ。同じなら 0 */
  function cmpDue(a, b) {
    if (a.due === b.due) return 0;
    if (!a.due) return 1; if (!b.due) return -1;
    return a.due < b.due ? -1 : 1;
  }

  // ---------- 業者の一覧（共有設定で配る。50音順にならべ、あ行・か行…に分ける） ----------
  const toHira = (s) => String(s || '').replace(/[ァ-ヶ]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0x60));
  const ROWS = [['あ', 'あいうえおぁぃぅぇぉゔ'], ['か', 'かきくけこがぎぐげご'], ['さ', 'さしすせそざじずぜぞ'], ['た', 'たちつてとだぢづでどっ'], ['な', 'なにぬねの'],
    ['は', 'はひふへほばびぶべぼぱぴぷぺぽ'], ['ま', 'まみむめも'], ['や', 'やゆよゃゅょ'], ['ら', 'らりるれろ'], ['わ', 'わをん']];
  /** よみの先頭の文字から「あ」「か」…を返す。よみが無い・かな以外は「他」 */
  function kanaRow(kana) {
    const c = toHira(kana).trim().charAt(0);
    const r = c && ROWS.find((x) => x[1].includes(c));
    return r ? r[0] : '他';
  }
  /** のばす音「ー」を、前の字の母音に置きかえる（あーる → あある）。辞書の50音順と同じ並びにするため */
  const DAN = [['あ', 'あかさたなはまやらわがざだばぱぁゃ'], ['い', 'いきしちにひみりぎじぢびぴぃ'], ['う', 'うくすつぬふむゆるぐずづぶぷぅゅっゔ'], ['え', 'えけせてねへめれげぜでべぺぇ'], ['お', 'おこそとのほもよろをごぞどぼぽぉょ']];
  function longVowel(hira) {
    let out = '';
    for (const c of hira) { const d = c === 'ー' && out ? DAN.find((x) => x[1].includes(out[out.length - 1])) : null; out += d ? d[0] : c; }
    return out;
  }
  /** 業者を50音順に（よみ → 名前）。よみの無いものは最後。元の配列は変更しない */
  function sortVendors(list) {
    // 辞書と同じく、まず濁点・半濁点・小さい字を無視して比べ（だいや → たいや）、同じならそのままの字で比べる
    const plain = (s) => s.normalize('NFD').replace(/[゙゚]/g, '').replace(/[ぁぃぅぇぉっゃゅょ]/g, (c) => 'あいうえおつやゆよ'['ぁぃぅぇぉっゃゅょ'.indexOf(c)]);
    const key = (v) => { const k = longVowel(toHira(v.k).trim()); return [kanaRow(k) === '他' ? 1 : 0, plain(k), k, v.n]; };
    return [...list].sort((a, b) => { const x = key(a), y = key(b); for (let i = 0; i < 4; i++) if (x[i] !== y[i]) return x[i] < y[i] ? -1 : 1; return 0; });
  }
  /** 50音順の業者を 行ごとにまとめる：[{ row: 'あ', items: [{n,k}] }] */
  function vendorGroups(list) {
    const out = [];
    for (const v of sortVendors(list)) { const r = kanaRow(v.k); const g = out[out.length - 1]; if (g && g.row === r) g.items.push(v); else out.push({ row: r, items: [v] }); }
    return out;
  }

  /** 文字列の指紋（FNV-1a 32bit + 長さ）。送信済み内容と現在値の比較に使う */
  function fingerprint(str) {
    let h = 0x811c9dc5;
    for (let i = 0; i < str.length; i++) { h ^= str.charCodeAt(i); h = Math.imul(h, 0x01000193) >>> 0; }
    return h.toString(16).padStart(8, '0') + ':' + str.length;
  }

  /** 記録ファイル全体を検証。1件でも不正なら全体を拒否する（部分反映しない） */
  function validateEvents(value) {
    if (!Array.isArray(value)) throw new Error('記録の形式が不正です（配列ではありません）');
    const seen = new Set();
    value.forEach((e, i) => {
      const bad = (why) => { throw new Error(`記録 ${i + 1}件目が不正です：${why}`); };
      if (!e || typeof e !== 'object') bad('空');
      if (!isId(e.id)) bad('ID');
      if (seen.has(e.id)) bad('ID重複 ' + e.id);
      if (!isId(e.dev)) bad('端末ID');
      if (!isInt(e.ts) || e.ts < 0) bad('日時');
      const name = (need) => { if (need ? !(isStr(e.name, MAX_NAME) && e.name.trim()) : !(e.name == null || isStr(e.name, MAX_NAME))) bad('名前'); };
      const memo = () => { if (!(e.memo == null || isStr(e.memo, MAX_MEMO))) bad('メモ'); };
      const photos = () => { if (e.photos != null && !(Array.isArray(e.photos) && e.photos.length <= MAX_PHOTOS * 2 && e.photos.every(isId))) bad('写真'); };
      const code = (v) => typeof v === 'string' && UNKNOWN_TYPE_RE.test(v);   // 知らない部署・種類（あとの版で足されたもの）も、名前の形が正しければ通す
      if (e.type === 'req') {
        if (!code(e.dept)) bad('部署');
        if (!isStr(e.vendor, MAX_VENDOR) || !e.vendor.trim()) bad('依頼業者');
        if (!code(e.kind)) bad('種類');
        if (!isStr(e.detail, MAX_DETAIL) || !e.detail.trim()) bad('依頼内容');
        if (e.due != null && !dateOK(e.due)) bad('完了予定日');
        if (e.entry != null && !code(e.entry)) bad('入場申請');
        if (!(e.person == null || isStr(e.person, MAX_NAME))) bad('業者の担当者名');
        if (!(e.contact == null || isStr(e.contact, MAX_CONTACT))) bad('連絡先');
        name(true); memo(); photos();
      } else if (e.type === 'report') {
        if (!isId(e.ref)) bad('外注の参照先'); name(true); memo(); photos();
        if (e.due != null && e.due !== DUE_TBD && !dateOK(e.due)) bad('完了予定日');
        if (e.due == null && !(typeof e.memo === 'string' && e.memo.trim())) bad('途中報告の内容');
      } else if (e.type === 'done' || e.type === 'entry') {
        if (!isId(e.ref)) bad('外注の参照先'); name(true); memo();
      } else if (e.type === 'void') {
        if (!isId(e.ref)) bad('取消の参照先'); name(false); memo();
      } else if (code(e.type)) {
        // この版が知らない種類＝あとの版で足された記録。エラーにせず持っておき、状態には使わない（画面で「更新してください」と知らせる）
        if (e.ref != null && !isId(e.ref)) bad('参照先');
      } else bad('種類');
      seen.add(e.id);
    });
    return value;
  }

  /**
   * 共有設定（業者の一覧・消した記録）。欠けている項目は空で補う
   *   vendors: [{ n: 業者の名前, k: よみ（ひらがな。50音順にならべるため） }]
   *   purged:  パソコンの tools/gaichu_sync.py purge で消した外注のID（練習で入れたものなど）
   */
  function validateShared(value) {
    const v = value && typeof value === 'object' && !Array.isArray(value) ? value : {};
    const bad = (why) => { throw new Error('共有設定が不正です：' + why); };
    const vendors = [];
    if (v.vendors != null) {
      if (!Array.isArray(v.vendors) || v.vendors.length > MAX_VENDORS) bad('業者の一覧');
      for (const x of v.vendors) {
        if (!x || typeof x !== 'object' || !isStr(x.n, MAX_VENDOR) || !x.n.trim() || !(x.k == null || isStr(x.k, MAX_VENDOR))) bad('業者の一覧');
        if (!vendors.some((y) => y.n === x.n.trim())) vendors.push({ n: x.n.trim(), k: String(x.k || '').trim() });
      }
    }
    let purged = [];
    if (v.purged != null) {
      if (!Array.isArray(v.purged) || v.purged.length > MAX_PURGED || v.purged.some((x) => !isId(x))) bad('消した記録');
      purged = [...new Set(v.purged)];
    }
    return { vendors, purged, updatedAt: v.updatedAt == null ? 0 : (isInt(v.updatedAt) && v.updatedAt >= 0 ? v.updatedAt : bad('更新日時')) };
  }
  const emptyShared = () => validateShared({});

  /** 消す記録のID。指定したIDと、それを参照する記録（途中報告・完了・取消など）を、参照をたどって全部集める */
  function purgeSet(events, ids) {
    const drop = new Set(ids || []); if (!drop.size) return drop;
    for (let grew = true; grew;) {
      grew = false;
      for (const e of events) if (!drop.has(e.id) && e.ref != null && drop.has(e.ref)) { drop.add(e.id); grew = true; }
    }
    return drop;
  }
  /** 記録から、消した外注とそれにつながる記録を除く。新しい配列と除いた件数を返す（元の配列は変更しない） */
  function purgeEvents(events, ids) {
    const drop = purgeSet(events, ids); if (!drop.size) return { events, removed: 0 };
    const kept = events.filter((e) => !drop.has(e.id));
    return { events: kept.length === events.length ? events : kept, removed: events.length - kept.length };
  }

  /** 全端末で同じ順になる並べ方（時刻→ID） */
  const cmp = (a, b) => (a < b ? -1 : a > b ? 1 : 0);
  function orderEvents(events) { return [...events].sort((a, b) => a.ts - b.ts || cmp(a.id, b.id)); }

  /** 記録の統合（IDで重複排除）。新しい配列と追加件数を返す。元の配列は変更しない */
  function mergeEvents(local, remote) {
    const ids = new Set(local.map((e) => e.id));
    const added = [];
    for (const e of remote) if (!ids.has(e.id)) { ids.add(e.id); added.push(e); }
    return { events: added.length ? local.concat(added) : local, added: added.length };
  }

  /** 取り消された記録のID */
  function voidedSet(events) { const s = new Set(); for (const e of events) if (e.type === 'void') s.add(e.ref); return s; }

  /**
   * 記録から「外注の一覧」を組み立てる。全端末で同じ結果になる（時刻→ID の順で読む）。
   *   status:  open（進行中）／done（完了）／cancel（取消済み）。強い順に 取消 ＞ 完了 ＞ 進行中
   *   due:     いまの完了予定日（登録時の予定日を、有効な途中報告の変更で順に上書きしたもの）。未定は ''
   *   dueFrom: 予定日を変えた途中報告のID → 変える前の予定日（画面で「12/10 → 12/20」と出すため）
   *   reports・dones・entries: 有効な 途中報告・完了・入場申請書の確認（取り消されたものは数えない）。steps はその全部を時刻順に
   *   entryNeed: 入場申請が必要と登録されている／entry: 事務所の確認（有効なもののうち、いちばん早いもの。無ければ null）
   *   undos: 途中の取り消し（完了の取り消しなど）のうち、メモのあるもの。of＝取り消した記録の種類
   *   unknown: この版が知らない種類の記録の数（あとの版で足されたもの。0 でなければ「アプリを更新してください」と出す）
   */
  function buildTickets(events) {
    const ord = orderEvents(events); const voided = voidedSet(events);
    const map = new Map(); const owner = new Map(); const types = new Map();
    for (const e of ord) if (e.type === 'req') map.set(e.id, { id: e.id, req: e, dept: e.dept, cancel: null, reports: [], dones: [], entries: [], steps: [], undos: [], done: null, entry: null, entryNeed: e.entry === 'need', due: e.due || '', dueFrom: {}, unknown: 0, status: 'open', updated: e.ts });
    for (const e of ord) {
      if (e.type === 'req' || e.type === 'void') continue;
      const t = map.get(e.ref); if (!t) continue;               // 外注の登録がまだ届いていない（別の端末のファイル待ち）
      owner.set(e.id, t); types.set(e.id, e.type);
      if (voided.has(e.id)) continue;
      if (e.type === 'report') {
        t.reports.push(e);
        if (e.due != null) { t.dueFrom[e.id] = t.due; t.due = e.due === DUE_TBD ? '' : e.due; }
      } else if (e.type === 'done') t.dones.push(e);
      else if (e.type === 'entry') t.entries.push(e);
      else { t.unknown++; continue; }                           // この版が知らない種類（あとの版の記録）。状態には使わない
      t.steps.push(e);
      if (e.ts > t.updated) t.updated = e.ts;
    }
    for (const e of ord) {
      if (e.type !== 'void') continue;
      const t = map.get(e.ref) || owner.get(e.ref); if (!t) continue;
      if (map.has(e.ref) && !t.cancel) t.cancel = e;
      // 途中の取り消しに書いたメモ。同じ操作で2件以上取り消したとき（2人が押していたとき）は1つにまとめる
      if (!map.has(e.ref) && e.memo && !t.undos.some((u) => u.of === types.get(e.ref) && u.dev === e.dev && u.memo === e.memo && e.ts - u.ts < 1000)) t.undos.push({ id: e.id, ts: e.ts, dev: e.dev, type: 'undo', of: types.get(e.ref), memo: e.memo });
      if (e.ts > t.updated) t.updated = e.ts;
    }
    for (const t of map.values()) {
      t.done = t.dones[0] || null; t.entry = t.entries[0] || null;
      t.status = t.cancel ? 'cancel' : t.done ? 'done' : 'open';
    }
    return [...map.values()];
  }
  /** 進行中で、完了予定日を過ぎているか（today は YYYY-MM-DD） */
  const isOverdue = (t, today) => t.status === 'open' && !!t.due && t.due < today;
  /** 完了予定日を過ぎた進行中の外注（予定日の古い順） */
  function overdueList(tickets, today) { return tickets.filter((t) => isOverdue(t, today)).sort((a, b) => cmpDue(a, b) || a.req.ts - b.req.ts); }

  /** 入場申請が必要なのに、事務所がまだ確認していない進行中の外注 */
  const entryWaiting = (t) => t.status === 'open' && t.entryNeed && !t.entry;
  /** 入場申請書の確認待ち（完了予定日の早い順） */
  function entryWaitList(tickets) { return tickets.filter(entryWaiting).sort((a, b) => cmpDue(a, b) || a.req.ts - b.req.ts); }
  /** その外注に付いている写真のID（登録のときの分と、途中報告の分） */
  function ticketPhotos(t) { return (t.req.photos || []).concat(...t.reports.map((r) => r.photos || [])); }

  /** 部署ごとの件数。open＝進行中（over＝そのうち予定日すぎ）、done＝最近 DONE_DAYS 日に完了した分。知らない部署は「その他」に数える */
  function countsByDept(tickets, now, today) {
    const from = now - DONE_DAYS * 86400e3; const c = {};
    for (const p of DEPTS) c[p.key] = { open: 0, over: 0, done: 0 };
    for (const t of tickets) {
      const x = c[t.dept] || c.other;
      if (t.status === 'open') { x.open++; if (isOverdue(t, today)) x.over++; }
      else if (t.status === 'done' && t.done.ts >= from) x.done++;
    }
    return c;
  }

  // ---------- CSV（1行＝1件の外注。Excelでそのまま開ける） ----------
  const CSV_HEAD = ['外注ID', '状態', '部署', '依頼業者', '種類', '依頼内容', '登録時の完了予定日', 'いまの完了予定日', '入力者', '登録日時', '登録時のメモ',
    '途中報告の数', '途中報告', '完了にした人', '完了日時', '完了メモ', '登録から完了までの日数', '取消メモ', '端末ID', '入場申請', '入場申請を確認した人', '入場申請の確認日時', '写真の数', '業者の担当者名', '連絡先'];
  function fmtStamp(ts) { const d = new Date(ts); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`; }
  function csvCell(v) {
    let s = String(v == null ? '' : v);
    if (/^[=+\-@\t\r]/.test(s) && isNaN(Number(s))) s = "'" + s;      // Excelで式として動かないようにする
    return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  }
  const UNDO_TEXT = { done: '完了', entry: '入場申請の確認', report: '途中報告' };
  function toRows(events) {
    return buildTickets(events).sort((a, b) => a.req.ts - b.req.ts || cmp(a.id, b.id)).map((t) => {
      const d = t.done;
      const rep = (e) => e.type === 'undo' ? fmtStamp(e.ts).slice(5, 16) + ' ' + (UNDO_TEXT[e.of] || '記録') + 'の取り消し：' + e.memo : fmtStamp(e.ts).slice(5, 16) + ' ' + e.name + '：' + [e.memo || '', e.due != null ? '（完了予定日 → ' + (e.due === DUE_TBD ? '未定' : e.due) + '）' : ''].filter(Boolean).join(' ');
      return [t.id, STATUS_LABEL[t.status], deptLabel(t.dept), t.req.vendor, kindLabel(t.req.kind), t.req.detail, t.req.due || '未定', t.due || '未定', t.req.name, fmtStamp(t.req.ts), t.req.memo || '',
        t.reports.length, orderEvents(t.reports.concat(t.undos)).map(rep).join(' ／ '),
        d ? d.name : '', d ? fmtStamp(d.ts) : '', d ? d.memo || '' : '', d ? Math.round((d.ts - t.req.ts) / 8640000) / 10 : '',
        t.cancel ? t.cancel.memo || '' : '', t.req.dev,
        t.req.entry === 'need' ? (t.entry ? '申請済み' : '必要（未確認）') : t.req.entry === 'none' ? '不要' : '', t.entry ? t.entry.name : '', t.entry ? fmtStamp(t.entry.ts) : '', ticketPhotos(t).length, t.req.person || '', t.req.contact || ''];
    });
  }
  function buildCsv(events) { return '﻿' + [CSV_HEAD].concat(toRows(events)).map((row) => row.map(csvCell).join(',')).join('\r\n') + '\r\n'; }

  /** Dropbox-API-Arg ヘッダ用：非ASCIIを \uXXXX に */
  const apiArg = (o) => JSON.stringify(o).replace(/[\u007f-￿]/g, (c) => '\\u' + c.charCodeAt(0).toString(16).padStart(4, '0'));
  const b64url = (bytes) => btoa(String.fromCharCode(...new Uint8Array(bytes))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  const unb64url = (s) => Uint8Array.from(atob(s.replace(/-/g, '+').replace(/_/g, '/') + '==='.slice((s.length + 3) % 4)), (c) => c.charCodeAt(0));

  return { DEPTS, KINDS, ENTRY, MAX_PHOTOS, entryWaiting, entryWaitList, ticketPhotos, STATUS_KEYS, STATUS_LABEL, UNDO_TEXT, DONE_DAYS, DUE_TBD, MAX_DETAIL, MAX_MEMO, MAX_NAME, MAX_VENDOR, MAX_CONTACT, ID_RE, CSV_HEAD,
    deptOf, deptLabel, kindOf, kindLabel, dateOK, ymd, daysBetween, dueLabel, dueState, cmpDue, kanaRow, sortVendors, vendorGroups,
    fingerprint, validateEvents, validateShared, emptyShared, purgeSet, purgeEvents,
    orderEvents, mergeEvents, voidedSet, buildTickets, isOverdue, overdueList, countsByDept, toRows, buildCsv, fmtStamp, apiArg, b64url, unb64url, has };
});
