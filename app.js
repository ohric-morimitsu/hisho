'use strict';
// 秘書アプリ(試作)
// データは「サインインした本人」のOneDriveのリスト「秘書ToDo」「秘書の記録」を Microsoft Graph で直接読み書きする。
// 読むのは本人のOneDriveだけ。ほかの人のリストは読まない。
// アプリの中にはデータを持たない(会社のM365の外にデータを置かない)。
// ?demo を付けて開くと、見本のデータで画面だけ確かめられる(リストには触らない)。

const CFG = {
  clientId: 'a960fb49-3fe6-4eeb-836d-26cf6d155dc6', // Entra ID「秘書アプリ(森光)」(2026-11-30 登録)。Entra ID に登録したアプリの「アプリケーション (クライアント) ID」
  tenant: 'ohric.jp',
  spHost: 'ohric3411-my.sharepoint.com',
  // 本人のOneDriveの場所は、サインインしたアカウント(例 yamada@ohric.jp)から決める → /personal/yamada_ohric_jp
  todoList: '秘書ToDo',
  recList: '秘書の記録',
  scope: 'openid profile offline_access https://graph.microsoft.com/Sites.ReadWrite.All',
};
const DEMO = new URLSearchParams(location.search).has('demo');

// ---------- 小さな道具 ----------
const $ = (s, el = document) => el.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const md = s => esc(s).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>');
const H = 3600e3;
const dayOf = s => (s ? new Date(new Date(s).getTime() + 12 * H).toISOString().slice(0, 10) : null); // 日付だけの列(時差のずれを吸収)
const jstDay = t => new Date(t + 9 * H).toISOString().slice(0, 10);
const today = () => jstDay(Date.now());
const WD = '日月火水木金土';
const fmtDay = d => `${+d.slice(5, 7)}/${+d.slice(8, 10)}(${WD[new Date(d + 'T00:00:00Z').getUTCDay()]})`;
const ls = {
  get(k) { try { return JSON.parse(localStorage.getItem('hisho.' + k) || 'null'); } catch { return null; } },
  set(k, v) { try { v == null ? localStorage.removeItem('hisho.' + k) : localStorage.setItem('hisho.' + k, JSON.stringify(v)); } catch { } },
};
class NeedLogin extends Error { }
class NeedSetup extends Error { }

const KINDS = ['至急', '期限', '判断', '送信待ち', '確認', '報告', 'その他'];
const ORDER = Object.fromEntries(KINDS.map((k, i) => [k, i]));

// ---------- サインイン(会社のアカウント。PKCE) ----------
const Auth = {
  base: `https://login.microsoftonline.com/${CFG.tenant}/oauth2/v2.0`,
  redirect: location.origin + location.pathname,
  b64(buf) { return btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); },
  async login() {
    const v = this.b64(crypto.getRandomValues(new Uint8Array(48)));
    const st = this.b64(crypto.getRandomValues(new Uint8Array(16)));
    sessionStorage.setItem('hisho.pkce', JSON.stringify({ v, st }));
    const ch = this.b64(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(v)));
    const q = new URLSearchParams({
      client_id: CFG.clientId, response_type: 'code', redirect_uri: this.redirect, scope: CFG.scope,
      code_challenge: ch, code_challenge_method: 'S256', state: st, response_mode: 'query', domain_hint: CFG.tenant,
    });
    location.assign(this.base + '/authorize?' + q);
  },
  async tokenReq(body) {
    const r = await fetch(this.base + '/token', {
      method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({ client_id: CFG.clientId, scope: CFG.scope, ...body }),
    });
    const j = await r.json();
    if (!r.ok) throw new Error(j.error_description || j.error || String(r.status));
    ls.set('tok', { at: j.access_token, rt: j.refresh_token, exp: Date.now() + (j.expires_in - 120) * 1000 });
    const upn = this.upnOf(j.id_token) || this.upnOf(j.access_token);
    if (upn) {
      if (ls.get('me') !== upn) { ls.set('ids', null); ls.set('cache', null); } // 別の人に変わったら、前の人の控えは使わない
      ls.set('me', upn);
    }
  },
  // トークンの中のアカウント名(例 yamada@ohric.jp)を取り出す
  upnOf(jwt) {
    try {
      const p = JSON.parse(decodeURIComponent(escape(atob(jwt.split('.')[1].replace(/-/g, '+').replace(/_/g, '/')))));
      const u = String(p.preferred_username || p.upn || p.unique_name || '').toLowerCase();
      return /@ohric\.jp$/.test(u) ? u : null;
    } catch { return null; }
  },
  sitePath() {
    const u = ls.get('me');
    if (!u) throw new NeedLogin();
    return '/personal/' + u.replace(/[^a-z0-9]/g, '_');
  },
  async handleRedirect() {
    const p = new URLSearchParams(location.search);
    if (p.get('error')) { history.replaceState(null, '', this.redirect); throw new Error(p.get('error_description') || p.get('error')); }
    if (!p.get('code')) return;
    let s = null; try { s = JSON.parse(sessionStorage.getItem('hisho.pkce') || 'null'); } catch { }
    history.replaceState(null, '', this.redirect);
    if (!s || s.st !== p.get('state')) throw new Error('サインインの確認に失敗しました。もう一度お試しください。');
    sessionStorage.removeItem('hisho.pkce');
    await this.tokenReq({ grant_type: 'authorization_code', code: p.get('code'), redirect_uri: this.redirect, code_verifier: s.v });
  },
  async token() {
    const t = ls.get('tok');
    if (!t) throw new NeedLogin();
    if (Date.now() < t.exp) return t.at;
    try { await this.tokenReq({ grant_type: 'refresh_token', refresh_token: t.rt }); return ls.get('tok').at; }
    catch { ls.set('tok', null); throw new NeedLogin(); }
  },
  signedIn() {
    const t = ls.get('tok');
    if (t && !ls.get('me')) { const u = this.upnOf(t.at); if (u) ls.set('me', u); } // 前の版でサインインしていた人
    return !!t && !!ls.get('me');
  },
  logout() { ls.set('tok', null); ls.set('cache', null); ls.set('ids', null); ls.set('me', null); },
};

// ---------- データ(リスト) ----------
const normTodo = f => ({
  id: String(f.id), title: f.Title || '', kind: KINDS.includes(f.Kind) ? f.Kind : 'その他', due: dayOf(f.Due),
  note: f.Note || '', source: f.Source || '', link: f.Link || '', added: dayOf(f.Added), done: !!f.Done, doneAt: f.DoneAt || null,
});
const plain = s => (/^\s*<div/i.test(s || '') ? String(s).replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div)>/gi, '\n').replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>') : s || '');
const REC_TEXT = ['Lead', 'Schedule', 'Todo', 'Mail', 'Check', 'Drafts', 'Moves', 'Paused', 'Advice', 'PhoneSync'];
const normRec = f => {
  const r = { id: String(f.id), day: dayOf(f.Day), title: f.Title || '' };
  REC_TEXT.forEach(k => (r[k] = plain(f[k]).trim()));
  ['NSched', 'NTodo', 'NMail', 'NCheck', 'NDraft'].forEach(k => (r[k] = f[k] == null ? null : Math.round(f[k])));
  return r;
};

const Graph = {
  async g(path, opt = {}) {
    const at = await Auth.token();
    const url = path.startsWith('http') ? path : 'https://graph.microsoft.com/v1.0' + path;
    const r = await fetch(url, { ...opt, headers: { Authorization: 'Bearer ' + at, 'Content-Type': 'application/json', ...(opt.headers || {}) } });
    if (r.status === 401) { ls.set('tok', null); throw new NeedLogin(); }
    if (!r.ok) throw new Error('通信に失敗しました(' + r.status + ')');
    return r.status === 204 ? null : r.json();
  },
  async find() {
    const site = await this.g(`/sites/${CFG.spHost}:${Auth.sitePath()}`);
    const lists = (await this.g(`/sites/${site.id}/lists?$select=id,displayName&$top=200`)).value;
    const by = n => (lists.find(l => l.displayName === n) || {}).id;
    return { sid: site.id, todo: by(CFG.todoList), rec: by(CFG.recList), me: ls.get('me') };
  },
  async ids() {
    let ids = ls.get('ids');
    if (ids && ids.me === ls.get('me')) return ids;
    ids = await this.find();
    if (!ids.todo) throw new NeedSetup();
    ls.set('ids', ids);
    return ids;
  },
  // 最初の準備:本人のOneDriveに2つのリストを作る(すでにあるものは作らない・触らない)
  async setup() {
    const f = await this.find();
    const txt = (name, multi) => ({ name, text: multi ? { allowMultipleLines: true, linesForEditing: 6 } : {} });
    const day = name => ({ name, dateTime: { format: 'dateOnly' } });
    const num = name => ({ name, number: {} });
    const yes = name => ({ name, boolean: {} });
    const mk = (displayName, columns) => this.g(`/sites/${f.sid}/lists`, { method: 'POST', body: JSON.stringify({ displayName, columns, list: { template: 'genericList' } }) });
    if (!f.todo) await mk(CFG.todoList, [
      { name: 'Kind', choice: { choices: KINDS } }, day('Due'), txt('Note', true), txt('Source'), txt('Link', true), day('Added'),
      yes('Done'), { name: 'DoneAt', dateTime: { format: 'dateTime' } }, txt('Key'), yes('Synced'), num('Rank'),
    ]);
    if (!f.rec) await mk(CFG.recList, [day('Day'), ...REC_TEXT.map(k => txt(k, k !== 'PhoneSync')), ...['NSched', 'NTodo', 'NMail', 'NCheck', 'NDraft'].map(num)]);
    ls.set('ids', null);
  },
  async all(listId, fields) {
    const { sid } = await this.ids();
    let url = `/sites/${sid}/lists/${listId}/items?$top=500&$expand=fields($select=${fields})`;
    const out = [];
    while (url) { const j = await this.g(url); out.push(...j.value); url = j['@odata.nextLink']; }
    return out.map(x => ({ ...x.fields, id: x.id }));
  },
  async load() {
    const ids = await this.ids();
    const [t, r] = await Promise.all([
      this.all(ids.todo, 'Title,Kind,Due,Note,Source,Link,Added,Done,DoneAt'),
      ids.rec ? this.all(ids.rec, ['Title', 'Day', ...REC_TEXT, 'NSched', 'NTodo', 'NMail', 'NCheck', 'NDraft'].join(',')) : [],
    ]);
    return { todos: t.map(normTodo), recs: r.map(normRec) };
  },
  async setDone(id, done) {
    const { sid, todo } = await this.ids();
    // Synced=false にしておくと、朝のそろえで ToDo.md の「完了」へ移る
    const body = done ? { Done: true, DoneAt: new Date().toISOString(), Synced: false } : { Done: false };
    await this.g(`/sites/${sid}/lists/${todo}/items/${id}/fields`, { method: 'PATCH', body: JSON.stringify(body) });
  },
  async add(t) {
    const { sid, todo } = await this.ids();
    const fields = { Title: t.title, Kind: t.kind, Note: t.note || '' };
    if (t.due) fields.Due = t.due + 'T00:00:00Z';
    // 照合キーは空のまま。朝のそろえで ToDo.md の「未対応」に足される
    const j = await this.g(`/sites/${sid}/lists/${todo}/items`, { method: 'POST', body: JSON.stringify({ fields }) });
    return String(j.id);
  },
};

// 見本のデータ(?demo の時だけ。実在の名前・数字は入れない)
const Demo = (() => {
  const d = n => jstDay(Date.now() + n * 24 * H);
  let n = 100;
  const todos = [
    ['至急', '本日中に返事が要る見積の件を確認する', null, '先方から午前中に電話あり'],
    ['期限', '月末締めの請求書を確認して承認する', d(1), '経理から依頼'],
    ['期限', '研修資料のたたき台を見る', d(-1), ''],
    ['判断', '新しい備品の購入を進めるか決める', null, '見積2社分あり。比べた表は共有フォルダ'],
    ['判断', '来月の定例会議の日程を決める', null, ''],
    ['送信待ち', '取引先への返信の下書きを確認して送る', null, 'Outlookの下書きフォルダ'],
    ['確認', '共有フォルダの整理案を見る', null, '00_仕分け前に12件'],
    ['報告', '今週の進み具合を社長に報告する', d(3), ''],
  ].map(([kind, title, due, note], i) => ({ id: String(i + 1), title, kind, due, note, source: '秘書(見本)', link: '', added: d(-i), done: false, doneAt: null }));
  todos.push({ id: '50', title: '先週の打ち合わせメモを共有する', kind: '確認', due: null, note: '', source: '', link: '', added: d(-3), done: true, doneAt: new Date().toISOString() });
  const rec = (k, lead) => ({
    id: String(k), day: d(-k), title: fmtDay(d(-k)) + 'のまとめ', Lead: lead,
    Schedule: '10:00 社内の定例会議\n14:00 来客(打ち合わせ)', Todo: '至急の見積の確認\n請求書の承認', Mail: '取引先Aからの問い合わせ(2日前)',
    Check: '備品の購入を進めるか', Drafts: '取引先Bへの返信', Moves: '研修資料:たたき台ができた', Paused: '研修資料づくり —— 図の直し待ち',
    Advice: '午前中に至急の見積を片付けると、午後が楽になります。', PhoneSync: '完了1件・追加0件',
    NSched: 2, NTodo: 2, NMail: 1, NCheck: 1, NDraft: 1,
  });
  const recs = [rec(0, '今日は至急の見積と、月末の請求書の承認が中心です。'), rec(1, '定例会議の準備と、研修資料のたたき台。'), rec(2, '休み明け。返していないメールが3件あります。')];
  return {
    async load() { await new Promise(r => setTimeout(r, 250)); return { todos: todos.map(x => ({ ...x })), recs }; },
    async setDone(id, done) { const t = todos.find(x => x.id === id); t.done = done; t.doneAt = done ? new Date().toISOString() : null; },
    async add(t) { const id = String(++n); todos.push({ id, ...t, source: 'スマホで追加', link: '', added: today(), done: false, doneAt: null }); return id; },
  };
})();
const Store = DEMO ? Demo : Graph;

// ---------- 画面 ----------
const S = { tab: 'todo', filter: 'all', todos: [], recs: [], showDone: false, pastOpen: null, stale: false, loaded: false };
const FILTERS = [
  ['all', 'すべて', () => true],
  ['至急', '至急', t => t.kind === '至急'],
  ['期限', '期限', t => t.kind === '期限' || !!t.due],
  ['jc', '判断・確認', t => t.kind === '判断' || t.kind === '確認'],
  ['送信待ち', '送信待ち', t => t.kind === '送信待ち'],
  ['etc', '報告・その他', t => t.kind === '報告' || t.kind === 'その他'],
];
const sortOpen = a => a.slice().sort((x, y) =>
  ORDER[x.kind] - ORDER[y.kind] || (x.due || '9999') .localeCompare(y.due || '9999') || (y.added || '').localeCompare(x.added || ''));
const open = () => S.todos.filter(t => !t.done);

function dueHtml(t) {
  if (!t.due) return '';
  const td = today();
  if (t.due < td) return `<span class="due over">${fmtDay(t.due)} 期限切れ</span>`;
  if (t.due === td) return `<span class="due today">今日まで</span>`;
  return `<span class="due">${fmtDay(t.due)}まで</span>`;
}
function linkHtml(s) {
  if (!s) return '';
  return esc(s).replace(/https?:\/\/[^\s()（）]+/g, u => `<a href="${u}" target="_blank" rel="noopener">開く ›</a>`);
}
function cardHtml(t) {
  const more = [t.source && `発生元:${esc(t.source)}`, t.link && `詳細:${linkHtml(t.link)}`, t.added && `追加:${fmtDay(t.added)}`].filter(Boolean).join('<br>');
  return `<div class="card k-${esc(t.kind)}${t.done ? ' isdone' : ''}" data-id="${esc(t.id)}">
    <div class="bar"></div>
    <div class="body" data-act="toggle">
      <div class="meta"><span class="tag ${esc(t.kind)}">${esc(t.kind)}</span>${t.done ? '' : dueHtml(t)}</div>
      <div class="title">${esc(t.title)}</div>
      ${t.note ? `<div class="note">${esc(t.note)}</div>` : ''}
      ${more ? `<div class="more">${more}</div>` : ''}
    </div>
    <button class="check" data-act="${t.done ? 'undo' : 'done'}" aria-label="${t.done ? '未対応に戻す' : '完了にする'}"><span><svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"><path d="m5 12.5 4.5 4.5L19 7.5"/></svg></span></button>
  </div>`;
}
const emptyHtml = msg => `<div class="empty"><span class="big">✓</span>${msg}</div>`;

function renderTodo() {
  const op = open();
  const f = FILTERS.find(x => x[0] === S.filter) || FILTERS[0];
  const list = sortOpen(op.filter(f[2]));
  const done = S.todos.filter(t => t.done).sort((a, b) => (b.doneAt || '').localeCompare(a.doneAt || '')).slice(0, 30);
  return `
    ${S.stale ? '<div class="banner">つながらないため、前に読み込んだ内容を出しています。</div>' : ''}
    <div class="chips" style="margin-top:6px">${FILTERS.map(([k, l, fn]) => `<button class="chip${S.filter === k ? ' on' : ''}" data-filter="${k}">${l}<b>${op.filter(fn).length}</b></button>`).join('')}</div>
    <h2 class="sec">未対応 <span class="n">${list.length}</span></h2>
    <div class="list">${list.map(cardHtml).join('') || emptyHtml(S.filter === 'all' ? '未対応はありません' : 'この種類の未対応はありません')}</div>
    ${done.length ? `<button class="toggle" data-act="showdone">${S.showDone ? '▾' : '▸'} 完了済み(最近の${done.length}件)</button>
      ${S.showDone ? `<div class="list">${done.map(cardHtml).join('')}</div>` : ''}` : ''}
    <div class="foot">完了・追加したものは、朝の「おはよう」で ToDo.md にそろえます</div>`;
}

const SECTIONS = [['Schedule', '今日の予定'], ['Todo', '今日やること'], ['Mail', '返信していないメール'], ['Drafts', '送信待ち'], ['Moves', '各プロジェクトの動き'], ['Paused', '昨日まで止まっている会話'], ['Advice', '秘書から一言']];
function linesHtml(s) {
  const ls2 = String(s || '').split(/\r?\n/).map(x => x.replace(/^\s*(?:[-・*]|\d+[.)])\s*/, '').trim()).filter(Boolean);
  if (!ls2.length) return '';
  return ls2.length === 1 ? `<p>${md(ls2[0])}</p>` : `<ul>${ls2.map(x => `<li>${md(x)}</li>`).join('')}</ul>`;
}
function recBody(r, live) {
  const op = open();
  const nCheck = op.filter(t => t.kind === '判断' || t.kind === '確認').length;
  const nDraft = op.filter(t => t.kind === '送信待ち').length;
  const tiles = [
    ['今日やること', r.NTodo], ['予定', r.NSched], ['未返信メール', r.NMail, r.NMail > 0],
    live ? ['判断・確認', nCheck, false, true] : ['判断・確認', r.NCheck],
    live ? ['送信待ち', nDraft, false, true] : ['送信待ち', r.NDraft],
    live ? ['未対応ぜんぶ', op.length, false, true] : null,
  ].filter(Boolean);
  const secs = SECTIONS.map(([k, l]) => (r[k] ? `<h2 class="sec">${l}</h2><div class="box">${linesHtml(r[k])}</div>` : '')).join('');
  const jc = live ? sortOpen(op.filter(t => t.kind === '判断' || t.kind === '確認')) : [];
  return `
    <div class="hero"><div class="d">${r.day ? fmtDay(r.day) : ''} の朝のまとめ</div><div class="lead">${md(r.Lead || r.title)}</div>
      ${live && r.day !== today() ? `<div class="notice">今日のまとめはまだありません。いちばん新しい記録を出しています。</div>` : ''}</div>
    <div class="tiles">${tiles.map(([l, v, alert, lv]) => `<div class="tile${alert ? ' alert' : ''}${lv ? ' live' : ''}"><div class="v">${v ?? '–'}</div><div class="l">${l}</div></div>`).join('')}</div>
    ${live ? `<h2 class="sec">判断・確認(今の未対応) <span class="n">${jc.length}</span></h2><div class="list">${jc.map(cardHtml).join('') || emptyHtml('判断・確認はすべて済みました')}</div>` : (r.Check ? `<h2 class="sec">判断・確認</h2><div class="box">${linesHtml(r.Check)}</div>` : '')}
    ${secs}
    ${r.PhoneSync ? `<div class="foot">スマホとのそろえ:${esc(r.PhoneSync)}</div>` : ''}`;
}
const recsSorted = () => S.recs.slice().sort((a, b) => (b.day || '').localeCompare(a.day || ''));
function renderToday() {
  const r = recsSorted()[0];
  if (!r) return emptyHtml('まだ記録がありません。朝に「おはよう」と話しかけると、ここにまとめが入ります。');
  return recBody(r, true);
}
function renderPast() {
  if (S.pastOpen) {
    const r = S.recs.find(x => x.id === S.pastOpen);
    if (r) return `<button class="back" data-act="pastback">‹ 過去の記録</button>${recBody(r, false)}`;
  }
  const rs = recsSorted();
  if (!rs.length) return emptyHtml('まだ記録がありません');
  return `<h2 class="sec">過去の記録 <span class="n">${rs.length}</span></h2><div class="list">${rs.map(r => `
    <button class="rec" data-rec="${esc(r.id)}"><div class="d">${r.day ? fmtDay(r.day) : esc(r.title)}</div>
      <div class="lead">${esc(r.Lead)}</div>
      <div class="nums"><span>やること<b>${r.NTodo ?? '–'}</b></span><span>予定<b>${r.NSched ?? '–'}</b></span><span>未返信<b>${r.NMail ?? '–'}</b></span><span>判断・確認<b>${r.NCheck ?? '–'}</b></span></div>
    </button>`).join('')}</div>`;
}

function render() {
  $('#today').textContent = fmtDay(today());
  const n = open().length;
  const b = $('#badge'); b.hidden = !n; b.textContent = n;
  document.querySelectorAll('.tabs button').forEach(x => x.classList.toggle('on', x.dataset.tab === S.tab));
  $('#fab').style.display = S.tab === 'todo' ? '' : 'none';
  if (!S.loaded) { $('#main').innerHTML = '<div class="empty">読み込み中…</div>'; return; }
  $('#main').innerHTML = S.tab === 'todo' ? renderTodo() : S.tab === 'today' ? renderToday() : renderPast();
}

function renderSignin(msg) {
  $('#fab').style.display = 'none';
  document.querySelector('.tabs').style.display = 'none';
  const ready = !!CFG.clientId;
  $('#main').innerHTML = `<div class="signin">
    <img class="logo" src="icon.svg" alt="">
    <h1>秘書</h1>
    <p>朝のまとめとToDoを、スマホで見て消し込めます。<br>会社のアカウント(@ohric.jp)でサインインしてください。</p>
    ${msg ? `<p style="color:var(--red)">${esc(msg)}</p>` : ''}
    ${ready ? '<button class="btn main" id="login">会社のアカウントでサインイン</button>' : '<p style="color:var(--red)">まだ設定が済んでいません(アプリの登録待ち)。<br>見本の画面は、URLの最後に ?demo を付けると見られます。</p>'}
  </div>`;
  if (ready) $('#login').onclick = () => Auth.login();
}

// 本人のOneDriveにリストがまだ無い人(はじめて使う人)
function renderSetup(msg) {
  $('#fab').style.display = 'none';
  document.querySelector('.tabs').style.display = 'none';
  $('#main').innerHTML = `<div class="signin">
    <img class="logo" src="icon.svg" alt="">
    <h1>はじめに</h1>
    <p>${esc(ls.get('me') || '')} さんのOneDriveに、<br>ToDoと朝のまとめを入れるリスト(「${CFG.todoList}」「${CFG.recList}」)がまだありません。</p>
    <p>下のボタンで、あなたのOneDriveの「マイ リスト」に2つ作ります。見られるのはあなただけです。</p>
    ${msg ? `<p style="color:var(--red)">${esc(msg)}</p>` : ''}
    <button class="btn main" id="setup">リストを作って始める</button>
    <p><button class="btn" id="other">別のアカウントでサインインし直す</button></p>
  </div>`;
  $('#setup').onclick = async e => {
    e.target.disabled = true; e.target.textContent = '作っています…';
    try {
      await Graph.setup();
      document.querySelector('.tabs').style.display = '';
      load();
    } catch (err) {
      if (err instanceof NeedLogin) return renderSignin('もう一度サインインしてください');
      renderSetup('作れませんでした(' + (err.message || '') + ')。置鮎さん → 堀田店長 → 森光取締役 → 三浦社長 の順に相談してください。');
    }
  };
  $('#other').onclick = () => { Auth.logout(); renderSignin(); };
}

// ---------- 動き ----------
let toastTimer;
function toast(msg, act) {
  $('#toastMsg').textContent = msg;
  const a = $('#toastAct'); a.hidden = !act; a.onclick = () => { hideToast(); act(); };
  $('#toast').classList.add('on');
  clearTimeout(toastTimer); toastTimer = setTimeout(hideToast, act ? 5000 : 3000);
}
const hideToast = () => $('#toast').classList.remove('on');

async function load(quiet) {
  const btn = $('#refresh'); btn.classList.add('spin');
  try {
    const d = await Store.load();
    Object.assign(S, d, { loaded: true, stale: false });
    if (!DEMO) ls.set('cache', { todos: d.todos, recs: d.recs, at: Date.now() });
    render();
  } catch (e) {
    if (e instanceof NeedLogin) { renderSignin(); return; }
    if (e instanceof NeedSetup) { renderSetup(); return; }
    const c = !DEMO && ls.get('cache'); // 人が変わった時は tokenReq で消している
    if (c && !S.loaded) { Object.assign(S, { todos: c.todos, recs: c.recs, loaded: true, stale: true }); render(); }
    if (!quiet) toast(e.message || '読み込めませんでした');
  } finally { btn.classList.remove('spin'); }
}

async function setDone(id, done, el) {
  const t = S.todos.find(x => x.id === id); if (!t) return;
  if (el && done) { el.classList.add('done-anim'); await new Promise(r => setTimeout(r, 180)); el.classList.add('gone'); await new Promise(r => setTimeout(r, 260)); }
  t.done = done; t.doneAt = done ? new Date().toISOString() : null; render();
  try {
    await Store.setDone(id, done);
    toast(done ? '完了にしました' : '未対応に戻しました', done ? () => setDone(id, false) : null);
  } catch (e) {
    if (e instanceof NeedLogin) return renderSignin('もう一度サインインしてください');
    t.done = !done; render(); toast('保存できませんでした。もう一度お試しください');
  }
}

// 追加の画面
const F = { kind: '確認' };
function openSheet() {
  $('#fTitle').value = ''; $('#fDue').value = ''; $('#fNote').value = ''; F.kind = '確認';
  drawKinds(); $('#fSave').disabled = true;
  $('#shade').classList.add('on'); $('#sheet').classList.add('on');
  setTimeout(() => $('#fTitle').focus(), 250);
}
function closeSheet() { $('#shade').classList.remove('on'); $('#sheet').classList.remove('on'); }
function drawKinds() {
  $('#fKinds').innerHTML = KINDS.map(k => `<button class="chip${F.kind === k ? ' on' : ''}" data-kind="${k}">${k}</button>`).join('');
}
async function save() {
  const title = $('#fTitle').value.trim(); if (!title) return;
  const t = { title, kind: F.kind, due: $('#fDue').value || null, note: $('#fNote').value.trim() };
  $('#fSave').disabled = true;
  try {
    const id = await Store.add(t);
    S.todos.push({ id, ...t, source: 'スマホで追加', link: '', added: today(), done: false, doneAt: null });
    closeSheet(); S.filter = 'all'; render(); toast('足しました');
  } catch (e) {
    $('#fSave').disabled = false;
    if (e instanceof NeedLogin) { closeSheet(); return renderSignin('もう一度サインインしてください'); }
    toast('足せませんでした。もう一度お試しください');
  }
}

document.addEventListener('click', e => {
  const tab = e.target.closest('.tabs button');
  if (tab) { S.tab = tab.dataset.tab; S.pastOpen = null; render(); scrollTo(0, 0); return; }
  const f = e.target.closest('[data-filter]');
  if (f) { S.filter = f.dataset.filter; render(); return; }
  const k = e.target.closest('[data-kind]');
  if (k) { F.kind = k.dataset.kind; drawKinds(); return; }
  const rec = e.target.closest('[data-rec]');
  if (rec) { S.pastOpen = rec.dataset.rec; render(); scrollTo(0, 0); return; }
  const a = e.target.closest('[data-act]');
  if (!a) return;
  const card = a.closest('.card');
  switch (a.dataset.act) {
    case 'done': return setDone(card.dataset.id, true, card);
    case 'undo': return setDone(card.dataset.id, false);
    case 'toggle': if (!e.target.closest('a')) card.classList.toggle('open'); return;
    case 'showdone': S.showDone = !S.showDone; return render();
    case 'pastback': S.pastOpen = null; return render();
  }
});
$('#refresh').onclick = () => load();
$('#fab').onclick = openSheet;
$('#shade').onclick = closeSheet;
$('#fCancel').onclick = closeSheet;
$('#fSave').onclick = save;
$('#fTitle').addEventListener('input', e => ($('#fSave').disabled = !e.target.value.trim()));
document.addEventListener('visibilitychange', () => { if (!document.hidden && S.loaded) load(true); });

(async () => {
  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => { });
  render();
  if (DEMO) return load();
  try { await Auth.handleRedirect(); } catch (e) { return renderSignin(e.message); }
  if (!CFG.clientId || !Auth.signedIn()) return renderSignin();
  load();
})();
