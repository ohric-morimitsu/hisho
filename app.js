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
  docList: '秘書の資料', // 資料の棚(2026-12-01 追加)。資料そのものはOneDriveに置き、ここには名前・要点・場所だけを入れる
  // 資料の棚のファイル(2026-12-01 追加)。Claude がパソコンで書き、OneDriveで同期されたものをアプリが読む(Chromeを使わずに棚へ入れるため)
  // drive は共通フォルダ(オーリックAI_共通)がある場所、base はそのフォルダまでの道筋、file は棚のファイル
  shelf: {
    'morimitsu@ohric.jp': {
      drive: 'b!pmdq4yCDq0yy1wy6Faj12hn_uvN_ppZAl73tHWLpSP3mk1XiUEVNRqiXUtC-wrde',
      base: 'デスクトップ/オーリックAI_共通/',
      file: '01_秘書/森光/秘書ToDo連携/資料の棚.json',
    },
  },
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
  const r = { id: String(f.id), day: dayOf(f.Day), title: f.Title || '', mod: f._mod || null };
  REC_TEXT.forEach(k => (r[k] = plain(f[k]).trim()));
  ['NSched', 'NTodo', 'NMail', 'NCheck', 'NDraft'].forEach(k => (r[k] = f[k] == null ? null : Math.round(f[k])));
  return r;
};
// 資料の棚:プロジェクト(進行中→終了)と、定期の報告(週報・月報)
const SHELVES = ['プロジェクト', '週報', '月報', 'アプリ検討', 'その他'];
// アプリ検討の段階(2026-12-11 v30):棚のファイルの stage に書く。左から順に進む
const STAGES = ['案だけ', '試作あり', '本運用の判断待ち', '使っている'];
const DOC_FIELDS = 'Title,Shelf,Project,State,Day,Points,Think,DriveId,ItemId,Place';
const normDoc = f => ({
  id: String(f.id), title: f.Title || '', shelf: SHELVES.includes(f.Shelf) ? f.Shelf : 'その他', project: f.Project || '',
  state: f.State === '終了' ? '終了' : '進行中', day: dayOf(f.Day), points: plain(f.Points).trim(), think: plain(f.Think).trim(),
  driveId: f.DriveId || '', itemId: f.ItemId || '', place: f.Place || '',
});
const OK_MARK = '#ok:'; // 月報の総まとめで「数字を確かめた版」の印の行(Place='#ok:19'。v34)
const STATE_MARK = '#state'; // リスト「秘書の資料」で、プロジェクトの終了・再開を覚えておく行(Place にこの印)
const encPath = p => String(p).split('/').map(encodeURIComponent).join('/');
// 本人のOneDriveの、AIで作った資料の置き場所(この下を <分類>/YYYYMMDD_件名/ に分ける。2026-12-03)
const AI_ROOT = 'デスクトップ/99.森光専用（非公開）/12.AI作成資料';
// 棚のファイルの1件 → 画面で使う形
const normShelf = (x, sh) => ({
  id: 'f:' + (x.shelf === 'アプリ検討' ? 'app:' : '') + (x.path || x.title), title: x.title || '', shelf: SHELVES.includes(x.shelf) ? x.shelf : 'その他', project: x.project || '',
  state: x.state === '終了' ? '終了' : '進行中', day: x.day || null, points: x.points || '', think: x.think || '',
  stage: STAGES.includes(x.stage) ? x.stage : '', also: Array.isArray(x.also) ? x.also : [],
  // drive が "me" の資料は本人のOneDrive(一番上からの path。例:デスクトップ/99.森光専用（非公開）/12.AI作成資料/…)。2026-12-02 追加
  // アプリ検討は、まだ資料の無い案もあるので path が空でもよい(v30)
  ...(!x.path ? { driveId: '', itemPath: '', place: '' }
    : x.drive === 'me'
    ? { driveId: 'me', itemPath: x.path, place: x.path.replace(/^デスクトップ\//, '') }
    : { driveId: sh.drive, itemPath: sh.base + x.path, place: 'オーリックAI_共通/' + x.path }),
});
// 月報の総まとめを画面で使う形にする(id は 'sum' に固定。開いている画面が版の更新で迷子にならないように)
const sumDoc = (path, ver, day, vers) => ({
  id: 'sum', summary: true, ver, title: '月報 総まとめ', shelf: '月報', project: '', state: '進行中', day, points: '', think: '',
  driveId: 'me', itemPath: path, place: path.replace(/^デスクトップ\//, ''),
  vers: vers || [], // フォルダにある版(新しい順)。確認済みの前の版へ切り替えるのに使う(v34)
});
// 役員用「本社・資金・予想」を画面で使う形にする(id は 'fund' に固定。v36)。月報と同じく画面いっぱいで開く
const fundDoc = (path, ym, ver, day) => ({
  id: 'fund', full: true, ver, ym, title: '本社・資金・予想', shelf: '月報', project: '', state: '進行中', day, points: '', think: '',
  driveId: 'me', itemPath: path, place: path.replace(/^デスクトップ\//, ''),
});

// 月報の取締役用(v38)。id は 'sumb' に固定。資金の資料と同じく画面いっぱいで開く
const boardDoc = (path, ver, day) => ({
  id: 'sumb', full: true, board: true, ver, title: '月報 取締役用', shelf: '月報', project: '', state: '進行中', day, points: '', think: '',
  driveId: 'me', itemPath: path, place: path.replace(/^デスクトップ\//, ''),
});
// 月報の知らせ(v38):月報の道具が書く「月報の知らせ.json」(数字は入っていない)。段階と月、開くファイルの名前だけ
const newsKey = n => n ? [n['段階'], n['月'], n['作成']].join('|') : '';
const newsSeen = () => ls.get('mnSeen') === newsKey(S.monNews);
const newsText = n => n['段階'] === '損益の確定' ? `${n['月']}の損益が確定しました` : `${n['月']}の${n['段階']}が入りました`;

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
    return { sid: site.id, todo: by(CFG.todoList), rec: by(CFG.recList), docs: by(CFG.docList), me: ls.get('me') };
  },
  // 資料の棚(「秘書の資料」)が無ければ作る。ToDo・記録のリストには触らない
  async ensureDocs() {
    const ids = await this.ids();
    if (ids.docs) return ids;
    const txt = (name, multi) => ({ name, text: multi ? { allowMultipleLines: true, linesForEditing: 6 } : {} });
    await this.g(`/sites/${ids.sid}/lists`, {
      method: 'POST', body: JSON.stringify({
        displayName: CFG.docList, list: { template: 'genericList' }, columns: [
          { name: 'Shelf', choice: { choices: SHELVES } }, txt('Project'), { name: 'State', choice: { choices: ['進行中', '終了'] } },
          { name: 'Day', dateTime: { format: 'dateOnly' } }, txt('Points', true), txt('Think', true), txt('DriveId'), txt('ItemId'), txt('Place'),
        ],
      }),
    });
    ls.set('ids', null);
    return this.ids();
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
    return out.map(x => ({ ...x.fields, id: x.id, _mod: x.lastModifiedDateTime || null })); // _mod:行を最後に直した時刻(v34。朝のまとめの更新時刻に使う)
  },
  async load() {
    // 資料の棚が無くても、ToDo・記録はいつもどおり出す(棚はアプリの権限では作れないことがあるため)
    let ids = await this.ids();
    if (!ids.docs) { ls.set('ids', null); ids = await this.ids(); }
    const [t, r, d, f, sm] = await Promise.all([
      this.all(ids.todo, 'Title,Kind,Due,Note,Source,Link,Added,Done,DoneAt'),
      ids.rec ? this.all(ids.rec, ['Title', 'Day', ...REC_TEXT, 'NSched', 'NTodo', 'NMail', 'NCheck', 'NDraft'].join(',')) : [],
      ids.docs ? this.all(ids.docs, DOC_FIELDS) : [],
      this.shelfFile().catch(() => null), // 棚のファイルが読めない時も、ほかはいつもどおり出す
      this.summary().catch(() => null), // 月報の総まとめ(いちばん新しい版)。見つからない時は出さない(v29)
    ]);
    const rows = d.map(normDoc);
    const stateRows = rows.filter(x => x.place === STATE_MARK);
    const fileDocs = f || [];
    const inFile = new Set(fileDocs.map(x => x.place).filter(Boolean)); // 場所の無い案(アプリ検討)で、リストの行を消さないように
    // 棚のファイルにある資料は、リストに同じものがあってもファイルのほうを使う
    // 「見送る」にした新着の印の行(Place='#skip:…')は棚に出さない(inbox.js が使う)
    const skips = rows.filter(x => x.place.startsWith('#skip:')).map(x => x.place.slice(6));
    const docs = [...rows.filter(x => x.place !== STATE_MARK && !x.place.startsWith('#skip:') && !x.place.startsWith(OK_MARK) && !inFile.has(x.place)), ...fileDocs];
    const okVers = rows.filter(x => x.place.startsWith(OK_MARK)).map(x => ({ v: +x.place.slice(OK_MARK.length), day: x.day, id: x.id })).filter(x => x.v > 0);
    Inbox.skips = new Set(skips);
    Inbox.skipRows = rows.filter(x => x.place.startsWith('#skip:')).sort(byDay); // 過去の記録の「見送った資料」(v18)
    // アプリで「終了にする/戻す」を押したプロジェクトは、その記録を優先する
    const st = new Map(stateRows.map(x => [x.project, x]));
    docs.forEach(x => { const s = st.get(x.project); if (s && x.shelf === 'プロジェクト') x.state = s.state; });
    if (sm) docs.push(...sm);
    return { todos: t.map(normTodo), recs: r.map(normRec), docs, stateRows, okVers };
  },
  // 月報の総まとめ(2026-12-11 v29):12.AI作成資料 の「月報（売上…」フォルダから、月報_総まとめ_vN.html のいちばん大きい N を選ぶ。
  // 棚に登録しなくても、新しい版を置けば自動でそれが開く
  async summary() {
    const own = await this.ownDrive();
    const kidsOf = async p => ((await this.g(`/drives/${own}/root:/${encPath(p)}:/children?$select=name,folder&$top=200`)).value || []).filter(k => k.folder);
    const isSum = n => /月報[（(]売上/.test(n);
    // v32:「4.月報作成用（森光）…/6.月報（売上・損益・資金）」のように1段下にあっても探す
    let dir = null;
    const top = await kidsOf(AI_ROOT);
    const hit = top.find(k => isSum(k.name));
    if (hit) dir = AI_ROOT + '/' + hit.name;
    else {
      for (const k of top.filter(k => /月報/.test(k.name))) {
        const sub = (await kidsOf(AI_ROOT + '/' + k.name)).find(s => isSum(s.name));
        if (sub) { dir = AI_ROOT + '/' + k.name + '/' + sub.name; break; }
      }
    }
    if (!dir) return null;
    const fs = (await this.g(`/drives/${own}/root:/${encPath(dir)}:/children?$select=name,file,lastModifiedDateTime&$top=200`)).value || [];
    let best = null, bv = -1;
    const vers = [];
    fs.forEach(x => {
      const m = x.file && x.name.match(/^月報_総まとめ_v(\d+)\.html$/); if (!m) return;
      vers.push({ v: +m[1], day: jstDay(Date.parse(x.lastModifiedDateTime)) });
      if (+m[1] > bv) { bv = +m[1]; best = x; }
    });
    const out = best ? [sumDoc(dir + '/' + best.name, bv, jstDay(Date.parse(best.lastModifiedDateTime)), vers.sort((a, b) => b.v - a.v))] : [];
    // 取締役用(v38):月報_総まとめ_部門長と取締役_vN.html のいちばん大きい N
    // v39(2026-12-23):取締役用は となりの「20_経営月報_役員用」に移った。そこも探し、大きい N を選ぶ(旧の場所に残っていても新しい方)
    let bb = null, bbv = -1, bdir = dir, yd = null;
    const pickB = (list, d) => list.forEach(x => { const m = x.file && x.name.match(/^月報_総まとめ_部門長と取締役_v(\d+)\.html$/); if (m && +m[1] > bbv) { bbv = +m[1]; bb = x; bdir = d; } });
    pickB(fs, dir);
    try {
      const parent = dir.slice(0, dir.lastIndexOf('/'));
      const yk = (await kidsOf(parent)).find(k => /役員用/.test(k.name));
      if (yk) {
        yd = parent + '/' + yk.name;
        pickB((await this.g(`/drives/${own}/root:/${encPath(yd)}:/children?$select=name,file,lastModifiedDateTime&$top=200`)).value || [], yd);
      }
    } catch (e) { if (e instanceof NeedLogin) throw e; }
    if (bb) out.push(boardDoc(bdir + '/' + bb.name, bbv, jstDay(Date.parse(bb.lastModifiedDateTime))));
    // 月報の知らせ(v38)。読めない時は出さない
    S.monNews = null;
    try {
      const nf = fs.find(x => x.file && x.name === '月報の知らせ.json');
      if (nf) {
        const j = await this.g(`/drives/${own}/root:/${encPath(dir + '/' + nf.name)}`);
        const r = await fetch(j['@microsoft.graph.downloadUrl'], { cache: 'no-store' });
        if (r.ok) S.monNews = await r.json();
      }
    } catch (e) { if (e instanceof NeedLogin) throw e; }
    // 役員用(v36):同じフォルダの「00_全社…」から、本社・資金・予想_YYYYMM_vN.html の いちばん新しい月の、いちばん大きい N を選ぶ
    // v40(2026-12-23):「00_全社…」は 20_経営月報_役員用 の中に移った。役員用 → 月報のフォルダ の順に探す
    try {
      let c = null, cd = null;
      for (const base of [yd, dir].filter(Boolean)) {
        const sub = (await kidsOf(base)).find(k => /^00_全社/.test(k.name));
        if (!sub) continue;
        const fl = (await this.g(`/drives/${own}/root:/${encPath(base + '/' + sub.name)}:/children?$select=name,file,lastModifiedDateTime&$top=200`)).value || [];
        c = fl.map(x => ({ x, m: x.file && x.name.match(/^本社・資金・予想_(\d{6})_v(\d+)\.html$/) })).filter(o => o.m).sort((a, b) => b.m[1] - a.m[1] || b.m[2] - a.m[2])[0];
        if (c) { cd = base + '/' + sub.name; break; }
      }
      if (c) out.push(fundDoc(cd + '/' + c.x.name, c.m[1], +c.m[2], jstDay(Date.parse(c.x.lastModifiedDateTime))));
    } catch (e) { if (e instanceof NeedLogin) throw e; } // 役員用が読めない時も、月報はいつもどおり出す
    return out;
  },
  // 棚のファイル(資料の棚.json)を読む。サインインした人の分が無ければ空
  async shelfFile() {
    const sh = CFG.shelf[ls.get('me')];
    if (!sh) return [];
    const j = await this.g(`/drives/${sh.drive}/root:/${encPath(sh.base + sh.file)}`);
    const r = await fetch(j['@microsoft.graph.downloadUrl'], { cache: 'no-store' });
    if (!r.ok) throw new Error('棚のファイルを読めませんでした');
    return ((await r.json()).docs || []).filter(x => x.title && (x.path || x.shelf === 'アプリ検討')).map(x => normShelf(x, sh));
  },
  // プロジェクトを終了にする/進行中に戻す。リストに「状態の行」を1つ持ち、そこに書く
  async setProjectState(docs, state, project) {
    const { sid, docs: lid } = await this.ids();
    if (!lid) throw new Error('リスト「秘書の資料」がありません');
    const cur = (S.stateRows || []).find(x => x.project === project);
    if (cur) {
      await this.g(`/sites/${sid}/lists/${lid}/items/${cur.id}/fields`, { method: 'PATCH', body: JSON.stringify({ State: state }) });
      cur.state = state;
    } else {
      const j = await this.g(`/sites/${sid}/lists/${lid}/items`, { method: 'POST', body: JSON.stringify({ fields: { Title: '状態:' + project, Shelf: 'その他', Project: project, State: state, Place: STATE_MARK } }) });
      (S.stateRows = S.stateRows || []).push({ id: String(j.id), project, state, place: STATE_MARK });
    }
  },
  // 資料の中身(OneDriveのHTML)を読む。サインインした本人が開ける資料だけが読める
  // 本人のOneDriveのドライブ番号(/me/drive はこのアプリの許可では読めないので、本人のサイトから引く)
  async ownDrive() {
    if (!this._own) this._own = (await this.g(`/sites/${CFG.spHost}:${Auth.sitePath()}:/drive?$select=id`)).id;
    return this._own;
  },
  // ---- 資料のフォルダ(2026-12-03 v23)----
  // 資料の driveItem(場所つき)を引く
  async itemOf(d) {
    if (!d.driveId || (!d.itemId && !d.itemPath)) throw new Error('資料の場所が登録されていません');
    const drive = d.driveId === 'me' ? await this.ownDrive() : d.driveId;
    const sel = '?$select=id,name,parentReference';
    try { return { drive, it: await this.g((d.itemPath ? `/drives/${drive}/root:/${encPath(d.itemPath)}` : `/drives/${drive}/items/${d.itemId}`) + sel) }; }
    catch (e) {
      if (!/\(404\)/.test(e.message || '')) throw e;
      const f = await this.relocate(d);
      if (!f) throw e;
      return { drive: f.drive, it: await this.g(`/drives/${f.drive}/items/${f.id}` + sel) };
    }
  },
  // 資料がフォルダごと別の場所へ移されて見つからない時(404)、同じ名前のファイルを探す(2026-12-03 v24)
  // 本人のOneDrive → 登録されたドライブ の順。同じ名前で、場所の終わりのフォルダ名も同じものを選ぶ。リストの行は直さない(v34。画面で知らせて、本人が押した時だけ fixPlace で直す)
  async relocate(d) {
    if (d._moved) return d._moved;
    const name = (d.itemPath || d.place || '').split('/').pop();
    if (!name || !/\.\w+$/.test(name)) return null;
    const dirs = (d.itemPath || d.place).split('/').slice(0, -1);
    const own = await this.ownDrive();
    const drives = [...new Set([own, d.driveId === 'me' ? own : d.driveId])];
    for (const drive of drives) {
      let hits;
      try { hits = (await this.g(`/drives/${drive}/root/search(q='${encodeURIComponent(name.replace(/'/g, "''"))}')?$top=50&$select=id,name,parentReference`)).value || []; }
      catch (e) { if (e instanceof NeedLogin) throw e; continue; }
      hits = hits.filter(h => h.name === name);
      if (!hits.length) continue;
      // 検索結果には場所が付かないことがあるので、1件ずつ聞き直して、元の場所と終わりのフォルダ名が多く重なるものを選ぶ
      let best = null, bestN = -1;
      for (const h of hits.slice(0, 5)) {
        let p = h.parentReference && h.parentReference.path;
        if (!p) try { p = (await this.g(`/drives/${drive}/items/${h.id}?$select=parentReference`)).parentReference.path; } catch { p = ''; }
        const hd = decodeURIComponent(String(p || '').replace(/^\/drives?(\/[^/]+)?\/root:\/?/, '')).split('/');
        let n = 0;
        while (n < dirs.length && n < hd.length && dirs[dirs.length - 1 - n] === hd[hd.length - 1 - n]) n++;
        if (n > bestN) { bestN = n; best = { drive, id: h.id, path: hd.join('/') + '/' + name }; }
      }
      if (best) {
        // v34:見つけた場所を黙って登録しない。開いた画面で知らせ、本人が「この場所を登録する」を押した時だけ直す(fixPlace)
        best.count = hits.length;
        best.canFix = /^\d+$/.test(String(d.id)) && !d.itemPath && !d.summary && !d.full; // リスト「秘書の資料」の行だけ直せる
        d._moved = best;
        return best;
      }
    }
    return null;
  },
  // 資料の入ったフォルダを、OneDrive(ブラウザ)で開く場所
  async folderUrl(d) {
    const { drive, it } = await this.itemOf(d);
    const p = await this.g(`/drives/${drive}/items/${it.parentReference.id}?$select=webUrl`);
    return p.webUrl;
  },
  // 終了の時に動かすフォルダ:本人のOneDriveの 12.AI作成資料/<分類>/YYYYMMDD_件名/(終了済みは <分類>/_終了/YYYYMMDD_件名/)
  // 12.AI作成資料 のすぐ下のフォルダ(月報・アプリ・資金繰り表など)は対象外
  async foldersOf(docs) {
    const own = await this.ownDrive();
    const out = new Map();
    for (const d of docs) {
      try {
        const { drive, it } = await this.itemOf(d);
        if (drive !== own) continue;
        const full = decodeURIComponent(String(it.parentReference.path || '').replace(/^\/drives?(\/[^/]+)?\/root:\/?/, ''));
        if (!full.startsWith(AI_ROOT + '/')) continue;
        const seg = full.slice(AI_ROOT.length + 1).split('/');
        const cat = seg[0];
        if (!cat || /^(_|20\d{6}|\d+[.．])|月報|^アプリ$/.test(cat)) continue;
        const ended = seg[1] === '_終了';
        const name = ended ? seg[2] : seg[1];
        if (!name || !/^20\d{6}/.test(name)) continue;
        const k = cat + '/' + name;
        if (!out.has(k)) out.set(k, { cat, name, ended, from: `${AI_ROOT}/${cat}/${ended ? '_終了/' : ''}${name}` });
      } catch (e) { if (e instanceof NeedLogin) throw e; }
    }
    return [...out.values()];
  },
  // フォルダを <分類>/_終了/ へ移す(toEnd=false なら <分類>/ へ戻す)。消さない。_終了 が無ければ作る
  async moveFolder(f, toEnd) {
    const drive = await this.ownDrive();
    const at = p => `/drives/${drive}/root:/${encPath(p)}`;
    const src = await this.g(at(f.from) + '?$select=id');
    let dest;
    if (toEnd) {
      try { dest = await this.g(at(`${AI_ROOT}/${f.cat}/_終了`) + '?$select=id'); }
      catch (e) {
        if (!/\(404\)/.test(e.message || '')) throw e;
        dest = await this.g(at(`${AI_ROOT}/${f.cat}`) + ':/children', { method: 'POST', body: JSON.stringify({ name: '_終了', folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }) });
      }
    } else dest = await this.g(at(`${AI_ROOT}/${f.cat}`) + '?$select=id');
    try { await this.g(`/drives/${drive}/items/${src.id}`, { method: 'PATCH', body: JSON.stringify({ parentReference: { id: dest.id } }) }); }
    catch (e) { if (/\(409\)/.test(e.message || '')) throw new Error(`移す先に同じ名前のフォルダがあります(${f.name})`); throw e; }
    return `${AI_ROOT}/${f.cat}/${toEnd ? '_終了/' : ''}${f.name}`;
  },
  // 移した後に、棚のファイルの path と、リストの Place を新しい場所に直す
  async fixPaths(from, to) {
    const a = from.replace(/^デスクトップ\//, '') + '/', b = to.replace(/^デスクトップ\//, '') + '/';
    const sh = CFG.shelf[ls.get('me')];
    if (sh) {
      const j = await this.g(`/drives/${sh.drive}/root:/${encPath(sh.base + sh.file)}`);
      const r = await fetch(j['@microsoft.graph.downloadUrl'], { cache: 'no-store' });
      if (!r.ok) throw new Error('棚のファイルを読めませんでした');
      const shelf = await r.json();
      let n = 0;
      (shelf.docs || []).forEach(x => { if (x.drive === 'me' && x.path && x.path.startsWith(from + '/')) { x.path = to + x.path.slice(from.length); n++; } });
      if (n) await this.g(`/drives/${sh.drive}/root:/${encPath(sh.base + sh.file)}:/content`, { method: 'PUT', body: JSON.stringify(shelf, null, 2) });
    }
    const { sid, docs: lid } = await this.ids();
    for (const x of S.docs) {
      if (!x.place || !x.place.startsWith(a)) continue;
      const np = b + x.place.slice(a.length);
      if (!String(x.id).startsWith('f:') && lid) await this.g(`/sites/${sid}/lists/${lid}/items/${x.id}/fields`, { method: 'PATCH', body: JSON.stringify({ Place: np }) });
      x.place = np;
      if (x.itemPath && x.driveId === 'me') x.itemPath = to + x.itemPath.slice(from.length);
      docCache.delete(x.id);
    }
  },
  async content(d) {
    if (!d.driveId || (!d.itemId && !d.itemPath)) throw new Error('資料の場所が登録されていません');
    const drive = d.driveId === 'me' ? await this.ownDrive() : d.driveId;
    let j;
    try { j = await this.g(d.itemPath ? `/drives/${drive}/root:/${encPath(d.itemPath)}` : `/drives/${drive}/items/${d.itemId}`); }
    catch (e) {
      // 見つからない(フォルダごと移された)時は、同じ名前のファイルを探して開く(v24)
      if (!/\(404\)/.test(e.message || '')) throw e;
      const f = await this.relocate(d);
      if (!f) throw new Error('資料が元の場所にありません(移動か削除された可能性があります)');
      j = await this.g(`/drives/${f.drive}/items/${f.id}`);
    }
    const url = j['@microsoft.graph.downloadUrl'];
    if (!url) throw new Error('資料を開けませんでした');
    const r = await fetch(url);
    if (!r.ok) throw new Error('資料を開けませんでした(' + r.status + ')');
    return r.text();
  },
  // 月報の総まとめの版に「数字を確かめた」印を付ける(v34)。リスト「秘書の資料」に印の行を1つ足す(消す仕組みは無い)
  async markOk(ver) {
    const { sid, docs } = await this.ids();
    if (!docs) throw new Error('リスト「秘書の資料」がありません');
    const j = await this.g(`/sites/${sid}/lists/${docs}/items`, { method: 'POST', body: JSON.stringify({ fields: { Title: '確認済み:月報 総まとめ v' + ver, Shelf: 'その他', State: '進行中', Day: today() + 'T00:00:00Z', Place: OK_MARK + ver } }) });
    return String(j.id);
  },
  // 探し直して見つけた場所を、本人が押した時だけ登録する(v34。前は relocate が黙って直していた)
  async fixPlace(d) {
    const b = d._moved; if (!b || !b.canFix) return;
    const { sid, docs: lid } = await this.ids();
    const place = b.path.replace(/^デスクトップ\//, '');
    await this.g(`/sites/${sid}/lists/${lid}/items/${d.id}/fields`, { method: 'PATCH', body: JSON.stringify({ DriveId: b.drive, ItemId: b.id, Place: place }) });
    d.driveId = b.drive; d.itemId = b.id; d.place = place; d._moved = null;
  },
  // 資料を棚に足す(Claude が登録に使う。画面には足すボタンを出さない)
  async addDoc(x) {
    const { sid, docs } = await this.ensureDocs();
    const fields = { Title: x.title, Shelf: x.shelf, Project: x.project || '', State: x.state || '進行中', Points: x.points || '', Think: x.think || '', DriveId: x.driveId, ItemId: x.itemId, Place: x.place || '' };
    if (x.day) fields.Day = x.day + 'T00:00:00Z';
    const j = await this.g(`/sites/${sid}/lists/${docs}/items`, { method: 'POST', body: JSON.stringify({ fields }) });
    return String(j.id);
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
  const oks = [{ v: 8, day: d(-2), id: 'ok8' }]; const fixed = new Set(); // 確認済みの版・登録し直した資料(v34)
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
  // ?demo&many:本物に近い量で確かめる(v35。確認29・判断8・期限5・至急2・送信待ち2。長い文も入れる)
  if (new URLSearchParams(location.search).has('many')) {
    const mk = (kind, n, due) => Array.from({ length: n }, (_, i) => ({ id: 'm' + kind + i, kind, due: due ? due(i) : null,
      title: `${kind}の見本 ${i + 1}:` + '資料を見て、店長に見せる前に2点を確かめる'.repeat(i % 3 === 0 ? 2 : 1),
      note: '見本の補足。'.repeat(8 + (i % 5) * 6), source: '秘書(見本)', link: '', added: d(-(i * 2 + (kind === '確認' ? 3 : 0))), done: false, doneAt: null }));
    todos.length = 0;
    todos.push(...mk('至急', 2), ...mk('期限', 5, i => d(i - 1)), ...mk('判断', 8), ...mk('送信待ち', 2), ...mk('確認', 29));
  }
  todos.push({ id: '50', title: '先週の打ち合わせメモを共有する', kind: '確認', due: null, note: '', source: '', link: '', added: d(-3), done: true, doneAt: new Date().toISOString() });
  const rec = (k, lead, nm = [3, 5, 4, 6, 4, 5, 2][k] ?? 1) => ({
    id: String(k), day: d(-k), title: fmtDay(d(-k)) + 'のまとめ', Lead: lead,
    Schedule: '10:00 社内の定例会議\n14:00 来客(打ち合わせ)\n23:30 見本の遅い予定', Todo: '至急の見積の確認\n請求書の承認', Mail: '取引先Aからの問い合わせ(2日前)',
    Check: '備品の購入を進めるか', Drafts: '取引先Bへの返信', Moves: '研修資料:たたき台ができた', Paused: '研修資料づくり —— 図の直し待ち',
    Advice: '午前中に至急の見積を片付けると、午後が楽になります。', PhoneSync: '完了1件・追加0件', mod: new Date(Date.now() - k * 24 * H - 2 * H).toISOString(),
    NSched: 2, NTodo: 2, NMail: nm, NCheck: 1, NDraft: 1,
  });
  // ?demo&old:今日のまとめが無い時の見え方を確かめる(v34)
  const recs = [...(new URLSearchParams(location.search).has('old') ? [] : [rec(0, '今日は至急の見積と、月末の請求書の承認が中心です。')]), rec(1, '定例会議の準備と、研修資料のたたき台。'), rec(2, '休み明け。返していないメールが3件あります。'), rec(3, '見本の朝。'), rec(4, '見本の朝。'), rec(5, '見本の朝。')];
  const doc = (id, shelf, project, state, day, title, points, think) => ({ id: String(id), shelf, project, state, day: d(day), title, points, think, driveId: 'demo', itemId: String(id), place: '共有フォルダ(見本)' });
  const docs = [
    doc(201, 'プロジェクト', '研修の作り直し', '進行中', 0, '研修資料 たたき台(第2版)', '新人向けを3回に分けた\n実習の時間を倍にした', '実習の講師を誰にするか\n来月の会議で決める'),
    doc(202, 'プロジェクト', '研修の作り直し', '進行中', -7, '研修資料 たたき台(第1版)', '今の研修の課題を5つに整理', ''),
    doc(203, 'プロジェクト', '備品の入れ替え', '進行中', -3, '備品 2社の見積の比べ', 'A社のほうが保守が手厚い', 'どちらにするか決める'),
    doc(204, '週報', '', '進行中', -1, '週報(見本)', '今週の動きを3行で', ''),
    doc(205, '月報', '', '進行中', -20, '月報(見本)', '先月の数字のまとめ', ''),
    doc(206, 'プロジェクト', '展示会の出展', '終了', -40, '展示会 ふり返り', '来場は予定どおり', ''),
    sumDoc('デスクトップ/見本/月報_総まとめ_v9.html', 9, d(0), [{ v: 9, day: d(0) }, { v: 8, day: d(-3) }, { v: 7, day: d(-9) }]),
    fundDoc('デスクトップ/見本/本社・資金・予想_202610_v3.html', '202610', 3, d(0)),
    boardDoc('デスクトップ/見本/月報_総まとめ_部門長と取締役_v4.html', 4, d(0)),
    doc(209, 'その他', '', '進行中', -5, '見本:置き場所が変わった資料', '元の場所に無い時の知らせを確かめる', ''),
    { ...doc(207, 'アプリ検討', '', '進行中', -2, '見本:研修をスマホで', '教材を章ごとに読み、確認テストに答える', '誰が使うか'), stage: '試作あり', also: ['見本の資料A', '見本の資料B'] },
    { ...doc(208, 'アプリ検討', '', '進行中', -9, '見本:出張の段取り', '経路・宿・予定をまとめる', '既にあるサービスで足りないか'), stage: '案だけ', driveId: '', itemId: '', place: '' },
  ];
  const sample = t => `<!doctype html><meta charset="utf-8"><title>${t}</title><style>body{font-family:sans-serif;background:#e4e4e4;margin:0}.page{width:210mm;min-height:120mm;margin:10mm auto;background:#fff;padding:12mm 14mm}h1{border-left:3mm solid #c40e24;padding-left:4mm}</style><div class="page"><h1>${t}</h1><p>ここに資料(A4のHTML)がそのまま出ます。これは見本です。</p><p><a href="https://example.com">外のリンクは新しいタブで開きます</a></p></div>`;
  // 総まとめの見本:スクリプトで描き、押すと画面いっぱいの窓(position:fixed)が出る形
  const sampleSum = `<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>月報 総まとめ(見本)</title><style>body{font-family:sans-serif;margin:0;padding:12px;background:#f6f5f2}.c{background:#fff;border-radius:12px;padding:14px;margin:10px 0;height:180px}#m{display:none;position:fixed;inset:0;background:rgba(0,0,0,.5)}#m div{background:#fff;margin:10vh 16px;padding:20px;border-radius:12px}</style><h1 id="h"></h1><div id="cs"></div><div id="m"><div>くわしい中身(見本)<br><button onclick="m.style.display='none'">閉じる</button></div></div><script>h.textContent='月報 総まとめ(見本) 幅'+innerWidth;for(let i=1;i<=8;i++){const c=document.createElement('div');c.className='c';c.innerHTML='カード'+i+' <button>くわしく</button>';c.querySelector('button').onclick=()=>m.style.display='block';cs.appendChild(c);}<\/script>`;
  return {
    async load() { await new Promise(r => setTimeout(r, 250)); S.monNews = { '段階': '売上の速報', '月': '11月', '確定月': '10月', '作成': today() + 'T08:51' }; return { todos: todos.map(x => ({ ...x })), recs, docs: docs.map(x => ({ ...x })), okVers: oks.map(x => ({ ...x })) }; },
    async markOk(ver) { oks.push({ v: ver, day: today(), id: 'ok' + ver }); return 'ok' + ver; },
    async fixPlace(x) { fixed.add(x.id); x._moved = null; },
    async setProjectState(list, state) { list.forEach(x => { const o = docs.find(y => y.id === x.id); if (o) o.state = state; }); },
    async content(x) {
      await new Promise(r => setTimeout(r, 200));
      if (x.id === '209' && !fixed.has(x.id)) x._moved = { drive: 'demo', id: 'x', path: 'デスクトップ/見本/新しい場所/置き場所が変わった資料.html', count: 2, canFix: true };
      return x.board ? sampleSum.replaceAll('月報 総まとめ', '月報 取締役用') : x.full ? sampleSum.replaceAll('月報 総まとめ', '本社・資金・予想') : x.summary ? sampleSum.replace("'月報 総まとめ(見本) 幅'", "'月報 総まとめ(見本) v" + x.ver + " 幅'") : sample(x.title);
    },
    async setDone(id, done) { const t = todos.find(x => x.id === id); t.done = done; t.doneAt = done ? new Date().toISOString() : null; },
    async add(t) { const id = String(++n); todos.push({ id, ...t, source: 'スマホで追加', link: '', added: today(), done: false, doneAt: null }); return id; },
  };
})();
const Store = DEMO ? Demo : Graph;

// ---------- 画面 ----------
// 線画のアイコン(v35。絵文字をやめて、同じ太さの線にそろえる)
const svgI = (d, s = 24) => `<svg class="li" width="${s}" height="${s}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${d}</svg>`;
const IC = {
  talk: svgI('<path d="M5 6.5A2.5 2.5 0 0 1 7.5 4h9A2.5 2.5 0 0 1 19 6.5v6a2.5 2.5 0 0 1-2.5 2.5H11l-4 3.5V15h0a2 2 0 0 1-2-2z"/><path d="M9 9.5h6M9 12h3.5"/>'),
  chart: svgI('<path d="M4 20h16"/><path d="M7 16v-5M12 16V7M17 16v-3"/>'),
  board: svgI('<path d="M4 9.5 12 5l8 4.5"/><path d="M6 10v7M10 10v7M14 10v7M18 10v7"/><path d="M4 19.5h16"/>'),
  folder: svgI('<path d="M4 7.5A2.5 2.5 0 0 1 6.5 5H10l2 2.5h5.5A2.5 2.5 0 0 1 20 10v7a2.5 2.5 0 0 1-2.5 2.5h-11A2.5 2.5 0 0 1 4 17z"/>'),
  file: svgI('<path d="M7 3.5h7l4 4v12a1 1 0 0 1-1 1H7a1 1 0 0 1-1-1v-15a1 1 0 0 1 1-1z"/><path d="M14 3.5v4h4M9 13h6M9 16.5h4"/>'),
  bolt: svgI('<path d="M13 3.5 6 13h5l-1 7.5L17 11h-5z"/>'),
  cart: svgI('<path d="M4 5h2l2 10h9l2-7H7.2"/><circle cx="9.5" cy="18.5" r="1.3"/><circle cx="16" cy="18.5" r="1.3"/>'),
  wrench: svgI('<path d="M14.5 5.5a4 4 0 0 0 4.9 4.9l-8.7 8.7a2 2 0 0 1-2.8-2.8l8.7-8.7"/><path d="M14.5 5.5 17 3l1.5 3.5L22 8l-2.6 2.4"/>'),
  shirt: svgI('<path d="M9 4 4.5 6.5 6 10l2-1v11h8V9l2 1 1.5-3.5L15 4a3 3 0 0 1-6 0z"/>'),
  tent: svgI('<path d="M12 4 3.5 19h17z"/><path d="M12 4v15M9.5 19l2.5-5 2.5 5"/>'),
  factory: svgI('<path d="M3.5 20V10l5 3V10l5 3V5h3v15z"/><path d="M3.5 20h17"/>'),
  broom: svgI('<path d="M15 3.5 11 11"/><path d="M7.5 10.5 13 13l-2 7.5c-3-1-5.5-3.5-6.5-6.5z"/>'),
  doc: svgI('<path d="M7 3.5h7l4 4v12a1 1 0 0 1-1 1H7a1 1 0 0 1-1-1v-15a1 1 0 0 1 1-1z"/><path d="M14 3.5v4h4"/>'),
  plus: svgI('<path d="M12 5v14M5 12h14"/>'),
};
const S = { tab: 'todo', filter: 'all', todos: [], recs: [], docs: [], showDone: false, pastOpen: null, stale: false, loaded: false,
  docView: null, showEnded: false, gOpen: {}, gAll: {}, schedOpen: false }; // gOpen・gAll:今日タブのまとまりを開く/すべて見る(v35)。docView: {p:'プロジェクト名'} か {d:'資料のid'}
// v35(2026-12-14 Copilot との討論の結論):ToDo は種類ごとのまとまりで出す。上から 今すぐ → 判断 → 送信待ち → 期限つき → 確認 → 報告・その他。
// 1件は1つのまとまりにだけ入る(上のまとまりが先に取る)。札は会社共通の決まりのまま使い、補足の文から推測して分けない。
// mode:full=要点+補足2行/two=要点2行+補足1行/one=要点1行。open:最初から開くか。limit:最初に出す件数(残りは「すべて見る」)
const GROUPS = [
  ['now', '今すぐ', t => t.kind === '至急' || (!!t.due && t.due <= today()), { mode: 'full', open: true, limit: 0, tag: true, sub: '至急・期限切れ・今日まで' }],
  ['判断', '判断', t => t.kind === '判断', { mode: 'two', open: true, limit: 3 }],
  ['送信待ち', '送信待ち', t => t.kind === '送信待ち', { mode: 'two', open: true, limit: 3 }],
  ['期限', '期限つき', t => t.kind === '期限' || !!t.due, { mode: 'one', open: true, limit: 3, tag: true }],
  ['確認', '確認', t => t.kind === '確認', { mode: 'one', open: false, limit: 0, age: true }],
  ['etc', '報告・その他', () => true, { mode: 'one', open: false, limit: 0, tag: true }],
];
const sortOpen = a => a.slice().sort((x, y) =>
  ORDER[x.kind] - ORDER[y.kind] || (x.due || '9999') .localeCompare(y.due || '9999') || (y.added || '').localeCompare(x.added || ''));
const open = () => S.todos.filter(t => !t.done);
// 未対応を GROUPS に振り分ける。{ now:[...], 判断:[...], ... }
function grouped(op = open()) {
  const out = {}; const left = new Set(op);
  for (const [k, , fn] of GROUPS) { out[k] = sortOpen([...left].filter(fn)); out[k].forEach(t => left.delete(t)); }
  return out;
}
function talkScope(key) {
  if (key === 'all' || !key) { const G = grouped(); return { label: '未対応ぜんぶ', list: GROUPS.flatMap(([k]) => G[k]) }; }
  const g = GROUPS.find(x => x[0] === key);
  return { label: g ? g[1] : key, list: grouped()[key] || [] };
}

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
// mode:full/two/one(上の GROUPS)。showTag:種類の札を出すか(まとまりの名前と同じ時は出さない)
function cardHtml(t, mode = 'full', showTag = true) {
  const more = [t.source && `発生元:${esc(t.source)}`, t.link && `詳細:${linkHtml(t.link)}`, t.added && `追加:${fmtDay(t.added)}`].filter(Boolean).join('<br>');
  const meta = (showTag ? `<span class="tag ${esc(t.kind)}">${esc(t.kind)}</span>` : '') + (t.done ? '' : dueHtml(t) + ageHtml(t));
  return `<div class="card k-${esc(t.kind)} m-${mode}${t.done ? ' isdone' : ''}" data-id="${esc(t.id)}">
    <div class="bar"></div>
    <div class="body" data-act="toggle">
      ${meta ? `<div class="meta">${meta}</div>` : ''}
      <div class="title">${esc(t.title)}</div>
      ${t.note ? `<div class="note">${esc(t.note)}</div>` : ''}
      ${more ? `<div class="more">${more}</div>` : ''}
    </div>
    <button class="check" data-act="${t.done ? 'undo' : 'done'}" aria-label="${t.done ? '未対応に戻す' : '完了にする'}"><span><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"><path d="m5 12.5 4.5 4.5L19 7.5"/></svg></span></button>
  </div>`;
}
// 0件の時の小さな線画(v35)
const EMPTY_ART = `<svg class="eart" width="88" height="64" viewBox="0 0 88 64" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M14 50h60"/><path d="M26 50V30a4 4 0 0 1 4-4h20a4 4 0 0 1 4 4v20"/><path d="M54 33h5a5 5 0 0 1 0 10h-5"/><path d="M33 20c0-3 3-3 3-6M41 20c0-3 3-3 3-6"/><path d="M33 39l4 4 8-8" stroke="#C40E24"/></svg>`;
const emptyHtml = (msg, art) => `<div class="empty">${art ? EMPTY_ART : '<span class="big">✓</span>'}${msg}</div>`;

// ---------- 朝のまとめ(v35:大きな日付の見出し) ----------
const nowHM = () => new Date(Date.now() + 9 * H).toISOString().slice(11, 16);
function schedLines(r) {
  return String((r && r.Schedule) || '').split(/\r?\n/).map(x => x.replace(/^\s*(?:[-・*]|\d+[.)])\s*/, '').trim()).filter(Boolean);
}
// 次の予定1件。今日のまとめの時だけ出す(前の日の予定を「次」と見せない)
function nextSched(r) {
  if (!r || r.day !== today()) return null;
  const L = schedLines(r); if (!L.length) return { none: true };
  const p2 = s2 => s2.padStart(5, '0');
  const tm = l => { const m = l.match(/(\d{1,2})[:：](\d{2})(?:\s*[〜~～\-－ー]\s*(\d{1,2})[:：](\d{2}))?/); return m ? { s: p2(m[1] + ':' + m[2]), e: m[3] ? p2(m[3] + ':' + m[4]) : null } : null; };
  const text = l => l.replace(/^\s*\d{1,2}[:：]\d{2}\s*(?:[〜~～\-－ー]\s*\d{1,2}[:：]\d{2})?\s*/, '') || l;
  const now = nowHM();
  const cur = L.find(l => { const t = tm(l); return t && t.e && t.s <= now && now < t.e; });
  if (cur) return { time: tm(cur).s, text: text(cur), n: L.length, now: true };
  const up = L.find(l => { const t = tm(l); return t && t.s >= now; });
  if (up) return { time: tm(up).s, text: text(up), n: L.length };
  const untimed = L.find(l => !tm(l));
  if (untimed) return { time: '', text: untimed, n: L.length };
  return { over: true, n: L.length };
}
function spark(vals) {
  const v = vals.filter(x => x != null);
  if (v.length < 3) return '';
  const max = Math.max(1, ...v), w = 56, h = 16, st = w / (v.length - 1);
  const pts = v.map((x, i) => `${Math.round(i * st)},${Math.round(h - 2 - (x / max) * (h - 4))}`);
  const last = pts[pts.length - 1].split(',');
  return `<svg class="spk" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" aria-hidden="true"><polyline points="${pts.join(' ')}" fill="none" stroke="#a3a09b" stroke-width="1.5" stroke-linejoin="round"/><circle cx="${last[0]}" cy="${last[1]}" r="2.2" fill="#222"/></svg>`;
}
function heroHtml(r, G) {
  const td = today();
  const big = +td.slice(8, 10), wd = WD[new Date(td + 'T00:00:00Z').getUTCDay()] + '曜日', mo = +td.slice(5, 7) + '月';
  const nx = nextSched(r);
  const lines = schedLines(r);
  const adv = r && r.Advice ? String(r.Advice).split(/\r?\n/).map(x => x.replace(/^\s*[-・*]\s*/, '').trim()).filter(Boolean)[0] : '';
  const nextH = !nx ? '' : nx.none ? `<div class="hnext"><span class="hn-l">次の予定</span><span class="hn-t">今日の予定はありません</span></div>`
    : `<button class="hnext" data-act="sched"><span class="hn-l">${nx.over ? '今日の予定' : nx.now ? 'いまの予定' : '次の予定'}</span>${nx.over ? '<span class="hn-t">今日の予定は終わりました</span>' : `<b class="hn-time">${esc(nx.time)}</b><span class="hn-t">${esc(nx.text)}</span>`}<span class="hn-n">${nx.n}件 ${S.schedOpen ? '▴' : '▾'}</span></button>
      ${S.schedOpen ? `<div class="hsched">${lines.map(l => `<div>${md(l)}</div>`).join('')}</div>` : ''}`;
  return `<section class="xhero">
    <div class="xdate"><b>${big}</b><span>${wd}<br>${mo}</span></div>
    <i class="xred"></i>
    ${r && r.day !== td ? `<div class="xold">${r.day ? fmtDay(r.day) : '前'} の朝のまとめ(今日の分はまだありません)</div>` : ''}
    <div class="xlead">${r ? md(r.Lead || r.title) : '朝のまとめはまだありません。パソコンで「おはよう」と話しかけると、ここに入ります。'}</div>
    ${nextH}
    ${adv && r && r.day === td && adv !== r.Lead ? `<div class="xadv">${md(adv)}</div>` : ''}
    ${r ? freshHtml(r, true) : ''}
  </section>`;
}
function dashHtml(r, G) {
  const rs = recsSorted();
  const nNow = G.now.length;
  const mailVals = rs.slice(0, 7).reverse().map(x => x.NMail);
  const prev = rs[1] && rs[1].NMail != null && r && r.NMail != null ? r.NMail - rs[1].NMail : null;
  const isToday = r && r.day === today();
  const diff = !r ? '' : !isToday ? `${r.day ? fmtDay(r.day) : '前'}の朝` : prev == null ? '' : prev === 0 ? '前の朝と同じ' : `前の朝より ${prev > 0 ? '+' : '−'}${Math.abs(prev)}`;
  const nx = nextSched(r);
  return `<div class="dash">
    <div class="dt${nNow ? ' alert' : ''}"><b>${nNow}</b><span>今すぐ</span><small>至急・期限</small></div>
    <div class="dt"><b>${r && r.NMail != null ? r.NMail : '–'}</b><span>未返信 ${spark(mailVals)}</span><small>${diff || '朝の時点'}</small></div>
    <div class="dt"><b>${r && r.day === today() && r.NSched != null ? r.NSched : '–'}</b><span>予定</span><small>${nx && nx.time ? '次 ' + esc(nx.time) : '今日'}</small></div>
  </div>`;
}

// 月報の知らせと開くボタン(v38)。新しい知らせは赤い点と「新」。どちらかの月報を開くと既読になる
function monNewsHtml() {
  const n = S.monNews, sum = S.docs.find(x => x.summary), brd = S.docs.find(x => x.id === 'sumb');
  if (!sum && !brd) return '';
  const nw = n && !newsSeen();
  const when = n && n['作成'] ? fmtDay(String(n['作成']).slice(0, 10)) + ' ' + String(n['作成']).slice(11, 16) : '';
  return `<section class="mnews${nw ? ' new' : ''}">
    <div class="mn-h">${nw ? '<em>新</em>' : ''}<b>月報</b> ${n ? esc(newsText(n)) : '最新の版を開けます'}</div>
    ${n ? `<small>損益は${esc(n['確定月'])}まで確定${n['段階'] === '損益の確定' ? '' : ` ・ ${esc(n['月'])}は${n['段階'] === '勤怠' ? '売上の速報と勤怠' : '売上の速報'}`}${when ? ' ・ ' + esc(when) + ' 作成' : ''}</small>` : ''}
    <div class="mn-b">${sum ? `<button data-doc="sum" data-ver="board">部長クラス向け v${sum.ver} ›</button>` : ''}${brd ? `<button data-doc="sumb" data-ver="board">取締役用 v${brd.ver} ›</button>` : ''}</div>
  </section>`;
}

// 1つのまとまり(v35)
function groupHtml(key, label, items, o) {
  if (!items.length) return '';
  const isOpen = S.gOpen[key] ?? o.open;
  const all = S.gAll[key];
  const shown = !o.limit || all ? items : items.slice(0, o.limit);
  let sub = o.sub ? `<span class="gs">${o.sub}</span>` : '';
  if (o.age) {
    const ages = items.map(ageOf).filter(a => a != null);
    const old = ages.filter(a => a >= 15).length;
    const oldest = items.map(t => t.added).filter(Boolean).sort()[0];
    sub = `<span class="gs">${old ? `<em>15日以上 ${old}件</em>` : '15日以上 0件'}${oldest ? ` ・ いちばん古い ${fmtDay(oldest)}` : ''}</span>`;
  }
  const head = `<button class="gh${isOpen ? ' on' : ''}" data-act="gopen" data-g="${esc(key)}" aria-expanded="${isOpen}"><span class="gl">${esc(label)}</span>${sub}<em class="gn">${items.length}</em><span class="gc" aria-hidden="true">›</span></button>`;
  if (!isOpen) return `<div class="grp closed k-${esc(key)}">${head}</div>`;
  return `<div class="grp k-${esc(key)}">${head}
    <div class="glist">${shown.map(t => cardHtml(t, o.mode, !!o.tag)).join('')}</div>
    ${shown.length < items.length ? `<button class="gmore" data-act="gall" data-g="${esc(key)}">すべて見る(残り${items.length - shown.length}件) ›</button>` : ''}
    ${items.length >= 4 && (all || !o.limit) ? `<button class="gtalk" data-act="talk" data-g="${esc(key)}">この${items.length}件を1件ずつ聞く ›</button>` : ''}
  </div>`;
}

// 「今日」タブ(v35)
// 上から:朝のまとめ(日付・いちばんの用件・次の予定・一言)→ 数字3つ → 1件ずつ聞く → 種類ごとのまとまり → 完了済み → そのほか
function renderTodo() {
  const op = open();
  const G = grouped(op);
  const done = S.todos.filter(t => t.done).sort((a, b) => (b.doneAt || '').localeCompare(a.doneAt || '')).slice(0, 30);
  const r = recsSorted()[0];
  const sec = keys => r ? SECTIONS.filter(([k]) => keys.includes(k) && r[k]).map(([k, l]) => `<h2 class="sec">${l}</h2><div class="box">${linesHtml(r[k])}</div>`).join('') : '';
  // 朝のまとめの残り(今日やること・未返信の中身・送信待ちの中身・動き・止まっている会話)と見える化は「そのほか」に畳む
  const advMany = r && String(r.Advice || '').split(/\r?\n/).filter(x => x.trim()).length > 1;
  const restKeys = SECTIONS.map(x => x[0]).filter(k => k !== 'Schedule' && (k !== 'Advice' || advMany));
  const rest = (r ? sec(restKeys) + (r.PhoneSync ? `<div class="foot">スマホとのそろえ:${esc(r.PhoneSync)}</div>` : '') : '') + Insight.stuckHtml(true) + Insight.aiHtml();
  const groups = GROUPS.map(([k, l, , o]) => groupHtml(k, l, G[k], o)).join('');
  return `
    ${staleHtml()}
    <div class="tday"><div class="tleft">
      ${heroHtml(r, G)}
      ${dashHtml(r, G)}
      ${monNewsHtml()}
      ${op.length ? `<button class="talkbtn" data-act="talk" data-g="all"><span class="ic">${IC.talk}</span><span><b>1件ずつ聞いて消し込む</b><small>秘書が「済みましたか？」と順に聞きます(${op.length}件)</small></span><span class="go">›</span></button>` : ''}
    </div><div class="tright">
      <h2 class="sec">ToDo(未対応) <span class="n">${op.length}</span></h2>
      ${groups || emptyHtml('未対応はありません。おつかれさまです。', true)}
      ${done.length ? `<button class="toggle" data-act="showdone">${S.showDone ? '▾' : '▸'} 完了済み(最近の${done.length}件)</button>
        ${S.showDone ? `<div class="glist">${done.map(t => cardHtml(t, 'one', true)).join('')}</div>` : ''}` : ''}
      ${rest ? `<button class="toggle" data-act="showmore">${S.showMore ? '▾' : '▸'} そのほか(今日やること・未返信メール・止まっているもの など)</button>
        ${S.showMore ? rest : ''}` : ''}
      <div class="foot">完了・追加したものは、朝の「おはよう」で ToDo.md にそろえます</div>
    </div></div>`;
}

// ---------- 対話で消し込む(2026-12-01) ----------
// 今の絞り込みの未対応を1件ずつ大きく出し、秘書が聞く。「済んだ」で完了、「まだ」で次へ。
const ASK = { 判断: '決めましたか？', 送信待ち: '送りましたか？', 確認: '確かめましたか？', 報告: '報告しましたか？' };
function startTalk(key) {
  const sc = talkScope(key);
  const ids = sc.list.map(t => t.id);
  if (!ids.length) return;
  enterSub();
  S.talk = { ids, i: 0, label: sc.label, log: [] };
  render(); scrollTo(0, 0);
}
function renderTalk() {
  const T = S.talk;
  const nDone = T.log.filter(x => x.a === 'done').length, nLater = T.log.filter(x => x.a === 'later').length;
  const head = `<div class="talkhead"><button class="back" data-act="talkend">‹ やめる</button><span>${esc(T.label)}</span></div>`;
  if (T.i >= T.ids.length) {
    return `${head}<div class="hero"><div class="d">おつかれさまでした</div><div class="lead">${T.ids.length}件を見終わりました</div></div>
      <div class="tiles"><div class="tile"><div class="v">${nDone}</div><div class="l">済んだ</div></div><div class="tile"><div class="v">${nLater}</div><div class="l">まだ</div></div><div class="tile"><div class="v">${open().length}</div><div class="l">未対応ぜんぶ</div></div></div>
      ${nDone ? '<div class="foot">完了にしたものは、朝の「おはよう」で ToDo.md の「完了」に移ります</div>' : ''}
      <div class="row" style="margin-top:18px"><button class="btn main" data-act="talkend">ToDoに戻る</button></div>`;
  }
  const t = S.todos.find(x => x.id === T.ids[T.i]);
  if (!t || t.done) { T.i++; return renderTalk(); } // ほかで完了になったものは飛ばす
  const q = ASK[t.kind] || 'これは済みましたか？';
  const more = [t.source && `発生元:${esc(t.source)}`, t.link && `詳細:${linkHtml(t.link)}`, t.added && `追加:${fmtDay(t.added)}`].filter(Boolean).join('<br>');
  const pct = Math.round(T.i / T.ids.length * 100);
  return `${head}
    <div class="prog"><i style="width:${pct}%"></i></div>
    <div class="progn">${T.i + 1} / ${T.ids.length}${nDone ? ` ・ 済んだ ${nDone}` : ''}</div>
    <div class="talkcard k-${esc(t.kind)}">
      <div class="meta"><span class="tag ${esc(t.kind)}">${esc(t.kind)}</span>${dueHtml(t)}${ageHtml(t)}</div>
      <div class="ttitle">${esc(t.title)}</div>
      ${t.note ? `<div class="tnote">${esc(t.note)}</div>` : ''}
      ${more ? `<div class="tmore">${more}</div>` : ''}
    </div>
    <div class="bubble"><span class="who">秘書</span>${esc(q)}</div>
    <div class="talkbtns">
      <button class="btn main" data-act="tdone">はい、済んだ</button>
      <button class="btn" data-act="tlater">まだ</button>
    </div>
    ${T.i > 0 ? '<button class="toggle" data-act="tprev" style="justify-content:center">‹ 1つ前に戻る</button>' : ''}`;
}
async function talkAnswer(a) {
  const T = S.talk; if (!T || T.i >= T.ids.length) return;
  if (Date.now() - (T.at || 0) < 500) return; // 2度押しで次の件まで消さない
  T.at = Date.now();
  const id = T.ids[T.i];
  T.log = T.log.filter(x => x.id !== id);
  T.log.push({ id, a });
  T.i++;
  if (a === 'done') await setDone(id, true); else render();
  scrollTo(0, 0);
}
async function talkPrev() {
  const T = S.talk; if (!T || T.i === 0) return;
  T.i--;
  const id = T.ids[T.i];
  const was = T.log.find(x => x.id === id);
  T.log = T.log.filter(x => x.id !== id);
  if (was && was.a === 'done') await setDone(id, false); else render(); // 「済んだ」を取り消して聞き直す
}

const SECTIONS = [['Schedule', '今日の予定'], ['Todo', '今日やること'], ['Mail', '返信していないメール'], ['Drafts', '送信待ち'], ['Moves', '各プロジェクトの動き'], ['Paused', '昨日まで止まっている会話'], ['Advice', '秘書から一言']];
function linesHtml(s) {
  const ls2 = String(s || '').split(/\r?\n/).map(x => x.replace(/^\s*(?:[-・*]|\d+[.)])\s*/, '').trim()).filter(Boolean);
  if (!ls2.length) return '';
  return ls2.length === 1 ? `<p>${md(ls2[0])}</p>` : `<ul>${ls2.map(x => `<li>${md(x)}</li>`).join('')}</ul>`;
}
// 朝のまとめがいつのものか(v34)。今日の分が無い時は、何日前の記録かと作り直し方を赤で出す
const hmOf = t => new Date(t + 9 * H).toISOString().slice(11, 16);
const mdhm = t => { const d = jstDay(t); return `${+d.slice(5, 7)}/${+d.slice(8, 10)} ${hmOf(t)}`; };
function freshHtml(r, live) {
  if (!live) return '';
  const td = today();
  const read = S.loadedAt ? ` ・ アプリが読んだのは ${hmOf(S.loadedAt)}` : '';
  if (r.day === td) return `<div class="fresh">今日 ${r.mod ? hmOf(Date.parse(r.mod)) + ' 更新' : '作成済み'}${read}</div>`;
  const gap = r.day ? Math.round((Date.parse(td) - Date.parse(r.day)) / 864e5) : null;
  const wd = new Date(td + 'T00:00:00Z').getUTCDay(); const off = wd === 0 || wd === 6;
  return `<div class="notice${off ? ' soft' : ''}"><b>今日(${fmtDay(td)})の朝のまとめは、まだ作られていません。</b>
    出ているのは ${r.day ? fmtDay(r.day) : '前'} の記録です${gap ? `(${gap}日前)` : ''}。${off ? '土日は自動では作りません。' : '朝の自動の更新が動いていないかもしれません。'}パソコンで「おはよう」と言うと作り直せます。${read}</div>`;
}
const staleHtml = () => (S.stale ? `<div class="banner">つながらないため、${S.loadedAt ? mdhm(S.loadedAt) + ' に' : '前に'}読み込んだ内容を出しています。</div>` : '');
// まとめの上の部分(見出しと数字)。live は「今日」タブで、今の ToDo の数を出す
function recHead(r, live) {
  const op = open();
  const nCheck = op.filter(t => t.kind === '判断' || t.kind === '確認').length;
  const nDraft = op.filter(t => t.kind === '送信待ち').length;
  // 「今日」タブでは数字を3つにしぼる(v27。判断・確認・送信待ち・未対応ぜんぶは、ToDo の絞り込みの数と同じなので出さない)
  const tiles = live ? [
    ['今日やること', r.NTodo], ['予定', r.NSched], ['未返信メール', r.NMail, r.NMail > 0],
  ] : [
    ['今日やること', r.NTodo], ['予定', r.NSched], ['未返信メール', r.NMail, r.NMail > 0],
    ['判断・確認', r.NCheck], ['送信待ち', r.NDraft],
  ];
  return `
    <div class="hero"><div class="d">${r.day ? fmtDay(r.day) : ''} の朝のまとめ</div><div class="lead">${md(r.Lead || r.title)}</div>
      ${freshHtml(r, live)}</div>
    <div class="tiles">${tiles.map(([l, v, alert, lv]) => `<div class="tile${alert ? ' alert' : ''}${lv ? ' live' : ''}"><div class="v">${v ?? '–'}</div><div class="l">${l}</div></div>`).join('')}</div>`;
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
      ${freshHtml(r, live)}</div>
    <div class="tiles">${tiles.map(([l, v, alert, lv]) => `<div class="tile${alert ? ' alert' : ''}${lv ? ' live' : ''}"><div class="v">${v ?? '–'}</div><div class="l">${l}</div></div>`).join('')}</div>
    ${live ? `<h2 class="sec">判断・確認(今の未対応) <span class="n">${jc.length}</span></h2><div class="list">${jc.map(cardHtml).join('') || emptyHtml('判断・確認はすべて済みました')}</div>` : (r.Check ? `<h2 class="sec">判断・確認</h2><div class="box">${linesHtml(r.Check)}</div>` : '')}
    ${secs}
    ${r.PhoneSync ? `<div class="foot">スマホとのそろえ:${esc(r.PhoneSync)}</div>` : ''}`;
}
const recsSorted = () => S.recs.slice().sort((a, b) => (b.day || '').localeCompare(a.day || ''));
function renderPast() {
  if (S.pastOpen) {
    const r = S.recs.find(x => x.id === S.pastOpen);
    if (r) return `<button class="back" data-act="pastback">‹ 過去の記録</button>${recBody(r, false)}`;
  }
  const rs = recsSorted();
  if (!rs.length) return emptyHtml('まだ記録がありません') + Inbox.skipListHtml();
  return `<h2 class="sec">過去の記録 <span class="n">${rs.length}</span></h2><div class="list">${rs.map(r => `
    <button class="rec" data-rec="${esc(r.id)}"><div class="d">${r.day ? fmtDay(r.day) : esc(r.title)}</div>
      <div class="lead">${esc(r.Lead)}</div>
      <div class="nums"><span>やること<b>${r.NTodo ?? '–'}</b></span><span>予定<b>${r.NSched ?? '–'}</b></span><span>未返信<b>${r.NMail ?? '–'}</b></span><span>判断・確認<b>${r.NCheck ?? '–'}</b></span></div>
    </button>`).join('')}</div>
    ${Inbox.skipListHtml()}`;
}

// ---------- 資料の棚 ----------
const byDay = (a, b) => (b.day || '').localeCompare(a.day || '') || Number(b.id) - Number(a.id);
function projects(state) {
  const m = new Map();
  S.docs.filter(x => x.shelf === 'プロジェクト' && x.state === state).forEach(x => {
    const k = x.project || '(名前なし)';
    if (!m.has(k)) m.set(k, []);
    m.get(k).push(x);
  });
  return [...m.entries()].map(([name, ds]) => ({ name, docs: ds.sort(byDay) })).sort((a, b) => byDay(a.docs[0], b.docs[0]));
}
const thinkOf = ds => (ds.find(x => x.think) || {}).think || '';
function docRow(x, showShelf) {
  return `<button class="rec doc" data-doc="${esc(x.id)}"><div class="d">${showShelf ? `<span class="tag">${esc(x.shelf)}</span> ` : ''}${esc(x.title)}</div>
    <div class="lead">${x.day ? fmtDay(x.day) : ''}${x.points ? ' ・ ' + esc(x.points.split(/\r?\n/)[0]) : ''}</div></button>`;
}
// 月報はアイコンで並べ、押すとその資料を開く(2026-12-02 v17)
const ICON_OF = [[/直売/, 'cart'], [/テック/, 'wrench'], [/ユニ[ホフ]ーム/, 'shirt'], [/レントオール/, 'tent'], [/工場/, 'factory'], [/クリーン/, 'broom'], [/奥迫/, 'chart']];
function monIcon(x) {
  const t = x.title || '';
  const name = /^月報/.test(t) ? ((t.match(/[（(]([^）)]+)[）)]/) || [])[1] || '月報').replace(/作成分$/, '') : t.split(/[\s　]/)[0];
  const m = t.match(/(\d{1,2})月/);
  const sub = /年次/.test(t) ? '年次' : m ? `${m[1]}月` : '月報';
  const g = IC[(ICON_OF.find(([re]) => re.test(t)) || [, 'doc'])[1]];
  return `<button class="ico" data-doc="${esc(x.id)}"><span class="g">${g}</span><span class="t">${esc(name)}</span><span class="s">${esc(sub)}</span></button>`;
}
function projCard(p) {
  const th = thinkOf(p.docs);
  return `<button class="rec proj" data-proj="${esc(p.name)}"><div class="d">${esc(p.name)}</div>
    ${th ? `<div class="think"><b>考えること</b>${esc(th.split(/\r?\n/).slice(0, 2).join(' / '))}</div>` : ''}
    <div class="nums"><span>資料<b>${p.docs.length}</b></span><span>最新<b>${p.docs[0].day ? fmtDay(p.docs[0].day) : '–'}</b></span></div></button>`;
}
// アプリ検討のカード(v30):名前・段階・要点の1行目・考えることの1行目
function appCard(x) {
  const th = (x.think || '').split(/\r?\n/)[0];
  return `<button class="rec appidea" data-doc="${esc(x.id)}"><div class="d">${x.stage ? `<span class="tag st-${esc(x.stage)}">${esc(x.stage)}</span> ` : ''}${esc(x.title)}</div>
    ${x.points ? `<div class="lead">${esc(x.points.split(/\r?\n/)[0])}</div>` : ''}
    ${th ? `<div class="think"><b>考えること</b>${esc(th)}</div>` : ''}</button>`;
}
function renderDocs() {
  const v = S.docView;
  if (v && v.n) return Inbox.viewHtml(v.n); // 新着・手動で選んだ資料(inbox.js)
  if (v && v.b != null) return Inbox.browseHtml(v.b); // 資料を足す:フォルダをたどる(inbox.js)
  if (v && v.d) {
    const x = S.docs.find(y => y.id === v.d);
    // 総まとめは見出しを小さくして、残りを全部ダッシュボードに使う(v29)
    if (x && (x.summary || x.full)) return `<div class="sumhead"><button class="back" data-act="docback">‹ ${esc(v.from || '資料')}</button>
      <span>${x.board ? '月報 <b>取締役用</b>' : x.full ? '役員用 <b>本社・資金・予想</b>' : '月報 <b>部長クラス向け</b>'} v${v.sv || x.ver}${x.day && !v.sv ? ' ・ ' + fmtDay(x.day) + ' 更新' : ''}</span></div>
      <div class="viewer" id="viewer"><div class="empty">月報を開いています…</div></div>
      ${FOLDER_LINK}`;
    if (x) return `<button class="back" data-act="docback">‹ ${esc(v.from || '資料')}</button>
      <div class="hero"><div class="d">${x.day ? fmtDay(x.day) : ''}${x.project ? ' ・ ' + esc(x.project) : ''}</div><div class="lead">${esc(x.title)}</div></div>
      ${x.points ? `<h2 class="sec">要点</h2><div class="box">${linesHtml(x.points)}</div>` : ''}
      ${x.think ? `<h2 class="sec">考えること</h2><div class="box">${linesHtml(x.think)}</div>` : ''}
      ${x.stage ? `<h2 class="sec">段階</h2><div class="stages">${STAGES.map(s => `<span class="${s === x.stage ? 'on' : ''}">${esc(s)}</span>`).join('')}</div>` : ''}
      ${x.also && x.also.length ? `<h2 class="sec">ほかの資料</h2><div class="box">${linesHtml(x.also.join('\n'))}</div>` : ''}
      ${x.itemPath || x.itemId ? `${FOLDER_LINK}
      <h2 class="sec">資料</h2><div class="viewer" id="viewer"><div class="empty">資料を開いています…</div></div>`
      : '<div class="empty" style="padding:16px 0">まだ資料はありません。中身を決める時にClaudeに相談してください</div>'}
      ${x.place ? `<div class="foot">置き場所:${esc(x.place)}</div>` : ''}`;
  }
  if (v && v.p) {
    const all = S.docs.filter(y => y.shelf === 'プロジェクト' && (y.project || '(名前なし)') === v.p).sort(byDay);
    if (all.length) {
      const ended = all.every(y => y.state === '終了');
      const th = thinkOf(all);
      return `<button class="back" data-act="docback">‹ 資料</button>
        <div class="hero"><div class="d">${ended ? '終了したプロジェクト' : '進行中のプロジェクト'}</div><div class="lead">${esc(v.p)}</div></div>
        ${th ? `<h2 class="sec">考えること</h2><div class="box">${linesHtml(th)}</div>` : ''}
        <h2 class="sec">資料 <span class="n">${all.length}</span></h2><div class="list">${all.map(x => docRow(x)).join('')}</div>
        <button class="btn endbtn" data-act="${ended ? 'reopen' : 'endproj'}">${ended ? '進行中に戻す' : 'このプロジェクトを終了にする'}</button>
        <div class="foot">${ended ? '' : '終了にしても資料は消えません。下の「終了」の棚に移ります。'}</div>`;
    }
  }
  const act = projects('進行中');
  const ended = projects('終了');
  const reg = S.docs.filter(x => !['プロジェクト', '月報', 'アプリ検討'].includes(x.shelf)).sort(byDay).slice(0, 30);
  // アプリ検討(v30):アプリにしたい案を、段階の進んでいる順→新しい順に
  const apps = S.docs.filter(x => x.shelf === 'アプリ検討').sort(byDay)
    .sort((a, b) => STAGES.indexOf(b.stage) - STAGES.indexOf(a.stage));
  const appHtml = `<h2 class="sec">アプリ検討 <span class="n">${apps.length}</span></h2>
    ${apps.length ? `<div class="list">${apps.map(appCard).join('')}</div>` : emptyHtml('アプリにしたい案はまだありません')}`;
  // 月報は部署ごと(ICON_OF の順)に、同じ部署は月次を先・年次をあと、新しい順
  const dep = x => { const i = ICON_OF.findIndex(([re]) => re.test(x.title || '')); return i < 0 ? 99 : i; };
  const mon = S.docs.filter(x => x.shelf === '月報' && !x.summary && !x.full).sort(byDay).slice(0, 30)
    .sort((a, b) => dep(a) - dep(b) || (/年次/.test(a.title) - /年次/.test(b.title)));
  // 月報は総まとめ(いちばん新しい版)を、部門長用と取締役・社長用の2枚にして一番上に(v31)。
  // 前の部署別の月報は、いったん画面に出さない(棚の行は残してある。mon と showoldmon は戻す時のために残す)
  const sum = S.docs.find(x => x.summary);
  const fund = S.docs.find(x => x.id === 'fund');
  const brd = S.docs.find(x => x.id === 'sumb');
  const sumCard = (x, g, name, lead) => `<button class="rec sumcard${x.full ? ' board' : ''}" data-doc="${esc(x.id)}" data-ver="board">
      <span class="g">${g}</span><span class="b"><span class="d">${name}</span>
      <span class="lead">${lead}</span>
      <span class="nums"><span>版<b>v${x.ver}</b></span><span>更新<b>${x.day ? fmtDay(x.day) : '–'}</b></span>${x.full ? '' : `<span>数字<b class="${sumOk(x.ver) ? '' : 'ng'}">${sumOk(x.ver) ? '確認済み' : '未確認'}</b></span>`}</span></span>
      <span class="go">開く ›</span></button>`;
  // v36:月報は部長までが見る前提の1枚。「役員用」と呼ぶのは資金の資料だけ(2026-12-16 森光取締役)
  const monHtml = `<h2 class="sec">月報</h2>${sum || fund ? `<div class="sumpair">
      ${sum ? sumCard(sum, IC.chart, '月報(部長クラス向け)', '部門ごとの売上・勤怠・損益(営業利益まで)と、売上の速報') : ''}
      ${brd ? sumCard(brd, IC.board, '月報(取締役用)', '本社・税引前利益まで・損益科目詳細・資金') : ''}
      ${fund ? sumCard(fund, IC.board, '役員用:本社・資金・予想', '預金の残高と資金の見通し、今期の予想、本社の費用') : ''}</div>`
    : `<div class="empty" style="padding:16px 0">総まとめが見つかりません(12.AI作成資料 か、その中の「月報」と付くフォルダの下の「月報（売上・損益・資金）」フォルダ)</div>`}`;
  return `
    ${staleHtml()}
    ${monHtml}
    ${Inbox.listHtml()}
    <h2 class="sec">進行中のプロジェクト <span class="n">${act.length}</span></h2>
    <div class="list">${act.map(projCard).join('') || emptyHtml('進行中のプロジェクトの資料はありません')}</div>
    ${appHtml}
    ${reg.length ? `<h2 class="sec">週報・その他 <span class="n">${reg.length}</span></h2>
    <div class="list">${reg.map(x => docRow(x, true)).join('')}</div>` : ''}
    ${ended.length ? `<button class="toggle" data-act="showended">${S.showEnded ? '▾' : '▸'} 終了したプロジェクト(${ended.length})</button>
      ${S.showEnded ? `<div class="list">${ended.map(projCard).join('')}</div>` : ''}` : ''}
    <div class="foot">資料はClaudeが作った時に棚に入れます</div>`;
}
const docCache = new Map();
// 資料の入ったフォルダを開くボタン(同じ件のほかのファイルも見られる。v23)。場所が分かってから出す
const FOLDER_LINK = `<a class="chip folderlink" id="folderLink" hidden target="_blank" rel="noopener">${IC.folder} フォルダを開く(同じ件のほかのファイル)</a>`;
const folderUrls = new Map();
async function fillFolderLink(id, x) {
  const a = $('#folderLink');
  if (!a || !Store.folderUrl) return;
  try {
    let u = folderUrls.get(id);
    if (!u) { u = await Store.folderUrl(x); folderUrls.set(id, u); }
    const b = $('#folderLink');
    if (b && u && /^https:/.test(u)) { b.href = u; b.hidden = false; }
  } catch { }
}
// スクリプト入りの資料の中に足す小さな道具:等倍の幅・高さを親(アプリ)に知らせ、親から言われた倍率にする
const FRAME_HELPER = `<script>(function(){var z=1;function send(){var d=document.documentElement;d.style.zoom=1;var w=Math.max(d.scrollWidth,1),h=d.scrollHeight;d.style.zoom=z;parent.postMessage({hishoSize:{w:w,h:h}},'*');}
addEventListener('load',function(){send();setTimeout(send,400);setTimeout(send,1500);});addEventListener('click',function(){setTimeout(send,300);});
addEventListener('message',function(e){if(e.source===parent&&e.data&&typeof e.data.hishoZoom==='number'){z=e.data.hishoZoom;document.documentElement.style.zoom=z;}});
document.addEventListener('click',function(e){var a=e.target.closest&&e.target.closest('a[href]');if(!a)return;var h=a.getAttribute('href');if(/^#/.test(h)){var t=h.length>1?document.getElementById(decodeURIComponent(h.slice(1))):document.body;if(t){e.preventDefault();var d=document.documentElement;d.style.zoom=1;var y=t.getBoundingClientRect().top+scrollY,H=Math.max(d.scrollHeight,1);d.style.zoom=z;t.scrollIntoView();parent.postMessage({hishoJump:y/H},'*');}return;}var u=a.href;if(!/^(https?:|tel:|mailto:)/i.test(u))return;e.preventDefault();parent.postMessage({hishoOpen:u},'*');},true);})();<\/script>`;
// 資料の中のリンク(Instagram・YouTube・地図など)は、枠の中からだとスマホで開かないことがあるので、アプリが外に開く(2026-12-02 v14)
function openOut(u) {
  if (!/^(https?:|tel:|mailto:)/i.test(String(u))) return;
  if (/^https?:/i.test(u)) { const w = window.open(u, '_blank', 'noopener'); if (!w) location.href = u; }
  else location.href = u;
}
// 資料の中の目次(#…)で移る:枠は資料の高さいっぱいに広げてあり、動くのはアプリの画面なので、アプリの画面を動かす
// frac は、資料の一番上から行き先までの割合(倍率に左右されないように、等倍で測ったもの)
function jumpIn(f, frac) {
  if (!f || !f.isConnected || !(frac >= 0)) return;
  if (document.body.classList.contains('docfs')) { // 全画面の時は、資料の入れ物(scroller)を動かす(v33)
    const sc = f.closest('.scroller');
    if (sc) sc.scrollTop = Math.max(0, frac * f.offsetHeight - 8);
    return;
  }
  const top = f.getBoundingClientRect().top + scrollY + frac * f.offsetHeight;
  const head = document.querySelector('header');
  window.scrollTo(0, Math.max(0, top - (head ? head.offsetHeight : 0) - 8));
}
function hookLinks(doc, f) {
  doc.addEventListener('click', e => {
    const a = e.target.closest && e.target.closest('a[href]');
    if (!a) return;
    const h = a.getAttribute('href');
    if (/^#/.test(h)) { // 資料の中の目次(#…)は、資料の中で移る
      const t = h.length > 1 ? doc.getElementById(decodeURIComponent(h.slice(1))) : doc.body;
      if (!t) return;
      e.preventDefault();
      const de = doc.documentElement, z = de.style.zoom;
      de.style.zoom = 1;
      const y = t.getBoundingClientRect().top + doc.defaultView.scrollY, H = Math.max(de.scrollHeight, 1);
      de.style.zoom = z;
      t.scrollIntoView();
      jumpIn(f, y / H);
      return;
    }
    const u = a.href;
    if (!/^(https?:|tel:|mailto:)/i.test(u)) return; // 資料の中の目次(#…)はそのまま
    e.preventDefault(); openOut(u);
  }, true);
}
// 資料を全画面で見る(v33)。上の帯・下のタブを隠し、資料だけを画面いっぱいに出す。
// スマホの戻る操作でも全画面だけを閉じる(資料の画面には残る)。ブラウザが対応していれば、ブラウザのURL欄も隠す
let docFs = false, docFsRefit = null, docFsAuto = false;
const fsLabel = () => (docFs ? '✕ 閉じる' : '⛶ 全画面');
function paintFs() { document.querySelectorAll('.fsbtn').forEach(b => (b.textContent = fsLabel())); }
function enterDocFs() {
  if (docFs) return;
  docFs = true; document.body.classList.add('docfs'); paintFs();
  history.pushState({ hishoFs: 1 }, '');
  const de = document.documentElement;
  try { const p = de.requestFullscreen && de.requestFullscreen({ navigationUI: 'hide' }); if (p && p.catch) p.catch(() => { }); } catch { }
  refitSoon();
}
function leaveDocFs() { // 全画面の見た目だけを戻す(履歴は呼ぶ側で)
  if (!docFs) return;
  docFs = false; document.body.classList.remove('docfs'); paintFs();
  try { if (document.fullscreenElement && document.exitFullscreen) document.exitFullscreen().catch(() => { }); } catch { }
  refitSoon();
}
function closeDocFs() { if (docFs) history.back(); } // popstate で leaveDocFs
function refitSoon() { if (docFsRefit) { docFsRefit(); setTimeout(() => docFsRefit && docFsRefit(), 350); } }
document.addEventListener('fullscreenchange', () => {
  // ブラウザの全画面だけを先に抜けた時(Androidの戻るなど)は、アプリの全画面も閉じる
  if (!document.fullscreenElement && docFs) closeDocFs();
  else refitSoon();
});
addEventListener('resize', () => { if (docFs) refitSoon(); });
let frameCtl = null;
addEventListener('message', e => {
  if (!frameCtl || !frameCtl.f.isConnected || e.source !== frameCtl.f.contentWindow) return;
  if (e.data && typeof e.data.hishoOpen === 'string') return openOut(e.data.hishoOpen);
  if (e.data && typeof e.data.hishoJump === 'number') return frameCtl.f.classList.contains('full') ? null : jumpIn(frameCtl.f, e.data.hishoJump);
  const s = e.data && e.data.hishoSize;
  if (s && s.w > 0 && s.h > 0) frameCtl.onSize({ w: Math.min(s.w, 4000), h: Math.min(s.h, 60000) });
});
// 月報の総まとめ:数字を確かめた版か(v34)
const sumOk = ver => (S.okVers || []).find(o => o.v === ver);
function sumBarHtml(sum, cur) {
  const ok = sumOk(cur);
  const latest = cur === sum.ver;
  const lastOk = (S.okVers || []).filter(o => o.v !== cur && (sum.vers || []).some(v => v.v === o.v)).sort((a, b) => b.v - a.v)[0];
  const stat = ok
    ? `<span class="sumstat ok">✓ v${cur} は数字を確認済み${ok.day ? '(' + fmtDay(ok.day) + ')' : ''}${latest ? '' : ' ・ いちばん新しい版は v' + sum.ver}</span>`
    : `<span class="sumstat ng">⚠ v${cur}:数字は未確認です${latest ? '' : '(前の版)'}${lastOk || !latest ? '' : ' ・ 確認済みの版はまだありません'}</span>`;
  return stat
    + (ok ? '' : `<button data-ok="${cur}">確認済みにする</button>`)
    + (!latest ? `<button data-sv="${sum.ver}">最新の v${sum.ver} へ</button>` : (lastOk && !ok ? `<button data-sv="${lastOk.v}">確認済みの v${lastOk.v} を開く</button>` : ''))
    + `<button class="fsbtn">${fsLabel()}</button>`;
}
async function markSumOk(ver, id) {
  try {
    const rid = await Store.markOk(ver);
    (S.okVers = S.okVers || []).push({ v: ver, day: today(), id: rid });
    toast('v' + ver + ' を確認済みにしました');
    const fb = $('#viewer .sumbar'); const sum = S.docs.find(y => y.id === id);
    if (fb && sum) fb.innerHTML = sumBarHtml(sum, ver);
  } catch (e) {
    if (e instanceof NeedLogin) return renderSignin('もう一度サインインしてください');
    toast('保存できませんでした。もう一度お試しください');
  }
}
// 資料が元の場所に無く、同じ名前の別の場所のファイルを開いた時の知らせ(v34)。登録先は、押した時だけ直す
function movedNote(x) {
  const m = x._moved; if (!m) return null;
  const n = document.createElement('div'); n.className = 'movednote';
  n.innerHTML = `<b>元の場所に見つかりませんでした。</b>同じ名前の、別の場所のファイルを開いています${m.count > 1 ? `(同じ名前がほかに${m.count - 1}件あります)` : ''}。中身が合っているか確かめてください。<br><span class="p">今開いている場所:${esc(m.path)}</span>`
    + (m.canFix ? '<button>この場所を登録する</button>' : '<br><span class="p">登録先は自動では直しません。</span>');
  const b = n.querySelector('button');
  if (b) b.onclick = async () => {
    b.disabled = true;
    try { await Store.fixPlace(x); n.remove(); toast('登録先を直しました'); }
    catch (e) { b.disabled = false; if (e instanceof NeedLogin) return renderSignin('もう一度サインインしてください'); toast('直せませんでした。もう一度お試しください'); }
  };
  return n;
}
async function showDoc(id, obj) {
  // obj:棚に入っていない資料(新着など)を開く時に渡す
  const x0 = obj || S.docs.find(y => y.id === id); const box = $('#viewer');
  if (!x0 || !box) return;
  // 月報の総まとめで、前の版(確認済みの版など)を開く時(v34)。S.docView.sv に版の数字
  let x = x0, key = x0.summary || x0.full ? id + ':' + x0.itemPath : id; // 版が変わったら読み直す(v36。前は開きっぱなしだと古い中身が出た)
  const sv = x0.summary && S.docView && S.docView.sv;
  if (sv && sv !== x0.ver) { x = { ...x0, ver: sv, itemPath: x0.itemPath.replace(/_v\d+\.html$/, '_v' + sv + '.html') }; key = id + ':v' + sv; }
  fillFolderLink(id, x);
  try {
    let html = docCache.get(key);
    if (!html) { html = await Store.content(x); docCache.set(key, html); }
    if (!S.docView || (S.docView.d || S.docView.n) !== id) return; // 開いている間に別の画面へ移った
    const f = document.createElement('iframe');
    f.className = 'docframe'; f.title = x.title;
    // 月次レポートのように、スクリプトで中身を描く資料がある(2026-12-01)。
    // その時だけスクリプトを動かす。ただしアプリとは別の場所(allow-same-origin を付けない)として開くので、
    // 資料のスクリプトからはアプリのサインイン情報に届かない。大きさは資料の中から postMessage で知らせてもらう
    const scripted = /<script/i.test(html);
    let html2 = /<head[^>]*>/i.test(html) ? html.replace(/<head([^>]*)>/i, '<head$1><base target="_blank">') : '<base target="_blank">' + html;
    if (scripted) {
      f.setAttribute('sandbox', 'allow-scripts allow-popups allow-popups-to-escape-sandbox');
      html2 += FRAME_HELPER;
    } else {
      // スクリプトの無い資料は、これまでどおりスクリプトを動かさない
      f.setAttribute('sandbox', 'allow-same-origin allow-popups allow-popups-to-escape-sandbox');
    }
    f.srcdoc = html2;
    // 月報の総まとめは画面いっぱいのダッシュボードで、押すと窓(position:fixed)が出る。
    // 枠を資料の高さまで伸ばすと窓が画面の外に出るので、枠は画面の高さに固定し、枠の中でスクロールする(v29)
    if ((x.summary || x.full) && scripted) {
      // 押したカードの版(部門長用=all / 取締役・社長用=board)で開く。総まとめの中の「版」の切り替え(#ver)を合わせる(v31)
      const ver = 'board'; // v36:版は1つ。v50 までの古い版を開いた時のために、全部見える側に合わせる
      f.srcdoc = html2 + `<script>addEventListener('load',function(){var v=document.getElementById('ver');if(v&&v.value!=='${ver}'){v.value='${ver}';if(v.onchange)v.onchange();}});<\/script>`;
      f.classList.add('full');
      frameCtl = { f, onSize: () => { } }; // 中のリンクを外に開く知らせだけ受ける
      docFsRefit = null;
      // 上の帯:この版の数字を確かめたか(v34)。未確認なら赤で知らせ、確認済みの前の版へ切り替えられる
      const fb = document.createElement('div'); fb.className = 'zoombar sumbar';
      fb.innerHTML = x.full ? `<button class="fsbtn">${fsLabel()}</button>` : sumBarHtml(x0, x.ver);
      fb.onclick = ev => {
        const b = ev.target.closest('button'); if (!b) return;
        if (b.classList.contains('fsbtn')) return docFs ? closeDocFs() : enterDocFs();
        if (b.dataset.sv) { S.docView.sv = +b.dataset.sv; box.innerHTML = '<div class="empty">月報を開いています…</div>'; return showDoc(id); }
        if (b.dataset.ok) {
          // 全画面の時に確かめの窓(confirm)を出すと全画面が閉じることがあるので、2回押しで確かめる
          if (!b.dataset.armed) { b.dataset.armed = '1'; b.textContent = '数字を確かめた(もう一度押す)'; setTimeout(() => { if (b.isConnected && b.dataset.armed) { delete b.dataset.armed; b.textContent = '確認済みにする'; } }, 5000); return; }
          return markSumOk(+b.dataset.ok, id);
        }
      };
      const sc = document.createElement('div'); sc.className = 'scroller'; sc.appendChild(f);
      box.innerHTML = ''; box.append(...[movedNote(x), fb, sc].filter(Boolean));
      return;
    }
    // A4の資料はスマホでは小さいので、「全体」(幅に合わせる)と「拡大」(そのままの大きさで横にも動かす)を切り替える
    let size = null; // スクリプト入りの資料の、等倍の幅・高さ
    const fit = () => {
      if (scripted) {
        if (!size) { f.style.height = '80vh'; return; }
        const z = S.docZoom ? 1 : Math.min(1, box.clientWidth / Math.max(size.w, 1));
        f.style.width = S.docZoom ? size.w + 'px' : '100%';
        f.style.height = Math.ceil(size.h * z) + 8 + 'px';
        f.contentWindow && f.contentWindow.postMessage({ hishoZoom: z }, '*');
        return;
      }
      try {
        const de = f.contentDocument.documentElement;
        de.style.zoom = 1; f.style.width = '100%';
        const w = Math.max(de.scrollWidth, 1), h = de.scrollHeight;
        if (S.docZoom) { f.style.width = w + 'px'; f.style.height = h + 8 + 'px'; return; }
        const z = Math.min(1, box.clientWidth / w);
        de.style.zoom = z;
        f.style.height = Math.ceil(h * z) + 8 + 'px';
      } catch { f.style.height = '80vh'; }
    };
    f.onload = () => { if (!scripted) try { hookLinks(f.contentDocument, f); } catch { } fit(); };
    if (scripted) frameCtl = { f, onSize: s => { size = s; fit(); } };
    const bar = document.createElement('div');
    bar.className = 'zoombar';
    bar.innerHTML = `<button data-z="0">全体</button><button data-z="1">拡大</button><button class="fsbtn">${fsLabel()}</button>`;
    const paint = () => bar.querySelectorAll('button[data-z]').forEach(b => b.classList.toggle('on', +b.dataset.z === (S.docZoom ? 1 : 0)));
    bar.onclick = ev => {
      const b = ev.target.closest('button'); if (!b) return;
      if (b.classList.contains('fsbtn')) return docFs ? closeDocFs() : enterDocFs();
      S.docZoom = b.dataset.z === '1'; paint(); fit();
    };
    docFsRefit = () => { if (f.isConnected) fit(); };
    paint();
    const sc = document.createElement('div'); sc.className = 'scroller'; sc.appendChild(f);
    box.innerHTML = ''; box.append(...[movedNote(x), bar, sc].filter(Boolean));
  } catch (e) {
    if (e instanceof NeedLogin) return renderSignin('もう一度サインインしてください');
    box.innerHTML = `<div class="empty">${esc(e.message || '資料を開けませんでした')}<br><span style="font-size:13px">パソコンでは、置き場所のフォルダから開けます。</span></div>`;
  }
}
async function setProject(name, state) {
  const ds = S.docs.filter(y => y.shelf === 'プロジェクト' && (y.project || '(名前なし)') === name);
  if (state === '終了' && !confirm(`「${name}」を終了にしますか?(資料は消えません)`)) return;
  const old = ds.map(y => y.state);
  ds.forEach(y => (y.state = state)); clearSubs(); render();
  try {
    await Store.setProjectState(ds, state, name);
  } catch (e) {
    ds.forEach((y, i) => (y.state = old[i])); render();
    if (e instanceof NeedLogin) return renderSignin('もう一度サインインしてください');
    return toast('保存できませんでした。もう一度お試しください');
  }
  const moved = await moveProjectFolders(ds, state === '終了');
  toast((state === '終了' ? '終了の棚に移しました' : '進行中に戻しました') + (moved ? `(フォルダ${moved}つも移しました)` : ''), state === '終了' ? () => setProject(name, '進行中') : null);
}
// 終了にした時は「フォルダも _終了 に移しますか?」、戻した時は「元の場所に戻しますか?」と聞いて移す(v23)
async function moveProjectFolders(ds, toEnd) {
  if (!Store.foldersOf) return 0;
  let fs;
  try { fs = (await Store.foldersOf(ds)).filter(f => f.ended !== toEnd); }
  catch (e) { return 0; }
  if (!fs.length) return 0;
  const list = fs.map(f => '・' + f.cat + '/' + f.name).join('\n');
  const q = toEnd ? `資料の入ったフォルダも、分類の中の「_終了」フォルダに移しますか?(移すだけで、消しません)\n\n${list}`
    : `「_終了」に移したフォルダを、元の分類のフォルダに戻しますか?\n\n${list}`;
  if (!confirm(q)) return 0;
  let n = 0;
  for (const f of fs) {
    try {
      const to = await Store.moveFolder(f, toEnd);
      n++;
      try { await Store.fixPaths(f.from, to); }
      catch (e) { toast(`フォルダは移しましたが、棚の場所を直せませんでした(${f.name})。Claudeに「棚の場所を直して」と頼んでください`); }
    } catch (e) {
      if (e instanceof NeedLogin) { renderSignin('もう一度サインインしてください'); return n; }
      alert(`フォルダを移せませんでした:${f.cat}/${f.name}\n${e.message || ''}`);
    }
  }
  render();
  return n;
}

function render() {
  $('#today').textContent = fmtDay(today());
  const n = open().length;
  const b = $('#badge'); b.hidden = !n; b.textContent = n;
  document.querySelectorAll('.tabs button').forEach(x => x.classList.toggle('on', x.dataset.tab === S.tab));
  $('#fab').style.display = (S.tab === 'todo' && !S.talk) || S.tab === 'meet' ? '' : 'none';
  const sub = S.loaded && inSub();
  $('#back').hidden = !sub; $('.brand').hidden = sub;
  if (docFs && !S.docView) { docFs = false; docFsAuto = false; document.body.classList.remove('docfs'); } // 念のため(v33)
  if (!S.loaded) { $('#main').innerHTML = '<div class="empty">読み込み中…</div>'; return; }
  if (S.tab === 'today') S.tab = 'todo'; // 「今日のまとめ」タブは「今日」に入れた(v16)
  // 過去の記録から見送った資料を開いた時は、資料の画面をそのまま使う(v18)
  const docsLike = S.tab === 'docs' || (S.tab === 'past' && S.docView);
  $('#main').innerHTML = S.tab === 'todo' ? (S.talk ? renderTalk() : renderTodo()) : docsLike ? renderDocs() : S.tab === 'meet' ? Meet.render() : renderPast();
  if (docsLike && S.docView && S.docView.d) showDoc(S.docView.d);
  if (docsLike && S.docView && S.docView.n && Inbox.find(S.docView.n)) showDoc(S.docView.n, Inbox.find(S.docView.n));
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
    Object.assign(S, d, { loaded: true, stale: false, loadedAt: Date.now() });
    Meet.load(); // 会議の議題は別の場所(SharePoint)から。待たずにあとから出す
    if (!Insight.log || !quiet) Insight.load(); // 共有ログ(AIが代わりにやった仕事)
    if (!Inbox.searched || !quiet) Inbox.search(); // 資料タブの新着(作ったHTMLを探す)
    if (!DEMO) ls.set('cache', { todos: d.todos, recs: d.recs, docs: d.docs, okVers: d.okVers, at: Date.now() });
    render();
  } catch (e) {
    if (e instanceof NeedLogin) { renderSignin(); return; }
    if (e instanceof NeedSetup) { renderSetup(); return; }
    const c = !DEMO && ls.get('cache'); // 人が変わった時は tokenReq で消している
    if (c && !S.loaded) { Object.assign(S, { todos: c.todos, recs: c.recs, docs: c.docs || [], okVers: c.okVers || [], loaded: true, stale: true, loadedAt: c.at || null }); render(); }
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
    const gk = GROUPS.find(([, , fn]) => fn(S.todos[S.todos.length - 1]));
    if (gk) { S.gOpen[gk[0]] = true; S.gAll[gk[0]] = true; }
    closeSheet(); render(); toast('足しました');
  } catch (e) {
    $('#fSave').disabled = false;
    if (e instanceof NeedLogin) { closeSheet(); return renderSignin('もう一度サインインしてください'); }
    toast('足せませんでした。もう一度お試しください');
  }
}

// ---------- 戻る(2026-12-01) ----------
// 案件・資料・過去の記録・対話を開いた時は、上の帯に「戻る」を出す。
// スマホの戻る操作(iPhoneの左端からのスワイプ、Androidの戻るボタン)でも1つ前の画面に戻る
let depth = 0, ignorePop = false;
const inSub = () => !!(S.talk || S.docView || S.pastOpen);
function enterSub() { history.pushState({ hisho: ++depth }, ''); }
function popView() {
  if (S.talk) S.talk = null;
  else if (S.docView) { const m = S.docView.toMeet; S.docView = S.docView.back || null; if (m) S.tab = 'meet'; } // 会議タブから開いた資料は会議タブへ戻る(v37)
  else if (S.pastOpen) S.pastOpen = null;
  render(); scrollTo(0, 0);
}
function goBack() { if (depth > 0) history.back(); else popView(); }
function clearSubs() {
  // タブを切り替えた時など、開いていた画面をまとめて閉じる(ブラウザの履歴も合わせて戻す)
  if (depth > 0) { ignorePop = true; history.go(-depth); depth = 0; }
  S.pastOpen = null; S.docView = null; S.talk = null;
}
addEventListener('popstate', () => {
  if (ignorePop) { ignorePop = false; return; }
  if (docFs) { // 全画面の時は、全画面だけを閉じる。総まとめ(開いた時から全画面)は資料の一覧まで戻る(v33)
    leaveDocFs();
    if (docFsAuto) { docFsAuto = false; goBack(); }
    return;
  }
  depth = Math.max(0, depth - 1);
  popView();
});

document.addEventListener('click', e => {
  if (e.target.closest('#back')) return goBack();
  const tab = e.target.closest('.tabs button');
  if (tab) { clearSubs(); S.tab = tab.dataset.tab; render(); scrollTo(0, 0); return; }
  const pj = e.target.closest('[data-proj]');
  if (pj) { enterSub(); S.docView = { p: pj.dataset.proj }; render(); scrollTo(0, 0); return; }
  const dc = e.target.closest('[data-doc]');
  if (dc) {
    const fromMeet = S.tab === 'meet'; // 会議タブの議題から資料を開いた時(v37)
    if (fromMeet) S.tab = 'docs';
    if (dc.closest('.mnews')) S.tab = 'docs'; // 「今日」タブの月報の知らせから開いた時(v38)。閉じると資料タブに戻る
    if (/^sumb?$/.test(dc.dataset.doc) && S.monNews) ls.set('mnSeen', newsKey(S.monNews)); // 月報を開いたら知らせは既読(v38)
    enterSub(); S.docView = { d: dc.dataset.doc, ver: dc.dataset.ver, back: fromMeet ? null : S.docView, toMeet: fromMeet, from: fromMeet ? '会議' : S.docView && S.docView.p ? S.docView.p : '資料' }; render(); scrollTo(0, 0);
    // 月報の総まとめは、開いた時から全画面にする。閉じると資料の一覧まで戻る(v33)
    if (dc.dataset.ver) { enterDocFs(); docFsAuto = true; }
    return;
  }
  const k = e.target.closest('[data-kind]');
  if (k) { F.kind = k.dataset.kind; drawKinds(); return; }
  const rec = e.target.closest('[data-rec]');
  if (rec) { enterSub(); S.pastOpen = rec.dataset.rec; render(); scrollTo(0, 0); return; }
  const a = e.target.closest('[data-act]');
  if (!a) return;
  const card = a.closest('.card');
  switch (a.dataset.act) {
    case 'done': return setDone(card.dataset.id, true, card);
    case 'undo': return setDone(card.dataset.id, false);
    case 'toggle': if (!e.target.closest('a')) card.classList.toggle('open'); return;
    case 'showdone': S.showDone = !S.showDone; return render();
    case 'gopen': { const g = GROUPS.find(x => x[0] === a.dataset.g); if (g) S.gOpen[g[0]] = !(S.gOpen[g[0]] ?? g[3].open); return render(); }
    case 'gall': S.gAll[a.dataset.g] = true; return render();
    case 'sched': S.schedOpen = !S.schedOpen; return render();
    case 'showmore': S.showMore = !S.showMore; return render();
    case 'pastback': return goBack();
    case 'docback': return goBack();
    case 'showended': S.showEnded = !S.showEnded; return render();
    case 'showoldmon': S.showOldMon = !S.showOldMon; return render();
    case 'showskips': S.showSkips = !S.showSkips; return render();
    case 'endproj': return setProject(S.docView.p, '終了');
    case 'reopen': return setProject(S.docView.p, '進行中');
    case 'talk': return startTalk(a.dataset.g);
    case 'talkend': return goBack();
    case 'tdone': return talkAnswer('done');
    case 'tlater': return talkAnswer('later');
    case 'tprev': return talkPrev();
  }
});
$('#refresh').onclick = () => load();
$('#fab').onclick = () => (S.tab === 'meet' ? Meet.openSheet() : openSheet());
$('#shade').onclick = () => { closeSheet(); Meet.closeSheet(); };
$('#mCancel').onclick = () => Meet.closeSheet();
$('#mSave').onclick = () => Meet.save();
$('#mTitle').addEventListener('input', e => ($('#mSave').disabled = !e.target.value.trim()));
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
