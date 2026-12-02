'use strict';
// 資料タブの「新着(自動)」と「資料を足す(手動)」(2026-12-01 追加)
// 共通フォルダの 01_秘書/森光/ の中(下のフォルダも含む)から、最近30日に作った・直した .html を探して並べる。
// 開いて中身を見て、「プロジェクトに保管」「週報・月報に保管」「見送る」を選ぶ。
// 保管・見送りはリスト「秘書の資料」に1行足す(見送りは Place='#skip:'+itemId の印の行で、棚には出さない)。
// 探すのは共通フォルダの自分の個人フォルダだけ。99.森光専用など財務を含む場所は入れない(広げるかは本人があとで決める)。
// app.js より先に読み込む。中の関数は app.js の道具を、呼ばれた時に使う。

const INBOX_ROOT = { 'morimitsu@ohric.jp': '01_秘書/森光' }; // 共通フォルダの中の、探す場所(人ごと)
const INBOX_DAYS = 30;

const Inbox = {
  items: [], skips: new Set(), searched: false, busy: false, err: '', dirs: {},
  root() { return INBOX_ROOT[ls.get('me')] || (DEMO ? '01_秘書/見本' : null); },
  sh() { return CFG.shelf && CFG.shelf[ls.get('me')]; },
  find(id) { return this.items.find(x => x.id === id) || (this.picked && this.picked.id === id ? this.picked : null); },
  // 棚に入っているもの・見送ったものか
  known(x) {
    if (this.skips.has(x.itemId)) return true;
    return S.docs.some(d => (d.itemId && d.itemId === x.itemId) || d.place === 'オーリックAI_共通/' + x.rel);
  },
  // Graph の driveItem → 画面で使う形
  fromItem(it, rel) {
    const name = it.name;
    const m = name.match(/(20\d{6})/);
    const day = m ? `${m[1].slice(0, 4)}-${m[1].slice(4, 6)}-${m[1].slice(6, 8)}` : jstDay(new Date(it.lastModifiedDateTime).getTime());
    return {
      id: 'n:' + it.id, itemId: it.id, driveId: (this.sh() || {}).drive || 'demo', rel, name,
      title: name.replace(/\.html?$/i, '').replace(/^20\d{6}_/, '').replace(/_/g, ' '),
      folder: rel.split('/').slice(0, -1).join('/'), day, mod: it.lastModifiedDateTime,
    };
  },
  relOf(it) {
    // parentReference.path は「/drive/root:/デスクトップ/オーリックAI_共通/01_秘書/森光/…」の形
    const p = it.parentReference && it.parentReference.path;
    if (!p) return null;
    const full = decodeURIComponent(p.replace(/^\/drives?(\/[^/]+)?\/root:\/?/, ''));
    const base = (this.sh() || {}).base || '';
    return (full.startsWith(base) ? full.slice(base.length) : full).replace(/^\/+/, '') + '/' + it.name;
  },
  // 新着を探す(アプリを開いた時と「今すぐ探す」)
  async search() {
    const root = this.root();
    if (!root) return;
    this.busy = true; this.err = '';
    if (S.tab === 'docs' && !S.docView) render();
    try {
      const since = Date.now() - INBOX_DAYS * 864e5;
      let found = [];
      if (DEMO) found = this.demo();
      else {
        const sh = this.sh();
        let url = `/drives/${sh.drive}/root:/${encPath(sh.base + root)}:/search(q='html')?$top=200&$select=id,name,file,lastModifiedDateTime,parentReference`;
        const raw = [];
        for (let i = 0; url && i < 5; i++) { const j = await Graph.g(url); raw.push(...j.value); url = j['@odata.nextLink']; }
        const hits = raw.filter(it => it.file && /\.html?$/i.test(it.name) && new Date(it.lastModifiedDateTime).getTime() >= since).slice(0, 200);
        // 検索結果にはフォルダの場所が付かないことが多い(本物のOneDriveでは全件なし)。20件ずつまとめて聞き直す
        const rels = new Map(hits.map(it => [it.id, this.relOf(it)]));
        const need = hits.filter(it => !rels.get(it.id));
        const chunks = [];
        for (let i = 0; i < need.length; i += 20) chunks.push(need.slice(i, i + 20));
        await Promise.all(chunks.map(async ch => {
          try {
            const b = await Graph.g('/$batch', { method: 'POST', body: JSON.stringify({ requests: ch.map((it, k) => ({ id: String(k), method: 'GET', url: `/drives/${sh.drive}/items/${it.id}?$select=id,name,parentReference` })) }) });
            (b.responses || []).forEach(r => { if (r.status === 200 && r.body) rels.set(r.body.id, this.relOf(r.body)); });
          } catch (e) { if (e instanceof NeedLogin) throw e; }
        }));
        for (const it of hits) {
          const rel = rels.get(it.id);
          // 秘書アプリそのものの画面ファイルは資料ではないので出さない
          if (rel && rel.startsWith(root + '/') && !rel.startsWith(root + '/秘書ToDo連携/')) found.push(this.fromItem(it, rel));
        }
      }
      // 過去版・重複の置き場(名前が _ で始まるフォルダ)は出さない。同じ名前で _v1・_v2 だけ違うものは新しい版だけ
      const best = new Map();
      found.filter(x => !/\/_/.test('/' + x.folder)).forEach(x => {
        const k = x.folder + '/' + x.name.replace(/_v\d+(?=\.html?$)/i, '');
        const o = best.get(k);
        if (!o || (x.mod || '') > (o.mod || '')) best.set(k, x);
      });
      this.items = [...best.values()].filter(x => !this.known(x)).sort((a, b) => (b.mod || '').localeCompare(a.mod || ''));
      this.searched = true;
    } catch (e) {
      if (e instanceof NeedLogin) return;
      this.err = e.message || '探せませんでした';
    } finally { this.busy = false; }
    if (S.tab === 'docs') render();
  },
  listHtml() {
    if (!this.root()) return '';
    const n = this.items.length;
    return `<h2 class="sec">新着(自動) <span class="n">${n}</span></h2>
      <div class="ibtns"><button class="chip" data-iact="search">${this.busy ? '探しています…' : '↻ 今すぐ探す'}</button><button class="chip" data-iact="browse">＋ 資料を足す</button></div>
      ${this.err ? `<div class="banner">${esc(this.err)}</div>` : ''}
      <div class="list">${this.items.slice(0, 8).map(x => `<button class="rec doc inew" data-inew="${esc(x.id)}"><div class="d"><span class="tag newtag">新着</span> ${esc(x.title)}</div>
        <div class="lead">${fmtDay(x.day)} ・ ${esc(x.folder.replace(this.root(), '').replace(/^\//, '') || '(森光の直下)')}</div></button>`).join('')
        || `<div class="empty" style="padding:12px 0;font-size:14px">${this.searched ? `最近${INBOX_DAYS}日の新しいHTMLはありません` : '探しています…'}</div>`}</div>
      ${n > 8 ? `<div class="foot" style="margin-top:6px">ほかに${n - 8}件。保管か見送りをすると次が出ます</div>` : ''}`;
  },
  // 新着・手動で選んだ資料を開いた画面:中身+保管の選び方
  viewHtml(id) {
    const x = this.find(id);
    if (!x) return `<button class="back" data-act="docback">‹ 資料</button>${emptyHtml('この資料は見つかりませんでした')}`;
    const projs = [...new Set(S.docs.filter(d => d.shelf === 'プロジェクト' && d.state === '進行中').map(d => d.project).filter(Boolean))];
    const P = this.pick || (this.pick = { project: projs[0] || '' });
    return `<button class="back" data-act="docback">‹ 資料</button>
      <div class="hero"><div class="d">${fmtDay(x.day)} ・ 新着</div><div class="lead">${esc(x.title)}</div></div>
      <h2 class="sec">どこに保管しますか</h2>
      <div class="box">
        <div class="field" style="margin-bottom:8px"><label>プロジェクト</label>
          <div class="kinds">${projs.map(p => `<button class="chip${P.project === p ? ' on' : ''}" data-iproj="${esc(p)}">${esc(p)}</button>`).join('')}</div>
          <input id="iNewProj" placeholder="新しいプロジェクト名(なくてもよい)" autocomplete="off" style="margin-top:8px" value="${projs.includes(P.project) ? '' : esc(P.project)}"></div>
        <button class="btn main ibtn" data-iact="keep" data-v="プロジェクト">このプロジェクトに保管</button>
        <div class="row"><button class="btn" data-iact="keep" data-v="週報">週報に保管</button><button class="btn" data-iact="keep" data-v="月報">月報に保管</button></div>
        <button class="btn ibtn skipbtn" data-iact="skip">見送る(新着に出さない)</button>
      </div>
      <h2 class="sec">資料</h2><div class="viewer" id="viewer"><div class="empty">資料を開いています…</div></div>
      <div class="foot">置き場所:オーリックAI_共通/${esc(x.rel)}</div>`;
  },
  async keep(x, shelf) {
    let project = '';
    if (shelf === 'プロジェクト') {
      project = ($('#iNewProj').value || '').trim() || (this.pick && this.pick.project) || '';
      if (!project) return toast('プロジェクト名を選ぶか入れてください');
    }
    const d = { title: x.title, shelf, project, state: '進行中', day: x.day, driveId: x.driveId, itemId: x.itemId, place: 'オーリックAI_共通/' + x.rel };
    try {
      const id = DEMO ? 'd' + Date.now() : await Graph.addDoc(d);
      S.docs.push({ id, ...d, points: '', think: '' });
      this.done(x); toast(shelf === 'プロジェクト' ? `「${project}」に保管しました` : `${shelf}に保管しました`);
    } catch (e) {
      if (e instanceof NeedLogin) return renderSignin('もう一度サインインしてください');
      toast('保管できませんでした。' + (e.message || ''));
    }
  },
  async skip(x) {
    try {
      if (!DEMO) await Graph.addDoc({ title: '見送り:' + x.name, shelf: 'その他', state: '進行中', driveId: x.driveId, itemId: x.itemId, place: '#skip:' + x.itemId });
      this.skips.add(x.itemId);
      this.done(x); toast('見送りました。新着には出しません');
    } catch (e) {
      if (e instanceof NeedLogin) return renderSignin('もう一度サインインしてください');
      toast('見送りにできませんでした。' + (e.message || ''));
    }
  },
  done(x) { this.items = this.items.filter(y => y.itemId !== x.itemId); this.pick = null; this.picked = null; goBack(); },

  // 資料を足す:フォルダをたどって HTML を1つ選ぶ
  browseHtml(rel) {
    const root = this.root();
    if (!rel.startsWith(root)) rel = root;
    const d = this.dirs[rel];
    if (!d) { if (d === undefined) this.list(rel); return `<button class="back" data-act="docback">‹ 戻る</button>${emptyHtml('フォルダを開いています…')}`; }
    if (d.err) return `<button class="back" data-act="docback">‹ 戻る</button>${emptyHtml(esc(d.err))}`;
    return `<button class="back" data-act="docback">‹ 戻る</button>
      <div class="hero"><div class="d">資料を足す(HTMLを1つ選ぶ)</div><div class="lead">${esc(rel)}</div></div>
      <div class="list" style="margin-top:12px">
        ${d.folders.map(f => `<button class="rec doc" data-idir="${esc(rel + '/' + f.name)}"><div class="d">📁 ${esc(f.name)}</div></button>`).join('')}
        ${d.files.map(f => `<button class="rec doc" data-ifile="${esc(f.id)}"><div class="d">📄 ${esc(f.name)}</div><div class="lead">${jstDay(new Date(f.lastModifiedDateTime).getTime()).slice(5).replace('-', '/')} に更新</div></button>`).join('')}
        ${!d.folders.length && !d.files.length ? emptyHtml('このフォルダにはHTMLがありません') : ''}
      </div>`;
  },
  async list(rel) {
    if (this.dirs[rel] === null) return; // 開いている最中
    this.dirs[rel] = null;
    await null; // 画面を描いている途中で描き直さないように、ひと呼吸おく
    try {
      let kids;
      if (DEMO) kids = this.demoDir(rel);
      else {
        const sh = this.sh();
        kids = [];
        let url = `/drives/${sh.drive}/root:/${encPath(sh.base + rel)}:/children?$top=200&$select=id,name,folder,file,lastModifiedDateTime,parentReference`;
        while (url) { const j = await Graph.g(url); kids.push(...j.value); url = j['@odata.nextLink']; }
      }
      this.dirs[rel] = {
        folders: kids.filter(k => k.folder).sort((a, b) => a.name.localeCompare(b.name, 'ja')),
        files: kids.filter(k => k.file && /\.html?$/i.test(k.name)).sort((a, b) => b.lastModifiedDateTime.localeCompare(a.lastModifiedDateTime)),
      };
    } catch (e) {
      if (e instanceof NeedLogin) return;
      this.dirs[rel] = { err: e.message || 'フォルダを開けませんでした' };
    }
    if (S.docView && S.docView.b === rel) render();
  },

  // 見本(?demo の時だけ)
  demo() {
    const t = n => new Date(Date.now() - n * 864e5).toISOString();
    const r = '01_秘書/見本';
    const mk = (id, rel, n) => this.fromItem({ id, name: rel.split('/').pop(), lastModifiedDateTime: t(n) }, rel);
    return [
      mk('x1', `${r}/研修の作り直し/20261130_研修資料_たたき台_v2.html`, 1),
      mk('x2', `${r}/研修の作り直し/20261130_研修資料_たたき台_v1.html`, 2),
      mk('x3', `${r}/展示会/20261125_出展の案.html`, 5),
      mk('x4', `${r}/週報/20261128_週報.html`, 3),
      mk('x5', `${r}/研修の作り直し/_過去版/20261101_古い案.html`, 6),
    ];
  },
  demoDir(rel) {
    const t = new Date().toISOString();
    if (rel === '01_秘書/見本') return [{ id: 'f1', name: '研修の作り直し', folder: {} }, { id: 'f2', name: '展示会', folder: {} }, { id: 'y1', name: '20261010_古い資料.html', file: {}, lastModifiedDateTime: '2026-10-10T00:00:00Z' }];
    return [{ id: 'y2', name: '20261120_' + rel.split('/').pop() + '_メモ.html', file: {}, lastModifiedDateTime: t }];
  },
};

document.addEventListener('click', e => {
  const nw = e.target.closest('[data-inew]');
  if (nw) { enterSub(); Inbox.pick = null; S.docView = { n: nw.dataset.inew, back: S.docView }; render(); return scrollTo(0, 0); }
  const dir = e.target.closest('[data-idir]');
  if (dir) { enterSub(); S.docView = { b: dir.dataset.idir, back: S.docView }; render(); return scrollTo(0, 0); }
  const fl = e.target.closest('[data-ifile]');
  if (fl) {
    const rel = S.docView.b;
    const it = (Inbox.dirs[rel].files || []).find(f => f.id === fl.dataset.ifile);
    if (!it) return;
    Inbox.picked = Inbox.fromItem(it, rel + '/' + it.name);
    if (Inbox.known(Inbox.picked)) return toast('この資料は、もう棚にあるか見送り済みです');
    enterSub(); Inbox.pick = null; S.docView = { n: Inbox.picked.id, back: S.docView }; render(); return scrollTo(0, 0);
  }
  const pj = e.target.closest('[data-iproj]');
  if (pj) { Inbox.pick = { project: pj.dataset.iproj }; const inp = $('#iNewProj'); if (inp) inp.value = ''; document.querySelectorAll('[data-iproj]').forEach(b => b.classList.toggle('on', b === pj)); return; }
  const a = e.target.closest('[data-iact]');
  if (!a) return;
  const x = S.docView && S.docView.n ? Inbox.find(S.docView.n) : null;
  switch (a.dataset.iact) {
    case 'search': if (!Inbox.busy) Inbox.search(); return;
    case 'browse': enterSub(); S.docView = { b: Inbox.root(), back: S.docView }; render(); return scrollTo(0, 0);
    case 'keep': if (x) Inbox.keep(x, a.dataset.v); return;
    case 'skip': if (x) Inbox.skip(x); return;
  }
});
