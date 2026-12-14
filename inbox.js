'use strict';
// 資料タブの「新着(自動)」と「資料を足す(手動)」(2026-12-01 追加、12-02 探す場所を複数に)
// 決めた場所(下のフォルダも含む)から、最近30日に作った・直した .html を探して並べる。
// 開いて中身を見て、「プロジェクトに保管」「週報・月報に保管」「見送る」を選ぶ。
// 保管先は、同じフォルダの資料や名前から見当をつけて、最初から選んでおく(guess。12-02 v13)。押すのは本人。
// 保管・見送りはリスト「秘書の資料」に1行足す(見送りは Place='#skip:'+itemId の印の行で、棚には出さない)。
// 探す場所は人ごとに決める。自分のOneDriveの場所(own:true)は、サインインした本人にしか見えない。
//   森光:①自分のOneDriveの「99.森光専用（非公開）/12.AI作成資料」(AIで作った資料の固定の置き場所。2026-12-02 本人が整理)
//        ②共通フォルダの 01_秘書/森光(共通フォルダに置いたもの)
//   99.森光専用 のほかの番号フォルダ(財務・給与など)は探さない。
// app.js より先に読み込む。中の関数は app.js の道具を、呼ばれた時に使う。

const INBOX_PLACES = {
  'morimitsu@ohric.jp': [
    // skipRe:すぐ下のフォルダ名がこれに当たるものは新着に出さない(月報は資料タブの「月報」に並ぶので。2026-12-02 v20 本人の依頼)
    { key: 'ai', label: 'AI作成資料', own: true, base: 'デスクトップ/', root: '99.森光専用（非公開）/12.AI作成資料', prefix: '', skip: ['アプリ/', '90_アプリ/', '_重複(削除候補)/'], skipRe: /月報/,
      // cats:すぐ下のフォルダのうち、分類ではないもの(月報・アプリ・日付つきの単独フォルダ・番号つきの月報の材料)。2026-12-03 v23
      // 2026-12-14:大科目に番号(01_〜10_、90_アプリ)を付けたので、90_アプリ と _重複(削除候補) も分類から外す
      cats: /^(20\d{6}|\d+[.．])|月報|^(90_)?アプリ$|^_重複/ },
    { key: 'kyo', label: '共通フォルダ', base: null, root: '01_秘書/森光', prefix: 'オーリックAI_共通/', skip: ['秘書ToDo連携/'] },
  ],
};
const INBOX_DAYS = 30;

const Inbox = {
  items: [], skips: new Set(), skipRows: [], searched: false, busy: false, err: '', dirs: {}, P: null,
  // 探す場所の一覧(ドライブの番号まで決まったもの)
  async places() {
    if (this.P) return this.P;
    if (DEMO) return (this.P = [{ key: 'demo', label: '見本', base: '', root: '01_秘書/見本', prefix: 'オーリックAI_共通/', skip: [], drive: 'demo', cats: /^20\d{6}/ }]);
    const defs = INBOX_PLACES[ls.get('me')] || [];
    const sh = CFG.shelf && CFG.shelf[ls.get('me')];
    const out = [];
    let own = null;
    for (const d of defs) {
      if (d.own) {
        if (!own) own = (await Graph.g(`/sites/${CFG.spHost}:${Auth.sitePath()}:/drive?$select=id`)).id;
        out.push({ ...d, drive: own });
      } else if (sh) out.push({ ...d, base: sh.base, drive: sh.drive });
    }
    return (this.P = out);
  },
  has() { return DEMO || !!(INBOX_PLACES[ls.get('me')] || []).length; },
  place(key) { return (this.P || []).find(p => p.key === key); },
  find(id) { return this.items.find(x => x.id === id) || (this.picked && this.picked.id === id ? this.picked : null); },
  // 新着の資料を開く画面の戻り先の名前(過去の記録から見送った資料を開いた時は「過去の記録」)
  backLabel() { return S.tab === 'past' ? '過去の記録' : '資料'; },
  // 棚に入っているもの・見送ったものか
  known(x) {
    if (this.skips.has(x.itemId)) return true;
    // 棚にフォルダごと登録したもの(場所が「/」で終わる)は、その中の資料も棚にあるものとする
    return S.docs.some(d => (d.itemId && d.itemId === x.itemId) || d.place === x.place || (d.place.endsWith('/') && x.place.startsWith(d.place)));
  },
  // Graph の driveItem → 画面で使う形(rel は場所の base からの道のり)
  fromItem(it, rel, P) {
    const name = it.name;
    const m = name.match(/(20\d{6})/);
    const day = m ? `${m[1].slice(0, 4)}-${m[1].slice(4, 6)}-${m[1].slice(6, 8)}` : jstDay(new Date(it.lastModifiedDateTime).getTime());
    const folder = rel.split('/').slice(0, -1).join('/');
    return {
      id: 'n:' + it.id, itemId: it.id, driveId: P.drive, src: P.key, rel, name, place: P.prefix + rel,
      title: name.replace(/\.html?$/i, '').replace(/^20\d{6}_/, '').replace(/_/g, ' '),
      folder, sub: folder.slice(P.root.length).replace(/^\//, ''), label: P.label,
      day, mod: it.lastModifiedDateTime,
    };
  },
  relOf(it, P) {
    // parentReference.path は「/drive/root:/デスクトップ/…」の形
    const p = it.parentReference && it.parentReference.path;
    if (!p) return null;
    const full = decodeURIComponent(p.replace(/^\/drives?(\/[^/]+)?\/root:\/?/, ''));
    return (full.startsWith(P.base) ? full.slice(P.base.length) : full).replace(/^\/+/, '') + '/' + it.name;
  },
  // 1つの場所を探す
  async searchPlace(P, since) {
    let url = `/drives/${P.drive}/root:/${encPath(P.base + P.root)}:/search(q='html')?$top=200&$select=id,name,file,lastModifiedDateTime,parentReference`;
    const raw = [];
    for (let i = 0; url && i < 5; i++) { const j = await Graph.g(url); raw.push(...j.value); url = j['@odata.nextLink']; }
    const hits = raw.filter(it => it.file && /\.html?$/i.test(it.name) && new Date(it.lastModifiedDateTime).getTime() >= since).slice(0, 200);
    // 検索結果にはフォルダの場所が付かないことが多い(本物のOneDriveでは全件なし)。20件ずつまとめて聞き直す
    const rels = new Map(hits.map(it => [it.id, this.relOf(it, P)]));
    const need = hits.filter(it => !rels.get(it.id));
    const chunks = [];
    for (let i = 0; i < need.length; i += 20) chunks.push(need.slice(i, i + 20));
    await Promise.all(chunks.map(async ch => {
      try {
        const b = await Graph.g('/$batch', { method: 'POST', body: JSON.stringify({ requests: ch.map((it, k) => ({ id: String(k), method: 'GET', url: `/drives/${P.drive}/items/${it.id}?$select=id,name,parentReference` })) }) });
        (b.responses || []).forEach(r => { if (r.status === 200 && r.body) rels.set(r.body.id, this.relOf(r.body, P)); });
      } catch (e) { if (e instanceof NeedLogin) throw e; }
    }));
    const out = [];
    for (const it of hits) {
      const rel = rels.get(it.id);
      if (!rel || !rel.startsWith(P.root + '/')) continue;
      // アプリの画面ファイルなど、資料ではない場所は出さない
      if (P.skip.some(s => rel.startsWith(P.root + '/' + s))) continue;
      const top = rel.slice(P.root.length + 1).split('/');
      if (P.skipRe && top.length > 1 && P.skipRe.test(top[0])) continue;
      out.push(this.fromItem(it, rel, P));
    }
    return out;
  },
  // 新着を探す(アプリを開いた時と「今すぐ探す」)
  async search() {
    if (!this.has()) return;
    this.busy = true; this.err = '';
    if (S.tab === 'docs' && !S.docView) render();
    try {
      const since = Date.now() - INBOX_DAYS * 864e5;
      const Ps = await this.places();
      let found = [];
      const errs = [];
      if (DEMO) found = this.demo(Ps[0]);
      else await Promise.all(Ps.map(async P => {
        try { found.push(...await this.searchPlace(P, since)); }
        catch (e) { if (e instanceof NeedLogin) throw e; errs.push(`${P.label}を探せませんでした(${e.message || ''})`); }
      }));
      // 過去版・重複の置き場(名前が _ で始まるフォルダ)は出さない。同じ名前で _v1・_v2 だけ違うものは新しい版だけ
      // (フォルダを移すと更新日がそろうので、版の数字を先に比べ、同じなら更新日で決める)
      const ver = x => +((x.name.match(/_v(\d+)\.html?$/i) || [])[1] || 1);
      const best = new Map();
      found.filter(x => !/\/_/.test('/' + x.folder)).forEach(x => {
        const k = x.src + ':' + x.folder + '/' + x.name.replace(/_v\d+(?=\.html?$)/i, '');
        const o = best.get(k);
        if (!o || ver(x) > ver(o) || (ver(x) === ver(o) && (x.mod || '') > (o.mod || ''))) best.set(k, x);
      });
      this.items = [...best.values()].filter(x => !this.known(x)).sort((a, b) => (b.mod || '').localeCompare(a.mod || ''));
      this.err = errs.join(' / ');
      this.searched = true;
    } catch (e) {
      if (e instanceof NeedLogin) return;
      this.err = e.message || '探せませんでした';
    } finally { this.busy = false; }
    if (S.tab === 'docs') render();
    // 見つけたら、そのまま自動で棚に入れる(v28 本人「自動で移動するように」。ボタンを押さなくてよい)
    if (this.searched && !this.err) await this.autoSort(true);
  },
  listHtml() {
    if (!this.has()) return '';
    const n = this.items.length;
    // v28:見つけた時に自動で棚に入れるので、ボタンは外した。入れたものは下に一覧で出す(今回開いている間だけ)
    const plan = n ? this.autoPlan() : null;
    const why = plan ? [plan.ver.length ? `版つき${plan.ver.length}件` : '', plan.none.length ? `見当がつかない${plan.none.length}件` : ''].filter(Boolean).join('・') : '';
    const log = this.autoLog || [];
    return `<h2 class="sec">新着(自動) <span class="n">${n}</span></h2>
      <div class="ibtns"><button class="chip" data-iact="search">${this.busy ? '探しています…' : this.sorting ? '棚に入れています…' : '↻ 今すぐ探す'}</button><button class="chip" data-iact="browse">＋ 資料を足す</button></div>
      ${log.length ? `<div class="box autolog"><div class="foot" style="text-align:left;margin:0 0 4px">${IC.bolt} 自動で棚に入れました(${log.length}件)</div>${log.map(a => `<div class="lead">${esc(a.title)} → ${esc(a.to)}</div>`).join('')}</div>` : ''}
      ${why ? `<div class="foot" style="text-align:left;margin:4px 0 0">${why}は自動では入れません。開いて選んでください</div>` : ''}
      ${this.err ? `<div class="banner">${esc(this.err)}</div>` : ''}
      <div class="list">${this.items.slice(0, 8).map(x => `<button class="rec doc inew" data-inew="${esc(x.id)}"><div class="d"><span class="tag newtag">新着</span> ${esc(x.title)}</div>
        <div class="lead">${fmtDay(x.day)} ・ ${esc(x.label)}${x.sub ? ' / ' + esc(x.sub) : ''}</div>${this.hasVer(x) ? '<div class="lead">版つき:自動では入れません(開いて選ぶ)</div>' : (g => g ? `<div class="lead">→ ${esc(g.project || g.shelf)}${g.isNew ? '(新しく作る)' : ''}</div>` : '')(this.guess(x))}</button>`).join('')
        || `<div class="empty" style="padding:12px 0;font-size:14px">${this.searched ? `最近${INBOX_DAYS}日の新しいHTMLはありません` : '探しています…'}</div>`}</div>
      ${n ? `<div class="foot" style="margin-top:6px">${n > 8 ? `ほかに${n - 8}件。保管か見送りをすると次が出ます。` : ''}横にすべらせると見送ります(見送った資料は「過去の記録」で見られます)</div>` : ''}`;
  },
  // 新着・手動で選んだ資料を開いた画面:中身+保管の選び方
  viewHtml(id) {
    const x = this.find(id);
    if (!x) return `<button class="back" data-act="docback">‹ ${this.backLabel()}</button>${emptyHtml('この資料は見つかりませんでした')}`;
    const projs = [...new Set(S.docs.filter(d => d.shelf === 'プロジェクト' && d.state === '進行中').map(d => d.project).filter(Boolean))];
    // 見当がつけば、そのプロジェクトを選んでおく(つかなければ何も選ばない)
    const g = this.guess(x);
    if (g && g.shelf === 'プロジェクト' && !g.isNew && !projs.includes(g.project)) projs.unshift(g.project); // 新しい名前は下の入れる欄に出す
    const P = this.pick || (this.pick = { project: g && g.shelf === 'プロジェクト' ? g.project : '' });
    const mainOf = v => (g ? g.shelf === v : v === 'プロジェクト') ? ' main' : '';
    return `<button class="back" data-act="docback">‹ ${this.backLabel()}</button>
      <div class="hero"><div class="d">${x.day ? fmtDay(x.day) + ' ・ ' : ''}${x.skipped ? '見送った資料' : '新着'}</div><div class="lead">${esc(x.title)}</div></div>
      <h2 class="sec">どこに保管しますか</h2>
      <div class="box">
        ${g ? `<div class="foot" style="margin:0 0 8px">${esc(g.why)}。違えば選び直してください</div>` : ''}
        <div class="field" style="margin-bottom:8px"><label>プロジェクト</label>
          <div class="kinds">${projs.map(p => `<button class="chip${P.project === p ? ' on' : ''}" data-iproj="${esc(p)}">${esc(p)}</button>`).join('')}</div>
          <input id="iNewProj" placeholder="新しいプロジェクト名(なくてもよい)" autocomplete="off" style="margin-top:8px" value="${projs.includes(P.project) ? '' : esc(P.project)}"></div>
        <button class="btn${mainOf('プロジェクト')} ibtn" data-iact="keep" data-v="プロジェクト">このプロジェクトに保管</button>
        <div class="row"><button class="btn${mainOf('週報')}" data-iact="keep" data-v="週報">週報に保管</button><button class="btn${mainOf('月報')}" data-iact="keep" data-v="月報">月報に保管</button></div>
        ${x.skipped ? '<div class="foot" style="margin-top:8px">見送った資料です。保管すると棚に入ります</div>' : '<button class="btn ibtn skipbtn" data-iact="skip">見送る(新着に出さない)</button>'}
      </div>
      ${FOLDER_LINK}
      <h2 class="sec">資料</h2><div class="viewer" id="viewer"><div class="empty">資料を開いています…</div></div>
      ${x.place ? `<div class="foot">置き場所:${esc(x.place)}</div>` : ''}`;
  },
  // 棚に1件入れる(手で選んだ時と、自動で振り分ける時の共通)
  async store(x, shelf, project) {
    const d = { title: x.title, shelf, project: shelf === 'プロジェクト' ? project : '', state: '進行中', day: x.day, driveId: x.driveId, itemId: x.itemId, place: x.place };
    const id = DEMO ? 'd' + Date.now() + Math.random().toString(36).slice(2, 6) : await Graph.addDoc(d);
    S.docs.push({ id, ...d, points: '', think: '' });
  },
  async keep(x, shelf) {
    let project = '';
    if (shelf === 'プロジェクト') {
      project = ($('#iNewProj').value || '').trim() || (this.pick && this.pick.project) || '';
      if (!project) return toast('プロジェクト名を選ぶか入れてください');
    }
    try {
      await this.store(x, shelf, project);
      this.done(x); toast(shelf === 'プロジェクト' ? `「${project}」に保管しました` : `${shelf}に保管しました`);
    } catch (e) {
      if (e instanceof NeedLogin) return renderSignin('もう一度サインインしてください');
      toast('保管できませんでした。' + (e.message || ''));
    }
  },
  // 見送りの印の行を足す(v18 から見送った日も残す。過去の記録の「見送った資料」に出す)
  async saveSkip(x) {
    const row = { title: '見送り:' + x.name, shelf: 'その他', state: '進行中', day: today(), driveId: x.driveId, itemId: x.itemId, place: '#skip:' + x.itemId };
    const id = DEMO ? 'k' + Date.now() : await Graph.addDoc(row);
    this.skips.add(x.itemId);
    this.skipRows.unshift({ ...row, id });
  },
  // 新着を横にすべらせて見送る(v18)。5秒の間は「戻す」で取り消せる(取り消せるように、印の行は5秒たってから足す)
  swipeSkip(id) {
    const x = this.items.find(y => y.id === id);
    if (!x) return;
    const i = this.items.indexOf(x);
    this.items.splice(i, 1);
    if (S.tab === 'docs' && !S.docView) render();
    let undone = false;
    toast('見送りました', () => { undone = true; this.items.splice(Math.min(i, this.items.length), 0, x); if (S.tab === 'docs' && !S.docView) render(); });
    setTimeout(async () => {
      if (undone) return;
      try { await this.saveSkip(x); } catch (e) {
        this.items.splice(Math.min(i, this.items.length), 0, x);
        if (S.tab === 'docs' && !S.docView) render();
        if (!(e instanceof NeedLogin)) toast('見送りにできませんでした。' + (e.message || ''));
      }
    }, 5200);
  },
  // 過去の記録の「見送った資料」から開く時の形
  fromSkip(r) {
    const name = String(r.title || '').replace(/^見送り:/, '');
    return { id: 's:' + r.itemId, itemId: r.itemId, driveId: r.driveId, src: '', rel: name, name, place: '', title: name.replace(/\.html?$/i, '').replace(/^20\d{6}_/, '').replace(/_/g, ' '), folder: '', sub: '', label: '見送り', day: r.day || '', skipped: true };
  },
  skipListHtml() {
    const kept = new Set(S.docs.map(d => d.itemId).filter(Boolean));
    const rs = this.skipRows.filter(r => r.itemId && !kept.has(r.itemId));
    if (!rs.length) return '';
    return `<button class="toggle" data-act="showskips">${S.showSkips ? '▾' : '▸'} 見送った資料(${rs.length})</button>
      ${S.showSkips ? `<div class="list">${rs.map(r => { const x = this.fromSkip(r); return `<button class="rec doc" data-iskip="${esc(r.itemId)}"><div class="d">${esc(x.title)}</div><div class="lead">${x.day ? fmtDay(x.day) + ' に見送り' : '見送り'}</div></button>`; }).join('')}</div>` : ''}`;
  },
  async skip(x) {
    try {
      await this.saveSkip(x);
      this.done(x); toast('見送りました。新着には出しません');
    } catch (e) {
      if (e instanceof NeedLogin) return renderSignin('もう一度サインインしてください');
      toast('見送りにできませんでした。' + (e.message || ''));
    }
  },
  // 保管先の見当(2026-12-02 追加)。{ shelf, project, why } か null
  // ①同じフォルダ(場所のいちばん上より下で、いちばん深く重なるもの)の資料が棚にあれば、その棚・プロジェクト
  // ②なければ、ファイル名・フォルダ名の言葉が、進行中のプロジェクトの名前や中の資料の題名と重なるもの
  // ③当たらなければ、フォルダ名を新しいプロジェクト名として入れておく(isNew。v19)。フォルダが無ければ null(本人が選ぶ)
  guess(x) {
    if (!x) return null;
    const P = this.place(x.src);
    const root = P ? (P.prefix + P.root).split('/') : [];
    const dir = p => (p || '').split('/').slice(0, -1);
    const xd = dir(x.place);
    const live = S.docs.filter(d => d.state === '進行中' && d.place && !d.place.startsWith('#') && (d.shelf !== 'プロジェクト' || d.project));
    // 分類のある場所では、分類のフォルダが同じだけでは「同じフォルダ」としない(v23)
    const minN = root.length + (P && P.cats && !/^20\d{6}/.test((x.sub || '').split('/')[0]) ? 1 : 0);
    let best = null, bestN = minN;
    const votes = new Map();
    for (const d of live) {
      const dd = d.place.endsWith('/') ? d.place.slice(0, -1).split('/') : dir(d.place);
      let n = 0;
      while (n < xd.length && n < dd.length && xd[n] === dd[n]) n++;
      if (n <= minN || root.some((s, i) => dd[i] !== s)) continue;
      const k = d.shelf + '\t' + (d.shelf === 'プロジェクト' ? d.project : '');
      if (n > bestN) { bestN = n; votes.clear(); }
      if (n === bestN) votes.set(k, (votes.get(k) || 0) + 1);
    }
    for (const [k, c] of votes) if (!best || c > best.c) best = { k, c };
    if (best) {
      const [shelf, project] = best.k.split('\t');
      return { shelf, project, why: '同じフォルダの資料を、前に' + (project ? `「${project}」` : shelf) + 'に保管しています' };
    }
    // 名前かフォルダに「週報」「月報」が入っていれば、その棚(v25。新しいプロジェクト「週報」を作らないように)
    const rp = /週報|月報/.exec(x.name + ' ' + (x.sub || ''));
    if (rp) return { shelf: rp[0], project: '', why: `名前から${rp[0]}と見当をつけました` };
    // ②言葉で当てる
    // 「フロー」「ガイド」のようなどこにでも出る言葉は使わない。題名との重なりは、言葉が2つ以上重なった時だけ数える
    const STOP = new Set(['資料', '提案', '検討', '会議', '作成', '確認', '相談', '一覧', '比較', '方針', '見込', '見込み', '実績', '予想', '案内', '進行中', '関連', '使い方', '作業指示書', 'フロー', 'ガイド', 'シート', 'データ', 'レポート', 'ひな形', 'html']);
    const words = s => new Set((String(s).match(/\d+周年|[一-龠々]{2,}|[ァ-ヶー]{3,}|[A-Za-z]{3,}/g) || []).filter(w => !STOP.has(w)));
    const mine = words(x.title + ' ' + x.sub);
    const score = new Map();
    for (const d of live.filter(d => d.shelf === 'プロジェクト')) {
      const pw = words(d.project), tw = words(d.title);
      let s = 0, th = 0, tn = 0;
      for (const w of mine) { if (pw.has(w) || d.project.includes(w)) s += 3 * w.length; else if (tw.has(w)) { th += w.length; tn++; } }
      if (tn >= 2) s += th;
      if (s) score.set(d.project, Math.max(score.get(d.project) || 0, s));
    }
    let top = null;
    for (const [p, s] of score) if (!top || s > top.s) top = { p, s };
    if (top && top.s >= 3) return { shelf: 'プロジェクト', project: top.p, why: `名前から「${top.p}」と見当をつけました` };
    // ③当たらなければ、いちばん上のフォルダ名(日付・番号を外したもの)を新しいプロジェクト名として入れておく(v19)
    // 分類のフォルダ(40周年大会 など)の下にある時は、その下の日付つきのフォルダの名前を使う(v23)
    const segs = (x.sub || '').split('/');
    const top1 = (P && P.cats && segs.length > 1 && !/^20\d{6}/.test(segs[0]) && /^20\d{6}/.test(segs[1])) ? segs[1] : segs[0];
    const nm = top1.replace(/^20\d{6}_?/, '').replace(/^\d+[.．]\s*/, '').replace(/[（(][^）)]*[）)]/g, '').replace(/_/g, ' ').replace(/\s+/g, ' ').trim();
    return nm ? { shelf: 'プロジェクト', project: nm, isNew: true, why: `フォルダ名から新しいプロジェクト名「${nm}」を入れました` } : null;
  },
  done(x) { this.items = this.items.filter(y => y.itemId !== x.itemId); this.pick = null; this.picked = null; goBack(); },

  // ---------- 自動で振り分ける(2026-12-04 v25 本人の依頼) ----------
  // 新着のうち、保管先の見当(guess)がついたものを、押した時にまとめて棚に入れる。
  // 版の数字があるもの(ファイル名の _v2・_v3 など)は自動では入れない(新着に残し、本人が中身を見て選ぶ)。
  // 見当がつかないものも新着に残す。入れる前に件数を見せて確かめる。
  hasVer(x) { return /(?:^|[_\-\s])v\d+(?=$|[_\-\s.])/i.test(String(x.name || '').replace(/\.html?$/i, '')); },
  autoPlan() {
    const go = [], ver = [], none = [];
    for (const x of this.items) {
      if (this.hasVer(x)) { ver.push(x); continue; }
      const g = this.guess(x);
      if (g && g.shelf && (g.shelf !== 'プロジェクト' || g.project)) go.push({ x, g }); else none.push(x);
    }
    return { go, ver, none };
  },
  // silent:見つけた時に自動で動く時(v28)。確かめの画面を出さず、入れたものは新着の上の一覧と短い知らせで伝える
  async autoSort(silent) {
    if (this.sorting) return;
    const { go, ver, none } = this.autoPlan();
    if (!go.length) { if (!silent) toast(ver.length ? `自動で入れられる資料はありません(版つき${ver.length}件は手で選んでください)` : '自動で入れられる資料はありません'); return; }
    if (!silent) {
      const byTo = new Map();
      go.forEach(({ g }) => { const k = g.shelf === 'プロジェクト' ? `「${g.project}」${g.isNew ? '(新しく作る)' : ''}` : g.shelf; byTo.set(k, (byTo.get(k) || 0) + 1); });
      const lines = [...byTo].map(([k, n]) => `・${k} ${n}件`).join('\n');
      const rest = [ver.length ? `版つき ${ver.length}件` : '', none.length ? `見当がつかない ${none.length}件` : ''].filter(Boolean).join('、');
      if (!confirm(`新着${go.length}件を、次のとおり棚に入れます。\n${lines}${rest ? `\n\n${rest}は新着に残します(手で選んでください)。` : ''}\n\nよろしいですか？`)) return;
    }
    this.sorting = true; if (S.tab === 'docs' && !S.docView) render();
    let ok = 0; const ng = [];
    this.autoLog = this.autoLog || [];
    for (const { x, g } of go) {
      try {
        await this.store(x, g.shelf, g.project);
        this.items = this.items.filter(y => y.itemId !== x.itemId); ok++;
        this.autoLog.push({ title: x.title, to: g.shelf === 'プロジェクト' ? g.project + (g.isNew ? '(新しく作った)' : '') : g.shelf });
      } catch (e) { if (e instanceof NeedLogin) { this.sorting = false; return renderSignin('もう一度サインインしてください'); } ng.push(x.title); }
    }
    this.sorting = false;
    if (S.tab === 'docs' && !S.docView) render();
    toast(`新着${ok}件を自動で棚に入れました` + (ng.length ? `。${ng.length}件は入れられませんでした` : '') + (ver.length ? `。版つき${ver.length}件は新着に残しています` : ''));
  },

  // 資料を足す:場所を選び、フォルダをたどって HTML を1つ選ぶ。b は「場所の key:道のり」('' は場所の一覧)
  browseHtml(b) {
    const back = `<button class="back" data-act="docback">‹ 戻る</button>`;
    if (!b) {
      if (!this.P) { this.places().then(() => { if (S.docView && S.docView.b === '') render(); }).catch(() => { }); return back + emptyHtml('開いています…'); }
      // 分類のあるところ(AI作成資料)は、分類のフォルダを先に並べる(v23。12.AI作成資料 を分類に分けたので)
      const cats = this.P.filter(P => P.cats).map(P => {
        const k = P.key + ':' + P.root, d = this.dirs[k];
        if (d === undefined) this.list(k, P, P.root, '');
        const fs = d && d.folders ? d.folders.filter(f => !P.cats.test(f.name)) : [];
        return `<h2 class="sec">分類から選ぶ(${esc(P.label)})</h2>
          ${d && d.err ? `<div class="banner">${esc(d.err)}</div>` : !d ? '<div class="foot" style="text-align:left">分類を読み込んでいます…</div>'
            : `<div class="cats">${fs.map(f => `<button class="chip" data-idir="${esc(k + '/' + f.name)}">${IC.folder} ${esc(f.name)}</button>`).join('')}</div>`}`;
      }).join('');
      return `${back}<div class="hero"><div class="d">資料を足す(HTMLを1つ選ぶ)</div><div class="lead">どこから選びますか</div></div>
        ${cats}
        <h2 class="sec">場所から選ぶ</h2>
        <div class="list">${this.P.map(P => `<button class="rec doc" data-idir="${esc(P.key + ':' + P.root)}"><div class="d">${IC.folder} ${esc(P.label)}</div><div class="lead">${esc(P.prefix + P.root)}</div></button>`).join('')}</div>`;
    }
    const i = b.indexOf(':'); const P = this.place(b.slice(0, i)); let rel = b.slice(i + 1);
    if (!P) return back + emptyHtml('場所が見つかりませんでした');
    if (!rel.startsWith(P.root)) rel = P.root;
    const d = this.dirs[b];
    if (!d) { if (d === undefined) this.list(b, P, rel); return back + emptyHtml('フォルダを開いています…'); }
    if (d.err) return back + emptyHtml(esc(d.err));
    return `${back}
      <div class="hero"><div class="d">資料を足す(HTMLを1つ選ぶ)・${esc(P.label)}</div><div class="lead">${esc(rel.slice(P.root.length).replace(/^\//, '') || '(いちばん上)')}</div></div>
      <div class="list" style="margin-top:12px">
        ${d.folders.map(f => `<button class="rec doc" data-idir="${esc(P.key + ':' + rel + '/' + f.name)}"><div class="d">${IC.folder} ${esc(f.name)}</div></button>`).join('')}
        ${d.files.map(f => `<button class="rec doc" data-ifile="${esc(f.id)}"><div class="d">${IC.file} ${esc(f.name)}</div><div class="lead">${jstDay(new Date(f.lastModifiedDateTime).getTime()).slice(5).replace('-', '/')} に更新</div></button>`).join('')}
        ${!d.folders.length && !d.files.length ? emptyHtml('このフォルダにはHTMLがありません') : ''}
      </div>`;
  },
  async list(b, P, rel, redraw) {
    if (this.dirs[b] === null) return; // 開いている最中
    this.dirs[b] = null;
    await null; // 画面を描いている途中で描き直さないように、ひと呼吸おく
    try {
      let kids;
      if (DEMO) kids = this.demoDir(rel);
      else {
        kids = [];
        let url = `/drives/${P.drive}/root:/${encPath(P.base + rel)}:/children?$top=200&$select=id,name,folder,file,lastModifiedDateTime,parentReference`;
        while (url) { const j = await Graph.g(url); kids.push(...j.value); url = j['@odata.nextLink']; }
      }
      this.dirs[b] = {
        folders: kids.filter(k => k.folder && !k.name.startsWith('_')).sort((a, c) => a.name.localeCompare(c.name, 'ja')),
        files: kids.filter(k => k.file && /\.html?$/i.test(k.name)).sort((a, c) => c.lastModifiedDateTime.localeCompare(a.lastModifiedDateTime)),
      };
    } catch (e) {
      if (e instanceof NeedLogin) return;
      this.dirs[b] = { err: e.message || 'フォルダを開けませんでした' };
    }
    if (S.docView && S.docView.b === (redraw != null ? redraw : b)) render();
  },

  // 見本(?demo の時だけ)
  demo(P) {
    const t = n => new Date(Date.now() - n * 864e5).toISOString();
    const r = '01_秘書/見本';
    const mk = (id, rel, n) => this.fromItem({ id, name: rel.split('/').pop(), lastModifiedDateTime: t(n) }, rel, P);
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

// 新着を横にすべらせて見送る(v18)。縦に動かした時は画面のスクロールのまま
const Swipe = { s: null };
document.addEventListener('pointerdown', e => {
  const el = e.target.closest('.inew');
  Swipe.s = el ? { el, id: el.dataset.inew, x: e.clientX, y: e.clientY, dx: 0, on: false } : null;
});
document.addEventListener('pointermove', e => {
  const s = Swipe.s; if (!s) return;
  const dx = e.clientX - s.x, dy = e.clientY - s.y;
  if (!s.on) {
    if (Math.abs(dy) > 10 && Math.abs(dy) >= Math.abs(dx)) { Swipe.s = null; return; }
    if (Math.abs(dx) < 12) return;
    s.on = true; s.el.style.transition = '';
  }
  s.dx = dx;
  s.el.style.transform = `translateX(${dx}px)`;
  s.el.style.opacity = String(Math.max(0.3, 1 - Math.abs(dx) / s.el.offsetWidth));
});
const swipeEnd = () => {
  const s = Swipe.s; Swipe.s = null;
  if (!s || !s.on) return;
  Inbox.swipedAt = Date.now(); // すべらせた後の「押した」で資料を開かない
  if (Math.abs(s.dx) > s.el.offsetWidth * 0.35) {
    s.el.style.transition = 'transform .18s, opacity .18s';
    s.el.style.transform = `translateX(${Math.sign(s.dx) * s.el.offsetWidth}px)`; s.el.style.opacity = '0';
    setTimeout(() => Inbox.swipeSkip(s.id), 180);
  } else {
    s.el.style.transition = 'transform .18s, opacity .18s'; s.el.style.transform = ''; s.el.style.opacity = '';
  }
};
document.addEventListener('pointerup', swipeEnd);
document.addEventListener('pointercancel', swipeEnd);

document.addEventListener('click', e => {
  const sk = e.target.closest('[data-iskip]');
  if (sk) {
    const r = Inbox.skipRows.find(y => y.itemId === sk.dataset.iskip);
    if (!r) return;
    Inbox.picked = Inbox.fromSkip(r);
    enterSub(); Inbox.pick = null; S.docView = { n: Inbox.picked.id, back: S.docView }; render(); return scrollTo(0, 0);
  }
  const nw = e.target.closest('[data-inew]');
  if (nw && Date.now() - (Inbox.swipedAt || 0) < 400) return;
  if (nw) { enterSub(); Inbox.pick = null; S.docView = { n: nw.dataset.inew, back: S.docView }; render(); return scrollTo(0, 0); }
  const dir = e.target.closest('[data-idir]');
  if (dir) { enterSub(); S.docView = { b: dir.dataset.idir, back: S.docView }; render(); return scrollTo(0, 0); }
  const fl = e.target.closest('[data-ifile]');
  if (fl) {
    const b = S.docView.b; const i = b.indexOf(':'); const P = Inbox.place(b.slice(0, i)); const rel = b.slice(i + 1);
    const it = ((Inbox.dirs[b] || {}).files || []).find(f => f.id === fl.dataset.ifile);
    if (!it || !P) return;
    Inbox.picked = Inbox.fromItem(it, rel + '/' + it.name, P);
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
    case 'auto': Inbox.autoSort(); return;
    case 'browse': enterSub(); S.docView = { b: '', back: S.docView }; render(); return scrollTo(0, 0);
    case 'keep': if (x) Inbox.keep(x, a.dataset.v); return;
    case 'skip': if (x) Inbox.skip(x); return;
  }
});
