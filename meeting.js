'use strict';
// 会議の議題(2026-12-01 追加)
// 議題は SharePoint のリストに置く。アプリは「サインインした人が見られるリスト」だけを読む。
// だれが何を見られるかは SharePoint の見られる人の設定で決まる(アプリでは絞らない)。
// 経営の議題は役員専用、営業・保全・その他はマネジメントチームに置く(マネジメントチームには社外の方もいるため)。
// app.js より先に読み込む。中の関数は app.js の道具(esc・fmtDay・Graph・render など)を、呼ばれた時に使う。

const MEET = {
  name: 'マネジメント会議',
  weekday: 2, // 毎週火曜(2026-11-17〜 毎週火10時)
  sources: [
    // 分野は2026-12-02に8つに増やした(本人の依頼)。リストの Area 列の選び方も同じ8つ
    { key: 'mg', site: 'ohric3411.sharepoint.com:/sites/manegment', list: '会議の議題', areas: ['営業', '人事・採用', '制度・ルール', '工場・生産', '保全', '財務・経理', 'IT・AI', 'その他'], label: 'マネジメントチーム' },
    // 経営の議題:Teams「役員専用」をプライベートにしてから、役員専用のサイトにリストを作る。site はその時に入れる
    { key: 'ex', site: '', list: '会議の議題(経営)', areas: ['経営'], label: '役員専用' },
  ],
};
const AREAS = ['経営', '営業', '人事・採用', '制度・ルール', '工場・生産', '保全', '財務・経理', 'IT・AI', 'その他'];
const M_STATUS = ['未', '話した', '持ち越し'];
const MEET_FIELDS = 'Title,Area,MeetDay,Detail,Owner,Tanto,Link,Status,Result,Follow';
const addDays = (d, n) => { const x = new Date(d + 'T00:00:00Z'); x.setUTCDate(x.getUTCDate() + n); return x.toISOString().slice(0, 10); };
const nextMeet = (from = today()) => { let d = from; for (let i = 0; i < 7 && new Date(d + 'T00:00:00Z').getUTCDay() !== MEET.weekday; i++) d = addDays(d, 1); return d; };
const normMeet = (f, src) => ({
  id: String(f.id), src, title: f.Title || '', area: AREAS.includes(f.Area) ? f.Area : 'その他', day: dayOf(f.MeetDay),
  detail: plain(f.Detail).trim(), owner: f.Owner || '', tanto: f.Tanto || '', link: f.Link || '',
  status: M_STATUS.includes(f.Status) ? f.Status : '未', result: plain(f.Result).trim(),
  follow: f.Follow === '済' ? '済' : '', // 決まったことを実際にやり終えたか(2026-12-01 追加)
});
// 議題の資料のリンク(v37):資料の棚に同じ資料があれば、アプリの中で開くボタンにする。
// Link には資料の場所(例:デスクトップ/99.森光専用（非公開）/12.AI作成資料/…/資料.html)か URL を入れる
function meetDocOf(link) {
  const s = String(link || '').trim().replace(/^\/+/, '');
  if (!s || /^https?:/i.test(s) || !Array.isArray(S.docs)) return null;
  return S.docs.find(d => d.itemPath && (s === d.itemPath || s === d.place || s === 'デスクトップ/' + d.place || d.itemPath.endsWith('/' + s))) || null;
}
function meetLinkHtml(link) {
  const d = meetDocOf(link);
  if (d) return `<button class="chip" data-doc="${esc(d.id)}">アプリで開く ›</button> <span style="font-size:12px;color:#595959">${esc(d.title)}</span>`;
  if (/^https?:/i.test(String(link).trim())) return linkHtml(link);
  return `${esc(link)}<br><span style="font-size:12px;color:#595959">資料の棚に入っていないため、アプリでは開けません</span>`;
}
// 議題の追加待ちファイル(v37):Claude がパソコンで書き(OneDriveで同期)、本人がアプリを開いた時にリスト「会議の議題」へ入れる。
// Chrome を使わずに議題を出すため。置き場所は資料の棚と同じフォルダ。入れた印はこの端末に覚え、二重に入れない
const MEET_PENDING = '01_秘書/森光/秘書ToDo連携/会議の議題_追加待ち.json';
async function meetPushPending(st) {
  const sh = CFG.shelf[ls.get('me')];
  if (!sh) return 0;
  let items = [];
  try {
    const j = await Graph.g(`/drives/${sh.drive}/root:/${encPath(sh.base + MEET_PENDING)}`);
    const r = await fetch(j['@microsoft.graph.downloadUrl'], { cache: 'no-store' });
    if (!r.ok) return 0;
    items = (await r.json()).items || [];
  } catch (e) { if (e instanceof NeedLogin) throw e; return 0; } // ファイルが無い時は何もしない
  const done = new Set(ls.get('meetPushed') || []);
  let n = 0;
  for (const it of items) {
    const key = it.key || (it.Title + '|' + it.MeetDay);
    if (!it.Title || !it.MeetDay || done.has(key)) continue;
    const day = String(it.MeetDay).slice(0, 10);
    // すでに同じ日に同じ議題があれば入れない(別の端末で入れた時など)
    if (st.items.some(x => x.day === day && x.title === it.Title)) { done.add(key); continue; }
    const area = AREAS.includes(it.Area) ? it.Area : 'その他';
    const src = MEET.sources.find(s => s.areas.includes(area) && st.srcs.includes(s.key));
    if (!src) continue; // 置き場所が見られない分野は、見られるようになるまで待つ
    const f = { Title: it.Title, Area: area, MeetDay: day + 'T00:00:00Z', Detail: it.Detail || '', Owner: myName(), Tanto: it.Tanto || myName(), Link: it.Link || '', Status: '未' };
    try {
      const id = await MeetGraph.add(src.key, f);
      st.items.push(normMeet({ ...f, id }, src.key));
      done.add(key); n++;
    } catch (e) { if (e instanceof NeedLogin) throw e; }
  }
  ls.set('meetPushed', [...done].slice(-300));
  return n;
}
// サインインした人の名前(トークンの name)
function myName() {
  try {
    const t = ls.get('tok');
    const p = JSON.parse(decodeURIComponent(escape(atob(t.at.split('.')[1].replace(/-/g, '+').replace(/_/g, '/')))));
    return p.name || ls.get('me') || '';
  } catch { return ls.get('me') || ''; }
}

const MeetGraph = {
  // 見られるリストだけを返す(見られない・まだ無いリストは黙って飛ばす)
  async lists() {
    let ids = ls.get('meetids');
    if (ids && ids.me === ls.get('me')) return ids.v;
    const v = [];
    for (const s of MEET.sources) {
      if (!s.site) continue;
      try {
        const site = await Graph.g(`/sites/${s.site}`);
        const ls2 = (await Graph.g(`/sites/${site.id}/lists?$select=id,displayName&$top=200`)).value;
        const l = ls2.find(x => x.displayName === s.list);
        if (l) v.push({ key: s.key, sid: site.id, lid: l.id });
      } catch (e) { if (e instanceof NeedLogin) throw e; }
    }
    // 1つも見つからない時は覚えない(あとでリストが作られた時に、次に開けば見つかるように)
    if (v.length) ls.set('meetids', { me: ls.get('me'), v });
    return v;
  },
  async load() {
    const L = await this.lists();
    const out = [];
    for (const l of L) {
      try {
        let url = `/sites/${l.sid}/lists/${l.lid}/items?$top=500&$expand=fields($select=${MEET_FIELDS})`;
        while (url) { const j = await Graph.g(url); out.push(...j.value.map(x => normMeet({ ...x.fields, id: x.id }, l.key))); url = j['@odata.nextLink']; }
      } catch (e) { if (e instanceof NeedLogin) throw e; }
    }
    return { items: out, srcs: L.map(l => l.key) };
  },
  async where(key) {
    const l = (await this.lists()).find(x => x.key === key);
    if (!l) throw new Error('議題の置き場所が見つかりません');
    return l;
  },
  async add(key, f) {
    const l = await this.where(key);
    const j = await Graph.g(`/sites/${l.sid}/lists/${l.lid}/items`, { method: 'POST', body: JSON.stringify({ fields: f }) });
    return String(j.id);
  },
  async patch(key, id, f) {
    const l = await this.where(key);
    await Graph.g(`/sites/${l.sid}/lists/${l.lid}/items/${id}/fields`, { method: 'PATCH', body: JSON.stringify(f) });
  },
};

// 見本(?demo の時だけ。実在の名前は入れない)
// app.js の道具を使うので、最初に使う時に作る
let meetDemo = null;
const makeMeetDemo = () => {
  const nx = nextMeet(), pv = addDays(nx, -7);
  let n = 900;
  const it = (id, area, day, title, detail, owner, tanto, status, result) => ({ id: String(id), src: area === '経営' ? 'ex' : 'mg', title, area, day, detail, owner, tanto, link: '', status, result: result || '', follow: '' });
  const pv2 = addDays(nx, -14);
  const items = [
    it(901, '経営', nx, '来期の設備投資の順番', '工場の機械の入れ替えと、店舗の改装のどちらを先にするか', '見本 一郎', '見本 一郎', '未'),
    it(902, '営業', nx, '年末のイベント案件の人の割り振り', '12月の週末に3件重なっている', '見本 花子', '見本 花子', '未'),
    it(903, '保全', nx, '水洗機の点検の日程', 'メーカーの点検を1月にするか2月にするか', '見本 次郎', '見本 次郎', '未'),
    it(904, '営業', pv, '新しいカタログの使い方', '店舗での見せ方を決める', '見本 花子', '見本 花子', '持ち越し'),
    it(905, 'その他', pv, '忘年会の日程', '', '見本 一郎', '見本 一郎', '話した', '12/20に決定。店の予約を取る'),
    it(906, '営業', pv2, '問い合わせの返事の早さ', '', '見本 花子', '見本 花子', '話した', '返事は24時間以内。店ごとに当番を決める'),
    it(907, '保全', pv2, '工場の床の補修', '', '見本 次郎', '見本 次郎', '話した', '見積を2社から取る'),
  ];
  return {
    async load() { await new Promise(r => setTimeout(r, 150)); return { items: items.map(x => ({ ...x })), srcs: ['mg', 'ex'] }; },
    async add(key, f) { const id = String(++n); items.push({ id, src: key, title: f.Title, area: f.Area, day: dayOf(f.MeetDay), detail: f.Detail || '', owner: f.Owner || '', tanto: f.Tanto || '', link: f.Link || '', status: '未', result: '' }); return id; },
    async patch(key, id, f) { const x = items.find(y => y.id === id); if (!x) return; if (f.Status) x.status = f.Status; if ('Result' in f) x.result = f.Result; if ('Follow' in f) x.follow = f.Follow; },
  };
};

const Meet = {
  st: { items: [], srcs: [], day: null, area: 'all', open: null, loaded: false, err: '' },
  store() { return DEMO ? (meetDemo = meetDemo || makeMeetDemo()) : MeetGraph; },
  async load() {
    try {
      const d = await this.store().load();
      Object.assign(this.st, d, { loaded: true, err: '' });
      if (!this.st.day) this.st.day = nextMeet();
      if (!DEMO) { // 追加待ちの議題をリストへ入れる(v37)
        const n = await meetPushPending(this.st);
        if (n) toast(`Claudeが用意した議題を${n}件、会議に出しました`);
      }
    } catch (e) {
      if (e instanceof NeedLogin) return;
      this.st.loaded = true; this.st.err = e.message || '読み込めませんでした';
    }
    if (S.tab === 'meet') render();
  },
  // 選んだ日の議題(次回の会議には、前の会議から持ち越したものも出す)
  itemsOf(day) {
    const nx = nextMeet();
    return this.st.items.filter(x => x.day === day || (day === nx && x.status === '持ち越し' && x.day && x.day < day));
  },
  areasICanSee() {
    // 見られる置き場所の分野だけを出す
    return AREAS.filter(a => MEET.sources.some(s => s.areas.includes(a) && this.st.srcs.includes(s.key)));
  },
  card(x, day) {
    const open = this.st.open === x.id;
    const carried = x.day !== day;
    return `<div class="mcard a-${esc(x.area)}${x.status === '話した' ? ' done' : ''}" data-mid="${esc(x.id)}">
      <div class="mtop" data-mact="toggle">
        <div class="meta"><span class="tag atag">${esc(x.area)}</span>
          ${x.status !== '未' && !carried ? `<span class="mst s-${esc(x.status)}">${esc(x.status)}</span>` : ''}
          ${carried ? `<span class="mst s-持ち越し">${fmtDay(x.day)}から持ち越し</span>` : ''}</div>
        <div class="title">${esc(x.title)}</div>
        <div class="mwho">${x.owner ? `出した人:${esc(x.owner)}` : ''}${x.tanto && x.tanto !== x.owner ? ` ・ 担当:${esc(x.tanto)}` : ''}</div>
      </div>
      ${open ? `<div class="mbody">
        ${x.detail ? `<div class="note" style="display:block;-webkit-line-clamp:unset">${esc(x.detail)}</div>` : ''}
        ${x.link ? `<div class="more" style="display:block">資料:${meetLinkHtml(x.link)}</div>` : ''}
        <div class="mbtns">${['話した', '持ち越し', '未'].map(s => `<button class="chip${x.status === s ? ' on' : ''}" data-mact="st" data-v="${s}">${s === '未' ? 'まだ' : s}</button>`).join('')}</div>
        <div class="field" style="margin:10px 0 0"><label>決まったこと</label><textarea rows="2" data-mres>${esc(x.result)}</textarea></div>
        <button class="btn main msave" data-mact="res">決まったことを保存</button>
      </div>` : (x.result ? `<div class="mres">決まったこと:${esc(x.result)}</div>` : '')}
    </div>`;
  },
  render() {
    const M = this.st;
    if (!M.loaded) return '<div class="empty">読み込み中…</div>';
    const day = M.day || nextMeet();
    const nx = nextMeet();
    const areas = this.areasICanSee();
    if (!areas.length) {
      return `<div class="empty"><span class="big">${IC.folder}</span>議題の置き場所がまだないか、見られる議題がありません。${M.err ? `<br><span style="font-size:13px">${esc(M.err)}</span>` : ''}<br><span style="font-size:13px">置き場所(SharePointのリスト)はClaudeが作ります。</span></div>`;
    }
    const all = this.itemsOf(day);
    if (M.area !== 'all' && !all.some(x => x.area === M.area)) M.area = 'all'; // 議題のない分野で絞っていたら、すべてに戻す
    const list =all.filter(x => M.area === 'all' || x.area === M.area);
    const groups = areas.map(a => [a, list.filter(x => x.area === a)]).filter(([, xs]) => xs.length);
    const label = day === nx ? '次回' : day < nx ? '過去の会議' : '先の会議';
    return `
      <div class="hero mhero"><div class="d">${label}・${esc(MEET.name)}</div>
        <div class="mday"><button class="iconbtn" data-mact="prev" aria-label="前の会議">‹</button>
          <div class="lead">${fmtDay(day)}</div>
          <button class="iconbtn" data-mact="next" aria-label="次の会議">›</button></div>
        ${day !== nx ? '<button class="toggle" data-mact="today" style="justify-content:center;padding:4px 0">次回の会議へ</button>' : ''}</div>
      ${(() => { // 分野が増えたので(v21)、数字と絞り込みは議題のある分野だけ出す
        const has = areas.filter(a => all.some(x => x.area === a));
        return `<div class="tiles"><div class="tile"><div class="v">${all.length}</div><div class="l">議題</div></div>${has.map(a => `<div class="tile"><div class="v">${all.filter(x => x.area === a).length}</div><div class="l">${a}</div></div>`).join('')}</div>`;
      })()}
      ${areas.filter(a => all.some(x => x.area === a)).length > 1 ? `<div class="chips" style="margin-top:12px">${[['all', 'すべて'], ...areas.filter(a => all.some(x => x.area === a)).map(a => [a, a])].map(([k, l]) => `<button class="chip${M.area === k ? ' on' : ''}" data-mact="area" data-v="${k}">${l}</button>`).join('')}</div>` : ''}
      ${groups.map(([a, xs]) => `<h2 class="sec">${a} <span class="n">${xs.length}</span></h2><div class="list">${xs.map(x => this.card(x, day)).join('')}</div>`).join('')
        || emptyHtml(day >= nx ? 'この会議の議題はまだありません。上の＋で出せます' : 'この日の議題はありません')}
      ${day === nx ? this.followHtml() : ''}
      <div class="foot">見られるのは、あなたが入っているチームの議題だけです</div>`;
  },
  // 2. 決まったことの追跡:会議で決まったのに、まだ「済んだ」になっていないもの(担当ごと)
  followHtml() {
    const td = today();
    const xs = this.st.items.filter(x => x.result && x.status === '話した' && x.follow !== '済' && x.day && x.day < td)
      .sort((a, b) => a.day.localeCompare(b.day));
    const late = xs.filter(x => addDays(x.day, 7) <= td); // 次の会議の日をすぎた
    const by = new Map();
    xs.forEach(x => { const k = x.tanto || x.owner || '(担当なし)'; if (!by.has(k)) by.set(k, []); by.get(k).push(x); });
    return `<h2 class="sec">決まったことの追跡 <span class="n">${xs.length}</span></h2>
      ${xs.length ? `<div class="box"><div class="ibig"><b>${late.length}</b>件が、次の会議をすぎてもまだ済んでいない</div></div>
      ${[...by.entries()].map(([who, ys]) => `<div class="fgrp"><div class="fwho">${esc(who)} <span>${ys.length}件</span></div>
        <div class="list">${ys.map(x => {
          const n = daysBetween(x.day, td), over = addDays(x.day, 7) <= td;
          return `<div class="fcard${over ? ' over' : ''}" data-mid="${esc(x.id)}">
            <div class="fbody"><div class="fres">${esc(x.result)}</div>
              <div class="mwho">${fmtDay(x.day)}の会議「${esc(x.title)}」・${n}日たった${over ? ' ・<b>次の会議をすぎた</b>' : ''}</div></div>
            <button class="fdone" data-mact="follow">済んだ</button></div>`;
        }).join('')}</div></div>`).join('')}`
        : '<div class="empty" style="padding:16px 0">決まったことは、すべて済んでいます</div>'}`;
  },
  async setFollow(x) {
    x.follow = '済'; render();
    try { await this.store().patch(x.src, x.id, { Follow: '済' }); toast('済んだ、にしました', () => this.unFollow(x)); }
    catch (e) { x.follow = ''; render(); toast('保存できませんでした'); }
  },
  async unFollow(x) {
    x.follow = ''; render();
    try { await this.store().patch(x.src, x.id, { Follow: '' }); } catch (e) { x.follow = '済'; render(); toast('戻せませんでした'); }
  },
  // 議題を出す画面
  openSheet() {
    const areas = this.areasICanSee();
    if (!areas.length) return toast('議題の置き場所がまだありません');
    this.f = { area: areas.includes('営業') ? '営業' : areas[0] };
    $('#mTitle').value = ''; $('#mDetail').value = ''; $('#mLink').value = ''; $('#mTanto').value = '';
    $('#mDay').value = this.st.day && this.st.day >= nextMeet() ? this.st.day : nextMeet();
    this.drawAreas(); $('#mSave').disabled = true;
    $('#shade').classList.add('on'); $('#msheet').classList.add('on');
    setTimeout(() => $('#mTitle').focus(), 250);
  },
  closeSheet() { $('#msheet').classList.remove('on'); $('#shade').classList.remove('on'); },
  drawAreas() {
    $('#mAreas').innerHTML = this.areasICanSee().map(a => `<button class="chip${this.f.area === a ? ' on' : ''}" data-marea="${a}">${a}</button>`).join('');
    $('#mAreaNote').textContent = this.f.area === '経営' ? '経営の議題は、役員専用(社長・取締役)だけが見られます' : '経営以外の議題は、マネジメントチームの人が見られます';
  },
  async save() {
    const title = $('#mTitle').value.trim(); if (!title) return;
    const src = MEET.sources.find(s => s.areas.includes(this.f.area) && this.st.srcs.includes(s.key));
    if (!src) return toast('この分野の置き場所がありません');
    const day = $('#mDay').value || nextMeet();
    const f = { Title: title, Area: this.f.area, MeetDay: day + 'T00:00:00Z', Detail: $('#mDetail').value.trim(), Owner: myName(), Tanto: $('#mTanto').value.trim() || myName(), Link: $('#mLink').value.trim(), Status: '未' };
    $('#mSave').disabled = true;
    try {
      const id = await this.store().add(src.key, f);
      this.st.items.push(normMeet({ ...f, id, MeetDay: f.MeetDay }, src.key));
      this.st.day = day; this.st.area = 'all';
      this.closeSheet(); render(); toast('議題を出しました');
    } catch (e) {
      $('#mSave').disabled = false;
      if (e instanceof NeedLogin) { this.closeSheet(); return renderSignin('もう一度サインインしてください'); }
      toast('出せませんでした。' + (e.message || ''));
    }
  },
  async setStatus(x, v) {
    const old = x.status; x.status = v; render();
    try { await this.store().patch(x.src, x.id, { Status: v }); toast(v === '持ち越し' ? '次回の会議に持ち越します' : v === '話した' ? '話した、にしました' : 'まだ、に戻しました'); }
    catch (e) { x.status = old; render(); toast('保存できませんでした'); }
  },
  async saveResult(x, v) {
    try { await this.store().patch(x.src, x.id, { Result: v }); x.result = v; toast('決まったことを保存しました'); render(); }
    catch (e) { toast('保存できませんでした'); }
  },
};

document.addEventListener('click', e => {
  const ar = e.target.closest('[data-marea]');
  if (ar) { Meet.f.area = ar.dataset.marea; Meet.drawAreas(); return; }
  const a = e.target.closest('[data-mact]');
  if (!a) return;
  const M = Meet.st;
  const card = a.closest('[data-mid]');
  const x = card && M.items.find(y => y.id === card.dataset.mid);
  switch (a.dataset.mact) {
    case 'toggle': if (e.target.closest('a')) return; M.open = M.open === x.id ? null : x.id; return render();
    case 'st': return Meet.setStatus(x, a.dataset.v);
    case 'follow': return Meet.setFollow(x);
    case 'res': return Meet.saveResult(x, card.querySelector('[data-mres]').value.trim());
    case 'area': M.area = a.dataset.v; return render();
    case 'prev': M.day = addDays(M.day || nextMeet(), -7); M.open = null; render(); return scrollTo(0, 0);
    case 'next': M.day = addDays(M.day || nextMeet(), 7); M.open = null; render(); return scrollTo(0, 0);
    case 'today': M.day = nextMeet(); M.open = null; render(); return scrollTo(0, 0);
  }
});
