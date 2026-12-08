'use strict';
// 見える化(2026-12-01 追加)。テーマ:アプリを通して、日々見えないものが見えるようになる
//  1. 止まっているもの:ToDo が何日そのままか(追加日から数える)
//  3. AIが代わりにやった仕事:本人の共有ログ.md の行数を、週ごと・仕事の種類ごとに数える
// (2. 決まったことの追跡は meeting.js)
// app.js より先に読み込む。中の関数は app.js の道具を、呼ばれた時に使う。

// 共有ログの場所(サインインした人ごと)。drive・base は CFG.shelf と同じもの(共通フォルダがある場所)
const LOGS = { 'morimitsu@ohric.jp': '01_秘書/森光/共有ログ.md' };
// 「省けた時間」の目安。1行=1つの仕事を、人が自分でやると30分かかったとして数える(仮の決め。変えてよい)
const MIN_PER_TASK = 30;
const YEN_PER_HOUR = 3000; // 会社の決まり:社員の手間 3,000円/時間

const daysBetween = (a, b) => Math.round((new Date(b + 'T00:00:00Z') - new Date(a + 'T00:00:00Z')) / 864e5);
const ageOf = t => (t.added ? Math.max(0, daysBetween(t.added, today())) : null);
// ToDo のカードに出す「○日目」(8日以上だけ。15日以上は赤)
function ageHtml(t) {
  const a = ageOf(t);
  if (t.done || a == null || a < 8) return '';
  return `<span class="age${a >= 15 ? ' old' : ''}">${a}日目</span>`;
}
// 仕事の種類を大きくまとめる(共有ログの「ロール」欄は書き方がばらばらなため)
const ROLE_GROUPS = [
  ['秘書', /秘書|ToDo|朝/], ['総務', /総務|ISO|台帳|入退社|設備/], ['営業', /営業|カタログ|レントオール(?!月報)|見積|求人/],
  ['財務', /財務|月報|月次|委託料|資金/], ['人事', /人事|RA|評価|研修|教材/], ['会議・PM', /PM|会議|議事録|Plaud/], ['制作', /モーション|デザイン|HTML|アプリ試作/],
];
const roleGroup = r => (ROLE_GROUPS.find(([, re]) => re.test(r)) || ['その他'])[0];

const Insight = {
  log: null, // [{day, role, text}]
  logErr: '',
  async load() {
    try {
      if (DEMO) { this.log = this.demoLog(); return; }
      const me = ls.get('me'), sh = CFG.shelf && CFG.shelf[me], path = LOGS[me];
      if (!sh || !path) { this.log = []; return; }
      const j = await Graph.g(`/drives/${sh.drive}/root:/${encPath(sh.base + path)}`);
      const r = await fetch(j['@microsoft.graph.downloadUrl'], { cache: 'no-store' });
      if (!r.ok) throw new Error('共有ログを読めませんでした');
      this.log = this.parse(await r.text());
      this.logErr = '';
    } catch (e) {
      if (e instanceof NeedLogin) return;
      this.log = this.log || []; this.logErr = e.message || '共有ログを読めませんでした';
    }
    if (S.tab === 'todo' && !S.talk) render(); // 見える化は「今日」タブの下(v16)
  },
  parse(md) {
    return md.split(/\r?\n/).map(l => l.match(/^\|\s*(20\d\d-\d\d-\d\d)[^|]*\|([^|]*)\|([^|]*)\|/)).filter(Boolean)
      .map(m => ({ day: m[1], role: m[2].trim(), text: m[3].trim().replace(/\*\*/g, '') }));
  },
  demoLog() {
    const d = n => jstDay(Date.now() - n * 864e5);
    const r = ['秘書', '総務', '営業', '財務', '研修教材', 'PM'];
    const out = [];
    for (let i = 0; i < 70; i++) out.push({ day: d(Math.floor(i * 0.8)), role: r[i % r.length], text: `見本の作業 ${70 - i}(下書き・整理・集計など)` });
    return out.reverse(); // 本物の共有ログと同じく、古い順(下が新しい)
  },

  // 1. 止まっているもの
  // noCards:「今日」タブでは、上の ToDo の一覧と同じカードを2回出さない(v27)
  stuckHtml(noCards) {
    const op = open().filter(t => t.added);
    if (!op.length) return '';
    const B = [['3日以内', a => a <= 3], ['4〜7日', a => a >= 4 && a <= 7], ['8〜14日', a => a >= 8 && a <= 14], ['15日以上', a => a >= 15]];
    const cnt = B.map(([l, f]) => [l, op.filter(t => f(ageOf(t))).length]);
    const max = Math.max(1, ...cnt.map(c => c[1]));
    const jc = op.filter(t => ['判断', '確認', '送信待ち'].includes(t.kind)).sort((a, b) => ageOf(b) - ageOf(a)).slice(0, 5);
    const avg = Math.round(op.reduce((s, t) => s + ageOf(t), 0) / op.length);
    return `<h2 class="sec">止まっているもの</h2>
      <div class="box">
        <div class="ibig"><b>${cnt[3][1]}</b>件が15日以上そのまま <span>(未対応 ${op.length}件・平均 ${avg}日)</span></div>
        <div class="bars">${cnt.map(([l, n], i) => `<div class="brow"><span class="bl">${l}</span><span class="bt"><i class="b${i}" style="width:${Math.round(n / max * 100)}%"></i></span><span class="bn">${n}</span></div>`).join('')}</div>
      </div>
      ${jc.length && !noCards ? `<h2 class="sec">ずっと残っている判断・確認・送信待ち</h2><div class="list">${jc.map(cardHtml).join('')}</div>` : ''}`;
  },

  // 3. AIが代わりにやった仕事
  aiHtml() {
    const L = this.log;
    if (!L) return '';
    if (!L.length) return this.logErr ? `<h2 class="sec">AIが代わりにやった仕事</h2><div class="box"><p style="color:var(--sub)">${esc(this.logErr)}</p></div>` : '';
    const td = today();
    const wkStart = d => addDays(d, -((new Date(d + 'T00:00:00Z').getUTCDay() + 6) % 7)); // 月曜はじまり
    const weeks = [];
    for (let i = 7; i >= 0; i--) { const s = addDays(wkStart(td), -7 * i); weeks.push({ s, n: L.filter(x => x.day >= s && x.day < addDays(s, 7)).length }); }
    const max = Math.max(1, ...weeks.map(w => w.n));
    const thisW = weeks[weeks.length - 1].n, lastW = weeks[weeks.length - 2].n;
    const m = td.slice(0, 7), month = L.filter(x => x.day.startsWith(m));
    const pm = addDays(m + '-01', -1).slice(0, 7), prevMonth = L.filter(x => x.day.startsWith(pm));
    const base = month.length >= 5 ? month : prevMonth; const baseLabel = base === month ? '今月' : '先月';
    const groups = {}; base.forEach(x => { const g = roleGroup(x.role); groups[g] = (groups[g] || 0) + 1; });
    const gs = Object.entries(groups).sort((a, b) => b[1] - a[1]);
    const hours = Math.round(base.length * MIN_PER_TASK / 60);
    const latest = L.slice(-4).reverse();
    return `<h2 class="sec">AIが代わりにやった仕事</h2>
      <div class="box">
        <div class="ibig"><b>${thisW}</b>件 今週 <span>(先週 ${lastW}件)</span></div>
        <div class="spark">${weeks.map((w, i) => `<span title="${fmtDay(w.s)}の週 ${w.n}件"><i style="height:${Math.max(4, Math.round(w.n / max * 100))}%"${i === weeks.length - 1 ? ' class="now"' : ''}></i></span>`).join('')}</div>
        <div class="sparkl"><span>8週前</span><span>今週</span></div>
        <div class="ibig" style="margin-top:12px"><b>${base.length}</b>件 ${baseLabel} <span>・目安 約${hours}時間・約${(hours * YEN_PER_HOUR).toLocaleString()}円分</span></div>
        <div class="chips2">${gs.map(([g, n]) => `<span>${esc(g)}<b>${n}</b></span>`).join('')}</div>
        <div class="inote">目安は「1件を人がやると${MIN_PER_TASK}分」「1時間${YEN_PER_HOUR.toLocaleString()}円」として数えたもの。元は共有ログ.md の行数</div>
      </div>
      <div class="box" style="margin-top:10px"><ul>${latest.map(x => `<li><span class="ld">${fmtDay(x.day)} ${esc(roleGroup(x.role))}</span>${esc(x.text.length > 70 ? x.text.slice(0, 70) + '…' : x.text)}</li>`).join('')}</ul></div>`;
  },
};
