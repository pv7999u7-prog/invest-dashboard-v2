// 每日盤前儀表板：Mac mini 每個平日早上產生（stock-analyst），寫在試算表「每日分析」D 欄（JSON）；
// Apps Script 37 版起跟 0050 建議一起回傳（state.raw._etf.daily），推播也合成同一則。
// 設計：先看大標題、三個市場燈號、圖表；想看細節再點。數字全部是程式算的，文字是 AI 寫的短句。
'use strict';

const dailyS = { view: null, hold: null, sec: null, open: {}, unread: [], rdate: '' };

const dNum = (v, d = 1) => (v == null || isNaN(v) ? '—' : Number(v).toLocaleString('en-US', { minimumFractionDigits: d, maximumFractionDigits: d }));
const dPct = v => (v == null ? '—' : (v > 0 ? '+' : v < 0 ? '−' : '') + Math.abs(v).toFixed(1) + '%');
const dTone = v => (v == null || Math.abs(v) < 0.05 ? 'mute' : v > 0 ? 'up' : 'down');
const dLight = l => esc(l || '');

function dailyParse(r) {
  if (!r) return null;
  if (r._v) return r._v;
  try { r._v = JSON.parse(r.data); } catch (e) { r._v = null; }
  return r._v;
}
const dailyList = () => { const E = state.raw && state.raw._etf; return ((E && E.daily) || []).filter(r => dailyParse(r)); };
const twToday = () => new Date(Date.now() + 8 * 3600e3).toISOString().slice(0, 10);

/* ---------- 未讀：最新一份報告的每個區塊，點過才算讀過（記在這台裝置） ---------- */
const DREAD = 'invest-daily-read';
function dSecIds(v) {
  return ['idx', 'hold', 'sec', 'inst', v.news && v.news.length ? 'news' : '', v.earn && v.earn.length ? 'earn' : '', 'crypto',
    v.pod && v.pod.length ? 'pod' : '', v.events && v.events.length ? 'events' : '', v.long && v.long.length ? 'long' : '',
    (v.diverge && v.diverge.length) || v.checks ? 'chk' : ''].filter(Boolean);
}
function dReadSave(st) { try { localStorage.setItem(DREAD, JSON.stringify(st)); } catch (e) {} }
// r：一份報告。回傳還沒點過的區塊 id；第一次用（還沒有紀錄）就把目前這份當成讀過，之後的新報告才標未讀
function dUnreadIds(r) {
  const v = r && dailyParse(r);
  if (!v) return [];
  const ids = dSecIds(v);
  let raw = null;
  try { raw = localStorage.getItem(DREAD); } catch (e) {}
  if (raw == null) { dReadSave({ date: r.date, read: ids }); return []; }
  let st = {};
  try { st = JSON.parse(raw) || {}; } catch (e) {}
  const read = st.date === r.date ? (st.read || []) : [];
  return ids.filter(id => read.indexOf(id) < 0);
}
function dMarkRead(date, id) {
  let st = {};
  try { st = JSON.parse(localStorage.getItem(DREAD) || '{}') || {}; } catch (e) {}
  if (st.date !== date) st = { date, read: [] };
  if (st.read.indexOf(id) < 0) st.read.push(id);
  dReadSave(st);
  dAppBadge();
}
// 主畫面 App 圖示上的數字：最新報告還有幾個區塊沒讀（推播來的時候 sw.js 會先標 1）
function dAppBadge() {
  const list = dailyList(), n = list.length ? dUnreadIds(list[list.length - 1]).length : 0;
  try {
    if (n && navigator.setAppBadge) navigator.setAppBadge(n).catch(() => {});
    else if (!n && navigator.clearAppBadge) navigator.clearAppBadge().catch(() => {});
  } catch (e) {}
  return n;
}

/* ---------- 圖表（純 HTML，不用套件） ---------- */
// 正負橫條：名稱｜以 0 為中心的長條｜數值。點一列看說明（tip）
// 比例尺用第二大的值（最多 1.6 倍），避免單一極端值（例如比特幣 −16%）把其他長條壓扁；超出的長條畫滿並標 »
function dBars(rows, unit, fmt) {
  const abs = rows.map(r => Math.abs(r.v || 0)).sort((a, b) => b - a);
  const max = Math.max(1e-9, Math.min(abs[0], (abs[1] || abs[0]) * 1.6));
  return `<div class="dbars">${rows.map(r => {
    const over = Math.abs(r.v || 0) > max, w = r.v == null ? 0 : Math.max(2, Math.min(1, Math.abs(r.v) / max) * 50), t = dTone(r.v);
    return `<div class="dbar"><span class="dn">${esc(r.n)}${r.l ? ' ' + dLight(r.l) : ''}</span>
      <span class="dtrack"><i class="dfill ${t}" style="${r.v < 0 ? `right:50%;width:${w}%` : `left:50%;width:${w}%`}"></i><i class="dzero"></i>${over ? `<b class="dover" style="${r.v < 0 ? 'left:0' : 'right:0'}">»</b>` : ''}</span>
      <span class="dv ${t}">${fmt ? fmt(r.v) : dPct(r.v)}${unit || ''}</span></div>`;
  }).join('')}</div>`;
}

function dSection(id, title, preview, body, open) {
  const o = dailyS.open[id] != null ? dailyS.open[id] : !!open;
  return `<details class="fold dsec" data-dsec="${id}"${o ? ' open' : ''}><summary><div class="dst"><b>${title}${dailyS.unread.indexOf(id) >= 0 ? '<i class="dunread">未讀</i>' : ''}</b>${preview ? `<span>${preview}</span>` : ''}</div><span class="chev">›</span></summary><div class="dsb">${body}</div></details>`;
}
const dItems = list => (list || []).map(x => `<div class="ditem"><b>${esc(x.t)}</b>${x.d ? `<p>${esc(x.d)}</p>` : ''}${x.src ? `<small>${esc(x.src)}</small>` : ''}</div>`).join('');
const dList = list => (list || []).length ? `<ul class="ben rl">${list.map(x => `<li>${esc(x)}</li>`).join('')}</ul>` : '';

/* ---------- 頂部：大標題＋三個市場＋三件事 ---------- */
function dailyHero(v, r, old) {
  return `<div class="dhero"><div class="etf-top"><span class="pill mute">📊 盤前</span><span class="etf-date">${esc(v.date)}${v.at ? '・' + esc(v.at.slice(11)) : ''}</span></div>
    <div class="dhead">${esc(v.headline)}</div>
    ${old ? `<p class="hint" style="margin:0 0 8px">今天的還沒產生，這是 ${esc(v.date)} 的。</p>` : ''}
    <div class="dmk">${v.markets.map(m => `<div class="dm ${dTone(m.chg)}"><div class="dml">${esc(m.k)} ${dLight(m.l)}</div><div class="dmc">${dPct(m.chg)}</div><div class="dms">${esc(m.say)}</div></div>`).join('')}</div>
    ${v.top && v.top.length ? `<ol class="dtop">${v.top.map(t => `<li>${esc(t)}</li>`).join('')}</ol>` : ''}
    ${v.changes && v.changes.length ? `<div class="dchg">${v.changes.map(t => `<span>🔄 ${esc(t)}</span>`).join('')}</div>` : ''}</div>`;
}

/* ---------- 持股：漲跌色塊，點一塊看細節 ---------- */
// 均線穿越 x：[[線, 方向, 日期, 天前], ...]（天前 0＝最新一根 K 棒；美股是前一晚），舊報告沒有這個欄位
const dX = x => x.x || [];
const dXWhen = y => y[2].slice(5).replace('-', '/');
const dXTag = y => `<span class="dx ${y[1] === '突破' ? 'up' : 'down'}">${y[1] === '突破' ? '▲' : '▼'}${y[0][0]}</span>`;
function dailyCross(v) {
  const list = v.hold.filter(x => dX(x).length);
  if (!list.length) return '';
  return `<div class="dxbox"><div class="dxh">📐 剛突破／跌破月線、季線（近 3 個交易日）</div>${list.map(x => dX(x).map(y =>
    `<button class="dxrow ${y[1] === '突破' ? 'up' : 'down'}" data-dhold="${esc(x.m + ':' + x.c)}"><b>${esc(x.m === 'tw' ? x.n : x.c)}</b><span>${y[1] === '突破' ? '▲ 突破' : '▼ 跌破'}${esc(y[0])}</span><em>${dXWhen(y)}</em></button>`).join('')).join('')}</div>`;
}
function dailyHold(v) {
  const groups = [['tw', '台股'], ['us', '美股'], ['crypto', '加密貨幣']];
  const sel = dailyS.hold && v.hold.find(h => h.m + ':' + h.c === dailyS.hold);
  let h = dailyCross(v) + groups.map(([m, name]) => {
    const list = v.hold.filter(x => x.m === m).sort((a, b) => (b.chg || 0) - (a.chg || 0));
    if (!list.length) return '';
    return `<div class="dgl">${name}</div><div class="dgrid">${list.map(x => {
      const a = Math.min(1, Math.abs(x.chg || 0) / 8), t = dTone(x.chg), key = x.m + ':' + x.c;
      const bg = t === 'up' ? `rgba(95,211,154,${0.08 + a * 0.45})` : t === 'down' ? `rgba(255,122,122,${0.08 + a * 0.45})` : 'rgba(255,255,255,.05)';
      const xs = dX(x), xc = xs.length ? (xs.some(y => y[1] === '突破') ? (xs.some(y => y[1] === '跌破') ? ' xmix' : ' xup') : ' xdn') : '';
      return `<button class="dtile${sel && sel === x ? ' on' : ''}${x.note ? ' noted' : ''}${xc}" data-dhold="${esc(key)}" style="background:${bg}"><span class="dtn">${esc(m === 'tw' ? x.n : x.c)}</span><span class="dtc">${dPct(x.chg)}</span><span class="dtl">${dLight(x.l)}${dX(x).map(dXTag).join('')}</span></button>`;
    }).join('')}</div>`;
  }).join('');
  if (sel) {
    h += `<div class="dhd"><div class="etf-top"><b>${esc(sel.n)}（${esc(sel.c)}）</b><span>${dLight(sel.l)} ${esc(sel.s)}</span></div>
      ${sel.note ? `<p class="dnote">${esc(sel.note)}</p>` : ''}
      <div class="kv pol"><span>收盤</span><span>${dNum(sel.p, sel.p < 10 ? 2 : 1)}（${dPct(sel.chg)}）</span></div>
      ${dX(sel).map(y => `<div class="kv pol"><span>${y[1] === '突破' ? '▲' : '▼'} ${esc(y[1] + y[0])}</span><span class="${y[1] === '突破' ? 'up' : 'down'}">${dXWhen(y)}</span></div>`).join('')}
      <div class="kv pol"><span>近 20 日</span><span class="${dTone(sel.d20)}">${dPct(sel.d20)}</span></div>
      <div class="kv pol"><span>距一年高點</span><span>${dPct(sel.d52)}</span></div>
      <div class="kv pol"><span>比年線（一年平均）</span><span>${dPct(sel.b240)}</span></div>
      <div class="kv pol"><span>支撐／壓力</span><span>${sel.sup.map(x => dNum(x, x < 10 ? 2 : 0)).join('、') || '—'}／${sel.res.map(x => dNum(x, x < 10 ? 2 : 0)).join('、') || '—'}</span></div>
      ${sel.inst != null ? `<div class="kv pol"><span>今日法人</span><span class="${dTone(sel.inst)}">${sel.inst > 0 ? '+' : ''}${dNum(sel.inst, 0)} 張</span></div>` : ''}
      ${sel.f.length ? `<p class="hint" style="margin:6px 0 0">⚠️ ${sel.f.map(esc).join('；')}</p>` : ''}
      <p class="hint" style="margin:6px 0 0">燈號 5 分：站上年線、季線在年線上、站上季線、週 MACD 翻多、半年強於大盤。</p></div>`;
  }
  return h;
}

/* ---------- 族群熱度：0～100 橫條＋排名變化，點一列看成分股 ---------- */
function dailySec(v) {
  return `<div class="dheat">${v.sec.map(s => {
    const rank = Number(s.rank) || 0, heat = Math.max(0, Math.min(100, Number(s.heat) || 0)), prev = s.prev == null ? null : Number(s.prev);
    const mv = prev == null ? '' : prev > rank ? `<em class="up">▲${prev - rank}</em>` : prev < rank ? `<em class="down">▼${rank - prev}</em>` : '<em class="mute">—</em>';
    const on = dailyS.sec === s.n;
    return `<button class="dhr${on ? ' on' : ''}" data-dsecn="${esc(s.n)}"><span class="dhn">${rank}. ${esc(s.n)}${s.note ? ' 💡' : ''}</span>
      <span class="dht"><i style="width:${Math.max(3, heat)}%;opacity:${0.35 + heat / 160}"></i></span><span class="dhv">${heat}${mv}</span></button>
      ${on ? `<div class="dhd">${s.note ? `<p class="dnote">${esc(s.note)}</p>` : ''}<p class="hint" style="margin:0 0 6px">近 20 日比大盤 ${dPct(s.rs20)}・站上月線 ${esc(s.br)}${Number(s.up) ? `・排名連升 ${Number(s.up)} 天` : ''}</p>
        ${dBars(s.mem.map(x => ({ n: x.n, v: x.d20, l: x.l })), '', dPct)}<p class="hint" style="margin:4px 0 0">長條＝各股近 20 日漲跌</p></div>` : ''}`;
  }).join('')}</div>`;
}

/* ---------- 幣圈恐懼貪婪 ---------- */
function dailyFng(c) {
  const n = x => (x == null || isNaN(x) ? '—' : Number(x));
  const lab = c.fng == null ? '' : c.fng <= 25 ? '極度恐慌' : c.fng <= 45 ? '恐慌' : c.fng < 55 ? '中性' : c.fng < 75 ? '貪婪' : '極度貪婪';
  return (c.fng == null ? '' : `<div class="dfng"><div class="dfb"><i style="left:${Math.max(0, Math.min(100, Number(c.fng)))}%"></i></div><div class="dfl"><span>恐慌 0</span><span>50</span><span>100 貪婪</span></div>
    <p class="ptext" style="margin:6px 0 0"><b>${n(c.fng)}　${lab}</b>（7 天前 ${n(c.fng7)}、30 天前 ${n(c.fng30)}）</p></div>`) + `
    <div class="kv pol"><span>BTC 資金費率（8 小時）</span><span>${c.fund == null ? '—' : n(c.fund) + '%'}</span></div>
    <div class="kv pol"><span>未平倉量 30 日變化</span><span class="${dTone(c.oi30)}">${dPct(c.oi30)}</span></div>
    <div class="kv pol"><span>多空帳戶比</span><span>${n(c.ls)}</span></div>`;
}

// compact＝通知彈出視窗：只放大標題＋三個市場＋三件事
function dailyCard(compact) {
  const list = dailyList();
  if (!list.length) return compact ? '' : `<div class="card"><h3>📊 每日盤前</h3><p class="cap" style="margin:0">每個平日早上 8:25 前產生，好了會和 0050 建議一起通知。${scriptVersion() < 37 ? '需要 Apps Script 第 37 版。' : ''}</p></div>`;
  const latest = list[list.length - 1];
  const r = (!compact && dailyS.view && list.find(x => x.date === dailyS.view)) || latest, v = dailyParse(r);
  const old = r === latest && v.date !== twToday();
  dailyS.unread = !compact && r === latest ? dUnreadIds(r) : []; dailyS.rdate = r.date;
  let h = `<div class="card daily">${dailyHero(v, r, old)}`;
  if (compact) return h + '</div>';
  h += dSection('idx', '📈 大盤與資產', '前一交易日漲跌', dBars(v.idx.map(x => ({ n: x.n, v: x.chg, l: x.l }))) +
    `<div class="dmacro">${v.macro.map(x => `<span>${esc(x.n)} <b>${dNum(x.c, x.c > 100 ? 1 : 2)}</b> <em class="${dTone(x.chg)}">${dPct(x.chg)}</em></span>`).join('')}</div>`, true);
  const noted = v.hold.filter(x => x.note).length;
  h += dSection('hold', '💼 我的持股', `${noted ? noted + ' 檔有消息（金框）・' : ''}點色塊看細節`, dailyHold(v), true);
  h += dSection('sec', '🔥 族群熱度', v.sec.length ? `最強 ${esc(v.sec[0].n)}・最弱 ${esc(v.sec[v.sec.length - 1].n)}` : '', dailySec(v), true);
  const I = v.inst || {}, fx = (I.bars || []).find(b => b.n === '外資');
  h += dSection('inst', '🏦 台股籌碼', fx && fx.v != null ? `外資 ${fx.v > 0 ? '+' : ''}${dNum(fx.v)} 億` : '',
    dList(I.notes) + dBars((I.bars || []).filter(b => b.v != null), ' 億', x => (x > 0 ? '+' : '') + dNum(x)) +
    `<div class="dcols"><div><div class="dgl">法人買超（張）</div>${(I.buy || []).map(x => `<div class="kv pol"><span>${esc(x.n)}</span><span class="up">+${dNum(x.v, 0)}</span></div>`).join('')}</div>
     <div><div class="dgl">法人賣超（張）</div>${(I.sell || []).map(x => `<div class="kv pol"><span>${esc(x.n)}</span><span class="down">${dNum(x.v, 0)}</span></div>`).join('')}</div></div>`);
  if (v.news && v.news.length) h += dSection('news', '🌏 國際大事', esc(v.news[0].t), dItems(v.news));
  if (v.earn && v.earn.length) h += dSection('earn', '📑 財報・目標價', esc(v.earn[0].t), dItems(v.earn));
  h += dSection('crypto', '₿ 幣圈情緒', v.crypto.fng != null ? `恐懼貪婪 ${v.crypto.fng}` : '', dailyFng(v.crypto));
  if (v.pod && v.pod.length) h += dSection('pod', '🎙️ 意見領袖', v.pod.map(p => esc(p.show)).join('、'), dItems(v.pod.map(p => ({ t: p.show + '｜' + p.t, d: p.d }))) + '<p class="hint">主持人個人觀點</p>');
  if (v.events && v.events.length) h += dSection('events', '📅 接下來', `${esc(v.events[0].date)} ${esc(v.events[0].t)}`, v.events.map(e => `<div class="kv pol"><span>${esc(e.date)}</span><span>${esc(e.t)}</span></div>`).join(''));
  if (v.long && v.long.length) h += dSection('long', '🧭 中長線提醒', esc(v.long[0]), dList(v.long));
  if ((v.diverge && v.diverge.length) || v.checks) h += dSection('chk', '🔍 AI 查證', v.diverge && v.diverge.length ? `${v.diverge.length} 個分歧` : '', (v.diverge && v.diverge.length ? '<div class="dgl">Claude 與 Gemini 看法不同</div>' + dList(v.diverge) : '') + (v.checks ? `<p class="hint">${esc(v.checks)}</p>` : '') + '<p class="hint">數字由程式計算，文字由 AI 整理，非投資建議。</p>');
  if (list.length > 1) h += `<div class="daily-days">${list.slice().reverse().map(x => `<button class="chip${x === r ? ' on' : ''}" data-daily-view="${esc(x.date)}">${esc(x.date.slice(5).replace('-', '/'))}</button>`).join('')}</div>`;
  return h + '</div>';
}

function bindDaily() {
  document.querySelectorAll('[data-daily-view]').forEach(el => el.addEventListener('click', () => {
    const list = dailyList(), d = el.dataset.dailyView;
    dailyS.view = list.length && d === list[list.length - 1].date ? null : d; dailyS.hold = dailyS.sec = null; render();
  }));
  document.querySelectorAll('[data-dhold]').forEach(el => el.addEventListener('click', () => { dailyS.hold = dailyS.hold === el.dataset.dhold ? null : el.dataset.dhold; render(); }));
  document.querySelectorAll('[data-dsecn]').forEach(el => el.addEventListener('click', () => { dailyS.sec = dailyS.sec === el.dataset.dsecn ? null : el.dataset.dsecn; render(); }));
  document.querySelectorAll('details.dsec').forEach(el => el.addEventListener('toggle', () => { dailyS.open[el.dataset.dsec] = el.open; }));
  // 點一下區塊（標題或內容都可以）才算讀過，未讀標籤拿掉
  document.querySelectorAll('details.dsec').forEach(el => el.addEventListener('click', () => {
    const u = el.querySelector('.dunread');
    if (!u) return;
    u.remove(); dailyS.unread = dailyS.unread.filter(x => x !== el.dataset.dsec); dMarkRead(dailyS.rdate, el.dataset.dsec);
  }));
  dAppBadge();
}
