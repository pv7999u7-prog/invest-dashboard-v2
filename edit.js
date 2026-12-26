// 輸入表單：從 App 寫回試算表。送出後 Apps Script 會回傳最新資料，畫面直接更新。
// 寫入在背景進行：按下送出表單就收起來，可以繼續看別的頁面；寫完跳出結果，失敗會把表單原樣打開。
// 寫入途中不能再開別的表單或復原（表單用的列號要等這次寫完才是新的）。
// 表單需要的現值與位置都來自 Apps Script 的 _edit（state.raw._edit），不寫死在程式裡。
'use strict';

const ed = () => (state.raw && state.raw._edit) || null;
const today = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };
const slash = s => String(s || '').replace(/-/g, '/');
const val = (f, k) => { const el = f.querySelector(`[name="${k}"]`); return el ? el.value.trim() : ''; };
const nval = (f, k) => { const v = val(f, k).replace(/,/g, ''); return v === '' ? null : Number(v); };
const fmtN = (n, d = 0) => (n == null || isNaN(n) ? '—' : Number(n).toLocaleString('en-US', { maximumFractionDigits: d }));

// 頁面標題旁的按鈕：btns = [[文字, 表單名稱, 參數]]
function head(title, btns = []) {
  if (!ed() || !btns.length) return `<h1 class="title">${title}</h1>`;
  return `<div class="hrow"><h1 class="title">${title}</h1><div class="acts">${btns.map(b =>
    `<button class="act" data-form="${b[1]}"${b[2] != null ? ` data-arg="${esc(String(b[2]))}"` : ''}>${b[0]}</button>`).join('')}</div></div>`;
}

/* ---------- 送出 ---------- */
async function send(action, payload) {
  state.seq++;
  const j = await post({ action, payload }, '寫入');
  state.seq++;
  if (!j.ok) throw new Error(j.error === 'unauthorized' ? '密碼不對' : (j.error || '寫入失敗'));
  state.raw = keepPolicy(j.data); state.updated = j.updated; state.data = parseAll(j.data); state.lastFetch = Date.now();
  await persist();
  setStatus('ok');
  return j.message || '已寫入試算表';
}

// undoable：寫入成功後的提示多一個「復原」按鈕，6 秒內可以直接按
const WRITING_MSG = '上一筆還在寫入，請等它完成';
function toast(msg, undoable, sticky) {
  let t = $('#toast');
  if (!t) { t = document.createElement('div'); t.id = 'toast'; document.body.appendChild(t); }
  t.innerHTML = esc(msg) + (undoable ? '<button type="button" class="tundo">復原</button>' : '');
  t.classList.toggle('act', !!undoable);
  const b = t.querySelector('.tundo');
  if (b) b.addEventListener('click', () => { t.classList.remove('show'); doUndo(true); });
  t.classList.add('show');
  clearTimeout(toast.t); if (!sticky) toast.t = setTimeout(() => t.classList.remove('show'), undoable ? 6000 : 2600);
}

// 復原上一步（從 App 做的最後一次修改）
async function doUndo(quick) {
  const u = ed() && ed().undo;
  if (state.writing) { toast(WRITING_MSG); return; }
  if (!quick && !confirm(`要復原「${(u && u.desc) || '上一步'}」嗎？`)) return;
  state.writing = true; setStatus(state.status);
  toast('復原中…', false, true);
  try { const msg = await send('undo', {}); state.writing = false; setStatus(state.status); render(); toast('✓ ' + msg); }
  catch (e) { state.writing = false; setStatus(state.status); toast(e.message === 'Failed to fetch' || e.name === 'TypeError' ? '連線中斷，不確定有沒有復原，請下拉更新確認' : e.message); }
}

/* ---------- 表單外框 ---------- */
// spec: { title, body(html), submit(form) → [action, payload] 或 null, after(form), extra: [{label, cls, run(form)}] }
function openSheet(spec) {
  if (state.writing) { toast(WRITING_MSG); return; }
  closeSheet();
  const o = document.createElement('div');
  o.className = 'overlay'; o.id = 'sheet';
  o.innerHTML = `<form class="sheet" novalidate><div class="sh-head"><h2>${spec.title}</h2><button type="button" class="x" aria-label="關閉">✕</button></div>
    <div class="sh-body">${spec.body}</div><p class="msg err" id="shErr"></p>
    <button class="btn" type="submit">${spec.ok || '寫入試算表'}</button>
    ${(spec.extra || []).map((x, i) => `<button type="button" class="btn ${x.cls || 'ghost'}" data-extra="${i}">${x.label}</button>`).join('')}</form>`;
  document.body.appendChild(o);
  document.body.classList.add('noscroll');
  const f = o.querySelector('form'), err = o.querySelector('#shErr');
  o.addEventListener('click', e => { if (e.target === o) closeSheet(); });
  o.querySelector('.x').addEventListener('click', closeSheet);
  f.querySelectorAll('.seg').forEach(seg => seg.addEventListener('click', e => {
    const b = e.target.closest('button'); if (!b) return;
    seg.querySelectorAll('button').forEach(x => x.classList.toggle('on', x === b));
    seg.querySelector('input').value = b.dataset.v;
    f.dispatchEvent(new Event('input'));
  }));
  const run = async (getReq) => {
    err.textContent = '';
    let req;
    try { req = getReq(); } catch (e) { err.textContent = e.message; return; }
    if (!req) return;
    if (state.writing) { err.textContent = WRITING_MSG; return; }
    // 表單先收起來（不刪掉：失敗的話原樣打開，填的內容還在）
    state.writing = true;
    o.style.display = 'none'; document.body.classList.remove('noscroll');
    setStatus(state.status);
    toast(`「${spec.title}」寫入中…`, false, true);
    try {
      const msg = await (spec.send || send)(req[0], req[1]);
      state.writing = false;
      o.remove(); setStatus(state.status); render(); toast('✓ ' + msg, !spec.noUndo);
    } catch (e) {
      state.writing = false;
      const net = e.message === 'Failed to fetch' || e.name === 'TypeError';
      err.textContent = net ? '連線中斷，不確定有沒有寫入。請先關掉表單、下拉更新確認，沒寫入再送一次。' : e.message;
      o.style.display = ''; document.body.classList.add('noscroll');
      setStatus(state.status);
      toast(`✗「${spec.title}」沒有寫入`);
    }
  };
  f.addEventListener('submit', e => { e.preventDefault(); run(() => spec.submit(f)); });
  (spec.extra || []).forEach((x, i) => f.querySelector(`[data-extra="${i}"]`).addEventListener('click', () => run(() => x.run(f))));
  if (spec.after) { f.addEventListener('input', () => spec.after(f)); spec.after(f); }
}

function closeSheet() { const o = $('#sheet'); if (o) o.remove(); document.body.classList.remove('noscroll'); }

/* ---------- 欄位 ---------- */
const fDate = (k, label, v) => `<label class="field"><span>${label}</span><input name="${k}" type="date" value="${v || today()}"></label>`;
const fNum = (k, label, v, ph = '', hint = '') => `<label class="field"><span>${label}${hint ? `<em>${hint}</em>` : ''}</span><input name="${k}" inputmode="decimal" value="${v == null ? '' : v}" placeholder="${ph}" autocomplete="off"></label>`;
const fText = (k, label, v = '', ph = '', list = '') => `<label class="field"><span>${label}</span><input name="${k}" value="${esc(v)}" placeholder="${ph}" autocomplete="off"${list ? ` list="${list}"` : ''}></label>`;
const fArea = (k, label, v = '') => `<label class="field"><span>${label}</span><textarea name="${k}" rows="3">${esc(v)}</textarea></label>`;
const fSeg = (k, opts, v) => `<div class="seg">${opts.map(o => `<button type="button" data-v="${o[0]}" class="${o[0] === v ? 'on' : ''}">${o[1]}</button>`).join('')}<input type="hidden" name="${k}" value="${v}"></div>`;
const fSelect = (k, label, opts, v) => `<label class="field"><span>${label}</span><select name="${k}">${opts.map(o => `<option value="${esc(o[0])}"${o[0] === v ? ' selected' : ''}>${esc(o[1])}</option>`).join('')}</select></label>`;
const hint = id => `<p class="hint" id="${id}"></p>`;
const req = (v, label) => { if (v == null || v === '' || isNaN(v)) throw new Error('請填' + label); return v; };

/* ---------- 1. 成本變更 ---------- */
function formCost() {
  const e = ed();
  openSheet({
    title: '成本變更',
    body: '<p class="hint" style="margin-top:0">定期定額的扣款請到「我的定期定額」或「小孩帳戶」頁按「＋ 本月定期定額」，會自動記到總成本，這裡不用再記。</p>' +
      fSeg('dir', [['in', '投入'], ['out', '撤出']], 'in') + fDate('date', '日期') +
      fNum('total', '總金額（台幣）', '', '例如 400000') +
      `<div class="grp">分配到哪裡<em>全部填台幣，美股和加密貨幣依匯率換成美金寫入</em></div>` + fNum('tw', '台股', '', '0') +
      `<div class="row2">${fNum('cube', '美股 CUBE', '', '0')}${fNum('ft', '美股 Firstrade', '', '0')}</div>` +
      `<div class="row2">${fNum('crypto', '加密貨幣', '', '0')}${fNum('fx', '匯率', e.fx ? +e.fx.toFixed(2) : '', '', '可改成實際換匯')}</div>` +
      hint('costHint') + fText('note', '備註', '', '例如 7.5W入台股'),
    after(f) {
      const t = nval(f, 'total') || 0, fx = nval(f, 'fx') || 0, parts = ['tw', 'cube', 'ft', 'crypto'].map(k => nval(f, k) || 0);
      const rest = t - parts.reduce((a, b) => a + b, 0);
      const conv = [['CUBE', parts[1]], ['Firstrade', parts[2]], ['加密貨幣', parts[3]]].filter(x => x[1]);
      f.querySelector('#costHint').innerHTML = (fx && conv.length ? conv.map(x => `${x[0]} 約 ${x[0] === '加密貨幣' ? '' : 'US$'}${fmtN(x[1] / fx, 2)}${x[0] === '加密貨幣' ? ' USDT' : ''}`).join('・') + '<br>' : '') +
        (t ? (Math.abs(rest) < 1 ? '已全部分配。' : rest > 0 ? `其餘 NT$${fmtN(rest)} 只記在總成本。` : `分配比總金額多 NT$${fmtN(-rest)}，請檢查。`) : '');
    },
    submit(f) {
      const s = val(f, 'dir') === 'out' ? -1 : 1, t = req(nval(f, 'total'), '總金額');
      const fx = nval(f, 'fx'), usd = k => { const n = nval(f, k) || 0; if (n && !(fx > 0)) throw new Error('請填匯率'); return n ? s * Math.round(n / fx * 100) / 100 : 0; };
      const sum = ['tw', 'cube', 'ft', 'crypto'].reduce((a, k) => a + (nval(f, k) || 0), 0);
      if (sum > t + 0.5) throw new Error('分配的金額比總金額多');
      return ['cost', { date: slash(val(f, 'date')), total: s * t, tw: s * (nval(f, 'tw') || 0),
        us: [{ broker: 'CUBE', usd: usd('cube') }, { broker: 'Firstrade', usd: usd('ft') }], crypto: usd('crypto'), note: val(f, 'note') }];
    }
  });
}

/* ---------- 2. 個股買賣 ---------- */
function formTrade(market) {
  if (market === 'crypto') return formCryptoTrade();
  const e = ed(), tw = market === 'tw';
  const brokers = Object.keys(e.us.brokers);
  const list = tw ? e.tw.holdings.map(h => `<option value="${esc(h.code)}">${esc(h.name)}</option>`)
    : [...new Set(brokers.flatMap(b => e.us.brokers[b].holdings.map(h => h.code)))].map(c => `<option value="${esc(c)}">`);
  openSheet({
    title: tw ? '台股買賣' : '美股買賣',
    body: fSeg('side', [['buy', '買進'], ['sell', '賣出']], 'buy') + fDate('date', '日期') +
      (tw ? '' : fSelect('broker', '券商', brokers.map(b => [b, b]), brokers[brokers.length - 1])) +
      fText('stock', tw ? '股號或股名' : '代號', '', tw ? '例如 2330 或 台積電' : '例如 NVDA', 'stockList') +
      `<datalist id="stockList">${list.join('')}</datalist>` +
      `<div class="row2">${fNum('price', '成交單價', '', tw ? '例如 1050' : '例如 185.5')}${fNum('qty', '股數', '', tw ? '例如 1000' : '例如 10')}</div>` +
      hint('tradeHint') + (tw ? fNum('mprice', '手動股價', '', '一般不用填', '上櫃等抓不到價格的股票才填') : '') + fText('note', '備註'),
    after(f) {
      const p = nval(f, 'price') || 0, q = nval(f, 'qty') || 0, buy = val(f, 'side') === 'buy';
      const cash = tw ? e.tw.cash : (e.us.brokers[val(f, 'broker')] || {}).cash;
      const amt = p * q, m = n => (n < 0 ? '−' : '') + (tw ? 'NT$' + fmtN(Math.abs(n)) : 'US$' + fmtN(Math.abs(n), 2));
      const code = val(f, 'stock').toUpperCase();
      const h = tw ? e.tw.holdings.find(x => x.code === code || x.name === val(f, 'stock'))
        : (e.us.brokers[val(f, 'broker')] || { holdings: [] }).holdings.find(x => x.code === code);
      let s = amt ? `金額 ${m(amt)}・閒置現金 ${m(cash)} → <b>${m(cash + (buy ? -amt : amt))}</b>` : `閒置現金 ${m(cash)}`;
      if (h) s += `<br>目前持有 ${fmtN(h.qty, 4)} 股，均價 ${fmtN(h.avg, 2)}` + (buy && q ? ` → 買後均價 ${fmtN((h.avg * h.qty + p * q) / (h.qty + q), 2)}` : '');
      else if (code && buy) s += '<br>新股票：會自動查中文股名，加進持股清單和 Price 分頁';
      f.querySelector('#tradeHint').innerHTML = s;
    },
    submit(f) {
      if (!val(f, 'stock')) throw new Error(tw ? '請填股號或股名' : '請填代號');
      return ['trade', { market, broker: tw ? '' : val(f, 'broker'), date: slash(val(f, 'date')), side: val(f, 'side'), stock: val(f, 'stock'),
        price: req(nval(f, 'price'), '成交單價'), qty: req(nval(f, 'qty'), '股數'), manualPrice: tw ? nval(f, 'mprice') || '' : '', note: val(f, 'note') }];
    }
  });
}

/* ---------- 2b. 加密貨幣買賣、出入金（閒置現金＝Binance 的 USDT） ---------- */
function formCryptoTrade() {
  const e = ed(), c = e.crypto, coins = c.coins.filter(x => x.name !== 'USDT');
  const wheres = [...new Set(['Binance'].concat(c.coins.map(x => x.where)))];
  openSheet({
    title: '加密貨幣買賣',
    body: fSeg('side', [['buy', '買進'], ['sell', '賣出']], 'buy') + fDate('date', '日期') +
      `<div class="row2">${fText('coin', '幣名', '', '例如 BTC', 'coinList')}${fSelect('where', '存於', wheres.map(w => [w, w]), 'Binance')}</div>` +
      `<datalist id="coinList">${[...new Set(coins.map(x => x.name))].map(n => `<option value="${esc(n)}">`).join('')}</datalist>` +
      `<div class="row2">${fNum('price', '成交單價（USD）', '', '例如 77000')}${fNum('qty', '顆數', '', '例如 0.05')}</div>` +
      hint('ctHint') + fText('note', '備註'),
    after(f) {
      const p = nval(f, 'price') || 0, q = nval(f, 'qty') || 0, buy = val(f, 'side') === 'buy', amt = p * q;
      const coin = val(f, 'coin').toUpperCase(), h = coins.find(x => x.name === coin && x.where === val(f, 'where'));
      const m = n => (n < 0 ? '−' : '') + fmtN(Math.abs(n), 2);
      let s = amt ? `金額 ${m(amt)} USDT・USDT ${m(c.cash)} → <b>${m(c.cash + (buy ? -amt : amt))}</b>` : `USDT 餘額 ${m(c.cash)}`;
      if (h) s += `<br>${esc(h.where)} 目前 ${fmtN(h.qty, 8)} 顆` + (q ? ` → ${fmtN(h.qty + (buy ? q : -q), 8)} 顆` : '');
      else if (coin && buy) s += '<br>新的幣或存放位置：會自動加進持有清單';
      f.querySelector('#ctHint').innerHTML = s;
    },
    submit(f) {
      if (!val(f, 'coin')) throw new Error('請填幣名');
      return ['trade', { market: 'crypto', broker: val(f, 'where'), date: slash(val(f, 'date')), side: val(f, 'side'), stock: val(f, 'coin'),
        price: req(nval(f, 'price'), '成交單價'), qty: req(nval(f, 'qty'), '顆數'), note: val(f, 'note') }];
    }
  });
}

function formCryptoFlow() {
  const e = ed(), c = e.crypto;
  const srcs = [['fiat', '台幣（新資金／提現）'], ['tw', '台股帳戶'], ...Object.keys(e.us.brokers).map(b => [b, '美股 ' + b])];
  openSheet({
    title: '加密貨幣出入金',
    body: fSeg('dir', [['in', '轉入加密貨幣'], ['out', '轉出加密貨幣']], 'in') + fDate('date', '日期') +
      fSelect('source', '資金來源／去處', srcs, 'fiat') +
      `<div class="row2">${fNum('usdt', 'USDT 數量', '', '例如 3000')}<div id="ntdBox">${fNum('ntd', '台幣金額', '', '例如 98000')}</div></div>` +
      hint('cfHint') + fText('note', '備註'),
    after(f) {
      const src = val(f, 'source'), twd = src === 'fiat' || src === 'tw', u = nval(f, 'usdt') || 0, out = val(f, 'dir') === 'out';
      f.querySelector('#ntdBox').style.visibility = twd ? '' : 'hidden';
      const m = n => (n < 0 ? '−' : '') + fmtN(Math.abs(n), 2);
      let s = `USDT ${m(c.cash)}` + (u ? ` → <b>${m(c.cash + (out ? -u : u))}</b>` : '');
      if (src === 'fiat') s += '<br>算新的投入／撤出：會記在 Total Overall 的總成本';
      else if (src === 'tw') s += `<br>內部轉帳：台股閒置現金 NT$${fmtN(e.tw.cash)} 會${out ? '增加' : '減少'}，總成本不變`;
      else { const b = e.us.brokers[src]; s += `<br>內部轉帳：${src} 閒置現金 US$${fmtN(b.cash, 2)} → ${fmtN(b.cash + (out ? u : -u), 2)}（1 USDT 以 1 USD 計），總成本不變`; }
      const ntd = nval(f, 'ntd');
      if (twd && u && ntd) s += `<br>換算匯率約 ${fmtN(ntd / u, 2)}`;
      f.querySelector('#cfHint').innerHTML = s;
    },
    submit(f) {
      const src = val(f, 'source'), twd = src === 'fiat' || src === 'tw';
      return ['cryptoFlow', { date: slash(val(f, 'date')), dir: val(f, 'dir'), source: src, usdt: req(nval(f, 'usdt'), 'USDT 數量'),
        ntd: twd ? req(nval(f, 'ntd'), '台幣金額') : '', note: val(f, 'note') }];
    }
  });
}

/* ---------- 2b2. 帳戶間轉帳（Apps Script 40 版）：總成本不變，兩邊閒置現金各自增減 ---------- */
// from：預選的轉出帳戶（例如加密貨幣頁的按鈕帶 'crypto'，預設把 USDT 全部轉出）
function formTransfer(from) {
  if (scriptVersion() < 40) { toast('帳戶間轉帳要先把 Apps Script 更新到第 40 版'); return; }
  const e = ed(), brokers = Object.keys(e.us.brokers);
  // 41 版起可以轉進／轉出我的定期定額（小孩的錢不在同一個口袋，不列）
  const dcas = scriptVersion() >= 41 ? (e.dca || []).filter(i => i.owner === '我') : [];
  const dcaOf = k => dcas.find(i => 'dca:' + i.id === k);
  const accts = [['tw', '台股（台幣）'], ...brokers.map(b => [b, `美股 ${b}（美金）`]), ['crypto', '加密貨幣 USDT'],
    ...dcas.map(i => ['dca:' + i.id, `定期定額 ${i.name}（${i.cur === 'USD' ? '美金' : '台幣'}）`])];
  const ntdOf = k => k === 'tw' || !!(dcaOf(k) && dcaOf(k).cur !== 'USD');
  const cur = k => (ntdOf(k) ? 'NT$' : k === 'crypto' ? 'USDT ' : 'US$');
  // 定期定額沒有閒置現金，顯示「累計投入」
  const cashOf = k => (k === 'tw' ? e.tw.cash : k === 'crypto' ? e.crypto.cash : dcaOf(k) ? dcaOf(k).invested : (e.us.brokers[k] || {}).cash) || 0;
  const name = k => (accts.find(a => a[0] === k) || [k, k])[1].replace(/（.*）/, '');
  // 從各頁的「轉出」進來：'us' 預設第一個券商、'dca' 預設第一個我的定期定額（41 版前沒有就退回台股）
  if (from === 'us') from = brokers[0];
  if (from === 'dca') from = dcas.length ? 'dca:' + dcas[0].id : 'tw';
  const f0 = accts.some(a => a[0] === from) ? from : 'crypto';
  const t0 = f0 === 'tw' ? (brokers[0] || 'crypto') : 'tw';
  // 從加密貨幣轉出時預填 USDT 全部餘額（原值，不四捨五入，免得比餘額多一點點被擋）
  const pre = f0 === 'crypto' && e.crypto.cash > 0 ? String(e.crypto.cash) : '';
  openSheet({
    title: '帳戶間轉帳',
    body: '<p class="hint" style="margin-top:0">錢在自己的投資帳戶之間搬（台股、美股、加密貨幣、我的定期定額），<b>總投入成本不變</b>。真的把錢拿出去花，或從薪水放新的錢進來，才用「成本變更」。</p>' +
      fDate('date', '日期') +
      `<div class="row2">${fSelect('from', '轉出帳戶', accts, f0)}${fSelect('to', '轉入帳戶', accts, t0)}</div>` +
      `<div class="row2">${fNum('out', '轉出金額', pre, '轉出帳戶的幣別')}${fNum('in', '實際收到', '', '轉入帳戶的幣別')}</div>` +
      `<div id="xfSh">${fNum('shares', '股數', '', '', '')}</div>` +
      hint('xfHint') + fText('note', '備註', '', '例如 USDT 換回台幣'),
    after(f) {
      const fr = val(f, 'from'), to = val(f, 'to'), dF = dcaOf(fr), dT = dcaOf(to);
      // 換了轉出帳戶：預填的 USDT 餘額已經不對，清掉
      if (pre && fr !== 'crypto' && val(f, 'out') === pre) f.querySelector('[name="out"]').value = '';
      // 股數欄：從定期定額轉出＝賣掉的股數（必填）；轉進定期定額＝買到的股數（可空白，之後扣款時再更新）
      const shBox = f.querySelector('#xfSh');
      shBox.style.display = dF || dT ? '' : 'none';
      shBox.querySelector('span').innerHTML = dF ? `賣掉的股數<em>${esc(dF.name)} 目前 ${fmtN(dF.shares, 4)} 股</em>` :
        dT ? `買到的股數<em>空白＝之後扣款時再一起更新</em>` : '股數';
      const o = Math.max(0, nval(f, 'out') || 0), i = Math.max(0, nval(f, 'in') || 0), n = Math.max(0, nval(f, 'shares') || 0);
      const m = (k, v) => (v < 0 ? '−' : '') + cur(k) + fmtN(Math.abs(v), ntdOf(k) ? 0 : 2);
      const after = (k, v, isIn) => {
        const x = dcaOf(k);
        if (!x) return m(k, cashOf(k) + v);
        // 贖回時總投入按股數比例扣成本，不是扣賣得的金額
        const inv = isIn ? cashOf(k) + v : x.shares ? cashOf(k) * (1 - Math.min(n, x.shares) / x.shares) : cashOf(k);
        return m(k, inv) + `・${fmtN(isIn ? x.shares + n : Math.max(0, x.shares - n), 4)} 股`;
      };
      let s = fr === to ? '轉出和轉入要選不同帳戶' : dF && dT ? '定期定額之間不能直接轉，請先轉到台股或美股' :
        `${name(fr)}${dF ? '（累計投入）' : ''} ${m(fr, cashOf(fr))} → <b>${after(fr, -o, false)}</b><br>${name(to)}${dT ? '（累計投入）' : ''} ${m(to, cashOf(to))} → <b>${after(to, i, true)}</b>`;
      if (fr !== to && o && i) {
        if (ntdOf(fr) !== ntdOf(to)) s += `<br>換算匯率約 ${fmtN(ntdOf(to) ? i / o : o / i, 3)}`;
        else if (Math.abs(o - i) > 0.005) s += `<br>差額 ${fmtN(o - i, 2)}（手續費或匯差）`;
      }
      if (fr === 'crypto' && o > cashOf('crypto') + 1e-6) s += '<br><b>轉出比 USDT 餘額多</b>';
      if (dF && n > dF.shares + 1e-9) s += `<br><b>${esc(dF.name)} 只有 ${fmtN(dF.shares, 4)} 股</b>`;
      f.querySelector('#xfHint').innerHTML = s;
    },
    submit(f) {
      const fr = val(f, 'from'), to = val(f, 'to'), dF = dcaOf(fr), dT = dcaOf(to);
      if (fr === to) throw new Error('轉出和轉入要選不同帳戶');
      if (dF && dT) throw new Error('定期定額之間不能直接轉，請先轉到台股或美股');
      const o = req(nval(f, 'out'), '轉出金額'), i = req(nval(f, 'in'), '實際收到');
      if (!(o > 0) || !(i > 0)) throw new Error('金額要大於 0');
      if (fr === 'crypto' && o > (e.crypto.cash || 0) + 1e-6) throw new Error('轉出比 USDT 餘額多');
      const p = { date: slash(val(f, 'date')), from: fr, to, out: o, in: i, note: val(f, 'note') };
      if (dF || dT) {
        const n = nval(f, 'shares');
        if (dF && !(n > 0)) throw new Error('請填賣掉的股數');
        if (dF && n > dF.shares + 1e-9) throw new Error(`${dF.name} 只有 ${dF.shares} 股`);
        if (n > 0) p.shares = n;
      }
      return ['transfer', p];
    }
  });
}

/* ---------- 2c. 台股現價：上櫃等抓不到價格的股票手動填，也可以改回自動抓價 ---------- */
function formTwPrice(code) {
  const x = ((ed().tw && ed().tw.prices) || []).find(p => p.code === code);
  if (!x) return;
  openSheet({
    title: `${esc(x.name)}・現價`, ok: '用這個價格',
    body: `<p class="hint">目前 ${x.price ? fmtN(x.price, 2) : '抓不到價格'}（${x.manual ? '手動填的' : '自動抓價'}）。上櫃等抓不到價格的股票，在這裡填最新股價，持有期間可以隨時更新。</p>` +
      fNum('price', '現價', x.manual ? x.price : ''),
    submit: f => ['price', { code, price: req(nval(f, 'price'), '現價') }],
    extra: x.manual ? [{ label: '改回自動抓價', cls: 'soft', run: () => ['price', { code, auto: true }] }] : []
  });
}

/* ---------- 2d. 認股（未上市櫃）：認購、賣出、自己填現價（44 版） ---------- */
function formSub(code) {
  if (scriptVersion() < 44) { toast('認股要先把 Apps Script 更新到第 44 版'); return; }
  // 認股一律用「單張」的台幣價值來填（1 張＝1000 股），送到後端時再換成每股
  const e = ed(), cash = (e.tw && e.tw.cash) || 0;
  const subs = ((e.tw && e.tw.prices) || []).filter(q => q.sub).map(q => {
    const h = e.tw.holdings.find(x => x.code === q.code) || { qty: 0, avg: 0 };
    return { code: q.code, name: q.name, lots: h.qty / 1000, lotCost: h.avg * 1000, lotNow: q.price * 1000 };
  }).filter(x => x.lots > 0);
  const pick = subs.find(x => x.code === code);
  const op0 = pick ? 'sell' : 'buy', nt = v => 'NT$' + fmtN(v, 0);
  openSheet({
    title: pick ? `${esc(pick.name)}・認股` : '認股',
    body: (subs.length ? fSeg('op', [['buy', '新增認購'], ['sell', '賣出']], op0) : `<input type="hidden" name="op" value="buy">`) +
      fDate('date', '日期') +
      `<div id="sbBuy">
        <div class="row2">${fText('name', '公司名稱', '', '例如 某某科技')}${fText('code', '代號（選填）', '', '沒有就空白')}</div>
        <div class="row2">${fNum('lotBuy', '單張認購價（台幣）', '', '一張多少錢')}${fNum('lotsBuy', '認購張數')}</div>
        ${fNum('lotNowBuy', '目前單張價值（台幣）', '', '空白＝認購價', '之後可以隨時更新')}
        ${fSelect('source', '錢從哪裡來', [['cash', '台股閒置現金（總投入成本不變）'], ['new', '新的錢（記進總投入成本）']], 'cash')}
      </div>
      <div id="sbSell">
        ${subs.length ? fSelect('which', '哪一筆認股', subs.map(x => [x.code, `${x.name}（${fmtN(x.lots, 3)} 張）`]), pick ? pick.code : subs[0].code) : ''}
        <div class="row2">${fNum('lotSell', '單張賣出價（台幣）')}${fNum('lotsSell', '賣出張數')}</div>
        ${fNum('lotNow', '目前單張價值（台幣）', pick ? pick.lotNow : '', '', '只想更新價值：改這格，按下面「只更新單張價值」')}
      </div>` +
      hint('subHint') + fText('note', '備註', '', '例如 員工認股'),
    after(f) {
      const op = val(f, 'op'), sell = op === 'sell';
      f.querySelector('#sbBuy').style.display = sell ? 'none' : '';
      f.querySelector('#sbSell').style.display = sell ? '' : 'none';
      const ex = f.querySelector('[data-extra="0"]');
      if (ex) ex.style.display = sell ? '' : 'none';
      f.querySelector('button[type="submit"]').textContent = sell ? '記錄賣出' : '記錄認購';
      let t = '';
      if (sell) {
        const x = subs.find(s => s.code === val(f, 'which'));
        if (!x) return;
        // 換了哪一筆：目前單張價值跟著換
        const nowIn = f.querySelector('[name="lotNow"]');
        if (nowIn.dataset.for !== x.code) { nowIn.value = Math.round(x.lotNow); nowIn.dataset.for = x.code; }
        const p = nval(f, 'lotSell') || 0, n = nval(f, 'lotsSell') || 0;
        t = `持有 ${fmtN(x.lots, 3)} 張・成本每張 ${nt(x.lotCost)}・目前每張 ${nt(x.lotNow)}`;
        if (p && n) {
          const pl = (p - x.lotCost) * n;
          t += `<br>賣得 ${nt(p * n)}，進台股閒置現金・損益 <b class="${pl >= 0 ? 'up' : 'down'}">${pl >= 0 ? '+' : '−'}${nt(Math.abs(pl))}</b>`;
          if (n > x.lots + 1e-9) t += '<br><b>張數比持有的多</b>';
        }
      } else {
        const p = nval(f, 'lotBuy') || 0, n = nval(f, 'lotsBuy') || 0;
        if (p && n) {
          t = `認購金額 <b>${nt(p * n)}</b>（每股 ${fmtN(p / 1000, 2)}）`;
          if (val(f, 'source') === 'cash') t += `<br>台股閒置現金 ${nt(cash)} → <b>${nt(cash - p * n)}</b>${p * n > cash ? '（不夠，會變負數）' : ''}`;
          else t += `<br>總投入成本加 ${nt(p * n)}`;
        }
      }
      f.querySelector('#subHint').innerHTML = t;
    },
    submit(f) {
      const note = val(f, 'note'), date = slash(val(f, 'date'));
      if (val(f, 'op') === 'sell') {
        const x = subs.find(s => s.code === val(f, 'which'));
        if (!x) throw new Error('請選哪一筆認股');
        const p = req(nval(f, 'lotSell'), '單張賣出價'), n = req(nval(f, 'lotsSell'), '賣出張數');
        if (!(p > 0) || !(n > 0)) throw new Error('價格和張數要大於 0');
        if (n > x.lots + 1e-9) throw new Error(`只有 ${fmtN(x.lots, 3)} 張`);
        return ['stockSub', { op: 'sell', code: x.code, date, price: p / 1000, lots: n, note }];
      }
      const name = val(f, 'name').trim();
      if (!name) throw new Error('請填公司名稱');
      const p = req(nval(f, 'lotBuy'), '單張認購價'), n = req(nval(f, 'lotsBuy'), '認購張數');
      if (!(p > 0) || !(n > 0)) throw new Error('價格和張數要大於 0');
      const now = nval(f, 'lotNowBuy');
      return ['stockSub', { op: 'buy', name, code: val(f, 'code').trim(), date, amount: Math.round(p * n), lots: n,
        price: now > 0 ? now / 1000 : '', source: val(f, 'source'), note }];
    },
    extra: subs.length ? [{ label: '只更新單張價值', cls: 'soft', run: f => {
      const x = subs.find(s => s.code === val(f, 'which'));
      if (!x) throw new Error('請選哪一筆認股');
      const v = req(nval(f, 'lotNow'), '目前單張價值');
      if (!(v > 0)) throw new Error('單張價值要大於 0');
      return ['price', { code: x.code, price: v / 1000 }];
    } }] : []
  });
}

/* ---------- 3. 定期定額 ---------- */
function formDca() {
  const e = ed(), items = e.dca.filter(i => i.monthly || i.shares);
  const ntd = items.reduce((s, i) => s + (i.cur === 'USD' ? Math.round(i.monthly * e.fx / 1000) * 1000 : i.monthly), 0);
  openSheet({
    title: '本月定期定額',
    body: fDate('date', '扣款日') + fNum('total', '本月總投入（台幣）', ntd, '', '記在 Total Overall 的總成本') +
      items.map((i, k) => `<div class="grp">${esc(((i.owner || '') + ' ' + i.name).trim())}<em>累計投入 ${i.cur === 'USD' ? 'US$' : 'NT$'}${fmtN(i.invested, 2)}・${fmtN(i.shares, 4)} 股</em></div>
        <div class="row2">${fNum('add' + k, `本月投入（${i.cur === 'USD' ? '美金' : '台幣'}）`, i.monthly)}${fNum('sh' + k, '目前累計股數', i.shares)}</div>`).join(''),
    submit(f) {
      return ['dca', { date: slash(val(f, 'date')), total: nval(f, 'total') || 0,
        items: items.map((i, k) => ({ id: i.id, add: nval(f, 'add' + k) || 0, shares: val(f, 'sh' + k) === '' ? '' : nval(f, 'sh' + k) })) }];
    }
  });
}

/* ---------- 4. 長期計畫 ---------- */
function formPlan() {
  const p = ed().plan;
  openSheet({
    title: '長期計畫',
    body: `<div class="row2">${fNum('rate', '目標年化報酬率（%）', p.rate)}${fNum('yearly', '每年預設投入（萬）', p.yearly)}</div>
      <div class="grp">各年度<em>投入空白＝用預設值；實際投入在 12/31 會自動記錄，也可以手動改</em></div>
      <div class="ytable"><div class="yh"><span>年度</span><span>計畫投入（萬）</span><span>實際投入（萬）</span></div>` +
      p.years.map((y, k) => `<div class="yr"><span>${y.year}</span><input name="in${k}" inputmode="decimal" value="${y.custom && y.input != null ? y.input : ''}" placeholder="${p.yearly}">
        <input name="ac${k}" inputmode="decimal" value="${y.actual == null ? '' : y.actual}" placeholder="—"></div>`).join('') + '</div>',
    submit(f) {
      const years = [];
      p.years.forEach((y, k) => {
        const inp = val(f, 'in' + k), ac = val(f, 'ac' + k);
        const oldIn = y.custom && y.input != null ? String(y.input) : '', oldAc = y.actual == null ? '' : String(y.actual);
        if (inp !== oldIn || ac !== oldAc) years.push({ year: y.year, input: inp === '' ? '' : Number(inp), actual: ac === '' ? '' : Number(ac) });
      });
      return ['plan', { rate: req(nval(f, 'rate'), '年化報酬率'), yearly: req(nval(f, 'yearly'), '每年投入'), years }];
    }
  });
}

/* ---------- 5. 固定支出（一次編一個月） ---------- */
function formExpense(month) {
  const m = ed().expense.find(x => x.month === Number(month));
  if (!m) return;
  const rows = m.items.concat(Array.from({ length: Math.min(2, m.max - m.items.length) }, () => ({ name: '', amount: null })));
  openSheet({
    title: `${month} 月固定支出`,
    body: `<p class="hint">名稱清空就是刪除；最多 ${m.max} 項。年度分類（房貸、保險、稅金、學費、紅包）會依名稱自動加總。</p>` +
      `<div class="ytable"><div class="yh two"><span>項目</span><span>金額</span></div>` +
      rows.map((x, k) => `<div class="yr two"><input name="n${k}" value="${esc(x.name)}" placeholder="新增項目"><input name="a${k}" inputmode="decimal" value="${x.amount == null ? '' : x.amount}" placeholder="0"></div>`).join('') + '</div>',
    submit(f) {
      return ['expense', { month: Number(month), items: rows.map((x, k) => ({ name: val(f, 'n' + k), amount: nval(f, 'a' + k) })) }];
    }
  });
}

/* ---------- 6. 房貸 ---------- */
// 本息平均攤還的月付金：剩餘本金 × 月利率 ÷ (1 − (1+月利率)^−期數)
const annuity = (bal, ratePct, n) => { const r = ratePct / 100 / 12; return r ? bal * r / (1 - Math.pow(1 + r, -n)) : bal / n; };

function formLoan(name) {
  const h = (state.data.house || []).find(x => x.name === name), l = h && h.loan;
  if (!l) return;
  const paid = l.sched[l.paidN - 1], base = paid ? paid.date : l.base;
  openSheet({
    title: `${esc(name)}・房貸`,
    body: `<p class="hint">從 ${esc(base)} 的剩餘本金 NT$${fmtN(l.balance)} 起算，還剩 ${l.leftN} 期。</p>` +
      `<div class="row2">${fNum('rate', '年利率（%）', +(l.rate * 100).toFixed(4))}${fNum('pmt', '每月還款', '', '空白＝自動估算')}</div>` +
      hint('loanHint') + fText('end', '到期日', l.end || '', '2050/10/26'),
    after(f) {
      const r = nval(f, 'rate'), est = r != null ? Math.round(annuity(l.balance, r, l.leftN)) : null;
      f.querySelector('#loanHint').innerHTML = est ? `依 ${r}% 估算每月還款約 <b>NT$${fmtN(est)}</b>（目前 NT$${fmtN(l.pmt)}）` : '';
    },
    submit(f) {
      const r = req(nval(f, 'rate'), '年利率');
      const pmt = nval(f, 'pmt') || Math.round(annuity(l.balance, r, l.leftN));
      return ['loan', { name, rate: r, pmt, base, balance: Math.round(l.balance), end: slash(val(f, 'end')) }];
    }
  });
}

/* ---------- 6b. 房產估價 ---------- */
function formHouse(name) {
  const x = (state.data.house || []).find(h => h.name === name);
  if (!x) return;
  openSheet({
    title: `${esc(name)}・估價`,
    body: `<p class="hint">估值＝房屋坪數 ${fmtN(x.housePing, 2)} 坪 × 估計單價 ＋ 估計車位價</p>` +
      `<div class="row2">${fNum('unit', '估計單價（萬/坪）', x.estUnit)}${fNum('park', `車位估價（萬，${x.parkN || 0} 個）`, x.estPark)}</div>` + hint('hsHint'),
    after(f) {
      const u = nval(f, 'unit'), p = nval(f, 'park') || 0;
      f.querySelector('#hsHint').innerHTML = u != null ? `估計現值 <b>${fmtN(x.housePing * u + p)} 萬</b>（目前 ${fmtN(x.est)} 萬，購入 ${fmtN(x.price)} 萬）` : '';
    },
    submit: f => ['house', { name, unit: req(nval(f, 'unit'), '估計單價'), park: nval(f, 'park') == null ? '' : nval(f, 'park') }]
  });
}

/* ---------- 7. 里程碑 ---------- */
// arg：「life:列號」或「invest:列號」，新增時列號是空的
function formMilestone(arg) {
  const [kind, row] = String(arg || 'invest:').split(':'), life = kind === 'life';
  const m = row ? (life ? ed().lifeMilestones || [] : ed().milestones).find(x => x.row === Number(row)) : null;
  const d = new Date(), ph = `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}`;
  openSheet({
    title: (m ? '編輯' : '新增') + (life ? '人生里程碑' : '投資里程碑'),
    body: fText('date', '日期', m ? m.date : ph, '例如 20261105') + fArea('text', '內容', m ? m.text : ''),
    submit(f) {
      if (!val(f, 'date') || !val(f, 'text')) throw new Error('日期和內容都要填');
      return ['milestone', { kind, op: m ? 'set' : 'add', row: m && m.row, date: val(f, 'date'), text: val(f, 'text') }];
    },
    extra: m ? [{ label: '刪除這個里程碑', run: () => (confirm('確定要刪除這個里程碑？') ? ['milestone', { kind, op: 'del', row: m.row }] : null) }] : []
  });
}

/* ---------- 8. 職涯與薪資 ---------- */
// App 讀到的某一年資料（分紅、加班費目前記多少）
const careerYear = year => ((state.data && state.data.career && state.data.career.years) || []).find(x => x.year === Number(year)) || {};

function formCareer(kind) {
  const ys = ed().career.years, last = ys[ys.length - 1] || { year: new Date().getFullYear(), title: '', salary: 0 };
  const yearSel = (v) => fSelect('year', '年度', ys.slice().reverse().map(y => [String(y.year), String(y.year)]), String(v));
  const specs = {
    // 分紅：年前分紅（職務加給＋年終，op 'ye'）或年中分紅（op 'mid'），填那一年的數字，會蓋掉原本的
    pay: { title: '分紅',
      body: fSeg('type', [['ye', '年前分紅'], ['mid', '年中分紅']], 'ye') + yearSel(last.year) +
        `<div id="pYe" class="row2">${fNum('allowance', '職務加給', '', '0')}${fNum('bonus', '年終（分紅）')}</div>` +
        `<div id="pMid">${fNum('amount', '年中分紅金額')}</div>` + hint('payHint'),
      after: f => {
        const t = val(f, 'type'), y = careerYear(val(f, 'year'));
        f.querySelector('#pYe').style.display = t === 'ye' ? '' : 'none';
        f.querySelector('#pMid').style.display = t === 'ye' ? 'none' : '';
        const now = t === 'ye' ? y.yeTotal : y.bonus;
        f.querySelector('#payHint').textContent = (t === 'ye' ? `合計 NT$${fmtN((nval(f, 'allowance') || 0) + (nval(f, 'bonus') || 0))}。` : '') +
          (now ? `目前記的是 ${fmtN(now)}，送出會蓋掉。` : '');
      },
      submit: f => {
        const t = val(f, 'type'), year = Number(val(f, 'year'));
        if (t === 'ye') return ['career', { op: 'ye', year, allowance: nval(f, 'allowance') || 0, bonus: req(nval(f, 'bonus'), '年終') }];
        return ['career', { op: 'mid', year, amount: req(nval(f, 'amount'), '年中分紅') }];
      } },
    // 加班費：某一年的加班費總額（BB 分頁 U、Y 欄），會加進那一年的年收入
    ot: { title: '加班費', body: yearSel(last.year) + fNum('amount', '這一年的加班費總額') + hint('otHint'),
      after: f => {
        const y = careerYear(val(f, 'year'));
        f.querySelector('#otHint').textContent = (y.ot ? `目前記的是 ${fmtN(y.ot)}，送出會蓋掉。` : '') + '會加進那一年的年收入。';
      },
      submit: f => ['career', { op: 'ot', year: Number(val(f, 'year')), amount: req(nval(f, 'amount'), '加班費') }] },
    // 調薪升遷：一個表單三種類型，只顯示該類型要填的欄位
    //   年度調薪：新增下一年度，升遷時一起改職稱（op 'year'）；
    //   結構調薪、自訂項目：寫在那一年底下的新一列（op 'event'，結構調薪名稱自動是「11月結構調薪」）
    raise: { title: '調薪升遷',
      body: fSeg('type', [['year', '年度調薪'], ['struct', '結構調薪'], ['custom', '自訂項目']], 'year') +
        `<div id="rNew">${fNum('ny', '新年度', last.year + 1)}</div><div id="rPick">${yearSel(last.year)}</div>` +
        `<div id="rMonth">${fSelect('month', '月份', Array.from({ length: 12 }, (_, i) => [String(i + 1), (i + 1) + ' 月']), String(new Date().getMonth() + 1))}</div>` +
        `<div id="rLabel">${fText('label', '項目名稱', '', '例如 特別調薪、留任獎金')}</div>` +
        `<div id="rSal">${fNum('salary', '調整後月薪', '', `目前 ${fmtN(last.salary)}`)}${hint('rsHint')}</div>` +
        `<div id="rTitle">${fSeg('promoted', [['0', '沒有升遷'], ['1', '升遷（職稱前加 ↑）']], '0')}${fText('title', '職稱', last.title)}</div>`,
      after: f => {
        const t = val(f, 'type'), show = (id, on) => { f.querySelector(id).style.display = on ? '' : 'none'; };
        show('#rNew', t === 'year'); show('#rPick', t !== 'year'); show('#rMonth', t === 'struct'); show('#rLabel', t === 'custom');
        show('#rTitle', t === 'year');
        const s = nval(f, 'salary');
        f.querySelector('#rsHint').textContent = (t === 'custom' ? '沒有調薪可以空白。' : '') +
          (s && last.salary ? `月薪 ${s - last.salary >= 0 ? '+' : ''}${fmtN(s - last.salary)}（${((s / last.salary - 1) * 100).toFixed(1)}%）` : '');
      },
      submit: f => {
        const t = val(f, 'type'), sal = nval(f, 'salary'), promoted = val(f, 'promoted') === '1';
        if (t === 'year') return ['career', { op: 'year', year: req(nval(f, 'ny'), '新年度'), salary: req(sal, '調整後月薪'), promoted, title: val(f, 'title') }];
        const label = t === 'struct' ? `${val(f, 'month')}月結構調薪` : val(f, 'label');
        if (!label) throw new Error('請填項目名稱');
        if (t === 'struct' && !sal) throw new Error('請填調整後月薪');
        return ['career', { op: 'event', year: Number(val(f, 'year')), label, salary: sal || '' }];
      } }
  };
  openSheet(specs[kind]);
}

// 時間軸上的項目（結構調薪、自訂項目）：改名稱、月薪，或刪除
function formCareerEvent(row) {
  let ev = null, yr = null;
  ((state.data && state.data.career && state.data.career.years) || []).forEach(y => y.events.forEach(e => { if (e.row === Number(row)) { ev = e; yr = y.year; } }));
  if (!ev) return;
  openSheet({
    title: `${yr} 年・${esc(ev.label)}`, ok: '儲存修改',
    body: fText('label', '項目名稱', ev.label) + fNum('salary', '調整後月薪', ev.salary, '', '沒有調薪可以空白'),
    submit: f => {
      if (!val(f, 'label')) throw new Error('請填項目名稱');
      return ['career', { op: 'eventSet', row: Number(row), expect: ev.label, label: val(f, 'label'), salary: nval(f, 'salary') || '' }];
    },
    extra: [{ label: '刪除這個項目', run: () => (confirm(`確定要刪除「${ev.label}」嗎？刪錯了可以按復原。`) ? ['career', { op: 'eventDel', row: Number(row), expect: ev.label }] : null) }]
  });
}

/* ---------- 9. 明細修改、刪除（資金異動、台股、美股、加密貨幣） ---------- */
const dash = s => String(s || '').replace(/\//g, '-');   // 2026/10/31 → 2026-10-31（日期欄位要這種格式）

// 同一次「成本變更」或「加密貨幣出入金」在其他明細的那幾筆：日期、備註相同的出入金（Apps Script 用同樣的規則）
const isFlowEntry = (k, x) => (k === 'flow' ? !!x.flow : k === 'crypto' ? x.type !== '買進' && x.type !== '賣出' : !!x.flow && !x.code);
function linkedOf(kind, x) {
  const note = String(x.note || '').trim(), L = (state.data && state.data.ledger) || {};
  if (!isFlowEntry(kind, x) || !note) return [];
  const out = [];
  ['flow', 'tw', 'us', 'crypto'].forEach(k => (L[k] || []).forEach(y => {
    if (k === kind && y.row === x.row) return;
    if (y.date === x.date && String(y.note || '').trim() === note && isFlowEntry(k, y)) out.push({ k, y });
  }));
  return out;
}
const linkedName = ({ k, y }) => (k === 'flow' ? `資金異動 ${y.flow < 0 ? '投入' : '撤出'} ${fmtN(Math.abs(y.flow))}`
  : k === 'tw' ? `台股 ${y.flow < 0 ? '入金' : '出金'} ${fmtN(Math.abs(y.flow))}`
  : k === 'us' ? `美股 ${y.b} ${y.flow < 0 ? '入金' : '出金'} US$${fmtN(Math.abs(y.flow), 2)}`
  : `加密貨幣 ${y.type} ${fmtN(Math.abs(y.usdt || 0), 2)} USDT`);
// 同一次出入金的其他帳戶：每一筆一格金額，可以一起改；日期、備註會一起改，刪除會一起刪
const linkUnit = ({ k, y }) => (k === 'flow' ? '資金異動（台幣）' : k === 'tw' ? `台股${y.flow < 0 ? '入金' : '出金'}（台幣）`
  : k === 'us' ? `美股 ${y.b} ${y.flow < 0 ? '入金' : '出金'}（美金）` : `加密貨幣 ${y.type}（USDT）`);
const linkOld = ({ k, y }) => Math.abs(k === 'crypto' ? y.usdt || 0 : y.flow || 0);
const linkHint = links => (links.length
  ? `<div class="grp">同一次出入金的其他帳戶<em>金額可以一起改；日期、備註會一起改；刪除會一起刪</em></div>` +
    links.map((l, i) => fNum('la' + i, linkUnit(l), linkOld(l))).join('')
  : '');
// 有改到的其他帳戶金額 → [{k, r, amount}]
const linkAmounts = (f, links) => links.map((l, i) => ({ k: l.k, r: l.y.row, amount: nval(f, 'la' + i) }))
  .filter((a, i) => a.amount != null && Math.abs(a.amount - linkOld(links[i])) > 0.004)
  .map(a => { if (!(a.amount > 0)) throw new Error('金額要大於 0'); return a; });

function formLedger(arg) {
  const [kind, r] = String(arg).split(':'), row = Number(r);
  const x = (((state.data && state.data.ledger) || {})[kind] || []).find(i => i.row === row);
  if (!x) { toast('找不到這筆，請下拉更新後再試'); return; }
  const base = { kind, row, expect: { date: x.date, key: x.key } };
  const links = linkedOf(kind, x);
  const ask = links.length
    ? `會一起刪除同一次出入金的另外 ${links.length} 筆：\n${links.map(linkedName).join('\n')}\n\n確定要刪除嗎？刪錯了可以按復原。`
    : '確定要刪除這筆嗎？刪錯了可以在「明細與復原」按復原。';
  const del = { label: links.length ? `刪除這筆（連同另外 ${links.length} 筆）` : '刪除這筆', run: () => (confirm(ask) ? ['ledger', Object.assign({ op: 'del' }, base)] : null) };
  const edit = (data, f) => ['ledger', Object.assign({ op: 'edit', data }, base, f && links.length ? { linkAmounts: linkAmounts(f, links) } : {})];

  if (kind === 'flow') {
    // 資金異動：跟「成本變更」一樣分到各帳戶（都填台幣），改哪個帳戶就同步哪個；
    // 原本沒有的帳戶填了金額會新增一筆，改成 0 會刪掉那筆；總額跟著各帳戶的加減自動變
    const fx0 = x.fx || (ed() && ed().fx) || 0;
    const acc = [['tw', '台股', l => l.k === 'tw'], ['CUBE', '美股 CUBE', l => l.k === 'us' && l.y.b === 'CUBE'],
      ['Firstrade', '美股 Firstrade', l => l.k === 'us' && l.y.b === 'Firstrade'], ['crypto', '加密貨幣', l => l.k === 'crypto']];
    const old = {};   // 各帳戶原本的金額：原幣（native）和換成台幣（ntd，預填用）
    acc.forEach(([a, , is]) => {
      const l = links.find(is), native = l ? linkOld(l) : 0;
      old[a] = { native, ntd: a === 'tw' ? native : Math.round(native * fx0), has: !!l };
    });
    const sum0 = acc.reduce((t, [a]) => t + old[a].ntd, 0), rest0 = Math.abs(x.flow) - sum0;
    let autoTotal = Math.abs(x.flow), lastSum = sum0;
    openSheet({
      title: '修改資金異動', ok: '儲存修改', extra: [del],
      body: fSeg('dir', [['in', '投入'], ['out', '撤出']], x.flow < 0 ? 'in' : 'out') + fDate('date', '日期', dash(x.date)) +
        fNum('amt', '總金額（台幣）', Math.abs(x.flow), '', '會跟著下面各帳戶自動加減') +
        `<div class="grp">分到哪裡<em>都填台幣；改哪個帳戶就同步哪個，填 0 會刪掉那筆</em></div>` + fNum('tw', '台股', old.tw.ntd || '', '0') +
        `<div class="row2">${fNum('CUBE', '美股 CUBE', old.CUBE.ntd || '', '0')}${fNum('Firstrade', '美股 Firstrade', old.Firstrade.ntd || '', '0')}</div>` +
        `<div class="row2">${fNum('crypto', '加密貨幣', old.crypto.ntd || '', '0')}${fNum('fx', '匯率', fx0 ? +fx0.toFixed(4) : '', '', '這筆當天的匯率')}</div>` +
        hint('splitHint') + fText('note', '備註', x.note),
      after(f) {
        const sum = acc.reduce((t, [a]) => t + (nval(f, a) || 0), 0), amt = f.querySelector('[name="amt"]');
        // 總額沒被手動改過：各帳戶加減多少，總額就跟著加減（保留原本「只記總成本」的部分）
        if (sum !== lastSum && Number(amt.value) === autoTotal) { autoTotal = Math.max(0, Math.round(sum + rest0)); amt.value = autoTotal; }
        lastSum = sum;
        const t = nval(f, 'amt') || 0, rest = t - sum, fx = nval(f, 'fx') || 0;
        const conv = acc.filter(([a]) => a !== 'tw' && nval(f, a)).map(([a, name]) => `${name} 約 ${fx ? fmtN(nval(f, a) / fx, 2) : '—'} ${a === 'crypto' ? 'USDT' : '美金'}`);
        f.querySelector('#splitHint').innerHTML = (conv.length ? conv.join('・') + '<br>' : '') +
          (Math.abs(rest) < 1 ? '已全部分配。' : rest > 0 ? `其餘 NT$${fmtN(rest)} 只記在總成本。` : `<b style="color:#f5c04a">各帳戶合計比總金額多 NT$${fmtN(-rest)}</b>`);
      },
      submit(f) {
        const total = req(nval(f, 'amt'), '總金額'), fx = nval(f, 'fx');
        const sp = { dir: val(f, 'dir'), date: slash(val(f, 'date')), note: val(f, 'note'), total };
        let sum = 0;
        acc.forEach(([a]) => {
          const v = nval(f, a) || 0;
          sum += v;
          if (v < 0) throw new Error('金額不能是負的');
          if (Math.abs(v - old[a].ntd) < 0.5) return;   // 沒改的帳戶不送，原本的金額完全不動
          if (a !== 'tw' && v && !(fx > 0)) throw new Error('請填匯率');
          sp[a] = a === 'tw' ? v : Math.round(v / fx * 100) / 100;
        });
        if (sum > total + 0.5) throw new Error('各帳戶合計比總金額多');
        return ['ledger', Object.assign({ op: 'split', split: sp }, base)];
      }
    });
    return;
  }

  if (kind === 'tw' || kind === 'us') {
    const tw = kind === 'tw', brokers = Object.keys(ed().us.brokers);
    const type = x.buy ? 'buy' : x.sell ? 'sell' : x.flow < 0 ? 'in' : 'out';
    openSheet({
      title: tw ? '修改台股明細' : '修改美股明細', ok: '儲存修改', extra: [del],
      body: fSeg('type', [['buy', '買進'], ['sell', '賣出'], ['in', '入金'], ['out', '出金']], type) + fDate('date', '日期', dash(x.date)) +
        (tw ? '' : fSelect('broker', '券商', brokers.map(b => [b, b]), x.b || brokers[0])) +
        `<div id="ldTrade">${fText('stock', tw ? '股號或股名' : '代號', tw ? (x.code || x.b) : x.code)}
          <div class="row2">${fNum('price', '成交單價', x.price)}${fNum('qty', '股數', x.buy || x.sell)}</div></div>` +
        `<div id="ldFlow">${fNum('amount', tw ? '金額（台幣）' : '金額（美金）', x.flow ? Math.abs(x.flow) : '')}</div>` +
        fText('note', '備註', x.note) + hint('ldHint') + linkHint(links),
      after(f) {
        const t = val(f, 'type'), trade = t === 'buy' || t === 'sell';
        f.querySelector('#ldTrade').style.display = trade ? '' : 'none';
        f.querySelector('#ldFlow').style.display = trade ? 'none' : '';
        f.querySelector('#ldHint').textContent = '閒置現金' + (trade ? '和均價' : '') + '會跟著調整';
      },
      submit(f) {
        const t = val(f, 'type'), trade = t === 'buy' || t === 'sell';
        if (trade && !val(f, 'stock')) throw new Error(tw ? '請填股號或股名' : '請填代號');
        return edit({ date: slash(val(f, 'date')), type: t, broker: tw ? '' : val(f, 'broker'), stock: val(f, 'stock'),
          price: trade ? req(nval(f, 'price'), '成交單價') : '', qty: trade ? req(nval(f, 'qty'), '股數') : '',
          amount: trade ? '' : req(nval(f, 'amount'), '金額'), note: val(f, 'note') }, trade ? null : f);
      }
    });
    return;
  }

  // 加密貨幣：買賣可以改幣名、位置、單價、顆數；出入金只改 USDT 數量
  const trade = x.type === '買進' || x.type === '賣出';
  openSheet({
    title: '修改加密貨幣紀錄', ok: '儲存修改', extra: [del],
    body: (trade ? fSeg('side', [['buy', '買進'], ['sell', '賣出']], x.type === '買進' ? 'buy' : 'sell')
      : `<p class="hint" style="margin-top:0">類型：${esc(x.type)}</p>` + fSeg('dir', [['in', '轉入'], ['out', '轉出']], (x.usdt || 0) < 0 ? 'out' : 'in')) +
      fDate('date', '日期', dash(x.date)) +
      (trade ? `<div class="row2">${fText('coin', '幣名', x.coin)}${fText('where', '存於', x.where)}</div>
        <div class="row2">${fNum('price', '成交單價（USD）', x.price)}${fNum('qty', '顆數', x.qty)}</div>`
        : fNum('usdt', 'USDT 數量', Math.abs(x.usdt || 0))) +
      fText('note', '備註', x.note) +
      `<p class="hint">${trade ? '顆數和 USDT 會跟著調整' : 'USDT 會跟著調整'}</p>` + linkHint(links),
    submit: f => edit(trade
      ? { date: slash(val(f, 'date')), side: val(f, 'side'), coin: val(f, 'coin'), where: val(f, 'where'), price: req(nval(f, 'price'), '單價'), qty: req(nval(f, 'qty'), '顆數'), note: val(f, 'note') }
      : { date: slash(val(f, 'date')), usdt: (val(f, 'dir') === 'out' ? -1 : 1) * req(nval(f, 'usdt'), 'USDT 數量'), note: val(f, 'note') }, trade ? null : f)
  });
}

/* ---------- 10. 閒置現金（收到股利、和券商對帳時直接改） ---------- */
function formCash(id) {
  const a = ((ed() && ed().cash) || []).find(x => x.id === id);
  if (!a) return;
  const unit = a.cur === 'NTD' ? '台幣' : a.cur === 'USD' ? '美金' : 'USDT';
  openSheet({
    title: `${esc(a.label)}・閒置現金`,
    body: fNum('amount', `閒置現金（${unit}）`, a.value) + hint('cashHint'),
    after(f) {
      const v = nval(f, 'amount'), d = v != null && a.value != null ? v - a.value : 0;
      f.querySelector('#cashHint').innerHTML = `目前 ${fmtN(a.value, 2)}${Math.abs(d) > 0.004 ? `，${d > 0 ? '增加' : '減少'} ${fmtN(Math.abs(d), 2)}` : ''}<br>` +
        '收到股利或和券商對帳時，直接填券商 App 上的現金餘額。只改現金，不會記成投入成本。';
    },
    submit: f => ['cash', { id, amount: req(nval(f, 'amount'), '閒置現金') }]
  });
}

/* ---------- 退休金：自訂退休年齡、試算參數 ---------- */
function formRetire(rowNo) {
  let hit = null;
  parseRetire(state.raw && state.raw.retire).forEach(b => b.rows.forEach(r => { if (r.row === Number(rowNo) && retireCanEdit(b, r)) hit = r; }));
  if (!hit) return;
  const name = hit[0].replace(/（[^）]*可以改[^）]*）/, ''), isAge = /年齡/.test(name), isPct = /%$/.test(hit[1]);
  openSheet({
    title: name,
    body: `<p class="hint" style="margin-top:0">改完會寫回試算表的「退休金」分頁，下面的試算結果跟著重算。${isPct ? '百分比請保留 %，例如 6%。' : ''}</p>` + fText('v', '數值', hit[1], hit[1]),
    submit(f) {
      let v = val(f, 'v');
      if (!v) throw new Error('請填數值');
      if (isPct && /^[\d.]+$/.test(v)) v += '%';
      if (!/^-?[\d,]+(\.\d+)?%?$/.test(v)) throw new Error('請填數字');
      if (isAge) { const n = Number(v.replace(/,/g, '')); if (!Number.isInteger(n) || n < 40 || n > 75) throw new Error('退休年齡請填 40～75 的整數'); }
      if (v === hit[1]) throw new Error('沒有改動');
      return ['retire', { row: hit.row, label: hit[0], value: v }];
    }
  });
}

/* ---------- 綁定 ---------- */
const FORMS = { cost: formCost, transfer: formTransfer, sub: formSub, trade: formTrade, twPrice: formTwPrice, cryptoFlow: formCryptoFlow, dca: formDca, plan: formPlan, expense: formExpense, loan: formLoan, house: formHouse, milestone: formMilestone, career: formCareer, careerEvent: formCareerEvent, ledger: formLedger, cash: formCash, retire: formRetire };

function bindEdit() {
  // ＋ 開頭的按鈕是「新增」：加號換成金色
  document.querySelectorAll('.act').forEach(b => {
    if (b.classList.contains('add') || !/^＋/.test(b.textContent)) return;
    b.classList.add('add');
    b.innerHTML = '<span class="plus">＋</span>' + b.innerHTML.replace(/^＋/, '');
  });
  document.querySelectorAll('[data-form]').forEach(el => el.addEventListener('click', ev => {
    ev.stopPropagation();
    if (!ed()) { toast('請先更新 Apps Script 到最新版'); return; }
    if (hidden) { toast('先按右上角的眼睛顯示數字，再編輯'); return; }
    if (state.writing) { toast(WRITING_MSG); return; }
    FORMS[el.dataset.form](el.dataset.arg);
  }));
  // 明細頁：切換種類、復原上一步
  const seg = $('#ledgerSeg');
  if (seg) seg.addEventListener('click', e => { const b = e.target.closest('button'); if (!b) return; ledgerKind = b.dataset.k; render(); });
  const ub = $('#undoBtn');
  if (ub) ub.addEventListener('click', () => doUndo(false));
  bindPolicy();
  bindEtf();
}
