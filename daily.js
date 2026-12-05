// 每日盤前分析：Mac mini 每個平日早上產生報告（Markdown），寫在試算表「每日分析」分頁；
// Apps Script 37 版起跟 0050 建議一起回傳（state.raw._etf.daily），推播也合成同一則。
// 這裡只負責顯示：0050 頁最上面一張卡＋通知彈出視窗的 30 秒摘要。
'use strict';

const dailyS = { view: null };

function mdInline(s) {
  return esc(s)
    .replace(/\*\*(.+?)\*\*/g, '<b>$1</b>')
    .replace(/`([^`]+)`/g, '<code>$1</code>')
    .replace(/\[([^\]]+)\]\((https?:\/\/[^)\s]+)\)/g, '<a href="$2" target="_blank" rel="noopener">$1</a>');
}
// 只支援報告會用到的語法：標題、條列、表格、粗體、連結、分隔線、<small>
function mdHtml(src) {
  const lines = String(src || '').replace(/\r/g, '').split('\n');
  let h = '', list = null, i = 0;
  const close = () => { if (list) { h += `</${list}>`; list = null; } };
  while (i < lines.length) {
    const t = lines[i].trim();
    if (!t || t === '```') { close(); i++; continue; }
    if (/^\|/.test(t)) {
      close();
      const rows = [];
      while (i < lines.length && /^\|/.test(lines[i].trim())) rows.push(lines[i++].trim());
      const cells = r => r.replace(/^\||\|$/g, '').split('|').map(c => c.trim());
      const body = rows.filter(r => !/^\|[\s:|-]+\|$/.test(r));
      if (!body.length) continue;
      h += `<div class="rtw"><table class="rt md-t"><thead><tr>${cells(body[0]).map(c => `<th>${mdInline(c)}</th>`).join('')}</tr></thead><tbody>${body.slice(1).map(r => `<tr>${cells(r).map(c => `<td>${mdInline(c)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
      continue;
    }
    let m;
    if ((m = t.match(/^(#{1,4})\s+(.*)$/))) { close(); const n = Math.min(4, m[1].length + 1); h += `<h${n} class="md-h">${mdInline(m[2])}</h${n}>`; }
    else if (/^(-{3,}|\*{3,})$/.test(t)) { close(); h += '<hr class="md-hr">'; }
    else if ((m = t.match(/^[-*•]\s+(.*)$/))) { if (list !== 'ul') { close(); h += '<ul class="ben rl md-l">'; list = 'ul'; } h += `<li>${mdInline(m[1])}</li>`; }
    else if ((m = t.match(/^\d+[.)]\s+(.*)$/))) { if (list !== 'ol') { close(); h += '<ol class="ben rl num md-l">'; list = 'ol'; } h += `<li>${mdInline(m[1])}</li>`; }
    else if ((m = t.match(/^<small>(.*?)(<\/small>)?$/))) { close(); h += `<p class="hint md-s">${mdInline(m[1])}</p>`; }
    else { close(); h += `<p class="ptext">${mdInline(t)}</p>`; }
    i++;
  }
  close();
  return h;
}
// 取出某一段（例如「30 秒看懂」）：從含關鍵字的 ## 標題到下一個 ## 標題
function mdSection(src, key) {
  const lines = String(src || '').replace(/\r/g, '').split('\n'), out = [];
  let on = false;
  for (const l of lines) {
    if (/^##\s/.test(l)) { if (on) break; on = l.includes(key); continue; }
    if (on) out.push(l);
  }
  return out.join('\n');
}

const dailyList = () => { const E = state.raw && state.raw._etf; return (E && E.daily) || []; };
const twToday = () => new Date(Date.now() + 8 * 3600e3).toISOString().slice(0, 10);

// compact＝通知彈出視窗：只放 30 秒摘要
function dailyCard(compact) {
  const list = dailyList();
  if (!list.length) return compact ? '' : `<div class="card"><h3>📊 每日盤前分析</h3><p class="cap" style="margin:0">每個平日早上 8:25 前產生，報告好了會和 0050 建議一起通知。${scriptVersion() < 37 ? '需要 Apps Script 第 37 版。' : ''}</p></div>`;
  const latest = list[list.length - 1];
  const r = (!compact && dailyS.view && list.find(x => x.date === dailyS.view)) || latest;
  const old = r.date !== twToday();
  const quick = mdSection(r.report, '30 秒');
  let h = `<div class="card daily"><div class="etf-top"><h3 style="margin:0">📊 盤前分析</h3><span class="etf-date">${esc(r.date)}${r.at ? '・' + esc(r.at.slice(11)) : ''}</span></div>
    <div class="daily-lights">${esc(r.lights)}</div>
    ${old && r === latest ? `<p class="hint" style="margin:2px 0 6px">今天的報告還沒產生，這是 ${esc(r.date)} 的。</p>` : ''}
    ${quick ? mdHtml(quick) : `<p class="ptext">${esc(r.push)}</p>`}`;
  if (!compact) {
    const rest = String(r.report).replace(/^#\s.*\n?/, '');
    h += `<details class="fold daily-full"><summary><h3>完整報告</h3><span class="chev">›</span></summary><div class="md">${mdHtml(rest.replace(/##[^\n]*30 秒[\s\S]*?(?=\n##\s)/, ''))}</div></details>`;
    if (list.length > 1) h += `<div class="daily-days">${list.slice().reverse().map(x => `<button class="chip${x.date === r.date ? ' on' : ''}" data-daily-view="${esc(x.date)}">${esc(x.date.slice(5).replace('-', '/'))}</button>`).join('')}</div>`;
  }
  return h + '</div>';
}

function bindDaily() {
  document.querySelectorAll('[data-daily-view]').forEach(el => el.addEventListener('click', () => {
    const list = dailyList(), d = el.dataset.dailyView;
    dailyS.view = list.length && d === list[list.length - 1].date ? null : d;
    render();
    const f = $('.daily-full'); if (f) f.open = true;
  }));
}
