'use strict';
// PROVAL2 (15 Nov 2026), Zovo Pro "Presenter View": pure parts (no vscode). The per-slide clock, the time summary as
// Markdown, and the presenter panel page (current slide, next slide, large notes, elapsed time and the clock).
// The free Present mode of the viewer is not changed: the presenter panel only follows it and moves it.

/** 0:42, 12:05, 1:02:09 */
function formatTime(ms) {
  const s = Math.max(0, Math.floor((Number(ms) || 0) / 1000));
  const h = Math.floor(s / 3600);
  const m = Math.floor((s % 3600) / 60);
  const ss = String(s % 60).padStart(2, '0');
  return h ? h + ':' + String(m).padStart(2, '0') + ':' + ss : m + ':' + ss;
}

/**
 * Time spent on each slide. now() is the clock (Date.now by default). The clock runs from the start; it can be paused,
 * resumed and reset. go(n) books the time so far on the slide that was shown.
 */
class SlideClock {
  constructor(slide, now) {
    this.now = now || Date.now;
    this.slide = slide || 1;
    this.times = new Map();
    this.visits = new Map([[this.slide, 1]]);
    this.paused = false;
    this.mark = this.now();
  }
  book() {
    const t = this.now();
    if (!this.paused) this.times.set(this.slide, (this.times.get(this.slide) || 0) + Math.max(0, t - this.mark));
    this.mark = t;
  }
  go(n) {
    if (!Number.isInteger(n) || n < 1 || n === this.slide) return false;
    this.book();
    this.slide = n;
    this.visits.set(n, (this.visits.get(n) || 0) + 1);
    return true;
  }
  pause() { if (!this.paused) { this.book(); this.paused = true; } }
  resume() { if (this.paused) { this.mark = this.now(); this.paused = false; } }
  reset() { this.times = new Map(); this.visits = new Map([[this.slide, 1]]); this.mark = this.now(); }
  /** Total time, the running slide included. */
  elapsed() {
    let t = 0;
    for (const v of this.times.values()) t += v;
    return t + (this.paused ? 0 : Math.max(0, this.now() - this.mark));
  }
  /** [{ slide, ms, visits }] in slide order, slides with time only; the running slide included. */
  rows() {
    const m = new Map(this.times);
    if (!this.paused) m.set(this.slide, (m.get(this.slide) || 0) + Math.max(0, this.now() - this.mark));
    return [...m.entries()].filter(([, ms]) => ms >= 1000).sort((a, b) => a[0] - b[0]).map(([slide, ms]) => ({ slide, ms, visits: this.visits.get(slide) || 1 }));
  }
}

const mdCell = (s) => String(s == null ? '' : s).replace(/\s+/g, ' ').replace(/[|\\]/g, (c) => '\\' + c).trim();

/** The time per slide as a Markdown table, with the total. titles: (n) => slide title. */
function summaryMarkdown(rows, opts) {
  const o = opts || {};
  const total = rows.reduce((t, r) => t + r.ms, 0);
  const lines = ['## Time per slide' + (o.deck ? ': ' + mdCell(o.deck) : ''), ''];
  if (o.date) lines.push(mdCell(o.date) + ', total ' + formatTime(total) + ' over ' + rows.length + ' slide' + (rows.length === 1 ? '' : 's') + '.', '');
  lines.push('| Slide | Title | Time | Share |', '| ---: | --- | ---: | ---: |');
  for (const r of rows) {
    const title = o.titles ? o.titles(r.slide) : '';
    lines.push('| ' + r.slide + ' | ' + mdCell(title) + ' | ' + formatTime(r.ms) + (r.visits > 1 ? ' (' + r.visits + ' visits)' : '') + ' | ' + (total ? Math.round((r.ms / total) * 100) : 0) + '% |');
  }
  lines.push('|  | **Total** | **' + formatTime(total) + '** |  |', '');
  return lines.join('\n');
}

/** The presenter panel page. Strict CSP: only its own nonce'd style and script, pictures as data: URLs. */
function presenterHtml({ nonce, cspSource, title }) {
  const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const csp = "default-src 'none'; img-src data:; style-src 'nonce-" + nonce + "'; script-src 'nonce-" + nonce + "'";
  return `<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="${csp}">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>${esc(title || 'Presenter View')}</title>
<style nonce="${nonce}">
*{box-sizing:border-box}html,body{height:100%;margin:0}
body{display:flex;flex-direction:column;background:#111;color:#eee;font:14px/1.4 var(--vscode-font-family,system-ui,sans-serif)}
#bar{display:flex;flex-wrap:wrap;align-items:center;gap:6px 10px;padding:6px 10px;background:#1c1c1c;border-bottom:1px solid #333}
#bar button{background:#2d2d2d;color:#eee;border:1px solid #444;border-radius:4px;padding:2px 8px;font-family:inherit;font-size:12px;line-height:1.5;cursor:pointer}
#bar button:hover,#bar button:focus-visible{background:#3a3a3a;outline:none}
#bar button.on{background:#0e639c;border-color:#1177bb}
#count{font-weight:600;min-width:7em}#timer{font:600 22px/1 ui-monospace,Menlo,Consolas,monospace;color:#7fd17f}#timer.paused{color:#d1b97f}
#clock{font:16px/1 ui-monospace,Menlo,Consolas,monospace;color:#aaa}.grow{flex:1}
#main{flex:1;display:grid;grid-template-columns:minmax(0,3fr) minmax(0,2fr);grid-template-rows:auto minmax(0,1fr);grid-template-areas:"cur next" "cur notes";gap:10px;padding:10px;min-height:0;align-items:start}
.pane{position:relative;display:flex;flex-direction:column;min-height:0;min-width:0}
.pane h2{margin:0 0 4px;font-size:12px;font-weight:600;color:#999;text-transform:uppercase;letter-spacing:.04em;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.pic{width:100%;aspect-ratio:var(--ar,16/9);display:flex;align-items:center;justify-content:center;background:#000;border:1px solid #333;overflow:hidden}
#cur .pic{max-height:calc(100vh - 120px)}
.pic img{width:100%;height:100%;object-fit:contain}
.pic .txt{padding:12px;color:#ccc;font-size:18px;text-align:center}
#cur{grid-area:cur}#next{grid-area:next}#next .pic{opacity:.92}
#notesPane{grid-area:notes;align-self:stretch}
#notes{flex:1;overflow:auto;padding:10px 12px;background:#181818;border:1px solid #333;white-space:pre-wrap;font-size:var(--nf,clamp(16px,2.4vw,30px));line-height:1.35}
@media (max-width:760px){#main{grid-template-columns:minmax(0,1fr) minmax(0,1fr);grid-template-rows:auto auto minmax(0,1fr);grid-template-areas:"cur cur" "next ." "notes notes"}#notes{font-size:var(--nf,18px)}}
#notes.empty{color:#777;font-style:italic}
#hint{padding:3px 10px;color:#888;font-size:11px;border-top:1px solid #222}
</style></head><body>
<div id="bar" role="toolbar" aria-label="Presenter View">
<button id="prev" title="Previous slide (Left arrow)">&#8592; Prev</button><button id="next" title="Next slide (Right arrow, Space)">Next &#8594;</button>
<span id="count">Slide 1 of 1</span>
<span id="timer" title="Time since the presenter view opened">0:00</span>
<button id="pause" title="Pause or resume the timer (T)">Pause</button><button id="reset" title="Set the timer and the slide times to 0">Reset</button>
<span id="clock"></span><span class="grow"></span>
<button id="present" title="Start or end Present on the deck tab">Present on the deck tab</button>
<button id="window" title="Move this panel to its own window, then drag it to your screen">Own window</button>
<button id="smaller" title="Smaller notes">A-</button><button id="larger" title="Larger notes">A+</button>
<button id="copy" title="Copy the time per slide as a Markdown table">Copy times as Markdown</button>
</div>
<div id="main">
<div class="pane" id="cur"><h2 id="curTitle">Current slide</h2><div class="pic" id="curPic"></div></div>
<div class="pane" id="next"><h2 id="nextTitle">Next slide</h2><div class="pic" id="nextPic"></div></div>
<div class="pane" id="notesPane"><h2>Speaker notes</h2><div id="notes" tabindex="0"></div></div>
</div>
<div id="hint">Arrow keys, Space, Page Up and Page Down move the deck. Keys on the deck tab move this view too. Close this tab to see the time per slide.</div>
<script nonce="${nonce}">
(function () {
  const vscode = acquireVsCodeApi();
  const $ = (id) => document.getElementById(id);
  let st = { slide: 1, total: 1, elapsed: 0, paused: false, at: Date.now() };
  let fs = 0;
  const fmt = (ms) => { const s = Math.max(0, Math.floor(ms / 1000)); const h = Math.floor(s / 3600); const m = Math.floor((s % 3600) / 60); const x = String(s % 60).padStart(2, '0'); return h ? h + ':' + String(m).padStart(2, '0') + ':' + x : m + ':' + x; };
  function pic(box, src, text) {
    box.replaceChildren();
    if (src) { const i = document.createElement('img'); i.src = src; i.alt = text || ''; box.appendChild(i); }
    else { const d = document.createElement('div'); d.className = 'txt'; d.textContent = text || ''; box.appendChild(d); }
  }
  function tick() {
    const ms = st.elapsed + (st.paused ? 0 : Date.now() - st.at);
    $('timer').textContent = fmt(ms);
    $('timer').className = st.paused ? 'paused' : '';
    const d = new Date();
    $('clock').textContent = String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0');
  }
  window.addEventListener('message', (ev) => {
    const m = ev.data;
    if (!m || typeof m !== 'object') return;
    if (m.type === 'state') {
      st = { slide: m.slide, total: m.total, elapsed: m.elapsed, paused: m.paused, at: Date.now() };
      if (m.aspect > 0.2 && m.aspect < 5) document.documentElement.style.setProperty('--ar', String(m.aspect));
      $('count').textContent = 'Slide ' + m.slide + ' of ' + m.total;
      $('curTitle').textContent = 'Current: ' + (m.title || 'slide ' + m.slide);
      $('nextTitle').textContent = m.nextSlide ? 'Next: ' + (m.nextTitle || 'slide ' + m.nextSlide) : 'Next: end of the deck';
      const n = $('notes');
      n.textContent = m.notes || 'No speaker notes on this slide.';
      n.className = m.notes ? '' : 'empty';
      n.scrollTop = 0;
      $('pause').textContent = m.paused ? 'Resume' : 'Pause';
      $('present').classList.toggle('on', !!m.presenting);
      $('present').textContent = m.presenting ? 'End Present on the deck tab' : 'Present on the deck tab';
      if (!m.keepPics) { pic($('curPic'), '', m.title || ''); pic($('nextPic'), '', m.nextSlide ? (m.nextTitle || '') : 'End of the deck'); }
      tick();
    } else if (m.type === 'picture') {
      if (m.slide === st.slide) pic($('curPic'), m.src, m.text);
      if (m.slide === st.slide + 1) pic($('nextPic'), m.src, m.text);
    }
  });
  const send = (type, extra) => vscode.postMessage(Object.assign({ type }, extra || {}));
  $('prev').addEventListener('click', () => send('go', { delta: -1 }));
  $('next').addEventListener('click', () => send('go', { delta: 1 }));
  $('pause').addEventListener('click', () => send(st.paused ? 'resume' : 'pause'));
  $('reset').addEventListener('click', () => send('reset'));
  $('present').addEventListener('click', () => send('present'));
  $('window').addEventListener('click', () => send('ownWindow'));
  $('copy').addEventListener('click', () => send('copy'));
  const font = (d) => { if (!fs) fs = Math.round(parseFloat(getComputedStyle($('notes')).fontSize)) || 20; fs = Math.min(64, Math.max(12, fs + d)); document.documentElement.style.setProperty('--nf', fs + 'px'); };
  $('smaller').addEventListener('click', () => font(-2));
  $('larger').addEventListener('click', () => font(2));
  document.addEventListener('keydown', (e) => {
    if (e.target && e.target.tagName === 'BUTTON' && (e.key === ' ' || e.key === 'Enter')) return;
    if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'n'].includes(e.key)) { e.preventDefault(); send('go', { delta: 1 }); }
    else if (['ArrowLeft', 'ArrowUp', 'PageUp', 'p'].includes(e.key)) { e.preventDefault(); send('go', { delta: -1 }); }
    else if (e.key === 'Home') { e.preventDefault(); send('go', { slide: 1 }); }
    else if (e.key === 'End') { e.preventDefault(); send('go', { slide: st.total }); }
    else if (e.key === 't' || e.key === 'T') send(st.paused ? 'resume' : 'pause');
  });
  setInterval(tick, 500);
  send('ready');
})();
</script></body></html>`;
}

module.exports = { formatTime, SlideClock, summaryMarkdown, presenterHtml };
