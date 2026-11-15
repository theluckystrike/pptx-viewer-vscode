'use strict';
// PROVAL2 (15 Nov 2026), Zovo Pro "Presenter View" (extension host side). A second editor panel beside the deck with the
// current slide, the next slide, the speaker notes in large text, the elapsed time and the clock. It follows the viewer:
// a slide change in the viewer (its free Present mode included) moves the presenter view, and Prev/Next or the keys in
// the presenter view move the viewer. On close, the time per slide can be copied as Markdown.
// The free try is checked on every open (any deck, any session) and used when the panel opens. Escape at the deck
// dialog, a deck that is still loading or has no slides use none. The free Present mode is not changed.
const path = require('path');
const crypto = require('crypto');
const P = require('./presenter');

const OOXML_EXT = /\.(pptx|pptm|ppsx|potx|ppt|pps|pot)$/i;
const VIEWER_TIMEOUT_MS = 30000;
const PICTURE_TIMEOUT_MS = 20000;
const PICTURE_WIDTH = 1280;

/** Local "2026-11-15 14:05". */
function localStamp(d) {
  const p = (n) => String(n).padStart(2, '0');
  return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) + ' ' + p(d.getHours()) + ':' + p(d.getMinutes());
}

function createPresenterTool({ vscode, provider, pro, viewType, now }) {
  const clockNow = now || Date.now;
  const sessions = new Set();
  let seq = 0;
  const pending = new Map(); // picture request id -> resolve
  const say = (m, ...b) => vscode.window.showInformationMessage(m, ...b);
  const nameOf = (u) => path.posix.basename(u.path);
  const sameUri = (a, b) => !!a && !!b && a.toString() === b.toString();
  const column = (k) => (vscode.ViewColumn ? vscode.ViewColumn[k] : k === 'Beside' ? -2 : 1);

  async function viewerFor(uri) {
    const find = () => [...(provider.entries || [])].find((e) => sameUri(e.uri, uri) && e.ready && e.deck);
    let e = find();
    if (e) return e;
    if (![...(provider.entries || [])].some((x) => sameUri(x.uri, uri))) await vscode.commands.executeCommand('vscode.openWith', uri, viewType, { preview: false });
    const t0 = Date.now();
    while (!(e = find()) && Date.now() - t0 < VIEWER_TIMEOUT_MS) await new Promise((r) => setTimeout(r, 100));
    return e || null;
  }

  const slideOf = (s, n) => (s.entry.deck && s.entry.deck.slides[n - 1]) || null;
  const titleOf = (s, n) => { const d = slideOf(s, n); return d ? d.title || d.fallbackTitle || 'Slide ' + n : 'Slide ' + n; };
  const totalOf = (s) => (s.entry.deck ? s.entry.deck.slides.length : 0);

  // One slide picture from the viewer's webview (the drawing code of the free PNG copy), cached per deck load.
  function picture(s, n) {
    if (s.entry.deck !== s.deckRef) { s.deckRef = s.entry.deck; s.pics.clear(); }
    if (s.pics.has(n)) return s.pics.get(n);
    const drawn = s.entry.rendered && s.entry.rendered.slides >= n;
    const p = !drawn ? Promise.resolve(null) : new Promise((resolve) => {
      const id = ++seq;
      const timer = setTimeout(() => { pending.delete(id); resolve(null); }, PICTURE_TIMEOUT_MS);
      pending.set(id, { entry: s.entry, done: (data) => { clearTimeout(timer); pending.delete(id); resolve(data ? 'data:image/jpeg;base64,' + Buffer.from(data).toString('base64') : null); } });
      s.entry.panel.webview.postMessage({ type: 'slidePicture', id, slide: n, width: PICTURE_WIDTH });
    });
    s.pics.set(n, p);
    return p;
  }

  function post(s, keepPics) {
    if (s.closed) return;
    const n = s.clock.slide;
    const total = totalOf(s);
    const d = slideOf(s, n);
    const next = n < total ? n + 1 : 0;
    s.panel.webview.postMessage({ type: 'state', slide: n, total, title: titleOf(s, n), nextSlide: next, nextTitle: next ? titleOf(s, next) : '', notes: (d && d.notes) || '', aspect: s.entry.deck.widthPx > 0 && s.entry.deck.heightPx > 0 ? s.entry.deck.widthPx / s.entry.deck.heightPx : 16 / 9, elapsed: s.clock.elapsed(), paused: s.clock.paused, presenting: !!s.presenting, keepPics: !!keepPics });
    if (keepPics) return;
    for (const k of next ? [n, next] : [n]) {
      picture(s, k).then((src) => { if (!s.closed && (k === s.clock.slide || k === s.clock.slide + 1)) s.panel.webview.postMessage({ type: 'picture', slide: k, src, text: titleOf(s, k) }); });
    }
  }

  function summary(s) {
    const rows = s.clock.rows();
    return { rows, total: rows.reduce((t, r) => t + r.ms, 0), markdown: P.summaryMarkdown(rows, { deck: nameOf(s.entry.uri), date: localStamp(new Date(clockNow())), titles: (n) => titleOf(s, n) }) };
  }

  async function onPanelMessage(s, m) {
    if (!m || typeof m !== 'object' || s.closed) return;
    if (m.type === 'ready') post(s);
    else if (m.type === 'go') {
      const total = totalOf(s);
      const want = Number.isInteger(m.slide) ? m.slide : Number.isInteger(m.delta) ? s.clock.slide + Math.max(-1, Math.min(1, m.delta)) : 0;
      if (want >= 1 && want <= total && want !== s.clock.slide) {
        s.entry.panel.webview.postMessage({ type: 'goto', slide: want });
        follow(s, want); // the viewer confirms with slideChanged; follow() ignores the repeat
      }
    } else if (m.type === 'pause') { s.clock.pause(); post(s, true); }
    else if (m.type === 'resume') { s.clock.resume(); post(s, true); }
    else if (m.type === 'reset') { s.clock.reset(); post(s, true); }
    else if (m.type === 'present') s.entry.panel.webview.postMessage({ type: 'presenter', present: !s.presenting });
    else if (m.type === 'copy') {
      await vscode.env.clipboard.writeText(summary(s).markdown);
      vscode.window.setStatusBarMessage('$(clock) Time per slide copied as Markdown', 3000);
    } else if (m.type === 'ownWindow') {
      try { s.panel.reveal(undefined, false); await vscode.commands.executeCommand('workbench.action.moveEditorToNewWindow'); } catch (e) { say('Drag the Presenter View tab out of the window to give it its own window.'); }
    }
  }

  function follow(s, n) {
    if (s.clock.go(n)) post(s);
  }

  async function onClosed(s) {
    if (s.closed) return;
    s.closed = true;
    s.clock.pause();
    sessions.delete(s);
    if (s.sub && s.sub.dispose) s.sub.dispose();
    if (s.presenting && s.startedPresent) s.entry.panel.webview.postMessage({ type: 'presenter', present: false });
    const sm = summary(s);
    s.result = sm;
    if (!sm.rows.length) return sm;
    const pick = await say('Presenter View: ' + P.formatTime(sm.total) + ' on ' + sm.rows.length + ' slide' + (sm.rows.length === 1 ? '' : 's') + ' of ' + nameOf(s.entry.uri) + '.', 'Copy as Markdown', 'Open as Markdown');
    if (pick === 'Copy as Markdown') { await vscode.env.clipboard.writeText(sm.markdown); vscode.window.setStatusBarMessage('$(clock) Time per slide copied as Markdown', 3000); }
    else if (pick === 'Open as Markdown') await vscode.window.showTextDocument(await vscode.workspace.openTextDocument({ language: 'markdown', content: sm.markdown }));
    return sm;
  }

  /** arg: the right-clicked Uri, or { uri }. Returns the session when the panel opened, else undefined. */
  async function open(arg) {
    const opt = arg && arg.path && arg.scheme ? { uri: arg } : (arg && typeof arg === 'object' && !Array.isArray(arg) ? arg : {});
    if (!(await pro.check('presenter'))) return;
    let entry = null;
    let uri = opt.uri;
    if (!uri) {
      entry = provider.active || [...(provider.entries || [])].find((x) => x.panel && x.panel.visible) || null;
      if (!entry) {
        const picked = await vscode.window.showOpenDialog({ title: 'Deck to present', canSelectFiles: true, canSelectFolders: false, canSelectMany: false, filters: { PowerPoint: ['pptx', 'pptm', 'ppsx', 'potx', 'ppt', 'pps', 'pot'] }, openLabel: 'Present' });
        if (!picked || !picked[0]) return;
        uri = picked[0];
      }
    }
    if (!entry) {
      if (!OOXML_EXT.test(nameOf(uri))) { say(nameOf(uri) + ' is not a PowerPoint deck.'); return; }
      entry = await viewerFor(uri);
      if (!entry) { say('The viewer for ' + nameOf(uri) + ' did not finish loading, so the Presenter View did not open.'); return; }
    }
    if (!entry.deck) { say(entry.loadError ? 'Could not open ' + nameOf(entry.uri) + ': ' + entry.loadError : 'The deck is still loading. Try again in a moment.'); return; }
    if (!entry.deck.slides.length) { say(nameOf(entry.uri) + ' has no slides to present.'); return; }
    for (const old of [...sessions]) if (old.entry === entry) old.panel.dispose(); // one presenter view per deck: the old one closes (its summary shows)
    const panel = vscode.window.createWebviewPanel('pptxViewer.presenter', 'Presenter View: ' + nameOf(entry.uri), { viewColumn: column('Beside'), preserveFocus: false }, { enableScripts: true, retainContextWhenHidden: true, localResourceRoots: [] });
    const nonce = crypto.randomBytes(16).toString('hex');
    panel.webview.html = P.presenterHtml({ nonce, title: 'Presenter View: ' + nameOf(entry.uri) });
    const s = { entry, panel, clock: new P.SlideClock(Math.max(1, Math.min(entry.slide || 1, entry.deck.slides.length)), clockNow), pics: new Map(), deckRef: entry.deck, presenting: !!entry.presenting, closed: false };
    s.sub = panel.webview.onDidReceiveMessage((m) => onPanelMessage(s, m));
    panel.onDidDispose(() => { onClosed(s); });
    sessions.add(s);
    await pro.commit('presenter');
    return s;
  }

  // From the provider.
  function onSlide(entry, n) { for (const s of sessions) if (s.entry === entry) follow(s, n); }
  function onPresent(entry, on) {
    entry.presenting = on;
    for (const s of sessions) if (s.entry === entry) { if (on && !s.presenting) s.startedPresent = true; s.presenting = on; post(s, true); }
  }
  function onMessage(entry, m) {
    if (m.type !== 'slidePicture') return;
    const p = pending.get(m.id);
    if (p && p.entry === entry) p.done(m.error ? null : m.data);
  }
  function onPanelClosed(entry) {
    for (const p of [...pending.values()]) if (p.entry === entry) p.done(null);
    for (const s of [...sessions]) if (s.entry === entry) s.panel.dispose();
  }

  return { open, onSlide, onPresent, onMessage, onPanelClosed, summary, _sessions: sessions };
}

module.exports = { createPresenterTool, PICTURE_WIDTH, localStamp };
