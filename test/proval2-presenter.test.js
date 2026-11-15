'use strict';
// PROVAL2 0.5.10 (15 Nov 2026): "Presenter View" (Zovo Pro, id presenter, 1 free try). The per-slide clock, the Markdown
// summary, the panel page, and the host flow with the shared tries counter: opening the panel uses the try; the next
// open on deck B (or deck A again, or in a new session) opens the Pro panel after the click. The free Present mode
// stays as it is. No network.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const P = require('../src/presenter');
const { createPresenterTool } = require('../src/presenterTool');
const { parseWebviewMessage } = require('../src/protocol');
const { FEATURES, TRIAL_KEY, PRO_TOOLS } = require('../src/pro');
const { TOOLS } = require('../src/reach1Tools');
const { parseDeck } = require('../src/pptx');

const FIX = path.join(__dirname, 'fixtures');
const JPG = fs.readFileSync(path.join(FIX, 'slide.jpg'));
const DECK = parseDeck(fs.readFileSync(path.join(FIX, 'speaker-notes.pptx')));
const pkg = require('../package.json');

test('PROVAL2 presenter: formatTime', () => {
  assert.equal(P.formatTime(0), '0:00');
  assert.equal(P.formatTime(42999), '0:42');
  assert.equal(P.formatTime(12 * 60000 + 5000), '12:05');
  assert.equal(P.formatTime(3600000 + 2 * 60000 + 9000), '1:02:09');
  assert.equal(P.formatTime(-5), '0:00');
  assert.equal(P.formatTime('x'), '0:00');
});

test('PROVAL2 presenter: the slide clock books time per slide, pauses, resumes and resets', () => {
  let t = 1000;
  const c = new P.SlideClock(1, () => t);
  t += 30000; assert.equal(c.go(2), true);
  t += 10000; assert.equal(c.go(2), false, 'same slide: nothing');
  assert.equal(c.go(0), false); assert.equal(c.go(1.5), false);
  t += 5000; c.pause();
  t += 60000; assert.equal(c.elapsed(), 45000, 'paused time not counted');
  c.resume(); t += 15000; c.go(1);
  t += 2000;
  assert.deepEqual(c.rows(), [{ slide: 1, ms: 32000, visits: 2 }, { slide: 2, ms: 30000, visits: 1 }]);
  assert.equal(c.elapsed(), 62000);
  c.reset(); t += 500;
  assert.deepEqual(c.rows(), [], 'under a second is not listed');
  assert.equal(c.elapsed(), 500);
});

test('PROVAL2 presenter: the summary is a Markdown table with titles, share and total', () => {
  const md = P.summaryMarkdown([{ slide: 1, ms: 60000, visits: 1 }, { slide: 3, ms: 180000, visits: 2 }], { deck: 'talk.pptx', date: '2026-11-15 10:00', titles: (n) => (n === 1 ? 'Intro | why' : 'Numbers') });
  assert.equal(md, [
    '## Time per slide: talk.pptx', '',
    '2026-11-15 10:00, total 4:00 over 2 slides.', '',
    '| Slide | Title | Time | Share |', '| ---: | --- | ---: | ---: |',
    '| 1 | Intro \\| why | 1:00 | 25% |',
    '| 3 | Numbers | 3:00 (2 visits) | 75% |',
    '|  | **Total** | **4:00** |  |', ''].join('\n'));
});

test('PROVAL2 presenter: the panel page has a strict CSP, no remote resource, and every control', () => {
  const html = P.presenterHtml({ nonce: 'abc123', title: 'Presenter View: <x>' });
  assert.match(html, /default-src 'none'; img-src data:; style-src 'nonce-abc123'; script-src 'nonce-abc123'/);
  assert.doesNotMatch(html, /https?:\/\//);
  assert.match(html, /Presenter View: &lt;x&gt;/);
  for (const id of ['prev', 'next', 'count', 'timer', 'pause', 'reset', 'clock', 'present', 'window', 'copy', 'curPic', 'nextPic', 'notes']) assert.match(html, new RegExp('id="' + id + '"'), id);
});

test('PROVAL2 protocol: slidePicture takes a JPEG or an error', () => {
  assert.equal(parseWebviewMessage({ type: 'slidePicture', id: 1, slide: 2, data: new Uint8Array(JPG) }).data.length, JPG.length);
  assert.equal(parseWebviewMessage({ type: 'slidePicture', id: 1, slide: 2, data: new Uint8Array([1, 2, 3, 4, 5]) }).error, 'no picture came back');
  assert.equal(parseWebviewMessage({ type: 'slidePicture', id: 1, slide: 2, error: 'nope' }).error, 'nope');
  assert.equal(parseWebviewMessage({ type: 'slidePicture', id: 0, slide: 2 }), null);
  assert.equal(parseWebviewMessage({ type: 'slidePicture', id: 1, slide: 0 }), null);
});

// ---------- host flow ----------
function harness(o = {}) {
  const log = { info: [], panels: [], clipboard: [], status: [], opens: [], commands: [], docs: [] };
  let t = 1000000;
  const store = o.store || new Map();
  const entries = new Set();
  const provider = { active: null, entries };
  const answers = { info: o.info || [], open: o.open || [] };
  class Uri {
    constructor(p) { this.scheme = 'file'; this.path = p; }
    static file(p) { return new Uri(p); }
    toString() { return 'file://' + this.path; }
  }
  let tool;
  const makeEntry = (name, deck) => {
    const viewer = [];
    const entry = { uri: Uri.file('/w/' + name), ready: true, deck, slide: 1, rendered: { slides: deck ? deck.slides.length : 0 }, viewer,
      panel: { visible: true, webview: { postMessage: (m) => {
        viewer.push(m);
        if (m.type === 'slidePicture') setImmediate(() => tool.onMessage(entry, parseWebviewMessage({ type: 'slidePicture', id: m.id, slide: m.slide, data: new Uint8Array(JPG) })));
        if (m.type === 'goto') setImmediate(() => tool.onSlide(entry, m.slide)); // the viewer confirms with slideChanged
        return Promise.resolve(true);
      } } } };
    entries.add(entry);
    provider.active = entry;
    return entry;
  };
  const vscode = {
    ViewColumn: { One: 1, Beside: -2 },
    window: {
      showInformationMessage: async (msg, ...b) => { log.info.push({ msg, b }); return answers.info.shift(); },
      showOpenDialog: async (b) => { log.opens.push(b); return answers.open.shift(); },
      setStatusBarMessage: (m) => { log.status.push(m); return { dispose() {} }; },
      showTextDocument: async (d) => { log.docs.push(d); },
      createWebviewPanel: (type, title, col, opts) => {
        const p = { type, title, col, opts, posted: [], handlers: [], dispose() { if (this.gone) return; this.gone = true; for (const f of this.disposeFns) f(); }, disposeFns: [], reveal() {},
          webview: { html: '', postMessage(m) { p.posted.push(m); return Promise.resolve(true); }, onDidReceiveMessage(f) { p.handlers.push(f); return { dispose() {} }; } },
          onDidDispose(f) { p.disposeFns.push(f); } };
        log.panels.push(p);
        return p;
      },
    },
    workspace: { openTextDocument: async (d) => d },
    env: { clipboard: { writeText: async (s) => { log.clipboard.push(s); } } },
    commands: { executeCommand: async (...a) => { log.commands.push(a); } },
  };
  const context = { globalState: { get: (k) => store.get(k), update: async (k, v) => { store.set(k, v); } }, subscriptions: [] };
  const lic = { pro: !!o.pro, asked: [], isPro() { return this.pro; }, refresh: () => Promise.resolve(), ready: Promise.resolve(), onDidChange: () => ({ dispose() {} }),
    requirePro: async (f, d) => { lic.asked.push({ f, d }); return false; }, getPro: async () => false };
  const { createPro } = require('../src/pro');
  const pro = createPro({ vscode, context, license: lic });
  tool = createPresenterTool({ vscode, provider, pro, viewType: 'pptxViewer.preview', now: () => t });
  const tick = (ms) => { t += ms; };
  const send = async (panel, m) => { for (const f of panel.handlers) await f(m); await new Promise((r) => setImmediate(r)); await new Promise((r) => setImmediate(r)); };
  return { vscode, log, store, lic, pro, tool, makeEntry, tick, send, Uri };
}
const states = (p) => p.posted.filter((m) => m.type === 'state');

test('PROVAL2 presenter host: run 1 opens the panel beside the deck, uses the try, follows and moves the viewer, sums up on close', async () => {
  const h = harness({ info: ['Copy as Markdown'] });
  const a = h.makeEntry('deck-a.pptx', DECK);
  a.slide = 2;
  const s = await h.tool.open();
  assert.ok(s, 'opened');
  assert.equal(h.log.panels.length, 1);
  const p = h.log.panels[0];
  assert.equal(p.type, 'pptxViewer.presenter');
  assert.equal(p.title, 'Presenter View: deck-a.pptx');
  assert.equal(p.col.viewColumn, -2, 'beside the deck');
  assert.match(p.webview.html, /Copy times as Markdown/);
  assert.deepEqual(h.store.get(TRIAL_KEY), { presenter: 1 }, 'opening it uses the try');
  assert.equal(h.log.status.at(-1), 'PPTX Viewer: you used the free try of presenter view on this computer.');
  await h.send(p, { type: 'ready' });
  let st = states(p).at(-1);
  assert.deepEqual([st.slide, st.total, st.title, st.nextSlide, st.nextTitle], [2, 5, 'Market numbers', 3, 'Café partners'], 'starts on the slide the viewer shows');
  assert.match(st.notes, /^Pause here and ask the room/);
  // the current and next slide pictures come from the viewer
  assert.deepEqual(a.viewer.filter((m) => m.type === 'slidePicture').map((m) => [m.slide, m.width]), [[2, 1280], [3, 1280]]);
  const pics = p.posted.filter((m) => m.type === 'picture');
  assert.deepEqual(pics.map((m) => m.slide).sort(), [2, 3]);
  assert.ok(pics.every((m) => m.src.startsWith('data:image/jpeg;base64,')));
  // Next in the presenter moves the viewer (and its Present mode)
  h.tick(30000);
  await h.send(p, { type: 'go', delta: 1 });
  assert.deepEqual(a.viewer.filter((m) => m.type === 'goto').map((m) => m.slide), [3]);
  assert.equal(states(p).at(-1).slide, 3);
  // a slide change in the viewer (arrow keys in Present) moves the presenter
  h.tick(20000);
  h.tool.onSlide(a, 5);
  st = states(p).at(-1);
  assert.deepEqual([st.slide, st.nextSlide, st.notes], [5, 0, ''], 'last slide: no next, no notes');
  // out of range and bad messages do nothing
  const before = a.viewer.length;
  await h.send(p, { type: 'go', delta: 1 });
  await h.send(p, { type: 'go', slide: 99 });
  await h.send(p, null);
  assert.equal(a.viewer.filter((m) => m.type === 'goto').length, 1);
  assert.ok(a.viewer.length >= before);
  // Present on the deck tab: the viewer's free Present mode is started by message, and reported back
  await h.send(p, { type: 'present' });
  assert.deepEqual(a.viewer.filter((m) => m.type === 'presenter'), [{ type: 'presenter', present: true }]);
  h.tool.onPresent(a, true);
  assert.equal(states(p).at(-1).presenting, true);
  // timer: pause, then copy the times
  h.tick(10000);
  await h.send(p, { type: 'pause' });
  assert.equal(states(p).at(-1).paused, true);
  h.tick(99000);
  await h.send(p, { type: 'copy' });
  assert.match(h.log.clipboard.at(-1), /\| 2 \| Market numbers \| 0:30 \| 50% \|/);
  assert.match(h.log.clipboard.at(-1), /\| 3 \| Café partners \| 0:20 \|/);
  assert.match(h.log.clipboard.at(-1), /\*\*Total\*\* \| \*\*1:00\*\*/);
  // close: the summary with Copy as Markdown; Present that the presenter started ends
  p.dispose();
  await new Promise((r) => setImmediate(r));
  assert.match(h.log.info.at(-1).msg, /^Presenter View: 1:00 on 3 slides of deck-a\.pptx\.$/);
  assert.deepEqual(h.log.info.at(-1).b, ['Copy as Markdown', 'Open as Markdown']);
  await new Promise((r) => setImmediate(r));
  assert.match(h.log.clipboard.at(-1), /^## Time per slide: deck-a\.pptx/);
  assert.deepEqual(a.viewer.filter((m) => m.type === 'presenter').at(-1), { type: 'presenter', present: false });
  assert.equal(h.tool._sessions.size, 0);
});

test('PROVAL2 presenter host VER16: used on deck A, then deck B (and deck A again, and a new session) opens the Pro panel', async () => {
  const h = harness();
  h.makeEntry('A.pptx', DECK);
  assert.ok(await h.tool.open());
  h.makeEntry('B.pptx', DECK);
  assert.equal(await h.tool.open(), undefined);
  assert.equal(h.lic.asked.length, 1);
  assert.equal(h.lic.asked[0].f, 'Presenter view');
  assert.equal(h.lic.asked[0].d.toolId, 'presenter');
  assert.equal(h.lic.asked[0].d.triesUsed, 1);
  assert.equal(h.log.panels.length, 1, 'no second panel');
  assert.equal(await h.tool.open(h.Uri.file('/w/A.pptx')), undefined);
  assert.equal(h.lic.asked.length, 2);
  const h2 = harness({ store: h.store });
  h2.makeEntry('C.pptx', DECK);
  assert.equal(await h2.tool.open(), undefined);
  assert.equal(h2.lic.asked.length, 1);
  assert.equal(h2.log.panels.length, 0);
  assert.deepEqual(h.store.get(TRIAL_KEY), { presenter: 1 });
});

test('PROVAL2 presenter host: Escape at the deck dialog, a deck still loading or with no slides use no try', async () => {
  const h = harness({ open: [undefined] });
  assert.equal(await h.tool.open(), undefined, 'no deck open, Escape at the dialog');
  assert.equal(h.log.opens.length, 1);
  h.makeEntry('loading.pptx', null);
  assert.equal(await h.tool.open(), undefined);
  assert.match(h.log.info.at(-1).msg, /still loading/);
  h.makeEntry('empty.pptx', { widthPx: 960, heightPx: 540, slides: [] });
  assert.equal(await h.tool.open(), undefined);
  assert.match(h.log.info.at(-1).msg, /has no slides to present/);
  assert.equal(h.store.get(TRIAL_KEY), undefined);
  assert.equal(h.log.panels.length, 0);
  assert.equal(h.lic.asked.length, 0);
});

test('PROVAL2 presenter host: Pro on opens it every time with no count; old counts 1/2/3 open the Pro panel', async () => {
  const h = harness({ pro: true, store: new Map([[TRIAL_KEY, { presenter: 2 }]]) });
  h.makeEntry('A.pptx', DECK);
  for (let i = 0; i < 3; i++) assert.ok(await h.tool.open());
  assert.equal(h.log.panels.length, 3);
  assert.equal(h.tool._sessions.size, 1, 'one presenter view per deck: the old one closes');
  assert.equal(h.lic.asked.length, 0);
  assert.deepEqual(h.store.get(TRIAL_KEY), { presenter: 2 });
  for (const n of [1, 2, 3]) {
    const o = harness({ store: new Map([[TRIAL_KEY, { presenter: n }]]) });
    o.makeEntry('A.pptx', DECK);
    assert.equal(await o.tool.open(), undefined, 'old count ' + n);
    assert.equal(o.lic.asked.length, 1);
  }
});

test('PROVAL2 presenter host: closing the deck closes the presenter view; a short session shows no summary', async () => {
  const h = harness();
  const a = h.makeEntry('A.pptx', DECK);
  await h.tool.open();
  h.tool.onPanelClosed(a);
  await new Promise((r) => setImmediate(r));
  assert.ok(h.log.panels[0].gone);
  assert.equal(h.log.info.length, 0, 'under a second on a slide: nothing to sum up');
  assert.equal(h.tool._sessions.size, 0);
});

test('PROVAL2 presenter wiring: feature, palette, Explorer, row, Pro info tab, Export menu; free Present unchanged', () => {
  assert.equal(FEATURES.presenter.title, 'Presenter view');
  assert.ok(PRO_TOOLS.includes('Presenter view'));
  const cmd = (id) => pkg.contributes.commands.find((c) => c.command === id);
  assert.deepEqual(cmd('pptxViewer.presenterView'), { command: 'pptxViewer.presenterView', title: 'Present with Presenter View: Next Slide, Notes, Timer (Pro)...', category: 'PPTX Viewer Pro' });
  assert.equal(cmd('pptxViewer.zovoPro.presenter').title, 'Zovo Pro: Presenter View');
  const pal = pkg.contributes.menus.commandPalette;
  assert.equal(pal.find((m) => m.command === 'pptxViewer.presenterView').when, 'config.pptxViewer.showProFeatures');
  assert.equal(pal.find((m) => m.command === 'pptxViewer.zovoPro.presenter').when, 'false');
  assert.ok(pkg.contributes.menus['explorer/context'].some((m) => m.command === 'pptxViewer.zovoPro.presenter' && /showProFeatures/.test(m.when)));
  assert.deepEqual(TOOLS.find((x) => x.id === 'presenter'), { id: 'presenter', title: 'Presenter View', ctx: 'pptxViewer.presenterView', view: 'pptxViewer.presenterView' });
  assert.ok(require('../src/license/config').pro_info.tools.some((x) => x.id === 'presenter' && x.title === 'Presenter View'));
  // the free Present command and its keys stay as they were
  assert.equal(cmd('pptxViewer.present').category, 'PPTX');
  assert.equal(cmd('pptxViewer.present').title, 'Present Slides (Full Screen)');
  const viewer = fs.readFileSync(path.join(__dirname, '..', 'media', 'viewer.js'), 'utf8');
  assert.match(viewer, /\$\('presentBtn'\)\.addEventListener\('click', \(\) => setPresent\(true\)\)/);
  assert.match(viewer, /\['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter', 'n'\]\.includes\(e\.key\)\) \{ go\(state\.current \+ 1\); renderPresent\(\); \}/);
  assert.match(viewer, /m\.type === 'slidePicture'\) \{\s*slidePicture\(m\)/);
  const ext = fs.readFileSync(path.join(__dirname, '..', 'src', 'extension.js'), 'utf8');
  assert.match(ext, /registerCommand\('pptxViewer\.presenterView'/);
  assert.match(ext, /this\.presenter\.onSlide\(entry, m\.slide\)/);
});

test('PROVAL2 presenter: the Export (Pro) menu lists Presenter View and runs it', async () => {
  const { createExportTools } = require('../src/exportTools');
  const picks = [];
  let ran = 0;
  const vscode = { window: { showQuickPick: async (items) => { picks.push(items); return items.find((i) => i.id === 'presenter'); } } };
  const pro = { label: () => 'Pro, 1 free try', buyRowItem: () => [], isPro: () => false, isBuyRow: () => false };
  const tools = createExportTools({ vscode, provider: { entries: new Set() }, pro, readDeck: () => null, presenter: () => { ran++; } });
  await tools.menu();
  assert.equal(ran, 1);
  assert.equal(picks[0].find((i) => i.id === 'presenter').label, 'Presenter View: next slide, notes and timer');
});

test('PROVAL2 presenter: the summary date is local time', () => {
  const { localStamp } = require('../src/presenterTool');
  assert.equal(localStamp(new Date(2026, 10, 15, 9, 5)), '2026-11-15 09:05');
});
