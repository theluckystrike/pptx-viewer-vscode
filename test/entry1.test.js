'use strict';
// ROLLTOP5 0.5.3 (ENTRY1): the Pro tools in the Explorer right-click menu, the buy row at the end of every Pro
// quick pick, the "PPTX Viewer Pro" palette category, and the free-try counting of the Explorer exports
// (a try only after the output is written; Escape or cancel uses none). No network.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const os = require('os');
const Module = require('module');
const { parseWebviewMessage } = require('../src/protocol');
const { BUY_ROW_LABEL, BUY_ROW_ID, isBuyRow, TRIAL_USES } = require('../src/pro');
const { explorerUris } = require('../src/exportTools');

const FIX = path.join(__dirname, 'fixtures');
const JPG = fs.readFileSync(path.join(FIX, 'slide.jpg'));
const PNG = fs.readFileSync(path.join(FIX, 'slide.png'));
const pkg = require('../package.json');
const explorer = pkg.contributes.menus['explorer/context'];
const palette = pkg.contributes.menus.commandPalette;
const cmd = (id) => pkg.contributes.commands.find((c) => c.command === id);
const PRO_TOOLS = ['pptxViewer.exportMenu', 'pptxViewer.exportSlidesPng', 'pptxViewer.exportPdf', 'pptxViewer.exportHandouts', 'pptxViewer.presenterView', 'pptxViewer.decksToMarkdown', 'pptxViewer.compressDeck', 'pptxViewer.compareDecks', 'pptxViewer.deckCheck', 'pptxViewer.readAloud', 'pptxViewer.deckToMarkdownPictures']; // PPTXPRO 0.5.7: three new Pro commands; PROVAL2 0.5.10: exportHandouts, presenterView

// The resourceExtname regex of a when clause, as a JS RegExp.
function extRegex(when) {
  const m = /resourceExtname =~ \/(.+?)\/(i?)/.exec(when);
  assert.ok(m, 'no resourceExtname regex in: ' + when);
  return new RegExp(m[1], m[2]);
}
const groupOrder = (g) => { const [name, n] = String(g).split('@'); return { name, n: Number(n || 0) }; };

// ---------- package.json: the Explorer menu ----------
test('ENTRY1 menu: the free "Open with PPTX Slide Viewer" stays first, then the 5 Pro entries in this order', () => {
  // REACH1: the deck entries run as "Zovo Pro: <tool>" (pptxViewer.zovoPro.*) in the same places.
  assert.deepEqual(explorer.map((m) => m.command), ['pptxViewer.openWith', 'pptxViewer.zovoPro.images', 'pptxViewer.zovoPro.pdf', 'pptxViewer.zovoPro.handouts', 'pptxViewer.zovoPro.presenter', 'pptxViewer.decksToMarkdown', 'pptxViewer.zovoPro.compress', 'pptxViewer.zovoPro.compare', 'pptxViewer.zovoPro.check', 'pptxViewer.zovoPro.readAloud', 'pptxViewer.zovoPro.markdownBatch']); // PROVAL2 0.5.10: Notes Pages and Handouts after the PDF; PPTXPRO 0.5.7: Deck Check, Read Aloud and Deck to Markdown with Pictures entries last
  assert.equal(explorer[0].group, 'navigation@99');
  // navigation is the first group of the Explorer menu; the Pro entries sit in 7_modification, ordered 88..91.
  assert.deepEqual(explorer.slice(1).map((m) => m.group), ['7_modification@88', '7_modification@89', '7_modification@89.5', '7_modification@89.7', '7_modification@90', '7_modification@91', '7_modification@92', '7_modification@93', '7_modification@94', '7_modification@95']); // PPTXPRO 0.5.7: 93 to 95
  const orders = explorer.slice(1).map((m) => groupOrder(m.group).n);
  assert.deepEqual(orders, [...orders].sort((a, b) => a - b));
});

test('ENTRY1 menu: exact titles, each ending in "(Pro, 1 free try)"', () => {
  assert.equal(cmd('pptxViewer.exportSlidesPng').title, 'Export Slides as PNG (Pro, 1 free try)');
  assert.equal(cmd('pptxViewer.exportPdf').title, 'Export Deck as PDF (Pro, 1 free try)');
  assert.equal(cmd('pptxViewer.decksToMarkdown').title, 'Convert Decks to Markdown (Pro, 1 free try)...');
  assert.equal(cmd('pptxViewer.compressDeck').title, 'Compress Deck (Pro, 1 free try)');
  for (const m of explorer.slice(1)) assert.match(cmd(m.command).title, /\(Pro, 1 free try\)(\.\.\.)?$|^Zovo Pro: /, m.command); // REACH2
  assert.doesNotMatch(cmd('pptxViewer.openWith').title, /Pro/);
});

test('ENTRY1 menu: PNG and PDF show on the decks the viewer draws, Markdown on folders, all hideable, no license needed', () => {
  for (const id of ['pptxViewer.zovoPro.images', 'pptxViewer.zovoPro.pdf', 'pptxViewer.zovoPro.compress']) {
    const m = explorer.find((x) => x.command === id);
    const re = extRegex(m.when);
    for (const ext of ['.pptx', '.PPTX', '.pptm', '.ppsx', '.potx']) assert.ok(re.test(ext), id + ' ' + ext);
    // Old PowerPoint 97-2003 files are shown as text only: no slide pictures to export.
    for (const ext of ['.ppt', '.pps', '.pot', '.docx', '.pptx.bak', '.xpptx']) assert.ok(!re.test(ext), id + ' ' + ext);
    assert.match(m.when, /!isWeb/);
    assert.doesNotMatch(m.when, /explorerResourceIsFolder/);
  }
  const md = explorer.find((x) => x.command === 'pptxViewer.decksToMarkdown');
  assert.match(md.when, /^explorerResourceIsFolder && /);
  for (const m of explorer.slice(1)) {
    assert.match(m.when, /config\.pptxViewer\.showProFeatures/, m.command);
    assert.doesNotMatch(m.when, /isPro|license|zovoPro/i, m.command); // the when clause, not the command id
  }
  assert.equal(pkg.contributes.configuration.properties['pptxViewer.showProFeatures'].default, true);
  // The free entry keeps every deck type, old .ppt included.
  const open = extRegex(explorer[0].when);
  for (const ext of ['.pptx', '.ppsx', '.potx', '.pptm', '.ppt', '.pps', '.pot']) assert.ok(open.test(ext), ext);
});

test('ENTRY1 palette: every Pro tool is in category "PPTX Viewer Pro", findable without an open deck; Zovo Pro stays', () => {
  for (const id of PRO_TOOLS) {
    assert.equal(cmd(id).category, 'PPTX Viewer Pro', id);
    assert.match(cmd(id).title, /\(Pro, 1 free try( each)?\)/, id); // REACH2: no bare (Pro) title left
    assert.equal(palette.find((m) => m.command === id).when, 'config.pptxViewer.showProFeatures', id);
  }
  assert.deepEqual(pkg.contributes.commands.filter((c) => c.category === 'Zovo Pro').map((c) => c.command),
    ['pptxViewer.getPro', 'pptxViewer.payWithPayPal', 'pptxViewer.unlockWithSponsors', 'pptxViewer.enterLicenseKey', 'pptxViewer.removeLicense', 'pptxViewer.payByCard', 'pptxViewer.enterKey']); // CYCLE3: + enterKey (proinfo)
  // Free commands keep the "PPTX" category and their editor-only palette rules.
  for (const c of pkg.contributes.commands) if (!PRO_TOOLS.includes(c.command) && c.category !== 'Zovo Pro' && !c.command.startsWith('pptxViewer.zovoPro.')) assert.equal(c.category, 'PPTX', c.command); // REACH1 entries: titled "Zovo Pro: <tool>", hidden from the palette
  assert.equal(palette.find((m) => m.command === 'pptxViewer.copySlidePng').when, 'activeCustomEditorId == pptxViewer.preview');
  // The toolbar Export button is still only on the deck tab.
  assert.match(pkg.contributes.menus['editor/title'].find((m) => m.command === 'pptxViewer.exportMenu').when, /activeCustomEditorId == pptxViewer\.preview/);
});

test('ENTRY1 explorerUris: the selection list wins, else the right-clicked uri, else nothing; duplicates dropped', () => {
  const u = (p) => ({ scheme: 'file', path: p, toString() { return 'file://' + p; } });
  const a = u('/w/a.pptx'); const b = u('/w/b.pptx');
  assert.deepEqual(explorerUris(a, [a, b, u('/w/a.pptx')]).map(String), ['file:///w/a.pptx', 'file:///w/b.pptx']);
  assert.deepEqual(explorerUris(a, undefined).map(String), ['file:///w/a.pptx']);
  assert.deepEqual(explorerUris(a, []).map(String), ['file:///w/a.pptx']);
  assert.deepEqual(explorerUris(undefined, undefined), []);
  assert.deepEqual(explorerUris({ preset: 'x' }, 'no'), []);
});

// ---------- host flows with a fake vscode ----------
function harness(o = {}) {
  const log = { info: [], warn: [], modal: [], picks: [], saves: [], opens: [], written: new Map(), commands: [], getPro: [] };
  const answers = { pick: o.pick || [], save: o.save || [], open: o.open || [], warn: [] };
  class Uri {
    constructor(scheme, p) { this.scheme = scheme; this.path = p; this.fsPath = p; }
    static file(p) { return new Uri('file', p); }
    static joinPath(u, ...parts) { return new Uri(u.scheme, path.posix.join(u.path, ...parts)); }
    with(c) { return new Uri(c.scheme ?? this.scheme, c.path ?? this.path); }
    toString() { return this.scheme + '://' + this.path; }
  }
  const state = new Map();
  const entries = new Set();
  const provider = { active: null, entries };
  let tools;
  // A viewer panel whose webview answers an export with fixture pictures, like media/viewer.js.
  const makeEntry = (uri, slides) => {
    const entry = { uri, ready: true, deck: { widthPx: 1280, heightPx: 720, slides: new Array(slides).fill({}) }, rendered: { slides }, waitRender: true,
      panel: { visible: true, webview: { postMessage: (m) => {
        if (m.type === 'exportSlides') setImmediate(async () => {
          for (let n = 1; n <= slides; n++) {
            tools.onMessage(entry, parseWebviewMessage({ type: 'exportSlide', id: m.id, slide: n, data: new Uint8Array(m.format === 'jpeg' ? JPG : PNG) }));
            await new Promise((r) => setImmediate(r));
          }
          tools.onMessage(entry, parseWebviewMessage({ type: 'exportDone', id: m.id, failed: [], cancelled: !!o.cancelExport }));
        });
        return Promise.resolve(true);
      } } } };
    return entry;
  };
  const vscode = {
    Uri,
    ProgressLocation: { Notification: 15 },
    window: {
      showInformationMessage: async (msg, ...rest) => { if (rest[0] && rest[0].modal) log.modal.push(msg); else log.info.push(msg); return undefined; },
      showWarningMessage: async (msg, ...rest) => { log.warn.push(msg); return rest[0] && rest[0].modal ? answers.warn.shift() : undefined; },
      showQuickPick: async (items, b) => { log.picks.push({ items, b }); const want = answers.pick.shift(); return want == null ? undefined : items.find((i) => i.id === want); },
      showSaveDialog: async (b) => { log.saves.push(b); const v = answers.save.shift(); return v === 'default' ? b.defaultUri : v; },
      showOpenDialog: async (b) => { log.opens.push(b); return answers.open.shift(); },
      setStatusBarMessage: () => ({ dispose() {} }),
      withProgress: async (_o, fn) => fn({ report() {} }, { isCancellationRequested: false, onCancellationRequested: () => ({ dispose() {} }) }),
      createOutputChannel: () => ({ clear() {}, append() {}, show() {} }),
    },
    workspace: {
      getConfiguration: () => ({ get: (k, d) => d }),
      fs: {
        stat: async (u) => { if (log.written.has(u.path)) return { size: log.written.get(u.path).length }; const st = fs.statSync(u.path); return { size: st.size }; },
        readFile: async (u) => fs.readFileSync(u.path),
        writeFile: async (u, b) => { log.written.set(u.path, Buffer.from(b)); },
        readDirectory: async (u) => fs.readdirSync(u.path, { withFileTypes: true }).map((d) => [d.name, d.isDirectory() ? 2 : 1]),
      },
      openTextDocument: async (u) => ({ uri: u }),
    },
    commands: { executeCommand: async (...a) => {
      log.commands.push(a);
      // "Open with PPTX Slide Viewer": the viewer opens, loads and draws the deck.
      if (a[0] === 'vscode.openWith' && !o.viewerNeverOpens) setTimeout(() => entries.add(makeEntry(a[1], o.slides || 3)), 30);
    } },
    env: { openExternal: async () => true },
  };
  const context = { globalState: { get: (k) => state.get(k), update: async (k, v) => { state.set(k, v); } }, subscriptions: [] };
  const lic = { pro: !!o.pro, calls: { requirePro: [] }, isPro() { return this.pro; }, refresh: () => Promise.resolve(), ready: Promise.resolve(), onDidChange: () => ({ dispose() {} }),
    requirePro: async (f, d) => { lic.calls.requirePro.push({ f, d }); return false; }, getPro: async (...a) => { log.getPro.push(a); return false; } };
  const { createPro } = require('../src/pro');
  const { createExportTools } = require('../src/exportTools');
  const { createCompressTool } = require('../src/compressTool');
  const pro = createPro({ vscode, context, license: lic });
  const compress = createCompressTool({ vscode, provider, pro, viewType: 'pptxViewer.preview' });
  tools = createExportTools({ vscode, provider, pro, readDeck: READ_DECK, compress: compress.compressDeck, viewType: 'pptxViewer.preview' });
  return { vscode, log, answers, Uri, provider, pro, lic, tools, compress, makeEntry, entries };
}

const vscodeStub = { workspace: {}, window: {}, commands: {}, Uri: {}, env: {} };
let READ_DECK;
{
  const orig = Module._load;
  Module._load = function (req, ...rest) { return req === 'vscode' ? vscodeStub : orig.call(this, req, ...rest); };
  READ_DECK = require('../src/extension').readDeck;
  Module._load = orig;
}

const deck = (t, name = 'Q3 review.pptx') => t.Uri.file('/w/decks/' + name);

// ---------- the buy row ----------
test('buy row: last row of the Export (Pro) pick; it calls getPro (surface menu) once, uses no try, writes nothing', async () => {
  const t = harness({ pick: [BUY_ROW_ID] });
  await t.tools.menu();
  const items = t.log.picks[0].items;
  assert.deepEqual(items.map((i) => i.id), ['png', 'pdf', 'handouts', 'md', 'mdpics', 'compress', BUY_ROW_ID]); // PROVAL2 0.5.10: + handouts; PPTXPRO 0.5.7: + mdpics (one deck with pictures)
  assert.equal(items[items.length - 1].label, 'Get Zovo Pro now, USD 19 once (card, no account)');
  assert.equal(BUY_ROW_LABEL, 'Get Zovo Pro now, USD 19 once (card, no account)');
  assert.deepEqual(t.log.getPro, [[{ surface: 'menu' }]]);
  assert.equal(t.log.written.size, 0);
  assert.equal(t.log.opens.length + t.log.saves.length + t.log.info.length + t.log.modal.length, 0);
  for (const f of ['images', 'pdf', 'markdownBatch', 'compress']) assert.equal(t.pro.left(f), TRIAL_USES, f);
});

test('buy row: hidden for a Pro user in every Pro pick', async () => {
  const t = harness({ pro: true });
  await t.tools.menu();
  assert.deepEqual(t.log.picks[0].items.map((i) => i.id), ['png', 'pdf', 'handouts', 'md', 'mdpics', 'compress']); // PPTXPRO 0.5.7: + mdpics; PROVAL2 0.5.10: + handouts
  assert.ok(t.log.picks[0].items.every((i) => !isBuyRow(i)));
});

test('buy row: last row of the Markdown pick and of the Compress Deck size pick, and it runs getPro there too', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'entry1-md-'));
  try {
    fs.copyFileSync(path.join(FIX, 'quarterly-review.pptx'), path.join(dir, 'a.pptx'));
    const t = harness({ pick: [BUY_ROW_ID, BUY_ROW_ID] });
    await t.tools.markdownBatch(t.Uri.file(dir));
    const md = t.log.picks[0].items;
    assert.deepEqual(md.map((i) => i.id), ['each', 'one', BUY_ROW_ID]);
    await t.compress.compressDeck(t.Uri.file(path.join(dir, 'a.pptx')));
    const sizes = t.log.picks[1].items;
    assert.equal(sizes[sizes.length - 1].label, BUY_ROW_LABEL);
    assert.equal(sizes.filter(isBuyRow).length, 1);
    assert.equal(t.log.getPro.length, 2);
    assert.equal(t.log.written.size, 0);
    assert.equal(t.pro.left('markdownBatch') + t.pro.left('compress'), 2 * TRIAL_USES);
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});

test('buy row: Escape in the pick calls nothing', async () => {
  const t = harness({ pick: [undefined] });
  await t.tools.menu();
  assert.equal(t.log.getPro.length, 0);
});

// ---------- Explorer exports and the free tries ----------
test('Explorer PNG: a deck that is not open opens in the viewer, the PNGs are written, then one try is used', async () => {
  const t = harness({ slides: 3 });
  t.answers.open.push([t.Uri.file('/w/out')]);
  const u = deck(t);
  const out = await t.tools.exportPngs(u, [u]);
  assert.deepEqual(t.log.commands[0].slice(0, 3), ['vscode.openWith', u, 'pptxViewer.preview']);
  assert.deepEqual(out.map((x) => x.path), ['/w/out/Q3 review-slide-01.png', '/w/out/Q3 review-slide-02.png', '/w/out/Q3 review-slide-03.png']);
  assert.equal(t.log.written.size, 3);
  assert.equal(t.pro.left('images'), TRIAL_USES - 1);
  assert.equal(t.log.opens.length, 1, 'only the folder is asked, not the deck');
});

test('Explorer PNG: Escape in the folder dialog writes nothing and uses no try', async () => {
  const t = harness();
  t.answers.open.push(undefined);
  const u = deck(t);
  assert.equal(await t.tools.exportPngs(u, [u]), undefined);
  assert.equal(t.log.written.size, 0);
  assert.equal(t.pro.left('images'), TRIAL_USES);
});

test('Explorer PDF: a deck already open is used as is (no second viewer); Escape = no try, Save = one try', async () => {
  const t = harness();
  const u = deck(t);
  t.entries.add(t.makeEntry(u, 2));
  t.answers.save.push(undefined);
  assert.equal(await t.tools.exportPdf(u, [u]), undefined);
  assert.equal(t.pro.left('pdf'), TRIAL_USES);
  t.answers.save.push('default');
  const out = await t.tools.exportPdf(u, [u]);
  assert.equal(out.path, '/w/decks/Q3 review.pdf');
  assert.match(t.log.written.get(out.path).toString('latin1'), /\/Count 2 /);
  assert.equal(t.pro.left('pdf'), TRIAL_USES - 1);
  assert.equal(t.log.commands.filter((c) => c[0] === 'vscode.openWith').length, 0);
});

test('Explorer: a cancelled export writes no file and uses no try', async () => {
  const t = harness({ cancelExport: true });
  const u = deck(t);
  t.answers.save.push('default');
  await t.tools.exportPdf(u, [u]);
  assert.equal(t.log.written.size, 0);
  assert.equal(t.pro.left('pdf'), TRIAL_USES);
});

test('Explorer: 2 selected decks are exported one after the other, one try each; Escape stops the rest', async () => {
  const t = harness();
  const a = deck(t, 'a.pptx'); const b = deck(t, 'b.ppsx');
  t.answers.save.push('default', 'default');
  await t.tools.exportPdf(a, [a, b, t.Uri.file('/w/decks/notes.txt')]);
  // TRIES1: 1 free try, so the first deck uses it and the second stops at the Pro panel (no file, no dialog).
  assert.deepEqual([...t.log.written.keys()].sort(), ['/w/decks/a.pdf']);
  assert.equal(t.pro.left('pdf'), 0);
  assert.equal(t.lic.calls.requirePro.length, 1);
  const t2 = harness();
  t2.answers.save.push(undefined, 'default');
  await t2.tools.exportPdf(a, [a, b]);
  assert.equal(t2.log.saves.length, 1, 'no dialog for the second deck after Escape');
  assert.equal(t2.pro.left('pdf'), TRIAL_USES);
});

test('Explorer: an old .ppt says why (text only), opens nothing, uses no try', async () => {
  const t = harness();
  const u = deck(t, 'old.ppt');
  await t.tools.exportPngs(u, [u]);
  assert.match(t.log.info[0], /shown as text only/);
  assert.equal(t.log.commands.length, 0);
  assert.equal(t.pro.left('images'), TRIAL_USES);
});

test('Explorer: with no tries left the Pro window shows first, and the deck is not opened', async () => {
  const t = harness();
  const u = deck(t);
  for (let i = 0; i < TRIAL_USES; i++) { t.answers.save.push('default'); await t.tools.exportPdf(u, [u]); }
  assert.equal(t.pro.left('pdf'), 0);
  const opened = t.log.commands.length;
  const saves = t.log.saves.length;
  await t.tools.exportPdf(t.Uri.file('/w/decks/other.pptx'), []);
  assert.equal(t.lic.calls.requirePro.length, 1);
  assert.equal(t.log.commands.length, opened);
  assert.equal(t.log.saves.length, saves);
});

test('Explorer: a deck the viewer cannot read says so, writes nothing, uses no try', async () => {
  const t = harness();
  const u = deck(t, 'broken.pptx');
  const e = t.makeEntry(u, 0);
  e.rendered = null; e.deck = null; e.loadError = 'This file is empty (0 bytes).';
  t.entries.add(e);
  await t.tools.exportPngs(u, [u]);
  assert.match(t.log.info[0], /Could not open broken\.pptx: This file is empty/);
  assert.equal(t.log.opens.length, 0);
  assert.equal(t.pro.left('images'), TRIAL_USES);
});

test('Palette with no deck open: asks for a deck, then exports it (try after output); Escape = no try', async () => {
  const t = harness();
  t.answers.open.push(undefined);
  await t.tools.exportPdf();
  assert.equal(t.log.opens[0].title, 'Deck to export');
  assert.equal(t.pro.left('pdf'), TRIAL_USES);
  t.answers.open.push([deck(t)]);
  t.answers.save.push('default');
  const out = await t.tools.exportPdf();
  assert.equal(out.path, '/w/decks/Q3 review.pdf');
  assert.equal(t.pro.left('pdf'), TRIAL_USES - 1);
});

test('Explorer folder: Convert Decks to Markdown uses the right-clicked folder and does not ask for one', async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'entry1-md2-'));
  try {
    fs.copyFileSync(path.join(FIX, 'quarterly-review.pptx'), path.join(dir, 'a.pptx'));
    const t = harness({ pick: ['each'] });
    await t.tools.markdownBatch(t.Uri.file(dir));
    assert.equal(t.log.opens.length, 0);
    assert.ok(t.log.written.has(path.join(dir, 'a.md')));
    assert.equal(t.pro.left('markdownBatch'), TRIAL_USES - 1);
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});

// ---------- activation: the Explorer arguments reach the tools ----------
test('activate: the Explorer export commands pass (uri, selected uris) to the tools; nothing shows at start', async () => {
  const handlers = {};
  const info = [];
  const vscode = {
    Uri: { file: (p) => ({ scheme: 'file', path: p, fsPath: p }), joinPath: (u, ...p) => ({ scheme: 'file', path: path.posix.join(u.path, ...p) }), parse: (s) => ({ toString: () => s }) },
    ProgressLocation: { Notification: 15 },
    window: { showInformationMessage: async (m) => { info.push(m); }, showWarningMessage: async (m) => { info.push(m); }, registerCustomEditorProvider: () => ({ dispose() {} }), registerUriHandler: () => ({ dispose() {} }), setStatusBarMessage: () => ({ dispose() {} }), createStatusBarItem: () => ({ show() {}, hide() {}, dispose() {} }) },
    workspace: { getConfiguration: () => ({ get: (k, d) => d }), onDidChangeConfiguration: () => ({ dispose() {} }) },
    commands: { registerCommand: (id, fn) => { handlers[id] = fn; return { dispose() {} }; }, executeCommand: async () => {} },
    env: { openExternal: async () => true, appName: 'Visual Studio Code', uriScheme: 'vscode', machineId: 'x' },
    authentication: { getSession: async () => undefined, onDidChangeSessions: () => ({ dispose() {} }) },
    extensions: { getExtension: () => ({ packageJSON: { version: pkg.version } }) },
    version: '1.142.0',
  };
  const store = new Map();
  const ctx = { globalState: { get: (k) => store.get(k), update: async (k, v) => { store.set(k, v); }, setKeysForSync() {} }, workspaceState: { get: () => undefined, update: async () => {} }, subscriptions: [],
    secrets: { get: async () => undefined, store: async () => {}, delete: async () => {}, onDidChange: () => ({ dispose() {} }) }, extensionUri: vscode.Uri.file('/ext'), extension: { packageJSON: pkg } };
  const realFetch = globalThis.fetch;
  globalThis.fetch = async () => { throw new Error('no network in tests'); };
  const orig = Module._load;
  Module._load = function (req, ...rest) { return req === 'vscode' ? vscode : orig.call(this, req, ...rest); };
  try {
    for (const k of Object.keys(require.cache)) if (/[\\/]src[\\/]/.test(k)) delete require.cache[k];
    const api = require('../src/extension').activate(ctx);
    await api.pro.ready;
    const seen = [];
    api.provider.tools.exportPngs = (...a) => { seen.push(['png', ...a]); };
    api.provider.tools.exportPdf = (...a) => { seen.push(['pdf', ...a]); };
    const u = vscode.Uri.file('/w/a.pptx');
    await handlers['pptxViewer.exportSlidesPng'](u, [u]);
    await handlers['pptxViewer.exportPdf'](u, [u]);
    assert.deepEqual(seen, [['png', u, [u]], ['pdf', u, [u]]]);
    for (const m of explorer) assert.equal(typeof handlers[m.command], 'function', m.command);
    assert.equal(info.length, 0);
  } finally {
    Module._load = orig;
    globalThis.fetch = realFetch;
  }
});
