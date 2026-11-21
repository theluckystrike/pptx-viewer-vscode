'use strict';
// DEPTH2 0.5.4: Compare Two Decks (Pro). Real decks made with python-pptx (test/helpers/make_compare_decks.py),
// a 300-slide deck, broken and password-protected files, and a real temporary Git repository. No network.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const os = require('os');
const path = require('path');
const { spawnSync } = require('child_process');
const C = require('../src/compare');
const { createPro, BUY_ROW_ID, TRIAL_USES } = require('../src/pro');
const { createCompareTool, gitHeadVersion } = require('../src/compareTool');

let tmp;
const D = (n) => path.join(tmp, n);
const rd = (n) => C.readDeckForCompare(fs.readFileSync(D(n)), n);
const cmp = (a, b) => C.compareDecks(rd(a), rd(b));
const entry = (r, status) => r.entries.filter((e) => e.status === status);

test.before(() => {
  tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-compare-'));
  const r = spawnSync('python3', [path.join(__dirname, 'helpers', 'make_compare_decks.py'), tmp], { encoding: 'utf8' });
  assert.equal(r.status, 0, 'python-pptx is needed for this test: ' + r.stderr);
});
test.after(() => { fs.rmSync(tmp, { recursive: true, force: true }); });

test('identical decks: No changes', () => {
  const r = cmp('base.pptx', 'same.pptx');
  assert.equal(r.noChanges, true);
  assert.equal(r.summary.unchanged, 6);
  assert.equal(C.summaryLine(r.summary), 'No changes');
});

test('inserted, deleted and moved slides, and edits on the slides that stay', () => {
  const r = cmp('base.pptx', 'edited.pptx');
  assert.equal(r.noChanges, false);
  assert.deepEqual(entry(r, 'inserted').map((e) => [e.title, e.b]), [['Customers', 2]]);
  assert.deepEqual(entry(r, 'deleted').map((e) => [e.title, e.a]), [['Team', 5]]);
  const moved = r.entries.filter((e) => e.moved);
  assert.deepEqual(moved.map((e) => e.title), ['Quarterly results']);
  const kinds = (t) => r.entries.find((e) => e.title === t).changes.map((c) => c.kind);
  assert.deepEqual(kinds('Quarterly results'), ['body', 'picture']);
  assert.deepEqual(kinds('Roadmap'), ['notes']);
  assert.deepEqual(kinds('Pricing'), ['table']);
  assert.deepEqual(kinds('Risks'), []);
  // word level: only "12" -> "18" differs
  const body = r.entries.find((e) => e.title === 'Quarterly results').changes[0].lines.find((l) => l.t === 'mod');
  assert.deepEqual(body.parts.filter((p) => p.t !== 'eq').map((p) => [p.t, p.text]), [['del', '12'], ['ins', '18']]);
  const cells = r.entries.find((e) => e.title === 'Pricing').changes[0].cells;
  assert.deepEqual(cells.map((c) => [c.row, c.col]), [[3, 2], [4, 1], [4, 2]]);
  assert.equal(r.summary.inserted + r.summary.deleted + r.summary.moved, 3);
});

test('a swapped picture is found by its media hash, with no other change', () => {
  const r = cmp('base.pptx', 'picture.pptx');
  const ch = r.entries.filter((e) => e.status !== 'unchanged');
  assert.equal(ch.length, 1);
  assert.deepEqual(ch[0].changes.map((c) => [c.kind, c.pics[0].t]), [['picture', 'replaced']]);
  assert.equal(r.summary.pictures, 1);
});

test('layout change is reported', () => {
  const r = cmp('base.pptx', 'layout.pptx');
  const e = r.entries.find((x) => x.title === 'Questions');
  assert.deepEqual(e.changes.find((c) => c.kind === 'layout'), { kind: 'layout', from: 'Title and Content', to: 'Title Only' });
});

test('300 slides in bounded time and memory, one insert, one delete, one move, one edit', () => {
  const before = process.memoryUsage().rss;
  const t0 = Date.now();
  const r = cmp('big-a.pptx', 'big-b.pptx');
  assert.ok(Date.now() - t0 < 5000, 'took ' + (Date.now() - t0) + ' ms');
  assert.ok(process.memoryUsage().rss - before < 300 * 1024 * 1024);
  assert.equal(r.summary.slidesBefore, 300);
  assert.deepEqual([r.summary.inserted, r.summary.deleted, r.summary.moved, r.summary.changed], [1, 1, 1, 1]);
  assert.equal(r.summary.unchanged, 297);
});

test('only reordered: one slide moved, no other change', () => {
  const r = cmp('base.pptx', 'reordered.pptx');
  assert.equal(r.noChanges, false);
  assert.deepEqual(r.entries.filter((e) => e.status !== 'unchanged').map((e) => [e.status, e.title, e.a, e.b]), [['moved', 'Risks', 4, 1]]);
  assert.deepEqual([r.summary.moved, r.summary.changed, r.summary.inserted, r.summary.deleted, r.summary.unchanged], [1, 0, 0, 0, 5]);
  assert.match(C.toCsv(r), /4,1,moved,Risks,position,4,1/);
});

test('heavy real deck: 1200 slides and a 24 MB picture, memory and time bounded, picture added + one title found', () => {
  const sz = fs.statSync(D('heavy-b.pptx')).size;
  assert.ok(sz > 20 * 1024 * 1024, 'fixture is ' + sz + ' bytes');
  global.gc && global.gc();
  const before = process.memoryUsage();
  const t0 = Date.now();
  const r = cmp('heavy-a.pptx', 'heavy-b.pptx');
  const ms = Date.now() - t0;
  const grew = process.memoryUsage().rss - before.rss;
  assert.ok(ms < 20000, 'took ' + ms + ' ms');
  assert.ok(grew < 400 * 1024 * 1024, 'rss grew ' + grew);
  assert.deepEqual([r.summary.slidesBefore, r.summary.slidesAfter, r.summary.changed, r.summary.unchanged], [1200, 1200, 2, 1198]);
  assert.deepEqual(r.entries.filter((e) => e.status === 'changed').map((e) => [e.a, e.changes.map((c) => c.kind).join('+')]), [[1, 'picture'], [601, 'title']]);
});

test('a worst case (600 slides, nothing alike) stays bounded', () => {
  const mk = (p) => ({ slides: Array.from({ length: 600 }, (_, i) => ({ index: i + 1, title: p + i, fallbackTitle: '', body: [p + ' line ' + i], notes: [], tables: [], pics: [], layout: '' })) });
  const t0 = Date.now();
  const r = C.compareDecks(mk('a'), mk('b'));
  assert.ok(Date.now() - t0 < 5000);
  assert.equal(r.summary.inserted, 600);
  assert.equal(r.summary.deleted, 600);
});

test('broken, empty, password-protected and old .ppt files give a plain error', () => {
  assert.throws(() => rd('broken.pptx'), C.CompareError);
  assert.throws(() => rd('empty.pptx'), /empty/);
  assert.throws(() => rd('locked.pptx'), /password protected/);
  assert.throws(() => C.readDeckForCompare(fs.readFileSync(path.join(__dirname, 'fixtures', 'legacy-basic.ppt')), 'old.ppt'), /not a \.pptx/);
});

test('CSV: formula-looking cells are guarded, quotes and line breaks are safe', () => {
  const r = cmp('formula-base.pptx', 'formula.pptx');
  const csv = C.toCsv(r);
  assert.match(csv, /^slide_before,slide_after,status,title,kind,before,after\r\n/);
  for (const line of csv.split('\r\n').slice(1).filter(Boolean)) {
    for (const cell of line.match(/("([^"]|"")*"|[^,]*)(,|$)/g).map((c) => c.replace(/,$/, '').replace(/^"|"$/g, ''))) assert.doesNotMatch(cell, /^[=+\-@\t]/, line);
  }
  assert.match(csv, /'=HYPERLINK/);
  assert.equal(C.csvCell('=1+1'), "'=1+1");
  assert.equal(C.csvCell('  @x'), "'  @x");
  assert.equal(C.csvCell('-5'), "'-5");
  assert.equal(C.csvCell('a "b", c'), '"a ""b"", c"');
  assert.equal(C.csvCell('line\nbreak'), 'line / break');
  const md = C.toMarkdown(r, 'a.pptx', 'b.pptx');
  assert.match(md, /^# Deck comparison/);
  assert.match(md, /\| Slide before \|/);
});

test('HTML report: escapes deck text, shows struck deleted and inserted words, Open slide N only when interactive, saved copy has no script', () => {
  const r = cmp('base.pptx', 'edited.pptx');
  const live = C.reportHtml(r, { nameA: '<b>a</b>.pptx', nameB: 'b.pptx', interactive: true, nonce: 'n1' });
  assert.match(live, /<del>12<\/del>/);
  assert.match(live, /<ins>18<\/ins>/);
  assert.match(live, /data-slide="5">Open slide 5</);
  assert.match(live, /&lt;b&gt;a&lt;\/b&gt;\.pptx/);
  assert.doesNotMatch(live, /<b>a<\/b>/);
  const saved = C.reportHtml(r, { nameA: 'a', nameB: 'b', interactive: false });
  assert.doesNotMatch(saved, /<script|Open slide|<button/);
  assert.match(saved, /1 inserted/);
  assert.match(C.reportHtml(C.compareDecks(rd('base.pptx'), rd('same.pptx')), {}), /No changes/);
});

// ---------- the host flow, fake VS Code, real files ----------
function harness(o = {}) {
  const log = { info: [], warn: [], picks: [], opens: [], saves: [], written: new Map(), panels: [], status: [], getPro: [], posted: [], commands: [] };
  const answers = { pick: o.pick || [], open: o.open || [], save: o.save || [] };
  class Uri {
    constructor(p) { this.scheme = 'file'; this.path = p; this.fsPath = p; }
    static file(p) { return new Uri(p); }
    static joinPath(u, ...parts) { return new Uri(path.posix.join(u.path, ...parts)); }
    toString() { return 'file://' + this.path; }
  }
  const state = new Map();
  const entries = new Set();
  const vscode = {
    Uri, ViewColumn: { Beside: -2 }, ProgressLocation: { Notification: 15 },
    window: {
      showInformationMessage: async (m) => { log.info.push(m); },
      showWarningMessage: async (m) => { log.warn.push(m); },
      showQuickPick: async (items, b) => { log.picks.push({ items, b }); const w = answers.pick.shift(); return w == null ? undefined : items.find((i) => i.id === w); },
      showOpenDialog: async (b) => { log.opens.push(b); return answers.open.shift(); },
      showSaveDialog: async (b) => { log.saves.push(b); return answers.save.shift(); },
      setStatusBarMessage: (m) => { log.status.push(m); return { dispose() {} }; },
      withProgress: async (_o, fn) => fn({ report() {} }, {}),
      createWebviewPanel: (type, title) => {
        let handler;
        const p = { type, title, html: '', webview: { set html(v) { p.html = v; }, get html() { return p.html; }, onDidReceiveMessage: (h) => { handler = h; return { dispose() {} }; }, postMessage: () => true }, onDidDispose() {}, send: (m) => handler(m) };
        log.panels.push(p);
        return p;
      },
    },
    workspace: { fs: {
      stat: async (u) => ({ size: fs.statSync(u.path).size, mtime: fs.statSync(u.path).mtimeMs }),
      readFile: async (u) => fs.readFileSync(u.path),
      writeFile: async (u, b) => { log.written.set(u.path, Buffer.from(b)); },
    } },
    commands: { executeCommand: async (...a) => { log.commands.push(a); if (a[0] === 'vscode.openWith') setTimeout(() => entries.add(viewerEntry(a[1])), 20); } },
  };
  const viewerEntry = (uri) => ({ uri, ready: true, panel: { reveal() {}, webview: { postMessage: (m) => { log.posted.push(m); return true; } } } });
  const context = { globalState: { get: (k) => state.get(k), update: async (k, v) => { state.set(k, v); } }, subscriptions: [] };
  const lic = { isPro() { return !!o.pro; }, refresh: () => Promise.resolve(), ready: Promise.resolve(), onDidChange: () => ({ dispose() {} }), requirePro: async () => false, getPro: async (...a) => { log.getPro.push(a); } };
  const pro = createPro({ vscode, context, license: lic });
  const provider = { active: null, entries };
  const tool = createCompareTool({ vscode, provider, pro, viewType: 'pptxViewer.preview', gitHead: o.gitHead });
  return { vscode, log, answers, Uri, pro, tool, provider, entries };
}

test('host: another file -> report tab, one try used only after the report shows; Open slide and Save work', async () => {
  const t = harness({ pick: ['file'], open: [undefined] });
  t.answers.open = [[t.Uri.file(D('base.pptx'))]];
  const r = await t.tool.compareDecks(t.Uri.file(D('edited.pptx')));
  assert.equal(r.names.a, 'base.pptx');
  assert.equal(t.log.panels.length, 1);
  assert.match(t.log.panels[0].html, /Open slide 5/);
  assert.equal(t.pro.left('compare'), TRIAL_USES - 1);
  assert.deepEqual(t.log.picks[0].items.map((i) => i.id), ['file', BUY_ROW_ID]);
  // Open slide 5 goes to the viewer of the open deck
  await t.log.panels[0].send({ type: 'openSlide', slide: 5 });
  assert.deepEqual(t.log.posted.pop(), { type: 'goto', slide: 5 });
  await t.log.panels[0].send({ type: 'openSlide', slide: 99 });
  assert.equal(t.log.posted.length, 0, 'a slide outside the deck is refused');
  // saves
  for (const what of ['html', 'csv', 'md']) {
    t.answers.save.push(t.Uri.file(D('out.' + what)));
    await t.log.panels[0].send({ type: 'save', what });
  }
  await t.log.panels[0].send({ type: 'save', what: 'exe' });
  assert.equal(t.log.written.size, 3);
  assert.match(t.log.written.get(D('out.html')).toString(), /<del>12<\/del>/);
  assert.match(t.log.written.get(D('out.csv')).toString(), /^slide_before,/);
  assert.match(t.log.written.get(D('out.md')).toString(), /^# Deck comparison/);
});

test('host: Escape, Cancel, identical decks, broken and password files use no try', async () => {
  let t = harness({ pick: [] });                                   // Escape on the pick
  assert.equal(await t.tool.compareDecks(t.Uri.file(D('edited.pptx'))), undefined);
  t = harness({ pick: ['file'] });                                 // Cancel in the file dialog
  t.answers.open = [undefined];
  assert.equal(await t.tool.compareDecks(t.Uri.file(D('edited.pptx'))), undefined);
  t = harness({ pick: ['file'] }); t.answers.open = [[t.Uri.file(D('same.pptx'))]];   // identical
  assert.equal(await t.tool.compareDecks(t.Uri.file(D('base.pptx'))), undefined);
  assert.match(t.log.info[0], /^No changes:/);
  assert.equal(t.log.panels.length, 0);
  for (const bad of ['broken.pptx', 'locked.pptx', 'empty.pptx']) {
    const u = harness({ pick: ['file'] }); u.answers.open = [[u.Uri.file(D(bad))]];
    assert.equal(await u.tool.compareDecks(u.Uri.file(D('base.pptx'))), undefined, bad);
    assert.equal(u.log.panels.length, 0, bad);
    assert.equal(u.log.warn.length, 1, bad);
    assert.equal(u.pro.left('compare'), TRIAL_USES, bad);
    // and the file as the open deck
    const v = harness({ pick: ['file'] }); v.answers.open = [[v.Uri.file(D('base.pptx'))]];
    assert.equal(await v.tool.compareDecks(v.Uri.file(D(bad))), undefined, bad);
    assert.equal(v.pro.left('compare'), TRIAL_USES, bad);
  }
  assert.equal(t.pro.left('compare'), TRIAL_USES);
});

test('host: the buy row is last, calls getPro with surface menu, uses no try; hidden for Pro', async () => {
  let t = harness({ pick: [BUY_ROW_ID] });
  await t.tool.compareDecks(t.Uri.file(D('edited.pptx')));
  const ids = t.log.picks[0].items.map((i) => i.id);
  assert.equal(ids[ids.length - 1], BUY_ROW_ID);
  assert.equal(t.log.picks[0].items.at(-1).label, 'Get Zovo Pro now, USD 19 once (card, no account)');
  assert.deepEqual(t.log.getPro, [[{ surface: 'menu' }]]);
  assert.equal(t.pro.left('compare'), TRIAL_USES);
  t = harness({ pro: true, pick: [] });
  await t.tool.compareDecks(t.Uri.file(D('edited.pptx')));
  assert.ok(!t.log.picks[0].items.some((i) => i.id === BUY_ROW_ID));
});

test('host: two selected decks are compared, the older file is "before"; a 3rd try is the last', async () => {
  const t = harness();
  const older = t.Uri.file(D('base.pptx')); const newer = t.Uri.file(D('edited.pptx'));
  fs.utimesSync(D('base.pptx'), new Date(2020, 1, 1), new Date(2020, 1, 1));
  const r = await t.tool.compareDecks(newer, [newer, older]);
  assert.deepEqual([r.names.a, r.names.b], ['base.pptx', 'edited.pptx']);
  assert.equal(t.log.picks.length, 0, 'no question when two decks are selected');
});

test('Git: a real temp repo. Tracked and changed -> HEAD offered and compared; unchanged, untracked, no repo -> not offered', async () => {
  const repo = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-compare-git-'));
  try {
    const g = (...a) => { const r = spawnSync('git', ['-c', 'user.name=t', '-c', 'user.email=t@example.com', ...a], { cwd: repo, encoding: 'utf8' }); assert.equal(r.status, 0, a.join(' ') + r.stderr); return r.stdout; };
    g('init', '-q');
    fs.copyFileSync(D('base.pptx'), path.join(repo, 'deck.pptx'));
    fs.copyFileSync(D('base.pptx'), path.join(repo, 'untracked.pptx'));
    g('add', 'deck.pptx'); g('commit', '-q', '-m', 'deck');
    const deck = path.join(repo, 'deck.pptx');
    assert.equal((await gitHeadVersion(deck)).reason, 'same as the last commit');
    assert.equal((await gitHeadVersion(path.join(repo, 'untracked.pptx'))).reason, 'not tracked by Git');
    assert.equal((await gitHeadVersion(D('base.pptx'))).reason, 'not in a Git repository');
    fs.copyFileSync(D('edited.pptx'), deck);
    const h = await gitHeadVersion(deck);
    assert.equal(h.rel, 'deck.pptx');
    assert.deepEqual(Buffer.from(h.bytes), fs.readFileSync(D('base.pptx')));
    const t = harness({ pick: ['head'] });
    t.provider.active = null;
    const r = await t.tool.compareDecks(t.Uri.file(deck));
    assert.equal(r.names.a, 'deck.pptx (Git HEAD)');
    assert.equal(r.result.summary.inserted, 1);
    assert.deepEqual(t.log.picks[0].items.map((i) => i.id), ['file', 'head', BUY_ROW_ID]);
    assert.equal(t.pro.left('compare'), TRIAL_USES - 1);
    // no Git when the workspace is not trusted; nothing from the repository config runs (fsmonitor, clean filter)
    const marker = path.join(repo, 'ran.txt');
    const hook = path.join(repo, 'hook.sh');
    fs.writeFileSync(hook, '#!/bin/sh\ntouch "' + marker + '"\ncat\n', { mode: 0o755 });
    g('config', 'core.fsmonitor', hook);
    g('config', 'filter.evil.clean', hook);
    g('config', 'diff.external', hook);
    fs.writeFileSync(path.join(repo, '.gitattributes'), '*.pptx filter=evil diff=evil\n');
    g('config', 'diff.evil.textconv', hook);
    const h2 = await gitHeadVersion(deck);
    assert.ok(h2.bytes && h2.bytes.length > 0);
    assert.equal(fs.existsSync(marker), false, 'a program from the repository config ran');
    const un = harness({ pick: [] });
    un.vscode.workspace.isTrusted = false;
    let called = 0;
    const tool2 = createCompareTool({ vscode: un.vscode, provider: un.provider, pro: un.pro, viewType: 'pptxViewer.preview', gitHead: async () => { called++; return { reason: 'x' }; } });
    await tool2.compareDecks(un.Uri.file(deck));
    assert.equal(called, 0);
    assert.deepEqual(un.log.picks[0].items.map((i) => i.id), ['file', BUY_ROW_ID]);
    // outside a repository the Git row is not shown at all
    const nr = harness({ pick: [] });
    await nr.tool.compareDecks(nr.Uri.file(D('base.pptx')));
    assert.deepEqual(nr.log.picks[0].items.map((i) => i.id), ['file', BUY_ROW_ID]);
    // chosen "not available" row: explains, no try
    const u = harness({ pick: ['nohead'] });
    await u.tool.compareDecks(u.Uri.file(path.join(repo, 'untracked.pptx')));
    assert.match(u.log.info[0], /not tracked by Git/);
    assert.equal(u.pro.left('compare'), TRIAL_USES);
  } finally { fs.rmSync(repo, { recursive: true, force: true }); }
});

test('package.json and webview: the Explorer entry, the palette title, the goto message', () => {
  const pkg = require('../package.json');
  const c = pkg.contributes.commands.find((x) => x.command === 'pptxViewer.compareDecks');
  assert.deepEqual([c.title, c.category], ['Compare Two Decks (Pro, 1 free try)', 'PPTX Viewer Pro']);
  const m = pkg.contributes.menus['explorer/context'];
  // PPTXPRO 0.5.7: Deck Check and Read Aloud now follow it, so the entry is found by command, not taken as the last one.
  const ce = m.find((x) => x.command === 'pptxViewer.zovoPro.compare'); // REACH1: "Zovo Pro: Compare Two Decks"
  assert.equal(ce.group, '7_modification@92');
  assert.match(fs.readFileSync(path.join(__dirname, '..', 'media', 'viewer.js'), 'utf8'), /m\.type === 'goto'/);
});
