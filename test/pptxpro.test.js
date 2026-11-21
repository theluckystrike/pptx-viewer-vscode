'use strict';
// PPTXPRO (wave18, 0.5.7): Deck Check and Read Aloud, the two new Zovo Pro tools (3 free tries each then; 1 since TRIES1).
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const os = require('os');
const path = require('path');
const D = require('../src/deckcheck');
const F = require('../src/fontscan');
const R = require('../src/readAloud');
const { createCheckTool } = require('../src/checkTool');
const { createReadAloudTool } = require('../src/readAloudTool');
const { createPro, TRIAL_USES, BUY_ROW_ID, FEATURES } = require('../src/pro');
const { parseWebviewMessage } = require('../src/protocol');
const { parseDeck } = require('../src/pptx');

const FIX = path.join(__dirname, 'fixtures');
const read = (n) => fs.readFileSync(path.join(FIX, n));

const { problemDeck } = require('./helpers/problem-deck');

const kinds = (r, sev) => r.findings.filter((f) => !sev || f.sev === sev).map((f) => f.kind);

test('Deck Check: finds each kind of problem in a deck that has them, with the right severity and slides', () => {
  const r = D.checkDeck(problemDeck(), { name: 'problem.pptx', installed: new Set(['calibri', 'arial']) });
  assert.equal(r.slides, 6);
  const fix = r.findings.filter((f) => f.sev === 'fix');
  const font = (n) => r.fonts.find((f) => f.name === n);
  assert.equal(font('Zovo Missing Sans').status, 'missing here');
  assert.deepEqual(font('Zovo Missing Sans').slides, [2]);
  assert.equal(font('Zovo Embedded Serif').status, 'embedded');
  assert.equal(font('Calibri').status, 'ok');
  assert.ok(fix.some((f) => f.kind === 'font' && /Zovo Missing Sans/.test(f.text)));
  assert.ok(!r.findings.some((f) => f.kind === 'font' && /Zovo Embedded Serif/.test(f.text)), 'an embedded font is not flagged');
  assert.ok(fix.some((f) => f.kind === 'comments' && /^2 reviewer comments/.test(f.text) && f.slides[0] === 2));
  assert.ok(fix.some((f) => f.kind === 'placeholder' && f.slide === 2 && /Lorem ipsum/.test(f.text) && /\[Insert \.\.\.\]/.test(f.text)));
  assert.ok(fix.some((f) => f.kind === 'link' && /\.\.\/secret\/plan\.xlsx/.test(f.text)));
  assert.ok(fix.some((f) => f.kind === 'linked' && f.slide === 5 && /file:\/\/\/C:\/pics\/logo\.png/.test(f.text)));
  const check = r.findings.filter((f) => f.sev === 'check');
  assert.ok(check.some((f) => f.kind === 'link' && /javascript:alert/.test(f.text)), 'an unusual link scheme is its own row');
  assert.ok(check.some((f) => f.kind === 'hidden' && f.slides.join() === '3'));
  assert.ok(check.some((f) => f.kind === 'placeholder' && /speaker notes/.test(f.text) && /TODO/.test(f.text)));
  assert.ok(check.some((f) => f.kind === 'offslide' && f.slide === 2 && /Logo Off Slide/.test(f.text)));
  assert.ok(check.some((f) => f.kind === 'alt' && /^1 picture without alt text/.test(f.text)), 'the decorative picture is not counted');
  assert.ok(check.some((f) => f.kind === 'picture' && /image1\.png \(2\.5 MB, slides? .*2/.test(f.text)));
  assert.ok(check.some((f) => f.kind === 'macros'));
  const info = r.findings.filter((f) => f.sev === 'info');
  assert.ok(info.some((f) => f.kind === 'offslide' && /Wide Banner/.test(f.text)));
  assert.ok(info.some((f) => f.kind === 'props' && /author "Jane Analyst"/.test(f.text)));
  assert.ok(info.some((f) => f.kind === 'link' && f.links[0].url === 'https://example.com/q3' && f.links[0].slides[0] === 2));
  // fix first, then check, then info
  const order = r.findings.map((f) => ({ fix: 0, check: 1, info: 2 })[f.sev]);
  assert.deepEqual(order, [...order].sort((a, b) => a - b));
  assert.equal(r.summary.fix, fix.length);
  assert.ok(!r.passed.some((p) => /comments/.test(p)));
});

test('Deck Check: a clean real deck passes the main checks; installed fonts unknown (remote) uses Office fonts only', () => {
  const r = D.checkDeck(read('quarterly-review.pptx'), { name: 'q.pptx', installed: null });
  assert.equal(r.summary.fix, 0);
  assert.equal(r.summary.check, 0);
  assert.ok(r.passed.includes('No reviewer comments.'));
  assert.ok(r.passed.includes('Every font is embedded or comes with Office.'));
  assert.ok(r.findings.some((f) => f.sev === 'info' && /Installed fonts were not checked/.test(f.text)));
  assert.equal(r.fonts.find((f) => f.name === 'Calibri').installed, null);
  assert.equal(r.size.shape, '16:9');
  assert.match(D.summaryLine(r), /^Nothing to fix/);
});

test('Deck Check: fonts come from the theme (+mn-lt / +mj-lt), the text, charts and the master; a theme font missing here is flagged', () => {
  assert.equal(D.resolveFont('+mn-lt', { mn: { lt: 'Calibri' }, mj: {} }), 'Calibri');
  assert.equal(D.resolveFont('+mj-ea', { mn: {}, mj: {} }), '');
  assert.deepEqual([...D.fontsInXml('<a:rPr><a:latin typeface="+mj-lt"/><a:ea typeface="MS Gothic"/><a:sym typeface="Wingdings"/></a:rPr><a:buFont typeface="Arial"/>', { mj: { lt: 'Aptos Display' }, mn: {} })], ['Aptos Display', 'MS Gothic', 'Wingdings', 'Arial']);
  const r = D.checkDeck(read('quarterly-review.pptx'), { name: 'q.pptx', installed: new Set(['arial']) });
  const cal = r.fonts.find((f) => f.name === 'Calibri');
  assert.equal(cal.status, 'missing here');
  assert.ok(cal.slides.length >= 5, 'the theme body font is used on every slide with text');
  assert.ok(r.findings.some((f) => f.sev === 'fix' && /Font "Calibri" is not installed on this computer/.test(f.text)));
});

test('Deck Check: broken, empty, encrypted, old .ppt and zip-bomb-like inputs stop with a clear message and nothing else', () => {
  assert.throws(() => D.checkDeck(Buffer.alloc(0), { name: 'e.pptx' }), (e) => e instanceof D.CheckError && /empty/.test(e.message));
  assert.throws(() => D.checkDeck(read('legacy-basic.ppt'), { name: 'old.ppt' }), (e) => e instanceof D.CheckError && /not a \.pptx deck/.test(e.message));
  const enc = Buffer.concat([Buffer.from([0xd0, 0xcf, 0x11, 0xe0]), Buffer.from('EncryptedPackage', 'utf16le')]);
  assert.throws(() => D.checkDeck(enc, { name: 'p.pptx' }), (e) => e instanceof D.CheckError && /password protected/.test(e.message));
  assert.throws(() => D.checkDeck(read('quarterly-review.pptx').subarray(0, 5000), { name: 't.pptx' }), D.CheckError);
  const r = D.checkDeck(read('hostile.pptx'), { name: 'h.pptx', installed: null });
  assert.ok(r.slides >= 1);
});

test('Deck Check report: escapes deck text, Open slide buttons and save buttons only when interactive; saved HTML has no script; CSV and Markdown', () => {
  const r = D.checkDeck(problemDeck(), { name: '<b>x</b>.pptx', installed: new Set(['calibri']) });
  const live = D.reportHtml(r, { interactive: true, nonce: 'n1', csp: "default-src 'none'" });
  assert.match(live, /data-slide="2">2</);
  assert.match(live, /data-url="https:\/\/example\.com\/q3"/);
  assert.match(live, /data-save="md"/);
  assert.match(live, /&lt;b&gt;x&lt;\/b&gt;\.pptx/);
  assert.doesNotMatch(live, /<b>x<\/b>|<script>x\(\)/);
  const saved = D.reportHtml(r, { interactive: false });
  assert.doesNotMatch(saved, /<script|<button/);
  assert.match(saved, /Fix before you send/);
  const csv = D.toCsv(r);
  assert.match(csv.split('\r\n')[0], /^severity,kind,slides,text$/);
  assert.match(csv, /Fix before you send,font,2,/);
  assert.ok(csv.split('\r\n').every((l) => !/^[=+\-@]/.test(l)));
  const md = D.toMarkdown(r);
  assert.match(md, /^# Deck Check for /);
  assert.match(md, /## Fonts/);
  assert.match(md, /\| Zovo Missing Sans \| slide 2 \| no \| no \| no \|/);
});

test('Deck Check: all fixture decks and 2000 slides finish fast', () => {
  for (const f of fs.readdirSync(FIX).filter((n) => /\.(pptx|ppsx|potx)$/.test(n))) {
    const t0 = Date.now();
    const r = D.checkDeck(read(f), { name: f, installed: null });
    assert.ok(Date.now() - t0 < 3000, f);
    assert.equal(r.slides, parseDeck(read(f)).slides.length, f);
  }
});

// ---------- installed fonts ----------
function sfnt(family) {
  const str = Buffer.from(family, 'utf16le').swap16();
  const name = Buffer.alloc(6 + 12 + str.length);
  name.writeUInt16BE(0, 0); name.writeUInt16BE(1, 2); name.writeUInt16BE(18, 4);
  name.writeUInt16BE(3, 6); name.writeUInt16BE(1, 8); name.writeUInt16BE(0x409, 10); name.writeUInt16BE(1, 12); name.writeUInt16BE(str.length, 14); name.writeUInt16BE(0, 16);
  str.copy(name, 18);
  const head = Buffer.alloc(12 + 16);
  head.writeUInt32BE(0x00010000, 0); head.writeUInt16BE(1, 4);
  head.write('name', 12, 'latin1'); head.writeUInt32BE(28, 20); head.writeUInt32BE(name.length, 24);
  return Buffer.concat([head, name]);
}

test('fontscan: reads family names from .ttf and .ttc name tables in nested folders; bad files are skipped', () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'pptxpro-fonts-'));
  try {
    fs.mkdirSync(path.join(dir, 'sub'));
    fs.writeFileSync(path.join(dir, 'a.ttf'), sfnt('Zovo Test Sans'));
    const one = sfnt('Zovo Collection Mono');
    // A collection: ttcf header with one font at offset 16; the font's table offsets are relative to the file start.
    const ttcHead = Buffer.alloc(16); ttcHead.write('ttcf', 0, 'latin1'); ttcHead.writeUInt32BE(0x00010000, 4); ttcHead.writeUInt32BE(1, 8); ttcHead.writeUInt32BE(16, 12);
    const font = Buffer.from(one); font.writeUInt32BE(28 + 16, 20);
    fs.writeFileSync(path.join(dir, 'sub', 'b.ttc'), Buffer.concat([ttcHead, font]));
    fs.writeFileSync(path.join(dir, 'broken.otf'), Buffer.from('not a font'));
    fs.writeFileSync(path.join(dir, 'readme.txt'), 'x');
    const r = F.scanInstalledFonts([dir, path.join(dir, 'missing-folder')]);
    assert.equal(r.files, 3);
    assert.ok(r.names.has('zovo test sans'));
    assert.ok(r.names.has('zovo collection mono'));
    assert.deepEqual(F.fontDirs('win32', { WINDIR: 'C:\\W', LOCALAPPDATA: 'C:\\L' }, 'C:\\U').map((d) => d.replace(/\\/g, '/')), ['C:/W/Fonts', 'C:/L/Microsoft/Windows/Fonts']);
    assert.ok(F.fontDirs('darwin', {}, '/Users/x').includes('/Users/x/Library/Fonts'));
    assert.ok(F.fontDirs('linux', {}, '/home/x').includes('/usr/share/fonts'));
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});

// ---------- host flows with a fake VS Code ----------
function harness(o = {}) {
  const log = { info: [], warn: [], picks: [], opens: [], saves: [], written: new Map(), panels: [], posted: [], external: [], commands: [], context: [] };
  const answers = { pick: o.pick || [], open: o.open || [], save: o.save || [] };
  class Uri {
    constructor(p, scheme) { this.scheme = scheme || 'file'; this.path = p; this.fsPath = p; }
    static file(p) { return new Uri(p); }
    static parse(s) { return new Uri(s, s.split(':')[0]); }
    static joinPath(u, ...parts) { return new Uri(path.posix.join(u.path, ...parts)); }
    toString() { return this.scheme === 'file' ? 'file://' + this.path : this.path; }
  }
  const state = new Map();
  const entries = new Set();
  const settings = o.settings || {};
  const vscode = {
    Uri, ViewColumn: { Beside: -2, One: 1 }, ProgressLocation: { Notification: 15 }, env: { remoteName: o.remote, openExternal: async (u) => { log.external.push(u.toString()); return true; } },
    window: {
      showInformationMessage: async (m) => { log.info.push(m); },
      showWarningMessage: async (m) => { log.warn.push(m); },
      showQuickPick: async (items, b) => { log.picks.push({ items, b }); const w = answers.pick.shift(); return w == null ? undefined : items.find((i) => i.id === w); },
      showOpenDialog: async (b) => { log.opens.push(b); return answers.open.shift(); },
      showSaveDialog: async (b) => { log.saves.push(b); return answers.save.shift(); },
      setStatusBarMessage: () => ({ dispose() {} }),
      withProgress: async (_o, fn) => fn({ report() {} }, {}),
      createWebviewPanel: (type, title) => {
        let handler;
        const p = { type, title, html: '', webview: { set html(v) { p.html = v; }, get html() { return p.html; }, onDidReceiveMessage: (h) => { handler = h; return { dispose() {} }; }, postMessage: () => true }, onDidDispose() {}, send: (m) => handler(m) };
        log.panels.push(p);
        return p;
      },
    },
    workspace: {
      fs: { readFile: async (u) => (o.files && o.files[u.path]) || fs.readFileSync(u.path), writeFile: async (u, b) => { log.written.set(u.path, Buffer.from(b)); } },
      getConfiguration: () => ({ get: (k, d) => (k in settings ? settings[k] : d) }),
    },
    commands: { executeCommand: async (...a) => { log.commands.push(a); if (a[0] === 'setContext') log.context.push(a.slice(1)); if (a[0] === 'vscode.openWith') setTimeout(() => entries.add(viewerEntry(a[1])), 20); } },
  };
  const deckOf = (uri) => { try { return parseDeck(fs.readFileSync(uri.path)); } catch { return null; } };
  const viewerEntry = (uri, slide) => ({ uri, ready: true, slide: slide || 1, deck: deckOf(uri), panel: { reveal() {}, webview: { postMessage: (m) => { log.posted.push(m); return true; } } } });
  const context = { globalState: { get: (k) => state.get(k), update: async (k, v) => { state.set(k, v); } }, subscriptions: [] };
  const requirePro = [];
  const lic = { isPro() { return !!o.pro; }, refresh: () => Promise.resolve(), ready: Promise.resolve(), onDidChange: () => ({ dispose() {} }), requirePro: async (...a) => { requirePro.push(a); return false; }, getPro: async () => {} };
  const pro = createPro({ vscode, context, license: lic });
  const provider = { active: null, entries };
  const check = createCheckTool({ vscode, provider, pro, viewType: 'pptxViewer.preview', fonts: o.fonts || (() => new Set(['calibri', 'arial'])) });
  const reader = createReadAloudTool({ vscode, provider, pro, viewType: 'pptxViewer.preview' });
  return { vscode, log, answers, Uri, pro, check, reader, provider, entries, viewerEntry, requirePro };
}

test('Deck Check host: report tab next to the deck, one try used after it shows; Open slide, Save and web links work', async () => {
  const deck = path.join(FIX, 'quarterly-review.pptx');
  const t = harness();
  const r = await t.check.checkDeck(t.Uri.file(deck));
  assert.ok(r && r.panel);
  assert.equal(t.log.panels[0].type, 'pptxViewer.deckCheck');
  assert.match(t.log.panels[0].title, /^Deck Check: quarterly-review\.pptx$/);
  assert.match(t.log.panels[0].html, /Content-Security-Policy/);
  assert.equal(t.pro.left('check'), TRIAL_USES - 1);
  await t.log.panels[0].send({ type: 'openSlide', slide: 3 });
  assert.deepEqual(t.log.posted.pop(), { type: 'goto', slide: 3 });
  await t.log.panels[0].send({ type: 'openSlide', slide: 99 });
  assert.equal(t.log.posted.length, 0, 'a slide outside the deck is refused');
  for (const what of ['html', 'md', 'csv']) { t.answers.save.push(t.Uri.file('/tmp/out.' + what)); await t.log.panels[0].send({ type: 'save', what }); }
  await t.log.panels[0].send({ type: 'save', what: 'exe' });
  assert.equal(t.log.written.size, 3);
  assert.match(t.log.saves[0].defaultUri.path, /quarterly-review \(deck check\)\.html$/);
  assert.doesNotMatch(t.log.written.get('/tmp/out.html').toString(), /<script/);
  // Only a web link that is in the deck, and only http(s), opens.
  await t.log.panels[0].send({ type: 'openUrl', url: 'https://evil.example/' });
  assert.equal(t.log.external.length, 0);
});

test('Deck Check host: web link from the deck opens; javascript: and links not in the deck never open', async () => {
  const p = path.join(os.tmpdir(), 'pptxpro-problem-' + process.pid + '.pptx');
  fs.writeFileSync(p, problemDeck());
  try {
    const t = harness();
    await t.check.checkDeck(t.Uri.file(p));
    await t.log.panels[0].send({ type: 'openUrl', url: 'https://example.com/q3' });
    await t.log.panels[0].send({ type: 'openUrl', url: 'javascript:alert(1)' });
    await t.log.panels[0].send({ type: 'openUrl', url: 'file:///etc/passwd' });
    assert.deepEqual(t.log.external, ['https://example.com/q3']);
  } finally { fs.rmSync(p, { force: true }); }
});

test('Deck Check host: no try is used on a broken file, an old .ppt or Escape; the active viewer deck is used; no tries left = Pro panel only', async () => {
  const t = harness();
  await t.check.checkDeck(t.Uri.file(path.join(FIX, 'legacy-basic.ppt')));
  assert.match(t.log.warn[0], /old PowerPoint 97-2003 file/);
  await t.check.checkDeck(t.Uri.file('/nope/missing.pptx'));
  assert.match(t.log.warn[1], /^Could not read missing\.pptx/);
  const p = path.join(os.tmpdir(), 'pptxpro-trunc-' + process.pid + '.pptx');
  fs.writeFileSync(p, read('quarterly-review.pptx').subarray(0, 4000));
  try { await t.check.checkDeck(t.Uri.file(p)); } finally { fs.rmSync(p, { force: true }); }
  assert.match(t.log.warn[2], /^Deck Check stopped\./);
  await t.check.checkDeck(); // no viewer, Escape in the open dialog
  assert.equal(t.log.opens.length, 1);
  assert.equal(t.pro.left('check'), TRIAL_USES);
  assert.equal(t.log.panels.length, 0);
  // From the active viewer
  t.provider.active = t.viewerEntry(t.Uri.file(path.join(FIX, 'template.potx')));
  await t.check.checkDeck();
  assert.match(t.log.panels[0].title, /template\.potx/);
  for (let i = 0; i < TRIAL_USES - 1; i++) await t.check.checkDeck({ uri: t.Uri.file(path.join(FIX, 'quarterly-review.pptx')), quiet: true });
  assert.equal(t.pro.left('check'), 0);
  const before = t.log.panels.length;
  assert.equal(await t.check.checkDeck(t.Uri.file(path.join(FIX, 'quarterly-review.pptx'))), undefined);
  assert.equal(t.log.panels.length, before);
  assert.equal(t.requirePro.length, 1);
  assert.equal(t.requirePro[0][0], 'Deck check');
});

test('Deck Check host: on a remote machine the installed-font scan is not used and the report says why', async () => {
  let scanned = 0;
  const t = harness({ remote: 'ssh-remote', fonts: () => { scanned++; return new Set(); } });
  const r = await t.check.checkDeck({ uri: t.Uri.file(path.join(FIX, 'quarterly-review.pptx')), quiet: true });
  assert.equal(scanned, 0);
  assert.ok(r.result.findings.some((f) => /ssh-remote/.test(f.text)));
  // Pro: no tries are counted
  const p = harness({ pro: true });
  await p.check.checkDeck({ uri: p.Uri.file(path.join(FIX, 'quarterly-review.pptx')), quiet: true });
  assert.equal(p.pro.left('check'), TRIAL_USES);
});

// ---------- Read Aloud ----------
test('Read Aloud script: slides, notes or both from a slide; empty slides skipped; tables read cell by cell', () => {
  const deck = parseDeck(read('quarterly-review.pptx'));
  const both = R.buildScript(deck, 'both', 1);
  assert.equal(both[0].slide, 1);
  assert.match(both[1].text, /^Summary\.\np95 latency fell from 420 ms to 180 ms\./);
  assert.match(both[1].text, /\nSpeaker notes\.\n/);
  const slides = R.buildScript(deck, 'slides', 1);
  assert.ok(slides.every((x) => !/Speaker notes\./.test(x.text)));
  const notes = R.buildScript(deck, 'notes', 1);
  assert.ok(notes.length >= 1 && notes.every((x) => !/^Summary\./.test(x.text)));
  assert.deepEqual(R.buildScript(deck, 'slides', 4).map((x) => x.slide)[0], 4);
  assert.equal(R.buildScript(deck, 'slides', 99)[0].slide, 1, 'a start past the end reads from slide 1');
  assert.equal(R.buildScript({ slides: [{ index: 1, title: '', blocks: [], notes: '' }] }, 'both', 1).length, 0);
  const t = R.slideSpeech({ title: 'Q3', blocks: [{ kind: 'table', rows: [['Region', 'Revenue'], ['EU', ' 12 ']] }] });
  assert.equal(t, 'Q3.\nRegion, Revenue.\nEU, 12.');
});

test('Read Aloud chunks: at most 220 characters, split at sentence ends, then spaces; the webview copy splits the same way', () => {
  const long = 'One. ' + 'word '.repeat(120) + 'end! Two? Three\nFour';
  const c = R.chunkText(long);
  assert.ok(c.every((x) => x.length <= 220 && x.length > 0));
  assert.equal(c[0], 'One.');
  assert.deepEqual(c.slice(-3), ['Two?', 'Three', 'Four']);
  assert.deepEqual(R.chunkText('x'.repeat(500)).map((x) => x.length), [220, 220, 60]);
  const src = fs.readFileSync(path.join(__dirname, '..', 'media', 'viewer.js'), 'utf8');
  const m = /function chunkText\(text\) \{[\s\S]*?\n {2}\}\n/.exec(src);
  assert.ok(m, 'viewer.js has chunkText');
  const web = new Function(m[0] + '; return chunkText;')();
  for (const s of [long, 'x'.repeat(500), 'A. B! C? D\n\nE', '日本語の文。次の文！']) assert.deepEqual(web(s), R.chunkText(s));
});

test('Read Aloud host: asks what to read, sends the script to the viewer, uses a try only when a voice started', async () => {
  const t = harness({ pick: ['notes'], settings: { readAloudRate: 5, readAloudVoice: 'Samantha' } });
  const e = t.viewerEntry(t.Uri.file(path.join(FIX, 'quarterly-review.pptx')), 2);
  t.provider.active = e;
  const r = await t.reader.readAloud();
  assert.deepEqual(t.log.picks[0].items.map((i) => i.id), ['both', 'slides', 'notes', BUY_ROW_ID]);
  assert.match(t.log.picks[0].b.title, /from slide 2/);
  const msg = t.log.posted.pop();
  assert.equal(msg.type, 'readAloud');
  assert.equal(msg.id, r.id);
  assert.equal(msg.rate, 2, 'speed is clamped to 0.5..2');
  assert.equal(msg.voice, 'Samantha');
  assert.ok(msg.items[0].slide >= 2);
  assert.deepEqual(t.log.context.pop(), ['pptxViewer.reading', true]);
  assert.equal(t.pro.left('readAloud'), TRIAL_USES, 'no try before a voice speaks');
  await t.reader.onMessage(e, { type: 'readAloudState', id: r.id, state: 'started' });
  await t.reader.onMessage(e, { type: 'readAloudState', id: r.id, state: 'started' });
  assert.equal(t.pro.left('readAloud'), TRIAL_USES - 1, 'one try per reading');
  await t.reader.onMessage(e, { type: 'readAloudState', id: r.id, state: 'ended' });
  assert.deepEqual(t.log.context.pop(), ['pptxViewer.reading', false]);
  assert.equal(t.log.warn.length, 0);
});

test('Read Aloud host: no voice = a clear message and no try; Stop; a message from another viewer or id is ignored; buy row; nothing to read', async () => {
  const t = harness();
  const e = t.viewerEntry(t.Uri.file(path.join(FIX, 'quarterly-review.pptx')));
  t.provider.active = e;
  const r = await t.reader.readAloud({ mode: 'slides' });
  assert.equal(t.log.picks.length, 0, 'a mode given by a script skips the pick');
  const other = t.viewerEntry(t.Uri.file(path.join(FIX, 'template.potx')));
  await t.reader.onMessage(other, { type: 'readAloudState', id: r.id, state: 'started' });
  await t.reader.onMessage(e, { type: 'readAloudState', id: r.id + 50, state: 'started' });
  assert.equal(t.pro.left('readAloud'), TRIAL_USES);
  await t.reader.onMessage(e, { type: 'readAloudState', id: r.id, state: 'failed', message: 'no voices are installed on this computer.' });
  assert.match(t.log.warn[0], /^Read Aloud could not start: no voices are installed on this computer\. No free try was used\.$/);
  assert.equal(t.pro.left('readAloud'), TRIAL_USES);
  // Stop sends readAloudStop to the viewer that reads.
  const r2 = await t.reader.readAloud({ mode: 'both' });
  t.reader.stop();
  assert.deepEqual(t.log.posted.pop(), { type: 'readAloudStop', id: r2.id });
  // Buy row
  const b = harness({ pick: [BUY_ROW_ID] });
  b.provider.active = b.viewerEntry(b.Uri.file(path.join(FIX, 'quarterly-review.pptx')));
  assert.equal(await b.reader.readAloud(), undefined);
  assert.equal(b.log.posted.length, 0);
  // Nothing to read
  const n = harness();
  n.provider.active = Object.assign(n.viewerEntry(n.Uri.file(path.join(FIX, 'quarterly-review.pptx'))), { deck: { slides: [{ index: 1, title: '', blocks: [], notes: '' }] } });
  await n.reader.readAloud({ mode: 'notes' });
  assert.match(n.log.info[0], /no speaker notes/);
  // From the Explorer: the viewer opens first, then it reads.
  const x = harness({ pick: ['slides'] });
  const rx = await x.reader.readAloud(x.Uri.file(path.join(FIX, 'quarterly-review.pptx')));
  assert.ok(rx && rx.items.length > 0);
  assert.equal(x.log.commands.find((c) => c[0] === 'vscode.openWith')[2], 'pptxViewer.preview');
});

test('Read Aloud: no tries left shows the Pro panel once and sends nothing; Pro reads without counting', async () => {
  const t = harness({ pick: ['slides', 'slides', 'slides', 'slides'] });
  const e = t.viewerEntry(t.Uri.file(path.join(FIX, 'quarterly-review.pptx')));
  t.provider.active = e;
  for (let i = 0; i < TRIAL_USES; i++) { const r = await t.reader.readAloud(); await t.reader.onMessage(e, { type: 'readAloudState', id: r.id, state: 'started' }); }
  assert.equal(t.pro.left('readAloud'), 0);
  const n = t.log.posted.length;
  assert.equal(await t.reader.readAloud(), undefined);
  assert.equal(t.log.posted.length, n);
  assert.equal(t.requirePro.length, 1);
  assert.equal(t.requirePro[0][0], 'Read aloud');
  const p = harness({ pro: true, pick: ['both'] });
  const pe = p.viewerEntry(p.Uri.file(path.join(FIX, 'quarterly-review.pptx')));
  p.provider.active = pe;
  const r = await p.reader.readAloud();
  await p.reader.onMessage(pe, { type: 'readAloudState', id: r.id, state: 'started' });
  assert.equal(p.pro.left('readAloud'), TRIAL_USES);
  assert.deepEqual(p.log.picks[0].items.map((i) => i.id), ['both', 'slides', 'notes'], 'no buy row for Pro');
});

test('protocol: readAloudState is checked (id, known state, short message)', () => {
  assert.deepEqual(parseWebviewMessage({ type: 'readAloudState', id: 3, state: 'started', voices: 12 }), { type: 'readAloudState', id: 3, state: 'started', voices: 12 });
  assert.equal(parseWebviewMessage({ type: 'readAloudState', id: 3, state: 'pwned' }), null);
  assert.equal(parseWebviewMessage({ type: 'readAloudState', id: -1, state: 'ended' }), null);
  assert.equal(parseWebviewMessage({ type: 'readAloudState', id: 1, state: 'failed', message: 'x'.repeat(1000) }).message.length, 300);
});

test('package.json, Pro list and webview: both tools have a palette command, an Explorer entry, a Pro row entry and settings', () => {
  const pkg = require('../package.json');
  const cmd = (id) => pkg.contributes.commands.find((c) => c.command === id);
  assert.equal(cmd('pptxViewer.deckCheck').category, 'PPTX Viewer Pro');
  assert.match(cmd('pptxViewer.deckCheck').title, /\(Pro, 1 free try\)$/); // REACH2
  assert.match(cmd('pptxViewer.readAloud').title, /\(Pro, 1 free try\)$/); // REACH2
  assert.equal(cmd('pptxViewer.zovoPro.check').title, 'Zovo Pro: Deck Check');
  assert.equal(cmd('pptxViewer.zovoPro.readAloud').title, 'Zovo Pro: Read Aloud');
  const pal = pkg.contributes.menus.commandPalette;
  assert.equal(pal.find((m) => m.command === 'pptxViewer.readAloudStop').when, 'pptxViewer.reading');
  assert.equal(pal.find((m) => m.command === 'pptxViewer.zovoPro.check').when, 'false');
  const ex = pkg.contributes.menus['explorer/context'];
  for (const id of ['pptxViewer.zovoPro.check', 'pptxViewer.zovoPro.readAloud']) assert.match(ex.find((m) => m.command === id).when, /pptx\|pptm\|ppsx\|potx.*showProFeatures/);
  const props = pkg.contributes.configuration.properties;
  assert.equal(props['pptxViewer.readAloudRate'].default, 1);
  assert.equal(props['pptxViewer.readAloudVoice'].default, '');
  const { TOOLS } = require('../src/reach1Tools');
  assert.deepEqual(TOOLS.slice(-3).map((t) => [t.id, t.title, t.view]), [['check', 'Deck Check', 'pptxViewer.deckCheck'], ['readAloud', 'Read Aloud', 'pptxViewer.readAloud'], ['markdownBatch', 'Deck to Markdown with Pictures', 'pptxViewer.deckToMarkdownPictures']]);
  assert.ok(FEATURES.check && FEATURES.readAloud);
  const src = fs.readFileSync(path.join(__dirname, '..', 'media', 'viewer.js'), 'utf8');
  assert.match(src, /m\.type === 'readAloud'/);
  assert.match(src, /window\.speechSynthesis\.speak\(u\)/);
  assert.match(src, /speechState\('started'/);
  // Nothing on open: the bar is made only when reading starts.
  assert.doesNotMatch(require('../src/html').buildHtml({ css: 'c', core: 'k', viewer: 'v', preview: 'p' }, 'self', 'n'), /readBar/);
});

test('Export (Pro) menu lists Deck Check and Read Aloud with their tries and runs them', async () => {
  const { createExportTools } = require('../src/exportTools');
  const ran = [];
  for (const id of ['check', 'readAloud']) {
    const t = harness({ pick: [id] });
    const tools = createExportTools({ vscode: t.vscode, provider: t.provider, pro: t.pro, readDeck: () => ({}), compress: async () => {}, compare: async () => {}, check: async () => ran.push('check'), readAloud: async () => ran.push('readAloud') });
    await tools.menu();
    const items = t.log.picks[0].items;
    assert.ok(items.some((i) => i.id === 'check' && /1 free try/.test(i.description))); // TRIES1
    assert.ok(items.some((i) => i.id === 'readAloud'));
  }
  assert.deepEqual(ran, ['check', 'readAloud']);
});

test('proinfo (license 2026-11-13.proinfo): the Zovo Pro tab lists all 9 deck tools (PROVAL2: + handouts, presenter), each id has free tries in src/pro.js', () => {
  const cfg = require('../src/license/config.js');
  const ids = cfg.pro_info.tools.map((t) => t.id);
  assert.deepEqual(ids, ['images', 'pdf', 'handouts', 'presenter', 'compare', 'compress', 'markdownBatch', 'check', 'readAloud']);
  for (const id of ids) assert.ok(FEATURES[id], id);
  assert.equal(cfg.pro_info.triesKey, 'pptxViewer.proTrial');
});

// ---------- Deck to Markdown with Pictures (INTEL2 tool 2; tries of "Decks to Markdown") ----------
const M = require('../src/mdPictures');
const { deckToMarkdown } = require('../src/pptx');
function picturesDeck() {
  const { unzipSync, zipSync, strFromU8, strToU8 } = require('fflate');
  const z = unzipSync(new Uint8Array(read('quarterly-review.pptx')));
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
  const pic = (id, rid, descr) => '<p:pic><p:nvPicPr><p:cNvPr id="' + id + '" name="Pic ' + id + '"' + (descr ? ' descr="' + descr + '"' : '') + '/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="' + rid + '"/></p:blipFill><p:spPr><a:xfrm><a:off x="10" y="10"/><a:ext cx="100" cy="100"/></a:xfrm></p:spPr></p:pic>';
  // Slide 2 reuses slide 4's picture (image1.png) and has an EMF; slide 3 has a second picture.
  z['ppt/slides/slide2.xml'] = strToU8(strFromU8(z['ppt/slides/slide2.xml']).replace('</p:spTree>', pic(20, 'rId30', 'Latency chart [p95]') + pic(21, 'rId31', '') + '</p:spTree>'));
  z['ppt/slides/_rels/slide2.xml.rels'] = strToU8(strFromU8(z['ppt/slides/_rels/slide2.xml.rels']).replace('</Relationships>', '<Relationship Id="rId30" Type="' + R + 'image" Target="../media/image1.png"/><Relationship Id="rId31" Type="' + R + 'image" Target="../media/image9.emf"/></Relationships>'));
  z['ppt/media/image9.emf'] = new Uint8Array([1, 0, 0, 0]);
  z['ppt/slides/slide3.xml'] = strToU8(strFromU8(z['ppt/slides/slide3.xml']).replace('</p:spTree>', pic(22, 'rId32', 'Team photo') + '</p:spTree>'));
  z['ppt/slides/_rels/slide3.xml.rels'] = strToU8(strFromU8(z['ppt/slides/_rels/slide3.xml.rels']).replace('</Relationships>', '<Relationship Id="rId32" Type="' + R + 'image" Target="../media/image7.jpeg"/></Relationships>'));
  z['ppt/media/image7.jpeg'] = new Uint8Array([0xff, 0xd8, 0xff, 0xd9]);
  return Buffer.from(zipSync(z));
}

test('Markdown with pictures: a picture used twice is written once and linked twice; EMF named, not copied; text equals Copy All as Markdown', () => {
  const bytes = picturesDeck();
  const r = M.deckToMarkdownWithPictures(bytes, { name: 'deck.pptx', imagesDir: 'deck_images' });
  assert.deepEqual(r.files.map((f) => [f.file, f.part]), [['slide-02-1.png', 'ppt/media/image1.png'], ['slide-03-1.jpg', 'ppt/media/image7.jpeg']]);
  assert.equal(r.stats.pictures, 3, '3 links: slide 2, slide 3 and slide 4 (reused)');
  assert.equal(r.stats.skipped, 1);
  assert.match(r.markdown, /## Summary[^\n]*\n\n!\[Latency chart \\\[p95\\\]\]\(<deck_images\/slide-02-1\.png>\)/);
  assert.match(r.markdown, /\*Picture image9\.emf \(EMF, which Markdown viewers do not show\): not copied\.\*/);
  assert.equal((r.markdown.match(/slide-02-1\.png/g) || []).length, 2, 'slide 4 links the same file');
  const textOnly = r.markdown.split('\n').filter((l) => !/^!\[|^\*Picture /.test(l)).join('\n').replace(/\n{3,}/g, '\n\n');
  assert.equal(textOnly, deckToMarkdown(parseDeck(bytes), 'deck.pptx').replace(/\n{3,}/g, '\n\n'));
  const media = M.readMedia(bytes, r.files.map((f) => f.part));
  assert.equal(media.size, 2);
  const snap = M.deckToMarkdownWithPictures(bytes, { imagesDir: 'x', snapshots: true });
  for (let n = 1; n <= 6; n++) assert.match(snap.markdown, new RegExp('\\n!\\[Slide ' + n + '\\]\\(<x/slide-0' + n + '\\.png>\\)'));
});

function mdHarness(o) {
  const t = harness(o);
  const written = t.log.written;
  const dirs = new Map(Object.entries(o.dirs || {}));
  t.vscode.workspace.fs.readDirectory = async (u) => { if (dirs.has(u.path)) return dirs.get(u.path); throw new Error('ENOENT'); };
  t.vscode.window.showTextDocument = async () => {};
  t.vscode.window.withProgress = async (_o, fn) => fn({ report() {} }, { onCancellationRequested: () => ({ dispose() {} }) });
  const { createExportTools } = require('../src/exportTools');
  const tools = createExportTools({ vscode: t.vscode, provider: t.provider, pro: t.pro, readDeck: () => ({}), compress: async () => {}, compare: async () => {}, check: async () => {}, readAloud: async () => {} });
  return Object.assign(t, { tools, written });
}

test('Markdown with pictures host: writes the .md and the pictures next to it, every link exists, one try per run; cancel uses none', async () => {
  const deck = path.join(os.tmpdir(), 'pptxpro-pics-' + process.pid + '.pptx');
  fs.writeFileSync(deck, picturesDeck());
  try {
    const t = mdHarness({ pick: ['pics'] });
    t.answers.save.push(t.Uri.file('/out/My Deck.md'));
    const r = await t.tools.markdownPictures(t.Uri.file(deck));
    assert.equal(r.files, 2);
    assert.ok(t.written.has('/out/My Deck.md'));
    assert.ok(t.written.has('/out/My Deck_images/slide-02-1.png'));
    const md = t.written.get('/out/My Deck.md').toString();
    for (const m of md.matchAll(/\]\(<([^>]+)>\)/g)) assert.ok(t.written.has('/out/' + m[1]), m[1]);
    assert.equal(t.pro.left('markdownBatch'), TRIAL_USES - 1);
    assert.deepEqual(t.log.picks[0].items.map((i) => i.id), ['pics', 'snap', BUY_ROW_ID]);
    // Cancel in the pick or the save dialog: no try, nothing written
    const c = mdHarness({ pick: [] });
    await c.tools.markdownPictures(c.Uri.file(deck));
    const d = mdHarness({ pick: ['pics'] });
    await d.tools.markdownPictures(d.Uri.file(deck));
    assert.equal(c.pro.left('markdownBatch') + d.pro.left('markdownBatch'), 2 * TRIAL_USES);
    assert.equal(c.written.size + d.written.size, 0);
    // An old .ppt is refused before any question
    const p = mdHarness({});
    await p.tools.markdownPictures(p.Uri.file(path.join(FIX, 'legacy-basic.ppt')));
    assert.match(p.log.info[0], /old PowerPoint 97-2003 file/);
    assert.equal(p.log.picks.length, 0);
  } finally { fs.rmSync(deck, { force: true }); }
});

test('Markdown with pictures host: an images folder that has files is kept; the run writes "<name>_images 2"', async () => {
  const deck = path.join(os.tmpdir(), 'pptxpro-pics2-' + process.pid + '.pptx');
  fs.writeFileSync(deck, picturesDeck());
  try {
    const t = mdHarness({ dirs: { '/out/deck_images': [['old.png', 1]] } });
    const r = await t.tools.markdownPictures({ uri: t.Uri.file(deck), snapshots: false, target: t.Uri.file('/out/deck.md') });
    assert.match(r.images.path, /\/out\/deck_images 2$/);
    assert.ok([...t.written.keys()].every((k) => !k.startsWith('/out/deck_images/')));
    assert.match(t.written.get('/out/deck.md').toString(), /<deck_images 2\/slide-02-1\.png>/);
  } finally { fs.rmSync(deck, { force: true }); }
});

test('Markdown with pictures host: "a picture of each slide" asks the viewer for every slide PNG and links it first under each heading', async () => {
  const deck = path.join(os.tmpdir(), 'pptxpro-pics3-' + process.pid + '.pptx');
  fs.writeFileSync(deck, picturesDeck());
  try {
    const t = mdHarness({ pick: ['snap'] });
    const png = read('slide.png');
    const uri = t.Uri.file(deck);
    const entry = { uri, ready: true, slide: 1, deck: parseDeck(fs.readFileSync(deck)), rendered: { slides: 6 }, panel: { reveal() {}, webview: { postMessage: (m) => {
      if (m.type !== 'exportSlides') return true;
      setTimeout(() => { for (let n = 1; n <= 6; n++) t.tools.onMessage(entry, { type: 'exportSlide', id: m.id, slide: n, data: png }); t.tools.onMessage(entry, { type: 'exportDone', id: m.id, failed: [] }); }, 5);
      return true;
    } } } };
    t.entries.add(entry);
    t.answers.save.push(t.Uri.file('/out/deck.md'));
    const r = await t.tools.markdownPictures(uri);
    assert.equal(r.shots, 6);
    for (let n = 1; n <= 6; n++) assert.ok(t.written.has('/out/deck_images/slide-0' + n + '.png'), n);
    const md = t.written.get('/out/deck.md').toString();
    assert.match(md, /## Summary[^\n]*\n\n!\[Slide 2\]\(<deck_images\/slide-02\.png>\)\n\n!\[Latency chart/);
    assert.equal(t.pro.left('markdownBatch'), TRIAL_USES - 1);
  } finally { fs.rmSync(deck, { force: true }); }
});
