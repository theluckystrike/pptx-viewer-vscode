'use strict';
// REACH2 (21 Nov 2026): each Pro tool where the user acts. For every tool of src/reach1Tools.js:
// - the viewer's Pro tools row (toolbar) and the Explorer right-click "Zovo Pro: <tool>" entry;
// - exactly one Command Palette entry, titled "<tool> (Pro, 1 free try)";
// - one quiet "Also: <tool> (1 free try)" link in the row right after a related free action ended (test/reach2Also.json:
//   free command -> tool id), never before a free action (nothing on open). A tool run clears the link.
// - the rating ask uses policy 'reach2' (once, 3 good files on 2 days, never after a Pro panel).
const test = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const path = require('path');

const root = path.join(__dirname, '..');
const host = require(path.join(root, 'src', 'reach1Host.js'));
const { PREFIX, TOOLS } = require(path.join(root, 'src', 'reach1Tools.js'));
const pkg = require(path.join(root, 'package.json'));
const ALSO = require(path.join(__dirname, 'reach2Also.json')); // { "<free command or code anchor>": "<tool id>" } (test data, not packed)
const SRC = fs.readFileSync(path.join(root, 'src', 'extension.js'), 'utf8');
const README = fs.readFileSync(path.join(root, 'README.md'), 'utf8');

function setup({ left = () => 1, pro = false, enabled = true } = {}) {
  const log = [];
  const registry = new Map();
  const vscode = {
    Uri: { parse: (s) => ({ scheme: s.split(':')[0], path: s.replace(/^[a-z]+:\/\/[^/]*/, ''), toString: () => s }) },
    window: {},
    commands: {
      registerCommand: (id, fn) => { registry.set(id, fn); return { dispose() {} }; },
      executeCommand: async (id, ...args) => { log.push({ id, args, surface: host.currentSurface() }); return true; },
    },
  };
  const r = host.createReach1({ vscode, context: { subscriptions: [] }, prefix: PREFIX, tools: TOOLS, triesLeft: left, isPro: () => pro, enabled: () => enabled });
  r.register();
  return { r, registry, log };
}
const visibleInPalette = (cmd) => {
  const m = (pkg.contributes.menus.commandPalette || []).find((x) => x.command === cmd);
  return !m || m.when !== 'false';
};
const titleOf = (cmd) => (pkg.contributes.commands.find((c) => c.command === cmd) || {}).title;
const toolCommands = (t) => [t.view, t.ctx, `${PREFIX}.zovoPro.${t.id}`].filter((c) => typeof c === 'string');

test('REACH2 palette: exactly one entry per Pro tool, titled "<tool> (Pro, 1 free try)"', () => {
  for (const t of TOOLS) {
    const shown = [...new Set(toolCommands(t))].filter(visibleInPalette);
    assert.strictEqual(shown.length, 1, `${t.id}: ${shown}`);
    assert.strictEqual(titleOf(shown[0]), `${t.title} (Pro, 1 free try)`, t.id);
  }
});

test('REACH2 right-click: an Explorer entry "Zovo Pro: <tool>" or a right-click entry in the viewer for each Pro tool', () => {
  const menu = (k) => (pkg.contributes.menus[k] || []).map((m) => m.command);
  const ex = menu('explorer/context');
  const wv = menu('webview/context');
  for (const t of TOOLS) assert.ok(ex.includes(`${PREFIX}.zovoPro.${t.id}`) || wv.includes(`${PREFIX}.zovoPro.${t.id}`), t.id);
  for (const m of pkg.contributes.menus['webview/context'] || []) assert.match(m.when, /webviewId == '[^']+'/, m.command);
});

test('REACH2 also link: none before a free action; one link after it; the tool command with surface also; a run clears it', async () => {
  const { r, registry, log } = setup();
  const uri = 'file:///w/report.docx';
  const ids = [...new Set(Object.values(ALSO))];
  assert.ok(ids.length >= 1);
  assert.doesNotMatch(r.rowHtml(uri), /Also:/, 'nothing on open');
  for (const id of ids) {
    const t = TOOLS.find((x) => x.id === id);
    assert.ok(t, id);
    assert.strictEqual(r.also({ toString: () => uri }, id), true);
    const html = r.rowHtml(uri);
    assert.strictEqual((html.match(/Also:/g) || []).length, 1, 'one link');
    assert.ok(html.includes(`>Also: ${t.title} (1 free try)</a>`), html);
    assert.ok(html.includes(`command:${PREFIX}.zovoPro.${t.id}?`), html);
    assert.ok(html.includes(encodeURIComponent('"surface":"also"')), html);
    assert.doesNotMatch(r.rowHtml('file:///w/other.docx'), /Also:/, 'only in the viewer of that file');
  }
  assert.strictEqual(r.also(null, 'no-such-tool'), false);
  const t = TOOLS.find((x) => x.id === ids[0]);
  await registry.get(`${PREFIX}.zovoPro.${t.id}`)({ surface: 'also', uri });
  assert.strictEqual(log.at(-1).surface, 'also');
  assert.strictEqual(log.at(-1).id, t.view || t.ctx);
  assert.doesNotMatch(r.rowHtml(uri), /Also:/, 'the run cleared it');
});

test('REACH2 also link after the free try: "(Pro)"; no row and no link for a Pro user', () => {
  const { r } = setup({ left: () => 0 });
  const id = Object.values(ALSO)[0];
  const t = TOOLS.find((x) => x.id === id);
  r.also('file:///w/a', id);
  assert.ok(r.rowHtml('file:///w/a').includes(`>Also: ${t.title} (Pro)</a>`));
  const p = setup({ pro: true });
  p.r.also('file:///w/a', id);
  assert.strictEqual(p.r.rowHtml('file:///w/a'), '');
});

test('REACH2 wiring: each free action of test/reach2Also.json calls also() with its tool after it ended', () => {
  for (const [cmd, id] of Object.entries(ALSO)) {
    // the key is a command id (a registration) or a code anchor of the free action (e.g. "async copyPageLink(")
    const i = SRC.indexOf(/^[\w.]+$/.test(cmd) ? `'${cmd}'` : cmd);
    assert.ok(i >= 0, cmd);
    const seg = SRC.slice(i, i + 1800);
    assert.ok(new RegExp(`also\\([^)]*'${id}'\\)`).test(seg), `${cmd} -> ${id}: ${seg.slice(0, 200)}`);
  }
  assert.match(SRC, /createRatingPrompt\(\{[^}]*policy: 'reach2'/);
});

test('REACH2 README: the trust line and the seller name', () => {
  assert.ok(README.includes('Pay once. Key works offline, no account. 14-day refund.'));
  assert.match(README, /Seller: Zovo\./);
});
