'use strict';
// CONV6 (PPTX 0.5.14, license module 2026-11-17.conv6): PRO and lock marks where the user picks a Pro tool, the direct
// card button and the maker note with the local count of opened decks in the Pro window. No network, no VS Code.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const { createPro, TRIAL_USES } = require('../src/pro');
const { createExportTools } = require('../src/exportTools');
const reach1Host = require('../src/reach1Host');
const IDX = require('../src/license/index.js');

function env() {
  const modal = [];
  const picks = [];
  const opened = [];
  const store = new Map();
  const vscode = {
    Uri: { parse: (s) => ({ toString: () => s, s }) },
    env: { openExternal: async (u) => { opened.push(u.s); return true; }, language: 'en' },
    window: {
      setStatusBarMessage() {},
      showInformationMessage: async (msg, o, ...b) => { if (o && o.modal) { modal.push({ msg, detail: o.detail, b }); return env.answer; } return undefined; },
      showWarningMessage: async () => undefined,
      showInputBox: async () => undefined,
      showQuickPick: async (items, o) => { picks.push({ items, o }); return undefined; },
    },
    workspace: { getConfiguration: () => ({ get: (k, d) => d }) },
    commands: { registerCommand: () => ({ dispose() {} }) },
  };
  const context = { globalState: { get: (k) => store.get(k), update: async (k, v) => { store.set(k, v); } }, subscriptions: [], secrets: { get: async () => undefined, store: async () => {}, delete: async () => {}, onDidChange: () => ({ dispose() {} }) } };
  return { vscode, context, modal, picks, opened, store };
}

test('CONV6: the module is 2026-11-17.conv6 and the Pro window names PPTX Viewer with the local count of opened decks', async () => {
  assert.equal(IDX.MODULE_VERSION, '2026-11-21.reach2');
  const e = env();
  const pro = createPro({ vscode: e.vscode, context: e.context });
  await pro.ready;
  assert.equal(pro.noteOpen({ toString: () => 'file:///w/a.pptx' }), 1);
  assert.equal(pro.noteOpen({ toString: () => 'file:///w/a.pptx' }), 1, 'the same deck counts once');
  assert.equal(pro.noteOpen({ toString: () => 'file:///w/b.pptx' }), 2);
  assert.equal(e.modal.length, 0, 'opening a deck shows nothing');
  for (let i = 0; i < TRIAL_USES; i++) { assert.equal(await pro.check('pdf'), true); await pro.commit('pdf'); }
  assert.equal(e.modal.length, 0, 'no Pro window while the free try is left');
  assert.equal(await pro.check('pdf'), false);
  assert.equal(e.modal.length, 1);
  assert.deepEqual([e.modal[0].b[0], e.modal[0].b[2]], ['Pay USD 19 by card', 'See details']); // CONV8: card first, GitHub Sponsors second
  assert.match(e.modal[0].detail, /Free features stay free\. USD 19 once funds the Pro tools\. You opened 2 files with PPTX Viewer\. Only this computer keeps that count\./);
  assert.doesNotMatch(JSON.stringify([...e.store.values()]), /a\.pptx|b\.pptx/, 'no file name is kept for the count');
});

test('CONV6: "Pay USD 19 by card" opens the Worker /pay/zovo-pro link with the panel tag _panel_pptx', async () => {
  const e = env();
  env.answer = 'Pay USD 19 by card';
  try {
    const pro = createPro({ vscode: e.vscode, context: e.context });
    await pro.ready;
    await pro.commit('pdf');
    assert.equal(await pro.check('pdf'), false);
    assert.equal(e.opened.length, 1);
    assert.match(e.opened[0], /^https:\/\/license\.zovo\.one\/pay\/zovo-pro\?client_reference_id=[0-9a-f-]{36}_panel_pptx_vscode$/);
  } finally { env.answer = undefined; }
});

test('CONV6: the Export (Pro) pick marks each Pro export PRO, and puts $(lock) on an export whose free try is used', async () => {
  const e = env();
  const pro = createPro({ vscode: e.vscode, context: e.context });
  await pro.ready;
  await pro.commit('pdf');
  const tools = createExportTools({ vscode: e.vscode, provider: { active: null, entries: new Set() }, pro, readDeck: () => null });
  await tools.menu();
  const items = e.picks[0].items;
  const pdf = items.find((i) => i.id === 'pdf');
  const png = items.find((i) => i.id === 'png');
  assert.equal(pdf.label, '$(lock) Export the deck as PDF');
  assert.equal(pdf.description, 'PRO · free try used');
  assert.equal(png.label, 'Export all slides as PNG');
  assert.equal(png.description, 'PRO · 1 free try');
  const buy = items[items.length - 1];
  assert.ok(buy.buyRow && !/PRO/.test(buy.description || ''), 'the buy row has no mark');
  // Pro on: no marks (as before)
  const p2 = Object.assign({}, pro, { isPro: () => true, label: () => '', buyRowItem: () => [] });
  const e2 = env();
  await createExportTools({ vscode: e2.vscode, provider: { active: null, entries: new Set() }, pro: p2, readDeck: () => null }).menu();
  assert.ok(e2.picks[0].items.every((i) => !/^\$\(lock\)/.test(i.label) && !/PRO/.test(i.description || '')));
});

test('CONV6: the row style carries the PRO and lock marks; the viewer counts the deck on open', () => {
  const css = reach1Host.style();
  assert.ok(css.includes('.zovo-reach1-pro') && css.includes('.zovo-reach1-lock'));
  const src = fs.readFileSync(path.join(__dirname, '..', 'src', 'extension.js'), 'utf8');
  const at = src.indexOf('async resolveCustomEditor(document, panel)');
  assert.ok(at > 0);
  assert.match(src.slice(at, at + 2500), /this\.pro\.noteOpen\(document\.uri\)/);
});
