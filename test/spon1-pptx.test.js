'use strict';
// SPON1 (PPTX 0.5.15, license module 2026-11-20.conv8b): "Pay with GitHub Sponsors (USD 19 once)" first in the Pro
// window (license Worker /gh/ link, tag _panel_pptx from src/license/config.js), "Pay USD 19 by card" second, "See
// details" third. Nothing shows until a click. No network, no VS Code.
const test = require('node:test');
const assert = require('node:assert/strict');
const { createPro } = require('../src/pro');
const IDX = require('../src/license/index.js');
const CFG = require('../src/license/config.js');
const SPON = 'Pay with GitHub Sponsors (USD 19 once)';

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

test('SPON1 pptx: module 2026-11-20.conv8b, config listing pptx, Worker card link', () => {
  assert.equal(IDX.MODULE_VERSION, '2026-11-21.reach2');
  assert.equal(CFG.listing, 'pptx');
  assert.equal(CFG.card_buy_url, 'https://license.zovo.one/buy/zovo-pro');
});

test('SPON1 pptx: nothing on open; the Pro window after a click: Sponsors, card, See details; Sponsors opens /gh/ with _panel_pptx', async () => {
  const e = env();
  env.answer = SPON;
  try {
    const pro = createPro({ vscode: e.vscode, context: e.context });
    await pro.ready;
    pro.noteOpen({ toString: () => 'file:///w/a.pptx' });
    assert.equal(e.modal.length + e.opened.length, 0, 'opening a deck shows nothing');
    await pro.commit('pdf');
    assert.equal(await pro.check('pdf'), false);
    assert.equal(e.modal.length, 1);
    assert.deepEqual(e.modal[0].b.slice(0, 3), ['Pay USD 19 by card', SPON, 'See details'] /* CONV8: card first */);
    assert.ok(!e.modal[0].b.includes('Get Zovo Pro with GitHub Sponsors'));
    assert.equal(e.opened.length, 1);
    assert.match(e.opened[0], /^https:\/\/license\.zovo\.one\/gh\/zovo-pro\?client_reference_id=[0-9a-f-]{36}_panel_pptx_vscode(&lang=en)?$/);
  } finally { env.answer = undefined; }
});
