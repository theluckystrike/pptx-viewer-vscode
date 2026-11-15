'use strict';
// TRIES1 (15 Nov 2026, owner decision): 1 free try per Pro tool (was 3). The first use of each Pro tool runs in full,
// the next use opens the Pro panel (only after the user's click). Users who used 1 to 3 tries under the old limit see
// the Pro panel on their next use. A key or Pro is never touched by the counter.
const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('path');
const { createPro, FEATURES, TRIAL_USES, TRIAL_KEY } = require(path.join(__dirname, '..', 'src', 'pro'));
const lic = require(path.join(__dirname, '..', 'src', 'license'));
const reach1 = require(path.join(__dirname, '..', 'src', 'license', 'reach1'));

function fakes({ used, pro = false, onChange } = {}) {
  const store = new Map();
  if (used) store.set(TRIAL_KEY, used);
  const status = [];
  const asked = [];
  const vscode = {
    window: { setStatusBarMessage: (m) => { status.push(m); } },
    workspace: { getConfiguration: () => ({ get: (k, d) => d }) },
  };
  const context = { subscriptions: [], globalState: { get: (k) => store.get(k), update: async (k, v) => { store.set(k, v); } } };
  const state = { pro };
  const license = {
    isPro: () => state.pro, ready: Promise.resolve(), refresh() {}, getPro() {}, onDidChange() { return { dispose() {} }; },
    requirePro: async (title, detail) => { asked.push({ title, detail }); return false; },
  };
  return { p: createPro({ vscode, context, license, enabled: true, onChange }), store, status, asked, state };
}

test('TRIES1: 1 free try per Pro tool, in the product and in the license module', () => {
  assert.equal(TRIAL_USES, 1);
  assert.equal(lic.TRIES_MAX, 1);
  assert.equal(lic.MODULE_VERSION, '2026-11-15.tries1');
  assert.equal(reach1.DEFAULT_TRIES, 1);
  const { p } = fakes();
  for (const f of Object.keys(FEATURES)) {
    assert.equal(p.left(f), 1, f);
    assert.equal(p.label(f), 'Pro, 1 free try', f);
  }
});

test('TRIES1: the first use runs, the second opens the Pro panel with "You used the free try"', async () => {
  const { p, store, status, asked } = fakes();
  assert.equal(await p.check('check'), true, 'first use runs');
  await p.commit('check');
  assert.deepEqual(store.get(TRIAL_KEY), { check: 1 });
  assert.equal(status.at(-1), 'PPTX Viewer: you used the free try of deck check on this computer.');
  assert.equal(asked.length, 0, 'no panel on the first use');
  assert.equal(p.label('check'), 'Pro');
  assert.equal(await p.check('check'), false, 'second use does not run');
  assert.equal(asked.length, 1, 'the Pro panel');
  assert.equal(asked[0].title, 'Deck check');
  assert.equal(asked[0].detail.triesUsed, 1);
  assert.equal(asked[0].detail.toolId, 'check');
  assert.deepEqual(store.get(TRIAL_KEY), { check: 1 }, 'no try counted past the limit');
  // the other tools still have their try
  assert.equal(p.left('pdf'), 1);
  assert.equal(await p.check('pdf'), true);
});

test('TRIES1: users who used 1, 2 or 3 tries under the old limit get the Pro panel on the next use', async () => {
  for (const n of [1, 2, 3]) {
    const { p, asked, store } = fakes({ used: { readAloud: n, compress: n } });
    assert.equal(p.left('readAloud'), 0, `readAloud ${n}`);
    assert.equal(p.left('compress'), 0);
    assert.equal(p.left('images'), 1, 'an unused tool keeps its 1 try');
    assert.equal(await p.check('readAloud'), false);
    assert.equal(await p.check('compress'), false);
    assert.equal(asked.length, 2);
    assert.equal(asked[0].detail.triesUsed, 1);
    assert.equal(store.get(TRIAL_KEY).readAloud, n, 'the old count is kept, not reset');
  }
});

test('TRIES1: Pro on runs every tool, with no try counted, whatever the old count', async () => {
  const { p, store, asked, status } = fakes({ used: { check: 3 }, pro: true });
  assert.equal(await p.check('check'), true);
  assert.equal(await p.check('compare'), true);
  await p.commit('compare');
  assert.equal(asked.length, 0);
  assert.equal(status.length, 0);
  assert.equal(p.label('check'), '');
  assert.deepEqual(store.get(TRIAL_KEY), { check: 3 });
});

test('TRIES1: the Pro panel text of the module follows the number', () => {
  assert.equal(lic.triesUsedLine(1, 'Deck Check'), 'You used the free try of Deck Check on this computer.');
  assert.equal(lic.triesCount(0), '0 of 1 free try used');
  assert.equal(reach1.triesLabel(1), '1 free try');
  assert.equal(reach1.triesLabel(0), '0 tries left');
});

test('TRIES1: a counted try tells the host, so the Pro tools row redraws ("0 tries left") from any surface', async () => {
  const seen = [];
  const { p } = fakes({ onChange: (f) => seen.push(f) });
  await p.commit('compare');
  assert.deepEqual(seen, ['compare']);
  assert.equal(reach1.triesLabel(p.left('compare')), '0 tries left');
  const on = fakes({ pro: true, onChange: (f) => seen.push(f) });
  await on.p.commit('compare');
  assert.deepEqual(seen, ['compare'], 'Pro on: no try, no redraw');
});
