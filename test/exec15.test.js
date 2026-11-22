'use strict';
// EXEC15: PPTX 0.5.1. CONV3 fix 6 (one "Zovo Pro" palette category with the same 5 titles in every Zovo extension)
// and the Sponsors-first Pro window from the shared license module.
const test = require('node:test');
const assert = require('node:assert/strict');
const { createPro, TRIAL_USES } = require('../src/pro');

test('EXEC15: the 5 Zovo Pro commands share the "Zovo Pro" category, with the same titles as every Zovo extension', () => {
  const pk = require('../package.json');
  const zovo = pk.contributes.commands.filter((c) => c.category === 'Zovo Pro');
  assert.deepEqual(zovo.map((c) => [c.command, c.title]), [
    ['pptxViewer.getPro', 'Get Zovo Pro (USD 19 once, all Zovo extensions)'],
    ['pptxViewer.payWithPayPal', 'Pay for Zovo Pro with PayPal (USD 19, team of 5 USD 59)'],
    ['pptxViewer.unlockWithSponsors', 'I already paid: activate with GitHub Sponsors'], // R2FIX1 22 Nov: canonical title since HSOFTQA (humanize: no 'unlock')
    ['pptxViewer.enterLicenseKey', 'Enter Zovo Pro license key'],
    ['pptxViewer.removeLicense', 'Remove Zovo Pro from this editor'],
    ['pptxViewer.payByCard', 'Pay for Zovo Pro by card (USD 19)'],
    ['pptxViewer.enterKey', 'Enter a key'] // CYCLE3: proinfo "Zovo Pro: Enter a key"
  ]);
  // The Pro tools keep "(Pro)" in their own titles, so typing "Pro" in the palette finds them.
  for (const id of ['exportMenu', 'exportSlidesPng', 'exportPdf', 'decksToMarkdown']) assert.match(pk.contributes.commands.find((c) => c.command === 'pptxViewer.' + id).title, /\(Pro, 1 free try( each)?\)/); // REACH2
  assert.equal(pk.engines.vscode, '^1.90.0');
});

test('EXEC15: the Pro window (module v2) has 4 buttons, Get Zovo Pro first, and only shows after the free try was used (TRIES1: 1 per tool)', async () => {
  const modal = [];
  const store = new Map();
  const vscode = {
    Uri: { parse: (s) => ({ toString: () => s, s }) },
    env: { openExternal: async () => true },
    window: {
      setStatusBarMessage() {},
      showInformationMessage: async (msg, o, ...b) => { if (o && o.modal) modal.push({ msg, detail: o.detail, b }); return undefined; },
      showWarningMessage: async () => undefined,
      showInputBox: async () => undefined,
      showQuickPick: async () => undefined
    },
    workspace: { getConfiguration: () => ({ get: (k, d) => d }) },
    commands: { registerCommand: () => ({ dispose() {} }) }
  };
  const ctx = { globalState: { get: (k) => store.get(k), update: async (k, v) => { store.set(k, v); } }, subscriptions: [], secrets: { get: async () => undefined, store: async () => {}, delete: async () => {}, onDidChange: () => ({ dispose() {} }) } };
  const pro = createPro({ vscode, context: ctx });
  await pro.ready;
  for (let i = 0; i < TRIAL_USES; i++) { assert.equal(await pro.check('pdf'), true); await pro.commit('pdf'); }
  assert.equal(modal.length, 0, 'no Pro window while tries are left');
  assert.equal(await pro.check('pdf'), false);
  assert.equal(modal.length, 1);
  assert.deepEqual(modal[0].b, ['Pay USD 19 by card', 'Pay with GitHub Sponsors (USD 19 once)', 'See details', 'Pay with PayPal', 'Enter a key', 'Not now (tell us why)'] /* SPON1 */); // OFFERAPPLY (license 2026-11-14.offer): + Not now
  assert.match(modal[0].msg, /^Export the deck as PDF is part of Zovo Pro\./);
  // PPTXPRO 0.5.7: the list of the other Pro tools now ends with Deck check and Read aloud; 'Decks to Markdown' was 'Decks in a folder to Markdown'.
  // OFFERAPPLY (license 2026-11-14.offer): value line first, the tries of the clicked tool, the other tools with tries used, no count of extensions.
  // CONV3 (REACH1 pick 2): the short panel, one value line that names the tool; no "N of 1 free try used" list.
  assert.match(modal[0].detail, /^One key turns on Pro in every Zovo extension, for life\. USD 19 once\.\n\nYou tried Export the deck as PDF once for free\. Zovo Pro keeps it on for every file, with the other 8 Pro tools of PPTX Viewer\./);
  assert.doesNotMatch(modal[0].detail, /free tr(y|ies) used|Other Pro tools in/);
  assert.doesNotMatch(modal[0].detail, /Export Deck as PDF: \d of \d/);
  assert.doesNotMatch(modal[0].detail, /3 free tries|of 3 free/);
  assert.doesNotMatch(modal[0].detail, /\b(22|79|86)\b/);
  assert.match(modal[0].detail, /The card page shows BeLikeNative, our payments account\.$/);
  assert.match(modal[0].detail, /Free features stay free\. USD 19 once funds the Pro tools\./); // CONV6 maker note
  assert.doesNotMatch(modal[0].detail.replace('Pay once. Key works offline, no account. 14-day refund.', ''), /refund/i); // REACH2: only the trust line names the refund
  assert.match(modal[0].detail, /USD 19/);
});
