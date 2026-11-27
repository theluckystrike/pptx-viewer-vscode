'use strict';
const test = require('node:test');
const assert = require('node:assert');
const { PREFIX, TOOLS, TOOL_SUMMARIES } = require('../src/reach1Tools');
const host = require('../src/reach1Host');

test('Pro tools picker shows output summary detail for each tool', async () => {
  for (const t of TOOLS) {
    assert.strictEqual(typeof TOOL_SUMMARIES[t.id], 'string', t.id);
    assert.ok(TOOL_SUMMARIES[t.id].length >= 15, `${t.id} summary too short`);
  }
  let shownItems = null;
  const vscode = {
    Uri: { parse: (s) => ({ scheme: 'file', path: s, toString: () => s }) },
    QuickPickItemKind: { Separator: -1 },
    window: {
      showQuickPick: async (items) => { shownItems = items; return undefined; },
    },
    commands: {
      registerCommand: () => ({ dispose() {} }),
      executeCommand: async () => true,
    },
  };
  const r = host.createReach1({
    vscode,
    context: { subscriptions: [] },
    prefix: PREFIX,
    tools: TOOLS,
    triesLeft: () => 1,
    isPro: () => false,
    enabled: () => true,
  });
  await r.pickTool('status');
  assert.ok(Array.isArray(shownItems));
  for (const t of TOOLS) {
    const row = shownItems.find((x) => x.tool && x.tool.id === t.id);
    assert.ok(row, `missing picker row for ${t.id}`);
    assert.strictEqual(row.detail, TOOL_SUMMARIES[t.id]);
  }
});
