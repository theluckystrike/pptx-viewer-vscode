'use strict';
// Zovo Pro "Read Aloud" (extension host side). Asks what to read (slides, notes or both), then the viewer reads from
// the current slide with the computer's own voices and moves to each slide as it reads. A bar in the viewer has
// Pause and Stop; Escape stops too. A free try is used when a voice really started speaking; when the computer has no
// voice or the speech engine does not start, the user is told and no try is used. No network.
const path = require('path');
const { MODES, buildScript } = require('./readAloud');

const VIEWER_TIMEOUT_MS = 20000;
const STATES = new Set(['started', 'ended', 'stopped', 'failed']);

function createReadAloudTool({ vscode, provider, pro, viewType }) {
  const jobs = new Map(); // id -> { entry, committed }
  let nextId = 1;
  const say = (m) => { vscode.window.showInformationMessage(m); };
  // Not awaited: a message's promise settles only when the user closes it, and the command must end now.
  const warn = (m) => { vscode.window.showWarningMessage(m); };
  const sameUri = (a, b) => a && b && a.toString() === b.toString();
  const tool = { last: null };

  const setReading = () => Promise.resolve(vscode.commands.executeCommand('setContext', 'pptxViewer.reading', jobs.size > 0)).catch(() => {});

  async function viewerFor(uri) {
    const find = () => [...(provider.entries || [])].find((e) => sameUri(e.uri, uri) && e.ready && e.deck);
    let e = find();
    if (e) return e;
    await vscode.commands.executeCommand('vscode.openWith', uri, viewType, { preserveFocus: false, preview: false });
    const t0 = Date.now();
    while (!(e = find()) && Date.now() - t0 < VIEWER_TIMEOUT_MS) await new Promise((r) => setTimeout(r, 100));
    return e || null;
  }

  function settings() {
    const c = vscode.workspace.getConfiguration('pptxViewer');
    let rate = Number(c.get('readAloudRate', 1));
    if (!Number.isFinite(rate)) rate = 1;
    rate = Math.min(2, Math.max(0.5, rate));
    const voice = String(c.get('readAloudVoice', '') || '').slice(0, 200);
    return { rate, voice };
  }

  /** arg: the Explorer Uri, or { uri, mode, from } for scripts and checks. Returns { id, items } when reading was asked for. */
  async function readAloud(arg) {
    const opt = arg && arg.path && arg.scheme ? { uri: arg } : (arg && typeof arg === 'object' && !Array.isArray(arg) ? arg : {});
    if (!(await pro.check('readAloud'))) return;
    let entry = null;
    if (opt.uri) entry = await viewerFor(opt.uri);
    else if (provider.active && provider.active.ready) entry = provider.active;
    if (!entry) {
      const picked = await vscode.window.showOpenDialog({ title: 'Deck to read aloud', canSelectFiles: true, canSelectFolders: false, canSelectMany: false, filters: { PowerPoint: ['pptx', 'pptm', 'ppsx', 'potx', 'ppt', 'pps', 'pot'] }, openLabel: 'Read Aloud' });
      if (!picked || !picked[0]) return;
      entry = await viewerFor(picked[0]);
    }
    if (!entry || !entry.deck) return warn('Read Aloud: the deck is not open yet. Open it in PPTX Slide Viewer, then try again.');
    let mode = MODES[opt.mode] ? opt.mode : null;
    if (!mode) {
      const name = path.posix.basename(entry.uri.path);
      const pick = await vscode.window.showQuickPick([
        ...Object.keys(MODES).map((id) => ({ label: MODES[id].label, detail: MODES[id].detail, id })),
        ...pro.buyRowItem(),
      ], { title: 'Read ' + name + ' aloud from slide ' + (entry.slide || 1) + ' (Zovo Pro)', placeHolder: 'Uses the voices of this computer. Pause and Stop are in the viewer; Esc stops.' });
      if (!pick) return;
      if (pro.isBuyRow(pick)) { await pro.buyNow(); return; }
      mode = pick.id;
    }
    const from = Number.isInteger(opt.from) ? opt.from : entry.slide || 1;
    let items = buildScript(entry.deck, mode, from);
    if (!items.length && from > 1) items = buildScript(entry.deck, mode, 1);
    if (!items.length) return say(mode === 'notes' ? 'Nothing to read: this deck has no speaker notes.' : 'Nothing to read: the slides of this deck have no text.');
    stop();
    const id = nextId++;
    jobs.set(id, { entry, committed: false });
    setReading();
    if (entry.panel.reveal) { try { entry.panel.reveal(); } catch { /* panel gone */ } }
    const s = settings();
    entry.panel.webview.postMessage({ type: 'readAloud', id, items, rate: s.rate, voice: s.voice });
    return { id, items, mode };
  }

  /** The webview's readAloudState messages (already checked by src/protocol.js). */
  async function onMessage(entry, m) {
    tool.last = m;
    const job = jobs.get(m.id);
    if (!job || job.entry !== entry || !STATES.has(m.state)) return;
    if (m.state === 'started') {
      if (!job.committed) { job.committed = true; await pro.commit('readAloud'); }
      return;
    }
    jobs.delete(m.id);
    setReading();
    if (m.state === 'failed') warn('Read Aloud could not start: ' + (m.message || 'the speech engine did not answer') + (job.committed ? '' : ' No free try was used.'));
  }

  function stop() {
    for (const [id, job] of jobs) {
      try { job.entry.panel.webview.postMessage({ type: 'readAloudStop', id }); } catch { /* panel gone */ }
    }
  }

  function onPanelClosed(entry) {
    for (const [id, job] of jobs) if (job.entry === entry) jobs.delete(id);
    setReading();
  }

  return Object.assign(tool, { readAloud, onMessage, stop, onPanelClosed, _jobs: jobs });
}

module.exports = { createReadAloudTool };
