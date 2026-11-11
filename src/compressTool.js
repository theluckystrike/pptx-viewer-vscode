'use strict';
// Zovo Pro "Compress Deck" (extension host side): asks for the deck and the picture size, plans the work with
// src/compress.js, has the viewer's webview shrink each picture (Chromium decoders and encoders, one picture at a
// time, with progress and Cancel), checks the new package and writes "<name> (compressed).pptx" next to the deck.
// The original file is never written. No network.
const path = require('path');
const C = require('./compress');

const PICTURE_TIMEOUT_MS = 90000;
const VIEWER_TIMEOUT_MS = 20000;
const CHANNEL = 'PPTX Compress Deck';

// Node Buffers are serialised to JSON by postMessage; a plain Uint8Array is sent as bytes.
function plain(data) {
  if (Object.getPrototypeOf(data) === Uint8Array.prototype && data.byteOffset === 0 && data.byteLength === data.buffer.byteLength) return data;
  const out = new Uint8Array(data.byteLength);
  out.set(data);
  return out;
}

function createCompressTool({ vscode, provider, pro, viewType }) {
  let seq = 0;
  const pending = new Map(); // id -> { entry, resolve, reject, timer }
  let channel = null;
  const say = (m, ...b) => vscode.window.showInformationMessage(m, ...b);
  const warn = (m) => vscode.window.showWarningMessage(m);
  const nameOf = (u) => path.posix.basename(u.path);

  // From the provider: 'shrunkImage' (already checked by protocol.js).
  function onMessage(entry, m) {
    const p = pending.get(m.id);
    if (!p || p.entry !== entry) return;
    pending.delete(m.id);
    clearTimeout(p.timer);
    if (m.error) p.reject(new Error(m.error)); else p.resolve({ jpeg: m.jpeg, png: m.png });
  }

  function onPanelClosed(entry) {
    for (const [id, p] of [...pending]) if (p.entry === entry) { pending.delete(id); clearTimeout(p.timer); p.reject(Object.assign(new Error('The deck was closed.'), { closed: true })); }
  }

  // The codec: the webview of an open viewer decodes, resizes and encodes one picture.
  const webviewCodec = (entry) => (job) => new Promise((resolve, reject) => {
    const id = ++seq;
    const timer = setTimeout(() => { pending.delete(id); reject(new Error('the picture took more than 90 seconds')); }, PICTURE_TIMEOUT_MS);
    pending.set(id, { entry, resolve, reject, timer });
    entry.panel.webview.postMessage({ type: 'shrinkImage', id, data: plain(job.data), mime: job.mime, width: job.width, height: job.height, jpeg: !!job.want.jpeg, png: !!job.want.png, quality: job.quality });
  });

  const sameUri = (a, b) => a && b && a.toString() === b.toString();

  // The viewer panel of this deck, opened in the viewer when it is not open yet.
  async function viewerFor(uri) {
    const find = () => [...(provider.entries || [])].find((e) => sameUri(e.uri, uri) && e.ready);
    let e = find();
    if (e) return e;
    await vscode.commands.executeCommand('vscode.openWith', uri, viewType, { preserveFocus: true, preview: false });
    const t0 = Date.now();
    while (!(e = find()) && Date.now() - t0 < VIEWER_TIMEOUT_MS) await new Promise((r) => setTimeout(r, 100));
    return e || null;
  }

  async function exists(u) { try { await vscode.workspace.fs.stat(u); return true; } catch { return false; } }

  function show(text) {
    if (!channel) channel = vscode.window.createOutputChannel(CHANNEL);
    channel.clear();
    channel.append(text);
    return channel;
  }

  /**
   * arg: a Uri (Explorer menu) or { uri, preset, quiet } (scripts and checks). Returns the result object when a
   * file was written, else undefined. A try of the free Pro trial is used only when the file was written.
   */
  async function compressDeck(arg) {
    const opt = arg && arg.path && arg.scheme ? { uri: arg } : (arg && typeof arg === 'object' ? arg : {});
    if (!(await pro.check('compress'))) return;
    let uri = opt.uri;
    if (!uri) {
      const a = provider.active;
      if (a && a.uri && C.OOXML_EXT.test(a.uri.path)) uri = a.uri;
    }
    if (!uri) {
      const picked = await vscode.window.showOpenDialog({ title: 'Deck to compress', canSelectFiles: true, canSelectFolders: false, canSelectMany: false, filters: { PowerPoint: ['pptx', 'pptm', 'ppsx', 'potx'] }, openLabel: 'Compress' });
      if (!picked || !picked[0]) return;
      uri = picked[0];
    }
    const name = nameOf(uri);
    if (!C.OOXML_EXT.test(name)) {
      return warn(/\.(ppt|pps|pot)$/i.test(name) ? name + ' is an old PowerPoint 97-2003 file. Save it as .pptx in PowerPoint first, then compress the .pptx.' : name + ' is not a .pptx deck. Compress Deck works on .pptx, .pptm, .ppsx and .potx files.');
    }
    let preset = C.PRESETS[opt.preset];
    if (!preset) {
      const rows = Object.values(C.PRESETS).map((p) => ({ label: p.label, description: p.id === 'screen' ? 'default' : '', detail: p.detail, id: p.id }));
      const pick = await vscode.window.showQuickPick([...rows, ...pro.buyRowItem()], { title: 'Compress ' + name + ': picture size (Zovo Pro)', placeHolder: 'Pictures larger than needed for this size are made smaller. A new file is written; the deck stays as it is.' });
      if (!pick) return;
      if (pro.isBuyRow(pick)) { await pro.buyNow(); return; }
      preset = C.PRESETS[pick.id];
    }
    let bytes;
    try { bytes = await vscode.workspace.fs.readFile(uri); } catch (e) { return warn('Could not read ' + name + ': ' + ((e && e.message) || e)); }
    let plan;
    try { plan = C.planDeck(bytes, { preset: preset.id }); } catch (e) {
      return warn('Could not compress ' + name + '. ' + (e instanceof C.DeckError ? e.message : 'The file could not be read as a deck: ' + ((e && e.message) || e)));
    }
    const count = plan.pictures.length;
    if (C.nothingToDo(plan)) {
      return say('Nothing to shrink in ' + name + '. ' + (count ? 'All ' + count + ' picture' + (count === 1 ? ' is' : 's are') + ' already small enough for ' + preset.label + '.' : 'It has no pictures.') + ' No file was written.');
    }
    let run = { results: new Map(), cancelled: false };
    if (plan.jobs.length) {
      const entry = await viewerFor(uri);
      if (!entry) return warn('The viewer for ' + name + ' did not open, so the pictures could not be shrunk. No file was written.');
      let closed = false;
      run = await vscode.window.withProgress({ location: vscode.ProgressLocation.Notification, title: 'Compressing ' + name, cancellable: true }, async (progress, token) => {
        let last = 0;
        const codec = webviewCodec(entry);
        return C.runJobs(plan, async (job) => {
          try { return await codec(job); } catch (e) { if (e.closed) closed = true; throw e; }
        }, {
          isCancelled: () => closed || !!(token && token.isCancellationRequested),
          onProgress: (i, total, job) => {
            const pctDone = Math.round((i / Math.max(1, total)) * 100);
            progress.report({ message: job ? 'picture ' + (i + 1) + ' of ' + total + ' (' + C.mb(job.picture.bytes) + ')' : 'writing the file', increment: pctDone - last });
            last = pctDone;
          },
        });
      });
      if (closed) return warn('The deck was closed while it was being compressed. No file was written.');
      if (run.cancelled) return say('Compress Deck stopped. No file was written.');
    }
    const built = C.buildPackage(plan, run.results);
    if (built.bytes.length >= plan.beforeBytes * 0.99) {
      return say('Nothing to shrink in ' + name + '. The pictures are already small enough for ' + preset.label + ' and the copy would not be smaller. No file was written.');
    }
    const check = C.verifyPackage(built.bytes, { allowMissing: C.missingTargets(plan.pkg) });
    if (!check.ok || check.slides !== plan.slides) {
      return warn('Compress Deck stopped: the new file did not pass its check (' + (check.problems[0] || 'slide count changed') + '). No file was written. The deck is not changed.');
    }
    const dir = vscode.Uri.joinPath(uri, '..');
    const outName = await C.outputName(name, (n) => exists(vscode.Uri.joinPath(dir, n)));
    const target = vscode.Uri.joinPath(dir, outName);
    await vscode.workspace.fs.writeFile(target, built.bytes);
    await pro.commit('compress');
    const report = C.reportText(plan, built.bytes.length, name, outName);
    show(report);
    const result = { target, before: plan.beforeBytes, after: built.bytes.length, slides: check.slides, resized: plan.pictures.filter((p) => p.action === 'resized').length, savedAgain: plan.pictures.filter((p) => p.action === 'saved again').length, removed: plan.unused.map((u) => u.part), merged: plan.duplicates.map((d) => d.part), renamed: [...built.renamed.entries()], pictures: plan.pictures, report };
    const msg = 'Saved ' + outName + ': ' + C.summary(plan, built.bytes.length) + '.';
    if (opt.quiet) return result;
    say(msg, 'Open', 'Reveal', 'Show Details').then(async (pick) => {
      if (pick === 'Open') await vscode.commands.executeCommand('vscode.openWith', target, viewType);
      else if (pick === 'Reveal') await vscode.commands.executeCommand('revealFileInOS', target);
      else if (pick === 'Show Details') show(report).show(true);
    });
    return result;
  }

  return { compressDeck, onMessage, onPanelClosed, _pending: pending };
}

module.exports = { createCompressTool, PICTURE_TIMEOUT_MS };
