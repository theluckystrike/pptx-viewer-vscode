'use strict';
// Zovo Pro "Compare Two Decks" (extension host side): asks for the other deck (a .pptx file, or the Git HEAD
// version when the deck is tracked and changed), compares in this process with src/compare.js, and shows a report
// tab. "Open slide N" moves the viewer to that slide. Save as HTML, and the change list as CSV or Markdown.
// A free try is used only after the report is shown. Identical decks, a broken or password-protected file, Escape
// or Cancel use none. No network; Git runs only for "Git HEAD", with no shell.
const path = require('path');
const crypto = require('crypto');
const { execFile } = require('child_process');
const C = require('./compare');

const GIT_TIMEOUT_MS = 30000;
const GIT_MAX_BYTES = 400 * 1024 * 1024;
const OOXML_EXT = /\.(pptx|pptm|ppsx|potx)$/i;
const VIEWER_TIMEOUT_MS = 20000;

function git(cwd, args, o) {
  return new Promise((resolve) => {
    execFile('git', ['-c', 'core.quotepath=off', '-c', 'core.fsmonitor=false', ...args], { cwd, timeout: GIT_TIMEOUT_MS, maxBuffer: GIT_MAX_BYTES, encoding: 'buffer', windowsHide: true, ...(o || {}) }, (err, stdout) => {
      resolve({ code: err ? (typeof err.code === 'number' ? err.code : -1) : 0, out: stdout || Buffer.alloc(0) });
    });
  });
}

/** The committed (HEAD) bytes of a local file when it is tracked and differs from HEAD, else { reason }. */
async function gitHeadVersion(file) {
  const dir = path.dirname(file);
  const top = await git(dir, ['rev-parse', '--show-toplevel']);
  if (top.code !== 0) return { reason: 'not in a Git repository' };
  const root = top.out.toString('utf8').trim();
  const rel = path.relative(require('fs').realpathSync(root), require('fs').realpathSync(file)).split(path.sep).join('/');
  if ((await git(root, ['ls-files', '--error-unmatch', '--', rel])).code !== 0) return { reason: 'not tracked by Git' };
  if ((await git(root, ['cat-file', '-e', 'HEAD:' + rel])).code !== 0) return { reason: 'not committed yet' };
  // The committed blob is compared byte for byte with the file (no git diff, so no clean filter or external diff runs).
  const show = await git(root, ['cat-file', 'blob', 'HEAD:' + rel]);
  if (show.code !== 0) return { reason: 'could not read it from Git' };
  if (show.out.equals(require('fs').readFileSync(file))) return { reason: 'same as the last commit' };
  return { bytes: new Uint8Array(show.out.buffer, show.out.byteOffset, show.out.length), rel };
}

function createCompareTool({ vscode, provider, pro, viewType, gitHead }) {
  const readGit = gitHead || gitHeadVersion;
  const say = (m, ...b) => vscode.window.showInformationMessage(m, ...b);
  const warn = (m) => vscode.window.showWarningMessage(m);
  const nameOf = (u) => path.posix.basename(u.path);
  const sameUri = (a, b) => a && b && a.toString() === b.toString();
  const reports = new Set();

  async function viewerFor(uri) {
    const find = () => [...(provider.entries || [])].find((e) => sameUri(e.uri, uri) && e.ready);
    let e = find();
    if (e) return e;
    await vscode.commands.executeCommand('vscode.openWith', uri, viewType, { preserveFocus: false, preview: false });
    const t0 = Date.now();
    while (!(e = find()) && Date.now() - t0 < VIEWER_TIMEOUT_MS) await new Promise((r) => setTimeout(r, 100));
    return e || null;
  }

  async function openSlide(uri, n) {
    if (!Number.isInteger(n) || n < 1) return false;
    const e = await viewerFor(uri);
    if (!e) return false;
    if (e.panel.reveal) { try { e.panel.reveal(); } catch { /* panel gone */ } }
    e.panel.webview.postMessage({ type: 'goto', slide: n });
    return true;
  }

  async function save(result, what, names, uri) {
    const base = names.b.replace(/\.[^.]+$/, '') + ' vs ' + names.a.replace(/\.[^.]+$/, '');
    const kinds = { html: ['HTML report', 'html', () => C.reportHtml(result, { nameA: names.a, nameB: names.b, interactive: false })], csv: ['CSV change list', 'csv', () => C.toCsv(result)], md: ['Markdown change list', 'md', () => C.toMarkdown(result, names.a, names.b)] };
    const k = kinds[what];
    if (!k) return;
    const dir = uri && uri.scheme === 'file' ? vscode.Uri.joinPath(uri, '..') : undefined;
    const defaultUri = dir ? vscode.Uri.joinPath(dir, base + ' (comparison).' + k[1]) : undefined;
    const target = await vscode.window.showSaveDialog({ defaultUri, filters: { [k[0]]: [k[1]] }, saveLabel: 'Save' });
    if (!target) return;
    await vscode.workspace.fs.writeFile(target, Buffer.from(k[2](), 'utf8'));
    vscode.window.setStatusBarMessage('$(check) Saved ' + path.posix.basename(target.path), 4000);
    return target;
  }

  function showReport(result, names, uri) {
    const panel = vscode.window.createWebviewPanel('pptxViewer.compareReport', 'Compare: ' + names.b, vscode.ViewColumn ? vscode.ViewColumn.Beside : 2, { enableScripts: true, retainContextWhenHidden: true });
    const nonce = crypto.randomBytes(16).toString('hex');
    const csp = "default-src 'none'; style-src 'nonce-" + nonce + "'; script-src 'nonce-" + nonce + "'";
    panel.webview.html = C.reportHtml(result, { nameA: names.a, nameB: names.b, interactive: true, nonce, csp });
    const sub = panel.webview.onDidReceiveMessage(async (m) => {
      if (!m || typeof m !== 'object') return;
      if (m.type === 'openSlide' && Number.isInteger(m.slide) && m.slide >= 1 && m.slide <= result.summary.slidesAfter) await openSlide(uri, m.slide);
      else if (m.type === 'save' && ['html', 'csv', 'md'].includes(m.what)) await save(result, m.what, names, uri);
    });
    reports.add(panel);
    panel.onDidDispose(() => { reports.delete(panel); if (sub && sub.dispose) sub.dispose(); });
    return panel;
  }

  /**
   * arg: the right-clicked Uri, the Explorer selection (2nd argument), or { uri, other, head, quiet } for scripts and
   * checks. Returns { result, names, panel } when a report was shown, else undefined.
   */
  async function compareDecks(arg, list) {
    const opt = arg && arg.path && arg.scheme ? { uri: arg } : (arg && typeof arg === 'object' && !Array.isArray(arg) ? arg : {});
    const selected = Array.isArray(list) ? list.filter((u) => u && u.path && u.scheme) : [];
    if (!(await pro.check('compare'))) return;
    let uri = opt.uri;
    let other = opt.other;
    let useHead = !!opt.head;
    if (selected.length === 2 && !other) {
      // Two decks selected: the older file (by modified time) is "before".
      const times = await Promise.all(selected.map(async (u) => { try { return (await vscode.workspace.fs.stat(u)).mtime || 0; } catch { return 0; } }));
      const order = times[0] <= times[1] ? [0, 1] : [1, 0];
      other = selected[order[0]]; uri = selected[order[1]];
    }
    if (!uri) {
      const a = provider.active;
      if (a && a.uri && OOXML_EXT.test(a.uri.path)) uri = a.uri;
    }
    if (!uri) {
      const picked = await vscode.window.showOpenDialog({ title: 'Deck to compare (the newer one)', canSelectFiles: true, canSelectFolders: false, canSelectMany: false, filters: { PowerPoint: ['pptx', 'pptm', 'ppsx', 'potx'] }, openLabel: 'Compare' });
      if (!picked || !picked[0]) return;
      uri = picked[0];
    }
    const name = nameOf(uri);
    if (!OOXML_EXT.test(name)) return warn(name + (/\.(ppt|pps|pot)$/i.test(name) ? ' is an old PowerPoint 97-2003 file. Save it as .pptx in PowerPoint first, then compare.' : ' is not a .pptx deck.'));
    let head = null;
    if (!other && !useHead) {
      // Git runs only in a trusted workspace (a repository's own config could name programs to run).
      if (uri.scheme === 'file' && vscode.workspace.isTrusted !== false) head = await readGit(uri.fsPath);
      const rows = [{ label: 'Another .pptx file...', description: 'pick the deck to compare with', id: 'file' }];
      if (head && head.bytes) rows.push({ label: 'Git HEAD version', description: 'the last commit of ' + name, id: 'head' });
      else if (head && head.reason !== 'not in a Git repository') rows.push({ label: 'Git HEAD version (not available)', description: head.reason, detail: 'Needs a deck that is tracked by Git and changed since the last commit.', id: 'nohead' });
      const pick = await vscode.window.showQuickPick([...rows, ...pro.buyRowItem()], { title: 'Compare ' + name + ' with... (Zovo Pro)', placeHolder: 'The open deck is the new one. Pick what it is compared with.' });
      if (!pick) return;
      if (pro.isBuyRow(pick)) { await pro.buyNow(); return; }
      if (pick.id === 'nohead') return say('No Git version to compare: ' + name + ' is ' + head.reason + '.');
      if (pick.id === 'head') useHead = true;
      else {
        const picked = await vscode.window.showOpenDialog({ title: 'Compare ' + name + ' with', canSelectFiles: true, canSelectFolders: false, canSelectMany: false, filters: { PowerPoint: ['pptx', 'pptm', 'ppsx', 'potx'] }, openLabel: 'Compare' });
        if (!picked || !picked[0]) return;
        other = picked[0];
      }
    }
    let bytesB; let bytesA; let nameA;
    try { bytesB = await vscode.workspace.fs.readFile(uri); } catch (e) { return warn('Could not read ' + name + ': ' + ((e && e.message) || e)); }
    if (useHead) {
      if (!head) head = uri.scheme !== 'file' ? { reason: 'not a local file' } : vscode.workspace.isTrusted === false ? { reason: 'in a workspace that is not trusted' } : await readGit(uri.fsPath);
      if (!head.bytes) return say('No Git version to compare: ' + name + ' is ' + head.reason + '.');
      bytesA = head.bytes; nameA = name + ' (Git HEAD)';
    } else {
      nameA = nameOf(other);
      try { bytesA = await vscode.workspace.fs.readFile(other); } catch (e) { return warn('Could not read ' + nameA + ': ' + ((e && e.message) || e)); }
    }
    let result;
    try {
      const a = C.readDeckForCompare(bytesA, nameA);
      const b = C.readDeckForCompare(bytesB, name);
      result = await vscode.window.withProgress({ location: vscode.ProgressLocation.Notification, title: 'Comparing ' + name, cancellable: false }, async () => C.compareDecks(a, b));
    } catch (e) {
      return warn('Compare stopped. ' + (e instanceof C.CompareError ? e.message : 'The decks could not be compared: ' + ((e && e.message) || e)));
    }
    if (result.noChanges) { say('No changes: ' + nameA + ' and ' + name + ' have the same titles, text, notes, tables, pictures and layouts on ' + result.summary.slidesAfter + ' slides.'); return; }
    const names = { a: nameA, b: name };
    if (opt.quiet) { await pro.commit('compare'); return { result, names }; }
    const panel = showReport(result, names, uri);
    await pro.commit('compare');
    return { result, names, panel };
  }

  return { compareDecks, openSlide, save, gitHeadVersion: readGit, _reports: reports };
}

module.exports = { createCompareTool, gitHeadVersion };
