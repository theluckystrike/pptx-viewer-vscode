'use strict';
// Zovo Pro "Deck Check" (extension host side): checks the open deck (or the right-clicked one) with
// src/deckcheck.js and shows the report in a tab next to it. "Open slide N" moves the viewer to that slide, a web link
// opens in the browser only when the user clicks it, and the report saves as HTML, Markdown or CSV.
// A free try is used only after a report is shown. A broken or password-protected file, an old .ppt or Escape use none.
// No network. The installed-font list is read from this computer's font folders (src/fontscan.js).
const path = require('path');
const crypto = require('crypto');
const D = require('./deckcheck');
const { installedFonts } = require('./fontscan');

const OOXML_EXT = /\.(pptx|pptm|ppsx|potx)$/i;
const VIEWER_TIMEOUT_MS = 20000;

function createCheckTool({ vscode, provider, pro, viewType, fonts }) {
  const readFonts = fonts || (() => installedFonts().names);
  // Not awaited: a message's promise settles only when the user closes it, and the command must end now.
  const warn = (m) => { vscode.window.showWarningMessage(m); };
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
    if (e.panel.reveal) { try { e.panel.reveal(vscode.ViewColumn ? vscode.ViewColumn.One : 1); } catch { /* panel gone */ } }
    e.panel.webview.postMessage({ type: 'goto', slide: n });
    return true;
  }

  async function save(result, what, uri) {
    const kinds = { html: ['HTML report', 'html', () => D.reportHtml(result, { interactive: false })], md: ['Markdown', 'md', () => D.toMarkdown(result)], csv: ['CSV', 'csv', () => D.toCsv(result)] };
    const k = kinds[what];
    if (!k) return;
    const base = result.name.replace(/\.[^.]+$/, '') + ' (deck check).' + k[1];
    const defaultUri = uri && uri.scheme === 'file' ? vscode.Uri.joinPath(uri, '..', base) : undefined;
    const target = await vscode.window.showSaveDialog({ defaultUri, filters: { [k[0]]: [k[1]] }, saveLabel: 'Save' });
    if (!target) return;
    await vscode.workspace.fs.writeFile(target, Buffer.from(k[2](), 'utf8'));
    vscode.window.setStatusBarMessage('$(check) Saved ' + path.posix.basename(target.path), 4000);
    return target;
  }

  function webLinks(result) {
    const set = new Set();
    for (const f of result.findings) if (f.links) for (const l of f.links) set.add(l.url);
    return set;
  }

  function showReport(result, uri) {
    const panel = vscode.window.createWebviewPanel('pptxViewer.deckCheck', 'Deck Check: ' + result.name, vscode.ViewColumn ? vscode.ViewColumn.Beside : 2, { enableScripts: true, retainContextWhenHidden: true });
    const nonce = crypto.randomBytes(16).toString('hex');
    const csp = "default-src 'none'; style-src 'nonce-" + nonce + "'; script-src 'nonce-" + nonce + "'";
    panel.webview.html = D.reportHtml(result, { interactive: true, nonce, csp });
    const links = webLinks(result);
    const sub = panel.webview.onDidReceiveMessage(async (m) => {
      if (!m || typeof m !== 'object') return;
      if (m.type === 'openSlide' && Number.isInteger(m.slide) && m.slide >= 1 && m.slide <= result.slides) await openSlide(uri, m.slide);
      else if (m.type === 'save' && ['html', 'csv', 'md'].includes(m.what)) await save(result, m.what, uri);
      // Only a web link that is in this deck, and only http(s): VS Code still asks before it opens a site.
      else if (m.type === 'openUrl' && typeof m.url === 'string' && links.has(m.url) && /^https?:\/\//i.test(m.url)) await vscode.env.openExternal(vscode.Uri.parse(m.url, true));
    });
    reports.add(panel);
    panel.onDidDispose(() => { reports.delete(panel); if (sub && sub.dispose) sub.dispose(); });
    return panel;
  }

  /**
   * arg: the right-clicked Uri, or { uri, quiet } for scripts and checks. Returns { result, panel } when a report
   * was made, else undefined.
   */
  async function checkDeck(arg) {
    const opt = arg && arg.path && arg.scheme ? { uri: arg } : (arg && typeof arg === 'object' && !Array.isArray(arg) ? arg : {});
    if (!(await pro.check('check'))) return;
    let uri = opt.uri;
    if (!uri) {
      const a = provider.active;
      if (a && a.uri) uri = a.uri;
    }
    if (!uri) {
      const picked = await vscode.window.showOpenDialog({ title: 'Deck to check', canSelectFiles: true, canSelectFolders: false, canSelectMany: false, filters: { PowerPoint: ['pptx', 'pptm', 'ppsx', 'potx'] }, openLabel: 'Check' });
      if (!picked || !picked[0]) return;
      uri = picked[0];
    }
    const name = nameOf(uri);
    if (!OOXML_EXT.test(name)) return warn(name + (/\.(ppt|pps|pot)$/i.test(name) ? ' is an old PowerPoint 97-2003 file. Save it as .pptx in PowerPoint first, then check it.' : ' is not a .pptx deck.'));
    let bytes;
    try { bytes = await vscode.workspace.fs.readFile(uri); } catch (e) { return warn('Could not read ' + name + ': ' + ((e && e.message) || e)); }
    let result;
    try {
      result = await vscode.window.withProgress({ location: vscode.ProgressLocation.Notification, title: 'Checking ' + name, cancellable: false }, async () => {
        // The extension host runs on the remote machine in Remote SSH, WSL and containers: its fonts are not the
        // fonts of the computer the deck is shown on, so they are not used.
        const remote = !!(vscode.env && vscode.env.remoteName);
        let installed = null;
        if (!remote) { try { installed = readFonts(); } catch { installed = null; } }
        return D.checkDeck(bytes, { name, installed, installedNote: remote ? 'Installed fonts were not checked: VS Code runs this extension on the remote machine (' + vscode.env.remoteName + '), whose fonts are not the ones your computer shows. Embedding and common Office fonts are checked.' : undefined });
      });
    } catch (e) {
      return warn('Deck Check stopped. ' + (e instanceof D.CheckError ? e.message : 'The deck could not be checked: ' + ((e && e.message) || e)));
    }
    if (opt.quiet) { await pro.commit('check'); return { result }; }
    const panel = showReport(result, uri);
    await pro.commit('check');
    return { result, panel };
  }

  return { checkDeck, openSlide, save, _reports: reports };
}

module.exports = { createCheckTool };
