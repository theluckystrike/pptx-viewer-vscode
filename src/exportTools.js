'use strict';
const reach1 = require('./license/reach1'); // CONV6: pick marks
// Zovo Pro exports (extension host side): every slide as PNG, the deck as one PDF, and a folder of decks to
// Markdown. Slide pictures are drawn by the webview (the same code as the free "Save as PNG") and sent here one
// at a time; this file asks where to save, checks every picture and writes the files. No network.
const path = require('path');
const { imagesToPdf, slideSizePt, jpegInfo } = require('./pdfwriter');
const { deckToMarkdown, mdEscapeInline } = require('./pptx');
const { isPng } = require('./protocol');
const MDP = require('./mdPictures');
const HO = require('./handouts');

const SLIDE_TIMEOUT_MS = 60000; // per slide; a slow slide resets the clock
const DECK_EXT = /\.(pptx|ppsx|potx|pptm|ppt|pps|pot)$/i;
// Decks whose slides the viewer draws, so PNG and PDF export work (the Explorer menu shows on these).
const DRAWN_EXT = /\.(pptx|pptm|ppsx|potx)$/i;
const LEGACY_EXT = /\.(ppt|pps|pot)$/i;
const VIEWER_TIMEOUT_MS = 60000;
const SKIP_DIRS = new Set(['node_modules', '.git', '.svn', '.hg', '__pycache__', '.venv', 'venv']);
const MAX_DECKS = 2000;
const MAX_DEPTH = 12;
const MAX_DECK_BYTES = 300 * 1024 * 1024;

/** "deck-slide-07.png": zero-padded to the slide count so the files sort in slide order. */
function slideFileName(base, n, total, ext) {
  const w = Math.max(2, String(total).length);
  return base + '-slide-' + String(n).padStart(w, '0') + '.' + ext;
}

/** Deck file name without its extension. */
function deckBase(fileName) {
  return String(fileName || 'deck').replace(/\.[^.\/]+$/, '') || 'deck';
}

/** One Markdown file for many decks: a heading per deck (its path), slides one level below. */
function combinedMarkdown(items) {
  const lines = ['# Slides', ''];
  const ok = items.filter((x) => x.markdown);
  lines.push(ok.length + ' deck' + (ok.length === 1 ? '' : 's') + ', ' + ok.reduce((n, x) => n + x.slides, 0) + ' slides.', '');
  for (const x of ok) {
    // deckToMarkdown gives "# file" then "## slide" headings: one level down under the deck's path.
    const body = x.markdown.replace(/^# .*\n/, '').replace(/^## /gm, '### ').trim();
    lines.push('## ' + mdEscapeInline(x.rel), '', body, '');
  }
  const bad = items.filter((x) => !x.markdown);
  if (bad.length) {
    lines.push('## Not converted', '');
    for (const x of bad) lines.push('- ' + mdEscapeInline(x.rel) + ': ' + mdEscapeInline(x.error || 'unknown error'));
    lines.push('');
  }
  return lines.join('\n');
}

/** Explorer arguments (the right-clicked uri, then every selected uri) as a list of uris; [] from the palette. */
function explorerUris(arg, list) {
  const isUri = (u) => !!u && typeof u === 'object' && typeof u.scheme === 'string' && typeof u.path === 'string';
  const all = Array.isArray(list) && list.some(isUri) ? list.filter(isUri) : isUri(arg) ? [arg] : [];
  const seen = new Set();
  return all.filter((u) => { const k = u.toString(); if (seen.has(k)) return false; seen.add(k); return true; });
}

function createExportTools({ vscode, provider, pro, readDeck, compress, compare, check, readAloud, presenter, viewType = 'pptxViewer.preview' }) {
  let seq = 0;
  const jobs = new Map(); // id -> job

  const say = (m, ...b) => vscode.window.showInformationMessage(m, ...b);
  const warn = (m) => vscode.window.showWarningMessage(m);
  const nameOf = (u) => path.posix.basename(u.path);
  const dirOf = (u) => vscode.Uri.joinPath(u, '..');

  const TEXT_ONLY = 'This deck is shown as text only, so there are no slide pictures to export. "Decks in a folder to Markdown" works for it.';

  // True when the viewer of this entry has drawn slide pictures; else says why not.
  function hasPictures(e) {
    if (e.rendered && e.rendered.slides) return true;
    if (e.rendered) say(nameOf(e.uri) + ' has no slides to export.');
    else if (e.loadError) say('Could not open ' + nameOf(e.uri) + ': ' + e.loadError);
    else if (!e.deck) say('The deck is still loading. Try again in a moment.');
    else if (e.deck.textOnly || LEGACY_EXT.test(e.uri.path) || e.waitRender === false) say(TEXT_ONLY);
    else if (e.lastError) say(e.lastError);
    else say('The slides are still being drawn. Try again in a moment.');
    return false;
  }

  const sameUri = (a, b) => !!a && !!b && a.toString() === b.toString();
  // Loaded and drawn, or known that it will not be drawn.
  const settled = (e) => !!(e.loadError || e.rendered || e.lastError || (e.deck && e.waitRender === false));

  // The viewer of a deck from the Explorer. The slide pictures are drawn by the viewer's webview, so a deck that is
  // not open yet is opened in the viewer first, and the export runs there. null when it did not open in time.
  async function viewerFor(uri) {
    const find = () => [...(provider.entries || [])].find((e) => sameUri(e.uri, uri) && e.ready && settled(e));
    let e = find();
    if (e) return e;
    if (![...(provider.entries || [])].some((x) => sameUri(x.uri, uri))) {
      await vscode.commands.executeCommand('vscode.openWith', uri, viewType, { preview: false });
    }
    const t0 = Date.now();
    while (!(e = find()) && Date.now() - t0 < VIEWER_TIMEOUT_MS) await new Promise((r) => setTimeout(r, 100));
    return e || null;
  }

  // The deck for an export: the right-clicked deck (opened in the viewer when needed), else the deck shown in the
  // viewer, else one picked in a dialog. Asks for the free try (pro.check) before any other question.
  async function deckFor(feature, uri) {
    if (!uri) {
      const e = provider.active || [...(provider.entries || [])].find((x) => x.panel && x.panel.visible);
      if (e) return hasPictures(e) && (await pro.check(feature)) ? e : null;
      const picked = await vscode.window.showOpenDialog({ title: 'Deck to export', canSelectFiles: true, canSelectFolders: false, canSelectMany: false, filters: { PowerPoint: ['pptx', 'pptm', 'ppsx', 'potx'] }, openLabel: 'Export' });
      if (!picked || !picked[0]) return null;
      uri = picked[0];
    }
    const name = nameOf(uri);
    if (!DRAWN_EXT.test(name)) { say(LEGACY_EXT.test(name) ? TEXT_ONLY : name + ' is not a PowerPoint deck.'); return null; }
    if (!(await pro.check(feature))) return null;
    const e = await viewerFor(uri);
    if (!e) { warn('The viewer for ' + name + ' did not finish drawing the slides, so nothing was exported.'); return null; }
    return hasPictures(e) ? e : null;
  }

  // Explorer (uri, selected uris): each selected deck in turn, stopping at the first one that wrote nothing
  // (Escape, cancel, no tries left). Palette and Export menu: one deck. Returns the result of the last deck.
  async function eachDeck(feature, arg, list, run) {
    const uris = explorerUris(arg, list);
    const decks = uris.filter((u) => DRAWN_EXT.test(u.path));
    if (!uris.length) { const e = await deckFor(feature); return e ? run(e) : undefined; }
    if (!decks.length) return deckFor(feature, uris[0]);
    let out;
    for (const u of decks) {
      const e = await deckFor(feature, u);
      out = e ? await run(e) : undefined;
      if (!out) break;
    }
    return out;
  }

  // Asks the webview for every slide picture. onSlide(n, bytes) is awaited per slide. Resolves
  // { count, failed: [n], cancelled } or { error }.
  function runExport(entry, format, onSlide, progress, token) {
    const id = ++seq;
    return new Promise((resolve) => {
      const job = { id, entry, format, onSlide, progress, resolve, timer: null, chain: Promise.resolve(), done: false, total: entry.rendered.slides, got: 0 };
      const fail = (error) => { if (job.done) return; job.done = true; clearTimeout(job.timer); jobs.delete(id); resolve({ error }); };
      job.arm = () => { clearTimeout(job.timer); job.timer = setTimeout(() => fail('A slide took more than a minute to draw.'), SLIDE_TIMEOUT_MS); };
      job.fail = fail;
      jobs.set(id, job);
      job.arm();
      if (token) token.onCancellationRequested(() => { entry.panel.webview.postMessage({ type: 'exportCancel', id }); });
      entry.panel.webview.postMessage({ type: 'exportSlides', id, format });
    });
  }

  // PROVAL2: notes the built-in PDF font cannot write, drawn as pictures by the webview. Resolves [{ jpeg, scale }]
  // (one per notes box) or null when the webview could not draw them.
  const NOTES_PIC_TIMEOUT_MS = 30000;
  const notesJobs = new Map();
  function notesPictures(entry, text, geo) {
    const id = ++seq;
    return new Promise((resolve) => {
      const timer = setTimeout(() => { notesJobs.delete(id); resolve(null); }, NOTES_PIC_TIMEOUT_MS);
      notesJobs.set(id, { entry, done: (images) => { clearTimeout(timer); notesJobs.delete(id); resolve(images); } });
      entry.panel.webview.postMessage({ type: 'notesPictures', id, text, widthPt: geo.notes.w, firstPt: geo.notes.h, nextPt: geo.next.h, fontPt: HO.NOTES_FONT, leadPt: HO.NOTES_LEAD, scale: 3 });
    });
  }

  // From the provider: 'exportSlide', 'exportDone' and 'notesPictures' (already checked by protocol.js).
  function onMessage(entry, m) {
    if (m.type === 'notesPictures') {
      const nj = notesJobs.get(m.id);
      if (nj && nj.entry === entry) nj.done(m.error || !m.images.length ? null : m.images.map((jpeg) => ({ jpeg, scale: 3 })));
      return;
    }
    const job = jobs.get(m.id);
    if (!job || job.entry !== entry || job.done) return;
    if (m.type === 'exportSlide') {
      job.arm();
      const okType = job.format === 'png' ? isPng(m.data) : !!jpegInfo(m.data);
      if (!okType) return job.fail('Slide ' + m.slide + ' did not come back as a picture.');
      job.got++;
      if (job.progress) job.progress.report({ message: 'slide ' + m.slide + ' of ' + job.total, increment: 100 / Math.max(1, job.total) });
      job.chain = job.chain.then(() => job.onSlide(m.slide, m.data)).catch((e) => job.fail(String((e && e.message) || e)));
    } else if (m.type === 'exportDone') {
      job.chain.then(() => {
        if (job.done) return;
        job.done = true;
        clearTimeout(job.timer);
        jobs.delete(job.id);
        job.resolve(m.error ? { error: m.error } : { count: job.got, failed: m.failed || [], cancelled: !!m.cancelled });
      });
    }
  }

  function onPanelClosed(entry) {
    for (const job of [...jobs.values()]) if (job.entry === entry) job.fail('The deck was closed.');
    for (const nj of [...notesJobs.values()]) if (nj.entry === entry) nj.done(null);
  }

  const progressOpts = (title) => ({ location: vscode.ProgressLocation.Notification, title, cancellable: true });
  const failedNote = (failed) => (failed && failed.length ? ' Slide' + (failed.length === 1 ? ' ' : 's ') + failed.join(', ') + (failed.length === 1 ? ' could' : ' could') + ' not be drawn and ' + (failed.length === 1 ? 'is' : 'are') + ' left out.' : '');

  // Every slide as PNG. From the Explorer: exportPngs(uri, selectedUris).
  const exportPngs = (arg, list) => eachDeck('images', arg, list, pngsOf);

  async function pngsOf(entry) {
    const base = deckBase(nameOf(entry.uri));
    const picked = await vscode.window.showOpenDialog({ title: 'Folder for the ' + entry.rendered.slides + ' slide pictures', canSelectFiles: false, canSelectFolders: true, canSelectMany: false, defaultUri: dirOf(entry.uri), openLabel: 'Save here' });
    if (!picked || !picked[0]) return;
    const folder = picked[0];
    const total = entry.rendered.slides;
    const targets = Array.from({ length: total }, (_, i) => vscode.Uri.joinPath(folder, slideFileName(base, i + 1, total, 'png')));
    let existing = 0;
    for (const t of targets) { try { await vscode.workspace.fs.stat(t); existing++; } catch { /* free */ } }
    if (existing) {
      const ok = await vscode.window.showWarningMessage(existing + ' of the ' + total + ' PNG files already exist in that folder.', { modal: true }, 'Replace them');
      if (ok !== 'Replace them') return;
    }
    const written = [];
    const r = await vscode.window.withProgress(progressOpts('Exporting ' + total + ' slides as PNG'), (progress, token) =>
      runExport(entry, 'png', async (n, bytes) => { const t = targets[n - 1]; await vscode.workspace.fs.writeFile(t, bytes); written.push(t); }, progress, token));
    if (r.error) return warn('Could not export the slides: ' + r.error + (written.length ? ' ' + written.length + ' PNG files were written.' : ''));
    if (r.cancelled) return say('Export stopped. ' + written.length + ' PNG file' + (written.length === 1 ? ' was' : 's were') + ' written.');
    if (!written.length) return warn('No slide could be drawn, so no PNG file was written.');
    await pro.commit('images');
    // Not awaited: the next selected deck does not wait for this message to close.
    Promise.resolve(say(written.length + ' slides saved as PNG in ' + nameOf(folder) + '.' + failedNote(r.failed), 'Reveal in Explorer'))
      .then((pick) => (pick === 'Reveal in Explorer' ? vscode.commands.executeCommand('revealInExplorer', written[0]) : undefined)).then(undefined, () => {});
    return written;
  }

  // The deck as one PDF. From the Explorer: exportPdf(uri, selectedUris).
  const exportPdf = (arg, list) => eachDeck('pdf', arg, list, pdfOf);

  async function pdfOf(entry) {
    const base = deckBase(nameOf(entry.uri));
    const target = await vscode.window.showSaveDialog({ title: 'Save the deck as PDF', defaultUri: vscode.Uri.joinPath(dirOf(entry.uri), base + '.pdf'), filters: { PDF: ['pdf'] }, saveLabel: 'Export PDF' });
    if (!target) return;
    const pages = [];
    const r = await vscode.window.withProgress(progressOpts('Exporting ' + entry.rendered.slides + ' slides to PDF'), (progress, token) =>
      runExport(entry, 'jpeg', async (n, bytes) => { pages.push({ n, jpeg: bytes }); }, progress, token));
    if (r.error) return warn('Could not export the PDF: ' + r.error);
    if (r.cancelled) return say('Export stopped. No PDF was written.');
    if (!pages.length) return warn('No slide could be drawn, so no PDF was written.');
    pages.sort((a, b) => a.n - b.n);
    const pdf = imagesToPdf(pages, Object.assign({ title: base }, slideSizePt(entry.deck)));
    await vscode.workspace.fs.writeFile(target, pdf);
    await pro.commit('pdf');
    Promise.resolve(say(pages.length + ' slides saved as ' + nameOf(target) + '.' + failedNote(r.failed), 'Open'))
      .then((pick) => (pick === 'Open' ? vscode.env.openExternal(target) : undefined)).then(undefined, () => {});
    return target;
  }

  // PROVAL2: notes pages (one slide and its speaker notes per page) or handouts (2, 3 with lines, 6 slides per page)
  // as one PDF. The free try is checked before the layout pick (deckFor); Escape at the pick or the save dialog uses
  // no try; the try is used once the PDF is written. From the Explorer: exportHandouts(uri, selectedUris).
  // arg.layout (a layout id) and arg.target (a Uri) skip the pick and the dialog (tests and scripts).
  const exportHandouts = (arg, list) => {
    const opts = arg && !arg.scheme && typeof arg === 'object' && !Array.isArray(arg) ? arg : null;
    return eachDeck('handouts', opts ? opts.uri : arg, list, (e) => handoutsOf(e, opts || {}));
  };

  async function handoutsOf(entry, opts) {
    let layout = HO.layoutById(opts.layout);
    if (!layout) {
      const pick = await vscode.window.showQuickPick([
        ...HO.LAYOUTS.map((l) => ({ label: l.label, detail: l.detail, id: l.id })),
        ...pro.buyRowItem(),
      ], { title: 'Notes pages and handouts as PDF (Zovo Pro)', placeHolder: 'Pick a layout for ' + nameOf(entry.uri) + ' (' + entry.rendered.slides + ' slides)' });
      if (!pick) return;
      if (pro.isBuyRow(pick)) { await pro.buyNow(); return; }
      layout = HO.layoutById(pick.id);
    }
    const base = deckBase(nameOf(entry.uri));
    const target = opts.target || await vscode.window.showSaveDialog({ title: 'Save the ' + layout.label.toLowerCase().replace(/:.*/, '') + ' as PDF', defaultUri: vscode.Uri.joinPath(dirOf(entry.uri), HO.defaultFileName(base, layout.id)), filters: { PDF: ['pdf'] }, saveLabel: 'Export PDF' });
    if (!target) return;
    const shots = [];
    const r = await vscode.window.withProgress(progressOpts('Drawing ' + entry.rendered.slides + ' slides for ' + nameOf(target)), (progress, token) =>
      runExport(entry, 'jpeg', async (n, bytes) => { shots.push({ n, jpeg: bytes }); }, progress, token));
    if (r.error) return warn('Could not export the PDF: ' + r.error);
    if (r.cancelled) return say('Export stopped. No PDF was written.');
    if (!shots.length) return warn('No slide could be drawn, so no PDF was written.');
    shots.sort((a, b) => a.n - b.n);
    const deck = entry.deck || { slides: [] };
    const paper = HO.paperFor(vscode.workspace.getConfiguration('pptxViewer').get('handoutPaper', 'auto'), vscode.env && vscode.env.language);
    const aspect = deck.widthPx > 0 && deck.heightPx > 0 ? deck.widthPx / deck.heightPx : 16 / 9;
    const slides = shots.map((s) => { const d = deck.slides[s.n - 1] || {}; return { n: s.n, jpeg: s.jpeg, notes: d.notes || '', hidden: !!d.hidden }; });
    const pictured = [];
    const unwritten = [];
    if (layout.id === 'notes') {
      const geo = HO.geometry('notes', paper, aspect);
      for (const s of slides) {
        if (!s.notes || HO.canWrite(s.notes)) continue;
        const pics = await notesPictures(entry, s.notes, geo);
        if (pics && pics.length) { s.picture = pics; pictured.push(s.n); } else unwritten.push(s.n);
      }
    }
    let made;
    try { made = HO.handoutsPdf({ layout: layout.id, slides, deckTitle: base, paper, aspect, date: HO.isoDate() }); }
    catch (e) { return warn('Could not export the PDF: ' + ((e && e.message) || e)); }
    await vscode.workspace.fs.writeFile(target, made.pdf);
    await pro.commit('handouts');
    const list = (ns) => (ns.length === 1 ? 'slide ' + ns[0] : 'slides ' + ns.slice(0, 10).join(', ') + (ns.length > 10 ? ' and ' + (ns.length - 10) + ' more' : ''));
    const what = layout.id === 'notes' ? 'notes pages' : layout.perPage + ' slides per page';
    const msg = nameOf(target) + ': ' + shots.length + ' slides, ' + what + ', ' + made.pages + ' page' + (made.pages === 1 ? '' : 's') + ' (' + paper.label + ').' + failedNote(r.failed) +
      (pictured.length ? ' The notes of ' + list(pictured) + ' use letters the built-in PDF font does not have, so they are drawn as a picture (readable, not searchable).' : '') +
      (unwritten.length ? ' The notes of ' + list(unwritten) + ' could not be drawn; letters the PDF font does not have show as "?".' : '');
    Promise.resolve(say(msg, 'Open'))
      .then((pick) => (pick === 'Open' ? vscode.env.openExternal(target) : undefined)).then(undefined, () => {});
    return { target, pages: made.pages, slides: shots.length, layout: layout.id, pictured, unwritten };
  }

  // Every deck under a folder, depth-first, sorted by path. Skips dependency and VCS folders.
  async function findDecks(root) {
    const out = [];
    const walk = async (dir, depth) => {
      if (depth > MAX_DEPTH || out.length >= MAX_DECKS) return;
      let list;
      try { list = await vscode.workspace.fs.readDirectory(dir); } catch { return; }
      list.sort((a, b) => a[0].localeCompare(b[0], undefined, { numeric: true }));
      for (const [name, type] of list) {
        if (out.length >= MAX_DECKS) return;
        const u = vscode.Uri.joinPath(dir, name);
        if (type & 2) { if (!SKIP_DIRS.has(name) && !(type & 64)) await walk(u, depth + 1); } // 2 = Directory, 64 = SymbolicLink
        else if (DECK_EXT.test(name) && !name.startsWith('~$')) out.push(u);
      }
    };
    await walk(root, 0);
    return out;
  }

  async function markdownBatch(folderArg) {
    if (!(await pro.check('markdownBatch'))) return;
    let root = folderArg && folderArg.path ? folderArg : null;
    if (!root) {
      const ws = (vscode.workspace.workspaceFolders || [])[0];
      const picked = await vscode.window.showOpenDialog({ title: 'Folder with PowerPoint decks', canSelectFiles: false, canSelectFolders: true, canSelectMany: false, defaultUri: provider.active ? dirOf(provider.active.uri) : ws && ws.uri, openLabel: 'Convert decks' });
      if (!picked || !picked[0]) return;
      root = picked[0];
    }
    const decks = await findDecks(root);
    if (!decks.length) return say('No PowerPoint decks (.pptx, .ppsx, .potx, .pptm, .ppt) in ' + nameOf(root) + ' or its subfolders.');
    const mode = await vscode.window.showQuickPick([
      { label: 'One Markdown file per deck', description: 'next to each deck, ' + decks.length + ' files', id: 'each' },
      { label: 'One Markdown file for all decks', description: decks.length + ' decks in one file', id: 'one' },
      ...pro.buyRowItem(),
    ], { title: 'Convert ' + decks.length + ' deck' + (decks.length === 1 ? '' : 's') + ' to Markdown with speaker notes (Zovo Pro)' });
    if (!mode) return;
    if (pro.isBuyRow(mode)) { await pro.buyNow(); return; }
    let oneTarget = null;
    if (mode.id === 'one') {
      oneTarget = await vscode.window.showSaveDialog({ title: 'Save all decks as one Markdown file', defaultUri: vscode.Uri.joinPath(root, 'slides.md'), filters: { Markdown: ['md'] } });
      if (!oneTarget) return;
    } else {
      let existing = 0;
      for (const d of decks) { try { await vscode.workspace.fs.stat(d.with({ path: d.path.replace(DECK_EXT, '.md') })); existing++; } catch { /* free */ } }
      if (existing) {
        const ok = await vscode.window.showWarningMessage(existing + ' of the ' + decks.length + ' Markdown files already exist next to their decks.', { modal: true }, 'Replace them');
        if (ok !== 'Replace them') return;
      }
    }
    const items = [];
    const written = [];
    await vscode.window.withProgress({ location: vscode.ProgressLocation.Notification, title: 'Converting ' + decks.length + ' decks to Markdown', cancellable: true }, async (progress, token) => {
      for (const d of decks) {
        if (token && token.isCancellationRequested) break;
        const rel = path.posix.relative(root.path, d.path) || nameOf(d);
        progress.report({ message: rel, increment: 100 / decks.length });
        try {
          const st = await vscode.workspace.fs.stat(d);
          if (st.size > MAX_DECK_BYTES) throw new Error('larger than 300 MB');
          const data = await vscode.workspace.fs.readFile(d);
          const { deck } = readDeck(data, nameOf(d));
          const markdown = deckToMarkdown(deck, nameOf(d));
          items.push({ rel, markdown, slides: deck.slides.length });
          if (mode.id === 'each') {
            const t = d.with({ path: d.path.replace(DECK_EXT, '.md') });
            await vscode.workspace.fs.writeFile(t, Buffer.from(markdown, 'utf8'));
            written.push(t);
          }
        } catch (e) {
          items.push({ rel, error: String((e && e.message) || e).slice(0, 200) });
        }
      }
    });
    const ok = items.filter((x) => x.markdown);
    if (!ok.length) return warn('No deck could be converted. ' + (items[0] ? items[0].rel + ': ' + items[0].error : ''));
    if (oneTarget) {
      await vscode.workspace.fs.writeFile(oneTarget, Buffer.from(combinedMarkdown(items), 'utf8'));
      written.push(oneTarget);
    }
    await pro.commit('markdownBatch');
    const bad = items.length - ok.length;
    const msg = ok.length + ' deck' + (ok.length === 1 ? '' : 's') + ' converted to Markdown' + (oneTarget ? ' in ' + nameOf(oneTarget) : '') + '.' + (bad ? ' ' + bad + ' could not be read' + (oneTarget ? ' (listed at the end of the file).' : ': ' + items.filter((x) => !x.markdown).map((x) => x.rel).slice(0, 5).join(', ') + '.') : '');
    const pick = await say(msg, 'Open');
    if (pick === 'Open') await vscode.window.showTextDocument(await vscode.workspace.openTextDocument(written[0]));
    return written;
  }

  // PPTXPRO: one deck to Markdown with its pictures (and, if asked, a picture of each slide). Uses the free try of
  // "Decks in a folder to Markdown" (one try per run). Writes <deck>.md and a <deck>_images folder next to it; an images
  // folder that already has files is never written into: the run uses "<deck>_images 2" and so on instead.
  async function markdownPictures(arg) {
    let uri = arg && arg.path && arg.scheme ? arg : (arg && arg.uri) || null;
    if (!uri) {
      const e = provider.active || [...(provider.entries || [])].find((x) => x.panel && x.panel.visible);
      if (e) uri = e.uri;
    }
    if (!uri) {
      const picked = await vscode.window.showOpenDialog({ title: 'Deck to convert to Markdown', canSelectFiles: true, canSelectFolders: false, canSelectMany: false, filters: { PowerPoint: ['pptx', 'pptm', 'ppsx', 'potx'] }, openLabel: 'Convert' });
      if (!picked || !picked[0]) return;
      uri = picked[0];
    }
    const name = nameOf(uri);
    if (!DRAWN_EXT.test(name)) { say(LEGACY_EXT.test(name) ? name + ' is an old PowerPoint 97-2003 file: its pictures cannot be read. "Decks in a folder to Markdown" converts its text.' : name + ' is not a PowerPoint deck.'); return; }
    if (!(await pro.check('markdownBatch'))) return;
    let snapshots = !!(arg && arg.snapshots);
    if (!(arg && typeof arg.snapshots === 'boolean')) {
      const pick = await vscode.window.showQuickPick([
        { label: 'Text and the pictures on the slides', description: 'fast, no drawing', id: 'pics' },
        { label: 'Text, pictures and a picture of each slide', description: 'the viewer draws each slide as PNG', id: 'snap' },
        ...pro.buyRowItem(),
      ], { title: 'Convert ' + name + ' to Markdown with pictures (Zovo Pro)', placeHolder: 'Pictures go in a folder next to the .md file.' });
      if (!pick) return;
      if (pro.isBuyRow(pick)) { await pro.buyNow(); return; }
      snapshots = pick.id === 'snap';
    }
    const base = deckBase(name);
    let target = arg && arg.target;
    if (!target) {
      target = await vscode.window.showSaveDialog({ title: 'Save the Markdown file', defaultUri: vscode.Uri.joinPath(dirOf(uri), base + '.md'), filters: { Markdown: ['md'] }, saveLabel: 'Convert' });
      if (!target) return;
    }
    // A folder next to the .md file; never write into one that already has files.
    const mdDir = dirOf(target);
    const stem = nameOf(target).replace(/\.md$/i, '') + '_images';
    let dirName = stem;
    for (let i = 2; i < 1000; i++) {
      let used = false;
      try { used = (await vscode.workspace.fs.readDirectory(vscode.Uri.joinPath(mdDir, dirName))).length > 0; } catch { used = false; }
      if (!used) break;
      dirName = stem + ' ' + i;
    }
    let bytes; let made;
    try {
      bytes = await vscode.workspace.fs.readFile(uri);
      made = MDP.deckToMarkdownWithPictures(bytes, { name, imagesDir: dirName, snapshots });
    } catch (e) { warn('Could not convert ' + name + ': ' + ((e && e.message) || e)); return; }
    let entry = null;
    if (snapshots) {
      entry = await viewerFor(uri);
      if (!entry || !hasPictures(entry)) return;
    }
    const imgDir = vscode.Uri.joinPath(mdDir, dirName);
    const written = [];
    try {
      const media = made.files.length ? MDP.readMedia(bytes, made.files.map((f) => f.part)) : new Map();
      for (const f of made.files) {
        const data = media.get(f.part);
        if (!data) continue;
        const t = vscode.Uri.joinPath(imgDir, f.file);
        await vscode.workspace.fs.writeFile(t, data);
        written.push(t);
      }
    } catch (e) { warn('Could not write the pictures: ' + ((e && e.message) || e)); return; }
    let shots = 0; let failed = [];
    if (snapshots) {
      const w = Math.max(2, String(made.stats.slides).length);
      const r = await vscode.window.withProgress(progressOpts('Drawing ' + entry.rendered.slides + ' slides for ' + nameOf(target)), (progress, token) =>
        runExport(entry, 'png', async (n, png) => { await vscode.workspace.fs.writeFile(vscode.Uri.joinPath(imgDir, 'slide-' + String(n).padStart(w, '0') + '.png'), png); shots++; }, progress, token));
      if (r.error || r.cancelled) { warn((r.cancelled ? 'Stopped.' : 'Could not draw the slides: ' + r.error) + ' The Markdown file was not written' + (written.length + shots ? '; ' + (written.length + shots) + ' pictures are in ' + dirName + '.' : '.')); return; }
      failed = r.failed || [];
    }
    await vscode.workspace.fs.writeFile(target, Buffer.from(made.markdown, 'utf8'));
    await pro.commit('markdownBatch');
    const s = made.stats;
    const msg = nameOf(target) + ': ' + s.slides + ' slides, ' + s.files + ' picture file' + (s.files === 1 ? '' : 's') + (shots ? ' and ' + shots + ' slide pictures' : '') + ' in ' + dirName + '.' + (s.skipped ? ' ' + s.skipped + ' video, audio or EMF item' + (s.skipped === 1 ? ' is' : 's are') + ' named but not copied.' : '') + failedNote(failed);
    Promise.resolve(say(msg, 'Open')).then((pick) => (pick === 'Open' ? vscode.window.showTextDocument(target) : undefined)).then(undefined, () => {});
    return { target, images: imgDir, files: written.length, shots, stats: s, markdown: made.markdown };
  }

  // The Export button and "PPTX Viewer Pro: Export (Pro)...": one quick pick with the Pro exports, Compress Deck, Compare,
  // Deck Check and Read Aloud.
  async function menu() {
    const tag = (f) => { const l = pro.label(f); return l ? l : ''; };
    // CONV6: PRO mark on each Pro export, $(lock) once its free try is used (license/reach1.js pickItem). Pro on: as before.
    const mark = (it) => {
      if (pro.isPro() || !it.f || typeof pro.left !== 'function') return it;
      const n = pro.left(it.f);
      return reach1.pickItem(Object.assign({}, it, { description: n > 0 ? n + ' free ' + (n === 1 ? 'try' : 'tries') : 'free try used' }), n);
    };
    const pick = await vscode.window.showQuickPick([
      { label: 'Export all slides as PNG', description: tag('images'), f: 'images', id: 'png' },
      { label: 'Export the deck as PDF', description: tag('pdf'), f: 'pdf', id: 'pdf' },
      { label: 'Notes pages and handouts as PDF', description: tag('handouts'), f: 'handouts', detail: 'Each slide with its speaker notes, or 2, 3 (with lines) or 6 slides per page.', id: 'handouts' },
      { label: 'Convert decks in a folder to Markdown with notes', description: tag('markdownBatch'), f: 'markdownBatch', id: 'md' },
      { label: 'Convert this deck to Markdown with pictures', description: tag('markdownBatch'), f: 'markdownBatch', detail: 'The text, notes and every picture, with links, in a folder next to the .md file.', id: 'mdpics' },
      ...(compress ? [{ label: 'Compress deck: shrink pictures', description: tag('compress'), f: 'compress', detail: 'Saves a smaller copy next to the deck. The deck stays as it is.', id: 'compress' }] : []),
      ...(compare ? [{ label: 'Compare two decks', description: tag('compare'), f: 'compare', detail: 'Compares the open deck with another .pptx or its Git HEAD version.', id: 'compare' }] : []),
      ...(check ? [{ label: 'Deck Check: what to fix before you send it', description: tag('check'), f: 'check', detail: 'Fonts, comments, placeholder text, alt text, links, large pictures, author fields.', id: 'check' }] : []),
      ...(presenter ? [{ label: 'Presenter View: next slide, notes and timer', description: tag('presenter'), f: 'presenter', detail: 'A second panel beside the deck that follows Present, with the time per slide.', id: 'presenter' }] : []),
      ...(readAloud ? [{ label: 'Read aloud: slides and speaker notes', description: tag('readAloud'), f: 'readAloud', detail: 'With the voices of this computer, from the current slide.', id: 'readAloud' }] : []),
    ].map(mark).concat(pro.buyRowItem()), { title: 'Export (Zovo Pro)', placeHolder: pro.isPro() ? 'Pick an export' : 'Each export has 1 free try on this computer. Zovo Pro is USD 19 once, for every Zovo viewer.' });
    if (!pick) return;
    if (pro.isBuyRow(pick)) { await pro.buyNow(); return; }
    return { png: () => exportPngs(), pdf: () => exportPdf(), handouts: () => exportHandouts(), md: () => markdownBatch(), mdpics: () => markdownPictures(), compress: () => compress(), compare: () => compare(), check: () => check(), readAloud: () => readAloud(), presenter: () => presenter() }[pick.id]();
  }

  return { exportPngs, exportPdf, exportHandouts, markdownBatch, markdownPictures, menu, onMessage, onPanelClosed, findDecks, _jobs: jobs };
}

module.exports = { createExportTools, explorerUris, slideFileName, deckBase, combinedMarkdown, SLIDE_TIMEOUT_MS, DECK_EXT, DRAWN_EXT, VIEWER_TIMEOUT_MS };
