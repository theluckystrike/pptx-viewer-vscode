'use strict';
const { withSurface, currentSurface } = require('./reach1Host');
const reach1 = require('./license/reach1');
// PPTX Viewer Pro on top of the shared Zovo license module (src/license, copied unchanged from
// factory/sprint/license). Pro features: export every slide as PNG files, export the deck as one PDF, notes pages and
// handouts as one PDF (PROVAL2), convert
// a folder of decks to Markdown with speaker notes, compress a deck (smaller pictures, a new file), compare two decks,
// Deck Check (what to fix before sending) and Read Aloud (slides and notes). Everything that was free stays free.
// Rules: nothing about Pro shows on open; each Pro feature works TRIAL_USES times on this computer first (a try is
// used only when a file was really written); after that a click explains it once (a modal the user started) with
// the ways to unlock. No network except what the user starts (the GitHub Sponsors unlock, or a page in the browser).
const { createLicense } = require('./license');

const PRO_ENABLED = true;
const SKU = 'pptx-pro';
// TRIES1 (15 Nov 2026, owner decision): 1 free try per Pro tool (was 3). A user who used 1 to 3 tries under the old
// limit has none left: the next click on that tool shows the Pro window. The stored count is kept as it is. Keys and
// Pro are not touched.
const TRIAL_USES = 1;
const TRIAL_KEY = 'pptxViewer.proTrial';
// ENTRY1: the last row of every Pro quick pick (Export, the Markdown mode and the Compress Deck size). Hidden for Pro.
const BUY_ROW_LABEL = 'Get Zovo Pro now, USD 19 once (card, no account)';
const BUY_ROW_ID = 'zovoProBuyRow';

const FEATURES = {
  images: {
    title: 'Export all slides as PNG',
    detail: 'Saves every slide of the deck as a PNG picture (about 1920 pixels wide) in a folder you pick, named so they sort in slide order. Good for docs, wikis, tickets and release notes.'
  },
  pdf: {
    title: 'Export the deck as PDF',
    detail: 'Saves the whole deck as one PDF, one slide per page at the slide size, made on your computer without PowerPoint or LibreOffice. Good for sharing a deck with someone who has no PowerPoint.'
  },
  // PROVAL2 (15 Nov 2026): what users asked for most after the PDF export: the speaker notes with the slides.
  handouts: {
    title: 'Notes pages and handouts',
    detail: 'Saves the deck as one PDF to print or send: notes pages (each slide with its speaker notes under it, as real text you can search and copy, long notes go on to the next page) or handouts with 2, 3 (with lines for writing) or 6 slides per page. Deck name, date, slide and page numbers on every page. Made on your computer without PowerPoint or LibreOffice.'
  },
  // PROVAL2: Presenter View, the next step after the free Present mode.
  presenter: {
    title: 'Presenter view',
    detail: 'Opens a second panel beside the deck, which you can move to its own window or screen: the current slide, the next slide, the speaker notes in large text, the elapsed time and the clock. It follows Present on the deck tab and moves it. When you close it, copy the time spent on each slide as a Markdown table to rehearse a talk to its slot.'
  },
  markdownBatch: {
    title: 'Decks to Markdown',
    detail: 'Converts one deck to Markdown with its pictures in a folder next to it (and, if you like, a picture of each slide), or every PowerPoint deck in a folder and its subfolders (.pptx, .ppsx, .potx, .pptm and old .ppt) to Markdown with titles, bullet levels, tables and speaker notes: one .md file per deck, or one file for all of them. Good for search, docs and AI tools.'
  },
  compare: {
    title: 'Compare two decks',
    detail: 'Compares the open deck with another .pptx file or with its last Git commit. Slides are lined up by title and text, so inserted, deleted and moved slides show. Each slide lists changes to the title, text (word by word), speaker notes, tables, pictures and layout in a report tab, with a link that opens the slide in the viewer. Save the report as HTML, or the change list as CSV or Markdown.'
  },
  compress: {
    title: 'Compress deck',
    detail: 'Saves a smaller copy of the deck next to it. Pictures that are larger than they are shown are made smaller for screen, email or print, and unused or duplicate media files are removed. The copy still opens in PowerPoint, Keynote and LibreOffice. The original deck is not changed.'
  },
  check: {
    title: 'Deck check',
    detail: 'Checks the deck before you send or present it: fonts that are not installed, not embedded or not in Office, reviewer comments, placeholder text, hidden slides, pictures without alt text, slides without a title, shapes off the slide, links to local files, linked media, large pictures and the author fields. A report tab with a link to each slide, saved as HTML, Markdown or CSV.'
  },
  readAloud: {
    title: 'Read aloud',
    detail: 'Reads the slides, the speaker notes or both aloud from the current slide with the voices of your computer, and moves to each slide as it reads. Pause, resume and stop in the viewer. Good for rehearsing a talk and proofreading by ear. Nothing is uploaded.'
  }
};

// Module v2 (EXEC14) writes the price, the other Pro tools of this extension, the count of Zovo extensions with Pro
// and "Everything that is free today stays free." The product passes only the feature detail and the tries used.
const PRO_TOOLS = Object.keys(FEATURES).map((f) => FEATURES[f].title);

function createPro({ vscode, context, license, enabled, onChange }) {
  const on = enabled === undefined ? PRO_ENABLED : enabled;
  const lic = license || createLicense({ vscode, context, sku: SKU, name: 'Zovo', product: 'PPTX Viewer', commandPrefix: 'pptxViewer', proTools: PRO_TOOLS });
  const used = (f) => Number((context.globalState.get(TRIAL_KEY) || {})[f]) || 0;
  const left = (f) => (FEATURES[f] ? Math.max(0, TRIAL_USES - used(f)) : 0);
  const pro = () => !on || lic.isPro(SKU);

  async function explain(f) {
    const ft = FEATURES[f];
    // REACH1: a run from the Pro tools row or the Explorer tags the card link _toolbar or _ctx.
    // OFFER (module 2026-11-14.offer): toolId leaves this tool out of the panel's "N of 1 free try used" list.
    // CONV3 (REACH1 pick 2, the Hex 0.3.14 panel): one value line names the tool and the file of the free try
    // (license/reach1.js valueLine, the file kept by the Pro tools row; module { value }), then the tool's text.
    // tools: [] drops the "N of 1 free try used" list (the row and the status bar still show each tool's free try).
    const value = reach1.valueLine({ tool: ft.title, file: reach1.triedOn(context.globalState, f), tried: used(f) >= TRIAL_USES, others: Object.keys(FEATURES).length - 1, product: 'PPTX Viewer' });
    return lic.requirePro(ft.title, withSurface({ detail: ft.detail, value, triesUsed: used(f) >= TRIAL_USES ? TRIAL_USES : 0, toolId: f, tools: [] }));
  }

  // Call when the user has chosen a Pro action, before asking for its inputs. True when it may run: Pro, or free
  // tries left. With no tries left it shows the one explaining modal (user-started) and returns the unlock result.
  async function check(f) {
    if (pro()) { if (on) lic.refresh(); return true; }
    if (left(f) > 0) return true;
    return explain(f);
  }

  // Call after the action wrote its output. Uses one free try when the user is not Pro.
  async function commit(f) {
    if (pro() || !FEATURES[f]) return;
    const m = Object.assign({}, context.globalState.get(TRIAL_KEY) || {});
    m[f] = used(f) + 1;
    await context.globalState.update(TRIAL_KEY, m);
    const n = left(f);
    const name = FEATURES[f].title.toLowerCase();
    vscode.window.setStatusBarMessage(n > 0 ? 'PPTX Viewer: free try of ' + name + ' used, ' + n + ' left on this computer.' : 'PPTX Viewer: you used the free try of ' + name + ' on this computer.', 6000);
    // TRIES1: with 1 try, a Pro tools row that still said "1 free try" after the try would read wrong; redraw it.
    if (typeof onChange === 'function') { try { onChange(f); } catch (e) { /* the row is optional */ } }
  }

  // The buy row: [] for a Pro user, else one item to append last to a Pro quick pick. Choosing it runs buyNow().
  const buyRowItem = () => (pro() ? [] : [{ label: BUY_ROW_LABEL, id: BUY_ROW_ID, buyRow: true }]);
  // The one place that starts the purchase from a pick (surface hint 'menu' for the license module).
  const buyNow = () => lic.getPro({ surface: currentSurface() || 'menu' }); // REACH1: _toolbar/_ctx during a row or Explorer run

  // pptxViewer.showProFeatures = false hides the Export button and the Pro commands (the "do not show again" for Pro).
  const shown = () => pro() || vscode.workspace.getConfiguration('pptxViewer').get('showProFeatures', true) !== false;

  return {
    enabled: on,
    shown,
    ready: lic.ready,
    check,
    commit,
    left,
    isPro: pro,
    buyRowItem,
    isBuyRow,
    buyNow,
    label: (f) => (pro() ? '' : left(f) > 0 ? 'Pro, ' + left(f) + ' free ' + (left(f) === 1 ? 'try' : 'tries') : 'Pro'),
    onDidChange: (fn) => lic.onDidChange(fn),
    // CONV6: the local count of the decks opened with the viewer (the Pro panel's maker note). Never shows anything.
    noteOpen: (uri) => { try { return typeof lic.noteOpen === 'function' ? lic.noteOpen(uri) : 0; } catch (e) { return 0; } },
    license: lic
  };
}

function isBuyRow(item) { return !!item && item.id === BUY_ROW_ID; }

module.exports = { createPro, FEATURES, SKU, TRIAL_USES, TRIAL_KEY, PRO_ENABLED, PRO_TOOLS, BUY_ROW_LABEL, BUY_ROW_ID, isBuyRow };
