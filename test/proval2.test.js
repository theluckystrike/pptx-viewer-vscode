'use strict';
// PROVAL2 0.5.10 (15 Nov 2026): "Export Notes Pages and Handouts (PDF)" (Zovo Pro, id handouts, 1 free try).
// Layout geometry, notes wrapping and overflow, the notes as real text in the written PDF, notes the built-in font
// cannot write (drawn as a picture by the webview), the host flow with the shared tries counter (the VER16 case: used
// on deck A, then deck B opens the Pro panel), and the wiring. No network.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const Module = require('module');
const HO = require('../src/handouts');
const { writePdf, jpegInfo } = require('../src/pdfwriter');
const { parseWebviewMessage } = require('../src/protocol');
const { FEATURES, TRIAL_KEY, PRO_TOOLS } = require('../src/pro');
const { TOOLS } = require('../src/reach1Tools');
const { parseDeck } = require('../src/pptx');

const FIX = path.join(__dirname, 'fixtures');
const JPG = fs.readFileSync(path.join(FIX, 'slide.jpg'));
const NOTES_DECK = parseDeck(fs.readFileSync(path.join(FIX, 'speaker-notes.pptx')));
const pkg = require('../package.json');

// ---------- a small PDF reader for the tests: objects, page count, text shown with Tj ----------
const WIN_BACK = { 0x80: 0x20ac, 0x85: 0x2026, 0x91: 0x2018, 0x92: 0x2019, 0x93: 0x201c, 0x94: 0x201d, 0x96: 0x2013, 0x97: 0x2014, 0x95: 0x2022 };
function readPdf(buf) {
  const s = buf.toString('latin1');
  const count = Number((/\/Type \/Pages \/Count (\d+)/.exec(s) || [])[1]);
  // xref: every offset points at "<n> 0 obj"
  const xref = Number(/startxref\n(\d+)\n%%EOF\n$/.exec(s)[1]);
  assert.equal(s.slice(xref, xref + 4), 'xref');
  const rows = s.slice(xref).split('\n');
  const n = Number(rows[1].split(' ')[1]);
  for (let i = 1; i < n; i++) {
    const off = Number(rows[2 + i].slice(0, 10));
    assert.equal(s.slice(off, off + String(i).length + 6), i + ' 0 obj', 'xref row ' + i);
  }
  // pages in order, with the text of each content stream
  const pages = [];
  const contentRe = /stream\n([\s\S]*?)\nendstream/g;
  const streams = [];
  let m;
  while ((m = contentRe.exec(s))) streams.push(m[1]);
  for (const st of streams) {
    if (!/ Tf /.test(st)) continue; // pictures
    const texts = [];
    const tj = /\(((?:\\.|[^\\)])*)\) Tj/g;
    let t;
    while ((t = tj.exec(st))) texts.push(t[1].replace(/\\([0-7]{3}|.)/g, (_, e) => (e.length === 3 ? String.fromCharCode(Number.parseInt(e, 8)) : e)).replace(/[\x80-\x9f]/g, (c) => String.fromCodePoint(WIN_BACK[c.charCodeAt(0)] || 0x3f)));
    pages.push({ stream: st, texts, images: (st.match(/\/I\d+ Do/g) || []).length });
  }
  return { count, pages, text: pages.map((p) => p.texts.join('\n')).join('\n\f'), images: (s.match(/\/Subtype \/Image/g) || []).length, raw: s };
}

// ---------- layouts and geometry ----------
test('PROVAL2 layouts: notes pages, then 2, 3 (with lines) and 6 slides per page', () => {
  assert.deepEqual(HO.LAYOUTS.map((l) => [l.id, l.perPage]), [['notes', 1], ['handouts2', 2], ['handouts3', 3], ['handouts6', 6]]);
  assert.match(HO.LAYOUTS[0].detail, /speaker notes/);
  assert.match(HO.LAYOUTS[2].label, /lines for writing/);
  assert.equal(HO.defaultFileName('Q3 review', 'notes'), 'Q3 review-notes.pdf');
  assert.equal(HO.defaultFileName('Q3 review', 'handouts3'), 'Q3 review-handouts-3.pdf');
  assert.equal(HO.defaultFileName('deck', 'handouts6'), 'deck-handouts-6.pdf');
  assert.equal(HO.paperFor('auto', 'en-us'), HO.PAPER.letter);
  assert.equal(HO.paperFor('auto', 'en'), HO.PAPER.letter);
  assert.equal(HO.paperFor('auto', 'de'), HO.PAPER.a4);
  assert.equal(HO.paperFor('auto', 'en-gb'), HO.PAPER.a4);
  assert.equal(HO.paperFor('letter', 'de'), HO.PAPER.letter);
  assert.equal(HO.paperFor('A4', 'en-us'), HO.PAPER.a4);
  assert.equal(HO.paperFor(undefined, undefined), HO.PAPER.a4);
});

const inside = (r, b) => r.x >= b.x - 0.01 && r.y >= b.y - 0.01 && r.x + r.w <= b.x + b.w + 0.01 && r.y + r.h <= b.y + b.h + 0.01;
const overlap = (a, b) => a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;

test('PROVAL2 geometry: 2, 3 and 6 per page fit the body, keep the slide shape and never overlap', () => {
  for (const paper of [HO.PAPER.a4, HO.PAPER.letter]) {
    for (const aspect of [16 / 9, 4 / 3]) {
      for (const [id, per, cols] of [['handouts2', 2, 1], ['handouts3', 3, 1], ['handouts6', 6, 2]]) {
        const g = HO.geometry(id, paper, aspect);
        assert.equal(g.slides.length, per, id);
        assert.equal(g.cells.length, per, id);
        for (const [i, r] of g.slides.entries()) {
          assert.ok(inside(r, g.body), id + ' slide ' + i + ' inside the body');
          assert.ok(inside(r, g.cells[i]), id + ' slide ' + i + ' inside its cell');
          assert.ok(Math.abs(r.w / r.h - aspect) < 0.001, id + ' keeps the slide shape');
          assert.ok(r.w > 100, id + ' slide large enough to read');
          for (let j = 0; j < i; j++) assert.ok(!overlap(r, g.slides[j]), id + ' ' + i + '/' + j);
        }
        // reading order: left to right, then top to bottom
        const xs = new Set(g.slides.map((r) => Math.round(g.cells[g.slides.indexOf(r)].x)));
        assert.equal(xs.size, cols, id + ' columns');
        if (id === 'handouts3') {
          assert.equal(g.lines.length, 3);
          for (const [i, ls] of g.lines.entries()) {
            assert.ok(ls.length >= 4, 'at least 4 writing lines next to slide ' + i);
            for (const l of ls) {
              assert.ok(l.x >= g.slides[i].x + g.slides[i].w, 'lines on the right of the slide');
              assert.ok(l.x + l.w <= g.body.x + g.body.w + 0.01, 'lines inside the body');
              assert.ok(l.y > g.slides[i].y && l.y <= g.slides[i].y + g.slides[i].h + 0.01, 'lines beside the slide');
            }
          }
        } else assert.ok(g.lines.every((l) => !l || !l.length), id + ' has no lines');
      }
      // notes page: the slide on top, the notes box under it, the continuation box larger
      const n = HO.geometry('notes', paper, aspect);
      assert.equal(n.slides.length, 1);
      assert.ok(inside(n.slides[0], n.body));
      assert.ok(n.notes.y > n.slides[0].y + n.slides[0].h, 'notes under the slide');
      assert.ok(inside(n.notes, n.body) && inside(n.next, n.body));
      assert.ok(n.next.h > n.notes.h, 'a continuation page holds more lines');
      assert.ok(HO.linesIn(n.notes) >= 15, 'room for at least 15 lines of notes under the slide');
    }
  }
});

// ---------- wrapping and overflow ----------
test('PROVAL2 wrap: every line fits the notes width, no word is lost, blank lines stay, long words are cut', () => {
  const g = HO.geometry('notes', HO.PAPER.a4, 16 / 9);
  const text = NOTES_DECK.slides[1].notes + '\n\nSecond paragraph after a blank line.\nSupercalifragilisticexpialidocious'.repeat(1) + 'x'.repeat(200);
  const lines = HO.wrapNotes(text, g.notes.w);
  assert.ok(lines.length > 40);
  for (const l of lines) assert.ok(HO.textWidth(l, HO.NOTES_FONT) <= g.notes.w, 'fits: ' + l);
  assert.equal(lines.join(' ').replace(/\s+/g, ''), text.replace(/\s+/g, ''), 'every character kept');
  assert.ok(lines.includes(''), 'the blank line between paragraphs is kept');
  assert.ok(lines.filter((l) => /^x+$/.test(l)).length >= 1, 'a word wider than the line is cut');
  assert.deepEqual(HO.wrapNotes('', 300), []);
  assert.deepEqual(HO.wrapNotes('one line', 300), ['one line']);
  assert.deepEqual(HO.wrapNotes('a\r\nb\tc\n\n\n', 300), ['a', 'b    c']);
  // the Helvetica widths: "i" narrower than "m", 11 pt
  assert.ok(HO.textWidth('iiii', 11) < HO.textWidth('mmmm', 11));
  assert.equal(Math.round(HO.textWidth('Hello', 1000)), 722 + 556 + 222 + 222 + 556);
});

test('PROVAL2 overflow: long notes go on to continuation pages, every line once, in order', () => {
  const g = HO.geometry('notes', HO.PAPER.a4, 16 / 9);
  const slides = NOTES_DECK.slides.map((s, i) => ({ n: i + 1, notes: s.notes }));
  const plan = HO.planPages('notes', slides, g);
  const forSlide = (n) => plan.filter((p) => p.slides[0].n === n);
  assert.equal(forSlide(1).length, 1);
  assert.ok(forSlide(2).length >= 2, 'slide 2 has a continuation page');
  assert.deepEqual(forSlide(2).map((p) => p.kind), ['notes', ...new Array(forSlide(2).length - 1).fill('cont')]);
  assert.ok(forSlide(2)[0].lines.length === HO.linesIn(g.notes), 'the first page is full');
  for (const p of forSlide(2).slice(1)) assert.ok(p.lines.length <= HO.linesIn(g.next));
  assert.deepEqual(forSlide(2).flatMap((p) => p.lines), HO.wrapNotes(slides[1].notes, g.notes.w));
  assert.deepEqual(forSlide(5).map((p) => [p.kind, p.lines.length]), [['notes', 0]], 'no notes: one page, empty notes area');
  // handouts: ceil(slides / per) pages
  assert.equal(HO.planPages('handouts6', slides, HO.geometry('handouts6', HO.PAPER.a4, 16 / 9)).length, 1);
  assert.equal(HO.planPages('handouts2', slides, HO.geometry('handouts2', HO.PAPER.a4, 16 / 9)).length, 3);
  assert.equal(HO.planPages('handouts3', slides, HO.geometry('handouts3', HO.PAPER.a4, 16 / 9)).length, 2);
});

// ---------- the PDF ----------
const deckSlides = (deck) => deck.slides.map((s, i) => ({ n: i + 1, jpeg: JPG, notes: s.notes, hidden: s.hidden }));

test('PROVAL2 PDF: notes pages carry the speaker notes as real text, with title, date, slide and page numbers', () => {
  const r = HO.handoutsPdf({ layout: 'notes', slides: deckSlides(NOTES_DECK).slice(0, 3), deckTitle: 'launch plan', paper: HO.PAPER.a4, aspect: 16 / 9, date: '2026-11-15' });
  const pdf = readPdf(r.pdf);
  assert.ok(r.pdf.slice(0, 8).toString() === '%PDF-1.4');
  assert.equal(pdf.count, r.pages);
  assert.equal(pdf.pages.length, r.pages);
  assert.ok(r.pages >= 4, '3 slides, slide 2 runs over: ' + r.pages);
  assert.equal(pdf.images, 3, 'each slide picture once');
  // the notes are text operators, not pictures: searchable and selectable
  const flat = pdf.text.replace(/\s+/g, ' ');
  assert.match(flat, /Welcome everyone\. Introduce the team/);
  assert.match(flat, /Pause here and ask the room/);
  assert.match(flat, /Naïve estimates gave €2\.4 m; the résumé of each partner is in the appendix — “ask for it”\./, 'WinAnsi accents, euro, dashes and quotes as text');
  assert.match(pdf.raw, /\/BaseFont \/Helvetica \/Encoding \/WinAnsiEncoding/);
  // header and footer on every page
  pdf.pages.forEach((p, i) => {
    assert.ok(p.texts.includes('launch plan'), 'deck title on page ' + (i + 1));
    assert.ok(p.texts.includes('2026-11-15'), 'date on page ' + (i + 1));
    assert.ok(p.texts.includes('Page ' + (i + 1) + ' of ' + r.pages), 'page number on page ' + (i + 1));
    assert.ok(p.texts.some((t) => /^Slide \d$/.test(t)), 'slide number on page ' + (i + 1));
  });
  assert.ok(pdf.pages[2].texts.includes('Slide 2 notes, continued'));
  assert.equal(pdf.pages[2].images, 0, 'a continuation page has no slide picture');
  assert.match(pdf.raw, /\/Title \(launch plan\)/);
});

test('PROVAL2 PDF: handouts 2/3/6 put the slides on ceil(n/per) pages; 3 per page draws writing lines; no notes text', () => {
  const slides = deckSlides(NOTES_DECK);
  for (const [id, per] of [['handouts2', 2], ['handouts3', 3], ['handouts6', 6]]) {
    const r = HO.handoutsPdf({ layout: id, slides, deckTitle: 'd', paper: HO.PAPER.letter, aspect: 16 / 9, date: '2026-11-15' });
    const pdf = readPdf(r.pdf);
    assert.equal(pdf.count, Math.ceil(slides.length / per), id);
    assert.equal(pdf.images, slides.length, id);
    assert.ok(!/Welcome everyone/.test(pdf.text), id + ': handouts have no notes text');
    assert.ok(pdf.pages[0].texts.includes('Slide 1'), id);
    assert.match(pdf.raw, /\/MediaBox \[0 0 612 792\]/, 'Letter');
    const lines = (pdf.pages[0].stream.match(/ l S/g) || []).length;
    if (id === 'handouts3') assert.ok(lines > 3 * 4, 'writing lines: ' + lines); else assert.equal(lines, 1, id + ': only the header rule');
  }
});

test('PROVAL2 PDF: a deck with no notes still writes one notes page per slide (empty notes area)', () => {
  const slides = [1, 2, 3].map((n) => ({ n, jpeg: JPG, notes: '' }));
  const r = HO.handoutsPdf({ layout: 'notes', slides, deckTitle: 'x', paper: HO.PAPER.a4, aspect: 4 / 3, date: '2026-11-15' });
  const pdf = readPdf(r.pdf);
  assert.equal(pdf.count, 3);
  assert.ok(pdf.pages.every((p) => !/ TL /.test(p.stream)), 'no notes text block');
  assert.throws(() => HO.handoutsPdf({ layout: 'notes', slides: [], paper: HO.PAPER.a4 }), /No slides/);
  assert.throws(() => HO.handoutsPdf({ layout: 'nope', slides, paper: HO.PAPER.a4 }), /Unknown layout/);
  assert.throws(() => writePdf([{ content: '', images: [Buffer.from('not a jpeg')] }], {}), /not a JPEG/);
});

test('PROVAL2 non-ASCII: WinAnsi text is written as text; other scripts are detected; strings are escaped', () => {
  assert.equal(HO.canWrite('Café über €5 — “ok” … ß'), true);
  assert.equal(HO.canWrite('é'), true, 'decomposed accents are composed first');
  assert.equal(HO.canWrite('Привет'), false, 'Cyrillic');
  assert.equal(HO.canWrite('上海'), false, 'Chinese');
  assert.equal(HO.canWrite('Zażółć'), false, 'Polish letters outside WinAnsi');
  assert.equal(HO.canWrite('emoji 😀'), false);
  assert.equal(HO.canWrite('thin space − minus'), true, 'same-meaning characters are swapped');
  assert.equal(HO.winString('a(b)c\\d'), '(a\\(b\\)c\\\\d)');
  assert.equal(HO.winString('é€'), '(\\351\\200)');
  assert.equal(HO.winString('上'), '(?)', 'a character with no WinAnsi code is "?" (only when no picture could be made)');
  // a title the font cannot write is left out of the header (it stays in the document info as UTF-16)
  const r = HO.handoutsPdf({ layout: 'handouts6', slides: [{ n: 1, jpeg: JPG }], deckTitle: '年度', paper: HO.PAPER.a4, aspect: 16 / 9, date: '2026-11-15' });
  const pdf = readPdf(r.pdf);
  assert.ok(!pdf.pages[0].texts.some((t) => /\?/.test(t)));
  assert.match(pdf.raw, /\/Title <FEFF5E745EA6>/);
});

test('PROVAL2 non-ASCII: notes drawn as a picture are placed in the notes box, one picture per page', () => {
  const g = HO.geometry('notes', HO.PAPER.a4, 16 / 9);
  const slides = [{ n: 1, jpeg: JPG, notes: 'Привет', picture: [{ jpeg: JPG, scale: 3 }, { jpeg: JPG, scale: 3 }] }, { n: 2, jpeg: JPG, notes: 'plain' }];
  const plan = HO.planPages('notes', slides, g);
  assert.deepEqual(plan.map((p) => [p.slides[0].n, p.kind, !!p.picture]), [[1, 'notes', true], [1, 'cont', true], [2, 'notes', false]]);
  const r = HO.handoutsPdf({ layout: 'notes', slides, deckTitle: 't', paper: HO.PAPER.a4, aspect: 16 / 9, date: 'd' });
  const pdf = readPdf(r.pdf);
  assert.equal(pdf.count, 3);
  assert.equal(pdf.images, 2 + 2, 'two slide pictures and two notes pictures');
  assert.equal(pdf.pages[0].images, 2);
  assert.equal(pdf.pages[1].images, 1);
  assert.ok(!/\?/.test(pdf.pages[0].texts.join('')), 'no "?" text where a picture was drawn');
  assert.match(pdf.text, /plain/);
});

// ---------- protocol ----------
test('PROVAL2 protocol: notesPictures from the webview takes only JPEG pictures', () => {
  const ok = parseWebviewMessage({ type: 'notesPictures', id: 7, images: [new Uint8Array(JPG)] });
  assert.equal(ok.images.length, 1);
  assert.ok(jpegInfo(ok.images[0]));
  assert.equal(parseWebviewMessage({ type: 'notesPictures', id: 0, images: [] }), null);
  assert.match(parseWebviewMessage({ type: 'notesPictures', id: 7, images: [new Uint8Array([1, 2, 3, 4, 5])] }).error, /not a JPEG/);
  assert.equal(parseWebviewMessage({ type: 'notesPictures', id: 7, error: 'x'.repeat(500) }).error.length, 300);
  assert.equal(parseWebviewMessage({ type: 'notesPictures', id: 7, images: 'nope' }).images.length, 0);
});

// ---------- host flow with a fake vscode ----------
const vscodeStub = { workspace: {}, window: {}, commands: {}, Uri: {}, env: {} };
let READ_DECK;
{
  const orig = Module._load;
  Module._load = function (req, ...rest) { return req === 'vscode' ? vscodeStub : orig.call(this, req, ...rest); };
  READ_DECK = require('../src/extension').readDeck;
  Module._load = orig;
}

function harness(o = {}) {
  const log = { info: [], warn: [], picks: [], saves: [], written: new Map(), status: [], external: [], notesReq: [] };
  const answers = { pick: o.pick || [], save: o.save || [] };
  class Uri {
    constructor(scheme, p) { this.scheme = scheme; this.path = p; this.fsPath = p; }
    static file(p) { return new Uri('file', p); }
    static joinPath(u, ...parts) { return new Uri(u.scheme, path.posix.join(u.path, ...parts)); }
    with(c) { return new Uri(c.scheme ?? this.scheme, c.path ?? this.path); }
    toString() { return this.scheme + '://' + this.path; }
  }
  const store = o.store || new Map();
  const entries = new Set();
  const provider = { active: null, entries };
  let tools;
  // A viewer panel: answers an export with fixture pictures and a notes-picture request like media/viewer.js.
  const makeEntry = (uri, deck) => {
    const slides = deck.slides.length;
    const entry = { uri, ready: true, deck, rendered: { slides }, waitRender: true,
      panel: { visible: true, webview: { postMessage: (m) => {
        if (m.type === 'exportSlides') setImmediate(async () => {
          for (let n = 1; n <= slides; n++) { tools.onMessage(entry, parseWebviewMessage({ type: 'exportSlide', id: m.id, slide: n, data: new Uint8Array(JPG) })); await new Promise((r) => setImmediate(r)); }
          tools.onMessage(entry, parseWebviewMessage({ type: 'exportDone', id: m.id, failed: [], cancelled: false }));
        });
        if (m.type === 'notesPictures') {
          log.notesReq.push(m);
          setImmediate(() => tools.onMessage(entry, parseWebviewMessage(o.noPictures ? { type: 'notesPictures', id: m.id, images: [], error: 'no canvas' } : { type: 'notesPictures', id: m.id, images: [new Uint8Array(JPG)] })));
        }
        return Promise.resolve(true);
      } } } };
    return entry;
  };
  const vscode = {
    Uri,
    ProgressLocation: { Notification: 15 },
    env: { language: o.language || 'de', openExternal: async (u) => { log.external.push(u); return true; } },
    window: {
      showInformationMessage: async (msg) => { log.info.push(msg); return undefined; },
      showWarningMessage: async (msg) => { log.warn.push(msg); return undefined; },
      showQuickPick: async (items, b) => { log.picks.push({ items, b }); const want = answers.pick.shift(); return want == null ? undefined : items.find((i) => i.id === want); },
      showSaveDialog: async (b) => { log.saves.push(b); const v = answers.save.shift(); return v === 'default' ? b.defaultUri : v; },
      showOpenDialog: async () => undefined,
      setStatusBarMessage: (m) => { log.status.push(m); return { dispose() {} }; },
      withProgress: async (_o, fn) => fn({ report() {} }, { isCancellationRequested: false, onCancellationRequested: () => ({ dispose() {} }) }),
    },
    workspace: {
      getConfiguration: () => ({ get: (k, d) => (o.config && k in o.config ? o.config[k] : d) }),
      fs: { stat: async () => ({ size: 1 }), readFile: async (u) => fs.readFileSync(u.path), writeFile: async (u, b) => { log.written.set(u.path, Buffer.from(b)); } },
    },
    commands: { executeCommand: async () => {} },
  };
  const context = { globalState: { get: (k) => store.get(k), update: async (k, v) => { store.set(k, v); } }, subscriptions: [] };
  const lic = { pro: !!o.pro, asked: [], isPro() { return this.pro; }, refresh: () => Promise.resolve(), ready: Promise.resolve(), onDidChange: () => ({ dispose() {} }),
    requirePro: async (f, d) => { lic.asked.push({ f, d }); return false; }, getPro: async () => false };
  const { createPro } = require('../src/pro');
  const { createExportTools } = require('../src/exportTools');
  const pro = createPro({ vscode, context, license: lic });
  tools = createExportTools({ vscode, provider, pro, readDeck: READ_DECK, viewType: 'pptxViewer.preview' });
  const open = (name, deck) => { const e = makeEntry(Uri.file('/w/' + name), deck || NOTES_DECK); entries.add(e); provider.active = e; return e; };
  return { vscode, log, answers, Uri, provider, pro, lic, tools, store, open };
}

test('PROVAL2 host: run 1 writes the notes PDF (default name, text inside) and uses the 1 free try', async () => {
  const t = harness({ pick: ['notes'], save: ['default'] });
  t.open('Launch plan.pptx');
  const r = await t.tools.exportHandouts();
  assert.equal(t.log.picks[0].items[0].label, 'Notes pages');
  assert.deepEqual(t.log.picks[0].items.slice(0, 4).map((i) => i.id), ['notes', 'handouts2', 'handouts3', 'handouts6']);
  assert.equal(t.log.picks[0].items.at(-1).id, 'zovoProBuyRow', 'the buy row last, as in every Pro pick');
  assert.equal(t.log.saves[0].defaultUri.path, '/w/Launch plan-notes.pdf');
  const pdf = readPdf(t.log.written.get('/w/Launch plan-notes.pdf'));
  assert.equal(pdf.count, r.pages);
  assert.match(pdf.text.replace(/\s+/g, ' '), /Welcome everyone\. Introduce the team/);
  assert.deepEqual(r.pictured, [4], 'the Cyrillic and Chinese notes of slide 4 are drawn as a picture');
  assert.equal(t.log.notesReq.length, 1);
  assert.equal(t.log.notesReq[0].text, NOTES_DECK.slides[3].notes);
  assert.deepEqual(t.store.get(TRIAL_KEY), { handouts: 1 });
  assert.equal(t.lic.asked.length, 0, 'no Pro panel on the first use');
  assert.match(t.log.info.at(-1), /Launch plan-notes\.pdf: 5 slides, notes pages, \d+ pages \(A4\)\. The notes of slide 4 use letters the built-in PDF font does not have/);
  assert.equal(t.log.status.at(-1), 'PPTX Viewer: you used the free try of notes pages and handouts on this computer.');
  assert.equal(t.pro.label('handouts'), 'Pro');
});

test('PROVAL2 host VER16: handouts used on deck A, then deck B (and deck A again, and a new session) opens the Pro panel', async () => {
  const t = harness({ pick: ['handouts3'], save: ['default'] });
  t.open('A.pptx');
  await t.tools.exportHandouts();
  assert.ok(t.log.written.has('/w/A-handouts-3.pdf'));
  assert.deepEqual(t.store.get(TRIAL_KEY), { handouts: 1 });
  // deck B: the Pro panel after the click, before any pick or dialog; nothing written
  t.open('B.pptx');
  const picks = t.log.picks.length; const saves = t.log.saves.length;
  assert.equal(await t.tools.exportHandouts(), undefined);
  assert.equal(t.lic.asked.length, 1);
  assert.equal(t.lic.asked[0].f, 'Notes pages and handouts');
  assert.equal(t.lic.asked[0].d.toolId, 'handouts');
  assert.equal(t.lic.asked[0].d.triesUsed, 1);
  assert.equal(t.log.picks.length, picks, 'no layout pick');
  assert.equal(t.log.saves.length, saves, 'no save dialog');
  assert.equal(t.log.written.size, 1, 'nothing written for deck B');
  // deck A again, from the Explorer
  await t.tools.exportHandouts(t.Uri.file('/w/A.pptx'));
  assert.equal(t.lic.asked.length, 2);
  // a new session (new tools, same globalState): still asks
  const t2 = harness({ store: t.store, pick: ['notes'], save: ['default'] });
  t2.open('C.pptx');
  await t2.tools.exportHandouts();
  assert.equal(t2.lic.asked.length, 1);
  assert.equal(t2.log.written.size, 0);
  assert.deepEqual(t.store.get(TRIAL_KEY), { handouts: 1 }, 'no count past the limit');
});

test('PROVAL2 host: Escape at the layout pick or at the save dialog, and the buy row, use no try', async () => {
  const t = harness({ pick: [undefined, 'notes', 'zovoProBuyRow'], save: [undefined] });
  t.open('A.pptx');
  await t.tools.exportHandouts();
  await t.tools.exportHandouts();
  await t.tools.exportHandouts();
  assert.equal(t.log.picks.length, 3);
  assert.equal(t.log.saves.length, 1);
  assert.equal(t.log.written.size, 0);
  assert.equal(t.store.get(TRIAL_KEY), undefined);
  assert.equal(t.pro.left('handouts'), 1);
  assert.equal(t.lic.asked.length, 0);
});

test('PROVAL2 host: Pro on runs every time with no count and no panel; old counts 1/2/3 open the panel', async () => {
  const t = harness({ pro: true, pick: ['notes', 'handouts6', 'handouts2'], save: ['default', 'default', 'default'], store: new Map([[TRIAL_KEY, { handouts: 3 }]]) });
  t.open('A.pptx');
  for (let i = 0; i < 3; i++) await t.tools.exportHandouts();
  assert.equal(t.log.written.size, 3);
  assert.equal(t.lic.asked.length, 0);
  assert.deepEqual(t.store.get(TRIAL_KEY), { handouts: 3 }, 'count untouched');
  assert.ok(t.log.picks.every((p) => !p.items.some((i) => i.id === 'zovoProBuyRow')), 'no buy row for Pro');
  for (const n of [1, 2, 3]) {
    const o = harness({ pick: ['notes'], save: ['default'], store: new Map([[TRIAL_KEY, { handouts: n }]]) });
    o.open('A.pptx');
    await o.tools.exportHandouts();
    assert.equal(o.lic.asked.length, 1, 'old count ' + n);
    assert.equal(o.log.written.size, 0);
  }
});

test('PROVAL2 host: a deck without notes writes notes pages (counts the try); handouts, layout and target from a script', async () => {
  const noNotes = { widthPx: 960, heightPx: 720, slides: [{ notes: '' }, { notes: '' }] };
  const t = harness({ config: { handoutPaper: 'letter' } });
  t.open('Plain.pptx', noNotes);
  const target = t.Uri.file('/out/plain.pdf');
  const r = await t.tools.exportHandouts({ layout: 'notes', target });
  assert.equal(t.log.picks.length + t.log.saves.length, 0, 'no pick, no dialog');
  assert.equal(r.pages, 2);
  const pdf = readPdf(t.log.written.get('/out/plain.pdf'));
  assert.equal(pdf.count, 2);
  assert.match(pdf.raw, /\/MediaBox \[0 0 612 792\]/, 'the paper setting');
  assert.deepEqual(t.store.get(TRIAL_KEY), { handouts: 1 });
  assert.equal(t.log.notesReq.length, 0);
});

test('PROVAL2 host: if the webview cannot draw the notes picture, the notes are still written (as "?") and the message says so', async () => {
  const t = harness({ pick: ['notes'], save: ['default'], noPictures: true });
  t.open('A.pptx');
  const r = await t.tools.exportHandouts();
  assert.deepEqual(r.unwritten, [4]);
  assert.deepEqual(r.pictured, []);
  assert.match(t.log.info.at(-1), /The notes of slide 4 could not be drawn; letters the PDF font does not have show as "\?"/);
  assert.ok(t.log.written.size === 1);
});

test('PROVAL2 host: the Export (Pro) menu lists it after the PDF export and runs it', async () => {
  const t = harness({ pick: ['handouts', 'handouts2'], save: ['default'] });
  t.open('A.pptx');
  await t.tools.menu();
  const items = t.log.picks[0].items;
  const i = items.findIndex((x) => x.id === 'handouts');
  assert.equal(items[i - 1].id, 'pdf');
  assert.equal(items[i].label, 'Notes pages and handouts as PDF');
  assert.equal(items[i].description, 'PRO \u00b7 1 free try'); // CONV6: PRO mark
  assert.ok(t.log.written.has('/w/A-handouts-2.pdf'));
});

// ---------- wiring ----------
test('PROVAL2 wiring: feature, palette command, Explorer entry, Pro tools row, Pro info tab, setting; free stays free', () => {
  assert.equal(FEATURES.handouts.title, 'Notes pages and handouts');
  assert.match(FEATURES.handouts.detail, /speaker notes/);
  assert.ok(PRO_TOOLS.includes('Notes pages and handouts'));
  const cmd = (id) => pkg.contributes.commands.find((c) => c.command === id);
  assert.deepEqual(cmd('pptxViewer.exportHandouts'), { command: 'pptxViewer.exportHandouts', title: 'Export Notes Pages and Handouts (PDF) (Pro)...', category: 'PPTX Viewer Pro' });
  assert.equal(cmd('pptxViewer.zovoPro.handouts').title, 'Zovo Pro: Notes Pages and Handouts');
  const pal = pkg.contributes.menus.commandPalette;
  assert.equal(pal.find((m) => m.command === 'pptxViewer.exportHandouts').when, 'config.pptxViewer.showProFeatures');
  assert.equal(pal.find((m) => m.command === 'pptxViewer.zovoPro.handouts').when, 'false');
  const ex = pkg.contributes.menus['explorer/context'].find((m) => m.command === 'pptxViewer.zovoPro.handouts');
  assert.match(ex.when, /pptx\|pptm\|ppsx\|potx.*!isWeb && config\.pptxViewer\.showProFeatures/);
  const row = TOOLS.find((x) => x.id === 'handouts');
  assert.deepEqual(row, { id: 'handouts', title: 'Notes Pages and Handouts', ctx: 'pptxViewer.exportHandouts', view: 'pptxViewer.exportHandouts' });
  assert.equal(TOOLS[TOOLS.findIndex((x) => x.id === 'handouts') - 1].id, 'pdf');
  const info = require('../src/license/config').pro_info;
  assert.ok(info.tools.some((x) => x.id === 'handouts' && x.title === 'Notes Pages and Handouts'), 'Pro info tab lists it');
  assert.ok(info.tools.every((x) => FEATURES[x.id]), 'every proinfo id is a feature id');
  const paper = pkg.contributes.configuration.properties['pptxViewer.handoutPaper'];
  assert.deepEqual(paper.enum, ['auto', 'a4', 'letter']);
  assert.equal(paper.default, 'auto');
  // the free commands stay free (no "Pro" in their title, category "PPTX")
  for (const id of ['pptxViewer.present', 'pptxViewer.toggleNotes', 'pptxViewer.copySlidePng', 'pptxViewer.saveSlidePng', 'pptxViewer.copySlideMarkdown', 'pptxViewer.copyDeckMarkdown']) {
    assert.equal(cmd(id).category, 'PPTX', id);
    assert.doesNotMatch(cmd(id).title, /Pro/, id);
  }
  // the extension registers the command; the webview answers notesPictures
  const ext = fs.readFileSync(path.join(__dirname, '..', 'src', 'extension.js'), 'utf8');
  assert.match(ext, /registerCommand\('pptxViewer\.exportHandouts'/);
  assert.match(ext, /m\.type === 'notesPictures'/);
  const viewer = fs.readFileSync(path.join(__dirname, '..', 'media', 'viewer.js'), 'utf8');
  assert.match(viewer, /m\.type === 'notesPictures'\) \{\s*notesPictures\(m\)/);
  assert.match(viewer, /C\.wrapLines\(/);
});
