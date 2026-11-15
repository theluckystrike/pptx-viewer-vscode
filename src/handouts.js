'use strict';
// PROVAL2 (15 Nov 2026), Zovo Pro: "Export Notes Pages and Handouts (PDF)". Pure functions only (no vscode):
// the layouts, the page geometry, the notes text as real PDF text (Helvetica, WinAnsi), wrapping and overflow onto
// continuation pages, and the PDF itself (src/pdfwriter.js writePdf). The slide pictures are the JPEGs the free
// viewer's renderer already draws for "Export the deck as PDF".
// Notes in a script the built-in PDF fonts cannot write (for example Greek, Cyrillic, Polish, Chinese or Arabic) are
// drawn as a picture by the webview with the computer's own fonts; those notes can be read and printed but not
// searched. The export tells the user which slides that was.
const { wrapLines } = require('../media/core');
const { writePdf, jpegInfo } = require('./pdfwriter');

const LAYOUTS = [
  { id: 'notes', perPage: 1, label: 'Notes pages', detail: 'One slide with its speaker notes per page. Long notes go on to the next page.', file: 'notes' },
  { id: 'handouts2', perPage: 2, label: 'Handouts: 2 slides per page', detail: 'Two large slides, one above the other.', file: 'handouts-2' },
  { id: 'handouts3', perPage: 3, label: 'Handouts: 3 slides per page, with lines for writing', detail: 'Each slide on the left, lines for notes on the right.', file: 'handouts-3' },
  { id: 'handouts6', perPage: 6, label: 'Handouts: 6 slides per page', detail: 'Two columns of three slides.', file: 'handouts-6' },
];
const layoutById = (id) => LAYOUTS.find((l) => l.id === id) || null;

const PAPER = { a4: { id: 'a4', w: 595.28, h: 841.89, label: 'A4' }, letter: { id: 'letter', w: 612, h: 792, label: 'Letter' } };
/** The paper from the setting ('auto', 'a4', 'letter'); auto is Letter for English (US) VS Code, else A4. */
function paperFor(setting, language) {
  const s = String(setting || 'auto').toLowerCase();
  if (s === 'a4' || s === 'letter') return PAPER[s];
  return /^en(-us)?$/i.test(String(language || '')) ? PAPER.letter : PAPER.a4;
}

// Helvetica widths (the standard 14 font metrics, 1/1000 em) by WinAnsi code. Letters with accents take the width of
// their base letter, as in the font.
const W_ASCII = [278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,
  1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,
  333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584];
const W_HIGH = { // 0x80..0xff
  0x80: 556, 0x82: 222, 0x83: 556, 0x84: 333, 0x85: 1000, 0x86: 556, 0x87: 556, 0x88: 333, 0x89: 1000, 0x8a: 667, 0x8b: 333, 0x8c: 1000, 0x8e: 611,
  0x91: 222, 0x92: 222, 0x93: 333, 0x94: 333, 0x95: 350, 0x96: 556, 0x97: 1000, 0x98: 333, 0x99: 1000, 0x9a: 500, 0x9b: 333, 0x9c: 944, 0x9e: 500, 0x9f: 667,
  0xa0: 278, 0xa1: 333, 0xa2: 556, 0xa3: 556, 0xa4: 556, 0xa5: 556, 0xa6: 260, 0xa7: 556, 0xa8: 333, 0xa9: 737, 0xaa: 370, 0xab: 556, 0xac: 584, 0xad: 333, 0xae: 737, 0xaf: 333,
  0xb0: 400, 0xb1: 584, 0xb2: 333, 0xb3: 333, 0xb4: 333, 0xb5: 556, 0xb6: 537, 0xb7: 278, 0xb8: 333, 0xb9: 333, 0xba: 365, 0xbb: 556, 0xbc: 834, 0xbd: 834, 0xbe: 834, 0xbf: 611,
  0xc6: 1000, 0xc7: 722, 0xd0: 722, 0xd1: 722, 0xd7: 584, 0xd8: 778, 0xdd: 667, 0xde: 667, 0xdf: 611,
  0xe6: 889, 0xe7: 500, 0xf0: 556, 0xf7: 584, 0xf8: 611, 0xfd: 500, 0xfe: 556, 0xff: 500,
};
for (let c = 0xc0; c <= 0xc5; c++) W_HIGH[c] = 667; // A
for (let c = 0xc8; c <= 0xcb; c++) W_HIGH[c] = 667; // E
for (let c = 0xcc; c <= 0xcf; c++) W_HIGH[c] = 278; // I
for (let c = 0xd2; c <= 0xd6; c++) W_HIGH[c] = 778; // O
for (let c = 0xd9; c <= 0xdc; c++) W_HIGH[c] = 722; // U
for (let c = 0xe0; c <= 0xe5; c++) W_HIGH[c] = 556; // a
for (let c = 0xe8; c <= 0xeb; c++) W_HIGH[c] = 556; // e
for (let c = 0xec; c <= 0xef; c++) W_HIGH[c] = 278; // i
for (let c = 0xf1; c <= 0xf6; c++) W_HIGH[c] = 556; // n, o
for (let c = 0xf9; c <= 0xfc; c++) W_HIGH[c] = 556; // u

// WinAnsi codes 0x80..0x9f that are not Latin-1.
const WIN_HIGH = { 0x20ac: 0x80, 0x201a: 0x82, 0x0192: 0x83, 0x201e: 0x84, 0x2026: 0x85, 0x2020: 0x86, 0x2021: 0x87, 0x02c6: 0x88, 0x2030: 0x89, 0x0160: 0x8a, 0x2039: 0x8b,
  0x0152: 0x8c, 0x017d: 0x8e, 0x2018: 0x91, 0x2019: 0x92, 0x201c: 0x93, 0x201d: 0x94, 0x2022: 0x95, 0x2013: 0x96, 0x2014: 0x97, 0x02dc: 0x98, 0x2122: 0x99, 0x0161: 0x9a,
  0x203a: 0x9b, 0x0153: 0x9c, 0x017e: 0x9e, 0x0178: 0x9f };
// Characters that mean the same as a WinAnsi one (spaces, dashes, quotes).
const SAME = { 0x2009: ' ', 0x200a: ' ', 0x2002: ' ', 0x2003: ' ', 0x2007: ' ', 0x202f: ' ', 0x2010: '-', 0x2011: '-', 0x2212: '-', 0x2032: "'", 0x2033: '"', 0x200b: '', 0xfeff: '', 0x00ad: '' };

/** The text made ready for WinAnsi: NFC, same-meaning characters swapped. */
function prepText(s) {
  let t = String(s == null ? '' : s).normalize('NFC');
  t = t.replace(/[      ‐‑−′″​﻿­]/g, (c) => SAME[c.codePointAt(0)]);
  return t;
}
/** WinAnsi byte of one character, or -1. */
function winCode(ch) {
  const cp = ch.codePointAt(0);
  if (cp >= 0x20 && cp <= 0x7e) return cp;
  if (cp >= 0xa0 && cp <= 0xff) return cp;
  return WIN_HIGH[cp] !== undefined ? WIN_HIGH[cp] : -1;
}
/** True when every character can be written with the built-in PDF font (after prepText). */
function canWrite(s) {
  for (const ch of prepText(s).replace(/[\n\t\r]/g, '')) if (winCode(ch) < 0) return false;
  return true;
}
/** Width of s in points in Helvetica at size pt (unknown characters count as an "m", wider than most). */
function textWidth(s, size) {
  let w = 0;
  for (const ch of String(s)) {
    const c = winCode(ch);
    w += c < 0 ? 833 : c <= 0x7e ? W_ASCII[c - 32] : (W_HIGH[c] || 556);
  }
  return (w * size) / 1000;
}
/** A PDF literal string in WinAnsi bytes (ASCII with octal escapes). Characters it cannot write become "?". */
function winString(s) {
  let out = '(';
  for (const ch of prepText(s)) {
    let c = winCode(ch);
    if (c < 0) c = 0x3f;
    if (c === 0x28 || c === 0x29 || c === 0x5c) out += '\\' + String.fromCharCode(c);
    else if (c >= 0x20 && c <= 0x7e) out += String.fromCharCode(c);
    else out += '\\' + c.toString(8).padStart(3, '0');
  }
  return out + ')';
}

const num = (n) => (Math.round(n * 100) / 100).toString();

// Page frame (points, top-left origin; writePdf flips y). Margins, header and footer are the same on every layout.
const FRAME = { side: 40, headerY: 30, bodyTop: 50, footerY: 24, bodyBottomGap: 42 };
const NOTES_FONT = 11;
const NOTES_LEAD = 14.5;
const LABEL_FONT = 8;

/** Rect of width/height ratio aspect fitted (centered) inside box. */
function fit(aspect, box) {
  let w = box.w;
  let h = w / aspect;
  if (h > box.h) { h = box.h; w = h * aspect; }
  return { x: box.x + (box.w - w) / 2, y: box.y + (box.h - h) / 2, w, h };
}

/**
 * Geometry of one page of a layout: the slide cells, and for notes pages the notes box (first page) and the box on
 * continuation pages; for 3 per page the writing lines. All in points from the top-left corner.
 */
function geometry(layoutId, paper, aspect) {
  const a = aspect > 0 ? aspect : 16 / 9;
  const W = paper.w;
  const H = paper.h;
  const body = { x: FRAME.side, y: FRAME.bodyTop, w: W - 2 * FRAME.side, h: H - FRAME.bodyBottomGap - FRAME.bodyTop };
  if (layoutId === 'notes') {
    const sw = W - 2 * 72;
    const slide = fit(a, { x: 72, y: body.y + 10, w: sw, h: body.h * 0.45 });
    slide.y = body.y + 10; // top-aligned
    const nx = 54;
    const nw = W - 2 * nx;
    const top = slide.y + slide.h + 22;
    const notes = { x: nx, y: top, w: nw, h: body.y + body.h - top };
    const contTop = body.y + 26; // under the "Slide N notes, continued" line
    const next = { x: nx, y: contTop, w: nw, h: body.y + body.h - contTop };
    return { paper, body, cells: [slide], slides: [slide], notes, next, lines: [] };
  }
  const per = layoutId === 'handouts2' ? 2 : layoutId === 'handouts3' ? 3 : 6;
  const cols = per === 6 ? 2 : 1;
  const rows = per / cols;
  const gap = 16;
  const label = LABEL_FONT + 6; // room for "Slide N" under each slide
  const cellW = (body.w - (cols - 1) * gap) / cols;
  const cellH = (body.h - (rows - 1) * gap) / rows;
  const cells = [];
  const slides = [];
  const lines = [];
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      const cell = { x: body.x + c * (cellW + gap), y: body.y + r * (cellH + gap), w: cellW, h: cellH };
      cells.push(cell);
      if (per === 3) {
        const box = { x: cell.x, y: cell.y, w: cell.w * 0.5, h: cell.h - label };
        const s = fit(a, box);
        s.x = cell.x; // left-aligned, the lines take the right side
        slides.push(s);
        const lx = s.x + s.w + 18;
        const lw = cell.x + cell.w - lx;
        const ls = [];
        for (let y = s.y + 18; y <= s.y + s.h + 0.01; y += 18) ls.push({ x: lx, y, w: lw });
        lines.push(ls);
      } else {
        const inset = per === 2 ? 32 : 0;
        slides.push(fit(a, { x: cell.x + inset, y: cell.y, w: cell.w - 2 * inset, h: cell.h - label }));
      }
    }
  }
  return { paper, body, cells, slides, lines, notes: null, next: null };
}

/** How many notes lines fit in a box. */
const linesIn = (box) => Math.max(1, Math.floor((box.h + NOTES_LEAD - NOTES_FONT) / NOTES_LEAD));

/** The notes of a slide wrapped to the notes box width (Helvetica widths). */
function wrapNotes(notes, width) {
  return wrapLines(prepText(notes), width - 0.5, (s) => textWidth(s, NOTES_FONT));
}

/**
 * The pages of a layout. slides: [{ n, notes, hidden, picture? }] (picture = [{ jpeg }] for notes drawn by the
 * webview, one picture per page). Returns [{ kind: 'notes'|'cont'|'handout', slides, lines?, picture? }].
 */
function planPages(layoutId, slides, geo) {
  const pages = [];
  if (layoutId === 'notes') {
    const first = linesIn(geo.notes);
    const next = linesIn(geo.next);
    for (const s of slides) {
      if (s.picture && s.picture.length) {
        s.picture.forEach((p, i) => pages.push({ kind: i ? 'cont' : 'notes', slides: [s], picture: p }));
        continue;
      }
      const lines = wrapNotes(s.notes || '', geo.notes.w);
      pages.push({ kind: 'notes', slides: [s], lines: lines.slice(0, first) });
      for (let i = first; i < lines.length; i += next) pages.push({ kind: 'cont', slides: [s], lines: lines.slice(i, i + next) });
    }
    return pages;
  }
  const per = geo.slides.length;
  for (let i = 0; i < slides.length; i += per) pages.push({ kind: 'handout', slides: slides.slice(i, i + per) });
  return pages;
}

const slideRange = (ss) => (ss.length === 1 ? 'Slide ' + ss[0].n : 'Slides ' + ss[0].n + '-' + ss[ss.length - 1].n);

/**
 * The PDF. opts: { layout, slides: [{ n, jpeg, notes, hidden, picture? }], deckTitle, paper, aspect, date }.
 * Returns { pdf: Buffer, pages: number }.
 */
function handoutsPdf(opts) {
  const layout = layoutById(opts.layout);
  if (!layout) throw new Error('Unknown layout.');
  if (!Array.isArray(opts.slides) || !opts.slides.length) throw new Error('No slides to write.');
  const paper = opts.paper || PAPER.a4;
  const geo = geometry(layout.id, paper, opts.aspect);
  const plan = planPages(layout.id, opts.slides, geo);
  const W = paper.w;
  const H = paper.h;
  const Y = (y) => num(H - y); // top-left to PDF coordinates
  const title = opts.deckTitle && canWrite(opts.deckTitle) ? prepText(opts.deckTitle) : '';
  const date = String(opts.date || '');
  const total = plan.length;
  const text = (font, size, x, y, s, gray) => (gray !== undefined ? num(gray) + ' g ' : '') + 'BT /' + font + ' ' + num(size) + ' Tf ' + num(x) + ' ' + Y(y) + ' Td ' + winString(s) + ' Tj ET' + (gray !== undefined ? ' 0 g' : '') + '\n';
  const fitText = (s, size, maxW) => {
    if (textWidth(s, size) <= maxW) return s;
    let t = Array.from(s);
    while (t.length && textWidth(t.join('') + '...', size) > maxW) t.pop();
    return t.join('') + '...';
  };
  const pages = plan.map((pg, pi) => {
    const images = [];
    let ops = '';
    // header: deck title left, date right; a thin rule under it
    const dateW = date ? textWidth(date, 9) : 0;
    if (title) ops += text('F2', 10, FRAME.side, FRAME.headerY, fitText(title, 10, W - 2 * FRAME.side - dateW - 20));
    if (date) ops += text('F1', 9, W - FRAME.side - dateW, FRAME.headerY, date, 0.35);
    ops += '0.8 G 0.5 w ' + num(FRAME.side) + ' ' + Y(FRAME.headerY + 8) + ' m ' + num(W - FRAME.side) + ' ' + Y(FRAME.headerY + 8) + ' l S 0 G\n';
    // footer: the slide numbers left, "Page N of M" right
    const left = slideRange(pg.slides);
    const right = 'Page ' + (pi + 1) + ' of ' + total;
    ops += text('F1', 9, FRAME.side, H - FRAME.footerY, left, 0.35);
    ops += text('F1', 9, W - FRAME.side - textWidth(right, 9), H - FRAME.footerY, right, 0.35);
    const drawSlide = (s, r) => {
      if (s.jpeg) {
        const name = 'I' + images.length;
        images.push(s.jpeg);
        ops += 'q ' + num(r.w) + ' 0 0 ' + num(r.h) + ' ' + num(r.x) + ' ' + Y(r.y + r.h) + ' cm /' + name + ' Do Q\n';
      }
      ops += '0.6 G 0.5 w ' + num(r.x) + ' ' + Y(r.y + r.h) + ' ' + num(r.w) + ' ' + num(r.h) + ' re S 0 G\n';
    };
    if (pg.kind === 'notes' || pg.kind === 'cont') {
      const s = pg.slides[0];
      let box = geo.next;
      if (pg.kind === 'notes') {
        drawSlide(s, geo.slides[0]);
        if (s.hidden) ops += text('F1', LABEL_FONT, geo.slides[0].x, geo.slides[0].y + geo.slides[0].h + 10, 'Hidden slide', 0.35);
        box = geo.notes;
      } else {
        ops += text('F2', 10, box.x, box.y - 12, 'Slide ' + s.n + ' notes, continued');
      }
      if (pg.picture && pg.picture.jpeg) {
        const info = jpegInfo(pg.picture.jpeg);
        const scale = pg.picture.scale > 0 ? pg.picture.scale : 3;
        const w = Math.min(box.w, info ? info.width / scale : box.w);
        const h = Math.min(box.h, info ? info.height / scale : box.h);
        const name = 'I' + images.length;
        images.push(pg.picture.jpeg);
        ops += 'q ' + num(w) + ' 0 0 ' + num(h) + ' ' + num(box.x) + ' ' + Y(box.y + h) + ' cm /' + name + ' Do Q\n';
      } else if (pg.lines && pg.lines.length) {
        // one text object, real text: selectable and searchable
        ops += 'BT /F1 ' + NOTES_FONT + ' Tf ' + NOTES_LEAD + ' TL ' + num(box.x) + ' ' + Y(box.y + NOTES_FONT) + ' Td\n';
        pg.lines.forEach((l, i) => { ops += (i ? 'T* ' : '') + winString(l) + ' Tj\n'; });
        ops += 'ET\n';
      }
    } else {
      pg.slides.forEach((s, i) => {
        const r = geo.slides[i];
        drawSlide(s, r);
        ops += text('F1', LABEL_FONT, r.x, r.y + r.h + LABEL_FONT + 3, 'Slide ' + s.n + (s.hidden ? ' (hidden)' : ''), 0.35);
        for (const l of geo.lines[i] || []) ops += '0.7 G 0.5 w ' + num(l.x) + ' ' + Y(l.y) + ' m ' + num(l.x + l.w) + ' ' + Y(l.y) + ' l S 0 G\n';
      });
    }
    return { content: ops, images };
  });
  const pdf = writePdf(pages, { widthPt: W, heightPt: H, title: opts.deckTitle || '', subject: layout.label });
  return { pdf, pages: pages.length, plan };
}

/** "deck-notes.pdf", "deck-handouts-3.pdf". */
function defaultFileName(base, layoutId) {
  const l = layoutById(layoutId);
  return (base || 'deck') + '-' + (l ? l.file : 'notes') + '.pdf';
}

/** Local date as YYYY-MM-DD. */
function isoDate(d) {
  const t = d instanceof Date ? d : new Date();
  return t.getFullYear() + '-' + String(t.getMonth() + 1).padStart(2, '0') + '-' + String(t.getDate()).padStart(2, '0');
}

module.exports = { LAYOUTS, layoutById, PAPER, paperFor, geometry, planPages, wrapNotes, handoutsPdf, defaultFileName, isoDate, canWrite, prepText, textWidth, winString, linesIn, NOTES_FONT, NOTES_LEAD, FRAME };
