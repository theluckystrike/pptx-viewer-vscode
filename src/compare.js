'use strict';
// Zovo Pro "Compare Two Decks" (pure part, no VS Code): reads two decks, lines the slides up by title and text
// (finds inserted, deleted and moved slides), then lists what changed on each pair: title, body text (word level),
// speaker notes, tables, pictures (by the media file's CRC-32 and size from the zip index, so no picture is
// unpacked) and layout. Also writes the HTML report and the CSV / Markdown change list. No network.
const { parseDeck } = require('./pptx');
const { readXmlParts, resolveTarget, relsPathFor, isZip } = require('./ooxml/zip');
const { parseXml, find, findAll, elements } = require('./ooxml/xml');

class CompareError extends Error {}

const MAX_SLIDES = 5000;
const DP_CELLS = 4000000; // longest common subsequence table limit
const MATCH_MIN = 0.4;
const PAIR_LIMIT = 6000000; // slide pairs scored in full; above it only slides near each other are scored

// ---------- reading a deck ----------

/** CRC-32 and size of every file in the zip central directory. Nothing is unpacked. Map name -> "crc:size". */
function mediaIds(bytes) {
  const ids = new Map();
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 22 - 65535); i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) return ids;
  const count = dv.getUint16(eocd + 10, true);
  let p = dv.getUint32(eocd + 16, true);
  if (count === 0xffff || p === 0xffffffff) return ids;
  for (let n = 0; n < count && p + 46 <= bytes.length; n++) {
    if (dv.getUint32(p, true) !== 0x02014b50) break;
    const crc = dv.getUint32(p + 16, true);
    const size = dv.getUint32(p + 24, true);
    const nameLen = dv.getUint16(p + 28, true);
    const extra = dv.getUint16(p + 30, true);
    const comment = dv.getUint16(p + 32, true);
    const name = Buffer.from(bytes.buffer, bytes.byteOffset + p + 46, Math.min(nameLen, bytes.length - p - 46)).toString('utf8');
    ids.set(name.replace(/^\/+/, ''), crc.toString(16).padStart(8, '0') + ':' + size);
    p += 46 + nameLen + extra + comment;
  }
  return ids;
}

function relMap(xml) {
  const map = new Map();
  if (!xml) return map;
  for (const r of findAll(parseXml(xml), 'Relationship')) map.set(r.attrs.Id, { type: r.attrs.Type || '', target: r.attrs.Target || '', external: r.attrs.TargetMode === 'External' });
  return map;
}

function layoutName(parts, layoutPart) {
  const xml = layoutPart && parts.get(layoutPart);
  if (!xml) return '';
  const c = find(parseXml(xml), 'p:cSld');
  return (c && c.attrs.name) || '';
}

/** Extract what the comparison needs from deck bytes. Throws CompareError with a plain message. */
function readDeckForCompare(bytes, label) {
  const name = label || 'The file';
  if (!bytes || !bytes.length) throw new CompareError(name + ' is empty (0 bytes).');
  const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  if (!isZip(u8)) {
    const enc = Buffer.from('EncryptedPackage', 'utf16le');
    if (Buffer.from(u8.buffer, u8.byteOffset, Math.min(u8.length, 4 * 1024 * 1024)).includes(enc)) throw new CompareError(name + ' is password protected. Remove the password in PowerPoint, then compare again.');
    throw new CompareError(name + ' is not a .pptx deck (an old .ppt file or a damaged file). Save it as .pptx in PowerPoint first.');
  }
  let deck;
  let parts;
  try {
    deck = parseDeck(u8);
    parts = readXmlParts(u8);
  } catch (e) {
    throw new CompareError(name + ' could not be read as a deck: ' + ((e && e.message) || e));
  }
  const media = mediaIds(u8);
  const ct = parts.get('[Content_Types].xml') || '';
  const mm = /PartName="\/?([^"]+)"[^>]*ContentType="[^"]*presentation[^"]*main\+xml"/i.exec(ct) || /ContentType="[^"]*presentation[^"]*main\+xml"[^>]*PartName="\/?([^"]+)"/i.exec(ct);
  const mainPart = mm ? mm[1] : 'ppt/presentation.xml';
  const prels = relMap(parts.get(relsPathFor(mainPart)));
  const ids = find(parseXml(parts.get(mainPart) || '<x/>'), 'p:sldIdLst');
  const slidePartNames = [];
  for (const sid of ids ? elements(ids).filter((e) => e.name === 'p:sldId') : []) {
    const rel = prels.get(sid.attrs['r:id']);
    if (rel && !rel.external) slidePartNames.push(resolveTarget(mainPart, rel.target));
  }
  const layoutCache = new Map();
  const slides = deck.slides.map((s, i) => {
    const part = slidePartNames[i];
    const xml = part && parts.get(part);
    const pics = [];
    let layout = '';
    if (xml) {
      const rels = relMap(parts.get(relsPathFor(part)));
      for (const m of xml.matchAll(/r:embed="([^"]+)"/g)) {
        const r = rels.get(m[1]);
        if (!r || r.external) continue;
        const target = resolveTarget(part, r.target);
        pics.push({ part: target, id: media.get(target) || 'z:' + target });
      }
      for (const r of rels.values()) {
        if (/\/slideLayout$/.test(r.type) && !r.external) {
          const lp = resolveTarget(part, r.target);
          if (!layoutCache.has(lp)) layoutCache.set(lp, layoutName(parts, lp));
          layout = layoutCache.get(lp);
        }
      }
    }
    const body = [];
    const tables = [];
    for (const b of s.blocks) {
      if (b.kind === 'text') for (const p of b.paragraphs) body.push(p.text);
      else if (b.kind === 'table') tables.push(b.rows);
    }
    return { index: i + 1, title: s.title || '', fallbackTitle: s.fallbackTitle || '', body, notes: s.notes ? s.notes.split('\n') : [], tables, pics, layout, hidden: !!s.hidden };
  });
  return { slides };
}

// ---------- text diff ----------

/** Longest common subsequence of two arrays of strings. Returns ops [{t:'eq'|'del'|'ins', v}] or null when too big. */
function lcsOps(a, b) {
  const n = a.length; const m = b.length;
  // Trim the common head and tail first: most edits are small.
  let s = 0;
  while (s < n && s < m && a[s] === b[s]) s++;
  let e = 0;
  while (e < n - s && e < m - s && a[n - 1 - e] === b[m - 1 - e]) e++;
  const A = a.slice(s, n - e); const B = b.slice(s, m - e);
  const ops = [];
  for (let i = 0; i < s; i++) ops.push({ t: 'eq', v: a[i] });
  if (A.length * B.length > DP_CELLS) {
    for (const v of A) ops.push({ t: 'del', v });
    for (const v of B) ops.push({ t: 'ins', v });
  } else if (!A.length || !B.length) {
    for (const v of A) ops.push({ t: 'del', v });
    for (const v of B) ops.push({ t: 'ins', v });
  } else {
    const w = B.length + 1;
    const dp = new Uint32Array((A.length + 1) * w);
    for (let i = A.length - 1; i >= 0; i--) for (let j = B.length - 1; j >= 0; j--) {
      dp[i * w + j] = A[i] === B[j] ? dp[(i + 1) * w + j + 1] + 1 : Math.max(dp[(i + 1) * w + j], dp[i * w + j + 1]);
    }
    let i = 0; let j = 0;
    while (i < A.length && j < B.length) {
      if (A[i] === B[j]) { ops.push({ t: 'eq', v: A[i] }); i++; j++; }
      else if (dp[(i + 1) * w + j] >= dp[i * w + j + 1]) ops.push({ t: 'del', v: A[i++] });
      else ops.push({ t: 'ins', v: B[j++] });
    }
    while (i < A.length) ops.push({ t: 'del', v: A[i++] });
    while (j < B.length) ops.push({ t: 'ins', v: B[j++] });
  }
  for (let i = n - e; i < n; i++) ops.push({ t: 'eq', v: a[i] });
  return ops;
}

const words = (s) => String(s).split(/(\s+)/).filter((x) => x !== '');

/** Word-level diff of two strings: [{t, text}] with neighbouring ops of the same kind joined. */
function wordDiff(a, b) {
  const ops = lcsOps(words(a), words(b));
  const out = [];
  for (const o of ops) {
    const last = out[out.length - 1];
    if (last && last.t === o.t) last.text += o.v; else out.push({ t: o.t, text: o.v });
  }
  return out;
}

const norm = (s) => String(s).toLowerCase().replace(/\s+/g, ' ').trim();
function tokenSet(s) { return new Set(norm(s).split(/[^\p{L}\p{N}]+/u).filter(Boolean)); }
function jaccard(a, b) {
  if (!a.size && !b.size) return 1;
  let inter = 0;
  const [small, big] = a.size <= b.size ? [a, b] : [b, a];
  for (const x of small) if (big.has(x)) inter++;
  return inter / (a.size + b.size - inter);
}

/** Paragraph lists to line ops: equal lines, and a deleted line next to an inserted line that is alike becomes a word diff. */
function lineDiff(a, b) {
  const ops = lcsOps(a, b);
  const out = [];
  let i = 0;
  while (i < ops.length) {
    if (ops[i].t === 'eq') { out.push({ t: 'eq', parts: [{ t: 'eq', text: ops[i].v }] }); i++; continue; }
    const dels = []; const inss = [];
    while (i < ops.length && ops[i].t !== 'eq') { (ops[i].t === 'del' ? dels : inss).push(ops[i].v); i++; }
    const used = new Set();
    const pairs = [];
    for (const d of dels) {
      let best = -1; let bs = 0.3;
      inss.forEach((x, k) => { if (used.has(k)) return; const sc = jaccard(tokenSet(d), tokenSet(x)); if (sc > bs) { bs = sc; best = k; } });
      if (best >= 0) { used.add(best); pairs.push([d, best]); } else pairs.push([d, -1]);
    }
    // Keep reading order: paired lines show as one changed line; the rest as deleted / inserted lines.
    const byIns = new Map(pairs.filter((p) => p[1] >= 0).map((p) => [p[1], p[0]]));
    for (const [d, k] of pairs) if (k < 0) out.push({ t: 'del', parts: [{ t: 'del', text: d }] });
    inss.forEach((x, k) => {
      if (byIns.has(k)) out.push({ t: 'mod', parts: wordDiff(byIns.get(k), x) });
      else out.push({ t: 'ins', parts: [{ t: 'ins', text: x }] });
    });
  }
  return out;
}

// ---------- aligning slides ----------

function slideTokens(s) {
  const t = new Set();
  const add = (x) => { for (const w of tokenSet(x)) t.add(w); };
  add(s.title); for (const p of s.body) add(p);
  for (const tb of s.tables) for (const r of tb) for (const c of r) add(c);
  for (const p of s.pics) t.add('pic:' + p.id);
  return t;
}
const titleOf = (s) => s.title || s.fallbackTitle || '';
function slideKey(s) { return JSON.stringify([norm(s.title), s.body.map(norm), s.tables, s.pics.map((p) => p.id)]); }

function score(a, b) {
  const ta = norm(a.title); const tb = norm(b.title);
  const body = jaccard(a.tokens, b.tokens);
  if (!ta && !tb) return body;
  const titleSim = ta === tb ? 1 : jaccard(tokenSet(a.title), tokenSet(b.title));
  return 0.35 * titleSim + 0.65 * body;
}

/** Longest increasing subsequence (indices into arr); the pairs outside it are the moved slides. */
function lisIndices(arr) {
  const tails = []; const prev = new Array(arr.length).fill(-1); const at = [];
  for (let i = 0; i < arr.length; i++) {
    let lo = 0; let hi = tails.length;
    while (lo < hi) { const mid = (lo + hi) >> 1; if (arr[tails[mid]] < arr[i]) lo = mid + 1; else hi = mid; }
    if (lo > 0) prev[i] = tails[lo - 1];
    tails[lo] = i; at[lo] = i;
  }
  const keep = new Set();
  let k = tails.length ? tails[tails.length - 1] : -1;
  while (k >= 0) { keep.add(k); k = prev[k]; }
  return keep;
}

function align(A, B) {
  for (const s of A) s.tokens = slideTokens(s);
  for (const s of B) s.tokens = slideTokens(s);
  const matchA = new Array(A.length).fill(-1); const matchB = new Array(B.length).fill(-1);
  // 1) identical slides, in order: the nearest unused twin
  const byKey = new Map();
  B.forEach((s, j) => { const k = slideKey(s); if (!byKey.has(k)) byKey.set(k, []); byKey.get(k).push(j); });
  A.forEach((s, i) => {
    const list = byKey.get(slideKey(s));
    if (!list) return;
    let best = -1;
    for (const j of list) if (matchB[j] < 0 && (best < 0 || Math.abs(j - i) < Math.abs(best - i))) best = j;
    if (best >= 0) { matchA[i] = best; matchB[best] = i; }
  });
  // 2) the rest by score, best first, nearer position wins a tie
  const restA = A.map((_, i) => i).filter((i) => matchA[i] < 0);
  const restB = B.map((_, j) => j).filter((j) => matchB[j] < 0);
  const full = restA.length * restB.length <= PAIR_LIMIT;
  const window = Math.max(50, Math.ceil(PAIR_LIMIT / Math.max(1, restA.length) / 2));
  const cand = [];
  for (const i of restA) {
    const lo = full ? 0 : Math.max(0, i - window); const hi = full ? restB.length : Math.min(restB.length, i + window);
    for (let k = lo; k < hi; k++) {
      const j = restB[k];
      const sc = score(A[i], B[j]);
      if (sc >= MATCH_MIN) cand.push([sc, Math.abs(i - j), i, j]);
    }
  }
  cand.sort((x, y) => y[0] - x[0] || x[1] - y[1]);
  for (const [, , i, j] of cand) if (matchA[i] < 0 && matchB[j] < 0) { matchA[i] = j; matchB[j] = i; }
  // moved = matched pairs outside the longest run that keeps the old order
  const pairs = [];
  for (let i = 0; i < A.length; i++) if (matchA[i] >= 0) pairs.push([i, matchA[i]]);
  const keep = lisIndices(pairs.map((p) => p[1]));
  const moved = new Set();
  pairs.forEach((p, k) => { if (!keep.has(k)) moved.add(p[0]); });
  return { matchA, matchB, moved };
}

// ---------- per-slide changes ----------

const picCount = (list) => { const m = new Map(); for (const p of list) m.set(p.id, (m.get(p.id) || 0) + 1); return m; };

function diffSlide(a, b) {
  const changes = [];
  if (a.title !== b.title) changes.push({ kind: 'title', ops: wordDiff(a.title, b.title) });
  if (JSON.stringify(a.body) !== JSON.stringify(b.body)) changes.push({ kind: 'body', lines: lineDiff(a.body, b.body) });
  if (JSON.stringify(a.notes) !== JSON.stringify(b.notes)) changes.push({ kind: 'notes', lines: lineDiff(a.notes, b.notes) });
  const nt = Math.max(a.tables.length, b.tables.length);
  for (let t = 0; t < nt; t++) {
    const ta = a.tables[t]; const tb = b.tables[t];
    if (JSON.stringify(ta) === JSON.stringify(tb)) continue;
    if (!ta || !tb) { changes.push({ kind: 'table', table: t + 1, note: ta ? 'table removed' : 'table added', cells: [] }); continue; }
    const rows = Math.max(ta.length, tb.length);
    const cells = [];
    for (let r = 0; r < rows; r++) {
      const cols = Math.max((ta[r] || []).length, (tb[r] || []).length);
      for (let c = 0; c < cols; c++) {
        const x = (ta[r] || [])[c]; const y = (tb[r] || [])[c];
        if (x === y) continue;
        cells.push({ row: r + 1, col: c + 1, ops: wordDiff(x === undefined ? '' : x, y === undefined ? '' : y) });
      }
    }
    const shape = ta.length + ' x ' + Math.max(0, ...ta.map((r) => r.length)) + ' -> ' + tb.length + ' x ' + Math.max(0, ...tb.map((r) => r.length));
    changes.push({ kind: 'table', table: t + 1, note: ta.length !== tb.length || Math.max(...ta.map((r) => r.length), 0) !== Math.max(...tb.map((r) => r.length), 0) ? 'size ' + shape : '', cells });
  }
  // pictures: ids that left and ids that came; one of each at the same place = replaced
  const ca = picCount(a.pics); const cb = picCount(b.pics);
  const removed = []; const added = [];
  for (const [id, n] of ca) for (let k = (cb.get(id) || 0); k < n; k++) removed.push(a.pics.find((p) => p.id === id));
  for (const [id, n] of cb) for (let k = (ca.get(id) || 0); k < n; k++) added.push(b.pics.find((p) => p.id === id));
  if (removed.length || added.length) {
    const pics = [];
    const k = Math.min(removed.length, added.length);
    for (let i = 0; i < k; i++) pics.push({ t: 'replaced', from: removed[i].part, to: added[i].part });
    for (let i = k; i < removed.length; i++) pics.push({ t: 'removed', part: removed[i].part });
    for (let i = k; i < added.length; i++) pics.push({ t: 'added', part: added[i].part });
    changes.push({ kind: 'picture', pics });
  }
  if (a.layout !== b.layout) changes.push({ kind: 'layout', from: a.layout, to: b.layout });
  return changes;
}

/** Compare deck A (before) with deck B (after). Both come from readDeckForCompare. */
function compareDecks(da, db) {
  const A = da.slides; const B = db.slides;
  if (A.length > MAX_SLIDES || B.length > MAX_SLIDES) throw new CompareError('A deck with more than ' + MAX_SLIDES + ' slides is too big to compare.');
  const { matchA, matchB, moved } = align(A, B);
  const entries = [];
  let ia = 0;
  const flushDeleted = (until) => {
    while (ia < until) { if (matchA[ia] < 0) entries.push({ status: 'deleted', a: ia + 1, b: 0, title: titleOf(A[ia]), changes: [] }); ia++; }
  };
  for (let j = 0; j < B.length; j++) {
    const i = matchB[j];
    if (i < 0) { entries.push({ status: 'inserted', a: 0, b: j + 1, title: titleOf(B[j]), changes: [] }); continue; }
    // deleted slides that sat before this one in the old deck, and are not yet listed
    flushDeleted(i);
    const changes = diffSlide(A[i], B[j]);
    const isMoved = moved.has(i);
    entries.push({ status: changes.length ? 'changed' : isMoved ? 'moved' : 'unchanged', moved: isMoved, a: i + 1, b: j + 1, title: titleOf(B[j]) || titleOf(A[i]), changes });
  }
  flushDeleted(A.length);
  const sum = { slidesBefore: A.length, slidesAfter: B.length, inserted: 0, deleted: 0, moved: 0, changed: 0, unchanged: 0, titles: 0, text: 0, notes: 0, tables: 0, pictures: 0, layouts: 0 };
  for (const e of entries) {
    if (e.status === 'unchanged') sum.unchanged++;
    else if (e.status === 'inserted') sum.inserted++;
    else if (e.status === 'deleted') sum.deleted++;
    else if (e.status === 'moved') sum.moved++;
    else sum.changed++;
    if (e.moved && e.status === 'changed') sum.moved++;
    for (const c of e.changes) sum[{ title: 'titles', body: 'text', notes: 'notes', table: 'tables', picture: 'pictures', layout: 'layouts' }[c.kind]]++;
  }
  const noChanges = !sum.inserted && !sum.deleted && !sum.moved && !sum.changed;
  return { summary: sum, entries, noChanges };
}

// ---------- reports ----------

const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);

function opsHtml(ops) {
  return ops.map((o) => (o.t === 'del' ? '<del>' + esc(o.text) + '</del>' : o.t === 'ins' ? '<ins>' + esc(o.text) + '</ins>' : esc(o.text))).join('');
}
function linesHtml(lines) {
  return '<ul class="lines">' + lines.map((l) => '<li class="' + l.t + '">' + opsHtml(l.parts) + '</li>').join('') + '</ul>';
}
const KIND_LABEL = { title: 'Title', body: 'Body text', notes: 'Speaker notes', table: 'Table', picture: 'Pictures', layout: 'Layout' };

function changeHtml(c) {
  let inner = '';
  if (c.kind === 'title') inner = '<p class="one">' + opsHtml(c.ops) + '</p>';
  else if (c.kind === 'body' || c.kind === 'notes') inner = linesHtml(c.lines);
  else if (c.kind === 'table') inner = (c.note ? '<p class="note">' + esc(c.note) + '</p>' : '') + '<ul class="lines">' + c.cells.map((x) => '<li class="mod">row ' + x.row + ', column ' + x.col + ': ' + opsHtml(x.ops) + '</li>').join('') + '</ul>';
  else if (c.kind === 'picture') inner = '<ul class="lines">' + c.pics.map((p) => '<li class="' + (p.t === 'added' ? 'ins' : p.t === 'removed' ? 'del' : 'mod') + '">' + (p.t === 'replaced' ? (p.from === p.to ? 'picture replaced (new picture in ' + esc(p.to) + ')' : 'picture replaced: <del>' + esc(p.from) + '</del> <ins>' + esc(p.to) + '</ins>') : 'picture ' + p.t + ': ' + esc(p.part)) + '</li>').join('') + '</ul>';
  else if (c.kind === 'layout') inner = '<p class="one">layout: <del>' + esc(c.from || '(none)') + '</del> <ins>' + esc(c.to || '(none)') + '</ins></p>';
  return '<div class="chg"><h4>' + KIND_LABEL[c.kind] + (c.kind === 'table' ? ' ' + c.table : '') + '</h4>' + inner + '</div>';
}

const STATUS_LABEL = { inserted: 'Inserted', deleted: 'Deleted', moved: 'Moved', changed: 'Changed', unchanged: 'Unchanged' };

function summaryLine(s) {
  const bits = [];
  if (s.inserted) bits.push(s.inserted + ' inserted');
  if (s.deleted) bits.push(s.deleted + ' deleted');
  if (s.moved) bits.push(s.moved + ' moved');
  if (s.changed) bits.push(s.changed + ' changed');
  return bits.length ? bits.join(', ') + ', ' + s.unchanged + ' unchanged' : 'No changes';
}

/**
 * The report page. opts: { nameA, nameB, interactive (Open slide N buttons + save buttons), nonce, csp, hideUnchanged }.
 * Everything from the decks is escaped. The saved HTML has no script.
 */
function reportHtml(result, opts) {
  const s = result.summary;
  const o = opts || {};
  const cards = result.entries.filter((e) => e.status !== 'unchanged').map((e) => {
    const jump = o.interactive && e.b ? '<button class="open" data-slide="' + e.b + '">Open slide ' + e.b + '</button>' : '';
    const where = e.status === 'deleted' ? 'was slide ' + e.a : e.status === 'inserted' ? 'new slide ' + e.b : 'slide ' + e.a + (e.a !== e.b ? ' -> ' + e.b : '');
    const label = STATUS_LABEL[e.status] + (e.moved && e.status === 'changed' ? ', moved' : '');
    let body = e.changes.map(changeHtml).join('');
    if (e.status === 'moved') body = '<p class="note">Same content, now at position ' + e.b + ' (was ' + e.a + ').</p>';
    else if (e.moved) body = '<p class="note">Moved from position ' + e.a + ' to ' + e.b + '.</p>' + body;
    return '<section class="card ' + e.status + '"><header><span class="badge ' + e.status + '">' + label + '</span><strong>' + esc(e.title || '(no title)') + '</strong><span class="where">' + where + '</span>' + jump + '</header>' + body + '</section>';
  }).join('\n');
  const saves = o.interactive ? '<p class="saves"><button data-save="html">Save as HTML</button> <button data-save="csv">Save change list (CSV)</button> <button data-save="md">Save change list (Markdown)</button></p>' : '';
  const head = '<meta charset="utf-8">' + (o.csp ? '<meta http-equiv="Content-Security-Policy" content="' + esc(o.csp) + '">' : '');
  const style = '<style' + (o.nonce ? ' nonce="' + o.nonce + '"' : '') + '>body{font:14px/1.5 system-ui,sans-serif;margin:0;padding:20px 28px;color:#222;background:#fff;max-width:980px}h1{font-size:20px;margin:0 0 4px}.sum{margin:6px 0 14px;font-size:15px}.counts span{display:inline-block;margin:0 8px 6px 0;padding:2px 10px;border:1px solid #bbb;border-radius:12px}.card{border:1px solid #ccc;border-radius:6px;margin:12px 0;padding:10px 14px}.card header{display:flex;gap:10px;align-items:baseline;flex-wrap:wrap}.badge{font-size:12px;padding:1px 8px;border-radius:10px;color:#fff;background:#666}.badge.inserted{background:#1a7f37}.badge.deleted{background:#cf222e}.badge.moved{background:#8250df}.badge.changed{background:#9a6700}.where{color:#666;font-size:12px}.open,.saves button{margin-left:auto;font:inherit;cursor:pointer}.saves button{margin:0 6px 0 0}h4{margin:10px 0 2px;font-size:12px;text-transform:uppercase;color:#555}ul.lines{margin:0;padding:0;list-style:none}ul.lines li{padding:1px 0;white-space:pre-wrap}del{background:#ffd7d5;color:#82071e;text-decoration:line-through}ins{background:#ccf3d4;color:#0f5323;text-decoration:none}li.del{color:#82071e}.note,.one{margin:2px 0}@media (prefers-color-scheme:dark){body{background:#1e1e1e;color:#ddd}.card{border-color:#555}del{background:#5a1d1d;color:#ffb3ae}ins{background:#1b4a2a;color:#9be9a8}li.del{color:#ffb3ae}.where,h4{color:#aaa}}</style>';
  const counts = '<p class="counts"><span>' + s.inserted + ' inserted</span><span>' + s.deleted + ' deleted</span><span>' + s.moved + ' moved</span><span>' + s.changed + ' changed</span><span>' + s.unchanged + ' unchanged</span><span>' + s.titles + ' title, ' + s.text + ' text, ' + s.notes + ' notes, ' + s.tables + ' table, ' + s.pictures + ' picture, ' + s.layouts + ' layout edits</span></p>';
  const script = o.interactive ? '<script' + (o.nonce ? ' nonce="' + o.nonce + '"' : '') + '>const v=acquireVsCodeApi();document.addEventListener("click",e=>{const b=e.target.closest("button");if(!b)return;if(b.dataset.slide)v.postMessage({type:"openSlide",slide:Number(b.dataset.slide)});else if(b.dataset.save)v.postMessage({type:"save",what:b.dataset.save});});</script>' : '';
  return '<!doctype html><html lang="en"><head>' + head + '<title>Deck comparison</title>' + style + '</head><body><h1>Deck comparison</h1><p class="sum"><del>' + esc(o.nameA || 'before') + '</del> (' + s.slidesBefore + ' slides) compared with <ins>' + esc(o.nameB || 'after') + '</ins> (' + s.slidesAfter + ' slides). ' + esc(summaryLine(s)) + '.</p>' + counts + saves + (cards || '<p>No changes.</p>') + script + '</body></html>';
}

// CSV cells that start with = + - @ tab or CR are read as formulas by spreadsheet programs: a leading apostrophe stops that.
function csvCell(v) {
  let s = String(v == null ? '' : v).replace(/\r?\n/g, ' / ');
  if (/^[\s]*[=+\-@\t\r]/.test(s)) s = "'" + s;
  return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}
const plainOps = (ops, side) => ops.filter((o) => o.t === 'eq' || o.t === side).map((o) => o.text).join('');

/** Flat rows: slide_before, slide_after, status, title, kind, before, after. */
function changeRows(result) {
  const rows = [];
  for (const e of result.entries) {
    if (e.status === 'unchanged') continue;
    const base = [e.a || '', e.b || '', e.status + (e.moved && e.status === 'changed' ? ', moved' : ''), e.title];
    if (!e.changes.length) { rows.push([...base, e.status === 'moved' ? 'position' : 'slide', e.status === 'moved' ? e.a : '', e.status === 'moved' ? e.b : '']); continue; }
    for (const c of e.changes) {
      if (c.kind === 'title') rows.push([...base, 'title', plainOps(c.ops, 'del'), plainOps(c.ops, 'ins')]);
      else if (c.kind === 'body' || c.kind === 'notes') {
        for (const l of c.lines) if (l.t !== 'eq') rows.push([...base, c.kind === 'body' ? 'text' : 'notes', plainOps(l.parts, 'del'), plainOps(l.parts, 'ins')]);
      } else if (c.kind === 'table') {
        if (c.note && !c.cells.length) rows.push([...base, 'table ' + c.table, c.note, '']);
        for (const x of c.cells) rows.push([...base, 'table ' + c.table + ' r' + x.row + 'c' + x.col, plainOps(x.ops, 'del'), plainOps(x.ops, 'ins')]);
      } else if (c.kind === 'picture') {
        for (const p of c.pics) rows.push([...base, 'picture ' + p.t, p.t === 'added' ? '' : (p.from || p.part), p.t === 'removed' ? '' : (p.to || p.part)]);
      } else if (c.kind === 'layout') rows.push([...base, 'layout', c.from, c.to]);
    }
  }
  return rows;
}

function toCsv(result) {
  const head = ['slide_before', 'slide_after', 'status', 'title', 'kind', 'before', 'after'];
  return [head, ...changeRows(result)].map((r) => r.map(csvCell).join(',')).join('\r\n') + '\r\n';
}

const mdEsc = (s) => String(s).replace(/\\/g, '\\\\').replace(/([*_`[\]#<>|])/g, '\\$1').replace(/\r?\n/g, ' ');
function toMarkdown(result, nameA, nameB) {
  const s = result.summary;
  const out = ['# Deck comparison', '', mdEsc(nameA || 'before') + ' (' + s.slidesBefore + ' slides) compared with ' + mdEsc(nameB || 'after') + ' (' + s.slidesAfter + ' slides): ' + summaryLine(s) + '.', ''];
  if (result.noChanges) return out.concat('No changes.', '').join('\n');
  out.push('| Slide before | Slide after | Status | Title | Change | Before | After |', '| --- | --- | --- | --- | --- | --- | --- |');
  for (const r of changeRows(result)) out.push('| ' + r.map(mdEsc).join(' | ') + ' |');
  return out.concat('').join('\n');
}

module.exports = { readDeckForCompare, compareDecks, reportHtml, toCsv, toMarkdown, changeRows, csvCell, wordDiff, lineDiff, summaryLine, mediaIds, CompareError, MAX_SLIDES };
