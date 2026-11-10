'use strict';
// Zovo Pro "Compress Deck" (pure part, no vscode): which pictures of a .pptx can shrink, to what pixel size, and
// the rewrite of the package (rels, [Content_Types].xml, zip). The picture codec is passed in: the extension uses
// the viewer's webview (Chromium decoders and encoders), the tests use a fake one. The original bytes are never
// changed; the caller writes the result to a new file.
const crypto = require('crypto');
const { unzipSync, zipSync, strFromU8, strToU8 } = require('fflate');
const { isZip, resolveTarget, relsPathFor, PackageError } = require('./ooxml/zip');
const { parseXml, local, elements } = require('./ooxml/xml');

const EMU_PER_INCH = 914400;
const PRESETS = {
  screen: { id: 'screen', ppi: 150, label: 'Screen (150 ppi)', detail: 'For projectors, screens and video calls. A good default.' },
  email: { id: 'email', ppi: 96, label: 'Email (96 ppi)', detail: 'The smallest file, for sending by email or chat.' },
  print: { id: 'print', ppi: 220, label: 'Print (220 ppi)', detail: 'Keeps more detail for printing.' },
};
const JPEG_QUALITY = 0.82;
const RESIZE_BELOW = 0.85; // resize only when the picture is at least this much larger than needed
const MIN_BYTES = 20 * 1024; // smaller pictures are left as they are
const JPEG_RECODE_BPP = 0.35; // bytes per pixel above which a JPEG at the right size is saved again
const PNG_PHOTO_BPP = 1.0; // an opaque PNG above this is probably a photo; it may become a JPEG
const PNG_TO_JPEG_RATIO = 0.6; // the JPEG must be this much smaller than the PNG to replace it
const KEEP_RATIO = 0.97; // a new picture is kept only if it is at least 3 % smaller
const MAX_DECK_BYTES = 1024 * 1024 * 1024;
const MAX_UNPACKED_BYTES = 1536 * 1024 * 1024;
const OOXML_EXT = /\.(pptx|pptm|ppsx|ppsm|potx|potm)$/i;
const STORED_EXT = /\.(jpe?g|png|gif|mp4|m4v|mov|wmv|avi|mp3|m4a|wav|wma|aac|wdp|jxr|webp|zip|docx|xlsx|pptx)$/i;
const XML_EXT = /\.(xml|rels|vml)$/i;
const VIDEO_EXT = /\.(mp4|m4v|mov|wmv|avi|mpg|mpeg|webm|mkv)$/i;
const AUDIO_EXT = /\.(mp3|m4a|wav|wma|aac|aiff?|mid|midi|ogg)$/i;
const REL_SLIDE = /\/slide$/;
const REL_OFFICE_DOC = /\/officeDocument$/;

class DeckError extends Error {}

// ---- small helpers ----

function mb(n) {
  if (n >= 1024 * 1024) return (n / (1024 * 1024)).toFixed(1) + ' MB';
  if (n >= 1024) return Math.round(n / 1024) + ' KB';
  return n + ' bytes';
}

function sha(b) { return crypto.createHash('sha256').update(b).digest('hex'); }

function xmlEsc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }

function attrsOf(tag) {
  const out = {};
  const re = /([^\s=/<>]+)\s*=\s*("([^"]*)"|'([^']*)')/g;
  let m;
  while ((m = re.exec(tag))) out[m[1]] = (m[3] !== undefined ? m[3] : m[4]).replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>');
  return out;
}

function decodeTarget(t) { try { return decodeURIComponent(t); } catch { return t; } }

/** Source part of a .rels part: "ppt/slides/_rels/slide1.xml.rels" -> "ppt/slides/slide1.xml"; "_rels/.rels" -> "". */
function sourceOfRels(relsPart) {
  const m = /^(.*?)_rels\/([^/]*)\.rels$/.exec(relsPart);
  return m ? m[1] + m[2] : null;
}

/** Relative Target from the folder of `from` to the part `to` ("../media/image1.png"). */
function relativeTarget(from, to) {
  const a = from.split('/').slice(0, -1);
  const b = to.split('/');
  let i = 0;
  while (i < a.length && i < b.length - 1 && a[i] === b[i]) i++;
  return [...new Array(a.length - i).fill('..'), ...b.slice(i)].map((s) => (s === '..' ? s : encodeURIComponent(s).replace(/%5B/g, '[').replace(/%5D/g, ']'))).join('/');
}

const extOf = (name) => (/\.([^./]+)$/.exec(name) || [, ''])[1].toLowerCase();

// ---- picture headers (no decoding) ----

/** { kind, width, height, alpha, animated, orientation, components } from the first bytes of a picture. */
function pictureInfo(b, name) {
  const ext = extOf(name || '');
  if (b.length > 24 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) {
    const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
    const info = { kind: 'png', width: dv.getUint32(16), height: dv.getUint32(20), alpha: b[25] === 4 || b[25] === 6, animated: false };
    // tRNS (transparent colour) and acTL (animated PNG) come before the first IDAT.
    for (let off = 8; off + 8 <= b.length;) {
      const len = dv.getUint32(off);
      const type = String.fromCharCode(b[off + 4], b[off + 5], b[off + 6], b[off + 7]);
      if (type === 'tRNS') info.alpha = true;
      if (type === 'acTL') info.animated = true;
      if (type === 'IDAT' || type === 'IEND') break;
      off += 12 + len;
    }
    return info;
  }
  if (b.length > 4 && b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) {
    const info = { kind: 'jpeg', width: 0, height: 0, alpha: false, orientation: 1, components: 3 };
    let off = 2;
    while (off + 4 <= b.length) {
      if (b[off] !== 0xff) { off++; continue; }
      const marker = b[off + 1];
      if (marker === 0xff) { off++; continue; }
      if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) { off += 2; continue; }
      const len = (b[off + 2] << 8) | b[off + 3];
      if (len < 2) break;
      if (marker === 0xe1 && off + 10 < b.length && b[off + 4] === 0x45 && b[off + 5] === 0x78 && b[off + 6] === 0x69 && b[off + 7] === 0x66) {
        const o = exifOrientation(b, off + 10, Math.min(b.length, off + 2 + len));
        if (o) info.orientation = o;
      }
      if ((marker >= 0xc0 && marker <= 0xcf) && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
        info.height = (b[off + 5] << 8) | b[off + 6];
        info.width = (b[off + 7] << 8) | b[off + 8];
        info.components = b[off + 9];
        info.progressive = marker === 0xc2;
        break;
      }
      if (marker === 0xda) break;
      off += 2 + len;
    }
    return info.width && info.height ? info : { kind: 'broken', note: 'JPEG without a size' };
  }
  if (b.length > 6 && b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return { kind: 'gif' };
  if (b.length > 44 && b[0] === 0x01 && b[1] === 0 && b[2] === 0 && b[3] === 0 && b[40] === 0x20 && b[41] === 0x45 && b[42] === 0x4d && b[43] === 0x46) return { kind: 'emf' };
  if (b.length > 4 && ((b[0] === 0xd7 && b[1] === 0xcd && b[2] === 0xc6 && b[3] === 0x9a) || ext === 'wmf')) return { kind: 'wmf' };
  if (ext === 'emf') return { kind: 'emf' };
  if (ext === 'svg') return { kind: 'svg' };
  if (ext === 'wdp' || ext === 'jxr') return { kind: 'hdphoto' };
  if (ext === 'tif' || ext === 'tiff') return { kind: 'tiff' };
  if (ext === 'bmp') return { kind: 'bmp' };
  if (VIDEO_EXT.test(name || '')) return { kind: 'video' };
  if (AUDIO_EXT.test(name || '')) return { kind: 'audio' };
  return { kind: ext || 'other' };
}

function exifOrientation(b, tiff, end) {
  if (tiff + 8 > end) return 0;
  const le = b[tiff] === 0x49;
  const u16 = (o) => (le ? b[o] | (b[o + 1] << 8) : (b[o] << 8) | b[o + 1]);
  const u32 = (o) => (le ? (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16)) + b[o + 3] * 0x1000000 : b[o] * 0x1000000 + ((b[o + 1] << 16) | (b[o + 2] << 8) | b[o + 3]));
  const ifd = tiff + u32(tiff + 4);
  if (ifd + 2 > end) return 0;
  const n = u16(ifd);
  for (let i = 0; i < n; i++) {
    const e = ifd + 2 + i * 12;
    if (e + 12 > end) return 0;
    if (u16(e) === 0x0112) return u16(e + 8);
  }
  return 0;
}

const KIND_LABEL = { gif: 'GIF', emf: 'EMF drawing', wmf: 'WMF drawing', svg: 'SVG drawing', hdphoto: 'HD Photo (picture effects)', tiff: 'TIFF', bmp: 'BMP', video: 'video', audio: 'audio', broken: 'unreadable picture' };

// ---- package reading ----

/** Unzips a deck. Throws DeckError with a plain message for anything that is not a usable .pptx. */
function openPackage(bytes) {
  if (!bytes || !bytes.length) throw new DeckError('The file is empty.');
  if (bytes.length > MAX_DECK_BYTES) throw new DeckError('The file is larger than 1 GB.');
  if (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) throw new DeckError('This is an old PowerPoint 97-2003 file (.ppt). Save it as .pptx in PowerPoint first, then compress the .pptx.');
  if (!isZip(bytes)) throw new DeckError('This file is not a .pptx deck (it is not a ZIP package).');
  let total = 0;
  let files;
  try {
    files = unzipSync(bytes, {
      filter(f) {
        if (f.name.endsWith('/')) return false;
        total += f.originalSize;
        if (total > MAX_UNPACKED_BYTES) throw new DeckError('The deck unpacks to more than 1.5 GB. It was not changed.');
        return true;
      },
    });
  } catch (e) {
    if (e instanceof DeckError) throw e;
    throw new DeckError('The deck could not be unzipped. It may be damaged or still downloading. (' + ((e && e.message) || e) + ')');
  }
  const order = Object.keys(files);
  const ctName = order.find((n) => n === '[Content_Types].xml');
  if (!ctName) throw new DeckError('This ZIP file has no [Content_Types].xml, so it is not an Office file.');
  const text = (n) => (files[n] ? strFromU8(files[n]) : null);
  const rels = new Map(); // rels part -> [{ id, type, target, external, part }]
  for (const n of order) {
    if (!/\.rels$/i.test(n)) continue;
    const src = sourceOfRels(n);
    if (src === null) continue;
    const list = [];
    const xml = text(n);
    const re = /<Relationship\b[^>]*>/g;
    let m;
    while ((m = re.exec(xml))) {
      const a = attrsOf(m[0]);
      const external = a.TargetMode === 'External';
      const target = a.Target || '';
      list.push({ id: a.Id, type: a.Type || '', target, external, part: external ? null : resolveTarget(src, decodeTarget(target)) });
    }
    rels.set(n, list);
  }
  const root = rels.get('_rels/.rels') || [];
  const doc = root.find((r) => REL_OFFICE_DOC.test(r.type) && !r.external);
  const main = doc ? doc.part : 'ppt/presentation.xml';
  if (!files[main] || !/<p:presentation\b/.test(text(main) || '')) throw new DeckError('This Office file has no PowerPoint presentation part. It is not a deck.');
  return { files, order, rels, main, text };
}

/** Slide parts in show order and the slide size in EMU. */
function slideList(pkg) {
  const pres = pkg.text(pkg.main);
  const presRels = pkg.rels.get(relsPathFor(pkg.main)) || [];
  const byId = new Map(presRels.map((r) => [r.id, r]));
  const slides = [];
  const re = /<p:sldId\b[^>]*>/g;
  let m;
  while ((m = re.exec(pres))) {
    const a = attrsOf(m[0]);
    const r = byId.get(a['r:id']);
    if (r && !r.external && REL_SLIDE.test(r.type)) slides.push(r.part);
  }
  const sz = /<p:sldSz\b[^>]*>/.exec(pres);
  const sa = sz ? attrsOf(sz[0]) : {};
  return { slides, cx: parseInt(sa.cx, 10) || 9144000, cy: parseInt(sa.cy, 10) || 6858000 };
}

function partLabel(part, slideIndex) {
  if (slideIndex.has(part)) return 'slide ' + slideIndex.get(part);
  const m = /\/(slideLayout|slideMaster|notesSlide|notesMaster|handoutMaster|chart|drawing|data)(\d*)\.xml$/.exec(part);
  if (!m) return part;
  return ({ slideLayout: 'layout', slideMaster: 'master', notesSlide: 'notes', notesMaster: 'notes master', handoutMaster: 'handout master', chart: 'chart', drawing: 'SmartArt', data: 'SmartArt' })[m[1]] + ' ' + m[2];
}

// ---- where each picture is shown, and how big ----

const num = (v) => { const n = parseInt(v, 10); return Number.isFinite(n) ? n : null; };

function xfrmExt(node) {
  for (const c of elements(node)) {
    if (local(c.name) !== 'spPr' && local(c.name) !== 'grpSpPr') continue;
    const x = elements(c).find((e) => local(e.name) === 'xfrm');
    const ext = x && elements(x).find((e) => local(e.name) === 'ext');
    if (ext && num(ext.attrs.cx) > 0 && num(ext.attrs.cy) > 0) return { cx: num(ext.attrs.cx), cy: num(ext.attrs.cy), xfrm: x };
    return { none: true };
  }
  return null;
}

function isPlaceholder(node) {
  for (const c of elements(node)) {
    if (!/^nv/.test(local(c.name))) continue;
    for (const d of elements(c)) if (local(d.name) === 'nvPr' && elements(d).some((e) => local(e.name) === 'ph')) return true;
  }
  return false;
}

/** One place a picture is shown: the stack is the element path down to the element with r:embed. */
function measure(stack, slide) {
  const blipFillAt = (() => { for (let i = stack.length - 1; i >= 0; i--) if (local(stack[i].name) === 'blipFill') return i; return -1; })();
  if (blipFillAt < 0) return { unknown: 'not a picture fill' };
  const fill = stack[blipFillAt];
  if (elements(fill).some((e) => local(e.name) === 'tile')) return { unknown: 'tiled fill' };
  let fx = 1, fy = 1;
  const crop = elements(fill).find((e) => local(e.name) === 'srcRect');
  if (crop) {
    const g = (k) => (num(crop.attrs[k]) || 0) / 100000;
    fx = 1 - g('l') - g('r');
    fy = 1 - g('t') - g('b');
  }
  fx = Math.min(10, Math.max(0.01, fx));
  fy = Math.min(10, Math.max(0.01, fy));
  let cx = 0, cy = 0, at = -1, how = 'shape';
  for (let i = blipFillAt - 1; i >= 0; i--) {
    const n = local(stack[i].name);
    if (n === 'bg' || n === 'bgPr') { cx = slide.cx; cy = slide.cy; at = i; how = 'background'; break; }
    if (n === 'tcPr' || n === 'tc') return { unknown: 'table cell fill' };
    const e = xfrmExt(stack[i]);
    if (e && !e.none) { cx = e.cx; cy = e.cy; at = i; break; }
    if (e && e.none) {
      if (isPlaceholder(stack[i])) { cx = slide.cx; cy = slide.cy; at = i; how = 'placeholder'; break; }
      return { unknown: 'no size on the slide' };
    }
  }
  if (at < 0) return { unknown: 'no size on the slide' };
  // Group shapes: the child size is in the group's own units (chExt); scale up by ext / chExt.
  for (let i = at - 1; i >= 0; i--) {
    if (local(stack[i].name) !== 'grpSp') continue;
    const e = xfrmExt(stack[i]);
    const ch = e && e.xfrm && elements(e.xfrm).find((c) => local(c.name) === 'chExt');
    if (e && !e.none && ch && num(ch.attrs.cx) > 0 && num(ch.attrs.cy) > 0) { cx *= e.cx / num(ch.attrs.cx); cy *= e.cy / num(ch.attrs.cy); }
  }
  return { cx, cy, fx, fy, how };
}

/** For one XML part: every r:embed that points at one of `ids` (rId -> media part) with its measured use. */
function usesInPart(xml, ids, slide) {
  const out = [];
  
  const root = parseXml(xml);
  const stack = [];
  const visit = (node) => {
    stack.push(node);
    for (const k of Object.keys(node.attrs)) {
      if (!ids.has(node.attrs[k])) continue;
      const ln = local(k);
      if (ln === 'embed') out.push(Object.assign({ media: ids.get(node.attrs[k]) }, measure(stack, slide)));
      else if (/^(id|pict|link|relid|dm|lo|qs|cs)$/.test(ln)) out.push({ media: ids.get(node.attrs[k]), unknown: 'also used by an object' });
    }
    for (const c of node.children) if (typeof c !== 'string') visit(c);
    stack.pop();
  };
  visit(root);
  return out;
}

// ---- the plan ----

/**
 * Reads the deck and decides what to do. opts.preset is 'screen' | 'email' | 'print' (or opts.ppi).
 * Returns { pkg, slides, pictures: [...], unused: [...], duplicates: [...], jobs: [...], beforeBytes }.
 */
function planDeck(bytes, opts) {
  opts = opts || {};
  const preset = PRESETS[opts.preset] || PRESETS.screen;
  const ppi = opts.ppi || preset.ppi;
  const pkg = openPackage(bytes);
  const slide = slideList(pkg);
  const slideIndex = new Map(slide.slides.map((p, i) => [p, i + 1]));
  const media = pkg.order.filter((n) => /^ppt\/media\//i.test(n));
  const mediaSet = new Set(media);
  // Who points at each media part.
  const refs = new Map(media.map((n) => [n, []]));
  for (const [relsPart, list] of pkg.rels) {
    for (const r of list) if (r.part && refs.has(r.part)) refs.get(r.part).push({ relsPart, rel: r });
  }
  // Duplicates: the same bytes and the same file type; the first one in the zip is kept.
  const byHash = new Map();
  const duplicates = [];
  const alias = new Map(); // removed duplicate -> kept part
  for (const n of media) {
    if (!refs.get(n).length) continue;
    const key = extOf(n) + ':' + sha(pkg.files[n]);
    const first = byHash.get(key);
    if (first) { alias.set(n, first); duplicates.push({ part: n, keep: first, bytes: pkg.files[n].length }); } else byHash.set(key, n);
  }
  const canon = (n) => alias.get(n) || n;
  const unused = media.filter((n) => !refs.get(n).length).map((n) => ({ part: n, bytes: pkg.files[n].length }));
  // Uses: scan every XML part that has relationships to media.
  const uses = new Map(media.map((n) => [n, []]));
  for (const [relsPart, list] of pkg.rels) {
    const src = sourceOfRels(relsPart);
    const ids = new Map(list.filter((r) => r.part && mediaSet.has(r.part)).map((r) => [r.id, r.part]));
    if (!ids.size || !pkg.files[src] || !XML_EXT.test(src)) continue;
    let found;
    try { found = usesInPart(pkg.text(src), ids, slide); } catch { found = [...ids.values()].map((m) => ({ media: m, unknown: 'part could not be read' })); }
    const seen = new Set();
    for (const u of found) { u.part = src; uses.get(canon(u.media)).push(u); seen.add(u.media); }
    // A relationship of a VML drawing or other part we do not measure: the size is unknown.
    if (/\.vml$/i.test(src)) for (const m of ids.values()) if (!seen.has(m)) uses.get(canon(m)).push({ media: m, part: src, unknown: 'old VML drawing' });
  }
  const pictures = [];
  const jobs = [];
  for (const n of media) {
    if (alias.has(n) || !refs.get(n).length) continue;
    const data = pkg.files[n];
    const info = pictureInfo(data, n);
    const list = uses.get(n);
    const where = [...new Set(list.map((u) => partLabel(u.part, slideIndex)))];
    const p = { part: n, kind: info.kind, bytes: data.length, width: info.width || 0, height: info.height || 0, alpha: !!info.alpha, where, action: 'none', note: '' };
    pictures.push(p);
    if (info.kind !== 'jpeg' && info.kind !== 'png') { p.note = 'not changed (' + (KIND_LABEL[info.kind] || info.kind) + ')'; continue; }
    if (info.animated) { p.note = 'not changed (animated PNG)'; continue; }
    if (info.kind === 'jpeg' && info.orientation && info.orientation !== 1) { p.note = 'not changed (turned by its EXIF tag)'; continue; }
    if (info.kind === 'jpeg' && info.components !== 3 && info.components !== 1) { p.note = 'not changed (CMYK JPEG)'; continue; }
    if (!list.length) { p.note = 'not changed (not placed on a slide)'; continue; }
    const unknown = list.find((u) => u.unknown);
    if (unknown) { p.note = 'not changed (' + unknown.unknown + ')'; continue; }
    if (data.length < MIN_BYTES) { p.note = 'already small'; continue; }
    let scale = 0;
    let needW = 0, needH = 0;
    for (const u of list) {
      const w = (u.cx / EMU_PER_INCH) * ppi / u.fx;
      const h = (u.cy / EMU_PER_INCH) * ppi / u.fy;
      needW = Math.max(needW, w); needH = Math.max(needH, h);
      scale = Math.max(scale, w / p.width, h / p.height);
    }
    p.needW = Math.ceil(needW); p.needH = Math.ceil(needH);
    const bpp = data.length / (p.width * p.height);
    let w = p.width, h = p.height;
    if (scale < RESIZE_BELOW) { w = Math.max(1, Math.ceil(p.width * scale)); h = Math.max(1, Math.ceil(p.height * scale)); }
    const resize = w !== p.width || h !== p.height;
    let want;
    if (info.kind === 'jpeg') want = resize || bpp > JPEG_RECODE_BPP ? { jpeg: true } : null;
    else if (p.alpha) want = resize ? { png: true } : null;
    else want = resize ? { png: true, jpeg: data.length > 300 * 1024 } : (bpp > PNG_PHOTO_BPP && data.length > 300 * 1024 ? { jpeg: true } : null);
    if (!want) { p.note = resize ? 'already small' : 'already the right size'; continue; }
    jobs.push({ part: n, mime: info.kind === 'png' ? 'image/png' : 'image/jpeg', width: w, height: h, resize, want, quality: JPEG_QUALITY, picture: p });
  }
  return { pkg, preset, ppi, slides: slide.slides.length, slideParts: slide.slides, pictures, unused, duplicates, alias, jobs, refs, beforeBytes: bytes.length };
}

/** True when the plan has nothing to try: no picture to shrink, no unused or duplicate media. */
function nothingToDo(plan) {
  return !plan.jobs.length && !plan.unused.length && !plan.duplicates.length;
}

// ---- running the codec ----

/**
 * Runs codec(job) for each job in turn. codec returns { jpeg?: Uint8Array, png?: Uint8Array } for the asked size.
 * opts.onProgress(i, total, job), opts.isCancelled(). Returns { results: Map part -> { data, ext }, cancelled }.
 */
async function runJobs(plan, codec, opts) {
  opts = opts || {};
  const results = new Map();
  let i = 0;
  for (const job of plan.jobs) {
    if (opts.isCancelled && opts.isCancelled()) return { results, cancelled: true };
    if (opts.onProgress) opts.onProgress(i, plan.jobs.length, job);
    i++;
    const p = job.picture;
    let out;
    try { out = await codec(Object.assign({ data: plan.pkg.files[job.part] }, job)); } catch (e) { p.note = 'not changed (could not be read: ' + String((e && e.message) || e).slice(0, 80) + ')'; continue; }
    if (opts.isCancelled && opts.isCancelled()) return { results, cancelled: true };
    const okJpeg = out && out.jpeg && pictureInfo(out.jpeg).kind === 'jpeg' ? out.jpeg : null;
    const okPng = out && out.png && pictureInfo(out.png).kind === 'png' ? out.png : null;
    let pick = null;
    if (p.kind === 'jpeg') pick = okJpeg && { data: okJpeg, ext: null };
    else {
      if (okPng) pick = { data: okPng, ext: null };
      if (okJpeg && !p.alpha && okJpeg.length < PNG_TO_JPEG_RATIO * Math.min(p.bytes, okPng ? okPng.length : Infinity)) pick = { data: okJpeg, ext: 'jpeg' };
    }
    if (!pick) { p.note = 'not changed (the picture could not be saved again)'; continue; }
    if (pick.data.length >= p.bytes * KEEP_RATIO) { p.note = 'not changed (saving it again did not make it smaller)'; continue; }
    results.set(job.part, pick);
    p.action = job.resize ? 'resized' : 'saved again';
    p.newBytes = pick.data.length;
    p.newWidth = job.width; p.newHeight = job.height;
    if (pick.ext) { p.newKind = 'jpeg'; p.note = 'PNG photo saved as JPEG'; }
  }
  if (opts.onProgress) opts.onProgress(plan.jobs.length, plan.jobs.length, null);
  return { results, cancelled: false };
}

// ---- writing the new package ----

function freeName(taken, base, ext) {
  let n = base + '.' + ext;
  for (let k = 2; taken.has(n.toLowerCase()); k++) n = base + '-' + k + '.' + ext;
  return n;
}

/**
 * Builds the new .pptx bytes from the plan and the codec results. Removes unused and duplicate media, renames
 * PNG photos that became JPEG, rewrites the .rels Targets and [Content_Types].xml, keeps the part order with
 * [Content_Types].xml first. Returns { bytes, renamed: Map, removed: [...] }.
 */
function buildPackage(plan, results) {
  const { pkg } = plan;
  const removed = new Set([...plan.unused.map((u) => u.part), ...plan.duplicates.map((d) => d.part)]);
  const taken = new Set(pkg.order.map((n) => n.toLowerCase()));
  const renamed = new Map();
  for (const [part, r] of results) {
    if (!r.ext) continue;
    const base = part.replace(/\.[^./]+$/, '');
    const to = freeName(taken, base, r.ext);
    taken.add(to.toLowerCase());
    renamed.set(part, to);
  }
  // New Target for each relationship that points at a renamed part or a removed duplicate.
  const finalOf = (part) => { const k = plan.alias.get(part) || part; return renamed.get(k) || k; };
  const relsOut = new Map();
  for (const [relsPart, list] of pkg.rels) {
    const src = sourceOfRels(relsPart);
    const change = new Map();
    for (const r of list) {
      if (!r.part) continue;
      const to = finalOf(r.part);
      if (to !== r.part) change.set(r.id, r.target.startsWith('/') ? '/' + to : relativeTarget(src, to));
    }
    if (!change.size) continue;
    const xml = pkg.text(relsPart).replace(/<Relationship\b[^>]*>/g, (tag) => {
      const a = attrsOf(tag);
      if (!change.has(a.Id)) return tag;
      return tag.replace(/(\sTarget\s*=\s*)("[^"]*"|'[^']*')/, (m0, pre) => pre + '"' + xmlEsc(change.get(a.Id)) + '"');
    });
    relsOut.set(relsPart, strToU8(xml));
  }
  // [Content_Types].xml: drop Overrides of removed or renamed parts; make sure every new extension has a Default.
  let ct = pkg.text('[Content_Types].xml');
  const gone = new Set([...removed, ...renamed.keys()].map((p) => '/' + p.toLowerCase()));
  ct = ct.replace(/<Override\b[^>]*\/>|<Override\b[^>]*>\s*<\/Override>/g, (tag) => (gone.has(String(attrsOf(tag).PartName || '').toLowerCase()) ? '' : tag));
  const defaults = new Set((ct.match(/<Default\b[^>]*>/g) || []).map((t) => String(attrsOf(t).Extension || '').toLowerCase()));
  if ([...renamed.values()].some((n) => extOf(n) === 'jpeg') && !defaults.has('jpeg')) ct = ct.replace(/(<Types\b[^>]*>)/, '$1<Default Extension="jpeg" ContentType="image/jpeg"/>');
  const entries = {};
  entries['[Content_Types].xml'] = [strToU8(ct), { level: 9 }];
  for (const n of pkg.order) {
    if (n === '[Content_Types].xml' || removed.has(n)) continue;
    const name = renamed.get(n) || n;
    const data = results.has(n) ? results.get(n).data : relsOut.get(n) || pkg.files[n];
    const level = STORED_EXT.test(name) ? 0 : XML_EXT.test(name) ? 9 : 6;
    entries[name] = [data, { level }];
  }
  const bytes = zipSync(entries, { mtime: new Date() });
  return { bytes, renamed, removed: [...removed] };
}

/** Internal relationship targets that are not in the package ("relsPart Id -> part"). */
function missingTargets(pkg) {
  const have = new Set(pkg.order);
  const out = new Set();
  for (const [relsPart, list] of pkg.rels) for (const r of list) if (r.part && !have.has(r.part)) out.add(relsPart + ' ' + r.id + ' -> ' + r.part);
  return out;
}

/**
 * Checks a written package: [Content_Types].xml first, every internal relationship target exists (targets that were
 * already missing in the original, opts.allowMissing, are not counted), every part has a content type, slide count.
 */
function verifyPackage(bytes, opts) {
  const allow = (opts && opts.allowMissing) || new Set();
  const problems = [];
  let pkg;
  try { pkg = openPackage(bytes); } catch (e) { return { ok: false, problems: [String(e.message || e)], slides: 0 }; }
  if (pkg.order[0] !== '[Content_Types].xml') problems.push('[Content_Types].xml is not the first part');
  for (const m of missingTargets(pkg)) if (!allow.has(m)) problems.push('missing target: ' + m);
  const ct = pkg.text('[Content_Types].xml');
  const defaults = new Set((ct.match(/<Default\b[^>]*>/g) || []).map((t) => String(attrsOf(t).Extension || '').toLowerCase()));
  const overrides = new Set((ct.match(/<Override\b[^>]*>/g) || []).map((t) => String(attrsOf(t).PartName || '').toLowerCase()));
  for (const n of pkg.order) {
    if (n === '[Content_Types].xml') continue;
    if (!defaults.has(extOf(n)) && !overrides.has('/' + n.toLowerCase())) problems.push(n + ' has no content type');
  }
  const have = new Set(pkg.order);
  const slides = slideList(pkg).slides;
  for (const s of slides) if (!have.has(s)) problems.push('missing slide part ' + s);
  return { ok: !problems.length, problems, slides: slides.length, parts: pkg.order.length };
}

// ---- report ----

function pct(before, after) { return before > 0 ? Math.round((1 - after / before) * 100) : 0; }

function summary(plan, after) {
  const resized = plan.pictures.filter((p) => p.action === 'resized').length;
  const again = plan.pictures.filter((p) => p.action === 'saved again').length;
  const parts = [mb(plan.beforeBytes) + ' -> ' + mb(after) + ' (' + pct(plan.beforeBytes, after) + ' % smaller)'];
  parts.push(resized + ' picture' + (resized === 1 ? '' : 's') + ' resized');
  if (again) parts.push(again + ' saved again at JPEG quality ' + Math.round(JPEG_QUALITY * 100));
  if (plan.unused.length) parts.push(plan.unused.length + ' unused media file' + (plan.unused.length === 1 ? '' : 's') + ' removed');
  if (plan.duplicates.length) parts.push(plan.duplicates.length + ' duplicate' + (plan.duplicates.length === 1 ? '' : 's') + ' merged');
  return parts.join(', ');
}

const short = (part) => part.replace(/^ppt\/media\//, '');
const dims = (w, h) => (w && h ? w + ' x ' + h : '');

/** ["slide 1", "slide 4", "layout 1"] -> "slides 1, 4; layout 1" (at most 8 slide numbers). */
function usedOn(where) {
  const nums = where.filter((w) => /^slide \d+$/.test(w)).map((w) => w.slice(6));
  const other = where.filter((w) => !/^slide \d+$/.test(w));
  const s = nums.length ? (nums.length === 1 ? 'slide ' : 'slides ') + nums.slice(0, 8).join(', ') + (nums.length > 8 ? ' +' + (nums.length - 8) : '') : '';
  return [s, ...other.slice(0, 3)].filter(Boolean).join('; ') || '-';
}

/** Plain-text report with one row per picture, for the output channel. */
function reportText(plan, after, srcName, outName) {
  const L = [];
  L.push('Compress Deck: ' + srcName + ' -> ' + outName);
  L.push('Pictures sized for ' + plan.preset.label + ', JPEG quality ' + Math.round(JPEG_QUALITY * 100) + '. ' + plan.slides + ' slides.');
  L.push(mb(plan.beforeBytes) + ' -> ' + mb(after) + ' (' + pct(plan.beforeBytes, after) + ' % smaller). The original file is not changed.');
  L.push('');
  const rows = [['Picture', 'Used on', 'Before', 'After', 'Result']];
  for (const p of plan.pictures) {
    const before = [dims(p.width, p.height), mb(p.bytes)].filter(Boolean).join(', ');
    const afterTxt = p.newBytes ? [dims(p.newWidth, p.newHeight), mb(p.newBytes)].filter(Boolean).join(', ') : '';
    rows.push([short(p.part) + (p.newKind ? ' (now .jpeg)' : ''), usedOn(p.where), before, afterTxt, p.action === 'none' ? p.note || 'not changed' : p.action + (p.note ? ', ' + p.note : '')]);
  }
  const w = rows[0].map((_, i) => Math.min(40, Math.max(...rows.map((r) => r[i].length))));
  for (const r of rows) L.push(r.map((c, i) => (i === r.length - 1 ? c : c.padEnd(w[i]))).join('  ').trimEnd());
  if (plan.unused.length) { L.push(''); L.push('Removed, no slide uses them:'); for (const u of plan.unused) L.push('  ' + short(u.part) + ', ' + mb(u.bytes)); }
  if (plan.duplicates.length) { L.push(''); L.push('Merged, the same file was stored twice:'); for (const d of plan.duplicates) L.push('  ' + short(d.part) + ' = ' + short(d.keep) + ', ' + mb(d.bytes) + ' saved'); }
  const notChanged = plan.pictures.filter((p) => /^not changed \((GIF|EMF|WMF|SVG|video|audio|HD Photo|TIFF|BMP)/.test(p.note));
  if (notChanged.length) { L.push(''); L.push('Not changed (this tool does not shrink these types): ' + notChanged.map((p) => short(p.part)).join(', ')); }
  return L.join('\n') + '\n';
}

/** "Q3 review.pptx" -> "Q3 review (compressed).pptx", then "(compressed 2)" and so on while `exists(name)`. */
async function outputName(fileName, exists) {
  const m = /^(.*?)(\.[^.]+)?$/.exec(fileName);
  const base = m[1] || 'deck';
  const ext = m[2] || '.pptx';
  for (let k = 1; k < 1000; k++) {
    const n = base + ' (compressed' + (k === 1 ? '' : ' ' + k) + ')' + ext;
    if (!(await exists(n))) return n;
  }
  throw new DeckError('Too many compressed copies next to this deck.');
}

module.exports = {
  PRESETS, JPEG_QUALITY, EMU_PER_INCH, OOXML_EXT, DeckError,
  openPackage, slideList, pictureInfo, planDeck, nothingToDo, runJobs, buildPackage, verifyPackage, missingTargets,
  summary, reportText, outputName, relativeTarget, sourceOfRels, mb, pct,
};
