'use strict';
// Zovo Pro "Deck to Markdown with Pictures" (uses the free tries of "Decks in a folder to Markdown"). Pure: from the
// deck bytes it makes the Markdown (same text as Copy All as Markdown) with each slide's pictures linked under its
// heading, and the list of picture files to write. A picture used on several slides is written once. Video, audio and
// EMF/WMF pictures (most Markdown viewers cannot show them) are named in a note and not copied.
const { unzipSync } = require('fflate');
const { parseDeck, slideToMarkdown, mdEscapeInline } = require('./pptx');
const { readXmlParts, resolveTarget, relsPathFor } = require('./ooxml/zip');
const { parseXml, elements, local } = require('./ooxml/xml');

const WEB_PICTURE = /\.(png|jpe?g|gif|bmp|svg|webp|tiff?)$/i;
const MAX_MEDIA_BYTES = 512 * 1024 * 1024;

function walk(node, fn) { for (const c of elements(node)) { if (fn(c) !== false) walk(c, fn); } }
function firstByLocal(node, name) { let hit = null; walk(node, (c) => { if (hit) return false; if (local(c.name) === name) { hit = c; return false; } return true; }); return hit; }

function relsOf(parts, part) {
  const map = new Map();
  const xml = parts.get(relsPathFor(part));
  if (!xml) return map;
  walk(parseXml(xml), (r) => { if (local(r.name) === 'Relationship') map.set(r.attrs.Id, { type: (r.attrs.Type || '').replace(/^.*\//, ''), target: r.attrs.Target || '', external: r.attrs.TargetMode === 'External' }); });
  return map;
}

/** Pictures on each slide, in shape order: [[{ part, alt, kind: 'picture'|'video'|'audio' }]] (index = slide - 1). */
function slidePictures(parts, slideParts) {
  return slideParts.map((part) => {
    const xml = parts.get(part);
    if (!xml) return [];
    const rels = relsOf(parts, part);
    const out = [];
    const tree = firstByLocal(parseXml(xml), 'spTree');
    if (!tree) return out;
    walk(tree, (c) => {
      const n = local(c.name);
      if (n === 'Fallback') return false; // AlternateContent: the Choice branch is the newer content
      if (n !== 'pic') return true;
      const nv = firstByLocal(c, 'cNvPr');
      const nvPr = firstByLocal(c, 'nvPr');
      const media = nvPr && (firstByLocal(nvPr, 'videoFile') || firstByLocal(nvPr, 'audioFile') || firstByLocal(nvPr, 'media'));
      const blip = firstByLocal(c, 'blip');
      const rid = blip && (blip.attrs['r:embed'] || '');
      const rel = rid ? rels.get(rid) : null;
      if (media) {
        const mrel = rels.get(media.attrs['r:link'] || media.attrs['r:embed'] || '');
        const kind = /audio/i.test(local(media.name)) ? 'audio' : 'video';
        out.push({ kind, part: mrel && !mrel.external ? resolveTarget(part, mrel.target) : '', alt: (nv && nv.attrs.descr) || '', external: !!(mrel && mrel.external) });
      } else if (rel && !rel.external) {
        out.push({ kind: 'picture', part: resolveTarget(part, rel.target), alt: ((nv && (nv.attrs.descr || nv.attrs.name)) || '').trim() });
      }
      return false;
    });
    return out;
  });
}

const pad = (n, w) => String(n).padStart(w, '0');
// Link text and path for Markdown. The path is in <...> so spaces work (CommonMark).
const altText = (s) => mdEscapeInline(String(s || '').replace(/\s+/g, ' ').trim()).slice(0, 200);
const linkPath = (dir, file) => '<' + (dir ? dir + '/' : '') + file + '>';

/**
 * bytes: the deck. opts: { name (file name for the # heading), imagesDir (folder name written in the links),
 * snapshots (true: a picture of each slide, slide-NN.png, comes first under each heading) }.
 * Returns { markdown, files: [{ file, part }], notes, stats: { slides, pictures, files, skipped } }.
 */
function deckToMarkdownWithPictures(bytes, opts) {
  const o = opts || {};
  const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  const deck = parseDeck(u8);
  const parts = readXmlParts(u8);
  const ct = parts.get('[Content_Types].xml') || '';
  const mm = /PartName="\/?([^"]+)"[^>]*ContentType="[^"]*presentation[^"]*main\+xml"/i.exec(ct) || /ContentType="[^"]*presentation[^"]*main\+xml"[^>]*PartName="\/?([^"]+)"/i.exec(ct);
  const mainPart = mm ? mm[1] : 'ppt/presentation.xml';
  const prels = relsOf(parts, mainPart);
  const ids = firstByLocal(parseXml(parts.get(mainPart) || '<x/>'), 'sldIdLst');
  const slideParts = [];
  for (const sid of ids ? elements(ids).filter((e) => local(e.name) === 'sldId') : []) {
    const rel = prels.get(sid.attrs['r:id']);
    if (rel && !rel.external) slideParts.push(resolveTarget(mainPart, rel.target));
  }
  const pics = slidePictures(parts, slideParts);
  const w = Math.max(2, String(deck.slides.length).length);
  const dir = o.imagesDir || '';
  const byPart = new Map(); // media part -> file name (written once)
  const files = [];
  let pictures = 0; let skipped = 0;
  const chunks = deck.slides.map((s, i) => {
    const md = slideToMarkdown(s);
    const nl = md.indexOf('\n');
    const head = md.slice(0, nl < 0 ? md.length : nl);
    const rest = nl < 0 ? '' : md.slice(nl);
    const add = [];
    if (o.snapshots) add.push('![Slide ' + s.index + '](' + linkPath(dir, 'slide-' + pad(s.index, w) + '.png') + ')');
    let k = 0;
    for (const p of pics[i] || []) {
      if (p.kind !== 'picture') { add.push('*' + (p.kind === 'video' ? 'Video' : 'Audio') + (p.part ? ' ' + mdEscapeInline(p.part.replace(/^.*\//, '')) : '') + (p.external ? ' (linked file)' : '') + ': not copied.*'); skipped += 1; continue; }
      if (!WEB_PICTURE.test(p.part)) { add.push('*Picture ' + mdEscapeInline(p.part.replace(/^.*\//, '')) + ' (' + (p.part.split('.').pop() || '').toUpperCase() + ', which Markdown viewers do not show): not copied.*'); skipped += 1; continue; }
      let file = byPart.get(p.part);
      if (!file) {
        k += 1;
        file = 'slide-' + pad(s.index, w) + '-' + k + '.' + p.part.split('.').pop().toLowerCase().replace('jpeg', 'jpg');
        byPart.set(p.part, file);
        files.push({ file, part: p.part });
      }
      pictures += 1;
      add.push('![' + altText(p.alt || 'Picture') + '](' + linkPath(dir, file) + ')');
    }
    return add.length ? head + '\n\n' + add.join('\n\n') + rest : md;
  });
  const markdown = (o.name ? '# ' + mdEscapeInline(o.name) + '\n\n' : '') + chunks.join('\n');
  return { markdown, files, stats: { slides: deck.slides.length, pictures, files: files.length, skipped }, deck };
}

/** The bytes of the given media parts (only those are unpacked). Map part -> Uint8Array. */
function readMedia(bytes, partNames) {
  const want = new Set(partNames);
  let total = 0;
  const got = unzipSync(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes), {
    filter(f) {
      const n = f.name.replace(/^\/+/, '');
      if (!want.has(n)) return false;
      total += f.originalSize;
      if (total > MAX_MEDIA_BYTES) throw new Error('The pictures in this deck are larger than 512 MB unpacked.');
      return true;
    },
  });
  const out = new Map();
  for (const [k, v] of Object.entries(got)) out.set(k.replace(/^\/+/, ''), v);
  return out;
}

module.exports = { deckToMarkdownWithPictures, readMedia, slidePictures, WEB_PICTURE };
