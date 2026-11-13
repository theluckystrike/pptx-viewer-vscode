'use strict';
// Zovo Pro "Deck Check": what to fix in a deck before you send it or present it on another computer.
// Pure functions (no vscode): checkDeck(bytes, opts) reads the package and returns the findings; reportHtml, toCsv
// and toMarkdown write the report. It only reads XML and the zip directory, never runs anything from the deck.
// Checks: fonts (embedded, installed here, common in Office), reviewer comments, placeholder text, empty
// placeholders, hidden slides, alt text, slide titles, shapes off the slide, links to local files, linked media,
// large pictures, macros, the author fields, speaker notes in the file.
const { parseDeck } = require('./pptx');
const { readXmlParts, resolveTarget, relsPathFor, isZip } = require('./ooxml/zip');
const { parseXml, elements, local, textOf } = require('./ooxml/xml');
const { mediaIds, csvCell } = require('./compare');

class CheckError extends Error {}

const BIG_PICTURE_BYTES = 2 * 1024 * 1024;
const MAX_ROWS_PER_KIND = 200;
const EDGE_TOLERANCE = 0.01; // a shape may stick out by 1 % of the slide before it counts as "partly outside"

// Fonts that come with Microsoft Office on both Windows and Mac (Office for Mac installs the Windows core and
// ClearType fonts; Aptos is the Office default since 2023 and Office downloads it on both). A deck that uses only
// these and embeds the rest looks the same on another computer with Office.
const COMMON_FONTS = new Set([
  'arial', 'arial black', 'arial narrow', 'arial rounded mt bold', 'aptos', 'aptos display', 'aptos narrow', 'aptos serif', 'aptos mono',
  'book antiqua', 'bookman old style', 'calibri', 'calibri light', 'cambria', 'cambria math', 'candara', 'century', 'century gothic',
  'comic sans ms', 'consolas', 'constantia', 'corbel', 'courier new', 'franklin gothic book', 'franklin gothic medium', 'garamond',
  'georgia', 'gill sans mt', 'impact', 'lucida console', 'lucida sans unicode', 'palatino linotype', 'segoe print', 'segoe script',
  'symbol', 'tahoma', 'times new roman', 'trebuchet ms', 'verdana', 'webdings', 'wingdings', 'wingdings 2', 'wingdings 3',
  'gill sans mt condensed', 'rockwell', 'tw cen mt', 'bookshelf symbol 7', 'ms reference sans serif', 'ms reference specialty',
]);

const PLACEHOLDER_TEXT = [
  [/lorem ipsum/i, 'Lorem ipsum'],
  [/\bTODO\b/, 'TODO'],
  [/\bTBD\b/, 'TBD'],
  [/\bTBC\b/, 'TBC'],
  [/\bFIXME\b/, 'FIXME'],
  [/\bXXX+\b/, 'XXX'],
  [/\[(?:insert|add|your|enter|placeholder|name|company|date)\b[^\]]{0,60}\]/i, '[Insert ...]'],
  [/click to (?:add|edit) (?:text|title|subtitle)/i, 'Click to add text'],
];

const SEVERITY = { fix: 'Fix before you send', check: 'Check', info: 'Good to know' };
const SEV_ORDER = { fix: 0, check: 1, info: 2 };

// ---------- small XML helpers ----------

function walk(node, fn) {
  for (const c of elements(node)) { if (fn(c) !== false) walk(c, fn); }
}

function firstByLocal(node, name) {
  let hit = null;
  walk(node, (c) => { if (hit) return false; if (local(c.name) === name) { hit = c; return false; } return true; });
  return hit;
}

function allByLocal(node, name) {
  const out = [];
  walk(node, (c) => { if (local(c.name) === name) out.push(c); });
  return out;
}

function relsOf(parts, part) {
  const map = new Map();
  const xml = parts.get(relsPathFor(part));
  if (!xml) return map;
  for (const r of allByLocal(parseXml(xml), 'Relationship')) {
    map.set(r.attrs.Id, { id: r.attrs.Id, type: (r.attrs.Type || '').replace(/^.*\//, ''), target: r.attrs.Target || '', external: r.attrs.TargetMode === 'External' });
  }
  return map;
}

const mb = (n) => (n / (1024 * 1024)).toFixed(n >= 10 * 1024 * 1024 ? 0 : 1) + ' MB';
const plural = (n, one, many) => n + ' ' + (n === 1 ? one : (many || one + 's'));
const slideList = (list) => {
  const s = [...new Set(list)].sort((a, b) => a - b);
  if (s.length === 0) return '';
  return (s.length === 1 ? 'slide ' : 'slides ') + (s.length > 12 ? s.slice(0, 12).join(', ') + ' and ' + (s.length - 12) + ' more' : s.join(', '));
};

// ---------- fonts ----------

function themeFonts(themeXml) {
  const t = { mj: {}, mn: {} };
  if (!themeXml) return t;
  const doc = parseXml(themeXml);
  for (const [key, tag] of [['mj', 'majorFont'], ['mn', 'minorFont']]) {
    const f = firstByLocal(doc, tag);
    if (!f) continue;
    for (const c of elements(f)) {
      const n = local(c.name);
      if ((n === 'latin' || n === 'ea' || n === 'cs') && c.attrs.typeface) t[key][n === 'latin' ? 'lt' : n] = c.attrs.typeface;
    }
  }
  return t;
}

// "+mn-lt" -> the theme's minor Latin font. Returns '' for an empty or unknown name.
function resolveFont(face, theme) {
  if (!face) return '';
  const m = /^\+(mj|mn)-(lt|ea|cs)$/.exec(face);
  if (m) return (theme && theme[m[1]] && theme[m[1]][m[2]]) || '';
  return face.startsWith('+') ? '' : face.trim();
}

const CJK = /[぀-ヿ㐀-鿿가-힯豈-﫿]/;
const COMPLEX = /[֐-ࣿऀ-෿฀-๿]/;

/** Fonts set on text in one XML part: Set of names (a:latin, a:ea, a:cs, a:sym and a:buFont typefaces). */
function fontsInXml(xml, theme) {
  const out = new Set();
  for (const m of xml.matchAll(/<a:(latin|ea|cs|sym|buFont)\b[^>]*\btypeface="([^"]*)"/g)) {
    const f = resolveFont(m[2].replace(/&amp;/g, '&'), theme);
    if (f) out.add(f);
  }
  return out;
}

// ---------- the check ----------

/**
 * bytes: the deck. opts: { name, installed: Set of lower-case font family names on this computer, or null when not
 * known (the extension runs on a remote machine), installedNote }. Returns the result object (JSON-safe).
 */
function checkDeck(bytes, opts) {
  const o = opts || {};
  const name = o.name || 'The deck';
  if (!bytes || !bytes.length) throw new CheckError(name + ' is empty (0 bytes).');
  const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  if (!isZip(u8)) {
    const enc = Buffer.from('EncryptedPackage', 'utf16le');
    if (Buffer.from(u8.buffer, u8.byteOffset, Math.min(u8.length, 4 * 1024 * 1024)).includes(enc)) throw new CheckError(name + ' is password protected. Remove the password in PowerPoint, then check it again.');
    throw new CheckError(name + ' is not a .pptx deck (an old .ppt file or a damaged file). Save it as .pptx in PowerPoint first.');
  }
  let deck; let parts;
  try { deck = parseDeck(u8); parts = readXmlParts(u8); } catch (e) { throw new CheckError(name + ' could not be read as a deck: ' + ((e && e.message) || e)); }
  const zipSizes = new Map();
  for (const [k, v] of mediaIds(u8)) zipSizes.set(k, Number(v.split(':')[1]) || 0);

  const findings = [];
  const add = (sev, kind, text, extra) => findings.push(Object.assign({ sev, kind, text }, extra || {}));

  // Main part, slide parts and slide size.
  const ct = parts.get('[Content_Types].xml') || '';
  const mm = /PartName="\/?([^"]+)"[^>]*ContentType="[^"]*presentation[^"]*main\+xml"/i.exec(ct) || /ContentType="[^"]*presentation[^"]*main\+xml"[^>]*PartName="\/?([^"]+)"/i.exec(ct);
  const mainPart = mm ? mm[1] : 'ppt/presentation.xml';
  const presDoc = parseXml(parts.get(mainPart) || '<x/>');
  const prels = relsOf(parts, mainPart);
  const slideParts = [];
  const idList = firstByLocal(presDoc, 'sldIdLst');
  for (const sid of idList ? elements(idList).filter((e) => local(e.name) === 'sldId') : []) {
    const rel = prels.get(sid.attrs['r:id']);
    if (rel && !rel.external) slideParts.push(resolveTarget(mainPart, rel.target));
  }
  const W = deck.width; const H = deck.height;

  // Theme of each master (slides use the theme of their layout's master).
  const themeCache = new Map();
  const themeOfMaster = (masterPart) => {
    if (themeCache.has(masterPart)) return themeCache.get(masterPart);
    let t = { mj: {}, mn: {} }; let themePart = '';
    for (const r of relsOf(parts, masterPart).values()) if (r.type === 'theme' && !r.external) themePart = resolveTarget(masterPart, r.target);
    if (themePart) t = themeFonts(parts.get(themePart));
    t.part = themePart;
    themeCache.set(masterPart, t);
    return t;
  };
  const masterOfLayout = (layoutPart) => {
    for (const r of relsOf(parts, layoutPart).values()) if (r.type === 'slideMaster' && !r.external) return resolveTarget(layoutPart, r.target);
    return '';
  };

  // Fonts: name -> { slides:Set, where:Set }
  const fonts = new Map();
  const useFont = (f, slide, where) => {
    const k = f.toLowerCase();
    if (!fonts.has(k)) fonts.set(k, { name: f, slides: new Set(), where: new Set() });
    const e = fonts.get(k);
    if (slide) e.slides.add(slide);
    if (where) e.where.add(where);
  };

  const usedMasters = new Set();

  // Per-slide checks.
  const noTitle = []; const hidden = []; const withNotes = []; const titles = new Map();
  const altMissing = []; const offSlide = []; const partlyOff = []; const emptyPh = [];
  const placeholderHits = []; const notesPlaceholderHits = [];
  const localLinks = []; const oddLinks = []; const webLinks = new Map(); const linkedMedia = [];
  const commentSlides = []; let commentCount = 0;
  const mediaSlides = new Map(); // media part -> Set of slides

  slideParts.forEach((part, i) => {
    const n = i + 1;
    const s = deck.slides[i] || { title: '', blocks: [], notes: '', hidden: false };
    const xml = parts.get(part);
    if (!xml) return;
    const doc = parseXml(xml);
    const rels = relsOf(parts, part);
    let layoutPart = '';
    for (const r of rels.values()) if (r.type === 'slideLayout' && !r.external) layoutPart = resolveTarget(part, r.target);
    const masterPart = layoutPart ? masterOfLayout(layoutPart) : '';
    if (masterPart) usedMasters.add(masterPart);
    const theme = masterPart ? themeOfMaster(masterPart) : { mj: {}, mn: {} };

    // Fonts set on this slide's text, and in the charts and SmartArt drawings it shows.
    for (const f of fontsInXml(xml, theme)) useFont(f, n);
    for (const r of rels.values()) {
      if (r.external) continue;
      if (r.type === 'chart' || r.type === 'diagramDrawing' || r.type === 'chartEx') {
        const cx = parts.get(resolveTarget(part, r.target));
        if (cx) for (const f of fontsInXml(cx, theme)) useFont(f, n);
      }
    }
    // Text with no font of its own is drawn in the theme fonts.
    const slideText = [s.title, ...s.blocks.flatMap((b) => (b.kind === 'text' ? b.paragraphs.map((p) => p.text) : b.rows.flat()))].join(' ');
    if (slideText.trim()) {
      if (s.title && theme.mj.lt) useFont(theme.mj.lt, n, 'theme heading font');
      if (theme.mn.lt) useFont(theme.mn.lt, n, 'theme body font');
      if (CJK.test(slideText)) { if (theme.mn.ea) useFont(theme.mn.ea, n, 'theme East Asian font'); if (s.title && theme.mj.ea) useFont(theme.mj.ea, n, 'theme East Asian font'); }
      if (COMPLEX.test(slideText) && theme.mn.cs) useFont(theme.mn.cs, n, 'theme complex script font');
    }

    if (!s.title) noTitle.push(n);
    else { const k = s.title.trim().toLowerCase().replace(/\s+/g, ' '); if (!titles.has(k)) titles.set(k, { title: s.title, slides: [] }); titles.get(k).slides.push(n); }
    if (s.hidden) hidden.push(n);
    if (s.notes && s.notes.trim()) withNotes.push(n);

    for (const [re, label] of PLACEHOLDER_TEXT) {
      if (re.test(slideText)) placeholderHits.push({ slide: n, label, sample: (slideText.match(re) || [''])[0] });
      if (s.notes && re.test(s.notes)) notesPlaceholderHits.push({ slide: n, label });
    }

    const tree = firstByLocal(doc, 'spTree');
    if (tree) {
      // Shapes at the top of the slide's shape tree: position and size against the slide.
      for (const shp of elements(tree)) {
        const kind = local(shp.name);
        if (!['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp'].includes(kind)) continue;
        const xfrm = firstByLocal(shp, 'xfrm');
        const off = xfrm && elements(xfrm).find((c) => local(c.name) === 'off');
        const ext = xfrm && elements(xfrm).find((c) => local(c.name) === 'ext');
        if (!off || !ext) continue;
        const x = Number(off.attrs.x) || 0; const y = Number(off.attrs.y) || 0;
        const cx = Number(ext.attrs.cx) || 0; const cy = Number(ext.attrs.cy) || 0;
        const cNvPr = firstByLocal(shp, 'cNvPr');
        const label = (cNvPr && cNvPr.attrs.name) || kind;
        if (x >= W || y >= H || x + cx <= 0 || y + cy <= 0) offSlide.push({ slide: n, shape: label });
        else if (x < -W * EDGE_TOLERANCE || y < -H * EDGE_TOLERANCE || x + cx > W * (1 + EDGE_TOLERANCE) || y + cy > H * (1 + EDGE_TOLERANCE)) partlyOff.push({ slide: n, shape: label });
      }
      // Pictures without alt text (not marked decorative).
      walk(tree, (c) => {
        if (local(c.name) !== 'pic') return true;
        const nv = firstByLocal(c, 'cNvPr');
        const decorative = nv && allByLocal(nv, 'decorative').some((d) => d.attrs.val === '1' || d.attrs.val === 'true');
        if (nv && !decorative && !(nv.attrs.descr || '').trim()) altMissing.push({ slide: n, shape: nv.attrs.name || 'Picture' });
        return false;
      });
      // Empty title and text placeholders (in edit mode they show "Click to add ...").
      walk(tree, (c) => {
        if (local(c.name) !== 'sp') return true;
        const ph = firstByLocal(c, 'ph');
        if (!ph) return false;
        const type = ph.attrs.type || 'body';
        if (!['title', 'ctrTitle', 'subTitle', 'body', 'obj'].includes(type)) return false;
        const body = elements(c).find((e) => local(e.name) === 'txBody');
        if (!body || !textOf(body).trim()) emptyPh.push({ slide: n, type });
        return false;
      });
    }

    for (const r of rels.values()) {
      if (r.type === 'hyperlink' && r.external) {
        const t = r.target.trim();
        if (/^(https?|mailto|tel|ftp):/i.test(t)) { if (!webLinks.has(t)) webLinks.set(t, new Set()); webLinks.get(t).add(n); } else if (/^(file:|[a-z]:[\\/]|\\\\|\/)/i.test(t) || !/^[a-z][a-z0-9+.-]*:/i.test(t)) localLinks.push({ slide: n, target: t }); else oddLinks.push({ slide: n, target: t });
      } else if (r.external && /^(image|video|audio|media|oleObject|package)$/.test(r.type)) {
        linkedMedia.push({ slide: n, type: r.type, target: r.target });
      } else if (!r.external && /^(image|video|audio|media)$/.test(r.type)) {
        const mp = resolveTarget(part, r.target);
        if (!mediaSlides.has(mp)) mediaSlides.set(mp, new Set());
        mediaSlides.get(mp).add(n);
      } else if ((r.type === 'comments' || r.type === 'comment') && !r.external) {
        const cxml = parts.get(resolveTarget(part, r.target));
        const count = cxml ? allByLocal(parseXml(cxml), 'cm').length : 0;
        if (count) { commentCount += count; commentSlides.push(n); }
      }
    }
  });

  // Fonts of the masters' text styles (titles, body, other) apply to all text on their slides.
  for (const mp of usedMasters) {
    const mx = parts.get(mp);
    if (!mx) continue;
    const theme = themeOfMaster(mp);
    const styles = /<p:txStyles>[\s\S]*<\/p:txStyles>/.exec(mx);
    if (styles) for (const f of fontsInXml(styles[0], theme)) useFont(f, 0, 'slide master text styles');
  }

  // Embedded fonts.
  const embedded = new Set();
  const embList = firstByLocal(presDoc, 'embeddedFontLst');
  if (embList) for (const f of allByLocal(embList, 'font')) if (f.attrs.typeface) embedded.add(f.attrs.typeface.toLowerCase());

  const installed = o.installed instanceof Set ? o.installed : null;
  const fontRows = [...fonts.values()].map((f) => {
    const k = f.name.toLowerCase();
    const row = {
      name: f.name,
      slides: [...f.slides].sort((a, b) => a - b),
      where: [...f.where],
      embedded: embedded.has(k),
      installed: installed ? installed.has(k) : null,
      common: COMMON_FONTS.has(k),
    };
    if (row.embedded) row.status = 'embedded';
    else if (row.installed === false) row.status = 'missing here';
    else if (!row.common) row.status = 'not common';
    else row.status = 'ok';
    return row;
  }).sort((a, b) => ({ 'missing here': 0, 'not common': 1, embedded: 2, ok: 3 }[a.status] - { 'missing here': 0, 'not common': 1, embedded: 2, ok: 3 }[b.status]) || a.name.localeCompare(b.name));

  for (const f of fontRows) {
    const on = f.slides.length ? ' (' + slideList(f.slides) + ')' : ' (slide master)';
    if (f.status === 'missing here') add('fix', 'font', 'Font "' + f.name + '" is not installed on this computer and not embedded' + on + '. PowerPoint and this viewer show another font in its place, so line breaks and spacing change. Install the font, embed it (PowerPoint: File > Options > Save > Embed fonts in the file), or use another font.', { slides: f.slides, font: f.name });
    else if (f.status === 'not common') add('check', 'font', 'Font "' + f.name + '" is not embedded and does not come with Office' + on + '. On a computer without it the text is shown in another font. Embed fonts when you save (File > Options > Save) or send a PDF.', { slides: f.slides, font: f.name });
  }
  if (!installed && fontRows.length) add('info', 'font', o.installedNote || 'Installed fonts were not checked (the extension runs on a remote machine), so only embedding and common Office fonts are checked.');

  // Leftovers.
  if (commentCount) add('fix', 'comments', plural(commentCount, 'reviewer comment') + ' left in the deck (' + slideList(commentSlides) + '). Everyone you send the file to can read them. Delete them in PowerPoint (Review > Delete > Delete All Comments in This Presentation).', { slides: commentSlides });
  const phBySlide = new Map();
  for (const h of placeholderHits) { if (!phBySlide.has(h.slide)) phBySlide.set(h.slide, []); phBySlide.get(h.slide).push(h.label); }
  for (const [slide, labels] of phBySlide) add('fix', 'placeholder', 'Placeholder text on slide ' + slide + ': ' + [...new Set(labels)].join(', ') + '.', { slide });
  if (notesPlaceholderHits.length) add('check', 'placeholder', 'Placeholder words in the speaker notes (' + slideList(notesPlaceholderHits.map((h) => h.slide)) + '): ' + [...new Set(notesPlaceholderHits.map((h) => h.label))].join(', ') + '.', { slides: notesPlaceholderHits.map((h) => h.slide) });
  if (hidden.length) add('check', 'hidden', plural(hidden.length, 'hidden slide') + ' (' + slideList(hidden) + '). They are skipped in the show but are in the file you send.', { slides: hidden });
  if (emptyPh.length) add('info', 'empty', plural(emptyPh.length, 'empty placeholder') + ' (' + slideList(emptyPh.map((e) => e.slide)) + '). They are not shown in the show; in PowerPoint they read "Click to add ...".', { slides: emptyPh.map((e) => e.slide) });

  // Accessibility.
  if (altMissing.length) {
    const by = new Map(); for (const a of altMissing) by.set(a.slide, (by.get(a.slide) || 0) + 1);
    add('check', 'alt', plural(altMissing.length, 'picture') + ' without alt text (' + slideList([...by.keys()]) + '). Screen readers cannot describe them. Add alt text in PowerPoint (right-click > View Alt Text), or mark a picture as decorative.', { slides: [...by.keys()] });
  }
  if (noTitle.length) add('check', 'title', plural(noTitle.length, 'slide') + ' without a title (' + slideList(noTitle) + '). Titles are how screen readers and the PowerPoint outline find a slide.', { slides: noTitle });
  for (const t of titles.values()) if (t.slides.length > 1) add('info', 'title', 'Same title on ' + slideList(t.slides) + ': "' + t.title.slice(0, 80) + '".', { slides: t.slides });

  // Layout.
  for (const r of offSlide.slice(0, MAX_ROWS_PER_KIND)) add('check', 'offslide', 'Slide ' + r.slide + ': "' + r.shape + '" is outside the slide, so it is not shown.', { slide: r.slide });
  for (const r of partlyOff.slice(0, MAX_ROWS_PER_KIND)) add('info', 'offslide', 'Slide ' + r.slide + ': "' + r.shape + '" sticks out past the slide edge and is cut off in the show.', { slide: r.slide });

  // Links and media.
  for (const l of localLinks.slice(0, MAX_ROWS_PER_KIND)) add('fix', 'link', 'Slide ' + l.slide + ' links to a file on this computer: ' + l.target + '. The link does not work on another computer.', { slide: l.slide });
  for (const l of oddLinks.slice(0, MAX_ROWS_PER_KIND)) add('check', 'link', 'Slide ' + l.slide + ' has a link of an unusual kind: ' + l.target.slice(0, 120) + '. PowerPoint may block it or ask before it opens. Check that it is meant to be there.', { slide: l.slide });
  for (const l of linkedMedia.slice(0, MAX_ROWS_PER_KIND)) add('fix', 'linked', 'Slide ' + l.slide + ' shows a linked ' + (l.type === 'oleObject' ? 'object' : l.type) + ' that is not inside the deck: ' + l.target + '. It is missing on another computer. Insert it into the deck instead of linking it.', { slide: l.slide });
  if (webLinks.size) add('info', 'link', plural(webLinks.size, 'web link') + ' in the deck. Click each in the list below to check it still opens.', { links: [...webLinks.entries()].slice(0, MAX_ROWS_PER_KIND).map(([url, s]) => ({ url, slides: [...s].sort((a, b) => a - b) })) });

  let mediaBytes = 0; let mediaCount = 0; const big = [];
  for (const [k, size] of zipSizes) {
    if (!/^ppt\/media\//i.test(k)) continue;
    mediaCount += 1; mediaBytes += size;
    if (size >= BIG_PICTURE_BYTES && /\.(png|jpe?g|gif|bmp|tiff?|emf|wmf)$/i.test(k)) big.push({ part: k, size, slides: [...(mediaSlides.get(k) || [])].sort((a, b) => a - b) });
  }
  big.sort((a, b) => b.size - a.size);
  for (const b of big.slice(0, MAX_ROWS_PER_KIND)) add('check', 'picture', 'Large picture ' + b.part.replace(/^ppt\/media\//, '') + ' (' + mb(b.size) + (b.slides.length ? ', ' + slideList(b.slides) : ', not used on a slide') + '). Compress Deck makes a smaller copy.', { slides: b.slides });

  // File.
  const hasVba = [...zipSizes.keys()].some((k) => /vbaProject\.bin$/i.test(k));
  if (hasVba) add('check', 'macros', 'The deck has macros (VBA). Many mail servers block macro files. If you do not need them, save it as .pptx in PowerPoint.');
  const core = parts.get('docProps/core.xml');
  const app = parts.get('docProps/app.xml');
  const props = {};
  if (core) {
    const d = parseXml(core);
    for (const [k, tag] of [['author', 'creator'], ['lastSavedBy', 'lastModifiedBy'], ['title', 'title']]) { const e = firstByLocal(d, tag); const v = e ? textOf(e).trim() : ''; if (v) props[k] = v; }
  }
  if (app) { const d = parseXml(app); for (const [k, tag] of [['company', 'Company'], ['manager', 'Manager']]) { const e = firstByLocal(d, tag); const v = e ? textOf(e).trim() : ''; if (v) props[k] = v; } }
  const who = [props.author && 'author "' + props.author + '"', props.lastSavedBy && props.lastSavedBy !== props.author && 'last saved by "' + props.lastSavedBy + '"', props.company && 'company "' + props.company + '"', props.manager && 'manager "' + props.manager + '"'].filter(Boolean);
  if (who.length) add('info', 'props', 'The file says: ' + who.join(', ') + '. To remove it: PowerPoint, File > Info > Check for Issues > Inspect Document.');
  if (withNotes.length) add('info', 'notes', plural(withNotes.length, 'slide') + ' ' + (withNotes.length === 1 ? 'has' : 'have') + ' speaker notes (' + slideList(withNotes) + '). They go with the file; send a PDF to share the slides only.', { slides: withNotes });

  findings.sort((a, b) => SEV_ORDER[a.sev] - SEV_ORDER[b.sev]);
  const count = (sev) => findings.filter((f) => f.sev === sev).length;
  const passed = [];
  if (!fontRows.some((f) => f.status === 'missing here' || f.status === 'not common')) passed.push(installed ? 'Every font is installed here, embedded, or comes with Office.' : 'Every font is embedded or comes with Office.');
  if (!commentCount) passed.push('No reviewer comments.');
  if (!placeholderHits.length) passed.push('No placeholder text (Lorem ipsum, TODO, TBD, [Insert ...]).');
  if (!altMissing.length) passed.push('Every picture has alt text or is marked decorative.');
  if (!noTitle.length) passed.push('Every slide has a title.');
  if (!offSlide.length) passed.push('No shapes outside the slides.');
  if (!localLinks.length && !linkedMedia.length && !oddLinks.length) passed.push('No links to local files and no linked media.');
  if (!big.length) passed.push('No picture over ' + mb(BIG_PICTURE_BYTES) + '.');
  if (!hidden.length) passed.push('No hidden slides.');

  const ratio = W && H ? W / H : 0;
  const shape = Math.abs(ratio - 16 / 9) < 0.02 ? '16:9' : Math.abs(ratio - 4 / 3) < 0.02 ? '4:3' : Math.abs(ratio - 16 / 10) < 0.02 ? '16:10' : ratio.toFixed(2) + ':1';
  return {
    name,
    slides: deck.slides.length,
    size: { width: W, height: H, shape, inches: (W / 914400).toFixed(2) + ' x ' + (H / 914400).toFixed(2) + ' in' },
    fileBytes: u8.length,
    media: { count: mediaCount, bytes: mediaBytes },
    findings,
    fonts: fontRows,
    passed,
    props,
    summary: { fix: count('fix'), check: count('check'), info: count('info') },
  };
}

// ---------- the report ----------

const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);

function summaryLine(r) {
  const s = r.summary;
  if (!s.fix && !s.check) return 'Nothing to fix. ' + plural(s.info, 'note') + ' below.';
  return [s.fix && plural(s.fix, 'thing') + ' to fix', s.check && plural(s.check, 'thing') + ' to check', s.info && plural(s.info, 'note')].filter(Boolean).join(', ');
}

function slidesOf(f) {
  if (Number.isInteger(f.slide)) return [f.slide];
  return Array.isArray(f.slides) ? f.slides : [];
}

/** opts: { interactive (Open slide buttons, Save buttons, link buttons), nonce, csp }. Everything from the deck is escaped. */
function reportHtml(r, opts) {
  const o = opts || {};
  const btn = (n) => (o.interactive ? '<button class="open" data-slide="' + n + '">' + n + '</button>' : String(n));
  const rows = (sev) => r.findings.filter((f) => f.sev === sev).map((f) => {
    const sl = slidesOf(f);
    const jump = sl.length ? '<span class="slides">' + (sl.length === 1 ? 'Slide ' : 'Slides ') + sl.slice(0, 30).map(btn).join(' ') + (sl.length > 30 ? ' ...' : '') + '</span>' : '';
    const links = f.links ? '<ul class="links">' + f.links.map((l) => '<li>' + (o.interactive ? '<button class="url" data-url="' + esc(l.url) + '">' + esc(l.url) + '</button>' : esc(l.url)) + ' <span class="where">' + esc(slideList(l.slides)) + '</span></li>').join('') + '</ul>' : '';
    return '<li class="' + sev + '"><span class="text">' + esc(f.text) + '</span>' + jump + links + '</li>';
  }).join('');
  const groups = ['fix', 'check', 'info'].map((sev) => {
    const list = rows(sev);
    return list ? '<section><h2 class="' + sev + '">' + SEVERITY[sev] + ' (' + r.summary[sev] + ')</h2><ul class="items">' + list + '</ul></section>' : '';
  }).join('');
  const yes = (v) => (v === null ? 'not checked' : v ? 'yes' : 'no');
  const fontTable = r.fonts.length ? '<section><h2>Fonts (' + r.fonts.length + ')</h2><table><thead><tr><th>Font</th><th>Used on</th><th>Embedded</th><th>Installed here</th><th>Comes with Office</th></tr></thead><tbody>' + r.fonts.map((f) => '<tr class="' + f.status.replace(/\s+/g, '-') + '"><td>' + esc(f.name) + '</td><td>' + esc(f.slides.length ? slideList(f.slides) : f.where.join(', ')) + '</td><td>' + yes(f.embedded) + '</td><td>' + yes(f.installed) + '</td><td>' + yes(f.common) + '</td></tr>').join('') + '</tbody></table></section>' : '';
  const passed = r.passed.length ? '<section><h2 class="ok">Passed</h2><ul class="items">' + r.passed.map((p) => '<li class="ok">' + esc(p) + '</li>').join('') + '</ul></section>' : '';
  const saves = o.interactive ? '<p class="saves"><button data-save="html">Save as HTML</button> <button data-save="md">Save as Markdown</button> <button data-save="csv">Save as CSV</button></p>' : '';
  const head = '<meta charset="utf-8">' + (o.csp ? '<meta http-equiv="Content-Security-Policy" content="' + esc(o.csp) + '">' : '');
  const style = '<style' + (o.nonce ? ' nonce="' + o.nonce + '"' : '') + '>body{font:14px/1.5 system-ui,sans-serif;margin:0;padding:20px 28px;color:#222;background:#fff;max-width:1000px}h1{font-size:20px;margin:0 0 4px}h2{font-size:15px;margin:18px 0 6px;padding-left:8px;border-left:4px solid #888}h2.fix{border-color:#cf222e}h2.check{border-color:#9a6700}h2.info{border-color:#0969da}h2.ok{border-color:#1a7f37}.sum{margin:4px 0 4px;font-size:15px}.meta{color:#666;font-size:12px;margin:0 0 10px}ul.items{margin:0;padding:0;list-style:none}ul.items li{padding:6px 10px;margin:4px 0;border:1px solid #ddd;border-radius:6px;display:flex;flex-wrap:wrap;gap:4px 10px;align-items:baseline}ul.items li .text{flex:1 1 520px}.slides{color:#555;font-size:12px}.slides button,.url{font:inherit;font-size:12px;cursor:pointer;padding:0 6px;margin:0 2px}.url{background:none;border:0;color:#0969da;text-decoration:underline;padding:0}ul.links{flex-basis:100%;margin:2px 0 0 0;padding-left:18px}.where{color:#666;font-size:12px}table{border-collapse:collapse;width:100%;font-size:13px}th,td{border:1px solid #ddd;padding:4px 8px;text-align:left}tr.missing-here td:first-child{color:#cf222e;font-weight:600}tr.not-common td:first-child{color:#9a6700;font-weight:600}.saves button{font:inherit;cursor:pointer;margin:0 6px 0 0}@media (prefers-color-scheme:dark){body{background:#1e1e1e;color:#ddd}ul.items li,th,td{border-color:#444}.meta,.where,.slides{color:#aaa}.url{color:#58a6ff}}</style>';
  const script = o.interactive ? '<script' + (o.nonce ? ' nonce="' + o.nonce + '"' : '') + '>const v=acquireVsCodeApi();document.addEventListener("click",e=>{const b=e.target.closest("button");if(!b)return;if(b.dataset.slide)v.postMessage({type:"openSlide",slide:Number(b.dataset.slide)});else if(b.dataset.save)v.postMessage({type:"save",what:b.dataset.save});else if(b.dataset.url)v.postMessage({type:"openUrl",url:b.dataset.url});});</script>' : '';
  const meta = plural(r.slides, 'slide') + ', ' + r.size.shape + ' (' + r.size.inches + '), file ' + mb(r.fileBytes) + ', media ' + mb(r.media.bytes) + ' in ' + plural(r.media.count, 'file');
  return '<!doctype html><html lang="en"><head>' + head + '<title>Deck Check</title>' + style + '</head><body><h1>Deck Check for ' + esc(r.name) + '</h1><p class="sum">' + esc(summaryLine(r)) + '</p><p class="meta">' + esc(meta) + '</p>' + saves + groups + fontTable + passed + script + '</body></html>';
}

/** Flat rows: severity, kind, slides, text. */
function rows(r) {
  const out = r.findings.map((f) => [SEVERITY[f.sev], f.kind, slidesOf(f).join(' '), f.text + (f.links ? ' ' + f.links.map((l) => l.url).join(' ') : '')]);
  for (const f of r.fonts) out.push(['Font', f.status, f.slides.join(' '), f.name + ': embedded ' + (f.embedded ? 'yes' : 'no') + ', installed here ' + (f.installed === null ? 'not checked' : f.installed ? 'yes' : 'no') + ', comes with Office ' + (f.common ? 'yes' : 'no')]);
  for (const p of r.passed) out.push(['Passed', '', '', p]);
  return out;
}

function toCsv(r) {
  return [['severity', 'kind', 'slides', 'text'], ...rows(r)].map((x) => x.map(csvCell).join(',')).join('\r\n') + '\r\n';
}

const mdEsc = (s) => String(s).replace(/\\/g, '\\\\').replace(/([*_`[\]#<>|])/g, '\\$1').replace(/\r?\n/g, ' ');
function toMarkdown(r) {
  const out = ['# Deck Check for ' + mdEsc(r.name), '', summaryLine(r) + '. ' + plural(r.slides, 'slide') + ', ' + r.size.shape + ', file ' + mb(r.fileBytes) + '.', ''];
  for (const sev of ['fix', 'check', 'info']) {
    const list = r.findings.filter((f) => f.sev === sev);
    if (!list.length) continue;
    out.push('## ' + SEVERITY[sev], '');
    for (const f of list) {
      out.push('- ' + mdEsc(f.text));
      if (f.links) for (const l of f.links) out.push('  - ' + mdEsc(l.url) + ' (' + slideList(l.slides) + ')');
    }
    out.push('');
  }
  if (r.fonts.length) {
    out.push('## Fonts', '', '| Font | Used on | Embedded | Installed here | Comes with Office |', '| --- | --- | --- | --- | --- |');
    const yn = (v) => (v === null ? 'not checked' : v ? 'yes' : 'no');
    for (const f of r.fonts) out.push('| ' + [f.name, f.slides.length ? slideList(f.slides) : f.where.join(', '), yn(f.embedded), yn(f.installed), yn(f.common)].map(mdEsc).join(' | ') + ' |');
    out.push('');
  }
  if (r.passed.length) { out.push('## Passed', ''); for (const p of r.passed) out.push('- ' + mdEsc(p)); out.push(''); }
  return out.join('\n');
}

module.exports = { checkDeck, reportHtml, toCsv, toMarkdown, summaryLine, CheckError, COMMON_FONTS, PLACEHOLDER_TEXT, resolveFont, themeFonts, fontsInXml, BIG_PICTURE_BYTES };
