'use strict';
// Test helpers for Compress Deck: real PNG bytes (tiny encoder on fflate), JPEG-shaped bytes with a real header
// (SOF size, optional EXIF orientation) and a .pptx builder with slides, a layout, a master, pictures, groups,
// crops, placeholders, a video and extra media parts.
const { zlibSync, zipSync, strToU8 } = require('fflate');

const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
function crc32(b) { let c = ~0; for (let i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 255] ^ (c >>> 8); return (~c) >>> 0; }
function chunk(type, data) {
  const out = Buffer.alloc(12 + data.length);
  out.writeUInt32BE(data.length, 0);
  out.write(type, 4, 'latin1');
  Buffer.from(data).copy(out, 8);
  out.writeUInt32BE(crc32(out.subarray(4, 8 + data.length)), 8 + data.length);
  return out;
}

/** A real PNG. noise: random pixels (big, like a photo); alpha: left half transparent (RGBA). */
function png(w, h, o) {
  o = o || {};
  const ch = o.alpha ? 4 : 3;
  const row = 1 + w * ch;
  const raw = new Uint8Array(row * h);
  let s = o.seed || 7;
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      for (let c = 0; c < ch; c++) {
        let v;
        if (c === 3) v = x < w / 2 ? 0 : 255;
        else if (o.noise) { s = (Math.imul(s, 1103515245) + 12345) >>> 0; v = (s >>> 16) & 255; }
        else v = (x * 3 + y * 5 + c * 60) & 255;
        raw[y * row + 1 + x * ch + c] = v;
      }
    }
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = o.alpha ? 6 : 2;
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk('IHDR', ihdr), chunk('IDAT', Buffer.from(zlibSync(raw, { level: o.noise ? 1 : 6 }))), chunk('IEND', Buffer.alloc(0))]);
}

/** JPEG-shaped bytes: SOI, optional EXIF orientation, SOF0 with the size, SOS, `bytes` of scan data, EOI. */
function jpeg(w, h, o) {
  o = o || {};
  const parts = [Buffer.from([0xff, 0xd8])];
  if (o.orientation) {
    const tiff = Buffer.from([0x4d, 0x4d, 0, 0x2a, 0, 0, 0, 8, 0, 1, 0x01, 0x12, 0, 3, 0, 0, 0, 1, 0, o.orientation, 0, 0, 0, 0, 0, 0]);
    const body = Buffer.concat([Buffer.from('Exif\0\0', 'latin1'), tiff]);
    const len = body.length + 2;
    parts.push(Buffer.from([0xff, 0xe1, len >> 8, len & 255]), body);
  }
  const comps = o.components || 3;
  const sof = [0xff, 0xc0, 0, 8 + comps * 3, 8, h >> 8, h & 255, w >> 8, w & 255, comps];
  for (let c = 0; c < comps; c++) sof.push(c + 1, 0x11, 0);
  parts.push(Buffer.from(sof));
  parts.push(Buffer.from([0xff, 0xda, 0, 8, 1, 1, 0, 0, 0x3f, 0]));
  const n = Math.max(16, o.bytes || 1000);
  const scan = Buffer.alloc(n);
  let s = o.seed || 3;
  for (let i = 0; i < n; i++) { s = (Math.imul(s, 1103515245) + 12345) >>> 0; scan[i] = (s >>> 16) % 0xfe; }
  parts.push(scan, Buffer.from([0xff, 0xd9]));
  return Buffer.concat(parts);
}

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const IN = 914400;
let shapeId = 10;

/** One picture shape. o: { rid, w, h (inches), crop: {l,r,t,b} (1/1000 %), placeholder, video: { link, embed } } */
function pic(o) {
  const id = shapeId++;
  const crop = o.crop ? `<a:srcRect${['l', 't', 'r', 'b'].map((k) => (o.crop[k] ? ` ${k}="${o.crop[k]}"` : '')).join('')}/>` : '';
  const nvPr = o.placeholder ? '<p:nvPr><p:ph type="pic" idx="1"/></p:nvPr>'
    : o.video ? `<p:nvPr><a:videoFile r:link="${o.video.link}"/><p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"><p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="${o.video.embed}"/></p:ext></p:extLst></p:nvPr>`
      : '<p:nvPr/>';
  const xfrm = o.placeholder ? '' : `<a:xfrm><a:off x="${o.x || 0}" y="${o.y || 0}"/><a:ext cx="${Math.round(o.w * IN)}" cy="${Math.round(o.h * IN)}"/></a:xfrm>`;
  return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Picture ${id}" descr="photo &amp; chart"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>${nvPr}</p:nvPicPr><p:blipFill><a:blip r:embed="${o.rid}"><a:extLst><a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}"><a14:useLocalDpi xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" val="0"/></a:ext></a:extLst></a:blip>${crop}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
}

/** A group with ext / chExt = scale around its children. */
function group(scale, inner) {
  const id = shapeId++;
  const e = Math.round(2 * IN);
  return `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="Group ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${Math.round(e * scale)}" cy="${Math.round(e * scale)}"/><a:chOff x="0" y="0"/><a:chExt cx="${e}" cy="${e}"/></a:xfrm></p:grpSpPr>${inner}</p:grpSp>`;
}

function tableWithPicture(rid) {
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${shapeId++}" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="${4 * IN}" cy="${IN}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblGrid><a:gridCol w="${4 * IN}"/></a:tblGrid><a:tr h="${IN}"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>cell</a:t></a:r></a:p></a:txBody><a:tcPr><a:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></a:tcPr></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
}

function slideXml(title, shapes, bgRid) {
  const bg = bgRid ? `<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="${bgRid}"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>` : '';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sld ${NS}><p:cSld>${bg}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${title}</a:t></a:r></a:p></p:txBody></p:sp>${shapes.join('')}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
}

function relsXml(list) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map((r) => `<Relationship Id="${r.id}" Type="${r.type.startsWith('http') ? r.type : R + '/' + r.type}" Target="${r.target}"${r.external ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`;
}

/**
 * A deck. spec: { slides: [{ title, shapes: [xml], rels: [{ id, type, target }], bg }], media: { name: bytes },
 * layoutShapes, layoutRels, mediaOverride: [names], cx, cy }. Slide rel rId1 is the layout.
 */
function makeDeck(spec) {
  const files = {};
  const exts = new Set(Object.keys(spec.media || {}).map((n) => n.split('.').pop().toLowerCase()));
  const defaults = { rels: 'application/vnd.openxmlformats-package.relationships+xml', xml: 'application/xml', jpeg: 'image/jpeg', jpg: 'image/jpeg', png: 'image/png', mp4: 'video/mp4', emf: 'image/x-emf', gif: 'image/gif' };
  const n = spec.slides.length;
  const ct = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${Object.entries(defaults).filter(([e]) => e === 'rels' || e === 'xml' || exts.has(e)).map(([e, t]) => `<Default Extension="${e}" ContentType="${t}"/>`).join('')}<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>${spec.slides.map((_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('')}${(spec.mediaOverride || []).map((m) => `<Override PartName="/ppt/media/${m}" ContentType="image/png"/>`).join('')}</Types>`;
  files['[Content_Types].xml'] = strToU8(ct);
  files['_rels/.rels'] = strToU8(relsXml([{ id: 'rId1', type: 'officeDocument', target: 'ppt/presentation.xml' }]));
  files['ppt/presentation.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${spec.slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`).join('')}</p:sldIdLst><p:sldSz cx="${spec.cx || 12192000}" cy="${spec.cy || 6858000}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  files['ppt/_rels/presentation.xml.rels'] = strToU8(relsXml([{ id: 'rId1', type: 'slideMaster', target: 'slideMasters/slideMaster1.xml' }, ...spec.slides.map((_, i) => ({ id: 'rId' + (i + 2), type: 'slide', target: 'slides/slide' + (i + 1) + '.xml' }))]));
  files['ppt/slideMasters/slideMaster1.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sldMaster ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`);
  files['ppt/slideMasters/_rels/slideMaster1.xml.rels'] = strToU8(relsXml([{ id: 'rId1', type: 'slideLayout', target: '../slideLayouts/slideLayout1.xml' }]));
  files['ppt/slideLayouts/slideLayout1.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sldLayout ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${(spec.layoutShapes || []).join('')}</p:spTree></p:cSld></p:sldLayout>`);
  files['ppt/slideLayouts/_rels/slideLayout1.xml.rels'] = strToU8(relsXml([{ id: 'rId1', type: 'slideMaster', target: '../slideMasters/slideMaster1.xml' }, ...(spec.layoutRels || [])]));
  spec.slides.forEach((s, i) => {
    files['ppt/slides/slide' + (i + 1) + '.xml'] = strToU8(slideXml(s.title || 'Slide ' + (i + 1), s.shapes || [], s.bg));
    files['ppt/slides/_rels/slide' + (i + 1) + '.xml.rels'] = strToU8(relsXml([{ id: 'rId1', type: 'slideLayout', target: '../slideLayouts/slideLayout1.xml' }, ...(s.rels || [])]));
  });
  for (const [name, bytes] of Object.entries(spec.media || {})) files['ppt/media/' + name] = [new Uint8Array(bytes), { level: 0 }];
  return Buffer.from(zipSync(files, { level: 6 }));
}

const img = (id, name) => ({ id, type: 'image', target: '../media/' + name });

module.exports = { png, jpeg, makeDeck, pic, group, tableWithPicture, img, IN, crc32 };
