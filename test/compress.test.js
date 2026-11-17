'use strict';
// DEPTH1: Zovo Pro "Compress Deck" (0.5.2). The pure part (which pictures, what size, the package rewrite) with a
// fake codec on realistic decks built here, then the host flow (tries, cancel, hostile files, names, report).
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const os = require('os');
const path = require('path');
const crypto = require('crypto');
const Module = require('module');
const { unzipSync, strFromU8 } = require('fflate');
const C = require('../src/compress');
const { parseDeck } = require('../src/pptx');
const { parseWebviewMessage } = require('../src/protocol');
const H = require('./helpers/make-deck');
const { png, jpeg, makeDeck, pic, group, tableWithPicture, img, IN } = H;

const FIX = path.join(__dirname, 'fixtures');
const sha = (b) => crypto.createHash('sha256').update(b).digest('hex');

// The fake codec answers like the webview: a JPEG-shaped result about 0.12 bytes per pixel, a real PNG
// (smooth, so small) of the asked size. It records each call.
function fakeCodec(calls, o) {
  o = o || {};
  return async (job) => {
    calls.push({ part: job.part, width: job.width, height: job.height, want: job.want, mime: job.mime, quality: job.quality });
    if (o.fail && o.fail.test(job.part)) throw new Error('decode failed');
    const out = {};
    if (job.want.jpeg) out.jpeg = new Uint8Array(jpeg(job.width, job.height, { bytes: Math.round(job.width * job.height * (o.bpp || 0.12)) }));
    // An opaque PNG photo stays big as PNG (noise); a transparent logo gets small.
    if (job.want.png) out.png = new Uint8Array(o.bigPng || !job.picture.alpha ? png(job.width, job.height, { noise: true, alpha: job.picture.alpha }) : png(Math.min(job.width, 64), Math.min(job.height, 64), { alpha: true }));
    return out;
  };
}

// A realistic deck: 6 slides with photos, a shared photo on 2 slides at different sizes, a cropped photo, a group,
// a picture placeholder, a transparent PNG, an opaque PNG photo, a duplicate part, an unused part, a video with a
// poster, an EMF, a JPEG turned by EXIF, a table cell picture and a layout logo.
function realisticDeck() {
  const media = {
    'image1.jpeg': jpeg(6000, 4000, { bytes: 6 * 1024 * 1024, seed: 1 }),
    'image2.jpeg': jpeg(4000, 3000, { bytes: 3 * 1024 * 1024, seed: 2 }),
    'image3.png': png(1600, 1200, { alpha: true, noise: true }),
    'image4.png': png(1800, 1200, { noise: true, seed: 9 }),
    'image5.jpeg': null, // set below: the same bytes as image1
    'image6.png': png(400, 300, { noise: true, seed: 4 }), // no relationship points to it
    'media1.mp4': Buffer.concat([Buffer.from([0, 0, 0, 0x18]), Buffer.from('ftypmp42'), crypto.randomBytes(200000)]),
    'image7.png': png(160, 90, {}),
    'image8.emf': Buffer.concat([Buffer.from([1, 0, 0, 0]), Buffer.alloc(36), Buffer.from(' EMF'), crypto.randomBytes(60000)]),
    'image9.jpeg': jpeg(5000, 3000, { bytes: 2 * 1024 * 1024, orientation: 6, seed: 5 }),
    'image10.jpeg': jpeg(3000, 2000, { bytes: 1500 * 1024, seed: 6 }),
    'image11.jpeg': jpeg(2400, 1600, { bytes: 1200 * 1024, seed: 7 }),
    'image12.jpeg': jpeg(4000, 3000, { bytes: 2500 * 1024, seed: 8 }),
    'image13.jpeg': jpeg(3000, 3000, { bytes: 1024 * 1024, seed: 10 }),
    'image14.png': png(800, 200, { alpha: true, noise: true, seed: 11 }),
  };
  media['image5.jpeg'] = Buffer.from(media['image1.jpeg']);
  const slides = [
    { title: 'Site photo', shapes: [pic({ rid: 'rId2', w: 6, h: 4 })], rels: [img('rId2', 'image1.jpeg')] },
    { title: 'Shared photo, large', shapes: [pic({ rid: 'rId2', w: 10, h: 7.5 })], rels: [img('rId2', 'image2.jpeg')] },
    { title: 'Shared photo, small, and a logo', shapes: [pic({ rid: 'rId2', w: 2, h: 1.5 }), pic({ rid: 'rId3', w: 2, h: 1.5 })], rels: [img('rId2', 'image2.jpeg'), img('rId3', 'image3.png')] },
    { title: 'PNG photo and a copy', shapes: [pic({ rid: 'rId2', w: 4, h: 2.67 }), pic({ rid: 'rId3', w: 3, h: 2 })], rels: [img('rId2', 'image4.png'), img('rId3', 'image5.jpeg')] },
    { title: 'Video', shapes: [pic({ rid: 'rId4', w: 8, h: 4.5, video: { link: 'rId2', embed: 'rId3' } }), pic({ rid: 'rId5', w: 3, h: 2 })], rels: [{ id: 'rId2', type: 'video', target: '../media/media1.mp4' }, { id: 'rId3', type: 'http://schemas.microsoft.com/office/2007/relationships/media', target: '../media/media1.mp4' }, img('rId4', 'image7.png'), img('rId5', 'image8.emf')] },
    { title: 'Rotated, grouped, placeholder, cropped, table', shapes: [pic({ rid: 'rId2', w: 4, h: 2.4 }), group(2, pic({ rid: 'rId3', w: 2, h: 1.33 })), pic({ rid: 'rId4', placeholder: true }), pic({ rid: 'rId5', w: 4, h: 3, crop: { l: 25000, r: 25000 } }), tableWithPicture('rId6')], rels: [img('rId2', 'image9.jpeg'), img('rId3', 'image10.jpeg'), img('rId4', 'image11.jpeg'), img('rId5', 'image12.jpeg'), img('rId6', 'image13.jpeg'), { id: 'rId7', type: 'hyperlink', target: 'https://example.com/a%20b', external: true }] },
  ];
  return makeDeck({ slides, media, layoutShapes: [pic({ rid: 'rId2', w: 2, h: 0.5 })], layoutRels: [img('rId2', 'image14.png')], mediaOverride: ['image6.png'] });
}

const byPart = (plan) => new Map(plan.pictures.map((p) => [p.part.replace('ppt/media/', ''), p]));
const jobOf = (plan, name) => plan.jobs.find((j) => j.part === 'ppt/media/' + name);

test('compress plan: target sizes follow the largest place each picture is shown (Screen 150 ppi)', () => {
  const bytes = realisticDeck();
  const plan = C.planDeck(bytes, { preset: 'screen' });
  assert.equal(plan.slides, 6);
  // 6 in x 4 in at 150 ppi = 900 x 600.
  assert.deepEqual([jobOf(plan, 'image1.jpeg').width, jobOf(plan, 'image1.jpeg').height], [900, 600]);
  // Shared on slide 2 (10 in) and slide 3 (2 in): the larger use wins, 1500 x 1125.
  assert.deepEqual([jobOf(plan, 'image2.jpeg').width, jobOf(plan, 'image2.jpeg').height], [1500, 1125]);
  assert.deepEqual(byPart(plan).get('image2.jpeg').where, ['slide 2', 'slide 3']);
  // Transparent PNG shown at 2 in: 300 x 225, stays PNG (no JPEG asked).
  assert.deepEqual(jobOf(plan, 'image3.png').want, { png: true });
  assert.equal(jobOf(plan, 'image3.png').width, 300);
  // Opaque PNG photo: asked for both, it may become a JPEG.
  assert.deepEqual(jobOf(plan, 'image4.png').want, { png: true, jpeg: true });
  // Group with scale 2: the 2 in picture is shown 4 in wide = 600 px.
  assert.equal(jobOf(plan, 'image10.jpeg').width, 600);
  // Placeholder without its own size: the slide size (13.33 in = 2000 px) is used.
  assert.equal(jobOf(plan, 'image11.jpeg').width, 2000);
  // Cropped to the middle half: 4 in shows half of the picture, so 1200 px of width are needed.
  assert.deepEqual([jobOf(plan, 'image12.jpeg').width, jobOf(plan, 'image12.jpeg').height], [1200, 900]);
  // Layout logo, 2 in x 0.5 in.
  assert.equal(jobOf(plan, 'image14.png').width, 300);
  assert.deepEqual(byPart(plan).get('image14.png').where, ['layout 1']);
  // Not changed, with the reason.
  const P = byPart(plan);
  assert.match(P.get('image9.jpeg').note, /EXIF/);
  assert.match(P.get('image13.jpeg').note, /table cell/);
  assert.match(P.get('media1.mp4').note, /video/);
  assert.match(P.get('image8.emf').note, /EMF/);
  assert.equal(P.get('image7.png').note, 'already small');
  // Duplicate and unused parts.
  assert.deepEqual(plan.duplicates.map((d) => [d.part, d.keep]), [['ppt/media/image5.jpeg', 'ppt/media/image1.jpeg']]);
  assert.deepEqual(plan.unused.map((u) => u.part), ['ppt/media/image6.png']);
  assert.ok(!jobOf(plan, 'image5.jpeg'));
  assert.equal(C.nothingToDo(plan), false);
});

test('compress plan: Email is smaller than Screen, Print is larger', () => {
  const bytes = realisticDeck();
  const w = (preset) => jobOf(C.planDeck(bytes, { preset }), 'image1.jpeg').width;
  assert.deepEqual([w('email'), w('screen'), w('print')], [576, 900, 1320]);
});

test('compress build: a valid package, rels and content types intact, same slides, original untouched', async () => {
  const bytes = realisticDeck();
  const before = sha(bytes);
  const plan = C.planDeck(bytes, { preset: 'screen' });
  const calls = [];
  const run = await C.runJobs(plan, fakeCodec(calls));
  assert.equal(run.cancelled, false);
  assert.equal(calls.length, plan.jobs.length);
  assert.ok(calls.every((c) => c.quality === 0.82));
  const out = C.buildPackage(plan, run.results);
  assert.equal(sha(bytes), before, 'the input bytes are not changed');
  const check = C.verifyPackage(out.bytes, { allowMissing: C.missingTargets(plan.pkg) });
  assert.deepEqual(check.problems, []);
  assert.equal(check.slides, 6);
  const files = unzipSync(out.bytes);
  const names = Object.keys(files);
  assert.equal(names[0], '[Content_Types].xml');
  assert.ok(!names.includes('ppt/media/image6.png'), 'unused part removed');
  assert.ok(!names.includes('ppt/media/image5.jpeg'), 'duplicate removed');
  assert.ok(!names.includes('ppt/media/image4.png') && names.includes('ppt/media/image4.jpeg'), 'PNG photo renamed to .jpeg');
  assert.ok(names.includes('ppt/media/media1.mp4') && names.includes('ppt/media/image8.emf') && names.includes('ppt/media/image9.jpeg'));
  // The video, EMF and EXIF-turned JPEG are byte for byte the same.
  for (const n of ['media1.mp4', 'image8.emf', 'image9.jpeg', 'image13.jpeg']) assert.equal(sha(files['ppt/media/' + n]), sha(plan.pkg.files['ppt/media/' + n]), n);
  const rels4 = strFromU8(files['ppt/slides/_rels/slide4.xml.rels']);
  assert.match(rels4, /Id="rId2" Type="[^"]+\/image" Target="\.\.\/media\/image4\.jpeg"/);
  assert.match(rels4, /Id="rId3" Type="[^"]+\/image" Target="\.\.\/media\/image1\.jpeg"/);
  const rels6 = strFromU8(files['ppt/slides/_rels/slide6.xml.rels']);
  assert.match(rels6, /Target="https:\/\/example\.com\/a%20b" TargetMode="External"/, 'external links unchanged');
  const ct = strFromU8(files['[Content_Types].xml']);
  assert.doesNotMatch(ct, /image6\.png/, 'Override of the removed part is gone');
  assert.match(ct, /<Default Extension="jpeg" ContentType="image\/jpeg"\/>/);
  // Every picture the plan changed has the asked size in its header.
  for (const p of plan.pictures.filter((x) => x.newBytes)) {
    const name = out.renamed.get(p.part) || p.part;
    const info = C.pictureInfo(files[name], name);
    assert.deepEqual([info.width, info.height], [p.newWidth, p.newHeight].map((v, i) => (info.kind === 'png' && !/image4/.test(name) ? Math.min(v, 64) : v)), name);
  }
  assert.equal(byPart(plan).get('image3.png').action, 'resized');
  assert.equal(C.pictureInfo(files['ppt/media/image3.png']).kind, 'png', 'transparent PNG stays PNG');
  assert.ok(out.bytes.length < bytes.length / 3, out.bytes.length + ' vs ' + bytes.length);
  // The extension's own reader opens the new deck with the same slides and titles.
  const a = parseDeck(bytes);
  const b = parseDeck(out.bytes);
  assert.deepEqual(b.slides.map((s) => s.title), a.slides.map((s) => s.title));
  // Report and summary.
  const sum = C.summary(plan, out.bytes.length);
  assert.match(sum, /^\d+\.\d MB -> \d+\.\d MB \(\d+ % smaller\), 8 pictures resized, 1 unused media file removed, 1 duplicate merged$/);
  const rep = C.reportText(plan, out.bytes.length, 'Site visit.pptx', 'Site visit (compressed).pptx');
  assert.match(rep, /image1\.jpeg\s+slides 1, 4\s+6000 x 4000, 6\.0 MB\s+900 x 600, \d+ KB\s+resized/);
  assert.match(rep, /image4\.png \(now \.jpeg\)/);
  assert.match(rep, /Removed, no slide uses them:\n {2}image6\.png/);
  assert.match(rep, /image5\.jpeg = image1\.jpeg/);
  assert.match(rep, /Not changed \(this tool does not shrink these types\): media1\.mp4, image8\.emf/);
});

test('compress build: a picture is kept as it was when the new one is not smaller or cannot be made', async () => {
  const bytes = realisticDeck();
  const plan = C.planDeck(bytes, {});
  const run = await C.runJobs(plan, fakeCodec([], { bpp: 20, bigPng: true, fail: /image2/ }));
  const P = byPart(plan);
  assert.match(P.get('image1.jpeg').note, /did not make it smaller/);
  assert.match(P.get('image2.jpeg').note, /could not be read: decode failed/);
  assert.ok(!run.results.has('ppt/media/image1.jpeg'));
  const out = C.buildPackage(plan, run.results);
  const files = unzipSync(out.bytes);
  assert.equal(sha(files['ppt/media/image1.jpeg']), sha(plan.pkg.files['ppt/media/image1.jpeg']));
  assert.ok(C.verifyPackage(out.bytes).ok);
});

test('compress: cancel stops before the next picture', async () => {
  const plan = C.planDeck(realisticDeck(), {});
  let n = 0;
  const calls = [];
  const run = await C.runJobs(plan, fakeCodec(calls), { isCancelled: () => n >= 2, onProgress: () => { n++; } });
  assert.equal(run.cancelled, true);
  assert.ok(calls.length <= 2);
});

test('compress: real decks from test/fixtures read and rebuild with the same slides', async () => {
  for (const f of ['quarterly-review.pptx', 'quarterly-review.ppsx', 'template.potx', 'many-slides.pptx', 'smartart.pptx', 'python-pptx-default.pptx']) {
    const bytes = fs.readFileSync(path.join(FIX, f));
    const plan = C.planDeck(bytes, {});
    const out = C.buildPackage(plan, (await C.runJobs(plan, fakeCodec([]))).results);
    const v = C.verifyPackage(out.bytes, { allowMissing: C.missingTargets(plan.pkg) });
    assert.deepEqual(v.problems, [], f);
    assert.equal(v.slides, parseDeck(bytes).slides.length, f);
  }
  // The small logo PNG in the quarterly review is already small: nothing to do there.
  assert.equal(C.nothingToDo(C.planDeck(fs.readFileSync(path.join(FIX, 'quarterly-review.pptx')), {})), true);
});

test('compress: hostile and broken files give a plain message', () => {
  const msg = (b) => { try { C.planDeck(b, {}); return 'no error'; } catch (e) { assert.ok(e instanceof C.DeckError, String(e)); return e.message; } };
  assert.match(msg(Buffer.alloc(0)), /empty/);
  assert.match(msg(Buffer.from('hello, not a deck')), /not a \.pptx deck/);
  assert.match(msg(fs.readFileSync(path.join(FIX, 'legacy-basic.ppt'))), /PowerPoint 97-2003/);
  const good = realisticDeck();
  assert.match(msg(good.subarray(0, Math.floor(good.length / 2))), /could not be unzipped/);
  const { zipSync, strToU8 } = require('fflate');
  assert.match(msg(Buffer.from(zipSync({ 'a.txt': strToU8('x') }))), /no \[Content_Types\]\.xml/);
  assert.match(msg(Buffer.from(zipSync({ '[Content_Types].xml': strToU8('<Types/>'), 'word/document.xml': strToU8('<w:document/>') }))), /no PowerPoint presentation part/);
  // The repo's hostile deck either plans cleanly or gives a DeckError; it never throws anything else.
  const h = msg(fs.readFileSync(path.join(FIX, 'hostile.pptx')));
  assert.equal(typeof h, 'string');
});

test('compress: big deck (about 40 MB, 12 photos) plans and rebuilds in a few seconds', async () => {
  const media = {};
  const slides = [];
  for (let i = 1; i <= 12; i++) {
    media['photo' + i + '.jpeg'] = jpeg(6000, 4000, { bytes: 3.3 * 1024 * 1024, seed: i });
    slides.push({ title: 'Photo ' + i, shapes: [pic({ rid: 'rId2', w: 13.33, h: 7.5 })], rels: [img('rId2', 'photo' + i + '.jpeg')] });
  }
  const bytes = makeDeck({ slides, media });
  assert.ok(bytes.length > 38 * 1024 * 1024 && bytes.length < 50 * 1024 * 1024);
  const t0 = Date.now();
  const plan = C.planDeck(bytes, {});
  assert.equal(plan.jobs.length, 12);
  assert.ok(plan.jobs.every((j) => j.width === 2000 && j.height === 1333));
  const out = C.buildPackage(plan, (await C.runJobs(plan, fakeCodec([]))).results);
  assert.ok(C.verifyPackage(out.bytes).ok);
  assert.ok(out.bytes.length < bytes.length / 5);
  assert.ok(Date.now() - t0 < 15000, 'took ' + (Date.now() - t0) + ' ms');
});

test('compress: helpers (relative targets, names, picture headers)', async () => {
  assert.equal(C.relativeTarget('ppt/slides/slide1.xml', 'ppt/media/image1.jpeg'), '../media/image1.jpeg');
  assert.equal(C.relativeTarget('ppt/presentation.xml', 'ppt/media/a b.png'), 'media/a%20b.png');
  assert.equal(C.sourceOfRels('ppt/slides/_rels/slide1.xml.rels'), 'ppt/slides/slide1.xml');
  assert.equal(C.sourceOfRels('_rels/.rels'), '');
  const taken = new Set(['Q3 (compressed).pptx']);
  assert.equal(await C.outputName('Q3.pptx', async (n) => taken.has(n)), 'Q3 (compressed 2).pptx');
  assert.equal(await C.outputName('deck.pptm', async () => false), 'deck (compressed).pptm');
  assert.deepEqual(C.pictureInfo(png(10, 20, { alpha: true })), { kind: 'png', width: 10, height: 20, alpha: true, animated: false });
  const j = C.pictureInfo(jpeg(640, 480, { orientation: 6 }));
  assert.deepEqual([j.kind, j.width, j.height, j.orientation], ['jpeg', 640, 480, 6]);
  const real = C.pictureInfo(fs.readFileSync(path.join(FIX, 'slide.jpg')));
  assert.deepEqual([real.kind, real.width, real.height], ['jpeg', 64, 64]);
  assert.equal(C.pictureInfo(fs.readFileSync(path.join(FIX, 'slide.png'))).alpha, true);
});

test('protocol: shrunkImage accepts JPEG/PNG bytes or an error, nothing else', () => {
  const j = new Uint8Array(jpeg(4, 4));
  const p = new Uint8Array(png(4, 4));
  assert.deepEqual(Object.keys(parseWebviewMessage({ type: 'shrunkImage', id: 3, jpeg: j, png: p })).sort(), ['id', 'jpeg', 'png', 'type']);
  assert.equal(parseWebviewMessage({ type: 'shrunkImage', id: 3, jpeg: p }).error, 'no picture came back');
  assert.equal(parseWebviewMessage({ type: 'shrunkImage', id: 3, error: 'x'.repeat(900) }).error.length, 300);
  assert.equal(parseWebviewMessage({ type: 'shrunkImage', id: 0 }), null);
});

// ---- host flow with a fake VS Code and a fake webview codec ----

function fakeVscode(o) {
  o = o || {};
  const log = { info: [], warn: [], modal: [], status: [], picks: [], opens: [], written: new Map(), commands: [], channel: [] };
  const answers = { pick: o.pick || [], open: o.open || [], info: [] };
  class Uri {
    constructor(scheme, p) { this.scheme = scheme; this.path = p; this.fsPath = p; }
    static file(p) { return new Uri('file', p); }
    static joinPath(u, ...parts) { return new Uri(u.scheme, path.posix.join(u.path, ...parts)); }
    toString() { return this.scheme + '://' + this.path; }
  }
  const state = new Map();
  const token = { isCancellationRequested: false, onCancellationRequested: () => ({ dispose() {} }) };
  const vscode = {
    Uri,
    ProgressLocation: { Notification: 15 },
    window: {
      showInformationMessage: async (msg, ...rest) => { if (rest[0] && rest[0].modal) log.modal.push(msg); else log.info.push(msg); return answers.info.shift(); },
      showWarningMessage: async (msg) => { log.warn.push(msg); },
      showQuickPick: async (items, b) => { log.picks.push({ items, b }); const want = answers.pick.shift(); return want == null ? undefined : items.find((i) => i.id === want); },
      showOpenDialog: async (b) => { log.opens.push(b); return answers.open.shift(); },
      setStatusBarMessage: (m) => { log.status.push(m); return { dispose() {} }; },
      withProgress: async (_o, fn) => fn({ report(r) { if (o.onReport) o.onReport(r, token); } }, token),
      createOutputChannel: () => ({ clear() { log.channel.length = 0; }, append(t) { log.channel.push(t); }, show() {} }),
    },
    workspace: {
      getConfiguration: () => ({ get: (k, d) => d }),
      fs: {
        stat: async (u) => { if (log.written.has(u.path)) return { size: log.written.get(u.path).length }; const st = fs.statSync(u.path); return { size: st.size }; },
        readFile: async (u) => (log.written.has(u.path) ? log.written.get(u.path) : fs.readFileSync(u.path)),
        writeFile: async (u, b) => { log.written.set(u.path, Buffer.from(b)); },
      },
    },
    commands: { executeCommand: async (...a) => { log.commands.push(a); } },
  };
  const context = { globalState: { get: (k) => state.get(k), update: async (k, v) => { state.set(k, v); } }, subscriptions: [] };
  return { vscode, context, log, answers, Uri, token };
}

function fakeLicense() {
  const calls = { requirePro: [] };
  return { calls, isPro() { return false; }, refresh() { return Promise.resolve(); }, requirePro: async (f, detail) => { calls.requirePro.push({ f, detail }); return false; }, ready: Promise.resolve(), onDidChange: () => ({ dispose() {} }) };
}

let tmp;
test.before(() => {
  tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'pptx-compress-'));
  fs.writeFileSync(path.join(tmp, 'Site visit.pptx'), realisticDeck());
  fs.writeFileSync(path.join(tmp, 'small.pptx'), fs.readFileSync(path.join(FIX, 'quarterly-review.pptx')));
  fs.writeFileSync(path.join(tmp, 'broken.pptx'), realisticDeck().subarray(0, 5000));
  fs.copyFileSync(path.join(FIX, 'legacy-basic.ppt'), path.join(tmp, 'old.ppt'));
});
test.after(() => { fs.rmSync(tmp, { recursive: true, force: true }); });

function setup(o) {
  const f = fakeVscode(o);
  const { createPro } = require('../src/pro');
  const { createCompressTool } = require('../src/compressTool');
  const lic = fakeLicense();
  const pro = createPro({ vscode: f.vscode, context: f.context, license: lic });
  const codec = fakeCodec([]);
  let tool;
  const posted = [];
  const entry = {
    uri: f.Uri.file(path.join(tmp, 'Site visit.pptx')), ready: true,
    panel: { webview: { postMessage: (m) => {
      posted.push(m.type);
      if (m.type === 'shrinkImage') {
        assert.ok(Object.getPrototypeOf(m.data) === Uint8Array.prototype, 'plain bytes for postMessage');
        setImmediate(async () => {
          const r = await codec({ width: m.width, height: m.height, want: { jpeg: m.jpeg, png: m.png }, picture: { alpha: m.mime === 'image/png' && m.png && !m.jpeg }, part: '' });
          tool.onMessage(entry, parseWebviewMessage(Object.assign({ type: 'shrunkImage', id: m.id }, r)));
        });
      }
      return Promise.resolve(true);
    } } },
  };
  const provider = { active: entry, entries: new Set([entry]) };
  tool = createCompressTool({ vscode: f.vscode, provider, pro, viewType: 'pptxViewer.preview' });
  return Object.assign(f, { pro, lic, tool, entry, posted, provider });
}

const out1 = () => path.join(tmp, 'Site visit (compressed).pptx');
// TRIES1: 1 free try per Pro tool; a test that needs a second run resets the counter first.
const resetTries = (t) => t.context.globalState.update('pptxViewer.proTrial', {});

test('Compress Deck: writes "<name> (compressed).pptx", uses one try, says what it saved', async () => {
  const t = setup({ pick: ['screen'] });
  const original = sha(fs.readFileSync(path.join(tmp, 'Site visit.pptx')));
  const r = await t.tool.compressDeck();
  assert.equal(r.target.path, out1());
  assert.equal(t.log.picks[0].items[0].id, 'screen', 'Screen is the first (default) choice');
  assert.equal(t.pro.left('compress'), 0); // TRIES1: 1 free try
  assert.match(t.log.status[0], /you used the free try of compress deck on this computer/);
  assert.match(t.log.info[0], /^Saved Site visit \(compressed\)\.pptx: \d+\.\d MB -> \d+\.\d MB \(\d+ % smaller\), 8 pictures resized, 1 unused media file removed, 1 duplicate merged\.$/);
  assert.match(t.log.channel.join(''), /Compress Deck: Site visit\.pptx -> Site visit \(compressed\)\.pptx/);
  const written = t.log.written.get(out1());
  assert.equal(C.verifyPackage(written).slides, 6);
  assert.equal(sha(fs.readFileSync(path.join(tmp, 'Site visit.pptx'))), original, 'the original is untouched');
  assert.equal(t.log.written.size, 1, 'only the new file is written');
  // A second run does not replace the first copy (TRIES1: the counter reset for a second try).
  await resetTries(t);
  t.answers.pick.push('email');
  const r2 = await t.tool.compressDeck();
  assert.equal(path.basename(r2.target.path), 'Site visit (compressed 2).pptx');
  assert.equal(t.pro.left('compress'), 0);
});

test('Compress Deck: Escape at the size pick, cancel during the run and a closed deck use no try and write nothing', async () => {
  const t = setup({ pick: [undefined] });
  await t.tool.compressDeck();
  assert.equal(t.pro.left('compress'), 1);
  let cancelAt = 0;
  const c = setup({ pick: ['screen'], onReport: (r, token) => { if (++cancelAt === 3) token.isCancellationRequested = true; } });
  await c.tool.compressDeck();
  assert.equal(c.log.written.size, 0);
  assert.match(c.log.info[0], /stopped\. No file was written\./);
  assert.equal(c.pro.left('compress'), 1);
  const d = setup({ pick: ['screen'] });
  d.entry.panel.webview.postMessage = () => { setImmediate(() => d.tool.onPanelClosed(d.entry)); return Promise.resolve(true); };
  await d.tool.compressDeck();
  assert.match(d.log.warn[0], /closed while it was being compressed\. No file was written\./);
  assert.equal(d.log.written.size, 0);
  assert.equal(d.pro.left('compress'), 1);
});

test('Compress Deck: nothing to shrink, not a pptx, broken zip and old .ppt give a message and use no try', async () => {
  const t = setup({ pick: ['screen', 'screen'] });
  await t.tool.compressDeck({ uri: t.Uri.file(path.join(tmp, 'small.pptx')) });
  assert.match(t.log.info[0], /^Nothing to shrink in small\.pptx\. All 1 picture is already small enough for Screen \(150 ppi\)\. No file was written\.$/);
  await t.tool.compressDeck({ uri: t.Uri.file(path.join(tmp, 'broken.pptx')) });
  assert.match(t.log.warn[0], /^Could not compress broken\.pptx\. The deck could not be unzipped/);
  await t.tool.compressDeck({ uri: t.Uri.file(path.join(tmp, 'old.ppt')) });
  assert.match(t.log.warn[1], /old PowerPoint 97-2003 file\. Save it as \.pptx/);
  await t.tool.compressDeck({ uri: t.Uri.file(path.join(tmp, 'notes.txt')) });
  assert.match(t.log.warn[2], /is not a \.pptx deck/);
  assert.equal(t.log.written.size, 0);
  assert.equal(t.pro.left('compress'), 1);
  assert.deepEqual(t.posted, [], 'no picture was sent to the webview');
});

test('Compress Deck: after 1 result (TRIES1: 1 free try) the next use shows the Pro panel and writes nothing', async () => {
  const t = setup({ pick: ['screen', 'screen'] });
  for (let i = 0; i < 1; i++) assert.ok(await t.tool.compressDeck());
  assert.equal(t.pro.left('compress'), 0);
  const n = t.log.written.size;
  assert.equal(await t.tool.compressDeck(), undefined);
  assert.equal(t.lic.calls.requirePro.length, 1);
  assert.equal(t.lic.calls.requirePro[0].f, 'Compress deck');
  assert.equal(t.lic.calls.requirePro[0].detail.triesUsed, 1);
  assert.match(t.lic.calls.requirePro[0].detail.detail, /smaller copy of the deck/);
  assert.equal(t.log.written.size, n);
});

test('Compress Deck: a deck that is not open is opened in the viewer for its pictures; quiet mode returns the result', async () => {
  const t = setup();
  t.provider.entries = new Set();
  t.provider.active = null;
  t.vscode.commands.executeCommand = async (...a) => { t.log.commands.push(a); if (a[0] === 'vscode.openWith') t.provider.entries.add(t.entry); };
  const r = await t.tool.compressDeck({ uri: t.Uri.file(path.join(tmp, 'Site visit.pptx')), preset: 'print', quiet: true });
  assert.equal(t.log.commands[0][0], 'vscode.openWith');
  assert.equal(t.log.commands[0][2], 'pptxViewer.preview');
  assert.equal(t.log.info.length, 0);
  assert.equal(r.slides, 6);
  assert.ok(r.after < r.before);
  assert.ok(r.removed.includes('ppt/media/image6.png'));
  assert.deepEqual(r.renamed, [['ppt/media/image4.png', 'ppt/media/image4.jpeg']]);
});

test('Compress Deck: in the Export (Pro) menu, the palette, the Explorer menu and the Pro panel list', async () => {
  const pkg = require('../package.json');
  const cmd = pkg.contributes.commands.find((c) => c.command === 'pptxViewer.compressDeck');
  assert.deepEqual(cmd, { command: 'pptxViewer.compressDeck', title: 'Compress Deck: Shrink Pictures (Pro)...', category: 'PPTX Viewer Pro' }); // ROLLTOP5 0.5.3: category
  assert.equal(pkg.contributes.menus.commandPalette.find((m) => m.command === 'pptxViewer.compressDeck').when, 'config.pptxViewer.showProFeatures');
  assert.match(pkg.contributes.menus['explorer/context'].find((m) => m.command === 'pptxViewer.zovoPro.compress').when, /pptx\|pptm\|ppsx\|potx.*config\.pptxViewer\.showProFeatures/);
  const { PRO_TOOLS } = require('../src/pro');
  assert.deepEqual(PRO_TOOLS, ['Export all slides as PNG', 'Export the deck as PDF', 'Notes pages and handouts', 'Presenter view', 'Decks to Markdown', 'Compare two decks', 'Compress deck', 'Deck check', 'Read aloud']); // PPTXPRO 0.5.7: Deck check and Read aloud added last; 'Decks to Markdown' now also covers one deck with pictures
  // The Export menu offers it and runs it.
  const f = fakeVscode({ pick: ['compress'] });
  const { createExportTools } = require('../src/exportTools');
  const { createPro } = require('../src/pro');
  const pro = createPro({ vscode: f.vscode, context: f.context, license: fakeLicense() });
  let ran = 0;
  const tools = createExportTools({ vscode: f.vscode, provider: { active: null, entries: new Set() }, pro, readDeck: () => null, compress: async () => { ran++; } });
  await tools.menu();
  assert.deepEqual(f.log.picks[0].items.map((i) => i.id), ['png', 'pdf', 'handouts', 'md', 'mdpics', 'compress', 'zovoProBuyRow']); // ROLLTOP5 0.5.3: buy row last; PPTXPRO 0.5.7: + mdpics; PROVAL2 0.5.10: + handouts
  assert.equal(f.log.picks[0].items[3].description, 'PRO \u00b7 1 free try'); // TRIES1; CONV6: PRO mark
  assert.equal(ran, 1);
});

test('Compress Deck: the command is registered once at activation and nothing is shown', async () => {
  const f = fakeVscode();
  const registered = [];
  const stub = Object.assign({}, f.vscode, {
    commands: { registerCommand: (id) => { if (registered.includes(id)) throw new Error('command ' + id + ' already exists'); registered.push(id); return { dispose() {} }; }, executeCommand: async () => {} },
    window: Object.assign({}, f.vscode.window, { registerCustomEditorProvider: () => ({ dispose() {} }), registerUriHandler: () => ({ dispose() {} }), createStatusBarItem: () => ({ show() {}, hide() {}, dispose() {} }) }),
    workspace: Object.assign({}, f.vscode.workspace, { onDidChangeConfiguration: () => ({ dispose() {} }) }),
    env: { openExternal: async () => true, appName: 'Visual Studio Code', uriScheme: 'vscode', machineId: 'x' },
    extensions: { getExtension: () => ({ packageJSON: { version: '0.5.2' } }) },
    version: '1.142.0',
    Uri: Object.assign(f.Uri, { parse: (s) => ({ toString: () => s }) }),
  });
  const orig = Module._load;
  Module._load = function (req, ...rest) { return req === 'vscode' ? stub : orig.call(this, req, ...rest); };
  try {
    for (const k of Object.keys(require.cache)) if (/[\\/]src[\\/]/.test(k)) delete require.cache[k];
    const ctx = Object.assign(f.context, { workspaceState: { get: () => undefined, update: async () => {} }, secrets: { get: async () => undefined, store: async () => {}, delete: async () => {}, onDidChange: () => ({ dispose() {} }) }, extensionUri: f.Uri.file('/ext'), extension: { packageJSON: { version: '0.5.2' } } });
    const api = require('../src/extension').activate(ctx);
    await api.pro.ready;
    assert.equal(registered.filter((x) => x === 'pptxViewer.compressDeck').length, 1);
    assert.equal(f.log.info.length + f.log.warn.length + f.log.modal.length, 0);
  } finally {
    Module._load = orig;
    for (const k of Object.keys(require.cache)) if (/[\\/]src[\\/]/.test(k)) delete require.cache[k];
  }
});
