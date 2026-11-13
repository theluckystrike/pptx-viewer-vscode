'use strict';
// The font families installed on this computer, for Deck Check. Reads only the "name" table of each font file in
// the system and user font folders (and the fonts that Microsoft Office for Mac keeps inside PowerPoint.app).
// No program is run and nothing is sent anywhere. Result: a Set of lower-case family names.
const fs = require('fs');
const os = require('os');
const path = require('path');

const MAX_FILES = 8000;
const MAX_DEPTH = 5;
const MAX_NAME_TABLE = 1024 * 1024;
const FONT_EXT = /\.(ttf|otf|ttc|otc)$/i;

function fontDirs(platform, env, home) {
  const p = platform || process.platform;
  const e = env || process.env;
  const h = home || os.homedir();
  if (p === 'darwin') {
    return ['/System/Library/Fonts', '/Library/Fonts', path.join(h, 'Library/Fonts'), '/System/Library/AssetsV2/com_apple_MobileAsset_Font7', '/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts'];
  }
  if (p === 'win32') {
    const win = e.WINDIR || e.SystemRoot || 'C:\\Windows';
    const dirs = [path.join(win, 'Fonts')];
    if (e.LOCALAPPDATA) dirs.push(path.join(e.LOCALAPPDATA, 'Microsoft', 'Windows', 'Fonts'));
    return dirs;
  }
  return ['/usr/share/fonts', '/usr/local/share/fonts', path.join(h, '.fonts'), path.join(h, '.local/share/fonts')];
}

function readAt(fd, pos, len) {
  const b = Buffer.alloc(len);
  const n = fs.readSync(fd, b, 0, len, pos);
  return n === len ? b : b.subarray(0, n);
}

// UTF-16BE (Windows and Unicode platforms) or Mac Roman (ASCII part is enough for family names).
function decodeName(buf, platformId) {
  if (platformId === 3 || platformId === 0) {
    let s = '';
    for (let i = 0; i + 1 < buf.length; i += 2) s += String.fromCharCode(buf.readUInt16BE(i));
    return s;
  }
  return buf.toString('latin1');
}

/** Family names (IDs 1 and 16, plus the full name 4) from the name table of one font at offset `base`. */
function namesAt(fd, base, out) {
  const head = readAt(fd, base, 12);
  if (head.length < 12) return;
  const numTables = head.readUInt16BE(4);
  if (numTables > 512) return;
  const dir = readAt(fd, base + 12, numTables * 16);
  for (let i = 0; i + 16 <= dir.length; i += 16) {
    if (dir.toString('latin1', i, i + 4) !== 'name') continue;
    const off = dir.readUInt32BE(i + 8);
    const len = Math.min(dir.readUInt32BE(i + 12), MAX_NAME_TABLE);
    const t = readAt(fd, off, len);
    if (t.length < 6) return;
    const count = t.readUInt16BE(2);
    const strings = t.readUInt16BE(4);
    for (let r = 0; r < count && 6 + r * 12 + 12 <= t.length; r++) {
      const p = 6 + r * 12;
      const platformId = t.readUInt16BE(p);
      const nameId = t.readUInt16BE(p + 6);
      if (nameId !== 1 && nameId !== 4 && nameId !== 16) continue;
      const l = t.readUInt16BE(p + 8);
      const o = t.readUInt16BE(p + 10);
      if (strings + o + l > t.length) continue;
      const s = decodeName(t.subarray(strings + o, strings + o + l), platformId).replace(/\0/g, '').trim();
      if (s) out.add(s.toLowerCase());
    }
    return;
  }
}

function namesOfFile(file, out) {
  let fd;
  try {
    fd = fs.openSync(file, 'r');
    const tag = readAt(fd, 0, 12);
    if (tag.length < 12) return;
    if (tag.toString('latin1', 0, 4) === 'ttcf') {
      const n = Math.min(tag.readUInt32BE(8), 256);
      const offs = readAt(fd, 12, n * 4);
      for (let i = 0; i + 4 <= offs.length; i += 4) namesAt(fd, offs.readUInt32BE(i), out);
    } else namesAt(fd, 0, out);
  } catch { /* unreadable font: skipped */ } finally { if (fd !== undefined) try { fs.closeSync(fd); } catch { /* closed */ } }
}

function listFonts(dirs) {
  const files = [];
  const visit = (dir, depth) => {
    if (files.length >= MAX_FILES || depth > MAX_DEPTH) return;
    let list;
    try { list = fs.readdirSync(dir, { withFileTypes: true }); } catch { return; }
    for (const d of list) {
      if (files.length >= MAX_FILES) return;
      const p = path.join(dir, d.name);
      if (d.isDirectory()) visit(p, depth + 1);
      else if (FONT_EXT.test(d.name)) files.push(p);
    }
  };
  for (const d of dirs) visit(d, 0);
  return files;
}

/** { names: Set, files } for the given folders (default: this computer's font folders). Synchronous, about 1 s at most. */
function scanInstalledFonts(dirs) {
  const names = new Set();
  const files = listFonts(dirs || fontDirs());
  for (const f of files) namesOfFile(f, names);
  return { names, files: files.length };
}

let cached = null;
/** Cached for the session. */
function installedFonts() {
  if (!cached) cached = scanInstalledFonts();
  return cached;
}

module.exports = { scanInstalledFonts, installedFonts, fontDirs, namesOfFile, listFonts };
