'use strict';
// Messages from the webview are untrusted. Accept only known shapes with checked values.

const MAX_SLIDE = 100000;
const VIEWS = new Set(['slide', 'scroll']);
const ZOOM_MIN = 0.1;
const ZOOM_MAX = 4;
const MAX_PNG_BYTES = 64 * 1024 * 1024;
const MAX_IMAGE_BYTES = 256 * 1024 * 1024;
const PNG_SIGNATURE = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];

function isPng(b) {
  return b.length > PNG_SIGNATURE.length && PNG_SIGNATURE.every((x, i) => b[i] === x);
}

/** 'fit', 'width' or a scale from 0.1 to 4 (1 = 100 %). Anything else is null. */
function zoomValue(v) {
  if (v === 'fit' || v === 'width') return v;
  return typeof v === 'number' && Number.isFinite(v) && v >= ZOOM_MIN && v <= ZOOM_MAX ? Math.round(v * 1000) / 1000 : null;
}

function int(v, lo, hi) {
  return Number.isInteger(v) && v >= lo && v <= hi ? v : null;
}

function parseWebviewMessage(raw) {
  if (!raw || typeof raw !== 'object' || typeof raw.type !== 'string') return null;
  switch (raw.type) {
    case 'ready':
    case 'loadAnyway':
    case 'copyDeckMarkdown':
    case 'openInDefaultApp':
      return { type: raw.type };
    case 'present':
      return typeof raw.on === 'boolean' ? { type: 'present', on: raw.on } : null;
    case 'copySlideMarkdown': {
      const slide = int(raw.slide, 1, MAX_SLIDE);
      return slide ? { type: raw.type, slide } : null;
    }
    case 'slideChanged': {
      const slide = int(raw.slide, 1, MAX_SLIDE);
      return slide ? { type: raw.type, slide } : null;
    }
    case 'rendered': {
      const slides = int(raw.slides, 0, MAX_SLIDE);
      const ms = int(raw.ms, 0, 3600000);
      return slides === null ? null : { type: raw.type, slides, ms: ms || 0 };
    }
    case 'viewPrefs': {
      const zoom = zoomValue(raw.zoom);
      if (!VIEWS.has(raw.view) || zoom === null) return null;
      return { type: raw.type, view: raw.view, zoom };
    }
    case 'savePng': {
      const slide = int(raw.slide, 1, MAX_SLIDE);
      const data = raw.data instanceof Uint8Array ? raw.data : raw.data instanceof ArrayBuffer ? new Uint8Array(raw.data) : null;
      return slide && data && isPng(data) && data.length <= MAX_PNG_BYTES ? { type: raw.type, slide, data } : null;
    }
    case 'pngDone': {
      const slide = int(raw.slide, 1, MAX_SLIDE);
      return slide ? { type: raw.type, slide } : null;
    }
    case 'exportMenu':
      return { type: raw.type };
    case 'readAloudState': {
      // Read Aloud (Pro): the webview tells whether a voice started, finished, was stopped or failed.
      const id = int(raw.id, 1, 1e9);
      if (!id || !['started', 'ended', 'stopped', 'failed'].includes(raw.state)) return null;
      const out = { type: raw.type, id, state: raw.state };
      if (typeof raw.message === 'string') out.message = raw.message.slice(0, 300);
      const voices = int(raw.voices, 0, 100000);
      if (voices !== null) out.voices = voices;
      return out;
    }
    case 'exportSlide': {
      // One slide picture for a Zovo Pro export (PNG or JPEG; the host checks which one it asked for).
      const id = int(raw.id, 1, 1e9);
      const slide = int(raw.slide, 1, MAX_SLIDE);
      const data = raw.data instanceof Uint8Array ? raw.data : raw.data instanceof ArrayBuffer ? new Uint8Array(raw.data) : null;
      return id && slide && data && data.length > 8 && data.length <= MAX_PNG_BYTES ? { type: raw.type, id, slide, data } : null;
    }
    case 'exportDone': {
      const id = int(raw.id, 1, 1e9);
      if (!id) return null;
      const failed = Array.isArray(raw.failed) ? raw.failed.filter((n) => int(n, 1, MAX_SLIDE)).slice(0, 1000) : [];
      const out = { type: raw.type, id, failed, cancelled: raw.cancelled === true };
      if (typeof raw.error === 'string') out.error = raw.error.slice(0, 300);
      return out;
    }
    case 'shrunkImage': {
      // One picture made smaller by the webview for Compress Deck (JPEG and/or PNG bytes, or an error).
      const id = int(raw.id, 1, 1e9);
      if (!id) return null;
      const bytes = (v) => (v instanceof Uint8Array ? v : v instanceof ArrayBuffer ? new Uint8Array(v) : null);
      const out = { type: raw.type, id };
      const jpeg = bytes(raw.jpeg);
      const png = bytes(raw.png);
      if (jpeg && jpeg.length > 4 && jpeg.length <= MAX_IMAGE_BYTES && jpeg[0] === 0xff && jpeg[1] === 0xd8) out.jpeg = jpeg;
      if (png && png.length <= MAX_IMAGE_BYTES && isPng(png)) out.png = png;
      if (typeof raw.error === 'string') out.error = raw.error.slice(0, 300);
      else if (!out.jpeg && !out.png) out.error = 'no picture came back';
      return out;
    }
    case 'slidePicture': {
      // PROVAL2: one slide as a JPEG for the Presenter View (Pro), or an error.
      const id = int(raw.id, 1, 1e9);
      const slide = int(raw.slide, 1, MAX_SLIDE);
      if (!id || !slide) return null;
      const data = raw.data instanceof Uint8Array ? raw.data : raw.data instanceof ArrayBuffer ? new Uint8Array(raw.data) : null;
      if (data && data.length > 4 && data.length <= MAX_PNG_BYTES && data[0] === 0xff && data[1] === 0xd8) return { type: raw.type, id, slide, data };
      return { type: raw.type, id, slide, error: typeof raw.error === 'string' ? raw.error.slice(0, 300) : 'no picture came back' };
    }
    case 'notesPictures': {
      // PROVAL2: speaker notes drawn as JPEG pictures for Notes Pages (Pro), one per notes box, or an error.
      const id = int(raw.id, 1, 1e9);
      if (!id) return null;
      const list = Array.isArray(raw.images) ? raw.images.slice(0, 200) : [];
      const images = [];
      for (const v of list) {
        const b = v instanceof Uint8Array ? v : v instanceof ArrayBuffer ? new Uint8Array(v) : null;
        if (!b || b.length < 4 || b.length > MAX_PNG_BYTES || b[0] !== 0xff || b[1] !== 0xd8) return { type: raw.type, id, images: [], error: 'a notes picture is not a JPEG' };
        images.push(b);
      }
      const out = { type: raw.type, id, images };
      if (typeof raw.error === 'string') out.error = raw.error.slice(0, 300);
      return out;
    }
    case 'pngFailed':
      return { type: raw.type, message: typeof raw.message === 'string' ? raw.message.slice(0, 300) : 'Unknown error' };
    case 'error':
      return { type: 'error', message: typeof raw.message === 'string' ? raw.message.slice(0, 500) : 'Unknown error' };
    default:
      return null;
  }
}

function readConfig(get) {
  const mb = Number(get('maxFileSizeMB', 300));
  return {
    maxFileSizeBytes: (Number.isFinite(mb) && mb > 0 ? mb : 300) * 1024 * 1024,
    showNotes: get('showNotes', true) !== false,
    renderSlides: get('renderSlides', true) !== false,
    defaultView: get('defaultView', 'slide') === 'scroll' ? 'scroll' : 'slide',
    defaultZoom: get('defaultZoom', 'fit') === 'width' ? 'width' : 'fit',
    presentFullScreen: get('presentFullScreen', true) !== false,
  };
}

module.exports = { parseWebviewMessage, readConfig, zoomValue, isPng };
