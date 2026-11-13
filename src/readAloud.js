'use strict';
// Zovo Pro "Read Aloud": what is read for each slide. Pure functions; the webview speaks it with the computer's own
// voices (Web Speech API, media/viewer.js), so nothing is sent anywhere.
const MODES = {
  both: { label: 'Read the slides and the speaker notes', detail: 'Title, text and tables of each slide, then its notes.' },
  slides: { label: 'Read the slides', detail: 'Title, text and tables of each slide. Good for proofreading by ear.' },
  notes: { label: 'Read the speaker notes', detail: 'Only the notes, slide by slide. Good for rehearsing a talk.' },
};
const MAX_SLIDE_CHARS = 20000;
const MAX_ITEMS = 5000;

// A line ends with a stop so the voice pauses between a title and the next line.
const line = (s) => {
  const t = String(s).replace(/\s+/g, ' ').trim();
  if (!t) return '';
  return /[.!?:;。！？…]$/.test(t) ? t : t + '.';
};

/** The spoken text of a slide's title, text and tables (no notes). */
function slideSpeech(slide) {
  const out = [];
  if (slide.title) out.push(line(slide.title));
  for (const b of slide.blocks || []) {
    if (b.kind === 'text') for (const p of b.paragraphs) out.push(line(p.text));
    else if (b.kind === 'table') for (const r of b.rows) { const cells = r.map((c) => String(c).trim()).filter(Boolean); if (cells.length) out.push(line(cells.join(', '))); }
  }
  return out.filter(Boolean).join('\n');
}

function notesSpeech(slide) {
  return String(slide.notes || '').split('\n').map(line).filter(Boolean).join('\n');
}

/** [{ slide, text }] from slide `from` (1-based) to the end. Slides with nothing to read are skipped. */
function buildScript(deck, mode, from) {
  const m = MODES[mode] ? mode : 'both';
  const slides = (deck && Array.isArray(deck.slides)) ? deck.slides : [];
  let start = Number.isInteger(from) && from >= 1 && from <= slides.length ? from : 1;
  const out = [];
  for (let i = start - 1; i < slides.length && out.length < MAX_ITEMS; i++) {
    const s = slides[i];
    const body = m === 'notes' ? '' : slideSpeech(s);
    const notes = m === 'slides' ? '' : notesSpeech(s);
    let text = body;
    if (notes) text = body ? body + '\nSpeaker notes.\n' + notes : notes;
    if (text.trim()) out.push({ slide: s.index || i + 1, text: text.slice(0, MAX_SLIDE_CHARS) });
  }
  return out;
}

/**
 * Splits text into pieces of at most `max` characters at sentence ends, then at spaces. Some speech engines stop
 * after about 15 seconds of one long utterance; short pieces avoid that. Also used by the webview (same rules).
 */
function chunkText(text, max) {
  const lim = max || 220;
  const sentences = String(text).split(/\n+|(?<=[.!?。！？])\s+/).map((s) => s.trim()).filter(Boolean);
  const out = [];
  for (let s of sentences) {
    while (s.length > lim) {
      let cut = s.lastIndexOf(' ', lim);
      if (cut < lim / 2) cut = lim;
      out.push(s.slice(0, cut).trim());
      s = s.slice(cut).trim();
    }
    if (s) out.push(s);
  }
  return out;
}

module.exports = { MODES, buildScript, slideSpeech, notesSpeech, chunkText, MAX_SLIDE_CHARS };
