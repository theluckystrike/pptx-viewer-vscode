'use strict';
// REACH1 (wave18 REACHA): the Pro tools in the viewer's "Pro tools" row and in the Explorer right-click menu.
// id = the feature id of the free tries (src/pro.js FEATURES). ctx = the command run from the Explorer with the deck
// (and the selection), view = the command run from the row on the open deck. menu.replace = the older Explorer entry
// of the same tool. "Convert Decks to Markdown" stays on folders as it is.
const PREFIX = 'pptxViewer';
const TOOLS = [
  { id: 'images', title: 'Export Slides as PNG', ctx: 'pptxViewer.exportSlidesPng', view: 'pptxViewer.exportSlidesPng', menu: { replace: 'pptxViewer.exportSlidesPng' } },
  { id: 'pdf', title: 'Export Deck as PDF', ctx: 'pptxViewer.exportPdf', view: 'pptxViewer.exportPdf', menu: { replace: 'pptxViewer.exportPdf' } },
  // PROVAL2: notes pages and handouts as PDF, its own Explorer entry.
  { id: 'handouts', title: 'Notes Pages and Handouts', ctx: 'pptxViewer.exportHandouts', view: 'pptxViewer.exportHandouts' },
  { id: 'presenter', title: 'Presenter View', ctx: 'pptxViewer.presenterView', view: 'pptxViewer.presenterView' },
  { id: 'compare', title: 'Compare Two Decks', ctx: 'pptxViewer.compareDecks', view: 'pptxViewer.compareDecks', menu: { replace: 'pptxViewer.compareDecks' } },
  { id: 'compress', title: 'Compress Deck', ctx: 'pptxViewer.compressDeck', view: 'pptxViewer.compressDeck', menu: { replace: 'pptxViewer.compressDeck' } },
  // PPTXPRO (wave18): two new tools, each with its own Explorer entry (no older entry to replace).
  { id: 'check', title: 'Deck Check', ctx: 'pptxViewer.deckCheck', view: 'pptxViewer.deckCheck' },
  { id: 'readAloud', title: 'Read Aloud', ctx: 'pptxViewer.readAloud', view: 'pptxViewer.readAloud' },
  // INTEL2 tool 2: one deck to Markdown with its pictures; it counts the tries of "Decks in a folder to Markdown".
  { id: 'markdownBatch', title: 'Deck to Markdown with Pictures', ctx: 'pptxViewer.deckToMarkdownPictures', view: 'pptxViewer.deckToMarkdownPictures' },
];
module.exports = { PREFIX, TOOLS };
