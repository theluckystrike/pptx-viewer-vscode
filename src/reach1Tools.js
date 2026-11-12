'use strict';
// REACH1 (wave18 REACHA): the Pro tools in the viewer's "Pro tools" row and in the Explorer right-click menu.
// id = the feature id of the free tries (src/pro.js FEATURES). ctx = the command run from the Explorer with the deck
// (and the selection), view = the command run from the row on the open deck. menu.replace = the older Explorer entry
// of the same tool. "Convert Decks to Markdown" stays on folders as it is.
const PREFIX = 'pptxViewer';
const TOOLS = [
  { id: 'images', title: 'Export Slides as PNG', ctx: 'pptxViewer.exportSlidesPng', view: 'pptxViewer.exportSlidesPng', menu: { replace: 'pptxViewer.exportSlidesPng' } },
  { id: 'pdf', title: 'Export Deck as PDF', ctx: 'pptxViewer.exportPdf', view: 'pptxViewer.exportPdf', menu: { replace: 'pptxViewer.exportPdf' } },
  { id: 'compare', title: 'Compare Two Decks', ctx: 'pptxViewer.compareDecks', view: 'pptxViewer.compareDecks', menu: { replace: 'pptxViewer.compareDecks' } },
  { id: 'compress', title: 'Compress Deck', ctx: 'pptxViewer.compressDeck', view: 'pptxViewer.compressDeck', menu: { replace: 'pptxViewer.compressDeck' } },
];
module.exports = { PREFIX, TOOLS };
