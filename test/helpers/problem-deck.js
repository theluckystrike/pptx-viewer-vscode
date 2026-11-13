'use strict';
// PPTXPRO: a deck with one of each problem Deck Check looks for, made from the real test/fixtures/quarterly-review.pptx.
// Used by test/pptxpro.test.js and the real-app gate. Run as a script to write it: node problem-deck.js <out.pptx>
const fs = require('fs');
const path = require('path');
const { unzipSync, zipSync, strFromU8, strToU8 } = require('fflate');

const read = (n) => fs.readFileSync(path.join(__dirname, '..', 'fixtures', n));
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
function problemDeck() {
  const z = unzipSync(new Uint8Array(read('quarterly-review.pptx')));
  const get = (k) => strFromU8(z[k]);
  const set = (k, v) => { z[k] = typeof v === 'string' ? strToU8(v) : v; };
  // Slide 2: a font that is nowhere, an embedded font, placeholder text, a picture with no alt text that is off the slide,
  // a partly cut shape, a link to a local file, a web link, an unusual link, and 2 reviewer comments. Title has markup.
  let s2 = get('ppt/slides/slide2.xml');
  s2 = s2.replace('<a:t>Summary</a:t>', '<a:t>Summary &lt;script&gt;x()&lt;/script&gt;</a:t>');
  s2 = s2.replace('<a:r><a:t>Cost per request fell 22%</a:t></a:r>',
    '<a:r><a:rPr><a:latin typeface="Zovo Missing Sans"/></a:rPr><a:t>Cost per request fell 22%</a:t></a:r><a:r><a:rPr><a:latin typeface="Zovo Embedded Serif"/><a:hlinkClick r:id="rId10"/></a:rPr><a:t> Lorem ipsum see [Insert chart here]</a:t></a:r>' +
    '<a:r><a:rPr><a:hlinkClick r:id="rId11"/></a:rPr><a:t> site</a:t></a:r><a:r><a:rPr><a:hlinkClick r:id="rId12"/></a:rPr><a:t> odd</a:t></a:r>');
  s2 = s2.replace('</p:spTree>',
    '<p:pic><p:nvPicPr><p:cNvPr id="9" name="Logo Off Slide"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId13"/></p:blipFill><p:spPr><a:xfrm><a:off x="99999999" y="100"/><a:ext cx="1000" cy="1000"/></a:xfrm></p:spPr></p:pic>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="10" name="Wide Banner"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="20000000" cy="100000"/></a:xfrm></p:spPr></p:sp>' +
    '<p:pic><p:nvPicPr><p:cNvPr id="11" name="Ornament"><a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/></a:ext></a:extLst></p:cNvPr><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId13"/></p:blipFill><p:spPr><a:xfrm><a:off x="100" y="100"/><a:ext cx="1000" cy="1000"/></a:xfrm></p:spPr></p:pic>' +
    '</p:spTree>');
  set('ppt/slides/slide2.xml', s2);
  set('ppt/slides/_rels/slide2.xml.rels', get('ppt/slides/_rels/slide2.xml.rels').replace('</Relationships>',
    '<Relationship Id="rId10" Type="' + REL + 'hyperlink" Target="../secret/plan.xlsx" TargetMode="External"/>' +
    '<Relationship Id="rId11" Type="' + REL + 'hyperlink" Target="https://example.com/q3" TargetMode="External"/>' +
    '<Relationship Id="rId12" Type="' + REL + 'hyperlink" Target="javascript:alert(1)" TargetMode="External"/>' +
    '<Relationship Id="rId13" Type="' + REL + 'image" Target="../media/image1.png"/>' +
    '<Relationship Id="rId14" Type="' + REL + 'comments" Target="../comments/comment1.xml"/></Relationships>'));
  set('ppt/comments/comment1.xml', '<?xml version="1.0"?><p:cmLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cm authorId="0"><p:text>Is this number right?</p:text></p:cm><p:cm authorId="0"><p:text>Fix before Friday</p:text></p:cm></p:cmLst>');
  // Slide 3 hidden. Slide 5: a linked (not embedded) picture.
  set('ppt/slides/slide3.xml', get('ppt/slides/slide3.xml').replace('<p:sld ', '<p:sld show="0" '));
  set('ppt/slides/_rels/slide5.xml.rels', get('ppt/slides/_rels/slide5.xml.rels').replace('</Relationships>', '<Relationship Id="rId20" Type="' + REL + 'image" Target="file:///C:/pics/logo.png" TargetMode="External"/></Relationships>'));
  // A 2.5 MB picture, macros, author fields, an embedded font, TODO in the notes of slide 1.
  set('ppt/media/image1.png', new Uint8Array(2.5 * 1024 * 1024));
  set('ppt/vbaProject.bin', new Uint8Array(16));
  set('docProps/core.xml', get('docProps/core.xml').replace(/<dc:creator>[^<]*<\/dc:creator>|<dc:creator\/>/, '').replace('</cp:coreProperties>', '<dc:creator>Jane Analyst</dc:creator></cp:coreProperties>'));
  set('ppt/presentation.xml', get('ppt/presentation.xml').replace('<p:sldSz', '<p:embeddedFontLst><p:embeddedFont><p:font typeface="Zovo Embedded Serif"/><p:regular r:id="rId99"/></p:embeddedFont></p:embeddedFontLst><p:sldSz'));
  set('ppt/notesSlides/notesSlide1.xml', get('ppt/notesSlides/notesSlide1.xml').replace(/<a:t>([^<]*)<\/a:t>/, '<a:t>$1 TODO check numbers</a:t>'));
  return Buffer.from(zipSync(z));
}


module.exports = { problemDeck };
if (require.main === module) fs.writeFileSync(process.argv[2], problemDeck());
