"""Builds real decks with python-pptx for test/compare.test.js. Usage: make_compare_decks.py <out dir>"""
import io, os, sys, random, zlib, struct
from pptx import Presentation
from pptx.util import Inches

def png(seed, w=64, h=48):
    rnd = random.Random(seed)
    raw = b''.join(b'\x00' + bytes(rnd.randrange(256) for _ in range(w * 3)) for _ in range(h))
    def chunk(t, d):
        c = struct.pack('>I', len(d)) + t + d
        return c + struct.pack('>I', zlib.crc32(t + d) & 0xffffffff)
    return b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0)) + chunk(b'IDAT', zlib.compress(raw)) + chunk(b'IEND', b'')

SLIDES = [
    ('Quarterly results', ['Revenue grew 12 percent', 'Costs stayed flat', 'Margin improved'], 'Say thank you to the team.'),
    ('Roadmap', ['Ship search in March', 'Offline mode in June', 'Team plans in September'], 'Ask for budget.'),
    ('Pricing', ['Free tier stays free', 'Pro is a one time payment'], ''),
    ('Risks', ['Supplier delay', 'Currency swings', 'Hiring pace'], 'Mention the supplier.'),
    ('Team', ['Ana leads design', 'Ben leads data'], ''),
    ('Questions', ['Thank you'], ''),
]

def build(path, slides=SLIDES, picture=1, table=None, layout=None):
    p = Presentation()
    for i, (title, body, notes) in enumerate(slides):
        lay = p.slide_layouts[(layout or {}).get(title, 1)]
        s = p.slides.add_slide(lay)
        s.shapes.title.text = title
        if len(s.placeholders) > 1:
            tf = s.placeholders[1].text_frame
            tf.text = body[0] if body else ''
            for b in body[1:]:
                tf.add_paragraph().text = b
        if notes:
            s.notes_slide.notes_text_frame.text = notes
        if title == 'Quarterly results':
            s.shapes.add_picture(io.BytesIO(png(picture)), Inches(7), Inches(5), Inches(2), Inches(1.5))
        if title == 'Pricing':
            rows = table or [['Plan', 'Price'], ['Free', '0'], ['Pro', '19']]
            t = s.shapes.add_table(len(rows), len(rows[0]), Inches(1), Inches(4), Inches(5), Inches(1.5)).table
            for r, row in enumerate(rows):
                for c, v in enumerate(row):
                    t.cell(r, c).text = v
    p.save(path)

def main(out):
    os.makedirs(out, exist_ok=True)
    j = lambda n: os.path.join(out, n)
    build(j('base.pptx'))
    build(j('same.pptx'))
    # inserted + deleted + moved + edited text + notes + table + picture swap
    s = list(SLIDES)
    s = [x for x in s if x[0] != 'Team']                           # deleted
    s.insert(2, ('Customers', ['Three new accounts', 'One churned'], 'Call the churned one.'))  # inserted
    moved = s.pop(0); s.insert(4, moved)                           # moved: Quarterly results after Risks
    s = [(t, [b.replace('Revenue grew 12 percent', 'Revenue grew 18 percent') for b in body], n) for t, body, n in s]
    s = [(t, body, 'Ask for more budget.' if t == 'Roadmap' else n) for t, body, n in s]
    build(j('edited.pptx'), slides=s, picture=2, table=[['Plan', 'Price'], ['Free', '0'], ['Pro', '25'], ['Team', '59']])
    # only a picture swap
    build(j('picture.pptx'), picture=3)
    # layout change
    build(j('layout.pptx'), layout={'Questions': 5})
    # a deck whose text starts like a spreadsheet formula
    build(j('formula.pptx'), slides=[('=HYPERLINK("http://x","go")', ['+1 and @sum', '-2'], '')])
    build(j('formula-base.pptx'), slides=[('Total', ['one'], '')])
    # 300 slides
    big = [('Slide %d topic %s' % (i, 'alpha beta gamma delta'.split()[i % 4]), ['Point %d about item %d' % (k, i * 7 + k) for k in range(5)], 'Notes for slide %d' % i if i % 3 == 0 else '') for i in range(300)]
    build(j('big-a.pptx'), slides=big)
    b2 = list(big)
    b2[10] = ('Slide 10 topic changed', b2[10][1], b2[10][2])
    b2.insert(150, ('Inserted in the middle', ['new point'], ''))
    del b2[200]
    b2.append(b2.pop(5))
    build(j('big-b.pptx'), slides=b2)
    # only reordered: Risks moved to the front, nothing else changed
    r = list(SLIDES); r.insert(0, r.pop(3))
    build(j('reordered.pptx'), slides=r)
    # a heavy deck: 1200 slides and a 24 MB picture that does not compress, to check memory stays bounded
    heavy = [('Topic %d' % i, ['Fact %d one' % i, 'Fact %d two' % i], '') for i in range(1200)]
    build(j('heavy-a.pptx'), slides=heavy)
    p = Presentation(j('heavy-a.pptx'))
    p.slides[0].shapes.add_picture(io.BytesIO(png(99, 2900, 2800)), Inches(1), Inches(1), Inches(4), Inches(3))
    heavy_edit = p.slides[600].shapes.title
    heavy_edit.text = 'Topic 600 renamed'
    p.save(j('heavy-b.pptx'))
    open(j('broken.pptx'), 'wb').write(open(j('base.pptx'), 'rb').read()[:3000])
    open(j('empty.pptx'), 'wb').write(b'')
    # a password-protected package looks like an OLE file holding "EncryptedPackage"
    open(j('locked.pptx'), 'wb').write(bytes.fromhex('d0cf11e0a1b11ae1') + b'\0' * 500 + 'EncryptedPackage'.encode('utf-16-le') + b'\0' * 500)

main(sys.argv[1])
