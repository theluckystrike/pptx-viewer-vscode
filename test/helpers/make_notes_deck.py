# PROVAL2: test/fixtures/speaker-notes.pptx, a 16:9 deck with speaker notes for Notes Pages and Handouts (Pro).
# Slide 1 short notes, slide 2 long notes (two pages), slide 3 notes in Latin-1 accents, slide 4 Cyrillic and Chinese
# notes (drawn as a picture), slide 5 no notes. Run: python3 test/helpers/make_notes_deck.py
from pptx import Presentation
from pptx.util import Inches, Pt
import os

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
LONG = ' '.join(['Pause here and ask the room which number surprised them most.',
                 'Then walk through the three drivers one at a time, slowly, with the chart on screen.',
                 'If time is short, skip the regional table and go straight to the summary.'] * 30)
slides = [
    ('Launch plan', ['Goals for the quarter', 'Owners and dates'], 'Welcome everyone. Introduce the team and the goal of the talk in under one minute.'),
    ('Market numbers', ['Revenue up 18%', 'Churn down to 2.1%', 'Three new regions'], LONG),
    ('Café partners', ['Paris, München, São Paulo'], 'Naïve estimates gave €2.4 m; the résumé of each partner is in the appendix — “ask for it”.'),
    ('Global teams', ['Kyiv and Shanghai offices'], 'Приветствуйте команду в Киеве. 上海团队负责亚洲市场。'),
    ('Questions', ['Thank you'], ''),
]
for title, bullets, notes in slides:
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = title
    body = s.placeholders[1].text_frame
    body.text = bullets[0]
    for b in bullets[1:]:
        body.add_paragraph().text = b
    if notes:
        s.notes_slide.notes_text_frame.text = notes
out = os.path.join(os.path.dirname(__file__), '..', 'fixtures', 'speaker-notes.pptx')
prs.save(out)
print(out)
