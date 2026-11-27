# PPTX Viewer & PowerPoint Preview, PPT Presentation Slideshow

Open PowerPoint decks in VS Code (.pptx, .ppsx, .potx and old .ppt) with slide thumbnails, speaker notes and search.

![A six-slide deck open in PPTX Viewer in VS Code. The viewer steps from the title slide to slide 6, with thumbnails on the left and speaker notes under the slide.](https://raw.githubusercontent.com/theluckystrike/pptx-viewer-vscode/main/images/list2-first.gif)

- Present full screen from VS Code, with the arrow keys.
- The open slide reloads in about a second when a script or an AI agent saves the deck.
- Copy a slide as PNG, or the whole deck as Markdown.

Zovo Pro is USD 19 once and turns on the Pro tools in every Zovo extension on your computer. Here it adds Notes Pages and Handouts (PDF), Presenter View, Export all slides as PNG, Export the deck as PDF, Compare Two Decks, Compress Deck, Decks to Markdown (a folder, or one deck with its pictures), Deck Check and Read Aloud, with 1 free try each ([what is free and what is Pro](#export-slides-and-decks-zovo-pro)).

Pay once. Key works offline, no account. 14-day refund. Seller: Zovo.

Each Pro tool is where you work: the Pro tools row of the viewer, the Explorer right-click menu ("Zovo Pro: <tool>") and the Command Palette ("<tool> (Pro, 1 free try)"). After some free actions, the row shows one quiet link to the Pro tool that goes with it. After "Copy Slide as PNG Picture" or "Save Slide as PNG" it shows "Also: Export Slides as PNG (1 free try)". After a Markdown copy it shows "Also: Deck to Markdown with Pictures (1 free try)". After a full-screen show ends it shows "Also: Presenter View (1 free try)". The first click uses the free try. Later clicks open the Zovo Pro window.

New in 0.5.10, Notes Pages and Handouts (Zovo Pro, 1 free try): save the deck as one PDF to print or send, with each slide and its speaker notes as text you can search and copy, or 2, 3 (with lines for writing) or 6 slides per page ([how it works](#notes-pages-and-handouts-zovo-pro)). Also new: Presenter View (Zovo Pro, 1 free try), a second panel with the next slide, large notes and a timer that follows Present ([more](#presenter-view-zovo-pro)).

![Notes Pages and Handouts in VS Code: the layout pick over an open deck, and the notes PDF it wrote, with the slide on top and its speaker notes under it](https://raw.githubusercontent.com/theluckystrike/pptx-viewer-vscode/main/images/proval2-handouts.png)

## Teams and companies

- Zovo Pro Team is the company licence: USD 59 once for a team of 5, one key, the Pro tools in every Zovo extension that has them. [See Zovo Pro Team](https://license.zovo.one/buy/zovo-pro-team?client_reference_id=readme-pptx)
- Commercial use is allowed.
- The key is checked on your computer, so it works offline. No account and no subscription.
- Invoice with your company name and tax ID on request: support@zovo.one.

## Overview

![A 197 MB, 42-slide USGS deck open in VS Code. Slide thumbnails on the left; slide 2, "USGS EROS Center", with a panorama and eight photos in the middle; the toolbar with Present, search and Copy: Markdown, PNG, All](https://raw.githubusercontent.com/theluckystrike/pptx-viewer-vscode/main/images/vscode-pptx-usgs.png)

*A real VS Code window running version 0.4.0 on a public 197 MB, 42-slide deck from the U.S. Geological Survey (public domain). The first slide showed in about 5 seconds.*

<p><a href="https://marketplace.visualstudio.com/items?itemName=zovo.pptx-slide-viewer"><img src="https://img.shields.io/visual-studio-marketplace/v/zovo.pptx-slide-viewer" alt="Version"></a> <a href="https://marketplace.visualstudio.com/items?itemName=zovo.pptx-slide-viewer"><img src="https://img.shields.io/visual-studio-marketplace/i/zovo.pptx-slide-viewer" alt="Installs"></a> <a href="https://open-vsx.org/extension/zovo/pptx-slide-viewer"><img src="https://img.shields.io/open-vsx/v/zovo/pptx-slide-viewer" alt="Open VSX"></a></p>

Check a deck that a script, python-pptx or an AI agent (Claude Code, Copilot, Cursor) just wrote: the slide reloads each time the file is saved. It reads files through VS Code, so it also works over Remote SSH, WSL, Dev Containers and Codespaces. No LibreOffice, no upload.

### Viewing

- Slides look closer to PowerPoint: text sizes, bullets and fonts come from the slide master and layout, the way PowerPoint reads them, and SmartArt saved by PowerPoint is drawn.
- See each slide with thumbnails and its speaker notes. Zoom in on small print, or scroll through the whole deck like a document.
- Search titles, bullets, table cells and notes across the whole deck, then jump to the slide.
- Old PowerPoint 97-2003 `.ppt` files open too, as text with titles, slide text and speaker notes. Search and Copy as Markdown work on them.
- Live reload: when another program saves the deck, the open slide updates within about a second.

### Copy and present

- Copy a slide as a PNG picture for a pull request, an issue or a chat, or save it as a `.png` file.
- Copy one slide or the whole deck as clean Markdown for a README, an issue or a chat with an AI assistant.
- Present right from VS Code: one slide at a time on a black screen, full screen, with the arrow keys or a click. Esc brings your editor back.

### Zovo Pro

Zovo Pro is optional (USD 19 once, for every Zovo viewer). It adds notes pages and handouts as a PDF, a presenter view with a timer, and export of all slides as PNG files or of the deck as one PDF. It also converts a folder of decks to Markdown with speaker notes, and compares two versions of a deck slide by slide. Compress Deck saves a smaller copy of a deck with big photos. Deck Check lists what to fix before you send a deck. Read Aloud reads slides and speaker notes. Deck to Markdown with Pictures converts one deck to Markdown with its pictures. Each one works once for free. Everything above stays free.

## Quick start

1. Install the extension.
2. Click any `.pptx`, `.ppsx`, `.potx`, `.pptm` or `.ppt` file in the Explorer. Press `Ctrl+F` (`Cmd+F` on macOS) to search.

![A click on the .pptx file opens slide 1. Clicks on the thumbnails move to slides 2, 3 and 4, and a search for latency lists the matching slides in the Outline tab](https://raw.githubusercontent.com/theluckystrike/pptx-viewer-vscode/main/images/demo-pptx.gif)

*Recorded in the same window. The white arrow is drawn in to show where each click lands.*

Run "Get Started with PPTX Slide Viewer" from the Welcome page for a short tour.

## Present

Click "Present" in the toolbar, or run "PPTX: Present Slides (Full Screen)". The current slide fills the screen on black. `→`, `↓`, `Space`, `Page Down`, `Enter` or a click go to the next slide; `←`, `↑`, `Page Up` or `Backspace` go back; `Home` and `End` jump to the first and last slide. `Esc` ends it. VS Code switches to Zen Mode (full screen, no side bars) while you present and switches back on `Esc`. Set `pptxViewer.presentFullScreen` to `false` to present inside the editor tab only.

<img src="https://raw.githubusercontent.com/theluckystrike/pptx-viewer-vscode/main/images/vscode-present.png" alt="Present mode in VS Code: slide 4 of 6 fills the screen on black, with the slide number at the bottom" width="100%">

## Old .ppt files (PowerPoint 97-2003)

`.ppt`, `.pps` and `.pot` files open as text: each slide's title, its text and text boxes, and its speaker notes, in slide order. The outline, search, the notes pane and Copy as Markdown work as they do for `.pptx`. A line at the top says the file is text only, because pictures, shapes and layout are not read, and its "Open in Default App" button opens the file in PowerPoint or Keynote. The file is read by the extension itself, so nothing else needs to be installed. A `.pptx` deck that was saved with a `.ppt` name is spotted by its first bytes and drawn as a normal deck. Password-protected and damaged files get a message, never an empty page.

<img src="https://raw.githubusercontent.com/theluckystrike/pptx-viewer-vscode/main/images/vscode-ppt.png" alt="An old .ppt deck open in VS Code as text, with the slide title, its lines and the speaker notes, and a line at the top saying it is a PowerPoint 97-2003 file shown as text" width="100%">

## Search slides and notes

Type in the search box. The Outline tab lists every slide where the word appears, with the match marked, and says when the match is only in the notes. `Enter` goes to the next matching slide and `Shift+Enter` to the previous one. `Esc` clears the search.

<img src="images/screenshot-search.png" alt="Search for latency. The outline lists slides 1, 2, 3 and 6 with the word marked, and slide 3 shows a table of latency by region." width="100%">

Without a search, the Outline tab shows each slide title with its first lines of text, which is a quick way to skim a long deck.

## Zoom and scroll view

Use the `-` and `+` buttons or the zoom list in the toolbar. The list has Fit slide, Fit width and fixed sizes from 50% to 400%, and it shows the real percent. `Ctrl` or `Cmd` with the mouse wheel zooms around the mouse, and so does a trackpad pinch. A slide larger than the editor scrolls, so you can read a small table or chart label.

"Scroll" puts every slide in one column, like a document. The slide in view becomes the current one, so the thumbnails, the slide number and the speaker notes follow you as you scroll. Slides are drawn as they come near the view, so a long deck stays fast.

Each file keeps its last view and zoom in the workspace. The settings `pptxViewer.defaultView` and `pptxViewer.defaultZoom` choose how a deck opens the first time.

## Live reload for generated decks

Keep the deck open while a script or an AI agent rebuilds it. Each time the file is saved, the viewer reads it again and stays on the slide you were looking at. A file that is still empty or half written shows a short message, and it opens by itself when the write is done. This works for files that other programs change, not only for edits made in VS Code.

## Copy a slide as PNG

Copy: "PNG" in the toolbar puts the current slide on the clipboard as a picture, about 1920 pixels wide. Shift+click it, or run "PPTX: Save Slide as PNG…", to save the picture as a file next to the deck. The picture is made on your machine from the drawn slide.

## Copy as Markdown

Copy: "Markdown" in the toolbar puts the current slide on the clipboard. The title becomes a `##` heading, bullets keep their indent levels, tables become Markdown tables, and the speaker notes become a quote. Copy: "All" does the same for every slide. Text that looks like HTML is escaped, so it pastes as text.

## What it draws, and what it doesn't

Slides are drawn with their text boxes, pictures, tables and shapes. Text takes its size, bullets, font and position from the slide master and layout, as in PowerPoint, so decks made with python-pptx or other tools look right. Charts are drawn from the numbers saved in the file, so they can look a little different from PowerPoint, and the slide says so. SmartArt is drawn from the copy that PowerPoint saves with it.

Video, audio, ink, embedded objects and SmartArt saved without that copy are not drawn. A slide that has any of them shows a short message that names them, so you know something is missing. If a single slide cannot be drawn, that slide shows its text with a note, and the other slides draw as usual.

<img src="images/screenshot-light.png" alt="The table slide in a light VS Code theme." width="100%">

## Keys

| Key | Action |
| --- | --- |
| `←` `→`, `PageUp` `PageDown`, `Space` | Previous or next slide |
| `Home`, `End` | First or last slide |
| `Ctrl+F` / `Cmd+F` | Search slides and notes |
| `Enter`, `Shift+Enter` in the search box | Next or previous matching slide |
| `+`, `-` | Zoom in or out |
| `Ctrl+=`, `Ctrl+-` / `Cmd+=`, `Cmd+-` | Zoom in or out |
| `Ctrl` / `Cmd` + mouse wheel, trackpad pinch | Zoom around the mouse |
| `0` | Fit the slide in the editor |

## Settings

| Setting | Default | What it does |
| --- | --- | --- |
| `pptxViewer.maxFileSizeMB` | `300` | Ask before opening larger decks |
| `pptxViewer.showNotes` | `true` | Show speaker notes under the slide |
| `pptxViewer.renderSlides` | `true` | Draw the slides. Set to `false` to see only the outline, notes and search |
| `pptxViewer.defaultView` | `slide` | How a deck opens the first time. `slide` shows one slide at a time and `scroll` puts all slides in one column |
| `pptxViewer.defaultZoom` | `fit` | Zoom a deck opens with the first time, `fit` or `width` |
| `pptxViewer.presentFullScreen` | `true` | Present switches VS Code to Zen Mode (full screen) and back on Esc. `false` presents inside the editor tab |
| `pptxViewer.showProFeatures` | `true` | Show the Zovo Pro Export button and commands. `false` hides them; everything free stays |
| `pptxViewer.readAloudVoice` | empty | Read Aloud (Zovo Pro): the voice name, or part of it, such as `Samantha` or `Microsoft Zira`. Empty uses the system's default voice |
| `pptxViewer.readAloudRate` | `1` | Read Aloud (Zovo Pro): speed from `0.5` to `2` |
| `pptxViewer.handoutPaper` | `auto` | Notes Pages and Handouts (Zovo Pro): paper size, `a4` or `letter`. `auto` is Letter when VS Code is in English (US), else A4 |
| `pptxViewer.askForRating` | `true` | Ask for a rating one time, after 3 files opened without an error on 2 different days. It never asks after an error or after the Zovo Pro window. "Rate it" opens the review page (the Marketplace in VS Code, Open VSX in Cursor, Windsurf and VSCodium). Nothing is sent anywhere. Turn it off with `false`. |

## Large decks

The extension reads the text of the deck first and skips images and video while it does, so the outline, notes and search are ready before any slide is drawn. Slides are then drawn one at a time, when you first look at them, and thumbnails only as you scroll to them. In a real VS Code window on a MacBook, a public 197 MB, 42-slide USGS deck showed its outline in under a second and its first slide in about 5 seconds, and a 33 MB, 37-slide deck in about 2 seconds. Above 300 MB the viewer asks before it opens the file.

## Export slides and decks (Zovo Pro)

The small "Pro tools" row under the toolbar lists these tools with the free try each has left; click one to run it on the open deck, or × to hide the row until VS Code restarts.

Click Export in the toolbar, or run "PPTX Viewer Pro: Export (Pro, 1 free try each)..." from the Command Palette or the `...` menu of the deck tab. You can also right-click a `.pptx`, `.pptm`, `.ppsx` or `.potx` file in the Explorer and pick "Zovo Pro: Export Slides as PNG" or "Zovo Pro: Export Deck as PDF". The deck opens in the viewer, because the viewer draws the slide pictures, and the export runs there. With several decks selected, each one is exported in turn.

- Export all slides as PNG: every slide as a picture about 1920 pixels wide, in a folder you pick, named `deck-slide-01.png` and so on so they sort in slide order. It asks before it replaces a file.
- Export the deck as PDF: one PDF page per slide, at the slide size, for someone who has no PowerPoint. The pages are pictures of the slides, so the text in the PDF can't be selected or searched.
- Notes pages and handouts as PDF: see [below](#notes-pages-and-handouts-zovo-pro).
- Convert decks in a folder to Markdown: every `.pptx`, `.ppsx`, `.potx`, `.pptm` and `.ppt` deck in a folder and its subfolders, with titles, bullet levels, tables and speaker notes. One `.md` file next to each deck, or one file for all of them. Right-click a folder in the Explorer and pick "Convert Decks to Markdown (Pro, 1 free try)...". Decks it can't read are listed, and the rest are still converted.

The pictures are drawn by the same code that shows the slides, on your computer. No LibreOffice, no PowerPoint, no upload.

### Notes Pages and Handouts (Zovo Pro)

Run "PPTX Viewer Pro: Notes Pages and Handouts (Pro, 1 free try)", pick "Notes pages and handouts as PDF" in the Export menu or the Pro tools row, or right-click a deck in the Explorer and pick "Zovo Pro: Notes Pages and Handouts". Pick a layout:

- Notes pages: one slide per page with its speaker notes under it. Long notes go on to the next page, marked "Slide N notes, continued".
- Handouts: 2 slides per page, 3 slides per page with lines for writing next to each slide, or 6 slides per page.

Then choose where to save the PDF (`<deck>-notes.pdf` or `<deck>-handouts-3.pdf` next to the deck by default). Every page has the deck name and the date at the top and the slide and page numbers at the bottom. The slide pictures come from the same drawing code as the free PNG copy, on your computer.

The speaker notes are real text in the PDF, so you can search, select and copy them. The PDF uses the standard Helvetica font, which covers English and Western European letters (accents, the euro sign, curly quotes and dashes). Notes with letters it does not have, for example Greek, Cyrillic, Polish, Chinese, Japanese or Arabic, are drawn as a picture with your computer's fonts: they print and read fine but can't be searched, and the message after the export names those slides. A deck with no notes still gives one notes page per slide, with an empty notes area. The paper is A4 or Letter (`pptxViewer.handoutPaper`). The free try is used when the PDF is written; Escape at the layout pick or the save dialog uses none.

### Presenter View (Zovo Pro)

![Presenter View in VS Code: the deck on the left, and beside it the presenter panel with slide 2 of 5, the timer, the next slide and the speaker notes in large text](https://raw.githubusercontent.com/theluckystrike/pptx-viewer-vscode/main/images/proval2-presenter.png)

The free Present mode shows one slide on black. For a talk, run "PPTX Viewer Pro: Presenter View (Pro, 1 free try)", pick it in the Export menu or the Pro tools row, or right-click a deck and pick "Zovo Pro: Presenter View". A second panel opens beside the deck with:

- the current slide and the next one,
- the speaker notes in large text (A- and A+ change the size),
- the time since it opened (Pause, Resume and Reset) and the clock,
- "Slide N of M".

It follows the deck tab: a slide change there, the arrow keys in Present included, moves the presenter view, and Prev, Next, the arrow keys, Space, Page Up and Page Down in the presenter view move the deck. "Present on the deck tab" starts or ends Present there. "Own window" moves the panel to a window of its own (VS Code 1.85 or later), which you can drag to your laptop screen while the deck shows on the projector.

When you close it, a message gives the total time and has "Copy as Markdown" and "Open as Markdown": a table with the time and share of each slide, so you can cut a talk to fit its slot. "Copy times as Markdown" in the panel does the same at any time. Opening the panel uses the free try.

### Compare Two Decks (Zovo Pro)

Right-click a `.pptx`, `.pptm`, `.ppsx` or `.potx` file in the Explorer and pick "Zovo Pro: Compare Two Decks", pick "Compare two decks" in the Export menu, or run "PPTX Viewer Pro: Compare Two Decks (Pro, 1 free try)". Pick the other deck, or the last committed version when the deck is in a Git repository, has changes and the workspace is trusted. With two decks selected in the Explorer, the older file is the "before" deck and no picker shows.

The slides are lined up by title and text, so inserted, deleted and moved slides are found. For each slide that stays, the report lists changed titles, body text word by word (deleted words struck through), speaker notes, tables, swapped pictures and layout changes. "Open slide N" jumps to that slide in the viewer. Save the report as HTML, or the change list as CSV or Markdown. A free try is used only when the report shows.

### Compress Deck (Zovo Pro)

Run "PPTX Viewer Pro: Compress Deck (Pro, 1 free try)", pick it in the Export menu, or right-click a `.pptx` file in the Explorer and pick "Zovo Pro: Compress Deck". Pick a size: Screen (150 ppi, the default), Email (96 ppi) or Print (220 ppi). Photos that are larger than the place they fill on the slide are made smaller and saved as JPEG at quality 82. Pictures with transparency stay PNG. Media files that no slide uses are removed, and a file stored twice is kept once.

It writes a new file, `deck (compressed).pptx`, next to the deck. The original is never changed. The message says how much smaller the copy is, and "Show Details" lists every picture with its size before and after. EMF, WMF, SVG, GIF, video and audio are kept as they are.

### Deck Check (Zovo Pro)

Before you email a deck to a client or present it on another computer, run "PPTX Viewer Pro: Deck Check (Pro, 1 free try)", pick it in the Export menu or the Pro tools row, or right-click a deck in the Explorer and pick "Zovo Pro: Deck Check". A report opens in a tab next to the deck, in three groups: Fix before you send, Check, and Good to know. It checks:

| Group | What it checks |
| --- | --- |
| Fonts | Every font the deck uses (theme fonts and fonts set on text, charts and SmartArt), on which slides, and whether it is embedded, installed on this computer and part of Office. A font that is not installed here is shown in another font by PowerPoint and by this viewer. A font that is not embedded and not part of Office is replaced on a computer that does not have it. |
| Leftovers | Reviewer comments, placeholder text such as "Lorem ipsum", "TODO", "TBD" or "[Insert ...]", empty placeholders and hidden slides. |
| Accessibility | Pictures without alt text (pictures marked decorative are fine), slides without a title, and slides with the same title. |
| Layout | Shapes that are outside the slide, or stick out past its edge. |
| Links and media | Links to files on this computer, linked pictures, video or objects that are not inside the deck, the web links in the deck (click one to open it in the browser), and pictures over 2 MB. |
| The file | Macros, the author and company saved in it, and which slides have speaker notes. |

Each row has buttons that open the slide in the viewer. Save the report as HTML, Markdown or CSV. A free try is used only when the report shows. The deck itself is never changed.

### Deck to Markdown with Pictures (Zovo Pro)

Copy as Markdown (free) gives the text. To keep the pictures too, run "PPTX Viewer Pro: Deck to Markdown with Pictures (Pro, 1 free try)", pick it in the Export menu or the Pro tools row, or right-click a deck and pick "Zovo Pro: Deck to Markdown with Pictures". Choose where to save the `.md` file. The pictures go in a folder next to it, `<name>_images`, and each slide's pictures are linked under its heading with their alt text. A picture used on several slides is saved once. Pick "Text, pictures and a picture of each slide" to also save each slide as a PNG, linked first under its heading.

The text is the same as Copy All as Markdown: titles, bullet levels, tables and speaker notes. If the `_images` folder already has files, a new folder (`<name>_images 2`) is used, so nothing is overwritten. Video, audio and EMF or WMF pictures are named in the Markdown but not copied. It uses the free try of "Decks to Markdown".

### Read Aloud (Zovo Pro)

Run "PPTX Viewer Pro: Read Aloud (Pro, 1 free try)", pick it in the Export menu or the Pro tools row, or right-click a deck and pick "Zovo Pro: Read Aloud". Choose the slides and speaker notes, the slides only (to proofread by ear), or the speaker notes only (to rehearse a talk). Reading starts at the slide you are on, and the viewer moves to each slide as it is read. A small bar at the bottom right has Pause, Resume and Stop; Esc stops too.

It uses the voices of your computer, so nothing is uploaded. Pick a voice by name with `pptxViewer.readAloudVoice` and the speed with `pptxViewer.readAloudRate`. A free try is used when a voice starts speaking. If your computer has no voice, it says so and no try is used.

## Free and Zovo Pro

Everything you could do before stays free: viewing, Present, speaker notes, search, thumbnails and the outline, copying or saving one slide as PNG, and Copy as Markdown for a slide or the whole deck.

Zovo Pro adds the three exports, Notes Pages and Handouts, Presenter View, Compare Two Decks, Compress Deck, Deck to Markdown with Pictures, Deck Check and Read Aloud above. Each one works once on your computer before it asks. Zovo Pro is USD 19 once on GitHub Sponsors (the ["$19 one time" tier](https://github.com/sponsors/theluckystrike/sponsorships?tier_id=679878)) and unlocks the Pro features in every Zovo VS Code viewer, including [Hex Viewer](https://marketplace.visualstudio.com/items?itemName=zovo.zovo-hex-viewer) and [DOCX Viewer](https://marketplace.visualstudio.com/items?itemName=zovo.docx-viewer-vscode). If you bought that tier, run "Zovo Pro: I already paid: activate with GitHub Sponsors". The Obsidian plugin tiers on the same page do not include Zovo Pro. No GitHub account? Choose "Pay with PayPal" in the Pro message (or run "Zovo Pro: Pay for Zovo Pro with PayPal"): USD 19, or USD 59 for a team of 5, at [paypal.com/paypalme/najzzz/19](https://www.paypal.com/paypalme/najzzz/19). Send the transaction ID with the short form it opens, and the license key comes by email; run "Zovo Pro: Enter Zovo Pro license key". No popups on open, no ads, no countdown. Set `pptxViewer.showProFeatures` to `false` to hide the Export button and the Pro commands. See [what Zovo Pro includes](https://theluckystrike.github.io/zovo-plugin-factory/pro.html).

## Privacy and security

Everything runs on your machine. The extension makes no network calls and has no telemetry. The one exception is a click on "Activate with GitHub Sponsors" (Zovo Pro): VS Code's GitHub sign-in and one question to GitHub about your sponsorship. A license key is checked offline. The viewer runs under a strict Content-Security-Policy that allows only the extension's own scripts and blocks all network access. Text from the deck is inserted as plain text, never as HTML. Macros in `.pptm` files are never run, and links inside slides do nothing when clicked. Deck Check reads the names of the fonts in your system font folders to see which are installed; it sends nothing. A web link in its report opens only when you click it. Read Aloud uses your computer's own speech voices.

## Known limits

It is a viewer. It doesn't edit slides. Compress Deck only writes a smaller copy. A single slide can be saved as PNG; all slides as PNG or PDF are Zovo Pro. The free Present mode has no presenter view or timer; Presenter View is Zovo Pro.

### Drawing and opening files

- Old binary `.ppt` files (PowerPoint 97 to 2003) show text only: no pictures, shapes, tables or layout. Bullet levels show flat.
- Fonts that are not installed on your machine are replaced by a close match (Carlito for Calibri, Caladea for Cambria, then a common sans or serif font), so line breaks can differ a little from PowerPoint.
- Table styles from the theme are not always drawn. The table text is always correct.
- Zoom changes the drawn slides. The text view, shown while slides are drawn or when drawing is off, keeps its normal size.
- If another PowerPoint extension is installed, VS Code may ask which one to use. Right-click the file and pick "Open With..." to switch.

### Zovo Pro tools

- Deck Check: when VS Code runs the extension on a remote machine (Remote SSH, WSL, containers), installed fonts are not checked, because the remote machine's fonts are not the ones your screen shows. Shapes inside groups are not checked for position, and alt text is checked on pictures, not on charts or tables. It does not open web links to test them.
- Read Aloud needs a speech voice on your computer (on Linux, speech-dispatcher). It reads text, tables and notes; text inside charts, SmartArt and pictures is not read.

## Credits

Slides are drawn by [pptx-preview](https://www.npmjs.com/package/pptx-preview) (ISC), which bundles ECharts (Apache-2.0), JSZip, lodash and uuid. The deck text is read with [fflate](https://github.com/101arrowz/fflate) (MIT). See [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md). The extension itself is MIT licensed.

## Support Zovo

Zovo Pro: USD 19 once, every Zovo viewer. [Get Zovo Pro on GitHub Sponsors](https://github.com/sponsors/theluckystrike/sponsorships?tier_id=679878) to turn on the Pro tools in this extension and in the other Zovo extensions you use. The free features stay free.

Zovo extensions have no ads and no tracking. They are made by [theluckystrike](https://github.com/theluckystrike) on GitHub. You can also support the work with no Pro:

- [Sponsor on GitHub](https://github.com/sponsors/theluckystrike)
- [PayPal](https://www.paypal.com/paypalme/najzzz)
- [Follow theluckystrike on GitHub](https://github.com/theluckystrike)

### Need your format supported?

Open a [format request](https://github.com/theluckystrike/pptx-viewer-vscode/issues/new?template=format-request.yml) with a sample file, and I reply there whether it can be done.

## More tools by Zovo

- [Office Viewer Pack](https://marketplace.visualstudio.com/items?itemName=zovo.zovo-file-viewers): adds the other three Office viewers in one install.
- [DOCX Viewer & ODT Viewer, Word Document Preview (Dark Mode)](https://marketplace.visualstudio.com/items?itemName=zovo.docx-viewer-vscode) previews Word and ODT files with dark mode, an outline and search.
- [PDF Viewer & PDF Reader to Read and View PDF (Dark Mode)](https://marketplace.visualstudio.com/items?itemName=zovo.pdf-viewer-dark) reads PDFs with a real dark mode, search, an outline and thumbnails.
- [XLSX Viewer, Excel Viewer, CSV Viewer & Parquet Viewer (XLS, CSV Preview)](https://marketplace.visualstudio.com/items?itemName=zovo.table-viewer-vscode) opens CSV, TSV, Excel and Parquet files as a sortable, filterable table.
- [EML Viewer, Email Headers & MBOX Viewer](https://marketplace.visualstudio.com/items?itemName=zovo.eml-viewer) reads EML, EMLX and MBOX email files with remote images blocked.

See the [extension page on zovo.one](https://vscode.zovo.one/extensions/pptx-slide-viewer/) or [all Zovo extensions on the Marketplace](https://marketplace.visualstudio.com/publishers/zovo).

### More Zovo viewers on Open VSX

- [DOCX Viewer & Word Viewer](https://open-vsx.org/extension/zovo/docx-viewer-vscode): open .docx, .odt and .doc files in dark mode with search, outline and redline compare.
- [PDF Viewer (Dark Mode)](https://open-vsx.org/extension/zovo/pdf-viewer-dark): read PDF files in dark mode with search, outline and thumbnails.
- [Table Viewer (XLSX, CSV & Parquet)](https://open-vsx.org/extension/zovo/table-viewer-vscode): open Excel, CSV, TSV and Parquet files as sortable tables.

Browse all Zovo extensions for Cursor, Windsurf and VSCodium at [vscode.zovo.one/open-vsx](https://vscode.zovo.one/open-vsx/).
