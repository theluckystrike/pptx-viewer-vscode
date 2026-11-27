# Changelog

## 0.5.20 (2026-11-27)

- Changed: each Pro tool in the in-editor Zovo Pro Tools picker now shows a short summary of what it exports, audits or compares before you run it.
- Added: Open VSX links for related Zovo viewers and the Open VSX catalog in the README.
- No price change. Free features stay free. Nothing shows when a file opens.

## 0.5.19 (2026-11-24)

- Changed: the Zovo Pro checkout tag now names the editor host (for example VS Code, Cursor, Windsurf or VSCodium) and shows the current editor name in prompts.
- Changed: choosing "Not now (tell us why)" in the Zovo Pro window now closes the window in the editor without opening a browser tab.
- Added: a link to the extension page on zovo.one in the README.
- No price change. Free features stay free. Nothing shows when a file opens.

## 0.5.18 (2026-11-21)

- New: one quiet link in the Pro tools row right after a free action. After "Copy Slide as PNG Picture" or "Save Slide as PNG" it shows "Also: Export Slides as PNG (1 free try)". After "Copy Slide Text as Markdown" or "Copy All Slides as Markdown" it shows "Also: Deck to Markdown with Pictures (1 free try)". After a full-screen show ends it shows "Also: Presenter View (1 free try)". The link is a line in the row, never a popup. Nothing shows when a file opens.
- Changed: the Command Palette names each Pro tool once, as "<tool> (Pro, 1 free try)". The first click uses the free try. Later clicks open the Zovo Pro window (7-day trial first, then the card, then GitHub Sponsors).
- Changed: the Zovo Pro window and the README say "Pay once. Key works offline, no account. 14-day refund." The seller is Zovo.
- Changed: the rating question shows one time only, after 3 files opened on 2 different days. It never shows after the Zovo Pro window.
- No price change. Free features stay free.

## 0.5.17 (2026-11-20)

- Changed: after you click "Pay USD 19 by card", the Zovo Pro window no longer shows the GitHub Sponsors button. This stops a second payment for the same key. The order stays: the 7-day trial first (until you start it), then the card, then GitHub Sponsors.
- Fixed: a vscode:// license link with no valid key now shows one error message. Before, nothing happened.
- Changed: the Zovo Pro links ("Get Zovo Pro" and "Zovo Pro, USD 19") now open the Zovo Pro window in VS Code. Before, they opened a web page. The window opens only when you click a link.
- Changed: in the Zovo Pro window, "Pay USD 19 by card" is now before "Pay with GitHub Sponsors". Until you start a trial, the 7-day trial button stays first. The card button opens the card page directly.
- No price change. Free features stay free. Nothing shows when a file opens.

## 0.5.16 (2026-11-19)

- New: a 7-day trial of all Pro tools. The Zovo Pro window opens only when you click a Pro tool after its free try. Its first button is now "Try all Pro tools for 7 days, free, no card". The trial starts only when you click that button. No card and no account are necessary.
- During the trial, every Pro tool works and uses no free try. A status bar item shows the days left while a PPTX Viewer tab is active. The trial ends on its own after 7 days. Then each Pro tool you did not use before has its free try again.
- The setting `zovo.pptx.trial.enabled` removes the trial button when you set it to off.
- No price change. Free features stay free. Nothing shows when a file opens.

## 0.5.15 (2026-11-18)

- The Zovo Pro window (it opens only when you click a Pro tool after its free try) has a new first button: "Pay with GitHub Sponsors (USD 19 once)". "Pay USD 19 by card" is second. "See details" is third. The price is the same. Free features stay free. Nothing shows when a file opens.

## 0.5.14 (2026-11-18)

- Each Zovo Pro tool now shows a small "PRO" mark where you pick it: in the Pro tools row of the viewer, in the Export (Pro) list and in the status bar Pro tools list. After you use the free try of a tool, a lock mark shows next to it.
- The Zovo Pro window after the free try has a direct card button: "Pay USD 19 by card". It opens the USD 19 card page. "See details" opens the Zovo Pro page on license.zovo.one, as before. The window still opens only when you click a Pro tool whose free try is used.
- The window also says: "Free features stay free. USD 19 once funds the Pro tools." It shows how many decks you opened with PPTX Viewer. Only your computer keeps that count. No data goes out.
- No price change. Free features stay free. Each Pro tool still has 1 free try. Nothing shows when a file opens.

## 0.5.13 (2026-11-17)

- README: a new "Teams and companies" section. Zovo Pro Team (USD 59 once, a team of 5) is the company licence. Commercial use is allowed, the key works offline, and you can ask for an invoice with your tax ID.
- No code change. Prices, the free try and the free features are unchanged. Nothing new shows on open.

## 0.5.12 (2026-11-16)

- Right after you use the free try of a Zovo Pro tool, the Pro tools row in the viewer shows one line: "You used your free try of <tool> on <file>. Zovo Pro keeps it on, USD 19 once. See Zovo Pro". It is a line in the row, not a popup. The row's close button hides it.
- The status bar item names a Pro tool you have not tried yet, for example "<tool>: 1 free try". When every free try is used, it says "Pro tools" again.
- The Zovo Pro window after the free try is shorter. It names the tool and the file of your free try, and its first button is "See Zovo Pro (USD 19 once)". That button opens the same Zovo Pro page on license.zovo.one as before.
- "Zovo Pro, USD 19" in the viewer footer opens that Zovo Pro page directly. The "Zovo Pro" tab still opens from the Command Palette.
- No price change. Free features stay free. Each Pro tool still has 1 free try. Nothing shows when a file opens.

## 0.5.11 (2026-11-15)

- "Get Zovo Pro" in the Pro tools row and in the status bar Pro tools list now opens the Zovo Pro buy page on license.zovo.one directly, the same page the Pro panel's "Pay by card" opens. The "Zovo Pro" tab still opens from the Command Palette. Nothing opens unless you click.
- Command Palette: "Get Zovo Pro (USD 19 once, all Zovo extensions)", without a count of extensions.
- No price change. Free features stay free; each Pro tool still has 1 free try.

## 0.5.10 (2026-11-15)

- New Pro tool: Notes Pages and Handouts (PDF), with 1 free try. It saves the deck as one PDF to print or send: notes pages (each slide with its speaker notes under it, long notes go on to the next page) or handouts with 2, 3 (with lines for writing) or 6 slides per page. The notes are real text you can search and copy. Each page has the deck name, the date, and the slide and page numbers. Notes in a script the PDF font does not have (Greek, Cyrillic, Chinese and others) are drawn as a picture, and the message says which slides. Find it in the Export menu, the Pro tools row, the Command Palette and the Explorer right-click menu.
- New setting `pptxViewer.handoutPaper`: A4, Letter, or auto.
- New Pro tool: Presenter View, with 1 free try. A second panel beside the deck shows the current slide, the next slide, the speaker notes in large text, the elapsed time and the clock. It follows Present on the deck tab and moves it, and can go to its own window. When you close it, copy the time spent on each slide as a Markdown table.
- Export the deck as PDF, the free Present mode and every other free feature are unchanged. Prices are unchanged. Nothing new shows on open.

## 0.5.9 (2026-11-15)

- Pro tools now have 1 free try each (it was 3). The first use of a Pro tool runs in full; the next use opens its Pro window, only after your click. If you already used a tool before this update, its next use opens the Pro window too. Keys and Pro stay as they are, and nothing that is free became Pro.
- The Pro window, the Pro tools row, the Export menu, the "Zovo Pro Tools" list and the Zovo Pro tab now say "1 free try", "0 tries left" or "no free tries left".
- Prices and free features are unchanged. Nothing new shows on open.

## 0.5.8 (2026-11-14)

- After paying by card, "Open in VS Code" on the license page turns Zovo Pro on here in one click, with one message. VS Code asks first whether PPTX Viewer may open the link. A link with a broken or wrong key changes nothing and shows one error. "Copy key" and "Enter a key" still work.
- The window of a Pro tool with no free tries left starts with one line on what Zovo Pro is (one key, every Zovo extension, for life, USD 19 once), shows how many free tries you used of each other Pro tool ("1 of 3 free tries used"), and ends with the name the card page shows (BeLikeNative, our payments account).
- Its "Pay by card (USD 19)" button now opens the Zovo Pro page on license.zovo.one at once. "Get Zovo Pro" elsewhere still opens the Zovo Pro tab first; its "Pay by card" button now sits right under the price.
- New button in that window only: "Not now (tell us why)". It opens a page where you can pick a reason in one click. Cancel still just closes the window.
- The Zovo Pro page opens in your VS Code display language when it has that language.

Prices and free features are unchanged. Nothing new shows on open.

## 0.5.7 (2026-11-13)

- New Pro tool: Deck Check. It lists what to fix before you send a deck or present it on another computer: fonts that are not installed here, not embedded or not part of Office, reviewer comments, placeholder text ("Lorem ipsum", "TODO", "[Insert ...]"), hidden slides, pictures without alt text, slides without a title, shapes off the slide, links to local files, linked media, pictures over 2 MB, macros and the author fields. The report opens next to the deck with buttons to each slide, and saves as HTML, Markdown or CSV.
- New Pro tool: Read Aloud. It reads the slides, the speaker notes or both from the current slide with your computer's voices, and moves the viewer to each slide as it reads. Pause, Resume and Stop are in a small bar; Esc stops. New settings `pptxViewer.readAloudVoice` and `pptxViewer.readAloudRate`.
- New Pro tool: Deck to Markdown with Pictures. One deck to a `.md` file with its pictures in a folder next to it, linked under each slide's heading with their alt text, and if you like a picture of each slide. It never writes into an images folder that already has files. It uses the free tries of "Decks to Markdown" (the folder converter's new name), one per run.
- All three are in the Export menu, the Pro tools row, the Command Palette ("PPTX Viewer Pro") and the Explorer right-click menu ("Zovo Pro: Deck Check", "Zovo Pro: Read Aloud", "Zovo Pro: Deck to Markdown with Pictures"), with 3 free tries each like the other Pro tools. A try counts only when the report shows, a voice starts or the Markdown file is written. Everything free stays free.

## 0.5.6 (2026-11-13)

- "Get Zovo Pro" now opens a short "Zovo Pro" tab in VS Code first, before any web page. It lists the Pro tools of this extension with one line each and the free tries you have left, the price and the team price, how the key arrives, and who sells it. "Pay by card" and "Other ways (GitHub Sponsors, PayPal)" are on that tab. It opens only when you click Get Zovo Pro, never by itself.
- New command "Zovo Pro: Enter a key", for the key from the card page.
- New Marketplace name: "PPTX Viewer, PowerPoint Viewer" (was "PPTX Viewer & PowerPoint Preview, PPT Presentation Slideshow"), with a new short description and search keywords. Nothing else about the extension changed.

## 0.5.5 (2026-11-12)

- "Pro tools" in the status bar while a deck is open in the viewer and its tab is the active one. A click opens a short list of the Pro tools with their free tries left ("3 free tries", "2 tries left"), then "Get Zovo Pro". Nothing opens by itself. The item is not there on other tabs, when Zovo Pro is on, when "Show Pro Features" is off, or after × on the Pro tools row. Right-click the status bar to hide it for good.
- The README opens with one line on what it does, a short recording of the extension in VS Code, what is free, and the Zovo Pro line (same price). The old opening text follows under "More about it".

## 0.5.4 (2026-11-12)

### Compare Two Decks

- New Pro tool: Compare Two Decks. Right-click a deck in the Explorer and pick "Zovo Pro: Compare Two Decks", pick "Compare two decks" in the Export menu, or run "PPTX Viewer Pro: Compare Two Decks (Pro)...". Compare with another deck, or with the last committed version when the deck is in a Git repository, has changes and the workspace is trusted. Two decks selected in the Explorer are compared right away, the older file first.
- The slides are lined up by title and text, so inserted, deleted and moved slides are found. For each slide that stays, the report shows changed titles, body text word by word with deleted words struck through, speaker notes, tables, swapped pictures and layout changes.
- The report opens in a tab next to the deck. "Open slide N" jumps to that slide in the viewer. Save the report as HTML, or the change list as CSV or Markdown.
- It has 3 free tries like the other Pro tools. A try counts only when the report shows: Escape, Cancel, identical decks and a broken or password-protected file use none.

### Pro tools row, menus and prices

- A small "Pro tools" row under the toolbar: Export Slides as PNG, Export Deck as PDF, Compare Two Decks and Compress Deck, each with its free tries left ("3 free tries", "2 tries left"), then "Get Zovo Pro". It sits above the slides, never over them, and hides while you present. Click × to hide it until VS Code restarts. It does not show when Zovo Pro is on or when "Show Pro Features" is off.
- Explorer right-click on a deck: the Pro entries are now named "Zovo Pro: Export Slides as PNG", "Zovo Pro: Export Deck as PDF", "Zovo Pro: Compress Deck" and "Zovo Pro: Compare Two Decks".
- The README and the GitHub Sponsors reply name only the Zovo Pro prices (USD 19, team USD 59).

## 0.5.3 (2026-11-11)

### Explorer and Command Palette

- Right-click a `.pptx`, `.pptm`, `.ppsx` or `.potx` file in the Explorer for "Export Slides as PNG (Pro)..." and "Export Deck as PDF (Pro)...". The deck opens in the viewer and the export runs there. With several decks selected, each one is exported in turn.
- The folder entry is now called "Convert Decks to Markdown (Pro)...". "Compress Deck" stays in the Explorer menu, and "Open with PPTX Slide Viewer" stays first.
- The Pro tools are in the "PPTX Viewer Pro" group of the Command Palette, and the exports work there without a deck open: they ask for one.

### Free tries and buy links

- A free try is used only after the file is written. Escape or Cancel uses none.
- The Export, Markdown and Compress Deck picks end with "Get Zovo Pro now, USD 19 once (card, no account)". It is not shown once you have Zovo Pro.
- The Zovo Pro link now offers card payment first.

### README and rating

- README: the first screen is now one line on what the viewer does, the screenshot, then what Zovo Pro adds.
- The rating ask now waits until your second file, 30 minutes or more after the first, and never shows when a window opens.

## 0.5.2 (2026-11-10)

- New Zovo Pro tool: Compress Deck. It saves a smaller copy of a deck, `deck (compressed).pptx`, next to it. The original is never changed.
- Each photo is made as small as the largest place it fills on a slide, for Screen (150 ppi), Email (96 ppi) or Print (220 ppi), and saved as JPEG at quality 82. Pictures with transparency stay PNG. A large PNG photo with no transparency may become a JPEG.
- Media files that no slide uses are removed, and a file stored twice is kept once. EMF, WMF, SVG, GIF, video and audio stay as they are.
- The message shows the size before and after, with Open, Reveal and Show Details. Show Details lists each picture. Cancel stops it and writes no file.
- It is in the Export (Pro) menu, the Command Palette and the Explorer menu of `.pptx` files. It works 3 times for free, like the other Pro tools. Nothing that was free changed.

## 0.5.1 (2026-11-10)

### Links to other Zovo extensions

- "More free viewers" now starts with the Zovo extensions most related to this one. Picking one opens its Marketplace page, where you choose to install it.
- The walkthrough ends with a step that links free Zovo extensions for the files that often come with this one. A link opens the extension page; nothing installs on its own.

### Zovo Pro

- The footer link "Zovo Pro, USD 19" and the Marketplace Sponsor button open the Zovo Pro tier (USD 19 once, for every Zovo extension) instead of the general GitHub Sponsors page.
- The Zovo Pro commands share one "Zovo Pro" group in the Command Palette, with the same names in every Zovo extension: "Get Zovo Pro (USD 19 once, all 22 Zovo extensions)", "Pay for Zovo Pro with PayPal", "I already paid: activate with GitHub Sponsors", "Enter Zovo Pro license key" and "Remove Zovo Pro from this editor".
- The Zovo Pro window is shorter and has 4 buttons: "Get Zovo Pro, USD 19", "Pay with PayPal", "I already paid" (activate with GitHub Sponsors or a license key) and Cancel. It names the other PPTX Pro exports and says that Pro covers all 22 Zovo extensions.
- One activation for all Zovo extensions on this computer: after you activate Zovo Pro here, the other Zovo extensions that have this license update find it without a second sign-in or key. The file `~/.zovo/pro.json` holds the key or the GitHub Sponsors result, never a sign-in token.

Nothing else changed: viewing, Present, notes, search, one slide as PNG, Copy as Markdown and the 3 free tries of each Pro export work as before. No popup on open.

## 0.5.0 (2026-11-09)

- New, optional Zovo Pro exports: all slides as PNG files, the deck as one PDF, and every deck in a folder to Markdown with speaker notes (one file per deck or one for all). Each works 3 times on your computer for free. Zovo Pro is USD 19 once and covers every Zovo viewer.
- An Export button in the toolbar and "Convert Decks in a Folder to Markdown with Notes (Pro)" on folders in the Explorer. `pptxViewer.showProFeatures` set to `false` hides them.
- Nothing that was free changed: viewing, Present, notes, search, one slide as PNG and Copy as Markdown work as before. No popup on open.

## 0.4.4 (2026-11-09)

### Rating question

- The rating question comes after 2 files that opened without an error in 2 sessions at least 4 hours apart (was 3 files on 2 calendar days). It still never shows after an error, at most twice in all, and the setting turns it off.
- "Rate it" in the rating question and the Rate link in the viewer footer now open the review page of the store your editor installs from: the Visual Studio Marketplace in VS Code, Open VSX in Cursor, Windsurf, VSCodium and other editors that use Open VSX. Before, they always opened the Marketplace.
- A window that stays open for days now counts a file opened 4 hours or more after its first one as a new session for the rating question.

### Footer and README

- The viewer footer now starts with Rate, then More free viewers, Sponsor, PayPal and Hide.
- PayPal is now in the footer links and in the README "Support Zovo" section, next to GitHub Sponsors. Both are optional; the viewer works the same without them.
- README: a short "Free and Zovo Pro" note. This viewer stays free and complete; nothing in it becomes paid.

Nothing else changed: files open and look the same.

## 0.4.1 (2026-11-08)

- The Marketplace name is now "PPTX Viewer & PowerPoint Preview, PPT Presentation Slideshow" (was "PPTX Viewer & PPT Viewer, PowerPoint Viewer & Slideshow"), so more searches find it. The extension ID, settings and commands stay the same.
- The short description now starts with what the name does not say: free, offline, no LibreOffice, and you can present with notes.
- A brighter icon with the file type on it, easier to spot in the Extensions view. No change to how files open or look.

## 0.4.0 (2026-11-08)

### Drawing

- Slides look closer to PowerPoint. Body text now takes its size, bullets and spacing from the slide master. Before, bullets in decks made with python-pptx and similar tools were drawn at 18 pt instead of 32 pt, without bullet marks and too low on the slide.
- Text uses the deck's own fonts, including theme fonts such as Calibri and Aptos. A font that is not installed is replaced by a close match instead of the editor's UI font, and Latin text is no longer squeezed together.
- A content placeholder that shares a number with the master's date box (the right column of a two-column slide, for example) is no longer drawn grey, small and centred.
- SmartArt saved by PowerPoint is drawn, and the "cannot draw SmartArt" message shows only for SmartArt saved without a drawn copy.
- Shapes with broken outlines no longer fill the developer console with errors.

### Copy and live reload

- Copy a slide as a PNG picture, or Shift+click to save it as a `.png` file ("PPTX: Copy Slide as PNG Picture", "PPTX: Save Slide as PNG…").
- Live reload also catches decks saved by other programs, such as a script or an AI agent, within about a second.

### Large and broken files

- Slides are drawn when they are first shown, so the first slide of a long deck appears sooner, and one slide that cannot be drawn shows its text with a note instead of stopping the whole deck.
- An empty file says "This file is empty (0 bytes)". When a file cannot be opened, the slide number box reads "– / –" and the slide buttons, Present, search and copy are greyed out.
- A deck whose slide XML is larger than 16 MB when unpacked (in all, 96 MB) is shown as text only, with a note. Before, a 1 MB file built this way made the slide renderer use more than 10 GB of memory. Real decks have far less XML than this (under 3 MB in all in our tests).
- Decks up to 300 MB open without asking (was 150 MB). A public 197 MB deck shows its first slide in about 5 seconds.

### Toolbar, listing name and rating

- "Fit" leaves room for the message above a slide, so the slide no longer gets scroll bars. The copy buttons sit in one "Copy: Markdown, PNG, All" group, and the toolbar stays on one row in a normal window.
- The Marketplace name is now "PPTX Viewer & PPT Viewer, PowerPoint Viewer & Slideshow". The extension ID, settings and commands stay the same.
- The rating question now comes after 3 files that opened without an error on 2 different days, and never after an error. "Later" asks one more time after 7 days, "No thanks" ends it, and it never asks more than 2 times. `pptxViewer.askForRating: false` turns it off.

## 0.3.0 (2026-11-07)

- Present. The "Present" button (or "PPTX: Present Slides (Full Screen)") shows one slide at a time on a black screen, fitted to the window. Arrow keys, Space, Page Up and Page Down or a click move between slides, and Esc ends it. VS Code goes to Zen Mode (full screen, no side bars) while you present and comes back when you press Esc. Turn that off with `pptxViewer.presentFullScreen`.
- Old PowerPoint 97-2003 files (`.ppt`, `.pps`, `.pot`) open as text: slide titles, slide text, text boxes and speaker notes, in slide order, with search, the outline and Copy as Markdown. A line at the top says that pictures, shapes and layout are not shown. No LibreOffice or other app is needed.
- A `.pptx` deck saved with a `.ppt` name opens as a normal deck. A file that is damaged, protected with a password, or not PowerPoint at all shows a message with an "Open in Default App" button instead of an empty page.

## 0.2.4 (2026-11-07)

- "More free viewers" now starts with the Zovo extensions most related to this one. Picking one opens its Marketplace page, where you choose to install it.
- The README has a "Support Zovo" section with GitHub Sponsors and the developer's GitHub profile, and "More tools by Zovo" lists related extensions.

## 0.2.3 (2026-11-07)

- The footer under the viewer has a "Rate" link next to Sponsor and More free viewers. It opens the review page of this extension on the Marketplace. Nothing pops up and nothing asks you for a rating. "Hide" still hides the whole line.
- Marketplace search keywords updated.

## 0.2.2 (2026-11-07)

- The "More free viewers" list and the README list now show the 15 Zovo extensions on the Marketplace under their current names, and 12 that are coming soon.
- Extensions for related files now come first, starting with DOCX Viewer & Word Viewer with Dark Mode and CSV Viewer, Excel Viewer & Parquet Viewer.

## 0.2.1 (2026-11-07)

- The Marketplace name is now "PPTX Viewer & PowerPoint Viewer", so a search for PowerPoint viewer finds it. The extension ID, settings and commands stay the same.

## 0.2.0 (2026-11-06)

- Zoom. The toolbar has `-` and `+` buttons and a zoom list with Fit slide, Fit width and sizes from 50% to 400%. `Ctrl` or `Cmd` with the mouse wheel zooms around the mouse, and so does a trackpad pinch. `+`, `-` and `0` work in the viewer, and `Ctrl+=` and `Ctrl+-` (`Cmd` on macOS) too. A zoomed slide scrolls.
- Scroll view. The "Scroll" button shows every slide in one column, like a document. The slide in view becomes the current one, and the thumbnails, slide number and notes follow it. Slides are drawn only as they come near the view.
- Each file keeps its last view and zoom in the workspace. New settings `pptxViewer.defaultView` and `pptxViewer.defaultZoom` set how a deck opens the first time.
- New commands "PPTX: Zoom In", "Zoom Out", "Zoom to Fit Slide", "Zoom to Fit Width", "Zoom to 100%" and "Toggle Scroll View (All Slides in One Column)".
- The toolbar wraps onto a second line in a narrow editor, so no button is cut off.

## 0.1.4 (2026-11-06)

- The Marketplace page now starts with a screenshot of a real VS Code window with slides, thumbnails and speaker notes, and a short GIF of moving between slides and searching. Both were made from generated sample files. The images load from the GitHub repo and are not packed into the extension, so the download size stays the same.

## 0.1.3 (2026-11-06)

- A small line at the bottom right of the viewer has two links, "Sponsor" (GitHub Sponsors) and "More free viewers". The new setting `pptxViewer.showSupportLinks` (default `true`) hides it, and so does the "Hide" link next to them. There is no popup, and nothing is sent anywhere.
- New commands "PPTX: Support the developer" and "PPTX: More free viewers". The second one lists the other Zovo extensions and installs only the one you pick. Ones that are not on the Marketplace yet open their GitHub page.
- The listing gets a Sponsor button. The README has a short Support section and lists all Zovo extensions.

## 0.1.2 (2026-11-06)

- PPTX Viewer asks one time for a Marketplace rating. It counts each success (an opened deck). After 5 of them, and no sooner than 2 days after the first, it shows a small message with "Rate it", "Later" and "Don't ask again". "Later" waits for 20 more, at most two more times. It never shows in your first session, more than once per session, when the window is not focused, or in a remote or untrusted workspace.
- New setting `pptxViewer.askForRating` (default `true`) turns it off. Nothing is sent anywhere; "Rate it" only opens the review page in your browser.

## 0.1.1 (2026-11-06)

- Listing only, no change to the extension. The display name is now "PPTX Viewer for PowerPoint Slides" and the description is one sentence, so the listing uses the words people search for (powerpoint (42), pptx (7)).
- The 30 keywords start with the most searched terms.
- The README ends with links to the other Zovo extensions.

## 0.1.0

- First release. It opens .pptx, .ppsx, .potx and .pptm decks as slides with thumbnails.
- Speaker notes under each slide, a text outline, and search across titles, text, tables and notes.
- Copy the current slide or the whole deck as Markdown.
- Clear notice on slides with SmartArt, video, audio, embedded objects or charts.
- Size limit with "Open anyway", and a text-only mode for very large decks.
