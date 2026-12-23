<img src="docs/icon.png" width="128" alt="Omnifolio icon">

# Omnifolio

*Every file, one folio.*

**[Download for Mac](https://github.com/Yoovanshu/Omnifolio/releases/latest)** (Apple silicon, macOS 14 or later, free)

Omnifolio is a small native macOS app (SwiftUI) that turns Word documents, PowerPoint slides and photos into PDFs that are ready to send around: selectable text, clickable links and contents pages, bookmarks, and the document's own page size. It can also convert to Word, PowerPoint or images, and merge files of different types into one. It needs no Microsoft Office: the conversion engine (LibreOffice) is bundled inside the app, text in photos and scans is read by macOS itself, and everything works offline.

- **Drag and drop** files onto the window or the Dock icon, use *Open With*, or click the drop zone (⌘O). Several files at once are fine, and one bad file never hides the others' results.
- **Input**: Word (`.docx .doc .docm .dotx .dotm .dot .rtf .odt`), PowerPoint (`.pptx .ppt .pptm .ppsx .pps .potx .odp` and variants), photos (HEIC, JPEG, PNG, TIFF, WebP and anything else macOS can open) and PDF.
- **Convert to**: PDF, Word, PowerPoint or images (JPEG, 200 dpi), for every kind of input.
- **Merge**: tick *Merge*, add files of any kind, and put them in order by dragging the rows or with the arrows. Each document can have its own page range. Everything becomes one PDF, Word file, presentation or tall image, or choose *Same as originals* to join each type in its own format. Files convert in the background while you arrange them, so merging itself takes a moment. In a merged PDF every file gets a bookmark, and links and bookmarks inside the files are kept.
- **Selectable text everywhere**: photos, scans and picture-only pages get an invisible text layer. Pages look exactly the same.
- **Private**: location and camera details in photos are not copied into the results.
- **Layout**: page size, margins and scaling come straight from the document. Tracked-change balloons never shrink the page.
- **Made for screen reading**: web, email and in-document links work; headings become PDF bookmarks; the PDF is tagged for accessibility and keeps the document title. A contents page that Word saved *without* links is still made clickable, and looks exactly as before.
- **Contents lists Word fills in on opening**: some programs save only the instruction for a contents list and leave Word to fill it in when the file opens. The app fills such an empty list in from the headings (page numbers match Word's), and leaves lists that already have entries exactly as saved.
- **Custom pages**: switch to *Custom* and type e.g. `1-3, 5, 8-` (`8-` means "8 to the end"). The output is named `Name (p1-3,5,8-12).pdf`. Links to pages that were cut are dropped; links between kept pages keep working.
- **Speed**: the engine stays warm in the background, and a batch of three or more documents uses a second one. A typical document takes about a second or less; the first file after launch waits at most a few seconds. Right after installing, macOS needs a minute or so, once, to set up text recognition; it starts when the app opens, and only photos, scans and picture-only pages wait for it.
- PDFs are saved next to the original (or in Downloads if that folder is read-only) and never overwrite an existing file unless *Replace existing PDFs* is on. The ✕ clears a result.
- Options (⚙): open the PDF when done, replace existing PDFs, keep the window on top. *Omnifolio › Test Conversion Engine…* runs a built-in document through the whole pipeline.

## Install

1. Download the `.dmg` from the [latest release](https://github.com/Yoovanshu/Omnifolio/releases/latest), open it, and drag Omnifolio to Applications.
2. Open Omnifolio. The first time, macOS blocks it, because the app isn't notarized by Apple (that needs a paid developer account).
3. Open **System Settings › Privacy & Security**, scroll down and click **Open Anyway**. That's needed only once.

It needs a Mac with an Apple chip (M1 or newer) and macOS 14 or later. No other software.

## Build

```bash
tools/fetch-engine.sh arm64     # once per architecture: download, verify, trim and sign LibreOffice
tools/fetch-engine.sh x86_64    # (Intel Macs)
./build.sh                      # builds build/AppleSilicon and build/Intel .app + .dmg
```

Needs only the Xcode Command Line Tools. `NO_DMG=1 ./build.sh arm64` builds just the app, for quick tests.

## Known limits

These come from LibreOffice, the engine that does the converting:
- A picture that is itself a link (say, a logo linking to a website) loses that link in the PDF. Text links, and links Word attaches to pictures in its newer way, work.
- Fonts with no free equivalent (Aptos, Segoe UI, Consolas, Garamond, Century Gothic…) are replaced by a similar one, so line and page breaks can shift slightly. Calibri and Cambria are matched exactly.
- A custom page range can fail on a document that restarts its page numbering partway (roman numerals, then 1); "All pages" always works.
- PDF and photos to Word rebuild the text (headings, lists, tables), not the exact layout. PowerPoint to Word gives a flowing document, not a picture of each slide. Word and PDF to PowerPoint keep the look of each page, as one slide per page.
- When Word files are merged as Word, the first file's compatibility settings apply to all, so later files can break lines and pages slightly differently.
- In PDF to Word, a symbol the PDF takes from a different font (such as ₹) can land at the end of its line.
- Text recognition reads the Mac's own languages first and detects others when the result looks poor. Handwriting is hit and miss.
- On an Intel Mac, nothing is translated. (On an Apple Silicon Mac, the Intel build runs through Rosetta and its first file is slow.)

## Built to keep working

- The engine is a fixed, bundled LibreOffice release (`tools/fetch-engine.sh` pins the version and checks the publisher's checksum). Updates to macOS, Word or LibreOffice elsewhere can't change how documents convert.
- Only long-supported public APIs are used. No Apple Events, no private APIs, no access to other apps' data, no permission prompts.
- Nothing is written inside the app, so its code signature stays valid. The engine's settings live in `~/Library/Application Support/Omnifolio`; its log is `~/Library/Logs/Omnifolio/engine.log`.
- The engine looks after itself: a crashed or stuck engine is replaced and the job retried once; if the warm engine can't be used at all, a one-off conversion takes over; every request has a timeout; it stops after 15 idle minutes to free memory.
- A document that carries its own fonts can't affect the next one: the engine is replaced right after it, so a file looks the same whatever was converted before.
- Files that aren't what they claim to be (empty, damaged, locked, wrong extension) get a clear message instead of a garbage PDF.

## How it works

`Sources/ConversionEngine.swift` and `Sources/EngineServer.swift` run `Resources/lo_server.py` under LibreOffice's own Python. It keeps one headless LibreOffice open and answers JSON requests (`load`, `export`, `save`, `extract` and a few more). Before exporting it links any plain-text contents lines to their headings inside the document, so the PDF's links are written natively. Custom page ranges use the engine's own page-range export. `tools/sign-bundle.py` re-signs the embedded engine inside-out (this also removes a launch restriction LibreOffice puts on its Python helper), and `tools/trim-lo.py` removes everything the app doesn't need.

`Sources/Converter.swift` picks the route for each pair of formats and `Sources/ConversionQueue.swift` runs the batch or the merge list. `PhotoTools.swift`, `TextRecognizer.swift` and `PageImages.swift` handle photos, text recognition (Apple's Vision) and page pictures. Three small Python tools, using only the standard library, do the file surgery: `ooxml_build.py` writes Word and PowerPoint files, `ooxml_merge.py` joins them, and `pdf_tools.py` joins PDFs and adds text layers without redrawing any page.

## License

Omnifolio is free to use, for personal and commercial work, but it is not open source: © 2026 Yoovanshu, all rights reserved. You can read the code and share the original app, but not sell it, publish modified versions or reuse the code without permission. See [LICENSE](LICENSE).

The app contains LibreOffice 26.2.6.3, with unneeded parts removed. LibreOffice is licensed under the Mozilla Public License 2.0, and some of its components and fonts have other open licenses. Their license texts ship inside the app (`Contents/Resources/LibreOffice.app/Contents/Resources/LICENSE*`, `NOTICE`), and the source code is available from [The Document Foundation](https://downloadarchive.documentfoundation.org/libreoffice/old/26.2.6.3/src/). Omnifolio is not affiliated with The Document Foundation, Microsoft or Apple.
