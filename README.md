# OfficeMate — Office suite for Android

Word, Excel, PowerPoint and PDF in one offline Android app. No account, no uploads: every file stays on the phone.

## Install the APK on your phone
1. Copy `OfficeMate-1.0.0-debug.apk` to your phone (WhatsApp to yourself, USB, Google Drive…).
2. Tap it. Android will ask to allow installs from that app (Files / Chrome / WhatsApp). Allow it once.
3. Open **OfficeMate**. PDF and Office files in your file manager now also show **Open with → OfficeMate**.

This is a *debug* build. It installs and runs normally, but you need a signed *release* build for the Play Store (see below).

## Features (v1.0)

**Home & files**
- Create Document / Sheet / Slides / PDF, 13 built-in templates (resume, letter, daily work report, meeting notes, invoice, budget, task tracker, attendance, pitch deck, project update, training)
- Recent files with search, filters (Docs / Sheets / Slides / PDFs / Starred), rename, copy, star, share, save to phone
- "Open with OfficeMate" and "Share to OfficeMate" from other apps
- Auto-save, light / dark / auto theme, Android back button support
- Saved files go to `Documents/OfficeMate`

**Word (.docx, .txt, .html, .md)**
- Fonts, sizes, bold/italic/underline/strike, colours, highlight, headings, quotes, alignment, line spacing, bullets, numbering, indent, super/subscript
- Pictures (tap to resize/align), tables (add/delete rows & columns, shading), links, checklists, page breaks, date/time, symbols
- Page setup (A4/Letter/Legal/A5, portrait/landscape, margins), page view or phone reflow view, zoom
- Find & replace, word count, read mode, change case, spell check
- Saves real .docx; exports PDF, TXT and HTML; print

**Excel (.xlsx, .xls, .csv, .ods, .tsv)**
- 70+ functions: SUM, AVERAGE, IF, IFS, IFERROR, VLOOKUP, HLOOKUP, XLOOKUP, INDEX/MATCH, SUMIF(S), COUNTIF(S), AVERAGEIF, ROUND, TEXT, CONCAT, TEXTJOIN, LEFT/RIGHT/MID, DATE/TODAY/NOW/EDATE/NETWORKDAYS, PMT/FV, MEDIAN, STDEV, RANK and more; cross-sheet references; circular-reference detection
- Formula bar; tap cells while typing a formula to insert references
- Bold/italic/underline, size, text & fill colour, alignment, wrap, number formats (₹, $, %, date, time, decimals)
- Insert/delete rows & columns (formulas update), sort, filter, find & replace, fill down/right, remove duplicates, text-to-columns, AutoSum, freeze top row/first column, column widths
- Multiple sheets (add, rename, duplicate, move, delete), cut/copy/paste (formulas shift), undo/redo, live Sum/Avg/Count of the selection
- Charts: column, bar, line, area, pie, doughnut; save as image
- Saves .xlsx with formulas, cached values and formatting; exports CSV and PDF

**PowerPoint (.pptx)**
- Slide layouts (title, title+content, two content, section, picture+caption, blank), 9 themes, backgrounds
- Text boxes, pictures, 8 shapes, tables; drag, resize, rotate (with snapping), fill/outline, opacity, layer order, duplicate
- Slide sorter strip (duplicate, move, hide, delete), speaker notes
- Full-screen presenting with swipe/tap and keyboard control
- Saves real .pptx (opens in PowerPoint and Google Slides); exports PDF and slide images

**PDF**
- Fast viewer: lazy page rendering, pinch & button zoom, search, go to page, night mode, document info, password-protected files
- Annotate: pen, highlighter, text (incl. Hindi/Marathi), signature (saved for reuse), image stamp, eraser, undo; saved into the PDF
- 16 tools: merge, split, images→PDF, camera scan→PDF, rotate, delete, reorder (thumbnails), extract, watermark, page numbers, compress, PDF→images, PDF→Word, Word/Excel/PowerPoint→PDF, sign, edit info

## Known limitations (honest list for v1)
- Word, sheet and slide → PDF export renders pages as images, so the text in those PDFs can't be selected or searched. A text-based PDF engine would be the next upgrade.
- .docx import keeps structure, bold/italic, lists, tables and images, but not every font size or colour from complex documents. Track changes, comments, headers/footers and footnotes aren't supported yet.
- .xlsx: merged cells, conditional formatting, data validation, pivot tables and charts embedded in the file aren't preserved.
- .pptx: animations, transitions, SmartArt, embedded charts/video and gradient fills aren't imported.
- Old binary .doc and .ppt files aren't supported (.xls is).
- No cloud sync or real-time collaboration.

## In-app updates
The app checks `update/latest.json` in this repository (raw.githubusercontent.com) when it starts and when it comes back to the foreground (at most every 30 minutes), downloads only the files that changed, and asks to restart. If a new version fails to start, the app goes back to the previous one by itself.

To publish an update:
1. Raise `version` in `package.json` (for example 1.2.0 → 1.2.1).
2. `npm run publish-update -- "What's new in one line"` → builds and writes `update/v<version>/` and `update/latest.json`.
3. Commit and push to `main`. Phones get the update the next time OfficeMate is opened online.

Web code (design, editors, fixes) can be updated this way. Changes to native Android parts (new permissions or plugins) need a new APK: set `minApk` and `apkUrl` in `update/latest.json` and the app will ask users to download it. Old `update/v*` folders can be deleted once nobody uses that version.

## Build from source
Requirements: Node 20+, JDK 21, Android SDK (platform 35, build-tools 35).
```bash
npm install
npm run build              # web app → dist/
npx cap sync android       # copy into the Android project
cd android && ./gradlew assembleDebug        # → app/build/outputs/apk/debug/app-debug.apk
```
Run in a desktop browser for quick UI work: `npm run dev`.

### Release build for the Play Store
```bash
keytool -genkey -v -keystore officemate.jks -alias officemate -keyalg RSA -keysize 2048 -validity 10000
```
Add a `signingConfigs.release` block in `android/app/build.gradle` pointing to that keystore, then run `./gradlew bundleRelease` and upload the `.aab` to the Play Console. Keep the keystore and its passwords safe: you need the same key for every future update.

Change the package ID (`com.officemate.app`) in `capacitor.config.json` and `android/app/build.gradle` before the first Play Store upload if you want your own. The name "OfficeMate" may already be in use on the Play Store, so check before publishing.

## Project layout
```
src/main.js              home, recents, tools tab, settings, Android intents
src/core/                storage (IndexedDB), file I/O & sharing, UI kit, pdf.js loader
src/editors/word.js      document editor   + docx-export.js (HTML → .docx)
src/editors/excel.js     spreadsheet editor + formula.js (formula engine)
src/editors/ppt.js       presentation editor (PPTX import/export)
src/editors/pdf.js       PDF viewer & annotator
src/tools/pdftools.js    PDF tools
android/                 native Android project (Capacitor 7); FileInfoPlugin.java resolves shared file names
```
Main libraries: Capacitor, pdf.js, pdf-lib, mammoth, docx, SheetJS (xlsx-js-style), PptxGenJS, JSZip, Chart.js, jsPDF, html2canvas, signature_pad, Lucide icons.
