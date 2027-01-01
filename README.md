# Paperdesk

Opens, edits and saves Word, Excel, PowerPoint, CSV, PDF, Markdown, text and code files. It runs in the browser, installs on Android and desktop, and works offline. Files never leave the device: there is no server.

## Run it

```
python -m http.server 8000
```

Open http://localhost:8000. Any static host works: there is no build step.

To put it online with GitHub Pages: **Settings > Pages > Deploy from a branch > main / (root)**. On a free GitHub plan the repository has to be public for this.

## Install on Android

Open the hosted address in Chrome, then **menu > Add to Home screen > Install**. After that, Paperdesk appears in Android's Share menu for documents. Installing needs HTTPS, which GitHub Pages provides.

## What each editor does

| Type | Edits | Kept but not shown | Not supported yet |
|---|---|---|---|
| Word `.docx` | Text, styles, size, colour, lists, alignment, pictures, tables, find and replace | Headers, footers, comments, page setup | Page-accurate layout, editing headers |
| Excel `.xlsx` | Cells, formulas, formats, colours, new sheets, CSV export | Charts, pivots, validation, conditional formats | Inserting or deleting rows, sorting, newer functions such as XLOOKUP |
| PowerPoint `.pptx` | Text, formatting, text boxes, pictures, moving and resizing, add, copy, reorder and delete slides, present | Animations, transitions, notes, charts, SmartArt | Showing charts and SmartArt, editing notes or the slide master |
| CSV | Cells, save as Excel | | |
| PDF | Add text, draw or sign, highlight, white out, fill forms, rotate, reorder, delete and merge pages | | Rewriting the existing text |
| Text, code | Syntax colours, Markdown preview, find and replace | | |

White out only covers content. The text underneath stays in the PDF, so don't use it for redaction. Password-protected files, `.doc`, `.xls` and `.ppt` are not supported.

## Code

| File | Purpose |
|---|---|
| `app.js` | Opening, saving, recent files, toolbar |
| `word.js`, `sheet.js`, `slides.js`, `pdfedit.js`, `text.js` | One editor each |
| `sw.js`, `manifest.webmanifest` | Install, offline use, Android Share menu |
| `lib/` | Third-party libraries with their licences |
| `tests/` | Browser test and sample files |

Word, Excel and PowerPoint files are edited in their own XML, so parts you don't touch are written back unchanged. To add a file type, register `App.editors.<kind>` and map its extension in `kindOf` in `app.js`. Bump `VERSION` in `sw.js` when you change any file.
