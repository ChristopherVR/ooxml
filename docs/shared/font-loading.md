# Font loading

How the products choose the face for each run of text, when they download one, and how a host or
a reader configures that. The network side is summarised in [PRIVACY.md](../../PRIVACY.md).

## Word, Excel and Visio

These use the same webfont fallback as PowerPoint (below), from the same shared code, but it is
**off unless the host turns it on** with the `googleFonts` option. With it off they use the fonts
the device has and the file embeds. Either way, a family the document names is written first in
the CSS `font-family` list, followed by its verified metric-compatible clone and the substitutes
in `ooxml-core/text` and a generic family, in every place that measures or paints document text:

- **Word** (`<docx-editor>`): `cssFontStack` (`metricFontFamily`) in Print Layout, Draft and Web
  Layout runs, headers, footers and the watermark. Before the first layout, `load()` waits
  (bounded) for the faces the document draws; faces that arrive later relay the pages out.
  The document's embedded fonts (`w:embed*`, `word/fonts/*.odttf`) are de-obfuscated from the package and registered as in-memory `FontFace`s while it is open (no request, nothing stored), and count as available.
  RTF and OpenDocument Text imports (`.odt`, `.ott`, `.fodt`) carry embedded TrueType and OpenType
  faces that allow editable embedding into the generated DOCX. Embedded EOT payloads use
  `mtx-decompressor`. The importer does not follow external font references.
- **Excel** (`<xlsx-editor>`): `workbookFontFamily` (`cssFontFamily`) for cells and rich runs,
  autofit, automatic row heights, shapes and text boxes, Page Layout, print, headers and
  footers. `load()` waits before showing the workbook; faces that arrive later re-measure and
  repaint the grid without changing stored row heights or marking the workbook dirty.
- **Visio** (`<visio-viewer>`): `getSubstituteFontFamily` for shape text, bullets, the in-place
  text editor and the wrap measurement; exported SVG keeps the original family first. A font that is not
  installed is drawn in Calibri or its clone Carlito, as in Visio, so with downloads on Carlito is requested for it
  (`missingAs` of `prepareWebfonts`) unless the catalogue serves the font itself. Helvetica, Times, Courier, MS Sans
  Serif and MS Serif, which Windows browsers take for Arial, Times New Roman and so on, come after Calibri in the
  list unless the host's `fonts` option supplies them. PDF export writes such text as Calibri too, in the font
  supplied for it or the standard Helvetica. `load()` waits before showing the drawing; later faces re-render the page.
  - **Faces of its own** (`src/ui/src/visio/named-faces.ts`). `"<font> (face)"` finds a font that Windows lists under the
    name of one of its styles (Gill Sans Ultra Bold), which a browser knows only as the full name of a face.
    `"<font> (like)"` stands in for a common font of Windows or Office that is missing: Arial, Times New Roman, Courier
    New or a free copy of one of them, in the width of the missing font (`size-adjust`), for the letters that font has. It
    comes after the font itself and after a free copy with the same widths (Carlito, Caladea, Gelasio, Liberation
    Sans Narrow, Selawik). Both have only `local()` sources, so they request nothing. They are added to
    `document.fonts` the first time a drawing names the font and stay there; no other editor names these families. An
    exported SVG carries the same rules in a `<style>`; where a page's Content Security Policy or a sanitizer
    drops it, the text falls back to the rest of the list.
  - **The second font of a text** (`Char.AsianFont`, else `Char.ComplexScriptFont`) comes before Calibri where the first
    one is missing and has no substitutes of its own, as in Visio. Where the first one is there, the letters it lacks come from
    Calibri and not from the second. Which of the two it is is asked again when the fonts of the page change. With
    downloads on, the second font is not requested.

The fonts a file uses are collected by `collectDocxWebfontRuns` (`ooxml-core/docx/layout`),
`collectWorkbookWebfontRuns` (`ooxml-core/xlsx`) and `collectVisioWebfontRuns`
(`ooxml-core/visio`). Word checks for newly used families after formatting edits, including
changes to the document theme or font scheme and applying a local `.thmx` theme. It requests those fonts only when downloads are
enabled. Excel and Visio pick up newly named fonts on the next load.

Why off by default: unlike PowerPoint, which has always downloaded fonts, these products made no
network request at all, and a new request that names fonts to a third party must be chosen by
the host or the user (`AGENTS.md`). The OOXML Office suite turns it on from Settings > Fonts.

## Host font files: the `fonts` option (every product)

A host that holds licensed font files hands them to the editor once, with the same option in
every product: `fonts` on `<docx-editor>`, `<xlsx-editor>`, `<visio-viewer>` and every
PowerPoint binding, and a prop, input or option of each framework binding. Each entry is one of:

- `{ family, data, bold?, italic? }`: the `PdfFontFile` shape `exportDocxPdf` and the PDF
  exports take (`ooxml-core/pdf/write`), with TrueType, OpenType or WOFF bytes;
- a ready `FontFace`;
- `{ family, src, format?, weight?, style? }`: a `blob:`, base64 `data:` or `http(s):` URL the
  host serves (PowerPoint's original form, `ViewerFontSource`).

One shared helper registers them: `createHostFonts` in `ooxml-ui`'s `fonts/host-fonts.ts`. The
reader's File > Options > Custom fonts pane (PowerPoint) and Word's embedded document fonts use
the same face loading. The helper adds the faces to the editor's own document `FontFaceSet`
(nothing is persisted), registers an entry repeated by value once, removes the faces it added
when the option changes or the editor leaves the page (a `FontFace` the host had already added
stays), and settles a promise once every face has loaded or failed; a product waits for it
before showing a loaded file, at most `HOST_FONTS_WAIT_MS` (3 s, which only a slow URL entry can
reach). A face built from bytes never makes the set fire `loadingdone`, and a removed face fires
nothing, so after a change the helper dispatches `FONT_SET_CHANGE_EVENT` on the set, and the
products measure again on `onFontSetChange`, which hears both that event and `loadingdone`. A new
array of the same entries is not a change (`sameHostFonts`), so a framework re-render registers
nothing again.
The webfont lookup of every product skips the families the option names from the moment it is
set (`font-set-events.ts`, consulted by `selectWebfontCandidates`), loaded or not: a canvas
cannot tell a face that is still loading from a missing one, so without this a URL entry that
outlasts the bounded wait, or Excel's registration code still loading, let the lookup request the
family from Google Fonts. A family whose entry fails to load stays skipped and falls back to the
substitutes; the host chose to supply it.
Under a Content Security Policy a URL entry's origin must be allowed in `font-src` (and `data:` for
the print frames that carry the files as `data:` rules); a byte entry or a `FontFace` needs nothing.

What each product does with them:

- **Word**: the faces finish loading while `load()` parses, so the first layout of a loaded
  document measures with them, and the file's other fonts are looked up after them. Print
  Layout, the run decorations, the style gallery and the scaled previews measure again on a
  change. `exportPdf()` (File > Export > Create a PDF)
  embeds the byte entries ahead of the page's other local fonts, so with the same files the
  editor and `exportDocxPdf` in Node break lines the same way (`e2e/docx/host-fonts.spec.ts`).
  Printing prints the editor's own document, so it uses them too.
- **Excel**: `load()` waits for the faces before the grid is first measured and painted; a
  change clears the text measurement cache and repaints. Print and Print Preview draw in their
  own frame, so the byte and local URL entries are written into it as `@font-face` rules with
  `data:` sources, the `FontFace` entries are added to the frame's own `FontFaceSet` (below),
  and printing waits (at most 3 s) for them (`e2e/xlsx/host-fonts-print.spec.ts`). Excel has no
  PDF export.
- **Visio**: a loaded drawing is shown once the faces are registered; a `document` model draws
  at once and redraws when they load. File > Export > PDF embeds the byte and local URL entries
  ahead of the deprecated PDF-only `pdfFonts`, and File > Print adds every entry, `FontFace`s
  included, to its print frame's set (below). Edits run in a worker, whose font set sees none of
  the page's faces, so each edit request carries them (`visio/worker-fonts.ts`): byte and URL
  entries are registered in the worker's own set, where its canvas measures `TEXTWIDTH` and
  `TEXTHEIGHT` with them. A `FontFace` cannot be posted to a worker and its bytes cannot be read
  back (the same holds for one the host built from an `ArrayBuffer`), so the page measures each
  character's advance in it and the worker adds them up. The request carries printable ASCII,
  Latin-1, Latin Extended-A, common punctuation and the characters the edit carries; when the
  edit needs others (text saved in the drawing, fields, formula results), the worker finishes a
  provisional pass that notes every one of them, asks the page for their advances (at most 4096
  characters at a time, twice per edit) and runs the edit again with them, so text in any script
  is measured (`e2e/visio/host-fonts-textwidth.spec.ts`: typed Latin text and saved Greek and
  Cyrillic text both give the width the page measures, from bytes and from a `FontFace`). A
  character the page cannot measure leaves its shape at the saved size. Latin and other unjoined text is measured one
  code point at a time without kerning, which is what Visio 16's `TEXTWIDTH` adds up
  (`scripts/office/visio/record-visio-text-codepoints.ps1`, through its COM automation, for Noto Serif and
  DejaVu Sans: kerned pairs such as `AV`, the `fi`, `fl` and `ffi` ligatures, Greek, Cyrillic, a
  decomposed `e` plus U+0301 and a character outside the BMP each equal the sum of the font's
  own advances per code point, within 0.005 pt at 100 pt). Text that is shaped is not: Visio
  measures a run of Arabic, Syriac, Thaana, Indic, Thai, Lao, Tibetan, Myanmar or Khmer letters
  (with the spaces between them) as one piece, joining forms, the lam-alef ligature and conjuncts
  included (`scripts/office/visio/record-visio-text-shaping.ps1`: Arabic in Noto Naskh Arabic, Amiri and
  Tahoma and Devanagari in Nirmala UI each equal the browser's shaped width of the run plus one
  space for the paragraph mark, to 0.01 pt at 100 pt, where the sum of the isolated advances is
  up to 2.9 times too wide; Hebrew, which does not join, equals the sum). The measurer does the
  same: a run is measured whole by the canvas (bytes), or by the page for a `FontFace` (the worker
  asks for the run as it asks for a character). A right-to-left paragraph (`Para.Flags` 1) is
  measured and wrapped like a left-to-right one: Visio returns the same `TEXTWIDTH` and
  `TEXTHEIGHT` for both, with and without indents. Kerning stays off (the recorded rows match with or without it). A URL entry is fetched again by the worker (usually from
  the HTTP cache), at most `HOST_FONTS_WAIT_MS` per edit.
- **PowerPoint**: see "Supplied by the host" below.

A `FontFace` holds no bytes the page can read back, so it cannot be written into a print frame
as an `@font-face` rule. A `FontFaceSet` does accept a face made in another document of the page,
though: Chromium, Firefox and WebKit all take the host's object in a same-origin frame's
`document.fonts.add()` and lay the frame's text out with it, which is what the frame prints
(checked in Playwright's builds of the three: text in the frame then measures as it does on the
page). So the print frames add the host's own objects through one helper, `registerFrameFonts`
(`ooxml-ui` `fonts/frame-fonts.ts`), and the faces leave with the frame. A browser
that refused such a face would print that family with its fallback font, as for a URL that cannot
be reached; the helper reports the entry as failed and never throws, and no warning is shown.
In Excel, byte entries avoid the question: they go into the frame as `data:` rules.

## PowerPoint

PowerPoint decks lean on fonts the reader often lacks (Aptos and other Microsoft 365 cloud fonts,
template display faces), and slide layout is sensitive to their metrics, so the PowerPoint viewer
resolves each family in this order:

1. **Embedded in the deck.** Embedded fonts (obfuscated `.fntdata` / `.odttf`, or EOT, which
   `mtx-decompressor` unpacks) are de-obfuscated by the core loader and registered as
   `@font-face` rules from `data:`/`blob:` URLs. A family whose embedded files do not match their
   slot (a SemiBold file in the Light slot) is checked against the file's own weight and italic
   flags (`embedded-font-trust.ts`) and, when Google Fonts serves that family, downloaded instead.
   Slide image exports copy these rules from the page, and vector print, which prints from
   another document, carries them ahead of the host fonts (`collectPrintFontFaceCss` in
   `render/host-font-face-css.ts`).
2. **Installed on the device.** Detected by measuring text on a canvas
   (`isFontFamilyInstalledLocally` in `google-webfonts.ts`); `document.fonts.check` is not used
   because Chromium answers `true` for unknown families. An installed family is never requested.
3. **Added by the reader.** File > Options > Custom fonts registers a `.ttf`, `.otf`, `.woff` or
   `.woff2` file for the session (`src/ui/src/fonts/custom-fonts.ts`). It is not stored.
4. **Supplied by the host.** The `fonts` option of every binding and of the building blocks
   (live), through `createPptxHostFonts` (`render/host-fonts-controller.ts`) over the shared
   `createHostFonts`. `prepareDeckWebfonts` waits for them (at most 3 s) before it classifies
   the deck's webfonts, so a loaded deck is first shown with them and a family the host supplies
   counts as installed and is never requested from Google Fonts. The opening preview of a large
   deck (its first slide and thumbnails while the rest parses) does not wait, so its first paint
   stays immediate; it draws what it showed again once the faces settle (`onFontSetChange`, in
   `loader/progressive-slide-preview-view.ts`). A change drops every font-keyed
   canvas measurement (`font-measure-reset.ts`) on `FONT_SET_CHANGE_EVENT` and settles the marked
   runs and paragraphs again; the host families come first in the Home font picker, and their
   bytes feed the WordArt outline cache, which follows every change: a removed file's outlines
   leave it, a new file replaces what it held for that face, and the warped glyphs repaint
   (`unregisterFontBytes` and `notifyFontsChanged` on `GlyphOutlineFontCache`). A file two
   viewers on one page share leaves with the last of them (each registration is an owner), and
   when a face's last file leaves, the deck's own embedded font for it draws its outlines again. Slide image exports and vector print carry them as
   `@font-face` rules (`hostFontFaceRules` in `src/ui/src/fonts/host-font-css.ts`), and the PDF
   export embeds the byte and local URL entries (`runPdfExport({ hostFonts })`). Vanilla also has
   `PptxViewer.setFonts`. A change or unmount removes the faces; no binding injects a
   `<style>` for them any more (`buildUserFontFaceStyles` is deprecated).
5. **Downloaded** (the webfont fallback, below), when allowed.
6. **Substituted.** The CSS list continues with the metric-compatible clone and the substitutes
   from `ooxml-core/text`, then a PANOSE-based generic family.

### Font-picker weights

All five PowerPoint bindings list supported upright weights beside each Google Fonts family
in the Home font dropdown, for example `DM Sans Light`, `DM Sans Medium` and `DM Sans SemiBold`.
The regular face keeps the plain family name. Picking a row writes that PowerPoint-style
family name, so the implied weight renders and survives saving. Unknown, embedded and custom
families are not assigned weights from Google's catalogue; a family such as `Archivo Black`
that is independently catalogued is not offered as another family's weight alias.

Custom hosts can use the DOM-free runtime entry without importing the editor:

```ts
import { buildFontCatalog } from 'ooxml-ui/pptx/render/font-catalog';

const groups = buildFontCatalog({ allFonts: ['DM Sans'], includeWeightVariants: true });
const faces = groups[0].entries[0].variants;
// [{ family: 'DM Sans Thin', weight: 100 }, ..., { family: 'DM Sans', weight: 400 }, ...]
```

| Field                                    | Default | Meaning                                                                                                   |
| ---------------------------------------- | ------- | --------------------------------------------------------------------------------------------------------- |
| `FontCatalogInput.includeWeightVariants` | `false` | Add supported upright weight descriptors to catalogue entries; existing output is unchanged when omitted. |
| `FontCatalogEntry.variants`              | absent  | Supported `{ family, weight }` faces; absent for unknown or locally supplied families.                    |

`getGoogleFontsVariants(family)` from `ooxml-core/text` exposes the underlying immutable
`{ weight, italic }` faces at supported standard weights 100 through 900. This metadata is
bundled from Google Fonts, including variable weight ranges, and needs no network request.
It describes catalogue availability, not which faces the device has installed. It does not
turn font downloads on or change the privacy controls below.

### The webfont fallback

`ooxml-core/text` (`text/webfonts/`) builds one Google Fonts CSS2 stylesheet URL for the
families a document needs, and `ooxml-ui`'s `fonts/webfonts.ts` injects it and waits for the
faces. PowerPoint reaches them through `src/ui/src/pptx/render/google-webfonts.ts`:

- Which families Google serves comes from a bundled catalogue (`google-fonts-catalogue.ts`,
  regenerated with `bun run fonts:catalogue`), never from probing the API. So only known families
  are requested, and the names of private or corporate fonts never leave the device.
- A family Google does not serve under its own name is requested as its verified
  metric-compatible clone (`metric-clones.ts`: Calibri and Aptos as Carlito,
  Cambria as Caladea, Arial as Arimo, Times New Roman as Tinos, and so on), so line breaks match.
  Arial Narrow does not request Arimo: its metric substitute is Liberation Sans Narrow, which
  must be installed locally or supplied by the host; Google Fonts does not provide it.
- PowerPoint instead asks for the measured look-alike when there is one (`look-alikes.ts`: Aptos
  and Aptos Display as Gantari, Aptos Mono as Sometype Mono, Consolas as Overpass Mono, Comic Sans
  MS as Comic Relief, Garamond as EB Garamond, Impact as Anton), at the weights that match the
  font's regular and bold, and lists it right after the deck font in the CSS stack. It can,
  because it gives each run the letter-spacing that restores the deck font's measured width over
  whatever face is painted (`text-design-tracking.ts`), so the stand-in is chosen by its shapes.
  Gantari was picked by rendering sixteen words in Aptos through PowerPoint and in about 80 open
  families in Chromium, spread to the same width, and comparing the inked pixels (issue #249); the
  others by the same test, with every weight of each candidate tried. The deck fonts' own widths
  come from Visio's measurements or, for these fonts, from PowerPoint
  (`design-advances-powerpoint.generated.ts`, recorded by
  `src/core/scripts/pptx/record-pptx-design-advances.ps1`). Cambria, Georgia and Trebuchet MS keep
  their usual stand-ins and get their widths from Chromium's canvas
  (`design-advances-browser.generated.ts`), so exports break lines where the fonts do. Franklin Gothic has no look-alike yet:
  its theme pairs Book and Medium, which one family cannot tell apart while both ask for the
  regular face.
  When a face loads after a slide is built, `text-tracking-settle.ts` recomputes the marked
  runs' letter-spacing in place. Word, Excel and Visio keep the metric clone, since the browser's
  own measurement breaks their lines.
- A weight named as its own family ("DM Sans Light") requests the base family with that weight.
- Fragments are sorted, so the same deck always produces the same URL and the stylesheet is
  fetched once.

### A short wait before showing a document

**Starting early.** As soon as a file's bytes arrive, before it is parsed, every product reads
the font families its package declares from a few small parts (themes, Word's font table and
styles, Excel's style sheet, PowerPoint's presentation part, masters and first slides, Visio's face
names; `readDeclaredFonts` in `ooxml-core/opc`, inflating only those parts) and injects an early
stylesheet for the ones neither embedded nor installed (`prefetchWebfonts` in
`src/ui/src/fonts/webfonts.ts`, PowerPoint's `prefetchDeckWebfonts`, link id `<id>-prefetch`). The
CSS downloads while the parse runs, so the faces are usually ready by the time the short wait
below begins. The browser only downloads font files for faces the page draws. The early link is
kept for the open file and removed with the product's own link when downloads are turned off.

Each PowerPoint binding calls `prepareDeckWebfonts` (`deck-webfont-readiness.ts`), and Word,
Excel and Visio call `prepareWebfonts` (`src/ui/src/fonts/webfonts.ts`), between parsing a file and
showing it. The wait is deliberately short (`WEBFONT_TIMEOUT_MS`, 150 ms, about the browser's own
block period for `font-display: swap`): cached faces arrive inside it, and a first download on a
slow network does not hold the document back:

- the managed `<link>` is injected as soon as the deck is parsed (for PowerPoint, as soon as core
  has parsed the slides, `PptxHandlerLoadOptions.onSlidesParsed`, while the rest of the deck still
  loads and its media resolves);
- the loading state stays up until each face the slides draw has loaded through `document.fonts`
  (with the characters they use, so the right `unicode-range` subset loads);
- the wait ends after 150 ms, or at once when the stylesheet request fails (offline, blocked,
  refused by a Content Security Policy); the file is then shown with its metric-compatible
  substitutes, and a face that arrives later is laid out again in place (each product listens
  for `document.fonts` `loadingdone` and keeps the selection, scroll and any edit).

PowerPoint also says what it is waiting for. A download still running when the deck is shown
keeps being reported (`followMs`, up to 8 seconds): from 400 ms the status bar shows
"Downloading fonts (n of m)", with the families in its tooltip, and the item goes away when
every face has loaded or failed, or the download is given up.

Installed and embedded fonts need no wait, and with downloads off there is none.

### Fonts in a vector PDF

File > Export > Create PDF writes slide text as real PDF text. It embeds, as subsets, the
TrueType fonts the page already holds locally (the `@font-face` rules with `data:` or `blob:`
sources, which is how the deck's embedded fonts are registered), the viewer's host `fonts` and any
a host passes to `exportSlidesVectorPdf` (`fonts`), when the font's own licence flags allow embedding. It never downloads a font for the
PDF. Text in any other font (an installed font, whose file a page cannot read, or a downloaded
webfont) uses a standard PDF font scaled to the slide's measured widths, and the export reports
that substitution; text no available font can write (complex scripts) is drawn as a picture with
invisible, searchable text over it.

### Other uses of downloaded fonts

- **WordArt warps** (inflate, can, waves and the like) bend real glyph outlines, so for those runs
  only the font files are also fetched with `fetch()` (`deck-webfont-outlines.ts`). Without them
  the viewer traces the browser's own rendering.
- **Slide image export** inlines the faces into the exported SVG so the canvas is not tainted
  (`foreign-object-font-embed.ts`). The effects a vector PDF export draws as pictures go through
  the same capture.

Both reuse the stylesheet URL above, so they follow the same setting. Both use `fetch()`, so a
mirror must send `Access-Control-Allow-Origin`.

## Configuration

### Host: the `googleFonts` option

`<docx-editor>`, `<xlsx-editor>` and `<visio-viewer>` take the same values as a property; unset
means off for them. Every PowerPoint binding (React, Vue, Svelte, Angular, vanilla) takes `googleFonts`:

| Value                                           | Effect                                                                                                        |
| ----------------------------------------------- | ------------------------------------------------------------------------------------------------------------- |
| unset (default)                                 | The reader's Trust Center choice decides; it is on by default and requests `fonts.googleapis.com`.            |
| `false`                                         | Nothing is downloaded. The Trust Center toggle is shown off and locked.                                       |
| `{ baseUrl: 'https://fonts.example.com/css2' }` | The same requests go to a self-hosted mirror of the CSS2 API. The Trust Center toggle is shown on and locked. |

A `baseUrl` must be an absolute `http(s)` URL without credentials, query or fragment; anything
else turns downloads off and logs a warning, rather than falling back to Google.

```ts
createPptxViewer(container, { googleFonts: false });
createPptxViewer(container, { googleFonts: { baseUrl: 'https://fonts.example.com/css2' } });
```

### Reader: File > Options > Trust Center

"Download fonts that are not installed or embedded (Google Fonts)" (`trust.allowFontDownloads`, on by default)
lets the reader turn downloads off. Turning it off removes the open deck's webfont stylesheet at
once and applies to every later load. The choice is saved with the other viewer preferences, and
a host `googleFonts` value overrides it and shows the toggle read-only. The rule lives once in
`src/ui/src/pptx/render/options/font-download-policy.ts`, which every binding uses.

Word, Excel and Visio have the same toggle in their own File > Options > Trust Center, **off by
default**: the reader turning it on is what allows the request when the host set nothing. A host
`googleFonts` value overrides it and shows it read-only, with the "managed by your organization"
reason. Turning it on loads the open file's webfonts and lays it out again; turning it off
removes both of the product's stylesheets at once. The rule is `effectiveFontDownloads` and
`fontDownloadLock` in `ooxml-ui`'s `fonts/font-download-policy.ts`.

### OOXML Office suite: Settings > Fonts

The suite's Settings dialog (the shared `office-ui-options-dialog`, as PowerPoint's File >
Options) chooses for every editor it opens:

- **Download from Google Fonts** (default): PowerPoint gets no `googleFonts`, so its own Trust
  Center choice still applies; Word, Excel and Visio get `{ baseUrl: 'https://fonts.googleapis.com/css2' }`,
  since unset leaves it to their Trust Center toggle, which is off by default (the suite's value
  locks that toggle);
- **Download from my own font server**: passes `{ baseUrl }`;
- **Do not download fonts**: passes `false`.

The choice is kept in `localStorage` (`ooxml-suite-fonts`) and applies to documents opened after
it changes. A custom address that is not an absolute http(s) URL without credentials, query or
fragment is refused in place, and the previous choice holds until it is valid. Settings >
Privacy lists what the current choice contacts. The Content Security Policy every published page and the desktop app carry (`scripts/checks/csp.mjs`)
allows `https://fonts.googleapis.com` in `style-src`, and `https://fonts.gstatic.com` and `blob:`
(fonts embedded in a document) in `font-src`; a deployment that uses its own font server adds it
to both there, and `scripts/checks/csp.test.mjs` keeps the desktop policy in
`desktop/src-tauri/tauri.conf.json` equal to it.

### Self-hosting a mirror

The mirror must answer the CSS2 query format (`?family=Name:ital,wght@0,400;0,700&display=swap`,
one `family` parameter per family) with `@font-face` CSS whose `src` URLs it also serves, and
send CORS headers for the outline and export fetches. Serving the font files from the same
mirror keeps every request off Google. Families outside Google's catalogue (Selawik for Segoe UI,
for example) can be served by a mirror, since the viewer still lists them first in the
`font-family` chain.

## Documentation sites

The VitePress sites bundle their own fonts (`@fontsource-variable/bricolage-grotesque` and
`@fontsource/ibm-plex-mono`, imported in each `.vitepress/theme/index.ts`), so a page view
contacts no font service.

### Offline PowerPoint symbol fallback

When Wingdings or Symbol is unavailable, the PowerPoint renderer translates known
characters to Unicode and tries the paragraph font, then a bundled Noto Sans
Symbols 2 subset (U+2000-2BFF). The subset is inline WOFF2 data, enabled without
font downloads. It makes no outbound request, sends no document or font names,
and creates no persistent storage. Slide image exports and pictures-based print, which draw
from the page, collect the same font rule. The core `SvgExporter` (vector print, SVG export,
Zoom previews) cannot probe the device that opens its output, so it always writes symbol-font
text as the screen draws it without the font: the Unicode equivalents in the paragraph font
followed by the family `"OOXML Noto Symbols"` (`ooxml-core/text`'s `symbolMarkerFallback`,
`symbolTextFallback` and `withSymbolFallbackFamily`, which the screen uses too). Vector print
carries the rule (about 100 KB of WOFF2) only when a printed page names that family, so a deck
without symbol text prints without it. A slide saved as an SVG file (`exportSlideToSvgBlob`, `exportAllSlidesToSvgBlobs` and
`exportSlideAsSvg` of the bindings, `svgFileBlob` in `ooxml-ui/pptx`) embeds the same rule as an
inline `data:` `@font-face` in the file, again only when the slide names the family, so the
characters look the same on a machine without the font; pass `embedSymbolFallback: false` to leave
it out and let the viewing device pick the font. SVG strings (`exportSlideToSvg`, the CLI and MCP
export) never carry it. Host CSP must permit `font-src data:` and the viewer's inline styles; the
site and desktop policies already do. The font-download setting does not disable
this local fallback. This is approximate symbol substitution, not exact Wingdings
outlines; unmapped symbol bullets use a plain bullet.
