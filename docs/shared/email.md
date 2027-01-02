# E-mail import and PDF export

`ooxml-core/email` reads e-mail messages and prints them as PDF, without a DOM and without the
network.

```ts
import { exportEmailPdf, parseEmail } from 'ooxml-core/email';

const message = parseEmail(bytes); // .eml or .msg, chosen by the file's first bytes
const { bytes: pdf, report, attachments } = await exportEmailPdf(message, { pdfA: true });
```

## Reading

- `parseEml(bytes)` reads RFC 5322 messages with MIME: multipart bodies, quoted-printable and
  base64, RFC 2047 encoded words, RFC 2231 parameters (long and non-ASCII file names), address
  groups, `format=flowed` text and attached messages (`message/rfc822`). Character sets are
  decoded with the platform's `TextDecoder`; an unknown one falls back to UTF-8 or Windows-1252
  with a warning.
- `parseMsg(bytes)` reads Outlook `.msg` files ([MS-OXMSG]) through ole2's compound-file reader:
  the subject, sender (its SMTP address when the message holds one), recipients by type, the
  sent time, the transport headers of a received message, the plain, HTML and compressed RTF
  bodies, attachments and embedded messages. Compressed RTF ([MS-OXRTFCP]) is decompressed and
  its CRC checked; HTML encapsulated in RTF ([MS-OXRTFEX] `\fromhtml1`) is recovered, and other
  RTF gives its plain text and its formatting as simple HTML (`htmlSource: 'rtf'`): paragraphs
  with their alignment, indents, spacing and borders, runs with their weight, slant, underline, strike,
  size, colour, shading and font, tables with their column widths, row and cell borders, shading,
  vertical alignment and merged cells, also within the cells of another table, and PNG, JPEG and supported Windows bitmap pictures. Files attached within RTF text
  stand where the text places them: a picture itself, any other file by its name. An
  appointment, meeting request, answer or cancellation (`IPM.Appointment`,
  `IPM.Schedule.Meeting.*`) gives a `calendar`, read from its named properties ([MS-OXOCAL]).
- Both readers show the content of signed S/MIME mail: `multipart/signed`, and opaque signed data
  (`application/pkcs7-mime`), whose files join the message's attachments. **No signature is ever
  checked.** Encrypted mail is never decrypted.
- `parseEmail(bytes)` picks the reader by the first bytes.

Both produce one `EmailMessage`: `subject`, `from`, `to`, `cc`, `bcc`, `date`, `headers`,
`body` (`text` and / or `html`, with where each came from), `calendar`, `attachments` (`name`,
`mimeType`, `bytes`, `contentId`, `inline`, and the parsed `message` of an attached message),
`notices` and `warnings`. A notice states that the message is `signed` (unchecked), holds `encrypted`
or `unreadable` protected content, or an `ole-object` (by `name`). The PDF and HTML exports print
them in a Note field of the header block and list them in `report.omitted` as `not-interpreted`;
with `header: false` only the report has them. An attachment the HTML body refers to through `cid:` is
marked `inline` (a reference in a comment does not count). Whether it is then listed is decided when
the message is exported, by what the page shows.

`calendar` is the meeting a message carries: the first event of a `text/calendar` part (an
invitation, read by `parseCalendar`: method, summary, location, organizer, up to 200 attendees with
their role and answer, the first recurrence rule as written, and the start and end
in their time zone; a zone the platform does not know, such as a Windows zone name, keeps the
wall-clock time and the zone's name) or an Outlook item's subject, place, times, repetition, organizer and attendees, the latter with
their role and answer. An all-day Outlook item gives its dates when the time zone stored with it
puts both ends at midnight, and its times otherwise. Its recurrence pattern becomes a rule like an
invitation's; a pattern that is not converted (a calendar other than the Gregorian one, damaged
data) is printed in the item's own words (`recurrenceText`) or as one that could not be read. The
`text/calendar` part is still returned as an attachment. The PDF and HTML header
block puts common recurrence rules into English words and prints any other rule as written, marked
as not described. A series is never expanded into dates. The single dates it adds, changes or cancels
are counted (`exceptions`); the first 30 that can be read are listed with what a changed one is now
(`dates`), and the page says how many are not. An Outlook item's dates are printed at the wall-clock
time of the series, followed by its time zone as the item describes it, or by "the meeting's own time
zone"; When is in the zone of the export. An all-day series shows days only. A changed subject or
place is shown only when it is plain ASCII, since the item does not name its encoding; otherwise the
page says that it changed. These sentences are in English, like the rest of the header text except
the labels and dates. When an Outlook item's changed dates cannot be read, none is listed: its
cancelled and changed days are stored together. The other events of a part are counted (`moreEvents`)
and the first 20 listed (`otherEvents`). Attendees past the first 200 are counted (`moreAttendees`). The time an Outlook answer proposes instead is printed beside the meeting's (`proposed`).

### Limits

Every reader takes `{ limits }` (`DEFAULT_EMAIL_LIMITS`): the input size, the nesting depth of
multiparts and attached messages, the number of parts and attachments, the decoded bytes, the size
of a header section, the number of recipients and the declared size of a compressed RTF body.
Past a limit the reader throws `EmailLimitError` with a `code` before doing the work. Bytes that are
not a message of the requested format throw `EmailFormatError`: an `.eml` must start with a
well-formed RFC 5322 header block (white space before the first field is tolerated): nearly every
line a `name: value` field or a folded continuation, whatever the field names, and control
characters no more than stray. A stray control character is dropped from the field value, as mail
clients do, instead of refusing the message. A PDF, a picture, HTML, CSV or random bytes are
refused. A UTF-8 byte order mark and an mbox separator line (`From sender date`, not the field
`From : x`) before the header are skipped.

A `From` field with several mailboxes keeps them all in `authors` (`from` is the first). Every
`text/html` and `text/plain` part of a `multipart/mixed` message joins the body in order; within
one `multipart/alternative` (and the `multipart/related` parts inside it) a later version replaces
an earlier one, without touching the parts around the alternative. When any part is HTML, the HTML
body also carries the plain-text-only parts, as preformatted text, so an introduction or footer
beside an HTML alternative is printed. The `<style>` rules of concatenated HTML parts are not
scoped to their own part.

## Printing

`exportEmailPdf(message, options)` loads the PDF writer on first use and prints the header block
of Outlook's memo style (an optional `heading` over a thick rule; From, Sent, To, Cc, Subject and
Attachments, with Bcc on request, and a meeting's When and Where) and then the body. A plain text body is printed line by line.
Options: `pageSize`, `margin`, `fontSize`, `fontFamily`, `monospaceFamily`, `fonts` (font files to
embed), `pdfA`, `labels`, `locale`, `timeZone`, `includeBcc`, `backgrounds`, `maxPages`,
`date` and `header` (`false` prints the body alone, as a browser prints an HTML page).

An HTML body is laid out the way a browser prints it, in outline:

- **Styles.** Browser defaults, presentational attributes (`bgcolor`, `align`, `valign`, `width`,
  `height`, `border`, `cellpadding`, `cellspacing`, `<font color size face>`, `<center>`),
  `<style>` rules with simple selectors (`p`, `.MsoNormal`, `p.MsoNormal`, `#id`, `a:link`) by
  specificity and order, and inline `style`. `@media` blocks are skipped, and rules with
  combinators or other pseudo-classes are not applied (reported). Colours, font size (`pt`, `px`,
  `em`, `%`, keywords), font family, weight, style, decoration, `text-transform`, `text-align`,
  `white-space`, `display: none`, `visibility: hidden` and `mso-hide: all` are read.
- **Blocks.** Paragraphs with their margins (collapsed), headings, lists, quotes, preformatted
  text and rules. An element with a background, border, padding, width, height or side margins
  is a box: its background and borders are drawn beside every line of its content, so separators
  (`border-top`) and quote bars (`border-left`) print, and a long box breaks across pages.
  `height` is a least height (content never overflows).
- **Borders.** Solid, dashed and dotted borders (stroked with a PDF dash array, in phase with the
  page so a border beside many lines stays regular; thin dots are square, thicker ones round)
  and double borders (two lines a third of the width each; thinner than three pixels, solid).
  Groove, ridge, inset and outset are drawn solid.
- **Background pictures.** `background-image`, the `background` shorthand and the `background`
  attribute of `body`, `table` and cells, from `cid:` attachments and `data:` URLs only, with
  `background-repeat` (tiled with a PDF tiling pattern, or along one axis), `background-position`
  (keywords, percentages, lengths) and `background-size` (`cover`, `contain`, lengths,
  percentages), over boxes, tables and cells, clipped to the padding box. A picture on the web is
  never downloaded: its colour is printed and the report says so. With `backgrounds: false`,
  pictures are left out with the colours.
- **Floats.** A box, table or picture with `float: left` or `right` (or `align="left"` /
  `"right"` on a picture or table, with `hspace` and `vspace`) sits at that edge, shrunk to its
  content unless it has a width, and what follows flows beside it, a paragraph line by line,
  until it passes the float's bottom. Floats on one side line up while they fit (two 50% columns
  sit side by side); `clear` and `<br clear>` start below them, and a column too narrow for text
  (under 36 points) starts below them too. A float and what flows beside it break across pages
  as one piece, cut between lines.
- **Flex rows.** `display: flex` (and `inline-flex`) in a row is laid out as one row of boxes: each
  item with its background, borders, padding and width (`width` or `flex-basis`), `gap` between
  them, `align-items` / `align-self` as vertical alignment, `flex-grow` sharing the room left,
  and `justify-content` packing the items to the start, centre or end or spreading the room
  between them. With `flex-wrap`, items that do not fit go on to a next line, and each line shares
  its own room. A column direction flows as blocks.
- **Grids.** `display: grid` (and `inline-grid`) is laid out in rows and columns:
  `grid-template-columns` with lengths, percentages, `fr`, `auto`, `min-content`, `max-content`,
  `minmax()`, `fit-content()` and `repeat()` with a count, `auto-fill` or `auto-fit`; fixed row
  heights from `grid-template-rows` and `grid-auto-rows` (the least a row takes); `gap`;
  `grid-column`, `grid-row` and `grid-area` with lines, negative lines and `span`; named areas; and
  items without a place filling the free cells in order, along rows or, with
  `grid-auto-flow: column`, down columns. Items take the alignment flex items do, and
  `justify-content` places columns that do not fill the line. A grid without columns is a stack of
  blocks. A row moves to the next page as one piece, as a table row does. An item set over another
  is printed under it, so no text is hidden. At most 50 columns, 1000 named rows (50 with
  `grid-auto-flow: column`, which then goes on in a next column) and 5000 items are set in cells;
  the rest follows as blocks. Not read: the names of lines, `dense`, `subgrid`, `order`, lengths that need the window (`vw`, `calc()`: such a track is sized by its content) and
  `justify-items` for an item without a width, which fills its column.
- **Columns of inline blocks.** Boxes side by side with `display: inline-block` or `inline-table`
  (the columns of a mail that stack on a phone) are laid out in lines like a wrapping flex row, with
  `text-align` placing each line and `vertical-align` each box; a space between them in the markup
  is a space on the page. A box alone, boxes of plain text without a width (buttons), and sized
  boxes of plain text beside other text stay in the line of text.
- **Tables.** Rows and cells with `colspan` and `rowspan` (a spanning cell is drawn once over the
  rows it spans, which grow to hold it; a span never crosses its row group, and `rowspan="0"`
  runs to the group's end), cell padding and spacing, borders (separate or collapsed), table,
  row and cell backgrounds, horizontal and vertical alignment and minimum heights. Column widths
  follow automatic table layout in outline: fixed and percentage widths first, then content
  widths, spans shared across their columns. Rows joined by a spanning cell move to the next page
  together, and a group taller than a page is cut between lines.
- **Inline.** Styled runs, links (as link annotations, in the link's own colour or Outlook's
  blue), runs and links with a background (a link styled as a button, with its padding), and
  pictures in the line, sized by their `width` and `height` attributes or CSS.
- **Right-to-left text.** Each line is ordered for display by the Unicode bidirectional algorithm
  (UAX #9), header fields included, with numbers and bracket pairs kept readable, and Arabic
  letters take their joined forms from the font (its OpenType features, else its presentation
  forms). `dir`, CSS `direction`, `<bdi>` and `<bdo>` are read. A right-to-left paragraph starts at
  the right edge, its list markers sit to the right of it, and the columns of a right-to-left
  table run from right to left. Where a message declares no direction, the first strong letter of
  each paragraph decides, as in a mail client that shows messages with `dir="auto"`. `fonts` must
  cover the script.
- **Drawings.** An `<svg>` element prints as vector shapes and text at its size (or at the ratio of
  its `viewBox`, as wide as the line), styled by its attributes, inline `style` and the body's
  simple `<style>` rules. A `<pattern>` repeats as a vector tile (its units, `viewBox`,
  `patternTransform` and `href` are read) and a `<mask>` hides by brightness or, with
  `mask-type: alpha`, by opacity. Colours are read as names, `#` values and `rgb()`; any other
  (`hsl()`, `var()`, `color()`) prints black and is reported. A mask is used only when everything
  in it is understood and drawn exactly: an attribute, style, unit or colour that is not read, a
  picture without a size, a marker, a gradient that is drawn in a simpler way, a rule in an `@media`
  or other block that may change it on paper (such blocks are not applied), or an area too large or
  too fine for a PDF leaves the mask out, and what it covers is drawn whole and reported. What
  cannot be printed, or is drawn in a simpler way, is reported as `drawing`; a drawing that cannot
  be read is replaced by its `aria-label` or `<title>`.
- **Work in a drawing.** What many shapes inherit or refer to is read again for each of them, so a
  value other than path data, points, text positions and pictures may have 1024 characters: a longer
  transform is written as one matrix, any other is left out and reported. What markers hold counts
  towards the limit on copies that `<use>`, patterns and masks share, and the repeating gradients of
  a message share one limit.
- **Scripts.** Scripts never run, so the content of `<noscript>` is printed.
- **Width.** A body wider than the page (a 600 to 1200 pixel newsletter) is scaled down to the
  page width, text included, as a browser does when printing; the report says so in `notes`.
- **Legible text.** Text is never printed in a colour that vanishes on what it lands on: white
  text keeps its colour only on the dark background it was written for. When that background
  is not printed (a background picture, or `backgrounds: false`), the text is printed black, or
  white on a dark background.

The result holds the PDF `bytes`, the listed `attachments` (every file but the pictures the page
draws: one that is hidden, a pixel wide, or does not decode is listed) for the caller
to save or convert, and a `report` like the other exporters': pages, which body was printed, the
embedded and substituted fonts, what was `omitted` (`layout` lists the simplifications above) and
the PDF/A level.

### Attached files

With `appendAttachments: true` the pages of the listed attachments follow the message's, in one
PDF with an outline entry for each file: PDF files, PNG, JPEG, GIF, BMP and TIFF pictures (one to a page,
first frame or image only, with Exif rotation for PNG and JPEG), attached messages (`.eml`, `.msg`), and what the Word, Excel
and PowerPoint exports of this package open, by file extension or MIME type. Those exports load
only when a file needs them.

A numbered "Attached files" list after the body names every file with its number of pages or the
reason it was left out, and `report.appended` holds the same with each export's own notes. A file is left out
when its kind is not printed, or it is password-protected, damaged or past a limit. Limits hold for the
whole export, attached messages included, and can be set by passing an object: `maxFiles` (20),
`maxFileBytes` (25 MiB), `maxTotalBytes` (100 MiB), `maxPages` (500), `maxDepth` (3 messages within
messages) and `maxTime` (60,000 ms for all files together; an attached PDF gets at most 10 seconds of
it, a Word or PowerPoint file at most 30). The time is checked between files, while a PDF is read and
copied, and before each page of a Word file and each slide of a deck; reading an Office file, laying out
one page, and a whole Excel file are not interrupted but bounded by their size. The copied PDF files may add 256 MiB in all.

A file may be small and still hold millions of paragraphs, so Office files are counted before they are
opened, and refused as holding too much to print above:

| Kind       | XML elements | Items                     | Characters |
| ---------- | ------------ | ------------------------- | ---------- |
| Word       | 500,000      | 60,000 paragraphs, cells  | 5 million  |
| PowerPoint | 500,000      | 60,000 paragraphs, shapes | 5 million  |
| Excel      | 1.5 million  | 500,000 cells and rows    | 50 million |

An OpenDocument text, RTF or other file converted to Word is held to 20,000 items, and a binary `.xls`
to 10 MiB. A Word file also stops while it is laid out once it passes the pages left.

What the reader made of a Word or PowerPoint file is counted too, as it can be drawn more often than
it is stored. The paragraphs, cells and characters of a Word header and footer count on every page,
within the limits above. The shapes, table cells and text of a master and layout count on every
slide: a deck may draw 60,000 shapes and table cells (ten formatted runs of text count as one more)
and 2 million characters in all, and one slide 500,000 characters, without its notes. A header or
footer for the first page only counts once for each section.

Names, addresses and other values of the message are printed as one line each: white space is
collapsed, control characters and those that turn the direction of text are dropped, and a long value
is cut with an ellipsis (a name at 200 characters, a field value at 1,000). The result and report keep
the name as the message has it.

An attached PDF is copied page by page, not redrawn. Scripts, actions, embedded files, links
within the file, its own outline, tags and layer switches are left behind; web and mail links
stay (an address over 2,048 bytes is dropped and counted), form fields and notes keep their stored
look but cannot be edited, and those without a stored look are counted in the notes. A layer that
starts hidden stays hidden. Pages that a damaged file lists but does not hold are counted, too. With `pdfA`, attached PDF files and any file that could not
be written as PDF/A are left out. The joined file has not been checked with a PDF/A validator.

The layout of CSS grids and, in drawings, patterns, masks, markers and the check of skipped `@media`
rules load only for a message that has them. When one of these cannot be loaded, the message still
prints: grid items one under another, a pattern as a plain colour, and what a mask or marker belongs
to without it. The report lists them in `omitted` and `notes`. `emailHtmlBlocks`, which is
synchronous, always gives grid items one under another.

Printing loads its parts on first use. When one cannot be loaded, the export rejects with an
`EmailLoadError` that names it; for the printer of an attached file, that file is left out with that
reason instead.

## Exporting HTML

`exportEmailHtml(message, options)` writes the message as one self-contained HTML document, for a
caller that prints with a browser engine and still wants the header block and attachment list:

```ts
const { html, report, attachments } = await exportEmailHtml(message, { timeZone: 'UTC' });
```

The document has the same header block as the PDF (options `heading`, `labels`, `locale`,
`timeZone`, `includeBcc`), then the body. `cid:` pictures are inlined as `data:` URLs (PNG, JPEG,
GIF, WebP and BMP, recognised by their bytes); a picture on the web is replaced by its
description (reported as `remote-picture`). Embedded pictures are limited to 12 MiB per data URL and
24 MiB for all exported picture URLs, counting each occurrence. Callers can lower the total with
`maxInlinePictureBytes`. Pictures exceeding either limit are replaced by their descriptions when
available, reported as `picture-budget`. The content of `<noscript>` is kept. The body is sanitised with an allow-list: no scripts,
event handlers, forms, frames, objects, embeds, media, `base` or `meta` elements; links only to
`http:`, `https:`, `mailto:`, `tel:` and in-page anchors; styles without `url()`, `expression()`,
`@import`, escapes, unbalanced quotes or `!important` (a grid's track list keeps `repeat()` and
`minmax()`, but not a repetition of 1000 or more, one counted by a function, or more than 1000
tracks in all), and without what moves a box out of its place (`position`, `inset`, transforms, `zoom`, `z-index`, filters, negative margins); `id`s
dropped. `<style>` rules with simple selectors are kept, sanitised and scoped to the body element.
The body sits in its own box (`position:relative`, `overflow:auto`, `contain:paint`,
`isolation:isolate`, set with `!important`), so it cannot paint over the header above it. A Content Security Policy (`default-src 'none'`, inline
styles and `data:` pictures only) backs the sanitiser up, so the document loads nothing.

## What is not supported

- CSS layout beyond the above: the margins of flex
  items, text wrapping inside a decorated box next to a float (the whole box is narrowed instead), absolute positioning, columns,
  `line-height`, `letter-spacing`, rounded corners and shadows are not applied. Background
  pictures on the web are not printed; their colour is.
- Arabic marks (harakat) keep the place their glyph gives them (the font's mark positioning is not
  read), and other scripts that need shaping, such as Devanagari, are printed letter by letter.
- In an `<svg>`: filters, text within a pattern, a pattern on text (it prints black) or within
  another pattern or past the limits (one of its colours is used), a mask within a pattern,
  `<clipPath>` or `<marker>`, past the limits or not drawn exactly (what it covers is drawn whole),
  markers past the limits, a `<use>` of another file (one of an element or `<symbol>` in the same
  drawing is drawn, within limits and scaled to the symbol's view box), `<foreignObject>`, animation
  and right-to-left text. An `<svg>` used as an `<img>` or background picture is not printed.
- Pictures are printed only from `cid:` attachments and `data:` URLs: PNG, JPEG, the first frame
  of a GIF, BMP, the first image of a TIFF, EMF and WMF. A metafile is drawn as pixels, up to twice the size it is printed at.
  BMP, TIFF and metafiles share a limit of 64 pictures and 24 million pixels per message
  and are skipped within an `<svg>`. The
  HTML export shows the description of a metafile. Pictures on the web are never downloaded; their descriptions are printed instead
  (reported as `remote-picture`).
- Of an ordinary RTF body (not encapsulated HTML), tables more than eight deep (they join the one above), lists' numbering beyond their text and
  drawings are not kept. Uncompressed Windows `\dibitmap` pictures are wrapped as BMP files.
  Unsupported bitmaps and Macintosh pictures are replaced by a note in the text. EMF and WMF
  pictures are `data:image/x-emf` and `data:image/x-wmf` addresses in `body.html`, which browsers do
  not show. An
  object is shown only by the picture stored for it.
- `.msg` OLE object attachments are named on the page but not extracted. S/MIME signatures are not
  checked, and encrypted or compressed S/MIME content is not shown.
- Of the single dates a recurring meeting adds, changes or cancels, 30 are listed, and of an
  invitation's further events 20; the rest is counted.
- Appended files: other kinds (text, HTML, ZIP, Visio, TIFF) are named, not printed. A Word
  document's pages are counted only after it is laid out.
- Text outside Windows-1252 needs `fonts` that cover it; PDF/A level U needs every font embedded.
  A family the message names is written with a supplied font of that name, else with the default
  family when `fonts` supplies it, else with the standard PDF font closest to it.
