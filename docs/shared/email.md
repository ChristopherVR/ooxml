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
  RTF gives its plain text.
- `parseEmail(bytes)` picks the reader by the first bytes.

Both produce one `EmailMessage`: `subject`, `from`, `to`, `cc`, `bcc`, `date`, `headers`,
`body` (`text` and / or `html`, with where each came from), `attachments` (`name`, `mimeType`,
`bytes`, `contentId`, `inline`, and the parsed `message` of an attached message) and `warnings`.
An attachment the HTML body shows through `cid:` is marked `inline`.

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
Attachments, with Bcc on request) and then the body. A plain text body is printed line by line.
Options: `pageSize`, `margin`, `fontSize`, `fontFamily`, `monospaceFamily`, `fonts` (font files to
embed), `pdfA`, `labels`, `locale`, `timeZone`, `includeBcc`, `backgrounds`, `maxPages` and
`date`.

An HTML body is laid out the way a browser prints it, in outline:

- **Styles.** Browser defaults, presentational attributes (`bgcolor`, `align`, `valign`, `width`,
  `height`, `border`, `cellpadding`, `cellspacing`, `<font color size face>`, `<center>`),
  `<style>` rules with simple selectors (`p`, `.MsoNormal`, `p.MsoNormal`, `#id`, `a:link`) by
  specificity and order, and inline `style`. `@media` blocks are skipped, and rules with
  combinators or other pseudo-classes are not applied (reported). Colours, font size (`pt`, `px`,
  `em`, `%`, keywords), font family, weight, style, decoration, `text-transform`, `text-align`,
  `white-space`, `display: none`, `visibility: hidden` and `mso-hide: all` are read.
- **Blocks.** Paragraphs with their margins (collapsed), headings, lists, quotes, preformatted
  text and rules. An element with a background, border, padding, width or side margins is a box:
  its background and borders are drawn beside every line of its content, so separators
  (`border-top`) and quote bars (`border-left`) print, and a long box breaks across pages.
- **Tables.** Rows and cells with `colspan`, cell padding and spacing, borders (separate or
  collapsed), table, row and cell backgrounds, horizontal and vertical alignment and minimum
  heights. Column widths follow automatic table layout in outline: fixed and percentage widths
  first, then content widths, spans shared across their columns. A row moves to the next page
  whole, and one taller than a page is cut between lines.
- **Inline.** Styled runs, links (as link annotations, in the link's own colour or Outlook's
  blue), runs and links with a background (a link styled as a button, with its padding), and
  pictures in the line, sized by their `width` and `height` attributes or CSS.
- **Width.** A body wider than the page (a 600 to 1200 pixel newsletter) is scaled down to the
  page width, text included, as a browser does when printing; the report says so in `notes`.
- **Legible text.** Text is never printed in a colour that vanishes on what it lands on: white
  text keeps its colour only on the dark background it was written for. When that background
  is not printed (a background picture, or `backgrounds: false`), the text is printed black, or
  white on a dark background.

The result holds the PDF `bytes`, the listed `attachments` (not the inline pictures) for the caller
to save or convert, and a `report` like the other exporters': pages, which body was printed, the
embedded and substituted fonts, what was `omitted` (`layout` lists the simplifications above) and
the PDF/A level.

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
available, reported as `picture-budget`. The body is sanitised with an allow-list: no scripts,
event handlers, forms, frames, objects, embeds, media, `base` or `meta` elements; links only to
`http:`, `https:`, `mailto:`, `tel:` and in-page anchors; styles without `url()`, `expression()`,
`@import`, escapes, unbalanced quotes or `!important`, and without what moves a box out of its
place (`position`, `inset`, transforms, `zoom`, `z-index`, filters, negative margins); `id`s
dropped. `<style>` rules with simple selectors are kept, sanitised and scoped to the body element.
The body sits in its own box (`position:relative`, `overflow:auto`, `contain:paint`,
`isolation:isolate`, set with `!important`), so it cannot paint over the header above it. A Content Security Policy (`default-src 'none'`, inline
styles and `data:` pictures only) backs the sanitiser up, so the document loads nothing.

## What is not supported

- CSS layout beyond the above: floats, flex and grid, absolute positioning, columns, `rowspan`
  (a spanning cell is one row high), `line-height`, `letter-spacing`, rounded corners, shadows and
  dashed or dotted borders (drawn solid) are not applied. Background pictures are not printed;
  their colour is.
- Pictures are printed only from `cid:` attachments and `data:` URLs: PNG, JPEG and the first frame
  of a GIF. Pictures on the web are never downloaded; their descriptions are printed instead
  (reported as `remote-picture`).
- RTF formatting (fonts, colours, tables, pictures) of a `.msg` whose body is RTF but not
  encapsulated HTML is not kept; its plain text is printed.
- `.msg` OLE object attachments are listed but not extracted, and named properties, S/MIME
  signed or encrypted content and calendar items are not interpreted. Signed or encrypted `.eml`
  parts are returned as attachments. An attached message is listed, not printed.
- Attached PDF or Office files are returned, not appended to the PDF.
- Text outside Windows-1252 needs `fonts` that cover it; PDF/A level U needs every font embedded.
  A family the message names is written with a supplied font of that name, else with the default
  family when `fonts` supplies it, else with the standard PDF font closest to it.
