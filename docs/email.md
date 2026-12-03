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
not a message of the requested format throw `EmailFormatError`.

## Printing

`exportEmailPdf(message, options)` loads the PDF writer on first use and prints the header block
of Outlook's memo style (an optional `heading` over a thick rule; From, Sent, To, Cc, Subject and
Attachments, with Bcc on request) and then the body. HTML is laid out as a flow of paragraphs,
headings, line breaks, bulleted and numbered lists, quotes, preformatted text, rules, bold,
italic, underlined, struck and coloured runs, links (as link annotations) and pictures. A plain
text body is printed line by line. Options: `pageSize`, `margin`, `fontSize`, `fontFamily`,
`monospaceFamily`, `fonts` (font files to embed), `pdfA`, `labels`, `locale`, `timeZone`,
`includeBcc`, `maxPages` and `date`.

The result holds the PDF `bytes`, the listed `attachments` (not the inline pictures) for the caller
to save or convert, and a `report` like the other exporters': pages, which body was printed, the
embedded and substituted fonts, what was `omitted` and the PDF/A level.

## What is not supported

- CSS layout is not applied: tables are printed one row per line, and floats, columns, widths,
  backgrounds, borders and font sizes from style sheets are ignored.
- Pictures are printed only from `cid:` attachments and `data:` URLs, and only PNG and JPEG.
  Pictures on the web are never downloaded; their descriptions are printed instead (reported as
  `remote-picture`).
- RTF formatting (fonts, colours, tables, pictures) of a `.msg` whose body is RTF but not
  encapsulated HTML is not kept; its plain text is printed.
- `.msg` OLE object attachments are listed but not extracted, and named properties, S/MIME
  signed or encrypted content and calendar items are not interpreted. Signed or encrypted `.eml`
  parts are returned as attachments.
- Attached PDF or Office files are returned, not appended to the PDF.
- Text outside Windows-1252 needs `fonts` that cover it; PDF/A level U needs every font embedded.
