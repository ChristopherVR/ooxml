// `ooxml-core/email`: e-mail import. `parseEml` reads RFC 5322 / MIME messages and `parseMsg`
// Outlook messages ([MS-OXMSG], with compressed RTF bodies) into one model; `exportEmailPdf`
// prints that model like Outlook's memo style. DOM-free and network-free. Not re-exported from the
// root entry: the .msg reader inlines ole2's CFB reader, and the PDF writer loads on first export.
export type {
	EmailAddress,
	EmailAttachment,
	EmailBody,
	EmailCalendarEvent,
	EmailCalendarAttendee,
	EmailCalendarTime,
	EmailMessage,
	EmailNotice,
} from './model';
export { parseCalendar } from './calendar';
export {
	DEFAULT_EMAIL_LIMITS,
	EmailFormatError,
	EmailLimitError,
	type EmailLimitCode,
	type EmailLimits,
	type EmailReadOptions,
} from './limits';
export { parseEml } from './eml';
export { parseMsg } from './msg';
export { decompressRtf } from './rtf-compressed';
export { rtfBody, type RtfBody } from './rtf-body';
export {
	emailHtmlBlocks,
	emailTextBlocks,
	type EmailBlock,
	type EmailBackgroundImage,
	type EmailBlockSpacing,
	type EmailBorder,
	type EmailBoxRow,
	type EmailBoxStyle,
	type EmailHtmlFlow,
	type EmailHtmlOptions,
	type EmailInline,
	type EmailParagraph,
	type EmailTableCell,
	type EmailTableRow,
	type EmailTextStyle,
} from './html-flow';
export {
	exportEmailPdf,
	type EmailAppendedFile,
	type EmailAppendOptions,
	type EmailPdfOptions,
	type EmailPdfReport,
	type EmailPdfResult,
} from './pdf-export';
export { EmailLoadError } from './on-demand';
export { parseEmail } from './detect';
export {
	exportEmailHtml,
	type EmailHtmlExportOptions,
	type EmailHtmlExportResult,
} from './html-export';
