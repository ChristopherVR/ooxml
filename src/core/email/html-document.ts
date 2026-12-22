// A parsed message as one self-contained HTML document: the memo-style header block of the PDF
// export, then the sanitised body (`html-sanitize`) with `cid:` pictures inlined as `data:` URLs.
// A Content Security Policy that allows only inline styles and `data:` pictures backs up the
// sanitiser, so the document never loads anything when a browser opens or prints it.

import { encodeBase64 } from '../digest/base64';
import { headerFields, describeNotices } from './header-fields';
import type { EmailHtmlExportOptions, EmailHtmlExportResult } from './html-export';
import { BODY_CLASS, escapeHtml, isRasterPictureDataUrl, sanitizeEmailHtml } from './html-sanitize';
import { readEmailHtml } from './html-flow';
import type { EmailAttachment, EmailMessage } from './model';
import { AttachedPictures, pictureSources } from './shown-pictures';
import { oneLine } from './trim';

const MAX_INLINE_PICTURE_BYTES = 12 * 1024 * 1024;
const MAX_INLINE_PICTURES_TOTAL_BYTES = 24 * 1024 * 1024;

const PICTURE_TYPES = /^image\/(png|jpeg|gif|webp|bmp)$/;
const SIGNATURES: [RegExp, number[]][] = [
	[/png/, [0x89, 0x50, 0x4e, 0x47]],
	[/jpeg/, [0xff, 0xd8, 0xff]],
	[/gif/, [0x47, 0x49, 0x46, 0x38]],
	[/webp/, [0x52, 0x49, 0x46, 0x46]],
	[/bmp/, [0x42, 0x4d]],
];

/** The picture type of `bytes` by their signature, or `undefined` (an SVG never qualifies). */
function pictureType(attachment: EmailAttachment): string | undefined {
	for (const [type, signature] of SIGNATURES)
		if (signature.every((byte, index) => attachment.bytes[index] === byte)) {
			const mime = `image/${type.source}`;
			return PICTURE_TYPES.test(mime) ? mime : undefined;
		}
	return undefined;
}

const HEADER_CSS = `body{margin:0;padding:24px;font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#000;background:#fff}
.ooxml-email-header{margin-bottom:16px}
.ooxml-email-heading{font-size:16pt;font-weight:bold;margin:0 0 4px}
.ooxml-email-rule{border:0;border-top:3px solid #000;margin:0 0 4px}
.ooxml-email-fields{border-collapse:collapse}
.ooxml-email-fields th{text-align:left;vertical-align:top;padding:0 12px 0 0;white-space:nowrap}
.ooxml-email-fields td{padding:0}
.ooxml-email-text{white-space:pre-wrap;font-family:Consolas,'Courier New',monospace;margin:0}
.ooxml-email-picture{font-style:italic}
div.ooxml-email-body{position:relative!important;overflow:auto!important;contain:paint!important;isolation:isolate!important}
@media print{body{padding:0}}`;

const CSP =
	"default-src 'none'; img-src data:; style-src 'unsafe-inline'; form-action 'none'; base-uri 'none'";

export function emailHtmlDocument(
	message: EmailMessage,
	options: EmailHtmlExportOptions,
): EmailHtmlExportResult {
	const attached = new AttachedPictures(message.attachments);
	/** The files whose pictures the document holds. */
	const included = new Set<EmailAttachment>();
	const omitted = new Map<string, string>();
	const notInterpreted = describeNotices(message);
	if (notInterpreted) omitted.set('not-interpreted', notInterpreted);
	const requested = options.maxInlinePictureBytes;
	let pictureBytesLeft =
		requested !== undefined && Number.isSafeInteger(requested) && requested >= 0
			? Math.min(requested, MAX_INLINE_PICTURES_TOTAL_BYTES)
			: MAX_INLINE_PICTURES_TOTAL_BYTES;
	const reservePicture = (bytes: number): boolean => {
		if (bytes > MAX_INLINE_PICTURE_BYTES || bytes > pictureBytesLeft) return false;
		pictureBytesLeft -= bytes;
		return true;
	};
	const picture = (src: string): string | null | undefined => {
		if (/^data:/i.test(src)) {
			if (src.length > MAX_INLINE_PICTURE_BYTES) return null;
			const data = src.replace(/\s+/g, '');
			if (!isRasterPictureDataUrl(data)) return undefined;
			if (!reservePicture(data.length)) return null;
			for (const file of attached.files(data)) included.add(file);
			return data;
		}
		const attachment = attached.byId(src);
		const type = attachment && pictureType(attachment);
		if (!attachment || !type) return undefined;
		const prefix = `data:${type};base64,`;
		const bytes = prefix.length + Math.ceil(attachment.bytes.length / 3) * 4;
		if (!reservePicture(bytes)) return null;
		included.add(attachment);
		return prefix + encodeBase64(attachment.bytes);
	};
	let body = '';
	let css = '';
	let printed: EmailHtmlExportResult['report']['body'] = 'none';
	if (message.body.html !== undefined) {
		const safe = sanitizeEmailHtml(message.body.html, { picture });
		body = safe.html;
		css = safe.css;
		printed = 'html';
		if (safe.pictures.remote)
			omitted.set(
				'remote-picture',
				'Pictures on the web are not included; their descriptions are shown instead.',
			);
		if (safe.pictures.limited)
			omitted.set(
				'picture-budget',
				'Pictures that exceed the inline size limit are shown by their descriptions, when available.',
			);
		if (safe.pictures.missing)
			omitted.set(
				'picture',
				'A picture that is missing or not PNG, JPEG, GIF, WebP or BMP is shown by its description.',
			);
	} else if (message.body.text !== undefined) {
		body = `<pre class="ooxml-email-text">${escapeHtml(message.body.text)}</pre>`;
		printed = 'text';
	}
	// A picture that the body holds but hides does not count as shown.
	const visible = new Set<EmailAttachment>();
	if (included.size)
		for (const src of pictureSources(readEmailHtml(message.body.html ?? '').blocks))
			for (const file of attached.files(src)) if (included.has(file)) visible.add(file);
	const listed = message.attachments.filter((attachment) => !visible.has(attachment));
	const fields = headerFields(message, options, listed)
		.map(
			([label, value]) =>
				`<tr><th scope="row">${escapeHtml(label)}</th><td>${escapeHtml(value)}</td></tr>`,
		)
		.join('');
	const heading = options.heading
		? `<p class="ooxml-email-heading">${escapeHtml(options.heading)}</p>`
		: '';
	const lang = options.locale ? ` lang="${escapeHtml(options.locale)}"` : '';
	const html = `<!DOCTYPE html>
<html${lang}><head><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="${CSP}">
<meta name="referrer" content="no-referrer">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${escapeHtml(oneLine(message.subject, 1000))}</title>
<style>
${HEADER_CSS}
${css}
</style></head>
<body><header class="ooxml-email-header">${heading}<hr class="ooxml-email-rule"><table class="ooxml-email-fields">${fields}</table></header>
<div class="${BODY_CLASS}">${body}</div>
</body></html>
`;
	return {
		html,
		report: { body: printed, omitted: [...omitted].map(([kind, reason]) => ({ kind, reason })) },
		attachments: listed,
	};
}
