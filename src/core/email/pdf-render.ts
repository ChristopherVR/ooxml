// Prints a message like Outlook's memo style: an optional heading over a thick rule, the From,
// Sent, To, Cc, Subject and Attachments fields, then the HTML (or plain text) body.

import type { PdfImageResource } from '../pdf/write/index';
import { emailHtmlBlocks, emailTextBlocks, type EmailBlock } from './html-flow';
import type { EmailAddress, EmailAttachment, EmailMessage } from './model';
import type { EmailPdfLabels, EmailPdfOptions, EmailPdfReport, EmailPdfResult } from './pdf-export';
import { breakLines, PdfFlow, type PdfWriter, type Run } from './pdf-flow';

const SIZES = { a4: { width: 595.28, height: 841.89 }, letter: { width: 612, height: 792 } };
const LABELS: EmailPdfLabels = {
	from: 'From:',
	sent: 'Sent:',
	to: 'To:',
	cc: 'Cc:',
	bcc: 'Bcc:',
	subject: 'Subject:',
	attachments: 'Attachments:',
};
const HEADING_SCALE = [2, 1.6, 1.35, 1.15, 1, 0.9];
const INDENT = 22;

const formatAddress = ({ name, address }: EmailAddress): string =>
	name && address && name !== address ? `${name} <${address}>` : (name ?? address ?? '');

export function formatSent(date: Date, options: EmailPdfOptions): string {
	try {
		return new Intl.DateTimeFormat(options.locale ?? 'en-US', {
			dateStyle: 'full',
			timeStyle: 'short',
			...(options.timeZone && { timeZone: options.timeZone }),
		}).format(date);
	} catch {
		return date.toISOString();
	}
}

export function renderEmailPdf(
	writer: PdfWriter,
	message: EmailMessage,
	options: EmailPdfOptions,
): EmailPdfResult {
	const { buildVectorPdf, pdfALevel, staticPdfFonts } = writer;
	const size =
		typeof options.pageSize === 'object' ? options.pageSize : SIZES[options.pageSize ?? 'a4'];
	const margin = options.margin ?? 54;
	if (!(margin >= 0 && 2 * margin < Math.min(size.width, size.height) - 72))
		throw new RangeError('The page margin leaves no room for text.');
	const fontSize = Math.min(Math.max(options.fontSize ?? 11, 4), 72);
	const fonts = staticPdfFonts({
		...(options.fonts && { fonts: options.fonts }),
		...(options.pdfA && { pdfA: true }),
	});
	const flow = new PdfFlow(
		writer,
		{ ...size, margin },
		{
			fonts,
			family: options.fontFamily ?? 'Calibri',
			monospace: options.monospaceFamily ?? 'Courier New',
		},
		options.maxPages ?? 2000,
	);
	const omitted = new Map<string, string>();
	const notes = new Set<string>(message.warnings);
	const labels = { ...LABELS, ...options.labels };
	const listed = message.attachments.filter((attachment) => !attachment.inline);

	if (options.heading) {
		for (const line of breakLines(
			flow,
			[{ text: options.heading, size: fontSize * 1.45, bold: true }],
			flow.contentWidth,
		))
			flow.line(line, flow.left, fontSize * 1.45);
	}
	flow.rule(2.25, { r: 0, g: 0, b: 0 });
	const labelWidth = Math.max(
		fontSize * 7.5,
		...Object.values(labels).map(
			(label) => flow.measure({ text: label, size: fontSize, bold: true }) + fontSize,
		),
	);
	const field = (label: string, value: string) => {
		if (!value) return;
		const valueWidth = Math.max(flow.contentWidth - labelWidth, fontSize * 4);
		const lines = breakLines(flow, [{ text: value, size: fontSize }], valueWidth);
		flow.ensure(fontSize * 1.25);
		const y = flow.y;
		flow.line([{ text: label, size: fontSize, bold: true }], flow.left, fontSize);
		flow.y = y;
		for (const line of lines) flow.line(line, flow.left + labelWidth, fontSize);
	};
	if (message.from) field(labels.from, formatAddress(message.from));
	if (message.date) field(labels.sent, formatSent(message.date, options));
	field(labels.to, message.to.map(formatAddress).join('; '));
	field(labels.cc, message.cc.map(formatAddress).join('; '));
	if (options.includeBcc) field(labels.bcc, message.bcc.map(formatAddress).join('; '));
	field(labels.subject, message.subject);
	field(labels.attachments, listed.map((attachment) => attachment.name).join('; '));
	flow.y += fontSize;

	let body: EmailPdfReport['body'] = 'none';
	let blocks: EmailBlock[] = [];
	if (message.body.html !== undefined) {
		const html = emailHtmlBlocks(message.body.html);
		blocks = html.blocks;
		body = 'html';
		for (const reason of html.simplified) omitted.set('table', reason);
	} else if (message.body.text !== undefined) {
		blocks = emailTextBlocks(message.body.text);
		body = 'text';
	}
	const pictures = new PictureResolver(writer, message.attachments, omitted);
	for (const block of blocks) paintBlock(flow, block, fontSize, pictures);

	if (flow.missingGlyphs)
		omitted.set(
			'glyphs',
			'Some characters have no glyph in a standard PDF font; pass `fonts` that cover them.',
		);
	const pages = flow.pages;
	const level = pdfALevel(pages);
	const bytes = buildVectorPdf(pages, {
		...(message.subject && { title: message.subject }),
		...(message.from && { author: formatAddress(message.from) }),
		...(options.pdfA && { pdfA: true, pdfALevel: level }),
		...(options.date && { date: options.date }),
	});
	if (options.pdfA && level !== 'U')
		notes.add('PDF/A needs every font embedded: pass `fonts` for the text families.');
	const report: EmailPdfReport = {
		pages: pages.length,
		body,
		embeddedFonts: [
			...new Set(pages.flatMap((page) => [...page.embeddedFonts.values()].map((f) => f.family))),
		],
		substitutedFonts: [...new Set(pages.flatMap((page) => [...page.fonts.values()]))],
		omitted: [...omitted].map(([kind, reason]) => ({ kind, reason })),
		notes: [...notes],
		...(options.pdfA && { pdfA: { part: 2 as const, level, conformant: level === 'U' } }),
	};
	return { bytes, report, attachments: listed };
}

/** Pictures of the body: `cid:` attachments and `data:` URLs. Nothing is fetched. */
class PictureResolver {
	readonly #byId = new Map<string, EmailAttachment>();
	readonly #cache = new Map<string, PdfImageResource | undefined>();
	constructor(
		readonly writer: PdfWriter,
		attachments: readonly EmailAttachment[],
		readonly omitted: Map<string, string>,
	) {
		for (const attachment of attachments)
			if (attachment.contentId) this.#byId.set(attachment.contentId.toLowerCase(), attachment);
	}
	resolve(src: string): PdfImageResource | undefined {
		if (this.#cache.has(src)) return this.#cache.get(src);
		let resource: PdfImageResource | undefined;
		if (/^cid:/i.test(src)) {
			let id = src.slice(4);
			try {
				id = decodeURIComponent(id);
			} catch {
				// Keep the id as written.
			}
			const attachment = this.#byId.get(id.toLowerCase());
			resource = attachment ? this.#picture(attachment.bytes) : undefined;
			if (!resource)
				this.omitted.set(
					'picture',
					'A picture that is missing or not PNG or JPEG is shown by its description.',
				);
		} else if (/^data:/i.test(src)) {
			resource = this.writer.pdfDataPictureResource(src);
			if (!resource)
				this.omitted.set(
					'picture',
					'A picture that is missing or not PNG or JPEG is shown by its description.',
				);
		} else if (src) {
			this.omitted.set(
				'remote-picture',
				'Pictures on the web are not downloaded; their descriptions are printed instead.',
			);
		}
		if (this.#cache.size < 1000) this.#cache.set(src, resource);
		return resource;
	}
	#picture(bytes: Uint8Array): PdfImageResource | undefined {
		try {
			return this.writer.pdfPictureResource(bytes);
		} catch {
			return undefined;
		}
	}
}

function paintBlock(flow: PdfFlow, block: EmailBlock, base: number, pictures: PictureResolver) {
	if (block.kind === 'rule') {
		flow.rule();
		return;
	}
	const size = block.heading ? base * (HEADING_SCALE[block.heading - 1] ?? 1) : base;
	const x = flow.left + block.indent * INDENT;
	const width = Math.max(flow.contentWidth - block.indent * INDENT, base * 4);
	let runs: Run[] = [];
	let first = true;
	const emit = (keepEmpty: boolean) => {
		const lines = runs.length || keepEmpty ? breakLines(flow, runs, width) : [];
		for (const line of lines) {
			if (first && block.marker) {
				// The marker shares its item's first line.
				flow.ensure(size * 1.25);
				const y = flow.y;
				flow.line([{ text: block.marker, size }], x - INDENT * 0.8, size);
				flow.y = y;
			}
			first = false;
			flow.line(line, x, size);
		}
		runs = [];
	};
	for (const inline of block.inlines) {
		if (inline.kind === 'text') {
			const { kind: _kind, ...style } = inline;
			runs.push({ ...style, size, ...(block.heading && { bold: true }) });
		} else if (inline.kind === 'break') emit(true);
		else {
			const resource = pictures.resolve(inline.src);
			if (resource) {
				emit(false);
				flow.image(resource, x, width, inline.width, inline.height);
				first = false;
			} else if (inline.alt) runs.push({ text: `[${inline.alt}]`, size, italic: true });
		}
	}
	if (runs.length || first) emit(true);
	if (!block.preformatted) flow.y += size * (block.heading ? 0.5 : 0.35);
}
