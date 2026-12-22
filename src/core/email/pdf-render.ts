// Prints a message like Outlook's memo style: an optional heading over a thick rule, the From,
// Sent, To, Cc, Subject and Attachments fields, then the HTML (or plain text) body laid out with
// its tables, boxes and backgrounds, scaled to the page width when it is wider.

import { DEFAULT_LABELS, describeNotices, formatAddress, headerFields } from './header-fields';
import { emailTextBlocks, readEmailHtml, type EmailBlock } from './html-flow';
import type { EmailStyleSheet } from './html-style';
import { layoutBlocks, MAX_FRAMED_BOXES, type LayoutContext } from './layout-blocks';
import { intrinsic, requiredWidth } from './layout-intrinsic';
import { bidiParagraph } from './layout-bidi';
import { lineSlice, breakItems, type Item } from './layout-text';
import { layoutTable, tableIntrinsic } from './layout-table';
import type { EmailMessage } from './model';
import type { EmailPdfOptions, EmailPdfReport, EmailPdfResult } from './pdf-export';
import { PdfFlow, type PdfWriter } from './pdf-flow';
import { PictureResolver } from './pictures';
import { readEmailDrawings } from './svg-drawing';

const SIZES = { a4: { width: 595.28, height: 841.89 }, letter: { width: 612, height: 792 } };
/** The narrowest a wide layout is scaled to, as a share of its width. */
const MIN_SCALE = 0.3;

export { formatSent } from './header-fields';

export async function renderEmailPdf(
	writer: PdfWriter,
	message: EmailMessage,
	options: EmailPdfOptions,
): Promise<EmailPdfResult> {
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
	const listed = message.attachments.filter((attachment) => !attachment.inline);

	if (options.header !== false) printHeader(flow, message, options, fontSize);

	let body: EmailPdfReport['body'] = 'none';
	let blocks: EmailBlock[] = [];
	let sheet: EmailStyleSheet | undefined;
	if (message.body.html !== undefined) {
		const html = readEmailHtml(message.body.html, { fontSize });
		blocks = html.blocks;
		sheet = html.sheet;
		body = 'html';
		if (html.simplified.length) omitted.set('layout', html.simplified.join(' '));
	} else if (message.body.text !== undefined) {
		blocks = emailTextBlocks(message.body.text);
		body = 'text';
	}
	const pictures = new PictureResolver(writer, message.attachments, omitted);
	const drawings = sheet && (await readEmailDrawings(blocks, { writer, pictures, sheet }));
	const required = requiredWidth(blocks);
	const scale =
		required > flow.contentWidth ? Math.max(flow.contentWidth / required, MIN_SCALE) : 1;
	if (scale < 1)
		notes.add(
			`The body is ${Math.round(required / 0.75)} pixels wide; it was scaled to the page width.`,
		);
	const context: LayoutContext = {
		flow,
		base: fontSize,
		pictures,
		drawings: drawings?.found ?? new Map(),
		backgrounds: options.backgrounds !== false,
		maxImageHeight: flow.contentHeight / scale,
		frames: 0,
		unframed: false,
		table: layoutTable,
		intrinsic: (block) => intrinsic([block], context, (table) => tableIntrinsic(table, context)),
	};
	for (const slice of layoutBlocks(blocks, 0, flow.contentWidth / scale, 'FFFFFF', context))
		flow.place(slice, scale);
	if (context.unframed) {
		const layout = omitted.get('layout');
		const note = `Boxes nested more than ${MAX_FRAMED_BOXES} deep are printed without backgrounds or borders.`;
		omitted.set('layout', layout ? `${layout} ${note}` : note);
	}

	const notInterpreted = describeNotices(message);
	if (notInterpreted) omitted.set('not-interpreted', notInterpreted);

	if (drawings?.simplified || flow.simplifiedDrawing)
		omitted.set(
			'drawing',
			'Parts of an SVG drawing that cannot be printed (filters, masks, patterns, reused symbols) are left out.',
		);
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

/** The heading, the thick rule and the label / value fields. */
function printHeader(
	flow: PdfFlow,
	message: EmailMessage,
	options: EmailPdfOptions,
	fontSize: number,
): void {
	/** The lines of a value, its right-to-left words in display order. */
	const lines = (value: string, size: number, width: number, bold = false) => {
		const items: Item[] = [{ kind: 'text', run: { text: value, size, ...(bold && { bold }) } }];
		const bidi = bidiParagraph(flow, items, 'ltr');
		return breakItems(flow, bidi.items, width).map((line) => bidi.order(line));
	};
	if (options.heading) {
		const size = fontSize * 1.45;
		for (const line of lines(options.heading, size, flow.contentWidth, true))
			flow.place(lineSlice(line, 0, size, 'FFFFFF'));
	}
	flow.place({
		height: 2.25 + 6,
		ops: [{ kind: 'rect', x: 0, y: 3, w: flow.contentWidth, h: 2.25, color: '000000' }],
	});
	const labels = { ...DEFAULT_LABELS, ...options.labels };
	const labelWidth = Math.max(
		fontSize * 7.5,
		...Object.values(labels).map(
			(label) => flow.measure({ text: label, size: fontSize, bold: true }) + fontSize,
		),
	);
	const valueWidth = Math.max(flow.contentWidth - labelWidth, fontSize * 4);
	for (const [label, value] of headerFields(message, options)) {
		lines(value, fontSize, valueWidth).forEach((line, index) => {
			const slice = lineSlice(line, labelWidth, fontSize, 'FFFFFF');
			if (!index) {
				const head = lineSlice(lines(label, fontSize, labelWidth, true)[0]!, 0, fontSize, 'FFFFFF');
				slice.ops.unshift(...head.ops);
			}
			flow.place(slice);
		});
	}
	flow.place({ height: fontSize, ops: [] });
}
