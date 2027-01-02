// Prints a message like Outlook's memo style: an optional heading over a thick rule, the From,
// Sent, To, Cc, Subject and Attachments fields, then the HTML (or plain text) body laid out with
// its tables, boxes and backgrounds, scaled to the page width when it is wider.

import type { AppendBudget } from './append-files';
import { prepareEmailPictures } from './email-metafiles';
import {
	DEFAULT_LABELS,
	describeNotices,
	formatAddress,
	headerFields,
	shownName,
} from './header-fields';
import { emailTextBlocks, readEmailHtml, type EmailBlock } from './html-flow';
import type { EmailStyleSheet } from './html-style';
import { layoutBlocks, MAX_FRAMED_BOXES, type LayoutContext } from './layout-blocks';
import { intrinsic, requiredWidth } from './layout-intrinsic';
import { bidiParagraph } from './layout-bidi';
import { lineSlice, breakItems, type Item } from './layout-text';
import { layoutTable, tableIntrinsic } from './layout-table';
import type { EmailAttachment, EmailMessage } from './model';
import type {
	EmailAppendedFile,
	EmailPdfOptions,
	EmailPdfReport,
	EmailPdfResult,
} from './pdf-export';
import { pageSize, PdfFlow, type PdfWriter } from './pdf-flow';
import { onDemand } from './on-demand';
import { OptionalParts } from './optional-parts';
import { PictureResolver } from './pictures';
import { readEmailDrawings } from './svg-drawing';
import { oneLine } from './trim';

/** The narrowest a wide layout is scaled to, as a share of its width. */
const MIN_SCALE = 0.3;

export { formatSent } from './header-fields';

/** What printing a message shares with the messages attached to it. */
interface AttachedState {
	budget?: AppendBudget;
	depth: number;
	/** Set to print again without the files, when they could not be joined to the message. */
	failed?: EmailAppendedFile[];
}

export async function renderEmailPdf(
	writer: PdfWriter,
	message: EmailMessage,
	options: EmailPdfOptions,
	attached: AttachedState = { depth: 0 },
): Promise<EmailPdfResult> {
	const { buildVectorPdf, pdfALevel, staticPdfFonts } = writer;
	const size = pageSize(options);
	const { margin } = size;
	if (!(margin >= 0 && 2 * margin < Math.min(size.width, size.height) - 72))
		throw new RangeError('The page margin leaves no room for text.');
	const fontSize = Math.min(Math.max(options.fontSize ?? 11, 4), 72);
	const openType = writer.hasOpenTypeFont(options.fonts)
		? await writer.loadOpenTypeReader()
		: undefined;
	const fonts = staticPdfFonts({
		...(options.fonts && { fonts: options.fonts }),
		...(options.pdfA && { pdfA: true }),
		...(openType && { openType }),
	});
	const flow = new PdfFlow(
		writer,
		size,
		{
			fonts,
			family: options.fontFamily ?? 'Calibri',
			monospace: options.monospaceFamily ?? 'Courier New',
		},
		options.maxPages ?? 2000,
	);
	const omitted = new Map<string, string>();
	const notes = new Set<string>(message.warnings);
	const parts = new OptionalParts(notes);

	let body: EmailPdfReport['body'] = 'none';
	let blocks: EmailBlock[] = [];
	let sheet: EmailStyleSheet | undefined;
	let grid: LayoutContext['grid'];
	if (message.body.html !== undefined) {
		let html = readEmailHtml(message.body.html, { fontSize });
		if (html.grids) {
			grid = await parts.load('The layout of grids', () => import('./grid-layout'));
			// Until then the grids are blocks; they are read again as rows and columns.
			if (grid) html = readEmailHtml(message.body.html, { fontSize }, grid.gridBlock);
		}
		blocks = html.blocks;
		sheet = html.sheet;
		body = 'html';
		if (html.simplified.length) omitted.set('layout', html.simplified.join(' '));
	} else if (message.body.text !== undefined) {
		blocks = emailTextBlocks(message.body.text);
		body = 'text';
	}
	const pictures = new PictureResolver(writer, message.attachments, omitted);
	await prepareEmailPictures(
		blocks,
		pictures,
		(options.fonts ?? []).map(({ data }) => data),
	);
	const drawings = sheet && (await readEmailDrawings(blocks, { writer, pictures, sheet, parts }));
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
		grid,
		table: layoutTable,
		intrinsic: (block) => intrinsic([block], context, (table) => tableIntrinsic(table, context)),
	};
	const slices = layoutBlocks(blocks, 0, flow.contentWidth / scale, 'FFFFFF', context);
	// The header above the body lists every file that the body does not show.
	const shown = pictures.shown(slices, scale);
	const listed = message.attachments.filter((attachment) => !shown.has(attachment));
	if (options.header !== false) printHeader(flow, message, options, fontSize, listed);
	for (const slice of slices) flow.place(slice, scale);
	if (context.unframed) {
		const layout = omitted.get('layout');
		const note = `Boxes nested more than ${MAX_FRAMED_BOXES} deep are printed without backgrounds or borders.`;
		omitted.set('layout', layout ? `${layout} ${note}` : note);
	}

	const appended = attached.failed
		? { files: attached.failed, parts: [] }
		: options.appendAttachments && listed.length
			? await appendListed(writer, listed, options, attached)
			: undefined;
	if (appended) printAppended(flow, appended.files, options, fontSize);
	const notInterpreted = describeNotices(message);
	if (notInterpreted) omitted.set('not-interpreted', notInterpreted);

	if (drawings?.simplified || flow.simplifiedDrawing)
		omitted.set(
			'drawing',
			'Parts of an SVG drawing that cannot be printed (filters, some patterns, masks and reused elements) are left out or drawn plain.',
		);
	if (flow.missingGlyphs)
		omitted.set(
			'glyphs',
			'Some characters have no glyph in a standard PDF font; pass `fonts` that cover them.',
		);
	const pages = flow.pages;
	const level = pdfALevel(pages);
	let bytes = buildVectorPdf(pages, {
		...(message.subject && { title: oneLine(message.subject, 1000) }),
		...(message.from && { author: formatAddress(message.from) }),
		...(options.pdfA && { pdfA: true, pdfALevel: level }),
		...(options.date && { date: options.date }),
	});
	if (options.pdfA && level !== 'U')
		notes.add('PDF/A needs every font embedded: pass `fonts` for the text families.');
	if (appended?.parts.length) {
		const { mergePdfs, openForMerge } = await onDemand(import('../pdf/merge'), 'The PDF joiner');
		// Each file was copied within its limits already.
		const limits = { maxObjects: Infinity, maxBytes: Infinity, maxAnnotations: Infinity };
		try {
			const document = await openForMerge(bytes, { maxFileBytes: Infinity, maxPages: Infinity });
			const own = { document, title: oneLine(message.subject, 200) || 'Message' };
			({ bytes } = await mergePdfs([own, ...appended.parts].map((part) => ({ ...part, limits }))));
		} catch {
			const reason = 'the files could not be joined to the message';
			const failed = appended.files.map(({ name, reason: own }) => ({
				name,
				pages: 0,
				reason: own ?? reason,
			}));
			return renderEmailPdf(writer, message, options, { ...attached, failed });
		}
	}
	const report: EmailPdfReport = {
		pages: pages.length + (appended?.files.reduce((sum, file) => sum + file.pages, 0) ?? 0),
		...(appended && { appended: appended.files }),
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

/** Print the listed files as PDF pages; an attached message prints its own files, up to a depth. */
async function appendListed(
	writer: PdfWriter,
	listed: readonly EmailAttachment[],
	options: EmailPdfOptions,
	attached: AttachedState,
) {
	const { AppendBudget: Budget, appendFiles } = await onDemand(
		import('./append-files'),
		'The printer of attached files',
	);
	const budget = attached.budget ?? new Budget(options.appendAttachments);
	const depth = attached.depth + 1;
	const { heading: _heading, ...nested } = options;
	const print = (message: EmailMessage) =>
		renderEmailPdf(writer, message, { ...nested, maxPages: budget.pages }, { budget, depth });
	return appendFiles(listed, budget, options, writer, depth <= budget.maxDepth ? print : undefined);
}

/**
 * The list of attached files: a number, the name, and in a column of its own how many pages the
 * file adds or why it is left out, so that no name can pass for the exporter's words.
 */
function printAppended(
	flow: PdfFlow,
	files: readonly EmailAppendedFile[],
	options: EmailPdfOptions,
	fontSize: number,
): void {
	const lines = (text: string, width: number, bold = false) => {
		const items: Item[] = [{ kind: 'text', run: { text, size: fontSize, ...(bold && { bold }) } }];
		const bidi = bidiParagraph(flow, items, 'ltr');
		return breakItems(flow, bidi.items, width).map((line) => bidi.order(line));
	};
	flow.place({ height: fontSize, ops: [] });
	const title = options.labels?.appended ?? DEFAULT_LABELS.appended;
	for (const line of lines(title, flow.contentWidth, true))
		flow.place(lineSlice(line, 0, fontSize, 'FFFFFF'));
	const nameAt = fontSize * 2.5;
	const statusAt = nameAt + (flow.contentWidth - nameAt) * 0.55;
	files.forEach(({ name, pages, reason, notes }, index) => {
		const status = reason
			? `Not added: ${reason}.`
			: `${pages} page${pages === 1 ? '' : 's'}${notes ? ', with parts left out' : ''}.`;
		const columns = [
			{ x: 0, lines: lines(`${index + 1}.`, nameAt) },
			{ x: nameAt, lines: lines(shownName(name), statusAt - nameAt - fontSize) },
			{ x: statusAt, lines: lines(status, flow.contentWidth - statusAt) },
		];
		for (let row = 0; columns.some((column) => row < column.lines.length); row++) {
			const parts = columns.flatMap(({ x, lines: own }) => {
				const line = own[row];
				return line ? [lineSlice(line, x, fontSize, 'FFFFFF')] : [];
			});
			flow.place({
				height: Math.max(...parts.map((part) => part.height)),
				ops: parts.flatMap((part) => part.ops),
			});
		}
	});
}

/** The heading, the thick rule and the label / value fields. */
function printHeader(
	flow: PdfFlow,
	message: EmailMessage,
	options: EmailPdfOptions,
	fontSize: number,
	listed: readonly EmailAttachment[],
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
	for (const [label, value] of headerFields(message, options, listed)) {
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
