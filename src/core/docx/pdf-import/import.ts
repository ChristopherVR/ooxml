import {
	openPdf,
	type PdfLimits,
	type PdfPageContent,
	type PdfPageImage,
	type PdfPageRule,
	type PdfTextSpan,
} from '../../pdf/index';
import { applyInternalLinks, applyOutline, resolveAnchors } from './anchors';
import { applyHighlights, applyLinks, applyRules, pageLines, type Line } from './lines';
import { assemble } from './assemble';
import { drawingSource, type DrawingSource } from './drawings';
import { placeDrawings, prepareDrawings } from './drawings-place';
import { attachFloats } from './floats';
import { extractEndnotes } from './endnotes';
import { extractFootnotes } from './footnotes';
import { applyLeaders, leaderTabs, plainTabStops } from './leaders';
import { noteParagraphs, type NoteContent } from './note-marks';
import { writePackage, type PictureBlock, type StoryContent } from './package';
import { buildParagraphs, rankHeadings, type ParagraphBlock, type TextArea } from './paragraphs';
import { anchorPagePictures } from './pictures';
import type { PdfImportReport, PdfOcrProvider } from './report';
import { rotatedText, type FloatingText } from './rotated';
import { extractStories, footOfOnlyPage, type RepeatedStory } from './stories';
import { findGrids } from './table-grid';
import { ruledTables, type TableBlock } from './tables';
import { assignLists } from './lists';
import { learnNoBreakSpaces } from './no-break';
import { laterPagesStories } from './later-pages';

export interface ImportPdfOptions {
	/** Pages to convert, 1-based and inclusive; all by default. */
	pages?: 'all' | { from: number; to: number };
	/** The password of an encrypted PDF (an empty user password opens without one). */
	password?: string;
	/** Detect running heads and feet and make them the header and footer (on by default). */
	headersFooters?: boolean;
	/** OCR for pages that are only a picture (none by default: such pages stay pictures). */
	ocr?: PdfOcrProvider;
	limits?: PdfLimits;
	signal?: AbortSignal;
}

/** The notice every converted document carries, as Word shows one. */
export const PDF_IMPORT_NOTICE =
	'This document was converted from a PDF. It may not look exactly like the original, especially if the PDF had many pictures or tables. Saving writes a Word document; the PDF itself is unchanged.';

function weightedQuantile(
	entries: readonly [number, number][],
	quantile: number,
	fallback: number,
): number {
	const valid = entries.filter(([, weight]) => weight > 0).sort((a, b) => a[0] - b[0]);
	if (!valid.length) return fallback;
	const total = valid.reduce((sum, [, weight]) => sum + weight, 0);
	const target = total * quantile;
	let acc = 0;
	for (const [value, weight] of valid) {
		acc += weight;
		if (acc >= target) return value;
	}
	return valid[valid.length - 1]![0];
}

function weightedMode<T>(entries: [T, number][], fallback: T): T {
	const weights = new Map<T, number>();
	for (const [value, weight] of entries) weights.set(value, (weights.get(value) ?? 0) + weight);
	let best = fallback;
	let max = 0;
	for (const [value, weight] of weights) if (weight > max) [best, max] = [value, weight];
	return best;
}

/** Where a picture would lie without its crop, which its bytes still hold. */
function wholeBox({ x, y, width, height, crop }: PdfPageImage) {
	if (!crop) return { x, y, width, height };
	const wide = width / (1 - crop.left - crop.right);
	const high = height / (1 - crop.top - crop.bottom);
	return { x: x - crop.left * wide, y: y - crop.top * high, width: wide, height: high };
}

function ocrSpans(
	words: { text: string; x: number; y: number; width: number; height: number }[],
): PdfTextSpan[] {
	return words
		.filter((word) => word.text.trim() && word.width > 0 && word.height > 0)
		.map((word) => ({
			text: word.text,
			x: word.x,
			y: word.y + word.height * 0.8,
			width: word.width,
			fontSize: word.height * 0.9,
			font: {
				name: 'Calibri',
				family: 'Calibri',
				bold: false,
				italic: false,
				serif: false,
				monospace: false,
			},
			color: '#000000',
			angle: 0,
			rise: 0,
		}));
}

interface PageWork {
	index: number;
	width: number;
	height: number;
	lines: Line[];
	pictures: (PictureBlock & { x: number })[];
	tables: TableBlock[];
	notes: string[];
	rules: PdfPageRule[];
	rotated: FloatingText[];
	/** The rules and paths no table or text took: the page's vector drawings. */
	drawing: DrawingSource;
	notesBottom?: number;
	scanned?: true;
}

async function readPage(
	content: PdfPageContent,
	ocr: PdfOcrProvider | undefined,
): Promise<PageWork> {
	const notes = [...content.notes];
	let spans = content.spans;
	const visible = spans.filter((span) => span.text.trim() && !span.invisible);
	const pictures = content.images.filter(
		(image): image is typeof image & { data: Uint8Array; format: 'png' | 'jpeg' } =>
			image.format !== 'unsupported' && !!image.data && image.width > 6 && image.height > 6,
	);
	for (const image of content.images)
		if (image.format === 'unsupported' && image.width > 6 && image.height > 6)
			notes.push(`A picture was left out: ${image.reason ?? 'it could not be read'}.`);
	const fullPage = pictures.find(
		(image) =>
			// A shading drawn as a picture is artwork, not a scan.
			!image.shading && image.width * image.height > content.width * content.height * 0.5,
	);
	let scanned: true | undefined;
	if (!visible.length && fullPage) {
		scanned = true;
		if (spans.length)
			notes.push(
				'The page is a scan with a text layer: its text was converted and the scan left out.',
			);
		else if (ocr) {
			const words = await ocr({
				index: content.index,
				width: content.width,
				height: content.height,
				image: { data: fullPage.data, format: fullPage.format, ...wholeBox(fullPage) },
			});
			// Words in the part of the scan that a clip hides are not on the page.
			const shown = (at: number, size: number, from: number, length: number) =>
				at + size / 2 >= from && at + size / 2 <= from + length;
			spans = ocrSpans(
				fullPage.crop
					? words.filter(
							(word) =>
								shown(word.x, word.width, fullPage.x, fullPage.width) &&
								shown(word.y, word.height, fullPage.y, fullPage.height),
						)
					: words,
			);
			notes.push('The page is a scan: its text comes from OCR and the scan was left out.');
		} else notes.push('The page is a scan without text: it was kept as a picture.');
	}
	const { lines: all } = pageLines(content.index, spans);
	const rotated = rotatedText(content.index, spans, 11);
	if (rotated.lines)
		notes.push(
			`Rotated text (${rotated.lines} line${rotated.lines === 1 ? '' : 's'}) was put in text boxes turned like the original.`,
		);
	// Table rules are not underlines: only the rules no table uses mark text.
	const { grids, rest } = findGrids(content.rules);
	const marks = applyRules(all, rest);
	for (const rule of applyHighlights(all, rest)) marks.add(rule);
	applyLinks(all, content.links);
	applyInternalLinks(all, content.links);
	applyLeaders(all);
	const { tables, lines } = ruledTables(content.index, all, grids, 11);
	const drawing = drawingSource(content.rules, content.paths ?? [], rest, marks, tables, content);
	const keep = scanned && spans.length ? pictures.filter((image) => image !== fullPage) : pictures;
	return {
		index: content.index,
		width: content.width,
		height: content.height,
		lines,
		pictures: keep.map((image) => ({
			kind: 'picture',
			page: content.index,
			top: image.y,
			data: image.data,
			format: image.format,
			width: image.width,
			height: image.height,
			align: 'left',
			x: image.x,
			...(image.alt ? { alt: image.alt } : {}),
			...(image.crop ? { crop: image.crop } : {}),
			...(image.shading ? { artwork: true } : {}),
		})),
		tables,
		notes,
		rules: content.rules,
		rotated: rotated.floats,
		drawing,
		...(scanned ? { scanned } : {}),
	};
}

export interface ConvertPdfResult {
	/** The converted document as .docx bytes. */
	docx: Uint8Array;
	report: PdfImportReport;
	/** The notices a document opened from it shows first (`PDF_IMPORT_NOTICE` and the report's notes). */
	warnings: string[];
}

/**
 * Converts `bytes` (a PDF) to a Word document's package. A host that already loads .docx files
 * opens `docx` the usual way; `importPdf` does both.
 */
export async function convertPdf(
	bytes: Uint8Array,
	options: ImportPdfOptions = {},
): Promise<ConvertPdfResult> {
	const reader = await openPdf(bytes, {
		...(options.password !== undefined ? { password: options.password } : {}),
		...(options.limits ? { limits: options.limits } : {}),
	});
	const range =
		options.pages && options.pages !== 'all' ? options.pages : { from: 1, to: reader.pageCount };
	const pages: PageWork[] = [];
	for (
		let index = Math.max(0, range.from - 1);
		index < Math.min(reader.pageCount, range.to);
		index++
	) {
		options.signal?.throwIfAborted();
		pages.push(await readPage(await reader.page(index), options.ocr));
	}
	if (!pages.length) throw new RangeError('The page range selects no page of the PDF.');
	const repeated: RepeatedStory[] = options.headersFooters === false ? [] : extractStories(pages);
	const pageAnchoredPictures = anchorPagePictures(pages);
	// Learnt over every line of the document, headers and footers included.
	learnNoBreakSpaces([
		...pages.flatMap((page) => [
			...page.lines,
			...page.tables.flatMap((table) =>
				table.cells.flatMap((cell) => cell.blocks.flatMap((block) => block.lines)),
			),
		]),
		...repeated.flatMap((story) => story.lines),
	]);
	// Table text counts for the body size, the fonts and the text area like any other text.
	const tableLines = (page: PageWork) =>
		page.tables.flatMap((table) =>
			table.cells.flatMap((cell) => cell.blocks.flatMap((block) => block.lines)),
		);
	const allLines = pages.flatMap((page) => [...page.lines, ...tableLines(page)]);
	const extents = pages
		.map((page) => [
			...page.lines,
			...page.tables.map((table) => ({
				left: table.left,
				right: table.left + table.columns.reduce((sum, width) => sum + width, 0),
			})),
		])
		.filter((boxes) => boxes.length);
	const bodySize = weightedMode(
		allLines.map((line) => [Math.round(line.size * 2) / 2, line.text.length]),
		11,
	);
	const family = weightedMode(
		allLines.flatMap((line) =>
			line.fragments.map(
				(fragment) => [fragment.font.family, fragment.text.length] as [string, number],
			),
		),
		'Calibri',
	);
	// Endnotes first: a footnote is only looked for on its mark's page and the next.
	const endnotes = extractEndnotes(pages, bodySize);
	const footnotes = extractFootnotes(pages, bodySize);
	// A one-page PDF shows no repetition: its foot is found by where it sits, once notes are off.
	if (options.headersFooters !== false && pages.length === 1 && !repeated.length) {
		const footer = footOfOnlyPage(pages[0]!, pageAnchoredPictures);
		if (footer) repeated.push(footer);
	}
	// A page number shown on page 2 of 2 only: a footer (or header) of the later pages (#736).
	if (options.headersFooters !== false)
		repeated.push(...laterPagesStories(pages, repeated, pageAnchoredPictures));
	const preparedDrawings = prepareDrawings(
		pages,
		[...footnotes, ...(endnotes?.notes ?? [])],
		bodySize,
	);
	const pageWidth0 = pages[0]!.width;
	const storyRights = repeated
		.flatMap((story) => story.lines.map((line) => line.right))
		.filter((r) => r <= pageWidth0 - 18);
	const pageLefts = extents.map((boxes): [number, number] => [
		Math.min(...boxes.map((box) => box.left)),
		boxes.length,
	]);
	const plausibleLefts = pageLefts.filter(([left]) => left <= pageWidth0 / 3);
	const bodyRight = weightedQuantile(
		extents.map((boxes): [number, number] => [
			Math.max(...boxes.map((box) => box.right)),
			boxes.length,
		]),
		0.75,
		540,
	);
	const area: TextArea = {
		left: weightedQuantile(plausibleLefts.length ? plausibleLefts : pageLefts, 0.25, 72),
		right: Math.max(bodyRight, ...storyRights),
	};
	const { blocks, sections, trailingBlankPages } = assemble(pages, area, bodySize, repeated);
	// Paragraphs in table cells count too, for links, bookmarks, headings and leaders.
	const paragraphBlocks = blocks.flatMap((block): ParagraphBlock[] =>
		block.kind === 'paragraph'
			? [block]
			: block.kind === 'table'
				? block.cells.flatMap((cell) => cell.blocks)
				: [],
	);
	rankHeadings(blocks.filter((block): block is ParagraphBlock => block.kind === 'paragraph'));
	const numbering = assignLists(blocks);
	applyOutline(paragraphBlocks, reader.outline);
	leaderTabs(paragraphBlocks, area);
	plainTabStops(paragraphBlocks, area);
	const unresolved = resolveAnchors(paragraphBlocks);
	attachFloats(
		blocks,
		sections,
		pages.flatMap((page) => page.rotated),
		bodySize,
	);
	placeDrawings(
		pages,
		[...footnotes, ...(endnotes?.notes ?? [])],
		blocks,
		sections,
		bodySize,
		preparedDrawings,
	);
	if (pageAnchoredPictures.size) {
		for (const [pageIndex, pics] of pageAnchoredPictures) {
			const host = blocks.find(
				(block): block is ParagraphBlock => block.kind === 'paragraph' && block.page === pageIndex,
			);
			if (host) {
				(host.anchoredPictures ??= []).push(...pics);
			} else {
				// No body paragraph on this page (e.g. table-only page): anchor to first paragraph overall.
				const fallback = blocks.find(
					(block): block is ParagraphBlock => block.kind === 'paragraph',
				);
				if (fallback) (fallback.anchoredPictures ??= []).push(...pics);
			}
		}
	}
	const toBlocks = (list: NoteContent[]) =>
		list.map((note) => ({
			id: note.id,
			...(note.customMark !== undefined ? { customMark: note.customMark } : {}),
			blocks: noteParagraphs(note.lines, area, bodySize),
		}));
	const noteBlocks = toBlocks(footnotes);
	const endnoteBlocks = toBlocks(endnotes?.notes ?? []);
	const firstSection = sections[0];
	const storyArea: TextArea = firstSection
		? { left: firstSection.margins.left, right: firstSection.width - firstSection.margins.right }
		: area;
	const stories: StoryContent[] = repeated.map((story) => {
		const storyBlocks = buildParagraphs(story.lines, storyArea, bodySize, {
			pageWidth: firstSection?.width ?? pageWidth0,
		}).map(({ heading: _heading, ...block }) => ({
			...block,
			spaceBefore: 0,
		}));
		leaderTabs(storyBlocks, storyArea);
		plainTabStops(storyBlocks, storyArea);
		return {
			kind: story.kind,
			blocks: storyBlocks,
			...(story.pictures?.length ? { pictures: story.pictures } : {}),
			pageNumber: (story.lines[0]?.page ?? 0) + 1,
			pageCount: reader.pageCount,
			...(story.laterPages ? { laterPages: true as const } : {}),
		};
	});
	const info = reader.info;
	const packageBytes = await writePackage({
		blocks,
		...(trailingBlankPages ? { trailingBlankPages } : {}),
		numbering,
		sections,
		stories,
		defaults: { family, size: bodySize },
		properties: {
			...(info.title ? { title: info.title } : {}),
			...(info.author ? { author: info.author } : {}),
			...(info.subject ? { subject: info.subject } : {}),
			...(info.keywords ? { keywords: info.keywords } : {}),
		},
		...(info.language ? { language: info.language } : {}),
		...(noteBlocks.length ? { footnotes: noteBlocks } : {}),
		...(endnotes && endnoteBlocks.length
			? {
					endnotes: endnoteBlocks,
					endnoteFormat: endnotes.format,
					...(endnotes.position ? { endnotePosition: endnotes.position } : {}),
				}
			: {}),
	});
	const notes: string[] = [];
	if (unresolved)
		notes.push(
			unresolved === 1
				? 'An internal link points to text that was not converted; it was left as plain text.'
				: `${unresolved} internal links point to text that was not converted; they were left as plain text.`,
		);
	if (reader.signed)
		notes.push('The PDF was digitally signed; the converted document has no signature.');
	if (pages.some((page) => page.scanned))
		notes.push('Some pages are scans; see the per-page notes.');
	const report: PdfImportReport = {
		pages: pages.map((page) => ({
			index: page.index,
			notes: page.notes,
			...(page.scanned ? { scanned: true as const } : {}),
		})),
		fonts: [
			...new Set(
				allLines.flatMap((line) => line.fragments.map((fragment) => fragment.font.family)),
			),
		].sort(),
		encrypted: reader.encrypted,
		...(reader.permissions ? { permissions: reader.permissions } : {}),
		signed: reader.signed,
		notes,
	};
	return { docx: packageBytes, report, warnings: [PDF_IMPORT_NOTICE, ...notes] };
}
