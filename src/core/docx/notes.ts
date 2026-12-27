// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type { Block, InlineImage, Note, TextRun } from './model';
import { cellSourceBlocks } from './cell-blocks';
import { mapBlockParagraphsDeep } from './document-paragraphs';
import { children, getW, parseXml, type XmlElement } from './xml';

const skippedTypes = new Set(['separator', 'continuationSeparator']);

/** `setDrawingWrap(image, 'inline')`, without the commands of `drawing-wrap.ts` in the loader. */
function inLine({ anchored: _anchored, placement, ...image }: InlineImage): InlineImage {
	const effectExtentPx = placement?.effectExtentPx;
	return { ...image, ...(effectExtentPx && { inlineEffectExtentPx: effectExtentPx }) };
}

/**
 * Word lays a floating picture of a note out in line with the note's text, wherever its anchor would
 * put it, and lets no picture there float (Word 16.0.20625). Its `wp:anchor` stays in the file. A
 * legacy VML picture keeps its place, which cannot change.
 */
function drawingsInLine(blocks: Block[]): Block[] {
	const floats = ({ image }: TextRun) => image?.anchored && !image.vmlFloat;
	return mapBlockParagraphsDeep(blocks, (paragraph) =>
		paragraph.runs.some(floats)
			? {
					...paragraph,
					runs: paragraph.runs.map((run) =>
						floats(run) ? { ...run, image: inLine(run.image!) } : run,
					),
				}
			: paragraph,
	);
}

/** Parses `word/footnotes.xml` or `word/endnotes.xml`, skipping Word's separator marks. */
export function parseNotesPart(
	xml: string,
	kind: 'footnote' | 'endnote',
	parseBlocks: (container: XmlElement, idPrefix: string) => Block[],
): Note[] {
	const document = parseXml(xml);
	const tag = kind === 'footnote' ? 'footnote' : 'endnote';
	const idPrefix = kind === 'footnote' ? 'fn' : 'en';
	const notes: Note[] = [];
	for (const element of children(document.documentElement, tag)) {
		const type = getW(element, 'type');
		// The footnote continuation notice is a separator story (`parseFootnoteSeparators`); an
		// endnote one stays a note so that its id stays taken.
		if (type && (skippedTypes.has(type) || (kind === 'footnote' && type === 'continuationNotice')))
			continue;
		const id = getW(element, 'id');
		if (!id) continue;
		const blocks = parseBlocks(element, `${idPrefix}${id}-`);
		notes.push({ id, blocks: drawingsInLine(blocks) });
	}
	return notes;
}

/** Separator stories are separate from numbered notes and never receive note numbers. */
export function parseFootnoteSeparators(
	xml: string,
	parseBlocks: (container: XmlElement, idPrefix: string) => Block[],
	kind: 'footnote' | 'endnote' = 'footnote',
): { separator?: Note; continuationSeparator?: Note; continuationNotice?: Note } {
	const root = parseXml(xml).documentElement;
	const result: { separator?: Note; continuationSeparator?: Note; continuationNotice?: Note } = {};
	const prefix = kind === 'footnote' ? 'fn' : 'en';
	for (const element of children(root, kind)) {
		const type = getW(element, 'type');
		if (type !== 'separator' && type !== 'continuationSeparator' && type !== 'continuationNotice')
			continue;
		// Split mixed-content runs so the rule retains its position among surrounding text.
		for (const run of Array.from(element.getElementsByTagNameNS(root.namespaceURI!, 'r'))) {
			const content = Array.from(run.childNodes)
				.filter((child): child is XmlElement => child.nodeType === 1)
				.filter((child) => child.localName !== 'rPr');
			if (content.length < 2 || !content.some((child) => skippedTypes.has(child.localName)))
				continue;
			const props = children(run, 'rPr')[0];
			for (const child of content) {
				const split = run.cloneNode(false) as XmlElement;
				if (props) split.appendChild(props.cloneNode(true));
				split.appendChild(child.cloneNode(true));
				run.parentNode!.insertBefore(split, run);
			}
			run.parentNode!.removeChild(run);
		}
		result[type] = {
			id: getW(element, 'id') ?? type,
			blocks: parseBlocks(element, `${prefix}-${type}-`),
		};
	}
	return result;
}

const romanNumerals: [number, string][] = [
	[1000, 'M'],
	[900, 'CM'],
	[500, 'D'],
	[400, 'CD'],
	[100, 'C'],
	[90, 'XC'],
	[50, 'L'],
	[40, 'XL'],
	[10, 'X'],
	[9, 'IX'],
	[5, 'V'],
	[4, 'IV'],
	[1, 'I'],
];
function toRoman(value: number): string {
	let remaining = Math.max(1, Math.round(value));
	let result = '';
	for (const [amount, numeral] of romanNumerals) {
		while (remaining >= amount) {
			result += numeral;
			remaining -= amount;
		}
	}
	return result || 'I';
}
function toLetters(value: number): string {
	let remaining = Math.max(1, Math.round(value));
	let result = '';
	while (remaining > 0) {
		remaining--;
		result = String.fromCharCode(97 + (remaining % 26)) + result;
		remaining = Math.floor(remaining / 26);
	}
	return result || 'a';
}

/** Renders a 1-based note number in a Word `w:numFmt` display format. */
export function formatNoteNumber(value: number, format: string | undefined): string {
	switch (format) {
		case 'upperRoman':
			return toRoman(value);
		case 'lowerRoman':
			return toRoman(value).toLowerCase();
		case 'upperLetter':
			return toLetters(value).toUpperCase();
		case 'lowerLetter':
			return toLetters(value);
		case 'decimalZero':
			return value < 10 ? `0${value}` : String(value);
		case 'numberInDash':
			return `- ${value} -`;
		default:
			return String(value);
	}
}

type NoteReference = NonNullable<TextRun['noteReference']>;

/** Collects each referenced note once, including custom marks, in first-reference order. */
export function noteReferencesInOrder(
	blocks: Block[],
	kind: NoteReference['kind'],
): Map<string, NoteReference> {
	const order = new Map<string, NoteReference>();
	const visit = (items: Block[]) => {
		for (const block of items) {
			if (block.type === 'paragraph') {
				for (const run of block.runs) {
					const reference = run.noteReference;
					if (reference?.kind === kind && !order.has(reference.id))
						order.set(reference.id, reference);
				}
			} else {
				for (const row of block.rows) for (const cell of row) visit(cellSourceBlocks(cell));
			}
		}
	};
	visit(blocks);
	return order;
}

/** Assigns 1-based note numbers by first-reference order, skipping author's custom marks. */
export function numberNotesInOrder(
	blocks: Block[],
	kind: NoteReference['kind'],
): Map<string, number> {
	const order = new Map<string, number>();
	for (const [id, reference] of noteReferencesInOrder(blocks, kind))
		if (reference.customMark === undefined) order.set(id, order.size + 1);
	return order;
}
