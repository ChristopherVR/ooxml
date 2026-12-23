/**
 * What an edited speaker-notes paragraph keeps of the paragraph it was read from, and the bullet
 * and indent the notes editor gave it.
 */
import { EMU_PER_PIXEL } from '../../../../units/index';
import type { TextSegment, XmlObject } from '../../types';
import { mergeOrderedXml } from '../../utils/ordered-xml-merge';

const BULLET_TYPES = ['a:buNone', 'a:buAutoNum', 'a:buChar', 'a:buBlip'] as const;
const BULLET_FONTS = ['a:buFontTx', 'a:buFont'] as const;

/** CT_TextParagraphProperties child order. */
export const PARAGRAPH_CHILD_ORDER = [
	'a:lnSpc',
	'a:spcBef',
	'a:spcAft',
	'a:buClrTx',
	'a:buClr',
	'a:buSzTx',
	'a:buSzPct',
	'a:buSzPts',
	...BULLET_FONTS,
	...BULLET_TYPES,
	'a:tabLst',
	'a:defRPr',
	'a:extLst',
] as const;

/** Give the segment that starts a notes paragraph that paragraph's own properties. */
export function attachParagraphSource(
	paragraph: XmlObject,
	segments: readonly TextSegment[],
	start: number,
): void {
	const first = segments[start];
	const source: XmlObject = {};
	for (const key of ['a:pPr', 'a:endParaRPr']) {
		if (paragraph[key] !== undefined) {
			source[key] = paragraph[key];
		}
	}
	if (first) {
		first.tableParagraph = source;
	}
}

/** The fields that make a segment the `a:br` it was read from. */
export function lineBreakFields(br: unknown): Partial<TextSegment> {
	const properties = br && typeof br === 'object' ? (br as XmlObject)['a:rPr'] : undefined;
	return {
		isLineBreak: true,
		...(properties && typeof properties === 'object'
			? { breakRunProperties: properties as Record<string, unknown> }
			: {}),
	};
}

/** The segment that starts each paragraph, as the paragraph writer splits them. */
function paragraphStarts(segments: readonly TextSegment[]): Array<TextSegment | undefined> {
	const starts: Array<TextSegment | undefined> = [];
	let start: TextSegment | undefined;
	for (const segment of segments) {
		start ??= segment;
		const breaks = segment.isLineBreak
			? 0
			: segment.isParagraphBreak
				? 1
				: String(segment.text ?? '').split('\n').length - 1;
		for (let index = 0; index < breaks; index++) {
			starts.push(start);
			start = undefined;
		}
	}
	starts.push(start);
	return starts;
}

/** The source of every paragraph, or `undefined` when the segments carry none at all. */
export function notesParagraphSources(
	segments: readonly TextSegment[] | undefined,
): Array<XmlObject | undefined> | undefined {
	if (!segments?.some((segment) => segment.tableParagraph)) {
		return undefined;
	}
	return paragraphStarts(segments).map((start) => start?.tableParagraph);
}

/**
 * Write the bullet (`bulletInfo`) and indent (`style.paragraphMarginLeft`, px) the editor set on a
 * paragraph's first segment over that paragraph's source properties, keeping all the others.
 */
export function applyNotesParagraphEdits(
	paragraphs: XmlObject[],
	segments: readonly TextSegment[],
	sources: ReadonlyArray<XmlObject | undefined> | undefined,
): XmlObject[] {
	const starts = paragraphStarts(segments);
	return paragraphs.map((paragraph, index) => {
		const start = starts[index];
		const margin = start?.style?.paragraphMarginLeft;
		if (!start || (!start.bulletInfo && margin === undefined)) {
			return paragraph;
		}
		const built = asObject(paragraph['a:pPr']);
		const children = new Map<string, XmlObject | null>();
		if (start.bulletInfo) {
			for (const key of [...BULLET_FONTS, ...BULLET_TYPES]) {
				children.set(key, asObject(built?.[key]) ?? null);
			}
		}
		const pPr = mergeOrderedXml(
			asObject(sources?.[index]?.['a:pPr']) ?? built,
			margin !== undefined && Number.isFinite(margin)
				? { marL: String(Math.min(51206400, Math.max(0, Math.round(margin * EMU_PER_PIXEL)))) }
				: {},
			children,
			PARAGRAPH_CHILD_ORDER,
		);
		const { 'a:pPr': _properties, ...content } = paragraph;
		return Object.keys(pPr).length > 0 ? { 'a:pPr': pPr, ...content } : content;
	});
}

function asObject(value: unknown): XmlObject | undefined {
	return value && typeof value === 'object' ? (value as XmlObject) : undefined;
}
