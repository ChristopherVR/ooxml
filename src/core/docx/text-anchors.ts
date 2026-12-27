// Bookmarks inside paragraphs are kept as anchors: one per edge of a range, at a character
// position of the paragraph that holds it. A range may start in one paragraph and end in another,
// so each paragraph lists only the edges it holds. Positions count characters the way the writer
// does (`positionText`): a field marker, picture, equation, note reference or break counts as one.
// The editor moves anchors through each edit (`ooxml-core/docx/ui` anchor-mapping.ts) and the
// writer puts the markers back at them (range-markers.ts). Comment ranges are not anchors: the
// runs they cover carry them (`commentIds`), and the editor keeps them as marks.
import { runPositions } from './inline-marker-positions';
import type { Paragraph } from './model-paragraph';
import type { TextRun } from './model-run';

/** One edge of a named range, at a character position of its paragraph. */
export interface TextAnchor {
	name: string;
	edge: 'start' | 'end';
	offset: number;
	/**
	 * The marker sits between blocks, not in the paragraph: before it for a start (offset 0),
	 * after its paragraph mark for an end. Such markers stay where they are on save.
	 */
	block?: true;
	/** First 0-based table column (`w:colFirst`) of a table-column bookmark, on its `start` anchor. */
	colFirst?: number;
	/** Last 0-based table column (`w:colLast`) of a table-column bookmark, on its `start` anchor. */
	colLast?: number;
}

/** A paragraph's anchors and the runs they were placed among. */
export interface ParagraphAnchors {
	/**
	 * A fingerprint of the runs the anchors were placed among (`anchorBasis`). Runs changed by code
	 * that did not move the anchors no longer match it, and the writer then moves the markers
	 * with a text diff instead.
	 */
	basis: string;
	anchors: TextAnchor[];
}

/** The paragraph's length in anchor positions. */
export const paragraphTextLength = (runs: readonly TextRun[]): number => runPositions(runs).at(-1)!;

/** A fingerprint of `runs`: their length and a hash of their content. */
export function anchorBasis(runs: readonly TextRun[]): string {
	const content = JSON.stringify(runs);
	let hash = 0x811c9dc5;
	for (let index = 0; index < content.length; index++)
		hash = Math.imul(hash ^ content.charCodeAt(index), 0x01000193);
	return `${paragraphTextLength(runs)}:${(hash >>> 0).toString(36)}`;
}

/** Anchors placed among these runs. */
export const paragraphAnchors = (
	runs: readonly TextRun[],
	anchors: readonly TextAnchor[],
): ParagraphAnchors => ({ basis: anchorBasis(runs), anchors: sortAnchors(anchors) });

/** Whether `anchors` were placed among exactly these runs. */
export function anchorsCurrent(
	runs: readonly TextRun[],
	anchors: ParagraphAnchors | undefined,
): anchors is ParagraphAnchors {
	return anchors !== undefined && anchors.basis === anchorBasis(runs);
}

/**
 * `paragraph` with `runs` that differ in the ids they name alone, not in their text: the anchors
 * stay where they are and hold for the new runs too.
 */
export function withRenumberedRuns(paragraph: Paragraph, runs: TextRun[]): Paragraph {
	const { bookmarkAnchors } = paragraph;
	return {
		...paragraph,
		runs,
		...(anchorsCurrent(paragraph.runs, bookmarkAnchors) && {
			bookmarkAnchors: { ...bookmarkAnchors, basis: anchorBasis(runs) },
		}),
	};
}

/**
 * Anchors in document order: by position; at one position the end of a range that closes there
 * comes first, then starts, then the end of an empty range (which follows its own start).
 */
export function sortAnchors<T extends TextAnchor>(anchors: readonly T[]): T[] {
	const empty = new Set<string>();
	const starts = new Map<string, number>();
	for (const anchor of anchors) if (anchor.edge === 'start') starts.set(anchor.name, anchor.offset);
	for (const anchor of anchors)
		if (anchor.edge === 'end' && starts.get(anchor.name) === anchor.offset) empty.add(anchor.name);
	const rank = (anchor: T) => (anchor.edge === 'start' ? 1 : empty.has(anchor.name) ? 2 : 0);
	return [...anchors].sort((a, b) => a.offset - b.offset || rank(a) - rank(b));
}

/** Names of the ranges that start inside the paragraph (not between blocks), in order. */
export function anchorStartNames(anchors: readonly TextAnchor[]): string[] {
	return anchors
		.filter((anchor) => anchor.edge === 'start' && !anchor.block)
		.map((anchor) => anchor.name);
}

/** Whether two anchor lists hold the same edges in the same order. */
export function sameAnchorList(
	a: readonly TextAnchor[] | null | undefined,
	b: readonly TextAnchor[] | null | undefined,
): boolean {
	const left = a ?? [];
	const right = b ?? [];
	return (
		left.length === right.length &&
		left.every((anchor, index) => {
			const other = right[index]!;
			return (
				anchor.name === other.name &&
				anchor.edge === other.edge &&
				anchor.offset === other.offset &&
				Boolean(anchor.block) === Boolean(other.block) &&
				anchor.colFirst === other.colFirst &&
				anchor.colLast === other.colLast
			);
		})
	);
}

/**
 * `anchors` and a range over the whole paragraph (0 to `length`) for each of `names` without an
 * anchor: code that names a bookmark without placing it (a table of contents entry) means the
 * paragraph.
 */
export function withWholeParagraphRanges(
	anchors: readonly TextAnchor[],
	names: readonly string[],
	length: number,
): TextAnchor[] {
	const result = [...anchors];
	const placed = new Set(anchors.map((anchor) => anchor.name));
	for (const name of names) {
		if (placed.has(name)) continue;
		placed.add(name);
		result.push({ name, edge: 'start', offset: 0 }, { name, edge: 'end', offset: length });
	}
	return result;
}

const NO_ANCHORS: readonly TextAnchor[] = [];

const isColumn = (value: unknown) =>
	value === undefined || (Number.isInteger(value) && (value as number) >= 0);

/** The anchors in an editor attribute, where a co-author's editor can have put anything. */
export function storedAnchors(value: unknown): readonly TextAnchor[] {
	if (!Array.isArray(value)) return NO_ANCHORS;
	const isAnchor = (item: Partial<TextAnchor> | null | undefined) =>
		typeof item?.name === 'string' &&
		Number.isInteger(item.offset) &&
		item.offset! >= 0 &&
		(item.edge === 'start' || item.edge === 'end') &&
		isColumn(item.colFirst) &&
		isColumn(item.colLast);
	return value.every(isAnchor) ? value : value.filter(isAnchor);
}
