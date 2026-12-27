import { deepEqual } from '../../../opc/model-equality';
import { byPlace, withEdits, wordClashes } from '../../../text/words';
import { diffWordsFirst } from '../../../text/words-first';
import { parseShapeId } from '../../core/utils/shape-ids';
import type { PptxSlide, TextSegment } from '../../index';
import { MAX_MERGED_LENGTH } from './collaboration-paragraphs';
import { rebaseSlides } from './collaboration-rebase';

/** A checked rebase never returns a partially resolved deck on failure. */
export type SlideRebaseResult =
	| { status: 'merged'; slides: PptxSlide[] }
	| { status: 'conflict'; slideId: string; elementId?: string; field: string }
	| { status: 'unsupported' };

type Fields = Record<string, unknown>;

/** Editor IDs can name a different shape at the same position after a package reload. */
function sameIds<T extends { id: string }>(
	lists: readonly (readonly T[])[],
	nativeId: (item: T) => string | undefined,
): boolean {
	const first = lists[0]!;
	if (lists.some((items) => items.length !== first.length)) return false;
	const editorIds = new Set<string>();
	const nativeIds = new Set<number>();
	for (const [i, item] of first.entries()) {
		const id = nativeId(item);
		const number = parseShapeId(id, true);
		if (typeof item.id !== 'string' || !item.id || editorIds.has(item.id)) return false;
		if (typeof id !== 'string' || number === undefined || nativeIds.has(number)) return false;
		if (lists.some((items) => items[i]!.id !== item.id || nativeId(items[i]!) !== id)) return false;
		editorIds.add(item.id);
		nativeIds.add(number);
	}
	return true;
}

function sameStructure(decks: readonly (readonly PptxSlide[])[]): boolean {
	if (!sameIds(decks, (slide) => slide.slideId)) return false;
	return decks[0]!.every((slide, index) => {
		const id = Number(slide.slideId);
		if (id < 256 || id > 0x7fffffff) return false;
		const lists = decks.map((deck) => deck[index]!.elements);
		return (
			sameIds(lists, (shape) => shape.shapeId) &&
			slide.elements.every((shape, i) => lists.every((items) => items[i]!.type === shape.type))
		);
	});
}

/** Verify the result against both sets of edits, not just the winner chosen by the editor. */
function keepsBothTexts(records: Fields[]): boolean {
	const texts: string[] = [];
	let format: Omit<TextSegment, 'text'> | undefined;
	for (const record of records) {
		const runs = record.textSegments;
		if (!Array.isArray(runs) || runs.length !== 1) return false;
		const { text, ...style } = runs[0] as TextSegment;
		if (typeof text !== 'string' || (record.text !== undefined && record.text !== text))
			return false;
		format ??= style;
		if (!deepEqual(format, style)) return false;
		texts.push(text);
	}
	const [base, local, room, result] = texts;
	if (base.length + local.length + room.length > MAX_MERGED_LENGTH) return false;
	const mine = diffWordsFirst(base, local);
	const theirs = diffWordsFirst(base, room);
	if (wordClashes(base, mine, theirs).length) return false;
	const edits = [...mine, ...theirs].sort(byPlace);
	// The editor can keep two insertions at the same position. A host should choose their order.
	const starts = new Set(mine.map(({ start }) => start));
	if (theirs.some(({ start }) => starts.has(start))) return false;
	return withEdits(base, edits) === result;
}

/** Every field must have its sole change, both identical changes, or both independent text edits. */
function conflictField(versions: object[], slide: boolean): string | undefined {
	const records = versions as Fields[];
	const keys = new Set(records.flatMap((record) => Object.keys(record)));
	if (!slide && keys.has('textSegments')) {
		// The scalar text mirrors the runs. Never verify the two independently.
		const bodies = records.map(({ text, textSegments }) => ({ text, textSegments }));
		if (!keepsField(bodies) && !keepsBothTexts(records)) return 'textSegments';
		keys.delete('textSegments');
		keys.delete('text');
	}
	if (slide) keys.delete('elements');
	for (const key of keys) {
		if (!keepsField(records.map((record) => record[key]))) return key;
	}
	return undefined;
}

function keepsField([base, local, room, result]: unknown[]): boolean {
	if (deepEqual(local, base)) return deepEqual(result, room);
	return deepEqual(result, local) && (deepEqual(room, base) || deepEqual(room, local));
}

/**
 * Rebase edits to existing slides and shapes without accepting a silent winner. Returns the first
 * conflicting field, or unsupported for structural changes, ambiguous identities or failed reads.
 * Requires matching editor and native IDs for slides and top-level shapes in the same deck.
 * Nested fields are checked as a whole. Use rebaseSlides for the editor's best-effort policy.
 */
export function tryRebaseSlides(
	base: readonly PptxSlide[],
	local: readonly PptxSlide[],
	room: PptxSlide[],
): SlideRebaseResult {
	try {
		if (!sameStructure([base, local, room])) return { status: 'unsupported' };
		const slides = rebaseSlides(base, local, room);
		if (!sameStructure([base, slides])) return { status: 'unsupported' };
		for (const [index, slide] of slides.entries()) {
			const versions = [base[index]!, local[index]!, room[index]!, slide];
			const slideId = slide.id;
			// Report the shape that caused a warning before checking the slide's warnings.
			for (const [i, element] of slide.elements.entries()) {
				const shapes = versions.map((version) => version.elements[i]!);
				const key = conflictField(shapes, false);
				if (key !== undefined)
					return { status: 'conflict', slideId, elementId: element.id, field: key };
			}
			const field = conflictField(versions, true);
			if (field !== undefined) return { status: 'conflict', slideId, field };
		}
		return { status: 'merged', slides };
	} catch {
		return { status: 'unsupported' };
	}
}
