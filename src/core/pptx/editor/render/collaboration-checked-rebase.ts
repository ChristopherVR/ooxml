import { deepEqual } from '../../../opc/model-equality';
import { byPlace, diffWords, withEdits, wordClashes } from '../../../text/words';
import type { PptxSlide, TextSegment } from '../../index';
import { MAX_MERGED_LENGTH } from './collaboration-paragraphs';
import { rebaseSlides } from './collaboration-rebase';

/** A checked rebase never returns a partially resolved deck on failure. */
export type SlideRebaseResult =
	| { status: 'merged'; slides: PptxSlide[] }
	| { status: 'conflict'; slideId: string; elementId?: string; field: string }
	| { status: 'unsupported' };

type Fields = Record<string, unknown>;

/** The checked path only accepts existing items, matched one to one in the same order. */
function sameIds(lists: readonly (readonly { id: string }[])[]): boolean {
	const first = lists[0]!;
	return (
		new Set(first.map((item) => item.id)).size === first.length &&
		lists.every(
			(items) =>
				items.length === first.length &&
				items.every(
					(item, i) => typeof item.id === 'string' && item.id !== '' && item.id === first[i]!.id,
				),
		)
	);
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
	const mine = diffWords(base, local);
	const theirs = diffWords(base, room);
	if (wordClashes(base, mine, theirs).length) return false;
	const edits = [...mine, ...theirs].sort(byPlace);
	// The editor can keep two insertions at the same position. A host should choose their order.
	if (edits.some((edit, i) => edit.start === edits[i - 1]?.start)) return false;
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
 * Nested fields are checked as a whole. Use rebaseSlides for the editor's best-effort policy.
 */
export function tryRebaseSlides(
	base: readonly PptxSlide[],
	local: readonly PptxSlide[],
	room: PptxSlide[],
): SlideRebaseResult {
	try {
		const inputs = [base, local, room];
		if (!sameIds(inputs)) return { status: 'unsupported' };
		const slides = rebaseSlides(base, local, room);
		if (!sameIds([room, slides])) return { status: 'unsupported' };
		for (const [index, slide] of slides.entries()) {
			const versions = [base[index]!, local[index]!, room[index]!, slide];
			if (!sameIds(versions.map((version) => version.elements))) return { status: 'unsupported' };
			const slideId = slide.id;
			// Report the shape that caused a warning before checking the slide's warnings.
			for (const [i, element] of slide.elements.entries()) {
				const shapes = versions.map((version) => version.elements[i]!);
				if (shapes.some((shape) => shape.type !== element.type)) return { status: 'unsupported' };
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
