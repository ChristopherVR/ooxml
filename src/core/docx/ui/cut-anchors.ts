// A range cut with its text, kept to come back where that text is pasted (Word moves a bookmark
// with cut text, range-rules.ts). The cut text and the edges' places in it are remembered; a paste
// of the same text puts back the edges of every range of a name the document no longer holds.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import { OBJECT } from '../inline-marker-positions';
import type { PlacedAnchor } from './anchor-mapping';
import { isPasteOrDrop, pastedRanges } from './pasted-ranges';

/** Ranges a cut took with its text: their edges from the cut's start, and what was cut. */
export interface CutRanges {
	size: number;
	/** What the pasted text must be; undefined when it is known to be what was copied. */
	text?: string;
	/** It begins inside a paragraph. */
	inText: boolean;
	anchors: PlacedAnchor[];
}

const clipText = (doc: ProseMirrorNode, from: number, to: number) =>
	doc.textBetween(from, to, '\n', OBJECT);

const startsInText = (doc: ProseMirrorNode, pos: number) => doc.resolve(pos).parent.inlineContent;

/** The ranges of `anchors` that lie whole in `from`..`to` of `doc`, for a copy to bring along. */
export function copiedRanges(
	doc: ProseMirrorNode,
	from: number,
	to: number,
	anchors: readonly PlacedAnchor[],
): CutRanges | null {
	/** How many edges of each name are inside; none of a name that has one outside. */
	const inside = new Map<string, number>();
	for (const { name, pos } of anchors)
		inside.set(name, pos >= from && pos <= to ? (inside.get(name) ?? 0) + 1 : -Infinity);
	const whole = anchors.filter(({ name }) => inside.get(name)! > 1);
	if (!whole.length) return null;
	return {
		size: to - from,
		inText: startsInText(doc, from),
		anchors: whole.map((anchor) => ({ ...anchor, pos: anchor.pos - from })),
	};
}

/** The ranges a cut of `state`'s selection deleted (`anchors` less those it `kept`). */
export function cutRanges(
	state: EditorState,
	anchors: readonly PlacedAnchor[],
	kept: readonly PlacedAnchor[],
): CutRanges | null {
	const { from, to } = state.selection;
	const left = new Set(kept.map((anchor) => anchor.name));
	const taken = anchors.filter(
		(anchor) => !left.has(anchor.name) && anchor.pos >= from && anchor.pos <= to,
	);
	if (!taken.length) return null;
	const relative = taken.map((anchor) => ({ ...anchor, pos: anchor.pos - from }));
	return {
		size: to - from,
		text: clipText(state.doc, from, to),
		inText: startsInText(state.doc, from),
		anchors: relative,
	};
}

/** The cut ranges, at the paste of their text, that no range of the same name is left for. */
export function pastedCut(
	cut: CutRanges,
	trs: readonly Transaction[],
	doc: ProseMirrorNode,
	left: readonly PlacedAnchor[],
): PlacedAnchor[] {
	const names = new Set(left.map((anchor) => anchor.name));
	for (const range of pastedRanges(trs, isPasteOrDrop)) {
		// Text that goes into an empty paragraph can bring its own paragraph around it.
		const from = range.from + Number(cut.inText && !startsInText(doc, range.from));
		const to = from + cut.size;
		if (to > range.to || range.to - to > 1) continue;
		if (cut.text !== undefined && clipText(doc, from, to) !== cut.text) continue;
		return cut.anchors
			.filter((anchor) => !names.has(anchor.name))
			.map((anchor) => ({ ...anchor, pos: from + anchor.pos }));
	}
	return [];
}
