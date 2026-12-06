// A range cut with its text, kept to come back where that text is pasted (Word moves a bookmark
// with cut text, range-rules.ts). The cut text and the edges' places in it are remembered; a paste
// of the same text puts back the edges of every range of a name the document no longer holds.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import { OBJECT } from '../inline-marker-positions';
import type { PlacedAnchor } from './anchor-mapping';
import { pastedRanges } from './pasted-ranges';

/** Ranges a cut took with its text: their edges from the cut's start, and what was cut. */
export interface CutRanges {
	size: number;
	text: string;
	anchors: PlacedAnchor[];
}

const clipText = (doc: ProseMirrorNode, from: number, to: number) =>
	doc.textBetween(from, to, '\n', OBJECT);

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
	return { size: to - from, text: clipText(state.doc, from, to), anchors: relative };
}

/** The cut ranges, at the paste of their text, that no range of the same name is left for. */
export function pastedCut(
	cut: CutRanges,
	trs: readonly Transaction[],
	doc: ProseMirrorNode,
	left: readonly PlacedAnchor[],
): PlacedAnchor[] {
	const names = new Set(left.map((anchor) => anchor.name));
	const range = pastedRanges(trs).find(
		({ from, to }) => to - from === cut.size && clipText(doc, from, to) === cut.text,
	);
	if (!range) return [];
	return cut.anchors
		.filter((anchor) => !names.has(anchor.name))
		.map((anchor) => ({ ...anchor, pos: range.from + anchor.pos }));
}
