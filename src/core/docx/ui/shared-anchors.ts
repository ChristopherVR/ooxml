// Anchored ranges (bookmarks) in a document that several people edit. Each editor moves the ranges
// with its own edits and sends the result as an attribute, a whole list for its paragraph. Two
// things can then leave a list behind its text: a step session puts this person's unsent edits on
// top of received ones, and undo in a Yjs room takes back text beside a list someone else wrote.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import { AttrStep, StepMap } from 'prosemirror-transform';
import { edgeAssoc, type RangeRules } from '../range-rules';
import { sameAnchorList, sortAnchors, type TextAnchor } from '../text-anchors';
import { collectAnchors, mapAnchors, type PlacedAnchor } from './anchor-mapping';
import { changedRanges, type ChangedRange } from './changed-ranges';

/** On a received transaction: how many of its steps came from the other authors. */
export const RECEIVED_STEPS_META = 'docx-received-steps';

export const receivedSteps = (tr: Transaction): number | undefined => {
	const count: unknown = tr.getMeta(RECEIVED_STEPS_META);
	return typeof count === 'number' ? count : undefined;
};

/** The places of each name, to compare: `start@4 end@9`. */
function placesByName(anchors: readonly PlacedAnchor[]): Map<string, string> {
	const places = new Map<string, string>();
	for (const { name, edge, pos } of anchors)
		places.set(name, `${places.get(name) ?? ''} ${edge}@${pos}`);
	return places;
}

/**
 * Moves anchors through a rebase, which takes this person's edits out and puts them back: a
 * mapping that knows both keeps a place inside text that only went out and came back.
 */
function throughRebase(
	anchors: readonly PlacedAnchor[],
	{ mapping }: Transaction,
	rules: RangeRules,
): PlacedAnchor[] {
	const moved = anchors.map((anchor) => ({
		...anchor,
		pos: mapping.map(
			anchor.pos,
			anchor.block && anchor.edge === 'end' ? 1 : edgeAssoc(rules, anchor.edge),
		),
	}));
	const at = (list: readonly PlacedAnchor[], name: string, edge: string) =>
		list.find((anchor) => anchor.name === name && anchor.edge === edge)?.pos;
	return moved.filter(({ name }) => {
		const [from, to] = [at(anchors, name, 'start'), at(anchors, name, 'end')];
		if (from === undefined || to === undefined || from >= to) return true;
		return at(moved, name, 'start')! < at(moved, name, 'end')!;
	});
}

/**
 * The anchors after `tr` received steps under unsent ones, and what it changed: the others' ranges
 * moved through this person's edits, and the ranges this person added, moved or deleted as they
 * are here. Undefined where nothing was unsent: the received steps then say it all.
 */
export function rebasedAnchors(
	tr: Transaction,
	attr: string,
	rules: RangeRules,
): { placed: PlacedAnchor[]; changed: ChangedRange[] } | undefined {
	const count = receivedSteps(tr);
	const unsent: unknown = tr.getMeta('rebased');
	if (count === undefined || typeof unsent !== 'number' || !unsent) return undefined;
	const at = (index: number) => collectAnchors(tr.docs[index] ?? tr.doc, attr);
	const { maps } = tr.mapping;
	const mine = collectAnchors(tr.before, attr);
	const edits = maps
		.slice(0, unsent)
		.reverse()
		.map((map) => map.invert());
	const followed = placesByName(mapAnchors(at(unsent), edits, rules));
	const here = placesByName(mine);
	const own = new Set(
		[...followed.keys(), ...here.keys()].filter((name) => followed.get(name) !== here.get(name)),
	);
	const theirs = at(unsent + count).filter(({ name }) => !own.has(name));
	return {
		placed: [
			...mapAnchors(theirs, maps.slice(unsent + count), rules),
			...throughRebase(
				mine.filter(({ name }) => own.has(name)),
				tr,
				rules,
			),
		],
		changed: changedRanges(
			maps,
			tr.steps.flatMap((step, index) =>
				step instanceof AttrStep && step.attr === attr
					? [{ step: index, from: step.pos, to: step.pos + 1 }]
					: [],
			),
		),
	};
}

/** The one place two contents differ, as a step map, or undefined when they are equal. */
function difference(before: ProseMirrorNode, after: ProseMirrorNode): StepMap | undefined {
	const start = before.content.findDiffStart(after.content);
	const end = before.content.findDiffEnd(after.content);
	if (start === null || !end) return undefined;
	// Equal text on both sides can make the two ends overlap the start.
	const overlap = Math.max(0, start - Math.min(end.a, end.b));
	return new StepMap([start, end.a + overlap - start, end.b + overlap - start]);
}

/**
 * After undo or redo in a room: moves the anchors of each paragraph whose text changed under them.
 * A paragraph whose anchors came back with the undo, or that came back whole, holds its own.
 */
export function anchorsAfterRoomUndo(
	before: ProseMirrorNode,
	state: EditorState,
	attr: string,
	rules: RangeRules,
	derive?: (anchors: readonly TextAnchor[]) => Record<string, unknown>,
): Transaction | null {
	const held = new Map<string, ProseMirrorNode | null>();
	const anchorsOf = (node: ProseMirrorNode) => (node.attrs[attr] as TextAnchor[] | null) ?? [];
	const each = (doc: ProseMirrorNode, visit: (node: ProseMirrorNode, pos: number) => void) =>
		doc.descendants((node, pos) => {
			if (!node.isTextblock) return true;
			if (typeof node.attrs.id === 'string' && anchorsOf(node).length) visit(node, pos);
			return false;
		});
	each(before, (node) => {
		const { id } = node.attrs;
		held.set(id, held.has(id) ? null : node);
	});
	const { tr } = state;
	each(state.doc, (node, at) => {
		const old = held.get(node.attrs.id);
		const anchors = anchorsOf(node);
		if (!old || old === node || !sameAnchorList(anchorsOf(old), anchors)) return;
		const map = difference(old, node);
		if (!map) return;
		const placed = anchors.map((anchor) => ({ ...anchor, pos: anchor.offset }));
		const moved = sortAnchors(
			mapAnchors(placed, [map], rules).map(({ pos, ...anchor }) => ({ ...anchor, offset: pos })),
		);
		if (sameAnchorList(moved, anchors)) return;
		tr.setNodeAttribute(at, attr, moved.length ? moved : null);
		for (const [name, value] of Object.entries(derive?.(moved) ?? {}))
			tr.setNodeAttribute(at, name, value);
	});
	return tr.docChanged ? tr.setMeta('addToHistory', false) : null;
}
