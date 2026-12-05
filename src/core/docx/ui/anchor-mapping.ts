// Named ranges anchored in paragraphs (bookmarks; comment ranges have the same problem) kept in a
// paragraph attribute as `TextAnchor`s at editor offsets, and moved through every edit the way
// Word moves a bookmark (measured with Word's COM automation, see the bookmarks notes):
// - an edge keeps its place before text inserted at it, so text typed at a range's start goes in
//   and text typed at its end stays out; a paragraph split at an edge behaves the same;
// - a range whose every character is deleted (or replaced) is deleted, and so is an empty range
//   strictly inside a deletion; an empty range at a deletion's edge stays;
// - splitting, joining and deleting paragraphs carry each edge to the paragraph its text is in.
// Because the anchors are node attributes, undo and redo restore them with the text.
import { Plugin, type EditorState, type PluginKey, type Transaction } from 'prosemirror-state';
import { AttrStep, type StepMap } from 'prosemirror-transform';
import { Fragment, Slice, type Node as ProseMirrorNode } from 'prosemirror-model';
import { sortAnchors, type TextAnchor } from '../text-anchors';

/** An anchor at an absolute document position. */
export interface PlacedAnchor extends TextAnchor {
	pos: number;
}

/** The anchors stored in `attr` of each textblock of `doc`, at document positions. */
export function collectAnchors(doc: ProseMirrorNode, attr: string): PlacedAnchor[] {
	const placed: PlacedAnchor[] = [];
	doc.descendants((node, pos) => {
		if (!node.isTextblock) return true;
		const anchors = node.attrs[attr] as TextAnchor[] | null | undefined;
		for (const anchor of anchors ?? [])
			placed.push({ ...anchor, pos: pos + 1 + Math.min(anchor.offset, node.content.size) });
		return false;
	});
	return placed;
}

/** Characters of `from`..`to` (before the map) the map deletes or replaces. */
function deletedWithin(map: StepMap, from: number, to: number): number {
	let deleted = 0;
	map.forEach((oldStart, oldEnd) => {
		deleted += Math.max(0, Math.min(to, oldEnd) - Math.max(from, oldStart));
	});
	return deleted;
}

/** Whether the map deletes text on both sides of `pos`. */
function deletedAround(map: StepMap, pos: number): boolean {
	let across = false;
	map.forEach((oldStart, oldEnd) => {
		if (oldStart < pos && pos < oldEnd) across = true;
	});
	return across;
}

/**
 * Moves anchors through the step maps of an edit by Word's rules (see the top of this file). A
 * block end (after a paragraph mark) takes in text typed at the end of its paragraph. Anchors of
 * a deleted range are left out.
 */
export function mapAnchors(
	anchors: readonly PlacedAnchor[],
	maps: readonly StepMap[],
): PlacedAnchor[] {
	const ranges = new Map<string, { start?: PlacedAnchor; end?: PlacedAnchor }>();
	for (const anchor of anchors) {
		const range = ranges.get(anchor.name) ?? {};
		range[anchor.edge] ??= anchor;
		ranges.set(anchor.name, range);
	}
	const result: PlacedAnchor[] = [];
	for (const { start, end } of ranges.values()) {
		let from = start?.pos;
		let to = end?.pos;
		let deleted = false;
		const assoc = (anchor: PlacedAnchor | undefined) =>
			anchor?.block && anchor.edge === 'end' ? 1 : -1;
		for (const map of maps) {
			if (from !== undefined && to !== undefined) {
				if (from < to) deleted = deletedWithin(map, from, to) >= to - from;
				else if (from === to) deleted = deletedAround(map, from);
				if (deleted) break;
			}
			if (from !== undefined) from = map.map(from, assoc(start));
			if (to !== undefined) to = map.map(to, assoc(end));
		}
		if (deleted) continue;
		if (start && from !== undefined) result.push({ ...start, pos: from });
		if (end && to !== undefined) result.push({ ...end, pos: Math.max(to, from ?? to) });
	}
	return result;
}

/** The textblock position (`before`) and offset an anchor at `pos` belongs to in `doc`. */
function home(
	doc: ProseMirrorNode,
	anchor: PlacedAnchor,
): { at: number; offset: number } | undefined {
	const pos = Math.max(0, Math.min(anchor.pos, doc.content.size));
	const $pos = doc.resolve(pos);
	if ($pos.parent.isTextblock) return { at: $pos.before(), offset: $pos.parentOffset };
	// Between blocks (a deleted paragraph's place): a start goes to the next paragraph's start,
	// an end to the previous paragraph's end.
	let found: { at: number; offset: number } | undefined;
	const forward = anchor.edge === 'start';
	doc.nodesBetween(forward ? pos : 0, forward ? doc.content.size : pos, (node, at) => {
		if (found && forward) return false;
		if (!node.isTextblock) return true;
		found = { at, offset: forward ? 0 : node.content.size };
		return false;
	});
	return found;
}

/** The anchors each textblock of `doc` should hold, by the textblock's position. */
export function anchorsByTextblock(
	doc: ProseMirrorNode,
	anchors: readonly PlacedAnchor[],
): Map<number, TextAnchor[]> {
	const byBlock = new Map<number, TextAnchor[]>();
	for (const anchor of anchors) {
		const place = home(doc, anchor);
		if (!place) continue;
		const { pos: _pos, ...rest } = anchor;
		const list = byBlock.get(place.at) ?? [];
		list.push({ ...rest, offset: place.offset });
		byBlock.set(place.at, list);
	}
	for (const [at, list] of byBlock) byBlock.set(at, sortAnchors(list));
	return byBlock;
}

const sameList = (a: readonly TextAnchor[] | null | undefined, b: readonly TextAnchor[]) =>
	(a ?? []).length === b.length &&
	b.every((anchor, index) => {
		const other = a![index]!;
		return (
			other.name === anchor.name &&
			other.edge === anchor.edge &&
			other.offset === anchor.offset &&
			Boolean(other.block) === Boolean(anchor.block)
		);
	});

/**
 * Sets `attr` of every textblock of `tr.doc` to `expected` (and the attributes `derive` gives for
 * it), where they differ.
 */
export function storeAnchors(
	tr: Transaction,
	attr: string,
	expected: ReadonlyMap<number, TextAnchor[]>,
	derive?: (anchors: readonly TextAnchor[]) => Record<string, unknown>,
): Transaction {
	const updates: { at: number; anchors: TextAnchor[]; derived: Record<string, unknown> }[] = [];
	tr.doc.descendants((node, pos) => {
		if (!node.isTextblock) return true;
		const anchors = expected.get(pos) ?? [];
		const derived = derive?.(anchors) ?? {};
		if (
			!sameList(node.attrs[attr] as TextAnchor[] | null, anchors) ||
			Object.entries(derived).some(
				([name, value]) => JSON.stringify(node.attrs[name]) !== JSON.stringify(value),
			)
		)
			updates.push({ at: pos, anchors, derived });
		return false;
	});
	for (const { at, anchors, derived } of updates) {
		tr.setNodeAttribute(at, attr, anchors.length ? anchors : null);
		for (const [name, value] of Object.entries(derived)) tr.setNodeAttribute(at, name, value);
	}
	return tr;
}

/** Textblocks whose anchors were kept up to date with their text, by anchor attribute. */
const maintained = new Map<string, WeakSet<ProseMirrorNode>>();

/**
 * Records that the anchors in `attr` of `node` match its text: it was built from the model or
 * its anchors were moved by `anchorMappingPlugin`. An editor without the plugin leaves its anchors
 * as they were, and the model keeps the positions it had then (the writer moves them by a diff).
 */
export function markAnchorsCurrent(node: ProseMirrorNode, attr: string): void {
	let set = maintained.get(attr);
	if (!set) maintained.set(attr, (set = new WeakSet()));
	set.add(node);
}

/** Whether `markAnchorsCurrent` recorded `node`. */
export const anchorsCurrentIn = (node: ProseMirrorNode, attr: string): boolean =>
	maintained.get(attr)?.has(node) ?? false;

/** Marks every textblock of `doc` holding anchors in `attr` as current. */
function markDocument(doc: ProseMirrorNode, attr: string): void {
	doc.descendants((node) => {
		if (!node.isTextblock) return true;
		if ((node.attrs[attr] as unknown[] | null)?.length) markAnchorsCurrent(node, attr);
		return false;
	});
}

/** Whether a transaction set the anchors itself (an anchor command, or undo and redo). */
export const setsAnchors = (tr: Transaction, attr: string): boolean =>
	tr.steps.some((step) => step instanceof AttrStep && step.attr === attr);

/** Text pasted keeps no anchors: Word does not copy a bookmark with its text. */
function withoutAnchors(fragment: Fragment, attrs: Record<string, unknown>): Fragment {
	const nodes: ProseMirrorNode[] = [];
	fragment.forEach((node) => {
		if (node.isInline) return void nodes.push(node);
		const cleared =
			node.isTextblock && Object.keys(attrs).some((name) => node.attrs[name] != null)
				? node.type.create({ ...node.attrs, ...attrs }, node.content, node.marks)
				: node;
		nodes.push(
			cleared.isTextblock ? cleared : cleared.copy(withoutAnchors(cleared.content, attrs)),
		);
	});
	return Fragment.from(nodes);
}

/**
 * Keeps the anchors of `attr` with their text through every edit (see the top of this file). The
 * attributes `cleared` (the anchors and anything derived from them, at their empty values) are
 * removed from pasted paragraphs. Remote collaboration changes carry their own attributes.
 */
export function anchorMappingPlugin(options: {
	key: PluginKey;
	attr: string;
	cleared: Record<string, unknown>;
	derive?: (anchors: readonly TextAnchor[]) => Record<string, unknown>;
	/**
	 * The step maps that take the old document to the new one, when the transactions do not tell
	 * it directly (a plugin that undid a change and made it again another way, as tracked changes do).
	 */
	stepMaps?: (trs: readonly Transaction[]) => StepMap[];
}): Plugin {
	const { key, attr, cleared, derive, stepMaps } = options;
	return new Plugin({
		key,
		props: {
			transformPasted: (slice) =>
				new Slice(withoutAnchors(slice.content, cleared), slice.openStart, slice.openEnd),
		},
		appendTransaction(trs, oldState: EditorState, newState: EditorState) {
			if (!trs.some((tr) => tr.docChanged)) return null;
			// A collaborator's change carries the anchors that collaborator's editor moved.
			if (trs.some((tr) => tr.getMeta('y-sync$')?.isChangeOrigin)) return null;
			// Undo, redo and anchor commands set the anchors themselves.
			if (trs.some((tr) => setsAnchors(tr, attr))) {
				markDocument(newState.doc, attr);
				return null;
			}
			const anchors = collectAnchors(oldState.doc, attr);
			if (!anchors.length) return null;
			const maps = stepMaps?.(trs) ?? trs.flatMap((tr) => tr.mapping.maps);
			const expected = anchorsByTextblock(newState.doc, mapAnchors(anchors, maps));
			const tr = storeAnchors(newState.tr, attr, expected, derive);
			markDocument(tr.doc, attr);
			return tr.docChanged ? tr.setMeta(key, 'mapped') : null;
		},
	});
}
