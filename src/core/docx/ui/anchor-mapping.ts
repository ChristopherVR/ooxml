// Named ranges anchored in paragraphs (bookmarks) kept in a paragraph attribute as `TextAnchor`s
// at editor offsets, and moved through every edit the way Word moves them (range-rules.ts):
// - text inserted at an edge goes into the range or stays out of it as the rules say (a bookmark
//   takes in text typed at its start, not at its end); a paragraph split at an edge does the same;
// - a range whose every character is deleted (or replaced) is deleted, and so is an empty range
//   strictly inside a deletion; an empty range at a deletion's edge stays;
// - splitting, joining and deleting paragraphs carry each edge to the paragraph its text is in;
// - a range cut with its text comes back where that text is pasted, if no range of its name is
//   left; pasted text copies no range;
// - a range in paragraphs that an edit takes out and puts in again goes with them
//   (replaced-blocks.ts).
// Because the anchors are node attributes, undo and redo restore them with the text.
import { Plugin, type EditorState, type PluginKey, type Transaction } from 'prosemirror-state';
import { AttrStep, type StepMap } from 'prosemirror-transform';
import { isHistoryTransaction } from 'prosemirror-history';
import { Fragment, Slice, type Node as ProseMirrorNode } from 'prosemirror-model';
import { edgeAssoc, RANGE_RULES, type RangeRules } from '../range-rules';
import { sameAnchorList, sortAnchors, storedAnchors, type TextAnchor } from '../text-anchors';
import { changedRanges } from './changed-ranges';
import { cutRanges, pastedCut, type CutRanges } from './cut-anchors';
import { fromRoom, isPasteOrDrop } from './pasted-ranges';
import { rangesInReplacedBlocks } from './replaced-blocks';
import { anchorsAfterRoomUndo, rebasedAnchors, receivedSteps } from './shared-anchors';
import { jsonOf } from './json-values';

/** An anchor at an absolute document position. */
export interface PlacedAnchor extends TextAnchor {
	pos: number;
}

/**
 * On a transaction that shows content whose anchors were already moved with their text (what undo
 * or a co-author made of an open header, footer or note): they are taken as they come. Its value is
 * the positions of the textblocks whose anchors do not match their text (`staleTextblocks`).
 */
export const CARRIES_ANCHORS_META = 'dve-carries-anchors';

/** The anchors stored in `attr` of each textblock of `doc`, at document positions. */
export function collectAnchors(doc: ProseMirrorNode, attr: string): PlacedAnchor[] {
	const placed: PlacedAnchor[] = [];
	doc.descendants((node, pos) => {
		if (!node.isTextblock) return true;
		for (const anchor of storedAnchors(node.attrs[attr]))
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

/** The side of an insertion an anchor keeps to. */
const assocOf = (rules: RangeRules, anchor: PlacedAnchor): -1 | 1 =>
	anchor.block && anchor.edge === 'end' ? 1 : edgeAssoc(rules, anchor.edge);

/**
 * Moves anchors through the step maps of an edit by Word's rules (see the top of this file). A
 * block end (after a paragraph mark) takes in text typed at the end of its paragraph. Anchors of
 * a deleted range are left out. The others keep the order they came in, so edges at one place
 * stay in the order Word wrote them.
 */
export function mapAnchors(
	anchors: readonly PlacedAnchor[],
	maps: readonly StepMap[],
	rules: RangeRules = RANGE_RULES.bookmark,
): PlacedAnchor[] {
	const ranges = new Map<string, { start?: PlacedAnchor; end?: PlacedAnchor }>();
	for (const anchor of anchors) {
		const range = ranges.get(anchor.name) ?? {};
		range[anchor.edge] ??= anchor;
		ranges.set(anchor.name, range);
	}
	const order = new Map<PlacedAnchor, number>(anchors.map((anchor, index) => [anchor, index]));
	const result: { anchor: PlacedAnchor; index: number }[] = [];
	for (const { start, end } of ranges.values()) {
		let from = start?.pos;
		let to = end?.pos;
		let deleted = false;
		for (const map of maps) {
			if (from !== undefined && to !== undefined) {
				if (from < to) deleted = deletedWithin(map, from, to) >= to - from;
				else if (from === to) deleted = deletedAround(map, from);
				if (deleted) break;
			}
			if (start && from !== undefined) from = map.map(from, assocOf(rules, start));
			if (end && to !== undefined) to = map.map(to, assocOf(rules, end));
		}
		if (deleted) continue;
		if (start && from !== undefined)
			result.push({ anchor: { ...start, pos: from }, index: order.get(start)! });
		if (end && to !== undefined)
			result.push({ anchor: { ...end, pos: Math.max(to, from ?? to) }, index: order.get(end)! });
	}
	return result.sort((a, b) => a.index - b.index).map(({ anchor }) => anchor);
}

/** The anchors of `before` in `after`, which `maps` lead to: see the top of this file. */
function anchorsAfterEdit(
	anchors: readonly PlacedAnchor[],
	maps: readonly StepMap[],
	before: ProseMirrorNode,
	after: ProseMirrorNode,
	rules: RangeRules,
): PlacedAnchor[] {
	const replaced = rangesInReplacedBlocks(anchors, maps, before, after, (anchor) =>
		assocOf(rules, anchor),
	);
	if (!replaced.size) return mapAnchors(anchors, maps, rules);
	const key = ({ name, edge }: PlacedAnchor) => `${edge} ${name}`;
	const order = new Map(anchors.map((anchor, index) => [key(anchor), index]));
	return [
		...mapAnchors(
			anchors.filter(({ name }) => !replaced.has(name)),
			maps,
			rules,
		),
		...[...replaced.values()].flatMap((range) => range ?? []),
	].sort((a, b) => order.get(key(a))! - order.get(key(b))!);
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

/**
 * Sets `attr` of every textblock of `tr.doc` to `expected` (and the attributes `derive` gives for
 * it), where they differ. With `touched`, a textblock it does not hold keeps its anchors unless
 * `expected` brings it one it does not store (an anchor whose text the edit deleted, sent to the
 * next paragraph, however far): a reading of anchors that are not modelled exactly (two bookmarks
 * of one name, edges between blocks) would otherwise rewrite paragraphs no edit touched.
 */
export function storeAnchors(
	tr: Transaction,
	attr: string,
	expected: ReadonlyMap<number, TextAnchor[]>,
	derive?: (anchors: readonly TextAnchor[]) => Record<string, unknown>,
	touched?: (from: number, to: number) => boolean,
): Transaction {
	const updates: { at: number; anchors: TextAnchor[]; derived: Record<string, unknown> }[] = [];
	tr.doc.descendants((node, pos) => {
		if (!node.isTextblock) return true;
		const anchors = expected.get(pos) ?? [];
		if (
			touched &&
			!touched(pos, pos + node.nodeSize) &&
			anchorsWithin(anchors, node.attrs[attr] as TextAnchor[] | null)
		)
			return false;
		const derived = derive?.(anchors) ?? {};
		if (
			!sameAnchorList(node.attrs[attr] as TextAnchor[] | null, anchors) ||
			Object.entries(derived).some(([name, value]) => jsonOf(node.attrs[name]) !== jsonOf(value))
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

const anchorKey = ({ name, edge, offset, block }: TextAnchor) =>
	`${edge}:${offset}:${block ? 1 : 0}:${name}`;

/** Whether every anchor of `anchors` is one of `stored`. */
function anchorsWithin(anchors: readonly TextAnchor[], stored: readonly TextAnchor[] | null) {
	if (!anchors.length) return true;
	const keys = new Set(stored?.map(anchorKey));
	return anchors.every((anchor) => keys.has(anchorKey(anchor)));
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

/**
 * Marks every textblock of `doc` holding anchors in `attr` as current, except those at `stale`
 * positions. A textblock left over from `before` keeps what it was: anchors that were not current
 * (a paragraph whose markers the reader could not place, given a range around the whole paragraph
 * for display) do not become the paragraph's real anchors because some other text was edited.
 */
function markDocument(
	doc: ProseMirrorNode,
	attr: string,
	before?: ProseMirrorNode,
	stale?: ReadonlySet<number>,
): void {
	const kept = new Set<ProseMirrorNode>();
	before?.descendants((node) => {
		if (!node.isTextblock) return true;
		if (!anchorsCurrentIn(node, attr)) kept.add(node);
		return false;
	});
	doc.descendants((node, pos) => {
		if (!node.isTextblock) return true;
		if ((node.attrs[attr] as unknown[] | null)?.length && !kept.has(node) && !stale?.has(pos))
			markAnchorsCurrent(node, attr);
		return false;
	});
}

/** Names of the anchors held by textblocks of `doc` whose anchors are not current. */
function staleNames(doc: ProseMirrorNode, attr: string): Set<string> {
	const names = new Set<string>();
	doc.descendants((node) => {
		if (!node.isTextblock) return true;
		if (!anchorsCurrentIn(node, attr))
			for (const anchor of storedAnchors(node.attrs[attr])) names.add(anchor.name);
		return false;
	});
	return names;
}

/** The positions of the textblocks of `doc` that hold anchors which are not current. */
export function staleTextblocks(doc: ProseMirrorNode, attr: string): Set<number> {
	const found = new Set<number>();
	doc.descendants((node, pos) => {
		if (!node.isTextblock) return true;
		if ((node.attrs[attr] as unknown[] | null)?.length && !anchorsCurrentIn(node, attr))
			found.add(pos);
		return false;
	});
	return found;
}

/** The textblocks of `doc` that hold an anchor of `names`. */
function holding(doc: ProseMirrorNode, attr: string, names: ReadonlySet<string>): Set<number> {
	const found = new Set<number>();
	if (names.size)
		doc.descendants((node, pos) => {
			if (!node.isTextblock) return true;
			const anchors = storedAnchors(node.attrs[attr]);
			if (anchors.some((anchor) => names.has(anchor.name))) found.add(pos);
			return false;
		});
	return found;
}

/** Whether a transaction set the anchors itself (an anchor command, or undo and redo). */
export const setsAnchors = (tr: Transaction, attr: string): boolean =>
	tr.steps.some((step) => step instanceof AttrStep && step.attr === attr);

/** Pasted paragraphs keep no anchors: Word does not copy a bookmark with its text. */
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
 * Keeps the anchors of `attr` with their text through every edit (see the top of this file), by
 * `rules` (a bookmark's by default). The attributes `cleared` (the anchors and anything derived
 * from them, at their empty values) are removed from pasted paragraphs. Remote collaboration
 * changes carry their own attributes.
 */
export function anchorMappingPlugin(options: {
	key: PluginKey;
	attr: string;
	cleared: Record<string, unknown>;
	derive?: (anchors: readonly TextAnchor[]) => Record<string, unknown>;
	rules?: RangeRules;
	/**
	 * The step maps that take the old document to the new one, when the transactions do not tell
	 * it directly (a plugin that undid a change and made it again another way, as tracked changes do).
	 */
	stepMaps?: (trs: readonly Transaction[]) => StepMap[];
}): Plugin {
	const { key, attr, cleared, derive, stepMaps, rules = RANGE_RULES.bookmark } = options;
	const event = (trs: readonly Transaction[], name: string) =>
		trs.some((tr) => tr.getMeta('uiEvent') === name);
	let brought: CutRanges | null = null;
	return new Plugin<CutRanges | null>({
		key,
		// The ranges the last cut took, for a paste of its text to bring back.
		state: {
			init: (): CutRanges | null => null,
			apply(tr, value) {
				const meta = tr.getMeta(key) as { cut: CutRanges | null } | undefined;
				if (meta) return meta.cut;
				return tr.getMeta('uiEvent') === 'cut' ? null : value;
			},
		},
		/** The ranges of text that was copied elsewhere and is about to be pasted here. */
		bringRanges: (ranges: CutRanges | null) => {
			brought = ranges;
		},
		/** Undo in a room changes the text alone, and the room calls this after it. */
		afterRoomUndo: (before: ProseMirrorNode, state: EditorState) =>
			anchorsAfterRoomUndo(before, state, attr, rules, derive),
		props: {
			transformPasted: (slice) =>
				new Slice(withoutAnchors(slice.content, cleared), slice.openStart, slice.openEnd),
		},
		appendTransaction(trs, oldState: EditorState, newState: EditorState) {
			if (!trs.some((tr) => tr.docChanged)) return null;
			const received = trs.find((tr) => receivedSteps(tr) !== undefined);
			const rebased = received && rebasedAnchors(received, attr, rules);
			// A collaborator's change carries the anchors that collaborator's editor moved.
			const carried = trs
				.map((tr) => tr.getMeta(CARRIES_ANCHORS_META) as ReadonlySet<number> | undefined)
				.find((stale) => stale);
			if (carried || trs.some(fromRoom) || (received && !rebased)) {
				const uncertain = holding(newState.doc, attr, staleNames(oldState.doc, attr));
				for (const at of carried ?? []) uncertain.add(at);
				markDocument(newState.doc, attr, oldState.doc, uncertain);
				return null;
			}
			// Undo, redo and anchor commands set the anchors themselves.
			if (!rebased && trs.some((tr) => setsAnchors(tr, attr))) {
				markDocument(newState.doc, attr, oldState.doc);
				return null;
			}
			const anchors = collectAnchors(oldState.doc, attr);
			const incoming = trs.some(isPasteOrDrop) ? brought : null;
			brought = null;
			const cut =
				incoming ?? (rules.paste === 'cut' ? (key.getState(newState) as CutRanges | null) : null);
			const pasting = cut !== null && (incoming !== null || event(trs, 'paste'));
			// Undoing or redoing the deletion of a whole paragraph brings the paragraph back with its
			// anchors. Those the document had meanwhile follow the text as in any edit: the rest of the
			// undone edit can be beside a range that someone else made since.
			const had = new Set(anchors.map((anchor) => anchor.name));
			const restored = trs.some(isHistoryTransaction)
				? collectAnchors(newState.doc, attr).filter((anchor) => !had.has(anchor.name))
				: [];
			if (!rebased && !anchors.length && !pasting) {
				if (restored.length) markDocument(newState.doc, attr, oldState.doc);
				return null;
			}
			const maps = stepMaps?.(trs) ?? trs.flatMap((tr) => tr.mapping.maps);
			const mapped =
				rebased?.placed ?? anchorsAfterEdit(anchors, maps, oldState.doc, newState.doc, rules);
			const placed = [
				...mapped,
				...restored,
				...(pasting ? pastedCut(cut, trs, newState.doc, mapped) : []),
			];
			// The textblocks the steps changed take the anchors mapped into them; the others only take
			// anchors they do not hold yet (105, 128, 140).
			const changed = rebased?.changed ?? changedRanges(maps);
			const touched = (from: number, to: number) =>
				pasting || changed.some((range) => from <= range.to && to >= range.from);
			const tr = storeAnchors(
				newState.tr,
				attr,
				anchorsByTextblock(newState.doc, placed),
				derive,
				touched,
			);
			// A textblock that receives anchors which were not current stays not current: the
			// model keeps its earlier anchors and the writer moves the markers by a text diff.
			const names = staleNames(oldState.doc, attr);
			markDocument(tr.doc, attr, oldState.doc, holding(tr.doc, attr, names));
			if (rebased) tr.setMeta('addToHistory', false);
			const taken =
				rules.paste === 'cut' && event(trs, 'cut') ? cutRanges(oldState, anchors, mapped) : null;
			if (taken) tr.setMeta(key, { cut: taken });
			return tr.docChanged || taken ? tr : null;
		},
	});
}
