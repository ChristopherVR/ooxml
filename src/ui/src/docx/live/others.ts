// What others wrote into the open document, kept while the user has steps to undo. A step turned
// round takes back all that is in its place now: text that others wrote in the middle of a pasted
// paragraph, a colour they gave to text whose size the user had changed. This puts that back, as a
// part of the same undo step.
import { Slice, type Mark, type MarkType, type Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import { StepMap, type Transform } from 'prosemirror-transform';
import { isHistoryTransaction } from 'prosemirror-history';
import { sameAttr } from '../apply-model';
import { othersChangesKey, type OthersChanges } from '../others-changes';
import { REMOTE_TRANSACTION_META } from '../track-changes-mode';
import { joinHistory } from './history';

export interface Range {
	readonly from: number;
	readonly to: number;
}
/** Text or blocks that others added. */
interface Written extends Range {
	/** An undo took it away and it was put back: a redo can bring it as well. */
	readonly restored?: true;
}
/** A mark that others changed on text that was there. */
export interface Look extends Range {
	readonly type: MarkType;
	readonly before: Mark | undefined;
	readonly after: Mark | undefined;
}
/** The value of an attribute before and after a change by others. */
export interface Change {
	readonly before: unknown;
	readonly after: unknown;
}
/** By node (`nodeKey`), then by the name of the attribute. */
export type NodeChanges = ReadonlyMap<string, ReadonlyMap<string, Change>>;

/** What one version brought by others. */
export interface Received {
	readonly written: readonly Range[];
	readonly looks: readonly Look[];
	readonly nodes: NodeChanges;
}

/** More places than this are not followed. */
const MAX_PLACES = 5_000;

/** What tells a node from others through edits, or undefined for one that has nothing. */
export function nodeKey(node: ProseMirrorNode): string | undefined {
	const kind = node.type.name;
	if (kind === 'doc') return 'doc';
	const id: unknown =
		kind === 'tableRow'
			? node.firstChild?.attrs.sourceCellKey
			: kind === 'tableCell'
				? node.attrs.sourceCellKey
				: node.isBlock && node.attrs.id;
	return id ? `${kind} ${String(id)}` : undefined;
}

/** The parts of `range` that a step leaves, and in `lost` those it deletes or replaces. */
function through<T extends Range>(
	map: StepMap,
	range: T,
	lost?: (from: number, to: number) => void,
): T[] {
	const parts: Range[] = [];
	let { from } = range;
	map.forEach((start, end) => {
		if (end < from || start > range.to || (start === end && (start <= from || start >= range.to)))
			return;
		if (start > from) parts.push({ from, to: start });
		const [cutFrom, cutTo] = [Math.max(from, start), Math.min(range.to, end)];
		if (cutTo > cutFrom) lost?.(cutFrom, cutTo);
		from = Math.max(from, end);
	});
	if (from < range.to) parts.push({ from, to: range.to });
	return parts.flatMap((part) => {
		const [to, start] = [map.map(part.to, -1), map.map(part.from, 1)];
		return to > start ? [{ ...range, from: start, to }] : [];
	});
}

const mapped = <T extends Range>(maps: readonly StepMap[], ranges: readonly T[]): readonly T[] =>
	maps.reduce<readonly T[]>(
		(list, map) => (map !== StepMap.empty ? list.flatMap((range) => through(map, range)) : list),
		ranges,
	);

/**
 * Ranges next to each other as one: text added later to a paragraph others added comes back in it.
 * Those put back stay apart, as a redo can bring them to different places.
 */
function joined(ranges: readonly Written[]): Written[] {
	const list: Written[] = [];
	for (const range of [...ranges].sort((a, b) => a.from - b.from || a.to - b.to)) {
		const last = list.at(-1);
		if (last && range.from <= last.to && !last.restored && !range.restored)
			list[list.length - 1] = { ...last, to: Math.max(last.to, range.to) };
		else list.push(range);
	}
	return list;
}

const isRecord = (value: unknown): value is Record<string, unknown> =>
	!!value && typeof value === 'object' && !Array.isArray(value);

/** `next` with what others changed (`before` to `after`) and that is still so in `now`. */
export function carry(before: unknown, after: unknown, now: unknown, next: unknown): unknown {
	if (sameAttr(before, after)) return next;
	if (isRecord(after) && isRecord(now) && (isRecord(before) || before == null)) {
		const from = isRecord(before) ? before : {};
		const to: Record<string, unknown> = isRecord(next) ? { ...next } : {};
		for (const name of new Set([...Object.keys(from), ...Object.keys(after)])) {
			const value = carry(from[name], after[name], now[name], to[name]);
			if (value === undefined) delete to[name];
			else to[name] = value;
		}
		return Object.keys(to).length || isRecord(next) ? to : next;
	}
	return sameAttr(now, after) ? after : next;
}

/** Whether a slice is more than the ends of the nodes around a place. */
function hasContent({ content, openStart, openEnd }: Slice): boolean {
	if (content.size && !openStart && !openEnd) return true;
	let found = false;
	content.descendants((node) => {
		if (node.isLeaf || node.isText) found = true;
		return !found;
	});
	return found;
}

/** The characters, objects and block starts in `range`, and the place of each. */
function flat(doc: ProseMirrorNode, { from, to }: Range): { text: string; places: number[] } {
	let text = '';
	const places: number[] = [];
	const add = (sign: string, pos: number) => {
		text += sign;
		for (let at = 0; at < sign.length; at++) places.push(pos + at);
	};
	doc.nodesBetween(from, to, (node, pos) => {
		if (node.isText) {
			const start = Math.max(from, pos);
			add(node.text!.slice(start - pos, to - pos), start);
		} else if (pos >= from) add(node.isLeaf ? '\u0000' : '\n', pos);
	});
	return { text, places };
}

/** Where `range` holds what `slice` (which reads as `text`) does, but for places already `taken`. */
function find(
	doc: ProseMirrorNode,
	range: Range,
	text: string,
	slice: Slice,
	taken: readonly Range[],
): Range | undefined {
	const { text: here, places } = flat(doc, range);
	const first = slice.content.firstChild;
	const isWhole = !slice.openStart && !slice.openEnd && !!first?.isBlock;
	for (let at = text ? here.indexOf(text) : -1; at >= 0; at = here.indexOf(text, at + 1)) {
		const from = places[at]!;
		let to = places[at + text.length - 1]! + 1;
		if (isWhole) {
			const $from = doc.resolve(from);
			to = from;
			for (let index = 0; index < slice.content.childCount; index++)
				to += $from.parent.maybeChild($from.index() + index)?.nodeSize ?? 0;
		}
		if (!taken.some((other) => other.from < to && other.to > from)) return { from, to };
	}
	// A paragraph on its own after the undo can be a part of one after the redo.
	return first?.isTextblock && slice.content.childCount === 1 && /^\n./s.test(text)
		? find(doc, range, text.slice(1), new Slice(first.content, 0, 0), taken)
		: undefined;
}

/** The places in `range` of the nodes in `slice`, which is what it holds; the last one first. */
function blocksOf(range: Range, { content, openStart }: Slice): Range[] {
	const places: Range[] = [];
	let from = range.from - openStart;
	content.forEach(({ nodeSize }) => {
		places.unshift({
			from: Math.max(range.from, from),
			to: Math.min(range.to, (from += nodeSize)),
		});
	});
	return places;
}

export class Others implements OthersChanges {
	constructor(
		private readonly written: readonly Written[] = [],
		private readonly looks: readonly Look[] = [],
		private readonly nodes: NodeChanges = new Map(),
	) {}

	/** With what one more change by others did; its places are those in the document after it. */
	with(more: Received): Others {
		const nodes = new Map(this.nodes);
		for (const [key, changes] of more.nodes) {
			const known = new Map(nodes.get(key));
			for (const [name, { before, after }] of changes)
				known.set(name, { before: known.get(name)?.before ?? before, after });
			nodes.set(key, known);
		}
		return new Others(
			joined([...this.written, ...more.written]).slice(-MAX_PLACES),
			[...this.looks, ...more.looks].slice(-MAX_PLACES),
			nodes,
		);
	}

	apply(tr: Transaction): Others {
		if (!tr.docChanged || !(this.written.length || this.looks.length)) return this;
		const { maps } = tr.mapping;
		return new Others(mapped(maps, this.written), mapped(maps, this.looks), this.nodes);
	}

	restore(
		transactions: readonly Transaction[],
		before: EditorState,
		state: EditorState,
	): Transaction | null {
		const { tr } = state;
		const written = this.restoreText(transactions, tr);
		this.restoreLooks(transactions, before.doc, tr);
		this.restoreNodes(before.doc, tr);
		if (!tr.docChanged) return null;
		const { maps } = tr.mapping;
		const all = mapped(
			transactions.flatMap(({ mapping }) => mapping.maps),
			this.looks,
		);
		// It is no edit of this user: no lock refuses it, and it is not recorded as one.
		joinHistory(tr, transactions.find(isHistoryTransaction)!, state);
		return tr
			.setMeta(REMOTE_TRANSACTION_META, true)
			.setMeta(othersChangesKey, new Others(written, mapped(maps, all), this.nodes));
	}

	private restoreText(transactions: readonly Transaction[], tr: Transaction): Written[] {
		const steps = transactions.flatMap((item) =>
			item.steps.map((_, index) => ({ map: item.mapping.maps[index]!, doc: item.docs[index]! })),
		);
		const forward = (from: number, position: number, side: -1 | 1) =>
			steps.slice(from).reduce((at, { map }) => map.map(at, side), position);
		let kept: readonly Written[] = this.written;
		const lost: (Range & { doc: ProseMirrorNode; at: number; restored: boolean })[] = [];
		/** All that the steps put in, where it is after them. */
		const put: Range[] = [];
		steps.forEach(({ map, doc }, index) => {
			if (map === StepMap.empty) return;
			map.forEach((_from, _to, start, end) => {
				const place = { from: forward(index + 1, start, 1), to: forward(index + 1, end, -1) };
				if (place.to > place.from) put.push(place);
			});
			kept = kept.flatMap((range) =>
				through(map, range, (from, to) => {
					const at = forward(index + 1, map.map(from, 1), 1);
					lost.push({ doc, from, to, at, restored: !!range.restored });
				}),
			);
		});
		/** Each with the number of steps `tr` had when it was in this place. */
		const back: { range: Written; since: number }[] = [];
		const now = (range: Range, since: number) => mapped(tr.mapping.maps.slice(since), [range]);
		const open = lost.sort((a, b) => b.at - a.at);
		for (let item = open.pop(); item; item = open.pop()) {
			const { doc, at, restored } = item;
			const slice = doc.slice(item.from, item.to);
			if (!hasContent(slice)) continue;
			if (restored) {
				const { text } = flat(doc, item);
				const taken = back.flatMap(({ range, since }) => now(range, since));
				const there = put
					.flatMap((range) => now(range, 0))
					.map((range) => find(tr.doc, range, text, slice, taken))
					.find(Boolean);
				if (there) {
					back.push({ range: { ...there, restored }, since: tr.mapping.maps.length });
					continue;
				}
				// They can be there without being next to each other.
				if (slice.content.childCount > 1) {
					open.push(...blocksOf(item, slice).map((range) => ({ ...range, doc, at, restored })));
					continue;
				}
			}
			const from = tr.mapping.maps.length;
			insert(tr, tr.mapping.map(at, 1), slice);
			tr.mapping.maps.slice(from).forEach((map, index) =>
				map.forEach((_from, _to, start, end) => {
					if (end > start)
						back.push({ range: { from: start, to: end, restored: true }, since: from + index + 1 });
				}),
			);
		}
		// All in the places of the document as it is after `tr`.
		return [
			...mapped(tr.mapping.maps, kept),
			...back.flatMap(({ range, since }) => mapped(tr.mapping.maps.slice(since), [range])),
		];
	}

	private restoreLooks(
		transactions: readonly Transaction[],
		before: ProseMirrorNode,
		tr: Transaction,
	): void {
		const maps = [...transactions.flatMap(({ mapping }) => mapping.maps), ...tr.mapping.maps];
		for (const look of this.looks) {
			const { type } = look;
			let isAsWritten = true;
			before.nodesBetween(look.from, look.to, (node) => {
				if (node.isInline && !sameMark(type.isInSet(node.marks), look.after)) isAsWritten = false;
				return isAsWritten;
			});
			if (!isAsWritten) continue;
			for (const { from, to } of mapped(maps, [look])) {
				const changes: { from: number; to: number; now?: Mark; next?: Mark }[] = [];
				tr.doc.nodesBetween(from, to, (node, pos) => {
					if (!node.isInline) return;
					const now = type.isInSet(node.marks);
					const attrs = carry(
						look.before?.attrs ?? null,
						look.after?.attrs ?? null,
						look.after?.attrs ?? null,
						now?.attrs ?? null,
					);
					const next = attrs ? type.create(attrs as Record<string, unknown>) : undefined;
					if (sameMark(now, next)) return;
					changes.push({
						from: Math.max(from, pos),
						to: Math.min(to, pos + node.nodeSize),
						...(now && { now }),
						...(next && { next }),
					});
				});
				for (const change of changes)
					if (change.next) tr.addMark(change.from, change.to, change.next);
					else if (change.now) tr.removeMark(change.from, change.to, change.now);
			}
		}
	}

	private restoreNodes(before: ProseMirrorNode, tr: Transaction): void {
		if (!this.nodes.size) return;
		const old = new Map<string, ProseMirrorNode>();
		const collect = (
			doc: ProseMirrorNode,
			visit: (key: string, node: ProseMirrorNode, pos: number) => void,
		) => {
			visit('doc', doc, -1);
			doc.descendants((node, pos) => {
				const key = nodeKey(node);
				if (key && this.nodes.has(key)) visit(key, node, pos);
				return !node.isTextblock;
			});
		};
		collect(before, (key, node) => void old.set(key, node));
		collect(tr.doc, (key, node, pos) => {
			const [changes, was] = [this.nodes.get(key), old.get(key)];
			if (!changes || !was || was === node) return;
			for (const [name, change] of changes) {
				if (sameAttr(was.attrs[name], node.attrs[name])) continue;
				const value = carry(change.before, change.after, was.attrs[name], node.attrs[name]) ?? null;
				if (sameAttr(value, node.attrs[name])) continue;
				if (pos < 0) tr.setDocAttribute(name, value);
				else tr.setNodeAttribute(pos, name, value);
			}
		});
	}
}

const sameMark = (a: Mark | undefined, b: Mark | undefined) => a === b || !!(a && b && a.eq(b));

/** Puts `slice` in at `pos`; whole blocks go beside the paragraph they would split. */
function insert(tr: Transform, pos: number, slice: Slice): void {
	const $pos = tr.doc.resolve(pos);
	if ($pos.parent.isTextblock && !slice.openStart && slice.content.firstChild?.isBlock)
		pos = $pos.parentOffset ? $pos.after() : $pos.before();
	tr.replaceRange(pos, pos, slice);
}
