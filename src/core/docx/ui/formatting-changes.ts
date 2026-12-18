// Judges a user's edit against formatting protection by what it changed from the document before it
// to the document after it, not step by step: text that stays keeps its formatting, and text and
// paragraphs that come in bring only formatting that was already there (next to them, at the
// caret, or on what the same edit removed, as a move does) or none.
import type { Mark, Node } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import { AddMarkStep, AttrStep, RemoveMarkStep, type Mapping } from 'prosemirror-transform';
import { changedRanges, replacedRanges, type ChangedRange } from './changed-ranges';
import {
	inlineFormatting,
	leavesList,
	markFormatting,
	paragraphFormatting,
	type Formatting,
} from './formatting-restriction';
import { generatedIn } from './generated-formatting';
import type { StyleLocks } from '../style-locks';
import { sameJson } from './run-compare';
import { REMOTE_TRANSACTION_META, trackChangesPluginKey } from './track-changes-mode';

/** A stretch of inline content in one formatting; a node that is not text counts as one character. */
interface Run extends Formatting {
	text: string;
	atom: boolean;
	marks: readonly Mark[];
}

/** The formatting that edited content may have: what is in and around the place of the edit. */
class Known {
	private readonly directs = new Set(['']);
	private readonly styles = new Set(['']);

	add({ style, direct }: Formatting): void {
		this.directs.add(direct);
		this.styles.add(style);
	}
	/** Whether new content may have this formatting. */
	allows({ style, direct }: Formatting, locks: StyleLocks): boolean {
		return this.directs.has(direct) && styled(style, this.styles, locks);
	}
}

/** Whether a style may be applied: not locked, or one that `known` holds or leads to. */
const styled = (style: string, known: Iterable<string>, locks: StyleLocks): boolean =>
	!style ||
	!locks.locked(style) ||
	[...known].some((other) => other === style || locks.next?.(other) === style);

/** Sorts ranges and joins those that touch. */
function merged(ranges: readonly ChangedRange[]): ChangedRange[] {
	const result: ChangedRange[] = [];
	for (const { from, to } of [...ranges].sort((a, b) => a.from - b.from)) {
		const last = result.at(-1);
		if (last && from <= last.to) last.to = Math.max(last.to, to);
		else result.push({ from, to });
	}
	return result;
}

/** The parts of `ranges` outside `holes`, split where a hole is only a point. Both are merged. */
function without(ranges: readonly ChangedRange[], holes: readonly ChangedRange[]): ChangedRange[] {
	return ranges.flatMap(({ from, to }) => {
		const parts: ChangedRange[] = [];
		for (const hole of holes)
			if (hole.to >= from && hole.from < to) {
				parts.push({ from, to: hole.from });
				from = hole.to;
			}
		return [...parts, { from, to }].filter((part) => part.to > part.from);
	});
}

/** Calls `visit` for each node in one of the sorted `ranges`, in one walk over `doc`. */
function walk(
	doc: Node,
	ranges: readonly ChangedRange[],
	visit: (node: Node, pos: number, index: number) => void,
): void {
	let first = 0;
	doc.descendants((node, pos) => {
		const end = pos + node.nodeSize;
		while (first < ranges.length && ranges[first]!.to <= pos) first++;
		let found = false;
		for (let at = first; at < ranges.length && ranges[at]!.from < end; at++)
			if (ranges[at]!.to > ranges[at]!.from) {
				found = true;
				visit(node, pos, at);
			}
		return found;
	});
}

/** The inline content of each of the sorted `ranges`. */
function runsIn(doc: Node, ranges: readonly ChangedRange[]): Run[][] {
	const runs: Run[][] = ranges.map(() => []);
	walk(doc, ranges, (node, pos, index) => {
		if (!node.isInline) return;
		const { from, to } = ranges[index]!;
		const text = node.isText
			? node.text!.slice(Math.max(0, from - pos), to - pos)
			: `\uFFFC${node.type.name}`;
		runs[index]!.push({ text, atom: !node.isText, marks: node.marks, ...inlineFormatting(node) });
	});
	return runs;
}
const textOf = (runs: readonly Run[]) => runs.map((run) => run.text).join('');

/** The paragraphs with an id, by id. */
function paragraphsById(doc: Node): Map<unknown, Node[]> {
	const found = new Map<unknown, Node[]>();
	doc.descendants((node) => {
		const { id } = node.attrs;
		if (node.type.name === 'paragraph' && id) found.set(id, [...(found.get(id) ?? []), node]);
		return !node.isTextblock;
	});
	return found;
}

function judge(tr: Transaction, state: EditorState, styles: StyleLocks): boolean {
	const { before, doc } = tr;
	// What a paste or a drop brings is already without formatting (`stripPastedFormatting`).
	const pasted = /^(?:paste|drop)$/u.test(String(tr.getMeta('uiEvent')));
	const points = tr.steps.flatMap((item, step) => {
		if (item instanceof AddMarkStep || item instanceof RemoveMarkStep)
			return [{ step, from: item.from, to: item.to }];
		return item instanceof AttrStep ? [{ step, from: item.pos, to: item.pos + 1 }] : [];
	});
	const inserted = replacedRanges(tr.mapping.maps);
	const moved = inserted.length > 0;
	const formatted =
		moved && points.length
			? without(merged(changedRanges(tr.mapping.maps, points).slice(-points.length)), inserted)
			: merged(points);
	let back: Mapping | undefined;
	const old = (pos: number, side: number) =>
		moved ? (back ??= tr.mapping.invert()).map(pos, side) : pos;

	// The formatting the place of the edit, its caret and what it removed have.
	const texts = new Known();
	const paragraphs = new Known();
	const know = (node: Node) => {
		if (node.isInline) texts.add(inlineFormatting(node));
		else if (node.type.name === 'paragraph') paragraphs.add(paragraphFormatting(node));
	};
	const knowAround = (pos: number) => {
		const $pos = before.resolve(pos);
		texts.add(markFormatting($pos.marks()));
		know($pos.parent);
		for (const near of [$pos.nodeBefore, $pos.nodeAfter])
			if (near) {
				know(near);
				near.descendants(know);
			}
	};
	texts.add(markFormatting(state.storedMarks ?? []));
	knowAround(state.selection.from);
	const removed = inserted.map((range) => range.old);
	for (const { from, to } of removed) {
		knowAround(from);
		if (to > from) knowAround(to);
	}
	walk(before, removed, know);

	const generated = generatedIn(tr);
	/** Whether `next` may stand where `was` stood. */
	const keeps = (was: Formatting, next: Formatting) =>
		was.direct === next.direct && styled(next.style, [was.style], styles);
	/** Whether each character has the formatting it had. */
	const sameRuns = (was: readonly Run[], now: readonly Run[]) => {
		let index = 0;
		let left = 0;
		return now.every((run) => {
			for (let size = run.text.length; size > 0;) {
				left ||= was[index]?.text.length ?? 0;
				if (!left || !(generated?.text(run) || keeps(was[index]!, run))) return false;
				const step = Math.min(size, left);
				size -= step;
				left -= step;
				if (!left) index++;
			}
			return true;
		});
	};

	const { storedMarks, storedMarksSet, docChanged, selection } = tr;
	if (storedMarksSet && storedMarks) {
		// The formatting of the text typed next, which a shortcut sets at a caret.
		const next = markFormatting(storedMarks);
		const here = markFormatting(selection.$from.marks());
		const current = markFormatting(state.storedMarks ?? state.selection.$from.marks());
		if (docChanged) {
			texts.add(here);
			if (!texts.allows(next, styles)) return false;
		} else if (!keeps(current, next) && !keeps(here, next)) return false;
	}

	const same = runsIn(
		before,
		formatted.map(({ from, to }) => ({ from: old(from, -1), to: old(to, 1) })),
	);
	if (!runsIn(doc, formatted).every((now, index) => sameRuns(same[index]!, now))) return false;
	const gone = runsIn(before, removed);
	for (const [index, now] of runsIn(doc, inserted).entries()) {
		const was = gone[index]!;
		// Text that was replaced by the same text only changed its formatting.
		if (!pasted && textOf(was) === textOf(now)) {
			if (!sameRuns(was, now)) return false;
		} else if (!now.every((run) => run.atom || generated?.text(run) || texts.allows(run, styles)))
			return false;
	}

	let ids: Map<unknown, Node[]>[] | undefined;
	/** The paragraph `next` was, unless it is a copy of one that still stands as it was. */
	const origin = (next: Node, pos: number): Node | undefined => {
		if (pasted) return undefined;
		const [were, are] = (ids ??= [paragraphsById(before), paragraphsById(doc)]) as [
			Map<unknown, Node[]>,
			Map<unknown, Node[]>,
		];
		const { id } = next.attrs;
		const was = were.get(id)?.[0];
		if (was) {
			const copied = are
				.get(id)!
				.some(
					(node) => node !== next && sameJson(paragraphFormatting(node), paragraphFormatting(was)),
				);
			return copied ? undefined : was;
		}
		// A paragraph that was given another id in the same edit.
		const at = before.nodeAt(old(pos, 1));
		return at?.type.name === 'paragraph' && !are.has(at.attrs.id) && at.content.eq(next.content)
			? at
			: undefined;
	};
	let allowed = true;
	const ranges = merged([...inserted, ...formatted]);
	walk(doc, ranges, (node, pos, index) => {
		if (!allowed || node.type.name !== 'paragraph' || pos < ranges[index]!.from) return;
		if (generated?.paragraph(node)) return;
		const next = paragraphFormatting(node);
		const was = origin(node, pos);
		allowed = was
			? keeps(paragraphFormatting(was), next) || leavesList(was, node)
			: paragraphs.allows(next, styles);
	});
	return allowed;
}

/**
 * Whether a local transaction keeps to the formatting restriction. Run it only while the
 * restriction is enforced. Not judged are remote updates (the peer's own editor decided), undo
 * and redo, and what Track Changes' plugin key marks as a replay: an accepted edit redone as a
 * revision, accepting or rejecting revisions, and a whole model the host applies.
 */
export function formattingTransactionAllowed(
	tr: Transaction,
	state: EditorState,
	styles: StyleLocks,
): boolean {
	if (!tr.docChanged && !tr.storedMarksSet) return true;
	if (
		tr.getMeta('y-sync$') !== undefined ||
		tr.getMeta(REMOTE_TRANSACTION_META) ||
		tr.getMeta('history$') !== undefined ||
		(tr.getMeta(trackChangesPluginKey) as { replay?: true } | undefined)?.replay
	)
		return true;
	return judge(tr, state, styles);
}
