// The steps that turn the open document into a later version of it: only what differs changes, so
// the caret, the selection and the user's undo steps keep their place in the text around it.
import {
	Fragment,
	Slice,
	type Mark,
	type MarkType,
	type Node as ProseMirrorNode,
} from 'prosemirror-model';
import type { Transform } from 'prosemirror-transform';
import { sameAttr } from '../apply-model';
import type { NodePair } from './blocks';
import { equalPairs } from './pairs';

/** Told of what changes on content that stays. Positions are those of the finished document. */
export interface StepWatcher {
	mark(from: number, to: number, type: MarkType, before?: Mark, after?: Mark): void;
	attribute(node: ProseMirrorNode, name: string, before: unknown, after: unknown): void;
}

/** One document being turned into another. */
interface Job {
	readonly tr: Transform;
	/** Runs once all steps are there. */
	readonly told: (() => void)[] | undefined;
	readonly watcher: StepWatcher | undefined;
}

/** One place in a paragraph: a character of its text, or an object. */
interface Unit {
	key: string;
	/** How many positions it takes. */
	size: number;
}

/** Every step copies the list of blocks: a document changed in more places is replaced instead. */
const MAX_STEPS = 5_000;
export class TooManyChangesError extends Error {}

/** Words, spaces and signs: a changed word is replaced whole, not letter by letter. */
const WORD = /[\p{L}\p{N}\p{M}_]+|\s+|[^\p{L}\p{N}\p{M}_\s]/gu;
/** A script without spaces between words: its characters are compared one by one. */
const NO_SPACES = /[\p{sc=Han}\p{sc=Hiragana}\p{sc=Katakana}\p{sc=Thai}\p{sc=Lao}\p{sc=Khmer}]/u;

function unitsOf(node: ProseMirrorNode): Unit[] {
	const units: Unit[] = [];
	let text = '';
	const flush = () => {
		for (const [word] of text.matchAll(WORD))
			for (const key of NO_SPACES.test(word) ? word : [word]) units.push({ key, size: key.length });
		text = '';
	};
	node.forEach((child) => {
		if (child.isText) text += child.text!;
		else {
			flush();
			units.push({ key: `\u0000${child.type.name}`, size: child.nodeSize });
		}
	});
	flush();
	return units;
}

/** A stretch of a paragraph's content: the same text in both, or replaced. */
interface Stretch {
	fromA: number;
	toA: number;
	fromB: number;
	toB: number;
	same: boolean;
}

function stretches(a: ProseMirrorNode, b: ProseMirrorNode): Stretch[] {
	const [left, right] = [unitsOf(a), unitsOf(b)];
	const starts = (units: readonly Unit[]) => {
		const at = [0];
		for (const { size } of units) at.push(at.at(-1)! + size);
		return at;
	};
	const [atA, atB] = [starts(left), starts(right)];
	const found: Stretch[] = [];
	const add = (fromA: number, toA: number, fromB: number, toB: number, same: boolean) => {
		if (fromA === toA && fromB === toB) return;
		const last = found.at(-1);
		if (last?.same === same) Object.assign(last, { toA, toB });
		else found.push({ fromA, toA, fromB, toB, same });
	};
	let [x, y] = [0, 0];
	const pairs = equalPairs(
		left.map(({ key }) => key),
		right.map(({ key }) => key),
	);
	for (const [i, j] of pairs) {
		add(atA[x]!, atA[i]!, atB[y]!, atB[j]!, false);
		add(atA[i]!, atA[i + 1]!, atB[j]!, atB[j + 1]!, true);
		[x, y] = [i + 1, j + 1];
	}
	add(atA[x]!, atA.at(-1)!, atB[y]!, atB.at(-1)!, false);
	return found;
}

const isHalf = (code: number, first: number) => code >= first && code < first + 0x400;

/** `stretch` taken apart where only its middle differs, as where a letter was added to a word. */
function taken(a: ProseMirrorNode, b: ProseMirrorNode, stretch: Stretch): Stretch[] {
	const { fromA, toA, fromB, toB } = stretch;
	const text = (node: ProseMirrorNode, from: number, to: number) =>
		node.textBetween(from, to, '', '\u0000');
	const [left, right] = [text(a, fromA, toA), text(b, fromB, toB)];
	if (left.includes('\u0000') || right.includes('\u0000')) return [stretch];
	const shorter = Math.min(left.length, right.length);
	let start = 0;
	while (start < shorter && left[start] === right[start]) start++;
	// A character of two halves is kept or replaced whole.
	if (start && isHalf(left.charCodeAt(start - 1), 0xd800)) start--;
	let end = 0;
	while (end < shorter - start && left.at(-1 - end) === right.at(-1 - end)) end++;
	if (end && isHalf(left.charCodeAt(left.length - end), 0xdc00)) end--;
	const [x, y] = [fromA + start, fromB + start];
	const [endA, endB] = [toA - end, toB - end];
	return [
		{ fromA, toA: x, fromB, toB: y, same: true },
		{ fromA: x, toA: endA, fromB: y, toB: endB, same: false },
		{ fromA: endA, toA, fromB: endB, toB, same: true },
	];
}

/** The leaves of `node` in `from..to` with their places, text cut to the range. */
function leaves(node: ProseMirrorNode, from: number, to: number) {
	const found: { node: ProseMirrorNode; from: number; to: number }[] = [];
	node.forEach((child, at) => {
		const [start, end] = [Math.max(from, at), Math.min(to, at + child.nodeSize)];
		if (start < end) found.push({ node: child, from: start, to: end });
	});
	return found;
}

/** `pos` is undefined for the document itself. */
function setAttrs(job: Job, pos: number | undefined, a: ProseMirrorNode, b: ProseMirrorNode): void {
	for (const [name, value] of Object.entries(b.attrs)) {
		if (sameAttr(a.attrs[name], value)) continue;
		if (pos === undefined) job.tr.setDocAttribute(name, value);
		else job.tr.setNodeAttribute(pos, name, value);
		job.watcher?.attribute(b, name, a.attrs[name], value);
	}
}

/** Marks and object attributes of text that is the same in both. `offset` is of `a`'s content. */
function changeLook(
	job: Job,
	a: ProseMirrorNode,
	b: ProseMirrorNode,
	offset: number,
	{ fromA, toA, fromB, toB }: Stretch,
): void {
	const [left, right] = [leaves(a, fromA, toA), leaves(b, fromB, toB)];
	const shift = fromA - fromB;
	const { tr, watcher } = job;
	for (let i = 0, j = 0; i < left.length && j < right.length;) {
		const [x, y] = [left[i]!, right[j]!];
		const from = offset + Math.max(x.from, y.from + shift);
		const to = offset + Math.min(x.to, y.to + shift);
		if (!x.node.isText) setAttrs(job, from, x.node, y.node);
		const missing = (marks: readonly Mark[], mark: Mark) => !mark.isInSet(marks);
		const gone = x.node.marks.filter((mark) => missing(y.node.marks, mark));
		const added = y.node.marks.filter((mark) => missing(x.node.marks, mark));
		// A mark with another value takes the place of the one before.
		for (const mark of gone)
			if (!added.some(({ type }) => type === mark.type && type.excludes(type)))
				tr.removeMark(from, to, mark);
		for (const mark of added) tr.addMark(from, to, mark);
		if (watcher && (gone.length || added.length)) {
			const done = tr.steps.length;
			job.told?.push(() => {
				const rest = tr.mapping.slice(done);
				for (const type of new Set([...gone, ...added].map((mark) => mark.type)))
					watcher.mark(
						rest.map(from, 1),
						rest.map(to, -1),
						type,
						type.isInSet(x.node.marks),
						type.isInSet(y.node.marks),
					);
			});
		}
		if (x.to <= y.to + shift) i++;
		if (y.to + shift <= x.to) j++;
	}
}

function changeText(job: Job, a: ProseMirrorNode, b: ProseMirrorNode, offset: number): void {
	const all = stretches(a, b).flatMap((item) => (item.same ? [item] : taken(a, b, item)));
	for (const stretch of all.reverse()) {
		const { fromA, toA, fromB, toB, same } = stretch;
		if (same) changeLook(job, a, b, offset, stretch);
		else job.tr.replace(offset + fromA, offset + toA, new Slice(b.content.cut(fromB, toB), 0, 0));
	}
}

function changeNode(
	job: Job,
	a: ProseMirrorNode,
	b: ProseMirrorNode,
	pos: number,
	inner: readonly NodePair[] | undefined,
): void {
	if (a === b || a.eq(b)) return;
	if (a.isTextblock) changeText(job, a, b, pos + 1);
	else changeChildren(job, a, b, pos + 1, inner ?? []);
	setAttrs(job, pos, a, b);
}

/** From the end, so the places before stay those of the open document. `offset` is of `a`'s content. */
function changeChildren(
	job: Job,
	a: ProseMirrorNode,
	b: ProseMirrorNode,
	offset: number,
	pairs: readonly NodePair[],
): void {
	const starts = [offset];
	a.forEach((child, at) => starts.push(offset + at + child.nodeSize));
	const bNodes: ProseMirrorNode[] = [];
	b.forEach((child) => bNodes.push(child));
	let [endA, endB] = [a.childCount, b.childCount];
	const gap = (fromA: number, fromB: number) => {
		if (fromA < endA || fromB < endB)
			job.tr.replace(
				starts[fromA]!,
				starts[endA]!,
				new Slice(Fragment.from(bNodes.slice(fromB, endB)), 0, 0),
			);
	};
	for (const pair of [...pairs].reverse()) {
		gap(pair.a + 1, pair.b + 1);
		if (job.tr.steps.length > MAX_STEPS) throw new TooManyChangesError();
		changeNode(job, a.child(pair.a), bNodes[pair.b]!, starts[pair.a]!, pair.inner);
		[endA, endB] = [pair.a, pair.b];
	}
	gap(0, 0);
}

/** Adds the steps that turn the document of `tr` into `next`. */
export function changeTo(
	tr: Transform,
	next: ProseMirrorNode,
	pairs: readonly NodePair[],
	watcher?: StepWatcher,
): void {
	const { doc } = tr;
	const job: Job = { tr, watcher, told: watcher && [] };
	changeChildren(job, doc, next, 0, pairs);
	setAttrs(job, undefined, doc, next);
	for (const tell of job.told ?? []) tell();
}
