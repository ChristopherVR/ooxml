// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Inline content controls holding another container: a control (a text form field in a control in
// a control, as in some university templates), a hyperlink or a simple field. The paragraph writer
// rebuilds one container around each group of runs, so it cannot write such a nest back. When an
// edit leaves every run of a nest as it was, the nest is kept exactly as read: it stands in for the
// writer as one plain placeholder run of the same character length (so markers and comment ranges
// keep their positions), and goes back in the placeholder's place once the rest of the paragraph is
// rebuilt. An edit inside one control of a nest is nested-control-edits.ts; any other edit of a
// nest is refused, so no control is ever lost.
import { isSdt, sdtContent } from './content-control';
import { deepEqual } from './deep-equal';
import { collectNestedInlineSlots } from './inline-slots';
import { positionText } from './inline-marker-positions';
import type { Paragraph, TextRun } from './model';
import { getW, isElement, makeW, named, WORD_NS, type XmlDocument, type XmlElement } from './xml';

/** Markers that pair a start with an end through `w:id`. */
const PAIRED: Record<string, string> = {
	bookmarkStart: 'bookmark',
	bookmarkEnd: 'bookmark',
	commentRangeStart: 'comment',
	commentRangeEnd: 'comment',
	permStart: 'perm',
	permEnd: 'perm',
	moveFromRangeStart: 'moveFrom',
	moveFromRangeEnd: 'moveFrom',
	moveToRangeStart: 'moveTo',
	moveToRangeEnd: 'moveTo',
	customXmlInsRangeStart: 'customXmlIns',
	customXmlInsRangeEnd: 'customXmlIns',
	customXmlDelRangeStart: 'customXmlDel',
	customXmlDelRangeEnd: 'customXmlDel',
};

const descendants = (element: XmlElement): XmlElement[] =>
	Array.from(element.getElementsByTagNameNS('*', '*')) as XmlElement[];

/** Whether a range marker in `element` has its other end outside it. */
export function hasOpenRange(element: XmlElement, paragraph: XmlElement): boolean {
	const inside = new Map<string, number>();
	for (const child of descendants(element)) {
		const kind = PAIRED[child.localName];
		const id = getW(child, 'id');
		if (kind && id !== undefined)
			inside.set(`${kind}:${id}`, (inside.get(`${kind}:${id}`) ?? 0) + 1);
	}
	for (const child of descendants(paragraph)) {
		const kind = PAIRED[child.localName];
		const id = getW(child, 'id');
		if (!kind || id === undefined || !inside.has(`${kind}:${id}`)) continue;
		if (!element.contains(child)) return true;
	}
	return [...inside.values()].some((count) => count !== 2);
}

/** Whether the runs open and close the same complex fields. */
function fieldsBalanced(runs: readonly TextRun[]): boolean {
	let depth = 0;
	for (const run of runs) {
		if (run.fieldChar === 'begin') depth++;
		else if (run.fieldChar === 'end' && --depth < 0) return false;
	}
	return depth === 0;
}

/** The length of the longest run list `a` and `b` share at their start (or end, `fromEnd`). */
export function sharedRuns(
	a: readonly TextRun[],
	b: readonly TextRun[],
	fromEnd: boolean,
	limit: number,
) {
	let count = 0;
	while (count < limit) {
		const left = fromEnd ? a[a.length - 1 - count] : a[count];
		const right = fromEnd ? b[b.length - 1 - count] : b[count];
		if (!deepEqual(left, right)) break;
		count++;
	}
	return count;
}

/**
 * A run that shows and marks nothing (`<w:r><w:rPr>…</w:rPr></w:r>`): the editor does not keep
 * one, so a paragraph read back from it has lost such runs without any edit.
 */
function isEmptyRun(run: TextRun): boolean {
	return (
		positionText(run) === '' &&
		!run.commentIds?.length &&
		!run.contentControl &&
		!run.outerContentControls &&
		!run.link &&
		!run.formField &&
		!run.symbol &&
		!run.symbols &&
		!run.positionalTab &&
		!run.revision
	);
}

/**
 * `now` with the empty runs of `base` it lacks put back where they were, in the runs the edit left
 * alone at the start and the end of the paragraph, so that those runs line up with the source.
 */
export function withDroppedEmptyRuns(now: Paragraph, base: Paragraph): Paragraph {
	const a = base.runs;
	const b = now.runs;
	const head: TextRun[] = [];
	let i = 0;
	let j = 0;
	while (i < a.length && j < b.length) {
		if (deepEqual(a[i], b[j])) {
			head.push(b[j++]!);
			i++;
		} else if (isEmptyRun(a[i]!)) head.push(a[i++]!);
		else break;
	}
	const tail: TextRun[] = [];
	let k = a.length - 1;
	let l = b.length - 1;
	while (k >= i && l >= j) {
		if (deepEqual(a[k], b[l])) {
			tail.unshift(b[l--]!);
			k--;
		} else if (isEmptyRun(a[k]!)) tail.unshift(a[k--]!);
		else break;
	}
	const runs = [...head, ...b.slice(j, l + 1), ...tail];
	return runs.length === b.length ? now : { ...now, runs };
}

interface Nest {
	element: XmlElement;
	/** Its runs in the source paragraph, and where they now are: [start, end). */
	base: [number, number];
	now: [number, number];
	names: string[];
	placeholder: string;
}

/** Whether a control holds another control, a hyperlink or a simple field. */
export function holdsContainer(sdt: XmlElement): boolean {
	const content = sdtContent(sdt);
	return ['sdt', 'hyperlink', 'fldSimple'].some(
		(name) => (content?.getElementsByTagNameNS(WORD_NS, name).length ?? 0) > 0,
	);
}

/** Whether a hyperlink holds another hyperlink, which the writer cannot rebuild either. */
function holdsHyperlink(hyperlink: XmlElement): boolean {
	return hyperlink.getElementsByTagNameNS(WORD_NS, 'hyperlink').length > 0;
}

/**
 * The top-level controls of `node` holding another container, and its hyperlinks holding another
 * hyperlink, with their run ranges.
 */
function findNests(node: XmlElement, base: Paragraph, now: Paragraph): Nest[] | undefined {
	const tops = Array.from(node.childNodes).filter(
		(child): child is XmlElement =>
			isElement(child) &&
			((isSdt(child) && holdsContainer(child)) ||
				(named(child, 'hyperlink') && holdsHyperlink(child))),
	);
	if (!tops.length) return undefined;
	const slots = collectNestedInlineSlots(node);
	if (!slots || slots.length !== base.runs.length) return undefined;
	const topOf = (element: XmlElement | undefined) => {
		let at: Node | null | undefined = element;
		while (at && at.parentNode !== node) at = at.parentNode;
		return at;
	};
	const limit = Math.min(base.runs.length, now.runs.length);
	const head = sharedRuns(base.runs, now.runs, false, limit);
	const tail = sharedRuns(base.runs, now.runs, true, limit - head);
	const shift = now.runs.length - base.runs.length;
	const nests: Nest[] = [];
	for (const [index, element] of tops.entries()) {
		const held = slots.flatMap((slot, at) =>
			topOf(slot.element ?? slot.container) === element ? [at] : [],
		);
		const start = held[0];
		const end = held.at(-1)! + 1;
		if (start === undefined || end - start !== held.length) return undefined;
		const runs = base.runs.slice(start, end);
		const length = runs.reduce((sum, run) => sum + positionText(run).length, 0);
		if (!length || !fieldsBalanced(runs) || runs.some((run) => run.commentIds?.length))
			return undefined;
		if (hasOpenRange(element, node)) return undefined;
		let moved: [number, number];
		if (end <= head) moved = [start, end];
		else if (start >= base.runs.length - tail) moved = [start + shift, end + shift];
		else return undefined;
		const names = Array.from(element.getElementsByTagNameNS(WORD_NS, 'bookmarkStart')).flatMap(
			(marker) => getW(marker as XmlElement, 'name') ?? [],
		);
		const placeholder = String.fromCharCode(0xe000 + index).repeat(length);
		nests.push({ element, base: [start, end], now: moved, names, placeholder });
	}
	return nests;
}

/** `paragraph` with each nest's runs replaced by its placeholder run and its bookmarks left out. */
function withPlaceholders(paragraph: Paragraph, nests: Nest[], side: 'base' | 'now'): Paragraph {
	const runs = [...paragraph.runs];
	for (const nest of [...nests].reverse()) {
		const [start, end] = nest[side];
		runs.splice(start, end - start, { text: nest.placeholder });
	}
	const hidden = new Set(nests.flatMap((nest) => nest.names));
	return {
		...paragraph,
		runs,
		...(paragraph.bookmarks && {
			bookmarks: paragraph.bookmarks.filter((name) => !hidden.has(name)),
		}),
	};
}

/**
 * Writes `now` over the source paragraph `node` with `write`, keeping its nested inline content
 * controls as read. Returns undefined (leaving `node` as it was) when the paragraph has no such
 * nest or the edit touches one; throws when the rebuilt paragraph has no exact place for a nest.
 */
export function writeAroundNestedControls(
	doc: XmlDocument,
	now: Paragraph,
	node: XmlElement,
	base: Paragraph,
	write: (now: Paragraph, base: Paragraph) => XmlElement,
): XmlElement | undefined {
	if (now.bookmarkAnchors || base.bookmarkAnchors) return undefined;
	now = withDroppedEmptyRuns(now, base);
	const nests = findNests(node, base, now);
	if (!nests) return undefined;
	// A bookmark inside a nest stays there: it must still be in the model.
	for (const nest of nests)
		for (const name of nest.names)
			if (base.bookmarks?.includes(name) && !now.bookmarks?.includes(name)) return undefined;
	for (const nest of nests) {
		const run = makeW(doc, 'r');
		const text = makeW(doc, 't');
		text.appendChild(doc.createTextNode(nest.placeholder));
		run.appendChild(text);
		node.replaceChild(run, nest.element);
	}
	const written = write(withPlaceholders(now, nests, 'now'), withPlaceholders(base, nests, 'base'));
	for (const nest of nests) {
		const runs = Array.from(written.getElementsByTagNameNS(WORD_NS, 'r')).filter(
			(run) => run.textContent === nest.placeholder,
		);
		const [run] = runs;
		const only = run && Array.from(run.childNodes).filter(isElement);
		if (runs.length !== 1 || run!.parentNode !== written || only!.length !== 1)
			throw new Error('A nested content control has no exact place in the rebuilt paragraph.');
		written.replaceChild(nest.element, run!);
	}
	// No piece of a placeholder may be left outside the nests (a split run).
	const marks = nests.map((nest) => nest.placeholder[0]!);
	const left = Array.from(written.getElementsByTagNameNS(WORD_NS, 't')).filter(
		(text) => !nests.some((nest) => nest.element.contains(text)),
	);
	if (left.some((text) => marks.some((mark) => text.textContent?.includes(mark))))
		throw new Error('A nested content control has no exact place in the rebuilt paragraph.');
	return written;
}
