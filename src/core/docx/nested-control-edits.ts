// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// An edit inside an inline content control nested in another one (typing a name into the form
// field of a control in a control). The paragraph writer cannot rebuild such a nest
// (nested-inline-controls.ts), but an edit that stays inside one control only changes that
// control's content: its content is rebuilt on its own, as a paragraph of its runs, and every
// element around it (the outer controls, the rest of the paragraph) stays as read.
import type { ContentControl } from './content-control-model';
import { isSdt, sdtContent } from './content-control';
import { patchContentControl } from './write-content-control';
import { deepEqual } from './deep-equal';
import { collectNestedInlineSlots } from './inline-slots';
import { hasOpenRange, sharedRuns, withDroppedEmptyRuns } from './nested-inline-controls';
import type { Paragraph, TextRun } from './model';
import { getW, isElement, makeW, named, WORD_NS, type XmlDocument, type XmlElement } from './xml';

/** The controls around a run, outermost first. */
const chainOf = (run: TextRun): ContentControl[] =>
	run.contentControl ? [...(run.outerContentControls ?? []), run.contentControl] : [];

/** The run without the controls of its chain up to and including `depth`. */
function inside(run: TextRun, depth: number): TextRun {
	const { contentControl: _control, outerContentControls: _outer, ...rest } = run;
	const chain = chainOf(run).slice(depth + 1);
	return {
		...rest,
		...(chain.length && { contentControl: chain.at(-1)! }),
		...(chain.length > 1 && { outerContentControls: chain.slice(0, -1) }),
	};
}

/** The `w:sdt` elements around `element` inside `paragraph`, outermost first. */
function controlsAround(element: XmlElement, paragraph: XmlElement): XmlElement[] {
	const found: XmlElement[] = [];
	for (let at = element.parentNode; at && at !== paragraph; at = at.parentNode)
		if (isElement(at) && isSdt(at)) found.unshift(at);
	return found;
}

const sameIds = (a: ContentControl[], b: ContentControl[]) =>
	a.length === b.length && a.every((control, index) => control.id === b[index]?.id);

/** Bookmark names starting in `element`. */
const bookmarksIn = (element: XmlElement) =>
	Array.from(element.getElementsByTagNameNS(WORD_NS, 'bookmarkStart')).flatMap(
		(marker) => getW(marker as XmlElement, 'name') ?? [],
	);

/**
 * Writes `now` over the source paragraph `node` when the edit stays inside one content control of
 * a nest: `write` rebuilds that control's content as a paragraph of its own. Returns undefined
 * (leaving `node` as it was) when the edit does not fit; throws when the rebuilt content cannot go
 * back exactly.
 */
export function writeInsideNestedControl(
	doc: XmlDocument,
	now: Paragraph,
	node: XmlElement,
	base: Paragraph,
	write: (now: Paragraph, base: Paragraph, target: XmlElement) => XmlElement,
): XmlElement | undefined {
	if (now.bookmarkAnchors || base.bookmarkAnchors) return undefined;
	now = withDroppedEmptyRuns(now, base);
	const { runs: _now, bookmarks: nowNames, ...nowProps } = now;
	const { runs: _base, bookmarks: baseNames, ...baseProps } = base;
	if (!deepEqual(nowProps, baseProps)) return undefined;
	if ([...now.runs, ...base.runs].some((run) => run.commentIds?.length)) return undefined;
	const slots = collectNestedInlineSlots(node);
	if (!slots || slots.length !== base.runs.length) return undefined;
	const limit = Math.min(base.runs.length, now.runs.length);
	const head = sharedRuns(base.runs, now.runs, false, limit);
	const tail = sharedRuns(base.runs, now.runs, true, limit - head);
	const changed = [
		...base.runs.slice(head, base.runs.length - tail),
		...now.runs.slice(head, now.runs.length - tail),
	];
	if (!changed.length) return undefined;
	// The innermost control every changed run is in.
	let common = chainOf(changed[0]!);
	for (const run of changed) {
		const chain = chainOf(run);
		let length = 0;
		while (length < common.length && chain[length]?.id === common[length]!.id) length++;
		common = common.slice(0, length);
	}
	const depth = common.length - 1;
	if (depth < 0) return undefined;
	const id = common[depth]!.id;
	// A source run of that control, in the edit or beside it, tells its element.
	const edited = Array.from({ length: base.runs.length - tail - head }, (_, at) => head + at);
	const near = [...edited, head - 1, base.runs.length - tail].find(
		(at) => chainOf(base.runs[at] ?? { text: '' })[depth]?.id === id,
	);
	const element = near === undefined ? undefined : (slots[near]?.element ?? slots[near]?.container);
	const sdt = element && controlsAround(element, node)[depth];
	const content = sdt && sdtContent(sdt);
	if (!sdt || !content || (named(element, 'sdt') && element === sdt)) return undefined;
	// The control's runs: one stretch, holding the whole edit, read in the same controls.
	const held = slots.flatMap((slot, at) => {
		const source = slot.element ?? slot.container;
		return source && content.contains(source) ? [at] : [];
	});
	const start = held[0];
	const end = held.at(-1)! + 1;
	if (start === undefined || end - start !== held.length) return undefined;
	if (start > head || end < base.runs.length - tail) return undefined;
	const shift = now.runs.length - base.runs.length;
	const before = base.runs.slice(start, end);
	const after = now.runs.slice(start, end + shift);
	if (!after.length) return undefined;
	const outer = chainOf(before[0]!).slice(0, depth + 1);
	for (const run of [...before, ...after])
		if (!sameIds(chainOf(run).slice(0, depth + 1), outer)) return undefined;
	// The controls around the edited one stay as read; the edited one takes its new properties.
	const nowOuter = chainOf(after[0] ?? before[0]!).slice(0, depth + 1);
	if (!deepEqual(nowOuter.slice(0, depth), outer.slice(0, depth))) return undefined;
	// Bookmarks: those of the control are rebuilt with it, the others must not change.
	if (hasOpenRange(content, node)) return undefined;
	const names = new Set(bookmarksIn(content));
	const outside = (list?: string[]) => (list ?? []).filter((name) => !names.has(name));
	if (!deepEqual(outside(nowNames), outside(baseNames))) return undefined;
	const pick = (list?: string[]) => (list ?? []).filter((name) => names.has(name));
	const part = (paragraph: Paragraph, runs: TextRun[], list?: string[]): Paragraph => ({
		type: 'paragraph',
		id: paragraph.id,
		runs: runs.map((run) => inside(run, depth)),
		...(list && { bookmarks: pick(list) }),
	});
	const pseudo = makeW(doc, 'p');
	for (const child of Array.from(content.childNodes)) pseudo.appendChild(child);
	const written = write(part(now, after, nowNames), part(base, before, baseNames), pseudo);
	const children = Array.from(written.childNodes);
	if (children.some((child) => isElement(child) && named(child, 'pPr')))
		throw new Error('A nested content control cannot take paragraph properties.');
	for (const child of children) content.appendChild(child);
	if (!deepEqual(nowOuter[depth], outer[depth])) patchContentControl(doc, sdt, nowOuter[depth]!);
	return node;
}
