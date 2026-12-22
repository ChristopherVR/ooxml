// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Pieces of the merge-aware table writer (write-table-structure.ts) that follow Word's handling of
// the XML around rows and cells: a new row takes the row exceptions and unmodelled row properties
// of the row it copies, a row or cell control left empty by a delete goes, and a bookmark that
// starts or ends in a deleted row or cell moves to its neighbour, as Word 16 saves it.
import type { Table } from './model';
import { isSdt, sdtContent } from './content-control';
import { flatCellParagraphs } from './parse-content-control';
import { isCommentReferenceRun } from './parse-revisions';
import { unwrapContentControl } from './write-content-control';
import { replaceSlots } from './write-slots';
import { children, first, makeW, named, WORD_NS, type XmlDocument, type XmlElement } from './xml';

type RowProperties = NonNullable<Table['rowProperties']>[number];

/** What a copied row shares with its source: everything but its control and revisions. */
export function copiedShape(properties: RowProperties | undefined): RowProperties {
	const {
		contentControl: _control,
		revision: _revision,
		insertion: _insertion,
		formatRevision: _format,
		...shape
	} = properties ?? {};
	return shape;
}

/** Row properties a new row does not copy (Word 16: tracked row changes stay on their row). */
const UNCOPIED_ROW_PROPERTIES = ['ins', 'del', 'trPrChange', 'cnfStyle'];

/**
 * A new row built from `source`, the row the edit copied: its `w:tblPrEx` and its `w:trPr` without
 * revisions, so unmodelled row properties (`w:jc`, `w:hidden`, cell spacing) come along. The
 * row's own attributes (`w14:paraId`) are not copied; ids stay unique.
 */
export function newRowFrom(doc: XmlDocument, source: XmlElement | undefined): XmlElement {
	const tr = makeW(doc, 'tr');
	if (!source) return tr;
	for (const name of ['tblPrEx', 'trPr']) {
		const element = first(source, name);
		if (!element) continue;
		const copy = element.cloneNode(true) as XmlElement;
		if (name === 'trPr')
			for (const drop of UNCOPIED_ROW_PROPERTIES)
				for (const old of children(copy, drop)) copy.removeChild(old);
		if (name === 'tblPrEx')
			for (const old of children(copy, 'tblPrExChange')) copy.removeChild(old);
		tr.appendChild(copy);
	}
	return tr;
}

/**
 * The source row each new row of the result copies: the row before it or, when that one is not
 * shaped like it (an insert above the first row), the row after it.
 */
export function rowSources(
	table: Table,
	base: Table,
	sourceRows: readonly (number | undefined)[],
): (number | undefined)[] {
	const shape = (properties: RowProperties | undefined) => JSON.stringify(copiedShape(properties));
	return sourceRows.map((source, index) => {
		if (source !== undefined) return source;
		const wanted = shape(table.rowProperties?.[index]);
		const near = (step: 1 | -1) => {
			for (let at = index + step; at >= 0 && at < sourceRows.length; at += step)
				if (sourceRows[at] !== undefined) return sourceRows[at];
			return undefined;
		};
		const before = near(-1);
		const after = near(1);
		if (before !== undefined && shape(base.rowProperties?.[before]) === wanted) return before;
		if (after !== undefined && shape(base.rowProperties?.[after]) === wanted) return after;
		return before ?? after;
	});
}

/**
 * Takes the ids off the controls around the paragraphs of a cell an edit drops, before the edit is
 * written: a paragraph that moves out of it (a merge) takes its control, and so its id, along.
 */
export function releaseControlIds(tc: XmlElement): void {
	for (const entry of flatCellParagraphs(tc))
		for (const sdt of [entry.sdt, ...(entry.outer ?? []).map((outer) => outer.sdt)]) {
			const id = sdt && first(first(sdt, 'sdtPr'), 'id');
			if (id) id.parentNode?.removeChild(id);
		}
}

/** The element a wrapper holds its rows or cells in: `w:sdtContent`, or the `w:customXml` itself. */
const wrapperContent = (node: XmlElement): XmlElement | undefined =>
	isSdt(node) ? sdtContent(node) : named(node, 'customXml') ? node : undefined;

/** Unwraps every row or cell control (or custom XML) under `parent` that holds no row or cell any more. */
export function dropEmptyControls(parent: XmlElement, holds: 'tr' | 'tc'): void {
	for (const child of Array.from(parent.childNodes)) {
		const element = child as XmlElement;
		if (child.nodeType !== 1) continue;
		const content = wrapperContent(element);
		if (!content) continue;
		dropEmptyControls(content, holds);
		if (Array.from(content.childNodes).some((node) => holdsAny(node, holds))) continue;
		if (isSdt(element)) unwrapContentControl(element);
		else child.parentNode?.removeChild(child);
	}
}

const holdsAny = (node: ChildNode, holds: string): boolean => {
	if (node.nodeType !== 1) return false;
	const element = node as XmlElement;
	if (named(element, holds)) return true;
	const content = wrapperContent(element);
	return (
		Boolean(content) && Array.from(content!.childNodes).some((inner) => holdsAny(inner, holds))
	);
};

const markerId = (element: XmlElement) => element.getAttributeNS(WORD_NS, 'id');

/** The first and last paragraph of a row or cell, for a moved bookmark edge. */
function edgeParagraph(element: XmlElement, last: boolean): XmlElement | undefined {
	const paragraphs = Array.from(element.getElementsByTagNameNS(WORD_NS, 'p'));
	return last ? paragraphs.at(-1) : paragraphs[0];
}

/**
 * Keeps the bookmarks that start or end in content a structure edit removed, as Word does: a start
 * moves to the start of the next surviving row or cell, an end to the end of the one before it. A
 * bookmark wholly inside the removed content goes with it. `removed` are the dropped rows or cells,
 * already out of the document, each with the surviving neighbours it had; a partner still in the
 * document is one the edit kept.
 */
export function moveBookmarkEdges(
	doc: XmlDocument,
	removed: readonly { element: XmlElement; before?: XmlElement; after?: XmlElement }[],
): void {
	const root = doc.documentElement;
	if (!root) return;
	for (const { element, before, after } of removed) {
		for (const marker of Array.from(element.getElementsByTagNameNS(WORD_NS, 'bookmarkStart'))) {
			const id = markerId(marker);
			const end = Array.from(root.getElementsByTagNameNS(WORD_NS, 'bookmarkEnd')).find(
				(candidate) => markerId(candidate) === id,
			);
			const target = after && edgeParagraph(after, false);
			if (!end || !target) continue;
			const properties = first(target, 'pPr');
			target.insertBefore(marker, properties ? properties.nextSibling : target.firstChild);
		}
		for (const marker of Array.from(element.getElementsByTagNameNS(WORD_NS, 'bookmarkEnd'))) {
			const id = markerId(marker);
			const start = Array.from(root.getElementsByTagNameNS(WORD_NS, 'bookmarkStart')).find(
				(candidate) => markerId(candidate) === id,
			);
			const target = before && edgeParagraph(before, true);
			if (!start || !target) continue;
			target.appendChild(marker);
		}
	}
}

const insideParagraph = (node: XmlElement): boolean => {
	let parent = node.parentNode as XmlElement | null;
	while (parent && !named(parent, 'p')) parent = parent.parentNode as XmlElement | null;
	return Boolean(parent);
};

/** The first element `accepts` takes in `node` (itself included), from either end. */
function firstIn(
	node: Node,
	forward: boolean,
	accepts: (element: XmlElement) => boolean,
): XmlElement | undefined {
	if (node.nodeType !== 1) return undefined;
	if (accepts(node as XmlElement)) return node as XmlElement;
	const children = Array.from(node.childNodes);
	for (const child of forward ? children : children.reverse()) {
		const found = firstIn(child, forward, accepts);
		if (found) return found;
	}
	return undefined;
}

/** The nearest element `accepts` takes after `node`, or before it, in document order. */
function firstBeside(
	node: XmlElement,
	forward: boolean,
	accepts: (element: XmlElement) => boolean,
): XmlElement | undefined {
	for (let current: Node | null = node; current; current = current.parentNode) {
		let sibling = forward ? current.nextSibling : current.previousSibling;
		for (; sibling; sibling = forward ? sibling.nextSibling : sibling.previousSibling) {
			const found = firstIn(sibling, forward, accepts);
			if (found) return found;
		}
	}
	return undefined;
}

/**
 * The nearest element `accepts` takes to where removed content stood between `from` and `to`, the rows
 * or cells beside it in the direction of the search: what stands between them comes first.
 */
function nearestTo(
	from: XmlElement | undefined,
	to: XmlElement | undefined,
	forward: boolean,
	accepts: (element: XmlElement) => boolean,
): XmlElement | undefined {
	if (from) return firstBeside(from, forward, accepts);
	if (!to) return undefined;
	const parent = to.parentNode!;
	let node: Node | null = forward ? parent.firstChild : parent.lastChild;
	for (; node; node = forward ? node.nextSibling : node.previousSibling) {
		const found = firstIn(node, forward, accepts);
		if (found) return found;
		if (node === to) break;
	}
	return firstBeside(to, forward, accepts);
}

/** Whether an element is a paragraph, or the edge `local` of comment `id`. */
const paragraphOrEdge = (local: string, id: string | null) => (node: XmlElement) =>
	named(node, 'p') || (named(node, local) && markerId(node) === id);

/**
 * Does the same for the comment ranges whose edges stand between paragraphs, which the paragraph
 * writer leaves alone: an edge moves beside the paragraph next to the removed content, and the
 * reference run that anchors the comment goes with its end. Where no row or cell is left on that
 * side, that is the next paragraph after the row or table, or the last one before it. An edge never
 * passes the other edge of its comment: it stops beside it, and the comment is then on no text.
 */
export function moveCommentEdges(
	doc: XmlDocument,
	removed: readonly { element: XmlElement; before?: XmlElement; after?: XmlElement }[],
): void {
	const root = doc.documentElement;
	if (!root) return;
	const edges = (parent: XmlElement, local: string) =>
		Array.from(parent.getElementsByTagNameNS(WORD_NS, local));
	const survives = (local: string, id: string | null) =>
		edges(root, local).some((candidate) => markerId(candidate) === id);
	for (const { element, before, after } of removed) {
		for (const marker of edges(element, 'commentRangeStart')) {
			const id = markerId(marker);
			if (insideParagraph(marker) || !survives('commentRangeEnd', id)) continue;
			const target = nearestTo(before, after, true, paragraphOrEdge('commentRangeEnd', id));
			target?.parentNode!.insertBefore(marker, target);
		}
		for (const marker of edges(element, 'commentRangeEnd')) {
			const id = markerId(marker);
			if (insideParagraph(marker) || !survives('commentRangeStart', id)) continue;
			const target = nearestTo(after, before, false, paragraphOrEdge('commentRangeStart', id));
			target?.parentNode!.insertBefore(marker, target.nextSibling);
		}
		for (const reference of edges(element, 'commentReference')) {
			const end = edges(root, 'commentRangeEnd').find(
				(candidate) => markerId(candidate) === markerId(reference),
			);
			const run = reference.parentNode as XmlElement;
			if (!end || insideParagraph(end) || !isCommentReferenceRun(run)) continue;
			// The reference follows the range: at the end of the paragraph the range ends after, or
			// first in the next one when the range holds no text any more.
			const last = firstBeside(
				end,
				false,
				paragraphOrEdge('commentRangeStart', markerId(reference)),
			);
			if (last && named(last, 'p')) last.appendChild(run);
			else {
				const next = firstBeside(end, true, (node) => named(node, 'p'));
				const properties = next && first(next, 'pPr');
				next?.insertBefore(run, properties ? properties.nextSibling : next.firstChild);
			}
		}
	}
}

/** The child of `parent` that holds `node` (the node itself, or a control around it). */
function topLevel(node: Node, parent: XmlElement): Node | undefined {
	let current: Node | null = node;
	while (current && current.parentNode !== parent) current = current.parentNode;
	return current ?? undefined;
}

const isHolder = (node: Node | null, holds: string): boolean =>
	Boolean(node) && holdsAny(node as ChildNode, holds);

/**
 * Puts the rows of a table, or the cells of a row, in the order of `nextNodes`: the nodes that
 * stay keep their place (in the controls around them), the dropped ones go and each new one goes
 * right after the node before it, outside the control that node ends, as Word inserts rows and
 * cells. When the edit reorders the nodes that stay (a sort), they take each other's slots.
 */
export function placeInOrder(
	parent: XmlElement,
	oldNodes: readonly XmlElement[],
	nextNodes: readonly XmlElement[],
	holds: 'tr' | 'tc',
): void {
	const old = new Set<Node>(oldNodes);
	const staying = nextNodes.filter((node) => old.has(node));
	const order = oldNodes.filter((node) => staying.includes(node));
	if (
		staying.some((node, index) => node !== order[index]) ||
		staying.length !== new Set(staying).size
	) {
		replaceSlots(parent, oldNodes, nextNodes);
		return;
	}
	const kept = new Set<Node>(staying);
	for (const node of oldNodes) if (!kept.has(node)) node.parentNode?.removeChild(node);
	let previous: Node | undefined;
	for (const node of nextNodes) {
		if (kept.has(node)) {
			previous = node;
			continue;
		}
		if (previous) {
			// Climb out of each control or custom XML the previous node ends.
			let after: Node = previous;
			while (after.parentNode !== parent) {
				let next = after.nextSibling;
				while (next && !isHolder(next, holds)) next = next.nextSibling;
				if (next) break;
				const wrapper: Node = after.parentNode!;
				after = named(wrapper as XmlElement, 'sdtContent') ? wrapper.parentNode! : wrapper;
			}
			after.parentNode!.insertBefore(node, after.nextSibling);
		} else {
			const first = staying[0] && topLevel(staying[0], parent);
			parent.insertBefore(node, first ?? null);
		}
		previous = node;
	}
}
