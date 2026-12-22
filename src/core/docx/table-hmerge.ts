// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Legacy horizontal merges (`w:hMerge`): a `restart` cell and the `continue` cells after it show as
// one cell in Word 16 (its object model reports one cell, holding the first cell's text). The
// model reads them as that one cell, with `w:gridSpan`, and a table that is written again is
// normalised the same way first, so the cells the model holds and the cells in the XML agree.
// A table that is not edited keeps its `w:hMerge` cells byte for byte.
import { flatCells, flatRows } from './parse-content-control';
import { LiteElement, serializeLiteElement } from '../xml/index';
import { first, getW, isElement, makeW, named, parseXml, WORD_NS, type XmlElement } from './xml';

const setW = (element: XmlElement, name: string, value: string): void =>
	element.setAttributeNS(WORD_NS, `w:${name}`, value);
const elementsOf = (parent: XmlElement): XmlElement[] =>
	Array.from(parent.childNodes).filter(isElement);

const spanOf = (tc: XmlElement): number => {
	const value = Number(getW(first(first(tc, 'tcPr'), 'gridSpan'), 'val'));
	return Number.isInteger(value) && value > 0 ? value : 1;
};

/** The `w:tcW` width in twips, when it is one (`type` dxa or absent). */
function widthOf(tc: XmlElement): number | undefined {
	const width = first(first(tc, 'tcPr'), 'tcW');
	if (!width || (getW(width, 'type') ?? 'dxa') !== 'dxa') return undefined;
	const value = Number(getW(width, 'w'));
	return Number.isFinite(value) ? value : undefined;
}

/** Sets `w:gridSpan` on a cell, in `CT_TcPr` order (after `w:cnfStyle` and `w:tcW`). */
function setSpan(tc: XmlElement, span: number): void {
	const doc = tc.ownerDocument!;
	let props = first(tc, 'tcPr');
	if (!props) {
		props = makeW(doc, 'tcPr');
		tc.insertBefore(props, tc.firstChild);
	}
	let element = first(props, 'gridSpan');
	if (!element) {
		element = makeW(doc, 'gridSpan');
		const anchor = first(props, 'tcW') ?? first(props, 'cnfStyle');
		props.insertBefore(element, anchor ? anchor.nextSibling : props.firstChild);
	}
	setW(element, 'val', String(span));
}

/** Whether a block of a continuation cell holds anything (an empty paragraph does not). */
const holdsContent = (block: XmlElement): boolean =>
	!named(block, 'p') ||
	Array.from(block.childNodes).some(
		(node) => node.nodeType === 1 && !named(node as XmlElement, 'pPr'),
	);

function normalizeRows(table: XmlElement): boolean {
	let changed = false;
	for (const row of flatRows(table)) {
		let origin: XmlElement | undefined;
		for (const { element: tc } of flatCells(row.element)) {
			const props = first(tc, 'tcPr');
			const mark = first(props, 'hMerge');
			if (!props || !mark) {
				origin = undefined;
				continue;
			}
			changed = true;
			const restart = getW(mark, 'val') === 'restart';
			props.removeChild(mark);
			if (restart || !origin) {
				origin = tc;
				continue;
			}
			// A continuation goes into the cell it continues: its columns, its width and anything
			// it holds (Word hides it; the model keeps it rather than lose it).
			const width = widthOf(origin);
			const more = widthOf(tc);
			setSpan(origin, spanOf(origin) + spanOf(tc));
			if (width !== undefined && more !== undefined)
				setW(first(first(origin, 'tcPr'), 'tcW')!, 'w', String(width + more));
			for (const block of elementsOf(tc).filter((child) => !named(child, 'tcPr')))
				if (holdsContent(block)) origin.appendChild(block);
			// A cell ends with a paragraph.
			const last = elementsOf(origin).at(-1);
			if (last && named(last, 'tbl')) origin.appendChild(makeW(origin.ownerDocument!, 'p'));
			tc.parentNode?.removeChild(tc);
		}
	}
	return changed;
}

/** Turns the legacy horizontal merges of `table` and its nested tables into `w:gridSpan` cells. */
export function normalizeHorizontalMerges(table: XmlElement): boolean {
	let changed = false;
	for (const inner of Array.from(table.getElementsByTagNameNS(WORD_NS, 'tbl')))
		changed = normalizeRows(inner) || changed;
	return normalizeRows(table) || changed;
}

/** The normalised copy each table with a legacy horizontal merge was read from. */
const copies = new WeakMap<XmlElement, XmlElement>();

/** The element of the source that each element of such a copy was made from. */
const sources = new WeakMap<XmlElement, XmlElement>();

/** What `element` of a table read through `withoutHorizontalMerges` is in the table itself. */
export const sourceElement = (element: XmlElement): XmlElement => sources.get(element) ?? element;

/** The tree a table was read from: `table`, or its copy from `withoutHorizontalMerges`. */
export const tableAsRead = (table: XmlElement): XmlElement => copies.get(table) ?? table;

/** `table` itself when it has no legacy horizontal merge, else a normalised copy for reading. */
export function withoutHorizontalMerges(table: XmlElement): XmlElement {
	if (!table.getElementsByTagNameNS(WORD_NS, 'hMerge').length) return table;
	// The read-only tree of a loaded part cannot be changed or cloned: parse the table again.
	let copy: XmlElement;
	if (table instanceof LiteElement) copy = parseXml(serializeLiteElement(table)).documentElement;
	else {
		copy = table.cloneNode(true) as XmlElement;
		const originals = Array.from(table.getElementsByTagName('*'));
		for (const [index, element] of Array.from(copy.getElementsByTagName('*')).entries())
			sources.set(element, originals[index]!);
	}
	normalizeHorizontalMerges(copy);
	copies.set(table, copy);
	return copy;
}
