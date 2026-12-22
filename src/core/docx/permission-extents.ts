// The extent of each editable range (`w:permStart` .. `w:permEnd`, ECMA-376 Part 1, 17.13.7) in a
// story's XML, wherever its markers stand: in a paragraph, between blocks, rows or cells, or in
// the controls around them. A start pairs with the next end of the same id in document order; one
// without such an end is not a valid range. A range that can be read in two ways opens only what
// both open, and one that cannot be read opens nothing, so nobody edits more than the file allows.
import { isSdt } from './content-control';
import { permissionId } from './permission-markers';
import { tableAsRead } from './table-hmerge';
import { first, getW, isElement, named, type XmlElement } from './xml';

/** The table cell around a place in the story, with the cell around that cell's table. */
interface CellPlace {
	table: XmlElement;
	/** Its place among the row's cells, and the grid columns it takes (`gridEnd` is the last). */
	index: number;
	grid: number;
	gridEnd: number;
	outer?: CellPlace | undefined;
}

export interface PermissionExtent {
	start: XmlElement;
	id: string;
	group?: string;
	user?: string;
	/** `w:colFirst` and `w:colLast`: the only columns of `table` the range opens. */
	columns?: { table: XmlElement; first: number; last: number };
}

/** A paragraph of the story with the markers in it, or a marker between paragraphs. */
export type PermissionItem =
	| {
			paragraph: XmlElement;
			markers: XmlElement[];
			cell?: CellPlace | undefined;
			/** In custom XML around blocks, which the model leaves out. */
			unmodeled?: true;
	  }
	| { paragraph?: undefined; marker: XmlElement };

export interface PermissionStory {
	items: PermissionItem[];
	/** The range each start and end marker belongs to; a marker of none is not in it. */
	extents: Map<XmlElement, PermissionExtent>;
	/**
	 * The ids of markers that lost their place where a table's cells were joined for reading. They
	 * would have one again once the table is written with its cells joined.
	 */
	displaced: Set<string>;
}

const isMarker = (element: XmlElement) => named(element, 'permStart') || named(element, 'permEnd');

/** Zero-width elements that may stand between a displaced marker and the tag that displaced it. */
const NO_CONTENT =
	/^(?:perm|bookmark|commentRange|moveFromRange|moveToRange)(?:Start|End)$|^proofErr$/;
/** Content with a story of its own (text boxes), and properties. */
const APART = /^(?:drawing|pict|object|AlternateContent|sectPr|(?:p|r|tbl|tr|tc|sdt)Pr)$/;

/** The nearest of `siblings` before (`step` -1) or after (1) each one that is not zero-width. */
function neighbours(siblings: readonly XmlElement[], step: 1 | -1): (XmlElement | undefined)[] {
	const found: (XmlElement | undefined)[] = Array.from({ length: siblings.length });
	let nearest: XmlElement | undefined;
	for (let at = step > 0 ? siblings.length - 1 : 0; siblings[at]; at -= step) {
		found[at] = nearest;
		if (!NO_CONTENT.test(siblings[at]!.localName)) nearest = siblings[at];
	}
	return found;
}

/**
 * Tells of each of `siblings` whether its `w:displacedByCustomXml` says no more than its place
 * does: custom XML or a content control's tag beside it displaced it, so no content lies between
 * the two places. The tags are worked out once for all markers, however long their run is.
 */
function displacementReader(siblings: readonly XmlElement[], parent: XmlElement) {
	let next: ReturnType<typeof neighbours> | undefined;
	let prev: ReturnType<typeof neighbours> | undefined;
	return (marker: XmlElement, at: number): boolean => {
		const direction = getW(marker, 'displacedByCustomXml');
		if (direction === undefined) return true;
		if (direction !== 'next' && direction !== 'prev') return false;
		const tags =
			direction === 'next'
				? (next ??= neighbours(siblings, 1))
				: (prev ??= neighbours(siblings, -1));
		const tag = tags[at] ?? parent;
		return isSdt(tag) || named(tag, 'customXml') || (tag === parent && named(tag, 'sdtContent'));
	};
}

const wholeNumber = (value: string | undefined) =>
	value !== undefined && /^\d{1,9}$/.test(value) ? Number(value) : undefined;

/** The range `start` opens, or undefined when what it covers cannot be read. */
function extentOf(
	start: XmlElement,
	id: string,
	table: XmlElement | undefined,
): PermissionExtent | undefined {
	const group = getW(start, 'edGrp');
	const user = getW(start, 'ed');
	const extent: PermissionExtent = {
		start,
		id,
		...(group !== undefined && { group }),
		...(user !== undefined && { user }),
	};
	const [from, to] = [getW(start, 'colFirst'), getW(start, 'colLast')];
	if (from === undefined && to === undefined) return extent;
	const [colFirst, colLast] = [wholeNumber(from), wholeNumber(to)];
	if (!table || colFirst === undefined || colLast === undefined || colFirst > colLast)
		return undefined;
	return { ...extent, columns: { table, first: colFirst, last: colLast } };
}

const sameTerms = (a: PermissionExtent, b: PermissionExtent) =>
	a.group === b.group &&
	a.user === b.user &&
	a.columns?.table === b.columns?.table &&
	a.columns?.first === b.columns?.first &&
	a.columns?.last === b.columns?.last;

/**
 * Whether `extent` reaches the text in `cell`. Columns limit it to the cells of its table that lie
 * in them, counted both as cells of the row and as columns of the grid.
 */
export function extentCovers(extent: PermissionExtent, cell: CellPlace | undefined): boolean {
	const { columns } = extent;
	if (!columns) return true;
	let place = cell;
	while (place && place.table !== columns.table) place = place.outer;
	return (
		!!place &&
		Math.min(place.index, place.grid) >= columns.first &&
		Math.max(place.index, place.gridEnd) <= columns.last
	);
}

/**
 * Reads the editable ranges of a story: the body, a header, a footer or a note. `readTable` gives
 * the tree each table is read from.
 */
export function readPermissionStory(story: XmlElement, readTable = tableAsRead): PermissionStory {
	const items: PermissionItem[] = [];
	const extents: PermissionStory['extents'] = new Map();
	const displaced: PermissionStory['displaced'] = new Set();
	/** The ranges open so far by id, or undefined for one that cannot be read. */
	const open = new Map<string, PermissionExtent | undefined>();
	const pair = (marker: XmlElement, table: XmlElement | undefined, readable: boolean) => {
		const id = permissionId(marker);
		if (id === undefined) return;
		if (named(marker, 'permStart')) {
			let extent = readable ? extentOf(marker, id, table) : undefined;
			// Two starts with one end: the text after the second one is in the range either way.
			const other = open.get(id);
			if (open.has(id) && !(extent && other && sameTerms(extent, other))) extent = undefined;
			open.set(id, extent);
			return;
		}
		const extent = open.get(id);
		if (extent && readable) extents.set(extent.start, extent).set(marker, extent);
		open.delete(id);
	};
	interface Row {
		index: number;
		grid: number;
	}
	const visit = (
		parent: XmlElement,
		at: {
			paragraph?: Extract<PermissionItem, { paragraph: XmlElement }>;
			table?: XmlElement;
			/** Reading joined cells of this table, so a marker between them has lost its place. */
			joined?: boolean;
			row?: Row | undefined;
			cell?: CellPlace | undefined;
			unmodeled?: true;
		},
	): void => {
		const nodes = Array.from(parent.childNodes).filter(isElement);
		const placed = displacementReader(nodes, parent);
		for (const [index, node] of nodes.entries()) {
			if (isMarker(node)) {
				if (at.paragraph) at.paragraph.markers.push(node);
				else items.push({ marker: node });
				const lost = Boolean(at.joined && at.row);
				const id = permissionId(node);
				if (lost && id !== undefined) displaced.add(id);
				pair(node, at.table, !lost && placed(node, index));
			} else if (APART.test(node.localName)) {
				// A marker in there does not say where the range ends in this story.
				for (const name of ['permStart', 'permEnd'])
					for (const marker of Array.from(node.getElementsByTagNameNS('*', name))) {
						const id = permissionId(marker);
						if (id !== undefined && open.has(id)) open.set(id, undefined);
					}
			} else if (named(node, 'p') && !at.paragraph) {
				const paragraph = {
					paragraph: node,
					markers: [],
					cell: at.cell,
					...(at.unmodeled && { unmodeled: at.unmodeled }),
				};
				items.push(paragraph);
				visit(node, { ...at, row: undefined, paragraph });
			} else if (named(node, 'tbl')) {
				const read = readTable(node);
				visit(read, {
					...at,
					row: undefined,
					table: read,
					joined: at.joined || read !== node,
				});
			} else if (named(node, 'tr')) {
				const grid = wholeNumber(getW(first(first(node, 'trPr'), 'gridBefore'), 'val')) ?? 0;
				visit(node, { ...at, row: { index: 0, grid } });
			} else if (named(node, 'tc') && at.row && at.table) {
				const span = wholeNumber(getW(first(first(node, 'tcPr'), 'gridSpan'), 'val')) || 1;
				const { index, grid } = at.row;
				at.row.index++;
				at.row.grid += span;
				visit(node, {
					...at,
					row: undefined,
					cell: { table: at.table, index, grid, gridEnd: grid + span - 1, outer: at.cell },
				});
			} else {
				// Controls are looked through everywhere, and custom XML around rows and cells.
				const seen =
					at.paragraph ||
					named(node, 'body') ||
					isSdt(node) ||
					named(node, 'sdtContent') ||
					(named(node, 'customXml') && at.table && (at.row || at.cell?.table !== at.table));
				visit(node, seen ? at : { ...at, unmodeled: true });
			}
		}
	};
	visit(story, {});
	return { items, extents, displaced };
}
