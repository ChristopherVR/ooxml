// The bookmark markers of a rewritten paragraph whose anchors (text-anchors.ts) were moved with its
// text: each marker goes exactly to its anchor. A marker read in the paragraph keeps its element
// (and the hyperlink, field, control or tracked change it was read in); an edge the paragraph did
// not hold before (a new bookmark, or one an edit carried here from another paragraph) gets a new
// element with the bookmark's `w:id`; a marker whose edge is no longer here is dropped. A name in
// `bookmarks` without an anchor (added by code that does not place anchors) is written around the
// whole paragraph, as before anchors existed.
import type { InlineMarker } from './inline-markers';
import type { Paragraph } from './model';
import { matchEdgeMarkers, type PositionedMarker } from './range-markers';
import { paragraphTextLength, withWholeParagraphRanges, type TextAnchor } from './text-anchors';
import { getW, makeW, named, WORD_NS, type XmlDocument, type XmlElement } from './xml';

/** The bookmark `w:id`s of the part being written. */
export interface BookmarkIds {
	/** The id of the named bookmark: the one it was read with, else a new one, the same for both ends. */
	idFor(name: string): string;
	/** The name of the bookmark a `w:id` was read with. */
	nameOf(id: string): string | undefined;
}

/** The bookmark `w:id` of each name, and the name of each id, as the source part has them. */
export interface SourceBookmarks {
	ids: ReadonlyMap<string, string>;
	names: ReadonlyMap<string, string>;
}

/** Records a `w:bookmarkStart`'s id and name; the first of a name or an id wins. */
export function recordBookmark(
	read: { ids: Map<string, string>; names: Map<string, string> },
	id: string | null | undefined,
	name: string | null | undefined,
): void {
	if (id === undefined || id === null || !name) return;
	if (!read.ids.has(name)) read.ids.set(name, id);
	if (!read.names.has(id)) read.names.set(id, name);
}

/**
 * The bookmark ids of `doc`, read before any paragraph is rewritten (so a marker an edit removes is
 * still known); new names take ids from `nextId`. `part` gives them for the whole part when `doc`
 * holds only some of it (a spliced save), so an edge carried next to a start outside `doc` takes
 * its id.
 */
export function bookmarkIds(
	doc: XmlDocument,
	nextId: () => string,
	part?: SourceBookmarks,
): BookmarkIds {
	const read = { ids: new Map<string, string>(), names: new Map<string, string>() };
	if (part) {
		for (const [name, id] of part.ids) read.ids.set(name, id);
		for (const [id, name] of part.names) read.names.set(id, name);
	} else
		for (const start of Array.from(doc.getElementsByTagNameNS(WORD_NS, 'bookmarkStart')))
			recordBookmark(read, getW(start, 'id'), getW(start, 'name'));
	const added = new Map<string, string>();
	return {
		idFor(name) {
			const known = read.ids.get(name) ?? added.get(name);
			if (known !== undefined) return known;
			const id = nextId();
			added.set(name, id);
			return id;
		},
		nameOf: (id) => read.names.get(id),
	};
}

function newMarker(
	doc: XmlDocument,
	{ edge, name, colFirst, colLast }: Omit<TextAnchor, 'offset'>,
	id: string,
) {
	const element = makeW(doc, edge === 'start' ? 'bookmarkStart' : 'bookmarkEnd');
	element.setAttributeNS(WORD_NS, 'w:id', id);
	if (edge === 'start') {
		element.setAttributeNS(WORD_NS, 'w:name', name);
		if (colFirst !== undefined) element.setAttributeNS(WORD_NS, 'w:colFirst', String(colFirst));
		if (colLast !== undefined) element.setAttributeNS(WORD_NS, 'w:colLast', String(colLast));
	}
	return element;
}

/**
 * The bookmark markers of `paragraph` at its anchors (range-markers.ts). `read` are the bookmark
 * markers read in the paragraph's source; any of them not returned is dropped.
 */
export function anchoredBookmarkMarkers(
	doc: XmlDocument,
	paragraph: Paragraph,
	read: readonly InlineMarker[],
	ids: BookmarkIds,
): PositionedMarker[] {
	const identify = (element: XmlElement) => {
		const start = named(element, 'bookmarkStart');
		const id = getW(element, 'id');
		const name = start ? getW(element, 'name') : id === undefined ? undefined : ids.nameOf(id);
		return name ? { name, edge: start ? ('start' as const) : ('end' as const) } : undefined;
	};
	const length = paragraphTextLength(paragraph.runs);
	const anchors = withWholeParagraphRanges(
		(paragraph.bookmarkAnchors?.anchors ?? []).filter((anchor) => !anchor.block),
		paragraph.bookmarks ?? [],
		length,
	);
	const wanted = anchors.map((anchor) => ({
		...anchor,
		position: Math.min(Math.max(0, anchor.offset), length),
	}));
	return matchEdgeMarkers(read, identify, wanted).map(({ edge, source }) => ({
		element: source?.element ?? newMarker(doc, edge, ids.idFor(edge.name)),
		position: edge.position,
		// Only smart tag and custom XML edges are restored from where they were read.
		source: edge.position,
		opening: edge.edge === 'start',
		...(source?.container && { container: source.container }),
		...(source?.revision && { revision: source.revision }),
	}));
}

const BLOCKS = new Set(['p', 'tbl', 'tr', 'tc', 'sdt', 'customXml', 'sectPr']);
/** What a paragraph can be the last of, with the end after it (Word ends a column bookmark so). */
const TABLE_PARTS = new Set(['tbl', 'tr', 'tc']);

/**
 * Removes the end Word wrote between blocks, after `node`, for a bookmark the edit deleted: a
 * whole-paragraph bookmark's end follows the paragraph mark (`block` anchors), and would otherwise
 * be left without its start. The end of table columns follows the last row or the table.
 */
export function dropDeletedBlockEnds(
	node: XmlElement,
	paragraph: Paragraph,
	base: Paragraph | undefined,
	ids: BookmarkIds,
): void {
	const kept = new Set((paragraph.bookmarkAnchors?.anchors ?? []).map((anchor) => anchor.name));
	const gone = new Set(
		(base?.bookmarkAnchors?.anchors ?? [])
			.filter((anchor) => anchor.block && anchor.edge === 'end' && !kept.has(anchor.name))
			.map((anchor) => anchor.name),
	);
	if (!gone.size) return;
	let last: XmlElement | null = node;
	while (last) {
		for (let sibling = last.nextSibling; sibling;) {
			const next = sibling.nextSibling;
			if (sibling.nodeType === 1) {
				const element = sibling as XmlElement;
				if (element.namespaceURI === WORD_NS && BLOCKS.has(element.localName)) return;
				const id = named(element, 'bookmarkEnd') ? getW(element, 'id') : undefined;
				const name = id === undefined ? undefined : ids.nameOf(id);
				if (name && gone.has(name)) element.parentNode?.removeChild(element);
			}
			sibling = next;
		}
		const parent: XmlElement | null = last.parentNode as XmlElement | null;
		last = parent?.namespaceURI === WORD_NS && TABLE_PARTS.has(parent.localName) ? parent : null;
	}
}
