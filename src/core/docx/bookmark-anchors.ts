// Where each bookmark of the body, a header, footer, note or text box starts and ends, at character
// precision (text-anchors.ts).
// A paragraph's markers are read as it is parsed; ends name their bookmark only by `w:id`, so
// the names are joined once the whole story is read. Markers between blocks (Word writes the end
// of a bookmark that takes in a paragraph mark after that paragraph) become block anchors.
import { documentParagraphs } from './cell-blocks';
import { collectInlineSlots } from './inline-slots';
import { runPositions } from './inline-marker-positions';
import type { Block, DocumentModel, Paragraph } from './model';
import { paragraphAnchors, paragraphTextLength, type TextAnchor } from './text-anchors';
import { blockBookmarkTargets } from './block-bookmarks';
import { getW, named, type XmlElement } from './xml';

interface Edge {
	id: string;
	edge: 'start' | 'end';
	offset: number;
	name?: string;
	block?: true;
}

type ColumnRange = Required<Pick<TextAnchor, 'colFirst' | 'colLast'>>;

/** The table columns a `w:bookmarkStart` is limited to. */
function columnRange(start: XmlElement): ColumnRange | undefined {
	const [colFirst, colLast] = ['colFirst', 'colLast'].map((name) => {
		const value = getW(start, name) ?? '';
		return /^\d{1,9}$/.test(value) ? Number(value) : NaN;
	}) as [number, number];
	return colFirst <= colLast ? { colFirst, colLast } : undefined;
}

/** Bookmark markers of paragraphs just parsed, until `resolveBookmarkAnchors` names them. */
const pending = new WeakMap<Paragraph, Edge[]>();
/** Paragraphs whose markers could not be placed: they keep their markers as they were read. */
const unplaced = new WeakSet<Paragraph>();

const hasBookmarkMarkers = (node: XmlElement) =>
	node.getElementsByTagNameNS('*', 'bookmarkStart').length > 0 ||
	node.getElementsByTagNameNS('*', 'bookmarkEnd').length > 0;

/**
 * Reads the bookmark markers of a parsed paragraph at their character positions, and returns the
 * names of the bookmarks starting in it (also inside a hyperlink, field or content control), or
 * undefined when its markers cannot be placed among its runs.
 */
export function readParagraphBookmarkAnchors(
	node: XmlElement,
	paragraph: Paragraph,
): string[] | undefined {
	if (!hasBookmarkMarkers(node)) return undefined;
	const found = collectInlineSlots(node);
	const positions = runPositions(paragraph.runs);
	// The parser supplies a synthetic empty run for a paragraph with no inline content.
	if (
		!found ||
		(found.slots.length !== paragraph.runs.length &&
			(found.slots.length !== 0 || positions.at(-1) !== 0))
	) {
		unplaced.add(paragraph);
		return undefined;
	}
	const edges: Edge[] = [];
	for (const { element, boundary } of found.markers) {
		const start = named(element, 'bookmarkStart');
		if (!start && !named(element, 'bookmarkEnd')) continue;
		const id = getW(element, 'id');
		if (id === undefined) continue;
		const name = start ? getW(element, 'name') : undefined;
		if (start && !name) continue;
		edges.push({
			id,
			edge: start ? 'start' : 'end',
			offset: positions[boundary] ?? 0,
			...(name !== undefined && { name }),
		});
	}
	pending.set(paragraph, edges);
	return edges.flatMap((edge) => (edge.name ? [edge.name] : []));
}

/** Records a `w:bookmarkEnd` read between blocks, after `before` (the last block read). */
export function readBlockBookmarkEnd(element: XmlElement, before: Block | undefined): void {
	const id = getW(element, 'id');
	const paragraph = before && documentParagraphs([before]).at(-1);
	if (id === undefined || !paragraph || unplaced.has(paragraph)) return;
	const edges = pending.get(paragraph) ?? [];
	edges.push({ id, edge: 'end', offset: paragraphTextLength(paragraph.runs), block: true });
	pending.set(paragraph, edges);
}

/**
 * Names every pending bookmark edge of `blocks` and stores it on its paragraph
 * (`bookmarkAnchors`). `starts` are the story's `w:bookmarkStart` elements, which give the name
 * of each `w:id`; `between` are the bookmarks whose start sits between blocks.
 */
export function resolveBookmarkAnchors(
	blocks: readonly Block[],
	starts: readonly XmlElement[],
	between: DocumentModel['blockBookmarks'],
): void {
	const names = new Map<string, string>();
	const columns = new Map<string, ColumnRange | undefined>();
	for (const start of starts) {
		const id = getW(start, 'id');
		const name = getW(start, 'name');
		if (id !== undefined && name && !names.has(id)) names.set(id, name);
		if (name && !columns.has(name)) columns.set(name, columnRange(start));
	}
	const opened = new Map<string, string[]>();
	for (const [name, paragraphId] of between ?? [])
		opened.set(paragraphId, [...(opened.get(paragraphId) ?? []), name]);
	for (const paragraph of documentParagraphs(blocks)) {
		const edges = pending.get(paragraph);
		const blockStarts = opened.get(paragraph.id);
		if ((!edges && !blockStarts) || unplaced.has(paragraph)) continue;
		pending.delete(paragraph);
		const anchors: TextAnchor[] = (blockStarts ?? []).map((name) => ({
			name,
			edge: 'start',
			offset: 0,
			block: true,
			...columns.get(name),
		}));
		for (const edge of edges ?? []) {
			const name = edge.name ?? names.get(edge.id);
			if (!name) continue;
			anchors.push({
				name,
				edge: edge.edge,
				offset: edge.offset,
				...(edge.block && { block: true as const }),
				...(edge.edge === 'start' && columns.get(name)),
			});
		}
		if (anchors.length) paragraph.bookmarkAnchors = paragraphAnchors(paragraph.runs, anchors);
	}
}

/** {@link resolveBookmarkAnchors} for a story parsed from `container` alone: a header, a note, a text box. */
export function resolveStoryBookmarks(container: XmlElement, blocks: readonly Block[]): void {
	const starts = container.getElementsByTagNameNS('*', 'bookmarkStart');
	if (starts.length)
		resolveBookmarkAnchors(blocks, Array.from(starts), blockBookmarkTargets(blocks));
}
