/**
 * The index of the source `document.xml` that a spliced save works from (see `save-body-splice.ts`):
 * where the body and each of its children start and end, and the ids every save reserves, read
 * once per loaded package by the lightweight parser, whose tree is not kept.
 */
import type { OutsideCommentAnchors } from './comment-anchors-write';
import { recordBookmark, type SourceBookmarks } from './write-bookmark-anchors';
import type { PackageContext } from './parse';
import { REL_NS, WORD_NS } from './xml';
import { NS } from '../xml/namespaces';
import { parseLiteDocument } from '../xml/lite-doc';
import type { LiteElement } from '../xml/lite-node';

const VML_NS = 'urn:schemas-microsoft-com:vml';

export interface Child {
	start: number;
	end: number;
	/** The largest annotation `w:id` in this child's subtree (-1 when none). */
	maxId: number;
}

/** What a save needs to know about the source `document.xml`, without keeping its tree. */
export interface BodyIndex {
	innerStart: number;
	innerEnd: number;
	/** The body's element children, in order. */
	children: Child[];
	/** The child index of each body block (`w:p` or `w:tbl`, or the control around it), in model order. */
	blocks: number[];
	/** Where each body block's own `w:p` or `w:tbl` starts and ends (inside its controls). */
	spans: { start: number; end: number }[];
	/** The child index of the body's final `w:sectPr`. */
	section: number;
	/** Block indexes whose paragraph holds a section break. */
	sectionBreaks: number[];
	/** The largest annotation id outside the body's children (the root, the body, its siblings). */
	outsideMaxId: number;
	/** Every relationship id the part uses (`scanUsedRelationshipIds`). */
	relationshipIds: ReadonlySet<string>;
	/** Every drawing id the part uses (`DocPrIdAllocator.reserveFromDocument`). */
	drawingIds: readonly number[];
	/** The comment range edges of the body that no paragraph holds (`outsideCommentAnchors`). */
	outsideComments: OutsideCommentAnchors;
	/** The bookmark ids of the part, as `bookmarkIds` reads them from the whole source. */
	bookmarks: SourceBookmarks;
}

const indexes = new WeakMap<PackageContext, BodyIndex | null>();

function* elementsOf(element: LiteElement): Generator<LiteElement> {
	for (const child of element.childNodes) if (typeof child !== 'string') yield child;
}

const isWord = (element: LiteElement | undefined, local: string) =>
	element?.localName === local && element.namespaceURI === WORD_NS;

const wordChild = (element: LiteElement | undefined, local: string) => {
	if (element) for (const child of elementsOf(element)) if (isWord(child, local)) return child;
	return undefined;
};

/** The annotation id `annotationIdAllocator` reads from an element, or -1. */
function annotationId(element: LiteElement): number {
	if (element.namespaceURI !== WORD_NS) return -1;
	const id = element.getAttributeNS(WORD_NS, 'id');
	const value = Number(id);
	return id && Number.isSafeInteger(value) ? value : -1;
}

/**
 * Walks a subtree for the ids every save reserves, and its bookmark starts; returns its largest
 * annotation id.
 */
function scan(
	root: LiteElement,
	relationshipIds: Set<string>,
	drawingIds: number[],
	bookmarks: LiteElement[],
): number {
	let max = -1;
	const stack = [root];
	while (stack.length) {
		const element = stack.pop()!;
		max = Math.max(max, annotationId(element));
		if (isWord(element, 'bookmarkStart')) bookmarks.push(element);
		for (const attribute of element.attributes)
			if (attribute.namespaceURI === REL_NS) relationshipIds.add(attribute.value);
		if (element.localName === 'docPr' && element.namespaceURI === NS.wp)
			drawingIds.push(Number(element.getAttribute('id')));
		else if (element.localName === 'shape' && element.namespaceURI === VML_NS) {
			const shape = /^_x0000_i(\d+)$/.exec(element.getAttribute('id') ?? '');
			if (shape) drawingIds.push(Number(shape[1]) - 1024);
		}
		for (const child of elementsOf(element)) stack.push(child);
	}
	return max;
}

/** The bookmark ids of `starts`, in document order (the first of a name or an id wins). */
function bookmarksOf(starts: LiteElement[]): SourceBookmarks {
	const read = { ids: new Map<string, string>(), names: new Map<string, string>() };
	starts.sort((a, b) => a.sourceStart! - b.sourceStart!);
	for (const start of starts)
		recordBookmark(
			read,
			start.getAttributeNS(WORD_NS, 'id'),
			start.getAttributeNS(WORD_NS, 'name'),
		);
	return read;
}

function buildIndex(sourceXml: string): BodyIndex | null {
	let document;
	try {
		document = parseLiteDocument(sourceXml, { label: 'DOCX', recordSpans: true });
	} catch {
		return null;
	}
	const root = document.documentElement;
	// The body follows the page colour (`w:background`) when the document has one.
	let body: LiteElement | undefined;
	for (const child of elementsOf(root))
		if (isWord(child, 'body')) {
			body = child;
			break;
		} else if (!isWord(child, 'background')) return null;
	if (!body || body.innerStart === undefined) return null;
	// Offsets are into the parser's text, which drops a byte order mark and turns line ends into
	// line feeds (Word ends its XML declaration with CR LF): only splice when the source is that
	// text from the body on, shifted by what the parser dropped before it.
	const shift = sourceXml.length - document.source.length;
	if (shift < 0 || !sourceXml.endsWith(document.source.slice(body.innerStart))) return null;
	const relationshipIds = new Set<string>();
	const drawingIds: number[] = [];
	const starts: LiteElement[] = [];
	const children: Child[] = [];
	const blocks: number[] = [];
	const spans: { start: number; end: number }[] = [];
	const sectionBreaks: number[] = [];
	let section = -1;
	// The blocks of a block content control, in the order `flatBlocks` reads them (through nested
	// controls; a control without content holds none). They all go to the writer as the control's
	// own stretch (`changedBlocks`); an edit beside one leaves it as it was.
	const controlBlocks = (sdt: LiteElement, index: number): void => {
		const content = wordChild(sdt, 'sdtContent');
		if (content)
			for (const element of elementsOf(content)) {
				if (isWord(element, 'sdt')) controlBlocks(element, index);
				else if (isWord(element, 'p') || isWord(element, 'tbl')) {
					if (wordChild(wordChild(element, 'pPr'), 'sectPr')) sectionBreaks.push(blocks.length);
					blocks.push(index);
					spans.push({ start: element.sourceStart! + shift, end: element.sourceEnd! + shift });
				}
			}
	};
	for (const child of elementsOf(body)) {
		const index = children.length;
		if (isWord(child, 'sdt')) controlBlocks(child, index);
		if (isWord(child, 'p') || isWord(child, 'tbl')) {
			if (wordChild(wordChild(child, 'pPr'), 'sectPr')) sectionBreaks.push(blocks.length);
			blocks.push(index);
			spans.push({ start: child.sourceStart! + shift, end: child.sourceEnd! + shift });
		}
		if (isWord(child, 'sectPr')) section = index;
		children.push({
			start: child.sourceStart! + shift,
			end: child.sourceEnd! + shift,
			maxId: scan(child, relationshipIds, drawingIds, starts),
		});
	}
	// A comment range edge between blocks tells every paragraph's writer where that range is: the
	// writer is told the body's, as a full save reads them from the whole body.
	const commentStarts = new Set<string>();
	const ends = new Set<string>();
	const outside = (element: LiteElement): void => {
		for (const child of elementsOf(element)) {
			if (isWord(child, 'p')) continue;
			const id = child.getAttributeNS(WORD_NS, 'id');
			if (isWord(child, 'commentRangeStart') && id !== null) commentStarts.add(id);
			else if (isWord(child, 'commentRangeEnd') && id !== null) ends.add(id);
			else outside(child);
		}
	};
	outside(body);
	// The final section's properties close the body, after every block.
	if (section < 0 || (blocks.length && blocks.at(-1)! > section)) return null;
	let outsideMaxId = Math.max(annotationId(root), annotationId(body));
	for (const attribute of [...root.attributes, ...body.attributes])
		if (attribute.namespaceURI === REL_NS) relationshipIds.add(attribute.value);
	for (const sibling of elementsOf(root))
		if (sibling !== body)
			outsideMaxId = Math.max(outsideMaxId, scan(sibling, relationshipIds, drawingIds, starts));
	return {
		innerStart: body.innerStart + shift,
		innerEnd: body.innerEnd! + shift,
		children,
		blocks,
		spans,
		section,
		sectionBreaks,
		outsideMaxId,
		relationshipIds,
		drawingIds,
		outsideComments: { starts: commentStarts, ends },
		bookmarks: bookmarksOf(starts),
	};
}

/** The source's body index, built by the first save that can use it. */
export function bodyIndex(binding: PackageContext): BodyIndex | null {
	let index = indexes.get(binding);
	if (index === undefined) {
		index = binding.strict ? null : buildIndex(binding.sourceXml);
		indexes.set(binding, index);
	}
	return index;
}
