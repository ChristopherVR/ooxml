// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type {
	Block,
	DocumentModel,
	Paragraph,
	ParagraphStyleCatalog,
	SectionProperties,
	Table,
} from './model';
import { cloneSourceElement, copySourceBlock, type BlockCopies } from './block-copies';
import { flatBlocks } from './parse-content-control';
import { placeControlledById } from './write-block-placement';
import { replaceSlots } from './write-slots';
import { children, first, makeW, type XmlDocument, type XmlElement, WORD_NS } from './xml';
import { commentContinuations } from './comment-spans';
import { outsideCommentAnchors, type OutsideCommentAnchors } from './comment-anchors-write';
import { annotationIdAllocator, reserveAnnotationIds } from './annotation-ids';
import { newMoveRangeIds, type CommentSpans } from './write-ranges';
import { writeTable as writeTableContent } from './write-table';
import { createTable } from './write-new-table';
import { writeTablePropertyRevisions, writeTrackedTable } from './write-property-revisions';
import { twipsToPixels } from './units';
import { deepEqual } from './deep-equal';
import { parseSectionPaper } from './sections';
import { orderSectionProperties } from './element-order';
import { applySectionEdits } from './write-sections';
import { setAttribute, writeParagraphImpl } from './write-paragraph';
import type { DocPrIdAllocator } from './docpr-ids';
import {
	RelationshipAllocator,
	type NewRelationship,
	type RelationshipTarget,
} from './relationship-allocator';
import { bookmarkIds, type BookmarkIds, type SourceBookmarks } from './write-bookmark-anchors';

const twips = (pixels: number): string => String(Math.round(pixels * 15));
/** A new table with the property change recorded in the editor that it may carry. */
function newTable(doc: XmlDocument, table: Table, created: XmlElement): XmlElement {
	writeTablePropertyRevisions(doc, table, created, undefined, undefined);
	return created;
}

function baseMap(blocks: Block[]): Map<string, Block> {
	return new Map(blocks.map((block) => [block.id, block]));
}

/**
 * The whole story when only some of its blocks are written (`save-body-splice.ts`): ranges and
 * new annotation ids are worked out over every block, as a write of the whole part would.
 */
export interface WriteScope {
	blocks: Block[];
	original: Block[];
	/** The largest annotation `w:id` in the part outside the XML being written. */
	documentMaxId: number;
	/** The comment range edges between the part's blocks, written or not. */
	outside?: OutsideCommentAnchors;
	/** Where blocks beyond the written source blocks go (instead of before the final `w:sectPr`). */
	anchor?: XmlElement;
	/** The bookmark ids of the whole part, read from its source. */
	bookmarks?: SourceBookmarks;
	/** The ids shared by the stories of one part, which is then read once instead of for each. */
	bookmarkIds?: BookmarkIds;
}

/** The bookmark ids of each part that is being written. */
const writing = new WeakMap<XmlDocument, BookmarkIds>();

/**
 * Applies `blocks` to the paragraphs and tables directly inside `container` (the document body, or
 * a header, footer or note root), rewriting only blocks that changed relative to `original`.
 * Without an allocator, new pictures and external links are rejected (their relationships would
 * belong to a different package part).
 */
export function applyBlocks(
	doc: XmlDocument,
	container: XmlElement,
	blocks: Block[],
	original: Block[],
	allocator: RelationshipAllocator | undefined,
	contentWidthTwips: number,
	anchor: XmlElement | null = null,
	copies?: BlockCopies,
	styles?: ParagraphStyleCatalog,
	scope?: WriteScope,
): void {
	const nextId = annotationIdAllocator(doc, scope?.blocks ?? blocks, scope?.documentMaxId);
	if (allocator && copies) allocator.blockCopies = copies;
	// The paragraph around a text box is in pieces while the box is written: the part does not say
	// all its bookmarks and ids then.
	const around = writing.get(doc);
	const partBookmarks = scope?.bookmarkIds ?? around ?? bookmarkIds(doc, nextId, scope?.bookmarks);
	let reserved = around !== undefined;
	const spans: CommentSpans = {
		next: commentContinuations(scope?.blocks ?? blocks),
		original: commentContinuations(scope?.original ?? original),
		rangeIds: newMoveRangeIds(scope?.blocks ?? blocks, nextId),
		nextId,
		reserveIds: () => {
			if (!reserved) reserveAnnotationIds(doc);
			reserved = true;
		},
		outside: scope?.outside ?? outsideCommentAnchors(container),
		bookmarks: partBookmarks,
	};
	const boundWriteParagraph = (
		writeDoc: XmlDocument,
		paragraph: Paragraph,
		node: XmlElement,
		base?: Paragraph,
	) => writeParagraphImpl(writeDoc, paragraph, node, base, allocator, spans, styles);
	const flat = flatBlocks(container);
	const oldNodes = flat.map((entry) => entry.element);
	const oldById = new Map<string, XmlElement>();
	original.forEach((block, index) => {
		if (oldNodes[index]) oldById.set(block.id, oldNodes[index]);
	});
	const bases = baseMap(original);
	const copied = new Map<string, ReturnType<typeof copySourceBlock>>();
	const bookmarks = new Map<string, string>();
	const bookmarkId = (key: string) => {
		const known = bookmarks.get(key);
		if (known) return known;
		const value = nextId();
		bookmarks.set(key, value);
		return value;
	};
	for (const [id, copy] of copies ?? []) {
		const source = oldById.get(copy.sourceId);
		const base = bases.get(copy.sourceId);
		if (!source || !base) continue;
		copied.set(id, copySourceBlock(source, base, copy, allocator, bookmarkId));
	}
	const rowCopies = copies && {
		copies,
		clone: (source: XmlElement, copyId: string) =>
			cloneSourceElement(
				source,
				copies.get(copyId)?.rekey ?? ((id) => `${id}-${copyId}`),
				allocator,
				bookmarkId,
			),
	};
	const output: XmlElement[] = [];
	writing.set(doc, partBookmarks);
	try {
		for (const block of blocks) {
			const copy = copied.get(block.id);
			const old = oldById.get(block.id) ?? copy?.node;
			const base = bases.get(block.id) ?? copy?.base;
			if (block.type === 'paragraph')
				output.push(
					boundWriteParagraph(
						doc,
						block,
						old ?? makeW(doc, 'p'),
						old && base?.type === 'paragraph' ? base : undefined,
					),
				);
			else
				output.push(
					old
						? writeTrackedTable(
								doc,
								block,
								old,
								base?.type === 'table' ? base : undefined,
								(table) =>
									writeTableContent(
										doc,
										table,
										old,
										base?.type === 'table' ? base : undefined,
										boundWriteParagraph,
										false,
										rowCopies,
									),
							)
						: newTable(doc, block, createTable(doc, block, contentWidthTwips, boundWriteParagraph)),
				);
		}
	} finally {
		if (around) writing.set(doc, around);
		else writing.delete(doc);
	}
	const nested = flat.some((entry) => entry.sdt) || blocks.some((block) => block.contentControl);
	if (nested) placeControlledById(doc, container, flat, blocks, output, anchor);
	else replaceSlots(container, oldNodes, output, anchor);
}

export interface ApplyModelResult {
	/** New hyperlink/image relationships save.ts must add to word/_rels/document.xml.rels. */
	newRelationships: readonly NewRelationship[];
}

/** Whether the model keeps the page and the section a body without `w:sectPr` was read with. */
function unsectioned(model: DocumentModel, baseSections: readonly SectionProperties[]): boolean {
	const paper = parseSectionPaper(undefined);
	const page = model.page;
	return (
		baseSections.length <= 1 &&
		deepEqual(model.sections ?? baseSections, baseSections) &&
		page.width === twipsToPixels(paper.pageWidthTwips) &&
		page.height === twipsToPixels(paper.pageHeightTwips) &&
		page.marginTop === twipsToPixels(paper.marginTopTwips) &&
		page.marginRight === twipsToPixels(paper.marginRightTwips) &&
		page.marginBottom === twipsToPixels(paper.marginBottomTwips) &&
		page.marginLeft === twipsToPixels(paper.marginLeftTwips)
	);
}

/** The document's first `w:body`: the root's first element child in every real part. */
function firstBody(doc: XmlDocument): XmlElement | undefined {
	let node = doc.documentElement?.firstChild;
	while (node && node.nodeType !== 1) node = node.nextSibling;
	const first = node as XmlElement | null | undefined;
	if (first?.localName === 'body' && first.namespaceURI === WORD_NS) return first;
	return Array.from(doc.getElementsByTagNameNS(WORD_NS, 'body'))[0];
}

export function applyModel(
	doc: XmlDocument,
	model: DocumentModel,
	original: Block[],
	/** Relationship ids declared by the part's XML or its relationship part. */
	reservedRelationshipIds: Iterable<string> = [],
	/** The loaded document's sections, so unchanged sections stay byte-identical. */
	baseSections: SectionProperties[] = [],
	/** Package-wide `wp:docPr` id allocator shared with header, footer and note parts. */
	docPrIds?: DocPrIdAllocator,
	/** Relationship ids of header/footer parts created for this save, by part name. */
	headerFooterReferences: ReadonlyMap<string, string> = new Map(),
	copies?: BlockCopies,
	scope?: WriteScope,
	/** The relationships the part's .rels declares, so stories can compare them by target. */
	declaredRelationships?: ReadonlyMap<string, RelationshipTarget>,
): ApplyModelResult {
	const body = firstBody(doc);
	if (!body) throw new Error('DOCX document.xml has no w:body');
	const allocator = new RelationshipAllocator(reservedRelationshipIds, docPrIds);
	if (declaredRelationships) allocator.declare(declaredRelationships);
	allocator.docPrIds.reserveFromDocument(doc);
	const contentWidthTwips = Math.round(
		(model.page.width - model.page.marginLeft - model.page.marginRight) * 15,
	);
	applyBlocks(
		doc,
		body,
		model.blocks,
		original,
		allocator,
		contentWidthTwips,
		scope?.anchor ?? children(body, 'sectPr').at(-1) ?? null,
		copies,
		model.paragraphStyles,
		scope,
	);
	let section = children(body, 'sectPr').at(-1);
	// A body without section properties (pandoc writes none, 4398) gets none while its page and
	// sections are the defaults it was read with: one written with them changed nothing but the file.
	if (!section && original.length && unsectioned(model, baseSections))
		return { newRelationships: allocator.newRelationships };
	if (!section) {
		section = makeW(doc, 'sectPr');
		body.appendChild(section);
	}
	let size = first(section, 'pgSz');
	if (!size) {
		size = makeW(doc, 'pgSz');
		section.appendChild(size);
	}
	setAttribute(size, 'w', twips(model.page.width));
	setAttribute(size, 'h', twips(model.page.height));
	let margins = first(section, 'pgMar');
	if (!margins) {
		margins = makeW(doc, 'pgMar');
		section.appendChild(margins);
	}
	for (const side of ['Top', 'Right', 'Bottom', 'Left'] as const)
		setAttribute(margins, side.toLowerCase(), twips(model.page[`margin${side}`]));
	// CT_PageMar requires header, footer and gutter; keep a source's values, else Word's defaults.
	for (const [name, fallback] of [
		['header', '720'],
		['footer', '720'],
		['gutter', '0'],
	] as const)
		if (!margins.getAttributeNS(WORD_NS, name)) setAttribute(margins, name, fallback);
	orderSectionProperties(section);
	if (model.sections)
		applySectionEdits(
			doc,
			body,
			model.blocks,
			model.sections,
			baseSections,
			headerFooterReferences,
		);
	return { newRelationships: allocator.newRelationships };
}
