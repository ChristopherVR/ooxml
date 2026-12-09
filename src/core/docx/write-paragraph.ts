// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type { Paragraph, ParagraphStyleCatalog } from './model';
import { named, type XmlDocument, type XmlElement } from './xml';
import { opensRange, orderRangeEnds, placeMarkers } from './inline-markers';
import { moveMarkers, runPositions } from './inline-marker-positions';
import { restoreAnnotations } from './inline-annotations';
import { continuationKey } from './comment-spans';
import { commentAnchorOf, planCommentAnchors } from './comment-anchors-write';
import { withoutCommentPoints } from './comment-points';
import type { CommentSpans } from './write-ranges';
import { reconcileBookmarks } from './bookmarks';
import { anchorsCurrent } from './text-anchors';
import { anchoredBookmarkMarkers, dropDeletedBlockEnds } from './write-bookmark-anchors';
import { changedPermissionMarkers } from './permission-markers';
import { buildInlineContent } from './write-inline';
import { containerSources } from './inline-containers';
import { followContainers } from './inline-container-markers';
import { followFormFieldBookmarks } from './inline-form-field-bookmarks';
import { collectInlineSlots, replaceableInlineChildren } from './inline-slots';
import { writeAroundNestedControls } from './nested-inline-controls';
import { writeInsideNestedControl } from './nested-control-edits';
import type { RelationshipAllocator } from './relationship-allocator';
import { runsToWriteAnew } from './run-segmentation';
import { writeParagraphMark } from './write-paragraph-mark';
import { equivalentBlocks } from './equivalent-blocks';

export { setAttribute } from './write-paragraph-mark';

export function writeParagraphImpl(
	doc: XmlDocument,
	full: Paragraph,
	node: XmlElement,
	fullBase: Paragraph | undefined,
	allocator: RelationshipAllocator | undefined,
	spans?: CommentSpans,
	styles?: ParagraphStyleCatalog,
): XmlElement {
	const continuation = spans?.next.get(full.id);
	const sameRanges =
		continuationKey(continuation) === continuationKey(spans?.original.get(full.id));
	if (fullBase && sameRanges && equivalentBlocks(full, fullBase)) return node;
	// Comment points are no source runs: their anchors are carried like markers.
	const paragraph = withoutCommentPoints(full);
	const base = fullBase && withoutCommentPoints(fullBase);
	const layout = collectInlineSlots(node);
	if (!layout) {
		// Controls nested in a control are kept as read when the edit leaves them alone, and an
		// edit inside one of them rebuilds only its content.
		const write = (now: Paragraph, before: Paragraph, target = node) =>
			writeParagraphImpl(
				doc,
				now,
				target,
				before,
				allocator,
				target === node ? spans : undefined,
				styles,
			);
		const kept =
			fullBase &&
			(writeAroundNestedControls(doc, full, node, fullBase, write) ??
				writeInsideNestedControl(doc, full, node, fullBase, write));
		if (kept) return kept;
		throw new Error(
			`Cannot edit paragraph ${paragraph.id}: it contains inline OOXML that this editor cannot safely relocate. The original DOCX package remains unchanged.`,
		);
	}
	const { pPr } = writeParagraphMark(doc, paragraph, node, base, styles);
	const { slots, markers } = layout;
	const anew = runsToWriteAnew(paragraph, base, slots);
	// Bookmarks, permissions and proofing marks keep their character positions (inline-markers.ts).
	// Bookmarks whose anchors moved with the text go exactly there (write-bookmark-anchors.ts).
	// Otherwise bookmark names removed from the model lose their markers; names added bracket the
	// paragraph.
	const isBookmark = (element: XmlElement) =>
		named(element, 'bookmarkStart') || named(element, 'bookmarkEnd');
	const ids = spans?.bookmarks;
	const exact = ids && anchorsCurrent(paragraph.runs, paragraph.bookmarkAnchors) ? ids : undefined;
	if (exact) dropDeletedBlockEnds(node, paragraph, base, exact);
	const sourceBookmarks = markers.map((marker) => marker.element).filter(isBookmark);
	const { starts, ends } = exact
		? { starts: [], ends: [] }
		: reconcileBookmarks(
				doc,
				sourceBookmarks.filter((element) => named(element, 'bookmarkStart')),
				sourceBookmarks.filter((element) => named(element, 'bookmarkEnd')),
				paragraph.bookmarks ?? [],
				base?.bookmarks ?? [],
				() => spans?.nextId() ?? '0',
			);
	const source = new Set(sourceBookmarks);
	const kept = new Set([...starts, ...ends]);
	const sourcePositions = runPositions(base?.runs ?? []);
	const permissions = changedPermissionMarkers(
		doc,
		paragraph,
		base,
		markers.map((marker) => marker.element),
		runPositions(paragraph.runs).at(-1)!,
	);
	const read = markers
		.filter((marker) => !isBookmark(marker.element) || (!exact && kept.has(marker.element)))
		.filter((marker) => !permissions?.drop.has(marker.element))
		.map((marker) => {
			const position = sourcePositions[marker.boundary] ?? 0;
			const annotation = marker.annotation;
			// Text typed at a comment's start or end stays outside it, as in Word.
			const comment = commentAnchorOf(marker.element);
			return {
				element: marker.element,
				position,
				source: position,
				opening: annotation
					? annotation.edge === 'start'
					: opensRange(marker.element) || comment?.kind === 'start',
				...(marker.container && { container: marker.container }),
				...(marker.revision && { revision: marker.revision }),
				...(annotation && { annotation, exact: true }),
				...(comment && { exact: true }),
			};
		});
	const end = runPositions(paragraph.runs).at(-1)!;
	const sources = containerSources(paragraph.runs, base?.runs, slots);
	const ordered = orderRangeEnds([
		...(base
			? followFormFieldBookmarks(
					followContainers(
						moveMarkers(base.runs, paragraph.runs, read),
						sources,
						base.runs,
						paragraph.runs,
					),
					base.runs,
					paragraph.runs,
				)
			: read.map((marker) => ({ ...marker, position: marker.opening ? 0 : end }))),
		...(permissions?.added ?? []),
		...(exact
			? anchoredBookmarkMarkers(
					doc,
					paragraph,
					markers.filter((marker) => isBookmark(marker.element)),
					exact,
				)
			: []),
	]);
	const { markers: carried, ranges } = planCommentAnchors(
		doc,
		full.runs,
		paragraph.runs,
		ordered,
		{
			...(continuation ?? { before: new Set<string>(), after: new Set<string>() }),
			rangeIds: spans?.rangeIds ?? new Map(),
		},
		spans?.outside,
	);
	for (const marker of markers) marker.element.parentNode?.removeChild(marker.element);
	for (const oldNode of replaceableInlineChildren(node)) node.removeChild(oldNode);
	const { nodes, placed, containers } = buildInlineContent(
		doc,
		paragraph.runs,
		base?.runs,
		slots,
		allocator,
		ranges,
		sources,
		anew,
		styles,
	);
	let anchor: XmlElement = pPr;
	for (const bookmark of starts.filter((element) => !source.has(element))) {
		node.insertBefore(bookmark, anchor.nextSibling);
		anchor = bookmark;
	}
	for (const run of nodes) {
		node.insertBefore(run, anchor.nextSibling);
		anchor = run;
	}
	placeMarkers(node, carried, paragraph.runs, placed, containers);
	// Smart tags and inline custom XML go back around text the edit left as it was.
	restoreAnnotations(carried, base?.runs ?? [], paragraph.runs);
	for (const bookmark of ends.filter((element) => !source.has(element))) node.appendChild(bookmark);
	if (!pPr.childNodes.length) node.removeChild(pPr);
	return node;
}
