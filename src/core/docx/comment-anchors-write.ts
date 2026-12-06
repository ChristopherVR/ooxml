// Comment anchors in a paragraph the writer rebuilds. The model says which text each comment
// covers (`commentIds` on runs, comment points between them); that fixes where each range's start
// and end go. A source anchor (`w:commentRangeStart`, `w:commentRangeEnd`, the run holding
// `w:commentReference`) is carried through the edit like a bookmark (inline-marker-positions.ts)
// and kept as it was written, in its order beside other markers there, at the position the model
// gives its edge; an edge with no source anchor is written anew, and a source anchor whose edge
// is gone goes. A range edge written between blocks (Word ends a comment on a
// whole table after the table) is never written again inside a paragraph, and the reference run
// that goes with it stays where it was.
import { isCommentPoint } from './comment-points';
import type { TextRun } from './model';
import { runPositions } from './inline-marker-positions';
import { matchEdgeMarkers, type PositionedMarker } from './range-markers';
import { isCommentReferenceRun } from './parse-revisions';
import { commentRangeEndNodes, commentRangeStartNode } from './write-comments';
import { rangeEdges, type ParagraphRanges } from './write-ranges';
import { getW, named, WORD_NS, type XmlDocument, type XmlElement } from './xml';

/** Comment range edges written outside any paragraph of a part, by comment id. */
export interface OutsideCommentAnchors {
	starts: ReadonlySet<string>;
	ends: ReadonlySet<string>;
}

/** The comment range starts and ends in `container` that no paragraph holds. */
export function outsideCommentAnchors(container: XmlElement): OutsideCommentAnchors {
	const read = (local: string) => {
		const ids = new Set<string>();
		for (const element of Array.from(container.getElementsByTagNameNS(WORD_NS, local))) {
			let parent = element.parentNode as XmlElement | null;
			while (parent && parent !== container && !named(parent, 'p'))
				parent = parent.parentNode as XmlElement | null;
			const id = getW(element, 'id');
			if (id !== undefined && (!parent || parent === container)) ids.add(id);
		}
		return ids;
	};
	return { starts: read('commentRangeStart'), ends: read('commentRangeEnd') };
}

type Kind = 'start' | 'end' | 'reference';

/** The comment anchor a source marker is, if it is one. */
export function commentAnchorOf(element: XmlElement): { kind: Kind; id: string } | undefined {
	if (named(element, 'r') && isCommentReferenceRun(element)) {
		const reference = Array.from(element.getElementsByTagNameNS(WORD_NS, 'commentReference'))[0];
		const id = reference && getW(reference, 'id');
		return id === undefined ? undefined : { kind: 'reference', id };
	}
	const kind = named(element, 'commentRangeStart')
		? 'start'
		: named(element, 'commentRangeEnd')
			? 'end'
			: undefined;
	const id = kind && getW(element, 'id');
	return kind && id !== undefined ? { kind, id } : undefined;
}

/** The comment range edge a source marker is, by comment id (not a reference run). */
function commentEdgeOf(element: XmlElement) {
	const anchor = commentAnchorOf(element);
	return anchor && anchor.kind !== 'reference' ? { name: anchor.id, edge: anchor.kind } : undefined;
}

/**
 * Places the carried comment anchors that stay, adds the anchors of comment points the paragraph
 * writes anew, and returns the range continuations `buildInlineContent` writes the remaining
 * edges of covered text from. `runs` are the paragraph's runs without comment points, `all` with.
 */
export function planCommentAnchors<T extends PositionedMarker>(
	doc: XmlDocument,
	all: readonly TextRun[],
	runs: TextRun[],
	carried: readonly T[],
	ranges: ParagraphRanges,
	outside: OutsideCommentAnchors | undefined,
): { markers: (T | PositionedMarker)[]; ranges: ParagraphRanges } {
	const key = (id: string) => `comment:${id}`;
	const before = new Set(ranges.before);
	const after = new Set(ranges.after);
	for (const id of outside?.starts ?? []) before.add(key(id));
	for (const id of outside?.ends ?? []) after.add(key(id));
	// Where the model puts each comment edge this paragraph writes: covered text first.
	const wanted: Record<'start' | 'end', Map<string, { position: number; point: boolean }>> = {
		start: new Map(),
		end: new Map(),
	};
	const positions = runPositions(runs);
	const { opens, closes } = rangeEdges(runs, { ...ranges, before, after });
	for (const [index, edges] of opens)
		for (const edge of edges)
			if (edge.kind === 'comment')
				wanted.start.set(edge.id, { position: positions[index]!, point: false });
	for (const [index, edges] of closes)
		for (const edge of edges)
			if (edge.kind === 'comment')
				wanted.end.set(edge.id, { position: positions[index + 1]!, point: false });
	// A comment with no covered text here is placed by its points.
	const covered = new Set(runs.flatMap((run) => run.commentIds ?? []));
	const allPositions = runPositions(all);
	all.forEach((run, index) => {
		if (!isCommentPoint(run)) return;
		for (const id of run.commentIds ?? []) {
			if (covered.has(id)) continue;
			const position = allPositions[index]!;
			if (!before.has(key(id)) && !wanted.start.has(id))
				wanted.start.set(id, { position, point: true });
			if (!after.has(key(id))) wanted.end.set(id, { position, point: true });
		}
	});
	// Each edge reuses the source anchor written for it, moved to where the model puts the edge; an
	// edge without one is written anew: covered text's by `buildInlineContent`, a point's here.
	const placed = new Map<T, T>();
	const endAt = new Map<string, number>();
	const starts: PositionedMarker[] = [];
	const ends: PositionedMarker[] = [];
	const edges = (['start', 'end'] as const).flatMap((edge) =>
		[...wanted[edge]].map(([name, { position, point }]) => ({ name, edge, position, point })),
	);
	for (const { edge, source } of matchEdgeMarkers(carried, commentEdgeOf, edges)) {
		const { name: id, position } = edge;
		const at = { position, source: position };
		if (source) {
			placed.set(source, { ...source, position });
			(edge.edge === 'start' ? before : after).add(key(id));
			if (edge.edge === 'end') endAt.set(id, position);
		} else if (edge.point && edge.edge === 'start')
			starts.push({ element: commentRangeStartNode(doc, id), opening: true, ...at });
		else if (edge.point)
			for (const element of commentRangeEndNodes(doc, id))
				ends.push({ element, opening: false, ...at });
	}
	// A kept end keeps its reference after it; so does an end written between blocks.
	const referenced = new Set<string>();
	for (const marker of carried) {
		const anchor = commentAnchorOf(marker.element);
		if (anchor?.kind !== 'reference') continue;
		const { id } = anchor;
		if (referenced.has(id) || !(endAt.has(id) || outside?.ends.has(id))) continue;
		referenced.add(id);
		placed.set(marker, { ...marker, position: endAt.get(id) ?? marker.position });
	}
	const markers = carried.flatMap((marker): T[] => {
		if (!commentAnchorOf(marker.element)) return [marker];
		const moved = placed.get(marker);
		return moved ? [moved] : [];
	});
	return { markers: [...starts, ...markers, ...ends], ranges: { ...ranges, before, after } };
}
