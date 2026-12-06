// The markers of named ranges (bookmarks, comment ranges, editing permissions) in a paragraph the
// writer rebuilds. Each goes to a character position of the new paragraph (`placeMarkers`). An
// edge whose source marker is still wanted keeps that element (and the hyperlink, field, control or
// tracked change it was read in), moved to where the edge is now; only an edge no source marker
// stands for is written anew, and a source marker whose edge is gone is dropped. Bookmarks
// (write-bookmark-anchors.ts) and comment anchors (comment-anchors-write.ts) share this.
import type { XmlElement } from './xml';

/** A marker at the character position of the rebuilt paragraph it goes to. */
export interface PositionedMarker {
	element: XmlElement;
	position: number;
	/** Its position before the edit: smart tag and custom XML edges are restored from it. */
	source: number;
	opening: boolean;
	/** The hyperlink, simple field or content control it was read in. */
	container?: XmlElement;
	/** The tracked change it was read in. */
	revision?: XmlElement;
}

/** One edge of a named range and the character position the model puts it at. */
export interface WantedEdge {
	name: string;
	edge: 'start' | 'end';
	position: number;
}

/**
 * Pairs each wanted edge with the source marker written for it: the first of `markers` that
 * `identify` gives the same name and edge. A name holds one start and one end, so a repeated edge
 * is left out. The result keeps the order of `wanted`; the caller moves each source marker to its
 * edge's position and writes an edge without one anew.
 */
export function matchEdgeMarkers<T extends { element: XmlElement }, E extends WantedEdge>(
	markers: readonly T[],
	identify: (element: XmlElement) => { name: string; edge: 'start' | 'end' } | undefined,
	wanted: Iterable<E>,
): { edge: E; source?: T }[] {
	const unused = new Map<string, T[]>();
	for (const marker of markers) {
		const found = identify(marker.element);
		if (!found) continue;
		const key = `${found.edge}:${found.name}`;
		unused.set(key, [...(unused.get(key) ?? []), marker]);
	}
	const seen = new Set<string>();
	const result: { edge: E; source?: T }[] = [];
	for (const edge of wanted) {
		const key = `${edge.edge}:${edge.name}`;
		if (seen.has(key)) continue;
		seen.add(key);
		const source = unused.get(key)?.shift();
		result.push(source ? { edge, source } : { edge });
	}
	return result;
}
