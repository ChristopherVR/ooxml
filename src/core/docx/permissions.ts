// Editable ranges (`w:permStart` .. `w:permEnd`), the exceptions of a document protected for
// reading, comments or tracked changes only. The markers stay in the source and are carried
// through edits (inline-markers.ts); this reads which text they cover, clipped to each paragraph,
// so the editor can allow edits there. A range may run across paragraphs and table cells
// (permission-extents.ts).
import { collectInlineSlots } from './inline-slots';
import { runPositions } from './inline-marker-positions';
import type { Paragraph } from './model';
import type { PermissionRange } from './form-field-model';
import { extentCovers, readPermissionStory, type PermissionExtent } from './permission-extents';
import { named, type XmlElement } from './xml';

/** The paragraph read from a `w:p`, and the character position of each marker in it. */
interface PermissionSource {
	paragraph: Paragraph;
	/** Absent when the paragraph has markers whose place in its text cannot be told. */
	positions?: Map<XmlElement, number>;
}

const sources = new WeakMap<XmlElement, PermissionSource>();

const hasAny = (node: XmlElement, name: string) =>
	node.getElementsByTagNameNS('*', name).length > 0;

function markerPositions(
	node: XmlElement,
	paragraph: Paragraph,
): Map<XmlElement, number> | undefined {
	const positions = new Map<XmlElement, number>();
	if (!hasAny(node, 'permStart') && !hasAny(node, 'permEnd')) return positions;
	const found = collectInlineSlots(node);
	if (!found) return undefined;
	const boundaries = runPositions(paragraph.runs);
	// The parser supplies a synthetic empty run for a paragraph with no inline content.
	if (
		found.slots.length !== paragraph.runs.length &&
		(found.slots.length !== 0 || boundaries.at(-1) !== 0)
	)
		return undefined;
	for (const { element, boundary } of found.markers)
		if (named(element, 'permStart') || named(element, 'permEnd'))
			positions.set(element, boundaries[boundary] ?? 0);
	return positions;
}

/** Remembers a parsed paragraph and where its editing permission markers stand in its text. */
export function readParagraphPermissionMarkers(node: XmlElement, paragraph: Paragraph): void {
	const positions = markerPositions(node, paragraph);
	sources.set(node, { paragraph, ...(positions && { positions }) });
}

/**
 * Gives each paragraph parsed from `story` (table cells included) the `permissions` that cover it.
 * A range that goes on past its paragraph runs to the paragraph's end. A marker whose place in a
 * paragraph is unknown closes that paragraph.
 */
export function resolvePermissions(story: XmlElement): void {
	if (!hasAny(story, 'permStart')) return;
	const { items, extents } = readPermissionStory(story);
	const open = new Set<PermissionExtent>();
	/** The last part of each open range that goes on after its paragraph. */
	const last = new Map<PermissionExtent, PermissionRange>();
	const close = (extent: PermissionExtent) => {
		open.delete(extent);
		// The range ends before any more text it covers: its last part does not go on.
		delete last.get(extent)?.toNext;
	};
	for (const item of items) {
		if (!item.paragraph) {
			const extent = extents.get(item.marker);
			if (!extent) continue;
			if (item.marker === extent.start) open.add(extent);
			else close(extent);
			continue;
		}
		const source = sources.get(item.paragraph);
		const end = source ? (runPositions(source.paragraph.runs).at(-1) ?? 0) : 0;
		const ranges: PermissionRange[] = [];
		const begun = new Map<PermissionExtent, Partial<PermissionRange> & { from: number }>();
		if (source)
			for (const extent of open)
				if (extentCovers(extent, item.cell))
					begun.set(extent, {
						from: 0,
						...(last.has(extent)
							? { fromPrevious: true as const }
							: { startsOutside: true as const }),
					});
		const add = (extent: PermissionExtent, to: number, next?: true): void => {
			const { from, ...flags } = begun.get(extent)!;
			begun.delete(extent);
			if (from > to) return;
			const range: PermissionRange = {
				id: extent.id,
				...(extent.group !== undefined && { group: extent.group }),
				...(extent.user !== undefined && { user: extent.user }),
				from,
				to,
				...flags,
				...(next && { toNext: true as const }),
			};
			ranges.push(range);
			if (next) last.set(extent, range);
		};
		for (const marker of item.markers) {
			const extent = extents.get(marker);
			if (!extent) continue;
			const position = source?.positions?.get(marker);
			if (marker === extent.start) {
				open.add(extent);
				if (source && extentCovers(extent, item.cell)) begun.set(extent, { from: position ?? end });
			} else if (begun.has(extent)) {
				add(extent, position ?? 0);
				open.delete(extent);
			} else close(extent);
		}
		// Ranges still open at the end of the paragraph cover the rest of it.
		for (const extent of [...begun.keys()]) add(extent, end, true);
		if (source && ranges.length) source.paragraph.permissions = ranges;
	}
}

/** The ranges of two paragraphs that become one, `next`'s text after the text of `current`. */
export function joinPermissions(
	current: Paragraph,
	next: Paragraph,
): PermissionRange[] | undefined {
	const by = runPositions(current.runs).at(-1) ?? 0;
	const ranges = [
		...(current.permissions ?? []),
		...(next.permissions ?? []).map((range) => ({
			...range,
			from: range.from + by,
			to: range.to + by,
		})),
	];
	return ranges.length ? ranges : undefined;
}
