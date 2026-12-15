// How Print Layout's All Markup marks tracked changes in the DOM: the Draft view classes on text,
// pictures and floating drawings (with the change's `data-revision-id`, as in Draft view), and the
// change bar beside a floating drawing's anchor line.
import type { InlineRevisionStyle } from 'ooxml-core/docx';
import type { LayoutFloatBox, LayoutLine } from 'ooxml-core/docx/layout';
import { addRevisionClasses } from './revision-classes';

/**
 * Marks a text fragment inside a tracked change. Its colour is the author's unless a host sets
 * `--dve-revision-color` (the property Draft view colours changes with) on the page or on these
 * classes, so it can recolour changes without `!important` over an inline colour.
 */
export function markRevisedText(element: HTMLElement, style: InlineRevisionStyle): void {
	addRevisionClasses(element, style.revision);
	element.dataset.revisionId = style.id;
	element.style.color = `var(--dve-revision-color, ${style.color})`;
}

/**
 * Marks a picture, shape, chart or text box inside a tracked change: Draft view's classes and
 * an outline in the change's colour (`print.css`); a deleted one is also faded, so a deleted
 * drawing and the inserted one replacing it can be told apart where they overlap.
 */
export function markRevisedDrawing(element: HTMLElement, style: InlineRevisionStyle): void {
	element.classList.add('dve-print-revised-drawing');
	addRevisionClasses(element, style.revision);
	element.dataset.revisionId = style.id;
	element.style.setProperty('--dve-print-revision-author-color', style.color);
}

/** Where the anchors of a page's revised floating drawings sit, by paragraph. */
export type RevisedAnchors = ReadonlyMap<string, readonly number[]>;

export function revisedFloatAnchors(
	floats: readonly LayoutFloatBox[] | undefined,
): RevisedAnchors | undefined {
	let anchors: Map<string, number[]> | undefined;
	for (const float of floats ?? []) {
		if (!float.revision) continue;
		anchors ??= new Map();
		const offsets = anchors.get(float.blockId) ?? [];
		offsets.push(float.revision.anchorOffset);
		anchors.set(float.blockId, offsets);
	}
	return anchors;
}

/** Whether `line` of paragraph `blockId` holds the anchor of a revised floating drawing. */
export function holdsRevisedAnchor(
	line: LayoutLine,
	blockId: string,
	anchors: RevisedAnchors | undefined,
): boolean {
	const offsets = anchors?.get(blockId);
	if (!offsets) return false;
	return offsets.some(
		(offset) =>
			offset >= line.sourceStart &&
			(offset < line.sourceEnd || line.sourceStart === line.sourceEnd),
	);
}
