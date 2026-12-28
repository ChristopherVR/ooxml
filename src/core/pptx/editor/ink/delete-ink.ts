import type { PptxElement } from '../../core/types';
import { refitGroup } from '../../core/utils/group-refit';
import { isTemplateElementId } from '../render/element';
import { canInteractWithElement } from '../render/element-locks';

/** Ink drawn here (`ink`), or read from an InkML part (`contentPart`). */
const isInk = (element: PptxElement): boolean =>
	element.type === 'ink' || (element.type === 'contentPart' && element.inkStrokes !== undefined);

/**
 * A locked drawing, or one in a locked group, stays, as it does when the user selects all. So does
 * what belongs to a layout or master: a slide of a shared session can carry it among its own.
 */
const isKept = (element: PptxElement): boolean =>
	!canInteractWithElement(element, 'select') || isTemplateElementId(element.id);

/** Whether {@link deleteSlideInk} would remove something. */
export function hasDeletableInk(elements: readonly PptxElement[]): boolean {
	return elements.some(
		(element) =>
			!isKept(element) &&
			(isInk(element) || (element.type === 'group' && hasDeletableInk(element.children))),
	);
}

/**
 * `elements` without their ink, also inside groups, whose frames are fitted to what stays
 * ({@link refitGroup}): a group left empty goes too, and one left with a single member gives way to
 * it. Undefined when there is nothing to delete. Effects of a deleted drawing are pruned by the save and the slide
 * show, as for any deleted object.
 */
export function deleteSlideInk(elements: readonly PptxElement[]): PptxElement[] | undefined {
	if (!hasDeletableInk(elements)) return undefined;
	return elements.flatMap((element): PptxElement[] => {
		if (isKept(element)) return [element];
		if (isInk(element)) return [];
		if (element.type !== 'group') return [element];
		const children = deleteSlideInk(element.children);
		if (!children) return [element];
		const fitted = refitGroup(element, children);
		return fitted ? [fitted] : [];
	});
}
