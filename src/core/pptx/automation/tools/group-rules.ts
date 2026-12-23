import type { PptxElement } from '../../index';
import { MAX_GROUP_DEPTH } from '../../core/core/runtime/group-shape-geometry';
import { canInteractWithElement } from '../../editor/render/element-locks';

/** The most shapes one call puts in a group. */
export const MAX_GROUP_MEMBERS = 1_000;

const levelsOf = (element: PptxElement): number =>
	element.type === 'group'
		? 1 + element.children.reduce((deepest, child) => Math.max(deepest, levelsOf(child)), 0)
		: 0;

/** Why these elements cannot become a group, if so. PowerPoint groups no placeholders or tables. */
export function groupingRefusal(elements: readonly PptxElement[]): string | undefined {
	if (elements.length < 2) return 'At least 2 elements are required to form a group';
	if (elements.length > MAX_GROUP_MEMBERS)
		return `At most ${MAX_GROUP_MEMBERS} elements are put in a group at once`;
	for (const element of elements) {
		if (element.placeholderType !== undefined) return 'A placeholder cannot be in a group';
		if (element.type === 'table') return 'A table cannot be in a group';
		if (!canInteractWithElement(element, 'group')) return 'An element is locked against grouping';
		// Loading a file leaves out what is nested deeper.
		if (levelsOf(element) >= MAX_GROUP_DEPTH) return `Groups may be nested ${MAX_GROUP_DEPTH} deep`;
	}
	return undefined;
}
