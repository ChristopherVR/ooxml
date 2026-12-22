import type { PptxElement } from '../../../index';
import { isTemplateElementId } from '../../../core/utils/group-ops';

/** The elements a slide owns, without the layout's and master's the loader lists with them. */
export const ownElements = (elements: readonly PptxElement[]): PptxElement[] =>
	elements.filter((element) => !isTemplateElementId(element.id));

function* deep(elements: readonly PptxElement[]): Generator<PptxElement> {
	for (const element of elements) {
		yield element;
		if (element.type === 'group') yield* deep(element.children);
	}
}

/** The ids of elements and of what their groups hold. */
export const shapeIdsIn = (elements: readonly PptxElement[]): string[] =>
	[...deep(elements)].flatMap(({ shapeId }) => (shapeId === undefined ? [] : [shapeId]));

/** The next free `p:cNvPr/@id` of a slide, layout or master. 1 is its shape tree's own. */
export function nextShapeId(elements: readonly PptxElement[]): number {
	let highest = 1;
	for (const { shapeId } of deep(elements)) {
		const id = Number(shapeId);
		if (Number.isSafeInteger(id) && id > highest) highest = id;
	}
	return highest + 1;
}

/**
 * Gives every element an id of its own, since ids are how a script names shapes: a missing one, or
 * one another shape already has, becomes a free one from `first` on. True when something changed.
 */
export function repairShapeIds(elements: readonly PptxElement[], first: number): boolean {
	const used = new Set(shapeIdsIn(elements));
	const seen = new Set<string>();
	let next = first;
	let changed = false;
	for (const element of deep(elements)) {
		if (element.shapeId === undefined || seen.has(element.shapeId)) {
			while (used.has(String(next))) next++;
			element.shapeId = String(next++);
			changed = true;
		}
		seen.add(element.shapeId);
	}
	return changed;
}
