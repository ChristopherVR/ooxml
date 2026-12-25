/**
 * What an element names in the package it is in: relationship ids and part names.
 *
 * @module editor/live/part-names
 */
import { elementRelationshipIds } from '../../core/core/runtime/element-relationship-ids';
import type { PptxElement } from '../../index';

const NAMES_PART = /(?:path|target)$/iu;
/** Whether a field holds XML as it was read, which the parser owns. */
export const isRaw = (key: string): boolean => /^raw/iu.test(key) || /xml$/iu.test(key);

function addPartNames(value: unknown, isPart: (name: string) => boolean, names: Set<string>): void {
	if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value)) return;
	for (const [key, child] of Object.entries(value)) {
		if (typeof child === 'string') {
			if (NAMES_PART.test(key) && isPart(child)) names.add(child);
		} else if (typeof child === 'object' && key !== 'children' && !isRaw(key)) {
			addPartNames(child, isPart, names);
		}
	}
}

/** The names of one element without the members of a group. `isPart` knows the package. */
export function packageNames(
	element: PptxElement,
	isPart: (name: string) => boolean,
): ReadonlySet<string> {
	const names = new Set<string>();
	for (const id of elementRelationshipIds(element)) names.add(`${id}@`);
	addPartNames(element, isPart, names);
	return names;
}
