/**
 * Duplicate (Ctrl+D, Home > Arrange, the right-click menu): copies of every selected object, made
 * together, so that a connector copied with its shapes joins the copies of them. The binding adds
 * the copies in front of `elements` and selects them, as one undo step.
 *
 * @module render/duplicate-selection
 */
import type { PptxElement } from 'ooxml-core/pptx';
import { cloneElement } from 'ooxml-core/pptx';

import { placeClonedElements } from './element-clipboard';
import type { PasteCloneOptions } from './element-clipboard';
import { findElementPath, slideSpaceElement } from './group-drill';

/** What {@link duplicateSelection} made. */
export interface DuplicatedSelection {
	/** The copies in the paint order of their originals. */
	copies: PptxElement[];
	/** The ids of the copies in the order of the selected ids, so the same one stays the primary. */
	ids: string[];
}

/**
 * Copy the elements of `elements` that `selectedIds` names. A selected member of a group is copied
 * out of its group, onto the place where it is shown. An id that is not there is left out.
 */
export function duplicateSelection(
	elements: readonly PptxElement[],
	selectedIds: readonly string[],
	options: PasteCloneOptions = {},
): DuplicatedSelection {
	const order = new Map(elements.map((element, index) => [element.id, index]));
	const sources = [...new Set(selectedIds)].flatMap((id) => {
		const source = slideSpaceElement(elements, id);
		const top = findElementPath(elements, id)?.[0];
		return source && top ? [{ source, at: order.get(top.id) ?? 0 }] : [];
	});
	const painted = [...sources].sort((one, other) => one.at - other.at);
	const copies = placeClonedElements(
		painted.map(({ source }) => cloneElement(source)),
		options,
	);
	return { copies, ids: sources.map((entry) => copies[painted.indexOf(entry)].id) };
}
