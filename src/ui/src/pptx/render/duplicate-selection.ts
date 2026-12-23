/**
 * Duplicate (Ctrl+D, Home > Arrange, the right-click menu): copies of every selected object, made
 * together, so that a connector copied with its shapes joins the copies of them. The binding adds
 * the copies in front of `elements` and selects them, as one undo step.
 *
 * @module render/duplicate-selection
 */
import type { PptxElement } from 'ooxml-core/pptx';
import { cloneElement, isTemplateElementId } from 'ooxml-core/pptx';

import { makeCloneId, placeClonedElements } from './element-clipboard';
import { findElementPath, slideSpaceElement } from './group-drill';

/** What {@link duplicateSelection} made. */
export interface DuplicatedSelection {
	/** The copies in the paint order of their originals. */
	copies: PptxElement[];
	/** The ids of the copies in the order of the selected ids, so the same one stays the primary. */
	ids: string[];
}

/** A selected element where it is shown, and the top-level object it is in. */
interface SelectedSource {
	source: PptxElement;
	owner: string;
	/** Paint order. */
	at: number;
}

/** What `selectedIds` names, in that order: a member of a group as it is shown, outside the group. */
function selectedSources(
	elements: readonly PptxElement[],
	selectedIds: readonly string[],
): SelectedSource[] {
	const order = new Map(elements.map((element, index) => [element.id, index]));
	return [...new Set(selectedIds)].flatMap((id) => {
		const source = slideSpaceElement(elements, id);
		const top = findElementPath(elements, id)?.[0];
		return source && top ? [{ source, owner: top.id, at: order.get(top.id) ?? 0 }] : [];
	});
}

const inPaintOrder = (sources: readonly SelectedSource[]): SelectedSource[] =>
	[...sources].sort((one, other) => one.at - other.at);

/** The elements that Copy and Cut put on the clipboard for a selection, in paint order. */
export const elementsToCopy = (
	elements: readonly PptxElement[],
	selectedIds: readonly string[],
): PptxElement[] =>
	inPaintOrder(selectedSources(elements, selectedIds)).map(({ source }) => source);

/**
 * Copy the elements of `elements` that `selectedIds` names. A selected member of a group is copied
 * out of its group, onto the place where it is shown. A copy of a layout or master object stays one:
 * edits go to the store that the prefix of its id names. An id that is not there is left out.
 */
export function duplicateSelection(
	elements: readonly PptxElement[],
	selectedIds: readonly string[],
): DuplicatedSelection {
	const sources = selectedSources(elements, selectedIds);
	const owners = new Map(sources.map(({ source, owner }) => [source.id, owner]));
	const painted = inPaintOrder(sources);
	const copies = placeClonedElements(
		painted.map(({ source }) => cloneElement(source)),
		{},
		(originalId) => {
			const owner = owners.get(originalId) ?? originalId;
			return makeCloneId(isTemplateElementId(owner), owner);
		},
	);
	return { copies, ids: sources.map((entry) => copies[painted.indexOf(entry)].id) };
}
