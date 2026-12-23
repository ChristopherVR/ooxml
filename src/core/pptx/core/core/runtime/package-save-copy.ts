import type { XmlObject } from '../../types';
import type { AlternateContentBlock } from '../../utils';
import { cloneForSave } from '../../utils/clone-utils';
import { copyParagraphOrder } from './paragraph-sibling-order';

// Automation can save elements parsed by a different handler. Keep each Choice and Fallback
// with its raw node, including when an element is detached from the model for serialization.
export const alternateContentBlocks = new WeakMap<XmlObject, AlternateContentBlock>();

/** What older readers show for a shape made in this session, by the shape's own node. */
export const newShapeFallbacks = new WeakMap<XmlObject, XmlObject>();

export function packageSaveCopy<T>(value: T): T {
	return cloneForSave(value, (original, copy) => {
		const block = alternateContentBlocks.get(original);
		if (block) alternateContentBlocks.set(copy, block);
		const fallback = newShapeFallbacks.get(original);
		if (fallback) newShapeFallbacks.set(copy, packageSaveCopy(fallback));
		copyParagraphOrder(original, copy);
	});
}
