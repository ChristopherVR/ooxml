import type { XmlObject } from '../../types';
import type { AlternateContentBlock } from '../../utils';
import { cloneForSave } from '../../utils/clone-utils';

// Automation can save elements parsed by a different handler. Keep each Choice and Fallback
// with its raw node, including when an element is detached from the model for serialization.
export const alternateContentBlocks = new WeakMap<XmlObject, AlternateContentBlock>();

export function packageSaveCopy<T>(value: T): T {
	return cloneForSave(value, (original, copy) => {
		const block = alternateContentBlocks.get(original);
		if (block) alternateContentBlocks.set(copy, block);
	});
}
