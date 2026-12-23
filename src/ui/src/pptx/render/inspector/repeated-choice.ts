/**
 * A control of a mixed selection can be given the value the first element has already: a dashed
 * checkbox is switched on while that element is on. The patch then changes nothing there, and
 * `planFormatFanOut` compares a patch with the first element to tell what the user changed. So the
 * field model describes such a patch, against what the control would write for another value.
 *
 * @module render/inspector/repeated-choice
 */
import type { PptxElement } from 'ooxml-core/pptx';

import { describeFormatPatch } from './format-change';
import { formatChangeFromPatch } from './format-fan-out';

/** Whether a field edits a whole element; only then is its patch compared with one. */
function isElement(target: unknown): target is PptxElement {
	const { id, type } = (target ?? {}) as { id?: unknown; type?: unknown };
	return typeof id === 'string' && typeof type === 'string';
}

/** `patch`, described when it leaves `target` as it is; `other` writes a different value. */
export function describeRepeatedChoice<T, P>(target: T, patch: P, other: () => P): P {
	if (!isElement(target) || typeof patch !== 'object' || patch === null) {
		return patch;
	}
	const own = patch as Partial<PptxElement>;
	if (formatChangeFromPatch(target, own)) {
		return patch;
	}
	const changed = { ...target, ...(other() as Partial<PptxElement>) } as PptxElement;
	const change = formatChangeFromPatch(changed, own);
	if (change) {
		describeFormatPatch(own, change);
	}
	return patch;
}
