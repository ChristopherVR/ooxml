import { DestroyRef, effect, inject } from '@angular/core';
import { attachInlineProofing } from 'ooxml-ui/pptx';
import type { InlineProofingOptions } from 'ooxml-ui/pptx';

/** Marks a host's spelling and grammar findings in the text box being edited. */
export function setupViewerInlineProofing(
	rootElement: () => HTMLElement | undefined,
	options: InlineProofingOptions,
): void {
	let dispose = () => {};
	let bound: HTMLElement | undefined;
	inject(DestroyRef).onDestroy(() => dispose());
	effect(() => {
		const root = rootElement();
		if (root === bound) {
			return;
		}
		dispose();
		dispose = root ? attachInlineProofing(root, options) : () => {};
		bound = root;
	});
}
