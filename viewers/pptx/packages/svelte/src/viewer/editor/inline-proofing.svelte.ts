import { attachInlineProofing } from 'ooxml-ui/pptx';
import type { InlineProofingOptions } from 'ooxml-ui/pptx';
import { untrack } from 'svelte';

/** Marks a host's spelling and grammar findings in the text box being edited. */
export function useInlineProofing(
	getRoot: () => HTMLElement | null,
	options: InlineProofingOptions,
): void {
	$effect(() => {
		const root = getRoot();
		if (root) {
			return untrack(() => attachInlineProofing(root, options));
		}
	});
}
