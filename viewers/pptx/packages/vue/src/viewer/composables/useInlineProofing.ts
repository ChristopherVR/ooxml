import { attachInlineProofing } from 'ooxml-ui/pptx';
import type { InlineProofingOptions } from 'ooxml-ui/pptx';
import type { Ref } from 'vue';
import { watch } from 'vue';

/** Marks a host's spelling and grammar findings in the text box being edited. */
export function useInlineProofing(
	root: Ref<HTMLElement | null>,
	options: InlineProofingOptions,
): void {
	watch(
		root,
		(element, _previous, onCleanup) => {
			if (element) {
				onCleanup(attachInlineProofing(element, options));
			}
		},
		{ immediate: true, flush: 'sync' },
	);
}
