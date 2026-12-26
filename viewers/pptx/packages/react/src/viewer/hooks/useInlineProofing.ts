import type { InlineProofingOptions } from 'ooxml-ui/pptx';
import { useMemo, useRef } from 'react';

import { useTranslation } from '../i18n/use-translation';
import type { UseEditorOperationsInput } from './useEditorOperations';

export type InlineProofingInput = Pick<
	UseEditorOperationsInput,
	'handlerRef' | 'customization' | 'optionsStore'
> &
	Pick<InlineProofingOptions, 'getEditingElement'>;

/**
 * What the shared marks for a host's spelling and grammar findings need (`attachInlineProofing`).
 * Undefined without the File > Options store, which says whether the reader wants the check.
 */
export function useInlineProofing(input: InlineProofingInput): InlineProofingOptions | undefined {
	const { t } = useTranslation();
	const latest = useRef({ ...input, t });
	latest.current = { ...input, t };
	const { optionsStore } = input;
	return useMemo(
		() =>
			optionsStore && {
				getEditingElement: () => latest.current.getEditingElement(),
				getDocument: () => latest.current.handlerRef?.current,
				getProviders: () => latest.current.customization?.proofing ?? {},
				getOptions: () => optionsStore.getOptions().proofing,
				translate: (key) => latest.current.t(key),
			},
		[optionsStore],
	);
}
