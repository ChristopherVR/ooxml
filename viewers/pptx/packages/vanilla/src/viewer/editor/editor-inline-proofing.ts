import { attachInlineProofing } from 'ooxml-ui/pptx';
import type { InlineProofingOptions } from 'ooxml-ui/pptx';

import type { Store, ViewerState } from '../state';
import { findActiveElement } from './editor-active-elements';
import type { EditorControllerDeps } from './editor-controller';

export interface InlineProofingDeps extends Pick<
	EditorControllerDeps,
	'getHandler' | 'getTranslator'
> {
	store: Store<ViewerState>;
	inlineElementId(): string | null;
	getCustomization: EditorControllerDeps['getCustomization'];
	getProofingOptions: EditorControllerDeps['getProofingOptions'];
}

/** Marks a host's spelling and grammar findings in the text box being edited. */
export function attachCanvasInlineProofing(
	root: HTMLElement,
	deps: InlineProofingDeps,
): () => void {
	const options: InlineProofingOptions = {
		getEditingElement: () => {
			const id = deps.inlineElementId();
			return id ? findActiveElement(deps.store.get(), id) : null;
		},
		getDocument: () => deps.getHandler(),
		getProviders: () => deps.getCustomization?.()?.proofing ?? {},
		getOptions: () => deps.getProofingOptions?.(),
		translate: (key) => deps.getTranslator()(key),
	};
	return attachInlineProofing(root, options);
}
