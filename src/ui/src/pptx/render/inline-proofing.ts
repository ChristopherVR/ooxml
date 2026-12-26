/**
 * Marks what a host's proofing services find in the text box being edited
 * (`customization.proofing` with `asYouType`), shared by every binding. This part only waits for a
 * host that asks for it: everything else loads on first use.
 *
 * @module render/inline-proofing
 */
import type { ProofingProviders } from 'ooxml-core/embedding';
import type { PptxElement } from 'ooxml-core/pptx';
import { segmentsBodyText } from './html-text-paste';
import { currentBody } from './inline-rich-paste';
import { captureInlineSymbolCaret } from './inline-symbol';
import { readEditableText } from './inline-text-extract';
import type { ViewerProofingOptions } from './options/viewer-options';

export interface InlineProofingOptions {
	/** The element whose inline text editor is open, or null. */
	getEditingElement(): PptxElement | null | undefined;
	/** The open presentation, by identity: what Ignore All passed over ends with it. */
	getDocument(): unknown;
	/** The host's services (`resolved.proofing` of the customisation). */
	getProviders(): ProofingProviders;
	/** File > Options > Proofing as it is now; without it nothing is checked. */
	getOptions(): ViewerProofingOptions | undefined;
	/** The binding's translator; it also says which language the menu shows. */
	translate(key: string): string;
}

/**
 * What the loaded part uses of the editor. It is handed over rather than imported there, because
 * every module both parts import would be split off into a download of its own.
 */
export interface InlineEditorTools {
	readonly captureInlineSymbolCaret: typeof captureInlineSymbolCaret;
	readonly currentBody: typeof currentBody;
	readonly readEditableText: typeof readEditableText;
	readonly segmentsBodyText: typeof segmentsBodyText;
}

/**
 * Attach once per viewer root; returns the detach function. It listens on the whole page, because
 * Review > Spelling shares what the checker passes over. When the rest cannot be loaded, the
 * browser reports it and goes on checking by itself, and the next focus tries again.
 */
export function attachInlineProofing(
	root: HTMLElement,
	options: InlineProofingOptions,
): () => void {
	const attached = new AbortController();
	const { signal } = attached;
	let loading: Promise<void> | undefined;
	root.ownerDocument.addEventListener(
		'focusin',
		() => {
			if (options.getProviders().asYouType)
				loading ??= import('./inline-proofing-session').then(
					({ startInlineProofing }) =>
						startInlineProofing(root, options, signal, {
							captureInlineSymbolCaret,
							currentBody,
							readEditableText,
							segmentsBodyText,
						}),
					() => (loading = undefined),
				);
		},
		{ signal },
	);
	return () => attached.abort();
}
