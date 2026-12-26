/**
 * Marks what a host's proofing services find in the text box being edited
 * (`customization.proofing` with `asYouType`), shared by every binding. This part only watches for
 * an editor to open; what asks the services and draws the marks loads on first use.
 *
 * @module render/inline-proofing
 */
import type { ProofingProviders } from 'ooxml-core/embedding';
import type { PptxElement } from 'ooxml-core/pptx';
import { segmentsBodyText } from './html-text-paste';
import type { InlineProofingSession } from './inline-proofing-session';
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

/** Whether the text may go to the host's services now: the host and the reader both want it. */
export function checksInlineText(options: InlineProofingOptions): boolean {
	const { asYouType, spelling, grammar } = options.getProviders();
	return Boolean(
		asYouType && (spelling || grammar) && options.getOptions()?.checkSpellingAsYouType,
	);
}

/**
 * What the loaded part uses of the editor. It is handed over rather than imported there, because
 * every module both parts import would be split off into a download of its own.
 */
const editorTools = {
	checksInlineText,
	captureInlineSymbolCaret,
	currentBody,
	readEditableText,
	segmentsBodyText,
};
export type InlineEditorTools = typeof editorTools;

/** Older browsers cannot paint marks without adding elements to the text: they keep their own check. */
const paints = (): boolean =>
	typeof CSS !== 'undefined' && 'highlights' in CSS && typeof Highlight === 'function';

/** The text editor of a shape an event came from; table cells have an editor of their own. */
function editorOf(target: EventTarget | null): HTMLElement | undefined {
	return (
		(target as Element | null)?.closest?.<HTMLElement>(
			'[data-inline-editor][contenteditable="true"]:not([data-table-cell-editor])',
		) ?? undefined
	);
}

/** Attach once per viewer root; returns the detach function. */
export function attachInlineProofing(
	root: HTMLElement,
	options: InlineProofingOptions,
): () => void {
	let session: InlineProofingSession | undefined;
	let loading = false;
	let detached = false;
	const open = (target: EventTarget | null): void => {
		const editor = editorOf(target);
		if (!editor || !paints() || !checksInlineText(options) || !options.getEditingElement()) return;
		if (session) return session.open(editor);
		if (loading) return;
		loading = true;
		void import('./inline-proofing-session')
			.then((module) => {
				if (detached) return;
				session = new module.InlineProofingSession(root, options, editorTools);
				if (editor.isConnected && editor.contains(editor.ownerDocument.activeElement))
					session.open(editor);
			})
			.catch((error: unknown) =>
				console.error('The text could not be checked while typing.', error),
			)
			.finally(() => (loading = false));
	};
	// A viewer can give the editor the focus before it says which element is edited.
	const onFocus = ({ target }: FocusEvent): void =>
		void setTimeout(() => {
			if (!detached) open(target);
		});
	root.addEventListener('focusin', onFocus);
	return () => {
		detached = true;
		root.removeEventListener('focusin', onFocus);
		session?.close();
	};
}
