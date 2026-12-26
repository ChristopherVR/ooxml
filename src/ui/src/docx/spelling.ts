import type { ProofingProviders } from 'ooxml-core/embedding';
import type { EditorState } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { findLocalizedControl, translate, type EditorLocale } from './localization';
import type { EditorCore } from './editor-core';

/**
 * The editing surface's `spellcheck` attribute: the browser marks spelling unless the user turned
 * that off, the document hides its spelling errors (`w:hideSpellingErrors`) or the services of the
 * host mark the text instead.
 */
export const spellingAttributes =
	(core: Pick<EditorCore, 'viewOptions' | 'inlineProofing'>) =>
	(state: EditorState): Record<string, string> => ({
		spellcheck: String(
			core.viewOptions.proofing.spellCheck &&
				!state.doc.attrs.hideSpellingErrors &&
				!core.inlineProofing.spells,
		),
	});

/**
 * Without a host's spelling service, Spelling toggles the browser's own checker on the editing
 * surface. Neither bundles a dictionary, a grammar checker or Word's Editor pane.
 */
export function syncSpellingButton(toolbar: HTMLElement | undefined, view: EditorView): void {
	toolbar
		?.querySelector('[aria-label="Spelling"], [data-localearialabel="Spelling"]')
		?.setAttribute('aria-pressed', String(view.dom.spellcheck !== false));
}

const NO_PROVIDER = 'Your host did not configure this proofing service.';

/** Thesaurus and Translate need a service of the host; Spelling opens its dialog with one. */
export function syncProofingButtons(
	toolbar: HTMLElement,
	providers: ProofingProviders,
	locale: EditorLocale,
): void {
	const available = {
		Thesaurus: Boolean(providers.thesaurus),
		Translate: Boolean(providers.translation?.languages.length),
	} as const;
	for (const [label, enabled] of Object.entries(available)) {
		const button = findLocalizedControl<HTMLButtonElement>(
			toolbar,
			label as keyof typeof available,
		);
		if (!button) continue;
		button.toggleAttribute('data-unavailable', !enabled);
		button.disabled = !enabled;
		if (enabled) button.removeAttribute('aria-description');
		else button.setAttribute('aria-description', translate(locale, NO_PROVIDER));
	}
	if (providers.spelling)
		findLocalizedControl(toolbar, 'Spelling')?.removeAttribute('aria-pressed');
}
