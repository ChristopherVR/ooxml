// Loads the code that brings copied parts into a document when text is first selected. Only the
// editor itself imports this: a module that lazy code shares would repeat its list of files.
import { setPasteTools, type PasteTools } from './copied-parts';

let loading: Promise<PasteTools | undefined> | undefined;

export const loadPasteTools = (): Promise<PasteTools | undefined> =>
	(loading ??= import('./pasted-parts').then(
		setPasteTools,
		// Offline: the next copy tries again.
		() => (loading = undefined),
	));
