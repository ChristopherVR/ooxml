// Modules the editor's control refresh calls into, loaded the first time it needs them. Importing
// a module that has already loaded still runs the bundler's preload helper, which showed up in
// every keystroke's refresh, so each is imported once and its promise kept.

/** `load`, run once; a load that fails is tried again on the next call. */
export function once<T>(load: () => Promise<T>): () => Promise<T> {
	let loading: Promise<T> | undefined;
	return () =>
		(loading ??= load().catch((cause: unknown) => {
			loading = undefined;
			throw cause;
		}));
}

export const signedDocumentModule = once(() => import('./signed-document'));
export const insertPartsModule = once(() => import('./insert-parts-ribbon'));
