// Word's SmartArt UI (`smartart-kit.ts`) on first use: a document shows a diagram, or the user
// opens Insert > SmartArt. Callers that must stay synchronous (a node view, the SmartArt Design
// galleries) read `loadedSmartArtKit()` and, while it is undefined, start the load and finish
// their work once it resolves.
export type SmartArtKit = typeof import('./smartart-kit');

let kit: SmartArtKit | undefined;
let loading: Promise<SmartArtKit> | undefined;

/** The SmartArt UI when it has loaded, else undefined. */
export const loadedSmartArtKit = (): SmartArtKit | undefined => kit;

/** Loads the SmartArt UI once; a failed load is retried by the next call. */
export function loadSmartArtKit(): Promise<SmartArtKit> {
	loading ??= import('./smartart-kit').then(
		(module) => (kit = module),
		(error: unknown) => {
			loading = undefined;
			throw error;
		},
	);
	return loading;
}
