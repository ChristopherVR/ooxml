/**
 * Loads what writes an edited diagram back into its parts (`smartart-save-merge`).
 *
 * The code is a file of its own, so a deck without a diagram never fetches it. A deck with one
 * needs it for every save, a recovery copy and a save without a network included, so reading the
 * first diagram starts the download: by the time anything is saved it is here. A download that
 * failed is forgotten, and the next save tries again.
 *
 * @module smartart-save-loader
 */
type SmartArtSaveMerge = typeof import('./smartart-save-merge');

/** Where the code comes from; a test replaces `load` to make the download fail. */
export const smartArtSaveSource = {
	load: (): Promise<SmartArtSaveMerge> => import('./smartart-save-merge'),
};

let loading: Promise<SmartArtSaveMerge> | undefined;

/** The code, or the reason a diagram cannot be saved now: nothing of the edit is lost by it. */
export function loadSmartArtSave(): Promise<SmartArtSaveMerge> {
	return (loading ??= smartArtSaveSource.load().catch((cause: unknown) => {
		loading = undefined;
		throw new Error('The code that saves SmartArt could not be loaded. Try saving again.', {
			cause,
		});
	}));
}

/** Start loading it for a deck that has a diagram. A failure is left for the save to report. */
export function preloadSmartArtSave(): void {
	loadSmartArtSave().catch(() => undefined);
}

/** Forget the code, so a test can load it as a new page would. */
export function resetSmartArtSave(): void {
	loading = undefined;
}
