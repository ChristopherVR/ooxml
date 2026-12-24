// The conflict dialog for a host that runs its own storage session. The dialog loads on first use.
import type { StorageConflict } from 'ooxml-core/embedding';
import type { SaveConflictAnswer, SaveConflictRequest } from './conflict-dialog';

export type { SaveConflictAnswer, SaveConflictRequest } from './conflict-dialog';

/** Registers `<office-ui-save-conflict>`, which otherwise happens when a dialog opens. */
export const defineOfficeSaveConflict = async (): Promise<void> =>
	(await import('./conflict-dialog')).defineSaveConflict();

export interface OfficeSaveConflictOptions {
	/** An element of the app the dialog belongs to; it opens there, in its theme. */
	host?: Node;
	locale?: string;
	/** The storage's name in the texts, such as `OneDrive`. */
	provider?: string;
	/** The conflict that `request.choices` answered, to say why the user is asked again. */
	previous?: StorageConflict;
}

/** The conflict dialog alone, for a host that runs its own storage session. */
export async function askOfficeSaveConflict(
	request: SaveConflictRequest,
	{ host, locale, provider, previous }: OfficeSaveConflictOptions = {},
): Promise<SaveConflictAnswer> {
	const [{ askSaveConflict, problemAfterChoices }, { loadConflictText }] = await Promise.all([
		import('./conflict-resolution'),
		import('./conflict-text'),
	]);
	const { choices, conflict } = request;
	const problem = previous && choices && { key: problemAfterChoices(previous, conflict, choices) };
	return askSaveConflict(
		{ ...(problem ? { problem } : {}), ...request },
		await loadConflictText(locale, provider),
		host,
	);
}
