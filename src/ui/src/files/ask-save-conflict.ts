// The conflict dialog for a host that runs its own storage session. The dialog loads on first use.
import type { OfficeSaveConflictOptions } from './conflict-resolution';
import type { SaveConflictAnswer, SaveConflictRequest } from './conflict-dialog';

export type { OfficeSaveConflictOptions } from './conflict-resolution';
export type { SaveConflictAnswer, SaveConflictRequest } from './conflict-dialog';

/** Registers `<office-ui-save-conflict>`, which otherwise happens when a dialog opens. */
export const defineOfficeSaveConflict = async (): Promise<void> =>
	(await import('./conflict-dialog')).defineSaveConflict();

/** The conflict dialog alone, for a host that runs its own storage session. */
export const askOfficeSaveConflict = async (
	request: SaveConflictRequest,
	options: OfficeSaveConflictOptions = {},
): Promise<SaveConflictAnswer> =>
	(await import('./conflict-resolution')).askHostConflict(request, options);
