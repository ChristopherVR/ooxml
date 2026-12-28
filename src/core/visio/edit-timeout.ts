import { VisioPackageError } from './package-common';

/** What an edit that ran out of time says, in the core and where its worker was stopped. */
export const EDIT_TOOK_TOO_LONG =
	'This change took too long and was stopped. The drawing is unchanged.';

/** Any step of an edit may meet the deadline first; to the user it is the same refusal. */
export function plainTimeout(error: unknown): never {
	throw error instanceof VisioPackageError && error.code === 'LIMIT_RUNTIME'
		? new VisioPackageError(error.code, EDIT_TOOK_TOO_LONG)
		: error;
}
