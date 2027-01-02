import { MODULE_LOAD_MESSAGE, isModuleLoadError } from '../load-module';
export { MODULE_LOAD_MESSAGE, loadModule } from '../load-module';
export { EDIT_TOOK_TOO_LONG } from '../edit-timeout';

/**
 * What a refused edit says to the user: the plain reason. The stable code stays on the error
 * (`error.code`) for programs; it is not shown in the interface. Document content is plain text.
 */
export function editErrorMessage(error: unknown): string {
	if (isModuleLoadError(error)) return MODULE_LOAD_MESSAGE;
	return error instanceof Error ? error.message : String(error);
}

/** Whether an edit was refused for the size of the drawing or the time it took, not for what it is. */
export function isEditLimit(error: unknown): boolean {
	const code = error && typeof error === 'object' && 'code' in error ? error.code : undefined;
	return typeof code === 'string' && code.startsWith('LIMIT_');
}

/** Whether an edit was stopped for the time it took: a smaller one may still be in time. */
export const isEditTimeout = (error: unknown): boolean =>
	isEditLimit(error) && (error as { code: string }).code === 'LIMIT_RUNTIME';

/** Superseded worker/load operations are cancellation, not a refused document edit. */
export function isEditCancellation(error: unknown): boolean {
	return !!error && typeof error === 'object' && 'name' in error && error.name === 'AbortError';
}
