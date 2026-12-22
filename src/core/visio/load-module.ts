// Loads code on demand so that a failed load says so in plain words: a browser names the file
// ("Failed to fetch dynamically imported module: ..."). Current browsers fetch the file again with
// the next call. Those that follow the earlier rule of the HTML standard remember the failure until
// the page is loaded again, hence the last part of the message.

export const MODULE_LOAD_MESSAGE =
	'A part of the app could not be loaded. Check the connection and try again, or save your work and reload the page.';
const FAILED = /dynamically imported module|importing a module script failed/i;
/** Whether `error` is a browser's report of code that could not be fetched. */
export const isModuleLoadError = (error: unknown): boolean =>
	FAILED.test(error instanceof Error ? error.message : String(error));

/** `load` is one `import()` of a file of this app. */
export async function loadModule<T>(load: () => Promise<T>): Promise<T> {
	try {
		return await load();
	} catch (error) {
		if (!isModuleLoadError(error)) throw error;
		throw Object.assign(new Error(MODULE_LOAD_MESSAGE), { code: 'MODULE_LOAD_FAILED' });
	}
}
