// Loads code on demand so that a failed load says so in plain words and can be tried again. A
// browser names the file ("Failed to fetch dynamically imported module: ...") and Chromium keeps
// the failure for that address until the page is loaded again, so the file is fetched once more
// under another query.

export const MODULE_LOAD_MESSAGE =
	'A part of the app could not be loaded. Check the connection and try again.';
const FAILED = /dynamically imported module|importing a module script failed/i;
const messageOf = (error: unknown): string =>
	error instanceof Error ? error.message : String(error);
/** Whether `error` is a browser's report of code that could not be fetched. */
export const isModuleLoadError = (error: unknown): boolean => FAILED.test(messageOf(error));

/** What a second fetch gave, by the address that failed: the first one stays broken. */
const recovered = new Map<string, unknown>();
let attempts = 0;

/**
 * `load` is one `import()` of a file of this app, and `wanted` an export of it: a bundler can have
 * put the module in a file that names its exports otherwise, which a second fetch cannot tell.
 */
export async function loadModule<T extends object>(
	load: () => Promise<T>,
	wanted: keyof T & string,
	fetchAgain: (url: string) => Promise<unknown> = (url) =>
		import(/* @vite-ignore */ /* webpackIgnore: true */ url),
): Promise<T> {
	try {
		return await load();
	} catch (error) {
		if (!isModuleLoadError(error)) throw error;
		const failed = /\bhttps?:\/\/\S+/.exec(messageOf(error))?.[0];
		if (failed !== undefined) {
			if (recovered.has(failed)) return recovered.get(failed) as T;
			try {
				const url = new URL(failed);
				url.searchParams.set('retry', String(++attempts));
				const module = (await fetchAgain(url.href)) as T;
				if (wanted in module) {
					recovered.set(failed, module);
					return module;
				}
			} catch {
				// Still not there: said below, and the next call fetches again.
			}
		}
		throw Object.assign(new Error(MODULE_LOAD_MESSAGE), { code: 'MODULE_LOAD_FAILED' });
	}
}
