/**
 * A module loaded with its first use and used at once after that. The use is dropped when the module
 * cannot be loaded (offline, a stale page), `failed` is told why, and the next use tries again.
 */
export function lazyModule<T>(load: () => Promise<T>) {
	let module: T | undefined;
	return async (use: (module: T) => void, failed?: (cause: unknown) => void): Promise<void> => {
		if (!module)
			try {
				module = await load();
			} catch (cause) {
				failed?.(cause);
				return;
			}
		use(module);
	};
}
