// A host's callbacks run inside a framework's own wrapper. Svelte needs it: an editor leaving the page
// fires its last events while Svelte removes the block it is in, and a callback that writes `$state`
// there is refused (`state_unsafe_mutation`) unless it runs in `untrack`.

/** Runs `call` and returns its result (Svelte's `untrack`). */
export type CallWithin = <T>(call: () => T) => T;
type Callback = (...args: unknown[]) => unknown;

/** The handler options of every contract: `onReady`, `onDocumentChange`, `onOpenShareDialog`... */
const isHandlerOption = (name: string): boolean => /^on[A-Z]/u.test(name);

/**
 * Returns a function that copies options with each handler wrapped in `within`; arguments and the
 * result pass through. One callback keeps one wrapper, so comparing options by identity still works.
 * `isHandler` picks other names (Visio's `events` map is keyed by event).
 */
export function handlersWithin(
	within: CallWithin,
): <O extends object>(options: O, isHandler?: (name: string) => boolean) => O {
	const wrappers = new WeakMap<Callback, Callback>();
	const wrap = (callback: Callback): Callback => {
		let wrapper = wrappers.get(callback);
		if (!wrapper) {
			wrapper = (...args) => within(() => callback(...args));
			wrappers.set(callback, wrapper);
		}
		return wrapper;
	};
	return (options, isHandler = isHandlerOption) =>
		Object.fromEntries(
			Object.entries(options).map(([name, value]: [string, unknown]) => [
				name,
				typeof value === 'function' && isHandler(name) ? wrap(value as Callback) : value,
			]),
		) as typeof options;
}
