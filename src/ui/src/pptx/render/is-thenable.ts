/**
 * Whether `value` is a promise. Not `instanceof Promise`: zone.js (Angular) replaces the global one,
 * and an async function still returns a native one.
 *
 * @module render/is-thenable
 */
export const isThenable = <T = unknown>(value: unknown): value is PromiseLike<T> =>
	typeof (value as { then?: unknown } | null | undefined)?.then === 'function';
