/**
 * A deep copy of plain model data (objects, arrays, primitives), several times faster than
 * `structuredClone` on a document model. Anything else (a Date, Map, Set or typed array) is copied
 * with `structuredClone`. Unlike `structuredClone`, an object reached twice is copied twice, so use
 * it only for acyclic data that nothing compares by identity, such as a load's save base.
 */
export function clonePlain<T>(value: T): T {
	if (typeof value !== 'object' || value === null) return value;
	if (Array.isArray(value)) {
		const copy = new Array(value.length);
		for (let index = 0; index < value.length; index++) copy[index] = clonePlain(value[index]);
		return copy as T;
	}
	const prototype = Object.getPrototypeOf(value);
	if (prototype !== Object.prototype && prototype !== null) return structuredClone(value);
	const copy: Record<string, unknown> = prototype === null ? Object.create(null) : {};
	for (const key of Object.keys(value))
		copy[key] = clonePlain((value as Record<string, unknown>)[key]);
	return copy as T;
}
