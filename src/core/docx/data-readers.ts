// The readers `ui/run-properties-data.ts` checks pasted JSON with: each returns the value when it is
// what the field may hold, and undefined otherwise.
import { parseXml } from './xml';

/** A field's value as it may be kept, or undefined when it is not one. */
export type Reader = (value: unknown) => unknown;

const MAX_XML = 1024 * 1024;

export const isObject = (value: unknown): value is Record<string, unknown> =>
	typeof value === 'object' && value !== null && !Array.isArray(value);

export const flag: Reader = (value) => (typeof value === 'boolean' ? value : undefined);
export const on: Reader = (value) => (value === true ? true : undefined);
export const within =
	(low: number, high: number): Reader =>
	(value) =>
		typeof value === 'number' && value >= low && value <= high ? value : undefined;
export const text =
	(max: number): Reader =>
	(value) =>
		typeof value === 'string' && value.length <= max ? value : undefined;
export const oneOf =
	(...values: readonly string[]): Reader =>
	(value) =>
		typeof value === 'string' && values.includes(value) ? value : undefined;
export const when =
	(test: (value: unknown) => boolean): Reader =>
	(value) =>
		test(value) ? value : undefined;
export const matching =
	(pattern: RegExp): Reader =>
	(value) =>
		typeof value === 'string' && pattern.test(value) ? value : undefined;
export const list =
	(max: number, item: Reader): Reader =>
	(value) =>
		Array.isArray(value) && value.length <= max
			? value.map(item).filter((entry) => entry !== undefined)
			: undefined;

/** An object rebuilt from `fields`, or undefined when a `required` one is missing. */
export const object =
	(fields: Record<string, Reader>, required: readonly string[] = []): Reader =>
	(value) => {
		if (!isObject(value)) return undefined;
		const clean: Record<string, unknown> = {};
		for (const [key, read] of Object.entries(fields)) {
			const kept = Object.hasOwn(value, key) ? read(value[key]) : undefined;
			if (kept !== undefined) clean[key] = kept;
		}
		return required.some((key) => clean[key] === undefined) ? undefined : clean;
	};

/** A property element kept as XML: what does not parse would make every later save fail. */
export const xml =
	(root: string): Reader =>
	(value) => {
		if (typeof value !== 'string' || value.length > MAX_XML) return undefined;
		try {
			return parseXml(value).documentElement?.localName === root ? value : undefined;
		} catch {
			return undefined;
		}
	};
export const integer: Reader = (value) =>
	Number.isSafeInteger(value) && Math.abs(value as number) <= 2 ** 32 ? value : undefined;
/** The same reader for several fields. */
export const each = (keys: readonly string[], read: Reader): Record<string, Reader> =>
	Object.fromEntries(keys.map((key) => [key, read]));
