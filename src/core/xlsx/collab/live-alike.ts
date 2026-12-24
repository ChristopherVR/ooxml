// Equality between what an edit put in the model and what reading it back from a file gives: the
// same colour can be written with or without its opacity, and a number format can be declared.
import type { CellStyle } from '../model';
import { styleKey } from '../styles';

type Fields = Record<string, unknown>;
const isPlain = (value: unknown): value is Fields =>
	typeof value === 'object' &&
	value !== null &&
	(Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null);

const opaque = (rgb: string): string => (rgb.length === 6 ? `FF${rgb}` : rgb).toUpperCase();

export function alike(a: unknown, b: unknown, key?: string): boolean {
	if (Object.is(a, b)) return true;
	if (key === 'rgb' && typeof a === 'string' && typeof b === 'string')
		return opaque(a) === opaque(b);
	if (a instanceof Uint8Array && b instanceof Uint8Array)
		return a.length === b.length && a.every((value, index) => value === b[index]);
	if (a instanceof Date && b instanceof Date) return a.getTime() === b.getTime();
	if (a instanceof Map && b instanceof Map)
		return a.size === b.size && [...a].every(([k, value]) => b.has(k) && alike(value, b.get(k)));
	if (a instanceof Set && b instanceof Set)
		return a.size === b.size && [...a].every((value) => b.has(value));
	if (Array.isArray(a) && Array.isArray(b))
		return a.length === b.length && a.every((value, index) => alike(value, b[index]));
	if (!isPlain(a) || !isPlain(b)) return false;
	const keys = Object.keys(a).filter((name) => a[name] !== undefined);
	const count = Object.keys(b).filter((name) => b[name] !== undefined).length;
	return keys.length === count && keys.every((name) => alike(a[name], b[name], name));
}

/** The same text for formats that look and save alike. */
export function lookOf(style: CellStyle): string {
	const { declaredNumFmt, ...rest } = style;
	const plain = declaredNumFmt === undefined || declaredNumFmt === style.numFmt ? rest : style;
	return styleKey(plain).replace(
		/"rgb":"([^"]*)"/gu,
		(_all, rgb: string) => `"rgb":"${opaque(rgb)}"`,
	);
}
