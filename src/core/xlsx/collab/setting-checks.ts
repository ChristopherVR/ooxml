// Checks shared by the settings a room carries, and the shape of one setting.
import type { CellRange } from '../address';
import type { Worksheet } from '../model';
import { isJson, jsonText } from '../share/checks';
import { isRecord } from './schema';

export const clone = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T;
export const isText = (v: unknown, max = 32_767): v is string =>
	typeof v === 'string' && v.length <= max;
/** Markup kept as text; a reader leaves out what it cannot parse (`read/xml-util.ts`). */
export const isMarkup = (v: unknown): boolean => isText(v, 65_536);
export const isBool = (v: unknown): v is boolean => typeof v === 'boolean';
export const isNum = (v: unknown, min = 0, max = 1e9): v is number =>
	typeof v === 'number' && Number.isFinite(v) && v >= min && v <= max;
export const isInt = (v: unknown, max: number): v is number =>
	isNum(v, 0, max) && Number.isInteger(v);
export const optional = (v: unknown, check: (v: unknown) => boolean): boolean =>
	v === undefined || check(v);
/** An array of at most `max` items that all pass; one left empty is an item too. */
export const every = (raw: unknown, max: number, check: (item: unknown) => boolean): boolean =>
	Array.isArray(raw) && raw.length <= max && raw.findIndex((item) => !check(item)) < 0;
export function isRange(raw: unknown): raw is CellRange {
	if (!isRecord(raw) || !isRecord(raw.start) || !isRecord(raw.end)) return false;
	return (
		isInt(raw.start.row, 1_048_575) &&
		isInt(raw.start.col, 16_383) &&
		isInt(raw.end.row, 1_048_575) &&
		isInt(raw.end.col, 16_383)
	);
}
/** A range that has cells: its end is not before its start. */
export const isArea = (raw: unknown): raw is CellRange =>
	isRange(raw) && raw.start.row <= raw.end.row && raw.start.col <= raw.end.col;
export const oneOf =
	(...values: readonly string[]) =>
	(v: unknown): boolean =>
		typeof v === 'string' && values.includes(v);

export type Checks = Record<string, (value: unknown) => boolean>;
/** The same check for each of `names`, which spaces separate. */
export const checkEach = (check: (value: unknown) => boolean, names: string): Checks =>
	Object.fromEntries(names.split(' ').map((name) => [name, check]));
/** Whether every field of `raw` passes its check. Those without one pass if `others` names them. */
export const pass = (
	raw: Record<string, unknown>,
	checks: Checks,
	others: readonly string[] | 'any' = [],
): boolean =>
	Object.entries(raw).every(([key, value]) =>
		Object.hasOwn(checks, key) ? checks[key]!(value) : others === 'any' || others.includes(key),
	);

/** An object whose fields, those that are there, pass their checks; other fields pass. */
export const shape =
	(checks: Checks) =>
	(raw: unknown): boolean =>
		isRecord(raw) && Object.entries(checks).every(([key, check]) => optional(raw[key], check));

/** Plain JSON no larger than `max` characters. */
export const small = (v: unknown, max: number): boolean => isJson(v) && jsonText(v)!.length <= max;

export interface Setting {
	key: string;
	read: (sheet: Worksheet) => unknown;
	/** The local value of a shared entry; undefined refuses it. */
	decode: (raw: unknown, sheet: Worksheet) => unknown;
	put: (sheet: Worksheet, value: unknown) => void;
}
