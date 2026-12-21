// Checks shared by the settings a room carries, and the shape of one setting.
import type { Worksheet } from '../model';
import { isRecord } from './schema';

export const clone = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T;
export const isBool = (v: unknown): v is boolean => typeof v === 'boolean';
export const isNum = (v: unknown, min = 0, max = 1e9): v is number =>
	typeof v === 'number' && Number.isFinite(v) && v >= min && v <= max;
export const isInt = (v: unknown, max: number): v is number =>
	isNum(v, 0, max) && Number.isInteger(v);
export const optional = (v: unknown, check: (v: unknown) => boolean): boolean =>
	v === undefined || check(v);
/** Plain JSON no larger than `max` characters. */
export const small = (v: unknown, max: number): boolean => JSON.stringify(v).length <= max;

export const isColumns = (columns: unknown): boolean =>
	Array.isArray(columns) &&
	columns.length <= 16_384 &&
	columns.every((c) => isRecord(c) && isInt(c.offset, 16_383) && c.sourceXml === undefined) &&
	small(columns, 4_194_304);

export interface Setting {
	key: string;
	read: (sheet: Worksheet) => unknown;
	/** The local value of a shared entry; undefined refuses it. */
	decode: (raw: unknown, sheet: Worksheet) => unknown;
	put: (sheet: Worksheet, value: unknown) => void;
	/** An absent value says nothing (an older room, a sheet that never had one): keep both sides. */
	additive?: true;
}
