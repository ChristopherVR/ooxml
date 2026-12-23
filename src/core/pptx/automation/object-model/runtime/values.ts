/** Checks of values a script passes in. Each returns the value typed, or says what was expected. */
import { DRAWING_PRESET_COLORS } from '../../../../drawingml/preset-colors';
import { hasNonXml } from '../../../../xml/lite-node';
import { invalid } from '../errors';

export function textValue(value: unknown): string {
	if (typeof value !== 'string') throw invalid('Expected a string');
	if (hasNonXml(value)) throw invalid('The text has characters a presentation cannot store');
	return value;
}

export function booleanValue(value: unknown): boolean {
	if (typeof value !== 'boolean') throw invalid('Expected true or false');
	return value;
}

/** The largest length PowerPoint stores (`ST_Coordinate32`), in points. */
const MAX_POINTS = 169_000;

export function numberValue(value: unknown, min = -MAX_POINTS, max = MAX_POINTS): number {
	if (typeof value !== 'number' || !Number.isFinite(value) || value < min || value > max)
		throw invalid(`Expected a number from ${min} to ${max}`);
	return value;
}

export function indexValue(value: unknown, count: number, what = 'index'): number {
	if (typeof value !== 'number' || !Number.isInteger(value) || value < 0 || value >= count)
		throw invalid(`The ${what} ${String(value)} is out of range (there are ${count})`);
	return value;
}

/** A number of things, from 1. */
export function countValue(value: unknown, max: number): number {
	if (typeof value !== 'number' || !Number.isInteger(value) || value < 1 || value > max)
		throw invalid(`Expected a whole number from 1 to ${max}`);
	return value;
}

/** A colour as `#RRGGBB`, from that form or an HTML colour name. */
export function colorValue(value: unknown): string {
	if (typeof value === 'string') {
		if (/^#[0-9a-f]{6}$/iu.test(value)) return value.toUpperCase();
		const name = value.toLowerCase();
		if (Object.hasOwn(DRAWING_PRESET_COLORS, name))
			return (DRAWING_PRESET_COLORS[name] ?? '').toUpperCase();
	}
	throw invalid('Expected a colour as #RRGGBB or an HTML colour name');
}

/** Two-way names of an enumeration: the public name and the stored value. */
export class EnumMap<Stored extends string> {
	readonly #stored = new Map<string, Stored>();
	readonly #names = new Map<string, string>();

	constructor(entries: Readonly<Record<string, Stored>>) {
		for (const [name, stored] of Object.entries(entries)) {
			this.#stored.set(name, stored);
			if (!this.#names.has(stored)) this.#names.set(stored, name);
		}
	}

	stored(name: unknown): Stored {
		const stored = typeof name === 'string' ? this.#stored.get(name) : undefined;
		if (stored === undefined)
			throw invalid(`Expected one of ${[...this.#stored.keys()].join(', ')}`);
		return stored;
	}

	name(stored: string): string | null {
		return this.#names.get(stored) ?? null;
	}
}

/** The one value they all have, or null when they differ (or there is none). */
export function common<T>(values: readonly T[]): T | null {
	const [first] = values;
	return first !== undefined && values.every((value) => value === first) ? first : null;
}
