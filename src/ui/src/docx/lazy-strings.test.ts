import { describe, expect, it } from 'vitest';
import { EDITOR_LOCALES } from './localization';
import type { StringRow } from './lazy-strings';
import { phoneticGuideStrings } from './locales/phonetic-guide';
import { textEffectsStrings } from './locales/text-effects';

const groups: Record<string, readonly StringRow[]> = {
	'Phonetic Guide': phoneticGuideStrings,
	'Text Effects': textEffectsStrings,
};
const placeholders = (text: string) => [...text.matchAll(/\{\w+\}/g)].map((m) => m[0]).sort();

describe('strings of dialogs that load on first open', () => {
	for (const [name, rows] of Object.entries(groups))
		it(`${name} has every locale for every string, with the English placeholders`, () => {
			const keys = rows.map((row) => row[0]);
			expect(new Set(keys).size).toBe(keys.length);
			for (const row of rows) {
				expect(row, row[0]).toHaveLength(EDITOR_LOCALES.length);
				for (const value of row) expect(value.trim(), row[0]).not.toBe('');
				for (const value of row.slice(1)) {
					expect(placeholders(value), `${row[0]}`).toEqual(placeholders(row[0]));
					expect(value, row[0]).not.toContain('\u2014');
				}
			}
		});
});
