import { readFileSync } from 'node:fs';
import { beforeAll, describe, expect, it } from 'vitest';
import { formatListNumber, loadListNumberFormats } from './numbering-format';

// Word 16 (16.0.20625) list strings: a document with one list per number format and value (each
// `w:num` restarting at the value with `w:startOverride`), opened in Word and read through
// Range.ListFormat.ListString. `custom:<format>` entries are `w:numFmt w:val="custom"` levels with
// that `w:format` string, written inside `mc:AlternateContent` as Word writes them.
const WORD: Record<string, Record<string, string>> = JSON.parse(
	readFileSync(
		new URL('./__fixtures__/list-number-formats/word-16-list-strings.json', import.meta.url),
		'utf8',
	),
);

describe("list number formats match Word's list strings", () => {
	beforeAll(() => loadListNumberFormats());

	it.each(Object.keys(WORD))('%s', (key) => {
		const custom = key.startsWith('custom:') ? key.slice('custom:'.length) : undefined;
		const labels = Object.fromEntries(
			Object.keys(WORD[key]!).map((value) => [
				value,
				custom === undefined
					? formatListNumber(key, Number(value))
					: formatListNumber('custom', Number(value), custom),
			]),
		);
		expect(labels).toEqual(WORD[key]);
	});

	it('covers every ST_NumberFormat value Word draws and the MS-DOCX custom sequences', () => {
		const formats = Object.keys(WORD);
		expect(formats.filter((key) => !key.startsWith('custom:'))).toHaveLength(60);
		for (const sequence of ['001, 002, 003, ...', 'α, β, γ, ...', 'А, Й, К, ...', ''])
			expect(formats).toContain(`custom:${sequence}`);
	});
});
