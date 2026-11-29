// The characters of the `w:hAnsi` range are drawn with the run's `w:hAnsi` font (#448): Word 16 exports
// of the reporter's documents (`__fixtures__/word-glyph-0`).
import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import { exportDocxPdf } from './export-pdf';

const fixture = (name: string) =>
	new Uint8Array(readFileSync(new URL(`./__fixtures__/word-glyph-0/${name}`, import.meta.url)));

/** The ToUnicode CMap of each embedded font of a PDF, by the family in its name: `cid -> code`. */
function cmaps(bytes: Uint8Array): Map<string, Map<string, string>> {
	const raw = Buffer.from(bytes).toString('latin1');
	const streams = new Map<string, string>();
	for (const match of raw.matchAll(/(\d+) 0 obj\n<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[2]!)?.[1]);
		if (/\/FlateDecode/.test(match[2]!) && !/\/Length1/.test(match[2]!))
			streams.set(match[1]!, inflateSync(bytes.subarray(start, start + length)).toString('latin1'));
	}
	const result = new Map<string, Map<string, string>>();
	for (const font of raw.matchAll(
		/\/BaseFont \/\w+\+(\w+) \/Encoding[^>]*\/ToUnicode (\d+) 0 R/g,
	)) {
		const map = new Map<string, string>();
		for (const entry of (streams.get(font[2]!) ?? '').matchAll(/<([0-9a-f]{4})> <([0-9a-f]{4})>/g))
			map.set(entry[1]!, entry[2]!);
		result.set(font[1]!, map);
	}
	return result;
}

async function exportFixture(name: string, fonts: { family: string; data: Uint8Array }[]) {
	const { model } = await loadDocx(fixture(name));
	const { bytes } = await exportDocxPdf(model, { fonts });
	return bytes;
}

const plain = (family: string, extra: [number, number][] = []) => ({
	family,
	data: syntheticTrueType(extra),
});

describe('the w:hAnsi font of a run (#448)', () => {
	it('draws a private-use character with the hAnsi font of the run, not the ascii one', async () => {
		const bytes = await exportFixture('missing-glyph-hansi-cambria.docx', [
			plain('Times New Roman'),
			plain('Cambria'),
		]);
		const fonts = cmaps(bytes);
		expect([...(fonts.get('Cambria') ?? [])].map(([, code]) => code)).toContain('f028');
		expect([...(fonts.get('TimesNewRoman') ?? [])].map(([, code]) => code)).not.toContain('f028');
	});

	it('draws U+00E9 with the hAnsi font of the run', async () => {
		const bytes = await exportFixture('hansi-latin1-cambria.docx', [
			plain('Times New Roman', [[0xe9, 2]]),
			plain('Cambria', [[0xe9, 1]]),
		]);
		const fonts = cmaps(bytes);
		expect([...(fonts.get('Cambria') ?? [])].map(([, code]) => code)).toContain('00e9');
		expect([...(fonts.get('TimesNewRoman') ?? [])].map(([, code]) => code)).not.toContain('00e9');
	});

	it('draws it with the one font of a run whose ascii and hAnsi fonts agree (control)', async () => {
		const bytes = await exportFixture('missing-glyph-times-control.docx', [
			plain('Times New Roman'),
			plain('Cambria'),
		]);
		const fonts = cmaps(bytes);
		expect([...(fonts.get('TimesNewRoman') ?? [])].map(([, code]) => code)).toContain('f028');
		expect(fonts.has('Cambria')).toBe(false);
	});
});

describe('a run that names an ASCII font alone (inherited hAnsi font)', () => {
	// Word 16 draws U+00E9 in the hAnsi font the document defaults give (Arial through
	// `w:hAnsiTheme="minorHAnsi"`, Georgia as a literal) while the ASCII text keeps the run's font.
	const fonts = () => [
		plain('Times New Roman', [[0xe9, 2]]),
		plain('Arial', [[0xe9, 1]]),
		plain('Georgia', [[0xe9, 1]]),
	];
	const codes = (bytes: Uint8Array, family: string) =>
		[...(cmaps(bytes).get(family) ?? [])].map(([, code]) => code);

	it('draws the hAnsi range with the theme font the document defaults inherit', async () => {
		const bytes = await exportFixture('ascii-only-theme.docx', fonts());
		expect(codes(bytes, 'Arial')).toContain('00e9');
		expect(codes(bytes, 'TimesNewRoman')).not.toContain('00e9');
	});

	it('draws the hAnsi range with the literal font the document defaults inherit', async () => {
		const bytes = await exportFixture('ascii-only-literal.docx', fonts());
		expect(codes(bytes, 'Georgia')).toContain('00e9');
		expect(codes(bytes, 'TimesNewRoman')).not.toContain('00e9');
	});
});
