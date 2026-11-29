// A character drawn as the missing-glyph box keeps its own Unicode value (#447): Word 16 exports of
// the reporter's documents (`__fixtures__/word-glyph-0`).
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
const symbol = (extra: [number, number][] = []) => ({
	family: 'Symbol',
	data: syntheticTrueType(extra, 0),
});

describe('text extraction of a missing-glyph box (#447)', () => {
	it('gives each Symbol code without a glyph its own CID and Unicode value', async () => {
		const bytes = await exportFixture('missing-glyph-symbol-sym.docx', [
			plain('Times New Roman'),
			symbol([[0xf041, 1]]),
		]);
		const entries = [...(cmaps(bytes).get('Symbol') ?? [])].filter(([, code]) => code !== '0020');
		// Word's PDF: CID 1 is U+F07F and CID 2 is U+F080, each on glyph 0.
		expect(entries.map(([, code]) => code).sort()).toEqual(['f07f', 'f080']);
		expect(new Set(entries.map(([cid]) => cid)).size).toBe(2);
		expect(entries.some(([cid]) => cid === '0000')).toBe(false);
	});

	it('gives a private-use character in Times New Roman its Unicode value', async () => {
		const bytes = await exportFixture('missing-glyph-pua-times.docx', [
			plain('Times New Roman'),
			plain('Calibri'),
		]);
		const codes = [...(cmaps(bytes).get('TimesNewRoman') ?? [])].map(([, code]) => code);
		expect(codes).toContain('f028');
		expect(codes).toContain('f02a');
	});

	it('keeps the Unicode value of a glyph the font has (control)', async () => {
		const bytes = await exportFixture('glyph-present-control.docx', [
			plain('Times New Roman', [[0xa7, 1]]),
			symbol([[0xf061, 1]]),
		]);
		expect([...(cmaps(bytes).get('Symbol') ?? [])].map(([, code]) => code)).toContain('f061');
		expect([...(cmaps(bytes).get('TimesNewRoman') ?? [])].map(([, code]) => code)).toContain(
			'00a7',
		);
	});
});
