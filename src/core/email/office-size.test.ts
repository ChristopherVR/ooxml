import { readFileSync } from 'node:fs';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { checkOfficeSize, OfficeSizeError, type OfficeSizeLimits } from './office-size';

const LIMITS: OfficeSizeLimits = {
	zip: { maxTotalBytes: 1e6, maxEntryBytes: 1e6, maxEntries: 20 },
	elements: 10,
	items: 3,
	names: new Set(['p']),
	characters: 20,
	binary: 600,
	text: true,
};
const fits = (bytes: Uint8Array, limits: Partial<OfficeSizeLimits> = {}) =>
	checkOfficeSize(bytes, { ...LIMITS, ...limits }).then(
		() => true,
		(error: unknown) => {
			if (error instanceof OfficeSizeError) return false;
			throw error;
		},
	);
const zip = (...parts: string[]) =>
	zipSync(Object.fromEntries(parts.map((part, at) => [`${at}.bin`, strToU8(part)])));

describe('checkOfficeSize', () => {
	it('counts the start tags of all parts, whatever they are called', async () => {
		expect(await fits(zip('<w:p/><w:p a="1"></w:p>', ' <p>x</p>'))).toBe(true);
		expect(await fits(zip('<w:p/><w:p a="1"></w:p>', ' <p>x</p><p\n/>'))).toBe(false);
		expect(await fits(zip(`<a>${'<b/>'.repeat(9)}</a>`))).toBe(true);
		expect(await fits(zip(`<a>${'<b/>'.repeat(10)}</a>`))).toBe(false);
		// The names of longer elements do not count as the short one.
		expect(await fits(zip('<w:pPr/><w:pStyle/><w:pict/><w:pos/>'))).toBe(true);
	});

	it('counts text, but not the bytes of a picture, and finds tags behind any start', async () => {
		expect(await fits(zip(`<a>${'x'.repeat(20)}</a>`))).toBe(true);
		expect(await fits(zip(`<a>${'x'.repeat(21)}</a>`))).toBe(false);
		expect(await fits(zip(`\u0089PNG${'x'.repeat(50)}`))).toBe(true);
		// A tolerant reader skips what stands in front of the root element.
		for (const start of ['x', '\u0089PNG\r\n', '\u00a0'])
			expect(await fits(zip(`${start}${'<p/>'.repeat(4)}`))).toBe(false);
	});

	it('reads UTF-16 and markup without a package', async () => {
		const wide = new Uint8Array(Buffer.from(`\ufeff<a>${'<x:p/>'.repeat(4)}</a>`, 'utf16le'));
		expect(await fits(zipSync({ a: wide }))).toBe(false);
		expect(await fits(strToU8('<a><p/><p/></a>'), { text: false })).toBe(true);
		expect(await fits(strToU8('<a><p/><p/><p/><p/></a>'), { text: false })).toBe(false);
	});

	it('reads UTF-16 by its units, whatever the bytes of a prefix look like', async () => {
		const bigEndian = (bytes: Uint8Array) => {
			const swapped = new Uint8Array(bytes.length);
			for (let at = 0; at < bytes.length; at++) swapped[at] = bytes[at ^ 1]!;
			return swapped;
		};
		// Their low bytes are those of ">", a space, "/" and "<".
		for (const prefix of ['\u043e', '\u0420', '\u042f', '\u043c'])
			for (const mark of ['\ufeff', '']) {
				const text = (count: number) =>
					new Uint8Array(Buffer.from(`${mark}<a>${`<${prefix}:p/>`.repeat(count)}</a>`, 'utf16le'));
				for (const order of [(bytes: Uint8Array) => bytes, bigEndian]) {
					expect(await fits(zipSync({ a: order(text(3)) }))).toBe(true);
					expect(await fits(zipSync({ a: order(text(4)) }))).toBe(false);
				}
			}
	});

	it('counts the characters of a text, not its bytes', async () => {
		expect(await fits(zip(`<a>${'\u4e2d'.repeat(20)}</a>`))).toBe(true);
		expect(await fits(zip(`<a>${'\u4e2d'.repeat(21)}</a>`))).toBe(false);
	});

	it('counts RTF paragraphs but not the digits of a picture', async () => {
		expect(await fits(strToU8(`{\\rtf1{\\pict ${'0aF'.repeat(50)}}\\par}`))).toBe(true);
		expect(await fits(strToU8('{\\rtf1\\par\\par\\par\\par}'))).toBe(false);
		expect(await fits(strToU8('{\\rtf1\\pard\\pard\\pard\\pard}'))).toBe(true);
	});

	it('counts the fields of a text table and bounds a binary file by its size', async () => {
		expect(await fits(strToU8('1,2\n3'))).toBe(true);
		expect(await fits(strToU8('1,2\n3,4,5'))).toBe(false);
		const binary = (length: number) => {
			const bytes = new Uint8Array(length);
			bytes.set([0xd0, 0xcf]);
			return bytes;
		};
		expect(await fits(binary(600))).toBe(true);
		expect(await fits(binary(601))).toBe(false);
	});

	it('refuses a package past its byte limit or a damaged one with an error', async () => {
		await expect(fits(zip('<a/>'.padEnd(1_000_001)))).rejects.toThrow();
		await expect(fits(strToU8('PK damaged'))).rejects.toThrow();
	});

	it('lets an ordinary document through', async () => {
		const bytes = new Uint8Array(
			readFileSync(new URL('../docx/__fixtures__/chart.docx', import.meta.url)),
		);
		expect(
			await fits(bytes, {
				zip: { maxTotalBytes: 5e7, maxEntryBytes: 5e7, maxEntries: 500 },
				elements: 60_000,
				items: 2_000,
				characters: 100_000,
			}),
		).toBe(true);
	});
});
