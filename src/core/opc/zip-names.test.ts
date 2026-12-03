import { deflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { lyingZipOf } from './__fixtures__/lying-zip';
import { signedSizeZip } from './__fixtures__/signed-offset-zip';
import { oddZipOf, type OddEntry, type OddZipOptions } from './__fixtures__/odd-zip';
import { countCentralRecords, findCollidingName } from './zip-names';
import { openZip, ZipLimitError } from './zip-limits';

/** A zip of entries stored as `name`: `text`, in order; repeated names stay repeated. */
function zipWith(entries: readonly (readonly [string, string])[]): Uint8Array {
	return lyingZipOf(
		entries.map(([name, text]) => ({
			name,
			data: deflateRawSync(Buffer.from(text)),
			declared: Buffer.byteLength(text),
		})),
	);
}

async function refused(bytes: Uint8Array, limits = {}): Promise<boolean> {
	try {
		await openZip(bytes, limits);
		return false;
	} catch (error) {
		return error instanceof ZipLimitError && error.kind === 'partName';
	}
}

const twice: OddEntry[] = [
	{ name: 'a.xml', text: 'FIRST' },
	{ name: 'a.xml', text: 'SECOND' },
];
const layouts: [string, OddZipOptions][] = [
	['plain', {}],
	['prepended data', { prepend: 1 }],
	['a large prepend', { prepend: 5000 }],
	['trailing data beyond the end-record window', { trailing: 70_000 }],
	['a zip64 directory', { zip64: true }],
	['a zip64 directory with prepended data', { zip64: true, prepend: 33 }],
];

describe('repeated zip entry names', () => {
	it.each(layouts)('refuses an exact repeat in a zip with %s', async (_label, options) => {
		expect(await refused(oddZipOf(twice, options))).toBe(true);
	});

	it.each(layouts)('refuses a case collision in a zip with %s', async (_label, options) => {
		const bytes = oddZipOf(
			[
				{ name: 'a.xml', text: '1' },
				{ name: 'A.xml', text: '2' },
			],
			options,
		);
		expect(await refused(bytes)).toBe(true);
		const zip = await openZip(bytes, { caseSensitiveNames: true });
		expect(Object.keys(zip.files).sort()).toEqual(['A.xml', 'a.xml']);
	});

	it.each(layouts)('opens an ordinary package with %s', async (_label, options) => {
		const zip = await openZip(
			oddZipOf(
				[
					{ name: 'a.xml', text: 'one' },
					{ name: 'b.xml', text: 'two' },
				],
				options,
			),
		);
		expect(await zip.file('b.xml')!.async('string')).toBe('two');
	});

	it('refuses two entries that the reader names the same through a Unicode Path field', async () => {
		const bytes = oddZipOf([
			{ name: 'a.xml', text: 'FIRST' },
			{ name: 'b.xml', text: 'SECOND', unicodePath: 'a.xml' },
		]);
		expect(await refused(bytes)).toBe(true);
	});

	it('refuses a Unicode Path name that collides by case', async () => {
		const bytes = oddZipOf([
			{ name: 'a.xml', text: '1' },
			{ name: 'b.xml', text: '2', unicodePath: 'A.xml' },
		]);
		expect(await refused(bytes)).toBe(true);
	});

	it('finds names that differ only by ASCII case unless names are case-sensitive', async () => {
		const bytes = zipWith([
			['word/document.xml', 'a'],
			['WORD/Document.XML', 'b'],
		]);
		expect(await refused(bytes)).toBe(true);
		expect(await refused(bytes, { caseSensitiveNames: true })).toBe(false);
	});

	it('treats percent-encoded non-ASCII characters as the character itself', () => {
		expect(findCollidingName(['media/café.png', 'media/caf%C3%A9.png'], false)).toBe(
			'media/caf%C3%A9.png',
		);
		expect(findCollidingName(['a.xml', '%61.xml', 'word/', 'word/b.xml'], false)).toBeUndefined();
	});

	it('counts the records the reader walks, and gives up on a non-zip', () => {
		expect(countCentralRecords(zipWith([['a', '1']]), 10)).toBe(1);
		expect(countCentralRecords(oddZipOf(twice, { zip64: true, prepend: 9 }), 10)).toBe(2);
		expect(countCentralRecords(new Uint8Array(10), 10)).toBeUndefined();
		expect(countCentralRecords(new Uint8Array(200).fill(7), 10)).toBeUndefined();
		expect(countCentralRecords(oddZipOf(twice), 1)).toBe(1);
	});

	it('locates the directory the way JSZip does when a 32-bit field has its top bit set', async () => {
		const bytes = signedSizeZip();
		expect(countCentralRecords(bytes, 10)).toBe(2);
		expect(await refused(bytes)).toBe(true);
	});

	it('still refuses when the zip64 fields carry high bytes JSZip drops', async () => {
		const bytes = oddZipOf(twice, { zip64: true });
		const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
		let locator = -1;
		let record = -1;
		for (let i = bytes.length - 4; i >= 0; i--) {
			const signature = view.getUint32(i, true);
			if (locator < 0 && signature === 0x07064b50) locator = i;
			if (record < 0 && signature === 0x06064b50) record = i;
		}
		view.setUint32(locator + 12, 1, true);
		view.setUint32(record + 44, 7, true);
		view.setUint32(record + 52, 9, true);
		expect(countCentralRecords(bytes, 10)).toBe(2);
		expect(await refused(bytes)).toBe(true);
	});

	it('openZip keeps names that differ by case apart only when asked to', async () => {
		const bytes = zipWith([
			['Pictures/a.png', 'x'],
			['pictures/A.png', 'y'],
		]);
		await expect(openZip(bytes)).rejects.toBeInstanceOf(ZipLimitError);
		const zip = await openZip(bytes, { caseSensitiveNames: true });
		expect(await zip.file('Pictures/a.png')!.async('string')).toBe('x');
		expect(await zip.file('pictures/A.png')!.async('string')).toBe('y');
	});
});
