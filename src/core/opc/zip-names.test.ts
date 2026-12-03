import { deflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { lyingZipOf } from './__fixtures__/lying-zip';
import { findRepeatedEntryName } from './zip-names';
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

describe('repeated zip entry names', () => {
	it('finds an exact repeat that JSZip would collapse to the last entry', () => {
		const bytes = zipWith([
			['word/document.xml', 'FIRST'],
			['word/document.xml', 'SECOND'],
		]);
		expect(findRepeatedEntryName(bytes, 100)).toBe('word/document.xml');
	});

	it('finds names that differ only by ASCII case unless names are case-sensitive', () => {
		const bytes = zipWith([
			['word/document.xml', 'a'],
			['WORD/Document.XML', 'b'],
		]);
		expect(findRepeatedEntryName(bytes, 100)).toBe('WORD/Document.XML');
		expect(findRepeatedEntryName(bytes, 100, true)).toBeUndefined();
	});

	it('treats percent-encoded non-ASCII characters as the character itself', () => {
		const bytes = zipWith([
			['media/café.png', 'a'],
			['media/caf%C3%A9.png', 'b'],
		]);
		expect(findRepeatedEntryName(bytes, 100)).toBe('media/caf%C3%A9.png');
	});

	it('keeps ASCII percent-encoding distinct and accepts an ordinary package', () => {
		const bytes = zipWith([
			['a.xml', '1'],
			['%61.xml', '2'],
			['word/', ''],
			['word/b.xml', '3'],
		]);
		expect(findRepeatedEntryName(bytes, 100)).toBeUndefined();
	});

	it('gives up quietly on input that is not a readable zip or has too many entries', () => {
		expect(findRepeatedEntryName(new Uint8Array(10), 100)).toBeUndefined();
		expect(findRepeatedEntryName(new Uint8Array(200).fill(7), 100)).toBeUndefined();
		const bytes = zipWith([
			['a.xml', '1'],
			['a.xml', '2'],
		]);
		expect(findRepeatedEntryName(bytes, 1)).toBeUndefined();
	});

	it('openZip refuses a repeated part name as a partName violation', async () => {
		const bytes = zipWith([
			['a.xml', 'FIRST'],
			['a.xml', 'SECOND'],
		]);
		await expect(openZip(bytes, { label: 'DOCX' })).rejects.toThrow(
			expect.objectContaining({ name: 'ZipLimitError', kind: 'partName' }),
		);
		await expect(openZip(bytes)).rejects.toBeInstanceOf(ZipLimitError);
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
