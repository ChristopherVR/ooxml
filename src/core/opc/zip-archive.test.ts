import JSZip from 'jszip';
import { deflateSync, unzipSync } from 'fflate';
import { describe, expect, it, vi } from 'vitest';
import { inspectZipHeaders } from './zip-headers';
import { ZipLimitError, openZip } from './zip-limits';
import {
	CompressedPartMemo,
	crc32,
	indexZipArchive,
	inflateZipEntry,
	writeZipIncremental,
	writeZipIncrementalSync,
} from './zip-archive';

const enc = new TextEncoder();
const dec = new TextDecoder();

/** Builds a minimal valid single-entry ZIP that uses a trailing data descriptor (bit 3 set). */
function buildDataDescriptorZip(name: string, content: string): Uint8Array {
	const nameBytes = enc.encode(name);
	const raw = enc.encode(content);
	const comp = deflateSync(raw, { level: 6 });
	const sum = crc32(raw);
	const localLen = 30 + nameBytes.length;
	const descLen = 16; // 4-byte signature + crc + comp + size
	const cdOffset = localLen + comp.length + descLen;
	const cdLen = 46 + nameBytes.length;
	const out = new Uint8Array(cdOffset + cdLen + 22);
	const v = new DataView(out.buffer);
	// Local file header with bit 3 (0x0008) set and zeroed crc/sizes.
	v.setUint32(0, 0x04034b50, true);
	v.setUint16(4, 20, true);
	v.setUint16(6, 0x0808, true);
	v.setUint16(8, 8, true);
	v.setUint16(10, 0, true);
	v.setUint16(12, 0x0021, true);
	v.setUint32(14, 0, true);
	v.setUint32(18, 0, true);
	v.setUint32(22, 0, true);
	v.setUint16(26, nameBytes.length, true);
	v.setUint16(28, 0, true);
	out.set(nameBytes, 30);
	out.set(comp, localLen);
	const descOff = localLen + comp.length;
	v.setUint32(descOff, 0x08074b50, true);
	v.setUint32(descOff + 4, sum, true);
	v.setUint32(descOff + 8, comp.length, true);
	v.setUint32(descOff + 12, raw.length, true);
	// Central directory header with real crc/sizes and bit 3 set.
	v.setUint32(cdOffset, 0x02014b50, true);
	v.setUint16(cdOffset + 4, 20, true);
	v.setUint16(cdOffset + 6, 20, true);
	v.setUint16(cdOffset + 8, 0x0808, true);
	v.setUint16(cdOffset + 10, 8, true);
	v.setUint16(cdOffset + 12, 0, true);
	v.setUint16(cdOffset + 14, 0x0021, true);
	v.setUint32(cdOffset + 16, sum, true);
	v.setUint32(cdOffset + 20, comp.length, true);
	v.setUint32(cdOffset + 24, raw.length, true);
	v.setUint16(cdOffset + 28, nameBytes.length, true);
	v.setUint32(cdOffset + 42, 0, true);
	out.set(nameBytes, cdOffset + 46);
	// EOCD.
	const eocd = cdOffset + cdLen;
	v.setUint32(eocd, 0x06054b50, true);
	v.setUint16(eocd + 8, 1, true);
	v.setUint16(eocd + 10, 1, true);
	v.setUint32(eocd + 12, cdLen, true);
	v.setUint32(eocd + 16, cdOffset, true);
	return out;
}

describe('zip-archive', () => {
	it.each(['STORE', 'DEFLATE'] as const)(
		'reads %s fields from a nonzero-offset archive view',
		async (compression) => {
			const path = 'word/document.xml';
			const body = '<document>Hello from a ZIP view.</document>';
			const archive = new JSZip();
			archive.file(path, body);
			const bytes = await archive.generateAsync({ type: 'uint8array', compression });
			const backing = new Uint8Array(bytes.length + 9).fill(0xab);
			backing.set(bytes, 3);
			const view = backing.subarray(3, 3 + bytes.length);
			const indexed = indexZipArchive(view)!.entries.get(path)!;
			const inspected = inspectZipHeaders(
				view,
				{ maxEntries: 10, maxEntryBytes: 1000, maxTotalBytes: 1000 },
				(_code, message) => {
					throw new Error(message);
				},
			).get(path)!;
			expect(indexed.method).toBe(compression === 'STORE' ? 0 : 8);
			expect(inspected.method).toBe(indexed.method);
			expect(inspected.size).toBe(body.length);
			expect(inspected.crc).toBe(crc32(enc.encode(body)));
			expect(await inflateZipEntry(indexed)).toEqual(enc.encode(body));
		},
	);

	it('computes standard IEEE 802.3 CRC-32 values', () => {
		expect(crc32(new Uint8Array(0))).toBe(0x00000000);
		expect(crc32(enc.encode('123456789'))).toBe(0xcbf43926);
		expect(crc32(enc.encode('hello world'))).toBe(0x0d4a1185);
	});

	it('round-trips via JSZip, fflate.unzipSync, and inspectZipHeaders with verbatim passthrough', async () => {
		const initial = new JSZip();
		const xmlA = '<root><item>alpha beta gamma</item></root>'.repeat(20);
		const xmlB = '<slide><title>Untouched Slide</title></slide>'.repeat(15);
		const png = new Uint8Array(4096);
		for (let i = 0; i < png.length; i++) png[i] = (i * 37 + 13) & 0xff;
		initial.file('word/document.xml', xmlA, {
			createFolders: false,
			compression: 'DEFLATE',
			compressionOptions: { level: 9 },
		});
		initial.file('ppt/slides/slide1.xml', xmlB, {
			createFolders: false,
			compression: 'DEFLATE',
			compressionOptions: { level: 9 },
		});
		initial.file('word/media/image1.png', png, { createFolders: false, compression: 'STORE' });
		const baseBytes = await initial.generateAsync({ type: 'uint8array' });

		const index = indexZipArchive(baseBytes);
		expect(index).not.toBeNull();
		expect(index!.order).toEqual([
			'word/document.xml',
			'ppt/slides/slide1.xml',
			'word/media/image1.png',
		]);

		const untouchedBefore = index!.entries.get('ppt/slides/slide1.xml')!;
		expect(dec.decode(inflateZipEntry(untouchedBefore, { verifyCrc: true }))).toBe(xmlB);

		const updates = new Map<string, Uint8Array | string>([
			['word/document.xml', '<root><item>updated</item></root>'],
			['word/media/added.jpg', new Uint8Array([0xff, 0xd8, 0xff, 0xe0, 1, 2, 3])],
			['custom/raw.bin', new Uint8Array([9, 8, 7, 6])],
		]);
		const deletes = new Set(['word/media/image1.png']);
		const nextBytes = await writeZipIncremental(index, updates, deletes, {
			extraStore: new Set(['custom/raw.bin']),
		});

		// Verify strict header integrity with inspectZipHeaders.
		const headers = inspectZipHeaders(
			nextBytes,
			{ maxEntries: 100, maxEntryBytes: 10_000_000, maxTotalBytes: 10_000_000 },
			(code, msg) => {
				throw new Error(`${code}: ${msg}`);
			},
		);
		expect([...headers.keys()]).toEqual([
			'word/document.xml',
			'ppt/slides/slide1.xml',
			'word/media/added.jpg',
			'custom/raw.bin',
		]);

		// Verify passthrough preserved exact compressed bytes and CRC for untouched entry.
		const nextIndex = indexZipArchive(nextBytes)!;
		const untouchedAfter = nextIndex.entries.get('ppt/slides/slide1.xml')!;
		expect(untouchedAfter.crc).toBe(untouchedBefore.crc);
		expect(untouchedAfter.method).toBe(untouchedBefore.method);
		expect(untouchedAfter.compressedData).toEqual(untouchedBefore.compressedData);

		// Verify STORE for compressed media and extraStore, DEFLATE for XML.
		expect(nextIndex.entries.get('word/media/added.jpg')!.method).toBe(0);
		expect(nextIndex.entries.get('custom/raw.bin')!.method).toBe(0);
		expect(nextIndex.entries.get('word/document.xml')!.method).toBe(8);

		// Verify JSZip (openZip) and fflate.unzipSync both read the result cleanly.
		const reopened = await openZip(nextBytes);
		expect(await reopened.file('word/document.xml')!.async('string')).toBe(
			'<root><item>updated</item></root>',
		);
		expect(await reopened.file('ppt/slides/slide1.xml')!.async('string')).toBe(xmlB);
		expect(reopened.file('word/media/image1.png')).toBeNull();

		const unzipped = unzipSync(nextBytes);
		expect(dec.decode(unzipped['ppt/slides/slide1.xml'])).toBe(xmlB);
		expect(unzipped['word/media/added.jpg']).toEqual(
			new Uint8Array([0xff, 0xd8, 0xff, 0xe0, 1, 2, 3]),
		);
	});

	it('handles data-descriptor input entries and clears bit 3 on passthrough output', async () => {
		const ddZip = buildDataDescriptorZip('xl/workbook.xml', '<workbook><sheets/></workbook>');
		const index = indexZipArchive(ddZip)!;
		const entry = index.entries.get('xl/workbook.xml')!;
		expect(entry.flags & 0x0008).toBe(0x0008);
		expect(dec.decode(inflateZipEntry(entry, { verifyCrc: true }))).toBe(
			'<workbook><sheets/></workbook>',
		);

		const rewritten = writeZipIncrementalSync(index, new Map());
		const rewrittenIndex = indexZipArchive(rewritten)!;
		expect(rewrittenIndex.entries.get('xl/workbook.xml')!.flags & 0x0008).toBe(0);
		// Passes strict inspectZipHeaders and JSZip openZip.
		inspectZipHeaders(
			rewritten,
			{ maxEntries: 10, maxEntryBytes: 100_000, maxTotalBytes: 100_000 },
			(code, msg) => {
				throw new Error(`${code}: ${msg}`);
			},
		);
		const z = await openZip(rewritten);
		expect(await z.file('xl/workbook.xml')!.async('string')).toBe('<workbook><sheets/></workbook>');
	});

	it('stamps deterministic OFFICE_ZIP_DATE and UTF-8 flags for non-ASCII paths', async () => {
		const updates = new Map<string, string>([
			['word/résumé-日本語.xml', '<doc>hello</doc>'],
			['word/ascii.xml', '<doc>world</doc>'],
		]);
		const first = writeZipIncrementalSync(null, updates);
		const second = writeZipIncrementalSync(null, updates);
		expect(first).toEqual(second);

		// Verify DOS date = 0x0021 (1980-01-01) and DOS time = 0x0000 in local header.
		const view = new DataView(first.buffer, first.byteOffset, first.byteLength);
		expect(view.getUint16(10, true)).toBe(0x0000);
		expect(view.getUint16(12, true)).toBe(0x0021);

		const idx = indexZipArchive(first)!;
		expect(idx.entries.get('word/résumé-日本語.xml')!.flags & 0x0800).toBe(0x0800);
		expect(idx.entries.get('word/ascii.xml')!.flags & 0x0800).toBe(0);

		const z = await openZip(first);
		expect(await z.file('word/résumé-日本語.xml')!.async('string')).toBe('<doc>hello</doc>');
	});

	it('enforces ZipLimits, compression ratio, safe part names, and spoofed-header DEFLATE bombs', () => {
		// Build a highly compressible entry (100 KiB of zeros).
		const zeros = new Uint8Array(100_000);
		const archive = writeZipIncrementalSync(null, new Map([['big.xml', zeros]]), undefined, {
			level: 9,
		});

		expect(() => indexZipArchive(archive, { maxInputBytes: 10 })).toThrow(ZipLimitError);
		expect(() => indexZipArchive(archive, { maxEntries: 0 })).toThrow(ZipLimitError);
		expect(() => indexZipArchive(archive, { maxEntryBytes: 50_000 })).toThrow(ZipLimitError);
		expect(() => indexZipArchive(archive, { maxTotalBytes: 50_000 })).toThrow(ZipLimitError);
		expect(() => indexZipArchive(archive, { maxCompressionRatio: 10 })).toThrow(ZipLimitError);

		// Spoof the declared uncompressed size down to 64 bytes in both local and central headers.
		const spoofed = archive.slice();
		const view = new DataView(spoofed.buffer);
		const origIdx = indexZipArchive(spoofed)!;
		const origEntry = origIdx.entries.get('big.xml')!;
		view.setUint32(origEntry.localHeaderOffset + 22, 64, true);
		const eocdOff = spoofed.length - 22;
		const cdOff = view.getUint32(eocdOff + 16, true);
		view.setUint32(cdOff + 24, 64, true);

		const spoofedIdx = indexZipArchive(spoofed)!;
		expect(() => inflateZipEntry(spoofedIdx.entries.get('big.xml')!)).toThrow(
			expect.objectContaining({ name: 'ZipLimitError', kind: 'declaredSize' }),
		);

		// Verify unsafe path traversal is rejected by indexZipArchive.
		const unsafe = writeZipIncrementalSync(null, new Map([['../evil.xml', '<a/>']]));
		expect(() => indexZipArchive(unsafe)).toThrow(
			expect.objectContaining({ name: 'ZipLimitError', kind: 'partName' }),
		);

		// Verify CRC-32 tampering is caught when verifyCrc is enabled.
		const validZip = writeZipIncrementalSync(null, new Map([['a.xml', '<a/>']]));
		const tampered = validZip.slice();
		const validIdx = indexZipArchive(tampered)!;
		const validEntry = validIdx.entries.get('a.xml')!;
		const tv = new DataView(tampered.buffer);
		tv.setUint32(validEntry.localHeaderOffset + 14, validEntry.crc ^ 1, true);
		const cdStart = tv.getUint32(tampered.length - 6, true);
		tv.setUint32(cdStart + 16, validEntry.crc ^ 1, true);
		const tamperedIdx = indexZipArchive(tampered)!;
		expect(() => inflateZipEntry(tamperedIdx.entries.get('a.xml')!, { verifyCrc: true })).toThrow(
			/CRC-32/,
		);
	});

	it('returns null on ZIP64 markers so callers can fall back to JSZip', () => {
		const archive = writeZipIncrementalSync(null, new Map([['a.xml', '<a/>']]));
		const zip64 = archive.slice();
		const view = new DataView(zip64.buffer);
		const eocd = zip64.length - 22;
		view.setUint16(eocd + 8, 0xffff, true);
		view.setUint16(eocd + 10, 0xffff, true);
		expect(indexZipArchive(zip64)).toBeNull();
	});
});

describe('CompressedPartMemo', () => {
	const big = (seed: number) => `<r>${'cell '.repeat(6000)}${seed}</r>`;

	it('copies the compressed part of an unchanged text part and recompresses a changed one', () => {
		const memo = new CompressedPartMemo();
		const lookup = vi.spyOn(memo, 'lookup');
		const remember = vi.spyOn(memo, 'remember');
		const first = writeZipIncrementalSync(null, new Map([['a.xml', big(1)]]), undefined, {
			compressedParts: memo,
		});
		expect(remember).toHaveBeenCalledTimes(1);
		const again = writeZipIncrementalSync(null, new Map([['a.xml', big(1)]]), undefined, {
			compressedParts: memo,
		});
		expect(lookup.mock.results.at(-1)?.value).toBeDefined();
		expect(remember).toHaveBeenCalledTimes(1);
		expect(again).toEqual(first);
		const changed = writeZipIncrementalSync(null, new Map([['a.xml', big(2)]]), undefined, {
			compressedParts: memo,
		});
		expect(remember).toHaveBeenCalledTimes(2);
		expect(changed).toEqual(
			writeZipIncrementalSync(null, new Map([['a.xml', big(2)]]), undefined, {}),
		);
		const index = indexZipArchive(changed)!;
		expect(new TextDecoder().decode(inflateZipEntry(index.entries.get('a.xml')!))).toBe(big(2));
	});

	it('keeps neither small parts nor more than its byte limit', () => {
		const parts = new Map([
			['small.xml', 'tiny'],
			['one.xml', big(1)],
			['two.xml', big(2)],
		]);
		const hitsOnSecondSave = (memo: CompressedPartMemo) => {
			writeZipIncrementalSync(null, parts, undefined, { compressedParts: memo });
			const lookups = vi.spyOn(memo, 'lookup');
			writeZipIncrementalSync(null, parts, undefined, { compressedParts: memo });
			return lookups.mock.results.filter((r) => r.value !== undefined).length;
		};
		expect(hitsOnSecondSave(new CompressedPartMemo())).toBe(2);
		expect(hitsOnSecondSave(new CompressedPartMemo(40_000, 16_384))).toBeLessThan(2);
	});
});
