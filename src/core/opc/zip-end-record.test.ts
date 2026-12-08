import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { locateZipEndRecord } from './zip-end-record';
import { indexZipArchive } from './zip-archive';

describe('locateZipEndRecord', () => {
	it.each([0, 1, 255, 256, 65535])(
		'finds a real ZIP with a %i-byte comment and preserves normal package opening',
		async (length) => {
			const archive = new JSZip();
			archive.file('hello.txt', 'Hello');
			const base = await archive.generateAsync({ type: 'uint8array' });
			const comment = 'a'.repeat(length);
			const bytes = await archive.generateAsync({ type: 'uint8array', comment });
			expect(locateZipEndRecord(bytes)).toBe(base.length - 22);
			expect(indexZipArchive(bytes)?.entries.has('hello.txt')).toBe(true);
		},
	);

	it('does not mistake a shorter quoted signature for the record', async () => {
		const archive = new JSZip();
		const comment = 'example: PK\u0005\u0006';
		const bytes = await archive.generateAsync({ type: 'uint8array', comment });
		expect(locateZipEndRecord(bytes)).toBe(0);
		expect(locateZipEndRecord(new TextEncoder().encode('ordinary non-ZIP text'))).toBe(-1);
		expect(locateZipEndRecord(bytes.subarray(0, 21))).toBe(-1);
	});
});
