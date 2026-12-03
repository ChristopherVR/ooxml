import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { readZipEntryPrefix } from './zip-entry-prefix';

const payload = Uint8Array.from(
	{ length: 300_000 },
	(_, index) => (index * 31 + (index >> 8)) & 0xff,
);

async function entry(compression: 'DEFLATE' | 'STORE') {
	const zip = new JSZip();
	zip.file('media/clip.bin', payload, { compression });
	const loaded = await JSZip.loadAsync(await zip.generateAsync({ type: 'uint8array' }));
	return loaded.file('media/clip.bin') as JSZip.JSZipObject;
}

describe('readZipEntryPrefix', () => {
	it.each(['DEFLATE', 'STORE'] as const)('returns the first bytes of a %s entry', async (mode) => {
		const prefix = await readZipEntryPrefix(await entry(mode), 1000);
		expect(prefix.length).toBe(1000);
		expect(prefix).toEqual(payload.subarray(0, 1000));
	});

	it('returns the whole entry when it is shorter than the request', async () => {
		const prefix = await readZipEntryPrefix(await entry('DEFLATE'), payload.length + 5000);
		expect(prefix).toEqual(payload);
	});

	it('reads the entry whole when the archive object has no stream', async () => {
		const real = await entry('DEFLATE');
		const bare = { async: real.async.bind(real) } as unknown as JSZip.JSZipObject;
		expect(await readZipEntryPrefix(bare, 64)).toEqual(payload.subarray(0, 64));
	});
});
