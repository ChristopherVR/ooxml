import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { indexZipArchive } from '../../../opc/zip-archive';
import { packageFingerprint } from './package-fingerprint';

const fingerprintOf = (bytes: Uint8Array) => packageFingerprint(indexZipArchive(bytes)!);

describe('packageFingerprint', () => {
	it('names the picture parts, whatever else the package or its directory order holds', async () => {
		const zip = new JSZip();
		zip.file('ppt/slides/slide1.xml', '<a/>');
		zip.file('ppt/media/image1.png', 'one');
		zip.file('ppt/Images/b.JPG', 'two');
		const file = await zip.generateAsync({ type: 'uint8array' });
		const reordered = new JSZip();
		reordered.file('ppt/Images/b.JPG', 'two');
		reordered.file('ppt/slides/slide1.xml', '<b/>');
		reordered.file('ppt/media/image1.png', 'one');
		const same = fingerprintOf(await reordered.generateAsync({ type: 'uint8array' }));
		expect(fingerprintOf(file)).toMatch(/^[0-9a-f]{32}$/u);
		expect(same).toBe(fingerprintOf(file));
		for (const [name, bytes] of [
			['ppt/media/image1.png', 'One'],
			['ppt/media/image2.png', 'three'],
			['ppt/media/IMAGE1.png', 'one'],
		] as const) {
			const changed = await JSZip.loadAsync(file);
			changed.file(name, bytes);
			expect(fingerprintOf(await changed.generateAsync({ type: 'uint8array' }))).not.toBe(same);
		}
	});
});
