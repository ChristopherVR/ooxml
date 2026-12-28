import { describe, expect, it } from 'vitest';
import { decodeBmp } from '../../drawingml/bmp-inspection';
import { RASTER_IMAGE_LIMITS } from '../../drawingml/raster-image';
import type { Paragraph } from '../model';
import { loadDocument } from './index';

// One row of two one-bit pixels. Index zero is red, index one is blue.
const dib =
	'28000000020000000100000001000100000000000400000000000000000000000000000000000000' +
	'0000ff00ff00000040000000';

describe('RTF device-independent bitmaps', () => {
	it('preserves the palette, pixels and goal size through DOCX save and reload', async () => {
		const rtf = String.raw`{\rtf1\ansi{\pict\dibitmap0\picwgoal600\pichgoal300 ${dib}}\par}`;
		const doc = await loadDocument(new TextEncoder().encode(rtf));
		const reopened = await loadDocument(await doc.save());
		const image = (reopened.model.blocks[0] as Paragraph).runs.find((run) => run.image)?.image;
		expect(image).toMatchObject({ contentType: 'image/bmp', widthPx: 40, heightPx: 20 });
		const bmp = reopened.media!.get(image!.partName)!;
		expect(decodeBmp(bmp, RASTER_IMAGE_LIMITS)?.rgb).toEqual(Uint8Array.of(255, 0, 0, 0, 0, 255));
	});

	it.each([dib.slice(0, -2), dib.slice(0, 64) + 'ffffffff' + dib.slice(72)])(
		'reports missing pixels or an impossible palette',
		async (data) => {
			const rtf = String.raw`{\rtf1\ansi a{\pict\dibitmap0 ${data}}b\par}`;
			const doc = await loadDocument(new TextEncoder().encode(rtf));
			expect(doc.model.warnings).toContain('An unsupported RTF picture was skipped.');
			expect((doc.model.blocks[0] as Paragraph).runs.some((run) => run.image)).toBe(false);
		},
	);
});
