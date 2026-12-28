import { describe, expect, it } from 'vitest';
import { decodePng } from '../drawingml/raster-decode';
import { printHtml } from './test-support/pdf-print';

// Two red pixels, saved as a Windows bitmap and an uncompressed RGB TIFF.
const images = {
	bmp: 'Qk0+AAAAAAAAADYAAAAoAAAAAgAAAAEAAAABABgAAAAAAAgAAADEDgAAxA4AAAAAAAAAAAAAAAD/AAD/AAA=',
	tiff: 'SUkqAAgAAAAKAAABBAABAAAAAgAAAAEBBAABAAAAAQAAAAIBAwADAAAAhgAAAAMBAwABAAAAAQAAAAYBAwABAAAAAgAAABEBBAABAAAAjAAAABUBAwABAAAAAwAAABYBBAABAAAAAQAAABcBBAABAAAABgAAABwBAwABAAAAAQAAAAAAAAAIAAgACAD/AAD/AAA=',
};

describe.each(Object.entries(images))('%s in email PDF', (type, data) => {
	const bytes = Uint8Array.from(atob(data), (c) => c.charCodeAt(0));
	const file = {
		name: `logo.${type}`,
		mimeType: `image/${type}`,
		bytes,
		contentId: 'logo',
		inline: true,
	};

	it('prints cid and data pictures and omits the visible file from the attachment list', async () => {
		const { page, result } = await printHtml(
			`<img src="cid:logo" width="40" height="20"><img src="data:image/${type};base64,${data}" width="40" height="20">`,
			{},
			{ attachments: [file] },
		);
		expect(result.report.omitted).toEqual([]);
		expect(result.attachments).toEqual([]);
		expect(page.images).toHaveLength(2);
		for (const image of page.images)
			expect(decodePng(image.data!)?.rgb).toEqual(Uint8Array.of(255, 0, 0, 255, 0, 0));
	});

	it('appends a separate picture page', async () => {
		const { pages } = await printHtml(
			'<p>Body</p>',
			{ appendAttachments: true },
			{ attachments: [{ ...file, inline: false }] },
		);
		expect(pages).toHaveLength(2);
		expect(pages[1]!.images).toHaveLength(1);
	});

	it('keeps a damaged file listed and reports the missing picture', async () => {
		const { result } = await printHtml(
			'<img src="cid:logo" alt="Logo">',
			{},
			{
				attachments: [{ ...file, bytes: bytes.slice(0, 8) }],
			},
		);
		expect(result.attachments).toHaveLength(1);
		expect(result.report.omitted.map((item) => item.kind)).toContain('picture');
	});
});
