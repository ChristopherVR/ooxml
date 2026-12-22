import { expect, it } from 'vitest';
import { encodePng } from '../drawingml/raster-encode';
import { parseEml } from './eml';
import { exportEmailPdf } from './pdf-export';
import { htmlMessage } from './test-support/pdf-print';

const PNG = encodePng(20, 20, new Uint8Array(1200).fill(9));
const listed = async (html: string, bytes = PNG, options = {}) => {
	const { attachments } = await exportEmailPdf(
		htmlMessage(html, {
			attachments: [{ name: 'a.png', mimeType: 'image/png', bytes, contentId: 'c1', inline: true }],
		}),
		options,
	);
	return attachments.length;
};

it('leaves a file off the list only when the page shows its picture', async () => {
	expect(await listed('<img src="cid:c1">')).toBe(0);
	expect(await listed('<img src="CID:C1" width="10">')).toBe(0);
	const back = '<div style="background-image:url(cid:c1);height:90px">x</div>';
	expect(await listed(back)).toBe(0);
	expect(await listed(back, PNG, { backgrounds: false })).toBe(1);
	for (const hidden of [
		'<!-- cid:c1 -->x',
		'<p>cid:c1</p>',
		'<img src="cid:c1" style="display:none">',
		'<img src="cid:c1" width="1" height="1">',
		'<img src="cid:other">',
	])
		expect(await listed(hidden)).toBe(1);
	expect(await listed('<img src="cid:c1">', PNG.subarray(0, 30))).toBe(1);
});

it('does not take a comment for a reference', () => {
	const inline = (html: string) =>
		parseEml(
			new TextEncoder().encode(
				`Subject: S\r\nContent-Type: multipart/related; boundary="b"\r\n\r\n--b\r\nContent-Type: text/html\r\n\r\n${html}\r\n--b\r\nContent-Type: image/png\r\nContent-ID: <c1>\r\n\r\nx\r\n--b--`,
			),
		).attachments[0]!.inline;
	expect(inline('<img src="cid:c1">')).toBe(true);
	expect(inline('a<!-- cid:c1 -->b')).toBe(false);
	expect(inline('a<!-- cid:c1')).toBe(false);
	expect(inline('<!-- a --><img src="cid:c1"><!-- b -->')).toBe(true);
});
