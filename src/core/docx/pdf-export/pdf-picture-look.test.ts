import { inflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer } from '../layout/index';
import {
	inlineGraphic,
	inlinePicture,
	picXml,
	picturePackage,
} from '../test-support/picture-package';
import { exportDocxPdf } from './export-pdf';
import { cameraBounds } from './pdf-picture-3d';
import { getCameraHomography } from '../../drawingml/camera-homography';

const measurer = createFakeMeasurer();
const RED_BORDER = '<a:ln w="38100"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>';
const CANVAS_URI = 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas';

interface PdfImage {
	space: string;
	samples: Uint8Array;
}

/** The page content and the decoded (Flate) image samples of an exported PDF. */
async function exported(body: string) {
	const { model, media } = await loadDocx(await picturePackage(`<w:p>${body}</w:p>`));
	const { bytes } = await exportDocxPdf(model, { measurer, ...(media ? { media } : {}) });
	const raw = Buffer.from(bytes).toString('latin1');
	const streams: string[] = [];
	const images: PdfImage[] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		const data = bytes.subarray(start, start + length);
		if (!/\/Filter \/FlateDecode/.test(match[1]!)) continue;
		if (/\/Subtype \/Image/.test(match[1]!)) {
			const space = /\/ColorSpace \/(\w+)/.exec(match[1]!)?.[1] ?? '';
			images.push({ space, samples: inflateSync(data) });
		} else if (!/\/Length1/.test(match[1]!)) streams.push(inflateSync(data).toString('latin1'));
	}
	return { content: streams.join('\n'), images };
}

describe('PDF export of picture borders and effects', () => {
	it('reserves the effect extent and strokes the border outside the picture, as Word does', async () => {
		// Word 16: a 3 pt border puts a 120 x 60 pt picture at 75 pt and strokes the rectangle
		// 1.5 pt outside it (73.5 pt), 3 pt wide with round joins.
		const { content } = await exported(
			inlinePicture(RED_BORDER, '', { l: 38100, t: 38100, r: 38100, b: 31750 }),
		);
		expect(content).toContain('160 0 0 -80 100 180 cm\n/Im0 Do');
		expect(content).toContain('1 0 0 RG\n4 w 0 J 1 j [] 0 d\n98 98 164 84 re\nS');
	});

	it('paints a glow behind the picture and a reflection below it', async () => {
		const { content, images } = await exported(
			inlinePicture(
				'<a:effectLst><a:glow rad="101600"><a:srgbClr val="FFC000"/></a:glow><a:reflection blurRad="6350" stA="52000" endA="300" endPos="35000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/></a:effectLst>',
			),
		);
		const draws = [
			...content.matchAll(/([\d.-]+) 0 0 ([\d.-]+) ([\d.-]+) ([\d.-]+) cm\n\/Im\d Do/g),
		];
		// The glow first, grown around the picture; then the reflection, flush below it; then the
		// picture itself.
		expect(draws.map((draw) => draw.slice(1, 5).map(Number))).toEqual([
			[192, expect.closeTo(-112.59, 1), 80, expect.closeTo(192.59, 1)],
			[160, -80, 96, 256],
			[160, -80, 96, 176],
		]);
		const glow = images.find((image) => image.space === 'DeviceRGB');
		expect([...(glow?.samples.subarray(0, 3) ?? [])]).toEqual([255, 192, 0]);
	});

	it('draws an inner shadow over the picture, clipped to it', async () => {
		// Word 16 draws it as an image over the picture; ours is a blurred mask in the same place.
		const { content } = await exported(
			inlinePicture(
				'<a:effectLst><a:innerShdw blurRad="63500" dist="50800" dir="13500000"><a:prstClr val="black"><a:alpha val="50000"/></a:prstClr></a:innerShdw></a:effectLst>',
			),
		);
		const picture = content.indexOf('160 0 0 -80 96 176 cm\n/Im0 Do');
		const shadow = content.indexOf('96 96 160 80 re\nW n', picture + 1);
		expect(picture).toBeGreaterThan(-1);
		expect(shadow).toBeGreaterThan(picture);
		expect(content.slice(shadow)).toMatch(/\/Im1 Do/);
	});

	it('shades a bevel into the picture and warps it through a turned camera', async () => {
		// Word 16 rasterises both; the box of perspectiveRelaxed's picture spans the camera's
		// measured corners (Word: 126.7 x 54.1 pt for this 120 x 60 pt picture).
		const plain = await exported(inlinePicture());
		const bevelled = await exported(
			inlinePicture(
				'<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d><a:bevelT w="254000" h="254000"/></a:sp3d>',
			),
		);
		const samples = (result: typeof plain) =>
			[...result.images].sort((a, b) => b.samples.length - a.samples.length)[0]!.samples;
		expect(samples(bevelled)).not.toEqual(samples(plain));
		const turned = await exported(
			inlinePicture(
				'<a:scene3d><a:camera prst="perspectiveRelaxed"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>',
			),
		);
		const [, width, height, x, bottom] =
			/([\d.-]+) 0 0 -([\d.-]+) ([\d.-]+) ([\d.-]+) cm\n\/Im\d Do/
				.exec(turned.content)!
				.map(Number);
		const bounds = cameraBounds(getCameraHomography('perspectiveRelaxed')!);
		expect(width).toBeCloseTo(bounds.width * 160, 3);
		expect(height).toBeCloseTo(bounds.height * 80, 3);
		expect(x).toBeCloseTo(96 + bounds.x * 160, 3);
		expect(bottom).toBeCloseTo(96 + (bounds.y + bounds.height) * 80, 3);
		// Word 16's own box: 126.7 x 54.1 pt; ours is within 1.5 pt of it.
		expect(Math.abs((width! * 3) / 4 - 126.72)).toBeLessThan(1.5);
	});

	it('bakes grayscale into the picture samples', async () => {
		const { images } = await exported(inlinePicture('', '<a:grayscl/>'));
		const picture = images.find((image) => image.samples.length >= 8 * 4);
		expect(picture).toBeDefined();
		const samples = picture!.samples;
		if (picture!.space === 'DeviceRGB')
			for (let index = 0; index < samples.length; index += 3)
				expect(new Set(samples.subarray(index, index + 3)).size).toBe(1);
		else expect(picture!.space).toBe('DeviceGray');
	});

	it('draws a drawing canvas: its background and the picture on it', async () => {
		const { content, images } = await exported(
			inlineGraphic(
				CANVAS_URI,
				'<wpc:wpc><wpc:bg><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></wpc:bg><wpc:whole/>' +
					picXml().replace('<a:off x="0" y="0"/>', '<a:off x="254000" y="254000"/>') +
					'</wpc:wpc>',
			),
		);
		expect(content).toContain('0 1 0 rg\n0 0 m\n300 0 l\n300 160 l\n0 160 l\nh\nf');
		expect(content).toContain('1 0 0 1 26.67 26.67 cm');
		expect(content).toContain('/Im0 Do');
		expect(images).toHaveLength(1);
	});
});

describe('PDF export of a picture fill rectangle', () => {
	it('stretches the picture into its a:fillRect inside the frame', async () => {
		// Inset by a quarter on the left and right: the 160 px frame shows the picture 80 px wide.
		const { content } = await exported(
			inlinePicture().replace('<a:fillRect/>', '<a:fillRect l="25000" r="25000"/>'),
		);
		expect(content).toContain('96 96 160 80 re\nW n\n80 0 0 -80 136 176 cm\n/Im0 Do');
	});
});
