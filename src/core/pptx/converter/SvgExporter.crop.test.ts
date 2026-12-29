import { readFile } from 'node:fs/promises';

import JSZip from 'jszip';
import { encodePng } from '../../drawingml/raster-encode';
import { PresentationBuilder } from '../core/builders/sdk/PresentationBuilder';
import { at, must } from '../test-support/access';
import { describe, expect, it } from 'vitest';

import { handleExportSvg } from '../cli/commands';
import type { ImagePptxElement, PicturePptxElement } from '../core/types/elements';
import { SvgExporter } from './SvgExporter';

const imageData = 'data:image/png;base64,iVBOR';

function exportImage(overrides: Partial<ImagePptxElement | PicturePptxElement> = {}): string {
	return SvgExporter.exportSlide(
		{
			id: 'slide1',
			rId: 'rId1',
			slideNumber: 1,
			elements: [
				{
					type: 'image',
					id: 'picture1',
					x: 10,
					y: 10,
					width: 200,
					height: 100,
					imageData,
					...overrides,
				},
			],
		},
		220,
		120,
	);
}

async function savedPictureBackground(placement: string, crop = false, bmp?: Uint8Array) {
	const seed = await PresentationBuilder.create();
	seed.data.slides.push(seed.createSlide('Blank').build());
	const zip = await JSZip.loadAsync(await seed.handler.save(seed.data.slides));
	const ext = bmp ? 'bmp' : 'png';
	const path = 'ppt/slides/slide1.xml';
	const relsPath = 'ppt/slides/_rels/slide1.xml.rels';
	const slide = await must(zip.file(path)).async('string');
	const rels = await must(zip.file(relsPath)).async('string');
	const types = await must(zip.file('[Content_Types].xml')).async('string');
	const background =
		'<p:bg><p:bgPr><a:blipFill><a:blip r:embed="rIdTestBackground"><a:alphaModFix amt="60000"/></a:blip>' +
		`${crop ? '<a:srcRect r="50000"/>' : ''}${placement}</a:blipFill></p:bgPr></p:bg>`;
	const withoutBackground = slide.replace(/<p:bg>[\s\S]*?<\/p:bg>/u, '');
	zip.file(path, withoutBackground.replace(/<p:cSld([^>]*)>/u, `<p:cSld$1>${background}`));
	zip.file(
		relsPath,
		rels.replace(
			'</Relationships>',
			`<Relationship Id="rIdTestBackground" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/test-background.${ext}"/></Relationships>`,
		),
	);
	if (!types.includes(`Extension="${ext}"`)) {
		zip.file(
			'[Content_Types].xml',
			types.replace('</Types>', `<Default Extension="${ext}" ContentType="image/${ext}"/></Types>`),
		);
	}
	zip.file(
		`ppt/media/test-background.${ext}`,
		bmp ?? encodePng(3, 1, Uint8Array.of(255, 0, 0, 0, 255, 0, 0, 0, 255)),
	);

	return zip.generateAsync({ type: 'uint8array' });
}

describe('SVG picture source crop', () => {
	it.each(['image', 'picture'] as const)('clips the source for a %s element', (type) => {
		const svg = exportImage({ type, cropRight: 0.5 });
		expect(svg).toContain('width="200" height="100" viewBox="0 0 100 100"');
		expect(svg).toContain('preserveAspectRatio="none" overflow="hidden"><image');
	});

	it('applies both axes while retaining the destination frame', () => {
		const svg = exportImage({ cropLeft: 0.25, cropTop: 0.1, cropRight: 0.25, cropBottom: 0.2 });
		expect(svg).toContain('viewBox="50 10 100 70"');
		expect(svg).toContain('overflow="hidden"');
	});

	it('preserves padding from negative source insets', () => {
		const svg = exportImage({ cropLeft: -0.5, cropRight: -0.5 });
		expect(svg).toContain('viewBox="-100 0 400 100"');
	});

	it('leaves uncropped output unchanged', () => {
		expect(exportImage({ cropLeft: 0, cropTop: 0, cropRight: 0, cropBottom: 0 })).toBe(
			exportImage(),
		);
	});

	it.each([
		{ cropLeft: Number.NaN },
		{ cropTop: Number.POSITIVE_INFINITY },
		{ cropRight: 1 },
		{ cropTop: 0.6, cropBottom: 0.6 },
	])('falls back to the image for invalid crop geometry %j', (crop) => {
		expect(exportImage(crop)).toBe(exportImage());
	});

	it('retains rotation, flips and image effects around a crop', () => {
		const overrides = { rotation: 30, flipHorizontal: true, imageEffects: { grayscale: true } };
		const plain = exportImage(overrides);
		const cropped = exportImage({ ...overrides, cropRight: 0.5 });
		expect(cropped).toContain('viewBox="0 0 100 100"');
		expect(cropped.match(/<g transform="[^"]*"/g)).toStrictEqual(
			plain.match(/<g transform="[^"]*"/g),
		);
		expect(cropped.match(/<filter[^>]*>.*?<\/filter>/g)).toStrictEqual(
			plain.match(/<filter[^>]*>.*?<\/filter>/g),
		);
		expect(cropped).toContain('filter="url(#');
	});

	it('keeps the crop when the public CLI exports a saved PPTX', async () => {
		const bytes = await readFile(
			new URL('../__tests__/fixtures/svg-picture-crop.pptx', import.meta.url),
		);
		const { svgs } = await handleExportSvg(bytes);
		expect(svgs).toHaveLength(1);
		expect(svgs[0]).toContain('viewBox="0 0 330 396"');
		expect(svgs[0]).toContain('data:image/png;base64,');
	});

	it.each([{ tileScaleX: 1 }, { fillRectLeft: 0.75, fillRectRight: 0.5 }])(
		'keeps the fallback for tiles or invalid stretch bounds %j',
		(placement) => {
			const slide = {
				id: 'slide1',
				rId: 'rId1',
				slideNumber: 1,
				elements: [],
				backgroundImage: imageData,
			};
			const fallback = SvgExporter.exportSlide(slide, 200, 100);
			expect(
				SvgExporter.exportSlide(
					{ ...slide, backgroundImageProperties: { cropRight: 0.5, ...placement } },
					200,
					100,
				),
			).toBe(fallback);
		},
	);
	it.each([
		{ fill: '', crop: true, left: 0, top: 0, w: 1, h: 1, stretch: true },
		{ fill: '', crop: false, left: 0, top: 0, w: 1, h: 1, stretch: true },
		{ fill: '', crop: false, left: 0, top: 0, w: 1, h: 1, stretch: false },
		{
			fill: ' l="25000" t="25000" r="25000"',
			crop: true,
			left: 0.25,
			top: 0.25,
			w: 0.5,
			h: 0.75,
			stretch: true,
		},
		{
			fill: ' l="-25000" t="25000"',
			crop: false,
			left: -0.25,
			top: 0.25,
			w: 1.25,
			h: 0.75,
			stretch: true,
		},
	])(
		'maps authored background source and destination bounds in public SVG output ($fill $crop $stretch)',
		async ({ fill, crop, left, top, w, h, stretch }) => {
			const placement = stretch ? `<a:stretch><a:fillRect${fill}/></a:stretch>` : '';
			const { svgs } = await handleExportSvg(await savedPictureBackground(placement, crop));
			expect(svgs).toHaveLength(1);
			const svg = at(svgs, 0);
			const [size] = svg.matchAll(/<svg[^>]*viewBox="0 0 ([\d.]+) ([\d.]+)"/gu);
			const [, width, height] = must(size);
			const destWidth = Number(width) * w;
			const destHeight = Number(height) * h;
			if (fill) {
				expect(svg).toContain(
					`<svg width="${width}" height="${height}" overflow="hidden"><g transform="translate(${Number(width) * left} ${Number(height) * top})">`,
				);
			}
			if (crop) expect(svg).toContain(`viewBox="0 0 ${destWidth / 2} ${destHeight}"`);
			expect(svg).toContain(`<image width="${destWidth}" height="${destHeight}"`);
			expect(svg).toContain(
				`opacity="0.6" preserveAspectRatio="${stretch ? 'none' : 'xMidYMid slice'}" href="data:image/png;base64,`,
			);
		},
	);

	it.each([
		[{ tileScaleX: 2 }, 6, 1],
		[{ tileScaleY: 2 }, 3, 2],
	] as const)(
		'defaults omitted tile settings for %j',
		(backgroundImageProperties, width, height) => {
			const png = encodePng(3, 1, Uint8Array.of(255, 0, 0, 0, 255, 0, 0, 0, 255));
			const svg = SvgExporter.exportSlide(
				{
					id: 'slide1',
					rId: 'rId1',
					slideNumber: 1,
					elements: [],
					backgroundImage: `data:image/png;base64,${Buffer.from(png).toString('base64')}`,
					backgroundImageProperties,
				},
				200,
				100,
			);

			expect(svg).toContain(
				`x="0" y="0" width="${width}" height="${height}" patternUnits="userSpaceOnUse"`,
			);
			expect(svg.match(/<use /gu)).toHaveLength(1);
		},
	);

	// 3 × 2 uncompressed 24-bit Windows bitmap.
	// The bitmap states 3780 pixels per metre (96.012 per inch), which PowerPoint takes as it is.
	const bitmap = Buffer.from(
		'Qk1OAAAAAAAAADYAAAAoAAAAAwAAAAIAAAABABgAAAAAABgAAADEDgAAxA4AAAAAAAAAAAAAAAD/AAD/AAD/AAAAAAD/AAD/AAD/AAAA',
		'base64',
	);

	it('tiles a scaled, offset BMP background from the embedded slide part', async () => {
		const deck = await savedPictureBackground(
			'<a:tile sx="200000" sy="300000" tx="19050" ty="9525" algn="tl"/>',
			false,
			bitmap,
		);
		const svg = at((await handleExportSvg(deck)).svgs, 0);
		expect(svg).toContain(
			'x="2" y="1" width="5.999250093738283" height="5.999250093738283" patternUnits="userSpaceOnUse"',
		);
		expect(svg).toContain(`href="data:image/bmp;base64,${bitmap.toString('base64')}"`);
	});

	it('tiles a parameterized BMP background without changing the image href', () => {
		const backgroundImage = `data:image/bmp;name=background.bmp;base64,${bitmap.toString('base64')}`;
		const svg = SvgExporter.exportSlide(
			{
				id: 'slide1',
				rId: 'rId1',
				slideNumber: 1,
				elements: [],
				backgroundImage,
				backgroundImageProperties: { tileScaleX: 2, tileScaleY: 3 },
			},
			200,
			100,
		);
		expect(svg).toContain(
			'width="5.999250093738283" height="5.999250093738283" patternUnits="userSpaceOnUse"',
		);
		expect(svg).toContain(`href="${backgroundImage}"`);
	});

	it('leaves a truncated BMP background on the non-tiled fallback', async () => {
		const deck = await savedPictureBackground(
			'<a:tile sx="100000"/>',
			false,
			bitmap.subarray(0, 54),
		);
		const svg = at((await handleExportSvg(deck)).svgs, 0);
		expect(svg).not.toContain('<pattern');
		expect(svg).toContain('preserveAspectRatio="xMidYMid slice"');
	});

	it.each([false, true])(
		'repeats and mirrors a picture background through the CLI (cropped: %s)',
		async (crop) => {
			const deck = await savedPictureBackground(
				'<a:tile sx="200000" sy="300000" tx="19050" ty="9525" algn="br" flip="xy"/>',
				crop,
			);
			const { svgs } = await handleExportSvg(deck);
			const svg = at(svgs, 0);
			const [size] = svg.matchAll(/<svg[^>]*viewBox="0 0 ([\d.]+) ([\d.]+)"/gu);
			const [, width, height] = must(size);
			expect(svg).toContain(
				`x="${Number(width) - 4}" y="${Number(height) - 2}" width="12" height="6" patternUnits="userSpaceOnUse"`,
			);
			expect(svg).toContain('translate(12 0) scale(-1 1)');
			expect(svg).toContain('translate(0 6) scale(1 -1)');
			expect(svg).toContain('translate(12 6) scale(-1 -1)');
			expect(svg).toContain('<image width="6" height="3" opacity="0.6" preserveAspectRatio="none"');
			if (crop) expect(svg).toContain('viewBox="0 0 3 3"');
		},
	);
});
