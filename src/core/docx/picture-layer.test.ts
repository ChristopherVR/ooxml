import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx, type InlineImage, type Paragraph } from './index';
import { formatPicture } from './picture-format';
import { replacePictureImage } from './picture-change';
import { bakePictureLook } from './picture-look-edit/index';
import { inlinePicture, picturePackage, testPng } from './test-support/picture-package';

const ORIGINAL = 'word/media/image1.png';
const BAKED = 'word/media/baked.png';
const media = (name: string) => new Map([[name, { bytes: testPng(), contentType: 'image/png' }]]);
const imageOf = (loaded: Awaited<ReturnType<typeof loadDocx>>) =>
	(loaded.model.blocks[0] as Paragraph).runs[0]!;
const open = async (bytes?: Uint8Array, ext = '') =>
	loadDocx(
		bytes ??
			(await picturePackage(
				`<w:p>${inlinePicture('', `<a:extLst><a:ext uri="keep-me"/>${ext}</a:extLst>`)}</w:p>`,
			)),
	);
const png = (partName: string) => ({ partName, contentType: 'image/png' });
const settings = {
	removal: {
		left: 0.1,
		top: 0.2,
		right: 0.9,
		bottom: 0.8,
		foregroundMarks: [{ x1: 0.5, y1: 0.5, x2: 0.6, y2: 0.5 }],
		backgroundMarks: [],
	},
	sharpen: 0.25,
	temperature: 5300,
	saturation: 1.33,
	artistic: { name: 'artisticPencilSketch', radius: 40 },
};

async function save(
	loaded: Awaited<ReturnType<typeof loadDocx>>,
	edit: (image: InlineImage) => InlineImage,
	part = BAKED,
) {
	const run = imageOf(loaded);
	run.image = edit(run.image!);
	const bytes = await loaded.save(loaded.model, media(part));
	const zip = await JSZip.loadAsync(bytes);
	return {
		bytes,
		names: Object.keys(zip.files),
		xml: await zip.file('word/document.xml')!.async('string'),
		loaded: await loadDocx(bytes),
	};
}
const bake = (image: InlineImage) => bakePictureLook(image, png(BAKED), png(ORIGINAL), settings);

describe('the untouched image behind a baked picture look', () => {
	it('saves the shown image, the original and the settings, and reads them back', async () => {
		const saved = await save(await open(), bake);
		expect(saved.names).toEqual(expect.arrayContaining([ORIGINAL, BAKED]));
		expect(saved.xml).toContain('uri="keep-me"');
		expect(saved.xml).toContain('<a14:sharpenSoften amount="25000"/>');
		expect(saved.xml).toContain('<a14:artisticPencilSketch pressure="40000"/>');
		const { image } = imageOf(saved.loaded);
		expect(image?.partName).toBe(BAKED);
		expect(image?.pictureFill?.layer).toEqual({ ...settings, ...png(ORIGINAL) });
		expect(saved.loaded.media?.get(ORIGINAL)?.length).toBeGreaterThan(0);
	});

	it('changes the settings of a reopened picture and keeps one layer', async () => {
		const first = await save(await open(), bake);
		const again = await save(
			first.loaded,
			(image) =>
				bakePictureLook(image, png('word/media/baked-2.png'), png(ORIGINAL), { sharpen: -0.5 }),
			'word/media/baked-2.png',
		);
		expect(again.xml.match(/<a14:imgLayer/g)).toHaveLength(1);
		expect(again.xml).not.toContain('artisticPencilSketch');
		expect(again.names).toContain(ORIGINAL);
		expect(again.names).not.toContain(BAKED);
		expect(imageOf(again.loaded).image?.pictureFill?.layer).toEqual({
			sharpen: -0.5,
			...png(ORIGINAL),
		});
	});

	it('puts the original back with Reset Picture and drops the baked image', async () => {
		const first = await save(await open(), bake);
		const reset = await save(first.loaded, (image) => formatPicture(image, { key: 'reset' }));
		expect(imageOf(reset.loaded).image?.partName).toBe(ORIGINAL);
		expect(reset.xml).not.toContain('imgProps');
		expect(reset.xml).toContain('uri="keep-me"');
		expect(reset.names).toContain(ORIGINAL);
		expect(reset.names).not.toContain(BAKED);
	});

	it('forgets the original when Change Picture brings another image', async () => {
		const first = await save(await open(), bake);
		const next = 'word/media/other.png';
		const changed = await save(
			first.loaded,
			(image) =>
				formatPicture(replacePictureImage(image, { ...png(next), widthPx: 8, heightPx: 4 }), {
					key: 'corrections',
					brightness: 0.2,
					contrast: 0,
				}),
			next,
		);
		expect(changed.xml).not.toContain('imgProps');
		expect(changed.names).not.toContain(ORIGINAL);
		expect(changed.xml).toContain('<a:lum bright="20000"');
	});

	it('does not offer a layer whose effects it does not model', async () => {
		const layer = (effect: string) =>
			`<a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}"><a14:imgProps xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><a14:imgLayer r:embed="rId1"><a14:imgEffect>${effect}</a14:imgEffect></a14:imgLayer></a14:imgProps></a:ext>`;
		const read = async (effect: string) =>
			imageOf(await open(undefined, layer(effect))).image?.pictureFill?.layer;
		expect(await read('<a14:saturation sat="200000"/>')).toMatchObject({ saturation: 2 });
		expect(await read('<a14:brightnessContrast bright="20000"/>')).toBeUndefined();
		expect(await read('<a14:saturation sat="1e99"/>')).toBeUndefined();
		expect(await read('<a14:backgroundRemoval t="x"/>')).toBeUndefined();
	});
});
