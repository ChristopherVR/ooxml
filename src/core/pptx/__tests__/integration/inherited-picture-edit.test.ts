/** A picture of a layout or master that is given another image while a slide is shown. */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import {
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
} from '../../../opc/relationships';
import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PicturePptxElement } from '../../core/types';
import { otherPixel, pixel } from '../helpers/package-collaboration';

const bytesOf = (url: string) =>
	Uint8Array.from(atob(url.slice(url.indexOf(',') + 1)), (char) => char.charCodeAt(0));
const LOGO = 'ppt/media/logo.png';
const PICTURE =
	'<p:pic><p:nvPicPr><p:cNvPr id="900" name="Logo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
	'<p:blipFill><a:blip r:embed="rIdLogo"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
	'<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm>' +
	'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';

/** A deck of two slides whose layouts, one or all, show the same logo. */
async function open(everyLayout = false) {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	data.slides.push(createSlide('Blank').build(), createSlide('Blank').build());
	const zip = await JSZip.loadAsync(await handler.save(data.slides));
	const read = async (path: string) => zip.file(path)!.async('string');
	const slidePart = 'ppt/slides/slide1.xml';
	const layout = [...parseRelationships(await read(relationshipsPartFor(slidePart))).values()].find(
		({ type }) => type.endsWith('/slideLayout'),
	)!;
	const own = resolvePartPath(slidePart, layout.target);
	zip.file(LOGO, bytesOf(pixel));
	const types = await read('[Content_Types].xml');
	if (!/Extension="png"/iu.test(types)) {
		const png = '<Default Extension="png" ContentType="image/png"/>';
		zip.file('[Content_Types].xml', types.replace(/(<Types[^>]*>)/u, `$1${png}`));
	}
	for (const path of Object.keys(zip.files)) {
		if (!/^ppt\/slideLayouts\/[^/]+\.xml$/u.test(path) || (!everyLayout && path !== own)) continue;
		zip.file(path, (await read(path)).replace('</p:spTree>', `${PICTURE}</p:spTree>`));
		const rels = relationshipsPartFor(path);
		const image =
			'<Relationship Id="rIdLogo" Target="../media/logo.png" ' +
			'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"/>';
		zip.file(rels, (await read(rels)).replace('</Relationships>', `${image}</Relationships>`));
	}
	const opened = new PptxHandler();
	const loaded = await opened.load(await zip.generateAsync({ type: 'arraybuffer' }));
	const slide = loaded.slides[0]!;
	const index = slide.elements.findIndex(({ name }) => name === 'Logo');
	const logo = slide.elements[index] as PicturePptxElement;
	expect(logo.id).toMatch(/^layout-/u);
	const show = (element: PicturePptxElement): void => {
		slide.elements = slide.elements.map((own, at) => (at === index ? element : own));
		slide.isDirty = true;
	};
	const save = async () => {
		const saved = await JSZip.loadAsync(await opened.save(loaded.slides));
		const markup = await saved.file(own)!.async('string');
		const ids = [...markup.matchAll(/<p:pic>.*?r:embed="([^"]+)".*?<\/p:pic>/gu)];
		expect(ids).toHaveLength(1);
		const rels = async (part: string) =>
			parseRelationships(await saved.file(relationshipsPartFor(part))!.async('string'));
		const relationship = (await rels(own)).get(ids[0]![1]!)!;
		expect(relationship.type).toMatch(/\/image$/u);
		const onSlide = [...(await rels(slidePart)).values()];
		expect(onSlide.some(({ type }) => type.endsWith('/image'))).toBe(false);
		return {
			picture: await saved.file(resolvePartPath(own, relationship.target))!.async('uint8array'),
			logo: await saved.file(LOGO)?.async('uint8array'),
		};
	};
	return { logo, show, save };
}

describe('an inherited picture with another image', () => {
	it.each([
		['by the editor', { imageDataEdited: true }],
		['by a host', { x: 5 }],
	])('is saved with a relationship of the layout when changed %s', async (_name, fields) => {
		const { logo, show, save } = await open();
		show({ ...logo, imageData: otherPixel, ...fields });
		expect((await save()).picture).toEqual(bytesOf(otherPixel));
	});

	it('leaves the picture of another layout alone when both use one part', async () => {
		const { logo, show, save } = await open(true);
		show({ ...logo, x: 5, imageData: otherPixel });
		const saved = await save();
		expect(saved.picture).toEqual(bytesOf(otherPixel));
		expect(saved.logo).toEqual(bytesOf(pixel));
	});

	it('gets its first image back when the change is undone after a save', async () => {
		const { logo, show, save } = await open();
		show({ ...logo, imageData: otherPixel, imageDataEdited: true });
		await save();
		show({ ...logo, imageData: pixel });
		expect((await save()).picture).toEqual(bytesOf(pixel));
	});
});
