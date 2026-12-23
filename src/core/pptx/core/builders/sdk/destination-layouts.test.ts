import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { PptxData } from '../../../index';
import { PptxHandler } from '../../PptxHandler';
import { importSlidePackage } from './import-slide-package';
import { PresentationBuilder } from './PresentationBuilder';

const WIDE = { width: 12192000, height: 6858000 };
const STANDARD = { width: 9144000, height: 6858000 };

let shapeId = 20;
const placeholder = (attributes: string, frame = '', text = '') =>
	`<p:sp><p:nvSpPr><p:cNvPr id="${++shapeId}" name="${attributes.replaceAll('"', '')}"/><p:cNvSpPr/><p:nvPr><p:ph ${attributes}/></p:nvPr></p:nvSpPr><p:spPr>${frame}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p>${text && `<a:r><a:rPr/><a:t>${text}</a:t></a:r>`}</a:p></p:txBody></p:sp>`;
const frame = (x: number, y: number) =>
	`<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="1905000" cy="952500"/></a:xfrm>`;

interface DeckOptions {
	size?: { width: number; height: number };
	color?: string;
	/** Placeholders added to the Blank layout, and to the slide. */
	layout?: string;
	slide?: string;
	/** Renames the Blank layout. */
	name?: string;
	slides?: number;
}
async function deck(options: DeckOptions = {}): Promise<Uint8Array> {
	const { handler, data, createSlide } = await PresentationBuilder.create({
		...(options.size ?? WIDE),
		theme: { colors: { accent1: options.color ?? '#112233' } },
	});
	data.slides = Array.from({ length: options.slides ?? 1 }, (_, index) =>
		createSlide('Blank')
			.addText(`Slide ${index + 1}`)
			.build(),
	);
	const zip = await JSZip.loadAsync(await handler.save(data.slides));
	handler.dispose();
	const layout = await layoutOf(zip, 'ppt/slides/slide1.xml');
	const edit = async (path: string, change: (xml: string) => string) =>
		zip.file(path, change(await zip.file(path)!.async('string')));
	await edit(layout, (xml) =>
		xml
			.replace('</p:spTree>', `${options.layout ?? ''}</p:spTree>`)
			.replace(/<p:cSld name="[^"]*"/u, `<p:cSld name="${options.name ?? 'Blank'}"`),
	);
	await edit('ppt/slides/slide1.xml', (xml) =>
		xml.replace('</p:spTree>', `${options.slide ?? ''}</p:spTree>`),
	);
	return zip.generateAsync({ type: 'uint8array' });
}
async function layoutOf(zip: JSZip, slide: string): Promise<string> {
	const rels = await zip.file(slide.replace('slides/', 'slides/_rels/') + '.rels')!.async('string');
	return `ppt/${/slideLayouts\/slideLayout\d+\.xml/u.exec(rels)![0]}`;
}
async function load(bytes: Uint8Array): Promise<PptxData> {
	const handler = new PptxHandler();
	try {
		return await handler.load(new Uint8Array(bytes).buffer);
	} finally {
		handler.dispose();
	}
}
const parts = (zip: JSZip) =>
	Object.keys(zip.files).filter((path) =>
		/^ppt\/(?:slideMasters|slideLayouts|theme)\//u.test(path),
	);

describe('slides that take the theme of the deck they join', () => {
	it('use the layout of the same name and bring no master, layout or theme', async () => {
		const destination = await deck();
		const before = await JSZip.loadAsync(destination);
		const result = await importSlidePackage(destination, await deck({ color: '#ABCDEF' }), {
			insertAt: 0,
			useDestinationTheme: true,
		});
		const after = await JSZip.loadAsync(result.bytes);
		expect(parts(after)).toEqual(parts(before));
		for (const path of parts(before).filter((name) => !before.files[name]!.dir))
			expect(await after.file(path)!.async('string')).toBe(
				await before.file(path)!.async('string'),
			);
		expect(await layoutOf(after, result.slidePaths[0]!)).toBe(
			await layoutOf(before, 'ppt/slides/slide1.xml'),
		);

		const handler = new PptxHandler();
		const data = await handler.load(new Uint8Array(result.bytes).buffer);
		const reopened = await load(await handler.save(data.slides));
		handler.dispose();
		expect(reopened.slides).toHaveLength(2);
		expect(reopened.slideMasters).toHaveLength(1);
	});

	it('falls back to the first layout when no name or type matches', async () => {
		const destination = await deck();
		const source = await JSZip.loadAsync(await deck({ name: 'Only here' }));
		const own = await layoutOf(source, 'ppt/slides/slide1.xml');
		const xml = await source.file(own)!.async('string');
		source.file(own, xml.replace(/(<p:sldLayout\b[^>]*?) type="[^"]*"/u, '$1'));
		const result = await importSlidePackage(
			destination,
			await source.generateAsync({ type: 'uint8array' }),
			{ useDestinationTheme: true },
		);
		expect(await layoutOf(await JSZip.loadAsync(result.bytes), result.slidePaths[0]!)).toBe(
			'ppt/slideLayouts/slideLayout1.xml',
		);
	});

	it('fits placeholders to the new layout and keeps the frame of one without a place', async () => {
		const result = await importSlidePackage(
			await deck({
				layout:
					placeholder('type="title"', frame(95250, 95250)) +
					placeholder('type="body" idx="7"', frame(190500, 190500)),
			}),
			await deck({
				layout:
					placeholder('type="ctrTitle"', frame(9525, 9525)) +
					placeholder('type="body" idx="1"', frame(19050, 19050)) +
					placeholder('type="body" idx="2"', frame(952500, 1905000)),
				slide:
					placeholder('type="ctrTitle"', '', 'Heading') +
					placeholder('idx="1"', '', 'First') +
					placeholder('idx="2"', '', 'Second'),
			}),
			{ useDestinationTheme: true },
		);
		const slide = (await load(result.bytes)).slides[1]!;
		const at = (text: string) => {
			const { x, y } = slide.elements.find((item) => 'text' in item && item.text?.endsWith(text))!;
			return [x, y];
		};
		expect(at('Heading')).toEqual([10, 10]);
		expect(at('First')).toEqual([20, 20]);
		expect(at('Second')).toEqual([100, 200]);
	});

	it('does not rescale the layouts it uses when the slide sizes differ', async () => {
		const destination = await deck({
			size: STANDARD,
			layout: placeholder('type="title"', frame(95250, 95250)),
		});
		const before = await JSZip.loadAsync(destination);
		const result = await importSlidePackage(
			destination,
			await deck({ slide: placeholder('type="title"', frame(1905000, 952500), 'Moved') }),
			{ useDestinationTheme: true },
		);
		const after = await JSZip.loadAsync(result.bytes);
		const layout = await layoutOf(after, result.slidePaths[0]!);
		expect(await after.file(layout)!.async('string')).toBe(
			await before.file(layout)!.async('string'),
		);
		const slide = (await load(result.bytes)).slides[1]!;
		const moved = slide.elements.find((item) => 'text' in item && item.text === 'Moved')!;
		expect([moved.x, moved.y]).toEqual([150, 165]);
	});

	it('uses the master of the slide before the inserted ones', async () => {
		const first = await deck();
		const two = await importSlidePackage(first, await deck({ color: '#ABCDEF' }));
		const zip = await JSZip.loadAsync(two.bytes);
		const result = await importSlidePackage(two.bytes, await deck(), {
			insertAt: 2,
			useDestinationTheme: true,
		});
		expect(await layoutOf(await JSZip.loadAsync(result.bytes), result.slidePaths[0]!)).toBe(
			await layoutOf(zip, two.slidePaths[0]!),
		);
	});
});
