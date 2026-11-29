import { readFile, readdir } from 'node:fs/promises';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxMarkdownConverter } from '../../../converter/PptxMarkdownConverter';
import { SvgExporter } from '../../../converter/SvgExporter';
import { serializePptxToJson } from '../../../converter/json';
import { exportPptxPdf } from '../../../pdf-export';
import { PptxHandler } from '../../PptxHandler';
import type { PptxData, PptxSlideLayout, PptxSlideMaster } from '../../types';

/** Bytes of a committed fixture deck. */
async function fixture(name: string): Promise<ArrayBuffer> {
	const bytes = await readFile(new URL(`../../../__tests__/fixtures/e2e/${name}`, import.meta.url));
	return Uint8Array.from(bytes).buffer;
}

const FIXTURES = new URL('../../../__tests__/fixtures/', import.meta.url);

/** Every committed deck in the fixtures folder and its `e2e` snapshot that opens without a password. */
async function fixtureDecks(): Promise<URL[]> {
	const decks: URL[] = [];
	for (const folder of [FIXTURES, new URL('e2e/', FIXTURES)]) {
		for (const name of (await readdir(folder)).sort()) {
			if (name.endsWith('.pptx') && !name.startsWith('Password_Protected')) {
				decks.push(new URL(name, folder));
			}
		}
	}
	return decks;
}

/** The fields of a master or layout that only View > Slide Master uses, left out of a selected load. */
const MASTER_VIEW_FIELDS = [
	'elements',
	'backgroundColor',
	'backgroundImage',
	'backgroundImageProperties',
] as const;

/** A master or layout without its master-view fields, which must be unset on a selected load. */
function withoutMasterView<T extends PptxSlideMaster | PptxSlideLayout>(
	part: T,
	selected: boolean,
): Partial<T> {
	const rest: Partial<T> = { ...part };
	for (const field of MASTER_VIEW_FIELDS) {
		if (selected) {
			expect(part[field], `${part.path} ${field}`).toBeUndefined();
		}
		delete rest[field];
	}
	return rest;
}

/** A layout theme override, so slide 3's `accent1` box resolves through it. */
const THEME_OVERRIDE_XML =
	'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
	'<a:themeOverride xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
	'<a:clrScheme name="Override"><a:dk1><a:srgbClr val="000000"/></a:dk1>' +
	'<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="000000"/></a:dk2>' +
	'<a:lt2><a:srgbClr val="FFFFFF"/></a:lt2><a:accent1><a:srgbClr val="ABCDEF"/></a:accent1>' +
	'<a:accent2><a:srgbClr val="C0504D"/></a:accent2><a:accent3><a:srgbClr val="9BBB59"/></a:accent3>' +
	'<a:accent4><a:srgbClr val="8064A2"/></a:accent4><a:accent5><a:srgbClr val="4BACC6"/></a:accent5>' +
	'<a:accent6><a:srgbClr val="F79646"/></a:accent6><a:hlink><a:srgbClr val="0000FF"/></a:hlink>' +
	'<a:folHlink><a:srgbClr val="800080"/></a:folHlink></a:clrScheme></a:themeOverride>';

const ACCENT_BOX_WITH_SLIDE_NUMBER =
	'<p:sp><p:nvSpPr><p:cNvPr id="20" name="Accent"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
	'<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="900000"/></a:xfrm>' +
	'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"/>' +
	'</a:solidFill></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p>' +
	'<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:t>‹#›</a:t></a:fld>' +
	'</a:p></p:txBody></p:sp>';

/**
 * Four slides on four layouts, in two sections, each with notes, numbered from 5; slide 3 has a
 * slide number field and its layout a theme override.
 */
async function sampleDeck(): Promise<ArrayBuffer> {
	const { handler, data, createSlide } = await PptxHandler.create({ firstSlideNumber: 5 });
	const layouts = ['Title Slide', 'Title and Content', 'Blank', 'Two Content'];
	data.slides = layouts.map((layout, index) =>
		createSlide(layout)
			.addText(`Slide ${index + 1}`, { x: 40, y: 40, width: 400, height: 60 })
			.setNotes(`Notes ${index + 1}`)
			.build(),
	);
	const first = new PptxHandler();
	const saved = await first.load(Uint8Array.from(await handler.save(data.slides)).buffer);
	const ids = saved.slides.map((slide) => String(slide.slideId));
	const zip = await JSZip.loadAsync(
		await first.save(saved.slides, {
			sections: [
				{ id: '{11111111-1111-4111-8111-111111111111}', name: 'Intro', slideIds: ids.slice(0, 2) },
				{ id: '{22222222-2222-4222-8222-222222222222}', name: 'Body', slideIds: ids.slice(2) },
			],
		}),
	);
	handler.dispose();
	first.dispose();
	const layoutPath = /slideLayout\d+\.xml/u.exec(
		await zip.file('ppt/slides/_rels/slide3.xml.rels')!.async('string'),
	)?.[0];
	const layoutRels = `ppt/slideLayouts/_rels/${layoutPath}.rels`;
	zip.file('ppt/theme/themeOverride1.xml', THEME_OVERRIDE_XML);
	zip.file(
		layoutRels,
		(await zip.file(layoutRels)!.async('string')).replace(
			'</Relationships>',
			'<Relationship Id="rIdOverride" Type="http://schemas.openxmlformats.org/officeDocument/2006/' +
				'relationships/themeOverride" Target="../theme/themeOverride1.xml"/></Relationships>',
		),
	);
	const slide3 = (await zip.file('ppt/slides/slide3.xml')!.async('string')).replace(
		'</p:spTree>',
		`${ACCENT_BOX_WITH_SLIDE_NUMBER}</p:spTree>`,
	);
	zip.file('ppt/slides/slide3.xml', slide3);
	return Uint8Array.from(await zip.generateAsync({ type: 'uint8array' })).buffer;
}

const MARKDOWN = {
	sourceName: 'deck.pptx',
	includeSpeakerNotes: false,
	mediaFolderName: 'media',
	includeMetadata: true,
};

async function load(bytes: ArrayBuffer, options: Parameters<PptxHandler['load']>[1] = {}) {
	const handler = new PptxHandler();
	const data = await handler.load(bytes.slice(0), options);
	return { handler, data };
}

function slideIds(data: PptxData): string[] {
	return data.slides.map((slide) => slide.id);
}

describe('PptxHandler.load slideIndices', () => {
	it('returns the selected slides in deck order, each once, ignoring indices that name none', async () => {
		const bytes = await sampleDeck();
		const full = await load(bytes);
		const ids = slideIds(full.data);
		const cases: Array<[number[], string[]]> = [
			[[0], [ids[0]!]],
			[[2], [ids[2]!]],
			[[3], [ids[3]!]],
			[
				[3, 1, 3, 1],
				[ids[1]!, ids[3]!],
			],
			[[-1, 1.5, 4, 99], []],
			[[], []],
		];
		for (const [slideIndices, expected] of cases) {
			const selected = await load(bytes, { slideIndices });
			expect(slideIds(selected.data), String(slideIndices)).toEqual(expected);
			expect(selected.data.totalSlideCount).toBe(4);
			selected.handler.dispose();
		}
		expect(full.data.totalSlideCount).toBeUndefined();
		full.handler.dispose();
	});

	it('yields no slides for slide 0 of an empty deck', async () => {
		const { handler, data } = await PptxHandler.create();
		data.slides = [];
		const empty = await load(Uint8Array.from(await handler.save(data.slides)).buffer, {
			slideIndices: [0],
		});
		expect(empty.data.slides).toEqual([]);
		expect(empty.data.totalSlideCount).toBe(0);
		handler.dispose();
		empty.handler.dispose();
	});

	it.each([
		['the sample deck', sampleDeck, [0, 1, 2, 3]],
		[
			'a two-master deck',
			() => fixture('Non_Latin_Arabic_RTL_text_11_Slides_7_3_MB_7f135c4f96.pptx'),
			[0, 7],
		],
		['a deck with 111 layouts', () => fixture('solution-explorer.pptx'), [5]],
	])('parses each selected slide of %s as a full load does', async (_name, deck, indices) => {
		const bytes = await deck();
		const full = await load(bytes);
		for (const index of indices) {
			const selected = await load(bytes, { slideIndices: [index] });
			const [slide] = selected.data.slides;
			expect(slide).toEqual(full.data.slides[index]);
			expect(await selected.handler.getTemplateElementsForSlide(slide!.id)).toEqual(
				await full.handler.getTemplateElementsForSlide(slide!.id),
			);
			selected.handler.dispose();
		}
		full.handler.dispose();
	});

	it('returns the deck data, masters and layouts of a full load for every fixture deck', async () => {
		for (const deck of await fixtureDecks()) {
			const bytes = Uint8Array.from(await readFile(deck)).buffer;
			const full = await load(bytes);
			const { slides, slideMasters, layoutOptions, tags: _tags, ...fullDeck } = full.data;
			for (const index of new Set([0, Math.max(0, slides.length - 1)])) {
				const selected = await load(bytes, { slideIndices: [index] });
				const {
					slides: _slides,
					slideMasters: masters = [],
					layoutOptions: options,
					tags: _selectedTags,
					totalSlideCount: _total,
					...deckData
				} = selected.data;
				const name = `${deck.pathname.split('/').pop()} slide ${index}`;
				expect(deckData, name).toEqual(fullDeck);
				const layoutPaths = new Set<string>();
				for (const master of masters) {
					const fullMaster = slideMasters!.find((candidate) => candidate.path === master.path)!;
					const layouts = master.layouts ?? [];
					for (const layout of layouts) layoutPaths.add(layout.path);
					expect(
						{
							...withoutMasterView(master, true),
							layouts: layouts.map((layout) => withoutMasterView(layout, true)),
						},
						name,
					).toEqual({
						...withoutMasterView(fullMaster, false),
						layouts: (fullMaster.layouts ?? [])
							.filter((layout) => layoutPaths.has(layout.path))
							.map((layout) => withoutMasterView(layout, false)),
					});
				}
				expect(options, name).toEqual(
					layoutOptions?.filter((option) => layoutPaths.has(option.path)),
				);
				selected.handler.dispose();
			}
			full.handler.dispose();
		}
	}, 120_000);

	it('keeps the deck identity of a selected slide: number, section, notes and theme override', async () => {
		const { handler, data } = await load(await sampleDeck(), { slideIndices: [2] });
		const [slide] = data.slides;
		expect(slide).toMatchObject({ slideNumber: 3, sectionName: 'Body', notes: 'Notes 3' });
		expect(data.firstSlideNumber).toBe(5);
		const elements = JSON.stringify(slide!.elements);
		expect(elements).toContain('"fieldType":"slidenum"');
		expect(elements.toUpperCase()).toContain('#ABCDEF');
		handler.dispose();
	});

	it('parses only the masters and layouts the selected slides use', async () => {
		const bytes = await fixture('Non_Latin_Arabic_RTL_text_11_Slides_7_3_MB_7f135c4f96.pptx');
		const full = await load(bytes);
		const selected = await load(bytes, { slideIndices: [7] });
		const layoutPath = selected.data.slides[0]!.layoutPath;
		expect(full.data.slideMasters!.length).toBe(2);
		expect(selected.data.slideMasters!.map((master) => master.path)).toEqual([
			'ppt/slideMasters/slideMaster2.xml',
		]);
		expect(selected.data.slideMasters![0]!.layouts!.map((layout) => layout.path)).toEqual([
			layoutPath,
		]);
		expect(selected.data.layoutOptions!.map((option) => option.path)).toEqual([layoutPath]);
		full.handler.dispose();
		selected.handler.dispose();
	});

	it('reports only the selected slides, by deck position, to onSlideLoaded', async () => {
		const seen: Array<[number, number]> = [];
		const { handler } = await load(await sampleDeck(), {
			slideIndices: [3, 1],
			onSlideLoaded: ({ index, total }) => {
				seen.push([index, total]);
			},
		});
		expect(seen).toEqual([
			[1, 4],
			[3, 4],
		]);
		handler.dispose();
	});

	it('rejects a save or whole-deck export, which would drop or misnumber slides, until a full load', async () => {
		const bytes = await sampleDeck();
		const { handler, data } = await load(bytes, { slideIndices: [1] });
		const rejected = 'loaded with slideIndices';
		await expect(handler.save(data.slides)).rejects.toThrow(rejected);
		await expect(handler.saveEncrypted(data.slides, 'secret')).rejects.toThrow(rejected);
		await expect(handler.exportSlides(data.slides, { format: 'svg' })).rejects.toThrow(rejected);
		expect(() => serializePptxToJson(data)).toThrow(rejected);
		await expect(exportPptxPdf(data)).rejects.toThrow(rejected);
		await expect(new PptxMarkdownConverter('', MARKDOWN).convert(data)).rejects.toThrow(rejected);
		expect(() => SvgExporter.exportAll(data)).toThrow(rejected);
		const reloaded = await handler.load(bytes.slice(0));
		await expect(handler.save(reloaded.slides)).resolves.toBeInstanceOf(Uint8Array);
		await expect(exportPptxPdf(reloaded)).resolves.toMatchObject({
			report: { pages: reloaded.slides.length },
		});
		handler.dispose();
	});

	it('bounds maxSlides and maxShapes by the selected slides', async () => {
		const bytes = await sampleDeck();
		const one = await load(bytes, { slideIndices: [2] });
		const shapes = one.data.slides[0]!.elements.filter(
			(element) => !/^(?:layout|master)-/u.test(element.id),
		).length;
		one.handler.dispose();
		const limited = await load(bytes, {
			slideIndices: [2],
			limits: { maxSlides: 1, maxShapes: shapes },
		});
		expect(slideIds(limited.data)).toHaveLength(1);
		limited.handler.dispose();
		await expect(
			new PptxHandler().load(bytes.slice(0), { slideIndices: [0, 2], limits: { maxSlides: 1 } }),
		).rejects.toMatchObject({ code: 'PPTX_LOAD_LIMIT', limit: 'maxSlides', actual: 2 });
		await expect(
			new PptxHandler().load(bytes.slice(0), { limits: { maxShapes: shapes } }),
		).rejects.toMatchObject({ code: 'PPTX_LOAD_LIMIT', limit: 'maxShapes' });
	});
});
