/** Tables copied in one file and pasted into another keep the custom table style they use. */
import JSZip from 'jszip';
import { afterEach, describe, expect, it } from 'vitest';

import { ensureContentTypeOverride } from '../../../opc/package';
import {
	buildRelationshipsXml,
	parseRelationships,
	relationshipsPartFor,
} from '../../../opc/relationships';
import { PresentationBuilder } from '../builders/sdk/PresentationBuilder';
import { PptxHandler } from '../PptxHandler';
import type { ParsedTableStyleMap, PptxData, PptxElement, TablePptxElement } from '../types';
import type { HostTableStyles } from './table-styles';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PRESENTATION = 'ppt/presentation.xml';
const STYLES = 'ppt/tableStyles.xml';
const STYLE = '{11111111-2222-3333-4444-555555555555}';
const PNG =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

const handlers: PptxHandler[] = [];
afterEach(() => {
	for (const handler of handlers.splice(0)) handler.dispose();
});

const style = (fill: string) =>
	`<a:tblStyle styleId="${STYLE}" styleName="Brand"><a:wholeTbl><a:tcTxStyle b="on" x="kept"/><a:tcStyle><a:tcBdr/><a:fill>${fill}</a:fill></a:tcStyle></a:wholeTbl></a:tblStyle>`;
const solid = (color: string) => style(`<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`);
const PICTURE = style('<a:blipFill><a:blip r:embed="rId7"/><a:stretch/></a:blipFill>');
const table = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="90" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr><a:tableStyleId>${STYLE}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="914400"/></a:tblGrid><a:tr h="914400"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>Cell</a:t></a:r></a:p></a:txBody><a:tcPr><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:tcPr></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;

type Deck = { handler: PptxHandler; data: PptxData; zip: JSZip };

async function open(bytes: Uint8Array): Promise<Deck> {
	const handler = new PptxHandler();
	handlers.push(handler);
	const data = await handler.load(Uint8Array.from(bytes).buffer);
	return { handler, data, zip: await JSZip.loadAsync(bytes) };
}

/** A deck with one table and these styles; without `styles` there is no part for them. */
async function deck(styles?: string): Promise<Deck> {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	handlers.push(handler);
	const zip = await JSZip.loadAsync(
		await handler.save([createSlide('Blank').addText('Text').build()]),
	);
	data.slides = [];
	const slide = 'ppt/slides/slide1.xml';
	const xml = await zip.file(slide)!.async('string');
	zip.file(slide, xml.replace('</p:spTree>', `${table}</p:spTree>`));
	const name = relationshipsPartFor(PRESENTATION);
	const rels = parseRelationships(await zip.file(name)!.async('string'));
	for (const [id, { type }] of rels) if (type.endsWith('/tableStyles')) rels.delete(id);
	zip.remove(STYLES);
	if (styles !== undefined) {
		const target = 'tableStyles.xml';
		rels.set('rIdStyles', {
			id: 'rIdStyles',
			type: `${REL}/tableStyles`,
			target,
			mode: 'Internal',
		});
		zip.file(
			STYLES,
			`<a:tblStyleLst xmlns:a="${A}" xmlns:r="${REL}" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}">${styles}</a:tblStyleLst>`,
		);
		zip.file(
			relationshipsPartFor(STYLES),
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="${REL}/image" Target="media/brand.png"/></Relationships>`,
		);
		zip.file('ppt/media/brand.png', PNG, { base64: true });
		await ensureContentTypeOverride(zip, 'ppt/media/brand.png', 'image/png');
		await ensureContentTypeOverride(
			zip,
			STYLES,
			'application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml',
		);
	}
	zip.file(name, buildRelationshipsXml(rels));
	return open(await zip.generateAsync({ type: 'uint8array' }));
}

const tableOf = (elements: readonly PptxElement[]) =>
	elements.find((element): element is TablePptxElement => element.type === 'table')!;

async function paste(from: Deck, to: Deck, styles?: HostTableStyles, wrap = false) {
	const copied: PptxElement = tableOf(from.data.slides[0]!.elements);
	const group: PptxElement = {
		type: 'group',
		id: 'g',
		x: 0,
		y: 0,
		width: 10,
		height: 10,
		children: [copied],
	};
	const adopted = await to.handler.adoptElements(
		[wrap ? group : copied],
		from.handler.copySource()!,
		undefined,
		styles,
	);
	const [element] = adopted.elements;
	const own =
		element!.type === 'group' ? tableOf(element!.children) : (element as TablePptxElement);
	return { ...adopted, own, styleId: own.tableData!.tableStyleId! };
}

/** Save as a viewer does: with the styles it had and those that came. */
async function save(to: Deck, elements: readonly PptxElement[], added?: ParsedTableStyleMap) {
	const slides = to.data.slides.map((slide) => ({
		...slide,
		elements: [...slide.elements, ...elements.map((element) => ({ ...element, id: 'pasted' }))],
	}));
	const tableStyles = { ...to.data.tableStyleMap, ...added };
	return open(await to.handler.save(slides, { tableStyles }));
}
const sheet = (saved: Deck) => saved.zip.file(STYLES)!.async('string');

describe('table styles of pasted tables', () => {
	it('brings the style with everything it says', async () => {
		const to = await deck('');
		const { own, tableStyles, leftOut, styleId } = await paste(await deck(solid('AA0000')), to);
		expect(leftOut).toEqual([]);
		expect(styleId).toBe(STYLE);
		expect(tableStyles?.[STYLE]?.wholeTblFill?.color?.toUpperCase()).toBe('#AA0000');
		const saved = await save(to, [own], tableStyles);
		expect(await sheet(saved)).toContain('x="kept"');
		expect(saved.data.tableStyleMap?.[STYLE]?.wholeTblFill).toBeDefined();
	});

	it('never changes the style of the open file that has the same id', async () => {
		const to = await deck(solid('0000BB'));
		const from = await deck(solid('AA0000'));
		const first = await paste(from, to);
		expect(first.styleId).not.toBe(STYLE);
		expect(Object.keys(first.tableStyles!)).toEqual([first.styleId]);
		// The table keeps the fill of its cell: the new id is no edit of the style.
		const saved = await save(to, [first.own], first.tableStyles);
		const styles = saved.data.tableStyleMap!;
		expect(styles[STYLE]?.wholeTblFill?.color?.toUpperCase()).toBe('#0000BB');
		expect(styles[first.styleId]?.wholeTblFill?.color?.toUpperCase()).toBe('#AA0000');
		const slide = await saved.zip.file('ppt/slides/slide1.xml')!.async('string');
		expect(slide).toContain(`<a:tableStyleId>${first.styleId}</a:tableStyleId>`);
		expect(slide.match(/val="123456"/gu)).toHaveLength(2);

		// Again, also after the save: the one that came is used.
		const own = { ...to.data.tableStyleMap, ...first.tableStyles };
		const second = await paste(from, to, { own });
		expect([second.styleId, second.tableStyles]).toEqual([first.styleId, undefined]);
		const third = await paste(from, saved);
		expect([third.styleId, third.tableStyles]).toEqual([first.styleId, undefined]);
	});

	it('shares an equal style, in a group too', async () => {
		const to = await deck(solid('AA0000'));
		const { styleId, tableStyles } = await paste(await deck(solid('AA0000')), to, {}, true);
		expect([styleId, tableStyles]).toEqual([STYLE, undefined]);
	});

	it('brings what was edited in the viewer, and does not mistake an edited style for an equal one', async () => {
		const from = await deck(solid('AA0000'));
		const edited = (color: string, { data }: Deck): ParsedTableStyleMap => ({
			[STYLE]: { ...data.tableStyleMap![STYLE]!, wholeTblFill: { color } as never },
		});
		const to = await deck(solid('AA0000'));
		const result = await paste(from, to, { source: edited('#00CC00', from) });
		expect(result.styleId).not.toBe(STYLE);
		const saved = await save(to, [result.own], result.tableStyles);
		expect(saved.data.tableStyleMap![result.styleId]?.wholeTblFill?.color?.toUpperCase()).toBe(
			'#00CC00',
		);
		const own = await paste(from, to, { own: edited('#00CC00', to) });
		expect(own.styleId).not.toBe(STYLE);
	});

	it('gives a style that was made in the viewer to the save, without a part for styles too', async () => {
		const from = await deck();
		const to = await deck();
		const made = {
			[STYLE]: { styleId: STYLE, styleName: 'Mine', wholeTblFill: { color: '#00CC00' } },
		};
		const { own, tableStyles } = await paste(from, to, {
			source: made as unknown as ParsedTableStyleMap,
		});
		expect(Object.keys(tableStyles!)).toEqual([STYLE]);
		const saved = await save(to, [own], tableStyles);
		expect(saved.data.tableStyleMap?.[STYLE]?.styleName).toBe('Mine');
		const rels = await saved.zip.file(relationshipsPartFor(PRESENTATION))!.async('string');
		expect(rels.match(/\/tableStyles"/gu)).toHaveLength(1);
		expect(await saved.zip.file('[Content_Types].xml')!.async('string')).toContain(`/${STYLES}`);
	});

	it('brings the picture of a style under a name of its own', async () => {
		const to = await deck(solid('0000BB'));
		const { own, tableStyles, styleId } = await paste(await deck(PICTURE), to);
		const image = tableStyles![styleId]!.wholeTblFill!.image!;
		expect(image.path).not.toBe('ppt/media/brand.png');
		expect(image.data).toMatch(/^(?:blob|data):/u);
		const saved = await save(to, [own], tableStyles);
		const { path } = saved.data.tableStyleMap![styleId]!.wholeTblFill!.image!;
		expect(await saved.zip.file(path!)!.async('base64')).toBe(PNG);
	});

	it('leaves a table without a style as it is, and says so when the styles cannot be read', async () => {
		const to = await deck(solid('0000BB'));
		const none = await paste(await deck(''), to);
		expect([none.styleId, none.tableStyles, none.leftOut]).toEqual([STYLE, undefined, []]);
		const from = await deck(solid('AA0000'));
		const source = from.handler.copySource()!;
		const broken = { ...source.files[STYLES]!, dir: false, async: async () => '<a:broken' };
		const result = await to.handler.adoptElements([tableOf(from.data.slides[0]!.elements)], {
			...source,
			files: { ...source.files, [STYLES]: broken as unknown as JSZip.JSZipObject },
		});
		expect(result.leftOut).toEqual(['tableStyle']);
		expect(result.elements).toHaveLength(1);
	});
});
