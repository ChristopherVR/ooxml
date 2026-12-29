/**
 * Table Design > Shading writes the cell fill of `a:tcPr`: a theme pick as `a:schemeClr` with its
 * `lumMod`/`lumOff`, a standard colour as `a:srgbClr`, and No Fill as an explicit `a:noFill`.
 * Each replaces the fill the cell had, and the saved deck reads back the same fill.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it, vi } from 'vitest';

import type { PptxTableCellStyle } from '../../index';
import { PptxHandler } from '../../index';
import { applyDrawingColorTransforms } from '../../core/color';
import { PptxSaveState } from '../../core/core/builders/PptxSaveSessionBuilder';
import { cloneSlide } from '../../core/utils/clone-utils';
import { shareModel } from '../../core/utils/shared-model';

const fixture = fileURLToPath(new URL('../fixtures/table-paragraph-layout.pptx', import.meta.url));
const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const cell = (text: string, tcPr: string) =>
	`<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></a:txBody>${tcPr}</a:tc>`;
const line = (name: string, w: string, color: string) =>
	`<a:${name} w="${w}"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:${name}>`;
const TABLE =
	`<a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="2286000"/><a:gridCol w="2286000"/></a:tblGrid>` +
	`<a:tr h="370840">${cell('A1', `<a:tcPr anchor="ctr">${line('lnL', '12700', 'FF0000')}<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst></a:gradFill></a:tcPr>`)}${cell('B1', '<a:tcPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:tcPr>')}</a:tr></a:tbl>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table 1"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="4572000" cy="370840"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">${TABLE}</a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function deck(slide = SLIDE): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/slides/slide1.xml', slide);
	return zip.generateAsync({ type: 'uint8array' });
}

type Restyle = (style: PptxTableCellStyle | undefined) => PptxTableCellStyle;

/** Load, restyle the first row's cells, mark every slide dirty, save; the saved bytes. */
async function saveDeck(restyle: Restyle): Promise<Uint8Array> {
	const handler = new PptxHandler();
	const data = await handler.load(buffer(await deck()));
	const table = data.slides[0]?.elements.find((element) => element.type === 'table');
	if (table?.type !== 'table' || !table.tableData) throw new Error('no table');
	for (const tableCell of table.tableData.rows[0]?.cells ?? []) {
		tableCell.style = restyle(tableCell.style);
	}
	for (const slide of data.slides) slide.isDirty = true;
	return handler.save(data.slides);
}

/** Each saved `a:tcPr`. */
async function saveWith(restyle: Restyle): Promise<string[]> {
	const saved = await saveDeck(restyle);
	const xml = await (await JSZip.loadAsync(saved)).file('ppt/slides/slide1.xml')!.async('string');
	return [...xml.matchAll(/<a:tcPr\b[\s\S]*?(?:<\/a:tcPr>|\/>)/g)].map(([tag]) => tag);
}

/** The first row's cell styles after a save and a fresh load. */
async function reload(restyle: Restyle): Promise<Array<PptxTableCellStyle | undefined>> {
	const saved = await saveDeck(restyle);
	const data = await new PptxHandler().load(buffer(saved));
	const table = data.slides[0]?.elements.find((element) => element.type === 'table');
	if (table?.type !== 'table' || !table.tableData) throw new Error('no table');
	return (table.tableData.rows[0]?.cells ?? []).map((tableCell) => tableCell.style);
}

/** What the Shading gallery leaves on a cell: the fill keys replaced, the rest kept. */
const FILL_KEYS = [
	'backgroundColor',
	'backgroundColorXml',
	'backgroundColorRef',
	'fillMode',
	'gradientFillStops',
	'gradientFillAngle',
	'gradientFillType',
	'gradientFillPathType',
	'gradientFillFocalPoint',
	'gradientFillFillToRect',
	'gradientFillTileRect',
	'gradientFillCss',
	'backgroundImageFillPath',
	'backgroundImageFillData',
] as const;
const shade =
	(fill: PptxTableCellStyle): Restyle =>
	(style) => {
		const next: PptxTableCellStyle = { ...style };
		for (const key of FILL_KEYS) delete next[key];
		return { ...next, ...fill };
	};

describe('table cell shading edits on save', () => {
	it('writes a theme step as a scheme colour and reads it back', async () => {
		const fill = {
			fillMode: 'solid',
			backgroundColor: '#dae3f3',
			backgroundColorRef: { scheme: 'accent1', lumMod: 0.2, lumOff: 0.8 },
		} as const;
		const [a1, b1] = await saveWith(shade(fill));
		for (const tcPr of [a1, b1]) {
			expect(tcPr).toMatch(
				/<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="20000"(?:\s*\/>|><\/a:lumMod>)<a:lumOff val="80000"(?:\s*\/>|><\/a:lumOff>)<\/a:schemeClr><\/a:solidFill>/,
			);
			expect(tcPr).not.toMatch(/gradFill|srgbClr val="00FF00"/);
		}
		// The edge line is not a fill and stays.
		expect(a1).toMatch(/<a:lnL w="12700">/);
		const [styleA] = await reload(shade(fill));
		expect(styleA).toMatchObject({
			fillMode: 'solid',
			backgroundColorRef: fill.backgroundColorRef,
		});
	});

	it('writes a standard colour as sRGB', async () => {
		const [a1, b1] = await saveWith(shade({ fillMode: 'solid', backgroundColor: '#c00000' }));
		for (const tcPr of [a1, b1]) {
			expect(tcPr).toMatch(
				/<a:solidFill><a:srgbClr val="C00000"(?:\s*\/>|><\/a:srgbClr>)<\/a:solidFill>/i,
			);
			expect(tcPr).not.toMatch(/gradFill|00FF00/);
		}
	});

	it('writes No Fill as an explicit a:noFill and reads it back', async () => {
		const [a1, b1] = await saveWith(shade({ fillMode: 'none' }));
		for (const tcPr of [a1, b1]) {
			expect(tcPr).toMatch(/<a:noFill(?:\s*\/>|><\/a:noFill>)/);
			expect(tcPr).not.toMatch(/solidFill><a:srgbClr val="00FF00"|gradFill/);
		}
		const styles = await reload(shade({ fillMode: 'none' }));
		expect(styles.map((style) => style?.fillMode)).toStrictEqual(['none', 'none']);
	});
});

describe('table cell gradient variations on save', () => {
	// What PowerPoint 16 writes for a Light Variations tile from a corner.
	const stop = (position: number, tint: number, color: string) => ({
		color,
		position,
		originalColorXml: {
			'a:schemeClr': {
				'@_val': 'accent1',
				'a:tint': { '@_val': String(tint) },
				'a:satMod': { '@_val': '160000' },
			},
		},
	});
	const read = async () => {
		const handler = new PptxHandler();
		const data = await handler.load(buffer(await deck()));
		const theme = data.themeColorMap?.accent1 as string;
		return applyDrawingColorTransforms(theme, stop(0, 66000, '').originalColorXml['a:schemeClr']);
	};

	it('keeps the scheme colour, its tint and satMod, and the corner tile', async () => {
		const color = (await read()).toLowerCase();
		const fill: PptxTableCellStyle = {
			fillMode: 'gradient',
			gradientFillType: 'radial',
			gradientFillPathType: 'circle',
			gradientFillFillToRect: { l: 1, t: 1, r: 0, b: 0 },
			gradientFillTileRect: { l: 0, t: 0, r: -1, b: -1 },
			gradientFillStops: [stop(0, 66000, color)],
		};
		const [a1] = await saveWith(shade(fill));
		expect(a1).toMatch(
			/<a:schemeClr val="accent1"><a:tint val="66000"[^>]*>(?:<\/a:tint>)?<a:satMod val="160000"/u,
		);
		expect(a1).toMatch(/<a:tileRect r="-100000" b="-100000"/u);
		const [styleA] = await reload(shade(fill));
		expect(styleA?.gradientFillTileRect).toStrictEqual(fill.gradientFillTileRect);
		expect(styleA?.gradientFillStops?.[0]?.color.toLowerCase()).toBe(color);
	});

	it('writes the colour as sRGB once it no longer matches the preserved element', async () => {
		const [a1] = await saveWith(
			shade({ fillMode: 'gradient', gradientFillStops: [stop(0, 66000, '#123456')] }),
		);
		expect(a1).toMatch(/<a:srgbClr val="123456"/u);
		expect(a1).not.toMatch(/satMod/u);
	});
});

describe('table cell picture fills on save', () => {
	const PNG =
		'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
	const picture = { fillMode: 'image', backgroundImageFillData: PNG } as const;
	const media = (zip: JSZip) =>
		Object.keys(zip.files).filter((name) => /^ppt\/media\/.+\.png$/u.test(name));
	const embeds = (tcPr: string | undefined) => tcPr?.match(/r:embed="([^"]+)"/u)?.[1];

	/** Load the deck and return its first table, to save in more than one step. */
	async function open(slide?: string) {
		const handler = new PptxHandler();
		const data = await handler.load(buffer(await deck(slide)));
		const table = data.slides[0]?.elements.find((element) => element.type === 'table');
		if (table?.type !== 'table' || !table.tableData) throw new Error('no table');
		const cells = table.tableData.rows[0]!.cells;
		/** `shared`: a shared session hands each save the room's own copy of the slides. */
		const save = async (shared = false) => {
			for (const slide of data.slides) slide.isDirty = true;
			const slides = shared
				? data.slides.map((slide) => shareModel(cloneSlide(slide)))
				: data.slides;
			const zip = await JSZip.loadAsync(await handler.save(slides));
			const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
			const tags = [...xml.matchAll(/<a:tcPr\b[\s\S]*?(?:<\/a:tcPr>|\/>)/g)].map(([tag]) => tag);
			return { zip, tags };
		};
		return { slides: data.slides, cells, save };
	}

	it('writes one stretched picture part for all the cells it fills', async () => {
		const before = media(await JSZip.loadAsync(await deck())).length;
		const { cells, save } = await open();
		for (const tableCell of cells) tableCell.style = shade(picture)(tableCell.style);
		const { zip, tags } = await save();
		expect(media(zip)).toHaveLength(before + 1);
		expect(embeds(tags[0])).toBeTruthy();
		expect(embeds(tags[1])).toBe(embeds(tags[0]));
		for (const tag of tags) {
			expect(tag).toMatch(/<a:stretch>/u);
			expect(tag).not.toMatch(/gradFill|00FF00/u);
		}
		// The line stays before the fill, as CT_TableCellProperties orders them.
		expect(tags[0]!.indexOf('<a:lnL')).toBeLessThan(tags[0]!.indexOf('<a:blipFill'));
		const styles = await reload(shade(picture));
		expect(styles.map((style) => style?.fillMode)).toStrictEqual(['image', 'image']);
	});

	it('reads the picture of many cells once in a save', async () => {
		const read = vi.spyOn(PptxSaveState.prototype, 'mediaPathForContent');
		try {
			const { cells, save } = await open();
			for (const tableCell of cells) tableCell.style = shade(picture)(tableCell.style);
			const first = await save();
			expect(read).toHaveBeenCalledTimes(1);
			const second = await save();
			expect(read).toHaveBeenCalledTimes(2);
			expect(second.tags.map(embeds)).toEqual(first.tags.map(embeds));
		} finally {
			read.mockRestore();
		}
	});

	it.each([
		['on its own', false],
		['in a shared session', true],
	])('drops the picture of a cell without a fill when it is undone %s', async (_name, shared) => {
		const { slides, cells, save } = await open(
			SLIDE.replace('<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill>', ''),
		);
		const [, b1] = cells;
		// Every editor keeps a copy of the slide from before the edit, and undoing puts it back.
		const before = cloneSlide(slides[0]!);
		b1!.style = shade(picture)(b1!.style);
		const first = await save(shared);
		const second = await save(shared);
		expect(media(second.zip)).toEqual(media(first.zip));
		expect(embeds(first.tags[1])).toBeTruthy();
		expect(embeds(second.tags[1])).toBe(embeds(first.tags[1]));
		const edited = cloneSlide(slides[0]!);
		slides[0] = cloneSlide(before);
		const undone = await save(shared);
		expect(undone.tags.join()).not.toMatch(/blipFill/u);
		slides[0] = cloneSlide(edited);
		const redone = await save(shared);
		expect(embeds(redone.tags[1])).toBe(embeds(first.tags[1]));
		expect(media(redone.zip)).toEqual(media(first.zip));
	});

	it.each([
		['on its own', false],
		['in a shared session', true],
	])('writes a picture once over all the saves of a deck opened %s', async (_name, shared) => {
		const { cells, save } = await open();
		const [a1, b1] = cells;
		const old = b1!.style;
		b1!.style = shade(picture)(old);
		const first = await save(shared);
		// Another cell gets the picture, the first loses it and is given it again.
		a1!.style = shade(picture)(a1!.style);
		b1!.style = old!;
		await save(shared);
		b1!.style = shade(picture)(old);
		const last = await save(shared);
		expect(media(last.zip)).toEqual(media(first.zip));
		expect(last.tags.map(embeds)).toEqual([embeds(first.tags[1]), embeds(first.tags[1])]);
		const rels = await last.zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string');
		expect(rels.split('/image"')).toHaveLength(2);
	});

	it('writes the table background picture on a:tblPr and reads it back', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(buffer(await deck()));
		const table = data.slides[0]?.elements.find((element) => element.type === 'table');
		if (table?.type !== 'table' || !table.tableData) throw new Error('no table');
		table.tableData.tableFill = { schemeColor: '', image: { data: PNG } };
		for (const slide of data.slides) slide.isDirty = true;
		const saved = await handler.save(data.slides);
		const zip = await JSZip.loadAsync(saved);
		const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
		expect(xml).toMatch(
			/<a:tblPr[^>]*><a:blipFill[^>]*><a:blip r:embed="[^"]+"[\s\S]*?<a:stretch>/u,
		);
		expect(media(zip)).toHaveLength(media(await JSZip.loadAsync(await deck())).length + 1);
		const again = await new PptxHandler().load(buffer(saved));
		const loaded = again.slides[0]?.elements.find((element) => element.type === 'table');
		if (loaded?.type !== 'table') throw new Error('no table');
		expect(loaded.tableData?.tableFill?.image?.path).toMatch(/^ppt\/media\//u);
	});

	it('writes a tiled picture with a:tile, as PowerPoint writes a texture', async () => {
		const tiled = {
			...picture,
			backgroundImageFillTile: {
				tileOffsetX: 0,
				tileOffsetY: 0,
				tileScaleX: 1,
				tileScaleY: 1,
				tileFlip: 'none',
				tileAlignment: 'tl',
			},
		} as const;
		const [a1] = await saveWith(shade(tiled));
		expect(a1).toMatch(/<a:tile sx="100000" sy="100000" tx="0" ty="0" algn="tl" flip="none"/u);
		expect(a1).not.toMatch(/a:stretch/u);
		const [styleA] = await reload(shade(tiled));
		expect(styleA?.backgroundImageFillTile).toStrictEqual(tiled.backgroundImageFillTile);
	});

	it('writes no fill for a picture that is not data', async () => {
		const [a1] = await saveWith(
			shade({ fillMode: 'image', backgroundImageFillData: 'https://example.test/a.png' }),
		);
		expect(a1).not.toMatch(/blipFill|example\.test/u);
	});
});
