/**
 * Table Design > Shading writes the cell fill of `a:tcPr`: a theme pick as `a:schemeClr` with its
 * `lumMod`/`lumOff`, a standard colour as `a:srgbClr`, and No Fill as an explicit `a:noFill`.
 * Each replaces the fill the cell had, and the saved deck reads back the same fill.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import type { PptxTableCellStyle } from '../../index';
import { PptxHandler } from '../../index';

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

async function deck(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/slides/slide1.xml', SLIDE);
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
	'gradientFillCss',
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
