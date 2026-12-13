/**
 * Table Design > Borders writes each cell edge (`a:lnT`, `a:lnB`, `a:lnL`, `a:lnR`) as a 1 pt
 * solid black line, No Border as a zero-width `a:noFill` line, and removes the diagonals
 * (`a:lnTlToBr`, `a:lnBlToTr`). An edit that clears a diagonal in the model must drop the line
 * from the saved cell; an unedited dirty save keeps it.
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
	`<a:tr h="370840">${cell('A1', `<a:tcPr anchor="ctr">${line('lnL', '12700', 'FF0000')}${line('lnTlToBr', '25400', '00FF00')}${line('lnBlToTr', '25400', '0000FF')}</a:tcPr>`)}${cell('B1', '<a:tcPr/>')}</a:tr></a:tbl>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table 1"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="4572000" cy="370840"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">${TABLE}</a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function deck(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/slides/slide1.xml', SLIDE);
	return zip.generateAsync({ type: 'uint8array' });
}

type Restyle = (style: PptxTableCellStyle | undefined) => PptxTableCellStyle;

/** Load, restyle the first row's cells, mark every slide dirty, save; each saved `a:tcPr`. */
async function saveWith(restyle: Restyle): Promise<string[]> {
	const handler = new PptxHandler();
	const data = await handler.load(buffer(await deck()));
	const table = data.slides[0]?.elements.find((element) => element.type === 'table');
	if (table?.type !== 'table' || !table.tableData) throw new Error('no table');
	for (const tableCell of table.tableData.rows[0]?.cells ?? []) {
		tableCell.style = restyle(tableCell.style);
	}
	for (const slide of data.slides) slide.isDirty = true;
	const saved = await handler.save(data.slides);
	const xml = await (await JSZip.loadAsync(saved)).file('ppt/slides/slide1.xml')!.async('string');
	return [...xml.matchAll(/<a:tcPr\b[\s\S]*?(?:<\/a:tcPr>|\/>)/g)].map(([tag]) => tag);
}

const PEN = 96 / 72;

describe('table cell border edits on save', () => {
	it('keeps the authored edge and diagonals when nothing was edited', async () => {
		const [a1] = await saveWith((style) => ({ ...style }));
		expect(a1).toMatch(/<a:lnL w="12700"><a:solidFill><a:srgbClr val="FF0000"/);
		expect(a1).toMatch(/<a:lnTlToBr w="25400">[\s\S]*?val="00FF00"/);
		expect(a1).toMatch(/<a:lnBlToTr w="25400">[\s\S]*?val="0000FF"/);
	});

	it('writes a 1 pt black edge and a zero-width unfilled one', async () => {
		const [, b1] = await saveWith((style) => ({
			...style,
			borderTopWidth: PEN,
			borderTopColor: '#000000',
			borderTopDash: 'solid',
			borderBottomWidth: 0,
			borderBottomColor: 'transparent',
			borderBottomDash: 'solid',
		}));
		expect(b1).toMatch(/<a:lnT w="12700"><a:solidFill><a:srgbClr val="000000"\s*\/?>/);
		expect(b1).toMatch(/<a:lnB w="0"><a:noFill\s*\/?>/);
	});

	it('drops the diagonals a cell no longer carries', async () => {
		const [a1] = await saveWith((style) => {
			const next = { ...style };
			delete next.borderDiagDownWidth;
			delete next.borderDiagDownColor;
			delete next.borderDiagUpWidth;
			delete next.borderDiagUpColor;
			return next;
		});
		expect(a1).not.toMatch(/lnTlToBr|lnBlToTr/);
		expect(a1).toMatch(/<a:lnL w="12700">/);
	});
});
