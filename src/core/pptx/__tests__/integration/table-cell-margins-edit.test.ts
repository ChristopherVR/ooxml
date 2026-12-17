/**
 * Table Layout > Cell Margins and Text Direction edit `a:tcPr/@marL`, `@marR`, `@marT`, `@marB`
 * and `@vert`. Setting a preset writes the four margins in EMU; choosing Normal (or Horizontal)
 * clears them in the model, and the saved cell must then lose the authored attributes rather than
 * keep the values it was loaded with. An unedited dirty save keeps them.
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
const TABLE =
	`<a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="2286000"/><a:gridCol w="2286000"/></a:tblGrid>` +
	`<a:tr h="370840">${cell('A1', '<a:tcPr marL="381000" marR="381000" marT="254000" marB="254000" vert="vert270" anchor="ctr"/>')}${cell('B1', '<a:tcPr marL="381000"/>')}</a:tr></a:tbl>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table 1"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="4572000" cy="370840"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">${TABLE}</a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

async function deck(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/slides/slide1.xml', SLIDE);
	return zip.generateAsync({ type: 'uint8array' });
}

type Restyle = (style: PptxTableCellStyle | undefined) => PptxTableCellStyle;

/** Load, restyle the first row's cells, mark every slide dirty and save. */
async function saveDeckWith(restyle: Restyle) {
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

async function saveWith(restyle: Restyle): Promise<string[]> {
	const saved = await saveDeckWith(restyle);
	const xml = await (await JSZip.loadAsync(saved)).file('ppt/slides/slide1.xml')!.async('string');
	return [...xml.matchAll(/<a:tcPr\b[^>]*?(?:\/>|>)/g)].map(([tag]) => tag);
}

const MARGINS = ['marginLeft', 'marginRight', 'marginTop', 'marginBottom'] as const;

describe('table cell margins and text direction edits on save', () => {
	it('keeps the authored margins and direction when nothing was edited', async () => {
		const [a1, b1] = await saveWith((style) => ({ ...style }));
		expect(a1).toMatch(/marL="381000"/);
		expect(a1).toMatch(/marB="254000"/);
		expect(a1).toMatch(/vert="vert270"/);
		expect(b1).toMatch(/marL="381000"/);
	});

	it('drops the margins and direction a cell was set back to the defaults on', async () => {
		const [a1, b1] = await saveWith((style) => {
			const next = { ...style };
			for (const key of MARGINS) delete next[key];
			delete next.textDirection;
			return next;
		});
		expect(a1).not.toMatch(/\bmar[LRTB]=/);
		expect(a1).not.toMatch(/\bvert=/);
		expect(a1).toMatch(/anchor="ctr"/);
		expect(b1).not.toMatch(/\bmarL=/);
	});

	it('round-trips PowerPoint Narrow (3.6 pt on every side)', async () => {
		// Microsoft confirms this value in OfficeDev/office-fluent-ui-command-identifiers#17.
		const narrow = { marginLeft: 4.8, marginRight: 4.8, marginTop: 4.8, marginBottom: 4.8 };
		const saved = await saveDeckWith((style) => ({ ...style, ...narrow }));
		const xml = await (await JSZip.loadAsync(saved)).file('ppt/slides/slide1.xml')!.async('string');
		const tags = [...xml.matchAll(/<a:tcPr\b[^>]*>/g)];
		expect(tags).toHaveLength(2);
		for (const [tag] of tags)
			for (const side of ['L', 'R', 'T', 'B']) expect(tag).toContain(`mar${side}="45720"`);
		const reopened = await new PptxHandler().load(buffer(new Uint8Array(saved)));
		const table = reopened.slides[0]?.elements.find((element) => element.type === 'table');
		expect(table?.tableData?.rows[0]?.cells.map((cell) => cell.style)).toEqual([
			expect.objectContaining(narrow),
			expect.objectContaining(narrow),
		]);
	});

	it('writes a preset as EMU on every side', async () => {
		const [a1] = await saveWith((style) => ({
			...style,
			marginLeft: 4.8,
			marginRight: 4.8,
			marginTop: 0,
			marginBottom: 9.6,
		}));
		expect(a1).toMatch(/marL="45720"/);
		expect(a1).toMatch(/marR="45720"/);
		expect(a1).toMatch(/marT="0"/);
		expect(a1).toMatch(/marB="91440"/);
	});
});
