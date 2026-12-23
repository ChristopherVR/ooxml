/**
 * A save writes a table into the markup it was read from, which every undo step of it shares. An
 * edit that is undone after a save must leave the table in the file as it was before the edit,
 * also what the model cannot say: the crop of a cell's picture, the runs of a cell.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { duplicateElement, PptxHandler } from '../../index';
import type { PptxTableData, TablePptxElement } from '../../index';

const fixture = fileURLToPath(new URL('../fixtures/table-paragraph-layout.pptx', import.meta.url));
const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const PIXEL =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
const OTHER =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGMIYGAAAAD0AFHPAznNAAAAAElFTkSuQmCC';

const solid = (color: string) => `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`;
const run = (text: string, rPr = '') => `<a:r><a:rPr lang="en-US"${rPr}/><a:t>${text}</a:t></a:r>`;
const cell = (runs: string, tcPr = '<a:tcPr/>') =>
	`<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${runs}</a:p></a:txBody>${tcPr}</a:tc>`;
const picture = (placement: string) =>
	`<a:tcPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId9"/>${placement}</a:blipFill></a:tcPr>`;
const TABLE =
	`<a:tbl><a:tblPr firstRow="1">${solid('112233')}<a:effectLst><a:outerShdw blurRad="50800" dist="38100"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst></a:tblPr>` +
	`<a:tblGrid><a:gridCol w="2286000"/><a:gridCol w="2286000"/></a:tblGrid><a:tr h="370840">` +
	cell(
		`${run('Bold', ' b="1"')}<a:br/>${run(' and ')}<a:fld id="{5BCAD085-E8A6-8845-BD4E-CB4CCA059FC4}" type="slidenum"><a:rPr lang="en-US"/><a:t>1</a:t></a:fld>${run(' plain', ' i="1"')}`,
		picture(
			'<a:srcRect l="10000" t="20000" r="5000"/><a:stretch><a:fillRect b="-5000"/></a:stretch>',
		),
	) +
	cell(
		run('B1'),
		picture('<a:tile tx="0" ty="0" sx="50000" sy="50000" flip="xy" algn="ctr"/>').replace(
			'<a:tcPr>',
			`<a:tcPr><a:lnL w="12700">${solid('FF0000')}</a:lnL>`,
		),
	) +
	'</a:tr></a:tbl>';
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table 1"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="4572000" cy="370840"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">${TABLE}</a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

async function open() {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	const rels = 'ppt/slides/_rels/slide1.xml.rels';
	zip.file('ppt/slides/slide1.xml', SLIDE);
	zip.file('ppt/media/cell.png', PIXEL, { base64: true });
	zip.file(
		rels,
		(await zip.file(rels)!.async('string')).replace(
			'</Relationships>',
			'<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/cell.png"/></Relationships>',
		),
	);
	const handler = new PptxHandler();
	const { slides } = await handler.load(await zip.generateAsync({ type: 'arraybuffer' }));
	const table = slides[0]!.elements.find((element) => element.type === 'table')!;
	/** Save the deck with `replacements` for its table; the table as the file has it, or all of them. */
	const save = async (...replacements: TablePptxElement[]) => {
		const elements = slides[0]!.elements.flatMap((other) =>
			other === table ? replacements : [other],
		);
		const saved = await handler.save([
			{ ...slides[0]!, elements, isDirty: true },
			...slides.slice(1),
		]);
		const xml = await (await JSZip.loadAsync(saved)).file('ppt/slides/slide1.xml')!.async('string');
		return /<p:graphicFrame>[\s\S]*<\/p:graphicFrame>/u.exec(xml)![0];
	};
	return { table: table as TablePptxElement, save };
}

/** Like the editors: a new element and new table data around the markup that stays shared. */
const withData = (
	element: TablePptxElement,
	change: (data: PptxTableData) => Partial<PptxTableData>,
): TablePptxElement => ({
	...element,
	tableData: { ...element.tableData!, ...change(element.tableData!) },
});
const withCells = (
	element: TablePptxElement,
	change: (cell: PptxTableData['rows'][number]['cells'][number]) => object,
) =>
	withData(element, ({ rows }) => ({
		rows: rows.map((row) => ({
			...row,
			cells: row.cells.map((old) => ({ ...old, ...change(old) })),
		})),
	}));

type Edit = (element: TablePptxElement) => TablePptxElement;
const EDITS: Array<[string, RegExp, Edit]> = [
	[
		'another picture in the cells',
		/<a:tcPr>(?:(?!<\/a:tcPr>).)*<a:stretch>\s*<a:fillRect\s*\/?>/su,
		(element) =>
			withCells(element, () => ({
				style: { fillMode: 'image', backgroundImageFillData: OTHER },
			})),
	],
	[
		'a colour in the cells',
		/ABCDEF/iu,
		(element) =>
			withCells(element, () => ({ style: { fillMode: 'solid', backgroundColor: '#abcdef' } })),
	],
	[
		'a colour behind the table',
		/ABCDEF/iu,
		(element) => withData(element, () => ({ tableFill: { schemeColor: '', color: '#abcdef' } })),
	],
	[
		'no effects',
		/<a:effectLst\s*\/>|<a:effectLst><\/a:effectLst>/u,
		(element) => withData(element, () => ({ tableEffects: [] })),
	],
	['other text', /Typed/u, (element) => withCells(element, () => ({ text: 'Typed' }))],
	[
		'other column widths',
		/w="1143000"/u,
		(element) => withData(element, () => ({ columnWidths: [0.25, 0.75] })),
	],
	['another width', /w="1143000"/u, (element) => ({ ...element, width: element.width / 2 })],
	['alternative text', /descr="Prices"/u, (element) => ({ ...element, altText: 'Prices' })],
	['a title', /title="Prices"/u, (element) => ({ ...element, title: 'Prices' })],
];

describe('a table edit undone after a save', () => {
	it.each(EDITS)('leaves the file as it was: %s', async (_name, written, edit) => {
		const { table, save } = await open();
		const before = await save(table);
		expect(before).toContain('srcRect');
		const edited = edit(table);
		const first = await save(edited);
		expect(first).toMatch(written);
		// Saving again does not add to it, and redo writes the same as the edit did.
		expect(await save(edited)).toBe(first);
		expect(await save(table)).toBe(before);
		expect(await save(edited)).toBe(first);
	});
});

describe('a table edited again after an undo', () => {
	it('is written without what was undone, and keeps what was never edited', async () => {
		const { table, save } = await open();
		const typed = (element: TablePptxElement) =>
			withData(element, ({ rows }) => ({
				rows: rows.map((row) => ({
					...row,
					cells: row.cells.map((old, index) => (index === 1 ? { ...old, text: 'Typed' } : old)),
				})),
			}));
		const expected = await save(typed(table));
		expect(expected).toContain('Typed');
		expect(expected).toContain('srcRect');
		expect(expected).toMatch(/type="slidenum"/u);

		const other = await open();
		const coloured = withCells(other.table, () => ({
			style: { fillMode: 'solid', backgroundColor: '#abcdef' },
		}));
		expect(await other.save(coloured)).toMatch(/ABCDEF/iu);
		expect(await other.save(typed(other.table))).toBe(expected);
	});

	it('is the same in a copy of the table, also one made after the save', async () => {
		const { table, save } = await open();
		const before = await save(table);
		const coloured = withCells(table, () => ({
			style: { fillMode: 'solid', backgroundColor: '#abcdef' },
		}));
		await save(coloured);
		const copy = duplicateElement(table) as TablePptxElement;
		copy.y += 200;
		const frames = (await save(table, copy)).split('</p:graphicFrame>').slice(0, 2);
		const cells = (xml: string) => /<a:tbl>.*<\/a:tbl>/su.exec(xml)?.[0];
		expect(frames.map(cells)).toStrictEqual([cells(before), cells(before)]);
		const place = (xml: string) => /<a:off [^>]*y="(\d+)"/u.exec(xml)?.[1];
		expect(new Set(frames.map(place)).size).toBe(2);
		// An edit to one of the two is not written into the other.
		const [first, second] = (await save(coloured, copy)).split('</p:graphicFrame>');
		expect(first).toMatch(/ABCDEF/iu);
		expect(second).not.toMatch(/ABCDEF/iu);
		expect(cells(second!)).toBe(cells(before));
	});
});
