import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './parse';
import type { Table } from './model';
import { eighthPoints } from './units';

// `w:shadow` on table, cell and page borders (issue 377): read into the model, kept when another
// side or the same side is rewritten, and written for a new side.
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const SHADOWED = 'w:val="single" w:sz="12" w:space="0" w:color="000000" w:shadow="1"';
const cell = (text: string, props = '') =>
	`<w:tc>${props}<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;

async function fixture(): Promise<Uint8Array> {
	const zip = new JSZip();
	const tcPr = `<w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:tcBorders><w:top ${SHADOWED}/><w:right ${SHADOWED}/></w:tcBorders></w:tcPr>`;
	const tblPr = `<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:bottom ${SHADOWED}/></w:tblBorders></w:tblPr>`;
	const pgBorders = `<w:pgBorders w:offsetFrom="page"><w:top ${SHADOWED.replace('w:space="0"', 'w:space="24"')}/><w:left w:val="single" w:sz="4" w:space="24" w:color="auto"/></w:pgBorders>`;
	zip.file(
		'word/document.xml',
		`<?xml version="1.0"?><w:document xmlns:w="${W}"><w:body><w:tbl>${tblPr}<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell('A', tcPr)}${cell('B')}</w:tr></w:tbl><w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>${pgBorders}</w:sectPr></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

async function saveWith(mutate: (loaded: Awaited<ReturnType<typeof loadDocx>>) => void) {
	const loaded = await loadDocx(await fixture());
	mutate(loaded);
	const bytes = await loaded.save();
	const xml =
		(await (await JSZip.loadAsync(bytes)).file('word/document.xml')?.async('string')) ?? '';
	return { xml, reopened: await loadDocx(bytes) };
}

const tableOf = (loaded: Awaited<ReturnType<typeof loadDocx>>) => loaded.model.blocks[0] as Table;
const pen = { style: 'single' as const, sizeEighthPoints: eighthPoints(8), color: '#FF0000' };

describe('border shadows', () => {
	it('reads w:shadow on cell, table and page borders', async () => {
		const { model } = await loadDocx(await fixture());
		const table = model.blocks[0] as Table;
		expect(table.rows[0]![0]!.borders?.top?.shadow).toBe(true);
		expect(table.rows[0]![0]!.borders?.right?.shadow).toBe(true);
		expect(table.borders?.bottom?.shadow).toBe(true);
		expect(model.sections![0]!.pageBorders?.top?.shadow).toBe(true);
		expect(model.sections![0]!.pageBorders?.left?.shadow).toBeUndefined();
	});

	it('keeps a cell border shadow when another side or the same side is rewritten', async () => {
		const { xml, reopened } = await saveWith((loaded) => {
			const first = tableOf(loaded).rows[0]![0]!;
			first.borders = {
				...first.borders,
				top: { ...first.borders!.top!, color: '#00FF00' },
				bottom: pen,
			};
		});
		expect(xml).toMatch(/<w:top [^>]*w:color="00FF00" w:shadow="1"\/>/);
		expect(xml).toMatch(/<w:right [^>]*w:shadow="1"/);
		const read = tableOf(reopened).rows[0]![0]!.borders!;
		expect(read.top).toMatchObject({ shadow: true, color: '#00FF00' });
		expect(read.right?.shadow).toBe(true);
		expect(read.bottom?.shadow).toBeUndefined();
	});

	it('writes and clears a cell border shadow', async () => {
		const { xml, reopened } = await saveWith((loaded) => {
			const [first, second] = tableOf(loaded).rows[0]!;
			second!.borders = { left: { ...pen, shadow: true } };
			first!.borders = { ...first!.borders, right: { ...first!.borders!.right!, shadow: false } };
		});
		expect(xml).toMatch(/<w:tc><w:tcPr><w:tcBorders><w:left w:shadow="1" [^>]*\/>/);
		const [first, second] = tableOf(reopened).rows[0]!;
		expect(second!.borders?.left?.shadow).toBe(true);
		expect(first!.borders?.right?.shadow).toBe(false);
	});

	it('keeps a table border shadow when table borders are rewritten', async () => {
		const { reopened } = await saveWith((loaded) => {
			const table = tableOf(loaded);
			table.borders = { ...table.borders, top: pen };
		});
		const borders = tableOf(reopened).borders!;
		expect(borders.bottom?.shadow).toBe(true);
		expect(borders.top?.color).toBe('#FF0000');
	});

	it('keeps a page border shadow when the side or another side changes, and writes a new one', async () => {
		const { xml, reopened } = await saveWith((loaded) => {
			const borders = loaded.model.sections![0]!.pageBorders!;
			borders.top = { ...borders.top!, color: '#0000FF' };
			borders.right = { ...pen, shadow: true, spacePoints: 24 };
		});
		expect(xml).toMatch(/<w:top [^>]*w:color="0000FF" w:shadow="1"\/>/);
		const read = reopened.model.sections![0]!.pageBorders!;
		expect(read.top).toMatchObject({ shadow: true, color: '#0000FF' });
		expect(read.right?.shadow).toBe(true);
		expect(read.left?.shadow).toBeUndefined();
	});

	it('keeps the package byte-exact when no border is edited', async () => {
		const bytes = await fixture();
		expect(await (await loadDocx(bytes)).save()).toEqual(bytes);
	});
});
