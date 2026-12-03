import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { canGroupDrawings, canUngroupDrawing } from './group-drawings';
import { createEditSession } from './session';

const anchor = (row: number) => ({
	from: { row, col: 4, rowOffset: 0, colOffset: 0 },
	ext: { cx: 1800000, cy: 900000 },
});

async function groupedChartBook() {
	const book = createWorkbook();
	const edit = createEditSession(book, { recalc: false });
	edit.setRangeValues(0, { row: 0, col: 0 }, [
		['a', 1],
		['b', 2],
	]);
	edit.addShape(0, anchor(10), { kind: 'preset', preset: 'rect', name: 'Box' });
	edit.addChart(0, {
		anchor: anchor(2),
		chartType: 'column',
		title: 'Sales',
		showLegend: true,
		series: [
			{
				valuesRef: 'Sheet1!$B$1:$B$2',
				categoriesRef: 'Sheet1!$A$1:$A$2',
				categories: [],
				values: [],
			},
		],
	});
	// Round trip first so the chart has a part of the file, like one opened from Excel.
	const loaded = await loadXlsx(await saveXlsx(book));
	const session = createEditSession(loaded, { recalc: false });
	expect(session.groupDrawings(0, [0, 1], 'G')).toBe(0);
	return { loaded, session };
}

const parts = async (book: Awaited<ReturnType<typeof loadXlsx>>) => {
	const zip = await JSZip.loadAsync(await saveXlsx(book));
	const text = async (name: string) => (await zip.file(name)?.async('text')) ?? '';
	return { zip, text };
};

it('rewrites the references of a chart held by a group on row insert and rename', async () => {
	const { loaded, session } = await groupedChartBook();
	session.insertRows(0, 0, 2);
	session.renameSheet(0, 'Data');
	const { zip, text } = await parts(loaded);
	const chartPart = Object.keys(zip.files).find((name) => /xl\/charts\/chart\d+\.xml$/.test(name))!;
	const chart = await text(chartPart);
	expect(chart).toContain('Data!$B$3:$B$4');
	expect(chart).not.toContain('Sheet1!');
});

it('gives a duplicated sheet its own chart part for a grouped chart', async () => {
	const { loaded, session } = await groupedChartBook();
	session.duplicateSheet(0);
	const { zip, text } = await parts(loaded);
	const chartParts = Object.keys(zip.files).filter((name) =>
		/xl\/charts\/chart\d+\.xml$/.test(name),
	);
	expect(chartParts).toHaveLength(2);
	const targets: string[] = [];
	for (const name of Object.keys(zip.files).filter((n) => /xl\/drawings\/_rels\/.*\.rels$/.test(n)))
		targets.push(
			...[...(await text(name)).matchAll(/Target="([^"]*chart\d+\.xml)"/g)].map((m) => m[1]!),
		);
	expect(new Set(targets).size).toBe(targets.length);
	expect(targets).toHaveLength(2);
});

it('refuses to rebuild a group that holds content the model does not (a form control)', async () => {
	const book = createWorkbook();
	const edit = createEditSession(book, { recalc: false });
	edit.addShape(0, anchor(2), { kind: 'preset', preset: 'rect', name: 'A' });
	edit.addShape(0, anchor(6), { kind: 'preset', preset: 'ellipse', name: 'B' });
	edit.addShape(0, anchor(10), { kind: 'preset', preset: 'rect', name: 'C' });
	edit.groupDrawings(0, [0, 1], 'G');
	const zip = await JSZip.loadAsync(await saveXlsx(book));
	const name = 'xl/drawings/drawing1.xml';
	const xml = (await zip.file(name)?.async('text')) ?? '';
	const control =
		'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="a14"><xdr:sp macro=""><xdr:nvSpPr><xdr:cNvPr id="90" name="Check Box 1"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp></mc:Choice></mc:AlternateContent>';
	zip.file(name, xml.replace('</xdr:grpSp>', `${control}</xdr:grpSp>`));
	const loaded = await loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
	const sheet = loaded.sheets[0]!;
	expect(canUngroupDrawing(sheet.drawings[0])).toBe(false);
	expect(canGroupDrawings(sheet, [0, 1])).toBe(false);
	const session = createEditSession(loaded, { recalc: false });
	expect(session.groupDrawings(0, [0, 1], 'Outer')).toBeUndefined();
	expect(session.ungroupDrawing(0, 0)).toEqual([]);
});
