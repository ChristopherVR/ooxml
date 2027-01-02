import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import * as Y from 'yjs';
import { beforeAll, expect, it } from 'vitest';
import { setChartExLegend, setChartExTitle } from '../../chart';
import { FULL } from '../../chart/ex/test-support/full-part';
import { loadXlsxChartEngine } from '../chart-engine';
import { createEditSession } from '../edit/session';
import { pictureAnchorAt } from '../layout/anchors';
import { loadXlsx } from '../read/index';
import { loadSharedDrawings } from '../share/late';
import { buildChartEx } from '../ui/dialogs/insert-chart-ex-model';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { sharedWorkbook } from './schema';
import { type Peer, peer, sync } from './test-support/peers';

beforeAll(() => Promise.all([loadSharedDrawings(), loadXlsxChartEngine()]));

const PART = 'xl/charts/chartEx1.xml';
const EXT = '<cx:extLst><cx:ext uri="{A}"><x:keep xmlns:x="urn:x" v="1"/></cx:ext></cx:extLst>';
const moved = pictureAnchorAt({ row: 8, col: 6 }, 280, 160);

/** The chart families of Excel's own file (four extended charts among classic ones). */
async function families(change: (xml: string) => string = (xml) => xml) {
	const file = path.join(import.meta.dirname, '../__fixtures__/excel-chart-families.xlsx');
	const zip = await JSZip.loadAsync(readFileSync(file));
	zip.file(PART, change(await zip.file(PART)!.async('string')));
	return loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
}

/** The same with what a room does not carry in the first one. */
const extended = () =>
	families((xml) =>
		xml
			.replace('</cx:series>', `${EXT}</cx:series>`)
			.replace(
				'</cx:chartSpace>',
				`<cx:printSettings><cx:headerFooter/></cx:printSettings>${EXT}</cx:chartSpace>`,
			),
	);

const drawings = (p: Peer) => p.edit.workbook.sheets[0]!.drawings;
const charts = (p: Peer) =>
	drawings(p).flatMap((d, index) =>
		d.kind === 'unsupported' && d.chartExSpace ? [{ ...d, space: d.chartExSpace, index }] : [],
	);
const entries = (p: Peer) => sharedWorkbook(p.doc).parts.chartex;
const plain = ({
	namespaceDeclarations: _,
	...space
}: object & { namespaceDeclarations?: unknown }) => space;

it('sends extended charts as checked data, and each editor saves its own parts', async () => {
	const a = peer(await extended(), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	expect(charts(b).map((d) => d.description)).toEqual([
		'chart (waterfall)',
		'chart (clusteredColumn)',
		'chart (treemap)',
		'chart (sunburst)',
	]);
	expect(
		charts(b)
			.slice(1)
			.map((d) => plain(d.space)),
	).toEqual(
		charts(a)
			.slice(1)
			.map((d) => plain(d.space)),
	);
	expect(drawings(b).map((d) => d.kind)).toEqual(drawings(a).map((d) => d.kind));
	expect(JSON.stringify([...entries(a).values()])).not.toMatch(/keep|printSettings|rId|chartEx1/);
	const back = await loadXlsx(await saveXlsx(b.edit.workbook));
	expect(
		back.sheets[0]!.drawings.flatMap((d) =>
			d.kind === 'unsupported' ? [[d.description, d.chartExPartName, d.chartExIssues]] : [],
		),
	).toEqual([
		['chart (waterfall)', 'xl/charts/chartEx1.xml', []],
		['chart (clusteredColumn)', 'xl/charts/chartEx2.xml', []],
		['chart (treemap)', 'xl/charts/chartEx3.xml', []],
		['chart (sunburst)', 'xl/charts/chartEx4.xml', []],
	]);
	expect([...a.errors, ...b.errors, ...a.leftOut, ...b.leftOut]).toEqual([]);
});

it('carries every element of the model but extensions, caches and settings of the file', async () => {
	const a = peer(
		await families(() =>
			FULL.replace(/<cx:externalData[^>]*>/, '')
				.replace(/<cx:extLst>.*?<\/cx:extLst>/g, '')
				.replace(/uniqueId="[^"]*"/g, ''),
		),
		undefined,
		1,
	);
	const b = peer(createWorkbook(), a, 2);
	const text = JSON.stringify(charts(b)[0]!.space);
	for (const part of ['binSize', 'quartileMethod', 'subtotals', 'hidden', 'separator', 'minorUnit'])
		expect(text).toContain(part);
	expect(charts(b)[0]!.space.plotArea.axes).toEqual(charts(a)[0]!.space.plotArea.axes);
	expect(charts(b)[0]!.space.plotArea.series[0]).toEqual(charts(a)[0]!.space.plotArea.series[0]);
	expect(text).not.toMatch(/QUJD|pageMargins|fmtOvr/);
	expect(JSON.stringify(charts(a)[0]!.space)).toContain('QUJD');
});

it("keeps the author's parts and extensions through another person's edit and its undo", async () => {
	const a = peer(await extended(), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	const before = charts(a)[0]!;
	const { index } = charts(b)[0]!;
	b.edit.editChartEx(0, index, (space) =>
		setChartExLegend(setChartExTitle(space, 'From B'), { visible: false }),
	);
	b.edit.setDrawingHidden(0, index, true);
	b.edit.setDrawingAnchor(0, index, moved);
	sync(a, b);
	const now = charts(a)[0]!;
	expect(now).toMatchObject({ chartExPartName: PART, hidden: true, anchor: moved });
	expect(now.chartEx).toMatchObject({ partName: PART });
	expect(now.space.title?.tx?.rich?.text).toBe('From B');
	expect(now.space.legend).toBeUndefined();
	const saved = await JSZip.loadAsync(await saveXlsx(a.edit.workbook));
	const part = await saved.file(PART)!.async('string');
	expect(part).toMatch(/From B.*keep.*<\/cx:series>.*printSettings.*keep/);
	expect(part).not.toContain('cx:legend');
	expect(saved.file('xl/charts/_rels/chartEx1.xml.rels')).not.toBeNull();

	b.edit.deleteDrawing(0, index);
	sync(a, b);
	expect(charts(a)).toHaveLength(3);
	for (let step = 0; step < 4; step++) b.room.undo();
	sync(a, b);
	const restored = charts(a)[0]!;
	expect(restored.hidden).toBeUndefined();
	expect(restored.anchor).toEqual(before.anchor);
	expect(restored.space.title).toEqual(before.space.title);
	expect([...a.errors, ...b.errors, ...a.leftOut, ...b.leftOut]).toEqual([]);
});

const range = { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } };
/** A workbook with the cells of a small chart. */
function figures() {
	const book = createWorkbook();
	const edit = createEditSession(book);
	['Start', 'Up', 'Down'].forEach((label, row) => {
		edit.setCellValue(0, row, 0, label);
		edit.setCellValue(0, row, 1, row + 3);
	});
	return { book, edit };
}

it('gives a new chart no part of the one of the same name that was deleted with it', async () => {
	const { book, edit } = figures();
	edit.addChartEx(0, buildChartEx(book, 0, range, 'funnel'));
	const zip = await JSZip.loadAsync(await saveXlsx(book));
	const frames = 'xl/drawings/drawing1.xml';
	zip.file(
		frames,
		(await zip.file(frames)!.async('string')).replace(/name="Chart[^"]*"/, 'name="Chart"'),
	);
	const file = await zip.generateAsync({ type: 'uint8array' });
	const a = peer(await loadXlsx(file), undefined, 1);
	const b = peer(await loadXlsx(file), a, 2);
	const c = peer(await loadXlsx(file), a, 3);
	b.edit.deleteDrawing(0, 0);
	c.edit.addChartEx(0, buildChartEx(c.edit.workbook, 0, range, 'waterfall'));
	const both = new Y.Doc();
	for (const p of [b, c]) Y.applyUpdate(both, Y.encodeStateAsUpdate(p.doc));
	Y.applyUpdate(a.doc, Y.encodeStateAsUpdate(both, Y.encodeStateVector(a.doc)));
	expect(charts(a).map((d) => [d.description, d.chartExPartName])).toEqual([
		['chart (waterfall)', undefined],
	]);
	b.room.undo();
	sync(a, b, c);
	expect(charts(a).map((d) => [d.description, d.chartExPartName])).toEqual([
		['chart (funnel)', PART],
		['chart (waterfall)', undefined],
	]);
	const saved = await saveXlsx(a.edit.workbook);
	const xml = await (await JSZip.loadAsync(saved)).file(frames)!.async('string');
	const ids = [...xml.matchAll(/<xdr:cNvPr [^>]*?\bid="(\d+)"/g)].map((match) => match[1]);
	expect(new Set(ids).size).toBe(2);
	expect((await loadXlsx(saved)).sheets[0]!.drawings).toMatchObject([
		{ description: 'chart (funnel)' },
		{ description: 'chart (waterfall)' },
	]);
});

it.each([
	['a sheet that was deleted', '#REF!'],
	['a name that is gone', 'Gone'],
])("keeps the author's values of %s through another person's edit", async (_label, formula) => {
	const level = '<cx:lvl ptCount="1"><cx:pt idx="0">5</cx:pt></cx:lvl>';
	const a = peer(
		await families((xml) =>
			xml
				.replace(/_xlchart\.v1\.\d+/g, formula)
				.replace(/(<cx:numDim [^>]*>)(<cx:f[^>]*>[^<]*<\/cx:f>)/g, `$1$2${level}`),
		),
		undefined,
		1,
	);
	const points = (p: Peer) =>
		charts(p)[0]!.space.chartData.data.flatMap((data) =>
			data.dimensions.filter((d) => d.type === 'val').map((d) => d.levels[0]?.points.length),
		);
	const before = points(a);
	expect(before).toContain(1);
	const b = peer(createWorkbook(), a, 2);
	expect(points(b)).toEqual(before);
	b.edit.editChartEx(0, charts(b)[0]!.index, (space) => setChartExTitle(space, 'From B'));
	sync(a, b);
	expect(charts(a)[0]).toMatchObject({
		chartExPartName: PART,
		space: { title: { tx: { rich: { text: 'From B' } } } },
	});
	expect(points(a)).toEqual(before);
	expect([...a.errors, ...b.errors, ...b.leftOut]).toEqual([]);
});

it('describes a chart without series, and one named like markup', () => {
	const { book, edit } = figures();
	const chart = buildChartEx(book, 0, range, 'funnel');
	const { plotArea } = chart.chartExSpace;
	edit.addChartEx(0, {
		...chart,
		chartExSpace: { ...chart.chartExSpace, plotArea: { ...plotArea, series: [] } },
	});
	const a = peer(book, undefined, 1);
	const key = [...entries(a).keys()].find((name) => !name.endsWith('@'))!;
	entries(a).set(key, {
		...(entries(a).get(key) as object),
		id: ['cNvPr', { name: 'a xmlns:xdr= b' }],
	});
	const b = peer(createWorkbook(), a, 2);
	expect(charts(b).map((d) => d.description)).toEqual(['chart (newer type)']);
	expect([...b.errors, ...b.leftOut]).toEqual([]);
});

it('shares a chart that was inserted here, which either side can edit and save', async () => {
	const { book } = figures();
	const a = peer(book, undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	a.edit.addChartEx(0, buildChartEx(book, 0, range, 'funnel'));
	sync(a, b);
	b.edit.editChartEx(0, 0, (space) => setChartExTitle(space, 'From B'));
	sync(a, b);
	a.edit.editChartEx(0, 0, (space) => setChartExLegend(space, { visible: true, position: 'b' }));
	sync(a, b);
	for (const p of [a, b]) {
		const back = await loadXlsx(await saveXlsx(p.edit.workbook));
		expect(back.sheets[0]!.drawings).toMatchObject([
			{
				description: 'chart (funnel)',
				chartExSpace: { title: { tx: { rich: { text: 'From B' } } }, legend: { position: 'b' } },
				chartExIssues: [],
			},
		]);
		expect([...p.errors, ...p.leftOut]).toEqual([]);
	}
});

it.each([
	['content this build does not read', '</cx:chart>', '<cx:unknown/></cx:chart>'],
	['the data of another file', '_xlchart.v1.7', '[1]Data!$A$1:$A$3'],
	['a workbook of its own', '<cx:chartData>', '<cx:chartData><cx:externalData r:id="rId9"/>'],
])('keeps a chart with %s here, in its slot', async (_label, from, to) => {
	const a = peer(await families((xml) => xml.replace(from, () => to)), undefined, 1);
	const b = peer(createWorkbook(), a, 2);
	const order = drawings(a).slice();
	expect(charts(b)).toHaveLength(3);
	b.edit.setDrawingAnchor(0, 2, moved);
	sync(a, b);
	expect(drawings(a).map((d) => d.kind)).toEqual(order.map((d) => d.kind));
	expect(charts(a)[0]!.chartExPartName).toBe(PART);
	expect([...a.errors, ...b.errors, ...b.leftOut]).toEqual([]);
});

it.each([
	['a formula of another file', '_xlchart.v1.5', '[1]Data!A1'],
	['a formula for another program', '_xlchart.v1.5', "cmd|'/c calc'!A0"],
	['an unknown element', '["cx:legend",', '["cx:extLst",'],
	['elements out of order', '["cx:chartData"', '["cx:spPr",0],["cx:chartData"'],
	['an unknown attribute', '"layoutId"', '"r:id":"rId1","layoutId"'],
	['a character XML does not have', '"Amount"', '"\\u0001"'],
	['a long text', '"Amount"', `"${'x'.repeat(40_000)}"`],
	[
		'a huge point count',
		'["cx:data",{"id":"0"}',
		'["cx:data",{"id":"0"},["cx:numDim",0,["cx:lvl",{"ptCount":"999999999"}]]',
	],
	[
		'too many points',
		'["cx:data",{"id":"0"}',
		`["cx:data",{"id":"0"},["cx:numDim",0,["cx:lvl",0${',["cx:pt",0,"1"]'.repeat(20_001)}]]`,
	],
	[
		'deep nesting',
		'["cx:title",{',
		`${'["cx:title",0,'.repeat(2_000)}0${']'.repeat(2_000)},["cx:title",{`,
	],
	['a field of its own', '"kind"', '"sourceXml":"<a/>","kind"'],
])('leaves out an entry with %s', async (_label, from, to) => {
	const a = peer(await families(), undefined, 1);
	const key = [...entries(a).keys()].find((name) => !name.endsWith('@'))!;
	const text = JSON.stringify(entries(a).get(key));
	expect(text).toContain(from);
	entries(a).set(key, JSON.parse(text.replace(from, () => to)));
	const b = peer(createWorkbook(), a, 2);
	expect(charts(b)).toHaveLength(3);
	expect(b.leftOut).toEqual(['chartex.entry']);
	expect(b.errors).toEqual([]);
});

it('adds the extended charts of a room of an older build once', async () => {
	const old = peer(createWorkbook(), undefined, 9);
	old.room.dispose();
	sharedWorkbook(old.doc).meta.delete('chartex');
	const a = peer(await families(), old, 1);
	const reader = peer(await families(), old, 3, false);
	const b = peer(await families(), old, 2);
	sync(a, b, reader);
	for (const p of [a, b, reader, peer(createWorkbook(), a, 7)]) {
		expect(charts(p)).toHaveLength(4);
		expect(p.room.canUndo()).toBe(false);
		expect([...p.errors, ...p.leftOut]).toEqual([]);
	}
});
