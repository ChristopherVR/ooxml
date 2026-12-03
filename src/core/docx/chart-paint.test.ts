// @vitest-environment jsdom
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { DOMSerializer, Schema } from 'prosemirror-model';
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { chartsIn, loadDocx, type DocxChart } from './index';
import { resolveChartPart } from './chart';
import { docxChartPaint } from './chart-paint';
import { adaptDocumentModel } from './layout/adapter';
import { imageNodeSpec } from './ui/inline-content-schema';
import { runToInlineNodes } from './ui/run-adapter';
import { markSpecs } from './ui/schema-marks';

// Built by scripts/docx/build-chart-fixture.mjs from the Excel chart of excel-features.xlsx.
const fixture = () =>
	new Uint8Array(readFileSync(path.join(import.meta.dirname, '__fixtures__/chart.docx')));

async function loadChart() {
	const loaded = await loadDocx(fixture());
	const chart = chartsIn(loaded.model.blocks)[0]!;
	return { loaded, chart };
}

const seriesMarks = (svg: string, series: number) =>
	svg.match(new RegExp(`<g data-chart-series="${series}"[^>]*><[a-z]+ [^>]*>`, 'g')) ?? [];

describe('Word charts are drawn', () => {
	it.each([
		{ linked: true, custom: false, expected: '2002-01-05' },
		{ linked: true, custom: true, expected: '05.01.2002' },
		{ linked: false, custom: false, expected: '1/5/2002' },
	])(
		'applies the worksheet date format only when linked ($expected)',
		async ({ linked, custom, expected }) => {
			const zip = new JSZip();
			const relationship = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
			const rels = (type: string, target: string) =>
				`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${relationship}/${type}" Target="${target}"/></Relationships>`;
			zip.file(
				'xl/workbook.xml',
				`<workbook xmlns:r="${relationship}"><sheets><sheet name="Data" r:id="rId1"/></sheets></workbook>`,
			);
			zip.file('xl/_rels/workbook.xml.rels', rels('worksheet', 'worksheets/sheet1.xml'));
			zip.file(
				'xl/worksheets/sheet1.xml',
				'<worksheet><sheetData><row r="3"><c r="A3" s="1"><v>37261</v></c></row></sheetData></worksheet>',
			);
			zip.file(
				'xl/styles.xml',
				`<styleSheet>${custom ? '<numFmts><numFmt numFmtId="165" formatCode="dd.mm.yyyy"/></numFmts>' : ''}<cellXfs><xf numFmtId="0"/><xf numFmtId="${custom ? 165 : 14}"/></cellXfs></styleSheet>`,
			);
			const workbook = await zip.generateAsync({ type: 'uint8array' });
			const chart: DocxChart = {
				placement: 'inline',
				partName: 'word/charts/chart1.xml',
				notice: '',
				issues: [],
			};
			const xml = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${relationship}"><c:chart><c:plotArea>
			<c:areaChart><c:grouping val="standard"/><c:ser><c:cat><c:numRef><c:f>Data!$A$2:$A$3</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="1"><c:v>37261</c:v></c:pt></c:numCache></c:numRef></c:cat><c:val><c:numLit><c:ptCount val="2"/><c:pt idx="1"><c:v>32</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:areaChart>
			<c:dateAx><c:axId val="1"/><c:axPos val="b"/><c:numFmt formatCode="m/d/yyyy" sourceLinked="${Number(linked)}"/><c:crossAx val="2"/></c:dateAx>
			<c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>
			</c:plotArea></c:chart><c:externalData r:id="rId1"/></c:chartSpace>`;
			const parts = new Map([
				[chart.partName!, xml],
				['word/charts/_rels/chart1.xml.rels', rels('package', '../embeddings/data.xlsx')],
			]);
			await resolveChartPart(
				chart,
				async (name) => parts.get(name),
				async () => workbook,
			);
			expect(chart.issues).toEqual([]);
			expect(chart.chartSpace?.plotArea.axes[0]?.numberFormat?.formatCode).toBe('m/d/yyyy');
			expect(
				docxChartPaint(chart, 400, 240, undefined, undefined, undefined, 'yyyy-mm-dd').svg,
			).toContain(`>${expected}</text>`);
		},
	);

	it('reads the formatting and colour style the painter needs', async () => {
		const { chart } = await loadChart();
		expect(chart.formatting).toBeDefined();
		expect(chart.colorPalette).toBe(10);
		expect(chart.notice).toContain('can be edited');
	});

	it('paints the chart with the document theme at the drawing extent', async () => {
		const { loaded, chart } = await loadChart();
		const paint = docxChartPaint(chart, 576, 336, loaded.model.theme);
		expect(paint.label).toBe('Chart: Sales by region');
		expect(paint.svg).toMatch(/^<svg [^>]*width="576" height="336"/);
		expect(seriesMarks(paint.svg!, 0)).toHaveLength(4);
		expect(seriesMarks(paint.svg!, 1)).toHaveLength(4);
		const accent1 = loaded.model.theme?.colors.accent1;
		expect(accent1).toBeTruthy();
		expect(seriesMarks(paint.svg!, 0)[0]).toContain(`fill="#${accent1!.toUpperCase()}"`);
	});

	it('shows a labelled frame for a family the painter does not draw', async () => {
		const { chart } = await loadChart();
		const surface = structuredClone(chart) as DocxChart;
		surface.chartSpace!.plotArea.groups[0]!.kind = 'surface';
		expect(docxChartPaint(surface, 100, 100)).toEqual({ label: 'Chart (surface)' });
		const { chartSpace: _space, ...unread } = chart;
		expect(docxChartPaint(unread, 100, 100)).toEqual({ label: 'Chart' });
	});

	it.each([
		{ values: [5, 6], min: 4.4, max: 6.2 },
		{ values: [4.99, 6], min: 0, max: 7 },
		{ values: [95, 100], min: 92, max: 101 },
		{ values: [-6, -5], min: -6.2, max: -4.4 },
	])('draws the Word area chart axis for $values', async ({ values, min, max }) => {
		const { chart } = await loadChart();
		const group = chart.chartSpace!.plotArea.groups[0]!;
		group.kind = 'area';
		group.grouping = 'standard';
		const series = group.series[0]!;
		group.series = [series];
		series.categories = {
			cache: { type: 'string', points: ['A', 'B'].map((value, index) => ({ index, value })) },
		};
		series.values = {
			cache: {
				type: 'number',
				points: values.map((value, index) => ({ index, value: String(value) })),
			},
		};
		const chartSvg = new DOMParser().parseFromString(
			docxChartPaint(chart, 576, 336).svg!,
			'image/svg+xml',
		);
		const ticks = [...chartSvg.querySelectorAll('text')]
			.map((label) => label.textContent?.trim() ?? '')
			.filter((label) => /^-?\d+(\.\d+)?$/.test(label))
			.map(Number);
		expect([Math.min(...ticks), Math.max(...ticks)]).toEqual([min, max]);
	});

	it('renders an SVG in the editor DOM spec, sized to the extent', async () => {
		const { loaded } = await loadChart();
		const run = loaded.model.blocks.flatMap((block) =>
			block.type === 'paragraph' ? block.runs.filter((r) => r.image?.chart) : [],
		)[0]!;
		const schema = new Schema({
			nodes: { doc: { content: 'inline*' }, text: { group: 'inline' }, image: imageNodeSpec },
			marks: markSpecs,
		});
		const [node] = runToInlineNodes(run, schema);
		const { dom } = DOMSerializer.renderSpec(document, imageNodeSpec.toDOM!(node!));
		const span = dom as HTMLElement;
		expect(span.dataset.docxChart).toBe('1');
		expect(span.style.width).toBe('576px');
		expect(span.style.height).toBe('336px');
		const svg = span.querySelector('svg')!;
		expect(svg.namespaceURI).toBe('http://www.w3.org/2000/svg');
		expect(svg.querySelectorAll('g[data-chart-series="0"]')).toHaveLength(4);
		expect(svg.querySelectorAll('g[data-chart-series="1"]')).toHaveLength(4);
	});

	it('names the chart by the author’s alt text and reads its data out', async () => {
		const { loaded, chart } = await loadChart();
		const paint = docxChartPaint(chart, 576, 336, loaded.model.theme, 'Sales rose in every region');
		expect(paint.name).toBe('Sales rose in every region');
		expect(paint.svg).toContain('<title>Sales rose in every region</title>');
		expect(paint.svg).toMatch(/<desc>[^<]*\d[^<]*<\/desc>/);
		// With no alt text the chart's own title names it, as it always did.
		expect(docxChartPaint(chart, 576, 336, loaded.model.theme).name).toBe('Sales by region');
	});

	it('carries the painted chart to the print layout input', async () => {
		const { loaded } = await loadChart();
		const input = adaptDocumentModel(loaded.model);
		const objects = JSON.stringify(input).match(/"chart":\{"svg":"<svg /g) ?? [];
		expect(objects).toHaveLength(1);
	});
});
