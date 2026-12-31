import { expect, it } from 'vitest';
import { validateDocumentDraft } from '../../../automation/outline-input';
import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { chartSnapshot } from '../../core/utils/slide-data';
import { reviewSlideLayout } from '../../core/utils/slide-review';
import { pptxTools } from '../catalogue';

function create(slides: unknown) {
	const tool = pptxTools.find((t) => t.name === 'create_presentation');
	if (tool?.kind !== 'create') throw new Error('Missing create tool');
	return tool.run({ title: 'Pilot', slides });
}

async function read(name: string, bytes: Uint8Array, input: unknown = {}) {
	const tool = pptxTools.find((t) => t.name === name);
	if (tool?.kind !== 'read') throw new Error(name);
	return tool.run(bytes, input);
}

const chart = {
	type: 'column',
	categories: ['May', 'June'],
	series: [{ name: 'Orders', values: [26, 43] }],
};

/** The chart as a reader gets it, which also names the number format. */
const shown = {
	categories: chart.categories,
	series: [{ ...chart.series[0], numberFormat: '#,##0' }],
	truncated: false,
};

it('creates, reopens and verifies native data slides and notes, one page at a time', async () => {
	const table = [
		['Site', 'Owner'],
		['West', 'Ana'],
	];
	const slides = [
		{ title: 'Pilot results' },
		{ title: 'Orders grew in June', bullets: ['17 more orders'], chart, notes: 'Orders!A2:B3' },
		{ title: 'Ownership', table },
	];
	validateDocumentDraft({ type: 'pptx', slides });
	const bytes = await create(slides);
	const { default: JSZip } = await import('jszip');
	const zip = await JSZip.loadAsync(bytes);
	const tableXml = await zip.file('ppt/slides/slide3.xml')!.async('string');
	expect(tableXml.match(/<a:tcPr\b[^>]*\banchor="ctr"/gu)).toHaveLength(4);
	const [embedded] = zip.file(/^ppt\/embeddings\/.*\.xlsx$/u);
	expect(embedded).toBeDefined();
	const { readXlsxRange } = await import('../../../automation/xlsx');
	const sheet = await readXlsxRange(await embedded!.async('uint8array'), 0, 'A1:B3');
	const values = Object.fromEntries(sheet.cells.map((c) => [c.address, c.value]));
	expect(values).toMatchObject({ A2: 'May', B2: 26, A3: 'June', B3: 43 });
	expect(await read('validate_presentation', bytes)).toMatchObject({ valid: true });
	expect(await read('review_presentation', bytes, { maxSlides: 2 })).toMatchObject({
		slideCount: 3,
		width: 1280,
		height: 720,
		nextSlide: 2,
		slides: [
			{ title: 'Pilot results', slideIndex: 0, findings: [] },
			{ title: 'Orders grew in June', charts: 1, hasNotes: true, findings: [] },
		],
	});
	expect(await read('review_presentation', bytes, { startSlide: 2 })).toMatchObject({
		nextSlide: null,
		slides: [{ slideIndex: 2, tables: 1, findings: [] }],
	});
	const basic = await read('get_slide', bytes, { slideIndex: 1 });
	expect(JSON.stringify(basic)).not.toContain('chartData');
	const detailed = await read('get_slide', bytes, { slideIndex: 1, includeChartData: true });
	expect(detailed).toMatchObject({
		notes: 'Orders!A2:B3',
		elements: expect.arrayContaining([
			expect.objectContaining({
				type: 'chart',
				chartData: shown,
			}),
		]),
	});
	expect(await read('get_slide', bytes, { slideIndex: 2 })).toMatchObject({
		elements: expect.arrayContaining([expect.objectContaining({ type: 'table', cells: table })]),
	});
	await expect(read('review_presentation', bytes, { startSlide: 3 })).rejects.toThrow(/index/);
	await expect(read('review_presentation', bytes, { maxSlides: 51 })).rejects.toThrow();
});

it.each(['line', 'bar'])('creates editable %s charts with the same values', async (type) => {
	const bytes = await create([{ title: 'Orders', chart: { ...chart, type } }]);
	const result = await read('get_slide', bytes, { slideIndex: 0, includeChartData: true });
	expect(result).toMatchObject({
		elements: expect.arrayContaining([
			expect.objectContaining({
				chartData: shown,
			}),
		]),
	});
});

it('preserves chart units and blanks and marks partial data explicitly', () => {
	const categories = Array.from({ length: 25 }, (_, i) => String(i));
	const series = [
		{
			name: 'Share',
			values: [0.52, 0, 0, ...Array<number>(22).fill(1)],
			blanks: [false, true, false],
			numberFormat: '0%',
		},
	];
	const data = chartSnapshot({ categories, series, chartType: 'line' });
	expect(data.truncated).toBe(true);
	expect(data.categories).toHaveLength(24);
	expect(data.series[0]?.numberFormat).toBe('0%');
	expect(data.series[0]?.values.slice(0, 3)).toEqual([0.52, null, 0]);
	expect(data.series[0]?.values).toHaveLength(24);
});

it('rejects incomplete charts, ragged tables and ambiguous slide content', async () => {
	for (const slide of [
		{ title: 'A', chart: { ...chart, categories: ['May'] } },
		{ title: 'A', chart, table: [['Month']] },
		{ title: 'A', table: [['a'], ['b', 'c']] },
		{ title: 'A', chart: { ...chart, series: [{ name: 'X', values: [26, '43'] }] } },
	]) {
		expect(() => validateDocumentDraft({ type: 'pptx', slides: [slide] })).toThrow();
		await expect(create([slide])).rejects.toThrow();
	}
});

it('flags likely overflow without changing the slide and bounds the examples', async () => {
	const { handler, createSlide } = await PresentationBuilder.create();
	try {
		const builder = createSlide().addText('This line cannot fit', { width: 12, height: 10 });
		for (let i = 0; i < 12; i++) builder.addShape('rect', { x: 1400, y: 30 });
		const slide = builder.build();
		const before = JSON.stringify(slide);
		const { findings, omitted } = reviewSlideLayout(slide, { width: 1280, height: 720 });
		expect(findings[0]).toMatchObject({ issue: 'text-may-overflow' });
		expect(findings[1]).toMatchObject({ issue: 'outside-slide' });
		expect(findings).toHaveLength(10);
		expect(omitted).toBe(3);
		expect(JSON.stringify(slide)).toEqual(before);
	} finally {
		handler.dispose();
	}
});
