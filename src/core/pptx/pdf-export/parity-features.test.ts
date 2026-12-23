import { describe, expect, it } from 'vitest';
import type { PptxData, PptxSlide } from '../core/types';
import { SvgExporter } from '../converter/SvgExporter';
import { exportPptxPdf } from './index';

function makeDeck(slides: PptxSlide[]): PptxData {
	return {
		width: 960,
		height: 540,
		slides,
	};
}

/** Minimal valid 1x1 24-bit uncompressed BMP (red pixel: RGB 220, 40, 20). */
function makeRedBmp(): Uint8Array {
	const bmp = new Uint8Array(58);
	const view = new DataView(bmp.buffer);
	bmp.set([0x42, 0x4d]);
	view.setUint32(2, bmp.length, true);
	view.setUint32(10, 54, true);
	view.setUint32(14, 40, true);
	view.setInt32(18, 1, true);
	view.setInt32(22, 1, true);
	view.setUint16(26, 1, true);
	view.setUint16(28, 24, true);
	// BGR order: 20, 40, 220
	bmp.set([20, 40, 220, 0], 54);
	return bmp;
}

describe('PPTX headless PDF export parity features (#488)', () => {
	it('evaluates OOXML preset shapes, gradient fills, stroke dashes, and slide background gradients', async () => {
		const slide: PptxSlide = {
			id: 'slide1',
			rId: 'rId1',
			slideNumber: 1,
			backgroundGradientFill: {
				fillGradientType: 'linear',
				fillGradientAngle: 90,
				fillGradientStops: [
					{ color: '#112233', position: 0 },
					{ color: '#445566', position: 100 },
				],
			},
			elements: [
				{
					type: 'shape',
					id: 'arrow1',
					x: 40,
					y: 40,
					width: 160,
					height: 80,
					shapeType: 'rightArrow',
					shapeStyle: {
						fillMode: 'gradient',
						fillGradientType: 'linear',
						fillGradientAngle: 0,
						fillGradientStops: [
							{ color: '#FF0000', position: 0 },
							{ color: '#0000FF', position: 1 },
						],
						strokeColor: '#000000',
						strokeWidth: 2,
						strokeDash: 'dash',
						lineJoin: 'round',
					},
				},
				{
					type: 'shape',
					id: 'rr1',
					x: 240,
					y: 40,
					width: 100,
					height: 100,
					shapeType: 'roundRect',
					shapeAdjustments: { adj: 25000 },
					shapeStyle: { fillColor: '#00AA00' },
				},
			],
		};

		const svg = SvgExporter.exportSlide(slide, 960, 540);
		expect(svg).toContain('<linearGradient');
		expect(svg).toContain('<path');
		expect(svg).toContain('stroke-dasharray=');
		expect(svg).toContain('stroke-linejoin="round"');
		expect(svg).toContain('rx="25"');

		const { bytes, report } = await exportPptxPdf(makeDeck([slide]));
		const pdf = new TextDecoder('latin1').decode(bytes);
		expect(pdf).toContain('/ShadingType 2');
		expect(report.notes).not.toContain(
			'Some slide background fills use the flat fallback from the SVG renderer.',
		);
	});

	it('renders per-side table borders, rowSpan heights, and lastRow/firstCol/bandedColumns styles', async () => {
		const slide: PptxSlide = {
			id: 'slide1',
			rId: 'rId1',
			slideNumber: 1,
			elements: [
				{
					type: 'table',
					id: 'tbl1',
					x: 40,
					y: 40,
					width: 400,
					height: 120,
					tableData: {
						columnWidths: [0.5, 0.5],
						firstRowHeader: true,
						lastRow: true,
						firstCol: true,
						bandedColumns: true,
						tableStyleId: '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}',
						rows: [
							{
								height: 40,
								cells: [
									{
										text: 'Header',
										rowSpan: 2,
										style: {
											borderTopColor: '#FF0000',
											borderTopWidth: 2,
											borderBottomColor: '#00FF00',
											borderBottomWidth: 1,
										},
									},
									{ text: 'Col B' },
								],
							},
							{
								height: 40,
								cells: [{ text: '', vMerge: true }, { text: 'Row 2' }],
							},
							{
								height: 40,
								cells: [{ text: 'Total' }, { text: '100' }],
							},
						],
					},
				},
			],
		};

		const svg = SvgExporter.exportSlide(slide, 960, 540);
		expect(svg).toContain('stroke="#FF0000"');
		expect(svg).toContain('y2="80"'); // rowSpan=2 spans 40+40=80px

		const { report } = await exportPptxPdf({
			...makeDeck([slide]),
			themeColorMap: {
				dk1: '#000000',
				lt1: '#FFFFFF',
				dk2: '#44546A',
				lt2: '#E7E6E6',
				accent1: '#4472C4',
				accent2: '#ED7D31',
				accent3: '#A5A5A5',
				accent4: '#FFC000',
				accent5: '#5B9BD5',
				accent6: '#70AD47',
				hlink: '#0563C1',
				folHlink: '#954F72',
			},
		});
		expect(report.notes).not.toContain(
			'Some table styles use the static renderer’s fallback for unsupported fills or banding.',
		);
	});

	it.each(['', ';name=pixel.bmp'])('bakes BMP saturation/colorWash (%s)', async (parameters) => {
		const bmp = makeRedBmp();
		const bmpB64 = Buffer.from(bmp).toString('base64');
		const slide: PptxSlide = {
			id: 'slide1',
			rId: 'rId1',
			slideNumber: 1,
			elements: [
				{
					type: 'picture',
					id: 'pic1',
					x: 20,
					y: 20,
					width: 100,
					height: 100,
					imageData: `data:image/bmp${parameters};base64,${bmpB64}`,
					imageEffects: {
						saturation: -100,
						colorWash: { color: '#0000FF', opacity: 0.5 },
					},
				},
			],
		};

		const { bytes, report } = await exportPptxPdf(makeDeck([slide]));
		const pdf = new TextDecoder('latin1').decode(bytes);
		expect(pdf).toContain('/Subtype /Image');
		expect(report.notes).not.toContain(
			'Picture effect conversion skipped an unreadable image or an unsupported effect combination.',
		);
	});

	it('prepares an inline parameterized BMP even without effects or a package loader', async () => {
		const imageData = `data:image/bmp;name=pixel.bmp;base64,${Buffer.from(makeRedBmp()).toString('base64')}`;
		const slide: PptxSlide = {
			id: 'slide1',
			rId: 'rId1',
			slideNumber: 1,
			elements: [{ type: 'picture', id: 'pic', x: 20, y: 20, width: 100, height: 100, imageData }],
		};
		const { bytes, report } = await exportPptxPdf(makeDeck([slide]));
		expect(report.omitted).toEqual([]);
		expect(new TextDecoder('latin1').decode(bytes)).toContain('/Subtype /Image');
	});

	it('emits clickable link annotations for actionClick elements nested inside groups', async () => {
		const slide: PptxSlide = {
			id: 'slide1',
			rId: 'rId1',
			slideNumber: 1,
			elements: [
				{
					type: 'group',
					id: 'grp1',
					x: 100,
					y: 50,
					width: 300,
					height: 200,
					children: [
						{
							type: 'shape',
							id: 'btn1',
							x: 20,
							y: 30,
							width: 100,
							height: 40,
							shapeType: 'rect',
							shapeStyle: { fillColor: '#336699' },
							actionClick: { url: 'https://example.com/grouped' },
						},
					],
				},
			],
		};

		const { bytes } = await exportPptxPdf(makeDeck([slide]));
		const pdf = new TextDecoder('latin1').decode(bytes);
		expect(pdf).toContain('https://example.com/grouped');
	});

	it('routes surface charts through the shared vector chart painter', async () => {
		const slide: PptxSlide = {
			id: 'slide1',
			rId: 'rId1',
			slideNumber: 1,
			elements: [
				{
					type: 'chart',
					id: 'ch1',
					x: 40,
					y: 40,
					width: 400,
					height: 250,
					chartData: {
						chartType: 'surface',
						title: 'Elevation',
						categories: ['A', 'B', 'C'],
						series: [
							{ name: 'S1', values: [1, 2, 3] },
							{ name: 'S2', values: [2, 4, 2] },
						],
					},
				},
			],
		};

		const { bytes, report } = await exportPptxPdf(makeDeck([slide]));
		expect(bytes.byteLength).toBeGreaterThan(500);
		expect(report.notes).not.toContain(
			'Charts use the static renderer’s simplified plot and axes.',
		);
	});

	it('routes ChartEx families (waterfall, treemap, funnel) through the shared vector painter', async () => {
		for (const chartType of ['waterfall', 'treemap', 'funnel'] as const) {
			const slide: PptxSlide = {
				id: `slide-${chartType}`,
				rId: 'rId1',
				slideNumber: 1,
				elements: [
					{
						type: 'chart',
						id: `ch-${chartType}`,
						x: 40,
						y: 40,
						width: 400,
						height: 250,
						chartData: {
							chartType,
							title: chartType,
							categories: ['Q1', 'Q2', 'Q3'],
							series: [{ name: 'Sales', values: [100, 60, 30] }],
						},
					},
				],
			};
			const { bytes, report } = await exportPptxPdf(makeDeck([slide]));
			expect(bytes.byteLength).toBeGreaterThan(500);
			expect(report.notes).not.toContain(
				'Charts use the static renderer’s simplified plot and axes.',
			);
		}
	});

	it('evaluates bentConnector3 and curvedConnector3 paths instead of straight lines', () => {
		const slide: PptxSlide = {
			id: 'slide1',
			rId: 'rId1',
			slideNumber: 1,
			elements: [
				{
					type: 'connector',
					id: 'conn1',
					x: 20,
					y: 20,
					width: 200,
					height: 100,
					shapeType: 'bentConnector3',
					shapeStyle: { strokeColor: '#222222', strokeWidth: 2, strokeDash: 'dash' },
				},
			],
		};
		const svg = SvgExporter.exportSlide(slide, 960, 540);
		expect(svg).toContain('<path');
		expect(svg).toContain('stroke-dasharray=');
	});
});
