// Issue #884 on the slide: the exploded two-slice 3-D pie with dragged best-fit labels, as
// authored, without its plot area's manual layout, and tilted to 30 degrees, in a 463.5 x
// 126.75 pt frame. The expected extents and label centres were measured from PowerPoint 16's
// slide export (`Slide.Export` as PNG at 4 px per pt) of the same charts.
import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { buildChartViewModel } from './chart-view-model';
import type { SvgPath, SvgPolygon, SvgPolyline } from './chart-view-model-types';

const PX = 4 / 3;

function chartData(rotX: number, manual: boolean): PptxChartData {
	const label = (idx: number, text: string, x: number, y: number) => ({
		idx,
		text,
		position: 'bestFit' as const,
		showCatName: true,
		showPercent: true,
		showVal: false,
		layout: { x, y },
	});
	return {
		chartType: 'pie3D',
		categories: ['First', 'Second'],
		varyColors: true,
		view3D: { rotX, rotY: 0, perspective: 0, rAngAx: false },
		series: [
			{
				name: 'Series',
				values: [1780, 463],
				color: '#9999FF',
				lineWidth: 1,
				explosion: 23,
				dataPoints: [
					{ idx: 0 },
					{ idx: 1, spPr: { fillColor: '#993366', strokeColor: '#000000', strokeWidth: 1 } },
				],
				dataLabelOptions: {
					showCategory: true,
					showPercent: true,
					showLeaderLines: true,
					position: 'outEnd',
					txPr: { fontSize: 8, bold: false, fontFamily: 'Arial', color: '#000000' },
				},
				dataLabels: [
					label(0, 'Yes\n79%', 0.038834951456310676, 0),
					label(1, 'No\n21%', -0.038834951456310676, -0.023668639053254437),
				],
			},
		],
		style: { hasDataLabels: true, chartAreaFill: 'none' },
		chartChrome: { autoTitleDeleted: true },
		elementFormats: {
			'series:0': {
				fill: { kind: 'solid', color: '#9999FF' },
				line: { kind: 'solid', color: '#000000', width: 1 },
			},
		},
		...(manual
			? {
					layouts: {
						plotArea: {
							layoutTarget: 'inner',
							xMode: 'edge',
							yMode: 'edge',
							x: 0.12479474548440066,
							y: 0.2389937106918239,
							width: 0.34811165845648606,
							height: 0.5283018867924528,
						},
					},
				}
			: {}),
	} as PptxChartData;
}

function element(data: PptxChartData): PptxElement {
	return {
		id: 'c',
		type: 'chart',
		x: 0,
		y: 0,
		width: 618,
		height: 169,
		chartData: data,
	} as PptxElement;
}

/** The painted box of the slices: wall polygons and top faces, arcs sampled. */
function pieExtent(primitives: readonly unknown[]) {
	let [x0, y0, x1, y1] = [Infinity, Infinity, -Infinity, -Infinity];
	const add = (x: number, y: number) => {
		[x0, y0, x1, y1] = [Math.min(x0, x), Math.min(y0, y), Math.max(x1, x), Math.max(y1, y)];
	};
	for (const p of primitives as (SvgPath | SvgPolygon)[]) {
		if (p.part?.role !== 'dataPoint') continue;
		if (p.kind === 'polygon') {
			for (const pair of p.points.split(' ')) {
				const [x, y] = pair.split(',').map(Number);
				add(x!, y!);
			}
		} else if (p.kind === 'path') {
			const n = p.d.match(/-?\d+(\.\d+)?/gu)!.map(Number);
			// M cx,cy L sx,sy A rx,ry 0 large 1 ex,ey Z
			const [cx, cy, sx, sy, rx, ry, , , , ex, ey] = n as number[];
			const a0 = Math.atan2((sy! - cy!) / ry!, (sx! - cx!) / rx!);
			let a1 = Math.atan2((ey! - cy!) / ry!, (ex! - cx!) / rx!);
			while (a1 <= a0) a1 += Math.PI * 2;
			for (let a = a0; a <= a1; a += 0.005) add(cx! + rx! * Math.cos(a), cy! + ry! * Math.sin(a));
		}
	}
	return [x0, y0, x1, y1];
}

// PowerPoint 16, in pt from the chart's corner: the slices' coloured pixels and each label's centre.
const POWERPOINT = {
	a: {
		rotX: 15,
		manual: true,
		pie: [68.5, 36.8, 211.2, 90.8],
		yes: [216.2, 91.5],
		no: [60.8, 33.2],
	},
	b: {
		rotX: 15,
		manual: false,
		pie: [122.2, 21.2, 345.2, 105.5],
		yes: [336, 103],
		no: [126.8, 19.4],
	},
	c: { rotX: 30, manual: true, pie: [88.8, 32.2, 190, 95.5] },
} as const;

describe('3-D pie on the slide against PowerPoint 16 (issue #884)', () => {
	for (const [name, ppt] of Object.entries(POWERPOINT)) {
		it(`places, sizes and labels chart ${name} like PowerPoint`, () => {
			const vm = buildChartViewModel(element(chartData(ppt.rotX, ppt.manual)));
			// The frame is the view box, so a wide pie is not letterboxed into a square.
			expect([vm.svgWidth, vm.svgHeight]).toEqual([618, 169]);
			const pie = pieExtent(vm.primitives);
			ppt.pie.forEach((edge, i) => expect(Math.abs(pie[i]! - edge * PX)).toBeLessThan(2 * PX));

			// The series fill and outline paint the point without its own fill.
			const tops = vm.primitives.filter((p): p is SvgPath => p.kind === 'path');
			expect(tops.map((p) => [p.fill, p.stroke])).toEqual([
				['#993366', '#000000'],
				['#9999FF', '#000000'],
			]);

			// Dragged best-fit labels sit outside the pie, each line its own text, with bent leaders.
			if ('yes' in ppt) {
				for (const [first, second, [x, y]] of [
					['Yes', '79%', ppt.yes],
					['No', '21%', ppt.no],
				] as const) {
					const a = vm.dataLabels.find((l) => l.text === first)!;
					const b = vm.dataLabels.find((l) => l.text === second)!;
					expect(Math.abs((a.x + b.x) / 2 - x * PX)).toBeLessThan(3 * PX);
					expect(Math.abs((a.y + b.y) / 2 - y * PX)).toBeLessThan(3 * PX);
				}
			}
			const leaders = vm.primitives.filter((p): p is SvgPolyline => p.kind === 'polyline');
			expect(leaders).toHaveLength(2);
			for (const leader of leaders) expect(leader.points.split(' ')).toHaveLength(3);
		});
	}

	it('draws no leader to a label left in its own place', () => {
		const data = chartData(15, false);
		for (const label of data.series[0]!.dataLabels!) delete label.layout;
		const vm = buildChartViewModel(element(data));
		expect(vm.primitives.some((p) => p.kind === 'polyline' || p.kind === 'line')).toBe(false);
		expect(vm.dataLabels.map((l) => l.text)).toEqual(['Yes', '79%', 'No', '21%']);
	});

	it('paints a slice without its own or a series fill in the palette colour', () => {
		const data = chartData(15, false);
		const series = data.series[0]!;
		delete series.color;
		series.dataPoints = [];
		data.colorPalette = ['#112233', '#445566'];
		data.style = { ...data.style, hasLegend: true };
		const vm = buildChartViewModel(element(data));
		const fills = vm.primitives.filter((p) => p.kind === 'path').map((p) => (p as SvgPath).fill);
		expect(fills.sort()).toEqual(['#112233', '#445566']);
		expect(vm.legend.map((entry) => entry.color)).toEqual(['#112233', '#445566']);
	});
});
