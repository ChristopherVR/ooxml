import { chartObjectFromSpace } from '../../xlsx/read/chart';
import { describe, expect, it } from 'vitest';
import { parseChartSpace } from '../parse-space';
import { renderChartSpaceSvg } from './render-space';
import { resolveManualPlotRect } from '../manual-layout';

const xml = (layout: string) =>
	`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:layout>${layout}</c:layout><c:lineChart><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strLit><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numLit></c:val></c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>`;
const render = (layout: string) =>
	renderChartSpaceSvg(parseChartSpace(xml(layout)).chartSpace, { width: 400, height: 300 });
const manual = (target: string) =>
	`<c:manualLayout><c:layoutTarget val="${target}"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.25"/><c:y val="0.2"/><c:w val="0.5"/><c:h val="0.5"/></c:manualLayout>`;

const column = (categoryTitle = '') =>
	xml('')
		.replace('<c:lineChart>', '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>')
		.replace(
			'</c:lineChart>',
			`<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:axPos val="b"/>${categoryTitle}<c:tickLblPos val="none"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:min val="0"/><c:max val="2"/></c:scaling><c:axPos val="l"/><c:majorGridlines/><c:tickLblPos val="none"/><c:crossAx val="1"/></c:valAx>`,
		);

it('uses the native Word column plot insets when title and legend are absent', () => {
	const space = parseChartSpace(column()).chartSpace;
	for (const width of [432, 576]) {
		const svg = renderChartSpaceSvg(space, { width, height: 336, wordAxisTitleLayout: true });
		const top = /<line x1="([\d.]+)" y1="14\.67" x2="([\d.]+)" y2="14\.67"/.exec(svg);
		// The native grid begins 11 pt from each frame edge at both authored widths.
		expect(Number(top?.[1])).toBeCloseTo(11 / 0.75, 2);
		expect(Number(top?.[2])).toBeCloseTo(width - 11 / 0.75, 2);
	}
});

it('reserves only the measured category title and its margin in the automatic Word plot', () => {
	const title = (overlay: boolean) =>
		`<c:title><c:tx><c:rich xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:bodyPr/><a:p><a:r><a:t>Category axis title</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="${Number(overlay)}"/></c:title>`;
	const gridRows = (categoryTitle: string) => {
		const svg = renderChartSpaceSvg(parseChartSpace(column(categoryTitle)).chartSpace, {
			width: 576,
			height: 336,
			wordAxisTitleLayout: true,
			measureFont: () => ({ ascent: 12, descent: 4 }),
		});
		return [...svg.matchAll(/<line x1="14\.67" y1="([\d.]+)" x2="561\.33"/g)].map((match) =>
			Number(match[1]),
		);
	};
	const baseRows = gridRows('');
	const reservedRows = gridRows(title(false));
	expect(gridRows(title(true))).toEqual(baseRows);
	expect(Math.min(...reservedRows)).toBeCloseTo(14.67, 2);
	// The native plot reserves the 16 px line height plus a 9 pt band.
	expect(Math.max(...baseRows) - Math.max(...reservedRows)).toBeCloseTo(28, 2);
});

describe('manual plot layout', () => {
	it('retains manual placement in the Excel and embedded workbook chart summary', () => {
		const space = parseChartSpace(xml(manual('inner'))).chartSpace;
		const chart = chartObjectFromSpace(space, {
			anchor: { from: { col: 0, row: 0, colOffset: 0, rowOffset: 0 } },
		});
		expect(chart.plotLayout).toEqual(space.plotArea.layout);
	});
	it('places the actual series inside an inner plot rectangle', () => {
		const svg = render(manual('inner'));
		expect(svg).toContain('150,150');
		expect(svg).toContain('250,90');
		expect(svg).not.toEqual(render(''));
	});
	it('fits flat and 3-D pies to an inner plot rectangle', () => {
		const pie = (layout: string, view = '') =>
			renderChartSpaceSvg(
				parseChartSpace(
					xml(layout)
						.replace('<c:plotArea>', `${view}<c:plotArea>`)
						.replace(/lineChart>/g, view ? 'pie3DChart>' : 'pieChart>'),
				).chartSpace,
				{ width: 400, height: 300 },
			);
		// The inner rectangle is x 100 to 300, y 60 to 210: the flat pie's top is at its centre.
		expect(pie(manual('inner'))).toMatch(/M200,135 L200,60 /);
		expect(pie(manual('inner'))).not.toEqual(pie(''));
		const tilted = pie(manual('inner'), '<c:view3D><c:rotX val="30"/></c:view3D>');
		const top = /M(200),([\d.]+) L200,([\d.]+) /.exec(tilted);
		// A 30 degree disc 0.975 of the width-limited 200 px box: rx 97.5, ry 48.75.
		expect(Number(top?.[2]) - Number(top?.[3])).toBeCloseTo(48.75, 1);
	});
	it('insets outer layouts for axis bands while retaining explicit inner bounds', () => {
		const auto = { x: 30, y: 10, width: 300, height: 250 };
		const bands = { left: 20, top: 5, right: 10, bottom: 25 };
		const layout = {
			x: 0.25,
			y: 0.2,
			width: 0.5,
			height: 0.5,
			xMode: 'edge',
			yMode: 'edge',
		} as const;
		expect(
			resolveManualPlotRect(
				{ ...layout, layoutTarget: 'inner' },
				{ width: 400, height: 300 },
				auto,
				bands,
			),
		).toEqual({ x: 100, y: 60, width: 200, height: 150 });
		expect(resolveManualPlotRect(layout, { width: 400, height: 300 }, auto, bands)).toEqual({
			x: 120,
			y: 65,
			width: 170,
			height: 120,
		});
	});
	it('retains omitted automatic fields and resolves factor offsets and edge sizes', () => {
		expect(
			resolveManualPlotRect(
				{ x: 0.1, width: 0.8, widthMode: 'edge', layoutTarget: 'inner' },
				{ width: 400, height: 300 },
				{ x: 30, y: 10, width: 300, height: 250 },
				{ left: 0, top: 0, right: 0, bottom: 0 },
			),
		).toEqual({ x: 70, y: 10, width: 250, height: 250 });
		expect(render('<c:manualLayout/>')).toEqual(render(''));
	});
});
