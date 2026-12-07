import { describe, expect, it } from 'vitest';
import { parseChartSpace } from '../parse-space';
import { chartSummaryFromSpace } from './summary-from-space';
import { chartSummaryView } from './chart-view';
import { chartThemePalette, renderChartSpaceSvg } from './render-space';
import { renderChartSvg } from './chart-svg';
import { chartAxisRatio } from './chart-view-axes';

const xml = (valueOptions = '', categoryOptions = '', scaling = '', swapped = false) => {
	const cat = `<c:catAx><c:axId val="10"/><c:scaling/><c:axPos val="b"/><c:crossAx val="20"/>${categoryOptions}</c:catAx>`;
	const val = `<c:valAx><c:axId val="20"/><c:scaling>${scaling}</c:scaling><c:axPos val="l"/><c:crossAx val="10"/>${valueOptions}</c:valAx>`;
	return `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="3"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>10</c:v></c:pt><c:pt idx="2"><c:v>100</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val="10"/><c:axId val="20"/></c:barChart>${swapped ? val + cat : cat + val}</c:plotArea></c:chart></c:chartSpace>`;
};
const view = (source: string) =>
	chartSummaryView(
		chartSummaryFromSpace(parseChartSpace(source).chartSpace),
		chartThemePalette(undefined),
	);
const render = (source: string) =>
	renderChartSpaceSvg(parseChartSpace(source).chartSpace, { width: 480, height: 300 });

describe('shared native chart axes', () => {
	it('uses Word rounding and ungrouped explicit General labels only in Word', () => {
		const options = '<c:numFmt formatCode="General" sourceLinked="1"/><c:majorUnit val="100"/>';
		const makeChart = (axis: string, format: string, scaling = '') =>
			parseChartSpace(
				xml(axis, '', scaling)
					.replace('<c:numLit>', `<c:numLit>${format}`)
					.replace('<c:v>100</c:v>', '<c:v>2696</c:v>')
					.replace('</c:ser>', '</c:ser><c:dLbls><c:showVal val="1"/></c:dLbls>'),
			).chartSpace;
		const paint = (space: ReturnType<typeof makeChart>, wordAxes: boolean) =>
			renderChartSpaceSvg(space, { width: 600, height: 500, wordAxes });
		const general = makeChart(options, '<c:formatCode>General</c:formatCode>');
		const word = paint(general, true);
		expect(word).toContain('>1000</text>');
		expect(word).toContain('>2696</text>');
		expect(word).toContain('>2900</text>');
		expect(word).not.toContain('>3000</text>');
		expect(paint(general, false)).toContain('>3,000</text>');
		expect(paint(general, false)).toContain('>2,696</text>');

		const noFormat = makeChart('<c:majorUnit val="100"/>', '');
		expect(paint(noFormat, true)).toContain('>1,000</text>');
		expect(paint(noFormat, true)).toContain('>2,696</text>');

		const custom = makeChart(
			options.replace('sourceLinked="1"', 'sourceLinked="0"').replace('General', '#,##0'),
			'<c:formatCode>General</c:formatCode>',
			'<c:max val="3200"/>',
		);
		expect(paint(custom, true)).toContain('>3,200</text>');
		expect(paint(custom, true)).toContain('>1,000</text>');
		expect(paint(custom, true)).toContain('>2696</text>');
	});

	it.each([
		['maxMin', 'max', 'bottom'],
		['maxMin', 'autoZero', 'top'],
		['minMax', 'max', 'top'],
		['minMax', 'autoZero', 'bottom'],
	])('places horizontal %s value labels crossing %s at the %s', (orientation, crosses, side) => {
		const source = xml(`<c:crosses val="${crosses}"/><c:tickLblPos val="nextTo"/>`)
			.replace('<c:barDir val="col"/>', '<c:barDir val="bar"/>')
			.replace('<c:scaling/>', `<c:scaling><c:orientation val="${orientation}"/></c:scaling>`);
		const svg = render(source);
		const lines = [
			...svg.matchAll(/<line x1="([\d.]+)" y1="([\d.]+)" x2="([\d.]+)" y2="([\d.]+)"/gu),
		];
		const categoryAxis = lines.find((line) => line[1] === line[3] && line[2] !== line[4]);
		const label = /<text [^>]* y="([\d.]+)"[^>]*>100<\/text>/u.exec(svg);
		const top = Number(categoryAxis?.[2]);
		const bottom = Number(categoryAxis?.[4]);
		const y = Number(label?.[1]);
		expect(Number.isFinite(y + top + bottom)).toBe(true);
		if (side === 'top') expect(y).toBeLessThan(top);
		else expect(y).toBeGreaterThan(bottom);
		if (crosses === 'max') {
			const yEdge = side === 'top' ? top : bottom;
			expect(
				lines.some(
					(line) => line[1] !== line[3] && Number(line[2]) === yEdge && Number(line[4]) === yEdge,
				),
			).toBe(true);
		}
	});

	it('prints column chart captions and legend keys at Calc device sizes', () => {
		const model = chartSummaryView(
			{
				chartType: 'column',
				showLegend: true,
				legendPosition: 'b',
				series: [{ name: 'Sales', categories: ['North', 'South'], values: [10, 20] }],
			},
			chartThemePalette(undefined),
		);
		const svg = renderChartSvg(
			{ ...model, appearance: { legend: { fontSize: 9 }, categoryAxis: { fontSize: 9 } } },
			480,
			300,
			{ calcPrint: true },
		);
		for (const label of ['North', 'Sales']) {
			const caption = new RegExp(`<text [^>]* font-size="([\\d.]+)"[^>]*>${label}</text>`, 'u');
			expect(Number(caption.exec(svg)?.[1]) * 0.75).toBeCloseTo(9.012, 3);
		}
		expect(svg).toMatch(/width="7\.18" height="7\.18" fill="#4472C4"/u);
	});

	it('draws authored category and value titles with their axis positions and text styles', () => {
		const title = (text: string) =>
			`<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:rPr sz="900"/><a:t>${text}</a:t></a:r></a:p></c:rich></c:tx></c:title>`;
		const svg = render(xml(title('Duration'), title('Distance &amp; time')));
		expect(svg).toMatch(
			/data-chart-axis-title="b"[^>]*>.*font-size="12"[^>]*>Distance &amp; time</u,
		);
		expect(svg).toMatch(/data-chart-axis-title="l"[^>]*rotate\(-90\)[^>]*>.*>Duration</u);
		const hidden = render(xml('<c:delete val="1"/>' + title('Hidden value axis')));
		expect(hidden).not.toContain('Hidden value axis');
	});
	it('moves a rotated axis title in physical chart coordinates', () => {
		const title = (y: number) =>
			`<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Voltage</a:t></a:r></a:p></c:rich></c:tx><c:layout><c:manualLayout><c:yMode val="edge"/><c:y val="${y}"/></c:manualLayout></c:layout></c:title>`;
		const position = (y: number) => {
			const svg = render(xml(title(y)));
			const match =
				/data-chart-axis-title="l" transform="translate\(([^ ]+) ([^)]+)\) rotate\(-90\)"/u.exec(
					svg,
				);
			return [Number(match?.[1]), Number(match?.[2])];
		};
		const [x1 = NaN, y1 = NaN] = position(0.3);
		const [x2 = NaN, y2 = NaN] = position(0.5);
		expect(x2 - x1).toBe(0);
		expect(y2 - y1).toBeCloseTo(60, 2);
	});

	it('draws only the gridlines declared on the axis, including native line styling', () => {
		const plain = render(xml());
		const styled = render(
			xml(
				'<c:majorGridlines><c:spPr><a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="dot"/></a:ln></c:spPr></c:majorGridlines>',
			),
		);
		expect(plain).not.toContain('stroke="#D9D9D9"');
		expect(styled).toContain('stroke="#FF0000"');
		expect(styled).toContain('stroke-width="2"');
		expect(styled).toContain('stroke-dasharray="2 4"');
	});
	it('honours bounds, major units and axis IDs regardless of XML order', () => {
		const model = view(
			xml('<c:majorUnit val="25"/>', '', '<c:min val="0"/><c:max val="100"/>', true),
		);
		expect(model.axes?.value?.source.id).toBe(20);
		expect(model.valueAxis?.ticks).toEqual([0, 25, 50, 75, 100]);
	});
	it('draws category minor gridlines without requiring major gridlines', () => {
		const svg = render(
			xml(
				'',
				'<c:minorGridlines><c:spPr><a:ln><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln></c:spPr></c:minorGridlines><c:minorUnit val="0.5"/>',
			),
		);
		expect(svg).toContain('stroke="#0000FF"');
	});
	it('uses the same logarithmic mapping for radar vertices', () => {
		const source = xml(
			'',
			'',
			'<c:logBase val="10"/><c:min val="1"/><c:max val="100"/>',
		).replaceAll('barChart', 'radarChart');
		const svg = render(source);
		const points = /<polygon points="([^"]+)" fill="none" stroke="#4472C4"/
			.exec(svg)?.[1]
			?.split(' ');
		expect(points).toHaveLength(3);
		const coords = points!.map((point) => point.split(',').map(Number));
		const [cx, cy] = coords[0]!;
		const distance = (point: number[]) => Math.hypot(point[0]! - cx!, point[1]! - cy!);
		// 1 is at the center; 10 is halfway to the outer point at 100.
		expect(distance(coords[1]!) / distance(coords[2]!)).toBeCloseTo(0.5, 3);
	});
	it('keeps cached scatter X values and logarithmic ticks when the cache has blanks', () => {
		const source = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
			<c:chart><c:plotArea><c:scatterChart><c:scatterStyle val="lineMarker"/><c:ser>
				<c:idx val="0"/><c:order val="0"/>
				<c:xVal><c:numLit><c:ptCount val="4"/>
					<c:pt idx="0"><c:v>10000</c:v></c:pt><c:pt idx="2"><c:v>10000000</c:v></c:pt>
				</c:numLit></c:xVal>
				<c:yVal><c:numLit><c:ptCount val="4"/>
					<c:pt idx="0"><c:v>2</c:v></c:pt><c:pt idx="2"><c:v>4</c:v></c:pt>
				</c:numLit></c:yVal>
			</c:ser><c:axId val="10"/><c:axId val="20"/></c:scatterChart>
			<c:valAx><c:axId val="10"/><c:scaling><c:logBase val="10"/><c:min val="10000"/></c:scaling>
				<c:axPos val="b"/><c:crossAx val="20"/></c:valAx>
			<c:valAx><c:axId val="20"/><c:scaling/><c:axPos val="l"/><c:crossAx val="10"/></c:valAx>
			</c:plotArea></c:chart></c:chartSpace>`;
		const model = view(source);
		expect(model.series[0]?.xValues).toEqual([10_000, null, 10_000_000, null]);
		expect(model.xAxis?.ticks).toEqual([10_000, 100_000, 1_000_000, 10_000_000]);
		const fixedMinimum = view(
			source
				.replace('<c:v>2</c:v>', '<c:v>-35</c:v>')
				.replace('<c:v>4</c:v>', '<c:v>1.9173</c:v>')
				.replace(
					'<c:scaling/><c:axPos val="l"/>',
					'<c:scaling><c:min val="-35"/></c:scaling><c:axPos val="l"/>',
				),
		);
		expect(fixedMinimum.valueAxis?.ticks).toEqual([-35, -30, -25, -20, -15, -10, -5, 0, 5]);
	});
	it('draws scatter groups sharing the same axes with their own line styles', () => {
		const scatter = (style: string, name: string, seriesId: number, x: number, axisIds: string) =>
			`<c:scatterChart><c:scatterStyle val="${style}"/><c:ser><c:idx val="${seriesId}"/><c:order val="${seriesId}"/>
				<c:tx><c:v>${name}</c:v></c:tx>
				<c:xVal><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>${x}</c:v></c:pt></c:numLit></c:xVal>
				<c:yVal><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit></c:yVal>
			</c:ser>${axisIds}</c:scatterChart>`;
		const primary = '<c:axId val="10"/><c:axId val="20"/>';
		const source = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
			<c:chart><c:plotArea>
			${scatter('smoothMarker', 'Curve', 0, 1, primary)}
			${scatter('marker', 'Reference', 1, 20, primary)}
			${scatter('lineMarker', 'Other axes', 2, 40, '<c:axId val="30"/><c:axId val="40"/>')}
			</c:plotArea><c:legend/></c:chart></c:chartSpace>`;
		const model = view(source);
		expect(model.series.map(({ name, showLine, xValues }) => [name, showLine, xValues])).toEqual([
			['Curve', true, [1]],
			['Reference', false, [20]],
		]);
		expect(render(source)).toContain('>Reference</text>');
	});
	it('maps logarithmic powers evenly and reverses the value axis', () => {
		const model = view(
			xml(
				'',
				'',
				'<c:logBase val="10"/><c:min val="1"/><c:max val="100"/><c:orientation val="maxMin"/>',
			),
		);
		expect(model.valueAxis?.ticks).toEqual([1, 10, 100]);
		const scale = model.valueAxis!;
		expect(chartAxisRatio(1, scale, model.axes?.value)).toBe(1);
		expect(chartAxisRatio(10, scale, model.axes?.value)).toBeCloseTo(0.5);
		expect(chartAxisRatio(100, scale, model.axes?.value)).toBe(0);
	});
	it('suppresses deleted axis labels without suppressing its gridlines', () => {
		const svg = render(xml('<c:delete val="1"/><c:majorGridlines/>', '<c:delete val="1"/>'));
		expect(svg).not.toContain('<text ');
		expect(svg).toContain('stroke="#D9D9D9"');
	});
	it('uses the native numeric format rather than a raw fraction', () => {
		const svg = render(
			xml(
				'<c:numFmt formatCode="0%" sourceLinked="0"/><c:majorUnit val="0.5"/>',
				'',
				'<c:min val="0"/><c:max val="1"/>',
			),
		);
		expect(svg).toContain('>50%</text>');
	});
});
