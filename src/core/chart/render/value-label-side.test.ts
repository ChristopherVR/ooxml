import { describe, expect, it } from 'vitest';
import { parseChartSpace } from '../parse-space';
import { renderChartSpaceSvg } from './render-space';

const chartXml = (barDir: 'bar' | 'col', orientation: 'minMax' | 'maxMin', tickLblPos: string) =>
	`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir val="${barDir}"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strLit><c:ptCount val="3"/><c:pt idx="0"><c:v>Alpha</c:v></c:pt><c:pt idx="1"><c:v>Bravo</c:v></c:pt><c:pt idx="2"><c:v>Charlie</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:ptCount val="3"/><c:pt idx="0"><c:v>20</c:v></c:pt><c:pt idx="1"><c:v>30</c:v></c:pt><c:pt idx="2"><c:v>40</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val="10"/><c:axId val="20"/></c:barChart><c:catAx><c:axId val="10"/><c:scaling><c:orientation val="${orientation}"/></c:scaling><c:axPos val="${barDir === 'bar' ? 'l' : 'b'}"/><c:crossAx val="20"/></c:catAx><c:valAx><c:axId val="20"/><c:scaling><c:min val="0"/><c:max val="100"/></c:scaling><c:axPos val="${barDir === 'bar' ? 'b' : 'l'}"/><c:majorUnit val="50"/><c:tickLblPos val="${tickLblPos}"/><c:crossAx val="10"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`;

const labelAt = (svg: string, label: string) => {
	const match = new RegExp(`<text x="([0-9.-]+)" y="([0-9.-]+)"[^>]*>${label}</text>`, 'u').exec(
		svg,
	);
	if (!match) throw new Error(`Expected the label ${label}`);
	return { x: Number(match[1]), y: Number(match[2]) };
};

describe('value axis label side (#690)', () => {
	// PowerPoint: nextTo and low at the low end of the category axis, high at its high end,
	// and a maxMin category axis swaps the two ends.
	it.each([
		['minMax', 'nextTo', 'bottom'],
		['minMax', 'high', 'top'],
		['maxMin', 'high', 'bottom'],
		['maxMin', 'nextTo', 'top'],
		['maxMin', 'low', 'top'],
	] as const)('puts bar value labels for %s %s at the %s', (orientation, position, side) => {
		const svg = renderChartSpaceSvg(
			parseChartSpace(chartXml('bar', orientation, position)).chartSpace,
			{
				width: 480,
				height: 300,
			},
		);
		const { y } = labelAt(svg, '100');
		if (side === 'top') expect(y).toBeLessThan(40);
		else expect(y).toBeGreaterThan(260);
	});

	it.each([
		['minMax', 'nextTo', 'left'],
		['minMax', 'high', 'right'],
		['maxMin', 'high', 'left'],
		['maxMin', 'nextTo', 'right'],
	] as const)('puts column value labels for %s %s on the %s', (orientation, position, side) => {
		const svg = renderChartSpaceSvg(
			parseChartSpace(chartXml('col', orientation, position)).chartSpace,
			{
				width: 480,
				height: 300,
			},
		);
		const { x } = labelAt(svg, '100');
		if (side === 'left') expect(x).toBeLessThan(60);
		else expect(x).toBeGreaterThan(420);
	});
});
