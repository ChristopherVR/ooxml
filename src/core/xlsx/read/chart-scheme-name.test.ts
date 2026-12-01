// The chart reader maps a file-supplied scheme colour name to a theme index
// through a table. A name that only `Object.prototype` defines (`constructor`, `toString`,
// `__proto__`) must read as unknown, exactly like `nope`, and not as a theme index.
import { describe, expect, it } from 'vitest';
import { parseChart } from './chart';

const ANCHOR = { from: { row: 0, col: 0, colOffset: 0, rowOffset: 0 } };

const chartXml = (scheme: string): string =>
	`<?xml version="1.0" encoding="UTF-8"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>
<c:ser><c:idx val="0"/><c:order val="0"/>
<c:spPr><a:solidFill><a:schemeClr val="${scheme}"/></a:solidFill></c:spPr>
<c:val><c:numRef><c:f>Sheet1!$B$1:$B$3</c:f></c:numRef></c:val></c:ser>
<c:axId val="1"/><c:axId val="2"/></c:barChart>
<c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx>
</c:plotArea></c:chart></c:chartSpace>`;

const seriesColour = (scheme: string) =>
	parseChart(chartXml(scheme), ANCHOR, 'xl/charts/chart1.xml').series[0]?.color;

describe('chart reader: scheme colour names are looked up as own properties', () => {
	it('maps a real scheme colour name to its theme index', () => {
		expect(seriesColour('accent1')).toEqual({ theme: 4 });
		expect(seriesColour('folHlink')).toEqual({ theme: 11 });
	});

	it('reads an unknown name as no colour', () => {
		expect(seriesColour('nope')).toBeUndefined();
	});

	it.each(['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'])(
		'reads the Object.prototype member name %s as no colour',
		(name) => {
			expect(seriesColour(name)).toBeUndefined();
		},
	);
});
