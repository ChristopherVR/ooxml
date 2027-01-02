import { describe, expect, it } from 'vitest';

import { setChartExCategories, setChartExSeriesValues, renameChartExSeries } from '../edit';
import { chartExEditsAsLiterals } from './literal-data';
import type { ChartExSpace } from './model';
import { parseChartExSpace } from './parse';
import { writeChartExSpace } from './write';

const XML =
	'<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chartData><cx:data id="0">' +
	'<cx:strDim type="cat"><cx:f>Sheet1!$A$2:$A$3</cx:f><cx:nf>Sheet1!$A$1</cx:nf><cx:lvl ptCount="2" name="Item"><cx:pt idx="0">a</cx:pt><cx:pt idx="1">b</cx:pt></cx:lvl></cx:strDim>' +
	'<cx:numDim type="size"><cx:f>Sheet1!$B$2:$B$3</cx:f><cx:lvl ptCount="2" formatCode="0.0"><cx:pt idx="0">1</cx:pt><cx:pt idx="1">2</cx:pt></cx:lvl></cx:numDim>' +
	'</cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="sunburst">' +
	'<cx:tx><cx:txData><cx:f>Sheet1!$B$1</cx:f><cx:v>S</cx:v></cx:txData></cx:tx><cx:dataId val="0"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>';

const source = (): ChartExSpace => parseChartExSpace(XML).chartExSpace;
const saved = (edit: (space: ChartExSpace) => ChartExSpace) => {
	const before = source();
	return writeChartExSpace(chartExEditsAsLiterals(before, edit(before)));
};
const references = (xml: string) =>
	[...xml.matchAll(/<cx:n?f[^>]*>([^<]*)/gu)].map(([, formula]) => formula);

describe('chartExEditsAsLiterals', () => {
	it('keeps every reference that an edit leaves true', () => {
		expect(references(saved((space) => space))).toEqual([
			'Sheet1!$A$2:$A$3',
			'Sheet1!$A$1',
			'Sheet1!$B$2:$B$3',
			'Sheet1!$B$1',
		]);
	});

	it('writes a renamed category as literal data, with the name and the values kept', () => {
		const xml = saved((space) => setChartExCategories(space, ['x', 'b']));
		expect(references(xml)).toEqual(['Sheet1!$B$2:$B$3', 'Sheet1!$B$1']);
		expect(xml).toMatch(/<cx:strDim type="cat"><cx:lvl ptCount="2"[^>]*><cx:pt idx="0">x</u);
	});

	it('writes changed values and a changed series name as literals', () => {
		const xml = saved((space) =>
			renameChartExSeries(setChartExSeriesValues(space, 0, [1, 2, 3]), 0, 'T'),
		);
		expect(references(xml)).toEqual(['Sheet1!$A$2:$A$3', 'Sheet1!$A$1']);
		expect(xml).toContain('<cx:txData><cx:v>T</cx:v></cx:txData>');
		expect(xml).toMatch(/<cx:numDim type="size"><cx:lvl ptCount="3" formatCode="0.0">/u);
	});
});
