import { describe, expect, it } from 'vitest';
import { parseChartSpace } from '../parse-space';
import { strokeAttributes } from './chart-svg-analysis';
import { renderChartSpaceSvg } from './render-space';

// A dash preset name read from the file is looked up in a table of
// real presets; a name that is only a member of Object.prototype is an unknown name.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];

const C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

const chartWithTrendlineDash = (dash: string): string =>
	`<c:chartSpace ${C} ${A}><c:chart><c:plotArea><c:lineChart><c:grouping val="standard"/>` +
	`<c:ser><c:idx val="0"/><c:order val="0"/>` +
	`<c:trendline><c:spPr><a:ln w="25400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>` +
	`<a:prstDash val="${dash}"/></a:ln></c:spPr><c:trendlineType val="linear"/></c:trendline>` +
	`<c:val><c:numLit><c:ptCount val="3"/><c:pt idx="0"><c:v>1</c:v></c:pt>` +
	`<c:pt idx="1"><c:v>3</c:v></c:pt><c:pt idx="2"><c:v>2</c:v></c:pt></c:numLit></c:val></c:ser>` +
	`<c:axId val="1"/><c:axId val="2"/></c:lineChart>` +
	`<c:catAx><c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>` +
	`<c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>` +
	`</c:plotArea></c:chart></c:chartSpace>`;

const render = (dash: string): string =>
	renderChartSpaceSvg(parseChartSpace(chartWithTrendlineDash(dash)).chartSpace, {
		width: 400,
		height: 300,
	});

describe('chart stroke dash names', () => {
	it('still draws a real preset dashed', () => {
		expect(strokeAttributes({ color: '#000', width: 2, dash: 'dash' })).toContain(
			'stroke-dasharray=',
		);
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`reads ${name} like an unknown dash name`, () => {
			const unknown = strokeAttributes({ color: '#000', width: 2, dash: 'notADash' });
			expect(strokeAttributes({ color: '#000', width: 2, dash: name })).toBe(unknown);
			expect(unknown).not.toContain('stroke-dasharray');
		});

		it(`renders a trendline with dash ${name} like an unknown name`, () => {
			expect(render(name)).toBe(render('notADash'));
		});
	}
});
