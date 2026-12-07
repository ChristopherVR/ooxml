import { describe, expect, it } from 'vitest';
import { setChartGroupDecorations } from './edit/group-decorations';
import { setChartGroupOptions } from './edit/group-options';
import { rotatedAxisPosition } from './edit/type-axes';
import { setChartGrouping, setChartType } from './edit/type';
import { parsePattern } from './number-format-pattern';
import { parseChartSpace } from './parse-space';
import { resolveRegionCode } from './region-map/alias';
import { chartThemePalette, renderChartSpaceSvg } from './render/render-space';
import { chartAppearance } from './render/chart-appearance';
import { chartSummaryFromSpace } from './render/summary-from-space';

// A name read from a chart part (a plot-area child element, an axis position,
// a number-format colour token, a category label, a scheme colour name) is looked up in a plain
// table. A name that is only a member of Object.prototype must read as an unknown name.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];
const UNKNOWN = 'notAName';

const C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"';
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

const series = (idx: number, extra = ''): string =>
	`<c:ser><c:idx val="${idx}"/><c:order val="${idx}"/>${extra}` +
	`<c:val><c:numLit><c:ptCount val="3"/><c:pt idx="0"><c:v>1</c:v></c:pt>` +
	`<c:pt idx="1"><c:v>3</c:v></c:pt><c:pt idx="2"><c:v>2</c:v></c:pt></c:numLit></c:val></c:ser>`;

const axes = (position = 'b'): string =>
	`<c:catAx><c:axId val="1"/><c:scaling/><c:axPos val="${position}"/><c:crossAx val="2"/></c:catAx>` +
	`<c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`;

const chart = (plot: string): string =>
	`<c:chartSpace ${C} ${A}><c:chart><c:plotArea>${plot}</c:plotArea></c:chart></c:chartSpace>`;

/** A bar chart whose first plot-area child element is `<c:NAME>` holding a series. */
const withStrayElement = (name: string): string =>
	chart(
		`<c:${name}>${series(0)}<c:axId val="1"/><c:axId val="2"/></c:${name}>` +
			`<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${series(1)}` +
			`<c:axId val="1"/><c:axId val="2"/></c:barChart>${axes()}`,
	);

const parse = (xml: string) => parseChartSpace(xml).chartSpace;

describe('chart plot-area child names', () => {
	for (const name of PROTOTYPE_NAMES) {
		it(`ignores a <c:${name}> plot-area child like an unknown element`, () => {
			const plot = parse(withStrayElement(name)).plotArea;
			expect(plot.groups.map((group) => group.element)).toEqual(['barChart']);
			expect(plot.axes.map((axis) => axis.kind)).toEqual(['cat', 'val']);
			expect(plot).toEqual(parse(withStrayElement(UNKNOWN)).plotArea);
		});

		it(`edits a chart with a <c:${name}> plot-area child like one with an unknown element`, () => {
			const space = parse(withStrayElement(name));
			const unknown = parse(withStrayElement(UNKNOWN));
			expect(setChartGrouping(space, 'stacked').plotArea).toEqual(
				setChartGrouping(unknown, 'stacked').plotArea,
			);
			expect(setChartGroupOptions(space, 0, { gapWidth: 80 }).plotArea).toEqual(
				setChartGroupOptions(unknown, 0, { gapWidth: 80 }).plotArea,
			);
			const decorate = { dropLines: {} };
			expect(setChartGroupDecorations(space, decorate).plotArea).toEqual(
				setChartGroupDecorations(unknown, decorate).plotArea,
			);
		});
	}
});

describe('chart axis position names', () => {
	it('still swaps a real position', () => {
		expect(rotatedAxisPosition('b')).toBe('l');
		expect(rotatedAxisPosition(undefined)).toBeUndefined();
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`rotates an axis at ${name} like an unknown position`, () => {
			expect(rotatedAxisPosition(UNKNOWN)).toBe(UNKNOWN);
			expect(rotatedAxisPosition(name)).toBe(name);
		});

		it(`keeps an axPos ${name} through a column to bar switch`, () => {
			const space = parse(
				chart(
					`<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${series(0)}` +
						`<c:axId val="1"/><c:axId val="2"/></c:barChart>${axes(name)}`,
				),
			);
			const next = setChartType(space, { kind: 'bar', barDirection: 'bar' });
			expect(next.plotArea.axes[0]?.position).toBe(name);
		});
	}
});

describe('chart number-format colour tokens', () => {
	it('still reads a real named colour', () => {
		expect(parsePattern('[Red]0')?.color).toBe('#FF0000');
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`reads [${name}] like an unknown colour token`, () => {
			const code = `[${name}]0.00`;
			expect(parsePattern(code)?.color).toBe(parsePattern(`[${UNKNOWN}]0.00`)?.color);
			expect(parsePattern(code)?.color).toBeUndefined();
		});
	}
});

describe('chart region-map labels', () => {
	it('still resolves a real alias', () => {
		expect(resolveRegionCode('Nigeria')).toBe('NG');
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`resolves the category label ${name} like an unknown label`, () => {
			expect(resolveRegionCode(name)).toBeUndefined();
			expect(resolveRegionCode(name)).toBe(resolveRegionCode(UNKNOWN));
		});
	}
});

const fillSeries = (scheme: string): string =>
	series(0, `<c:spPr><a:solidFill><a:schemeClr val="${scheme}"/></a:solidFill></c:spPr>`);

const shadowSeries = (scheme: string): string =>
	series(
		0,
		`<c:spPr><a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000">` +
			`<a:schemeClr val="${scheme}"/></a:outerShdw></a:effectLst></c:spPr>`,
	);

const barChartWith = (body: string): string =>
	chart(
		`<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${body}` +
			`<c:axId val="1"/><c:axId val="2"/></c:barChart>${axes()}`,
	);

const render = (xml: string): string =>
	renderChartSpaceSvg(parse(xml), { width: 400, height: 300 });

describe('chart scheme colour names', () => {
	it('still resolves a real scheme colour', () => {
		expect(render(barChartWith(fillSeries('accent3')))).not.toBe(
			render(barChartWith(fillSeries(UNKNOWN))),
		);
	});

	const textEntry = (scheme: string, part: 'color' | 'shadow') => ({
		sourceXml: '',
		...(part === 'color'
			? { textColor: { kind: 'scheme' as const, value: scheme, transforms: [] } }
			: {
					textEffectsXml:
						`<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
						`<a:outerShdw blurRad="50800" dist="38100" dir="2700000">` +
						`<a:schemeClr val="${scheme}"/></a:outerShdw></a:effectLst>`,
				}),
	});
	const appearance = (scheme: string, part: 'color' | 'shadow') =>
		chartAppearance(
			chartSummaryFromSpace(parse(barChartWith(series(0))), {
				formatting: { entries: { title: textEntry(scheme, part) }, sourceXml: '' },
			}),
			chartThemePalette(undefined),
		);

	for (const name of PROTOTYPE_NAMES) {
		it(`renders a series fill with schemeClr ${name} like an unknown name`, () => {
			expect(render(barChartWith(fillSeries(name)))).toBe(
				render(barChartWith(fillSeries(UNKNOWN))),
			);
		});

		it(`renders a series shadow with schemeClr ${name} like an unknown name`, () => {
			expect(render(barChartWith(shadowSeries(name)))).toBe(
				render(barChartWith(shadowSeries(UNKNOWN))),
			);
		});

		it(`resolves a chart text colour with schemeClr ${name} like an unknown name`, () => {
			expect(appearance(name, 'color')).toEqual(appearance(UNKNOWN, 'color'));
		});

		it(`resolves a chart text shadow with schemeClr ${name} like an unknown name`, () => {
			expect(appearance(name, 'shadow')).toEqual(appearance(UNKNOWN, 'shadow'));
		});
	}
});
