import { describe, expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { cell } from './test-fixtures';
import { generatedTheme, themeFixture } from './theme-fixtures';

const outer = (color: string) =>
	`<a:effectStyle><a:effectLst><a:outerShdw blurRad="38100" dist="25400" dir="5400000">${color}</a:outerShdw></a:effectLst></a:effectStyle>`;
const placeholder = (alpha: number) =>
	`<a:schemeClr val="phClr"><a:alpha val="${alpha}"/></a:schemeClr>`;
/** A theme whose styles all have a soft shadow just below the shape. */
const theme = (color = placeholder(40000), fill?: string) =>
	generatedTheme(fill ? { fill } : {}).replace(
		'</a:lnStyleLst></a:fmtScheme>',
		`</a:lnStyleLst><a:effectStyleLst>${outer(color).repeat(6)}</a:effectStyleLst></a:fmtScheme>`,
	);
const themed = (...names: string[]) =>
	names.map((name) => cell(name, 'Themed', 'THEMEVAL()')).join('');
async function parse(contents: string, pageCells = '', source = theme()) {
	const document = await parseVsdx(await themeFixture({ theme: source, contents, pageCells }));
	return { style: document.pages[0]!.shapes[0]!.style, diagnostics: document.diagnostics };
}
const matrix = cell('QuickStyleEffectsMatrix', 1);
const rest = themed(
	'ShdwForegnd',
	'ShdwForegndTrans',
	'ShapeShdwType',
	'ShapeShdwOffsetX',
	'ShapeShdwOffsetY',
	'ShapeShdwBlur',
	'ShapeShdwScaleFactor',
);

describe('themed shadow cells', () => {
	it('leaves each themed cell of a shadow that is on to the theme', async () => {
		const { style } = await parse(matrix + cell('ShdwPattern', 1) + rest);
		const whole = await parse(matrix + themed('ShdwPattern') + rest);
		expect(style.shadow).toEqual(whole.style.shadow);
		expect(style.shadow).toMatchObject({ opacity: 0.4 });
		expect(style.shadow!.color).not.toBe('#000000');
		expect(style.shadow!.offsetX).toBeCloseTo(0);
		expect(style.shadow!.offsetY).toBeCloseTo(-25400 / 914400);
		expect(style.shadow!.blur).toBeCloseTo(38100 / 914400);
	});
	it('keeps the cells that are saved', async () => {
		const { style } = await parse(
			matrix +
				cell('ShdwPattern', 1) +
				rest.replace(themed('ShdwForegnd'), cell('ShdwForegnd', '#ff0000')),
		);
		expect(style.shadow).toMatchObject({ color: '#ff0000', opacity: 0.4 });
	});
	it('has no shadow when the pattern is 0', async () => {
		expect((await parse(matrix + cell('ShdwPattern', 0) + rest)).style.shadow).toBeUndefined();
	});
});

describe('ShapeShdwType', () => {
	const own =
		cell('ShdwPattern', 1) +
		cell('ShdwForegnd', '#ff0000') +
		cell('ShapeShdwOffsetX', 0.25) +
		cell('ShapeShdwOffsetY', -0.25) +
		cell('ShapeShdwBlur', 0.1);
	const page = cell('ShdwOffsetX', 0.5) + cell('ShdwOffsetY', -0.375);
	it('takes the offset of the page for type 0, without a blur', async () => {
		const { style } = await parse(own + cell('ShapeShdwType', 0), page);
		expect(style.shadow).toMatchObject({ offsetX: 0.5, offsetY: -0.375, blur: 0 });
	});
	it("takes the shape's own offset for an offset shadow", async () => {
		const { style } = await parse(own + cell('ShapeShdwType', 1), page);
		expect(style.shadow).toMatchObject({ offsetX: 0.25, offsetY: -0.25, blur: 0.1 });
	});
});

describe('a theme gradient', () => {
	const gradient = `<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>`;
	const source = theme(undefined, gradient);
	it.each([0, 1, 5])('is painted when it is on, with fill pattern %i', async (pattern) => {
		const { style } = await parse(
			cell('FillPattern', pattern, 'THEMEVAL(&quot;FillPattern&quot;,0)') +
				cell('FillGradientEnabled', 1),
			'',
			source,
		);
		expect(style.fillGradient?.stops.at(-1)?.color).toBe('#ffffff');
		expect(style.fill).not.toBe('none');
		expect(style.fillPattern).toBeUndefined();
	});
	it('ignores the fill transparency', async () => {
		const { style } = await parse(
			cell('FillGradientEnabled', 1) + cell('FillForegndTrans', 0.5),
			'',
			source,
		);
		expect(style.fillOpacity).toBe(1);
	});
	it('stays off when the switch is off', async () => {
		const { style } = await parse(
			cell('FillPattern', 0) + cell('FillGradientEnabled', 0),
			'',
			source,
		);
		expect(style.fillGradient).toBeUndefined();
		expect(style.fill).toBe('none');
	});
});
