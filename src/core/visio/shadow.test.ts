import { describe, expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, shape } from './test-fixtures';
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
async function parse(
	contents: string,
	pageCells = '',
	source = theme(),
	styles: { rootCells?: string; fillStyle?: string } = {},
) {
	const document = await parseVsdx(
		await themeFixture({ theme: source, contents, pageCells, ...styles }),
	);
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
		// The first colour of the theme's variation, which Visio's own styles name.
		expect(style.shadow!.color).toBe('#123456');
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

describe('themed shadow cells of styles', () => {
	it('come from the fill style of the shape', async () => {
		const own = cell('QuickStyleShadowColor', 4) + matrix + cell('ShdwPattern', 1);
		const offset = cell('ShapeShdwType', 1) + cell('ShapeShdwOffsetX', 0.25);
		const fillStyle = own + rest + offset;
		const { style } = await parse('', '', theme(), { fillStyle });
		expect(style.shadow).toMatchObject({ offsetX: 0.25, opacity: 0.4 });
		expect(style.shadow!.color).toBe((await parse(fillStyle)).style.shadow!.color);
		expect(style.shadow!.color).not.toBe('#123456');
	});
	it('come from the root style where the effects of the theme are not used', async () => {
		const rootCells =
			cell('ShdwPattern', 1) + cell('ShapeShdwType', 1) + cell('ShapeShdwOffsetX', 0.5);
		const contents = cell('QuickStyleEffectsMatrix', 0) + themed('ShdwPattern') + rest;
		const { style } = await parse(contents, '', theme(), { rootCells });
		expect(style.shadow).toMatchObject({ offsetX: 0.5 });
	});
});

it('puts a shadow that is on beneath the shape where the theme style has none', async () => {
	const none = generatedTheme().replace(
		'</a:lnStyleLst></a:fmtScheme>',
		`</a:lnStyleLst><a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(6)}</a:effectStyleLst></a:fmtScheme>`,
	);
	const page = cell('ShdwOffsetX', 0.5) + cell('ShdwOffsetY', -0.5);
	const { style } = await parse(matrix + cell('ShdwPattern', 1) + rest, page, none);
	expect(style.shadow).toMatchObject({ offsetX: 0, offsetY: 0, blur: 0 });
});

it('drops the shadow of a group that hides what it draws itself', async () => {
	const shadow = cell('ShdwPattern', 1) + cell('ShapeShdwShow', 2);
	const read = async (mode: number) => {
		const group = shape(
			'1',
			cell('DisplayMode', mode) + rectangle + shadow + `<Shapes>${shape('2', rectangle)}</Shapes>`,
			'Type="Group"',
		);
		const document = await parseVsdx(
			await fixture({ pages: [{ id: '0', contents: `<Shapes>${group}</Shapes>` }] }),
		);
		return document.pages[0]!.shapes[0]!.style.shadow;
	};
	expect(await read(0)).toBeUndefined();
	expect(await read(1)).toMatchObject({ group: true });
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
	const degrees = (angle: number) => (angle * Math.PI) / 180;
	const slanted = (angle: number) =>
		cell('ShapeShdwType', 2) + cell('ShapeShdwObliqueAngle', degrees(angle));
	it.each([
		['an inner shadow', cell('ShapeShdwType', 3), page, { inner: true }],
		['that of the page', cell('ShapeShdwType', 0), page + cell('ShdwType', 3), { inner: true }],
		['a scaled one', cell('ShapeShdwScaleFactor', 0.5), page, { scale: 0.5 }],
		['one scaled too far', cell('ShapeShdwScaleFactor', 3), page, { scale: 2 }],
		[
			'a scaled one of the page',
			cell('ShapeShdwType', 0) + cell('ShapeShdwScaleFactor', 0.5),
			page + cell('ShdwScaleFactor', 1.5),
			{ scale: 1.5 },
		],
		['an oblique one', slanted(30), page, { oblique: degrees(30) }],
		[
			'an oblique one of the page',
			slanted(30).replace("V='2'", "V='0'").replace('V="2"', 'V="0"'),
			page + cell('ShdwType', 2) + cell('ShdwObliqueAngle', degrees(-20)),
			{ oblique: degrees(-20) },
		],
		// Visio 16 ignores the angle of another type and paints types it does not know as plain ones.
		['a plain one', cell('ShapeShdwType', 1) + cell('ShapeShdwObliqueAngle', 1), page, {}],
		['an unknown one', cell('ShapeShdwType', 9), page, {}],
	])('reads %s', async (_name, type, pageCells, expected) => {
		const { shadow } = (await parse(own + type, pageCells)).style;
		const { color: _c, opacity: _o, offsetX: _x, offsetY: _y, blur: _b, ...kind } = shadow!;
		expect(kind).toEqual(expected);
	});
	it.each([
		['without a size', cell('ShapeShdwScaleFactor', 0)],
		['with a size below nothing', cell('ShapeShdwScaleFactor', -0.5)],
		['that lies flat', slanted(90)],
		[
			'on the shape that nothing moves or blurs',
			cell('ShapeShdwType', 3) +
				['OffsetX', 'OffsetY', 'Blur'].map((name) => cell(`ShapeShdw${name}`, 0)).join(''),
		],
	])('has no shadow %s', async (_name, type) => {
		expect((await parse(own + type, page)).style.shadow).toBeUndefined();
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
