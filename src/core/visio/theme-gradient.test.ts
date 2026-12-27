import { describe, expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { linearGradientEndpoints } from './theme-gradient';
import { generatedTheme, placeholder, themeFixture } from './theme-fixtures';
import { cell, row, section } from './test-fixtures';

const stop = (position: number, color = '<a:schemeClr val="phClr"/>') =>
	`<a:gs pos="${position}">${color}</a:gs>`;
const gradient = (
	options: {
		angle?: string;
		extra?: string;
		attributes?: string;
		stops?: string;
		linear?: string;
	} = {},
) =>
	`<a:gradFill rotWithShape="1" ${options.attributes ?? ''}><a:gsLst>${options.stops ?? stop(0) + stop(100000, '<a:srgbClr val="FFFFFF"/>')}</a:gsLst>${options.linear ?? `<a:lin ang="${options.angle ?? '5400000'}" scaled="0"/>`}${options.extra ?? ''}</a:gradFill>`;
async function parse(fill = gradient(), contents = '') {
	const document = await parseVsdx(
		await themeFixture({
			theme: generatedTheme({ fill }),
			contents: cell('Width', 4) + cell('Height', 2) + contents,
		}),
	);
	return { shape: document.pages[0]!.shapes[0]!, diagnostics: document.diagnostics };
}
describe('normalized Visio theme gradients', () => {
	it('normalizes clockwise vertical gradients into y-up inches', async () => {
		const result = await parse();
		expect(result.shape.style.fill).toBe('#123456');
		expect(result.shape.style.fillGradient).toEqual({
			type: 'linear',
			start: [2, 2],
			end: [2, 0],
			interpolation: 'sigma-gamma22',
			stops: [
				{ offset: 0, color: '#123456', opacity: 1 },
				{ offset: 1, color: '#ffffff', opacity: 1 },
			],
		});
		expect(result.diagnostics.some((item) => item.code.startsWith('unsupported-'))).toBe(false);
		expect(result.diagnostics.map((item) => item.code)).toContain('unverified-gradient-raster');
	});
	it('projects nonsquare bounds instead of stretching the direction', () => {
		const endpoints = linearGradientEndpoints(4, 2, 45 * 60_000);
		expect(endpoints.start[0]).toBeCloseTo(0.5);
		expect(endpoints.start[1]).toBeCloseTo(2.5);
		expect(endpoints.end[0]).toBeCloseTo(3.5);
		expect(endpoints.end[1]).toBeCloseTo(-0.5);
	});
	it.each([
		[0, [0, 1], [4, 1]],
		[90, [2, 2], [2, 0]],
		[180, [4, 1], [0, 1]],
		[270, [2, 0], [2, 2]],
	])('normalizes cardinal angle %i', (angle, start, end) => {
		expect(linearGradientEndpoints(4, 2, Number(angle) * 60_000)).toEqual({ start, end });
	});
	it('resolves placeholder, scheme, shade/tint and alpha stop properties', async () => {
		const result = await parse(
			gradient({
				stops:
					stop(
						0,
						'<a:srgbClr val="FFFFFF"><a:shade val="50000"/><a:alpha val="50000"/></a:srgbClr>',
					) +
					stop(24000, '<a:srgbClr val="000000"><a:tint val="50000"/></a:srgbClr>') +
					stop(54000, '<a:schemeClr val="lt1"/>'),
			}),
		);
		expect(result.shape.style.fillGradient?.stops).toEqual([
			{ offset: 0, color: '#bcbcbc', opacity: 0.5 },
			{ offset: 0.24, color: '#bcbcbc', opacity: 1 },
			{ offset: 0.54, color: '#f0e0d0', opacity: 1 },
		]);
	});
	it('ignores scaled, flip and tileRect as required specifically by MS-VSDX', async () => {
		const baseline = await parse();
		const ignored = await parse(
			gradient({
				linear: '<a:lin ang="5400000" scaled="1"/>',
				attributes: 'flip="xy"',
				extra: '<a:tileRect l="40000" r="-20000"/>',
			}),
		);
		expect(ignored.shape.style.fillGradient).toEqual(baseline.shape.style.fillGradient);
	});
	it('preserves coincident stops and the theme last-stop position', async () => {
		const result = await parse(gradient({ stops: stop(0) + stop(0) + stop(82000) }));
		expect(result.shape.style.fillGradient?.stops.map((item) => item.offset)).toEqual([0, 0, 0.82]);
	});
	it.each([
		gradient({ angle: '5bad' }),
		gradient({ stops: stop(0) }),
		gradient({ stops: stop(0) + stop(100001) }),
		gradient({
			stops: stop(0) + stop(100000, '<a:schemeClr val="phClr"><a:gray/></a:schemeClr>'),
		}),
	])('leaves unsupported gradients as diagnosed solid fallbacks', async (fill) => {
		const result = await parse(fill);
		expect(result.shape.style.fillGradient).toBeUndefined();
		expect(result.shape.style.fill).toBe('#123456');
		expect(result.diagnostics.some((item) => item.code === 'unsupported-theme-gradient')).toBe(
			true,
		);
	});
	it('lets the angle, direction and stops of the shape override the theme one by one', async () => {
		expect(
			(await parse(gradient(), cell('FillGradientAngle', 0))).shape.style.fillGradient,
		).toEqual(expect.objectContaining({ type: 'linear', start: [0, 1], end: [4, 1] }));
		expect(
			(await parse(gradient(), cell('FillGradientDir', 3))).shape.style.fillGradient,
		).toMatchObject({ type: 'radial', center: [2, 1] });
		const themed = row(1, '', cell('GradientStopColor', 'Themed'));
		const own = section('FillGradient', row(0, '', cell('GradientStopColor', '#ff0000')) + themed);
		expect((await parse(gradient(), own)).shape.style.fillGradient?.stops).toEqual([
			{ offset: 0, color: '#ff0000', opacity: 1 },
			{ offset: 1, color: '#ffffff', opacity: 1 },
		]);
	});
	it.each([
		['circle', undefined, 'radial'],
		['circle', '50000,130000,50000,-30000', 'radial'],
		['rect', '50000,50000,50000,50000', 'regions'],
		['shape', '50000,50000,50000,50000', 'regions'],
		['circle', '10000,20000,30000,40000', 'linear'],
	])('reads the path gradient %s %s', async (path, rect, type) => {
		const [l, t, r, b] = rect?.split(',') ?? [];
		const inner = rect ? `<a:fillToRect l="${l}" t="${t}" r="${r}" b="${b}"/>` : '';
		const result = await parse(gradient({ linear: `<a:path path="${path}">${inner}</a:path>` }));
		expect(result.shape.style.fillGradient?.type).toBe(type);
	});
	it('counts the rows up to the first that lies before the one above it', async () => {
		const read = async (stops: string) => (await parse(gradient({ stops }))).shape.style;
		expect(
			(await read(stop(0) + stop(70000) + stop(30000))).fillGradient?.stops.map((s) => s.offset),
		).toEqual([0, 0.7]);
		const nothing = await read(stop(80000) + stop(20000));
		expect(nothing.fillGradient).toBeUndefined();
		expect(nothing.fill).toBe('none');
	});
	it.each([0, 1])('is on when the cell is themed, over fill pattern %s', async (pattern) => {
		const { shape } = await parse(
			gradient(),
			cell('FillPattern', pattern) + cell('FillGradientEnabled', 'Themed'),
		);
		expect(shape.style.fillGradient?.stops).toHaveLength(2);
	});
	it.each([0, 1])(
		'paints the white stop of the root when only the shape turns a gradient on (pattern %s)',
		async (pattern) => {
			const contents =
				cell('FillPattern', pattern) +
				cell('FillForegnd', '#112233') +
				cell('FillGradientEnabled', 1);
			const { shape } = await parse(placeholder, contents);
			expect(shape.style.fillGradient).toBeUndefined();
			expect(shape.style.fill).toBe('#ffffff');
		},
	);
	it('honors cached disabled gradients and solid literal overrides', async () => {
		expect(
			(await parse(gradient(), cell('FillGradientEnabled', 0))).shape.style.fillGradient,
		).toBeUndefined();
		expect(
			(await parse(gradient(), cell('FillForegnd', '#112233'))).shape.style.fillGradient,
		).toBeUndefined();
	});
});
