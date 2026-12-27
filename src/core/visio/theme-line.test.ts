import { describe, expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { generatedTheme, themeFixture } from './theme-fixtures';
import { cell } from './test-fixtures';
async function parse(
	options: { width?: string; line?: string; effects?: string; contents?: string } = {},
) {
	const theme = generatedTheme()
		.replaceAll('<a:ln>', `<a:ln w="${options.width ?? '12700'}" ${options.line ?? ''}>`)
		.replace(
			'</a:fmtScheme>',
			`<a:effectStyleLst><a:effectStyle><a:effectLst>${options.effects ?? ''}</a:effectLst></a:effectStyle></a:effectStyleLst></a:fmtScheme>`,
		);
	const document = await parseVsdx(
		await themeFixture({
			theme,
			contents: cell('LineWeight', 'Themed') + (options.contents ?? ''),
		}),
	);
	return { style: document.pages[0]!.shapes[0]!.style, diagnostics: document.diagnostics };
}
describe('Visio theme line widths and unresolved effects', () => {
	it('converts theme EMUs and preserves literal cached overrides', async () => {
		expect((await parse()).style.lineWidth).toBeCloseTo(1 / 72, 14);
		expect((await parse({ contents: cell('LineWeight', 0.02) })).style.lineWidth).toBe(0.02);
	});
	it('resolves connector theme widths using the saved Quick Style type', async () => {
		for (const [type, matrix, width] of [
			[1, 1, 1 / 72],
			[3, 3, 1 / 72],
			// Past the three formats of a connector scheme, one of Visio's own IDs (42) gives the root
			// style. This drawing has none, so the weight stays at its default.
			[3, 4, 0.01],
			[2, 4, 1 / 72],
		] as const)
			expect(
				(
					await parse({
						contents: cell('QuickStyleType', type) + cell('QuickStyleLineMatrix', matrix),
					})
				).style.lineWidth,
			).toBeCloseTo(width, 14);
	});
	it.each(['bad', '-1', '20116801', '12345.67'])(
		'retains cached-value diagnostics for invalid line width %s',
		async (width) => {
			const result = await parse({ width });
			expect(result.style.lineWidth).toBe(0.01);
			expect(
				result.diagnostics.some(
					(item) => item.code === 'missing-cached-value' && item.message.includes('LineWeight'),
				),
			).toBe(true);
		},
	);
	it('resolves caps and draws a compound theme line as the single stroke Visio draws', async () => {
		const result = await parse({
			line: 'cap="rnd" cmpd="dbl"',
			contents: cell('LineCap', 'Themed'),
		});
		expect(result.style.lineCap).toBe('round');
		expect(result.diagnostics.map((item) => item.code)).not.toContain('unresolved-line-cap');
		expect(result.diagnostics.some((item) => item.code.startsWith('unsupported-'))).toBe(false);
	});
	it('reports actual selected shadow effects without fabricating empty effects', async () => {
		const contents = cell('QuickStyleEffectsMatrix', 1) + cell('ShdwPattern', 'Themed');
		const shadow = await parse({
			effects: '<a:innerShdw><a:srgbClr val="000000"/></a:innerShdw>',
			contents,
		});
		expect(shadow.diagnostics.map((item) => item.code)).toContain('unsupported-theme-effects');
		for (const effects of ['', '<a:blur rad="1"/>'])
			expect(
				(await parse({ effects, contents })).diagnostics.map((item) => item.code),
			).not.toContain('unsupported-theme-effects');
	});
});

describe('what a theme adds to its lines', () => {
	const style = (rounding: number, start: number, end: number, pattern: number) =>
		`<v:lineStyle><v:lineEx rndg="${rounding}" start="${start}" startSize="1" end="${end}" endSize="3" pattern="${pattern}"/></v:lineStyle>`;
	const theme = generatedTheme().replace(
		'<v:fontStylesGroup>',
		`<v:lineStyles><v:fmtConnectorSchemeLineStyles>${style(0, 0, 0, 1)}${style(91440, 10, 4, 10)}</v:fmtConnectorSchemeLineStyles><v:fmtSchemeLineStyles>${style(0, 0, 0, 1)}${style(45720, 0, 0, 23)}</v:fmtSchemeLineStyles></v:lineStyles><v:fontStylesGroup>`,
	);
	const themed = ['LinePattern', 'Rounding', 'BeginArrow', 'BeginArrowSize', 'EndArrow'].map(
		(name) => cell(name, 'Themed'),
	);
	const read = async (contents: string) =>
		(
			await parseVsdx(
				await themeFixture({
					theme,
					contents: themed.join('') + cell('QuickStyleLineMatrix', 1) + contents,
				}),
			)
		).pages[0]!.shapes[0]!.style;
	it('reads the dash, corners and arrowheads of the matrix, counted from 0', async () => {
		expect(await read(cell('QuickStyleType', 2))).toMatchObject({
			linePattern: 23,
			rounding: 0.05,
			startArrow: 0,
			endArrow: 0,
		});
		expect(await read(cell('QuickStyleType', 3))).toMatchObject({
			linePattern: 10,
			rounding: 0.1,
			startArrow: 10,
			startArrowSize: 1,
			endArrow: 4,
			endArrowSize: 2,
		});
	});
	it('gives way to each cell the shape sets itself', async () => {
		const own = await read(
			cell('QuickStyleType', 3) + cell('LinePattern', 2) + cell('EndArrow', 0),
		);
		expect(own).toMatchObject({ linePattern: 2, rounding: 0.1, startArrow: 10, endArrow: 0 });
	});
});
