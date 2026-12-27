import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { parseVsdx } from './parser';
import { parseXml } from '../xml/index';
import { drawingColor, drawingPaint } from './theme-color';
import {
	drawingNamespace,
	generatedTheme,
	themeFixture,
	themeRelationship,
} from './theme-fixtures';
import { cell } from './test-fixtures';

async function parse(options: Parameters<typeof themeFixture>[0] = {}) {
	const document = await parseVsdx(await themeFixture(options));
	return { shape: document.pages[0]!.shapes[0]!, diagnostics: document.diagnostics };
}
describe('Visio theme colors', () => {
	it('resolves inherited theme selectors and matrix variants through the page', async () => {
		const result = await parse({
			pageCells: cell('VariationColorIndex', 3) + cell('VariationStyleIndex', 3),
		});
		expect(result.shape.style.fill).toBe('#789abc');
		expect(result.shape.style.lineColor).toBe('#789abc');
		expect(result.shape.text.color).toBe('#789abc');
		expect(result.diagnostics.some((item) => item.code === 'unsupported-color')).toBe(false);
	});
	it('uses explicit solid matrix colors before the placeholder color', async () => {
		const result = await parse({
			contents: cell('QuickStyleFillColor', 106) + cell('QuickStyleFillMatrix', 1),
		});
		expect(result.shape.style.fill).toBe('#ffffff');
	});
	it.each([
		[0, '#102030'],
		[1, '#f0e0d0'],
		[2, '#214365'],
		[7, '#cbed0f'],
		[8, '#ffeedd'],
		[100, '#123456'],
		[106, '#a9cbed'],
	])('resolves Quick Style color %i', async (index, expected) => {
		const result = await parse({ contents: cell('QuickStyleFillColor', index) });
		expect(result.shape.style.fill).toBe(expected);
	});
	it('reads 200-206 as variant colors and any other index as the first accent', async () => {
		const fill = async (contents: string) => (await parse({ contents })).shape.style.fill;
		expect(await fill(cell('QuickStyleFillColor', 201))).toBe('#f0e0d0');
		expect(await fill(cell('QuickStyleFillColor', 999))).toBe('#214365');
		expect(await fill(cell('QuickStyleFillColor', 50))).toBe('#214365');
		expect(await fill(cell('VariationColorIndex', 5))).toBe('#214365');
	});
	it('takes the first format for a matrix there is none of', async () => {
		const result = await parse({ contents: cell('QuickStyleFillMatrix', 99) });
		expect(result.shape.style.fill).toBe('#ffffff');
	});
	it('gives a connector matrix past its three formats the plain Quick Style color', async () => {
		const contents = cell('QuickStyleFillMatrix', 5) + cell('QuickStyleType', 3);
		const read = async (id: number) =>
			parse({
				contents,
				theme: generatedTheme({ effectId: id }),
				pageCells: cell('EffectSchemeIndex', id) + cell('ConnectorSchemeIndex', id),
			});
		expect((await read(60)).shape.style.fill).toBe('#123456');
		// Below 60 are Visio's own themes, which show the root style; this drawing has none it can prove.
		expect((await read(59)).shape.style.fill).toBe('#ffffff');
	});
	it('fades a solid theme fill by its alpha', async () => {
		const { shape } = await parse({
			theme: generatedTheme({
				fill: '<a:solidFill><a:schemeClr val="phClr"><a:alpha val="60000"/></a:schemeClr></a:solidFill>',
			}),
			contents: cell('FillForegndTrans', 'Themed'),
		});
		expect(shape.style.fill).toBe('#123456');
		expect(shape.style.fillOpacity).toBeCloseTo(0.6);
	});
	it('keeps the colors QuickStyleVariation names apart from the background', async () => {
		// The theme's background is FFEEDD; its second color (F0E0D0) hardly shows on it.
		const colors = ['Fill', 'Line', 'Font'].map((kind) => cell(`QuickStyle${kind}Color`, 1));
		const read = async (contents: string) => {
			const { style, text } = (await parse({ contents: colors.join('') + contents })).shape;
			return [style.fill, style.lineColor, text.color];
		};
		expect(await read('')).toEqual(['#f0e0d0', '#f0e0d0', '#f0e0d0']);
		expect(await read(cell('QuickStyleLineColor', 0) + cell('QuickStyleVariation', 10))).toEqual([
			'#102030',
			'#102030',
			'#102030',
		]);
		expect(await read(cell('QuickStyleFillColor', 0) + cell('QuickStyleVariation', 4))).toEqual([
			'#102030',
			'#102030',
			'#f0e0d0',
		]);
	});
	it('keeps saved literal colors authoritative without evaluating formulas', async () => {
		const result = await parse({
			contents: cell('FillForegnd', '#fedcba', 'THEMEVAL()+RUNADDON(&quot;bad&quot;)'),
		});
		expect(result.shape.style.fill).toBe('#fedcba');
	});
	it('uses a diagnostic and the base color for gradients', async () => {
		const result = await parse({
			theme: generatedTheme({
				fill: '<a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:shade val="50000"/></a:schemeClr></a:gs></a:gsLst></a:gradFill>',
			}),
		});
		expect(result.shape.style.fill).toBe('#123456');
		expect(result.diagnostics.some((item) => item.code === 'unsupported-theme-gradient')).toBe(
			true,
		);
	});
	it('supports bounded tint/shade matrix colors', async () => {
		expect(
			(
				await parse({
					theme: generatedTheme({
						fill: '<a:solidFill><a:srgbClr val="FFFFFF"><a:shade val="50000"/></a:srgbClr></a:solidFill>',
					}),
				})
			).shape.style.fill,
		).toBe('#bcbcbc');
	});
	it.each([
		{ omitTheme: true },
		{ external: true },
		{ contents: cell('ColorSchemeIndex', 65535) },
		{ contents: cell('QuickStyleFillMatrix', 'Themed', '1+3') },
		{ contents: cell('QuickStyleType', 'Themed') },
		{ contents: cell('ColorSchemeIndex', 'oops') },
		{ pageCells: cell('ColorSchemeIndex', 65534) },
	])('retains unresolved diagnostics for unsupported theme cases (%j)', async (options) => {
		const result = await parse(options);
		expect(result.shape.style.fill).toBe('#ffffff');
		expect(
			result.diagnostics.some(
				(item) => item.code === 'unsupported-color' && item.message.includes('FillForegnd'),
			),
		).toBe(true);
	});
	it('uses the default formats of Visio for a color scheme chosen alone', async () => {
		const read = async (matrix: number) =>
			(
				await parse({
					contents: cell('EffectSchemeIndex', 0) + cell('QuickStyleFillMatrix', matrix),
				})
			).shape.style.fill;
		expect(await read(1)).toBe('#f0e0d0');
		expect(await read(5)).toBe('#123456');
	});
	it('says that the background of a hatch over a theme of Visio itself is a guess', async () => {
		const codes = async (id: number, pattern: number) =>
			(
				await parse({
					theme: generatedTheme({ colorId: id, effectId: id }),
					pageCells: ['Color', 'Effect', 'Connector']
						.map((name) => cell(`${name}SchemeIndex`, id))
						.join(''),
					contents: cell('FillBkgnd', 'Themed', 'THEMEVAL()') + cell('FillPattern', pattern),
				})
			).diagnostics.map((item) => item.code);
		expect(await codes(42, 3)).toContain('approximate-theme-background');
		expect(await codes(42, 1)).not.toContain('approximate-theme-background');
		expect(await codes(60, 3)).not.toContain('approximate-theme-background');
	});
	it('does not miss a gradient cell that no theme would fill', async () => {
		// The effect scheme names a theme of Visio's own that the drawing does not hold.
		const { diagnostics } = await parse({ contents: cell('EffectSchemeIndex', 41) });
		expect(diagnostics.filter((item) => item.message.includes('FillGradientEnabled'))).toEqual([]);
	});
	it('does not let unrelated visibility flags block fill resolution', async () => {
		expect((await parse({ contents: cell('QuickStyleVariation', 2) })).shape.style.fill).toBe(
			'#123456',
		);
	});
	it('uses explicit local variant choices before page values', async () => {
		const result = await parse({
			pageCells: cell('VariationColorIndex', 3),
			contents: cell('VariationColorIndex', 1),
		});
		expect(result.shape.style.fill).toBe('#345678');
	});
	it('selects the effect component independently from the color component', async () => {
		const result = await parse({
			theme: generatedTheme({ effectId: 73 }),
			pageCells: cell('EffectSchemeIndex', 73),
		});
		expect(result.shape.style.fill).toBe('#123456');
	});
	it('takes the last of theme parts that repeat a component ID', async () => {
		const zip = await JSZip.loadAsync(await themeFixture());
		const rels = await zip.file('visio/_rels/document.xml.rels')!.async('string');
		zip.file(
			'visio/_rels/document.xml.rels',
			rels.replace(
				'</Relationships>',
				`<Relationship Id="theme2" Type="${themeRelationship}" Target="theme/theme2.xml"/></Relationships>`,
			),
		);
		zip.file('visio/theme/theme2.xml', generatedTheme().replaceAll('123456', '654321'));
		const document = await parseVsdx(await zip.generateAsync({ type: 'uint8array' }));
		expect(document.pages[0]!.shapes[0]!.style.fill).toBe('#654321');
	});
	it('charges theme XML against the package node budget', async () => {
		await expect(
			parseVsdx(await themeFixture(), { limits: { maxXmlNodes: 100 } }),
		).rejects.toThrow();
		await expect(
			parseVsdx(await themeFixture({ omitTheme: true }), { limits: { maxXmlNodes: 100 } }),
		).resolves.toHaveProperty('format', 'vsdx');
	});
	it('ignores namespace-spoofed theme parts', async () => {
		const result = await parse({
			theme: generatedTheme().replace(drawingNamespace, 'urn:untrusted'),
		});
		expect(result.shape.style.fill).toBe('#ffffff');
		expect(result.diagnostics.some((item) => item.code === 'unsupported-theme')).toBe(true);
	});
});
describe('bounded DrawingML color choices', () => {
	const color = (contents: string) =>
		parseXml(`<a:srgbClr xmlns:a="${drawingNamespace}" val="000000">${contents}</a:srgbClr>`)
			.documentElement;
	it('applies tint and shade in order', () => {
		expect(drawingColor(color('<a:tint val="50000"/><a:shade val="50000"/>'), new Map())).toBe(
			'#898989',
		);
	});
	it('rejects unknown, invalid and excessive transforms', () => {
		for (const contents of [
			'<a:shade val="50000oops"/>',
			'<a:invert/>',
			'<a:tint val="100000"/>'.repeat(33),
		])
			expect(drawingColor(color(contents), new Map())).toBeUndefined();
	});
	it('stops scheme cycles and accepts saved system-color fallbacks', () => {
		const cycle = parseXml(
			`<a:schemeClr xmlns:a="${drawingNamespace}" val="accent1"/>`,
		).documentElement;
		expect(drawingColor(cycle, new Map([['accent1', cycle]]))).toBeUndefined();
		const system = parseXml(
			`<a:sysClr xmlns:a="${drawingNamespace}" val="windowText" lastClr="123456"/>`,
		).documentElement;
		expect(drawingColor(system, new Map())).toBe('#123456');
	});
	it('resolves scheme colours parsed by the shared drawingml reader', () => {
		const scheme = parseXml(
			`<a:schemeClr xmlns:a="${drawingNamespace}" val="accent1"><a:shade val="50000"/><a:hueMod val="90000"/></a:schemeClr>`,
		).documentElement;
		const accent = { kind: 'srgb' as const, value: '4472C4', transforms: [] };
		expect(drawingColor(scheme, new Map([['accent1', accent]]))).toBe('#2f758f');
		const translucent = {
			kind: 'srgb' as const,
			value: '4472C4',
			transforms: [{ name: 'alpha', value: '40000' }],
		};
		expect(drawingPaint(scheme, new Map([['accent1', translucent]]))?.opacity).toBe(0.4);
		expect(
			drawingColor(scheme, new Map([['accent1', { ...accent, kind: 'preset' as const }]])),
		).toBeUndefined();
	});
});
