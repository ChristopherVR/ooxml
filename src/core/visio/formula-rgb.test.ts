import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { editVsdx } from './edit';
import nativeRgb from './__fixtures__/rgb-saturation-luminosity-native.json';
import { analyzeVisioFormula, evaluateVisioFormula } from './formula';
import { parseVsdx } from './parser';
import { cell, fixture, rectangle, shape } from './test-fixtures';

const resolve = () => ({ value: 12, unit: 'length' as const });

describe('extracting an explicit ShapeSheet RGB channel', () => {
	it.each([
		['RED(RGB(10,20,30))', 10],
		['GREEN(RGB(10,20,30))', 20],
		['BLUE(RGB(10,20,30))', 30],
		['BLUE(RGB(0,255,255))', 255],
		['RED(RGB(Width/1IN,32,63))', 12],
	] as const)('%s yields %s', (formula, expected) => {
		expect(evaluateVisioFormula(formula, resolve)).toEqual({ value: expected, unit: 'scalar' });
		expect(analyzeVisioFormula(formula).unsupportedFunctions).toEqual([]);
	});

	it('tracks the RGB arguments and refuses unknown color representations', () => {
		const formula = 'RED(RGB(Width/1IN,32,63))';
		expect(analyzeVisioFormula(formula).references).toEqual([{ cell: 'Width' }]);
		expect(analyzeVisioFormula(formula + '+RGB(1,2,3)').unsupportedFunctions).toEqual(['RGB']);
		expect(() => evaluateVisioFormula('RED(22)', resolve)).toThrow(/explicit RGB/);
		expect(() => evaluateVisioFormula('RGB(1,2,3)', resolve)).toThrow(/Unsupported function/);
		expect(() => evaluateVisioFormula('GREEN(RGB(1,2))', resolve)).toThrow(/explicit RGB/);
		expect(() => evaluateVisioFormula('RED(RGB(10,2.5,30))', resolve)).toThrow(/integers/);
		expect(() => evaluateVisioFormula('BLUE(RGB(10,20,256))', resolve)).toThrow(/integers/);
		expect(() => evaluateVisioFormula('BLUE(RGB(Width,20,30))', resolve)).toThrow(/integers/);
	});

	it('updates only the dependent scalar cache after saving and reopening a resize', async () => {
		const formula = 'GREEN(RGB(18,Width/1IN,27))';
		const original = await fixture({
			document: '<Colors><ColorEntry IX="40" RGB="#12271b"/></Colors>',
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape(
						'1',
						cell('Width', 12) +
							cell('Height', 4) +
							rectangle +
							`<Section N="User"><Row N="Channel">${cell('Value', 12, formula)}</Row></Section>`,
					)}</Shapes>`,
				},
			],
		});
		const resize = {
			type: 'resize-shape' as const,
			pageId: '0',
			shapeId: '1',
			width: 39,
			height: 4,
		};
		const path = 'visio/pages/page1.xml';
		const before = await JSZip.loadAsync(original, { checkCRC32: true });
		let drawing = original;
		for (const width of [39, 12]) {
			const result = await editVsdx(drawing, [{ ...resize, width }]);
			expect(result.changedParts).toEqual([path]);
			expect(result.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
			const reopened = await parseVsdx(result.bytes);
			expect(reopened.pages[0]!.shapes[0]!.width).toBe(width);
			const zip = await JSZip.loadAsync(result.bytes, { checkCRC32: true });
			const xml = parseXml(await zip.file(path)!.async('string'));
			const value = Array.from(xml.documentElement.getElementsByTagName('*')).find(
				(node) => node.getAttribute('F') === formula,
			);
			expect(value?.getAttribute('V')).toBe(String(width));
			for (const [name, entry] of Object.entries(before.files))
				if (!entry.dir && name !== path)
					expect(await zip.file(name)!.async('uint8array')).toEqual(
						await entry.async('uint8array'),
					);
			drawing = result.bytes;
		}
	});
});

describe('saturation and luminosity of an explicit ShapeSheet RGB color', () => {
	it.each(nativeRgb.cases)(
		'matches native Visio for RGB(%s,%s,%s)',
		(r, g, b, saturation, luminosity) => {
			const rgb = 'RGB(' + [r, g, b].join(',') + ')';
			expect(evaluateVisioFormula('SAT(' + rgb + ')', resolve)).toEqual({
				value: saturation,
				unit: 'scalar',
			});
			expect(evaluateVisioFormula('LUM(' + rgb + ')', resolve)).toEqual({
				value: luminosity,
				unit: 'scalar',
			});
		},
	);

	it('tracks embedded expressions but does not assume a palette or alternate color representation', () => {
		const expression = 'SAT(RGB(Width/1IN,32,125))';
		const analysis = analyzeVisioFormula(expression);
		expect(analysis.references).toEqual([{ cell: 'Width' }]);
		expect(analysis.unsupportedFunctions).toEqual([]);
		expect(analyzeVisioFormula(expression + '+RGB(1,2,3)').unsupportedFunctions).toEqual(['RGB']);
		expect(() => evaluateVisioFormula('SAT(8)', resolve)).toThrow(/explicit RGB/);
		expect(() => evaluateVisioFormula('LUM(HSL(10,20,30))', resolve)).toThrow(/explicit RGB/);
		expect(() => evaluateVisioFormula('SAT(RGB(1,2,3.5))', resolve)).toThrow(/integers/);
		expect(() => evaluateVisioFormula('LUM(RGB(1,2,256))', resolve)).toThrow(/integers/);
	});
});

it('refreshes native saturation and luminosity caches without changing the RGB formula or palette', async () => {
	const path = 'visio/pages/page1.xml';
	const rows = [
		['Saturation', 'SAT(RGB((Width/1IN)*35,32,125))', 142, 177],
		['Luminosity', 'LUM(RGB((Width/1IN)*35,32,125))', 74, 114],
	] as const;
	const user =
		'<Section N="User">' +
		rows
			.map(
				([name, formula, before]) =>
					'<Row N="' + name + '">' + cell('Value', before, formula) + '</Row>',
			)
			.join('') +
		'</Section>';
	const original = await fixture({
		document: '<Colors><ColorEntry IX="40" RGB="#69207d"/></Colors>',
		pages: [
			{
				id: '0',
				contents:
					'<Shapes>' +
					shape('1', cell('Width', 3) + cell('Height', 4) + rectangle + user) +
					'</Shapes>',
			},
		],
	});
	const before = await JSZip.loadAsync(original);
	let drawing = original;
	for (const width of [6, 3]) {
		const result = await editVsdx(drawing, [
			{ type: 'resize-shape', pageId: '0', shapeId: '1', width, height: 4 },
		]);
		expect(result.changedParts).toEqual([path]);
		expect(result.diagnostics.map(({ code }) => code)).not.toContain('FORMULA_STALE');
		const zip = await JSZip.loadAsync(result.bytes);
		const doc = parseXml(await zip.file(path)!.async('string'));
		for (const [, formula, originalValue, newValue] of rows) {
			const node = Array.from(doc.documentElement.getElementsByTagName('Cell')).find(
				(cell) => cell.getAttribute('F') === formula,
			);
			expect(node?.getAttribute('V')).toBe(String(width === 6 ? newValue : originalValue));
		}
		expect(await zip.file('visio/document.xml')!.async('uint8array')).toEqual(
			await before.file('visio/document.xml')!.async('uint8array'),
		);
		drawing = result.bytes;
	}
});
