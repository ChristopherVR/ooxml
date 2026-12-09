import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { editVsdx } from './edit';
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
