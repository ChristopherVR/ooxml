import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { elements } from './dom';
import {
	parseDrawingColor,
	parseDrawingColorIn,
	parseDrawingColorList,
	resolveDrawingColor,
} from './drawing-color';

// A colour element name or a preset colour name read from the file is looked
// up in a table of real names; a name that is only a member of Object.prototype is an unknown name.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const rootOf = (inner: string) =>
	parseXml(`<a:solidFill xmlns:a="${A}">${inner}</a:solidFill>`).documentElement;

describe('drawingml colour element names', () => {
	it('still reads a real colour element', () => {
		expect(parseDrawingColorIn(rootOf('<a:srgbClr val="FF0000"/>'))?.kind).toBe('srgb');
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`skips an element named ${name} when looking for the colour`, () => {
			const root = rootOf(`<a:${name}/><a:srgbClr val="FF0000"/>`);
			expect(parseDrawingColorIn(root)).toMatchObject({ kind: 'srgb', value: 'FF0000' });
		});

		it(`does not read an element named ${name} as a colour`, () => {
			const root = rootOf(`<a:${name}/>`);
			const element = elements(root)[0]!;
			expect(parseDrawingColor(element)).toBeUndefined();
			expect(parseDrawingColorList(root)).toEqual([]);
			expect(parseDrawingColorIn(root)).toBeUndefined();
		});
	}
});

describe('drawingml preset colour names', () => {
	const resolve = (name: string) =>
		resolveDrawingColor({ kind: 'preset', value: name, transforms: [] });

	it('still resolves a real preset colour', () => {
		expect(resolve('red')?.hex).toBe('#FF0000');
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`resolves the preset colour ${name} like an unknown name`, () => {
			expect(resolve(name)).toEqual(resolve('notAColour'));
			expect(resolve(name)).toBeUndefined();
		});
	}
});
