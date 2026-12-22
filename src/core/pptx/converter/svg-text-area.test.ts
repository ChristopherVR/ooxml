import { expect, it } from 'vitest';
import type { PptxElement } from '../core/types/elements';
import { svgTextArea } from './svg-text-area';

const area = (more: object) =>
	svgTextArea({
		id: 's',
		type: 'shape',
		x: 0,
		y: 0,
		width: 200,
		height: 100,
		...more,
	} as PptxElement);

it('keeps text inside the text rectangle of a preset', () => {
	const ellipse = area({ shapeType: 'ellipse' });
	expect(ellipse?.left).toBeCloseTo(200 * (0.5 - Math.SQRT1_2 / 2), 3);
	expect(ellipse?.top).toBeCloseTo(100 * (0.5 - Math.SQRT1_2 / 2), 3);
	expect(area({ shapeType: 'rect' })).toEqual({ left: 0, top: 0, right: 0, bottom: 0 });
});

it('uses the whole box when the rectangle is unknown, guided or too small', () => {
	expect(area({ shapeType: 'no-such-shape' })).toBeUndefined();
	const custom = { pathWidth: 100, pathHeight: 100 };
	expect(
		area({ ...custom, customGeometryTextRect: { l: 'il', t: '0', r: '100', b: '100' } }),
	).toBeUndefined();
	expect(
		area({ ...custom, customGeometryTextRect: { l: '50', t: '0', r: '51', b: '100' } }),
	).toBeUndefined();
	expect(
		area({ ...custom, customGeometryTextRect: { l: '10', t: '0', r: '90', b: '50' } }),
	).toEqual({ left: 20, top: 0, right: 20, bottom: 50 });
});
