import type { PptxElement } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { planFormatFanOut, planStyleFanOut } from './format-fan-out';

const shape = (id: string, over: Record<string, unknown> = {}): PptxElement =>
	({
		id,
		type: 'shape',
		shapeType: 'rect',
		x: 0,
		y: 0,
		width: 10,
		height: 10,
		shapeStyle: { fillColor: '#111111', strokeColor: '#222222' },
		...over,
	}) as unknown as PptxElement;

const chart = (id: string): PptxElement =>
	({ id, type: 'chart', x: 5, y: 6, width: 7, height: 8 }) as unknown as PptxElement;

describe('planFormatFanOut', () => {
	it('is empty for one element', () => {
		const a = shape('a');
		expect(planFormatFanOut(a, { shapeStyle: { fillColor: '#f00' } } as never, [a])).toEqual([]);
	});

	it('applies only the changed shape-style fields to every other element', () => {
		const a = shape('a');
		const b = shape('b', { shapeStyle: { fillColor: '#333333', strokeColor: '#444444' } });
		const edit = {
			shapeStyle: { ...(a as never as { shapeStyle: object }).shapeStyle, fillColor: '#f00' },
		};
		const plan = planFormatFanOut(a, edit as never, [a, b]);
		expect(plan).toHaveLength(1);
		expect(plan[0]!.id).toBe('b');
		expect(plan[0]!.patch).toEqual({
			shapeStyle: { fillColor: '#f00', strokeColor: '#444444' },
		});
	});

	it('does not collapse position and size onto the primary', () => {
		const a = shape('a', { x: 1, y: 2, width: 30, height: 40 });
		const b = shape('b', { x: 100, y: 200, width: 50, height: 60 });
		const plan = planFormatFanOut(a, { x: 1, y: 2, width: 99, height: 40 } as never, [a, b]);
		expect(plan[0]!.patch).toEqual({ width: 99 });
	});

	it('skips locked elements and elements that lack the field', () => {
		const a = shape('a');
		const locked = shape('l', { locks: { noMove: true } });
		const c = chart('c');
		const edit = { shapeStyle: { fillColor: '#f00', strokeColor: '#222222' }, rotation: 45 };
		const plan = planFormatFanOut(a, edit as never, [a, locked, c]);
		expect(plan.map((entry) => entry.id)).toEqual(['c']);
		expect(plan[0]!.patch).toEqual({ rotation: 45 });
	});

	it('applies a text style to the elements that have text', () => {
		const a = shape('a', { textStyle: { bold: false, fontSize: 12 } });
		const b = shape('b', { textStyle: { bold: false, fontSize: 20 } });
		const plan = planFormatFanOut(a, { textStyle: { bold: true, fontSize: 12 } } as never, [a, b]);
		expect((plan[0]!.patch as { textStyle: object }).textStyle).toMatchObject({
			bold: true,
			fontSize: 20,
		});
	});
});

describe('planStyleFanOut', () => {
	it('merges the changes into each other element, skipping unsupported ones', () => {
		const a = shape('a');
		const b = shape('b', { shapeStyle: { strokeColor: '#999999' } });
		const plan = planStyleFanOut('shapeStyle', { fillColor: '#0f0' }, a, [a, b, chart('c')]);
		expect(plan).toEqual([
			{ id: 'b', patch: { shapeStyle: { strokeColor: '#999999', fillColor: '#0f0' } } },
		]);
	});
});

describe('planFormatFanOut per-element evaluation', () => {
	const solidEdit = (a: PptxElement, color: string, ref?: unknown) => ({
		shapeStyle: {
			...(a as never as { shapeStyle: object }).shapeStyle,
			fillColor: color,
			fillColorRef: ref,
			fillMode: 'solid',
		},
	});

	it('turns a gradient or theme-referenced fill solid when the primary was already solid', () => {
		const a = shape('a', { shapeStyle: { fillColor: '#111111', fillMode: 'solid' } });
		const b = shape('b', {
			shapeStyle: { fillColor: '#222222', fillMode: 'gradient', fillColorRef: { name: 'accent1' } },
		});
		const plan = planFormatFanOut(a, solidEdit(a, '#ff0000') as never, [a, b]);
		const style = (plan[0]!.patch as { shapeStyle: Record<string, unknown> }).shapeStyle;
		expect(style).toMatchObject({ fillColor: '#ff0000', fillMode: 'solid' });
		expect(style.fillColorRef).toBeUndefined();
	});

	it('gives a shape with no line the default line when an outline colour is picked', () => {
		const a = shape('a', { shapeStyle: { strokeColor: '#000000', strokeWidth: 2 } });
		const b = shape('b', { shapeStyle: { strokeWidth: 0 } });
		const edit = { shapeStyle: { strokeColor: '#ff0000', strokeWidth: 2 } };
		const plan = planFormatFanOut(a, edit as never, [a, b]);
		const style = (plan[0]!.patch as { shapeStyle: Record<string, unknown> }).shapeStyle;
		expect(style).toMatchObject({ strokeColor: '#ff0000', strokeFillMode: 'solid' });
		expect(style.strokeWidth as number).toBeGreaterThan(0);
	});

	it('updates the text runs of the others, not only their body style', () => {
		const run = (size: number) => [{ text: 'hi', style: { fontSize: size } }];
		const a = shape('a', { textStyle: { fontSize: 18 }, text: 'hi', textSegments: run(18) });
		const b = shape('b', { textStyle: { fontSize: 18 }, text: 'hi', textSegments: run(18) });
		const plan = planFormatFanOut(a, { textStyle: { fontSize: 40 } } as never, [a, b]);
		const patch = plan[0]!.patch as { textSegments: { style: { fontSize: number } }[] };
		expect(patch.textSegments.map((segment) => segment.style.fontSize)).toEqual([40]);
	});

	it('carries crop, image effects, adjustments and shape type to elements of the same kind only', () => {
		const pic = (id: string, over: Record<string, unknown> = {}) =>
			({ id, type: 'image', x: 0, y: 0, width: 10, height: 10, ...over }) as unknown as PptxElement;
		const a = pic('a', { imageEffects: { brightness: 0 } });
		const b = pic('b', { imageEffects: { contrast: 5 }, imagePath: 'ppt/media/b.png' });
		const s = shape('s');
		const plan = planFormatFanOut(
			a,
			{ cropLeft: 0.1, imageEffects: { brightness: 20 }, imagePath: 'other.png' } as never,
			[a, b, s],
		);
		expect(plan.map((entry) => entry.id)).toEqual(['b']);
		expect(plan[0]!.patch).toEqual({
			cropLeft: 0.1,
			imageEffects: { contrast: 5, brightness: 20 },
		});
		const rect = shape('r');
		const ellipse = shape('e', { shapeType: 'ellipse' });
		const typePlan = planFormatFanOut(rect, { shapeType: 'star5' } as never, [rect, ellipse, a]);
		expect(typePlan).toEqual([{ id: 'e', patch: { shapeType: 'star5' } }]);
	});
});
