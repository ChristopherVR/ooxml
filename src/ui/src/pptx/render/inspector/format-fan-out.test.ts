import type { PptxElement } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { cropResetPatch, imageResetPatch } from '../inspector-reset-actions';
import { SHAPE_QUICK_STYLES } from '../shape-quick-styles';
import { keepFormatChange } from './format-change';
import type { FormatChange } from './format-change';
import { formatEditPatch, planFormatFanOut } from './format-fan-out';
import { shapeFillPatch } from './shape-fill-actions';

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

type Style = Record<string, unknown>;
const styleIn = (patch: unknown): Style => (patch as { shapeStyle: Style }).shapeStyle;

/** What `change` gives the primary `a` and the other selected element `b`. */
function edit(a: PptxElement, b: PptxElement, change: FormatChange) {
	const patch = formatEditPatch(a, change);
	return { primary: patch, other: planFormatFanOut(a, patch, [a, b])[0]?.patch };
}

describe('formatEditPatch plans the primary and the others alike', () => {
	it('gives a zero-width other a line and keeps the width of a wide one', () => {
		const stroke = { color: '#ff0000' };
		const lined = shape('a', { shapeStyle: { strokeColor: '#000000', strokeWidth: 2 } });
		const bare = shape('b', { shapeStyle: { strokeWidth: 0 } });
		const thin = edit(lined, bare, { stroke });
		expect(styleIn(thin.primary).strokeWidth).toBe(2);
		expect(styleIn(thin.other).strokeColor).toBe('#ff0000');
		expect(styleIn(thin.other).strokeWidth as number).toBeGreaterThan(0);

		const wide = shape('b', { shapeStyle: { strokeColor: '#000000', strokeWidth: 5 } });
		const kept = edit(shape('a', { shapeStyle: { strokeWidth: 0 } }), wide, { stroke });
		expect(styleIn(kept.primary).strokeWidth as number).toBeGreaterThan(0);
		expect(styleIn(kept.other)).toMatchObject({ strokeColor: '#ff0000', strokeWidth: 5 });
	});

	it('leaves a gradient a gradient when only the transparency changes', () => {
		const a = shape('a', { shapeStyle: { fillColor: '#111111', fillMode: 'solid' } });
		const b = shape('b', { shapeStyle: { fillMode: 'gradient' } });
		const { other } = edit(a, b, { shapeStyle: { fillOpacity: 0.4 } });
		expect(styleIn(other)).toEqual({ fillMode: 'gradient', fillOpacity: 0.4 });
	});

	it('applies the whole Quick Style, its line width included, and drops a theme link', () => {
		const a = shape('a', { shapeStyle: { strokeWidth: 1 } });
		const b = shape('b', {
			shapeStyle: {
				strokeWidth: 6,
				fillMode: 'gradient',
				fillColorRef: { scheme: 'accent1' },
				strokeColorRef: { scheme: 'accent2' },
			},
		});
		const preset = SHAPE_QUICK_STYLES[0]!.style;
		const { primary, other } = edit(a, b, { shapeStyle: preset });
		expect(styleIn(primary)).toMatchObject(preset);
		expect(styleIn(other)).toMatchObject(preset);
		expect(styleIn(other).fillColorRef).toBeUndefined();
		expect(styleIn(other).strokeColorRef).toBeUndefined();
	});

	it('writes run properties to the runs of both and body properties to the body only', () => {
		const text = (id: string) =>
			shape(id, {
				text: 'hi',
				textStyle: { color: '#000000' },
				textSegments: [{ text: 'hi', style: { color: '#123456' } }],
			});
		const { primary, other } = edit(text('a'), text('b'), {
			textStyle: { color: '#ff00ff', vAlign: 'middle' },
		});
		for (const patch of [primary, other]) {
			const { textStyle, textSegments } = patch as {
				textStyle: Style;
				textSegments: { style: Style }[];
			};
			expect(textStyle).toMatchObject({ color: '#ff00ff', vAlign: 'middle' });
			expect(textSegments[0]!.style).toEqual({ color: '#ff00ff' });
		}
	});

	it("applies the primary's own value to the others", () => {
		const b = shape('b', { shapeStyle: { fillColor: '#333333' } });
		const { other } = edit(shape('a'), b, {
			shapeStyle: { fillColor: '#111111', fillMode: 'solid' },
		});
		expect(styleIn(other)).toMatchObject({ fillColor: '#111111', fillMode: 'solid' });
	});

	it('follows a described patch made from a stale element, and a rebuilt copy of it', () => {
		const stale = shape('a', { shapeStyle: { glowColor: '#00ff00', glowRadius: 4 } });
		const patch = formatEditPatch(stale, { shapeStyle: { glowColor: '#00ff00' } });
		const b = shape('b');
		for (const sent of [patch, keepFormatChange(patch, { ...patch, text: 'typed' } as never)]) {
			const plan = planFormatFanOut(stale, sent, [stale, b]);
			expect(styleIn(plan[0]!.patch).glowColor).toBe('#00ff00');
			expect(plan[0]!.patch).not.toHaveProperty('text');
		}
	});

	it('puts arrowheads on lines only', () => {
		const line = (id: string) => shape(id, { type: 'connector', shapeStyle: {} });
		const change = { shapeStyle: { connectorEndArrow: 'triangle' } } as const;
		expect(edit(line('a'), shape('b'), change).other).toBeUndefined();
		expect(styleIn(edit(line('a'), line('b'), change).other).connectorEndArrow).toBe('triangle');
	});

	it('resets the picture effects and the crop of every selected picture', () => {
		const pic = (id: string, over: Style = {}) =>
			({ id, type: 'image', x: 0, y: 0, width: 9, height: 9, ...over }) as unknown as PptxElement;
		// The primary has nothing to reset: the change still reaches the other picture.
		const a = pic('a');
		const b = pic('b', { imageEffects: { brightness: 20 }, cropShape: 'ellipse', cropLeft: 0.2 });
		expect(planFormatFanOut(a, imageResetPatch(), [a, b])).toEqual([
			{ id: 'b', patch: { imageEffects: undefined, cropShape: 'none' } },
		]);
		expect(planFormatFanOut(a, cropResetPatch(), [a, b, shape('s')])).toEqual([
			{ id: 'b', patch: { cropLeft: 0, cropTop: 0, cropRight: 0, cropBottom: 0 } },
		]);
		const fixed = pic('b', { cropLeft: 0.2, locks: { noCrop: true } });
		expect(planFormatFanOut(a, cropResetPatch(), [a, fixed])).toEqual([]);
	});
});

describe('the comparison an undescribed patch falls back to', () => {
	it('does not carry the fill kind along with a transparency', () => {
		const a = shape('a', { shapeStyle: { fillColor: '#111111', fillMode: 'solid' } });
		const b = shape('b', { shapeStyle: { fillMode: 'gradient' } });
		const patch = { shapeStyle: { fillColor: '#111111', fillMode: 'solid', fillOpacity: 0.4 } };
		expect(styleIn(planFormatFanOut(a, patch as never, [a, b])[0]!.patch).fillMode).toBe(
			'gradient',
		);
	});

	it('keeps a line width the edit set along with the line colour', () => {
		const a = shape('a', { shapeStyle: { strokeColor: '#000000', strokeWidth: 3 } });
		const b = shape('b', { shapeStyle: { strokeColor: '#000000', strokeWidth: 6 } });
		const patch = { shapeStyle: { strokeColor: '#ff0000', strokeWidth: 1 } };
		expect(styleIn(planFormatFanOut(a, patch as never, [a, b])[0]!.patch)).toMatchObject({
			strokeColor: '#ff0000',
			strokeWidth: 1,
		});
	});
});

describe('one part of a field that holds an object or a list', () => {
	const text3d = (value: object | undefined, over: object = {}) => ({
		textStyle: { ...(value ? { text3d: value } : {}) },
		...over,
	});
	const text3dOf = (patch: Partial<PptxElement> | undefined) =>
		(patch as { textStyle: { text3d?: object; flatText?: boolean } }).textStyle;

	it('changes the depth of the text and keeps the bevel each element has', () => {
		const a = shape('a', text3d({ extrusionHeight: 12700, bevelTopType: 'circle' }));
		const b = shape('b', text3d({ extrusionHeight: 25400, bevelTopType: 'angle' }));
		const { other } = edit(a, b, {
			textStyle: { text3d: { extrusionHeight: 50800, bevelTopType: 'circle' } },
		});
		expect(text3dOf(other).text3d).toEqual({ extrusionHeight: 50800, bevelTopType: 'angle' });
	});

	it('switches 3-D off for good on a placeholder, which inherits it', () => {
		const a = shape('a', text3d({ extrusionHeight: 12700 }));
		const b = shape('b', text3d({ extrusionHeight: 12700 }, { placeholderType: 'title' }));
		const { other } = edit(a, b, { textStyle: { text3d: undefined } });
		expect(text3dOf(other)).toMatchObject({ text3d: undefined, flatText: true });
	});

	it('changes the bevel of a shape and keeps its depth', () => {
		const a = shape('a', { shapeStyle: { shape3d: { bevelTopType: 'circle' } } });
		const b = shape('b', { shapeStyle: { shape3d: { extrusionHeight: 12700 } } });
		const { other } = edit(a, b, { shapeStyle: { shape3d: { bevelTopType: 'angle' } } });
		expect(styleIn(other).shape3d).toEqual({ extrusionHeight: 12700, bevelTopType: 'angle' });
	});

	const gradient = (id: string, ...colors: string[]) =>
		shape(id, {
			shapeStyle: {
				fillMode: 'gradient',
				fillGradientStops: colors.map((color, index) => ({
					color,
					position: (index * 100) / (colors.length - 1),
					opacity: 1,
				})),
			},
		});
	const colorsIn = (patch: Partial<PptxElement> | undefined) =>
		(styleIn(patch).fillGradientStops as { color: string }[]).map((stop) => stop.color);

	it('changes one gradient stop and keeps the others each gradient has', () => {
		const a = gradient('a', '#ff0000', '#ffffff');
		const b = gradient('b', '#0000ff', '#00ff00', '#000000');
		const change = (action: Parameters<typeof shapeFillPatch>[1]) => ({
			shapeStyle: shapeFillPatch(styleIn(a) as never, action)!,
		});
		const recolour = change({ type: 'stopColor', index: 1, hex: '#123456' });
		expect(colorsIn(edit(a, b, recolour).other)).toEqual(['#0000ff', '#123456', '#000000']);
		// A shape with another fill gets the whole gradient.
		expect(colorsIn(edit(a, shape('c'), recolour).other)).toEqual(['#ff0000', '#123456']);
		expect(colorsIn(edit(a, b, change({ type: 'addStop' })).other)).toHaveLength(4);
	});

	it('leaves a gradient alone that has no such stop', () => {
		const a = gradient('a', '#ff0000', '#00ff00', '#ffffff');
		const b = gradient('b', '#0000ff', '#000000');
		const shapeStyle = shapeFillPatch(styleIn(a) as never, { type: 'removeStop', index: 2 })!;
		expect(colorsIn(edit(a, b, { shapeStyle }).other)).toEqual(['#0000ff', '#000000']);
	});
});
