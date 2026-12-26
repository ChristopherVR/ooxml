import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import type { VisioPage, VisioShape, VisioStyle } from './model';
import { parseVsdx } from './parser';
import { visioShadowCast } from './shadow';
import recorded from './__fixtures__/fills-shadows-native.json';

/*
 * What Visio 16 painted for each case of the fixture, read from its PNG export at named points
 * (see fills-shadows-native.md), against what the parsed drawing says is painted there.
 */
type Colors = Record<string, string>;
const url = new URL('./__fixtures__/fills-shadows-native.vsdx', import.meta.url);
const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)));

/** The cases of a page with their shape: each was drawn in order, after `marks` helper shapes. */
function casesOf(name: string, marks: number): [string, VisioShape, Colors][] {
	const page = pages.find((candidate): candidate is VisioPage => candidate.name === name)!;
	const cases = recorded.cases.filter((entry) => entry.page === name);
	expect(page.shapes).toHaveLength(marks + cases.length);
	return cases.map((entry, index) => [
		entry.name,
		page.shapes[marks + index]!,
		entry.colors as unknown as Colors,
	]);
}
const BACKDROP = '#00ffff';
const PLAIN = '#ffffff';
const fillPaint = (style: VisioStyle) =>
	style.fillGradient ? 'gradient' : style.fillPattern ? 'hatch' : style.fill;

describe('a gradient against the fill or line pattern, as Visio 16 paints it', () => {
	const cases = casesOf('gradient', 3);
	it.each(cases.filter(([name]) => name.startsWith('Fill')))('%s', (_, shape, colors) => {
		const [left, middle, right] = [colors.left!, colors.middle!, colors.right!];
		const painted =
			middle === BACKDROP
				? 'none'
				: left === middle && middle === right
					? middle
					: left === right
						? 'hatch'
						: 'gradient';
		expect(fillPaint(shape.style)).toBe(painted);
	});
	// Without saved stops of its own a line gradient is still drawn in the line color here.
	it.each(cases.filter(([name]) => /^Line.*(gradient 0|stops saved)/.test(name)))(
		'%s',
		(_, { style }, colors) => {
			const right = colors.lineRight!;
			const painted = right === BACKDROP ? 'none' : right === '#0000ff' ? right : 'gradient';
			expect(
				style.linePattern === 0 ? 'none' : style.lineGradient ? 'gradient' : style.lineColor,
			).toBe(painted);
		},
	);
});

describe('ShapeShdwShow, as Visio 16 paints it', () => {
	const cases = casesOf('show', 2);
	it.each(cases.filter(([name]) => name.startsWith('shape')))('%s', (_, shape, colors) => {
		expect(shape.style.shadow?.color ?? PLAIN).toBe(colors.beside);
	});
	it.each(cases.filter(([name]) => name.startsWith('nested')))('%s', (_, top, colors) => {
		// A nested group's own group casts nothing.
		const nested = top.children.some((child) => child.kind === 'group');
		if (nested) expect(top.style.shadow).toBeUndefined();
		const group = nested ? top.children.find((child) => child.kind === 'group')! : top;
		const member = group.children.find((child) => child.style.fill !== 'none')!;
		const own = group.style.shadow;
		const cast = member.style.shadow;
		expect({
			group: own?.color ?? PLAIN,
			member: cast?.color ?? (own?.group ? own.color : PLAIN),
			again: own?.group && cast ? own.color : PLAIN,
		}).toEqual(colors);
	});
});

describe('how much a fill and a line shade the page, as Visio 16 paints it', () => {
	const cases = casesOf('opacity', 2);
	const near = (color: string, covered: number) => {
		// The shadow is pure red, so what it covers of the white page is what green loses.
		expect(1 - Number.parseInt(color.slice(3, 5), 16) / 255).toBeCloseTo(covered, 1);
		expect(color.slice(1, 3)).toBe('ff');
	};
	it.each(cases.filter(([name]) => /^(fill|line)/.test(name)))('%s', (_, { style }, colors) => {
		const { fill, line } = visioShadowCast(style);
		const { opacity } = style.shadow!;
		near(colors.beside!, style.fill === 'none' ? 0 : opacity * fill);
		if (style.linePattern) near(colors.lineShadow!, opacity * line);
	});
	it('places a shadow of type 0 by the page, without a blur', () => {
		const [, { style }, colors] = cases.find(([name]) => name === 'page shadow')!;
		expect(colors).toEqual({ own: PLAIN, page: '#ff0000' });
		expect(style.shadow).toMatchObject({ offsetX: 0.4, offsetY: -0.3, blur: 0 });
	});
	it('fades the shadow of a gradient by the stops alone', () => {
		const { style } = cases.find(([name]) => name === 'gradient to clear')![1];
		expect(style.fillGradient?.stops.map((stop) => stop.opacity)).toEqual([1, 0]);
		expect(visioShadowCast(style).fill).toBe(1);
	});
});
