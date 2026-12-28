import { expect, it } from 'vitest';
import { buildVectorPdf, convertSvgPage, parseSvgMarkup } from './index';

const STOPS = '<stop offset="0" stop-color="#ff0000"/><stop offset="1" stop-color="#0000ff"/>';
const convert = async (defs: string, fills: readonly string[]) => {
	const body = fills
		.map((id, index) => `<path d="M${index * 10} 0h8v4h-8Z" fill="url(#${id})"/>`)
		.join('');
	const svg = await parseSvgMarkup(
		`<svg xmlns="http://www.w3.org/2000/svg"><defs>${defs}</defs>${body}</svg>`,
	);
	return convertSvgPage(svg!, 100, 10, new Map());
};
const shading = async (defs: string, id = 'a') => {
	const { page } = await convert(defs, [id]);
	return { ...[...page!.shadings.values()][0], content: page!.content };
};

it('takes from a linked gradient what a gradient leaves out', async () => {
	const linked = await shading(
		`<linearGradient id="a" href="#b" x2="7"/><linearGradient id="b" href="#c" x1="1" x2="2" gradientUnits="userSpaceOnUse" gradientTransform="translate(3 0)"/><radialGradient id="c" cx="9" y1="5">${STOPS}</radialGradient>`,
	);
	// Its own x2, the x1 of the next one; a gradient of the other kind only gives its stops.
	expect(linked.coords).toEqual([1, 0, 7, 0]);
	expect(linked.stops).toHaveLength(2);
	expect(linked.content).toContain('1 0 0 1 3 0 cm');
	const own = await shading(
		`<linearGradient id="a" href="#b"><stop offset="0"/><stop offset=".5"/><stop offset="1"/></linearGradient><linearGradient id="b">${STOPS}</linearGradient>`,
	);
	expect(own.stops).toHaveLength(3);
});

const spreading = (spread: string, x2: string, rest = '', stops = STOPS) =>
	`<linearGradient id="a" href="#b"/><linearGradient id="b" gradientUnits="userSpaceOnUse" x2="${x2}" spreadMethod="${spread}" ${rest}>${stops}</linearGradient>`;

/** The red of a shading of the 8 by 4 path at a place of it, from its stops as a PDF reader has them. */
function redAt({ coords, stops }: Awaited<ReturnType<typeof shading>>, x: number): number {
	const at = (x - coords![0]!) / (coords![2]! - coords![0]!);
	const next = stops!.findIndex((stop) => stop.offset > at);
	const [from, to] = [stops![next - 1]!, stops![next]!];
	return from.r + ((to.r - from.r) * (at - from.offset)) / (to.offset - from.offset);
}

it.each([
	['repeat', 0.75],
	['reflect', 0.25],
])('writes out a linear gradient that is to %s over the shape', async (spread, second) => {
	const defs = spreading(spread, '1', 'gradientTransform="translate(-1 0) scale(2 1)"');
	expect((await convert(defs, ['a'])).degraded).toEqual([]);
	const paint = await shading(defs);
	// Periods of 2, the first from -1 to 1; every other one is mirrored when the gradient reflects.
	const red = (x: number) => redAt(paint, (x + 1) / 2);
	expect(red(0.5)).toBeCloseTo(0.25);
	expect(red(1.5)).toBeCloseTo(second);
	expect(red(3.5)).toBeCloseTo(0.75);
	expect(red(7.5)).toBeCloseTo(0.75);
	expect(paint.stops![0]!.offset).toBe(0);
	expect(paint.stops!.at(-1)!.offset).toBe(1);
});

it('writes out the gradient of an outline as far as the outline reaches', async () => {
	const svg = await parseSvgMarkup(
		`<svg xmlns="http://www.w3.org/2000/svg"><defs>${spreading('repeat', '1')}</defs><path d="M10 5h8" fill="none" stroke="url(#a)" stroke-width="6"/></svg>`,
	);
	const { page } = await convertSvgPage(svg!, 100, 10, new Map());
	const pdf = new TextDecoder('latin1').decode(buildVectorPdf([page!]));
	const [from, , to] = /\/Coords \[([^\]]+)\]/.exec(pdf)![1]!.split(' ').map(Number);
	expect(from).toBeLessThanOrEqual(7);
	expect(to).toBeGreaterThanOrEqual(21);
});

it('gives a gradient the colour of its nearest stop outside its stops', async () => {
	const stops = '<stop offset=".25" stop-color="#f00"/><stop offset=".75" stop-color="#00f"/>';
	const paint = await shading(
		`<linearGradient id="a" gradientUnits="userSpaceOnUse" x2="8">${stops}</linearGradient>`,
	);
	expect([1, 4, 7].map((x) => redAt(paint, x))).toEqual([1, 0.5, 0]);
});

const NOTE = 'Repeating and reflecting gradients are drawn as one gradient.';
it('paints a gradient once, with the note for it, that repeats too often or in circles', async () => {
	expect((await convert(spreading('repeat', '0.001'), ['a'])).degraded).toEqual([NOTE]);
	const circles = `<radialGradient id="a" spreadMethod="reflect">${STOPS}</radialGradient>`;
	expect((await convert(circles, ['a'])).degraded).toEqual([NOTE]);
});

it('limits what the repeating gradients of a drawing are written out into', async () => {
	const { page, degraded } = await convert(spreading('repeat', '0.002'), Array(100).fill('a'));
	expect(degraded).toEqual([NOTE]);
	const stops = [...page!.shadings.values()].map((paint) => paint.stops.length);
	expect(stops).toHaveLength(100);
	expect(stops[0]).toBeGreaterThan(4000);
	expect(stops.at(-1)).toBe(2);
	expect(stops.reduce((sum, count) => sum + count, 0)).toBeLessThan(201_000);
});

it.each([
	['itself', '<linearGradient id="a" href="#a"/>'],
	['a loop', '<linearGradient id="a" href="#b"/><linearGradient id="b" href="#a"/>'],
	['nothing', '<linearGradient id="a" href="#none"/>'],
	['another file', '<linearGradient id="a" href="other.svg#b"/>'],
	['a shape', '<path id="b" d="M0 0"/><linearGradient id="a" href="#b"/>'],
])('paints nothing for a gradient that links to %s', async (_, defs) => {
	const { page, fallback, degraded } = await convert(defs, ['a']);
	expect(fallback).toEqual([]);
	expect(degraded).toHaveLength(1);
	expect(degraded[0]).toContain('no usable area');
	expect(page!.shadings.size).toBe(0);
});

it('follows a chain of links only so far', async () => {
	const chain = (length: number) =>
		Array.from({ length }, (_, at) => `<linearGradient id="g${at}" href="#g${at + 1}"/>`).join('') +
		`<linearGradient id="g${length}">${STOPS}</linearGradient>`;
	expect((await convert(chain(16), ['g0'])).page!.shadings.size).toBe(1);
	expect((await convert(chain(17), ['g0'])).page!.shadings.size).toBe(0);
});

it('writes the colours of a long list of stops once for all shapes', async () => {
	const list = (id: string, count: number) =>
		`<linearGradient id="${id}">${Array.from({ length: count }, (_, at) => `<stop offset="${at / (count - 1)}" stop-color="rgb(${at},0,0)"/>`).join('')}</linearGradient>`;
	const links = ['a', 'b', 'c'].map((id) => `<linearGradient id="${id}" href="#l" x2="0.5"/>`);
	const text = async (count: number) => {
		const { page } = await convert(list('l', count) + links.join(''), ['a', 'b', 'c']);
		return new TextDecoder('latin1').decode(buildVectorPdf([page!, page!]));
	};
	const long = await text(256);
	const [, id] = /\/Function (\d+) 0 R/.exec(long)!;
	expect(long.match(/\/Function \d+ 0 R/g)).toEqual(Array(6).fill(`/Function ${id} 0 R`));
	expect(long.match(/\/FunctionType 3/g)).toHaveLength(1);
	expect(long).toContain(`${id} 0 obj\n<< /FunctionType 3`);
	// The few stops of most gradients stay where they are used.
	expect(await text(8)).not.toMatch(/\/Function \d+ 0 R/);
});
