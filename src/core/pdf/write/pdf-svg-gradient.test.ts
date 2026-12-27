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

it('repeats or reflects as the linked gradient says, with the note for it', async () => {
	const { degraded } = await convert(
		`<linearGradient id="a" href="#b"/><linearGradient id="b" spreadMethod="reflect">${STOPS}</linearGradient>`,
		['a'],
	);
	expect(degraded).toEqual(['Repeating and reflecting gradients are drawn as one gradient.']);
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
