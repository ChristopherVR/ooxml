import { describe, expect, it } from 'vitest';
import { parseSvgMarkup } from './pdf-svg-dom';
import { convertSvgPage, drawSvgLayers } from './pdf-svg';
import { PdfVectorPage } from './pdf-vector';

/** What a page holding `body` writes, a point per unit and upside down, or why it cannot. */
async function page(defs: string, body = '<path clip-path="url(#a)" d="M0 0L9 0L9 9Z"/>') {
	const svg = await parseSvgMarkup(
		`<svg xmlns="http://www.w3.org/2000/svg"><defs>${defs}</defs>${body}</svg>`,
	);
	const result = convertSvgPage(svg!, 1, 1, new Map());
	return { ...result, content: result.page?.content ?? '' };
}
/** The outlines it clips to, in the order they cut. */
const clips = (content: string) =>
	[...content.matchAll(/((?:[-\d. ]+(?:m|l|re)\n|h\n)+)(W\*? n)/g)].map(
		([, outline, end]) => `${outline!.trim().replaceAll('\n', ' ')} ${end}`,
	);

describe('clip paths of a page SVG', () => {
	it('draws a clip with an identity transform as it draws one without', async () => {
		const plain = await page('<clipPath id="a"><path d="M1 1L5 1L5 4Z"/></clipPath>');
		const identity = 'transform="matrix(1 0 0 1 0 0)"';
		const written = await page(
			`<clipPath id="a" ${identity}><path ${identity} d="M1 1L5 1L5 4Z"/></clipPath>`,
		);
		expect(written.fallback).toEqual([]);
		expect(written.content).toBe(plain.content);
		expect(clips(plain.content)).toEqual(['1 1 m 5 1 l 5 4 l h W n']);
	});

	it('moves the outline by the transforms of the clip and then of its shape', async () => {
		const { content } = await page(
			`<clipPath id="a" transform="translate(10 20)">` +
				`<path transform="scale(2 3)" clip-rule="evenodd" d="M1 1L5 1L5 4Z"/></clipPath>`,
		);
		expect(clips(content)).toEqual(['12 23 m 20 23 l 20 32 l h W* n']);
	});

	it('turns a rectangle into an outline', async () => {
		const rect = '<rect x="1" y="2" width="3" height="4"/>';
		const still = await page(`<clipPath id="a">${rect}</clipPath>`);
		expect(clips(still.content)).toEqual(['1 2 3 4 re W n']);
		const turned = await page(
			`<clipPath id="a" transform="matrix(0 1 -1 0 0 0)">${rect}</clipPath>`,
		);
		expect(clips(turned.content)).toEqual(['-2 1 m -2 4 l -6 4 l -6 1 l h W n']);
	});

	it('cuts by the clips of a clip, each in the space of what carries it', async () => {
		const { content } = await page(
			`<clipPath id="a" transform="translate(10 0)" clip-path="url(#b)">` +
				`<path transform="translate(0 5)" clip-path="url(#c)" d="M0 0L4 0L4 4Z"/></clipPath>` +
				`<clipPath id="b"><path d="M0 0L1 0L1 1Z"/></clipPath>` +
				`<clipPath id="c"><path d="M0 0L2 0L2 2Z"/></clipPath>`,
		);
		expect(clips(content)).toEqual([
			// The clip path's own clip lies in the space it is used in, without its transform.
			'0 0 m 1 0 l 1 1 l h W n',
			'10 5 m 12 5 l 12 7 l h W n',
			'10 5 m 14 5 l 14 9 l h W n',
		]);
	});

	it.each([
		[
			'two shapes',
			'<clipPath id="a"><path d="M0 0L1 0L1 1Z"/><path d="M2 0L3 0L3 1Z"/></clipPath>',
		],
		['a cycle', '<clipPath id="a" clip-path="url(#a)"><path d="M0 0L1 0L1 1Z"/></clipPath>'],
		['a missing clip', '<clipPath id="b"/>'],
	])('leaves %s to a picture', async (_name, defs) => {
		expect((await page(defs)).fallback).toEqual(['Unsupported content: clip path.']);
	});

	it.each([
		['whose shapes are cut as well', 14, true, 1],
		['that many shapes share', 30, false, 1000],
	])('stops writing a chain of clips %s', async (_name, levels, both, shapes) => {
		const long = `M0 0${'L1 1'.repeat(1000)}Z`;
		const chain = Array.from({ length: levels }, (_, index) => {
			const last = index === levels - 1;
			const next = last ? '' : ` clip-path="url(#c${index + 1})"`;
			const d = both && !last ? 'M0 0L1 0L1 1Z' : long;
			return `<clipPath id="c${index}"${next}><path${both ? next : ''} d="${d}"/></clipPath>`;
		}).join('');
		const { fallback } = await page(
			chain,
			'<path clip-path="url(#c0)" d="M0 0L1 0L1 1Z"/>'.repeat(shapes),
		);
		expect(fallback).toEqual(['Unsupported content: too many clip path segments.']);
	});

	it('counts the drawings of pages that share their work together', async () => {
		const clip = '<clipPath id="a"><path d="M0 0L1 0L1 1Z"/></clipPath>';
		const svg = (await parseSvgMarkup(
			`<svg xmlns="http://www.w3.org/2000/svg">${clip}<path clip-path="url(#a)" d="M0 0L1 1"/></svg>`,
		))!;
		const work = { left: 12 };
		const omitted = Array.from({ length: 3 }, () => {
			const target = new PdfVectorPage(10, 10);
			target.clipWork = work;
			return drawSvgLayers(target, svg, new Map()).omitted.length;
		});
		expect(omitted).toEqual([0, 0, 1]);
	});
});
