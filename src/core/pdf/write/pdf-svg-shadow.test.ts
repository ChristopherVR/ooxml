import { describe, expect, it } from 'vitest';
import { drawSvgSubtree } from './pdf-svg';
import { parsePath } from './pdf-path';
import { childElements, descendantElements, parseSvgMarkup } from './pdf-svg-dom';
import { collect, emptyCollected, readShadowFilter } from './pdf-svg-shadow';
import { PdfVectorPage } from './pdf-vector';

const SVG = 'xmlns="http://www.w3.org/2000/svg"';

async function draw(markup: string) {
	const page = new PdfVectorPage(400, 400);
	const notes = drawSvgSubtree(page, (await parseSvgMarkup(markup))!, new Map());
	return { page, notes, content: page.content };
}

function drawnBy(element: Element, resolve: (id: string | undefined) => Element | undefined) {
	const into = emptyCollected();
	expect(collect(element, [1, 0, 0, 1, 0, 0], into, 1, { resolve })).toBe(true);
	return into;
}

describe('soft shadows in the SVG converter', () => {
	it('blurs the even colour our drawings give for a tile', async () => {
		const { page, notes, content } = await draw(
			`<svg ${SVG}><defs><filter id="f"><feGaussianBlur stdDeviation="4"/></filter><image id="i" width="1" height="1" href="data:,"/><pattern id="p" width="8" height="8" data-office-pattern="image"><use href="#i"/></pattern></defs>` +
				`<g data-shadow="" filter="url(#f)"><path d="M 10 10 L 90 10 L 90 60 Z" fill="url(#p)" data-even-fill="#33669980"/></g></svg>`,
		);
		expect(notes).toEqual([]);
		expect(content).toContain('/Im0 Do');
		expect(page.patterns.size).toBe(0);
	});
	it('draws a blurred shadow group (Visio) as one soft-masked picture instead of hard paths', async () => {
		const { page, notes, content } = await draw(
			`<svg ${SVG}><defs><filter id="f" filterUnits="userSpaceOnUse"><feGaussianBlur stdDeviation="4"/></filter></defs>` +
				`<g data-shadow="" transform="translate(5 5)" opacity="0.5" filter="url(#f)"><path d="M 10 10 L 90 10 L 90 60 L 10 60 Z" fill="#336699" stroke="#336699"/></g>` +
				`<path d="M 10 10 L 90 10 L 90 60 L 10 60 Z" fill="#ffffff"/></svg>`,
		);
		expect(notes).not.toContain('shadowBlurDropped');
		// The group's offset, then the picture at half opacity, then the shape over it.
		expect(content).toMatch(
			/^q\n1 0 0 1 5 5 cm\nq\n\/GS0 gs\n[^\n]+ cm\n\/Im0 Do\nQ\nQ\nq\n(?:\/GS\d gs\n)?1 1 1 rg\n/,
		);
		expect(content).not.toContain('0.2 0.4 0.6 rg');
		const image = page.images.get('Im0')!;
		expect(image.alpha).toBeDefined();
		expect([...image.data.subarray(0, 3)]).toEqual([51, 102, 153]);
		expect(page.alphas.get('GS0')).toEqual({ fill: 0.5, stroke: 0.5 });
	});

	it.each(['<path d="M 10 10 L 90 10 L 90 60 Z"/>', '<text x="10" y="40" font-size="20">a</text>'])(
		'casts the shadow of what takes the current color from its group: %s',
		async (shape) => {
			const shadowed = (fill: string) =>
				draw(
					`<svg ${SVG} color="#336699"><defs><filter id="f"><feDropShadow dx="3" dy="4" stdDeviation="2" flood-color="#000000" flood-opacity="0.4"/></filter></defs>` +
						`<g filter="url(#f)"><g fill="${fill}">${shape}</g></g></svg>`,
				);
			const { notes, content } = await shadowed('currentColor');
			expect(notes).toEqual([]);
			expect(content).toBe((await shadowed('#336699')).content);
		},
	);

	it('puts a drop shadow beneath the shape it belongs to', async () => {
		const { page, notes, content } = await draw(
			`<svg ${SVG}><defs><filter id="s"><feDropShadow dx="3" dy="4" stdDeviation="2" flood-color="#000000" flood-opacity="0.4"/></filter></defs>` +
				`<rect x="20" y="20" width="50" height="30" fill="#ff0000" filter="url(#s)"/></svg>`,
		);
		expect(notes).not.toContain('filterDropped');
		expect(content.indexOf('/Im0 Do')).toBeLessThan(content.indexOf('1 0 0 rg'));
		expect(page.alphas.get('GS0')).toEqual({ fill: 0.4, stroke: 0.4 });
		// The silhouette is shifted by the shadow offset: its box starts at 20 + 3 - 3 deviations.
		expect(content).toMatch(/\n[\d.]+ 0 0 -[\d.]+ 17 \S+ cm\n\/Im0 Do/);
	});

	it('takes the outline a tiled picture is clipped to', async () => {
		const svg = (await parseSvgMarkup(
			`<svg ${SVG}><g id="tile"><image width="4" height="2" href="data:,"/></g><pattern id="p"><use href="#tile"/></pattern>` +
				`<clipPath id="c"><path d="M0 0L9 9L0 9Z"/></clipPath>` +
				`<g id="fill" clip-path="url(#c)"><rect width="50" height="30" fill="url(#p)"/></g></svg>`,
		))!;
		const byId = (id: string | undefined) =>
			descendantElements(svg).find((element) => element.getAttribute('id') === id);
		const { parts } = drawnBy(byId('fill')!, byId);
		expect(parts).toHaveLength(1);
		expect(parts[0]!.segments).toEqual(parsePath('M0 0L9 9L0 9Z'));
	});

	it('places that outline by the transforms of the clip path and its shape', async () => {
		const svg = (await parseSvgMarkup(
			`<svg ${SVG}><clipPath id="c" transform="translate(10 20)"><path transform="scale(2)" d="M0 0L9 9L0 9Z"/></clipPath>` +
				`<g id="fill" clip-path="url(#c)"><image width="4" height="2" href="data:,"/></g></svg>`,
		))!;
		const byId = (id: string | undefined) =>
			descendantElements(svg).find((element) => element.getAttribute('id') === id);
		const { parts } = drawnBy(byId('fill')!, byId);
		expect(parts[0]!.segments).toEqual(parsePath('M0 0L9 9L0 9Z'));
		expect(parts[0]!.matrix).toEqual([2, 0, 0, 2, 10, 20]);
	});

	it('reports a widened blur whose spread it cannot draw', async () => {
		const { notes, page } = await draw(
			`<svg ${SVG}><defs><filter id="f"><feMorphology operator="dilate" radius="3"/><feGaussianBlur stdDeviation="2"/></filter></defs>` +
				`<g filter="url(#f)"><rect width="5" height="5" fill="#000000"/><rect width="5" height="5" fill="#ff0000"/></g></svg>`,
		);
		expect(notes).toContain('filterDropped');
		expect(page.images.size).toBe(0);
	});

	it('paints text shadows as soft copies and keeps reporting shadows it cannot blur', async () => {
		const { notes, content } = await draw(
			`<svg ${SVG}><defs><filter id="f"><feGaussianBlur stdDeviation="2"/></filter></defs>` +
				`<g data-shadow="" filter="url(#f)"><text x="0" y="10" fill="#000000">Hi</text></g></svg>`,
		);
		expect(notes).not.toContain('shadowBlurDropped');
		expect(content).toContain('/ActualText ()');
		expect(content).toContain('(Hi) Tj');
		const mixed = await draw(
			`<svg ${SVG}><defs><filter id="f"><feGaussianBlur stdDeviation="2"/></filter></defs>` +
				`<g data-shadow="" filter="url(#f)"><rect width="5" height="5" fill="#000000"/><rect width="5" height="5" fill="#ff0000"/></g></svg>`,
		);
		expect(mixed.notes).not.toContain('shadowBlurDropped');
		expect(mixed.page.images.size).toBe(1);
		const unread = await draw(
			`<svg ${SVG}><defs><filter id="f"><feGaussianBlur stdDeviation="2"/></filter></defs>` +
				`<g data-shadow="" filter="url(#f)"><rect width="5" height="5" fill="#ff0000"/><text x="0" y="10" fill="#000000">Hi</text></g></svg>`,
		);
		expect(unread.notes).toContain('shadowBlurDropped');
	});

	it('reads only the filters it can paint', async () => {
		const filter = async (inner: string) =>
			childElements(
				(await parseSvgMarkup(`<svg ${SVG}><filter id="f">${inner}</filter></svg>`))!,
			)[0];
		expect(readShadowFilter(await filter('<feGaussianBlur stdDeviation="3 1"/>'))).toEqual({
			kind: 'blur',
			sigma: 3,
		});
		expect(
			readShadowFilter(await filter('<feGaussianBlur in="SourceAlpha" stdDeviation="3"/>')),
		).toBe(undefined);
		expect(
			readShadowFilter(
				await filter('<feMorphology radius="2"/><feGaussianBlur stdDeviation="3"/>'),
			),
		).toBeUndefined();
		expect(readShadowFilter(await filter('<feDropShadow stdDeviation="1"/>'))).toMatchObject({
			kind: 'drop',
			dx: 2,
			dy: 2,
			color: { r: 0, g: 0, b: 0, a: 1 },
		});
	});

	it('lays a stretched and skewed shadow where its matrix says', async () => {
		const drop = (matrix: string) =>
			`<svg ${SVG}><defs><filter id="s"><feDropShadow dx="0" dy="0" stdDeviation="0" flood-color="#000000" data-matrix="${matrix}"/></filter></defs>` +
			`<rect x="20" y="20" width="50" height="30" fill="#ff0000" filter="url(#s)"/></svg>`;
		// The corners go to x + y and 2 * y: a box from (40 40) to (120 100).
		const { content } = await draw(drop('1 0 1 2 0 0'));
		const placed = /\n([\d.]+) 0 0 -([\d.]+) ([\d.]+) \S+ cm\n\/Im0 Do/u.exec(content)!;
		expect(Number(placed[3])).toBeGreaterThan(36);
		expect(Number(placed[3])).toBeLessThanOrEqual(40);
		expect(Number(placed[1])).toBeGreaterThanOrEqual(80);
		expect(Number(placed[2])).toBeLessThan(70);
		// Anything but six numbers is not a matrix, and the shift counts.
		const plain = await draw(drop('0 0'));
		expect((await draw(drop('1 0 1 2 0 NaN'))).content).toBe(plain.content);
		expect((await draw(drop('1 0 1 2 0 0 9'))).content).toBe(plain.content);
	});
});
