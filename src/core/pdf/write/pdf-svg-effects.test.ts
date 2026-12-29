import { describe, expect, it } from 'vitest';
import { appendShapeEffectFilter } from '../../drawingml/shape-effect-filter';
import { appendShapeReflection } from '../../drawingml/shape-reflection';
import { appendSvg, createSvg } from '../../drawingml/svg-elements';
import type { DrawingEffect, DrawingReflection } from '../../drawingml/effect-model';
import { buildXml } from '../../xml/index';
import { buildVectorPdf, parseSvgMarkup, PdfVectorPage, type PdfImageResource } from './index';
import { drawSvgSubtree } from './pdf-svg';
import { readFadeMask, readShapeEffects } from './pdf-svg-effects';

const color = { kind: 'srgb' as const, value: '204060', transforms: [] };
const RECT = { d: 'M0 0 H80 V40 H0 Z', fill: '#4472c4' };

/** A rectangle with the shared shape painters' effect filter and reflection. */
function shape(
	effects: DrawingEffect[],
	reflection?: DrawingReflection,
	paint: Record<string, string> = RECT,
) {
	const svg = createSvg();
	const defs = appendSvg(svg, 'defs');
	const holder = appendSvg(svg, 'g', { transform: 'translate(10 20)' });
	const group = appendSvg(holder, 'g');
	appendSvg(group, 'path', paint);
	if (appendShapeEffectFilter(defs, 'fx', { effects }, { scheme: () => undefined }))
		group.setAttribute('filter', 'url(#fx)');
	if (reflection) appendShapeReflection(defs, group, 'rf', 80, 40, reflection);
	return buildXml(svg);
}

async function draw(markup: string, images = new Map<string, PdfImageResource>()) {
	const page = new PdfVectorPage(200, 200);
	page.concat([1, 0, 0, -1, 0, 200]);
	const notes = drawSvgSubtree(page, (await parseSvgMarkup(markup))!, images);
	return { page, notes, content: page.content };
}

const text = (bytes: Uint8Array) => new TextDecoder('latin1').decode(bytes);

describe('shape effects in the SVG converter', () => {
	it('shows a soft-edged shape as vectors through a blurred, shrunk mask', async () => {
		const { page, notes, content } = await draw(
			shape([{ kind: 'softEdge', radiusEmu: 9525 * 10 }]),
		);
		expect(notes).toEqual([]);
		expect(content).toContain('/Gr0Mask gs\n/Gr0 Do');
		const group = page.groups.get('Gr0')!;
		expect(group.content).toContain('80 0 l');
		const mask = group.mask as { image: { width: number; height: number; data: Uint8Array } };
		const { width, height, data } = mask.image;
		const at = (x: number, y: number) =>
			data[Math.floor(y * height) * width + Math.floor(x * width)]!;
		expect(at(0.5, 0.5)).toBeGreaterThan(240);
		expect(at(0.02, 0.5)).toBeLessThan(20);
		const pdf = text(buildVectorPdf([page]));
		expect(pdf).toContain('/SMask << /S /Luminosity');
		expect(pdf).toMatch(/\/Type \/Page [^\n]*\/Resources \d+ 0 R/);
	});

	it('softens a bevel as the outline under it, also where that is hidden', async () => {
		const image = '<g data-bevel=""><image width="80" height="40" href="light"/></g>';
		const pixel = {
			width: 1,
			height: 1,
			data: new Uint8Array(3),
			alpha: { data: new Uint8Array(1) },
		};
		const light = new Map<string, PdfImageResource>([['light', pixel]]);
		const soft = shape([{ kind: 'softEdge', radiusEmu: 9525 * 10 }]);
		const mask = async (markup: string) => {
			const { page, notes } = await draw(markup, light);
			expect(notes).not.toContain('filterDropped');
			return page.groups.get('Gr0')!.mask;
		};
		const plain = await mask(soft);
		const path = /<path[^>]*?\/>/.exec(soft)![0];
		expect(await mask(soft.replace(path, path + image))).toEqual(plain);
		const hidden = path.replace('<path', '<path visibility="hidden"');
		expect(await mask(soft.replace(path, hidden + image))).toEqual(plain);
		// Any other picture may be of any shape.
		const other = image.replace(' data-bevel=""', '');
		expect((await draw(soft.replace(path, path + other), light)).notes).toContain('filterDropped');
	});

	it('keeps the arrowheads and caps of a line with soft edges', async () => {
		const line = { d: 'M 0 20 H80', fill: 'none', stroke: '#4472c4', 'stroke-width': '10' };
		const mask = async (paint: Record<string, string>, marker = '') => {
			const markup = shape([{ kind: 'softEdge', radiusEmu: 9525 }], undefined, {
				...line,
				...paint,
			});
			const { page } = await draw(markup.replace('</defs>', `${marker}</defs>`));
			const { image, x, y, width, height } = page.groups.get('Gr0')!.mask as unknown as {
				image: { width: number; height: number; data: Uint8Array };
				[side: string]: unknown;
			} & Record<'x' | 'y' | 'width' | 'height', number>;
			return (atX: number, atY: number) => {
				const column = Math.floor(((atX - x) / width) * image.width),
					row = Math.floor(((atY - y) / height) * image.height);
				return column >= 0 && row >= 0 && column < image.width && row < image.height
					? image.data[row * image.width + column]! > 128
					: false;
			};
		};
		const plain = await mask({});
		expect([plain(40, 20), plain(82, 20), plain(76, 32)]).toEqual([true, false, false]);
		expect((await mask({ 'stroke-linecap': 'square' }))(82, 20)).toBe(true);
		// A marker may name itself: its own shapes carry none.
		const arrow =
			'<marker id="arrow" viewBox="0 0 30 30" markerWidth="30" markerHeight="30">' +
			'<path d="M 0 0 L -30 -20 L -30 20 Z" fill="#4472c4" marker-end="url(#arrow)"/></marker>';
		const headed = await mask({ 'marker-end': 'url(#arrow)' }, arrow);
		expect([headed(40, 20), headed(56, 32), headed(56, 8), headed(24, 32)]).toEqual([
			true,
			true,
			true,
			false,
		]);
	});

	it('draws glow under the shape and an inner shadow over it', async () => {
		const { page, notes, content } = await draw(
			shape([
				{ kind: 'glow', radiusEmu: 9525 * 8, color },
				{
					kind: 'innerShadow',
					blurRadiusEmu: 9525 * 4,
					distanceEmu: 9525 * 4,
					directionAngle: 45 * 60000,
					color,
				},
			]),
		);
		expect(notes).toEqual([]);
		expect([...page.images.keys()]).toEqual(['Im0', 'Im1']);
		const order = [
			content.indexOf('/Im0 Do'),
			content.indexOf('80 0 l'),
			content.indexOf('/Im1 Do'),
		];
		expect(order.every((at) => at >= 0)).toBe(true);
		expect([...order].sort((a, b) => a - b)).toEqual(order);
	});

	it('draws a reflection as vectors behind a fading mask', async () => {
		const { page, notes } = await draw(
			shape([], { kind: 'reflection', startAlpha: 50000, endAlpha: 0 } as DrawingReflection),
		);
		expect(notes).toEqual([]);
		const group = page.groups.get('Gr0')!;
		expect('shading' in group.mask && group.mask.shading.stops.map((stop) => stop.a)).toEqual([
			0.5, 0,
		]);
		expect(group.content).toContain('80 0 l');
	});

	it('blurs a reflection of several colours as one picture', async () => {
		const { page, notes } = await draw(
			shape([], { kind: 'reflection', blurRadiusEmu: 9525 * 6 } as DrawingReflection, {
				...RECT,
				stroke: '#ff0000',
				'stroke-width': '4',
			}),
		);
		expect(notes).toEqual([]);
		const { data, alpha, width, height } = page.images.get('Im0')!;
		const centre = (Math.floor(height / 2) * width + Math.floor(width / 2)) * 3;
		expect([...data.slice(centre, centre + 3)]).toEqual([0x44, 0x72, 0xc4]);
		expect(alpha!.data[0]).toBe(0);
	});

	it('keeps the gradient of a blurred copy that also has an outline', async () => {
		const { page, notes } = await draw(
			'<svg xmlns="http://www.w3.org/2000/svg"><defs><filter id="f"><feGaussianBlur stdDeviation="2"/></filter><linearGradient id="g"><stop offset="0" stop-color="#ff0000"/><stop offset="1" stop-color="#0000ff"/></linearGradient></defs>' +
				'<g filter="url(#f)"><rect width="80" height="40" fill="url(#g)" stroke="#222222"/></g></svg>',
		);
		expect(notes).toEqual([]);
		const { data, width, height } = page.images.get('Im0')!;
		const row = Math.floor(height / 2) * width;
		const at = (x: number) => (row + Math.floor(x * width)) * 3;
		expect(data[at(0.25)]).toBeGreaterThan(data[at(0.25) + 2]!);
		expect(data[at(0.75)]).toBeLessThan(data[at(0.75) + 2]!);
	});

	it('fades an outline with its gradient stops and keeps an even one out of a group', async () => {
		const outline = (last: number) =>
			'<svg xmlns="http://www.w3.org/2000/svg"><defs><linearGradient id="g"><stop offset="0" stop-color="#ff0000" stop-opacity="0.5"/>' +
			`<stop offset="1" stop-color="#0000ff" stop-opacity="${last}"/></linearGradient></defs>` +
			'<rect width="80" height="40" fill="#ffff00" stroke="url(#g)" stroke-width="4"/></svg>';
		const { page, notes, content } = await draw(outline(0));
		expect(notes).toEqual([]);
		const group = page.groups.get('Gr0')!;
		expect('shading' in group.mask && group.mask.shading.stops.map((stop) => stop.a)).toEqual([
			0.5, 0,
		]);
		expect(group.box).toEqual([-20, -20, 120, 80]);
		expect(group.content).toMatch(/SCN[^]*\nS\nQ$/);
		// The outline still goes over the fill.
		expect(content.indexOf('\nf\n')).toBeGreaterThan(-1);
		expect(content.indexOf('/Gr0 Do')).toBeGreaterThan(content.indexOf('\nf\n'));
		expect(text(buildVectorPdf([page]))).toContain('/SMask << /S /Luminosity');

		const even = await draw(outline(0.5));
		expect(even.notes).toEqual([]);
		expect(even.page.groups.size).toBe(0);
		expect([...even.page.alphas.values()]).toEqual([{ fill: 1, stroke: 0.5 }]);
	});

	it('reports what it cannot blur and any other filter or mask', async () => {
		const pattern =
			'<svg xmlns="http://www.w3.org/2000/svg"><defs><filter id="f"><feGaussianBlur stdDeviation="2"/></filter><filter id="t"><feTurbulence/></filter><mask id="m"><circle r="4"/></mask></defs>';
		const rect = '<rect width="10" height="10" fill="#112233"/>';
		expect((await draw(`${pattern}<g filter="url(#t)">${rect}</g></svg>`)).notes).toEqual([
			'filterDropped',
		]);
		expect((await draw(`${pattern}<g mask="url(#m)">${rect}</g></svg>`)).notes).toEqual([
			'reflectionDropped',
		]);
		expect(
			(await draw(`${pattern}<g filter="url(#f)">${rect}<text>Two</text></g></svg>`)).notes,
		).toEqual(['filterDropped']);
	});

	it('draws the lit picture of a bevel, and says so where there is none', async () => {
		const path = '<path d="M0 0H9V9Z" fill="#336699"/>';
		const page = (body: string) => draw(`<svg xmlns="http://www.w3.org/2000/svg">${body}</svg>`);
		const lit = await page(`<g data-bevel="">${path}</g>`);
		expect(lit.notes).toEqual([]);
		expect(lit.content).toBe((await page(path)).content);
		const bare = await page('<g data-bevel=""/>');
		const filtered = await page(`<g data-bevel="circle">${path}</g>`);
		for (const { notes } of [bare, filtered]) expect(notes).toEqual(['bevelDropped']);
	});
	it('leaves out a hidden path, but not what is shown in a hidden group', async () => {
		const path = (more: string) => `<path ${more} d="M0 0H9V9Z" fill="#336699"/>`;
		const page = async (body: string) =>
			(await draw(`<svg xmlns="http://www.w3.org/2000/svg">${body}</svg>`)).content;
		const shown = await page(path(''));
		expect(await page(path('') + path('visibility="hidden"'))).toBe(shown);
		expect(await page(`<g visibility="hidden">${path('visibility="visible"')}</g>`)).toContain('f');
	});
	it('reads soft edges whose silhouette is first made opaque', async () => {
		const svg = (await parseSvgMarkup(
			'<svg xmlns="http://www.w3.org/2000/svg"><filter><feComponentTransfer><feFuncA type="linear" slope="2"/></feComponentTransfer><feMorphology operator="erode" radius="2"/><feGaussianBlur stdDeviation="1"/><feComposite operator="in"/></filter></svg>',
		))!;
		expect(readShapeEffects(svg.children[0])).toEqual([{ kind: 'soft', spread: 2, sigma: 1 }]);
	});

	it('reads only the chains and masks the shared painters write', async () => {
		const svg = (await parseSvgMarkup(
			'<svg xmlns="http://www.w3.org/2000/svg"><filter><feMorphology operator="erode" radius="2"/><feGaussianBlur stdDeviation="1"/></filter><mask maskUnits="userSpaceOnUse"><rect width="4" height="4" fill="#fff"/></mask></svg>',
		))!;
		const [filter, mask] = [...svg.children];
		expect(readShapeEffects(filter)).toBeUndefined();
		expect(readFadeMask(mask, () => undefined)).toBeUndefined();
	});
});
