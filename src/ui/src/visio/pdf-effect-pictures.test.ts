import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { PdfFontSet, type PdfImageResource } from 'ooxml-core/pdf/write';
import { parseVsdx, type VisioDocument } from 'ooxml-core/visio';
import { exportPageSvg } from './export-svg';
import { withCopies } from './pdf-copies';
import { bakeEffects } from './pdf-effect-pictures';
import { exportDocumentPdfDetailed } from './viewer-pdf';
import edges from '../../../core/visio/__fixtures__/group-effects-edges-native.json';
import effects from '../../../core/visio/__fixtures__/group-effects-native.json';

const painted = vi.hoisted((): string[] => []);
/** The opacity of the picture the browser makes of an effect, by its number. */
const alpha = vi.hoisted(() => ({ of: (_index: number): number => 255 }));
vi.mock('../export/pdf-image', () => ({
	decodePdfImage: async (
		_doc: Document,
		href: string,
		_side?: number,
		adjust?: (rgba: Uint8ClampedArray) => void,
	): Promise<PdfImageResource> => {
		if (href.startsWith('data:image/svg'))
			painted.push(decodeURIComponent(href.slice(href.indexOf(',') + 1)));
		adjust?.(new Uint8ClampedArray([255, 0, 0, 0, 255, 0, 0, alpha.of(painted.length - 1)]));
		return { width: 1, height: 1, data: new Uint8Array(3) };
	},
}));
const fixtures = resolve(process.cwd(), '../core/visio/__fixtures__');
const load = (name: string) => parseVsdx(new Uint8Array(readFileSync(resolve(fixtures, name))));
const files = {
	edges: await load('group-effects-edges-native.vsdx'),
	effects: await load('group-effects-native.vsdx'),
};
/** One recorded case. */
function only(file: keyof typeof files, page: string, name: string) {
	const model = structuredClone(files[file]);
	const cases = (file === 'edges' ? edges : effects).cases.filter((entry) => entry.page === page);
	const index = model.pages.findIndex((entry) => entry.name === page);
	const at = 1 + cases.findIndex((entry) => entry.name === name);
	expect(at).toBeGreaterThan(0);
	const shape = model.pages[index]!.shapes[at]!;
	if (shape.style.reflection) shape.style.reflection.blur ||= 0.1;
	model.pages[index]!.shapes = [shape];
	model.pages = [model.pages[index]!];
	return { model, shape };
}
/** The print page of a drawing. */
function printed(model: VisioDocument): Element {
	const { svg } = exportPageSvg(model, 0, { output: 'print' });
	return new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;
}
const exported = (...one: Parameters<typeof only>) => printed(only(...one).model);
async function bake(svg: Element, fonts = new PdfFontSet()) {
	const images = new Map<string, PdfImageResource>();
	const left = await bakeEffects(document, svg, images, fonts);
	const pictures = [...svg.querySelectorAll('image')].filter((image) =>
		image.getAttributeNS('http://www.w3.org/1999/xlink', 'href')!.startsWith('visio-effect:'),
	);
	return { images, pictures, left };
}
/** References in `root` to what is not there. */
const dangling = (root: ParentNode) => {
	const ids = new Set([...root.querySelectorAll('[id]')].map((node) => node.id));
	return [...root.querySelectorAll('*')]
		.flatMap((node) => [...node.attributes])
		.map(({ value }) => /^(?:url\()?#(visio[^)]+)\)?$/.exec(value)?.[1])
		.filter((id) => id && !ids.has(id));
};

beforeEach(() => {
	painted.length = 0;
	alpha.of = () => 255;
	vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({} as never);
});
afterEach(() => vi.restoreAllMocks());

describe('effects of a PDF page that have no outlines to blur', () => {
	it.each([
		['effects', 'glow', 'text, picture, arrow', '[data-glow]'],
		['effects', 'mixed', 'picture glow', '[data-glow]'],
		['effects', 'more', 'text box, reflection', '[data-reflection]>[filter]'],
		['effects', 'more', 'reflected member, soft shadow, glow', '[data-shadow][filter]'],
	] as const)('are painted by the browser: %s, %s, %s', async (file, page, name, effect) => {
		const svg = exported(file, page, name);
		const [node] = svg.querySelectorAll(effect);
		const filter = svg.querySelector(node!.getAttribute('filter')!.slice(4, -1))!;
		const { images, pictures } = await bake(svg);
		expect(svg.querySelector(effect)).toBeNull();
		expect(pictures).toHaveLength(painted.length);
		expect(images.size).toBe(painted.length);
		// Over the same area, with all it needs, and nothing read twice.
		expect(
			pictures.some((picture) =>
				['x', 'y', 'width', 'height'].every(
					(side) => picture.getAttribute(side) === filter.getAttribute(side),
				),
			),
		).toBe(true);
		for (const picture of pictures)
			expect(picture.parentElement!.getAttribute('aria-hidden')).toBe('true');
		for (const text of painted) {
			const part = new DOMParser().parseFromString(text, 'image/svg+xml');
			expect(part.querySelector('parsererror')).toBeNull();
			expect(dangling(part)).toEqual([]);
			expect(Number(part.documentElement.getAttribute('width'))).toBeLessThanOrEqual(1024);
		}
		expect(dangling(svg)).toEqual([]);
	});

	it('writes letters in the face the standard font of the PDF looks like', async () => {
		await bake(exported('effects', 'glow', 'text, picture, arrow'));
		expect(painted[0]).toContain('font-family="Arial,');
		expect(painted[0]).not.toContain('Calibri');
	});

	it('are left to the writer when it has the outlines', async () => {
		for (const [file, page, name] of [
			['effects', 'glow', 'apart'],
			['effects', 'glow', 'nested, both'],
			['edges', 'edges', 'group glow, half reflection'],
		] as const) {
			const svg = exported(file, page, name);
			const before = svg.outerHTML;
			await bake(svg);
			expect(svg.outerHTML).toBe(before);
		}
		const letters = exported('effects', 'more', 'text, large glow');
		const supplied = { prefers: () => true, has: () => true, pick: () => ({}) };
		const { left } = await bake(letters, supplied as unknown as PdfFontSet);
		expect(left).toBe(false);
		expect(painted).toEqual([]);
		// Those are as wide as the glow on every side.
		const texts = [...withCopies(letters).querySelectorAll('[data-glow] text')];
		expect(texts.length).toBeGreaterThan(0);
		expect(texts.some((text) => Number(text.getAttribute('stroke-width')) > 0.1)).toBe(true);
	});

	it('are left to the writer without a canvas', async () => {
		vi.mocked(HTMLCanvasElement.prototype.getContext).mockReturnValue(null);
		const svg = exported('effects', 'mixed', 'picture glow');
		expect((await bake(svg)).left).toBe(true);
		expect(svg.querySelector('[data-glow]')).not.toBeNull();
		expect((await bake(exported('effects', 'glow', 'apart'))).left).toBe(false);
	});

	it('are left to the writer when the browser paints nothing of them', async () => {
		alpha.of = () => 0;
		const svg = exported('effects', 'mixed', 'picture glow');
		const before = svg.outerHTML;
		const { images, left } = await bake(svg);
		expect(painted).toHaveLength(1);
		expect(left).toBe(true);
		expect(images.size).toBe(0);
		expect(svg.outerHTML).toBe(before);
	});

	it('are left to the writer for a picture next to letters of a supplied font', async () => {
		const supplied = { prefers: () => true, has: () => true, pick: () => ({}) };
		const svg = exported('effects', 'glow', 'text, picture, arrow');
		const { left } = await bake(svg, supplied as unknown as PdfFontSet);
		expect(painted).toEqual([]);
		expect(left).toBe(true);
	});

	it('lie where they were, in as much detail as their blur has', async () => {
		const svg = exported('effects', 'mixed', 'picture glow');
		const glow = svg.querySelector('[data-glow]')!;
		glow.setAttribute('transform', `translate(1 2) ${glow.getAttribute('transform')}`);
		const filter = svg.querySelector(glow.getAttribute('filter')!.slice(4, -1))!;
		const blur = filter.querySelector('feGaussianBlur')!;
		const size = async (deviation: number) => {
			blur.setAttribute('stdDeviation', String(deviation));
			const { pictures } = await bake(svg.cloneNode(true) as Element);
			const { documentElement: part } = new DOMParser().parseFromString(
				painted.at(-1)!,
				'image/svg+xml',
			);
			expect(pictures[0]!.parentElement!.getAttribute('transform')).toBe(
				glow.getAttribute('transform'),
			);
			expect(part.querySelector('[data-glow]')!.hasAttribute('transform')).toBe(false);
			return ['width', 'height'].map((side) => Number(part.getAttribute(side)));
		};
		const [width, height] = ['width', 'height'].map((side) => Number(filter.getAttribute(side)));
		const longest = Math.max(width!, height!);
		// Three pixels to a deviation, and no more than 1024 in all.
		expect(await size(longest / 100)).toEqual(
			[width!, height!].map((side) => Math.ceil((side * 300) / longest - 1e-9)),
		);
		expect(Math.max(...(await size(longest / 10_000)))).toBe(1024);
	});

	it('are painted for the soft edges of a custom pattern, which has a clip, and no other', async () => {
		const { model, shape } = only('effects', 'glow', 'apart');
		const own = shape.children[0] ?? shape;
		const box = 'M 0 0 L 2 0 L 2 2 L 0 2 Z',
			hole = 'M 0.5 0.5 L 1.5 0.5 L 1.5 1.5 L 0.5 1.5 Z';
		const { glow: _, ...style } = own.style;
		const soft = { ...own, id: 's', style: { ...style, softEdges: 0.1 }, children: [] };
		soft.geometry = [box, hole].map((path) => ({ path, fill: true, stroke: false }));
		model.pages[0]!.shapes = [soft];
		const plain = printed(model);
		expect(plain.querySelector('[data-soft-edges]')).not.toBeNull();
		expect((await bake(plain)).pictures).toHaveLength(0);
		soft.geometry[0]!.pattern = { fill: [{ path: box, evenOdd: false, style }] };
		const svg = printed(model);
		const { pictures, left } = await bake(svg);
		expect([pictures.length, left]).toEqual([1, false]);
		expect(svg.querySelector('[data-soft-edges],[clip-path]')).toBeNull();
		const { documentElement: part } = new DOMParser().parseFromString(painted[0]!, 'image/svg+xml');
		expect(part.querySelector('clipPath path')!.getAttribute('d')).toContain('1.5');
		// In enough detail for the pattern: 200 pixels to an inch of at least two inches.
		expect(Number(part.getAttribute('width'))).toBeGreaterThan(400);
	});

	it('are painted once when one is part of another', async () => {
		const { model, shape } = only('effects', 'glow', 'text, picture, arrow');
		const { shape: soft } = only('effects', 'more', 'reflected member, soft shadow, glow');
		shape.style.shadow = soft.style.shadow!;
		const svg = printed(model);
		expect(svg.querySelectorAll('[data-shadow][filter] [data-glow]')).toHaveLength(1);
		const { pictures } = await bake(svg);
		// The shadow with its glow, and the glow of the group itself.
		expect(painted).toHaveLength(2);
		expect(pictures).toHaveLength(2);
	});

	it('leave what the page still shows of them', async () => {
		const { model, shape } = only('effects', 'glow', 'text, picture, arrow');
		const { shape: soft } = only('effects', 'more', 'reflected member, soft shadow, glow');
		shape.style.shadow = soft.style.shadow!;
		// The shadow, the glow in it and that of the group, which share one outline.
		for (const failed of [[0], [0, 1], [0, 2], [1]]) {
			painted.length = 0;
			alpha.of = (index) => (failed.includes(index) ? 0 : 255);
			const svg = printed(model);
			const { left } = await bake(svg);
			expect(left).toBe(true);
			expect(dangling(svg)).toEqual([]);
		}
	});

	it('are painted for a limited number', async () => {
		const svg = exported('effects', 'mixed', 'picture glow');
		const node = svg.querySelector('[data-glow]')!;
		for (let i = 0; i < 300; i++) node.after(node.cloneNode(true));
		const { left } = await bake(svg);
		expect(painted).toHaveLength(200);
		expect(left).toBe(true);
	});

	it('are painted from a limited amount of source', async () => {
		const svg = exported('effects', 'mixed', 'picture glow');
		const node = svg.querySelector('[data-glow]')!;
		for (let i = 0; i < 5; i++) node.after(node.cloneNode(true));
		vi.spyOn(XMLSerializer.prototype, 'serializeToString').mockReturnValue('x'.repeat(4e7));
		const { left } = await bake(svg);
		expect(painted).toHaveLength(3);
		expect(left).toBe(true);
	});
});

describe('the report of a PDF export', () => {
	const degraded = async (count: number) => {
		const { model, shape } = only('effects', 'mixed', 'picture glow');
		const page = model.pages[0]!;
		page.shapes = Array.from({ length: count }, (_, index) => ({ ...shape, id: `p${index}` }));
		const { pages } = await exportDocumentPdfDetailed(document, model);
		expect(pages[0]!.mode).toBe('vector');
		return pages[0]!.degraded.join();
	};
	it('names effects that are simplified past the limits, and only those', async () => {
		expect(await degraded(3)).toBe('');
		expect(painted).toHaveLength(3);
		expect(await degraded(201)).toMatch(/simplified/);
	});
});
