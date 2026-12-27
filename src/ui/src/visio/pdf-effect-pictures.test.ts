import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { PdfFontSet, type PdfImageResource } from 'ooxml-core/pdf/write';
import { parseVsdx } from 'ooxml-core/visio';
import { exportPageSvg } from './export-svg';
import { withCopies } from './pdf-copies';
import { bakeEffects } from './pdf-effect-pictures';
import edges from '../../../core/visio/__fixtures__/group-effects-edges-native.json';
import effects from '../../../core/visio/__fixtures__/group-effects-native.json';

const painted = vi.hoisted((): string[] => []);
vi.mock('../export/pdf-image', () => ({
	decodePdfImage: async (_doc: Document, href: string): Promise<PdfImageResource> => {
		painted.push(decodeURIComponent(href.slice(href.indexOf(',') + 1)));
		return { width: 1, height: 1, data: new Uint8Array(3) };
	},
}));
const fixtures = resolve(process.cwd(), '../core/visio/__fixtures__');
const load = (name: string) => parseVsdx(new Uint8Array(readFileSync(resolve(fixtures, name))));
const files = {
	edges: await load('group-effects-edges-native.vsdx'),
	effects: await load('group-effects-native.vsdx'),
};
/** The print page of one recorded case. */
function exported(file: keyof typeof files, page: string, name: string): Element {
	const model = structuredClone(files[file]);
	const cases = (file === 'edges' ? edges : effects).cases.filter((entry) => entry.page === page);
	const index = model.pages.findIndex((entry) => entry.name === page);
	const at = 1 + cases.findIndex((entry) => entry.name === name);
	expect(at).toBeGreaterThan(0);
	const shape = model.pages[index]!.shapes[at]!;
	if (shape.style.reflection) shape.style.reflection.blur ||= 0.1;
	model.pages[index]!.shapes = [shape];
	const { svg } = exportPageSvg(model, index, { output: 'print' });
	return new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;
}
async function bake(svg: Element, fonts = new PdfFontSet()) {
	const images = new Map<string, PdfImageResource>();
	await bakeEffects(document, svg, images, fonts);
	const pictures = [...svg.querySelectorAll('image')].filter((image) =>
		image.getAttributeNS('http://www.w3.org/1999/xlink', 'href')!.startsWith('visio-effect:'),
	);
	return { images, pictures };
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
		await bake(letters, supplied as unknown as PdfFontSet);
		expect(painted).toEqual([]);
		// Those are as wide as the glow on every side.
		const texts = [...withCopies(letters).querySelectorAll('[data-glow] text')];
		expect(texts.length).toBeGreaterThan(0);
		expect(texts.some((text) => Number(text.getAttribute('stroke-width')) > 0.1)).toBe(true);
	});

	it('are left to the writer without a canvas', async () => {
		vi.mocked(HTMLCanvasElement.prototype.getContext).mockReturnValue(null);
		const svg = exported('effects', 'mixed', 'picture glow');
		await bake(svg);
		expect(svg.querySelector('[data-glow]')).not.toBeNull();
	});

	it('are painted for a limited number', async () => {
		const svg = exported('effects', 'mixed', 'picture glow');
		const node = svg.querySelector('[data-glow]')!;
		for (let i = 0; i < 300; i++) node.after(node.cloneNode(true));
		await bake(svg);
		expect(painted).toHaveLength(200);
	});
});
