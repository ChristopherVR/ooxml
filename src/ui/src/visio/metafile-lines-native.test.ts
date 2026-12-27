import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseVsdx } from 'ooxml-core/visio';
import { beforeAll, describe, expect, it } from 'vitest';
import native from '../../../core/visio/__fixtures__/metafile-lines-native.json';
import { exportPageSvg } from './export-svg';
import { renderPage, type RenderOptions } from './render-svg';
import { convertVisioMetafile } from './worker-metafile';

const file = resolve(process.cwd(), '../core/visio/__fixtures__/metafile-lines-native.vsdx');
let drawing: Awaited<ReturnType<typeof parseVsdx>>;
beforeAll(async () => {
	drawing = await parseVsdx(new Uint8Array(readFileSync(file)), {
		metafileConverter: convertVisioMetafile,
	});
});

function drawnShape(svg: Element, shapeId: string): Element {
	const index = drawing.pages[0]!.shapes.findIndex(({ id }) => id === shapeId);
	return svg.querySelectorAll(':scope > g > g')[index]!;
}
/** The lines of the pens in one picture, in the order of the recording. */
function penLines(svg: Element, picture: string): SVGPathElement[] {
	const { shapeId } = native.pictures.find(({ name }) => name === picture)!;
	const paths = drawnShape(svg, shapeId).querySelectorAll<SVGPathElement>('svg path');
	return [...paths].slice(0, native.pens.length);
}
/** How wide the browser draws `path` at `pixels` per inch, when a unit is `scale` inches. */
function drawn(path: SVGPathElement, pixels: number, scale: number): number {
	const [, own, over] =
		/^max\(([\d.e-]+), var\(--vv-hairline, 0\) \/ ([\d.e-]+)\)$/.exec(path.style.strokeWidth) ?? [];
	if (own) return Math.max(Number(own), 1 / pixels / Number(over)) * scale * pixels;
	const [, inches] =
		/^max\(1px, ([\d.e-]+)px \/ var\(--vv-hairline, 1\)\)$/.exec(path.style.strokeWidth) ?? [];
	expect(path.style.getPropertyValue('vector-effect')).toBe('non-scaling-stroke');
	return Math.max(1, Number(inches) * pixels);
}
const render = (options?: RenderOptions) => {
	const { svg, dispose } = renderPage(drawing, drawing.pages[0]!, options);
	dispose();
	return svg;
};

describe('the lines of a metafile picture', () => {
	it('are as wide on the screen as Visio draws them, at each size and zoom', () => {
		const svg = render();
		for (const { picture, dpi, pixelsPerUnit, pens } of native.measured) {
			// A pen of no width that is enlarged is a unit wide in what the converter writes.
			if (!pixelsPerUnit || picture === 'enlarged') continue;
			const scale = pixelsPerUnit / dpi;
			penLines(svg, picture).forEach((path, index) => {
				// Visio draws all of an uneven line a pixel wide while its narrow side is under 1.5.
				if (picture === 'wide' && native.pens[index]! > 1 && pens[index] === 1) return;
				const width = drawn(path, dpi, scale);
				expect(Math.abs(width - pens[index]!), `${picture} ${dpi} ${index}`).toBeLessThan(0.15);
			});
		}
	});

	it('keep their width in an exported page, in plain SVG', () => {
		const { svg } = exportPageSvg(drawing, 0);
		expect(svg).not.toMatch(/max\(|vector-effect|--vv-hairline/);
		const parsed = new DOMParser().parseFromString(svg, 'image/svg+xml');
		expect(
			penLines(parsed.documentElement, 'quarter').map((path) => path.getAttribute('stroke-width')),
		).toEqual(['1', '1', '2', '5', '10', '20']);
	});

	it('are at least a pixel wide in a page that becomes a picture', () => {
		const svg = render({ static: true, hairline: 1 / 192 });
		const { pens } = native.measured.find((item) => item.picture === 'half' && item.dpi === 192)!;
		penLines(svg, 'half').forEach((path, index) => {
			const width = Number(path.getAttribute('stroke-width')) * 0.002 * 192;
			expect(Math.abs(width - pens[index]!)).toBeLessThan(0.15);
			expect(path.getAttribute('style')).toBeNull();
		});
		const widths = native.lines.map(
			({ shapeId }) =>
				Number(drawnShape(svg, shapeId).querySelector('path')!.getAttribute('stroke-width')) * 192,
		);
		const ordinary = native.measured.find(
			(item) => item.picture === 'ordinary lines' && item.dpi === 192,
		)!.pens;
		// Visio rounds a width under 1.5 pixels down to one.
		widths.forEach((width, index) =>
			expect(Math.abs((width < 1.5 ? 1 : width) - ordinary[index]!)).toBeLessThan(0.15),
		);
	});
});
