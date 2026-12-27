import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseVsdx } from 'ooxml-core/visio';
import { beforeAll, describe, expect, it } from 'vitest';
import native from '../../../core/visio/__fixtures__/metafile-lines-native.json';
import { ViewerController } from './controller';
import { exportPageSvg } from './export-svg';
import { renderPage, type RenderOptions } from './render-svg';
import { ViewerCanvas } from './viewer-canvas';
import { createRotationPreview } from './viewer-rotation-preview';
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
	const own = path.style.strokeWidth;
	const style = own === 'inherit' ? path.closest('svg')!.style.strokeWidth : own;
	const [, width, over] =
		/^max\(([\d.e-]+), var\(--vv-hairline, 0\) \/ ([\d.e-]+)\)$/.exec(style) ?? [];
	if (width) return Math.max(Number(width), 1 / pixels / Number(over)) * scale * pixels;
	const [, inches] = /^max\(1px, ([\d.e-]+)px \/ var\(--vv-hairline, 1\)\)$/.exec(style) ?? [];
	expect(path.getAttribute('vector-effect')).toBe('non-scaling-stroke');
	return Math.max(1, Number(inches) * pixels);
}
const render = (options?: RenderOptions) => {
	const { svg, dispose } = renderPage(drawing, drawing.pages[0]!, options);
	dispose();
	return svg;
};

describe('the lines of a metafile picture', () => {
	it('are as wide on the screen as Visio draws them, at each size and zoom', () => {
		const svg = render({ zoomed: true });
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

	it('keep their width in a page whose host says nothing of its pixels', () => {
		const svg = render();
		for (const path of penLines(svg, 'wide')) {
			expect(path.getAttribute('vector-effect')).toBeNull();
			expect(path.style.strokeWidth).not.toContain('1px');
		}
		expect(svg.outerHTML).not.toContain('max(1px');
	});

	it('are measured in screen pixels on the canvas and while a shape is turned', () => {
		const controller = new ViewerController();
		const viewport = document.createElement('div');
		const inspector = document.createElement('div');
		inspector.append(document.createElement('div'));
		const [notes, status] = [document.createElement('ul'), document.createElement('div')];
		const canvas = new ViewerCanvas(viewport, notes, status, inspector);
		try {
			canvas.render({ ...controller.state, document: drawing });
			const uneven = penLines(viewport.querySelector('svg')!, 'wide')[0]!;
			expect(uneven.getAttribute('vector-effect')).toBe('non-scaling-stroke');
			const page = drawing.pages[0]!;
			const { shapeId } = native.pictures.find(({ name }) => name === 'wide')!;
			const shape = page.shapes.find(({ id }) => id === shapeId)!;
			const source = uneven.closest('g')!;
			const preview = createRotationPreview(drawing, page, shape, source);
			preview.update(0.5);
			const turned = preview.element.querySelector('svg path')!;
			expect(turned.getAttribute('vector-effect')).toBe('non-scaling-stroke');
			preview.dispose();
		} finally {
			canvas.dispose();
			controller.destroy();
		}
	});

	it('are of one pen, whose width is worked out once for the picture', () => {
		const picture = penLines(render({ zoomed: true }), 'natural')[1]!.closest('svg')!;
		const own = [...picture.querySelectorAll('path')].filter(
			(path) => path.style.strokeWidth && path.style.strokeWidth !== 'inherit',
		);
		// The pens of 2, 5, 10 and 20 units.
		expect(own).toHaveLength(4);
	});

	it('are at least a pixel wide in a page that becomes a picture', () => {
		const { svg: text } = exportPageSvg(drawing, 0, { hairline: 1 / 192 });
		const svg = new DOMParser().parseFromString(text, 'image/svg+xml').documentElement;
		const recorded = (picture: string) =>
			native.measured.find((item) => item.picture === picture && item.dpi === 192)!.pens;
		penLines(svg, 'half').forEach((path, index) => {
			const width = Number(path.getAttribute('stroke-width')) * 0.002 * 192;
			expect(Math.abs(width - recorded('half')[index]!)).toBeLessThan(0.15);
		});
		// Stretched unevenly they are measured in pixels.
		const uneven = penLines(svg, 'wide').slice(0, 2);
		for (const path of uneven) {
			expect(path.getAttribute('stroke-width')).toBe('1');
			expect(path.getAttribute('vector-effect')).toBe('non-scaling-stroke');
		}
		expect(text).not.toMatch(/max\(|--vv-hairline/);
		const widths = native.lines.map(
			({ shapeId }) =>
				Number(drawnShape(svg, shapeId).querySelector('path')!.getAttribute('stroke-width')) * 192,
		);
		// Visio rounds a width under 1.5 pixels down to one.
		widths.forEach((width, index) =>
			expect(Math.abs((width < 1.5 ? 1 : width) - recorded('ordinary lines')[index]!)).toBeLessThan(
				0.15,
			),
		);
	});

	it.each([96, 192])('are dashed as in Visio in a picture of %s pixels an inch', (dpi) => {
		const { svg: text } = exportPageSvg(drawing, 1, { hairline: 1 / dpi });
		const svg = new DOMParser().parseFromString(text, 'image/svg+xml').documentElement;
		const lines = [...svg.querySelectorAll('path[stroke-dasharray]')];
		const recorded = native.measured.find(
			(item) => item.picture === 'dashed lines' && item.dpi === dpi,
		)!.pens;
		expect(lines).toHaveLength(recorded.length);
		lines.forEach((path, index) => {
			const width = Number(path.getAttribute('stroke-width')) * dpi;
			const [dash, gap] = path.getAttribute('stroke-dasharray')!.split(' ').map(Number);
			// A square cap adds half a width to both ends of a dash.
			const cap = path.getAttribute('stroke-linecap') === 'butt' ? 0 : width / dpi;
			const mean = (width * (dash! + cap)) / (dash! + gap!);
			expect(Math.abs(mean - recorded[index]!), `${index}`).toBeLessThan(0.25);
		});
	});

	it.each([0, -1, Number.NaN, Number.POSITIVE_INFINITY, 1e9, '0.01'])(
		'refuse %s as the size of a pixel',
		(hairline) => {
			expect(() => exportPageSvg(drawing, 0, { hairline: hairline as number })).toThrow(
				'SVG hairline must be',
			);
		},
	);
});
