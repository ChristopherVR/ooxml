import { readFileSync } from 'node:fs';
import path from 'node:path';
import { beforeAll, describe, expect, it } from 'vitest';
import { loadXlsx } from '../read/index';
import type { UnsupportedDrawingObject, Workbook } from '../model';
import { prepareXlsxGeometryEngine } from '../geometry-engine';
import { loadXlsxShapePaintEngine } from './shape-paint-engine';
import { saveXlsx } from '../write/index';
import { shapeSvg } from './shape-view';
import { exportXlsxPdf } from '../pdf-export/index';

// Shapes Excel 16 wrote through COM (`__fixtures__/generate-excel-shape-effects.ps1`).
const fixture = () =>
	new Uint8Array(
		readFileSync(path.join(import.meta.dirname, '..', '__fixtures__', 'excel-shape-effects.xlsx')),
	);

let workbook: Workbook;
beforeAll(async () => {
	workbook = await loadXlsx(fixture());
	await prepareXlsxGeometryEngine(workbook);
	await loadXlsxShapePaintEngine();
});

const shape = (name: string) =>
	workbook.sheets[0]!.drawings.find(
		(d): d is UnsupportedDrawingObject => d.kind === 'unsupported' && d.shape?.name === name,
	)!.shape!;

const draw = (name: string, picture?: Parameters<typeof shapeSvg>[3] extends infer O ? O : never) =>
	shapeSvg(shape(name), 147, 93, { theme: workbook.theme, idPrefix: name, ...picture });

describe('worksheet shape effects', () => {
	it('reads the effect list Excel wrote', () => {
		expect(shape('Glow').effects).toEqual([
			{
				kind: 'glow',
				radiusEmu: 127000,
				color: expect.objectContaining({ kind: 'srgb', value: 'FFC000' }),
			},
		]);
		expect(shape('Soft').effects?.[0]).toMatchObject({ kind: 'softEdge', radiusEmu: 127000 });
		expect(shape('Inner').effects?.[0]?.kind).toBe('innerShadow');
		expect(shape('Reflection').effects?.[0]).toMatchObject({
			kind: 'reflection',
			endPosition: 55000,
		});
	});

	it('draws glow, soft edges and the inner shadow through the shared effect filter', () => {
		const glow = draw('Glow');
		// The outline dilated by half the radius, blurred, in the glow colour at its alpha.
		expect(glow).toMatch(/<filter id="Glowg0fx"[^>]*>.*operator="dilate"/);
		expect(glow).toMatch(/feFlood[^>]*flood-color="#FFC000"[^>]*flood-opacity="0.6"/i);
		expect(glow).toContain('filter="url(#Glowg0fx)"');
		expect(draw('Soft')).toMatch(/feMorphology[^>]*operator="erode"/);
		// Excel draws the 45 degree inner shadow along the right and bottom edges.
		const inner = draw('Inner');
		expect(inner).toMatch(/feOffset[^>]*dx="-\d/);
		expect(inner).toMatch(/feComposite[^>]*operator="out"/);
	});

	it('draws the reflection below the shape, faded through a mask', () => {
		const svg = draw('Reflection');
		expect(svg).toContain('id="Reflectiong0rf-mask"');
		expect(svg).toMatch(/<g mask="url\(#Reflectiong0rf-mask\)">.*scale\(1 -1\)/);
	});

	it('scales effect lengths with the zoom', () => {
		const at100 = shapeSvg(shape('Glow'), 147, 93, { theme: workbook.theme });
		const at200 = shapeSvg(shape('Glow'), 294, 186, { theme: workbook.theme, scale: 2 });
		const deviation = (svg: string) => Number(/stdDeviation="([\d.]+)"/.exec(svg)?.[1]);
		expect(deviation(at200)).toBeCloseTo(deviation(at100) * 2, 1);
	});
});

describe('worksheet shape fills', () => {
	it('draws a preset pattern as a tile the PDF writer paints', () => {
		const svg = draw('Pattern');
		expect(svg).toMatch(/<pattern id="Patterng0"[^>]*data-office-pattern=""/);
		expect(svg).toContain('fill="url(#Patterng0)"');
		expect(svg.toLowerCase()).toContain('#804040');
		expect(svg.toLowerCase()).toContain('#fff0e0');
	});

	it('draws Excel From Center and From Corner gradients as the rectangular path field', () => {
		const center = draw('FromCenter');
		expect(center).toContain('clip-path="url(#FromCenterg0clip)"');
		expect(center).toMatch(/<linearGradient id="FromCenterg0-t"/);
		expect(center).not.toMatch(/fill="url\(#FromCenterg0\)"/);
		// The corner gradient's focus is the top-left corner: no top or left band.
		const corner = draw('FromCorner');
		expect(corner).toMatch(/<linearGradient id="FromCornerg0-b"/);
		expect(corner).not.toMatch(/<linearGradient id="FromCornerg0-t"/);
	});

	it('clips a gradient on an ellipse to the ellipse', () => {
		const svg = draw('OvalCenter');
		expect(svg).toMatch(/<clipPath id="OvalCenterg0clip"><path d="M/);
	});

	it('draws a circle path gradient as a radial gradient', () => {
		const node = structuredClone(shape('FromCenter'));
		if (node.fill?.kind === 'gradient') node.fill.path = 'circle';
		const svg = shapeSvg(node, 100, 100, { theme: workbook.theme, idPrefix: 'c' });
		expect(svg).toMatch(/<radialGradient id="cg0"/);
		expect(svg).toContain('fill="url(#cg0)"');
	});

	it('stretches a picture fill over the shape, clipped to its outline', () => {
		const node = shape('Picture');
		expect(node.fillPicture).toEqual({ partName: 'xl/media/image1.png', contentType: 'image/png' });
		const svg = draw('Picture', {
			picture: (part: string) =>
				part === 'xl/media/image1.png' ? { href: 'data:image/png;base64,AA' } : undefined,
		} as never);
		expect(svg).toMatch(
			/<g transform="translate\(0 0\)"><g clip-path="url\(#Pictureg0clip\)"><image href="data:image\/png;base64,AA" x="0" y="0" width="147" height="93"/,
		);
		// Without a picture source the shape draws no fill rather than a wrong one.
		expect(draw('Picture')).not.toContain('<image');
	});

	it('tiles a picture fill at its own size', () => {
		const node = structuredClone(shape('Picture'));
		if (node.fill?.kind === 'picture') node.fill.layout = { tile: { scaleX: 1, scaleY: 1 } };
		const svg = shapeSvg(node, 100, 50, {
			idPrefix: 't',
			picture: () => ({ href: 'x.png', width: 40, height: 40 }),
		});
		// 100 by 50 needs three columns and two rows of 40 pixel tiles.
		expect(svg.match(/<image /g)).toHaveLength(6);
	});
});

describe('worksheet shape fills and effects on save and in PDF', () => {
	it('keeps the effects and the picture fill relationship through a save', async () => {
		const again = await loadXlsx(await saveXlsx(await loadXlsx(fixture())));
		const named = (name: string) =>
			again.sheets[0]!.drawings.find(
				(d): d is UnsupportedDrawingObject => d.kind === 'unsupported' && d.shape?.name === name,
			)!.shape!;
		expect(named('Glow').effects?.[0]?.kind).toBe('glow');
		expect(named('Reflection').effects?.[0]?.kind).toBe('reflection');
		expect(named('Picture').fillPicture?.partName).toMatch(/^xl\/media\/image\d+\.png$/);
		expect(again.source?.parts.get(named('Picture').fillPicture!.partName)?.length).toBeGreaterThan(
			0,
		);
	});

	it('exports every shape to PDF and reports only what PDF cannot draw', async () => {
		const { bytes, report } = await exportXlsxPdf(workbook);
		expect(report.omitted).toEqual([]);
		expect(report.notes.join('\n')).toMatch(/Reflections and masked shapes are not drawn/);
		expect(bytes.length).toBeGreaterThan(1000);
	});
});
