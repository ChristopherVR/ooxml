import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { beforeAll, describe, expect, it } from 'vitest';
import { NS, parseXml } from '../../xml/index';
import { flattenSvgPath } from '../../geometry/svg-path-flatten';
import { prepareXlsxGeometryEngine } from '../geometry-engine';
import type { UnsupportedDrawingObject, Workbook } from '../model';
import type { ShapeNode } from '../model-shapes';
import { exportXlsxPdf } from '../pdf-export/index';
import { loadXlsx } from '../read/index';
import { readShapeNode } from '../read/shape';
import { saveXlsx } from '../write/index';
import { loadXlsxShapePaintEngine } from './shape-paint-engine';
import { shapeSvg } from './shape-view';

const box: ShapeNode = {
	kind: 'shape',
	frame: { x: 0, y: 0, width: 952500, height: 476250 },
	geometry: 'rect',
	fill: { kind: 'solid', color: { kind: 'srgb', value: '4472C4', transforms: [] } },
	line: { fill: { kind: 'none' } },
};
const oblique: ShapeNode = {
	...box,
	scene3d: { cameraPreset: 'obliqueBottom' },
	shape3d: { extrusionHeight: 952500 },
};

let workbook: Workbook;
beforeAll(async () => {
	workbook = await loadXlsx(
		new Uint8Array(
			readFileSync(path.join(import.meta.dirname, '../__fixtures__/excel-shape-effects.xlsx')),
		),
	);
	await prepareXlsxGeometryEngine(workbook);
	await loadXlsxShapePaintEngine();
});

const sides = (svg: string) => /<path data-extrusion="" d="([^"]+)"[^>]*fill="([^"]+)"/.exec(svg);
const extent = (d: string) => {
	const points = flattenSvgPath(d).flat();
	const of = (axis: 'x' | 'y') => points.map((point) => point[axis]);
	return [Math.min(...of('x')), Math.min(...of('y')), Math.max(...of('x')), Math.max(...of('y'))];
};

describe('3-D worksheet shapes', () => {
	it('sweeps the extrusion of an oblique camera beneath an unturned face', () => {
		const svg = shapeSvg(oblique, 100, 50);
		expect(svg).not.toContain('matrix(');
		const [, d, fill] = sides(svg)!;
		expect(fill).toBe('#2C4A7F');
		const [left, , right, bottom] = extent(d!);
		expect([left, right]).toEqual([0, 100]);
		expect(bottom).toBeCloseTo(50 + 29.83, 1);
		expect(svg.indexOf('data-extrusion')).toBeLessThan(svg.indexOf('fill="#4472C4"'));
	});

	it('brings the depth back into a rotated shape and uses the authored side colour', () => {
		const svg = shapeSvg(
			{
				...oblique,
				rotation: 90,
				shape3d: {
					extrusionHeight: 952500,
					extrusionColor: { kind: 'srgb', value: 'FF0000', transforms: [] },
				},
			},
			100,
			50,
		);
		const [, d, fill] = sides(svg)!;
		expect(fill).toBe('#FF0000');
		// Screen down is the shape's own +x after a quarter turn.
		expect(extent(d!)[2]).toBeCloseTo(129.83, 1);
	});

	it('turns the face about its centre and stays flat without a camera or depth', () => {
		const turned = shapeSvg(
			{ ...box, scene3d: { cameraPreset: 'orthographicFront', cameraRotY: 3600000 } },
			100,
			50,
		);
		expect(turned).toContain('<g transform="matrix(0.5 0 0 1 25 0)">');
		expect(shapeSvg({ ...box, shape3d: { extrusionHeight: 952500 } }, 100, 50)).toBe(
			shapeSvg(box, 100, 50),
		);
	});

	it('lights bevels with the host filter at the drawing scale, and marks them without one', () => {
		const shape: ShapeNode = {
			...box,
			shape3d: { bevelTopType: 'circle', bevelTopWidth: 76200, bevelTopHeight: 76200 },
		};
		const lit = shapeSvg(shape, 100, 50, {
			scale: 2,
			bevel: (id, { bevelTopWidth }) => ({
				filterMarkup: `<filter id="b-${id}-${bevelTopWidth}"/>`,
				cssReference: 'url(#b)',
			}),
		});
		expect(lit).toContain('-152400"/>');
		expect(lit).toContain('<g filter="url(#b)">');
		expect(shapeSvg(shape, 100, 50)).toContain('data-bevel');
	});

	it('reads the scene of a shape, draws it in PDF export and saves it untouched', async () => {
		const source = await saveXlsx(workbook);
		const zip = await JSZip.loadAsync(source);
		const name = Object.keys(zip.files).find((part) => /drawings\/drawing1\.xml$/.test(part))!;
		const scene =
			'<a:scene3d><a:camera prst="isometricLeftDown"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
			'<a:sp3d extrusionH="381000"><a:bevelT w="76200" h="76200" prst="circle"/><a:extrusionClr><a:srgbClr val="00B050"/></a:extrusionClr></a:sp3d>';
		const xml = await zip.file(name)!.async('string');
		const effect = /<a:effectLst>.*?<\/a:effectLst>/s;
		zip.file(
			name,
			xml.replace(effect, (list) => list + scene),
		);
		const edited = await loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
		const drawing = edited.sheets[0]!.drawings.find(
			(d): d is UnsupportedDrawingObject => d.kind === 'unsupported' && !!d.shape?.scene3d,
		)!;
		expect(drawing.shape).toMatchObject({
			scene3d: { cameraPreset: 'isometricLeftDown' },
			shape3d: { extrusionHeight: 381000, extrusionColor: { value: '00B050' } },
		});
		expect(shapeSvg(drawing.shape!, 100, 60)).toMatch(/data-extrusion.*fill="#00B050"/s);
		const { report } = await exportXlsxPdf(edited);
		expect(report.notes.join(' ')).toContain('Bevel profiles');
		const saved = await JSZip.loadAsync(await saveXlsx(edited));
		expect(await saved.file(name)!.async('string')).toContain(scene);
	});
});

describe('the camera of a group of worksheet shapes', () => {
	const group = (
		scene3d?: ShapeNode['scene3d'],
		children: ShapeNode[] = [box, box],
	): ShapeNode => ({
		kind: 'group',
		geometry: 'group',
		frame: box.frame,
		childFrame: box.frame,
		children,
		...(scene3d && { scene3d }),
	});
	const cameras = (node: ShapeNode) => shapeSvg(node, 100, 50).match(/matrix\([^)]*\)/g) ?? [];
	const isometric = { cameraPreset: 'isometricTopUp' };

	it('turns the group once around its centre, like a shape of its size', () => {
		const [camera, ...more] = cameras(group(isometric));
		expect(more).toEqual([]);
		expect([camera]).toEqual(cameras({ ...box, scene3d: isometric }));
	});

	it('leaves a group seen from the front alone and turns a group in a group', () => {
		expect(cameras(group({ cameraPreset: 'orthographicFront' }))).toEqual([]);
		expect(cameras(group())).toEqual([]);
		expect(cameras(group(undefined, [group(isometric)]))).toHaveLength(1);
		expect(cameras(group(isometric, [group(isometric)]))).toHaveLength(2);
	});

	it('is read from the properties of the group', () => {
		const xml = `<xdr:grpSp xmlns:xdr="${NS.xdr}" xmlns:a="${NS.a}"><xdr:grpSpPr><a:scene3d><a:camera prst="isometricTopUp"/><a:lightRig rig="threePt" dir="t"/></a:scene3d></xdr:grpSpPr></xdr:grpSp>`;
		expect(readShapeNode(parseXml(xml).documentElement)).toMatchObject({
			kind: 'group',
			scene3d: isometric,
		});
	});
});
