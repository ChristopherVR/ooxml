/**
 * Mesh shadings (Types 4 to 7) as pictures: no drawing format holds a free mesh of colours, so what
 * a mesh paints inside its clip, or inside the path a mesh pattern fills, becomes a PNG with
 * transparency at about two pixels a point. Loaded by the first page that paints one.
 */
import { encodePng } from '../drawingml/raster-encode';
import {
	intersectRegions,
	type Region,
	type RegionBudget,
	type RegionPoint,
} from '../geometry/polygon-region';
import { pointBounds, type ClipBox } from './content-clip';
import { clipRegion, pathRegion } from './content-cut';
import type { PdfDocument } from './document';
import { colorSpace } from './image-color';
import { PIXEL_WORK } from './images';
import { apply, multiply, type Matrix } from './matrix';
import { functionColors } from './mesh-colors';
import { meshPoints, paintMesh, type MeshColor, type MeshRaster } from './mesh-raster';
import { meshLayout, readMesh, type Mesh } from './mesh-read';
import { isName, isNumber, PdfStream, type PdfValue } from './objects';
import type { PdfPageImage, PdfPathSegment } from './page-content';
import { regionMask, withinPixels } from './region-mask';

/** Pixels a point, and in all, a mesh is painted with. */
const DENSITY = 2;
const MAX_PIXELS = 4_000_000;

interface MeshShading {
	mesh: Mesh;
	/** The values a colour of the mesh has. */
	count: number;
	color: MeshColor;
	/** The colour around the mesh of a pattern. */
	background?: Uint8Array;
	bounds?: number[];
}

/** Where and how a mesh is painted. */
export interface MeshPaint {
	/** From the shading's space to the page. */
	matrix: Matrix;
	clip: ClipBox | undefined;
	/** The path a mesh pattern fills, in user space, and the way from there to the page. */
	path?: { segments: PdfPathSegment[]; matrix: Matrix; evenOdd: boolean };
	alpha: number;
	/** The page, which nothing is painted outside of. */
	size: { width: number; height: number } | undefined;
	/** The picture work the page may still ask for. */
	budget: { left: number };
}

const numbers = async (document: PdfDocument, value: PdfValue | undefined, most: number) => {
	const resolved = await document.resolve(value);
	if (!Array.isArray(resolved) || resolved.length > most) return [];
	const all = await Promise.all(resolved.map((item) => document.resolve(item)));
	return all.every(isNumber) ? (all as number[]) : [];
};

async function readShading(
	document: PdfDocument,
	stream: PdfStream,
): Promise<MeshShading | undefined> {
	const get = (key: string) => document.resolve(stream.dict.get(key));
	const spaceValue = await get('ColorSpace');
	// Lab is not read as such, and the colours of a palette have none between them.
	if (Array.isArray(spaceValue) && isName(await document.resolve(spaceValue[0]), 'Lab'))
		return undefined;
	const space = await colorSpace(document, spaceValue);
	if (!space || space.hival !== undefined) return undefined;
	const type = await get('ShadingType');
	const functions = await get('Function');
	const components = functions === undefined ? space.components : 1;
	const layout = meshLayout({
		type: isNumber(type) ? type : 0,
		coordinateBits: await get('BitsPerCoordinate'),
		componentBits: await get('BitsPerComponent'),
		flagBits: await get('BitsPerFlag'),
		perRow: await get('VerticesPerRow'),
		decode: await numbers(document, stream.dict.get('Decode'), 4 + 2 * 32),
		components,
	});
	if (!layout) return undefined;
	const samples: number[] = [];
	const paint: MeshColor = (values, out, at) => {
		for (let index = 0; index < space.components; index++)
			samples[index] = Math.min(255, Math.max(0, Math.round((values[index] ?? 0) * 255)));
		space.toRgb(samples, out, at);
	};
	let color = paint;
	if (functions !== undefined) {
		const [from, to] = [layout.decode[4]!, layout.decode[5]!];
		const values = await functionColors(document, functions, from, to);
		if (!values?.every((entry) => entry.length >= space.components)) return undefined;
		const table = new Uint8Array(values.length * 3);
		for (const [index, entry] of values.entries()) paint(entry, table, index * 3);
		const scale = from === to ? 0 : (values.length - 1) / (to - from);
		color = (parameter, out, at) => {
			const index = Math.round((parameter[0]! - from) * scale);
			const entry = Math.min(values.length - 1, Math.max(0, index)) * 3;
			for (let c = 0; c < 3; c++) out[at + c] = table[entry + c]!;
		};
	}
	const data = await document.streamBytes(stream);
	// Reading costs a few steps a byte, and what is read stays for the other pages.
	document.work.bytesLeft -= data.length;
	if (document.work.bytesLeft < 0 || document.work.keptBytesLeft < 0) return undefined;
	const mesh = readMesh(data, layout);
	if (!mesh) return undefined;
	const triangles = mesh.kind === 'triangles' ? mesh.triangles.length : 0;
	document.work.keptBytesLeft -= 8 * (mesh.points.length + mesh.colors.length + triangles);
	const bounds = await numbers(document, stream.dict.get('BBox'), 4);
	const background = await numbers(document, stream.dict.get('Background'), 32);
	const around = background.length >= space.components ? new Uint8Array(3) : undefined;
	if (around) paint(background, around, 0);
	return {
		mesh,
		count: components,
		color,
		...(around && { background: around }),
		...(bounds.length === 4 && { bounds }),
	};
}

/** The region the shading may paint: the clip and the path; undefined for all of the page. */
function paintedRegion(
	{ clip, path }: MeshPaint,
	budget: RegionBudget,
): Region | 'clip' | undefined {
	const cutter = clip && clipRegion(clip, budget);
	if (clip && !cutter) return 'clip';
	if (!path) return cutter;
	const outline = pathRegion(path.segments, path.matrix, path.evenOdd, budget);
	return (outline && intersectRegions(outline, cutter, budget)) ?? 'clip';
}

const mapped = (region: Region, m: Matrix): Region => ({
	...region,
	polygons: region.polygons.map((points) => points.map(([x, y]) => apply(m, x, y))),
});

/**
 * The picture a mesh shading paints, `none` when nothing of it shows, or why it is left out: a
 * shading that is not one of these or cannot be read, or a clip that could not be worked out.
 */
export async function meshPicture(
	document: PdfDocument,
	value: PdfValue | undefined,
	paint: MeshPaint,
): Promise<PdfPageImage | 'none' | 'shading' | 'clip'> {
	const stream = await document.resolve(value);
	if (!(stream instanceof PdfStream)) return 'shading';
	const shading = await document.memo('mesh', stream, () => readShading(document, stream));
	if (!shading) return 'shading';
	const { work } = document;
	// Every point is mapped for each time the mesh is painted, before its size is known.
	paint.budget.left -= shading.mesh.points.length;
	if (paint.budget.left < 0) return 'shading';
	const region = paintedRegion(paint, document.work.clip);
	if (region === 'clip') return 'clip';
	// Only a pattern has a background: `sh` paints the mesh alone.
	const background = paint.path && shading.background;
	const bounds = background ? undefined : meshPoints(shading.mesh, paint.matrix).box;
	const shown = region && pointBounds(region.polygons.flat());
	const { width: pageWidth, height: pageHeight } = paint.size ?? {};
	const x0 = Math.max(bounds?.x0 ?? 0, shown?.x0 ?? -Infinity, paint.size ? 0 : -Infinity);
	const y0 = Math.max(bounds?.y0 ?? 0, shown?.y0 ?? -Infinity, paint.size ? 0 : -Infinity);
	const x1 = Math.min(bounds?.x1 ?? Infinity, shown?.x1 ?? Infinity, pageWidth ?? Infinity);
	const y1 = Math.min(bounds?.y1 ?? Infinity, shown?.y1 ?? Infinity, pageHeight ?? Infinity);
	if (!(x1 > x0 && y1 > y0)) return 'none';
	if (!Number.isFinite((x1 - x0) * (y1 - y0))) return 'shading';
	const density = Math.min(DENSITY, Math.sqrt(MAX_PIXELS / ((x1 - x0) * (y1 - y0))));
	const width = Math.max(1, Math.ceil((x1 - x0) * density));
	const height = Math.max(1, Math.ceil((y1 - y0) * density));
	const toPixels: Matrix = [density, 0, 0, density, -x0 * density, -y0 * density];
	const before = Math.min(work.imageLeft, paint.budget.left);
	const budget = { left: before - width * height * PIXEL_WORK };
	if (budget.left < 0) return 'shading';
	const raster = paintedRaster(shading, multiply(paint.matrix, toPixels), budget, width, height);
	work.imageLeft -= before - budget.left;
	paint.budget.left -= before - budget.left;
	if (!raster) return 'shading';
	const { rgb, alpha } = raster;
	const masked = (part: Region) => withinPixels(mapped(part, toPixels), width, height, work.clip);
	if (shading.bounds) {
		const [left, bottom, right, top] = shading.bounds as [number, number, number, number];
		const corners: RegionPoint[] = [
			[left, bottom],
			[right, bottom],
			[right, top],
			[left, top],
		];
		const box = masked(mapped({ polygons: [corners] }, paint.matrix));
		if (!box) return 'clip';
		cover(alpha, regionMask(box, width, height));
	}
	if (background)
		for (let index = 0; index < alpha.length; index++) {
			const share = alpha[index]! / 255;
			for (let c = 0; c < 3; c++)
				rgb[index * 3 + c] = Math.round(rgb[index * 3 + c]! * share + background[c]! * (1 - share));
			alpha[index] = 255;
		}
	const inside = region && masked(region);
	if (region && !inside) return 'clip';
	if (inside) cover(alpha, regionMask(inside, width, height));
	if (paint.alpha < 1)
		for (let index = 0; index < alpha.length; index++)
			alpha[index] = Math.round(alpha[index]! * paint.alpha);
	if (!alpha.some(Boolean)) return 'none';
	const data = encodePng(width, height, rgb, alpha.every((a) => a === 255) ? undefined : alpha);
	work.keptBytesLeft -= data.length;
	if (work.keptBytesLeft < 0) return 'shading';
	return {
		x: x0,
		y: y0,
		width: width / density,
		height: height / density,
		pixelWidth: width,
		pixelHeight: height,
		format: 'png',
		data,
		shading: true,
	};
}

function cover(alpha: Uint8Array, mask: Uint8Array): void {
	for (let index = 0; index < alpha.length; index++)
		alpha[index] = Math.round((alpha[index]! * mask[index]!) / 255);
}

/** The mesh painted into pixels of its own, or undefined when the budget does not reach. */
function paintedRaster(
	{ mesh, count, color }: MeshShading,
	toPixels: Matrix,
	budget: { left: number },
	width: number,
	height: number,
): MeshRaster | undefined {
	const raster: MeshRaster = {
		width,
		height,
		rgb: new Uint8Array(width * height * 3),
		alpha: new Uint8Array(width * height),
	};
	const { points } = meshPoints(mesh, toPixels);
	return paintMesh(mesh, points, raster, count, color, budget) ? raster : undefined;
}
