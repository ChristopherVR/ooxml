/**
 * Tiles of the built-in SmartArt layouts drawn from the layouts themselves: the layout engine runs
 * the definition over a small fixed list, and the shapes it places become the tile. Words are
 * drawn as bars, since no letter could be read at that size.
 *
 * @module render/ribbon-galleries/smartart-live-tiles
 */
import { relayoutSmartArt } from 'ooxml-core/pptx';
import type { PptxSmartArtDrawingShape } from 'ooxml-core/pptx';

import { safeColor, svgTile } from '../../../ribbon/svg-preview';
import type { smartArtBuiltinLayouts } from '../smartart-builtin-layouts';
import { projectDrawingShapes, type RenderedShape } from '../smartart-drawing';

type Library = NonNullable<ReturnType<typeof smartArtBuiltinLayouts>>;

/** The width (px) a layout is drawn at before it is scaled to the tile. */
const STAGE_WIDTH = 640;
/** Free space (px) around the drawing in the tile. */
const INSET = 2;
const FALLBACK_ACCENT = '#4472C4';

/** Levels of the sample's items: a plain list, or one item with others under it. */
const FLAT = [0, 0, 0];
const NESTED = [0, 1, 1, 1];

/** Finished tiles. Every key is a built-in layout in a theme accent, so only accents add up. */
const cache = new Map<string, string>();
const MAX_CACHED = 1000;

const num = (value: number): string => String(Math.round(value * 10) / 10);

function sample(
	library: Library,
	id: string,
	levels: readonly number[],
	accent: string,
	height: number,
): PptxSmartArtDrawingShape[] {
	const data = library.textSmartArtData(
		levels.map((level) => ({ text: 'Text', level })),
		id,
		'tile',
	);
	return data
		? relayoutSmartArt(
				{ ...data, colorTransform: { fillColors: [accent], lineColors: [] } },
				STAGE_WIDTH,
				height,
			)
		: [];
}

const labels = (shapes: readonly PptxSmartArtDrawingShape[]): number =>
	shapes.filter((shape) => shape.text?.trim()).length;

/** One shape of the tile, with a bar for its words when there is room for one. */
function shapeSvg(shape: RenderedShape, scale: number): string {
	const paint = [
		`fill="${safeColor(shape.fill, 'none')}"`,
		...(shape.fillOpacity === undefined ? [] : [`fill-opacity="${num(shape.fillOpacity)}"`]),
		`stroke="${safeColor(shape.stroke, 'none')}"`,
		// A line stays visible at the tile's size.
		`stroke-width="${num(Math.min(Math.max(shape.strokeWidth, 0.6 / scale), 1.2 / scale))}"`,
	].join(' ');
	const turn = shape.transform ? ` transform="${shape.transform}"` : '';
	const body =
		shape.kind === 'ellipse'
			? `<ellipse cx="${num(shape.cx)}" cy="${num(shape.cy)}" rx="${num(shape.width / 2)}" ry="${num(shape.height / 2)}" ${paint}${turn}/>`
			: shape.kind === 'path' && shape.pathData
				? `<path d="${shape.pathData}" transform="${shape.pathTransform ?? ''}" ${paint}/>`
				: `<rect x="${num(shape.x)}" y="${num(shape.y)}" width="${num(shape.width)}" height="${num(shape.height)}" rx="${num(shape.rx)}" ${paint}${turn}/>`;
	const width = shape.textWidth * 0.55;
	const thickness = 1.5 / scale;
	if (shape.textLines.length === 0 || shape.textHeight < thickness * 2 || width < thickness) {
		return body;
	}
	const bar = `<rect x="${num(shape.textX - width / 2)}" y="${num(shape.textY - thickness / 2)}" width="${num(width)}" height="${num(thickness)}" fill="${safeColor(shape.fontColor, '#404040')}" fill-opacity="0.8"${shape.textTransform ? ` transform="${shape.textTransform}"` : ''}/>`;
	return body + bar;
}

/** The finished tile of layout `id`, when it has been drawn before. */
export const drawnSmartArtTile = (
	id: string,
	accent: string | undefined,
	size: { width: number; height: number },
): string | undefined =>
	cache.get(`${id}|${safeColor(accent, FALLBACK_ACCENT)}|${size.width}x${size.height}`);

/** Draw layout `id` as a tile; `undefined` when the layout places nothing. */
export function drawSmartArtTile(
	library: Library,
	id: string,
	accent: string | undefined,
	size: { width: number; height: number },
): string | undefined {
	const known = drawnSmartArtTile(id, accent, size);
	if (known) return known;
	const fill = safeColor(accent, FALLBACK_ACCENT);
	const scale = (size.width - INSET * 2) / STAGE_WIDTH;
	const height = (size.height - INSET * 2) / scale;
	const tree = library.findBuiltinSmartArtLayout(id)?.category === 'hierarchy';
	let shapes = sample(library, id, tree ? NESTED : FLAT, fill, height);
	// Layouts around one item (Basic Radial, Titled Matrix) take the others from its children.
	if (!tree && labels(shapes) < FLAT.length) {
		const nested = sample(library, id, NESTED, fill, height);
		if (labels(nested) > labels(shapes)) shapes = nested;
	}
	if (shapes.length === 0) return undefined;
	const stage = { minX: 0, minY: 0, width: STAGE_WIDTH, height };
	const body = projectDrawingShapes('tile', shapes, stage, [fill], 'flat')
		.map((shape) => shapeSvg(shape, scale))
		.join('');
	const svg = svgTile(
		size.width,
		size.height,
		'',
		`<rect x="0" y="0" width="${num(size.width)}" height="${num(size.height)}" fill="#FFFFFF"/>` +
			`<g transform="translate(${INSET} ${INSET}) scale(${scale.toFixed(4)})">${body}</g>`,
	);
	if (cache.size >= MAX_CACHED) cache.clear();
	cache.set(`${id}|${fill}|${size.width}x${size.height}`, svg);
	return svg;
}
