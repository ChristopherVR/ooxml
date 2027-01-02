// Painting what a filled rectangle cannot show: dashed, dotted and double borders (stroked with
// a PDF dash array, in phase with the page so a border split across lines stays regular) and
// background pictures (clipped, drawn once or tiled with a PDF tiling pattern), and `<svg>`
// drawings. Coordinates are
// page points, y down, after the fit-to-width scale.

import type { PdfFontSet, PdfImageResource, PdfVectorPage } from '../pdf/write/index';
import type { BorderPaint } from './layout-ops';
import type { PdfWriter } from './pdf-flow';
import type { EmailDrawing } from './svg-drawing';

interface Rect {
	x: number;
	y: number;
	w: number;
	h: number;
}

/** A number for a content stream: no exponent, at most three decimals. */
const num = (value: number) => {
	const rounded = Math.round(value * 1000) / 1000;
	return Number.isFinite(rounded) && Math.abs(rounded) >= 0.001 ? `${rounded}` : '0';
};

const rgb = (hex: string): [number, number, number] => [
	parseInt(hex.slice(0, 2), 16) / 255,
	parseInt(hex.slice(2, 4), 16) / 255,
	parseInt(hex.slice(4, 6), 16) / 255,
];

const modulo = (value: number, period: number) => ((value % period) + period) % period;

/** A border edge drawn dashed, dotted or double over `area`, in `color` (`RRGGBB`). */
export function paintBorder(
	page: PdfVectorPage,
	border: BorderPaint,
	color: string,
	area: Rect,
): void {
	const [r, g, b] = rgb(color);
	const { x, y, w, h } = area;
	if (!(w > 0 && h > 0)) return;
	const vertical = border.vertical;
	if (border.style === 'double') {
		// Two lines a third of the width each, at the outer edges, as browsers draw it.
		page.fillColor(r, g, b);
		if (vertical) {
			page.rect(x, y, w / 3, h);
			page.rect(x + (w * 2) / 3, y, w / 3, h);
		} else {
			page.rect(x, y, w, h / 3);
			page.rect(x, y + (h * 2) / 3, w, h / 3);
		}
		page.op('f');
		return;
	}
	const thickness = vertical ? w : h;
	const start = vertical ? y : x;
	let dash: number[];
	let cap = 0;
	let phase: number;
	if (border.style === 'dashed') {
		const length = Math.max(thickness * 3, 1.5);
		dash = [length, length];
		phase = modulo(start, length * 2);
	} else if (thickness < 1.5) {
		// Thin dots are squares.
		dash = [thickness, thickness];
		phase = modulo(start, thickness * 2);
	} else {
		cap = 1;
		dash = [0, thickness * 2];
		phase = modulo(start - thickness / 2, thickness * 2);
	}
	const [x0, y0, x1, y1] = vertical
		? [x + w / 2, y, x + w / 2, y + h]
		: [x, y + h / 2, x + w, y + h / 2];
	page.strokeColor(r, g, b);
	page.op(`${num(thickness)} w ${cap} J 0 j [${dash.map(num).join(' ')}] ${num(phase)} d`);
	page.op(`${num(x0)} ${num(y0)} m ${num(x1)} ${num(y1)} l S`);
}

/** One tile page per picture and tile size, shared by every box that repeats it. */
const tiles = new WeakMap<PdfImageResource, Map<string, PdfVectorPage>>();
const MAX_TILE_SIZES = 64;

function tilePage(writer: PdfWriter, resource: PdfImageResource, w: number, h: number) {
	let sizes = tiles.get(resource);
	if (!sizes) tiles.set(resource, (sizes = new Map()));
	const key = `${num(w)}x${num(h)}`;
	let tile = sizes.get(key);
	if (!tile) {
		tile = new writer.PdfVectorPage(w, h);
		// Pattern space is the page's y-down space: the picture's top row at y = 0.
		tile.concat([w, 0, 0, -h, 0, h]);
		tile.drawImage(resource);
		if (sizes.size < MAX_TILE_SIZES) sizes.set(key, tile);
	}
	return tile;
}

/** A background picture clipped to `clip`, one tile at `tile`, repeated from it when asked. */
export function paintBackdrop(
	writer: PdfWriter,
	page: PdfVectorPage,
	op: { resource: PdfImageResource; repeat: boolean },
	clip: Rect,
	tile: Rect,
): void {
	if (!(clip.w > 0 && clip.h > 0 && tile.w > 0 && tile.h > 0)) return;
	page.save();
	page.rect(clip.x, clip.y, clip.w, clip.h);
	page.op('W n');
	if (op.repeat) {
		page.fillPattern(tilePage(writer, op.resource, tile.w, tile.h), [[1, 0, 0, 1, tile.x, tile.y]]);
		page.rect(clip.x, clip.y, clip.w, clip.h);
		page.op('f');
	} else {
		page.concat([tile.w, 0, 0, -tile.h, tile.x, tile.y + tile.h]);
		page.drawImage(op.resource);
	}
	page.restore();
}

/**
 * A drawing as vector shapes and text in `area`, clipped to it; false when part of it could not
 * be drawn. `family` maps a listed `font-family` as for the text around it.
 */
export function paintDrawing(
	writer: PdfWriter,
	page: PdfVectorPage,
	drawing: EmailDrawing,
	area: Rect,
	fonts: PdfFontSet,
	family: (listed: string) => string,
): boolean {
	const { root, images } = drawing;
	const { x, y, w, h } = area;
	if (!(w > 0 && h > 0)) return true;
	// Without a view box, user units are CSS pixels.
	const scale = root.hasAttribute('viewBox') ? 1 : w / drawing.width;
	page.save();
	page.rect(x, y, w, h);
	page.op('W n');
	page.concat([scale, 0, 0, scale, x, y]);
	page.concat(writer.viewBoxMatrix(root, w / scale, h / scale));
	const alpha = writer.number(root.getAttribute('opacity'), 1);
	const { omitted, notes } = writer.drawSvgLayers(page, root, images, fonts, alpha, family);
	page.restore();
	return !omitted.length && !notes.includes(writer.PDF_SVG_NOTES.reflectionDropped);
}
