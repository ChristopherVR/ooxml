// The printed body as slices: vertical pieces of laid-out content (a line, a table row, a
// picture) holding drawing operations in a y-down space relative to the slice's top, in layout
// points before the fit-to-width scale. The pager keeps a slice on one page when it fits and
// otherwise cuts it between lines (`cutSlice`).

import type { PdfImageResource } from '../pdf/write/index';
import type { EmailTextStyle } from './html-blocks';
import type { EmailDrawing } from './svg-drawing';

/** A run of text as measured and painted. `family` is the resolved family. */
export interface Run extends EmailTextStyle {
	text: string;
	size: number;
	/** Where the text starts in its paragraph, in a paragraph ordered for display (`layout-bidi`). */
	offset?: number;
	/** Read right to left: painted from its last character to its first. */
	rtl?: boolean;
}

/** How a border rectangle is drawn when it is not solid: along its length, vertical or not. */
export interface BorderPaint {
	style: 'dashed' | 'dotted' | 'double';
	vertical: boolean;
}

/** Where one tile of a background picture sits, in the slice's space. */
export interface Tile {
	x: number;
	y: number;
	w: number;
	h: number;
}

export type Op =
	/** `y` is the baseline; `top` and `bottom` bound the line box. `color` is `RRGGBB`. */
	| { kind: 'text'; x: number; y: number; top: number; bottom: number; run: Run; color: string }
	| {
			kind: 'rect';
			x: number;
			y: number;
			w: number;
			h: number;
			color: string;
			border?: BorderPaint;
	  }
	/** A background picture clipped to the rectangle, drawn once or tiled from `tile`. */
	| {
			kind: 'backdrop';
			x: number;
			y: number;
			w: number;
			h: number;
			resource: PdfImageResource;
			tile: Tile;
			repeat: boolean;
	  }
	| { kind: 'image'; x: number; y: number; w: number; h: number; resource: PdfImageResource }
	| { kind: 'drawing'; x: number; y: number; w: number; h: number; drawing: EmailDrawing }
	| { kind: 'link'; x: number; y: number; w: number; h: number; uri: string };

export interface Slice {
	height: number;
	ops: Op[];
}

/** The vertical extent of an operation that must not be cut. */
function atom(op: Op): [number, number] | undefined {
	if (op.kind === 'text') return [op.top, op.bottom];
	if (op.kind === 'image' || op.kind === 'drawing' || op.kind === 'link')
		return [op.y, op.y + op.h];
	return undefined;
}

const shift = (op: Op, dy: number): Op =>
	op.kind === 'text'
		? { ...op, y: op.y + dy, top: op.top + dy, bottom: op.bottom + dy }
		: op.kind === 'backdrop'
			? { ...op, y: op.y + dy, tile: { ...op.tile, y: op.tile.y + dy } }
			: { ...op, y: op.y + dy };

/**
 * Cut `slice` at or above `room`: no line or picture is split unless one alone is taller than
 * `room` at the top of the slice. Rectangles (backgrounds, borders) are split at the cut.
 */
export function cutSlice(slice: Slice, room: number): [Slice, Slice] {
	const atoms = slice.ops.map(atom).filter((extent) => extent !== undefined);
	let cut = room;
	// Each pass moves the cut up to the top of a line it would split; bounded for hostile rows.
	for (let pass = 0; pass < 64; pass++) {
		let moved = false;
		for (const [top, bottom] of atoms)
			if (top < cut - 0.01 && bottom > cut + 0.01) {
				cut = top;
				moved = true;
			}
		if (!moved) break;
	}
	if (cut <= 0.01) cut = room;
	const first: Op[] = [];
	const rest: Op[] = [];
	for (const op of slice.ops) {
		if (op.kind === 'rect' || op.kind === 'backdrop') {
			if (op.y < cut) first.push({ ...op, h: Math.min(op.h, cut - op.y) });
			if (op.y + op.h > cut) {
				const y = Math.max(op.y, cut);
				const moved = shift(op, -cut);
				rest.push({ ...moved, y: y - cut, h: op.y + op.h - y } as Op);
			}
			continue;
		}
		const extent = atom(op)!;
		if (extent[0] < cut - 0.01) first.push(op);
		else rest.push(shift(op, -cut));
	}
	return [
		{ height: cut, ops: first },
		{ height: Math.max(0, slice.height - cut), ops: rest },
	];
}

/** Slices stacked into one: the content of a table cell. */
export function stackSlices(slices: readonly Slice[]): Slice {
	const ops: Op[] = [];
	let y = 0;
	for (const slice of slices) {
		for (const op of slice.ops) ops.push(y ? shift(op, y) : op);
		y += slice.height;
	}
	return { height: y, ops };
}

/** `ops` moved by `dx`, `dy`. */
export function moveOps(ops: readonly Op[], dx: number, dy: number): Op[] {
	return ops.map((op) => {
		const moved = dy ? shift(op, dy) : { ...op };
		moved.x += dx;
		if (moved.kind === 'backdrop' && dx) moved.tile = { ...moved.tile, x: moved.tile.x + dx };
		return moved;
	});
}

const luminance = (hex: string): number => {
	const channel = (at: number) => {
		const value = parseInt(hex.slice(at, at + 2), 16) / 255;
		return value <= 0.03928 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4;
	};
	return 0.2126 * channel(0) + 0.7152 * channel(2) + 0.0722 * channel(4);
};

/**
 * The colour to print text of `color` on `background` (both `RRGGBB`): the text's own unless it
 * would be (nearly) invisible there, as white text is on a background that is not printed.
 * Then black, or white on a dark background.
 */
export function legibleColor(color: string, background: string): string {
	const text = luminance(color);
	const ground = luminance(background);
	const ratio = (Math.max(text, ground) + 0.05) / (Math.min(text, ground) + 0.05);
	if (ratio >= 1.5) return color;
	return ground > 0.18 ? '000000' : 'FFFFFF';
}
