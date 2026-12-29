import type { VisioBevel } from '../bevel-3d';
import type { Projection } from '../solid-3d';
import type { Lamps } from '../scene-3d';
import type { Light, Lit } from './light-rigs';
import type { ReliefEdge } from './relief-outline';
import type { ReliefArea, ReliefField } from './relief-field';

/** Points of a picture beside each other that are worked out for one of its own. */
export const FINER = 2;
export interface ReliefLine {
	color: string;
	width: number;
	opacity: number;
	/**
	 * The outer edge of a line that is clear or has gaps, where its corners are round. Such a shape is
	 * drawn flat first and then put on the solid, which reaches further out than the drawing.
	 */
	outer?: readonly ReliefEdge[];
	/** Shares of its width that it has, from the outside. */
	strands?: readonly (readonly number[])[];
	dashed?: true;
}
export interface ReliefRequest {
	/** The outlines of the area. */
	area: ReliefArea;
	bevel: VisioBevel;
	/** How many inches a unit is. */
	unit: number;
	/** The color of the area, or what stands for all of them. */
	fill: string;
	opacity: number;
	/** A partly transparent picture needs the complete surface to keep its alpha. */
	picture?: 'opaque' | 'alpha';
	/** The colors of a gradient, hatch or picture, with how much they cover. */
	fillAt?: ((x: number, y: number) => readonly number[]) | undefined;
	/** Tells one gradient or paint from another. */
	paintKey?: string | undefined;
	/** Whether the colors are known everywhere; else the picture only holds the light on them. */
	plain: boolean;
	/** The colors that are drawn as paths are those of the flat face in the light, not the bare ones. */
	faceLit: boolean;
	/** The line around the area: the bevel starts at its outer edge. */
	line?: ReliefLine | undefined;
	/** The contour: a tube around the outer edge, half in front of the bevel where that is low. */
	contour?: { color: string; width: number } | undefined;
	/** How the shape is turned. */
	projection?: Projection | undefined;
	lamps?: Lamps | undefined;
	/** Whether the shape has walls behind its bevel, so that its back is not seen here. */
	deep?: boolean;
	/** What is lower than this lies inside another solid. */
	floor?: number | undefined;
}
export type Rgb = [number, number, number];
/** Writes the color and the cover of a place, which is `t` inside the outer edge, to `out`. */
export type ReliefPaint = (
	x: number,
	y: number,
	t: number,
	out: [number, number, number, number],
) => void;
export const rgbOf = (color: string): Rgb => {
	const hex = /^#([\da-f]{6})/i.exec(color)?.[1];
	const value = hex ? parseInt(hex, 16) : 0x808080;
	return [(value >> 16) / 255, ((value >> 8) & 255) / 255, (value & 255) / 255];
};
/** The colors of one picture as they add up, each times how much it covers. */
export interface Canvas {
	columns: number;
	rows: number;
	values: Float32Array;
}

/** What the turned and the plain picture have in common. */
export interface Relief {
	request: ReliefRequest;
	field: ReliefField;
	before: number;
	/** The width and height of the bevel in the units of the shape. */
	width: number;
	height: number;
	/** The slope of the bevel's surface at a depth, and how high it is above the lowest point. */
	slope(t: number): number;
	/** How high the bevel is above its lowest point at a depth. */
	rise(t: number): number;
	paint: ReliefPaint;
	/** The color of the contour where it hides the bevel. */
	rim: Rgb;
	/** The light on the flat face, seen from straight above. */
	face: Lit;
	light: Light;
}

export const clamp = (value: number) => (value < 0 ? 0 : value > 1 ? 1 : value);

const own: [number, number, number, number] = [0, 0, 0, 0];
/**
 * Adds a lit place of the solid to a picture: its color, or only what turns the color that is drawn
 * there already into it.
 */
export function addPlace(
	values: Float32Array,
	at: number,
	{ request, face, paint }: Relief,
	x: number,
	y: number,
	t: number,
	{ times, plus, cover: clear }: Lit,
	whole: boolean,
): void {
	paint(x, y, t, own);
	const opacity = own[3];
	if (!opacity) return;
	const red = clamp(own[0] * times[0] + plus[0]);
	const green = clamp(own[1] * times[1] + plus[1]);
	const blue = clamp(own[2] * times[2] + plus[2]);
	if (whole) {
		const cover = clear * opacity;
		values[at]! += red * cover;
		values[at + 1]! += green * cover;
		values[at + 2]! += blue * cover;
		values[at + 3]! += cover;
		return;
	}
	let [r, g, b] = own as readonly number[] as Rgb;
	if (request.faceLit) {
		r = clamp(r * face.times[0] + face.plus[0]);
		g = clamp(g * face.times[1] + face.plus[1]);
		b = clamp(b * face.times[2] + face.plus[2]);
	}
	const cover = Math.max(share(r, red), share(g, green), share(b, blue));
	if (cover < 1e-3) return;
	values[at]! += opacity * clamp(red - r * (1 - cover));
	values[at + 1]! += opacity * clamp(green - g * (1 - cover));
	values[at + 2]! += opacity * clamp(blue - b * (1 - cover));
	values[at + 3]! += opacity * cover;
}
/** How much has to lie over a level to make another one of it. */
const share = (from: number, to: number): number =>
	to < from ? 1 - to / from : from < 1 ? (to - from) / (1 - from) : 0;

/** Paints a place of the contour. */
export function addRim(values: Float32Array, at: number, { rim }: Relief): void {
	for (let c = 0; c < 3; c++) values[at + c]! += rim[c]!;
	values[at + 3]! += 1;
}
/**
 * Whether a tube around the edge hides a place `t` inside it and `high` above it from a viewer in the
 * direction (`into`, `up`), counted the same ways.
 */
export function behindRim(
	radius: number,
	t: number,
	high: number,
	into: number,
	up: number,
): boolean {
	const long = Math.sqrt(into * into + up * up);
	if (!radius || !long) return false;
	const aside = (t * up - high * into) / long;
	const front = radius * radius - aside * aside;
	const along = (t * into + high * up) / long;
	return front > 0 && (along < 0 || along * along < front);
}

export function newCanvas(places: number, lines: number): Canvas {
	const [columns, rows] = [Math.ceil(places / FINER), Math.ceil(lines / FINER)];
	return { columns, rows, values: new Float32Array(columns * rows * 4) };
}
