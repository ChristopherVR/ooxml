// `draw:transform` (ODF 1.4 Part 3, 19.228): a list of transforms, applied to the shape in the
// order they are written. ODF 1.4 gives the angle of `rotate` in radians, as applications write it
// (1.2 and 1.3 said degrees). The standard does not say which way it turns; applications turn
// counterclockwise, and so does this.
import { EMU_PER_POINT } from '../../units/constants';
import { lengthToPoints } from './odf';

/** x' = a x + c y + e, y' = b x + d y + f, in points with y running down. */
export type Affine = readonly [a: number, b: number, c: number, d: number, e: number, f: number];

const MAX_LENGTH = 1_000;
const MAX_STEPS = 16;
/** Largest coordinate or factor taken from a drawing. */
const MAX_VALUE = 1e7;

/** `next` applied after `first`. */
const then = (first: Affine, next: Affine): Affine => [
	next[0] * first[0] + next[2] * first[1],
	next[1] * first[0] + next[3] * first[1],
	next[0] * first[2] + next[2] * first[3],
	next[1] * first[2] + next[3] * first[3],
	next[0] * first[4] + next[2] * first[5] + next[4],
	next[1] * first[4] + next[3] * first[5] + next[5],
];

/** One transform; a skew has no counterpart in a sheet shape. */
function step(name: string, args: readonly string[]): Affine | undefined {
	const n = args.map(Number);
	/** A length; without a unit only 0 is clear. */
	const at = (index: number) => (n[index] === 0 ? 0 : (lengthToPoints(args[index]) ?? NaN));
	const [first = NaN, second = first] = n;
	if (name === 'rotate' && args.length === 1) {
		const [cos, sin] = [Math.cos(first), Math.sin(first)];
		return [cos, -sin, sin, cos, 0, 0];
	}
	if (name === 'scale' && (args.length === 1 || args.length === 2))
		return [first, 0, 0, second, 0, 0];
	if (name === 'translate' && (args.length === 1 || args.length === 2))
		return [1, 0, 0, 1, at(0), args.length === 2 ? at(1) : 0];
	if (name === 'matrix' && args.length === 6) return [n[0]!, n[1]!, n[2]!, n[3]!, at(4), at(5)];
	return undefined;
}

/** The transform `raw` describes, or undefined when a sheet shape cannot follow it. */
export function readTransform(raw: string): Affine | undefined {
	const parts = raw.length <= MAX_LENGTH ? raw.split(')') : [];
	// What follows the last closing parenthesis is white space at most.
	if (parts.pop()?.trim() !== '' || !parts.length || parts.length > MAX_STEPS) return undefined;
	let all: Affine = [1, 0, 0, 1, 0, 0];
	for (const part of parts) {
		const [head = '', body, ...more] = part.split('(');
		if (body === undefined || more.length) return undefined;
		const list = (text: string) => text.split(/[\s,]/).filter(Boolean);
		const [name = '', ...rest] = list(head);
		const next = rest.length ? undefined : step(name, list(body));
		if (!next) return undefined;
		all = then(all, next);
	}
	return all.every((value) => Math.abs(value) < MAX_VALUE) ? all : undefined;
}

export const transformPoint = ([a, b, c, d, e, f]: Affine, x: number, y: number) => ({
	x: a * x + c * y + e,
	y: b * x + d * y + f,
});

/** Whether the transform only moves. */
export const isMove = ([a, b, c, d]: Affine): boolean => Math.hypot(a - 1, b, c, d - 1) < 1e-6;

export interface OdsBox {
	x: number;
	y: number;
	w: number;
	h: number;
}

/**
 * A box after `transform`: where it is before it is turned about its centre, how far it is turned
 * (degrees clockwise) and whether it is mirrored. Undefined when it is no longer a rectangle.
 */
export function transformBox(
	transform: Affine,
	{ x, y, w, h }: OdsBox,
): { box: OdsBox; rotation: number; flipV: boolean } | undefined {
	const [a, b, c, d] = transform;
	const across = { x: a * w, y: b * w };
	const down = { x: c * h, y: d * h };
	const width = Math.hypot(across.x, across.y);
	const height = Math.hypot(down.x, down.y);
	const skew = across.x * down.x + across.y * down.y;
	if (!(width > 0 && height > 0 && width < MAX_VALUE && height < MAX_VALUE)) return undefined;
	if (Math.abs(skew) > 1e-3 * width * height) return undefined;
	const centre = transformPoint(transform, x + w / 2, y + h / 2);
	const turn = (Math.atan2(across.y, across.x) * 180) / Math.PI;
	return {
		box: { x: centre.x - width / 2, y: centre.y - height / 2, w: width, h: height },
		rotation: normalTurn(turn),
		flipV: across.x * down.y - across.y * down.x < 0,
	};
}

/** Degrees in [0, 360), to the 60,000th that DrawingML can hold. */
export function normalTurn(degrees: number): number {
	const turn = Math.round((((degrees % 360) + 360) % 360) * 60_000) / 60_000;
	return turn === 360 ? 0 : turn;
}

/** A point of a box turned `degrees` clockwise about the box's centre. */
export function turnPoint(
	{ x, y, w, h }: OdsBox,
	degrees: number,
	point: { x: number; y: number },
): { x: number; y: number } {
	const angle = (degrees * Math.PI) / 180;
	const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
	const [cx, cy] = [x + w / 2, y + h / 2];
	const [dx, dy] = [point.x - cx, point.y - cy];
	return { x: cx + dx * cos - dy * sin, y: cy + dx * sin + dy * cos };
}

/** A length in EMU as written: in points. */
export const emuPoints = (emu: number) => `${Number((emu / EMU_PER_POINT).toFixed(6))}pt`;

/** The attributes that place a box, in EMU, turned `degrees` clockwise about its centre. */
export function placeXml(box: OdsBox, degrees = 0): string {
	const turn = normalTurn(degrees);
	const size = ` svg:width="${emuPoints(box.w)}" svg:height="${emuPoints(box.h)}"`;
	if (!turn) return ` svg:x="${emuPoints(box.x)}" svg:y="${emuPoints(box.y)}"${size}`;
	// Turned about the box's corner at the origin (counterclockwise), then moved to its place.
	const corner = turnPoint(box, turn, box);
	const radians = Number(((-turn * Math.PI) / 180).toFixed(9));
	return `${size} draw:transform="rotate(${radians}) translate(${emuPoints(corner.x)} ${emuPoints(corner.y)})"`;
}
