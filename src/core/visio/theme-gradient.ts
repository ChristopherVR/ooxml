import { elements } from '../xml/index';
import type { VisioLinearGradient } from './model';
import {
	perFormat,
	colorChoice,
	drawingPaint,
	integer,
	themeChild,
	themeChildren,
	type ThemeColorSource,
} from './theme-color';

/**
 * DrawingML ang is clockwise; Visio local coordinates are y-up. Project the
 * rectangle onto the unscaled direction to obtain the complete color range.
 * Visio ignores a:lin@scaled, a:gradFill@flip, and a:tileRect (MS-VSDX 2.3.4.2.22).
 * https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-vsdx/5c862363-87dc-41d4-90d0-a892bf545fdf
 * https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.lineargradientfill
 * https://learn.microsoft.com/en-us/answers/questions/2248059/non-preset-(a-tilerect)-behaves-strange-in-case-of
 */
export function linearGradientEndpoints(
	width: number,
	height: number,
	angle: number,
): Pick<VisioLinearGradient, 'start' | 'end'> {
	const radians = ((angle / 60_000) * Math.PI) / 180;
	const clean = (value: number) => (Math.abs(value) < 1e-12 ? 0 : value);
	const dx = clean(Math.cos(radians)),
		dy = clean(-Math.sin(radians));
	const half = (Math.abs(dx) * width + Math.abs(dy) * height) / 2;
	return {
		start: [width / 2 - dx * half, height / 2 - dy * half],
		end: [width / 2 + dx * half, height / 2 + dy * half],
	};
}

/** A theme gradient in the terms of the FillGradient (or LineGradient) cells. */
export interface ThemeGradient {
	/** FillGradientDir: 0 linear, 1-7 radial, 8-12 rectangular, 13 path. */
	direction: number;
	/** FillGradientAngle in radians. */
	angle: number;
	rotates: boolean;
	stops: { color: string; transparency: number; position: number }[];
}
/** Visio's gradient sections have ten rows. */
export const GRADIENT_ROWS = 10;

/** FillGradientDir by the `a:fillToRect` (left, top, right, bottom in percent) of a path. */
const CENTRES: Readonly<Record<string, Readonly<Record<string, number>>>> = {
	circle: {
		'50,50,50,50': 3,
		'0,0,100,100': 7,
		'100,100,0,0': 1,
		'100,0,0,100': 6,
		'0,100,100,0': 2,
		'50,-80,50,180': 4,
		'50,130,50,-30': 5,
	},
	rect: {
		'50,50,50,50': 10,
		'0,0,100,100': 12,
		'100,100,0,0': 8,
		'100,0,0,100': 11,
		'0,100,100,0': 9,
	},
};
function pathDirection(path: Element): number {
	const kind = path.getAttribute('path') ?? '';
	if (kind === 'shape') return 13;
	const rect = themeChild(path, 'fillToRect');
	if (!rect) return kind === 'circle' ? 3 : 0;
	const key = ['l', 't', 'r', 'b']
		.map((side) => {
			const value = rect.getAttribute(side) ?? '0';
			return /^-?\d{1,7}$/.test(value) ? Number(value) / 1000 : NaN;
		})
		.join(',');
	const centres = Object.hasOwn(CENTRES, kind) ? CENTRES[kind]! : {};
	return Object.hasOwn(centres, key) ? centres[key]! : 0;
}

const stopLists = new WeakMap<Element, Element[] | null>();
/** The stops of a list that count, kept so that a long list is walked once. */
function stopNodes(list: Element | undefined): Element[] | null {
	if (!list) return null;
	let nodes = stopLists.get(list);
	if (nodes === undefined) {
		const all = elements(list);
		nodes = themeChildren(list, 'gs').slice(0, GRADIENT_ROWS);
		// Visio does not read a theme that has a gradient of one stop.
		if (nodes.length < 2 || all.some((node) => node.localName !== 'gs')) nodes = null;
		stopLists.set(list, nodes);
	}
	return nodes;
}

/** Shared by the shapes that use it: never change it. Undefined when a stop has no place or a colour that is not understood. */
export const themeGradient = perFormat(readGradient);
function readGradient(
	fill: Element,
	colors: ReadonlyMap<string, ThemeColorSource>,
	base: string | undefined,
): ThemeGradient | undefined {
	const nodes = stopNodes(themeChild(fill, 'gsLst'));
	if (!nodes) return undefined;
	const stops: ThemeGradient['stops'] = [];
	for (const node of nodes) {
		const position = integer(node.getAttribute('pos'));
		const paint = drawingPaint(colorChoice(node), colors, base);
		if (position === undefined || position > 100_000 || !paint) return undefined;
		stops.push({
			color: paint.color,
			transparency: 1 - paint.opacity,
			position: position / 100_000,
		});
	}
	const lin = themeChild(fill, 'lin'),
		path = themeChild(fill, 'path');
	const raw = lin?.getAttribute('ang') ?? '0';
	if (!/^\d{1,8}$/.test(raw)) return undefined;
	// A path has the angle its cells would have unset: 90 degrees.
	const degrees = path ? 90 : (Number(raw) / 60_000) % 360;
	return {
		direction: path ? pathDirection(path) : 0,
		angle: (degrees * Math.PI) / 180,
		rotates: !['0', 'false'].includes(fill.getAttribute('rotWithShape') ?? '1'),
		stops,
	};
}
