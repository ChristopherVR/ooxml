// What the PDF writer draws of a mail body's `<svg>` just as it is written. A mask hides whatever it
// does not show, so one that is drawn almost right can hide the text of a message. It is therefore
// used only when all of it is on this list: an attribute, a value or a style property that is not
// known here leaves the mask out, and what it covers is drawn whole.

import type { PdfWriter } from './pdf-flow';
import { isPlain } from './svg-lengths';

type Test = (value: string) => boolean;

const any: Test = () => true;
const oneOf = (...values: readonly string[]): Test => {
	const known = new Set(values);
	return (value) => known.has(value.trim());
};
const between =
	(least: number, most: number): Test =>
	(value) =>
		isPlain(value) && Number(value) >= least && Number(value) <= most;
const numbers = (value: string): number[] | undefined => {
	const parts = value.trim().split(/[\s,]+/);
	return parts.every(isPlain) ? parts.map(Number) : undefined;
};
const positive: Test = (value) => isPlain(value) && Number(value) >= 0;

/** Numbers a transform function takes. */
const ARGUMENTS: Readonly<Record<string, readonly number[]>> = {
	matrix: [6],
	translate: [1, 2],
	scale: [1, 2],
	rotate: [1, 3],
	skewX: [1],
	skewY: [1],
};
const transform: Test = (value) => {
	const rest = value.replace(
		/([a-zA-Z]{1,16})\s{0,8}\(([^()]*)\)/g,
		(_, name: string, list: string) => {
			const given = numbers(list);
			const known = Object.hasOwn(ARGUMENTS, name) ? ARGUMENTS[name] : undefined;
			return given && known?.includes(given.length) ? ' ' : '?';
		},
	);
	return /^[\s,]*$/.test(rest);
};

const viewBox: Test = (value) => {
	const box = numbers(value);
	return box?.length === 4 && box[2]! > 0 && box[3]! > 0;
};
const points: Test = (value) => (numbers(value)?.length ?? 0) >= 4;
const dashes: Test = (value) =>
	value === 'none' || (numbers(value)?.every((length) => length >= 0) ?? false);
const units = oneOf('userSpaceOnUse', 'objectBoundingBox');
const gradientPlace: Test = (value) => isPlain(value.trim().replace(/%$/, ''));

/** Says something about an element, not how it is drawn. */
const ABOUT = /^(?:id|class|lang|role|tabindex|focusable|version|baseProfile|style|aria-[\w-]+)$/;

/** Paints are read, or reported, where the style of an element is written out. */
const STYLE: Readonly<Record<string, Test>> = {
	color: any,
	fill: any,
	stroke: any,
	'stop-color': any,
	'fill-opacity': between(0, 1),
	'stroke-opacity': between(0, 1),
	'stop-opacity': between(0, 1),
	opacity: between(0, 1),
	'fill-rule': oneOf('nonzero', 'evenodd'),
	'clip-rule': oneOf('nonzero', 'evenodd'),
	'stroke-width': positive,
	'stroke-miterlimit': (value) => isPlain(value) && Number(value) >= 1,
	'stroke-linecap': oneOf('butt', 'round', 'square'),
	'stroke-linejoin': oneOf('miter', 'round', 'bevel'),
	'stroke-dasharray': dashes,
	'stroke-dashoffset': isPlain,
	// The size of a marker follows the line, and the writer draws it in one size.
	'marker-start': oneOf('none'),
	'marker-end': oneOf('none'),
	'font-family': any,
	'font-size': positive,
	'font-weight': any,
	'font-style': oneOf('normal', 'italic'),
	'letter-spacing': (value) => value === 'normal' || isPlain(value),
	'text-anchor': oneOf('start', 'middle', 'end'),
	'text-decoration': any,
	'dominant-baseline': oneOf('auto', 'alphabetic'),
	display: oneOf('inline', 'block', 'inline-block'),
	overflow: oneOf('visible', 'hidden'),
	'clip-path': (value) => value === 'none' || value.startsWith('url('),
	mask: any,
	'mask-type': (value) => /^(?:alpha|luminance)$/i.test(value),
	transform,
};

const plain = (...names: readonly string[]): Record<string, Test> =>
	Object.fromEntries(names.map((name) => [name, isPlain]));

const OWN: Readonly<Record<string, Readonly<Record<string, Test>>>> = {
	g: {},
	svg: {
		...plain('x', 'y', 'width', 'height'),
		viewBox,
		preserveAspectRatio: (value) =>
			/^(?:none|x(?:Min|Mid|Max)Y(?:Min|Mid|Max)(?:\s+(?:meet|slice))?)$/.test(value.trim()),
	},
	rect: plain('x', 'y', 'width', 'height', 'rx', 'ry'),
	circle: plain('cx', 'cy', 'r'),
	ellipse: plain('cx', 'cy', 'rx', 'ry'),
	line: plain('x1', 'y1', 'x2', 'y2'),
	polyline: { points },
	polygon: { points },
	path: { d: any },
	text: plain('x', 'y'),
	tspan: plain('x', 'y'),
	// Whether the picture keeps its shape is looked at where it is read.
	image: { ...plain('x', 'y', 'width', 'height'), href: any, preserveAspectRatio: any },
	mask: { x: any, y: any, width: any, height: any, maskUnits: units, maskContentUnits: units },
	pattern: {
		x: any,
		y: any,
		width: any,
		height: any,
		href: any,
		viewBox,
		patternUnits: units,
		patternContentUnits: units,
		patternTransform: transform,
	},
	clipPath: { clipPathUnits: oneOf('userSpaceOnUse') },
	linearGradient: {
		x1: gradientPlace,
		y1: gradientPlace,
		x2: gradientPlace,
		y2: gradientPlace,
	},
	radialGradient: {
		cx: gradientPlace,
		cy: gradientPlace,
		r: gradientPlace,
		fx: gradientPlace,
		fy: gradientPlace,
		fr: gradientPlace,
	},
	stop: { offset: gradientPlace },
	defs: {},
	use: { ...plain('x', 'y'), width: any, height: any, href: any },
	a: { href: any, target: any, rel: any, download: any },
};
const GRADIENT: Readonly<Record<string, Test>> = {
	href: any,
	gradientUnits: units,
	gradientTransform: transform,
	spreadMethod: oneOf('pad', 'repeat', 'reflect'),
};

/** Whether the writer puts the places of a gradient where SVG does, whatever units it inherits. */
function placed(gradient: Element): boolean {
	const own = gradient.getAttribute('gradientUnits');
	const sides =
		gradient.localName === 'linearGradient' ? ['x1', 'y1', 'x2', 'y2'] : ['cx', 'cy', 'r'];
	const values = [...sides, 'fx', 'fy', 'fr'].map((name) => gradient.getAttribute(name));
	const shares = values.some((value) => value?.includes('%'));
	const needed = gradient.localName === 'linearGradient' ? ['x2'] : sides;
	const given = needed.every((name) => gradient.hasAttribute(name));
	if (own === 'userSpaceOnUse') return !shares && given;
	return !gradient.hasAttribute('href') || (!shares && given) || own === 'objectBoundingBox';
}

/** Whether the writer draws `element`, whose style is written out, as SVG says. */
export function isExact(element: Element, writer: PdfWriter): boolean {
	const name = element.localName;
	const own = Object.hasOwn(OWN, name) ? OWN[name] : undefined;
	if (!own) return false;
	const gradient = name === 'linearGradient' || name === 'radialGradient';
	for (const { name: attribute, value } of Array.from(element.attributes)) {
		// The style of these two is read on the group that stands for them.
		if ((name === 'use' || name === 'a') && Object.hasOwn(STYLE, attribute)) continue;
		const test =
			(Object.hasOwn(own, attribute) && own[attribute]) ||
			(gradient && Object.hasOwn(GRADIENT, attribute) && GRADIENT[attribute]) ||
			(Object.hasOwn(STYLE, attribute) && STYLE[attribute]);
		if (test ? !test(value) : attribute !== 'xmlns' && !ABOUT.test(attribute)) return false;
	}
	if (name === 'path') return !!writer.parsePath(element.getAttribute('d') ?? '');
	return !gradient || placed(element);
}

/** Style that mail puts on everything and that no part of a drawing is drawn with. */
const IDLE =
	/^(?:-moz-|-ms-|mso-|margin|padding|border|outline|background|font|line-height|text-align|text-size|word-|white-space|box-sizing|cursor|pointer-events|user-select|vertical-align|float|table-|list-|max-|min-)/;
/** Whether a style property that is not read leaves the drawing as it is. */
export const isIdle = (property: string): boolean => IDLE.test(property);
