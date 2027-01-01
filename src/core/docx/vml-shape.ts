import { parseCssDeclarations } from '../text/css-values';
import { children, elements, first } from '../xml/index';
import type { InlineImage } from './inline-model';
import type { ShapeSpec } from './shape-model';
import { vmlDrawingPaths } from '../drawingml/vml-path';
import { vmlTypes, type VmlTypeLookup } from '../drawingml/vml-types';
import { EMU_PER_PIXEL, EMU_PER_POINT } from '../units/constants';
import { readVmlGradient, vmlGradientPaint, vmlShare, vmlSolidPaint } from '../drawingml/vml-fill';
import { isVmlShape, vmlFloat, vmlLengthPx, VML_NS } from './vml-placement';
import { vmlTextPath } from './vml-text-path';
import type { XmlElement } from './xml';

const OFFICE_NS = 'urn:schemas-microsoft-com:office:office';
const PRESETS = new Map([
	['rect', 'rect'],
	['roundrect', 'roundRect'],
	['oval', 'ellipse'],
	['1', 'rect'],
	['2', 'roundRect'],
	['3', 'ellipse'],
	['202', 'rect'],
]);
/** VML measures a shape's handles on a square of this side. */
const ADJUST_EXTENT = 21600;

/**
 * The corner size of a rounded rectangle as `roundRect`'s guide, a share of the shorter side. Word
 * takes `arcsize` as that share too: it writes DrawingML's default corner (16667) as `10923f`, one
 * sixth. Without one it is 0.2. Shape type 2 has a handle in its place.
 */
function cornerGuide(shape: XmlElement): Pick<ShapeSpec, 'adjustments'> {
	const round = shape.localName === 'roundrect';
	const raw = shape.getAttribute(round ? 'arcsize' : 'adj')?.trim() ?? '';
	const share = round
		? raw
			? vmlShare(raw)
			: 0.2
		: /^\d{1,9}(?:,|$)/u.test(raw)
			? parseInt(raw, 10) / ADJUST_EXTENT
			: undefined;
	if (share === undefined) return {};
	return { adjustments: { adj: Math.round(Math.min(0.5, Math.max(0, share)) * 100_000) } };
}
const off = (input: string | null | undefined): boolean => /^(?:f|false|0)$/i.test(input ?? '');

/**
 * The turn and flips a VML shape's style gives its box: `rotation` in degrees, or in 1/65536 of a
 * degree with an `fd` suffix (`rotation:-2050306fd`), clockwise about the box's centre, and `flip`
 * naming `x` and/or `y`.
 */
export function vmlTransform(shape: XmlElement): Pick<ShapeSpec, 'rotation' | 'flipH' | 'flipV'> {
	const style = parseCssDeclarations(shape.getAttribute('style') ?? '');
	const result: Pick<ShapeSpec, 'rotation' | 'flipH' | 'flipV'> = {};
	const turn = /^(-?\d+(?:\.\d+)?)(fd)?$/i.exec(style.get('rotation')?.trim() ?? '');
	if (turn) {
		const degrees = (((Number(turn[1]) / (turn[2] ? 65536 : 1)) % 360) + 360) % 360;
		if (degrees) result.rotation = degrees;
	}
	const flip = (style.get('flip') ?? '').toLowerCase();
	if (flip.includes('x')) result.flipH = true;
	if (flip.includes('y')) result.flipV = true;
	return result;
}

/** A shape may inherit its path, coordinate space and default handles
 * from a local v:shapetype. Resolve a unique id in this drawing only. */
export function vmlShapeTypes(container: XmlElement, parent?: VmlTypeLookup<XmlElement>) {
	return vmlTypes(
		children(container, 'shapetype', VML_NS),
		(node) => node.getAttribute('id'),
		parent,
	);
}

const pathOf = (node?: XmlElement) =>
	first(node, 'path', VML_NS)?.getAttribute('v') || node?.getAttribute('path');

function geometry(shape: XmlElement, base: XmlElement | undefined, path: string, strokePx: number) {
	const pair = (key: string, fallback: string) =>
		(shape.getAttribute(key) || base?.getAttribute(key) || fallback)
			.trim()
			.split(/[\s,]+/)
			.map(Number);
	const [left = 0, top = 0] = pair('coordorigin', '0,0');
	const [width = 0, height = 0] = pair('coordsize', '21600,21600');
	const formulas = first(shape, 'formulas', VML_NS) ?? first(base, 'formulas', VML_NS);
	const style = parseCssDeclarations(shape.getAttribute('style') ?? '');
	return vmlDrawingPaths(path, {
		width,
		height,
		left,
		top,
		strokePx,
		widthPx: vmlLengthPx(style.get('width')),
		heightPx: vmlLengthPx(style.get('height')),
		adjustments: shape.getAttribute('adj') ?? '',
		defaultAdjustments: base?.getAttribute('adj') ?? '',
		formulas: formulas
			? children(formulas, 'f', VML_NS)
					.slice(0, 1024)
					.map((formula) => formula.getAttribute('eqn') ?? '')
			: [],
	});
}

/** One shape description for absolute drawings, text boxes and group children. */
export function vmlShapeSpec(
	shape: XmlElement,
	lookup?: VmlTypeLookup<XmlElement>,
): ShapeSpec | undefined {
	const base = lookup?.(shape.getAttribute('type'));
	const type =
		shape.getAttributeNS(OFFICE_NS, 'spt') ||
		base?.getAttributeNS(OFFICE_NS, 'spt') ||
		/_t(\d+)$/.exec(shape.getAttribute('type') ?? '')?.[1];
	const preset = PRESETS.get(shape.localName) ?? PRESETS.get(type ?? '');
	const fill = first(shape, 'fill', VML_NS);
	const inherited = first(base, 'fill', VML_NS);
	const read = (name: string) => {
		const get = (node?: XmlElement) =>
			(name === 'opacity2' ? node?.getAttributeNS(OFFICE_NS, name) : undefined) ??
			node?.getAttribute(name);
		return (
			get(fill) ??
			(name === 'color' ? shape.getAttribute('fillcolor') : null) ??
			get(inherited) ??
			undefined
		);
	};
	const stroke = first(shape, 'stroke', VML_NS) ?? first(base, 'stroke', VML_NS);
	const attr = (name: string) => shape.getAttribute(name) ?? base?.getAttribute(name);
	const stroked = !off(attr('stroked')) && !off(stroke?.getAttribute('on'));
	const weight = Math.max(0, vmlLengthPx(attr('strokeweight') ?? '0.75pt'));
	const path = pathOf(shape) || (!preset && pathOf(base));
	const paths = path ? geometry(shape, base, path, stroked ? weight : 0) : undefined;
	if (!paths && !preset) return undefined;
	const textPath = vmlTextPath(shape, base, paths);
	if (textPath === null) return undefined;
	const color = read('color') ?? attr('fillcolor') ?? undefined;
	const solid = vmlSolidPaint(
		color,
		'#FFFFFF',
		!off(attr('filled')) && !off(read('on')),
		read('opacity'),
	);
	const gradient = solid.kind !== 'none' ? readVmlGradient(read, color) : undefined;
	return {
		preset: paths ? 'custom' : preset!,
		legacyVml: true,
		...vmlTransform(shape),
		...(paths && { vmlPaths: paths }),
		...(!paths && preset === 'roundRect' && cornerGuide(shape)),
		...(textPath && { textPath }),
		fill: gradient ? vmlGradientPaint(gradient) : solid,
		line: {
			widthEmu: paths && !weight ? 0.14 * EMU_PER_POINT : weight * EMU_PER_PIXEL,
			...(paths && { join: { kind: 'round' as const } }),
			fill: vmlSolidPaint(
				stroke?.getAttribute('color') ?? attr('strokecolor'),
				'#000000',
				stroked,
				stroke?.getAttribute('opacity'),
			),
		},
	};
}

export const isVmlHidden = (style: ReadonlyMap<string, string>): boolean =>
	style.get('visibility')?.toLowerCase() === 'hidden';

/** Legacy WordArt in a line of text. */
function parseVmlInlineWordArt(shape: XmlElement, pict: XmlElement): InlineImage | undefined {
	const style = parseCssDeclarations(shape.getAttribute('style') ?? '');
	const widthPx = vmlLengthPx(style.get('width'));
	const heightPx = vmlLengthPx(style.get('height'));
	if (!(widthPx > 0 && heightPx > 0) || isVmlHidden(style)) return undefined;
	const artwork = vmlShapeSpec(shape, vmlShapeTypes(pict));
	if (!artwork?.textPath) return undefined;
	return {
		relId: '',
		partName: '',
		contentType: 'application/octet-stream',
		widthPx,
		heightPx,
		shape: artwork,
	};
}

/** A VML shape's placement is independent of whether its geometry can be drawn. */
export function parseVmlAbsoluteShape(pict: XmlElement): InlineImage | undefined {
	const shape = elements(pict).find(isVmlShape);
	if (!shape || first(shape, 'imagedata', VML_NS)) return undefined;
	const floating = vmlFloat(shape);
	if (!floating) return parseVmlInlineWordArt(shape, pict);
	if (floating.widthPx <= 0 || floating.heightPx <= 0) return undefined;
	// Word draws nothing for a hidden shape, such as a watermark that a macro switches off.
	const hidden = isVmlHidden(parseCssDeclarations(shape.getAttribute('style') ?? ''));
	const artwork = hidden ? undefined : vmlShapeSpec(shape, vmlShapeTypes(pict));
	return {
		relId: '',
		partName: '',
		contentType: 'application/octet-stream',
		...floating,
		...(hidden && { hidden: true as const }),
		...(artwork ? { shape: artwork } : { unsupported: 'Legacy VML drawing' }),
	};
}
