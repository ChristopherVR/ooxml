import type { DrawingFill } from '../drawingml/types';
import { parseCssColorHex, parseCssDeclarations } from '../text/html-tokens';
import { elements, first, NS } from '../xml/index';
import type { InlineImage } from './inline-model';
import type { ShapeSpec } from './shape-model';
import { vmlPathPolylines } from './vml-ink';
import { isVmlShape, vmlFloat, vmlLengthPx, VML_NS } from './vml-placement';
import type { XmlElement } from './xml';

const OFFICE_NS = 'urn:schemas-microsoft-com:office:office';
const PIXEL_EMU = 9525;
const PRESETS = new Map([
	['rect', 'rect'],
	['roundrect', 'roundRect'],
	['oval', 'ellipse'],
	['1', 'rect'],
	['2', 'roundRect'],
	['3', 'ellipse'],
	['202', 'rect'],
]);
const off = (input: string | null | undefined): boolean => /^(?:f|false|0)$/i.test(input ?? '');

function paint(color: string | null | undefined, fallback: string, enabled: boolean): DrawingFill {
	if (!enabled || color?.toLowerCase() === 'none') return { kind: 'none' };
	return {
		kind: 'solid',
		color: { kind: 'srgb', value: parseCssColorHex(color ?? '') ?? fallback, transforms: [] },
	};
}

/**
 * The turn and flips a VML shape's style gives its box: `rotation` in degrees, or in 1/65536 of a
 * degree with an `fd` suffix (`rotation:-2050306fd`), clockwise about the box's centre, and `flip`
 * naming `x` and/or `y`.
 */
function vmlTransform(shape: XmlElement): Pick<ShapeSpec, 'rotation' | 'flipH' | 'flipV'> {
	const style = parseCssDeclarations(shape.getAttribute('style') ?? '');
	const result: Pick<ShapeSpec, 'rotation' | 'flipH' | 'flipV'> = {};
	const turn = /^(-?\d+(?:\.\d+)?)(fd)?$/i.exec(style.get('rotation')?.trim() ?? '');
	if (turn) {
		const degrees = (((Number(turn[1]) / (turn[2] ? 65536 : 1)) % 360) + 360) % 360;
		if (degrees) result.rotation = degrees;
	}
	const flip = (style.get('flip') ?? '').toLowerCase().split(/\s+/);
	if (flip.includes('x')) result.flipH = true;
	if (flip.includes('y')) result.flipV = true;
	return result;
}

/** The shared shape paint for a supported VML drawing. */
export function vmlShapeSpec(shape: XmlElement, customGeometryXml?: string): ShapeSpec | undefined {
	const type =
		shape.getAttributeNS(OFFICE_NS, 'spt') ||
		/_t(\d+)$/.exec(shape.getAttribute('type') ?? '')?.[1];
	const preset = customGeometryXml
		? 'custom'
		: (PRESETS.get(shape.localName) ?? PRESETS.get(type ?? ''));
	if (!preset) return undefined;
	const fill = first(shape, 'fill', VML_NS);
	const stroke = first(shape, 'stroke', VML_NS);
	return {
		preset,
		legacyVml: true,
		...vmlTransform(shape),
		...(customGeometryXml ? { customGeometryXml } : {}),
		fill: paint(
			fill?.getAttribute('color') ?? shape.getAttribute('fillcolor'),
			'FFFFFF',
			!off(shape.getAttribute('filled')) && !off(fill?.getAttribute('on')),
		),
		line: {
			widthEmu: Math.max(
				0,
				vmlLengthPx(shape.getAttribute('strokeweight') ?? '0.75pt') * PIXEL_EMU,
			),
			fill: paint(
				stroke?.getAttribute('color') ?? shape.getAttribute('strokecolor'),
				'000000',
				!off(shape.getAttribute('stroked')) && !off(stroke?.getAttribute('on')),
			),
		},
	};
}

/** Literal VML paths share the ink reader's move, line, curve and close commands. */
function vmlGeometry(shape: XmlElement, path: string): string | undefined {
	// Guides, arcs and per-path paint flags require their own renderer.
	if (!/^[mlctrvxe0-9.,+\s-]+$/i.test(path)) return undefined;
	const [width = 0, height = 0] = (shape.getAttribute('coordsize') ?? '1000,1000')
		.split(/[\s,]+/)
		.map(Number);
	const [left = 0, top = 0] = (shape.getAttribute('coordorigin') ?? '0,0')
		.split(/[\s,]+/)
		.map(Number);
	if (width <= 0 || height <= 0 || ![width, height, left, top].every(Number.isFinite))
		return undefined;
	const lines = vmlPathPolylines(path);
	if (
		!lines.length ||
		lines.some((line) =>
			line.some(({ x, y }) => !Number.isFinite(x - left) || !Number.isFinite(y - top)),
		)
	)
		return undefined;
	const point = (x: number, y: number) => `<a:pt x="${x - left}" y="${y - top}"/>`;
	const commands = lines
		.map(([start, ...points]) => {
			if (!start) return '';
			const last = points.at(-1);
			const closed = last?.x === start.x && last.y === start.y;
			return [
				`<a:moveTo>${point(start.x, start.y)}</a:moveTo>`,
				...(closed ? points.slice(0, -1) : points).map(
					({ x, y }) => `<a:lnTo>${point(x, y)}</a:lnTo>`,
				),
				...(closed ? ['<a:close/>'] : []),
			].join('');
		})
		.join('');
	return `<a:custGeom xmlns:a="${NS.a}"><a:pathLst><a:path w="${width}" h="${height}">${commands}</a:path></a:pathLst></a:custGeom>`;
}

/** A VML shape's placement is independent of whether its geometry can be drawn. */
export function parseVmlAbsoluteShape(pict: XmlElement): InlineImage | undefined {
	const shape = elements(pict).find(isVmlShape);
	if (!shape || first(shape, 'imagedata', VML_NS)) return undefined;
	const floating = vmlFloat(shape);
	if (!floating || floating.widthPx <= 0 || floating.heightPx <= 0) return undefined;
	const path = first(shape, 'path', VML_NS)?.getAttribute('v') ?? shape.getAttribute('path');
	const customGeometryXml = path ? vmlGeometry(shape, path) : undefined;
	const artwork = path && !customGeometryXml ? undefined : vmlShapeSpec(shape, customGeometryXml);
	return {
		relId: '',
		partName: '',
		contentType: 'application/octet-stream',
		...floating,
		...(artwork ? { shape: artwork } : { unsupported: 'Legacy VML drawing' }),
	};
}
