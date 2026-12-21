// The 3-D of a worksheet shape (`a:scene3d`, `a:sp3d`): its face turned by the shared shape camera,
// the sides of its extrusion swept along the camera's depth direction, and its bevels lit by the
// host's filter (`ShapeBevelLighting`, PowerPoint's lighting in the grid).
//
// An approximation: a perspective camera is one affine map, the sides are one flat colour with no
// light rig or hidden surfaces, and contours and bottom bevels of the back face are not drawn.
import { resolveShapeCamera } from '../../drawingml/shape-camera';
import { composeAffine, type AffineMatrix } from '../../geometry/affine';
import { invertAffine } from '../../geometry/affine-point';
import { flattenSvgPath } from '../../geometry/svg-path-flatten';
import { hexToRgbUnit, toHex } from '../../color/index';
import { EMU_PER_PIXEL } from '../../units/constants';
import type { ShapeNode } from '../model-shapes';
import type { ShapeBevelLighting } from './shape-view';

/** Points of a side outline: beyond this the extrusion of a dense custom shape is not drawn. */
const MAX_EDGES = 4096;
/** Office's largest depth (1584 pt) in pixels at 100%. */
const MAX_DEPTH_PX = 2112;

const round = (value: number) => Math.round(value * 1000) / 1000;

/** The rotate-and-flip part of a shape's own transform (its translation does not matter here). */
function placement(node: ShapeNode): AffineMatrix {
	const angle = ((node.rotation ?? 0) * Math.PI) / 180;
	const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
	const flip: AffineMatrix = [node.flipH ? -1 : 1, 0, 0, node.flipV ? -1 : 1, 0, 0];
	return composeAffine([cos, sin, -sin, cos, 0, 0], flip);
}

/** The area an outline covers as it moves by `(dx, dy)`: one quadrilateral per edge. */
function sweptOutline(paths: readonly string[], dx: number, dy: number): string {
	const quads: string[] = [];
	for (const path of paths)
		for (const loop of flattenSvgPath(path))
			for (const [index, a] of loop.entries()) {
				const b = loop[(index + 1) % loop.length]!;
				// The same winding for each, so overlapping sides add up instead of cancelling.
				const turn = (b.x - a.x) * dy - (b.y - a.y) * dx;
				if (Math.abs(turn) < 1e-6) continue;
				const [p, q] = turn > 0 ? [a, b] : [b, a];
				if (quads.length >= MAX_EDGES) return '';
				quads.push(
					`M${round(p.x)} ${round(p.y)}L${round(q.x)} ${round(q.y)}L${round(q.x + dx)} ${round(q.y + dy)}L${round(p.x + dx)} ${round(p.y + dy)}Z`,
				);
			}
	return quads.join('');
}

/** The face colour in the shade of its side: a stand-in for the light rig. */
function shaded(color: string): string | undefined {
	if (!/^#[0-9a-f]{6}$/i.test(color)) return undefined;
	const { r, g, b } = hexToRgbUnit(color);
	return `#${[r, g, b].map((channel) => toHex(channel * 255 * 0.65)).join('')}`;
}

const hasBevel = (type: string | undefined) => type !== undefined && type !== 'none';

export interface ShapeSolid {
	/** Transform of the group around the whole shape. */
	camera?: string;
	/** Markup of the extrusion's sides, beneath the face in the shape's own space. */
	sides: string;
	defs: string;
	/** `url(#...)` of the bevel lighting around the face. */
	filter?: string;
}

/** The 3-D around a shape drawn into `box`, or `undefined` when it looks flat. */
export function shapeSolid(
	node: ShapeNode,
	box: { x: number; y: number; w: number; h: number },
	options: {
		id: string;
		scale: number;
		/** The filled outlines, in the box's own coordinates. */
		paths: readonly string[];
		/** Colour of the sides: the authored extrusion colour, else the face's fill. */
		side: string;
		bevel?: ShapeBevelLighting | undefined;
	},
): ShapeSolid | undefined {
	const { scene3d, shape3d } = node;
	const { id, scale, paths, side, bevel } = options;
	const result: ShapeSolid = { sides: '', defs: '' };
	const view = resolveShapeCamera(scene3d);
	if (view) {
		const [a, b, c, d] = view.face;
		const x = box.x + box.w / 2;
		const y = box.y + box.h / 2;
		const matrix = [a, b, c, d, x - a * x - c * y, y - b * x - d * y];
		if (matrix.some((value, index) => Math.abs(value - [1, 0, 0, 1, 0, 0][index]!) > 1e-4))
			result.camera = `matrix(${matrix.map(round).join(' ')})`;
		const depth = Math.min(MAX_DEPTH_PX, (shape3d?.extrusionHeight ?? 0) / EMU_PER_PIXEL) * scale;
		// The sides are drawn inside the shape's own transform, so the depth is taken back into it.
		const inverse = invertAffine(composeAffine([a, b, c, d, 0, 0], placement(node)));
		const fill = shape3d?.extrusionColor ? side : shaded(side);
		if (depth > 0 && inverse && fill && fill !== 'none') {
			const [sx, sy] = [view.depth[0] * depth, view.depth[1] * depth];
			const outline = sweptOutline(
				paths,
				inverse[0] * sx + inverse[2] * sy,
				inverse[1] * sx + inverse[3] * sy,
			);
			if (outline)
				result.sides = `<path data-extrusion="" d="${outline}" transform="translate(${round(box.x)} ${round(box.y)})" fill="${fill}"/>`;
		}
	}
	if (shape3d && (hasBevel(shape3d.bevelTopType) || hasBevel(shape3d.bevelBottomType))) {
		const length = (value: number | undefined) => value && value * scale;
		const lit = bevel?.(
			id,
			{
				...shape3d,
				bevelTopWidth: length(shape3d.bevelTopWidth),
				bevelTopHeight: length(shape3d.bevelTopHeight),
				bevelBottomWidth: length(shape3d.bevelBottomWidth),
				bevelBottomHeight: length(shape3d.bevelBottomHeight),
			} as NonNullable<ShapeNode['shape3d']>,
			scene3d,
		);
		if (lit) {
			result.defs = lit.filterMarkup;
			result.filter = lit.cssReference;
		} else result.sides += bevel ? '' : '<g data-bevel=""></g>';
	}
	return result.camera || result.sides || result.filter ? result : undefined;
}
