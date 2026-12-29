/**
 * What a beveled, lit, deep or turned shape is drawn with, DOM-free: the paint of its flat face in
 * the light, its bevel as a picture, and the walls, the back and the contour as paths. Measured on
 * the raster export of Visio 16; its SVG export leaves all of this out.
 */
import type { VisioGeometry, VisioMatrix, VisioShape, VisioStyle } from '../model';
import { polygonData, type Point2 } from '../solid-3d';
import { placedProjection, type SolidRender } from '../scene-3d';
import type { WallBudget } from '../extrusion-walls';
import { hasBevelSize, isLitSolid, WIRE_FRAME } from '../bevel-3d';
import { isClear, newLit, shapeLight, type Light, type Lit } from './light-rigs';
import { reliefBands, type Band, type ReliefBudget } from './relief-field';
import { reliefPicture, type ReliefPicture } from './relief-image';
import { bodyOf, shrunk, withoutLineEnds, type Body } from './solid-body';
import { sideEdges, type SideEdges } from './solid-edges';
import { evenShade, litColor, litGeometry, litStyle } from './solid-paint';
import { basePaths, perspectivePaths, type SolidPath } from './solid-paths';
import { pictureBody, pictureShadow, type PictureBudget } from './solid-picture';

/** One solid of a shape: from the bottom up its fill and line, its bevel, and its edges. */
export interface SolidLayer {
	base: SolidPath[];
	picture?: ReliefPicture | undefined;
	frame: SolidPath[];
}
export interface SolidParts {
	/** The paint of the paths of the shape, and its geometry with that of its custom patterns. */
	style: VisioStyle;
	geometry: readonly VisioGeometry[];
	/** The light on a picture, applied after the picture's own colour adjustments. */
	pictureLight?: Lit;
	/** The picture and its bevel are one surface, already projected. */
	paintedPicture?: ReliefPicture | 'wire';
	/** Only the light on the edges, over the original picture at full resolution. */
	pictureOverlay?: SolidLayer;
	/** An opaque picture can cast its exact outline instead of an affine copy in perspective. */
	pictureShadow?: string | undefined;
	/** A picture on the back of a deep shape. Without a fill both walls show over it. */
	backPicture?: { solid: SolidRender; underWalls: boolean };
	/** The paths of the shape are not seen: a layer or the back shows it. */
	hidden: boolean;
	/** The size the paths of the shape have on its solid. */
	matrix?: VisioMatrix | undefined;
	/** The solid of the shape; that of a line, and then those of its ends. */
	layers: SolidLayer[];
	contour: SolidPath[];
	/** Far to near. They lie over the shape when it is seen from behind. */
	walls: SolidPath[];
	away: boolean;
}
/** What the solids of a page may still cost. */
export interface SolidBudget extends ReliefBudget {
	pictures: PictureBudget;
	flatPicture?: boolean;
	walls: WallBudget;
	paths: number;
	/** Bevels, which take some time each however small they are. */
	solids: number;
	/** What had to be left out. */
	short?: boolean;
	shortPaths?: boolean;
}
/** A bevel too small to see, for a flat hatch that only a picture can turn. */
const NARROW = { type: 5, width: 0.001, height: 0.001 };
/** The width of a thin outline in inches: a pixel. */
const HAIRLINE = 1 / 96;

/**
 * The parts of a shape with a bevel, a light or a depth, or whose line gets thinner with a perspective;
 * undefined for one that is drawn from its paths alone.
 */
export function solidParts(
	shape: VisioShape,
	solid: SolidRender | undefined,
	unit: number,
	budget: SolidBudget,
): SolidParts | undefined {
	const { style, geometry } = shape;
	const { bevel, contour } = style;
	const lit = isLitSolid(style);
	const parts: SolidParts = {
		style,
		geometry,
		hidden: false,
		layers: [],
		contour: [],
		walls: [],
		away: !!solid && solid.projection.eye.z < 0,
	};
	if (!bevel || (!lit && !contour))
		return solid?.projection.perspective ? flatParts(shape, solid, parts) : undefined;
	const { projection, lamps } = solid ?? {};
	const light = shapeLight(bevel, lamps);
	const eye = projection?.eye ?? { x: shape.width / 2, y: shape.height / 2, z: 1e9 };
	const view: View = { shape, solid, unit, budget, light, eye };
	const face = lightOn(view, shape.width / 2, shape.height / 2, 0, [0, 0, parts.away ? -1 : 1]);
	if (lit) {
		if (shape.image) parts.pictureLight = face;
		parts.style = litStyle(style, face);
		parts.style.fillOpacity *= face.cover;
		parts.geometry = geometry.map((section) => litGeometry(section, face));
	}
	if (shape.image && bevel.material === WIRE_FRAME) {
		const picture = pictureBody(shape, budget);
		if (picture && drawBody(view, picture, parts, false)) {
			parts.hidden = true;
			parts.paintedPicture = 'wire';
		} else delete parts.pictureLight;
		return parts;
	}
	if (!geometry.length && !shape.image) return parts;
	const solids = hasBevelSize(bevel) || projection ? withoutLineEnds(shape) : [shape];
	const drawn = solids.map((own, index) => {
		const body = bodyOf(own, budget.walls, !!projection);
		// A line that is a solid of its own ends flat, and so does its glow.
		if (body?.stroke && hasBevelSize(bevel)) parts.style.lineCap = 'butt';
		if (body) return drawBody({ ...view, shape: own }, body, parts, index > 0);
		// A line has a solid unless it has too many pieces.
		if (
			style.fill === 'none' &&
			style.linePattern &&
			own.geometry.some((g) => g.stroke && !g.pattern?.line)
		)
			budget.short = true;
		return false;
	});
	parts.hidden = drawn.every(Boolean);
	// Without room for all of them the line is drawn flat, with its ends.
	if (!parts.hidden && solids.length > 1) parts.layers = [];
	// Visio bevels a picture over its frame. Its clear pixels show the line and fill underneath.
	const sized = hasBevelSize(bevel);
	const walls = projection && style.extrusion && !parts.layers.length;
	if (shape.image && (sized || walls)) {
		const picture = (budget.solids > 0 || walls) && pictureBody(shape, budget);
		if (picture && (picture.fillAt || walls)) {
			drawBody(view, picture, parts, false);
			if (projection?.perspective) parts.pictureShadow = pictureShadow(shape, projection, picture);
		}
		if (sized && !parts.paintedPicture && !parts.pictureOverlay) budget.flatPicture = true;
		else if (parts.paintedPicture && style.fill === 'none' && !style.linePattern)
			parts.hidden = true;
	}
	return parts;
}

/** The parts of a flat shape seen with a perspective, whose line cannot be drawn as one. */
function flatParts(shape: VisioShape, solid: SolidRender, parts: SolidParts) {
	const base = perspectivePaths(shape, solid);
	return base && { ...parts, hidden: true, layers: [{ base, frame: [] }] };
}

interface View {
	shape: VisioShape;
	solid: SolidRender | undefined;
	unit: number;
	budget: SolidBudget;
	light: Light;
	eye: { x: number; y: number; z: number };
}
/** The light on a flat part at (x, y, z) that faces `normal`, seen from where the viewer is. */
function lightOn(
	{ light, eye }: View,
	x: number,
	y: number,
	z: number,
	[nx, ny, nz]: readonly [number, number, number],
): Lit {
	const result = newLit();
	const [vx, vy, vz] = [eye.x - x, eye.y - y, eye.z - z];
	const far = Math.hypot(vx, vy, vz) || 1;
	light(nx, ny, nz, vx / far, vy / far, vz / far, result);
	return result;
}
function room(budget: SolidBudget, count: number): boolean {
	if (budget.paths < count) {
		budget.shortPaths = true;
		return false;
	}
	budget.paths -= count;
	return true;
}

/** Counts a bevel about to be worked out. */
function beveled(budget: SolidBudget): boolean {
	if (--budget.solids >= 0) return true;
	budget.short = true;
	return false;
}

/** Adds one solid to the parts, and tells whether they show all of it. */
function drawBody(view: View, body: Body, parts: SolidParts, isEnd: boolean): boolean {
	const { shape, solid, unit, budget, eye } = view;
	const { bevel, extrusion, contour } = shape.style;
	const { projection, lamps } = solid ?? {};
	const sized = hasBevelSize(bevel);
	const lit = isLitSolid(shape.style);
	let low = sized ? -bevel.height / unit : 0;
	const overFrame = body.picture && parts.layers.length > 0;
	const floor = projection && eye.z > 0 ? (solid?.floor ?? -Infinity) : -Infinity;
	// A picture shares the walls of its frame. Walls stop at an enclosing face.
	const end = overFrame
		? low
		: Math.max(low - (extrusion?.depth ?? 0) / unit, Math.min(low, floor));
	const depth = low - end;
	const sunk = floor > low;
	const { line } = body;
	const width = line?.width ?? 0;
	const { edges, reach } = body.area;
	const bands = reliefBands(edges, width / 2, Math.min(reach, bevel!.width / unit));
	const at = (p: Point2, z: number): Point2 => projection?.point(p.x, p.y, z) ?? p;
	const tube = !overFrame && contour && (sized || depth > 0) ? contour.size / unit : 0;
	/** Whether only the inner side of a wall can be seen. */
	const isInner = ({ edge, start }: Band): boolean => {
		const p = start(0);
		// `edge` faces inwards.
		return edge.x * (eye.x - p.x) + edge.y * (eye.y - p.y) >= -1e-3 * Math.hypot(eye.x, eye.z);
	};
	const isSeen = (band: Band): boolean => !!projection && !isInner(band);
	const layer: SolidLayer = { base: [], frame: [] };
	parts.layers.push(layer);

	if (bevel!.material === WIRE_FRAME && lit) {
		if (!room(budget, bands.length * (projection ? 4 : 1))) return false;
		// All its edges show, those behind it as well.
		const sides = sideEdges(bands, 0, end, projection, isSeen);
		const outer = sides.flatMap(({ front, back, start }) =>
			projection ? [front, back, start ?? ''] : [front],
		);
		const thin = projection ? sides.flatMap(({ smooth }) => smooth).join(' ') : '';
		const frame = { fill: '#000000', opacity: 1, stroke: HAIRLINE / unit, hollow: true } as const;
		if (thin) layer.frame.push({ ...frame, d: thin });
		layer.frame.push({
			...frame,
			d: outer.join(' '),
			...(tube && { fill: contour!.color, stroke: Math.max(tube, frame.stroke) }),
		});
		return true;
	}

	/** The inner side of a wall shows only through what is in front of it. */
	const isDrawn = (band: Band): boolean =>
		!!body.picture || body.opacity < 1 || isClear(bevel!.material) || !isInner(band);
	const sides = depth > 0 && projection ? bands.filter(isDrawn).length : 0;
	// Reserve the sides, tubes and back first. Without them the bevel must show its own back.
	const deep = !!projection && depth > 0 && room(budget, sides * (tube ? 2 : 1) + 1);
	/** Whether the parts show the solid without the paths of the shape. */
	let hidden = false;
	const hatched = lit && !sized && !!projection && !!shape.style.fillPattern && !body.stroke;
	if (sized || hatched) {
		const { stroke: _, ...own } = body;
		// The bevel of a line with gaps is not drawn.
		if (!line?.dashed && (!body.picture || body.fillAt) && beveled(budget))
			layer.picture = reliefPicture(
				{
					...own,
					bevel: sized ? bevel : { ...bevel!, ...NARROW },
					unit,
					faceLit: !!body.picture || !shape.style.fillPattern || !!projection,
					contour: tube ? { color: contour!.color, width: tube } : undefined,
					projection,
					lamps,
					deep: deep || !!parts.backPicture,
					...(own.plain && Number.isFinite(floor) && { floor }),
				},
				budget,
				solid?.split,
			);
		hidden = !!layer.picture?.whole;
		if (body.picture && layer.picture) {
			if (layer.picture.whole) parts.paintedPicture = layer.picture;
			else {
				parts.layers.pop();
				parts.pictureOverlay = layer;
			}
		}
		// Without its bevel the flat face is where that would have ended, and the walls reach up to it.
		if (!layer.picture) low = 0;
	}
	if (line?.outer && !projection && !hidden) {
		const { cx, cy, kx, ky } = shrunk(
			bands.flatMap((band) => [band.start(0), band.stop(0)]),
			width,
		);
		parts.matrix = [kx, 0, 0, ky, cx - cx * kx, cy - cy * ky];
	}
	const patterned = shape.geometry.some(({ pattern }) => pattern?.fill?.length);
	const alone = isEnd || (body.stroke ? sized || !!projection : !!line && !line.outer);
	if (lit && alone && !hidden && !patterned && (layer.picture || !sized)) {
		layer.base = basePaths(body, bands, parts.style, at);
		// A line end has the paint of the line.
		if (isEnd) for (const path of layer.base) path.fill = 'line';
		hidden = layer.base.length > 0;
	}

	const rims =
		tube && !sunk && (deep || !(depth > 0 && projection))
			? sideEdges(bands, low, end, projection, isSeen)
			: [];
	/** Tubes along edges: over what they run along, for each is half in front of it. */
	const add = (list: SolidPath[], along: readonly (string | undefined)[], scale = 1) => {
		const d = along.filter(Boolean).join(' ');
		if (d) list.push({ d, fill: contour!.color, opacity: 1, stroke: tube * scale, hollow: true });
	};
	if (deep && extrusion) {
		const sideView = { ...view, light: shapeLight(bevel!, lamps, true) };
		const walls = bands.flatMap((band, i) => {
			if (!isDrawn(band)) return [];
			const [p, q] = [band.start(0), band.stop(0)];
			const inner = isInner(band);
			const [x, y, z] = [(p.x + q.x) / 2, (p.y + q.y) / 2, (low + end) / 2];
			const own = lightOn(sideView, x, y, z, [-band.edge.x, -band.edge.y, 0]);
			const corners = [
				[p, low],
				[q, low],
				[q, end],
				[p, end],
			] as const;
			const places = corners.map(([c, level]) => at(c, level));
			const wall: SolidPath = {
				d: polygonData(places, true),
				fill: litColor(extrusion.color, own),
				// Visio lights the corners of a wall, and the color between them changes evenly.
				shade: projection.perspective
					? evenShade(
							places,
							corners.map(([c, level]) => {
								const facing = [-band.edge.x, -band.edge.y, 0] as const;
								return litColor(extrusion.color, lightOn(sideView, c.x, c.y, level, facing));
							}),
						)
					: undefined,
				opacity: own.cover,
				// A thin line in the color of the face closes the seams between faces.
				...(own.cover === 1 && { stroke: 0.5 / (unit * 96) }),
			};
			return [{ far: projection.depth(x, y, z), wall, rim: inner ? undefined : rims[i] }];
		});
		walls.sort((a, b) => a.far - b.far);
		for (const { wall, rim } of walls) {
			parts.walls.push(wall);
			if (rim)
				add(parts.walls, [rim.front, rim.start, rim.stop, rim.back, ...rim.beside], rim.scale);
		}
		if (parts.away && solid) {
			const { width: w, height: h } = shape;
			const back = lightOn(view, w / 2, h / 2, end, [0, 0, -1]);
			if (shape.image && !isEnd) {
				parts.pictureLight = back;
				parts.backPicture = {
					solid: {
						...solid,
						projection: placedProjection(solid.projection, [1, 0, 0, 1, 0, 0], end),
					},
					underWalls: !!body.picture,
				};
			}
			if (!body.picture)
				for (const path of basePaths(body, bands, shape.style, at, end)) {
					const color = path.fill === 'fill' ? body.fill : shape.style.lineColor;
					const opacity = path.opacity * back.cover;
					parts.walls.push({ ...path, fill: litColor(color, back), opacity });
				}
			hidden = true;
		}
	}
	for (const [scale, sides] of byScale(rims)) {
		const [fronts, backs] = [sides.map(({ front }) => front), sides.map(({ back }) => back)];
		const across = sides.flatMap(({ start, stop }) => [start, stop]);
		add(parts.contour, deep ? [...fronts, ...backs, ...across] : fronts, scale);
		// The picture of a bevel shows what of its rim is in front of it.
		if (parts.away) add(parts.walls, deep ? backs : fronts, scale);
		else if (!sized) add(layer.frame, fronts, scale);
	}
	// The edge of that picture and of the tube around it are one line.
	const seam = Math.min(tube, (2 * HAIRLINE) / unit);
	if (layer.picture && !parts.away && rims.length)
		layer.frame.push({
			d: rims.map(({ front }) => front).join(' '),
			fill: contour!.color,
			opacity: 1,
			stroke: seam,
			hollow: true,
		});
	return hidden;
}

function byScale(rims: readonly SideEdges[]): Map<number, SideEdges[]> {
	const result = new Map<number, SideEdges[]>();
	for (const rim of rims) {
		const same = result.get(rim.scale);
		if (same) same.push(rim);
		else result.set(rim.scale, [rim]);
	}
	return result;
}
