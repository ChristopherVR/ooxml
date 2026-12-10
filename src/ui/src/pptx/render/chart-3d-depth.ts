/**
 * chart-3d-depth.ts: pseudo-3D depth treatment for the flat chart engine.
 *
 * The shared chart engine projects `bar3D` / `line3D` / `area3D` with their 2D
 * geometry (folded onto `bar` / `line` / `area`); a `pie3D` has its own view
 * model (`chart-view-model-pie3d.ts`). This module
 * layers a lightweight oblique-projection depth pass on top of that flat output,
 * driven by the chart's `c:view3D` parameters (`rotX`, `rotY`, `depthPercent`),
 * so a 3D chart reads as 3D instead of collapsing to a flat plot.
 *
 * The pass is deliberately additive: it inserts shaded "extrusion" primitives
 * BEHIND the existing flat marks (top + side faces for bars, an offset ribbon
 * for line/area). It never mutates the
 * front-face geometry, so interactivity (`part` refs, value-drag) is unchanged.
 *
 * @module chart-3d-depth
 */
import type { PptxChartView3D } from 'ooxml-core/pptx';

import type { Chart3DSurfaces } from './chart-3d-surfaces';
import { build3DSurfacePanels } from './chart-3d-surfaces';
import type { BarFacePictureContext } from './chart-bar3d-face-picture';
import { resolveExtrusionFaceFill } from './chart-bar3d-face-picture';
import { computeSeriesDepth, sortSeriesBackToFront } from './chart-bar3d-series-depth';
import { shade } from './chart-palette';
import type {
	ChartSvgDef,
	ChartViewModel,
	SvgPolygon,
	SvgPolyline,
	SvgPrimitive,
	SvgRect,
} from './chart-view-model';

export type { BarFacePictureContext } from './chart-bar3d-face-picture';

/** Oblique depth offset vector (px) derived from the chart's view3D. */
export interface DepthVector {
	dx: number;
	dy: number;
	magnitude: number;
}

const DEFAULT_ROT_X = 15;
const DEFAULT_ROT_Y = 20;
const MIN_DEPTH_PX = 5;
const MAX_DEPTH_PX = 22;

/**
 * Resolve the oblique depth vector from `c:view3D`. `rotY` drives the horizontal
 * skew, `rotX` the vertical skew, `depthPercent` the magnitude. Absent values
 * fall back to PowerPoint-like defaults so an untagged 3D chart still gets depth.
 */
export function computeDepthVector(view3D: PptxChartView3D | undefined): DepthVector {
	const rotX = view3D?.rotX ?? DEFAULT_ROT_X;
	const rotY = view3D?.rotY ?? DEFAULT_ROT_Y;
	const depthScale = Math.min(Math.max((view3D?.depthPercent ?? 100) / 100, 0.4), 2);
	const magnitude = Math.min(Math.max(13 * depthScale, MIN_DEPTH_PX), MAX_DEPTH_PX);
	const rx = (rotX * Math.PI) / 180;
	const ry = (rotY * Math.PI) / 180;
	return {
		dx: Math.sin(ry) * magnitude,
		dy: -Math.sin(rx) * magnitude,
		magnitude,
	};
}

/**
 * Top ("end") + right-side extrusion faces for one bar rectangle.
 *
 * `picture` (bar3D only) resolves each face's OWN picture-fill targeting
 * independently of the front rect's (`chart-datapoint-picture-fills.ts`),
 * via {@link resolveExtrusionFaceFill}: `c:applyToSides`/`c:applyToEnd` paint
 * the corresponding face with the point's (or series') picture; an
 * untargeted face keeps the tinted/shaded solid fill it always had.
 */
function barExtrusion(
	rect: SvgRect,
	depth: DepthVector,
	picture?: BarFacePictureContext,
): { polygons: SvgPolygon[]; defs: ChartSvgDef[] } {
	const { x, y, w, h, fill } = rect;
	const { dx, dy } = depth;
	const defs: ChartSvgDef[] = [];
	const topPoints = `${x},${y} ${x + w},${y} ${x + w + dx},${y + dy} ${x + dx},${y + dy}`;
	const topFace: SvgPolygon = {
		kind: 'polygon',
		points: topPoints,
		fill: resolveExtrusionFaceFill(topPoints, 'end', fill, rect, picture, defs),
		stroke: 'none',
		strokeWidth: 0,
	};
	const sidePoints = `${x + w},${y} ${x + w},${y + h} ${x + w + dx},${y + h + dy} ${x + w + dx},${y + dy}`;
	const sideFace: SvgPolygon = {
		kind: 'polygon',
		points: sidePoints,
		fill: resolveExtrusionFaceFill(sidePoints, 'side', fill, rect, picture, defs),
		stroke: 'none',
		strokeWidth: 0,
	};
	return { polygons: [topFace, sideFace], defs };
}

/** Shaded offset copies of line/area marks (drawn behind for a depth ribbon). */
function ribbonExtrusion(prims: SvgPrimitive[], depth: DepthVector): SvgPrimitive[] {
	const out: SvgPrimitive[] = [];
	for (const prim of prims) {
		if (prim.kind === 'polyline') {
			const pl = prim as SvgPolyline;
			out.push({
				...pl,
				points: shiftPoints(pl.points, depth.dx, depth.dy),
				stroke: shade(pl.stroke, 0.3),
				fill: 'none',
				part: undefined,
			});
		} else if (prim.kind === 'polygon') {
			const pg = prim as SvgPolygon;
			out.push({
				...pg,
				points: shiftPoints(pg.points, depth.dx, depth.dy),
				fill: shade(pg.fill === 'none' ? '#888888' : pg.fill, 0.3),
				part: undefined,
			});
		}
	}
	return out;
}

function shiftPoints(points: string, dx: number, dy: number): string {
	return points
		.trim()
		.split(/\s+/u)
		.map((pair) => {
			const [px, py] = pair.split(',').map(Number);
			return `${px + dx},${py + dy}`;
		})
		.join(' ');
}

/**
 * Apply a pseudo-3D depth pass to a flat view-model for a 3D chart type. Returns
 * a new view-model whose `primitives` are prefixed with shaded extrusion faces;
 * non-3D types (or unsupported kinds) return the input unchanged.
 */
export function applyChart3DDepth(
	vm: ChartViewModel,
	chartType: string,
	view3D: PptxChartView3D | undefined,
	surfaces?: Chart3DSurfaces,
	grouping?: 'clustered' | 'stacked' | 'percentStacked',
	picture?: BarFacePictureContext,
): ChartViewModel {
	const depth = computeDepthVector(view3D);
	let extrusion: SvgPrimitive[] = [];
	const extrusionDefs: ChartSvgDef[] = [];

	if (chartType === 'bar3D') {
		const bars = vm.primitives.filter(
			(p): p is SvgRect => p.kind === 'rect' && p.part?.role === 'dataPoint',
		);
		const extrudeBar = (rect: SvgRect, barDepth: DepthVector): SvgPolygon[] => {
			const { polygons, defs } = barExtrusion(rect, barDepth, picture);
			extrusionDefs.push(...defs);
			return polygons;
		};
		// A stacked (or percent-stacked) 3D column keeps every series' segment
		// coplanar (they visually belong to one bar), so it uses the chart's one
		// shared depth vector, same as before. A clustered 3D column lays series
		// out along PowerPoint's depth ("series") axis, so each series recedes by
		// its own offset - the single biggest gap between this oblique illusion
		// and an actual 3D projection: previously every series shared the exact
		// same depth plane. Series are then painted back-to-front so a nearer
		// series' extrusion correctly occludes one staggered behind it.
		if (grouping === 'stacked' || grouping === 'percentStacked') {
			extrusion = bars.flatMap((r) => extrudeBar(r, depth));
		} else {
			const seriesIndexes = [...new Set(bars.map((r) => r.part?.seriesIndex ?? 0))];
			const seriesCount = seriesIndexes.length;
			extrusion = sortSeriesBackToFront(seriesIndexes, seriesCount).flatMap((seriesIndex) => {
				const seriesDepth = computeSeriesDepth(depth, seriesIndex, seriesCount);
				return bars
					.filter((r) => (r.part?.seriesIndex ?? 0) === seriesIndex)
					.flatMap((r) => extrudeBar(r, seriesDepth));
			});
		}
	} else if (chartType === 'line3D' || chartType === 'area3D') {
		extrusion = ribbonExtrusion(vm.primitives, depth);
	} else {
		return vm;
	}

	// c:floor / c:sideWall / c:backWall only apply to a cartesian 3D plot
	// (bar3D/line3D/area3D), matching PowerPoint's own behaviour.
	const panels = surfaces ? build3DSurfacePanels(vm.primitives, surfaces, depth) : [];

	if (extrusion.length === 0 && panels.length === 0) {
		return vm;
	}
	return {
		...vm,
		primitives: [...panels, ...extrusion, ...vm.primitives],
		...(extrusionDefs.length > 0 ? { defs: [...(vm.defs ?? []), ...extrusionDefs] } : {}),
	};
}
