// A 3-D pie: the disc seen at elevation `rotX` is an ellipse (minor / major = sin rotX), thickened
// by a side wall whose height follows the radius and the tilt. Slices start at twelve
// o'clock (plus `firstSliceAngle`) and run clockwise like the flat pie. Exploded slices shift
// outward along their bisector, expose their radial cut walls and are depth-sorted back-to-front.
import { applyLabelManualLayout, hasManualLayoutFields } from '../manual-layout';
import { chartPointsToPixels } from './chart-appearance';
import { resolveChart3DProjection, type Chart3DViewInput } from './chart-3d-projection';
import { shadeChart3DFace } from './chart-3d-shading';
import { strokeAttributes } from './chart-svg-analysis';
import { chartAreaRect } from './chart-svg-appearance';
import { chartPlotRect } from './chart-svg-plot-layout';
import type { ChartSvgOptions } from './chart-svg-text-metrics';
import { draw, measure } from './chart-svg-labels';
import { n, type Rect } from './chart-svg-util';
import type { ChartSeriesView, ChartViewModel } from './chart-view';
import { pieSliceExplosions } from './pie-slice-explosion';

const STEP = Math.PI / 45;
const OUTSIDE_LABEL_GAP = chartPointsToPixels(1.75);
const WORD_LEADER_TEXT_GAP = chartPointsToPixels(1.6);
const WORD_LEADER_TAIL = chartPointsToPixels(4.5);

export interface Chart3DPieGeometry {
	cx: number;
	cy: number;
	/** Horizontal and vertical radius of the top face. */
	rx: number;
	ry: number;
	/** Height of the extrusion in pixels. */
	thickness: number;
}

// Measured from Word 16 PDFs of one 2-slice pie at rotX 5 to 60, explosion 0 to 50% and
// depthPercent 50 to 200 (issue #884): the side wall is 0.242 of the drawn radius times
// cos rotX whatever the depth, the exploded pie's box fills 97.5% of the plot, and the automatic
// plot sits 11 pt inside the chart (the painter's area is already 6 pt in) and shrinks to
// 86.5% x 85% around the centre when the series shows data labels.
const WALL = 0.242;
const FILL = 0.975;
const AUTO_INSET = chartPointsToPixels(5);
const LABEL_FIT_W = 0.865;
const LABEL_FIT_H = 0.85;

/**
 * The drawn pie ellipse and wall that fit `area` for a tilt and the largest slice explosion
 * (a fraction of the radius). The unexploded body is centred in `area`.
 */
export function chart3DPieGeometry(
	area: Rect,
	view: Chart3DViewInput,
	explosion = 0,
): Chart3DPieGeometry {
	const tilt =
		(Math.min(90, Math.abs(resolveChart3DProjection('pie3D', view).rotXDeg)) * Math.PI) / 180;
	const sin = Math.min(1, Math.max(0.08, Math.sin(tilt)));
	const wall = WALL * Math.cos(tilt);
	const grow = 1 + Math.max(0, explosion);
	const rx = Math.max(1, FILL * Math.min(area.w / 2 / grow, area.h / (grow * 2 * sin + wall)));
	const thickness = rx * wall;
	return {
		cx: area.x + area.w / 2,
		cy: area.y + (area.h - thickness) / 2,
		rx,
		ry: rx * sin,
		thickness,
	};
}

/** Word's automatic plot: inset from the chart, then shrunk around its centre for labels. */
function automaticPieArea(area: Rect, hasLabels: boolean): Rect {
	const w = Math.max(1, area.w - AUTO_INSET * 2) * (hasLabels ? LABEL_FIT_W : 1);
	const h = Math.max(1, area.h - AUTO_INSET * 2) * (hasLabels ? LABEL_FIT_H : 1);
	return { x: area.x + (area.w - w) / 2, y: area.y + (area.h - h) / 2, w, h };
}

const pt = (cx: number, cy: number, rx: number, ry: number, a: number, dy: number): string =>
	`${n(cx + rx * Math.cos(a))},${n(cy + ry * Math.sin(a) + dy)}`;

/** The front-facing parts of the rim between `a0` and `a1` (angles in radians, screen y down). */
function frontRanges(a0: number, a1: number): [number, number][] {
	const out: [number, number][] = [];
	for (let k = Math.floor(a0 / (2 * Math.PI)) - 1; k <= Math.ceil(a1 / (2 * Math.PI)); k++) {
		const lo = Math.max(a0, k * 2 * Math.PI);
		const hi = Math.min(a1, k * 2 * Math.PI + Math.PI);
		if (hi - lo > 1e-6) out.push([lo, hi]);
	}
	return out;
}

interface PieSlice3D {
	index: number;
	a0: number;
	a1: number;
	mid: number;
	sweep: number;
	scx: number;
	scy: number;
	color: string;
	wallColor: string;
	cutColor: string;
	filter: string;
	walls: string[];
	top: string;
}

function cutWallPolygon(
	cx: number,
	cy: number,
	rx: number,
	ry: number,
	thickness: number,
	angle: number,
	color: string,
	index: number,
	filter: string,
): string {
	const ex = cx + rx * Math.cos(angle);
	const ey = cy + ry * Math.sin(angle);
	const pts = [
		`${n(cx)},${n(cy)}`,
		`${n(ex)},${n(ey)}`,
		`${n(ex)},${n(ey + thickness)}`,
		`${n(cx)},${n(cy + thickness)}`,
	].join(' ');
	return `<polygon points="${pts}" fill="${color}" stroke="${color}" stroke-width="0.5" data-chart-series="0" data-chart-point="${index}"${filter}/>`;
}

function drawPie3DLabels(
	model: ChartViewModel,
	series: ChartSeriesView,
	slices: readonly PieSlice3D[],
	{ rx, ry, thickness }: Chart3DPieGeometry,
	out: string[],
	options: ChartSvgOptions,
): void {
	if (!series.labels) return;
	for (const slice of slices) {
		const label = series.labels[slice.index];
		if (!label) continue;
		const m = measure(model, label, undefined, options);
		const ux = Math.cos(slice.mid);
		const uy = Math.sin(slice.mid);
		const position = label.position ?? 'bestFit';
		// A dragged best-fit label (one with a manual layout) is placed outside with a leader.
		const moved = hasManualLayoutFields(label.layout);
		const outside =
			position === 'outEnd' || (position === 'bestFit' && (moved || slice.sweep < 0.35));
		let lx: number;
		let ly: number;
		if (position === 'ctr') {
			lx = slice.scx + rx * 0.55 * ux;
			ly = slice.scy + ry * 0.55 * uy;
		} else if (position === 'inEnd') {
			lx = slice.scx + rx * 0.78 * ux;
			ly = slice.scy + ry * 0.78 * uy;
		} else if (outside) {
			// Word anchors an outside label on the rim, at the foot of the side wall for the front
			// slices, and sets it off along the radius as it runs on the tilted disc (issue #884).
			const rimX = slice.scx + rx * ux;
			const rimY = slice.scy + ry * uy + (uy > 0 ? thickness : 0);
			const dx = ux;
			const dy = uy * (ry / rx);
			const length = Math.hypot(dx, dy) || 1;
			const reach = (Math.abs(dx) * m.w + Math.abs(dy) * m.h) / 2 / length + OUTSIDE_LABEL_GAP;
			lx = rimX + (dx / length) * reach;
			ly = rimY + (dy / length) * reach;
			if (label.showLeaderLines !== false && (moved || !options.wordPieLayout)) {
				const auto = { x: lx, y: ly };
				const placed = model.frameSize
					? applyLabelManualLayout(label.layout, model.frameSize, auto)
					: auto;
				const stroke = strokeAttributes(label.leaderLine ?? { color: '#94a3b8', width: 0.75 });
				const side = placed.x >= rimX ? 1 : -1;
				const edgeX = placed.x - side * (m.w / 2 + WORD_LEADER_TEXT_GAP);
				const run = side * (edgeX - rimX);
				if (options.wordPieLayout && run > 0) {
					// A sideways Word label has a short horizontal tail at the baseline of the line
					// nearest its anchor. Stop outside the measured text instead of crossing to its centre.
					const lineStep = m.h / m.lines.length;
					const firstBaseline = placed.y - m.h / 2 + m.baseline;
					const line = Math.min(
						m.lines.length - 1,
						Math.max(0, Math.round((rimY - firstBaseline) / lineStep)),
					);
					const baselineY = firstBaseline + line * lineStep;
					const elbowX = edgeX - side * Math.min(WORD_LEADER_TAIL, run / 2);
					out.push(
						`<path d="M${n(rimX)},${n(rimY)} L${n(elbowX)},${n(baselineY)} L${n(edgeX)},${n(baselineY)}" fill="none" ${stroke} data-chart-part="leaderLine"/>`,
					);
				} else {
					out.push(
						`<line x1="${n(rimX)}" y1="${n(rimY)}" x2="${n(placed.x)}" y2="${n(placed.y)}" ${stroke} data-chart-part="leaderLine"/>`,
					);
				}
			}
		} else {
			lx = slice.scx + rx * 0.62 * ux;
			ly = slice.scy + ry * 0.62 * uy;
		}
		draw(m, label, lx, ly, 'middle', out);
	}
}

export function chart3DPieSvg(
	model: ChartViewModel,
	area: Rect,
	view: Chart3DViewInput,
	options: ChartSvgOptions,
): string {
	const plot = chartPlotRect(model, area, area, model.frameSize);
	const background = chartAreaRect(model, 'plotArea', plot);
	const series = model.series[0];
	if (!series) return background;
	const total = series.values.reduce<number>((sum, v) => sum + (v !== null && v > 0 ? v : 0), 0);
	if (total <= 0) return background;
	const manual = hasManualLayoutFields(model.plotLayout) && model.frameSize !== undefined;
	const hasLabels =
		series.labels?.some((label, i) => !!label && (series.values[i] ?? 0) > 0) ?? false;
	const fitArea = manual ? plot : automaticPieArea(plot, hasLabels);
	const { fractions: explosions, maximum: maxExplosion } = pieSliceExplosions(series);
	const g = chart3DPieGeometry(fitArea, view, maxExplosion);
	const slices: PieSlice3D[] = [];
	// A Word pie's view azimuth rotates the top faces, side walls and label anchors together.
	const azimuth = options.wordPieLayout ? (view.rotY ?? 0) % 360 : 0;
	let angle = -Math.PI / 2 + (((model.firstSliceAngle ?? 0) + azimuth) * Math.PI) / 180;
	series.values.forEach((v, i) => {
		if (v === null || v <= 0) return;
		const sweep = (v / total) * Math.PI * 2;
		const a0 = angle;
		const a1 = angle + sweep;
		angle = a1;
		const mid = (a0 + a1) / 2;
		const exp = explosions[i] ?? 0;
		const scx = g.cx + g.rx * exp * Math.cos(mid);
		const scy = g.cy + g.ry * exp * Math.sin(mid);
		const color = series.pointColors?.[i] ?? series.color;
		const wallColor = shadeChart3DFace(color, 'right');
		const cutColor = shadeChart3DFace(color, 'left');
		const filter = series.shadowFilter ? ` filter="${series.shadowFilter}"` : '';
		const walls: string[] = [];
		const full = sweep >= Math.PI * 2 - 1e-6;
		if (maxExplosion > 0 && !full && g.thickness > 1e-3) {
			if (Math.cos(a0) < -1e-6)
				walls.push(cutWallPolygon(scx, scy, g.rx, g.ry, g.thickness, a0, cutColor, i, filter));
			if (Math.cos(a1) > 1e-6)
				walls.push(cutWallPolygon(scx, scy, g.rx, g.ry, g.thickness, a1, cutColor, i, filter));
		}
		for (const [lo, hi] of frontRanges(a0, a1)) {
			const steps = Math.max(2, Math.ceil((hi - lo) / STEP));
			const upper: string[] = [];
			const lower: string[] = [];
			for (let s = 0; s <= steps; s++) {
				const a = lo + ((hi - lo) * s) / steps;
				upper.push(pt(scx, scy, g.rx, g.ry, a, 0));
				lower.push(pt(scx, scy, g.rx, g.ry, a, g.thickness));
			}
			walls.push(
				`<polygon points="${[...upper, ...lower.reverse()].join(' ')}" fill="${wallColor}" stroke="${wallColor}" stroke-width="0.5" data-chart-series="0" data-chart-point="${i}"${filter}/>`,
			);
		}
		const start = pt(scx, scy, g.rx, g.ry, a0, 0);
		const end = pt(scx, scy, g.rx, g.ry, a1, 0);
		const d = full
			? `M${start} A${n(g.rx)},${n(g.ry)} 0 1 1 ${pt(scx, scy, g.rx, g.ry, a0 + Math.PI, 0)} A${n(g.rx)},${n(g.ry)} 0 1 1 ${start} Z`
			: `M${n(scx)},${n(scy)} L${start} A${n(g.rx)},${n(g.ry)} 0 ${sweep > Math.PI ? 1 : 0} 1 ${end} Z`;
		const outline = series.pointStrokes?.[i] ?? series.stroke;
		const stroke = outline ? strokeAttributes(outline) : 'stroke="#FFFFFF" stroke-width="1"';
		const top = `<path d="${d}" fill="${color}" ${stroke} data-chart-series="0" data-chart-point="${i}"${filter}/>`;
		slices.push({
			index: i,
			a0,
			a1,
			mid,
			sweep,
			scx,
			scy,
			color,
			wallColor,
			cutColor,
			filter,
			walls,
			top,
		});
	});
	const out: string[] = [background];
	if (maxExplosion > 0) {
		const ordered = [...slices].sort((a, b) => Math.sin(a.mid) - Math.sin(b.mid));
		for (const s of ordered) {
			out.push(...s.walls, s.top);
		}
	} else {
		for (const s of slices) out.push(...s.walls);
		for (const s of slices) out.push(s.top);
	}
	drawPie3DLabels(model, series, slices, g, out, options);
	return out.join('');
}
