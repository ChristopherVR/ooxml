/**
 * VML path and polyline conversion to SVG path data.
 *
 * Converts VML path commands (`m`, `l`, `c`, `x`, `e`, `qb`, `t`, `r`,
 * `nf`, `ns`) and `v:polyline` point lists into standard SVG path data
 * strings.
 *
 * @module vml-path-converter
 */

import type { XmlObject } from '../types';
import { parseCssDimension } from './vml-style-parser';

import { drawingPathData } from '../../../drawingml/path-data';
import { vmlDrawingPaths } from '../../../drawingml/vml-path';
import type { DrawingPath, DrawingPathCommand } from '../../../drawingml/types';
import type { CustomGeometryPath, CustomGeometrySegment } from '../types/geometry';

function segment(cmd: DrawingPathCommand): CustomGeometrySegment {
	switch (cmd.op) {
		case 'M':
		case 'L':
			return { type: cmd.op === 'M' ? 'moveTo' : 'lineTo', pt: { x: cmd.x, y: cmd.y } };
		case 'C':
			return {
				type: 'cubicBezTo',
				pts: [
					{ x: cmd.x1, y: cmd.y1 },
					{ x: cmd.x2, y: cmd.y2 },
					{ x: cmd.x, y: cmd.y },
				],
			};
		case 'Q':
			return {
				type: 'quadBezTo',
				pts: [
					{ x: cmd.x1, y: cmd.y1 },
					{ x: cmd.x, y: cmd.y },
				],
			};
		case 'A':
			return {
				type: 'arcTo',
				wR: cmd.wR,
				hR: cmd.hR,
				stAng: Math.round(cmd.startAngle * 60000),
				swAng: Math.round(cmd.swingAngle * 60000),
			};
		case 'Z':
			return { type: 'close' };
	}
}

function svg(paths: DrawingPath[], w: number, h: number): string {
	return paths
		.map((path) => drawingPathData(path, w, h))
		.join(' ')
		.replace(/([MLCQA])(?=[-.\d])/g, '$1 ');
}

/** Public conversion helper for paths without a shape definition. */
export function convertVmlPathToSvg(
	vmlPath: string | undefined,
	coordSizeW: number,
	coordSizeH: number,
	targetW: number,
	targetH: number,
): string | undefined {
	if (!vmlPath) return;
	const paths = vmlDrawingPaths(vmlPath, {
		width: coordSizeW > 0 ? coordSizeW : targetW,
		height: coordSizeH > 0 ? coordSizeH : targetH,
		widthPx: targetW,
		heightPx: targetH,
	});
	return paths && svg(paths, targetW, targetH);
}

function pathOf(node?: XmlObject) {
	return (node?.['v:path'] as XmlObject | undefined)?.['@_v'] || node?.['@_path'];
}

/** Keep separate subpaths for edit points, per-path paint and DrawingML export.
 * The SVG form serves surfaces that only need the combined outline. */
export function vmlCustomGeometry(
	node: XmlObject,
	base: XmlObject | undefined,
	bounds: { width: number; height: number },
	strokePx: number,
) {
	const path = String(pathOf(node) || pathOf(base) || '').trim();
	if (!path) return;
	const pair = (key: string, fallback: string) =>
		String(node[key] || base?.[key] || fallback)
			.trim()
			.split(/[\s,]+/)
			.map(Number);
	const [width = 0, height = 0] = pair('@_coordsize', '21600,21600');
	const [left = 0, top = 0] = pair('@_coordorigin', '0,0');
	const list = (node['v:formulas'] ?? base?.['v:formulas']) as XmlObject | undefined;
	const entries = list?.['v:f'];
	const formulas = (Array.isArray(entries) ? entries : entries ? [entries] : [])
		.slice(0, 1024)
		.map((f) => String((f as XmlObject)?.['@_eqn'] ?? ''));
	const pathWidth = bounds.width || width;
	const pathHeight = bounds.height || height;
	const paths = vmlDrawingPaths(path, {
		width,
		height,
		top,
		left,
		formulas,
		strokePx,
		widthPx: pathWidth,
		heightPx: pathHeight,
		adjustments: String(node['@_adj'] ?? ''),
		defaultAdjustments: String(base?.['@_adj'] ?? ''),
	});
	if (!paths) return;
	const customGeometryPaths = paths.map((p): CustomGeometryPath => ({
		width,
		height,
		segments: p.commands.map(segment),
		...(p.fill === 'none' && { fillMode: 'none' }),
		...(p.stroke === false && { stroke: false }),
	}));
	return {
		customGeometryPaths,
		pathWidth,
		pathHeight,
		pathData: svg(paths, pathWidth, pathHeight),
	};
}

// ── VML line parsing ─────────────────────────────────────────────────

/**
 * Parse a `v:line` element which uses `from` and `to` attributes
 * instead of CSS style position/size.
 *
 * @param node - Parsed XML node of the `v:line` element.
 * @returns Bounding box with integer pixel values.
 */
export function parseVmlLine(node: XmlObject): {
	x: number;
	y: number;
	width: number;
	height: number;
} {
	const from = String(node['@_from'] || '0,0');
	const to = String(node['@_to'] || '0,0');

	const [fromX = NaN, fromY = NaN] = from.split(',').map((s) => parseCssDimension(s.trim()));
	const [toX = NaN, toY = NaN] = to.split(',').map((s) => parseCssDimension(s.trim()));

	const x = Math.min(fromX, toX);
	const y = Math.min(fromY, toY);
	const width = Math.abs(toX - fromX) || 1;
	const height = Math.abs(toY - fromY) || 1;

	return {
		x: Math.round(x),
		y: Math.round(y),
		width: Math.round(width),
		height: Math.round(height),
	};
}

// ── VML polyline parsing ─────────────────────────────────────────────

/**
 * Parse a `v:polyline` element's `points` attribute into an SVG path
 * data string.
 *
 * The `points` attribute contains a comma/space-separated list of
 * coordinate pairs.
 *
 * @param node - Parsed XML node of the `v:polyline` element.
 * @param _width - Target width (currently unused, reserved for scaling).
 * @param _height - Target height (currently unused, reserved for scaling).
 * @returns SVG path data string, or `undefined` if points are missing or
 *   insufficient.
 */
export function parseVmlPolylinePoints(
	node: XmlObject,
	_width: number,
	_height: number,
): string | undefined {
	const pointsStr = String(node['@_points'] || '').trim();
	if (pointsStr.length === 0) {
		return undefined;
	}

	// Points can be comma or space separated
	const values = pointsStr
		.split(/[\s,]+/)
		.map(Number)
		.filter(Number.isFinite);
	if (values.length < 4) {
		return undefined;
	}

	const parts: string[] = [];
	for (let i = 0; i < values.length - 1; i += 2) {
		const cmd = i === 0 ? 'M' : 'L';
		parts.push(`${cmd} ${values[i]} ${values[i + 1]}`);
	}

	return parts.join(' ');
}
