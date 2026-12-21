import type { VisioConnectorRoute } from './edit-connector-commands';
import type { VisioRoutePoint } from './connector-route';
import { connectorPolylineMiddle } from './connector-curve-spans';
import { executableCellFormula } from './cell-formula';
import {
	effectiveCells,
	effectiveNumber,
	hasTextPositionControl,
	stencilTemplate,
} from './edit-stencil-connector';
import {
	placeStencilLabel,
	polylineRows,
	writeStencilRows,
	writeTextPosition,
} from './edit-stencil-connector-write';
import { effectiveFormula } from './edit-instance-sheet';
import { isStencilLine, recalculateStencilLine, refuseStencilLine } from './edit-stencil-line';
import { movedStencilLabel, stencilPath } from './edit-stencil-path';
import { fail } from './package-common';
import { attribute, children } from './sheet';

/**
 * Routable connector masters (ObjType 2) with a transform of their own: a pin at
 * `BeginX+Width/2`, a box turned along its run, a flipped box. Visio routes any such shape and
 * stores the bends as local rows of the instance, in whatever frame the master's formulas give it.
 *
 * So nothing is assumed about the formulas: the transform is recalculated from them for the new
 * ends, and the routed vertices are carried back through it into the shape's coordinates. The path
 * is then on the page where it was routed, whichever way the box lies.
 * https://learn.microsoft.com/en-us/office/client-developer/visio/objtype-cell-miscellaneous-section
 */
export function isRoutedStencilLine(shape: Element | undefined): boolean {
	if (!shape || !isStencilLine(shape)) return false;
	const template = stencilTemplate(shape)!;
	if (Number(attribute(effectiveCells(shape).get('ObjType'), 'V')) !== 2) return false;
	const sections = (source: Element) =>
		children(source, 'Section').filter((node) => attribute(node, 'N') === 'Geometry');
	if (sections(template).length !== 1 || !stencilPath(shape)) return false;
	const rows = children(sections(template)[0], 'Row');
	if (
		rows.some(
			(row, index) =>
				attribute(row, 'IX') !== String(index + 1) ||
				!(index ? /^(Rel)?LineTo$/ : /^(Rel)?MoveTo$/).test(attribute(row, 'T') ?? ''),
		)
	)
		return false;
	// A path whose points all follow the box is drawn by the master itself (`layoutStencilLine`).
	// A point saved as a plain number is a bend, or an end, that a route put there.
	return [template, shape].some((source) =>
		children(sections(source)[0], 'Row').some(
			(row) =>
				!/^Rel/.test(attribute(row, 'T') ?? '') &&
				children(row, 'Cell').some(
					(cell) =>
						['X', 'Y'].includes(attribute(cell, 'N') ?? '') &&
						!cell.hasAttribute('F') &&
						(source === shape || Number(attribute(cell, 'V')) !== 0),
				),
		),
	);
}

const flatBox = (node: Element | undefined) =>
	executableCellFormula(attribute(node, 'F'))?.replace(/\s+/g, '').toLowerCase() ===
	'guard(0.25dl)';

/** Lay a routable stencil connector out along `vertices` through its master's own transform. */
export function layoutRoutedStencilLine(
	root: Element,
	pageId: string,
	shape: Element,
	route: VisioConnectorRoute,
	vertices: readonly VisioRoutePoint[],
	check: () => void,
): readonly string[] {
	const template = stencilTemplate(shape);
	if (!template) return refuseStencilLine();
	const effective = effectiveCells(shape);
	if (
		route === 'curved' ||
		![0, 1, 16].includes(effectiveNumber(effective, 'ShapeRouteStyle', 0)) ||
		![0, 1].includes(effectiveNumber(effective, 'ConLineRouteExt', 0))
	)
		return fail(
			'UNSUPPORTED_GEOMETRY_EDIT',
			"This connector comes from a stencil with a transform of its own; only Visio's Dynamic connector can be curved or take a special routing style here.",
		);
	const begin = vertices[0]!,
		end = vertices.at(-1)!;
	const label = movedStencilLabel(shape, vertices);
	// Visio's quarter-inch box across a level or plumb run is for that run only.
	for (const node of children(shape, 'Cell'))
		if (['Width', 'Height'].includes(attribute(node, 'N') ?? '') && flatBox(node))
			shape.removeChild(node);
	const line = recalculateStencilLine(root, shape, { begin, end }, check);
	const [a, b, c, d, e, f] = line.matrix;
	const determinant = a * d - b * c;
	if (!(Math.abs(Math.abs(determinant) - 1) < 1e-9)) return refuseStencilLine();
	const local = (point: VisioRoutePoint): VisioRoutePoint => {
		const x = point.x - e,
			y = point.y - f;
		const near0 = (value: number) => (Math.abs(value) < 1e-12 ? 0 : value);
		return { x: near0((d * x - c * y) / determinant), y: near0((a * y - b * x) / determinant) };
	};
	const path = vertices.map(local);
	const controlled = hasTextPositionControl(template);
	// The path and the text control are written below; everything else follows the master.
	line.apply(
		({ cell }) =>
			cell.section?.name !== 'Geometry' &&
			!(controlled && (cell.section?.name === 'Control' || /^TxtPin[XY]$/.test(cell.name))),
	);
	writeStencilRows(shape, template, polylineRows(path));
	if (controlled) writeTextPosition(shape, template, connectorPolylineMiddle(path));
	else if (label) placeStencilLabel(shape, undefined, local(label));
	else {
		const pins = ['txtpinx', 'txtpiny'].map((name) => line.sheet.byName.get(name));
		// A text pin the master computes from the box has followed it already.
		if (pins.every((pin) => pin && !effectiveFormula(pin)))
			placeStencilLabel(shape, template, connectorPolylineMiddle(path));
	}
	return [pageId];
}
