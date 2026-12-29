import type { VisioConnectorRoute } from './edit-connector-commands';
import type { VisioRoutePoint } from './connector-route';
import { connectorPolylineMiddle } from './connector-curve-spans';
import {
	effectiveCells,
	effectiveNumber,
	flatConnectorSize,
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
import { recalculateStencilLine, refuseStencilLine } from './edit-stencil-line';
import { stencilLabelPlace, stencilLabelPoint } from './edit-stencil-path';
import { fail } from './package-common';
import { attribute, children } from './sheet';

/**
 * Lay a routable stencil connector (`isRoutedStencilLine`) out along `vertices` through its
 * master's own transform.
 */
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
	const place = stencilLabelPlace(shape);
	// Visio's quarter-inch box across a level or plumb run is for that run only.
	for (const node of children(shape, 'Cell'))
		if (['Width', 'Height'].includes(attribute(node, 'N') ?? '') && flatConnectorSize(node))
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
	else if (place) placeStencilLabel(shape, undefined, stencilLabelPoint(path, place));
	else {
		const pins = ['txtpinx', 'txtpiny'].map((name) => line.sheet.byName.get(name));
		// A text pin the master computes from the box has followed it already.
		if (pins.every((pin) => pin && !effectiveFormula(pin)))
			placeStencilLabel(shape, template, connectorPolylineMiddle(path));
	}
	return [pageId];
}
