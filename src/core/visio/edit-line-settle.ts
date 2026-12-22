// Rebuilds the stale caches of a line drawn here before a command relies on them. Two people who
// move the two ends of a connector at once, or move a shape while the other restyles its connector,
// leave the ends of one with the length, angle, route or formulas of the other; files and rooms
// written by earlier versions hold such lines.
import { attribute, children } from './sheet';
import { executableCellFormula } from './cell-formula';
import { connectorRoute, writeConnectorShape } from './edit-connector-layout';
import { cells, numeric } from './edit-geometry-cells';
import { sameLineCoordinate } from './edit-line-move';
import { LINE_DERIVED, derivedLineValue, plainRoute } from './line-derived';

const OWN_WIDTH = /^(?:sqrt\(\(endx-beginx\)\^2\+\(endy-beginy\)\^2\)|endx-beginx)$/;
const formulaOf = (node: Element | undefined): string =>
	executableCellFormula(attribute(node, 'F'))?.replace(/\s+/g, '').toLowerCase() ?? '';

/** Lays the line out again between its own ends when its derived cells do not follow from them. */
export function settleDrawnLine(shape: Element): void {
	const local = cells(shape);
	if (shape.hasAttribute('Master') || shape.hasAttribute('MasterShape')) return;
	const names = ['BeginX', 'BeginY', 'EndX', 'EndY'];
	// Only a line this editor or Visio's Line tool drew, whose cells say how they follow the ends.
	if (
		!names.every((name) => local.has(name)) ||
		formulaOf(local.get('PinX')) !== '(beginx+endx)/2' ||
		formulaOf(local.get('PinY')) !== '(beginy+endy)/2' ||
		!OWN_WIDTH.test(formulaOf(local.get('Width'))) ||
		!['', '0', 'endy-beginy'].includes(formulaOf(local.get('Height'))) ||
		['FlipX', 'FlipY'].some((name) => numeric(local.get(name), 0) !== 0)
	)
		return;
	const sections = children(shape, 'Section').filter((node) => attribute(node, 'N') === 'Geometry');
	if (sections.length !== 1) return;
	const [bx, by, ex, ey] = names.map((name) => numeric(local.get(name))) as [
		number,
		number,
		number,
		number,
	];
	const [dx, dy] = [ex - bx, ey - by];
	const rowNodes = children(sections[0], 'Row');
	// A line of another shape (Visio's Pencil and Freeform tools draw some) keeps its own path: only
	// a connector's follows from its route.
	if (
		numeric(local.get('ObjType'), 0) !== 2 &&
		(rowNodes.length !== 2 ||
			rowNodes.some(
				(node, i) =>
					attribute(node, 'T') !== (i ? 'LineTo' : 'MoveTo') ||
					formulaOf(cells(node).get('X')) !== `width*${i}` ||
					numeric(cells(node).get('Y'), 0) !== 0,
			))
	)
		return;
	const route = connectorRoute(shape);
	const straight = route === 'straight';
	// Nor is a path of other rows, or with bends on a straight route, one that its route drew.
	if (
		(straight && rowNodes.length > 2) ||
		rowNodes.some((node, i) => {
			const type = attribute(node, 'T') ?? '';
			return i ? type !== 'LineTo' && type !== 'NURBSTo' : type !== 'MoveTo';
		})
	)
		return;
	const rows = rowNodes.map(cells);
	const last = rows.at(-1);
	const at = (row: ReadonlyMap<string, Element>, name: string) => numeric(row.get(name), 0);
	const settled =
		(formulaOf(local.get('Width')) === 'endx-beginx') !== straight &&
		(formulaOf(local.get('Height')) === 'endy-beginy') !== straight &&
		LINE_DERIVED.every((name) => {
			const node = local.get(name);
			const want = derivedLineValue(formulaOf(node), { bx, by, ex, ey }, (size) =>
				numeric(local.get(size)),
			);
			return want === undefined || sameLineCoordinate(numeric(node), want);
		}) &&
		(!straight || rows.length === 2) &&
		!!last &&
		Math.abs(at(last, 'X') - (straight ? Math.hypot(dx, dy) : dx)) < 1e-9 &&
		Math.abs(at(last, 'Y') - (straight ? 0 : dy)) < 1e-9;
	if (settled) return;
	const inner = straight ? [] : plainRoute(dx, dy);
	writeConnectorShape(shape, route, [
		{ x: bx, y: by },
		...inner.slice(0, -1).map(([x, y]) => ({ x: bx + x, y: by + y })),
		{ x: ex, y: ey },
	]);
}
