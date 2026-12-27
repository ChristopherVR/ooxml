import type { VsdGeometryRow, VsdPageData, VsdShapeData } from '@christophervr/ole2/vsd-reader';
import { geometryPaths } from './geometry';
import type { VisioShape } from './model';
import { VisioPackageError } from './package-common';
import type { Cells, Report, Section, Sheet } from './sheet';

function coordinates(values: Record<string, number>): Cells {
	const result: Cells = new Map();
	for (const [key, number] of Object.entries(values)) {
		if (!Number.isFinite(number))
			throw new VisioPackageError('LEGACY_SHAPE_GEOMETRY', 'A legacy coordinate is not finite.');
		result.set(key, { value: String(number) });
	}
	return result;
}

/** The rows the path compiler is given here; ole2 also reads curves, which are still refused. */
const DRAWN = new Set<VsdGeometryRow['kind']>(['moveTo', 'lineTo', 'arcTo', 'ellipse']);

function geometryRow(row: VsdGeometryRow) {
	if (row.kind === 'ellipse')
		return {
			type: 'Ellipse',
			cells: coordinates({
				X: row.centerX,
				Y: row.centerY,
				A: row.leftX,
				B: row.leftY,
				C: row.topX,
				D: row.topY,
			}),
		};
	const { x: X, y: Y } = row;
	if (row.kind === 'arcTo') return { type: 'ArcTo', cells: coordinates({ X, Y, A: row.bow }) };
	return { type: row.kind === 'moveTo' ? 'MoveTo' : 'LineTo', cells: coordinates({ X, Y }) };
}

/** Adapt the stored rows to the same path compiler as VSDX. ole2's flat
 * move/line projection cannot represent sections, arcs or visibility flags. */
export function legacyGeometry(
	shape: VsdShapeData,
	width: number,
	height: number,
	report: Report,
	consume: () => void,
) {
	const sheet: Sheet = { cells: new Map(), sections: new Map() };
	const source = shape.geometrySections;
	const sections = source.length
		? source
		: [
				{
					rows: shape.geometry,
					noShow: false,
					noLine: false,
					unsupported: shape.unsupportedGeometry,
				},
			];
	for (const [i, part] of sections.entries()) {
		if (part.noShow) continue;
		if (
			part.unsupported ||
			part.rows.some((row) => !DRAWN.has(row.kind)) ||
			(!part.rows.length && shape.kind !== 'group' && !shape.text) ||
			(part.rows.length && !['moveTo', 'ellipse'].includes(part.rows[0]!.kind))
		)
			throw new VisioPackageError(
				'LEGACY_SHAPE_GEOMETRY',
				`Legacy shape ${shape.id} has no supported explicit geometry.`,
			);
		const section: Section = {
			name: 'Geometry',
			index: String(i),
			deleted: false,
			rows: new Map(),
			// The legacy reader does not expose fill styles. Avoid inventing one.
			cells: coordinates({ NoLine: Number(part.noLine), NoFill: 1 }),
		};
		for (const [j, row] of part.rows.entries()) {
			consume();
			const index = String(j);
			section.rows.set(index, { index, deleted: false, ...geometryRow(row) });
		}
		sheet.sections.set(section.index, section);
	}
	return geometryPaths(sheet, width, height, report, () => {});
}

/** VSD transforms use parent coordinates. Assemble each shape exactly once
 * in the order resolved by the binary reader, irrespective of record order. */
export function legacyTree(page: VsdPageData, flat: VisioShape[], maxDepth: number): VisioShape[] {
	const fail = (): never => {
		throw new VisioPackageError('LEGACY_SHAPE_DEPENDENCY', 'Legacy group ownership is unresolved.');
	};
	const roots = page.topLevelShapeIds;
	if (!roots) {
		if (page.shapes.some((s) => s.kind === 'group' || s.parentId !== 0xffffffff)) fail();
		return flat;
	}
	const remaining = new Map(
		page.shapes.map((source, i) => [source.id, { source, shape: flat[i]! }]),
	);
	if (remaining.size !== flat.length) fail();
	const shapes: VisioShape[] = [];
	const pending = [{ ids: roots, depth: 1, children: shapes }];
	while (pending.length) {
		const { ids, depth, children } = pending.pop()!;
		if (ids.length && depth > maxDepth)
			throw new VisioPackageError(
				'LIMIT_SHAPES',
				'Legacy group nesting exceeds the configured limit.',
			);
		for (const id of ids) {
			const { source, shape } = remaining.get(id) ?? fail();
			remaining.delete(id);
			children.push(shape);
			if (source.kind === 'group')
				pending.push({
					ids: source.childShapeIds ?? fail(),
					depth: depth + 1,
					children: shape.children,
				});
		}
	}
	if (remaining.size) fail();
	return shapes;
}
