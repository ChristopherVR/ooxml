import { executableCellFormula } from './cell-formula';
import { recalculateInstanceCaches } from './edit-instance-recalculate';
import { inchTagged } from './edit-instance-checks';
import {
	effectiveFormula,
	effectiveNode,
	instanceSheet,
	writeInstanceCell,
	type InstanceCell,
} from './edit-instance-sheet';
import { fail, VisioPackageError } from './package-common';
import { attribute } from './sheet';
import { visioFormulaCachedValue } from './formula';

/** What laying a connector out writes itself. */
const LAID_OUT =
	/^((loc)?pin[xy]|width|height|(begin|end)[xy]|txtpin[xy]|geometry1\..*|controls\..*)$/;

/**
 * A routable master may draw more than its route: a second line, an ornament. Visio keeps the route
 * in the first path and leaves the others to their formulas, or where their constants put them
 * (`routable-masters-native.json`). Called once the route is written; a cell that cannot be computed
 * here refuses the edit.
 */
export function followStencilPaths(
	shape: Element,
	template: Element,
	curved: boolean,
	check: () => void,
	/** Cells of the transform that stay with the master's formulas. */
	kept: ReadonlySet<string> = new Set(),
): void {
	const refuse = (): never =>
		fail(
			'UNSUPPORTED_GEOMETRY_EDIT',
			'This connector comes from a stencil and draws further paths that cannot be computed here.',
		);
	let sheet;
	try {
		sheet = instanceSheet(shape, template);
	} catch (error) {
		if (error instanceof VisioPackageError && error.code === 'UNSUPPORTED_INSTANCE_EDIT')
			return refuse();
		throw error;
	}
	const own = new Set([...kept].map((name) => name.toLowerCase()));
	const overrides = new Map<InstanceCell, number>();
	for (const cell of sheet.cells) {
		check();
		if (!LAID_OUT.test(cell.names[0]!)) {
			if (!curved || !/\bGeometry1\s*\./i.test(effectiveFormula(cell) ?? '')) continue;
			// Visio cuts a further path off from the first one when that becomes a curve: each coordinate
			// that reads it stays at the value it had.
			const last = effectiveNode(cell);
			const value = last?.hasAttribute('E') ? NaN : Number(attribute(last, 'V') ?? NaN);
			if (cell.section?.name !== 'Geometry' || !/^[XY]$/.test(cell.name) || !Number.isFinite(value))
				return refuse();
			writeInstanceCell(sheet, cell, String(value), {});
			overrides.set(cell, value);
			continue;
		}
		if (own.has(cell.names[0]!)) continue;
		// A guarded text pin stays with its formula.
		if (/^txtpin/.test(cell.names[0]!) && effectiveFormula(cell)) continue;
		const node = effectiveNode(cell);
		if (!node || node.hasAttribute('E')) continue;
		try {
			overrides.set(
				cell,
				visioFormulaCachedValue(attribute(node, 'V') ?? '', attribute(node, 'U')).value,
			);
		} catch {
			// Not a number (the control points of a curve): nothing can be computed from it.
		}
	}
	for (const write of recalculateInstanceCaches(sheet, overrides, check).writes) {
		const local = write.cell.local;
		if (local && executableCellFormula(attribute(local, 'F'))) {
			local.setAttribute('V', String(write.value));
			local.removeAttribute('E');
		} else
			writeInstanceCell(write.sheet, write.cell, String(write.value), {
				formula: 'Inh',
				...(inchTagged(write) ? { unit: 'IN' } : {}),
			});
	}
}
