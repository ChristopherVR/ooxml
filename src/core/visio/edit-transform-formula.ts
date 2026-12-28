import { attribute } from './sheet';
import { executableCellFormula } from './cell-formula';
import { replaceableCell } from './edit-geometry-admission';
import { indexReachedCells } from './edit-recalculate';
import { key, sameMeasure } from './edit-recalculate-index';
import { createVisioCellEvaluator } from './edit-recalculate-values';
import { fail } from './package-common';
import type { VisioGeometryEdit } from './edit-commands';

/**
 * A flip turns what is saved around, so the formula it replaces has to give the value saved with
 * it. Visio replaces every formula but a guard (`edit-redirected-values.test.ts`).
 */
export function editableTransformCell(
	roots: ReadonlyMap<string, Element>,
	edit: VisioGeometryEdit,
	node: Element | undefined,
	check: () => void,
): void {
	replaceableCell(node);
	if (!executableCellFormula(attribute(node, 'F'))) return;
	const own = { pageId: edit.pageId, shapeId: edit.shapeId, cell: attribute(node, 'N')! };
	const { cells } = indexReachedCells(roots, [own], { check });
	const evaluate = createVisioCellEvaluator(
		cells,
		{ check, follow: true, affected: new Set() },
		true,
	);
	if (!sameMeasure(evaluate(key(own)).value, Number(attribute(node, 'V'))))
		fail('UNSUPPORTED_GEOMETRY_EDIT', 'A turn or flip formula disagrees with its saved value.');
}
