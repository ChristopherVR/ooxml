import { executableCellFormula } from './cell-formula';
import type { VisioGeometryEdit } from './edit-commands';
import { cells, isLineSheet } from './edit-geometry-admission';
import { indexReachedCells } from './edit-recalculate';
import { key } from './edit-recalculate-index';
import { createVisioCellEvaluator, ordinaryLocalShape } from './edit-recalculate-values';
import { parseVisioFormula } from './formula';
import { attribute } from './sheet';

/**
 * Visio SetCenter keeps one pin and moves the other when the pin redirects to a guarded
 * User value or GUARD wraps the redirect (redirected-values-native.json). Only a direct
 * local reference to a constant is proven here. Other redirects still need the full writer.
 */
export function guardedMovePin(
	roots: ReadonlyMap<string, Element>,
	shape: Element,
	edit: VisioGeometryEdit,
	check: () => void,
	glueShapes: ReadonlySet<Element>,
): 'PinX' | 'PinY' | undefined {
	if (edit.type !== 'move-shape') return;
	const local = cells(shape);
	if (
		isLineSheet(local) ||
		edit.x === Number(attribute(local.get('PinX'), 'V')) ||
		edit.y === Number(attribute(local.get('PinY'), 'V'))
	)
		return;
	for (const pin of ['PinX', 'PinY'] as const) {
		const formula = executableCellFormula(attribute(local.get(pin), 'F'));
		if (!formula || !/\bSETATREF\s*\(/i.test(formula)) continue;
		const ast = parseVisioFormula(formula, { qualified: true });
		const wrapped = ast.kind === 'call' && ast.name === 'GUARD' && ast.args.length === 1;
		const call = wrapped ? ast.args[0] : ast;
		if (call?.kind !== 'call' || call.name !== 'SETATREF' || call.args.length !== 1) continue;
		const arg = call.args[0];
		if (arg?.kind !== 'reference') continue;
		const { shapeId, page, sheet, cell } = arg.reference;
		if (shapeId || page || sheet || !/^User\./i.test(cell)) continue;
		const other = local.get(pin === 'PinX' ? 'PinY' : 'PinX');
		const otherFormula = attribute(other, 'F');
		if (!other || otherFormula === 'Inh' || executableCellFormula(otherFormula)) continue;
		const own = { pageId: edit.pageId, shapeId: edit.shapeId, cell: pin };
		const { cells: graph } = indexReachedCells(roots, [own], { check, glueShapes });
		const source = graph.get(key(own));
		const target = graph.get(key({ ...own, cell }));
		if (
			!source ||
			ordinaryLocalShape(graph, source) !== shape ||
			!target?.node ||
			target.unsafe ||
			target.keepCache ||
			attribute(target.node, 'F') === 'Inh'
		)
			continue;
		const value = target.formula;
		if (
			wrapped
				? executableCellFormula(attribute(target.node, 'F')) !== undefined
				: value?.kind !== 'call' ||
					value.name !== 'GUARD' ||
					value.args.length !== 1 ||
					value.args[0]?.kind !== 'number'
		)
			continue;
		// A retained coordinate must agree with its source before it can anchor the move.
		const evaluate = createVisioCellEvaluator(
			graph,
			{ check, follow: true, affected: new Set() },
			true,
		);
		if (evaluate(key(own)).unit === 'length') return pin;
	}
	return;
}
