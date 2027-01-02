import { executableCellFormula } from './cell-formula';
import type { VisioGeometryEdit } from './edit-commands';
import { soleRedirect } from './edit-formula-text';
import { cells, isLineSheet } from './edit-geometry-admission';
import { indexReachedCells } from './edit-recalculate';
import { referenceKey } from './edit-recalculate-context';
import { key } from './edit-recalculate-index';
import { createVisioCellEvaluator, ordinaryLocalShape } from './edit-recalculate-values';
import { parseVisioFormula } from './formula';
import { attribute } from './sheet';

/** SETATREF may name a cell that redirects in turn. */
const MAX_REDIRECTS = 8;

/**
 * The pin a move leaves as it is. Visio moves a shape along the other axis when the value of one pin
 * ends at a GUARD: around the pin's own formula, around a cell it redirects to, or further along a
 * chain of redirects, with or without a set expression and on whichever sheet of the page the cell is
 * (`redirected-values-native.json`, `followed-formulas-native.json`).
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
	const held = (['PinX', 'PinY'] as const).filter((pin) => {
		const formula = executableCellFormula(attribute(local.get(pin), 'F'));
		if (!formula || !/\b(GUARD|SETATREF)\s*\(/i.test(formula)) return false;
		const own = { pageId: edit.pageId, shapeId: edit.shapeId, cell: pin };
		const { cells: graph, context } = indexReachedCells(roots, [own], { check, glueShapes });
		const source = graph.get(key(own));
		if (!source || ordinaryLocalShape(graph, source) !== shape) return false;
		let next: string | undefined = key(own);
		for (let step = 0; next !== undefined && step <= MAX_REDIRECTS; step++) {
			const item = graph.get(next);
			const text = executableCellFormula(attribute(item?.node, 'F'));
			if (!item || !text || text === 'Inh' || item.pageId !== edit.pageId) return false;
			const ast = parseVisioFormula(text, { qualified: true });
			if (ast.kind === 'call' && ast.name === 'GUARD') {
				// A retained coordinate must agree with its source before it can anchor the move.
				const evaluate = createVisioCellEvaluator(
					graph,
					{ check, follow: true, affected: new Set() },
					true,
				);
				return evaluate(key(own)).unit === 'length';
			}
			const target = soleRedirect(ast);
			if (!target) return false;
			next = referenceKey(target, item, context);
		}
		return false;
	});
	// With both pins guarded Visio moves nothing, and the writer says why.
	return held.length === 1 ? held[0] : undefined;
}
