import type { VisioCellIndex } from './edit-cell-index';
import { referenceKey, type VisioRecalculationContext } from './edit-recalculate-context';
import { bound, isBooleanLiteral, type VisioRecalculationOptions } from './edit-recalculate-types';
import {
	formulaFailure,
	VisioFormulaError,
	type VisioFormulaReference,
	type VisioFormulaValue,
} from './formula';
import {
	evaluatePlainFormula,
	MAX_PLAIN_TEXT,
	plainValueText,
	savedPlainValue,
	type VisioPlainValue,
} from './formula-plain';
import { fail } from './package-common';
import { attribute } from './sheet';

export interface VisioPlainCells {
	/**
	 * The text or colour of a cell after the edit, `undefined` for one that holds a number. Throws a
	 * `VisioFormulaError` when its formula cannot be worked out here.
	 */
	value(id: string): VisioPlainValue | undefined;
	/** How a cell that holds text, a colour or TRUE reads as text; undefined for a number. */
	text(id: string): string | undefined;
}

/**
 * The cells of an edit whose formulas give text or a colour (`IF(Width>2 in,"big","small")`).
 * `number` is the evaluator of all other cells; the two call each other.
 */
export function createVisioPlainCells(
	cells: VisioCellIndex,
	number: (id: string) => VisioFormulaValue,
	context: VisioRecalculationContext | undefined,
	options: VisioRecalculationOptions,
): VisioPlainCells {
	const values = new Map<string, VisioPlainValue | VisioFormulaError | undefined>();
	const active = new Set<string>();
	let written = 0;
	const maxDepth = bound(options.maxDepth, 64);
	const evaluate = (id: string): VisioPlainValue | undefined => {
		const item = cells.get(id);
		const saved = savedPlainValue(item?.node);
		if (!item || !saved || !item.formula || item.unsafe || !options.affected?.has(id)) return saved;
		if (active.has(id)) fail('EDIT_FORMULA_CYCLE', 'Affected ShapeSheet dependency cycle.');
		if (active.size >= maxDepth)
			fail('LIMIT_FORMULA_DEPTH', 'ShapeSheet dependency depth limit exceeded.');
		active.add(id);
		try {
			const target = (ref: VisioFormulaReference) => referenceKey(ref, item, context);
			const result = evaluatePlainFormula(
				item.formula,
				(ref) =>
					isBooleanLiteral(ref)
						? { value: Number(/^true$/i.test(ref.cell)), unit: 'scalar' }
						: number(target(ref)),
				(ref) => (isBooleanLiteral(ref) ? undefined : cell.value(target(ref))),
				{
					...options.pageContext?.get(item.pageId),
					cellText: (ref) => (isBooleanLiteral(ref) ? undefined : cell.text(target(ref))),
					...(options.textOf && {
						textOf: (ref) => options.textOf!(item.pageId, ref.shapeId ?? item.shapeId),
					}),
					...(options.check && { onStep: options.check }),
				},
				saved.kind === 'color',
			);
			if (result && (written += result.value.length) > MAX_PLAIN_TEXT)
				formulaFailure('limit', 'Formula text limit');
			// A cell keeps to what it was saved as; another kind would need another unit.
			return result?.kind === saved.kind
				? result
				: formulaFailure('unsupported', 'The formula gives another kind of value than before');
		} finally {
			active.delete(id);
		}
	};
	const cell: VisioPlainCells = {
		value(id) {
			if (!values.has(id))
				try {
					values.set(id, evaluate(id));
				} catch (error) {
					if (!(error instanceof VisioFormulaError)) throw error;
					values.set(id, error);
				}
			const value = values.get(id);
			if (value instanceof VisioFormulaError) throw value;
			return value;
		},
		text(id) {
			const value = cell.value(id);
			if (value) return plainValueText(value);
			const node = cells.get(id)?.node;
			if (attribute(node, 'U') !== 'BOOL') return undefined;
			return number(id).value ? 'TRUE' : 'FALSE';
		},
	};
	return cell;
}
