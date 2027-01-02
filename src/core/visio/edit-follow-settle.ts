import { executableCellFormula } from './cell-formula';
import { isThemeLookupFormula } from './edit-formatting-cell-admission';
import { effectiveFormula, effectiveNode, type InstanceCell } from './edit-instance-sheet';
import {
	analyzeVisioFormula,
	evaluateVisioFormula,
	visioFormulaCachedValue,
	type VisioFormulaAst,
	type VisioFormulaReference,
} from './formula';
import { attribute } from './sheet';

type Formula = { ast: VisioFormulaAst | undefined; local: boolean } | undefined;

/**
 * Takes the cells out of `affected` whose value does not follow the edit after all: an `IF` that can
 * be settled reads one branch (the chart style of a swimlane decides which cell a part copies), and a
 * theme lookup is resolved each time the file is read.
 */
export function settleAffected(
	affected: Set<InstanceCell>,
	seeds: ReadonlySet<InstanceCell>,
	formula: (cell: InstanceCell) => Formula,
	read: (
		from: InstanceCell,
		ref: VisioFormulaReference,
		local: boolean,
	) => InstanceCell | undefined,
	check: () => void,
): void {
	const known = new Map<InstanceCell, boolean>();
	const moves = (cell: InstanceCell): boolean => {
		if (seeds.has(cell)) return true;
		if (!affected.has(cell)) return false;
		const before = known.get(cell);
		if (before !== undefined) return before;
		check();
		// A cell that is asked for while it is worked out is part of a circle, which is refused later.
		known.set(cell, true);
		const own = formula(cell);
		const result = themed(cell) ? false : !own?.ast || live(cell, own.ast, own.local).some(Boolean);
		known.set(cell, result);
		return result;
	};
	/** Whether each cell the formula takes its value from now follows the edit. */
	const live = (cell: InstanceCell, ast: VisioFormulaAst, local: boolean): boolean[] => {
		const moved = (reference: VisioFormulaReference) => {
			const input = read(cell, reference, local);
			return !!input && moves(input);
		};
		const walk = (node: VisioFormulaAst): boolean[] => {
			if (node.kind === 'reference') return [moved(node.reference)];
			if (node.kind === 'unary') return walk(node.operand);
			if (node.kind === 'binary') return [...walk(node.left), ...walk(node.right)];
			if (node.kind !== 'call') return [];
			const [test, yes, no] = node.args;
			if (node.name === 'IF' && no && node.args.length === 3) {
				const asked = walk(test!);
				if (asked.some(Boolean)) return [true];
				try {
					const { value } = evaluateVisioFormula(test!, (reference) => {
						if (reference.shapeId === undefined && /^(true|false)$/i.test(reference.cell))
							return { value: Number(/^true$/i.test(reference.cell)), unit: 'scalar' };
						const saved = effectiveNode(read(cell, reference, local)!);
						if (!saved || saved.hasAttribute('E')) throw new Error();
						return visioFormulaCachedValue(attribute(saved, 'V') ?? '', attribute(saved, 'U'));
					});
					return walk(value ? yes! : no);
				} catch {
					// Both branches count.
				}
				return [...walk(yes!), ...walk(no)];
			}
			// What the function reads without naming it (THEMEVAL: the Quick Style cells).
			const unnamed = analyzeVisioFormula({ ...node, args: [] }).references;
			return [...unnamed.map(moved), ...node.args.flatMap(walk)];
		};
		// A call that cannot be followed may read anything its text mentions.
		return analyzeVisioFormula(ast).dynamic ? [true] : walk(ast);
	};
	for (const cell of [...affected]) if (!moves(cell)) affected.delete(cell);
}

const themed = (cell: InstanceCell): boolean =>
	attribute(effectiveNode(cell), 'V') === 'Themed' &&
	isThemeLookupFormula(executableCellFormula(effectiveFormula(cell)));
