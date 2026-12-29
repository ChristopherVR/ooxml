import type { Cells } from './sheet';
import {
	CUSTOM_PATTERN_CELLS,
	isCustomPattern,
	type CustomPatternCell,
} from './custom-pattern-cells';
import { customPatternName } from './custom-pattern-source';
import { cellUnit } from './edit-recalculate-types';
import {
	evaluateVisioFormula,
	formulaFailure,
	parseVisioFormula,
	visioFormulaCachedValue,
	VisioFormulaError,
	type VisioFormulaAst,
} from './formula';
import { evaluateFormulaText, isFormulaTextValue } from './formula-text-functions';
import { savedCellErrors } from './formula-saved-errors';
import type { ShapeContext } from './shapes';
import { patternSheets, TooManySheets, type Found } from './custom-pattern-sheets';
import type { PatternedPage } from './custom-patterns';

/** Cells followed for one pattern. */
const MAX_STEPS = 32;
/** The longest name, and the text of cells it may be made of, in characters. */
const MAX_NAME = 1024;
const MAX_TEXT = 4096;

/**
 * Gives the patterns whose cell does not name a master itself the name Visio 16 finds for them
 * (`custom-pattern-names-native.md`): the cell may refer to another cell, also with `SETATREF`, choose
 * with `IF`, use a fallback, or take the name from cells. Their formulas become a plain `USE("name")`.
 * Cells it cannot follow stay as they are.
 */
export function namePatterns(
	uses: readonly PatternedPage[],
	pageList: Element,
	contents: ReadonlyMap<string, Element>,
	documentRoot: Element,
	context: ShapeContext,
): void {
	const sheets = patternSheets(pageList, contents, documentRoot, context);
	for (const use of uses) nameOnPage(use, sheets, context);
}

function nameOnPage(
	use: PatternedPage,
	sheets: ReturnType<typeof patternSheets>,
	context: ShapeContext,
): void {
	const {
		page: { shapes },
		cells: patterned,
	} = use;
	const unnamed: { id: string; cells: Cells; names: CustomPatternCell[] }[] = [];
	for (const pending = [...shapes]; pending.length;) {
		const shape = pending.pop()!;
		pending.push(...shape.children);
		const cells = patterned.get(shape.geometry);
		if (!cells) continue;
		const names = CUSTOM_PATTERN_CELLS.filter(
			(cell) => isCustomPattern(cells, cell) && customPatternName(cells, cell) === undefined,
		);
		if (names.length) unnamed.push({ id: shape.id, cells, names });
	}
	if (!unnamed.length) return;
	const { find, cellOf } = sheets(use);
	/** What the pattern that is followed may still read of the text in cells. */
	let text = 0;
	/** The formula with the saved values of the cells it reads in their place. */
	const filled = (node: VisioFormulaAst, from: Found): VisioFormulaAst => {
		if (node.kind === 'unary') return { ...node, operand: filled(node.operand, from) };
		if (node.kind === 'binary')
			return { ...node, left: filled(node.left, from), right: filled(node.right, from) };
		if (node.kind === 'call') {
			const branch = selected(node, from);
			if (branch !== node) return filled(branch, from);
			return { ...node, args: node.args.map((argument) => filled(argument, from)) };
		}
		if (node.kind !== 'reference') return node;
		if (/^(true|false)$/i.test(node.reference.cell) && node.reference.shapeId === undefined)
			return { kind: 'number', value: /^t/i.test(node.reference.cell) ? 1 : 0, unit: 'scalar' };
		const cell = find(node.reference, from)?.cell;
		if (cell?.value === undefined || cell.error !== undefined)
			return formulaFailure('value', 'The cell has no saved value');
		if (cell.unit === 'STR') {
			text -= cell.value.length;
			return text < 0
				? formulaFailure('limit', 'Too much text for a name')
				: { kind: 'string', value: cell.value };
		}
		const value = visioFormulaCachedValue(cell.value, cell.unit);
		// Visio saves a length in inches without its unit.
		if (!cell.unit) value.unit = cellUnit(node.reference.cell, false);
		return { kind: 'number', ...value };
	};
	const number = (node: VisioFormulaAst) =>
		evaluateVisioFormula(node, () => formulaFailure('reference', 'Not a saved value'));
	const textOf = (node: VisioFormulaAst): string =>
		evaluateFormulaText(node, {
			number,
			tick: context.checkTime,
			maxText: MAX_TEXT,
			reserveRepeatedText: () => formulaFailure('unsupported', 'Repeated text in a name'),
		});
	// A wrapper can pass on a pattern or the text that USE reads. For IFERROR only a saved
	// error or one the evaluator can prove selects the fallback, never a missing master.
	const selected = (node: VisioFormulaAst, from: Found): VisioFormulaAst => {
		if (node.kind !== 'call') return node;
		const { name, args } = node;
		const [first, fallback] = args;
		if (!first) return node;
		if (
			['GUARD', 'THEMEGUARD', 'SETATREFEXPR'].includes(name) ||
			(name === 'SETATREF' && first.kind === 'reference')
		)
			return selected(first, from);
		if (name === 'IF' && args.length === 3)
			return selected(args[number(filled(first, from)).value ? 1 : 2]!, from);
		if (name !== 'IFERROR' || !fallback || args.length !== 2) return node;
		const primary = selected(first, from);
		if (primary.kind === 'reference') {
			const error = find(primary.reference, from)?.cell.error;
			if (error === undefined) return primary;
			if (!savedCellErrors.has(error))
				return formulaFailure('unsupported', 'Unknown saved cell error');
			return selected(fallback, from);
		}
		if (
			isFormulaTextValue(primary) ||
			(primary.kind === 'call' && ['USE', 'THEMEVAL'].includes(primary.name))
		)
			return primary;
		// Return the substituted argument so nested guards never reread the same cells.
		const value = filled(primary, from);
		return number({ kind: 'call', name: 'ISERROR', args: [value] }).value
			? selected(fallback, from)
			: value;
	};
	const follow = (from: Found | undefined, steps: number): string | undefined => {
		const { formula, inheritedFormula } = from?.cell ?? {};
		const source = formula === 'Inh' ? inheritedFormula : formula;
		return source && steps < MAX_STEPS
			? nameIn(parseVisioFormula(source, { qualified: true }), from!, steps + 1)
			: undefined;
	};
	const nameIn = (source: VisioFormulaAst, from: Found, steps: number): string | undefined => {
		const node = selected(source, from);
		if (node.kind === 'reference') return follow(find(node.reference, from), steps);
		if (node.kind !== 'call') return undefined;
		const [first, ...rest] = node.args;
		if (!first) return undefined;
		if (node.name === 'USE') return textOf(filled(first, from));
		// A cached 254 names a document master. In THEMEVAL that can only come from the default.
		if (node.name === 'THEMEVAL' && rest.length === 1 && Number(from.cell.value) === 254)
			return nameIn(rest[0]!, from, steps);
		return undefined;
	};
	for (const { id, cells, names } of unnamed)
		for (const cell of names)
			try {
				context.checkTime();
				text = MAX_TEXT;
				const name = follow(cellOf(id, cell), 0);
				if (name && name.length <= MAX_NAME)
					cells.set(cell, { value: '254', formula: `USE("${name.replaceAll('"', '""')}")` });
			} catch (error) {
				// A missing or oversized source affects only the formula that needs it.
				if (!(error instanceof TooManySheets || error instanceof VisioFormulaError)) throw error;
			}
}
