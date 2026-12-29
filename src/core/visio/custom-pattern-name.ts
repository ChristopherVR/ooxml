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
	type VisioFormulaReference,
} from './formula';
import { supported } from './formula-analyze';
import {
	evaluateFormulaText,
	isBooleanFormula,
	isFormulaTextValue,
	numericTextOption,
} from './formula-text-functions';
import { savedCellErrors } from './formula-saved-errors';
import type { ShapeContext } from './shapes';
import { patternSheets, TooManySheets, type Found } from './custom-pattern-sheets';
import type { PatternedPage } from './custom-patterns';

/** Cells followed for one pattern. */
const MAX_STEPS = 32;
/** The longest name, and the text of cells it may be made of, in characters. */
const MAX_NAME = 1024;
const MAX_TEXT = 4096;

// TRUE and FALSE are literals parsed as references. Keep them that way so a joined
// name sees the word, while arithmetic can read its numeric value.
const logical = (value: boolean): VisioFormulaAst => ({
	kind: 'reference',
	reference: { cell: value ? 'TRUE' : 'FALSE' },
});

function booleanLiteral(reference: VisioFormulaReference): boolean | undefined {
	if (
		reference.shapeId !== undefined ||
		reference.sheet !== undefined ||
		reference.page !== undefined
	)
		return undefined;
	const name = reference.cell.toUpperCase();
	return name === 'TRUE' || name === 'FALSE' ? name === 'TRUE' : undefined;
}

function savedError(error: string | undefined): string | undefined {
	if (error === undefined) return undefined;
	return savedCellErrors.get(error) ?? formulaFailure('unsupported', 'Unknown saved cell error');
}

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
			if (!supported.has(node.name) && node.name !== 'RGB')
				return formulaFailure('unsupported', 'Unsupported call in a pattern name');
			return { ...node, args: node.args.map((argument) => filled(argument, from)) };
		}
		if (node.kind !== 'reference') return node;
		if (booleanLiteral(node.reference) !== undefined) return node;
		const cell = find(node.reference, from)?.cell;
		if (cell?.value === undefined)
			return formulaFailure('reference', 'The cell has no saved value');
		savedError(cell.error);
		if (cell.unit === 'STR') {
			text -= cell.value.length;
			return text < 0
				? formulaFailure('limit', 'Too much text for a name')
				: { kind: 'string', value: cell.value };
		}
		try {
			const value = visioFormulaCachedValue(cell.value, cell.unit);
			if (cell.unit === 'BOOL' && (value.value === 0 || value.value === 1))
				return logical(value.value === 1);
			// Visio saves a length in inches without its unit.
			if (!cell.unit) value.unit = cellUnit(node.reference.cell, false);
			return { kind: 'number', ...value };
		} catch (error) {
			if (error instanceof VisioFormulaError && error.code === 'value')
				return formulaFailure('reference', 'Invalid saved cell value');
			throw error;
		}
	};
	const number = (node: VisioFormulaAst) => {
		if (node.kind === 'string') {
			const value = numericTextOption(node.value);
			if (value === undefined) return formulaFailure('unsupported', 'Unknown number in text');
			return { value, unit: 'scalar' as const };
		}
		return evaluateVisioFormula(node, (reference) => {
			const value = booleanLiteral(reference);
			if (value === undefined) return formulaFailure('reference', 'Not a saved value');
			return { value: Number(value), unit: 'scalar' };
		});
	};
	const textOf = (node: VisioFormulaAst): string =>
		evaluateFormulaText(node, {
			number,
			tick: context.checkTime,
			maxText: MAX_TEXT,
			reserveRepeatedText: () => formulaFailure('unsupported', 'Repeated text in a name'),
		});
	// Reduce a successful calculation to a literal so outer guards never repeat it.
	// A pattern remains a USE call. A missing master is not a calculation error.
	const checked = (node: VisioFormulaAst, from: Found): VisioFormulaAst => {
		if (node.kind === 'number' || node.kind === 'string') return node;
		if (node.kind === 'call' && node.name === 'USE') {
			const [name] = node.args;
			if (!name) return formulaFailure('arity', 'No pattern name');
			if (name.kind === 'string') return node;
			return { ...node, args: [{ kind: 'string', value: textOf(filled(name, from)) }] };
		}
		const value = filled(node, from);
		if (isFormulaTextValue(value)) return { kind: 'string', value: textOf(value) };
		const result = number(value);
		return isBooleanFormula(value) ? logical(!!result.value) : { kind: 'number', ...result };
	};
	// A wrapper can pass on a pattern or the text that USE reads.
	const selected = (node: VisioFormulaAst, from: Found, pattern = false): VisioFormulaAst => {
		if (node.kind !== 'call') return node;
		const { name, args } = node;
		const [first, fallback] = args;
		if (!first) return node;
		if (
			['GUARD', 'THEMEGUARD', 'SETATREFEXPR'].includes(name) ||
			(name === 'SETATREF' && first.kind === 'reference')
		)
			return selected(first, from, pattern);
		if (name === 'IF' && args.length === 3)
			return selected(args[number(filled(first, from)).value ? 1 : 2]!, from, pattern);
		// Only the pattern cell's result of 254 identifies a THEMEVAL default.
		if (
			pattern &&
			name === 'THEMEVAL' &&
			fallback &&
			args.length === 2 &&
			Number(from.cell.value) === 254
		)
			return selected(fallback, from, true);
		const test = ['ISERROR', 'ISERR', 'ISERRNA', 'ISERRVALUE'].includes(name);
		if (!test && name !== 'IFERROR') return node;
		if (args.length !== (test ? 1 : 2)) return formulaFailure('arity', 'Invalid guard arguments');
		if (name === 'ISERRVALUE' && first.kind !== 'reference')
			return formulaFailure('unsupported', 'ISERRVALUE requires a direct cell reference');
		let result: VisioFormulaAst | undefined;
		let code: string | undefined;
		try {
			const primary = selected(first, from, !test && pattern);
			if (primary.kind !== 'reference') result = checked(primary, from);
			else {
				// A direct test reads E. In arithmetic Visio reads V, even on a failed cell.
				if (booleanLiteral(primary.reference) === undefined)
					code = savedError(find(primary.reference, from)?.cell.error);
				if (!code) result = test ? filled(primary, from) : primary;
			}
		} catch (error) {
			if (!(error instanceof VisioFormulaError && (error.code === 'value' || error.code === 'na')))
				throw error;
			code = error.code;
		}
		if (name === 'ISERRVALUE') return logical(code === 'saved-value-error');
		if (name === 'ISERRNA') return logical(code === 'na');
		if (test) return logical(code !== undefined && (name === 'ISERROR' || code !== 'na'));
		return result ?? selected(fallback!, from, pattern);
	};
	const follow = (from: Found | undefined, steps: number): string | undefined => {
		const { formula, inheritedFormula } = from?.cell ?? {};
		const source = formula === 'Inh' ? inheritedFormula : formula;
		return source && steps < MAX_STEPS
			? nameIn(parseVisioFormula(source, { qualified: true }), from!, steps + 1)
			: undefined;
	};
	const nameIn = (source: VisioFormulaAst, from: Found, steps: number): string | undefined => {
		const node = selected(source, from, true);
		if (node.kind === 'reference') return follow(find(node.reference, from), steps);
		if (node.kind !== 'call' || node.name !== 'USE' || !node.args[0]) return undefined;
		return textOf(filled(node.args[0], from));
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
