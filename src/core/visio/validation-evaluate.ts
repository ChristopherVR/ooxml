import { visioFormulaCachedValue, VisioFormulaError } from './formula';
import type { VisioFormulaAst, VisioFormulaReference } from './formula';
import { evaluateVisioFormula } from './formula-evaluate';
import { binaryOperator } from './formula-operators';
import { evaluateFormulaText } from './formula-text-functions';
import type { Cell } from './sheet';
import type { RulePage, RuleScope, RuleShape } from './validation-scope';
import { evaluateRuleFunction } from './validation-functions';
import { parseRule, parsingSteps, type ParsedRule } from './validation-parse';
import {
	compare,
	errorValue,
	operand,
	RuleErrorValue,
	ruleBoolean,
	ruleNumber,
	ruleText,
	RuleUnproven,
	textOperand,
	truth,
	unproven,
	type RuleValue,
} from './validation-values';

/** Steps of one expression on one shape, as for every other ShapeSheet formula. */
const MAX_EXPRESSION_STEPS = 8192;
const MAX_DEPTH = 64;
/** Filters inside filters (FILTERSET in a FILTERSET string). */
const MAX_FILTER_DEPTH = 8;
/** Text a function may read or build; `formula-evaluate.ts` allows formulas this long. */
const MAX_TEXT = 8192;

export type RuleTarget =
	| { kind: 'shape'; shape: RuleShape; page: RulePage }
	| { kind: 'page'; page: RulePage }
	| { kind: 'document' };

/** Work all rules and shapes of one check share. */
export class RuleBudget {
	constructor(private steps: number) {}
	spend(steps: number): void {
		if ((this.steps -= steps) < 0) throw new RuleUnproven('limit');
	}
}

/** Functions `formula-evaluate.ts` computes from numbers alone. */
const NUMERIC = new Set(
	(
		'ABS INT ROUND MIN MAX MODULUS SUM SQRT PI PAGECOUNT PAGENUMBER SIGN INTUP TRUNC CEILING ' +
		'FLOOR POW LN LOG10 SIN COS TAN ASIN ACOS ATAN ATAN2 SINH COSH TANH DEG RAD ANG360 ' +
		'BITAND BITOR BITXOR BITNOT'
	).split(' '),
);
/** Functions that read text, with the places of their text arguments; the others are numbers. */
const TEXT: ReadonlyMap<string, readonly number[]> = new Map([
	['LEFT', [0]],
	['RIGHT', [0]],
	['MID', [0]],
	['UPPER', [0]],
	['LOWER', [0]],
	['TRIM', [0]],
	['INDEX', [1, 2, 3]],
	['SUBSTITUTE', [0, 1, 2]],
	['REPLACE', [0, 3]],
	['CHAR', []],
	['LEN', [0]],
	['FIND', [0, 1]],
	['STRSAME', [0, 1]],
	['LOOKUP', [0, 1]],
]);
const TEXT_NUMBER = new Set(['LEN', 'FIND', 'STRSAME', 'LOOKUP']);
/** Functions whose last arguments may be left empty (`INDEX(1,"a;b",,"none")`), from which place. */
const EMPTY_FROM: ReadonlyMap<string, number> = new Map([
	['FIND', 2],
	['INDEX', 2],
	['SUBSTITUTE', 3],
]);
/**
 * Functions [MS-VSDX] gives an error value for an argument out of their range: the logarithm of
 * zero, the arcsine of 2, a multiple of the other sign, text that is not found, occurrence zero.
 */
const RANGE_ERRORS = new Set('LN LOG10 ASIN ACOS CEILING FLOOR FIND SUBSTITUTE'.split(' '));
/**
 * Powers Microsoft's references disagree on: for zero to the power zero or less the ShapeSheet
 * reference has 0 and [MS-VSDX] an error, and only the first excludes two negative numbers.
 */
const unclearPower = (base: number, exponent: number) =>
	base === 0 ? exponent <= 0 : base < 0 && exponent < 0;
/** Their result depends on how letters change case outside ASCII. */
const CASE = new Set(['UPPER', 'LOWER', 'LOOKUP']);
/**
 * Colours are indexes, RGB or theme values by turns. Visio compares an index by its number
 * (`LineColor=0`); what an RGB or theme colour equals was not seen.
 */
const COLOR_CELL = /colou?r|foregnd|bkgnd/;
const COLOR_INDEX = /^\d{1,2}$/;
/** Some cells change by themselves. */
const VOLATILE = /\b(?:NOW|TODAY|RAND\w*|DOCLASTSAVE|DOCLASTPRINT|DOCLASTEDIT)\s*\(/i;

const noReference = () => unproven('a cell');

/**
 * Evaluates RuleFilter and RuleTest expressions. Everything outside the recorded behaviour throws
 * {@link RuleUnproven}, which is never a result: a rule that meets it is not checked.
 */
export class RuleEvaluator {
	#steps = 0;
	readonly #parsed = new Map<string, ParsedRule>();
	readonly filtered = new WeakMap<readonly RuleShape[], Map<string, readonly RuleShape[]>>();
	constructor(
		readonly scope: RuleScope,
		readonly budget: RuleBudget,
		/** MASTERNAME of a shape. */
		readonly masterName: (shape: RuleShape) => string,
	) {}

	/** Whether an expression is true for a target. One that ends in an error is not. */
	condition(source: string, target: RuleTarget, filterDepth = 0): boolean {
		if (filterDepth > MAX_FILTER_DEPTH) throw new RuleUnproven('limit');
		const outer = this.#steps;
		this.#steps = 0;
		try {
			const { ast, named, references } = this.#parse(source);
			for (const name of named) {
				this.tick();
				if (target.kind !== 'shape') return unproven(name);
				// Not even a branch that is never reached may name a row the shape does not have.
				if (!target.shape.cells.has(name)) {
					if (target.shape.unnamedRows || !this.scope.cellsComplete) return unproven(name);
					return false;
				}
			}
			// A cell that cannot be read may not exist, which would also make the formula invalid.
			for (const reference of references) {
				this.tick();
				if (!this.#cell(reference, target)) return this.#missing(reference);
			}
			return truth(this.evaluate(ast, target, filterDepth));
		} catch (error) {
			if (error instanceof RuleErrorValue) return false;
			throw error;
		} finally {
			this.#steps = outer;
		}
	}

	/** Each expression is read once, at a cost that also bounds how many of them are kept. */
	#parse(source: string): ParsedRule {
		let result = this.#parsed.get(source);
		if (!result) {
			this.budget.spend(parsingSteps(source));
			this.#parsed.set(source, (result = parseRule(source)));
		}
		return result;
	}

	tick(steps = 1): void {
		if ((this.#steps += steps) > MAX_EXPRESSION_STEPS) throw new RuleUnproven('limit');
		this.budget.spend(steps);
	}

	evaluate(node: VisioFormulaAst, target: RuleTarget, filterDepth: number, depth = 0): RuleValue {
		this.tick();
		if (depth > MAX_DEPTH) throw new RuleUnproven('limit');
		const read = (child: VisioFormulaAst) => this.evaluate(child, target, filterDepth, depth + 1);
		if (node.kind === 'number')
			return { kind: 'number', value: node.value, unit: node.unit, plain: true };
		if (node.kind === 'string')
			return node.omitted ? unproven('an omitted argument') : ruleText(node.value);
		if (node.kind === 'reference') return this.#reference(node.reference, target);
		if (node.kind === 'unary') {
			const value = operand(read(node.operand));
			return node.operator === '-' ? { ...value, value: -value.value } : value;
		}
		if (node.kind === 'binary') {
			const left = read(node.left),
				right = read(node.right);
			if (node.operator === '&') {
				const texts = [textOperand(left), textOperand(right)];
				if (texts.includes(undefined)) return unproven('text');
				return this.#text(texts.join(''));
			}
			if (!'+-*/^'.includes(node.operator)) return ruleBoolean(compare(node.operator, left, right));
			const [a, b] = [operand(left), operand(right)];
			if (node.operator === '/' && b.value === 0) return errorValue();
			if (node.operator === '^' && unclearPower(a.value, b.value)) return unproven('a power');
			return {
				kind: 'number',
				...this.#formula(() => binaryOperator(node.operator, a, b)),
				plain: true,
			};
		}
		return this.#call(node.name, node.args, target, filterDepth, read);
	}

	#call(
		name: string,
		args: readonly VisioFormulaAst[],
		target: RuleTarget,
		filterDepth: number,
		read: (node: VisioFormulaAst) => RuleValue,
	): RuleValue {
		if (name === 'AND' || name === 'OR') {
			// Left to right, and no further than needed: OR(TRUE, 1/0) is true.
			for (const argument of args)
				if (truth(read(argument)) === (name === 'OR')) return ruleBoolean(name === 'OR');
			return ruleBoolean(name === 'AND');
		}
		if (name === 'NOT') {
			return ruleBoolean(!truth(read(args[0]!)));
		}
		if (name === 'IF') {
			return read(args[truth(read(args[0]!)) ? 1 : 2]!);
		}
		if (name === 'ISERROR' || name === 'IFERROR') {
			const first = args[0]!;
			try {
				// A cell saved with an error is one; a calculation with it still uses the last value.
				const value =
					first.kind === 'reference' && this.#cell(first.reference, target)?.error !== undefined
						? errorValue()
						: read(first);
				return name === 'ISERROR' ? ruleBoolean(false) : value;
			} catch (error) {
				if (!(error instanceof RuleErrorValue)) throw error;
				return name === 'ISERROR' ? ruleBoolean(true) : read(args[1]!);
			}
		}
		const own = evaluateRuleFunction(this, name, args, target, filterDepth, read);
		if (own) return own;
		const textPlaces = TEXT.get(name);
		if (!NUMERIC.has(name) && !textPlaces) return unproven(name);
		const emptyFrom = EMPTY_FROM.get(name) ?? args.length;
		const empty = args.map(
			(argument, index) =>
				index >= emptyFrom && argument.kind === 'string' && argument.omitted === true,
		);
		const values = args.map((argument, index) => {
			if (empty[index]) return ruleText('');
			try {
				return read(argument);
			} catch (error) {
				// What INDEX gives for an item that is not there: an error in it counts only then.
				if (name === 'INDEX' && index === 3 && error instanceof RuleErrorValue)
					return unproven('INDEX with an error');
				throw error;
			}
		});
		if (name === 'STRSAME') {
			const known = this.#sameText(values);
			if (known !== undefined) return ruleBoolean(known);
		}
		// Trimmed text that is not blank is still not blank.
		if (name === 'TRIM' && values[0]!.kind === 'text' && values[0]!.text === undefined)
			return values[0]!;
		const call: VisioFormulaAst = {
			kind: 'call',
			name,
			args: values.map((value, index): VisioFormulaAst => {
				if (empty[index]) return args[index]!;
				if (textPlaces?.includes(index))
					return { kind: 'string', value: textOperand(value) ?? unproven('text') };
				return value.kind === 'number'
					? { kind: 'number', value: value.value, unit: value.unit }
					: unproven(`${name} of text`);
			}),
		};
		const texts = call.args.flatMap((argument) =>
			argument.kind === 'string' ? [argument.value] : [],
		);
		const length = texts.reduce((sum, text) => sum + text.length, 0);
		// One replacement may otherwise multiply the length of its text.
		if (length > MAX_TEXT || (name === 'SUBSTITUTE' && length * length > 16 * MAX_TEXT))
			throw new RuleUnproven('limit', name);
		this.tick(1 + (length >> 5));
		if (
			(CASE.has(name) || (name === 'STRSAME' && args.length > 2)) &&
			texts.some((text) => /\P{ASCII}/u.test(text))
		)
			return unproven(`${name} of letters outside ASCII`);
		if (name === 'POW') {
			const [base, exponent] = call.args;
			if (
				base?.kind === 'number' &&
				exponent?.kind === 'number' &&
				unclearPower(base.value, exponent.value)
			)
				return unproven('a power');
		}
		const rangeError =
			RANGE_ERRORS.has(name) &&
			values.every((value) => value.kind !== 'number' || value.unit === 'scalar');
		const limits = {
			pageCount: this.scope.pages.length,
			...(target.kind === 'document' ? {} : { pageNumber: target.page.number }),
		};
		if (!TEXT_NUMBER.has(name) && textPlaces)
			return this.#text(
				this.#formula(
					() =>
						evaluateFormulaText(call, {
							number: (child) => evaluateVisioFormula(child, noReference),
							tick: () => this.tick(),
							reserveRepeatedText: () => unproven(name),
						}),
					rangeError,
				),
			);
		return {
			kind: 'number',
			...this.#formula(
				() => evaluateVisioFormula(call, noReference, { ...limits, onStep: () => this.tick() }),
				rangeError,
			),
			plain: true,
		};
	}

	/** STRSAME where one text is known only not to be blank, or where only empty text is compared. */
	#sameText(values: readonly RuleValue[]): boolean | undefined {
		// A third argument of FALSE was not seen to keep the case apart.
		if (values.length === 3 && !truth(values[2]!)) return unproven('STRSAME');
		const texts = values.slice(0, 2).map(textOperand);
		if (!texts.includes(undefined)) return undefined;
		return texts.some((text) => text?.trim() === '') ? false : unproven('text');
	}

	#text(text: string): RuleValue {
		if (text.length > MAX_TEXT) throw new RuleUnproven('limit');
		this.tick(text.length >> 5);
		return ruleText(text);
	}

	/**
	 * A result of the shared formula evaluator. Whatever it refuses is unproven, and an error value
	 * only for a value that `rangeError` says is documented to give one.
	 */
	#formula<T>(run: () => T, rangeError = false): T {
		try {
			return run();
		} catch (error) {
			if (rangeError && error instanceof VisioFormulaError && error.code === 'value')
				return errorValue();
			if (error instanceof VisioFormulaError) return unproven(error.message);
			throw error;
		}
	}

	#cell(reference: VisioFormulaReference, target: RuleTarget): Cell | undefined {
		const { shapeId, sheet, page, cell } = reference;
		const name = cell.toLowerCase();
		if (target.kind === 'document' || page !== undefined || sheet === 'doc') return unproven(cell);
		const cells =
			shapeId !== undefined
				? target.page.shapes.get(shapeId)?.cells
				: sheet === 'page' || target.kind === 'page'
					? target.page.cells
					: target.shape.cells;
		return cells?.get(name);
	}

	#missing(reference: VisioFormulaReference): never {
		if (!this.scope.cellsComplete) throw new RuleUnproven('limit');
		return unproven(reference.cell);
	}

	#reference(reference: VisioFormulaReference, target: RuleTarget): RuleValue {
		const name = reference.cell.toLowerCase();
		if (reference.shapeId === undefined && !reference.sheet && /^(?:true|false)$/.test(name))
			return ruleBoolean(name === 'true');
		const cell = this.#cell(reference, target);
		if (!cell) return this.#missing(reference);
		if (cell.error !== undefined || cell.value === undefined) return unproven(reference.cell);
		if (COLOR_CELL.test(name) && !COLOR_INDEX.test(cell.value)) return unproven(reference.cell);
		if (cell.formula && VOLATILE.test(cell.formula)) return unproven(reference.cell);
		if (cell.unit === 'STR') {
			if (cell.value.length > MAX_TEXT) throw new RuleUnproven('limit');
			return ruleText(cell.value);
		}
		const { value, unit } = this.#formula(() => visioFormulaCachedValue(cell.value!, cell.unit));
		return unit === 'scalar' ? ruleNumber(value) : { kind: 'number', value, unit };
	}
}
