import { describe, expect, it } from 'vitest';
import {
	analyzeVisioFormula,
	evaluateVisioFormula,
	parseVisioFormula,
	VisioFormulaError,
	visioFormulaCachedValue,
} from './formula';
import type { VisioFormulaReference, VisioFormulaValue } from './formula';

const length = (value: number): VisioFormulaValue => ({ value, unit: 'length' });
const scalar = (value: number): VisioFormulaValue => ({ value, unit: 'scalar' });
const resolve = (ref: VisioFormulaReference): VisioFormulaValue => {
	const values: Record<string, VisioFormulaValue> = {
		Width: length(6),
		Height: length(4),
		'Geometry1.X1': length(3),
		'5!Width': length(8),
	};
	const key = ref.shapeId ? `${ref.shapeId}!${ref.cell}` : ref.cell;
	if (!values[key]) throw new VisioFormulaError('reference', `Unknown cell ${key}`);
	return values[key];
};
describe('bounded Visio ShapeSheet formulas', () => {
	it('evaluates common dimensional geometry and same-sheet references', () => {
		expect(evaluateVisioFormula('GUARD(Width*0.5)', resolve)).toEqual(length(3));
		expect(evaluateVisioFormula('Geometry1.X1+Height/2', resolve)).toEqual(length(5));
		expect(evaluateVisioFormula('Sheet.5!Width/Width', resolve)).toEqual(scalar(8 / 6));
		expect(evaluateVisioFormula('IF(Width>0,Height/2,Width)', resolve)).toEqual(length(2));
	});
	it('models HASCATEGORY only with a proven local list and follows its implicit cell dependency', () => {
		const formula = 'HASCATEGORY("Zone"&INT(Width/(1IN)))';
		expect(analyzeVisioFormula(formula).unsupportedFunctions).toEqual(['HASCATEGORY']);
		const limits = { shapeCategories: ['Zone6', 'Valve'] };
		const supported = analyzeVisioFormula(formula, limits);
		expect(supported.unsupportedFunctions).toEqual([]);
		expect(supported.references).toEqual(
			expect.arrayContaining([{ cell: 'Width' }, { cell: 'User.msvShapeCategories' }]),
		);
		expect(evaluateVisioFormula(formula, resolve, limits)).toEqual(scalar(1));
		expect(evaluateVisioFormula('HASCATEGORY("valve")', resolve, limits)).toEqual(scalar(0));
		expect(() => evaluateVisioFormula('HASCATEGORY("Valve;Zone6")', resolve, limits)).toThrow(
			/one unpadded ASCII category/,
		);
		expect(() => evaluateVisioFormula('HASCATEGORY(" Valve")', resolve, limits)).toThrow(
			/one unpadded ASCII category/,
		);
	});
	it('records references from every IF branch without eagerly evaluating the unused branch', () => {
		const analysis = analyzeVisioFormula('IF(Width>0,Height,Sheet.5!Width)');
		expect(analysis.references).toHaveLength(3);
		expect(analysis.references).toContainEqual({ shapeId: '5', cell: 'Width' });
		expect(evaluateVisioFormula('IF(1,Width,Missing)', resolve)).toEqual(length(6));
	});
	it('uses internal cache units and converts explicit literals', () => {
		// The scales of a page Visio makes in inches.
		expect(visioFormulaCachedValue('1', 'IN_F')).toEqual(length(1));
		expect(visioFormulaCachedValue('1', 'MM')).toEqual(length(1));
		expect(visioFormulaCachedValue('1', 'DP')).toEqual(length(1));
		expect(visioFormulaCachedValue('1', 'DT')).toEqual(length(1));
		expect(visioFormulaCachedValue('1', 'DA')).toEqual({ value: 1, unit: 'angle' });
		expect(evaluateVisioFormula('25.4 mm + 1 in', resolve)).toEqual(length(2));
		expect(evaluateVisioFormula('180 deg', resolve)).toEqual({ value: Math.PI, unit: 'angle' });
	});
	it('implements documented ATAN2 y,x and SIGN fuzz', () => {
		expect(evaluateVisioFormula('ATAN2(1,0)', resolve)).toEqual({
			value: Math.PI / 2,
			unit: 'angle',
		});
		expect(evaluateVisioFormula('SIGN(0.0000000005)', resolve)).toEqual(scalar(0));
		expect(evaluateVisioFormula('SIGN(-0.000000002)', resolve)).toEqual(scalar(-1));
		expect(evaluateVisioFormula('SIGN(0.01,0.1)', resolve)).toEqual(scalar(0));
	});
	it.each([
		['SIGN(3,-3)', 0],
		['SIGN(-3,-3)', 0],
		['SIGN(4,-3)', 1],
		['SIGN(-4,-3)', -1],
		['SIGN(0,-3)', 0],
		['SIGN(1E-12,0)', 1],
		['SIGN(Width/(1IN),-6)', 0],
		['SIGN(Width/(1IN),-4)', 1],
	])('matches native SIGN fuzz magnitude for %s', (formula, expected) => {
		expect(evaluateVisioFormula(formula, resolve)).toEqual(scalar(expected));
	});
	it('does not widen SIGN fuzz support to dimensional values', () => {
		expect(() => evaluateVisioFormula('SIGN(Width,-3IN)', resolve)).toThrow(/SIGN fuzz/);
		expect(() => evaluateVisioFormula('SIGN(Width,-3)', resolve)).toThrow(/SIGN fuzz/);
		expect(() => evaluateVisioFormula('SIGN(Width,-3DEG)', resolve)).toThrow(/SIGN fuzz/);
	});
	it('complements the low 16 bits after truncating native scalar BITNOT inputs', () => {
		const cases = [
			['BITNOT(6)', 65529],
			['BITNOT(0)', 65535],
			['BITNOT(65535)', 0],
			['BITNOT(65537)', 65534],
			['BITNOT(5.9999999999)', 65530],
			['BITNOT(-5.9999999999)', 4],
			['BITNOT(-1)', 0],
			['BITNOT(-0.5)', 65535],
			['BITAND(BITNOT(6),15)', 9],
		] as const;
		for (const [formula, result] of cases)
			expect(evaluateVisioFormula(formula, resolve)).toEqual(scalar(result));
		expect(analyzeVisioFormula('BITNOT(Width/1IN)').unsupportedFunctions).toEqual([]);
		expect(() => evaluateVisioFormula('BITNOT(2,3)', resolve)).toThrow(/argument count/);
		expect(() => evaluateVisioFormula('BITNOT(Width)', resolve)).toThrow(/scalar bitmask/);
		expect(() => evaluateVisioFormula('BITNOT(2147483648)', resolve)).toThrow(/32-bit/);
	});
	it('honors precedence, exponent association, unary signs, and scientific notation', () => {
		expect(evaluateVisioFormula('=2+3*4', resolve)).toEqual(scalar(14));
		expect(evaluateVisioFormula('2^3^2', resolve)).toEqual(scalar(64));
		expect(evaluateVisioFormula('-2^2', resolve)).toEqual(scalar(4));
		expect(evaluateVisioFormula('1e-3+2E-3', resolve)).toEqual(scalar(0.003));
	});
	it('takes a sign before ^, and ^ from the left, as Visio 16 does', () => {
		// Read through Visio's COM API from a User cell of a 2 in by 0.5 in shape.
		const shape = (ref: VisioFormulaReference) => length(ref.cell === 'Width' ? 2 : 0.5);
		for (const [formula, result] of [
			['2^-1', 0.5],
			['-(2)^2', 4],
			['-(2^2)', -4],
			['2^(3^2)', 512],
			['2*-3^2', 18],
			['-2*3^2', -18],
			['1-2^2', -3],
			['1--2^2', -3],
			['2^-1^2', 0.25],
			['-2^-2^2', 0.0625],
			['-2^2^3', 64],
			['4^-1/2', 0.125],
			['-Width^2', 4],
			['-(Width^2)', -4],
			['-Width^2/Width', 2],
			['SQRT(-Width^2)', 2],
		] as const)
			expect(evaluateVisioFormula(formula, shape).value, formula).toBe(result);
	});
	it('compares by size before it compares for equality, as Visio 16 does', () => {
		// Results of these formulas in a User cell of a 2 in wide shape, read through Visio's COM API.
		for (const [formula, result] of [
			['1=Width>1 in', 1],
			['(1=2)>1', 0],
			['1=2<3', 1],
			['3>2=1', 1],
			['2=2>1', 0],
			['0<>1<2', 1],
			['0<>1=0', 0],
			['1=2=0', 1],
			['3>2>1', 0],
			['2+3=5', 1],
		] as const)
			expect(evaluateVisioFormula(formula, resolve), formula).toEqual(scalar(result));
	});
	it('analyzes unsupported static calls and flags redirection/dynamic references', () => {
		const analysis = analyzeVisioFormula('GUARD(LOG(Width,Height))');
		expect(analysis.guarded).toBe(true);
		expect(analysis.unsupportedFunctions).toEqual(['LOG']);
		expect(analysis.references).toHaveLength(2);
		expect(analysis.dynamic).toBe(false);
		expect(analyzeVisioFormula('SETATREF(Width)').dynamic).toBe(true);
		expect(analyzeVisioFormula('INDIRECT(Width)').dynamic).toBe(true);
		expect(analyzeVisioFormula('UNKNOWN(Width)').dynamic).toBe(true);
		expect(() => evaluateVisioFormula('LOG(Width,Height)', resolve)).toThrow(
			/Unsupported function/,
		);
	});
	it('rejects unknown references rather than using stale cached inputs', () => {
		expect(() => evaluateVisioFormula('Missing+1', resolve)).toThrow(/Unknown cell/);
	});
	it.each(['FONT', 'FONTTOID'])(
		'tracks explicit %s inputs without guessing system font identifiers',
		(name) => {
			expect(analyzeVisioFormula(`${name}("Arial")`)).toMatchObject({
				references: [],
				dynamic: false,
				opaque: false,
				unsupportedFunctions: [name],
			});
			expect(analyzeVisioFormula(`${name}(Sheet.5!User.FontName)`).references).toEqual([
				{ shapeId: '5', cell: 'User.FontName' },
			]);
			expect(analyzeVisioFormula(`${name}(INDIRECT("User.FontName"))`).opaque).toBe(true);
			expect(() => evaluateVisioFormula(`${name}("Arial")`, resolve)).toThrow(
				/Unsupported function/,
			);
		},
	);
	it('records implicit theme selectors without pretending theme evaluation is supported', () => {
		const themed = analyzeVisioFormula('THEMEGUARD(THEMEVAL("LineColor"))');
		expect(themed.dynamic).toBe(false);
		expect(themed.guarded).toBe(false);
		expect(themed.references).toContainEqual({ cell: 'QuickStyleLineColor' });
		expect(themed.references).toContainEqual({ cell: 'ColorSchemeIndex' });
		expect(analyzeVisioFormula('ISTHEMED()').references).toEqual([{ cell: 'ColorSchemeIndex' }]);
		expect(analyzeVisioFormula('THEMEVAL(Width)').references).toContainEqual({ cell: 'Width' });
		expect(() => evaluateVisioFormula('THEMEVAL()', resolve)).toThrow(/Unsupported function/);
		expect(analyzeVisioFormula('BITAND(Width,2)').references).toEqual([{ cell: 'Width' }]);
	});
	it('rejects dimensions, division by zero, nonfinite results and invalid arity', () => {
		for (const formula of [
			'Width+1 rad',
			'Width*Height*Width',
			'1/0',
			'1e309',
			'SQRT(-1)',
			'IF(1,2)',
			'GUARD(1,2)',
			'SIN(Width)',
		]) {
			expect(() => evaluateVisioFormula(formula, resolve), formula).toThrow(VisioFormulaError);
		}
		expect(() => visioFormulaCachedValue('NaN')).toThrow(VisioFormulaError);
		expect(() => visioFormulaCachedValue('1', 'unsupported')).toThrow(/unit/);
	});
	it('rejects script fragments and unsupported syntax while analyzing literal strings', () => {
		for (const formula of [
			'globalThis.process.exit()',
			'Width;Height',
			'new Function(1)',
			'Width[0]',
			'Width&&Height',
		]) {
			expect(() => parseVisioFormula(formula), formula).toThrow(VisioFormulaError);
		}
		expect(analyzeVisioFormula('RGB(255,0,0)').dynamic).toBe(false);
		expect(analyzeVisioFormula('IF(0,"Sheet.5!Width",Width)').references).toEqual([
			{ cell: 'Width' },
		]);
		expect(() => evaluateVisioFormula('"Width"', resolve)).toThrow(/String results/);
		expect(() => parseVisioFormula('"unterminated')).toThrow(/Unterminated/);
		expect(parseVisioFormula('"quoted ""value"""')).toEqual({
			kind: 'string',
			value: 'quoted "value"',
		});
	});
	it('enforces length, node, recursion and evaluation step budgets', () => {
		expect(() => parseVisioFormula('1'.repeat(8193))).toThrow(/length limit/);
		expect(() => parseVisioFormula('1+2+3', { maxNodes: 4 })).toThrow(/AST limit/);
		expect(() => parseVisioFormula('('.repeat(70) + '1' + ')'.repeat(70))).toThrow(/depth limit/);
		expect(() => evaluateVisioFormula('1+2', resolve, { maxSteps: 2 })).toThrow(/evaluation limit/);
		expect(() => parseVisioFormula('1', { maxNodes: Infinity })).toThrow(/limit/);
		const deep = Array(80).fill('1').join('+');
		expect(() => analyzeVisioFormula(deep)).toThrow(/analysis limit/);
	});
	it('isolates cached analysis flags and still enforces custom limits on cached formulas', () => {
		const indirect = 'INDIRECT("Sheet.5!Width")';
		const strict = analyzeVisioFormula(indirect);
		const literal = analyzeVisioFormula(indirect, { literalIndirect: true });
		expect(strict.dynamic).toBe(true);
		expect(strict.references).toEqual([]);
		expect(literal.dynamic).toBe(false);
		expect(literal.references).toEqual([{ shapeId: '5', cell: 'Width' }]);
		const shapeText = 'SHAPETEXT(TheText)';
		expect(analyzeVisioFormula(shapeText).dynamic).toBe(true);
		expect(analyzeVisioFormula(shapeText, { shapeTextReads: true }).dynamic).toBe(false);
		// Warm the default cache, then verify tighter explicit limits are still enforced.
		const expr = 'Width+Height+1+2';
		const ast = parseVisioFormula(expr);
		expect(ast.kind).toBe('binary');
		expect(() => parseVisioFormula(expr, { maxNodes: 3 })).toThrow(/AST limit/);
		expect(() => parseVisioFormula(expr, { maxLength: 4 })).toThrow(/length limit/);
		expect(() => analyzeVisioFormula(expr, { maxNodes: 3 })).toThrow(/AST limit/);
		expect(() => analyzeVisioFormula(ast, { maxNodes: 3 })).toThrow(/analysis limit/);
		// Verify sticky tokenizer handles omitted args, percentages, GUIDs and two-char operators.
		expect(parseVisioFormula('SETATREF(User.X,,1)')).toMatchObject({
			kind: 'call',
			name: 'SETATREF',
			args: [
				{ kind: 'reference', reference: { cell: 'User.X' } },
				{ kind: 'string', value: '' },
				{ kind: 'number', value: 1 },
			],
		});
		expect(parseVisioFormula('50%')).toEqual({
			kind: 'number',
			value: 0.5,
			unit: 'scalar',
			percent: true,
		});
		expect(parseVisioFormula('USE({12345678-1234-1234-1234-1234567890AB})')).toMatchObject({
			kind: 'call',
			name: 'USE',
			args: [{ kind: 'string', value: '{12345678-1234-1234-1234-1234567890AB}' }],
		});
		expect(parseVisioFormula('1<=2')).toMatchObject({ kind: 'binary', operator: '<=' });
		expect(parseVisioFormula('1<>2')).toMatchObject({ kind: 'binary', operator: '<>' });
		expect(parseVisioFormula('1!=2')).toMatchObject({ kind: 'binary', operator: '!=' });
	});
});
