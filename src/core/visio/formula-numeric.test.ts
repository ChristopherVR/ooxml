import { describe, expect, it } from 'vitest';
import { analyzeVisioFormula, evaluateVisioFormula, VisioFormulaError } from './formula';
import type { VisioFormulaValue } from './formula';

const resolve = ({ cell }: { cell: string }): VisioFormulaValue => {
	const values: Record<string, VisioFormulaValue> = {
		Width: { value: 3, unit: 'length' },
		Height: { value: 4, unit: 'length' },
		Angle: { value: Math.PI, unit: 'angle' },
		Mask: { value: 12, unit: 'scalar' },
	};
	if (!Object.hasOwn(values, cell)) throw new VisioFormulaError('reference', 'Unknown cell');
	return values[cell]!;
};
describe('bounded numeric ShapeSheet extension', () => {
	it('distinguishes unavailable, known value and evaluator failures in error guards', () => {
		for (const [source, expected] of [
			['ISERRNA(NA())', 1],
			['ISERRNA(1/0)', 0],
			['ISERRNA(0)', 0],
			['ISERR(NA())', 0],
			['ISERR(1/0)', 1],
			['ISERR(0)', 0],
			['ISERROR(NA())', 1],
			['IFERROR(NA(),7)', 7],
			['IFERROR(9,Missing)', 9],
		] as const)
			expect(evaluateVisioFormula(source, resolve)).toEqual({ value: expected, unit: 'scalar' });
		expect(() => evaluateVisioFormula('NA()', resolve)).toThrow(
			expect.objectContaining({ code: 'na' }),
		);
		expect(() => evaluateVisioFormula('ISERRNA(Missing)', resolve)).toThrow(/Unknown cell/);
		expect(() => evaluateVisioFormula('ISERR(Away())', resolve)).toThrow(/Unsupported function/);
		expect(() => evaluateVisioFormula('ISERROR(NA(9))', resolve)).toThrow(/argument count/);
		expect(() => evaluateVisioFormula('IFERROR(NA(),7)', resolve, { maxSteps: 1 })).toThrow(
			/limit/,
		);
	});

	it('recognizes only proven value errors at direct cell references', () => {
		const read = (reference: { cell: string }): VisioFormulaValue => {
			const code = new Map([
				['WrongType', 'saved-value-error'],
				['Divided', 'saved-cell-error'],
				['Unavailable', 'na'],
				['Uncertain', 'value'],
			]).get(reference.cell);
			if (code) throw new VisioFormulaError(code, reference.cell);
			return resolve(reference);
		};
		for (const [source, value] of [
			['ISERRVALUE(WrongType)', 1],
			['ISERRVALUE(Divided)', 0],
			['ISERRVALUE(Unavailable)', 0],
			['ISERRVALUE(Width)', 0],
			['ISERR(WrongType)', 1],
			['IFERROR(WrongType,7)', 7],
		] as const)
			expect(evaluateVisioFormula(source, read)).toEqual({ value, unit: 'scalar' });
		for (const [source, code] of [
			['ISERRVALUE(1/0)', 'unsupported'],
			['ISERRVALUE(Uncertain)', 'unsupported'],
			['ISERRVALUE(Missing)', 'reference'],
			['ISERRVALUE()', 'arity'],
		] as const)
			expect(() => evaluateVisioFormula(source, read)).toThrow(expect.objectContaining({ code }));
		const analysis = analyzeVisioFormula('IF(ISERRVALUE(User.WrongType),Height,Width)');
		expect(analysis.unsupportedFunctions).toEqual([]);
		expect(analysis.references.map((ref) => ref.cell).sort()).toEqual([
			'Height',
			'User.WrongType',
			'Width',
		]);
	});

	it('evaluates logical expressions and retains dependencies from all branches', () => {
		for (const [source, expected] of [
			['AND(1,2,-1)', 1],
			['AND(1,0)', 0],
			['OR(0,-2)', 1],
			['NOT(0)', 1],
			['NOT(Width)', 0],
		] as const)
			expect(evaluateVisioFormula(source, resolve)).toEqual({ value: expected, unit: 'scalar' });
		const analysis = analyzeVisioFormula('IF(AND(Width>0,NOT(Mask)),Height,Width)');
		expect(analysis.unsupportedFunctions).toEqual([]);
		expect(analysis.references.map((ref) => ref.cell).sort()).toEqual(['Height', 'Mask', 'Width']);
		// Eager logical argument evaluation must not hide missing inputs or errors.
		expect(() => evaluateVisioFormula('AND(0,Missing)', resolve)).toThrow(/Unknown cell/);
		expect(() => evaluateVisioFormula('OR(1,1/0)', resolve)).toThrow(/Division by zero/);
	});
	it('matches native 16-bit masks for signed, fractional and overflowing scalar inputs', () => {
		for (const [source, expected] of [
			['BITAND(12,6)', 4],
			['BITOR(12,6)', 14],
			['BITXOR(12,6)', 10],
			['BITAND(65535,32768)', 32768],
			['BITXOR(65535,65535)', 0],
			['BITAND(-1,15)', 15],
			['BITAND(5.9,6.9)', 4],
			['BITAND(5.9999999999,7)', 5],
			['BITOR(-5.9,6.9)', 65535],
			['BITOR(65536,1)', 1],
			['BITXOR(5,-0.5)', 5],
			['BITXOR(2147483647,0)', 65535],
		] as const)
			expect(evaluateVisioFormula(source, resolve)).toEqual({ value: expected, unit: 'scalar' });
		for (const source of [
			'BITAND(2147483648,1)',
			'BITOR(0,-2147483649)',
			'BITAND(Width,1)',
			'BITAND("12",6)',
			'BITAND(1)',
			'NOT(1,2)',
			'AND()',
		])
			expect(() => evaluateVisioFormula(source, resolve), source).toThrow(VisioFormulaError);
	});
	it('matches Microsoft MODULUS divisor-sign examples and preserves dimensions', () => {
		for (const [source, expected] of [
			['MODULUS(5,1.4)', 0.8],
			['MODULUS(5,-1.4)', -0.6],
			['MODULUS(-5,1.4)', 0.6],
			['MODULUS(-5,-1.4)', -0.8],
		] as const)
			expect(evaluateVisioFormula(source, resolve).value).toBeCloseTo(expected, 12);
		expect(evaluateVisioFormula('MODULUS(Angle,180DEG)', resolve)).toEqual({
			value: 0,
			unit: 'angle',
		});
		expect(evaluateVisioFormula('MODULUS(Width,2in)', resolve)).toEqual({
			value: 1,
			unit: 'length',
		});
		expect(evaluateVisioFormula('MODULUS(7 cm,3 deg)', resolve)).toEqual({
			value: expect.closeTo(0.033191878699863064, 12),
			unit: 'length',
		});
		expect(evaluateVisioFormula('MODULUS(7,3 in)', resolve)).toEqual({ value: 1, unit: 'scalar' });
		for (const source of ['MODULUS(1,0)', 'MODULUS(1)', 'MODULUS(1e308,1e-308)'])
			expect(() => evaluateVisioFormula(source, resolve), source).toThrow(VisioFormulaError);
	});
	it('matches native legacy MOD rather than MODULUS for signed inputs', () => {
		for (const [formula, expected] of [
			['MOD(5,1.4)', 0.8],
			['MOD(5,-1.4)', -0.8],
			['MOD(-5,1.4)', 0.8],
			['_MOD(-5,1.4)', 0.8],
			['MOD(-5,-1.4)', -0.8],
			['MOD(1,0.1)', 0],
			['MOD(0.3,0.1)', 0.1],
		] as const)
			expect(evaluateVisioFormula(formula, resolve).value).toBeCloseTo(expected, 12);
		expect(evaluateVisioFormula('MOD(1 in,10 mm)', resolve)).toEqual({
			value: expect.closeTo(0.21259842519685046, 12),
			unit: 'length',
		});
		expect(evaluateVisioFormula('IFERROR(MOD(1,0),-1)', resolve).value).toBe(-1);
		expect(() => evaluateVisioFormula('MOD(1,2,3)', resolve)).toThrow(/argument count/);
	});
	it('carries square inches through distance formulas and restores inches only through valid algebra', () => {
		expect(evaluateVisioFormula('Width^2+Height^2', resolve)).toEqual({ value: 25, unit: 'area' });
		expect(evaluateVisioFormula('SQRT(Width^2+Height^2)', resolve)).toEqual({
			value: 5,
			unit: 'length',
		});
		expect(evaluateVisioFormula('Width*Height/Width', resolve)).toEqual({
			value: 4,
			unit: 'length',
		});
		expect(evaluateVisioFormula('(Width^2)/(Height^2)', resolve)).toEqual({
			value: 9 / 16,
			unit: 'scalar',
		});
		for (const source of [
			'Width+Height^2',
			'Width*Angle',
			'Width^3',
			'Width^-1',
			'1/Width',
			'SQRT(Width)',
			'Angle^2',
			'Width^Height',
			'SQRT(-(Width^2))',
		])
			expect(() => evaluateVisioFormula(source, resolve), source).toThrow(VisioFormulaError);
	});
	it('retains interpreter and aggregate step budgets for new functions', () => {
		expect(() => evaluateVisioFormula('BITAND(12,6)', resolve, { maxSteps: 2 })).toThrow(
			/evaluation limit/,
		);
		let steps = 0;
		expect(() =>
			evaluateVisioFormula('AND(1,2,3)', resolve, {
				onStep: () => {
					if (++steps > 3) throw new VisioFormulaError('limit', 'aggregate steps');
				},
			}),
		).toThrow(/aggregate steps/);
		expect(() => evaluateVisioFormula('FONT(Width)', resolve)).toThrow(/Unsupported function/);
	});
});
