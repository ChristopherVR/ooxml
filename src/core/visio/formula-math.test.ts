import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml/index';
import { editVsdx } from './edit';
import { analyzeVisioFormula, evaluateVisioFormula, type VisioFormulaValue } from './formula';
import { fixture, cell, shape, section, rectangle } from './test-fixtures';

const resolve = (reference: { cell: string }): VisioFormulaValue => {
	if (reference.cell === 'Width') return { value: 3.25, unit: 'length' };
	if (reference.cell === 'Height') return { value: 2, unit: 'length' };
	throw new Error(`Unknown cell ${reference.cell}`);
};
const run = (source: string) => evaluateVisioFormula(source, resolve);
const scalar = (value: number): VisioFormulaValue => ({ value, unit: 'scalar' });

describe('ShapeSheet rounding, power, logarithm and inverse trigonometric functions', () => {
	it('works the axes of a turned ellipse out for another frame as Visio 16 does', () => {
		for (const [angle, ratio, frame, theta, ecc] of [
			[0.5, 0.4, '3,2,3,2', -1.070796327, 2.5],
			[0.5, 1.5, '3,2,6,2', -2.986507982, 2.671733438],
			[-0.5, 0.4, '3,2,3,5', -1.75095287, 5.204214632],
			[-0.5, 1.5, '3,2,4,1', -0.108937241, 3.527571398],
			[1.2, 1.5, '3,2,3,2', -1.941592654, 1.5],
			[2, 0.4, '3,2,6,2', -2.947698832, 4.428688205],
			[2, 1.5, '3,2,3,5', -1.469324346, 3.421319984],
			[-2, 0.4, '3,2,4,1', -0.142852561, 5.811164068],
			[-2.6, 0.4, '3,2,3,2', -1.029203673, 2.5],
			[-2.6, 1.5, '3,2,6,2', -2.973962026, 2.619387634],
			[3, 0.4, '3,2,3,5', -1.61979287, 6.15983343],
			[3, 1.5, '3,2,4,1', -0.031428324, 3.959404952],
		] as const) {
			const turned = run(`_ELLIPSE_THETA(${angle},${ratio},${frame})`);
			expect(turned.unit).toBe('angle');
			expect(turned.value).toBeCloseTo(theta, 7);
			expect(
				run(`_ELLIPSE_ECC(${angle},${ratio},${frame},${turned.value.toFixed(15)})`).value,
			).toBeCloseTo(ecc, 7);
		}
		// Visio has a rule of its own for one that is not turned, which is not known.
		expect(() => run('_ELLIPSE_ECC(0,2,1,1,3,1,0)')).toThrow();
		expect(() => run('_ELLIPSE_THETA(1,2,0,1,3,1)')).toThrow();
	});

	it('rounds half away from zero to a number of digits and keeps the unit', () => {
		expect(run('ROUND(2.5,0)')).toEqual(scalar(3));
		expect(run('ROUND(-2.5)')).toEqual(scalar(-3));
		expect(run('ROUND(1.2345,2)').value).toBeCloseTo(1.23, 12);
		expect(run('ROUND(1250,-2)')).toEqual(scalar(1300));
		expect(run('ROUND(Width,1)')).toEqual({ value: 3.3, unit: 'length' });
		expect(() => run('ROUND(Width,0.5)')).toThrow(/digits/);
		expect(() => run('ROUND(1,2,3)')).toThrow(/argument count/);
	});

	it.each([
		['ROUND(3.625,1.9)', 3.6],
		['ROUND(-3.625,1.9)', -3.6],
		['ROUND(3.625,-0.9)', 4],
		['ROUND(3.625,-1.9)', 0],
		['ROUND(1.005,2)', 1],
		['ROUND(-1.005,2)', -1],
		['ROUND(1.045,2)', 1.05],
		['ROUND(2.675,2)', 2.68],
		['ROUND(3.5-0.0000000001,0)', 3],
	])('matches Visio scalar rounding for %s', (formula, expected) => {
		expect(run(formula)).toEqual(scalar(expected));
	});

	it('takes the floor with INT and the integer part with TRUNC', () => {
		expect(run('INT(2.9)')).toEqual(scalar(2));
		expect(run('INT(-2.1)')).toEqual(scalar(-3));
		expect(run('TRUNC(-2.9)')).toEqual(scalar(-2));
		expect(run('INT(Width/Height*8)')).toEqual(scalar(13));
		expect(run('INT(Width)')).toEqual({ value: 3, unit: 'length' });
		expect(run('INT(2.9999999999)')).toEqual(scalar(3));
	});

	it('rounds scalars upward as Visio does, including the near-integer boundary', () => {
		expect(run('INTUP(3.2)')).toEqual(scalar(4));
		expect(run('INTUP(-3.2)')).toEqual(scalar(-3));
		expect(run('INTUP(3)')).toEqual(scalar(3));
		expect(run('INTUP(-0.001)')).toEqual(scalar(0));
		expect(run('INTUP(2.0000000001)')).toEqual(scalar(2));
		expect(run('INTUP(2.00000001)')).toEqual(scalar(3));
		expect(run('INTUP(100.000000005)')).toEqual(scalar(101));
		expect(() => run('INTUP(15MM)')).toThrow(/scalar/);
		expect(() => run('INTUP(1,2)')).toThrow(/argument count/);
		expect(analyzeVisioFormula('INTUP(Width/7IN)').unsupportedFunctions).toEqual([]);
	});

	it('rounds scalar multiples away from or toward zero as Visio does', () => {
		expect(run('CEILING(-3.7)')).toEqual(scalar(-4));
		expect(run('FLOOR(-3.7)')).toEqual(scalar(-3));
		expect(run('CEILING(-3.7,-0.25)')).toEqual(scalar(-3.75));
		expect(run('FLOOR(-3.7,-0.5)')).toEqual(scalar(-3.5));
		expect(run('CEILING(200.00000005,100)')).toEqual(scalar(200));
		expect(run('CEILING(200.0000002,100)')).toEqual(scalar(300));
		expect(run('FLOOR(2.9999999999)')).toEqual(scalar(2));
		expect(run('FLOOR(0.3,0.1)')).toEqual(scalar(0.2));
		expect(run('CEILING(1e-9,-1)')).toEqual(scalar(0));
		expect(run('CEILING(1,1e-9)')).toEqual(scalar(0));
		expect(run('FLOOR(0,-1)')).toEqual(scalar(0));
		expect(() => run('CEILING(2,-1)')).toThrow(/same sign/);
		expect(() => run('FLOOR(-2,1)')).toThrow(/same sign/);
		expect(() => run('CEILING(1,2,3)')).toThrow(/argument count/);
	});

	it('evaluates ATAN2 in native ShapeSheet y, x order', () => {
		expect(run('ATAN2(2,3)')).toMatchObject({ unit: 'angle' });
		expect(run('ATAN2(2,3)').value).toBeCloseTo(0.588002603547568, 14);
		expect(run('ATAN2(3,2)').value).toBeCloseTo(0.982793723247329, 14);
		expect(run('ATAN2(-2,-3)').value).toBeCloseTo(-2.55359005004223, 14);
		expect(run('ATAN2(0,0)')).toEqual({ value: 0, unit: 'angle' });
		expect(run('ATAN2(0,-1)').value).toBeCloseTo(Math.PI, 14);
		expect(run('ATAN2(-0,-1)').value).toBeCloseTo(-Math.PI, 14);
		expect(run('ATAN2(1e-13,0)').value).toBeCloseTo(Math.PI / 2, 14);
		expect(() => run('ATAN2(1)')).toThrow(/argument count/);
		expect(run('ATAN2(2,3IN)').value).toBeCloseTo(0.588002603547568, 14);
		expect(run('ATAN2(3IN,2)').value).toBeCloseTo(0.982793723247329, 14);
		expect(run('ATAN2(-2,5.08CM)').value).toBeCloseTo(-Math.PI / 4, 14);
		expect(() => run('ATAN2(2DEG,3IN)')).toThrow(/units/);
		expect(analyzeVisioFormula('ATAN2(Width/1IN,2)').unsupportedFunctions).toEqual([]);
	});

	it('evaluates native hyperbolic functions on radian scalars and explicit angles', () => {
		expect(run('SINH(45DEG)').value).toBeCloseTo(0.868670961486012, 14);
		expect(run('COSH(45DEG)').value).toBeCloseTo(1.32460908925201, 14);
		expect(run('TANH(-45DEG)').value).toBeCloseTo(-0.655794202632673, 14);
		expect(run('TANH(-45)')).toEqual(scalar(-1));
		expect(run('SINH(1e-16)')).toEqual(scalar(1e-16));
		expect(run('COSH(0)')).toEqual(scalar(1));
		expect(run('TANH(720)')).toEqual(scalar(1));
		expect(() => run('SINH(720)')).toThrow(/not finite/);
		expect(() => run('COSH(1,2)')).toThrow(/argument count/);
		expect(() => run('TANH(1IN)')).toThrow(/angle or a number/);
		expect(analyzeVisioFormula('COSH(1)+TANH(45DEG)+SINH(0)').unsupportedFunctions).toEqual([]);
	});

	it('truncates scalar values to the requested decimal place as Visio does', () => {
		expect(run('TRUNC(123.654,2)')).toEqual(scalar(123.65));
		expect(run('TRUNC(-123.654,-1)')).toEqual(scalar(-120));
		expect(run('TRUNC(123.654,1.8)')).toEqual(scalar(123.6));
		expect(run('TRUNC(0.29,2)')).toEqual(scalar(0.28));
		expect(run('TRUNC(1.9999999999,0)')).toEqual(scalar(1));
		expect(run('TRUNC(123.654,-8)')).toEqual(scalar(0));
		expect(run('TRUNC(123.654,-9)')).toEqual(scalar(123.654));
		expect(run('TRUNC(123.654,300)')).toEqual(scalar(123.654));
		expect(() => run('TRUNC(15 mm,2)')).toThrow(/scalar/);
		expect(() => run('TRUNC(1,2,3)')).toThrow(/argument count/);
	});

	it.each([
		['MAGNITUDE(1,3,1,4)', 5],
		['MAGNITUDE(2,3,-3,8/3)', 10],
		['MAGNITUDE(-1,-3,1,-4)', 5],
		['MAGNITUDE(0,99,0,-99)', 0],
		['MAGNITUDE(0.5,1.2,2,0.4)', 1],
	])('calculates the spec-defined scalar vector magnitude for %s', (formula, expected) => {
		expect(run(formula)).toEqual(scalar(expected));
	});

	// Internal-inch values and dimensional results were recorded from Visio 16.
	it.each([
		['MAGNITUDE(1,3IN,1,4IN)', 5],
		['MAGNITUDE(1,3IN,1,4)', 5],
		['MAGNITUDE(1,3,1,4IN)', 5],
		['MAGNITUDE(1,76.2MM,1,10.16CM)', 5],
		['MAGNITUDE(-2,3IN,0.5,4IN)', 6.324555320336759],
		['MAGNITUDE(0,3IN,0,4IN)', 0],
	])('matches native length MAGNITUDE for %s', (formula, expected) => {
		const result = run(formula);
		expect(result.unit).toBe('length');
		expect(result.value).toBeCloseTo(expected, 12);
	});

	it('does not coerce out-of-scope arguments or overflow for MAGNITUDE', () => {
		expect(() => run('MAGNITUDE(1,3,1)')).toThrow(/argument count/);
		expect(() => run('MAGNITUDE(1,3DEG,1,4IN)')).toThrow(/requires/);
		expect(() => run('MAGNITUDE(1IN,3,1,4)')).toThrow(/requires/);
		expect(() => run('MAGNITUDE(1,1e308,1,4)')).toThrow(/not finite/);
		expect(analyzeVisioFormula('MAGNITUDE(1,Width/1IN,1,Height/1IN)').unsupportedFunctions).toEqual(
			[],
		);
	});

	it('raises to a power with the dimension of the result', () => {
		expect(run('POW(2,10)')).toEqual(scalar(1024));
		expect(run('POW(Width,2)')).toEqual({ value: 3.25 ** 2, unit: 'area' });
		expect(run('POW(Width,0)')).toEqual(scalar(1));
		expect(() => run('POW(Width,Height)')).toThrow(/scalar/);
	});

	it('evaluates logarithms and exponentials of scalars only', () => {
		expect(run('EXP(0)')).toEqual(scalar(1));
		expect(run('LN(1)')).toEqual(scalar(0));
		expect(run('LOG10(1000)').value).toBeCloseTo(3, 12);
		expect(() => run('LN(0)')).toThrow(/positive/);
		expect(() => run('LOG10(-1)')).toThrow(/positive/);
		expect(() => run('EXP(Width)')).toThrow(/scalar/);
	});

	it('returns angles from ASIN, ACOS and ATAN', () => {
		expect(run('ASIN(1)')).toEqual({ value: Math.PI / 2, unit: 'angle' });
		expect(run('ACOS(1)')).toEqual({ value: 0, unit: 'angle' });
		expect(run('ATAN(Height/Width)').unit).toBe('angle');
		expect(run('ATAN(Height/Width)').value).toBeCloseTo(Math.atan(2 / 3.25), 12);
		expect(() => run('ASIN(2)')).toThrow(/-1 to 1/);
	});

	it('no longer reports them as unsupported, and still reports LOG', () => {
		expect(analyzeVisioFormula('ROUND(INT(Width),POW(2,1))').unsupportedFunctions).toEqual([]);
		expect(analyzeVisioFormula('LOG(Width,Height)').unsupportedFunctions).toEqual(['LOG']);
	});
});

describe('a resize recalculates cells that use them', () => {
	const dimensions =
		cell('PinX', 2) +
		cell('PinY', 3) +
		cell('Width', 3) +
		cell('Height', 4) +
		cell('LocPinX', 1.5, 'Width*0.5') +
		cell('LocPinY', 2, 'Height*0.5');
	const user = (name: string, value: number, formula: string) =>
		`<Row N="${name}">${cell('Value', value, formula)}</Row>`;
	const source = () =>
		fixture({
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape(
						'1',
						dimensions +
							rectangle +
							section(
								'User',
								user('Ratio', 0.75, 'ROUND(Width/Height,2)') +
									user('FractionalDigits', 0.8, 'ROUND(Width/Height,1.9)') +
									user('Cells', 3, 'INT(Width/Height*4)') +
									user('Square', 0.5625, 'POW(Width/Height,2)') +
									'<Row N="Diagonal"><Cell N="Value" V="5" U="DL" F="MAGNITUDE(1,Width,1,Height)"/></Row>' +
									user('NormalizedDiagonal', 5, 'MAGNITUDE(1,Width,1,Height)/(1 IN)') +
									user('Level', 1, 'IF(ROUND(Width/Height,1)>1,2,1)') +
									user('Flag', 0.75, 'IF(FALSE,0,Width/Height)'),
							),
					)}</Shapes>`,
				},
			],
		});

	it('writes the new caches and leaves every other part alone', async () => {
		const original = await source();
		const result = await editVsdx(original, [
			{ type: 'resize-shape', pageId: '0', shapeId: '1', width: 6.35, height: 2 },
		]);
		const zip = await JSZip.loadAsync(result.bytes);
		const root = parseXml(await zip.file('visio/pages/page1.xml')!.async('string'));
		const caches = new Map<string, number>();
		for (const node of Array.from(root.documentElement.getElementsByTagName('*')))
			if (node.hasAttribute('F'))
				caches.set(node.getAttribute('F')!, Number(node.getAttribute('V')));
		expect(caches.get('ROUND(Width/Height,2)')).toBeCloseTo(3.18, 12);
		expect(caches.get('ROUND(Width/Height,1.9)')).toBe(3.2);
		expect(caches.get('INT(Width/Height*4)')).toBe(12);
		expect(caches.get('POW(Width/Height,2)')).toBeCloseTo((6.35 / 2) ** 2, 12);
		const diagonal = 6.657514551242078;
		expect(caches.get('MAGNITUDE(1,Width,1,Height)')).toBeCloseTo(diagonal, 12);
		expect(caches.get('MAGNITUDE(1,Width,1,Height)/(1 IN)')).toBeCloseTo(diagonal, 12);
		const diagonalCell = Array.from(root.documentElement.getElementsByTagName('Cell')).find(
			(node) => node.getAttribute('F') === 'MAGNITUDE(1,Width,1,Height)',
		);
		expect(diagonalCell?.getAttribute('U')).toBe('DL');
		expect(caches.get('IF(ROUND(Width/Height,1)>1,2,1)')).toBe(2);
		// TRUE and FALSE are the constants 1 and 0, not cells.
		expect(caches.get('IF(FALSE,0,Width/Height)')).toBeCloseTo(3.175, 12);
		expect(result.changedParts).toEqual(['visio/pages/page1.xml']);
	});
});
