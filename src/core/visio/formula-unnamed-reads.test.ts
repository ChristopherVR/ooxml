import { describe, expect, it } from 'vitest';
import { sheetsNamed, unnamedReads } from './formula-unnamed-reads';

const CELLS = ['pinx', 'angle', 'flipx', 'width', 'geometry1.x2', 'geometry1.nofill', 'thetext'];
CELLS.push('char.size', 'lineweight');
const read = (formula: string) => {
	const reads = unnamedReads(formula);
	return reads && CELLS.filter((cell) => reads.named(cell)).join(' ');
};

describe('what a formula reads without naming it', () => {
	it.each([
		['PAR(PNT(Sheet.1!Width,0))', 'pinx angle flipx'],
		['LOCTOPAR(PNT(0,0),Sheet.1!Width,Width)', 'pinx angle flipx'],
		['ANGLETOPAR(0,Sheet.1!Width,Width)', 'angle flipx'],
		['PATHLENGTH(Sheet.1!Geometry1.Path)', 'width geometry1.x2'],
		['TEXTWIDTH(Sheet.1!TheText)', 'thetext char.size'],
		['INDIRECT("Sheet.1!Width")', 'width'],
		['INDIRECT("Sheet.1!"&"Width")', CELLS.join(' ')],
		['EVALCELL(Sheet.1!User.A,"k",1)', CELLS.join(' ')],
		['NOSUCH(Sheet.1!Width)', CELLS.join(' ')],
	])('%s: %s', (formula, cells) => expect(read(formula)).toBe(cells));
	it.each([
		'Sheet.1!Width*2',
		'EVALCELL(Sheet.1!User.A)',
		'EVALCELL(CONTAINERSHEETREF(1)!User.A)',
		'DEPENDSON(Sheet.1!Width)',
		'FORMULAEXISTS(Sheet.1!Angle)',
		'LOCALFORMULAEXISTS(Sheet.1!Angle)',
		'CELLISTHEMED(Sheet.1!FillForegnd)',
		'_XFTRIGGER(Sheet.1!EventXFMod)',
	])('%s reads what it names', (formula) => expect(unnamedReads(formula)).toBeUndefined());
	it('knows that an unknown function may also read nothing more', () =>
		expect(unnamedReads('NOSUCH(Sheet.1!Width)')!.known('width')).toBe(false));
	it('finds the sheets by name', () =>
		expect([...sheetsNamed('Sheet.1!Width+Sheet.12!PinX+Sheet.1!PinX')]).toEqual(['1', '12']));
});
