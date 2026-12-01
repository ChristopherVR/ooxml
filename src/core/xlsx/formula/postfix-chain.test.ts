// The parser bounds the postfix `%` signs and invoke calls `f()()` one formula may hold. Those
// chains are built in a loop, one node per sign, so a formula of a few thousand signs made a tree
// the recursive walkers (dependency analysis, evaluation) overflow the stack on, and the workbook
// holding it could not be opened. The cases check the bound, that a run split by parentheses
// (which nest the same way, so a per-run bound would miss them) is bounded too, the formulas that
// must keep parsing, and that one such cell does not stop the cells after it from calculating.
import { describe, expect, it } from 'vitest';
import { FormulaError } from './ast';
import { MAX_POSTFIX_NODES, parseFormula } from './parser';
import { book, engine, get, set } from './test-helpers';

const tooDeep = (formula: string) => {
	let error: unknown;
	try {
		parseFormula(formula);
	} catch (e) {
		error = e;
	}
	expect(error).toBeInstanceOf(FormulaError);
	expect((error as FormulaError).message).toBe('Formula is nested too deeply');
};

/** `(((1%%..)%%..)%%..)`: `groups` levels of parentheses, `per` percent signs after each. */
const grouped = (groups: number, per: number) =>
	`${'('.repeat(groups)}1${`)${'%'.repeat(per)}`.repeat(groups)}`;

describe('postfix percent signs are bounded', () => {
	it('refuses a run of percent signs at 4,000 and 8,190, the sizes that overflowed', () => {
		tooDeep(`1${'%'.repeat(4_000)}`);
		tooDeep(`1${'%'.repeat(8_190)}`);
	});

	it('refuses the same signs split into groups by parentheses', () => {
		tooDeep(grouped(100, 40));
		tooDeep(grouped(300, 30));
	});

	it('accepts exactly the limit and refuses one more', () => {
		expect(() => parseFormula(`1${'%'.repeat(MAX_POSTFIX_NODES)}`)).not.toThrow();
		tooDeep(`1${'%'.repeat(MAX_POSTFIX_NODES + 1)}`);
	});

	it('counts signs on separate operands too, because any path may pass through them', () => {
		const terms = (count: number) => Array.from({ length: count }, (_, i) => `${i}%`).join('+');
		expect(() => parseFormula(terms(MAX_POSTFIX_NODES))).not.toThrow();
		tooDeep(terms(MAX_POSTFIX_NODES + 1));
	});

	it('refuses the shapes where a range or union operator sits between the signs', () => {
		// The tree alternates percent and binary nodes, and the walkers recurse once per percent
		// there, so a run of one character is not the only way to build a tall tree.
		tooDeep(`=1%${':1%'.repeat(2_000)}`);
		tooDeep(`=SUM((1%${',1%'.repeat(2_000)}))`);
		tooDeep(`=A1%${':A1%'.repeat(1_500)}`);
		tooDeep(`=1${`${'%'.repeat(MAX_POSTFIX_NODES)}:1`.repeat(120)}`);
	});

	it('accepts the formulas real sheets hold', () => {
		expect(() => parseFormula('A1*5%+10%-B2%')).not.toThrow();
		expect(() => parseFormula('SUM(A1:A9)*(10%+(20%)%)')).not.toThrow();
		expect(() => parseFormula(grouped(10, 5))).not.toThrow();
	});

	it('does not carry the count from one parse to the next', () => {
		for (let i = 0; i < 3; i++) {
			expect(() => parseFormula(`1${'%'.repeat(MAX_POSTFIX_NODES)}`)).not.toThrow();
		}
	});
});

describe('invoke calls are bounded', () => {
	it('refuses a long chain of invocations', () => {
		tooDeep(`LAMBDA(x,x)${'(1)'.repeat(2_000)}`);
		tooDeep(`LAMBDA(x,LAMBDA(y,x))${'(1)'.repeat(MAX_POSTFIX_NODES + 1)}`);
	});

	it('accepts the chains real formulas use', () => {
		expect(() => parseFormula('LAMBDA(x,LAMBDA(y,x+y))(1)(2)')).not.toThrow();
		expect(() => parseFormula('LET(f,LAMBDA(x,x),f(1)+f(2))')).not.toThrow();
	});
});

describe('one over-deep formula cannot stop the workbook', () => {
	it('recalculates the cells after it and shows the bad cell as an error', () => {
		const wb = book({ A1: 2 });
		set(wb, 'B1', `=A1${'%'.repeat(4_000)}`);
		set(wb, 'C1', '=A1*3');
		set(wb, 'D1', '=C1+1');
		engine(wb).recalculateAll();
		expect(get(wb, 'C1')).toBe(6);
		expect(get(wb, 'D1')).toBe(7);
		expect(get(wb, 'B1')).toMatchObject({ error: '#VALUE!' });
	});

	it('recalculates the cells after a range or union shape of the same height', () => {
		const wb = book({ A1: 2 });
		set(wb, 'B1', `=1%${':1%'.repeat(2_000)}`);
		set(wb, 'B2', `=SUM((1%${',1%'.repeat(2_000)}))`);
		set(wb, 'C1', '=A1*3');
		engine(wb).recalculateAll();
		expect(get(wb, 'C1')).toBe(6);
		expect(get(wb, 'B1')).toMatchObject({ error: '#VALUE!' });
		expect(get(wb, 'B2')).toMatchObject({ error: '#VALUE!' });
	});
});

describe('a chain of defined names holds the same bound', () => {
	// A name's formula is inlined where it is used, so a chain stacks the trees of its formulas.
	// 17 names of 200 signs overflowed the dependency walker, which follows 16 names deep.
	const NAMES = 16;
	const chain = (signs: number) => {
		const wb = book({ A1: 7 });
		const tail = '%'.repeat(signs);
		wb.definedNames.push({ name: 'Nm_0', formula: `Sheet1!$A$1${tail}` });
		for (let i = 1; i < NAMES; i++)
			wb.definedNames.push({ name: `Nm_${i}`, formula: `Nm_${i - 1}${tail}` });
		set(wb, 'B1', `=Nm_${NAMES - 1}`);
		set(wb, 'C1', '=A1*2');
		engine(wb).recalculateAll();
		return wb;
	};

	it('calculates a chain of 16 names of the most signs one formula may hold', () => {
		const wb = chain(MAX_POSTFIX_NODES);
		expect(typeof get(wb, 'B1')).toBe('number');
		expect(get(wb, 'C1')).toBe(14);
	});

	it('shows a name over the bound as an error, and the cell after the chain still calculates', () => {
		const wb = chain(MAX_POSTFIX_NODES + 1);
		expect(get(wb, 'B1')).toMatchObject({ error: expect.any(String) });
		expect(get(wb, 'C1')).toBe(14);
	});
});
