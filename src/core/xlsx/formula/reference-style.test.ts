import { describe, expect, it } from 'vitest';
import { MAX_COL, MAX_ROW } from '../address';
import { coloredReferences, referenceTarget, toggleAbsolute } from './editor-text';
import { formulaFromR1C1, formulaToR1C1 } from './reference-style';

const base = { row: 2, col: 2 };

describe('R1C1 formula conversion', () => {
	it.each([
		['=B2+$B2+B$2+$B$2+C3', '=R[-1]C[-1]+R[-1]C2+R2C[-1]+R2C2+RC'],
		['=SUM($B:$D,2:$4,$1:$1,A2:B3)', '=SUM(C2:C4,R[-1]:R4,R1,R[-1]C[-2]:RC[-1])'],
		[
			"=SUM('Bob''s sheet'!B2#,Sheet1:Sheet3!$A$1,[1]Sheet1!C3)",
			"=SUM('Bob''s sheet'!R[-1]C[-1]#,Sheet1:Sheet3!R1C1,[1]Sheet1!RC)",
		],
		[
			'= IF(A1="RC",Table1[[#This Row],[R1C1]],LOG10(B2))',
			'= IF(R[-2]C[-2]="RC",Table1[[#This Row],[R1C1]],LOG10(R[-1]C[-1]))',
		],
		['=A1.Price+@B2#', '=R[-2]C[-2].Price+@R[-1]C[-1]#'],
		['=SUM(A1:B2 B2:C3)+#REF!', '=SUM(R[-2]C[-2]:R[-1]C[-1] R[-1]C[-1]:RC)+#REF!'],
	])('converts %s in both directions', (a1, r1c1) => {
		expect(formulaToR1C1(a1, base)).toBe(r1c1);
		expect(formulaFromR1C1(r1c1, base)).toBe(a1);
	});

	it('wraps relative references and preserves absolute flags', () => {
		expect(formulaFromR1C1('=R[-1]C[-1]+R1C1+r[+1]c[+1]', { row: 0, col: 0 })).toBe(
			'=XFD1048576+$A$1+B2',
		);
		expect(formulaFromR1C1('=R[1]C[1]', { row: MAX_ROW, col: MAX_COL })).toBe('=A1');
	});

	it('highlights the referenced range and cycles anchoring at the caret', () => {
		const text = "=SUM('My sheet'!RC[-1]:R[1]C[-1])";
		const [ref] = coloredReferences(text, base);
		expect(ref?.text).toBe("'My sheet'!RC[-1]:R[1]C[-1]");
		expect(referenceTarget(ref!.text, base)).toEqual({
			sheet: 'My sheet',
			range: { start: { row: 2, col: 1 }, end: { row: 3, col: 1 } },
		});
		let formula = '=RC[-1]';
		for (const expected of ['=R3C2', '=R3C[-1]', '=RC2', '=RC[-1]']) {
			formula = toggleAbsolute(formula, formula.length, base)?.text ?? '';
			expect(formula).toBe(expected);
		}
	});
});
