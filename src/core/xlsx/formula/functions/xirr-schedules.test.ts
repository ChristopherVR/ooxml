import { expect, it } from 'vitest';
import { loadXlsx } from '../../read';
import { saveXlsx } from '../../write';
import { book, E, engine, get } from '../test-helpers';

it('matches Excel XIRR on literal arrays, including error order and zero payments', async () => {
	const workbook = book({
		A1: '=XIRR({-100,"bad",120},{40000,40365,"bad"})',
		A2: '=XIRR({-100,120,"bad"},{40000,"bad",40730})',
		A3: '=XIRR({-100,TRUE,120},{40000,40365,FALSE})',
		A4: '=XIRR({-100,"bad",120},{40000,40365,#DIV/0!})',
		A5: '=XIRR({-100,#N/A,"bad"},{40000,40365,40730})',
		A6: '=XIRR({-100,"bad",#N/A},{40000,40365,40730})',
		A7: '=XIRR({-100,0,120},{40000,39999,40730})',
		A8: '=XIRR({-100,0,120},{40000,-1,40730})',
		A9: '=XIRR({-100,1,120},{40000,0,40730})',
		A10: '=XIRR({-100,120},{40000.9,40365.1})',
		A11: '=XIRR({-100,120},{-0.9,364.9})',
		A12: '=XIRR({-100,120},{40000,40365},-1)',
		A13: '=XIRR({-100,120},{40000,40365},-2)',
		A14: '=XIRR({-100,0,120},{40000,#DIV/0!,40730})',
		A15: '=XIRR({-100,120},{0,365},0)',
		A16: '=XIRR({-100,"bad",120},{40000,40365})',
		A17: '=XIRR({-100,0;0,120},{40000,40001,40002,40365})',
	});
	const verify = (target: typeof workbook) => {
		for (const [address, value] of Object.entries({
			A1: E.VALUE,
			A2: E.VALUE,
			A3: E.VALUE,
			A4: E.VALUE,
			A5: E.NA,
			A6: E.VALUE,
			A8: E.NUM,
			A9: E.NUM,
			A11: E.NUM,
			A12: E.NUM,
			A13: E.NUM,
			A14: E.DIV0,
			A16: E.NUM,
		}))
			expect(get(target, address), address).toEqual(value);
		expect(get(target, 'A7')).toBeCloseTo(0.095445, 6);
		for (const address of ['A10', 'A15', 'A17'])
			expect(get(target, address), address).toBeCloseTo(0.2, 7);
	};
	engine(workbook).recalculateAll();
	verify(workbook);
	const reopened = await loadXlsx(await saveXlsx(workbook));
	verify(reopened);
	engine(reopened).recalculateAll();
	verify(reopened);
});
