import { describe, expect, it } from 'vitest';
import { parseAddress, parseRange } from '../address';
import { getCell } from '../cells';
import type { Workbook } from '../model';
import { createWorkbook } from '../workbook';
import { queryPattern, replaceText } from './find';
import { createEditSession } from './session';

const A = (ref: string) => {
	const a = parseAddress(ref);
	if (!a) throw new Error(ref);
	return a;
};
const R = (ref: string) => {
	const r = parseRange(ref);
	if (!r) throw new Error(ref);
	return r;
};
const cell = (wb: Workbook, ref: string, i = 0) => {
	const ws = wb.sheets[i];
	return ws && getCell(ws, A(ref).row, A(ref).col);
};
const setup = () => {
	const wb = createWorkbook({ sheets: ['Sheet1', 'Sheet2'] });
	const s = createEditSession(wb, { recalc: false });
	s.setRangeValues(0, A('A1'), [
		['Apple pie', 'apple'],
		['Banana', 'APPLE'],
	]);
	s.setCellInput(0, 2, 0, '=SUM(A1:A2)');
	s.setCellInput(0, 2, 1, '0.5');
	s.applyStyle(0, [R('B3')], { numFmt: '0%' });
	s.setCellValue(1, 0, 0, 'pineapple');
	return { wb, s };
};
const refs = (matches: { sheet: number; row: number; col: number }[]) =>
	matches.map((m) => `${m.sheet}:${String.fromCharCode(65 + m.col)}${m.row + 1}`);

describe('queryPattern', () => {
	it('supports wildcards and escapes', () => {
		expect(queryPattern({ text: 'a*e' })?.test('apple')).toBe(true);
		expect(queryPattern({ text: 'a?e', wholeCell: true })?.test('ape')).toBe(true);
		expect(queryPattern({ text: 'a?e', wholeCell: true })?.test('apple')).toBe(false);
		expect(queryPattern({ text: '~*' })?.test('5*3')).toBe(true);
		expect(queryPattern({ text: '~*' })?.test('53')).toBe(false);
		expect(queryPattern({ text: 'a.b' })?.test('axb')).toBe(false);
		expect(queryPattern({ text: '*', wildcards: false })?.test('x')).toBe(false);
		expect(queryPattern({ text: '' })).toBeUndefined();
	});
	it('replaces every occurrence, case-insensitively by default', () => {
		expect(replaceText('Apple apple', { text: 'apple' }, 'pear')).toBe('pear pear');
		expect(replaceText('Apple apple', { text: 'apple', matchCase: true }, 'pear')).toBe(
			'Apple pear',
		);
		expect(replaceText('cost $5', { text: 'cost' }, '$&')).toBe('$& $5');
	});
	it('takes as little as it can for a wildcard, as Excel does', () => {
		const cases = [
			['x aa b aa b y', 'a*b', 'x - - y'],
			['aXbXcX', '*X', '---'],
			['aXbXcX', 'X*', 'a-'],
			['abab', '*', '-'],
			['a1b2a3b4', 'a?b', '-2-4'],
			['aabb', 'a*b*', '-'],
			['aabb', 'a**b', '-b'],
			['abcabc', '*b*c', '--'],
			['a~b', '~~', 'a-b'],
		];
		expect(cases.map(([text, query]) => replaceText(text!, { text: query! }, '-'))).toEqual(
			cases.map(([, , result]) => result),
		);
		expect(replaceText('abc', { text: 'a*c', wholeCell: true }, '-')).toBe('-');
		expect(replaceText('xabc', { text: 'a*c', wholeCell: true }, '-')).toBe('xabc');
	});
	it('leaves text alone that would no longer fit a cell', () => {
		const full = 'a'.repeat(32_767);
		expect(replaceText(full, { text: 'a' }, 'bb')).toBe(full);
		expect(replaceText(full, { text: 'a' }, 'b')).toBe('b'.repeat(32_767));
	});
});

describe('findAll', () => {
	it('finds case-insensitive matches on every sheet in row order', () => {
		const { s } = setup();
		expect(refs(s.findAll({ text: 'apple' }))).toEqual(['0:A1', '0:B1', '0:B2', '1:A1']);
	});
	it('matches case when asked', () => {
		const { s } = setup();
		expect(refs(s.findAll({ text: 'apple', matchCase: true }))).toEqual(['0:B1', '1:A1']);
	});
	it('matches the whole cell', () => {
		const { s } = setup();
		expect(refs(s.findAll({ text: 'apple', wholeCell: true }))).toEqual(['0:B1', '0:B2']);
	});
	it('searches formulas or values', () => {
		const { s } = setup();
		expect(refs(s.findAll({ text: 'SUM' }))).toEqual(['0:A3']);
		expect(refs(s.findAll({ text: 'SUM', lookIn: 'values' }))).toEqual([]);
		expect(refs(s.findAll({ text: '50%', lookIn: 'values' }))).toEqual(['0:B3']);
		// Excel's formula-bar text for 0.5 in a 0% cell is 50%, so the raw 0.5 is not found.
		expect(refs(s.findAll({ text: '50%', lookIn: 'formulas' }))).toEqual(['0:B3']);
		expect(refs(s.findAll({ text: '0.5', lookIn: 'formulas' }))).toEqual([]);
	});
	it('limits the search to a sheet and range, and orders by columns', () => {
		const { s } = setup();
		expect(refs(s.findAll({ text: 'a', sheet: 0, range: R('B1:B2') }))).toEqual(['0:B1', '0:B2']);
		expect(refs(s.findAll({ text: 'a', sheet: 0, order: 'columns' })).slice(0, 3)).toEqual([
			'0:A1',
			'0:A2',
			'0:A3',
		]);
	});
	it('keeps sheet, row and column order after out-of-order cell edits', () => {
		const wb = createWorkbook({ sheets: ['Orders', 'Archive'] });
		const session = createEditSession(wb, { recalc: false });
		session.setCellValue(1, 0, 0, 'open archive');
		session.setCellValue(0, 3, 1, 'open order B4');
		session.setCellValue(0, 0, 3, 'open order D1');
		session.setCellValue(0, 3, 0, 'open order A4');
		session.setCellValue(0, 1, 1, 'closed order B2');
		session.setCellValue(0, 1, 3, 'open order D2');
		const query = { text: 'open', wildcards: false };
		expect(refs(session.findAll(query))).toEqual(['0:D1', '0:D2', '0:A4', '0:B4', '1:A1']);
		expect(refs(session.findAll({ ...query, order: 'columns' }))).toEqual([
			'0:A4',
			'0:B4',
			'0:D1',
			'0:D2',
			'1:A1',
		]);
		expect(refs(session.findAll({ ...query, sheet: 0, range: R('B2:D4') }))).toEqual([
			'0:D2',
			'0:B4',
		]);
	});
	it('searches comments', () => {
		const { s } = setup();
		s.setComment(0, A('D4'), 'check apple price', 'me');
		expect(refs(s.findAll({ text: 'price', lookIn: 'comments' }))).toEqual(['0:D4']);
	});
});

describe('replace', () => {
	it('replaces in all matching cells as one undo step', () => {
		const { wb, s } = setup();
		expect(s.replaceAll({ text: 'apple' }, 'pear')).toBe(4);
		expect(cell(wb, 'A1')?.value).toBe('pear pie');
		expect(cell(wb, 'B2')?.value).toBe('pear');
		expect(cell(wb, 'A1', 1)?.value).toBe('pinepear');
		s.undo();
		expect(cell(wb, 'A1')?.value).toBe('Apple pie');
		expect(cell(wb, 'A1', 1)?.value).toBe('pineapple');
	});
	it('replaces whole cells only', () => {
		const { wb, s } = setup();
		expect(s.replaceAll({ text: 'apple', wholeCell: true, sheet: 0 }, 'x')).toBe(2);
		expect(cell(wb, 'A1')?.value).toBe('Apple pie');
	});
	it('replaces inside formulas and re-parses the result', () => {
		const { wb, s } = setup();
		s.replaceAll({ text: 'SUM' }, 'MAX');
		expect(cell(wb, 'A3')?.formula).toBe('MAX(A1:A2)');
		s.setCellValue(0, 5, 0, 'n100');
		s.replaceAll({ text: 'n', wholeCell: false, sheet: 0, range: R('A6') }, '');
		expect(cell(wb, 'A6')?.value).toBe(100);
	});
	it('replaces one match', () => {
		const { wb, s } = setup();
		const [first] = s.findAll({ text: 'apple' });
		if (!first) throw new Error('no match');
		expect(s.replaceOne({ text: 'apple' }, 'kiwi', first)).toBe(true);
		expect(cell(wb, 'A1')?.value).toBe('kiwi pie');
		expect(s.replaceOne({ text: 'apple' }, 'kiwi', first)).toBe(false);
	});
	it('replaces in comments', () => {
		const { wb, s } = setup();
		s.setComment(0, A('A1'), 'old note', 'me');
		expect(s.replaceAll({ text: 'old', lookIn: 'comments' }, 'new')).toBe(1);
		expect(wb.sheets[0]?.comments[0]?.text).toBe('new note');
	});
	// Excel 16 (Range.Replace "4" -> "5"): a date keeps its serial 45000 and 40% becomes 50%.
	it('replaces on the formula-bar text, so dates and percents re-parse as typed', () => {
		const wb = createWorkbook();
		const s = createEditSession(wb, { recalc: false });
		s.setCellInput(0, 0, 0, '3/15/2023');
		s.setCellValue(0, 1, 0, 0.4);
		s.applyStyle(0, [R('A2')], { numFmt: '0%' });
		expect(s.findAll({ text: '3/15/2023' }).map((m) => m.text)).toEqual(['3/15/2023']);
		expect(s.findAll({ text: '45000' })).toEqual([]);
		expect(s.replaceAll({ text: '4' }, '5')).toBe(1);
		expect(cell(wb, 'A1')?.value).toBe(45000);
		expect(cell(wb, 'A2')?.value).toBe(0.5);
		s.replaceAll({ text: '2023' }, '2024');
		expect(cell(wb, 'A1')?.value).toBe(45366);
	});
	it('returns 0 when nothing matches', () => {
		const { s } = setup();
		expect(s.replaceAll({ text: 'zzz' }, 'y')).toBe(0);
		expect(s.undoLabel()).not.toBe('Replace');
	});
});
