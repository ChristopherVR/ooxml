import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { customFilter, type CustomOperator } from '../filter-menu';
import type { CellValue, FilterCriteria, Worksheet } from '../model';
import { loadXlsx } from '../read/load';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/save';
import { createEditSession } from './session';

// Visible IDs recorded with Excel 16.0 build 20625, Range.AutoFilter on field 2,
// before and after saving, reopening and AutoFilter.ApplyFilter. A lone literal
// equality becomes a value list. Adding OR >100 makes Excel save a customFilter.
const single = (op: CustomOperator, value: string) => customFilter([{ op, value }], false);
const orLarge = (value: string) =>
	customFilter(
		[
			{ op: 'equals', value },
			{ op: 'greaterThan', value: '100' },
		],
		false,
	);

function column(values: CellValue[], formats: Record<number, string>) {
	const workbook = createWorkbook();
	const session = createEditSession(workbook, { autoRowHeight: false });
	const ids = values.map((_, i) => i + 1);
	session.setRangeValues(0, { row: 0, col: 0 }, [
		['ID', 'Value'],
		...values.map((value, i) => [i + 1, value]),
	]);
	for (const [id, numFmt] of Object.entries(formats)) {
		const at = { row: Number(id), col: 1 };
		session.applyStyle(0, [{ start: at, end: at }], { numFmt });
	}
	session.setAutoFilter(0, parseRange(`A1:B${values.length + 1}`)!);
	const shown = (sheet: Worksheet) => ids.filter((id) => !sheet.rowInfo.get(id)?.hidden);
	return { workbook, session, ids, shown };
}

function amounts() {
	const book = column([10, 10, 10, 10, '10', null, null, 10.01, 125], {
		2: '0.00',
		3: '0" kg"',
		4: ';;;',
		5: '@',
		8: '0',
	});
	book.session.setCellInput(0, 6, 1, '=""');
	return book;
}

function datesAndErrors() {
	const date = 'yyyy"-"mm"-"dd';
	const book = column(
		[10, 10, null, '#N/A', null, null, '1900-01-10', 125, 10, null, '10', 46023, ' ', '  '],
		{
			2: date,
			4: '@',
			7: '@',
			9: ';;;',
			11: '@',
			12: date,
		},
	);
	book.session.setCellInput(0, 3, 1, '=NA()');
	book.session.setCellInput(0, 6, 1, '=""');
	book.session.setCellInput(0, 10, 1, '=1/0');
	return book;
}

type Case = [string, FilterCriteria, number[]];

describe('formatted AutoFilter criteria against Excel 16', () => {
	const cases: Case[] = [
		['=10', { values: ['10'] }, [1, 5, 8]],
		['=10.00', { values: ['10.00'] }, [2]],
		['<>10', single('notEquals', '10'), [5, 6, 7, 8, 9]],
		['blanks', { blank: true }, [4, 6, 7]],
		['nonblanks', single('notEquals', ' '), [1, 2, 3, 5, 8, 9]],
		['>9', single('greaterThan', '9'), [1, 2, 3, 4, 8, 9]],
		['=10 OR >100', orLarge('10'), [1, 5, 8, 9]],
		['blank OR >100', orLarge(''), [4, 6, 7, 9]],
		['=1*', single('equals', '1*'), [5]],
		['=10 kg', { values: ['10 kg'] }, [3]],
		['<>10 kg', single('notEquals', '10 kg'), [1, 2, 3, 4, 5, 6, 7, 8, 9]],
		[
			'>=10 AND <11',
			customFilter(
				[
					{ op: 'greaterThanOrEqual', value: '10' },
					{ op: 'lessThan', value: '11' },
				],
				true,
			),
			[1, 2, 3, 4, 8],
		],
		['=10.00 OR >100', orLarge('10.00'), [2, 9]],
		['=10 kg OR >100', orLarge('10 kg'), [3, 9]],
	];
	it.each(cases)(
		'applies %s from scratch and after save, reload and Reapply',
		async (_, criteria, visible) => {
			const { workbook, session, ids, shown } = amounts();
			session.setFilterCriteria(0, 1, criteria);
			expect(shown(workbook.sheets[0]!)).toEqual(visible);
			const reopened = await loadXlsx(await saveXlsx(workbook));
			const sheet = reopened.sheets[0]!;
			expect(shown(sheet)).toEqual(visible);
			const edit = createEditSession(reopened, { recalc: false });
			edit.reapplyFilter(0);
			expect(shown(sheet)).toEqual(visible);
			edit.setFilterCriteria(0, 1, undefined);
			expect(shown(sheet)).toEqual(ids);
		},
	);

	it('reapplies a literal equality after changing the number format', () => {
		const { workbook, session, shown } = amounts();
		const sheet = workbook.sheets[0]!;
		session.setFilterCriteria(0, 1, single('equals', '10'));
		expect(shown(sheet)).toEqual([1, 5, 8]);
		session.applyStyle(0, [parseRange('B2:B3')!], { numFmt: '0.00' });
		session.applyStyle(0, [parseRange('B5')!], { numFmt: '0' });
		session.reapplyFilter(0);
		expect(shown(sheet)).toEqual([4, 5, 8]);
	});

	const cached: Case[] = [
		['=10 OR >100', orLarge('10'), [1, 5, 8, 9]],
		['nonblanks', single('notEquals', ' '), [1, 2, 3, 5, 8, 9]],
	];
	it.each(cached)(
		'clears the saved %s mask but preserves a manually hidden match',
		async (_, criteria, visible) => {
			const { workbook, session, ids, shown } = amounts();
			const sheet = workbook.sheets[0]!;
			// The file stores just one hidden bit per row. Supply Excel's mask independently
			// of our predicate, then hide a row the filter would have shown.
			sheet.autoFilter!.columns = [{ offset: 1, ...criteria }];
			for (const id of ids) if (!visible.includes(id)) sheet.rowInfo.set(id, { hidden: true });
			session.setHidden(0, 'row', [1], true);
			const reopened = await loadXlsx(await saveXlsx(workbook));
			const saved = reopened.sheets[0]!;
			expect(saved.rowInfo.get(1)?.filteredOut).toBe(false);
			expect(saved.rowInfo.get(4)?.filteredOut).toBe(true);
			const edit = createEditSession(reopened, { recalc: false });
			edit.setFilterCriteria(0, 1, undefined);
			expect(shown(saved)).toEqual(ids.slice(1));
			edit.undo();
			edit.reapplyFilter(0);
			expect(shown(saved)).toEqual(visible.slice(1));
			edit.setFilterCriteria(0, 1, undefined);
			expect(shown(saved)).toEqual(ids.slice(1));
		},
	);

	const controls: Case[] = [
		['=10 OR >100', orLarge('10'), [1, 8, 11, 12]],
		['=1900-01-10 OR >100', orLarge('1900-01-10'), [2, 7, 8, 12]],
		['=1/10/1900 OR >100', orLarge('1/10/1900'), [8, 12]],
		['=#N/A OR >100', orLarge('#N/A'), [3, 4, 8, 12]],
		['<>#N/A', single('notEquals', '#N/A'), [1, 2, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14]],
		['nonblanks', single('notEquals', ' '), [1, 2, 3, 4, 7, 8, 10, 11, 12]],
		['blank OR >100', orLarge(''), [5, 6, 8, 9, 12, 13, 14]],
		['<>10', single('notEquals', '10'), [3, 4, 5, 6, 7, 8, 10, 11, 12, 13, 14]],
		['=1*', single('equals', '1*'), [7, 11]],
		['>9', single('greaterThan', '9'), [1, 2, 8, 9, 12]],
		['=#N/A', { values: ['#N/A'] }, [3, 4]],
		['blanks', { blank: true }, [5, 6, 9, 13, 14]],
		['=1900-01-10', { values: ['1900-01-10'] }, [2, 7]],
		['=#DIV/0! OR >100', orLarge('#DIV/0!'), [8, 10, 12]],
	];
	it.each(controls)(
		'handles dates, errors and their text equivalents for %s',
		(_, criteria, visible) => {
			const { workbook, session, shown } = datesAndErrors();
			session.setFilterCriteria(0, 1, criteria);
			expect(shown(workbook.sheets[0]!)).toEqual(visible);
		},
	);

	// Excel initially treats #NAME? from COM as an error. The saved customFilter
	// contains an unescaped wildcard, so after reopening Excel matches text on Reapply.
	const spaces: Case[] = [
		['=10 OR >100', orLarge('10'), [1, 2, 9, 10, 12]],
		['=10', { values: ['10'] }, [1, 2, 9, 10]],
		['= 10 OR >100', orLarge(' 10'), [12]],
		['blanks', { blank: true }, [5, 11]],
		['nonblanks', single('notEquals', ' '), [1, 2, 3, 4, 6, 7, 8, 9, 10, 12]],
		['= *', single('equals', ' *'), []],
		['=#NAME? OR >100', orLarge('#NAME?'), [7, 8, 12]],
		['<>#NAME?', single('notEquals', '#NAME?'), [1, 2, 3, 4, 5, 6, 9, 10, 11, 12]],
		['=#NAME~? OR >100', orLarge('#NAME~?'), [7, 12]],
	];
	it.each(spaces)('respects literal spaces and wildcard escapes for %s', (_, criteria, visible) => {
		const { workbook, session, shown } = column(
			[
				' 10',
				'10 ',
				'\t',
				'\u00a0',
				'  ',
				{ error: '#NAME?' },
				'#NAME?',
				'#NAMEA',
				10,
				'10',
				null,
				125,
			],
			{},
		);
		session.setFilterCriteria(0, 1, criteria);
		expect(shown(workbook.sheets[0]!)).toEqual(visible);
	});
});
