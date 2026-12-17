import { expect, it } from 'vitest';
import { type CellRange, formatAddress, parseRange } from '../address';
import { loadXlsx } from '../read/index';
import { miniPackage, ws } from '../write/mini-package-fixtures';
import { saveXlsx } from '../write/index';
import { createEditSession } from './session';

type Kind = 'down' | 'right' | 'up' | 'left';
const cells = (ranges: CellRange[]) =>
	ranges
		.flatMap(({ start, end }) => {
			const out: string[] = [];
			for (let row = start.row; row <= end.row; row++)
				for (let col = start.col; col <= end.col; col++) out.push(formatAddress({ row, col }));
			return out;
		})
		.sort();

it.each([
	{ direction: 'right', selection: 'B3', sqref: 'D3:E3 C2:D2 C4:D4' },
	{ direction: 'down', selection: 'C3', sqref: 'C4:C5 D2:D4 C2' },
	{ direction: 'down', selection: 'C3:D3', sqref: 'C4:D5 C2:D2' },
	{ direction: 'down', selection: 'C2:D2', sqref: 'C3:D5' },
	{ direction: 'right', selection: 'D2:D4', sqref: 'E2:E4 C2:C4' },
	{ direction: 'down', selection: '3:3', sqref: 'C4:D5 C2:D2' },
	{ direction: 'right', selection: 'D:D', sqref: 'E2:E4 C2:C4' },
	{ direction: 'left', selection: 'C3', sqref: 'C2:D2 C4:D4 C3' },
	{ direction: 'up', selection: 'C3', sqref: 'C2:D2 C3 D3:D4' },
	{ direction: 'up', selection: 'C2:D4', sqref: '' },
] satisfies { direction: Kind; selection: string; sqref: string }[])(
	'moves ignored errors after Shift $direction at $selection like Excel 16',
	async ({ direction, selection, sqref }) => {
		const wb = await loadXlsx(
			await miniPackage({
				sheets: [
					{
						name: 'Sheet1',
						xml: ws(
							'',
							'',
							'<ignoredErrors><ignoredError sqref="C2:D4" numberStoredAsText="1"/></ignoredErrors>',
						),
					},
				],
			}),
		);
		const session = createEditSession(wb, { recalc: false });
		const range = parseRange(selection)!;
		if (direction === 'down' || direction === 'right')
			session.insertCellsShift(0, range, direction);
		else session.deleteCellsShift(0, range, direction);

		// Exact cell coverage from Excel 16’s saved worksheet, not sqref ordering.
		const expected = cells(
			sqref
				.split(' ')
				.filter(Boolean)
				.map((ref) => parseRange(ref)!),
		);
		const check = (target = wb, expectedCells = expected) => {
			const rules = target.sheets[0]!.ignoredErrors ?? [];
			expect(rules.map((rule) => rule.flags)).toEqual(
				expectedCells.length ? [['numberStoredAsText']] : [],
			);
			expect(cells(rules.flatMap((rule) => rule.ranges))).toEqual(expectedCells);
		};
		check();
		check(await loadXlsx(await saveXlsx(wb)));
		session.undo();
		check(wb, cells([parseRange('C2:D4')!]));
		session.redo();
		check();
	},
);
