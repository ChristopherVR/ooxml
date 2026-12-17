import { describe, expect, it } from 'vitest';
import { formatRange, parseRange } from '../address';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { createEditSession } from './session';

describe('worksheet hyperlinks in cell-band edits', () => {
	// Excel 16 leaves a link crossing the shift band as one rectangle, including in the
	// saved worksheet XML. When the band covers the link's full width/height, the link moves.
	const insertCases = [
		{ direction: 'right', selection: 'B3', expected: 'C2:D4' },
		{ direction: 'down', selection: 'C3', expected: 'C2:D4' },
		{ direction: 'right', selection: 'B2:B4', expected: 'D2:E4' },
		{ direction: 'down', selection: 'C2:D2', expected: 'C3:D5' },
	] as const;
	const deleteCases = [
		{ direction: 'left', selection: 'C3', expected: 'C2:D4' },
		{ direction: 'up', selection: 'C3', expected: 'C2:D4' },
		{ direction: 'left', selection: 'C2:C4', expected: 'C2:C4' },
		{ direction: 'up', selection: 'C2:D4', expected: null },
	] as const;
	const setup = () => {
		const wb = createWorkbook();
		const link = { range: parseRange('C2:D4')!, target: 'https://example.com', tooltip: 'Go' };
		wb.sheets[0]!.hyperlinks.push(link);
		const session = createEditSession(wb, { recalc: false });
		const check = (sheet: (typeof wb.sheets)[number], expected: string | null) => {
			expect(
				sheet.hyperlinks.map((link) => ({
					ref: formatRange(link.range),
					target: link.target,
					tooltip: link.tooltip,
				})),
			).toEqual(expected ? [{ ref: expected, target: link.target, tooltip: link.tooltip }] : []);
		};
		const roundTrip = async (expected: string | null) => {
			check(wb.sheets[0]!, expected);
			check((await loadXlsx(await saveXlsx(wb))).sheets[0]!, expected);
			session.undo();
			check(wb.sheets[0]!, 'C2:D4');
			session.redo();
			check(wb.sheets[0]!, expected);
		};
		return { session, roundTrip };
	};

	it.each(insertCases)(
		'inserts $selection $direction',
		async ({ selection, direction, expected }) => {
			const { session, roundTrip } = setup();
			session.insertCellsShift(0, parseRange(selection)!, direction);
			await roundTrip(expected);
		},
	);

	it.each(deleteCases)(
		'deletes $selection $direction',
		async ({ selection, direction, expected }) => {
			const { session, roundTrip } = setup();
			session.deleteCellsShift(0, parseRange(selection)!, direction);
			await roundTrip(expected);
		},
	);
});
