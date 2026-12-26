import { describe, expect, it } from 'vitest';
import { putCell } from '../../cells';
import { createEditSession } from '../../edit/index';
import type { ConditionalFormat } from '../../model';
import { createWorkbook } from '../../workbook';
import { CellViewCache, type ViewSource } from './view-cache';

const ROWS = 30;
const column = (col: number, from = 0, to = ROWS - 1) => ({
	start: { row: from, col },
	end: { row: to, col },
});
const red = { font: { color: { rgb: 'FF0000' } } } as never;

function workbook() {
	const wb = createWorkbook();
	const sheet = wb.sheets[0]!;
	for (let r = 0; r < ROWS; r++) {
		putCell(sheet, r, 0, { value: (r * 7) % 23 });
		putCell(sheet, r, 1, { value: 0, formula: `A${r + 1}*2` });
		putCell(sheet, r, 2, { value: `k${r % 9}` });
		putCell(sheet, r, 3, { value: (r * 11) % 17 });
	}
	putCell(sheet, 0, 6, { value: 3 });
	putCell(sheet, 0, 5, { value: 0, formula: 'SEQUENCE(G1)' });
	const formats: ConditionalFormat[] = [
		{
			ranges: [column(0)],
			rules: [
				{
					type: 'colorScale',
					thresholds: [{ type: 'min' }, { type: 'percentile', value: '50' }, { type: 'max' }],
					colors: [{ rgb: 'F8696B' }, { rgb: 'FFEB84' }, { rgb: '63BE7B' }],
					priority: 1,
				} as never,
			],
		},
		{
			ranges: [column(1)],
			rules: [
				{
					type: 'colorScale',
					thresholds: [{ type: 'min' }, { type: 'max' }],
					colors: [{ rgb: '000000' }, { rgb: 'FFFFFF' }],
					priority: 2,
				} as never,
			],
		},
		{ ranges: [column(2)], rules: [{ type: 'duplicateValues', style: red, priority: 3 } as never] },
		{
			ranges: [column(3, 0, 9), column(3, 15)],
			rules: [{ type: 'top10', rank: 4, style: red, priority: 4 } as never],
		},
		{
			ranges: [column(5, 0, 9)],
			rules: [
				{
					type: 'dataBar',
					min: { type: 'min' },
					max: { type: 'max' },
					color: { rgb: '638EC6' },
					priority: 5,
				} as never,
			],
		},
	];
	sheet.conditionalFormats.push(...formats);
	return wb;
}

describe('CellViewCache conditional-format statistics', () => {
	it('paints what a fresh cache paints after every kind of change', () => {
		const wb = workbook();
		const session = createEditSession(wb, {});
		session.calc.recalculateAll();
		const source: ViewSource = {
			workbook: () => wb,
			sheet: () => wb.sheets[0],
			sheetIndex: () => 0,
			session: () => session,
		};
		const kept = new CellViewCache(source);
		const paint = (views: CellViewCache) => {
			const out: unknown[] = [];
			for (let r = 0; r < ROWS + 4; r++)
				for (let c = 0; c < 8; c++) out.push(JSON.stringify(views.get(r, c)));
			return out;
		};
		const steps: [string, () => void][] = [
			['edit a scaled cell', () => session.setCellInput(0, 4, 0, '40')],
			['edit outside every format', () => session.setCellInput(0, 2, 7, '1')],
			['edit a duplicate key', () => session.setCellInput(0, 3, 2, 'k1')],
			['edit the second top-10 range', () => session.setCellInput(0, 20, 3, '99')],
			['grow a spill', () => session.setCellInput(0, 0, 6, '7')],
			['shrink a spill', () => session.setCellInput(0, 0, 6, '2')],
			['insert rows', () => session.insertRows(0, 2, 2)],
			['delete rows', () => session.deleteRows(0, 0, 1)],
			['undo', () => session.undo()],
			['redo', () => session.redo()],
			[
				'edit in manual mode',
				() => {
					session.setCalcMode('manual');
					session.setCellInput(0, 6, 0, '-5');
				},
			],
			[
				'calculate on return to automatic',
				() => {
					session.setCalcMode('auto');
					session.setCellInput(0, 7, 0, '-6');
				},
			],
			[
				'move a format in place',
				() => {
					wb.sheets[0]!.conditionalFormats[0]!.ranges = [column(0, 10)];
				},
			],
			['remove a format', () => session.removeConditionalFormat(0, 1)],
			['edit after removing', () => session.setCellInput(0, 12, 0, '0')],
		];
		let changes = 0;
		let before = paint(new CellViewCache(source));
		expect(paint(kept)).toEqual(before);
		for (const [name, step] of steps) {
			step();
			kept.clear();
			const fresh = paint(new CellViewCache(source));
			expect(paint(kept), name).toEqual(fresh);
			if (fresh.some((view, i) => view !== before[i])) changes++;
			before = fresh;
		}
		// The steps really change what is painted, so stale statistics would show.
		expect(changes).toBeGreaterThanOrEqual(steps.length - 2);
	});
});

it('starts data bars at the side the columns of the window start at', () => {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	putCell(sheet, 0, 0, { value: 1 });
	putCell(sheet, 1, 0, { value: 2 });
	sheet.conditionalFormats.push({
		ranges: [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }],
		rules: [
			{
				type: 'dataBar',
				priority: 1,
				min: { type: 'num', value: '0' },
				max: { type: 'num', value: '4' },
				color: { rgb: 'FF638EC6' },
			},
		],
	} as never);
	const start = (rightToLeft: boolean) =>
		new CellViewCache({
			workbook: () => workbook,
			sheet: () => sheet,
			sheetIndex: () => 0,
			session: () => undefined,
			// A second window can show the same sheet in the other direction.
			sheetView: () => ({ ...sheet.view, rightToLeft }),
		}).get(1, 0)?.dataBar?.direction;
	expect(start(false)).toBe('leftToRight');
	expect(start(true)).toBe('rightToLeft');
});
