import { describe, expect, it } from 'vitest';
import type { CellValue } from '../../xlsx/model';
import {
	calcVbaModule,
	calcVbaHost,
	VbaHostObjects,
	VbaProtocolError,
	VbaRunner,
	type VbaWorksheetPort,
} from './index';
import { channel } from './test-channel';

const source = (body: string) =>
	'REM  *****  BASIC  *****\nOption VBASupport 1\nOption Explicit\n' + body;
function setup() {
	const cells: CellValue[][] = [
		[1, 2],
		[3, 4],
	];
	let writes = 0,
		readOnly = false;
	const sheet: VbaWorksheetPort = {
		name: 'Sales',
		read: (row, col) => cells[row]?.[col] ?? null,
		write(area, values) {
			writes++;
			for (const [r, row] of values.entries()) {
				const target = cells[area.start.row + r];
				if (!Array.isArray(target)) throw new RangeError('Write outside the test sheet');
				for (const [c, value] of row.entries()) target[area.start.col + c] = value;
			}
		},
	};
	const objects = new VbaHostObjects();
	const bindings = calcVbaHost({
		name: () => 'Sales.ods',
		activeSheet: () => 0,
		readOnly: () => readOnly,
		sheets: () => [sheet],
	})(objects);
	const runner = new VbaRunner({ start: channel, objects });
	return {
		cells,
		runner,
		writes: () => writes,
		lock: () => {
			readOnly = true;
		},
		load: async (body: string) => {
			const module = calcVbaModule('Module1', source(body));
			const loaded = await runner.load({ ...bindings, modules: [module] });
			expect(loaded.diagnostics).toEqual([]);
		},
	};
}

describe('Calc macros in VBA compatibility mode', () => {
	it('matches the native Calc acceptance example for empty, numeric and text cells', async () => {
		const h = setup();
		try {
			h.cells[0] = [null, null];
			h.cells[1] = [null, null];
			await h.load(`Function Report() As Variant
Dim sheet As Object
Set sheet = ThisComponent.Sheets.getByIndex(0)
sheet.getCellByPosition(1, 0).Value = 12
sheet.getCellRangeByName("A2").String = "Sales"
Report = sheet.getCellRangeByName("A1:B2").getDataArray()
End Function`);
			const empty = { t: 'string', v: '' };
			expect(await h.runner.run('Report')).toMatchObject({
				ok: true,
				value: {
					t: 'array',
					items: [
						{ t: 'array', items: [empty, { t: 'double', v: 12 }] },
						{ t: 'array', items: [{ t: 'string', v: 'Sales' }, empty] },
					],
				},
			});
		} finally {
			h.runner.dispose();
		}
	});
	it('only adapts an explicit header directive and preserves procedure positions', () => {
		const input =
			"\ufeff' notes\r\nOption Explicit\r\n  Option VBASupport 1 'yes\r\nSub M()\r\nEnd Sub";
		const { source: code } = calcVbaModule('Tools', input);
		expect(code.indexOf('Sub M')).toBe(input.indexOf('Sub M'));
		expect(code.split('\r\n')[2]).toBe("' Option VBASupport 1 'yes");
		for (const bad of [
			'Option VBASupport 0',
			'Option VBASupport 10',
			"'Option VBASupport 1",
			'Sub M()\nOption VBASupport 1\nEnd Sub',
			'Option VBASupport 1: Stop',
			' '.repeat(2 * 1024 * 1024 + 1),
		])
			expect(() => calcVbaModule('Tools', bad)).toThrow(VbaProtocolError);
	});
	it('uses zero-based column and row coordinates against the same cells as Excel', async () => {
		const h = setup();
		try {
			await h.load(`Function Report() As String
Dim s As Object, c As Object
Set s = ThisComponent.getSheets().getByIndex(0)
Set c = s.getCellByPosition(1, 0)
c.setValue 10
s.getCellRangeByName("A2").String = "Total"
ThisComponent.CurrentController.ActiveSheet.getCellByPosition(1, 1).Value = WorksheetFunction.Sum(Range("A1:B1"))
Report = ThisComponent.Sheets.getByName("Sales").Name & ":" & s.getCellByPosition(0,1).getString() & ":" & c.Value
End Function`);
			expect(await h.runner.run('Report')).toMatchObject({
				status: 'completed',
				value: { t: 'string', v: 'Sales:Total:10' },
			});
			expect(h.cells).toEqual([
				[1, 10],
				['Total', 11],
			]);
		} finally {
			h.runner.dispose();
		}
	});
	it('copies nested row arrays and validates a complete rectangle before writing', async () => {
		const h = setup();
		try {
			await h.load(`Sub Fill()
Dim r As Object
Set r = ThisComponent.Sheets.getByIndex(0).getCellRangeByPosition(0, 0, 1, 1)
r.setDataArray Array(Array(5, "x"), Array(7, 8))
r.DataArray = r.getDataArray()
End Sub
Sub Bad()
ThisComponent.Sheets.getByIndex(0).getCellRangeByName("A1:B2").DataArray = Array(Array(1,2), Array(3))
End Sub`);
			expect(await h.runner.run('Fill')).toMatchObject({ status: 'completed' });
			expect(h.cells).toEqual([
				[5, 'x'],
				[7, 8],
			]);
			expect(h.writes()).toBe(2);
			expect(await h.runner.run('Bad')).toMatchObject({
				status: 'runtime',
				error: { number: 1004 },
			});
			h.lock();
			expect(await h.runner.run('Fill')).toMatchObject({
				status: 'runtime',
				error: { number: 1004 },
			});
			expect(h.writes()).toBe(2);
		} finally {
			h.runner.dispose();
		}
	});
	it('refuses stale or invalid targets, oversized reads and unavailable services', async () => {
		const h = setup();
		try {
			const examples = [
				'ThisComponent.Sheets.getByIndex(1).getCellByPosition(0,0).Value = 9',
				'ThisComponent.Sheets.getByIndex(0).getCellByPosition(-1,0).Value = 9',
				'ThisComponent.Sheets.getByIndex(0).getCellRangeByName("A1:B2").getCellByPosition(2,0).Value = 9',
				'Dim data As Variant\ndata = ThisComponent.Sheets.getByIndex(0).getCellRangeByName("A1:B3000").DataArray',
				'ThisComponent.store',
				'ThisComponent.Sheets.getByIndex(0).getCellByPosition(0,0).String = "bad"',
			];
			await h.load(examples.map((line, i) => `Sub M${i}()\n${line}\nEnd Sub`).join('\n'));
			h.lock();
			for (const [i, number] of [9, 9, 9, 1004, 438, 1004].entries())
				expect(await h.runner.run('M' + i)).toMatchObject({ status: 'runtime', error: { number } });
			expect(h.writes()).toBe(0);
		} finally {
			h.runner.dispose();
		}
	});
});
