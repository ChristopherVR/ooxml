import { afterEach, describe, expect, it } from 'vitest';
import type { CellRange } from '../../xlsx/address';
import {
	basicVbaModule,
	calcVbaHost,
	VbaHostObjects,
	VbaRunner,
	type VbaWorksheetPort,
} from './index';
import { channel } from './test-channel';

const runs: VbaRunner[] = [];
afterEach(() => {
	for (const r of runs.splice(0)) r.dispose();
});

async function load(body: string) {
	let active = 0;
	let selection: CellRange | undefined;
	let writes = 0;
	const sheets: VbaWorksheetPort[] = ['First', 'Second'].map((name, index) => ({
		name,
		identity: {},
		read: (r, c) => r * 10 + c,
		write: () => {
			writes++;
		},
		usedRange: () => ({ start: { col: 2, row: 3 }, end: { col: 4, row: 6 } }),
		activate: () => {
			active = index;
		},
		select: (area) => {
			selection = area;
		},
	}));
	const objects = new VbaHostObjects();
	const host = calcVbaHost({
		name: () => 'Calc.ods',
		activeSheet: () => active,
		sheets: () => sheets,
		selection: () => selection,
		readOnly: () => true,
	})(objects);
	const runner = new VbaRunner({ start: channel, objects });
	runs.push(runner);
	const module = basicVbaModule('Tools', 'Option VBASupport 1\nOption Explicit\n' + body);
	expect((await runner.load({ ...host, modules: [module] })).diagnostics).toEqual([]);
	return { runner, sheets, active: () => active, selection: () => selection, writes: () => writes };
}

describe('Calc range cursors and selection', () => {
	it('navigates the used area and resolves cell and range addresses through the controller', async () => {
		const h = await load(`Function Inspect() As String
Dim ctl As Object, s As Object, cur As Object, a As Object, c As Object
Set ctl = ThisComponent.CurrentController
Set s = ThisComponent.Sheets.getByIndex(1)
ctl.setActiveSheet s
Set cur = ctl.ActiveSheet.createCursor()
cur.gotoStartOfUsedArea False
cur.gotoEndOfUsedArea True
If Not ctl.select(cur) Then Exit Function
Set a = ThisComponent.getCurrentSelection().getRangeAddress()
Set c = ctl.getSelection().getCellByPosition(1, 1)
Inspect = a.Sheet & ":" & a.StartColumn & ":" & a.StartRow & ":" & a.EndColumn & ":" & a.EndRow & ":" & c.CellAddress.Column & ":" & c.getCellAddress().Row & ":" & c.Value
End Function`);
		expect(await h.runner.run('Inspect')).toMatchObject({
			ok: true,
			value: { t: 'string', v: '1:2:3:4:6:3:4:43' },
		});
		expect(h.active()).toBe(1);
		expect(h.selection()).toEqual({ start: { col: 2, row: 3 }, end: { col: 4, row: 6 } });
		expect(h.writes()).toBe(0);
	});

	it('matches native expansion from the whole sheet and from beyond the used area', async () => {
		const h = await load(`Function Inspect() As String
Dim s As Object, c As Object, a As Object, b As Object
Set s = ThisComponent.Sheets.getByIndex(0)
Set c = s.createCursor()
c.gotoEndOfUsedArea True
Set a = c.RangeAddress
Set c = s.createCursorByRange(s.getCellRangeByName("F10:H17"))
c.gotoEndOfUsedArea True
Set b = c.RangeAddress
Inspect = a.StartRow & ":" & a.EndRow & ":" & b.StartColumn & ":" & b.StartRow & ":" & b.EndColumn & ":" & b.EndRow
End Function`);
		expect(await h.runner.run('Inspect')).toMatchObject({
			ok: true,
			value: { t: 'string', v: '0:6:4:6:5:9' },
		});
	});

	it('moves a cursor independently of the source range and snapshots its address', async () => {
		const h = await load(`Function Inspect() As String
Dim s As Object, c As Object, r As Object, a As Object
Set s = ThisComponent.Sheets.getByIndex(0)
Set r = s.getCellRangeByName("A1:B2")
Set c = s.createCursorByRange(r)
Set a = c.RangeAddress
c.gotoEndOfUsedArea False
Inspect = a.EndRow & ":" & r.RangeAddress.EndRow & ":" & c.RangeAddress.EndRow & ":" & c.getCellByPosition(0,0).Value
End Function`);
		expect(await h.runner.run('Inspect')).toMatchObject({
			ok: true,
			value: { t: 'string', v: '1:1:6:64' },
		});
	});

	it('refuses foreign and cross-sheet ranges, stale handles, unbounded reads and writes to read-only documents', async () => {
		const h = await load(`Dim c As Object
Sub Foreign()
Set c=ThisComponent.Sheets.getByIndex(0).createCursorByRange(Range("A1"))
End Sub
Sub Other()
Set c=ThisComponent.Sheets.getByIndex(0).createCursorByRange(ThisComponent.Sheets.getByIndex(1).getCellByPosition(0,0))
End Sub
Sub Keep()
Set c=ThisComponent.Sheets.getByIndex(0).createCursor()
End Sub
Sub Huge()
Debug.Print c.DataArray
End Sub
Sub WriteData()
c.gotoStartOfUsedArea False
c.setDataArray Array(Array(4))
End Sub
Sub Inspect()
Debug.Print c.RangeAddress.EndRow
End Sub`);
		expect((await h.runner.run('Keep')).ok).toBe(true);
		for (const method of ['Foreign', 'Other', 'Huge', 'WriteData'])
			expect(await h.runner.run(method)).toMatchObject({
				status: 'runtime',
				error: { number: 1004 },
			});
		h.sheets.shift();
		expect(await h.runner.run('Inspect')).toMatchObject({
			status: 'runtime',
			error: { number: 5825 },
		});
		expect(h.writes()).toBe(0);
		expect(h.selection()).toBeUndefined();
	});
});
