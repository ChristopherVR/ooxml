// A host of its own that passes no `extras`: what it was given in released versions stays there.
import { expect, it } from 'vitest';
import { parseRange, type CellAddress } from '../../xlsx/address';
import { VbaHostObjects } from './host-objects';
import { excelVbaHost } from './office-excel';
import { VbaRunner } from './runner';
import { channel } from './test-channel';

it('answers SpecialCells, Find, FindNext and FindPrevious without extras', async () => {
	const cells = ['foo', null, 'foo', 'bar', 'foo'];
	const output: string[] = [];
	const objects = new VbaHostObjects();
	const bindings = excelVbaHost({
		name: () => 'Plain.xlsm',
		activeSheet: () => 0,
		readOnly: () => false,
		sheets: () => [
			{
				name: 'Data',
				usedRange: () => parseRange('A1:A5'),
				formula: () => undefined,
				read: (row, col) => (col ? null : (cells[row] ?? null)),
				write: () => undefined,
				find(area, { text }, after, previous): CellAddress | undefined {
					const step = previous ? cells.length - 1 : 1;
					let row = after.row;
					for (let i = 0; i < cells.length; i++) {
						row = (row + step) % cells.length;
						if (cells[row] === text) return { row, col: area.start.col };
					}
					return undefined;
				},
			},
		],
	})(objects);
	const runner = new VbaRunner({
		start: channel,
		objects,
		debug: (line) => output.push(line.trim()),
	});
	try {
		const source = `Option Explicit
Sub Search()
Dim hit As Range
With Range("A1:A5")
Debug.Print .SpecialCells(xlCellTypeBlanks).Address
Debug.Print .SpecialCells(Type:=xlCellTypeConstants, Value:=xlTextValues).Address
Set hit = .Find(What:="foo", LookIn:=xlValues, LookAt:=xlWhole)
Debug.Print hit.Address
Set hit = .FindNext(hit)
Debug.Print hit.Address
Set hit = .FindPrevious(hit)
Debug.Print hit.Address
Debug.Print .Find("none") Is Nothing
End With
On Error Resume Next
Range("A1").Sort Range("A1")
Debug.Print Err.Number
End Sub`;
		const loaded = await runner.load({
			...bindings,
			modules: [{ name: 'Main', kind: 'standard', source }],
		});
		expect(loaded.diagnostics).toEqual([]);
		expect(await runner.run('Main.Search')).toMatchObject({ ok: true });
	} finally {
		runner.dispose();
	}
	expect(output).toEqual(['$A$2', '$A$1,$A$3:$A$5', '$A$3', '$A$5', '$A$3', 'True', '438']);
});
