import { expect, it } from 'vitest';
import { formatRange, parseRange } from '../../xlsx/address';
import { cellError, type CellValue } from '../../xlsx/model';
import { VbaHostObjects } from './host-objects';
import { excelVbaHost, type VbaWorksheetPort } from './office-excel';
import { VbaRunner } from './runner';
import { channel } from './test-channel';

async function run(body: string[], readOnly = false, used = 'A1:D3') {
	const objects = new VbaHostObjects();
	const cells: CellValue[][] = [
		[1, null, 'text', true],
		[2, null, 8, cellError('#N/A')],
		[3, 'end', '', null],
	];
	const output: string[] = [];
	const writes: string[] = [];
	const selection: string[] = [];
	let batches = 0;
	let reads = 0;
	const sheet: VbaWorksheetPort = {
		name: 'Data',
		usedRange: () => parseRange(used),
		visibility: () => ({
			rowInfo: new Map([[1, { hidden: true }]]),
			columns: [{ min: 1, max: 1, hidden: true }],
		}),
		formula: (row, col) => {
			reads++;
			return col === 2 && row > 0 ? (row === 1 ? '4*2' : '""') : undefined;
		},
		read: (row, col) => cells[row]?.[col] ?? null,
		write: (area, values) => {
			writes.push(formatRange(area));
			for (const [r, row] of values.entries()) {
				const target = cells[area.start.row + r];
				if (!Array.isArray(target)) throw new RangeError('Write outside the test sheet');
				for (const [c, value] of row.entries()) target[area.start.col + c] = value;
			}
		},
		batch: (edit) => {
			batches++;
			edit();
		},
		select: (area, _activate, areas = [area]) => selection.push(...areas.map(formatRange)),
	};
	const bindings = excelVbaHost({
		name: () => 'Grid.xlsm',
		activeSheet: () => 0,
		readOnly: () => readOnly,
		sheets: () => [sheet, { ...sheet, name: 'Other' }],
	})(objects);
	const runner = new VbaRunner({
		start: channel,
		objects,
		debug: (line) => output.push(line.trim()),
	});
	try {
		const source = ['Option Explicit', 'Sub Navigate()', ...body, 'End Sub'].join('\r\n');
		expect(
			(await runner.load({ ...bindings, modules: [{ name: 'Main', kind: 'standard', source }] }))
				.diagnostics,
		).toEqual([]);
		expect(await runner.run('Main.Navigate')).toMatchObject({ ok: true });
		return { output, writes, cells, selection, batches, reads };
	} finally {
		runner.dispose();
	}
}

it('resolves Range.Range A1 text relative to the parent and object endpoints on the sheet', async () => {
	const result = await run([
		'With Range("B2:D3")',
		'Debug.Print .Range("$B$1").Address',
		'Debug.Print .Range("A1","B2").Address',
		'Debug.Print .Range(.Cells(1,1), .Cells(2,2)).Address',
		'.Range("A1,C2") = "updated"',
		'End With',
	]);
	expect(result.output).toEqual(['$C$2', '$B$2:$C$3', '$B$2:$C$3']);
	expect(result.writes).toEqual(['B2', 'D3']);
	expect(result.batches).toBe(1);
	expect(result.cells[1]?.[2]).toBe(8);
});

it('filters formulas, constants, blanks and the last used cell into live selections', async () => {
	const result = await run([
		'Debug.Print Cells.SpecialCells(xlCellTypeLastCell).Address',
		'Debug.Print Cells.SpecialCells(Type:=xlCellTypeFormulas, Value:=xlNumbers).Address',
		'Debug.Print Range("A1:D3").SpecialCells(xlCellTypeFormulas).Address',
		'Debug.Print Cells.SpecialCells(xlCellTypeConstants,xlLogical + xlErrors).Address',
		'Cells.SpecialCells(xlCellTypeConstants,xlNumbers).Select',
		'Cells.SpecialCells(xlCellTypeBlanks).Value = "fill"',
	]);
	expect(result.output).toEqual(['$D$3', '$C$2', '$C$2:$C$3', '$D$1:$D$2']);
	expect(result.selection).toEqual(['A1:A3']);
	expect(result.writes).toEqual(['B1:B2', 'D3']);
	expect(result.batches).toBe(1);
	expect(result.cells[2]).toEqual([3, 'end', '', 'fill']);
});

it('keeps visible multi-area references editable and applies the usual write limit to large selections', async () => {
	const result = await run([
		'Dim part As Range',
		'Set part = Range("A1:D3").SpecialCells(Type:=xlCellTypeVisible)',
		'Debug.Print part.Address',
		'Debug.Print part.CountLarge',
		'part.Value2 = 7',
		'Debug.Print Range("D2").SpecialCells(xlCellTypeVisible).CountLarge',
		'On Error Resume Next',
		'Range("D2").SpecialCells(xlCellTypeVisible).Value = 42',
		'Debug.Print Err.Number',
	]);
	expect(result.output).toEqual(['$A$1,$C$1:$D$1,$A$3,$C$3:$D$3', '6', '17178804225', '1004']);
	expect(result.writes).toEqual(['A1', 'C1:D1', 'A3', 'C3:D3']);
	expect(result.batches).toBe(1);
	expect(result.cells[1]?.[0]).toBe(2);
	expect(result.reads).toBe(0);
});

it('expands a single-cell formula search and includes leading blanks before the used area', async () => {
	const result = await run(
		[
			'Debug.Print Range("Z1").SpecialCells(xlCellTypeFormulas).Address',
			'Debug.Print Range("Z1").SpecialCells(xlCellTypeBlanks).Address',
		],
		false,
		'C2:D3',
	);
	expect(result.output).toEqual(['$C$2:$C$3', '$B$1:$B$2,$D$3']);
});

it('rejects off-grid, cross-sheet, empty and read-only edits', async () => {
	const result = await run(
		[
			'On Error Resume Next',
			'Debug.Print Range("XFD1").Range("B1").Address',
			'Debug.Print Err.Number',
			'Err.Clear',
			'Debug.Print Range("B2").Range(Worksheets(2).Range("A1")).Address',
			'Debug.Print Err.Number',
			'Err.Clear',
			'Debug.Print Range("A1:A3").SpecialCells(xlCellTypeBlanks).Address',
			'Debug.Print Err.Number',
			'Err.Clear',
			'Cells.SpecialCells(xlCellTypeBlanks).Value = 42',
			'Debug.Print Err.Number',
			'Err.Clear',
			'Range("B2").Range("A1") = 42',
			'Debug.Print Err.Number',
		],
		true,
	);
	expect(result.output).toEqual(['1004', '1004', '1004', '1004', '1004']);
	expect(result.writes).toEqual([]);
});

it('checks the combined work limit before probing a large worksheet', async () => {
	const result = await run(
		[
			'On Error Resume Next',
			'Debug.Print Range("A1:A3000,C1:C3000").SpecialCells(xlCellTypeConstants).Address',
			'Debug.Print Err.Number',
		],
		false,
		'A1:D5000',
	);
	expect(result.output).toEqual(['1004']);
	expect(result.reads).toBe(0);
});

it('coalesces consecutive matches without materialising one area per cell', async () => {
	const result = await run(
		['Debug.Print Range("B1:B4096").SpecialCells(xlCellTypeBlanks).Address'],
		false,
		'A1:D4096',
	);
	expect(result.output).toEqual(['$B$1:$B$2,$B$4:$B$4096']);
	expect(result.reads).toBe(4096);
});
