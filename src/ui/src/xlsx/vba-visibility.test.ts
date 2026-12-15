// @vitest-environment jsdom
import { expect, it } from 'vitest';
import { getCell } from 'ooxml-core/xlsx';
import { VbaRunner, VbaHostObjects } from 'ooxml-core/vba/run';
import { testVbaWorker } from '../vba/__fixtures__/worker';
import { shellFixture } from './test-support/shell';
import { workbookVbaHost } from './vba-host';

it('uses live row and column visibility for macro edits and undoes the four areas together', async () => {
	const { core, host } = shellFixture();
	const sheet = core.workbook!.sheets[0]!;
	const objects = new VbaHostObjects();
	const workbook = workbookVbaHost(core)(objects);
	const lines: string[] = [];
	const runner = new VbaRunner({
		objects,
		start: testVbaWorker,
		debug: (line) => lines.push(line.trim()),
	});
	try {
		const result = await runner.load({
			...workbook,
			modules: [
				{
					name: 'Module1',
					kind: 'standard',
					source: `Option Explicit
Public Sub Highlight()
 Dim part As Range
 Set part = Range("B2:E5").SpecialCells(xlCellTypeVisible)
 Debug.Print part.Address
 part.Value = "shown"
End Sub`,
				},
			],
		});
		expect(result.diagnostics).toEqual([]);
		sheet.rowInfo.set(2, { hidden: true, filteredOut: true });
		sheet.columns.push({ min: 3, max: 3, hidden: true });
		expect(await runner.run('Highlight')).toMatchObject({ ok: true });
		expect(lines).toEqual(['$B$2:$C$2,$E$2,$B$4:$C$5,$E$4:$E$5']);
		const read = (row: number, col: number) => getCell(sheet, row, col)?.value ?? null;
		for (let row = 1; row <= 4; row++)
			for (let col = 1; col <= 4; col++)
				expect(read(row, col)).toBe(row === 2 || col === 3 ? null : 'shown');
		core.session!.undo();
		expect([read(1, 1), read(1, 4), read(3, 2), read(4, 4)]).toEqual([null, null, null, null]);
		sheet.rowInfo.delete(2);
		sheet.columns.length = 0;
		expect(await runner.run('Highlight')).toMatchObject({ ok: true });
		expect(lines.at(-1)).toBe('$B$2:$E$5');
		expect(read(2, 3)).toBe('shown');
	} finally {
		runner.dispose();
		core.vba.destroy();
		host.remove();
	}
});
