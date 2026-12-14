import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { readVbaProject, saveVbaProject } from '../index';
import { cellError, type CellValue } from '../../xlsx/model';
import { VbaHostObjects } from './host-objects';
import { excelVbaHost } from './office-excel';
import { VbaRunner } from './runner';
import { channel } from './test-channel';

function host() {
	const objects = new VbaHostObjects();
	const cells: CellValue[][] = [[3, cellError('#N/A')], ['a'], [true], [5], [7]];
	const bindings = excelVbaHost({
		name: () => 'Stats.xlsm',
		activeSheet: () => 0,
		readOnly: () => false,
		sheets: () => [
			{
				name: 'Data',
				read: (row, col) => cells[row]?.[col] ?? null,
				write: (area, values) => {
					cells[area.start.row]![area.start.col] = values[0]![0]!;
				},
			},
		],
	})(objects);
	const runner = new VbaRunner({ start: channel, objects });
	return { cells, bindings, runner };
}

describe('Excel worksheet functions', () => {
	it('runs the saved procedure from an Office workbook via the macro worker', async () => {
		const bytes = new Uint8Array(
			readFileSync(new URL('../__fixtures__/vba-excel.xlsm', import.meta.url)),
		);
		const read = await readVbaProject(bytes);
		if (read.status !== 'ok') throw Error(read.status);
		read.project.setModuleCode(
			'Module1',
			[
				'Option Explicit',
				'Public Sub Report()',
				'Dim stats As WorksheetFunction',
				'Set stats = Application.WorksheetFunction',
				'Range("C1").Value = stats.Sum(Range("A1:A3"), True, "2", Array(2, "4", True))',
				'Range("C2").Value = WorksheetFunction.Average(Range("A1:A5"))',
				'Range("C3").Value = Application.Sum(Range("A1,A4:A5"))',
				'End Sub',
			].join('\r\n'),
		);
		const saved = await saveVbaProject(bytes, read.project);
		const reopened = await readVbaProject(saved.bytes);
		if (reopened.status !== 'ok') throw Error(reopened.status);
		const { cells, bindings, runner } = host();
		try {
			const modules = reopened.project
				.runnableModules()
				.map(({ name, kind, source }) => ({ name, kind, source }));
			expect((await runner.load({ ...bindings, modules })).diagnostics).toEqual([]);
			expect(await runner.run('Module1.Report')).toMatchObject({ status: 'completed' });
			expect(cells.slice(0, 3).map((row) => row[2])).toEqual([8, 5, 15]);
		} finally {
			runner.dispose();
		}
	});

	it('distinguishes Application error values from WorksheetFunction exceptions and bounds total work', async () => {
		const { bindings, runner } = host();
		const probes = [
			'Application.Sum(Range("B1"))',
			'Application.Average(Range("C1"))',
			'Application.Sum("a")',
			'WorksheetFunction.Sum(Range("B1"))',
			'Application.Count(Empty, True, "2", "x", CVErr(2042))',
			'WorksheetFunction.CountA(Range("A1:B3"))',
			'Application.Average(Empty, 2)',
			'Application.Sum(Range("A1:A3000"), Range("B1:B3000"))',
			'Application.Sum(Range("A:A"))',
			'Application.Median(Array(1, 5, 2))',
			'Application.Product(Range("A1:A4"))',
			'Application.Min(Range("A1:A5")) + Application.Max(Range("A1:A5"))',
			'Application.StDev(1, 2, 3)',
			'Application.VarP(1, 3)',
			'Application.Mode(1, 2, 2)',
			'Application.Average(1, , 5)',
			'Application.Average(2, Null)',
			'Application.Average(Null, 2)',
			'Application.Sum(Null)',
			'Application.Count(Array(Empty, True, "1"))',
			'Application.CountA(Array(Empty, True, "1"))',
			'Application.Average(Array(Empty, 2))',
			'Application.Sum(Array(1, Null))',
		];
		try {
			const source = probes
				.map((expr, i) => `Function Probe${i}()\r\nProbe${i} = ${expr}\r\nEnd Function\r\n`)
				.join('');
			expect(
				(await runner.load({ ...bindings, modules: [{ name: 'Tools', kind: 'standard', source }] }))
					.diagnostics,
			).toEqual([]);
			const results = [];
			for (const i of probes.keys()) {
				const result = await runner.run('Probe' + i);
				results.push(result.ok ? result.value : result.error?.number);
			}
			const error = (v: number) => ({ t: 'error', v });
			const num = (v: number) => ({ t: 'double', v });
			expect(results).toEqual([
				error(2042),
				error(2007),
				error(2015),
				1004,
				num(3),
				num(4),
				num(1),
				1004,
				1004,
				num(2),
				num(15),
				num(10),
				num(1),
				num(1),
				num(2),
				num(2),
				num(2),
				num(1),
				1004,
				num(0),
				num(3),
				num(2),
				13,
			]);
		} finally {
			runner.dispose();
		}
	});
});
