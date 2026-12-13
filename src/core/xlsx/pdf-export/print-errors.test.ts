import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { getValue, putCell } from '../cells';
import { createEditSession } from '../edit/session';
import { cellError } from '../model';
import { saveOds } from '../ods/write';
import { loadXlsx } from '../read';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write';
import { exportXlsxPdf } from './index';

it.each([
	['displayed', ['#DIV/0!', '#N/A', '#DIV/0!']],
	['blank', ['#DIV/0!']],
	['dash', ['--', '--', '#DIV/0!']],
	['NA', ['#N/A', '#N/A', '#DIV/0!']],
] as const)(
	'round-trips and prints cell errors as %s without changing source cells',
	async (errors, expected) => {
		const original = createWorkbook();
		const edit = createEditSession(original);
		edit.setPageSetup(0, { errors });
		const sheet = original.sheets[0]!;
		putCell(sheet, 0, 0, { value: cellError('#DIV/0!'), formula: '1/0' });
		putCell(sheet, 1, 0, { value: cellError('#N/A'), formula: 'NA()' });
		putCell(sheet, 2, 0, { value: '#DIV/0!' });
		const workbook = await loadXlsx(await saveXlsx(original));
		expect(workbook.sheets[0]?.pageSetup?.errors).toBe(errors);
		const { bytes, report } = await exportXlsxPdf(workbook);
		expect(report.omitted).toEqual([]);
		const { spans } = await (await openPdf(bytes)).page(0);
		expect(spans.map(({ text }) => text)).toEqual(expected);
		expect(getValue(workbook.sheets[0]!, 0, 0)).toEqual(cellError('#DIV/0!'));
		expect(workbook.sheets[0]?.rows.get(0)?.get(0)?.formula).toBe('1/0');
	},
);

it('can clear a loaded printed error setting and warns before losing it to ODS', async () => {
	const original = createWorkbook();
	createEditSession(original).setPageSetup(0, { errors: 'dash' });
	const workbook = await loadXlsx(await saveXlsx(original));
	const warnings: string[] = [];
	await saveOds(workbook, { onLoss: (messages) => warnings.push(...messages) });
	expect(warnings).toContain('The cell error printing setting is not preserved in .ods.');
	delete workbook.sheets[0]!.pageSetup!.errors;
	expect((await loadXlsx(await saveXlsx(workbook))).sheets[0]?.pageSetup?.errors).toBeUndefined();
});
