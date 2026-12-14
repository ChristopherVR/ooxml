import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { calcVbaHost, calcVbaModule, VbaHostObjects, VbaRunner } from '../../vba/run';
import { channel } from '../../vba/run/test-channel';
import { putCell } from '../cells';
import { loadOds, readOdsBasicModule, saveOds } from './index';
import { odsPackage, table } from './test-support';

const marker =
	'<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">';
const basic = `<?xml version="1.0" encoding="UTF-8"?>
${marker}
<script:module xmlns:script="http://openoffice.org/2000/script" script:name="Totals" script:language="StarBasic" script:moduleType="normal">Option VBASupport 1
Option Explicit
Sub Report()
Dim s As Object
Set s = ThisComponent.Sheets.getByIndex(0)
s.getCellByPosition(1, 0).String = "R&amp;D"
s.getCellByPosition(0, 1).Value = Application.Sum(Range("A1"), 5)
End Sub
</script:module>`;
async function spreadsheet(xml = basic) {
	const body = table(
		'<table:table-row><table:table-cell office:value-type="float" office:value="8"/></table:table-row>',
	);
	const zip = await JSZip.loadAsync(await odsPackage({ body }));
	zip.file('Basic/Standard/Totals.xml', xml);
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

describe('explicit Calc Basic source reading', () => {
	it('loads data without running code, then runs one requested module and saves a separate data copy', async () => {
		const bytes = await spreadsheet();
		const book = await loadOds(bytes);
		expect(book.requiresMacroCopy).toBe(true);
		const sheet = book.sheets[0]!;
		const module = calcVbaModule('Totals', await readOdsBasicModule(bytes, 'Totals'));
		const objects = new VbaHostObjects();
		const host = calcVbaHost({
			name: () => 'Totals.ods',
			activeSheet: () => 0,
			readOnly: () => false,
			sheets: () => [
				{
					name: sheet.name,
					read: (r, c) => sheet.rows.get(r)?.get(c)?.value ?? null,
					write: ({ start }, data) => putCell(sheet, start.row, start.col, { value: data[0]![0]! }),
				},
			],
		})(objects);
		const runner = new VbaRunner({ objects, start: channel });
		try {
			expect((await runner.load({ ...host, modules: [module] })).diagnostics).toEqual([]);
			expect(sheet.rows.get(0)?.get(1)).toBeUndefined();
			expect(await runner.run('Totals.Report')).toMatchObject({ status: 'completed' });
		} finally {
			runner.dispose();
		}
		const copy = await loadOds(await saveOds(book));
		expect(copy.sheets[0]!.rows.get(0)?.get(1)?.value).toBe('R&D');
		expect(copy.sheets[0]!.rows.get(1)?.get(0)?.value).toBe(13);
		expect(copy.requiresMacroCopy).not.toBe(true);
	});
	it('limits the package and reads only the requested plaintext standard module', async () => {
		const bytes = await spreadsheet();
		await expect(readOdsBasicModule(bytes, 'Totals', '../Standard')).rejects.toThrow();
		await expect(readOdsBasicModule(bytes, 'Missing')).rejects.toThrow();
		await expect(
			readOdsBasicModule(bytes, 'Totals', 'Standard', { maxPartBytes: 128 }),
		).rejects.toThrow();
		for (const bad of [
			basic.replace('StarBasic', 'Other'),
			basic.replace('normal', 'document'),
			basic.replace('Totals', 'Other'),
			basic.replace(marker, '<!DOCTYPE script:module SYSTEM "other.dtd">'),
			basic.replace('End Sub', '<unknown/>'),
		])
			await expect(readOdsBasicModule(await spreadsheet(bad), 'Totals')).rejects.toThrow();
	});
});
