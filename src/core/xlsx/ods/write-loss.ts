// What a save to .ods cannot hold, as plain-language messages for the `onLoss` callback.
import type { Workbook } from '../model';

/** Adds one message to `loss` for each kind of feature `workbook` uses that .ods does not keep. */
export function reportLosses(workbook: Workbook, loss: Set<string>): void {
	const sheets = workbook.sheets;
	if (workbook.format === 'xlam') loss.add('Excel add-in functionality is not saved in .ods.');
	if (workbook.vba?.hasProject || workbook.vba?.macroSheets)
		loss.add('VBA projects and macro sheets are not preserved in .ods.');
	if (sheets.some((s) => s.drawings.length || s.tables.length || s.pivotTables?.length))
		loss.add('Charts, pictures, shapes, tables and PivotTables are not saved in .ods.');
	if (sheets.some((s) => s.conditionalFormats.length))
		loss.add('Conditional formatting is not saved in .ods.');
	if (sheets.some((s) => s.dataValidations.length))
		loss.add('Data validation is not saved in .ods.');
	if (sheets.some((s) => s.protection)) loss.add('Sheet protection is not saved in .ods.');
	if (sheets.some((s) => s.autoFilter)) loss.add('AutoFilters are not saved in .ods.');
	if (
		sheets.some(
			(s) =>
				s.columns.some((c) => c.outlineLevel) ||
				[...s.rowInfo.values()].some((r) => r.outlineLevel),
		)
	)
		loss.add('Row and column groups are not saved in .ods.');
	if (sheets.some((s) => [...s.rowInfo.values()].some((r) => r.styleId)))
		loss.add('Formatting of whole rows is not saved in .ods.');
	if (sheets.some((s) => s.pageSetup || s.printOptions || s.headerFooterImages))
		loss.add('Page setup and print settings are not saved in .ods.');
}
