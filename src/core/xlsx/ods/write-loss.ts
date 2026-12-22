// What a save to .ods cannot hold, as plain-language messages for the `onLoss` callback.
import type { Workbook } from '../model';
import { isWritableShape } from './write-shapes';

/** Adds one message to `loss` for each kind of feature `workbook` uses that .ods does not keep. */
export function reportLosses(workbook: Workbook, loss: Set<string>, selectedBasic = false): void {
	const sheets = workbook.sheets;
	if (workbook.hasCustomRibbon) loss.add('Excel ribbon customizations are not saved in .ods.');
	if (sheets.some((sheet) => sheet.namedSheetViews?.length))
		loss.add('Only the Default sheet view is saved in .ods.');
	if (workbook.structureLocked && (workbook.workbookPasswordHash || workbook.workbookModernHash))
		loss.add('The workbook structure password is not saved in .ods.');
	if (sheets.some((sheet) => sheet.state === 'veryHidden'))
		loss.add('Very hidden sheets are saved as hidden in .ods.');
	if (workbook.format === 'xlam' || (workbook.format === 'xls' && workbook.legacyAddin))
		loss.add('Excel add-in functionality is not saved in .ods.');
	if (
		workbook.vba?.hasProject ||
		workbook.vba?.macroSheets ||
		workbook.vba?.suspicious ||
		(workbook.format !== 'ods' && workbook.requiresMacroCopy)
	)
		loss.add('VBA projects and macro sheets are not preserved in .ods.');
	if (selectedBasic)
		loss.add(
			'Only the selected Basic modules are copied to .ods. Other scripts, event bindings and dialogs are omitted.',
		);
	else if (workbook.format === 'ods' && workbook.requiresMacroCopy)
		loss.add('Basic modules, other scripts, event bindings and dialogs are omitted from .ods.');
	if (
		sheets.some((s) =>
			s.drawings.some((d) => d.kind !== 'image' && d.kind !== 'chart' && !isWritableShape(d)),
		)
	)
		loss.add('Some shapes and other drawing objects are not saved in .ods.');
	if (sheets.some((s) => s.tables.length))
		loss.add(
			'Excel tables use named database ranges in .ods. Table styles and automatic totals are not retained.',
		);
	if (sheets.some((s) => s.preserved.has('source:unsupportedPivotNames') && !s.odsReports?.length))
		loss.add('Unsupported Excel PivotTables are saved as cells in .ods.');
	if (
		sheets.some(
			({ protection }) =>
				(!protection?.odfKey && (protection?.passwordHash || protection?.modernHash)) ||
				protection?.allow?.length,
		)
	)
		loss.add('Sheet passwords and custom protection permissions are not saved in .ods.');
	const kept = (name: string, text: string) =>
		sheets.some((s) => s.preserved.get(name)?.some((xml) => xml.includes(text)));
	if (kept('extLst', 'sparklineGroup')) loss.add('Sparklines are not saved in .ods.');
	if (kept('protectedRanges', 'protectedRange'))
		loss.add('Ranges that can be edited on a protected sheet are not saved in .ods.');
	const notes = sheets.flatMap((s) => s.comments);
	if (notes.some((note) => note.replies?.length || note.resolved !== undefined))
		loss.add('Replies and the state of comments are not saved in .ods.');
	if (notes.some((note) => note.richText?.length || note.phonetic))
		loss.add('Notes are saved in .ods without their formatting.');
	if (sheets.some((s) => s.scenarios)) loss.add('Scenarios are not saved in .ods.');
	if (sheets.some((s) => s.customViews?.length)) loss.add('Custom views are not saved in .ods.');
	if (sheets.some((s) => s.backgroundPicture))
		loss.add('Sheet background pictures are not saved in .ods.');
	if (workbook.dataConnections?.connections.length)
		loss.add('Data connections are not saved in .ods. Their tables keep the loaded values.');
	if (sheets.some((s) => s.headerFooterImages))
		loss.add('Header and footer pictures are not saved in .ods.');
}
