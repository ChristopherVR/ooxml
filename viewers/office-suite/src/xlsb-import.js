// Store the converted copy under the package type the Excel writer produces.
import { saveXlsx, xlsxSaveExtension } from 'ooxml-core/xlsx';
import { loadWorkbook } from 'ooxml-core/xlsx/load';

/** Only the reader can establish the source type, add-in marker and project bindings. */
export async function convertXlsb(name, bytes, confirmCopy) {
	const workbook = await loadWorkbook(bytes, { fileName: name });
	const addin = workbook.format === 'xls' && workbook.legacyAddin;
	if (workbook.format !== (/\.xlsb$/i.test(name) ? 'xlsb' : 'xls'))
		throw new Error(
			'This file does not match its Excel binary format. Keep the original and check the extension.',
		);
	if (/\.xla$/i.test(name) && !addin)
		throw new Error(
			'This file has no confirmed Excel add-in marker. Keep the original and check the extension.',
		);
	if (addin && (!workbook.vba?.trusted || workbook.vba.suspicious || workbook.vba.macroSheets))
		throw new Error(
			'The add-in project cannot be carried into an .xlam copy. Keep the original .xla file.',
		);
	const extension = xlsxSaveExtension(workbook);
	const target = name.replace(/\.xl(?:sb?|a)$/i, `.${extension}`);
	const warnings = workbook.warnings;
	if (confirmCopy && !(await confirmCopy(name, target, warnings))) return;
	return {
		name: target,
		bytes: await saveXlsx(workbook),
		warnings,
	};
}
