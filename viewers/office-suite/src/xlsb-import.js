// Store the converted copy under the package type the Excel writer produces.

/**
 * Only the reader can establish the source type, add-in marker and project bindings. The reader and
 * the writer load here, not at the top, so the start screen does not download the names of the
 * files they are made of (see merge-engines.js), and both before anything is asked or written. Each
 * import is destructured on its own, which lets the bundle leave the rest of the entry out.
 */
export async function convertXlsb(name, bytes, confirmCopy) {
	const { loadWorkbook } = await import('ooxml-core/xlsx/load');
	const { saveXlsx, xlsxSaveExtension } = await import('ooxml-core/xlsx');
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
	// Only write the workbook if the user asks for a preview or accepts the copy.
	let output;
	const getBytes = () => (output ??= saveXlsx(workbook));
	if (confirmCopy && !(await confirmCopy(name, target, warnings, 'Excel', getBytes))) return;
	return {
		name: target,
		bytes: await getBytes(),
		warnings,
	};
}
