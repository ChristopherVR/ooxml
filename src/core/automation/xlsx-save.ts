import { requiresMacroCopy } from '../xlsx/document-modules';
import { worksheetProjectOptions } from '../xlsx/load/worksheet-project';
import type { Workbook } from '../xlsx/model';
import { saveXlsx, type SaveXlsxOptions } from '../xlsx/write/save';
import { xlsxSaveExtension } from '../xlsx/write/vba';

/** Automation can replace the original. Resolve worksheet modules during proposal review so
 * an edit that would break a binding or invalidate a signature is refused before approval. */
export async function automationWorkbookOptions(book: Workbook): Promise<SaveXlsxOptions> {
	if (book.source) {
		const { inspectSignatureParts } = await import('../opc/signature/package');
		const { mapPackageReader } = await import('../opc/vba-reader');
		if ((await inspectSignatureParts(mapPackageReader(book.source.parts))).hasSignatures)
			throw new Error(
				'Editing this signed workbook requires a separate copy to keep its signature.',
			);
	}
	const { options, bindings } = await worksheetProjectOptions(book);
	if (requiresMacroCopy(bindings))
		throw new Error(
			'This edit cannot preserve the original workbook’s macro content and sheet bindings.',
		);
	return options;
}

export async function saveAutomationWorkbook(book: Workbook, options: SaveXlsxOptions) {
	return {
		bytes: await saveXlsx(book, options),
		outputExtension: `.${xlsxSaveExtension(book, options)}`,
	};
}
