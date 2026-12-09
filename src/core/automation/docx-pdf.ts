import { loadDocx } from '../docx/parse';

/** Pages to write, 1-based and inclusive. */
export interface DocxPdfPages {
	from: number;
	to: number;
}

/**
 * Word's Save as PDF without a browser: the document laid out as Print Layout shows it, tracked
 * changes accepted, with real text. Fonts the document embeds are used; other families are measured
 * with estimated metrics and written with a standard PDF font, which the report lists, so line and
 * page breaks can differ from Word's.
 */
export async function exportDocxToPdf(
	bytes: Uint8Array,
	{ pages }: { pages?: DocxPdfPages | undefined } = {},
) {
	const { model } = await loadDocx(bytes);
	// The writer loads on first use, so the automation entry does not carry it.
	const { exportDocxPdf } = await import('../docx/pdf-export/index');
	const { bytes: pdf, report } = await exportDocxPdf(model, pages ? { pages } : {});
	return { bytes: new Uint8Array(pdf), report, warnings: model.warnings };
}
