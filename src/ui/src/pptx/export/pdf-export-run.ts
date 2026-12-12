/**
 * File > Save as PDF as every binding runs it: vector pages (`exportSlidesVectorPdf`) unless
 * Options > Advanced > "Save slides as pictures" asks for the earlier one-picture-per-slide
 * export, which the binding keeps as `pictures`. Framework-free: the binding supplies its own
 * capture stage, picture export, download and toast stack.
 */
import type { PdfFontFile } from 'ooxml-core/pdf/write';

import { mergePdfFonts } from '../../fonts/host-fonts';
import type { PdfExportSettings } from '../render/options/viewer-options-apply';
import type { CompatibilityWarningToast } from '../render/compatibility-warning-toasts';
import { PDF_EXPORT_NOTICE_ID, pdfExportNoticeToast } from './pdf-export-notice';
import {
	exportSlidesVectorPdf,
	type VectorPdfExportOptions,
	type VectorPdfExportResult,
} from './pdf-vector-export-entry';

export interface RunPdfExportOptions {
	settings: PdfExportSettings;
	/** Everything the vector export needs; hidden slides follow `settings` unless set here. */
	vector: VectorPdfExportOptions;
	/**
	 * The viewer's host fonts (`createPptxHostFonts`): their files are embedded ahead of
	 * `vector.fonts` (a host face wins over another file for the same family and style).
	 */
	hostFonts?: { pdfFonts(): Promise<PdfFontFile[]> } | null | undefined;
	/** The binding's picture export (the compatibility option). */
	pictures: () => Promise<void>;
	/** Save the finished PDF (a download, or the host's storage). */
	save: (blob: Blob) => void | Promise<void>;
	/** Told what the vector export approximated, when it approximated anything. */
	onApproximated?: (result: VectorPdfExportResult) => void;
	/**
	 * Show the binding's one non-blocking notice (its compatibility toast stack) summarising what
	 * the vector export approximated. Not called when nothing was.
	 */
	notify?: (toast: CompatibilityWarningToast) => void;
	/**
	 * Dismiss an earlier PDF approximation notice by id when a later export completes cleanly with
	 * no approximations.
	 */
	dismissNotice?: (id: string) => void;
}

/** The prefix of the console note listing what a vector PDF approximated. */
export const PDF_EXPORT_REPORT_PREFIX = '[pptx-viewer] PDF export:';

/** Run the PDF export the settings ask for; resolves to the vector result, if one was made. */
export async function runPdfExport(
	options: RunPdfExportOptions,
): Promise<VectorPdfExportResult | undefined> {
	if (options.settings.mode === 'pictures' && !options.vector.publication?.pictures) {
		await options.pictures();
		options.dismissNotice?.(PDF_EXPORT_NOTICE_ID);
		return undefined;
	}
	const hostFiles = options.hostFonts ? await options.hostFonts.pdfFonts() : [];
	const result = await exportSlidesVectorPdf({
		includeHiddenSlides: options.settings.includeHiddenSlides,
		...options.vector,
		...(hostFiles.length ? { fonts: mergePdfFonts(hostFiles, options.vector.fonts ?? []) } : {}),
	});
	await options.save(result.blob);
	if (result.diagnostics.length) {
		// oxlint-disable-next-line no-console -- the honest list of what the file approximates.
		console.info(PDF_EXPORT_REPORT_PREFIX, result.diagnostics);
		options.onApproximated?.(result);
	}
	const toast = pdfExportNoticeToast(result);
	if (toast) options.notify?.(toast);
	else options.dismissNotice?.(PDF_EXPORT_NOTICE_ID);
	return result;
}
