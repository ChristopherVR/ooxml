// The part of `ooxml-core/pptx/pdf-export` that `append-office` calls. It is loaded by its package
// name, as the presentation area is bundled and typed on its own (with relaxed compiler flags), so
// a build of the other areas must not take in its source.
declare module 'ooxml-core/pptx/pdf-export' {
	export function exportPptxFilePdf(
		bytes: Uint8Array,
		options: {
			fonts?: readonly import('../pdf/write/pdf-embedded-font').PdfFontFile[];
			pdfA?: boolean;
			load?: {
				limits?: {
					maxInputBytes?: number;
					maxUncompressedBytes?: number;
					maxEntries?: number;
					maxSlides?: number;
				};
			};
		},
	): Promise<{
		bytes: Uint8Array;
		report: { omitted: { reason: string }[]; pdfA?: { conformant: boolean } };
	}>;
}
