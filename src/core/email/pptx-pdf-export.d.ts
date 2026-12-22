// The part of `ooxml-core/pptx/pdf-export` that `append-office` calls. It is loaded by its package
// name, as the presentation area is bundled and typed on its own (with relaxed compiler flags), so
// a build of the other areas must not take in its source.
declare module 'ooxml-core/pptx/pdf-export' {
	interface PptxPdfText {
		text?: string | undefined;
		textSegments?: readonly { text: string }[] | undefined;
	}
	/** What `office-weight` reads of a shape. */
	export interface PptxPdfElement extends PptxPdfText {
		children?: readonly PptxPdfElement[] | undefined;
		tableData?: { rows: readonly { cells: readonly PptxPdfText[] }[] } | undefined;
		chartData?: { series?: readonly { values?: readonly unknown[] }[] } | undefined;
		smartArtData?: { drawingShapes?: readonly PptxPdfText[] | undefined } | undefined;
	}
	export interface PptxPdfSlide {
		elements: readonly PptxPdfElement[];
	}
	export function exportPptxFilePdf(
		bytes: Uint8Array,
		options: {
			fonts?: readonly import('../pdf/write/pdf-embedded-font').PdfFontFile[];
			pdfA?: boolean;
			onSlide?: (slide: PptxPdfSlide) => void;
			load?: {
				limits?: {
					maxInputBytes?: number;
					maxUncompressedBytes?: number;
					maxEntries?: number;
					maxSlides?: number;
				};
				onSlideLoaded?: (progress: { slide: PptxPdfSlide }) => void;
			};
		},
	): Promise<{
		bytes: Uint8Array;
		report: { omitted: { reason: string }[]; pdfA?: { conformant: boolean } };
	}>;
}
