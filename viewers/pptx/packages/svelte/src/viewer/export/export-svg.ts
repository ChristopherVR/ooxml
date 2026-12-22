import { downloadBlob, svgFileBlob } from 'ooxml-ui/pptx';
import type { SvgFileOptions } from 'ooxml-ui/pptx';
import { SvgExporter } from 'pptx-viewer-core';
import type { PptxData, PptxSlide, SvgExportOptions } from 'pptx-viewer-core';

/**
 * All slides with the deck's theme, table styles and fields, and with their pictures inside the
 * files. The functions below know only the slide they are given.
 */
export { exportDeckSvgBlobs } from 'ooxml-ui/pptx';
export type { DeckSvgFiles } from 'ooxml-ui/pptx';

export type SvgExportSingleSlideOptions = SvgExportOptions & SvgFileOptions;
export type SvgExportAllOptions = SvgExportOptions & SvgFileOptions;

/** Export one parsed slide as self-contained SVG markup. */
export function exportSlideToSvg(
	slide: PptxSlide,
	width: number,
	height: number,
	options: SvgExportSingleSlideOptions = {},
): string {
	return SvgExporter.exportSlide(slide, width, height, options);
}

/** Export one parsed slide as an SVG Blob. */
export function exportSlideToSvgBlob(
	slide: PptxSlide,
	width: number,
	height: number,
	options: SvgExportSingleSlideOptions = {},
): Blob {
	return svgFileBlob(exportSlideToSvg(slide, width, height, options), options);
}

/** Export one parsed slide as an SVG download. */
export function exportSlideAsSvg(
	slide: PptxSlide,
	slideIndex: number,
	width: number,
	height: number,
	options: SvgExportSingleSlideOptions = {},
): void {
	downloadBlob(exportSlideToSvgBlob(slide, width, height, options), `slide-${slideIndex + 1}.svg`);
}

/** Export the selected presentation slides as SVG strings. */
export function exportAllSlidesToSvg(data: PptxData, options: SvgExportAllOptions = {}): string[] {
	return SvgExporter.exportAll(data, options);
}

/** Export the selected presentation slides as SVG Blobs. */
export function exportAllSlidesToSvgBlobs(
	data: PptxData,
	options: SvgExportAllOptions = {},
): Blob[] {
	return exportAllSlidesToSvg(data, options).map((svg) => svgFileBlob(svg, options));
}
