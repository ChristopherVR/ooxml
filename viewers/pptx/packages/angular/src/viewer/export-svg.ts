import { frameSlideSvg, svgFileBlob } from 'ooxml-ui/pptx';
import type { SvgFileOptions } from 'ooxml-ui/pptx';
import { SvgExporter } from 'pptx-viewer-core';
import type { PptxData, PptxSlide, SvgExportOptions } from 'pptx-viewer-core';

/**
 * All slides with the deck's theme, table styles and fields, and with their pictures inside the
 * files. The functions below know only the slide they are given.
 */
export { exportDeckSvgBlobs } from 'ooxml-ui/pptx';
export type { DeckSvgFiles } from 'ooxml-ui/pptx';

/** Export one parsed slide as resolution-independent SVG markup. */
export function exportSlideToSvg(
	slide: PptxSlide,
	width: number,
	height: number,
	options?: SvgExportOptions,
): string {
	return SvgExporter.exportSlide(slide, width, height, options);
}

/** Export one parsed slide as an SVG Blob. */
export function exportSlideToSvgBlob(
	slide: PptxSlide,
	width: number,
	height: number,
	options?: SvgExportOptions & SvgFileOptions,
): Blob {
	return svgFileBlob(exportSlideToSvg(slide, width, height, options), options);
}

/** Export all selected slides using the core SVG renderer. */
export function exportAllSlidesToSvg(data: PptxData, options?: SvgExportOptions): string[] {
	return SvgExporter.exportAll(data, options);
}

/**
 * Add the print dialog's optional slide frame without rasterising the SVG
 * (the shared `frameSlideSvg`, which the print job's vector document uses).
 */
export function addSvgSlideFrame(svg: string, width: number, height: number): string {
	return frameSlideSvg(svg, width, height);
}

export type { SvgExportOptions } from 'pptx-viewer-core';
