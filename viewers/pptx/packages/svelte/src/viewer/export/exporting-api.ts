import type { ExportController, ExportPdfOptions } from './export-controller.svelte';
import type { ExportGifOptions } from './export-gif';
import type { PrintOptions } from './export-print';
import type { ExportVideoOptions } from './export-video';

/** The imperative export API exposed on the `PowerPointViewer` instance. */
export interface ExportingApi {
	exportSlidePng(index?: number): Promise<void>;
	copySlideAsImage(index?: number): Promise<void>;
	exportPdf(options?: ExportPdfOptions): Promise<void>;
	exportGif(options?: ExportGifOptions): Promise<void>;
	exportVideo(options?: ExportVideoOptions): Promise<void>;
	print(options?: PrintOptions): Promise<boolean>;
}

/**
 * Build the imperative export API bound to a live `ExportController`.
 * Extracted so `PowerPointViewer.svelte` only re-exports thin, one-line
 * bindings, matching the editing API's `editing-api.ts`.
 */
export function createExportingApi(
	exporter: ExportController,
	whenDeckLoaded?: () => Promise<void> | undefined,
): ExportingApi {
	/** Never part of a deck: wait for the rest of one that opened early. */
	const whole = <T>(run: () => Promise<T>): Promise<T> => whenDeckLoaded?.()?.then(run) ?? run();
	return {
		exportSlidePng: (index) => exporter.exportSlidePng(index),
		copySlideAsImage: (index) => exporter.copySlideAsImage(index),
		exportPdf: (options) => whole(() => exporter.exportPdf(options)),
		exportGif: (options) => whole(() => exporter.exportGif(options)),
		exportVideo: (options) => whole(() => exporter.exportVideo(options)),
		print: (options) => whole(() => exporter.print(options)),
	};
}
