import type { PptxHandlerLoadOptions } from '../core/core/types';
import { exportPptxPdf, type PptxPdfOptions } from './index';

/**
 * Opens a presentation file (.pptx, .ppt or .odp) and writes it as `exportPptxPdf` does, for a
 * caller that has the file and not a loaded deck. The reader loads on the first call.
 */
export async function exportPptxFilePdf(
	bytes: Uint8Array,
	options: PptxPdfOptions & {
		load?: Pick<PptxHandlerLoadOptions, 'limits' | 'password' | 'onSlideLoaded'>;
	} = {},
) {
	const { PptxHandler } = await import('../core/PptxHandler');
	const handler = new PptxHandler();
	const { load, ...pdf } = options;
	try {
		const data = await handler.load(
			bytes.slice().buffer as ArrayBuffer,
			// Data URLs: a picture decoded for a page nobody opens must not leave a blob URL behind.
			{ ...load, preferDataUrls: true },
		);
		return await exportPptxPdf(data, {
			loadImage: (part) => handler.getMediaArrayBuffer(part),
			...pdf,
		});
	} finally {
		handler.dispose();
	}
}
