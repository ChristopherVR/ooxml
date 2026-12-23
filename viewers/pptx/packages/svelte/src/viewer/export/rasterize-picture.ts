import { findCanvasElementNode, rasterizeElementToDataUrl } from 'ooxml-ui/pptx';

import { renderToCanvas } from './render-to-canvas';

/**
 * The mounted canvas node for `elementId` as a PNG data URL, or `null` when it is not on screen
 * (e.g. the Paste Options toolbar outlived a slide change). Shares the `rasterizeElementToDataUrl` +
 * `renderToCanvas` pipeline that `save-element-as-picture.ts` goes through.
 */
export async function rasterizeCanvasElementDataUrl(elementId: string): Promise<string | null> {
	const node = findCanvasElementNode(document, elementId);
	if (!node) {
		return null;
	}
	const rect = node.getBoundingClientRect();
	const width = rect.width || node.offsetWidth;
	const height = rect.height || node.offsetHeight;
	const dataUrl = await rasterizeElementToDataUrl(node, width, height, document, {
		scale: 2,
		html2canvasFallback: (sourceRect, outputSize) =>
			renderToCanvas(node, {
				scale: outputSize.width / (sourceRect.width || 1),
				x: sourceRect.x,
				y: sourceRect.y,
				width: sourceRect.width,
				height: sourceRect.height,
				useCORS: true,
				allowTaint: true,
				logging: false,
			}),
	});
	return dataUrl;
}
