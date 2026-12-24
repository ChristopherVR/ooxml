import { createImageElement } from 'ooxml-core/pptx';
import type { PptxElement } from 'ooxml-core/pptx';
import type { CanvasSize } from '../types';
import { captureScreenshot } from '../../form/display-clipping';
import type { InsertText } from './ribbon-graphic-insert';

export async function pickScreenshot(
	host: HTMLElement,
	canvasSize: CanvasSize,
	clip: boolean,
	text: InsertText,
): Promise<PptxElement | undefined> {
	const selected = await captureScreenshot(
		host,
		clip
			? {
					heading: text('pptx.insert.screenClipping', 'Screen Clipping'),
					close: text('pptx.common.close', 'Close'),
					cancel: text('pptx.common.cancel', 'Cancel'),
					insert: text('pptx.common.insert', 'Insert'),
					x: text('pptx.inspector.x', 'X'),
					y: text('pptx.inspector.y', 'Y'),
					width: text('pptx.inspector.w', 'Width'),
					height: text('pptx.inspector.h', 'Height'),
				}
			: undefined,
	);
	if (!selected) return undefined;
	const scale = Math.min(1, canvasSize.width / selected.width, canvasSize.height / selected.height);
	const width = selected.width * scale;
	const height = selected.height * scale;
	const name = text('pptx.insert.screenshot', 'Screenshot');
	return {
		...createImageElement(selected.toDataURL('image/png'), {
			x: (canvasSize.width - width) / 2,
			y: (canvasSize.height - height) / 2,
			width,
			height,
			altText: name,
		}),
		name,
	};
}
