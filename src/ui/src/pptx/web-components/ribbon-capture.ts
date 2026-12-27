import { createImageElement } from 'ooxml-core/pptx';
import type { PptxElement } from 'ooxml-core/pptx';
import type { CanvasSize } from '../types';
import { confirmDialog } from '../../dialog/message-dialogs';
import { captureScreenshot } from '../../form/display-clipping';
import type { InsertText } from './ribbon-graphic-insert';

export async function pickScreenshot(
	host: HTMLElement,
	canvasSize: CanvasSize,
	clip: boolean,
	text: InsertText,
): Promise<PptxElement | undefined> {
	const name = text('pptx.insert.screenshot', 'Screenshot');
	// The browser opens its picker only soon after a click, and this code may have loaded for longer.
	const isTooLate = host.ownerDocument.defaultView?.navigator.userActivation?.isActive === false;
	if (
		isTooLate &&
		!(await confirmDialog({
			title: name,
			message: text(
				'pptx.insert.tip.screenshot',
				'Add a screenshot of a window or part of your screen.',
			),
			confirmLabel: text('pptx.common.insert', 'Insert'),
			cancelLabel: text('pptx.common.cancel', 'Cancel'),
			host,
		}))
	)
		return undefined;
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
