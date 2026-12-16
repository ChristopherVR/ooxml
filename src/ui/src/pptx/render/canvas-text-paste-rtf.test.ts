// @vitest-environment jsdom
import type { TextPptxElement } from 'ooxml-core/pptx';
import { afterEach, expect, it, vi } from 'vitest';

import { attachEditorImagePaste } from './editor-image-paste';

// The RTF to HTML conversion is Word's (`ooxml-core/docx/load`, tested there); this file checks
// that a canvas paste carrying only RTF waits for that conversion and inserts formatted runs.
vi.mock('../../files/clipboard-rtf', () => ({
	clipboardRtf: (data: DataTransfer | null, html: string) =>
		!html && data?.getData('text/rtf')
			? Promise.resolve({ html: '<p><b>Bold</b> plain</p>', text: 'Bold plain' })
			: undefined,
}));

const size = { width: 960, height: 540 };
const disposers: (() => void)[] = [];

afterEach(() => {
	for (const dispose of disposers.splice(0)) dispose();
	document.body.replaceChildren();
});

it('reads RTF when the clipboard has no HTML', async () => {
	const documentId = {};
	const root = document.createElement('div');
	const canvas = document.createElement('div');
	root.append(canvas);
	document.body.append(root);
	const insertTextBox = vi.fn<(element: TextPptxElement) => void>();
	disposers.push(
		attachEditorImagePaste(root, {
			getCanvas: () => canvas,
			getTarget: () => ({ documentId, slideId: 'slide-1', canvasSize: size }),
			insertElement: vi.fn(),
			insertTextBox,
		}),
	);
	root.focus();
	const event = new Event('paste', { bubbles: true, cancelable: true });
	const data: Record<string, string> = {
		'text/rtf': '{\\rtf1\\ansi{\\b Bold} plain\\par}',
		'text/plain': 'Bold plain',
	};
	Object.defineProperty(event, 'clipboardData', {
		value: { files: [], items: [], getData: (type: string) => data[type] ?? '' },
	});
	root.dispatchEvent(event);
	expect(event.defaultPrevented).toBe(true);
	await vi.waitFor(() => expect(insertTextBox).toHaveBeenCalledOnce());
	const box = insertTextBox.mock.calls[0]![0];
	expect(box.text).toBe('Bold plain');
	expect(box.textSegments?.find((segment) => segment.text.includes('Bold'))?.style.bold).toBe(true);
});
