// @vitest-environment jsdom
import type { TextPptxElement } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { clipboardTextBox } from './canvas-text-paste';
import { attachEditorImagePaste } from './editor-image-paste';

const size = { width: 960, height: 540 };
const disposers: (() => void)[] = [];

afterEach(() => {
	for (const dispose of disposers.splice(0)) dispose();
	document.body.replaceChildren();
});

describe('clipboardTextBox', () => {
	it('turns formatted HTML into a centred text box with runs, bullets, numbering and links', () => {
		const box = clipboardTextBox(
			'<p><b>Bold</b> lead</p><ul><li>dot</li></ul><ol><li>first</li></ol>' +
				'<p><a href="https://example.com/">link</a></p>',
			'Bold lead\ndot\nfirst\nlink',
			size,
			false,
		)!;
		expect(box.type).toBe('text');
		expect(box.text).toBe('Bold lead\ndot\nfirst\nlink');
		const run = (text: string) => box.textSegments?.find((segment) => segment.text === text);
		expect(run('Bold')?.style.bold).toBe(true);
		expect(run('dot')?.bulletInfo?.char).toBeTruthy();
		expect(run('first')?.bulletInfo?.autoNumType).toBe('arabicPeriod');
		expect(run('link')?.style.hyperlink).toBe('https://example.com/');
		expect(box.x + box.width / 2).toBeCloseTo(size.width / 2);
		expect(box.y + box.height / 2).toBeCloseTo(size.height / 2);
		expect(box.width).toBeLessThanOrEqual(size.width);
		expect(box.height).toBeLessThanOrEqual(size.height);
	});

	it('keeps only the text for Keep Text Only, preferring the plain flavour', () => {
		const box = clipboardTextBox('<p><b>Bold</b></p>', 'Bold', size, true)!;
		expect(box.text).toBe('Bold');
		expect(box.textSegments).toBeUndefined();
		// HTML alone is still read, as text only.
		const htmlOnly = clipboardTextBox('<ul><li><b>a</b></li><li>b</li></ul>', '', size, true)!;
		expect(htmlOnly.text).toBe('a\nb');
		expect(htmlOnly.textSegments?.every((segment) => !segment.bulletInfo)).toBe(true);
		expect(htmlOnly.textSegments?.some((segment) => segment.style.bold)).toBe(false);
	});

	it('pastes plain text as a box and refuses empty text', () => {
		expect(clipboardTextBox('', 'one\r\ntwo', size, false)?.text).toBe('one\ntwo');
		expect(clipboardTextBox('', '   ', size, false)).toBeUndefined();
		expect(clipboardTextBox('<p></p>', '', size, false)).toBeUndefined();
	});
});

function setup() {
	const documentId = {};
	const root = document.createElement('div');
	const canvas = document.createElement('div');
	root.append(canvas);
	document.body.append(root);
	const insertElement = vi.fn();
	const insertTextBox = vi.fn<(element: TextPptxElement) => void>();
	disposers.push(
		attachEditorImagePaste(root, {
			getCanvas: () => canvas,
			getTarget: () => ({ documentId, slideId: 'slide-1', canvasSize: size }),
			insertElement,
			insertTextBox,
		}),
	);
	root.focus();
	return { root, insertElement, insertTextBox };
}

function paste(target: HTMLElement, data: Record<string, string>) {
	const event = new Event('paste', { bubbles: true, cancelable: true });
	Object.defineProperty(event, 'clipboardData', {
		value: { files: [], items: [], getData: (type: string) => data[type] ?? '' },
	});
	target.dispatchEvent(event);
	return event;
}

describe('canvas paste of text', () => {
	it('inserts one formatted text box through the insertion command', () => {
		const editor = setup();
		const event = paste(editor.root, {
			'text/html': '<p><b>Rich</b> text</p>',
			'text/plain': 'Rich text',
		});
		expect(event.defaultPrevented).toBe(true);
		expect(editor.insertTextBox).toHaveBeenCalledOnce();
		const box = editor.insertTextBox.mock.calls[0]![0];
		expect(box.textSegments?.find((segment) => segment.text === 'Rich')?.style.bold).toBe(true);
		expect(editor.insertElement).not.toHaveBeenCalled();
	});

	it('pastes text only after Ctrl+Shift+V', () => {
		const editor = setup();
		editor.root.dispatchEvent(
			new KeyboardEvent('keydown', { key: 'V', ctrlKey: true, shiftKey: true, bubbles: true }),
		);
		paste(editor.root, { 'text/html': '<p><b>Rich</b> text</p>', 'text/plain': 'Rich text' });
		const box = editor.insertTextBox.mock.calls[0]![0];
		expect(box.text).toBe('Rich text');
		expect(box.textSegments).toBeUndefined();
		// The next ordinary paste keeps the formatting again.
		paste(editor.root, { 'text/html': '<p><b>Rich</b> text</p>', 'text/plain': 'Rich text' });
		expect(editor.insertTextBox.mock.calls[1]![0].textSegments?.[0]?.style.bold).toBe(true);
	});

	// The RTF reader loads on demand, which can take seconds on a cold worker.
	it('reads RTF when the clipboard has no HTML', { timeout: 30_000 }, async () => {
		const editor = setup();
		const event = paste(editor.root, {
			'text/rtf': '{\\rtf1\\ansi{\\b Bold} plain\\par}',
			'text/plain': 'Bold plain',
		});
		expect(event.defaultPrevented).toBe(true);
		await vi.waitFor(() => expect(editor.insertTextBox).toHaveBeenCalledOnce(), {
			timeout: 20_000,
		});
		const box = editor.insertTextBox.mock.calls[0]![0];
		expect(box.text).toBe('Bold plain');
		expect(box.textSegments?.find((segment) => segment.text.includes('Bold'))?.style.bold).toBe(
			true,
		);
	});
});
