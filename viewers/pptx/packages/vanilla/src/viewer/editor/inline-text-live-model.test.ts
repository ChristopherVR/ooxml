// @vitest-environment jsdom
/**
 * A format while typing puts the typed text in the model before the edit ends, so leaving has to
 * compare with the model as it is then, not with the text at opening; and an open plain editor
 * follows changes others make to the model.
 */
import { liveTextFormatPatch } from 'ooxml-ui/pptx';
import type { PptxElement, TextSegment } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import { openInlineEditor } from './inline-text-editor';

const box = (...textSegments: TextSegment[]): PptxElement =>
	({
		id: 'el-1',
		type: 'text',
		x: 0,
		y: 0,
		width: 200,
		height: 50,
		text: textSegments.map((segment) => segment.text).join(''),
		textStyle: {},
		textSegments,
	}) as PptxElement;

function open(element: PptxElement) {
	const overlayRoot = document.createElement('div');
	document.body.append(overlayRoot);
	const onCommit = vi.fn();
	let model = element;
	const session = openInlineEditor({
		doc: document,
		overlayRoot,
		box: { x: 0, y: 0, width: 200, height: 50, rotation: 0 },
		scale: 1,
		element,
		getElement: () => model,
		onCommit,
		onClose: () => overlayRoot.remove(),
	});
	return {
		session,
		onCommit,
		setModel: (next: PptxElement) => {
			model = next;
			session.syncText?.(next);
		},
		lastText: () => {
			const walker = document.createTreeWalker(session.el, NodeFilter.SHOW_TEXT);
			let last = walker.nextNode();
			for (let node = last; node; node = walker.nextNode()) {
				last = node;
			}
			return last as Text;
		},
	};
}

/** Type ` typed` at the end and make the text bold, as the ribbon does. */
function typeAndFormat(element: PptxElement, editor: ReturnType<typeof open>): void {
	editor.lastText().appendData(' typed');
	const patch = liveTextFormatPatch(element, { textStyle: { bold: true } } as never);
	editor.setModel({ ...element, ...patch } as PptxElement);
}

describe('inline text editor against a changing model', () => {
	it.each([
		['one run', box({ text: 'Item', style: {} }), 'Item'],
		[
			'paragraphs',
			box(
				{ text: 'One', style: {} },
				{ text: '\n', style: {}, isParagraphBreak: true },
				{ text: 'Two', style: {} },
			),
			'One\nTwo',
		],
	])('commits text deleted after a format, of %s', (_name, element, opened) => {
		const editor = open(element);
		typeAndFormat(element, editor);
		const text = editor.lastText();
		text.deleteData(text.length - 6, 6);
		editor.session.commit();
		expect(editor.onCommit).toHaveBeenCalledWith(opened);
	});

	it('commits nothing more when the format already wrote the text', () => {
		const element = box({ text: 'Item', style: {} });
		const editor = open(element);
		typeAndFormat(element, editor);
		editor.session.commit();
		expect(editor.onCommit).not.toHaveBeenCalled();
	});

	it('shows the text an undo brought back', () => {
		const element = box({ text: 'Item', style: {} });
		const editor = open(element);
		typeAndFormat(element, editor);
		editor.setModel(element);
		expect(editor.session.el.textContent).toBe('Item');
		editor.session.commit();
		expect(editor.onCommit).not.toHaveBeenCalled();
	});
});
