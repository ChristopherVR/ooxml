/**
 * A format while typing puts the typed text in the model before the edit ends, so leaving has to
 * compare with the model as it is then, not with the text at opening; and an open plain editor
 * follows changes others make to the model.
 */
import { liveTextFormatPatch } from 'ooxml-ui/pptx';
import type { PptxElement, TextSegment } from 'pptx-viewer-core';
import { flushSync, mount, unmount } from 'svelte';
import { describe, expect, it, vi } from 'vitest';

import InlineTextEditor from './InlineTextEditor.svelte';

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
	const host = document.createElement('div');
	document.body.appendChild(host);
	const oncommit = vi.fn();
	const props = $state({
		element,
		box: { x: 0, y: 0, width: 200, height: 50 },
		scale: 1,
		oncommit,
		onclose: vi.fn(),
	});
	const component = mount(InlineTextEditor, { target: host, props });
	flushSync();
	const editor = host.querySelector<HTMLElement>('[data-inline-editor]')!;
	const lastText = () => {
		const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT);
		let last = walker.nextNode();
		for (let node = last; node; node = walker.nextNode()) {
			last = node;
		}
		return last as Text;
	};
	return {
		editor,
		oncommit,
		props,
		lastText,
		leave: () => {
			editor.dispatchEvent(
				new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }),
			);
			flushSync();
		},
		done: () => {
			void unmount(component);
			host.remove();
		},
	};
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
		const { props, lastText, oncommit, leave, done } = open(element);
		lastText().appendData(' typed');
		const patch = liveTextFormatPatch(element, { textStyle: { bold: true } } as never);
		props.element = { ...element, ...patch } as PptxElement;
		flushSync();
		const text = lastText();
		text.deleteData(text.length - 6, 6);
		leave();
		expect(oncommit).toHaveBeenCalledWith(opened, undefined);
		done();
	});

	it('shows the text an undo brought back and commits nothing over it', () => {
		const element = box({ text: 'Item', style: {} });
		const { props, editor, lastText, oncommit, leave, done } = open(element);
		lastText().appendData(' typed');
		const patch = liveTextFormatPatch(element, { textStyle: { bold: true } } as never);
		props.element = { ...element, ...patch } as PptxElement;
		flushSync();
		props.element = element;
		flushSync();
		expect(editor.textContent).toBe('Item');
		leave();
		expect(oncommit).not.toHaveBeenCalled();
		done();
	});
});
