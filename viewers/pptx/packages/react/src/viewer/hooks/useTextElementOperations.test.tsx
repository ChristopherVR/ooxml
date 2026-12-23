// @vitest-environment happy-dom
// @vitest-fresh-modules: the held paragraphs follow the page through listeners installed once per
// module instance, and a shared worker removes document listeners between files.
import { createLiveParagraphs, heldParagraphs } from 'ooxml-ui/pptx';
import type { PptxElement, TextSegment } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { describe, expect, it, vi } from 'vitest';

import { useTextElementOperations } from './useTextElementOperations';

function authoredElement(): PptxElement {
	return {
		type: 'text',
		id: 't1',
		x: 0,
		y: 0,
		width: 100,
		height: 50,
		text: 'hello',
		textStyle: {},
		textSegments: [
			{
				text: 'hello',
				style: {},
				paragraphProperties: { lineSpacingExactPt: 12, paragraphMarginLeft: 0 },
			},
		],
		paragraphIndents: [{ marginLeft: 0 }],
	} as PptxElement;
}

describe('useTextElementOperations paragraph formatting', () => {
	it('reaches line spacing and indent a paragraph authored on its own a:pPr', () => {
		const updateSelectedElement = vi.fn();
		let ops: ReturnType<typeof useTextElementOperations> | undefined;
		function Probe(): null {
			ops = useTextElementOperations({
				selectedElement: authoredElement(),
				inlineEditingElementId: null,
				inlineEditingText: '',
				setInlineEditingElementId: vi.fn(),
				updateSelectedElement,
			});
			return null;
		}
		globalThis.IS_REACT_ACT_ENVIRONMENT = true;
		const container = document.createElement('div');
		const root = createRoot(container);
		try {
			act(() => root.render(<Probe />));
			ops?.updateSelectedTextStyle({ lineSpacing: 2, paragraphMarginLeft: 24 });
		} finally {
			act(() => root.unmount());
			globalThis.IS_REACT_ACT_ENVIRONMENT = false;
		}
		const patch = updateSelectedElement.mock.calls[0]?.[0] as {
			textSegments?: TextSegment[];
			paragraphIndents?: unknown;
		};
		expect(patch.textSegments?.[0]?.paragraphProperties).toStrictEqual({
			paragraphMarginLeft: 24,
			lineSpacing: 2,
		});
		expect(patch.paragraphIndents).toStrictEqual([{ marginLeft: 24 }]);
	});
});

describe('useTextElementOperations while the text is typed', () => {
	it('counts the selected characters in the live text, not in the runs on screen', () => {
		// "One" and "Two" are two runs; "X" was typed into the first, so the runs no longer line up.
		const element = {
			...authoredElement(),
			text: 'OneTwo',
			textSegments: [
				{ text: 'One', style: { italic: true } },
				{ text: 'Two', style: {} },
			],
		} as PptxElement;
		const surface = document.createElement('div');
		surface.setAttribute('data-inline-editor', '');
		surface.innerHTML = '<span data-seg-idx="0">OneX</span><span data-seg-idx="1">Two</span>';
		document.body.append(surface);
		const two = surface.lastElementChild!.firstChild!;
		window.getSelection()!.setBaseAndExtent(two, 0, two, 3);
		const updateSelectedElement = vi.fn();
		let ops: ReturnType<typeof useTextElementOperations> | undefined;
		function Probe(): null {
			ops = useTextElementOperations({
				selectedElement: element,
				inlineEditingElementId: 't1',
				inlineEditingText: 'OneXTwo',
				setInlineEditingElementId: vi.fn(),
				updateSelectedElement,
			});
			return null;
		}
		globalThis.IS_REACT_ACT_ENVIRONMENT = true;
		const root = createRoot(document.createElement('div'));
		try {
			act(() => root.render(<Probe />));
			ops?.updateSelectedTextStyle({ bold: true });
		} finally {
			act(() => root.unmount());
			surface.remove();
			globalThis.IS_REACT_ACT_ENVIRONMENT = false;
		}
		const patch = updateSelectedElement.mock.calls[0]?.[0] as {
			text?: string;
			textSegments: TextSegment[];
		};
		expect(patch.text).toBe('OneXTwo');
		const bold = patch.textSegments.filter((run) => run.style?.bold).map((run) => run.text);
		expect(bold.join('')).toBe('Two');
	});

	it('redraws the typed text once and keeps a bare caret in it', () => {
		const surface = document.createElement('div');
		surface.setAttribute('data-inline-editor', '');
		surface.innerHTML = '<span data-seg-idx="0">hello typed</span>';
		document.body.append(surface);
		window.getSelection()!.collapse(surface.firstChild!.firstChild, 11);
		let ops: ReturnType<typeof useTextElementOperations> | undefined;
		function Probe(): null {
			ops = useTextElementOperations({
				selectedElement: authoredElement(),
				inlineEditingElementId: 't1',
				inlineEditingText: 'hello typed',
				setInlineEditingElementId: vi.fn(),
				updateSelectedElement: vi.fn(),
			});
			return null;
		}
		globalThis.IS_REACT_ACT_ENVIRONMENT = true;
		const root = createRoot(document.createElement('div'));
		try {
			act(() => root.render(<Probe />));
			ops?.updateSelectedTextStyle({ italic: true });
			expect(surface.textContent).toBe('hello typed');
			expect(surface.querySelector('span')?.style.fontStyle).toBe('italic');
			const caret = window.getSelection()!;
			expect([caret.anchorNode?.textContent, caret.anchorOffset]).toEqual(['hello typed', 11]);
			expect(caret.isCollapsed).toBe(true);
		} finally {
			act(() => root.unmount());
			surface.remove();
			globalThis.IS_REACT_ACT_ENVIRONMENT = false;
		}
	});

	it('changes the case of the selected typed text on screen and in the model', () => {
		const surface = document.createElement('div');
		surface.setAttribute('data-inline-editor', '');
		surface.innerHTML = '<span data-seg-idx="0">hello typed</span>';
		document.body.append(surface);
		const typed = surface.firstChild!.firstChild!;
		window.getSelection()!.setBaseAndExtent(typed, 6, typed, 11);
		const published = vi.fn();
		surface.addEventListener('input', published);
		const updateSelectedElement = vi.fn();
		let ops: ReturnType<typeof useTextElementOperations> | undefined;
		function Probe(): null {
			ops = useTextElementOperations({
				selectedElement: authoredElement(),
				inlineEditingElementId: 't1',
				inlineEditingText: 'hello typed',
				setInlineEditingElementId: vi.fn(),
				updateSelectedElement,
			});
			return null;
		}
		globalThis.IS_REACT_ACT_ENVIRONMENT = true;
		const root = createRoot(document.createElement('div'));
		try {
			act(() => root.render(<Probe />));
			ops?.updateSelectedTextCase('upper');
			expect(surface.textContent).toBe('hello TYPED');
			expect(published).toHaveBeenCalledOnce();
			expect(updateSelectedElement.mock.calls[0]?.[0]).toMatchObject({ text: 'hello TYPED' });
		} finally {
			act(() => root.unmount());
			surface.remove();
			globalThis.IS_REACT_ACT_ENVIRONMENT = false;
		}
	});
});

const withSecond = (text: string) =>
	({
		...authoredElement(),
		text: `One\n${text}`,
		paragraphIndents: undefined,
		textSegments: [
			{ text: 'One', style: {} },
			{ text: '\n', style: {}, isParagraphBreak: true },
			{ text, style: {} },
		],
	}) as PptxElement;

it.each([
	['formats the paragraph that was being edited before a click into the Format pane', 'Two'],
	['writes nothing when that paragraph is gone', 'Rewritten here'],
])('%s', (_, second) => {
	createLiveParagraphs();
	const element = withSecond(second);
	const surface = document.createElement('div');
	surface.setAttribute('data-inline-editor', '');
	surface.innerHTML = '<div>One</div><div>Two</div>';
	const pane = document.createElement('div');
	pane.setAttribute('data-pptx-inspector', '');
	document.body.append(surface, pane);
	window.getSelection()!.collapse(surface.lastElementChild!.firstChild, 1);
	pane.dispatchEvent(new Event('pointerdown', { bubbles: true }));
	surface.remove();
	expect(heldParagraphs(withSecond('Two'))).toBeDefined();
	const updateSelectedElement = vi.fn();
	let ops: ReturnType<typeof useTextElementOperations> | undefined;
	function Probe(): null {
		ops = useTextElementOperations({
			selectedElement: element,
			inlineEditingElementId: null,
			inlineEditingText: '',
			setInlineEditingElementId: vi.fn(),
			updateSelectedElement,
		});
		return null;
	}
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	const root = createRoot(document.createElement('div'));
	try {
		act(() => root.render(<Probe />));
		ops?.updateSelectedTextStyle({ align: 'center' });
	} finally {
		act(() => root.unmount());
		const slide = document.createElement('div');
		slide.setAttribute('data-pptx-viewport', '');
		document.body.append(slide);
		slide.dispatchEvent(new Event('pointerdown', { bubbles: true }));
		slide.remove();
		pane.remove();
		globalThis.IS_REACT_ACT_ENVIRONMENT = false;
	}
	if (second !== 'Two') {
		expect(updateSelectedElement).not.toHaveBeenCalled();
		return;
	}
	const patch = updateSelectedElement.mock.calls[0]?.[0] as { textSegments: TextSegment[] };
	expect(patch.textSegments.map((run) => run.paragraphProperties?.align)).toStrictEqual([
		undefined,
		undefined,
		'center',
	]);
});
