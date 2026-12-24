// @vitest-environment happy-dom
import { buildElementClipboardPayload } from 'ooxml-ui/pptx';
import type { ElementClipboardPayload } from 'ooxml-ui/pptx';
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, describe, expect, it, vi } from 'vitest';

import type { ClipboardHandlers } from './element-manipulation-types';
import { useClipboardHandlers } from './useClipboardHandlers';
import type { ElementOperations } from './useElementOperations';

const box = (id: string): PptxElement =>
	({ id, type: 'shape', x: 0, y: 0, width: 10, height: 10 }) as unknown as PptxElement;
const line = {
	...box('line'),
	type: 'connector',
	shapeStyle: {
		connectorStartConnection: { shapeId: 'a', connectionSiteIndex: 3 },
		connectorEndConnection: { shapeId: 'b', connectionSiteIndex: 1 },
	},
} as unknown as PptxElement;

afterEach(() => {
	vi.unstubAllGlobals();
	document.body.innerHTML = '';
});

describe('Duplicate in React', () => {
	/** The handlers over a slide of two shapes and their connector, with `selected` selected. */
	function open(selected: string[], clipboardPayload: ElementClipboardPayload | null = null) {
		vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
		let elements = [box('a'), box('b'), line];
		const updateActiveElements = vi.fn((change: (all: PptxElement[]) => PptxElement[]) => {
			elements = change(elements);
		});
		const applySelection = vi.fn();
		const markDirty = vi.fn();
		const setClipboardPayload = vi.fn();
		const onPasted = vi.fn();
		const onNotice = vi.fn();
		let handlers: ClipboardHandlers | undefined;
		function Probe() {
			handlers = useClipboardHandlers({
				activeSlide: { id: 's1', elements } as unknown as PptxSlide,
				activeSlideIndex: 0,
				selectedElement: elements.find(({ id }) => id === selected[0]) ?? null,
				effectiveSelectedIds: selected,
				editTemplateMode: false,
				clipboardPayload,
				setClipboardPayload,
				onPasted,
				onNotice,
				viewportRef: { current: document.body },
				ops: {
					activeElements: elements,
					updateActiveElements,
					applySelection,
					clearSelection: vi.fn(),
				} as unknown as ElementOperations,
				history: { markDirty } as never,
			});
			return null;
		}
		const root = createRoot(document.body.appendChild(document.createElement('div')));
		act(() => root.render(<Probe />));
		return {
			handlers: handlers!,
			added: () => elements.slice(3),
			remaining: () => elements,
			updateActiveElements,
			applySelection,
			markDirty,
			setClipboardPayload,
			onPasted,
			onNotice,
			close: () => act(() => root.unmount()),
		};
	}

	it('copies the whole selection in one write, its connector joined to the copied shapes', () => {
		const editor = open(['a', 'b', 'line']);
		editor.handlers.handleDuplicate();
		const [a, b, copy] = editor.added();
		expect(copy).toMatchObject({
			type: 'connector',
			shapeStyle: {
				connectorStartConnection: { shapeId: a.id },
				connectorEndConnection: { shapeId: b.id },
			},
		});
		expect(editor.updateActiveElements).toHaveBeenCalledOnce();
		expect(editor.applySelection).toHaveBeenCalledExactlyOnceWith(a.id, [a.id, b.id, copy.id]);
		expect(editor.markDirty).toHaveBeenCalledOnce();
		editor.close();
	});

	it('pastes everything that was copied in one write and selects it', () => {
		const editor = open([], buildElementClipboardPayload([box('a'), box('b'), line], false));
		editor.handlers.handlePaste();
		const [a, b, copy] = editor.added();
		expect(copy).toMatchObject({
			shapeStyle: {
				connectorStartConnection: { shapeId: a.id },
				connectorEndConnection: { shapeId: b.id },
			},
		});
		const ids = [a.id, b.id, copy.id];
		expect(new Set([...ids, 'a', 'b', 'line']).size).toBe(6);
		expect(editor.updateActiveElements).toHaveBeenCalledOnce();
		expect(editor.applySelection).toHaveBeenCalledExactlyOnceWith(a.id, ids);
		expect(editor.onPasted.mock.lastCall?.[0]).toMatchObject(ids.map((id) => ({ id })));
		editor.close();
	});

	it('asks the browser for the clipboard when nothing was copied here', async () => {
		const read = vi.fn(async () => []);
		vi.stubGlobal('navigator', { clipboard: { read } });
		const editor = open([]);
		editor.handlers.handlePaste();
		expect(read).toHaveBeenCalledOnce();
		// No slide canvas listens to paste events here.
		await vi.waitFor(() => expect(editor.onNotice).toHaveBeenCalledOnce());
		expect(editor.updateActiveElements).not.toHaveBeenCalled();
		editor.close();
	});

	it('cuts the whole selection, in paint order', () => {
		const editor = open(['line', 'a']);
		editor.handlers.handleCut();
		const [payload] = editor.setClipboardPayload.mock.lastCall as [ElementClipboardPayload];
		expect(payload.elements.map(({ id }) => id)).toStrictEqual(['a', 'line']);
		expect(editor.remaining().map(({ id }) => id)).toStrictEqual(['b']);
		editor.close();
	});

	it('copies the element it is asked for, not the selected one', () => {
		const editor = open(['a']);
		const ids = editor.handlers.duplicateElements(['line']);
		expect(editor.added().map(({ id }) => id)).toStrictEqual(ids);
		expect(editor.added()[0].type).toBe('connector');
		expect(editor.handlers.duplicateElements(['gone'])).toStrictEqual([]);
		expect(editor.updateActiveElements).toHaveBeenCalledOnce();
		editor.close();
	});
});
