// @vitest-environment happy-dom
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
	function open(selected: string[]) {
		vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
		let elements = [box('a'), box('b'), line];
		const updateActiveElements = vi.fn((change: (all: PptxElement[]) => PptxElement[]) => {
			elements = change(elements);
		});
		const applySelection = vi.fn();
		const markDirty = vi.fn();
		let handlers: ClipboardHandlers | undefined;
		function Probe() {
			handlers = useClipboardHandlers({
				activeSlide: { id: 's1', elements } as unknown as PptxSlide,
				activeSlideIndex: 0,
				selectedElement: elements.find(({ id }) => id === selected[0]) ?? null,
				effectiveSelectedIds: selected,
				editTemplateMode: false,
				clipboardPayload: null,
				setClipboardPayload: vi.fn(),
				ops: {
					activeElements: elements,
					updateActiveElements,
					applySelection,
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
			updateActiveElements,
			applySelection,
			markDirty,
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
