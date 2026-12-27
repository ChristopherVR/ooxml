import { openSlideObject } from 'ooxml-ui/pptx';
// @vitest-environment happy-dom
import type { PptxElement } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { expect, it, onTestFinished, vi } from 'vitest';

import type { CanvasInteractionHandlers } from './canvas-interaction-types';
import { useCanvasInteractions } from './useCanvasInteractions';
import type { UseCanvasInteractionsInput } from './useCanvasInteractions';

vi.mock(import('ooxml-ui/pptx'), async (original) => ({
	...(await original()),
	openSlideObject: vi.fn(() => true),
}));

const object = { id: 'object', type: 'ole', x: 0, y: 0, width: 100, height: 60 } as PptxElement;

function mount(canEdit: boolean) {
	const container = document.body.appendChild(document.createElement('div'));
	const root = createRoot(container);
	onTestFinished(() => {
		act(() => root.unmount());
		container.remove();
		vi.mocked(openSlideObject).mockClear();
	});
	let handlers: CanvasInteractionHandlers | undefined;
	const updateElementById = vi.fn();
	const noop = (): void => undefined;
	const input = {
		mode: 'edit',
		canEdit,
		canvasSize: { width: 960, height: 540 },
		activeSlideIndex: 0,
		selectedElementId: null,
		selectedElementIds: [],
		selectedElementIdSet: new Set(),
		inlineEditingElementId: null,
		effectiveSelectedIds: [],
		elementLookup: new Map([[object.id, object]]),
		slideElements: [object],
		activeTool: 'select',
		editTemplateMode: false,
		editorScale: 1,
		canvasStageRef: { current: document.createElement('div') },
		justInteractedRef: { current: false },
		setInlineEditingElementId: noop,
		setInlineEditingText: noop,
		ops: { applySelection: noop, updateElementById },
		setEditingEquationOmml: noop,
		setIsEquationDialogOpen: noop,
	} as unknown as UseCanvasInteractionsInput;
	function Probe(): null {
		handlers = useCanvasInteractions(input);
		return null;
	}
	act(() => root.render(<Probe />));
	const currentTarget = document.createElement('div');
	handlers?.handleElementDoubleClick(object.id, {
		clientX: 5,
		clientY: 5,
		currentTarget,
		stopPropagation: noop,
		preventDefault: noop,
	} as unknown as React.MouseEvent);
	return { currentTarget, updateElementById };
}

it('opens an embedded file with a double click, and stores its edit on the element', () => {
	const { currentTarget, updateElementById } = mount(true);
	expect(openSlideObject).toHaveBeenCalledExactlyOnceWith(currentTarget, object, expect.anything());
	const [, , ports] = vi.mocked(openSlideObject).mock.lastCall!;
	expect(ports.find('object')).toBe(object);
	ports.update('object', { oleEmbeddedData: 'new' });
	expect(updateElementById).toHaveBeenCalledWith('object', { oleEmbeddedData: 'new' });
});

it('leaves an embedded file closed where the deck cannot be edited', () => {
	mount(false);
	expect(openSlideObject).not.toHaveBeenCalled();
});
