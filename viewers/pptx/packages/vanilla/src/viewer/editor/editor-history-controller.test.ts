import { DEFAULT_EDITOR_HISTORY_DEPTH } from 'ooxml-ui/pptx';
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import { createInitialViewerState, createStore } from '../state';
import type { ViewerState } from '../state';
import { createEditorOps } from './editor-operations';

function setup() {
	const slide: PptxSlide = { id: 's1', rId: 'rId1', slideNumber: 1, elements: [] };
	const store = createStore<ViewerState>({
		...createInitialViewerState(),
		slides: [slide],
		editable: true,
	});
	return createEditorOps({ store, getHandler: () => null, onHistoryChange: vi.fn() });
}

describe('vanilla editor history', () => {
	it('uses the shared history controller and its one default depth', () => {
		const ops = setup();
		expect(ops.history.getSnapshot().maxDepth).toBe(DEFAULT_EDITOR_HISTORY_DEPTH);
		for (let i = 0; i < DEFAULT_EDITOR_HISTORY_DEPTH + 5; i++) {
			ops.pushHistory(`edit ${i}`);
		}
		expect(ops.history.getSnapshot().depth).toBe(DEFAULT_EDITOR_HISTORY_DEPTH);
	});

	it('publishes canUndo and the labels through the controller snapshot', () => {
		const ops = setup();
		const listener = vi.fn();
		ops.history.subscribe(listener);
		ops.pushHistory('Move');
		expect(listener).toHaveBeenCalled();
		expect(ops.canUndo()).toBe(true);
		expect(ops.undoLabel()).toBe('Move');
		ops.undo();
		expect(ops.canRedo()).toBe(true);
		expect(ops.redoLabel()).toBe('Move');
	});

	it.each(['undo', 'redo'] as const)('a nudge right after %s is its own step', (direction) => {
		const element = { id: 'e1', type: 'shape', x: 10, y: 20, width: 30, height: 40 };
		const store = createStore<ViewerState>({
			...createInitialViewerState(),
			slides: [{ id: 's1', rId: 'rId1', slideNumber: 1, elements: [element as PptxElement] }],
			editable: true,
		});
		const ops = createEditorOps({ store, getHandler: () => null, onHistoryChange: vi.fn() });
		const x = () => store.get().slides[0]?.elements[0]?.x;
		const nudge = (dx: number) => {
			ops.select('e1');
			ops.nudgeSelected(dx, 0);
		};
		nudge(1);
		ops.undo();
		if (direction === 'redo') {
			ops.redo();
		}
		const before = x() ?? 0;
		nudge(5);
		expect(x()).toBe(before + 5);
		expect(ops.canRedo()).toBe(false);
		ops.undo();
		expect(x()).toBe(before);
		ops.redo();
		expect(x()).toBe(before + 5);
	});
});
