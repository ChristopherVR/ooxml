import type { PptxElement } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import { createInitialViewerState, createStore } from '../state';
import { createGalleryActions } from './editor-gallery-actions';

const table = { id: 't1', type: 'table', x: 0, y: 0, width: 10, height: 10 } as PptxElement;

describe('a gallery result that is a new element', () => {
	function setup(editable: boolean) {
		const insertElement = vi.fn();
		const store = createStore({ ...createInitialViewerState(), editable });
		const ops = { pushHistory: vi.fn(), commitChange: vi.fn() };
		createGalleryActions({ store, ops, insertElement }).applyRibbonGalleryResult({
			kind: 'insertElement',
			element: table,
		});
		return insertElement;
	}

	it('goes to the slide being edited', () => {
		expect(setup(true)).toHaveBeenCalledExactlyOnceWith(table);
	});

	it('goes nowhere in a viewer that only shows the deck', () => {
		expect(setup(false)).not.toHaveBeenCalled();
	});
});
