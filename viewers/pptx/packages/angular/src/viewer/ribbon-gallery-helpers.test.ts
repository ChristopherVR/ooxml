import { applyRibbonGalleryItem, createTableBorderPen } from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import { dispatchGalleryResult, galleryContextFor } from './ribbon-gallery-helpers';
import { TableBorderPenService } from './table-border-pen.service';

const table = {
	id: 't1',
	type: 'table',
	x: 0,
	y: 0,
	width: 100,
	height: 40,
	tableData: { columnWidths: [1], rows: [{ height: 20, cells: [{ text: 'a' }] }] },
} as unknown as PptxElement;

describe('galleryContextFor: colour and pen extras', () => {
	it('passes Recent Colors, the remember callback and the viewer pen', () => {
		const tablePen = createTableBorderPen();
		const rememberColor = vi.fn();
		const context = galleryContextFor(table, null, null, null, null, {
			recentColors: ['#3A7BD5'],
			rememberColor,
			tablePen,
		});
		expect(context).toMatchObject({ recentColors: ['#3A7BD5'], rememberColor, tablePen });
		applyRibbonGalleryItem('tablePenColor', 'eyedropper', context, '#C00000');
		expect(tablePen.get().color).toBe('#c00000');
		expect(rememberColor).toHaveBeenCalledWith('#c00000');
	});

	it('keeps one pen per viewer service', () => {
		const service = new TableBorderPenService();
		expect(service.pen.get()).toMatchObject({ dash: 'solid', weight: 1, color: '#000000' });
		expect(service.pen).toBe(service.pen);
	});
});

it('adds the element a gallery made to the slide being edited', () => {
	const addElement = vi.fn();
	const editor = { updateElement: vi.fn(), addElement };
	expect(
		dispatchGalleryResult(
			{ kind: 'insertElement', element: table },
			{ editor, slideIndex: 2, themes: null },
		),
	).toBe(true);
	expect(addElement).toHaveBeenCalledExactlyOnceWith(2, table);
});
