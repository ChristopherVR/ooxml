import { applyRibbonGalleryItem, buildRibbonGallery } from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';
import { describe, expect, it } from 'vitest';

import { EditorState } from '../../../editor/editor-state.svelte';
import { createRibbonGalleryHost } from './ribbon-gallery-host';

const table = {
	id: 't1',
	type: 'table',
	x: 0,
	y: 0,
	width: 100,
	height: 40,
	tableData: { columnWidths: [1], rows: [{ height: 20, cells: [{ text: 'a' }] }] },
} as unknown as PptxElement;

describe('ribbon gallery host: colour and pen context', () => {
	it('passes the Recent Colors, records custom colours and keeps one pen', () => {
		const editor = new EditorState({ getCurrent: () => 0, getHandler: () => null });
		editor.editable = true;
		editor.setSlides([{ id: 's1', rId: 'rId1', slideNumber: 1, elements: [table] }]);
		editor.select('t1');
		const host = createRibbonGalleryHost(editor);
		editor.recordRecentColor('#3A7BD5');
		const context = host.context();
		expect(context.recentColors).toStrictEqual(['#3A7BD5']);
		expect(
			buildRibbonGallery('tableShading', context).sections.map((section) => section.id),
		).toContain('recent');
		applyRibbonGalleryItem('tableShading', 'moreColors', context, '#112233');
		expect(editor.mruColors[0]).toBe('#112233');
		applyRibbonGalleryItem('tablePenWeight', '4.5', context);
		expect(host.context().tablePen?.get().weight).toBe(4.5);
		expect(host.context().tablePen).toBe(context.tablePen);
	});

	it('adds a table drawn beside the others to the slide, selected', async () => {
		const editor = new EditorState({ getCurrent: () => 0, getHandler: () => null });
		editor.editable = true;
		editor.setSlides([{ id: 's1', rId: 'rId1', slideNumber: 1, elements: [table] }]);
		editor.select('t1');
		const drawn = JSON.stringify({ rect: [10, 60, 80, 30], tables: { t1: 100 } });
		await createRibbonGalleryHost(editor).apply('tableDrawTable', 'stroke', drawn);
		const added = editor.slides[0]!.elements[1]!;
		expect(editor.slides[0]!.elements).toHaveLength(2);
		expect(added).toMatchObject({ type: 'table', x: 10, y: 60, width: 80, height: 30 });
		expect(editor.selectedElement?.id).toBe(added.id);
	});
});
