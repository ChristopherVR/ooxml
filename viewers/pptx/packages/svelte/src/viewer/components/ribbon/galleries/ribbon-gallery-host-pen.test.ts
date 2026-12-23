import { applyRibbonGalleryItem, buildRibbonGallery, CONTEXTUAL_TAB_GROUPS } from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { EditorState } from '../../../editor/editor-state.svelte';
import { createRibbonGalleryHost, ribbonGalleryHostContext } from './ribbon-gallery-host';
import RibbonGallery from './RibbonGallery.svelte';

let button: Record<string, unknown> | undefined;

afterEach(async () => {
	if (button) await unmount(button);
	button = undefined;
	document.body.replaceChildren();
});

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

	it('adds a table drawn beside the others with the tool of the ribbon, selected', async () => {
		const editor = new EditorState({ getCurrent: () => 0, getHandler: () => null });
		editor.editable = true;
		editor.setSlides([{ id: 's1', rId: 'rId1', slideNumber: 1, elements: [table] }]);
		editor.select('t1');
		// The slide is on the screen at 100, 100, with its table drawn as large as it is.
		document.body.innerHTML = `<div data-pptx-editor-chrome><div id="ribbon"></div>
			<div data-pptx-viewport><div aria-roledescription="slide"><div data-element-id="t1">
			<table><tbody><tr><td>a</td></tr></tbody></table></div></div></div></div>`;
		const stage = document.querySelector<HTMLElement>('[aria-roledescription="slide"]')!;
		stage.getBoundingClientRect = () => new DOMRect(100, 100, 960, 540);
		document.querySelector('table')!.getBoundingClientRect = () => new DOMRect(100, 100, 100, 40);
		const placement = Object.values(CONTEXTUAL_TAB_GROUPS)
			.flatMap((groups) => groups.flatMap(({ galleries }) => galleries))
			.find(({ gallery }) => gallery === 'tableDrawTable')!;
		button = mount(RibbonGallery, {
			target: document.querySelector('#ribbon')!,
			props: { placement },
			context: ribbonGalleryHostContext(createRibbonGalleryHost(editor)),
		});
		flushSync();
		document.querySelector<HTMLButtonElement>('[data-ribbon-gallery="tableDrawTable"]')!.click();
		// The code of the tool loads when it is first used.
		await vi.waitFor(() => expect(document.querySelector('[data-pptx-table-tool]')).toBeTruthy(), {
			timeout: 100_000,
		});
		const pointer = (type: string, clientX: number, clientY: number) =>
			stage.dispatchEvent(
				new PointerEvent(type, { clientX, clientY, button: 0, pointerId: 7, bubbles: true }),
			);
		pointer('pointerdown', 110, 160);
		pointer('pointermove', 190, 190);
		pointer('pointerup', 190, 190);
		await vi.waitFor(() => expect(editor.slides[0]!.elements).toHaveLength(2));
		const added = editor.slides[0]!.elements[1]!;
		expect(added).toMatchObject({ type: 'table', x: 10, y: 60, width: 80, height: 30 });
		expect(editor.selectedElement?.id).toBe(added.id);
	}, 120_000);
});
