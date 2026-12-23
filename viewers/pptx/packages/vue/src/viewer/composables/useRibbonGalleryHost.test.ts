import { mount } from '@vue/test-utils';
import { applyRibbonGalleryItem, buildRibbonGallery } from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';
import { defineComponent, ref, shallowRef } from 'vue';

import { dispatchRibbonGalleryResult, provideRibbonGalleryHost } from './useRibbonGalleryHost';
import type { RibbonGalleryHost } from './useRibbonGalleryHost';

const table = {
	id: 't1',
	type: 'table',
	x: 0,
	y: 0,
	width: 100,
	height: 40,
	tableData: { columnWidths: [1], rows: [{ height: 20, cells: [{ text: 'a' }] }] },
} as unknown as PptxElement;

function setup(recent: string[], remember: (hex: string) => void): RibbonGalleryHost {
	let host: RibbonGalleryHost | undefined;
	const recentColors = ref(recent);
	mount(
		defineComponent({
			setup() {
				host = provideRibbonGalleryHost({
					editable: () => true,
					selectedElement: () => table,
					theme: ref(undefined),
					themeColorMap: ref(undefined),
					handler: shallowRef(null),
					recentColors: () => recentColors.value,
					rememberColor: remember,
					updateElement: vi.fn(),
					applyTheme: vi.fn(),
				});
				return () => null;
			},
		}),
	);
	return host!;
}

describe('provideRibbonGalleryHost colour and pen context', () => {
	it('passes Recent Colors and one Draw Borders pen to the galleries', () => {
		const remembered: string[] = [];
		const host = setup(['#3A7BD5'], (hex) => remembered.push(hex));
		const context = host.context.value;
		expect(context.recentColors).toStrictEqual(['#3A7BD5']);
		const shading = buildRibbonGallery('tableShading', context);
		expect(shading.sections.map((section) => section.id)).toContain('recent');
		applyRibbonGalleryItem('tablePenWeight', '6', context);
		// The pen outlives a rebuilt context.
		expect(host.context.value.tablePen?.get().weight).toBe(6);
		applyRibbonGalleryItem('tableShading', 'moreColors', context, '#112233');
		expect(remembered).toStrictEqual(['#112233']);
	});
});

it('adds the element a gallery made', () => {
	const insertElement = vi.fn();
	dispatchRibbonGalleryResult(
		{ kind: 'insertElement', element: table },
		{ updateElement: vi.fn(), applyTheme: vi.fn(), insertElement },
	);
	expect(insertElement).toHaveBeenCalledExactlyOnceWith(table);
});
