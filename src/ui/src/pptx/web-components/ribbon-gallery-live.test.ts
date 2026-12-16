// @vitest-environment jsdom
import type { PptxElement } from 'ooxml-core/pptx';
import { afterEach, beforeAll, describe, expect, it } from 'vitest';

import { applyRibbonGalleryItem, buildRibbonGallery, createTableBorderPen } from '../render';
import type { RibbonGalleryContext } from '../render';
import { registerPptxWebControls } from './index';

beforeAll(registerPptxWebControls);
afterEach(() => document.body.replaceChildren());

const table = {
	id: 't1',
	type: 'table',
	x: 0,
	y: 0,
	width: 100,
	height: 40,
	tableData: { columnWidths: [1], rows: [{ height: 20, cells: [{ text: 'a' }] }] },
} as unknown as PptxElement;

function pressed(gallery: HTMLElement): string[] {
	return [...gallery.querySelectorAll<HTMLElement>('[data-gallery-item][aria-pressed="true"]')].map(
		(tile) => tile.dataset.galleryItem ?? '',
	);
}

describe('pptx-ui-ribbon-gallery live descriptors', () => {
	it('marks the new pen when the pen changes, without the host rebuilding', () => {
		const ctx: RibbonGalleryContext = { element: table, tablePen: createTableBorderPen() };
		const gallery = document.createElement('pptx-ui-ribbon-gallery');
		gallery.descriptor = buildRibbonGallery('tablePenWeight', ctx);
		document.body.append(gallery);
		gallery.trigger.click();
		expect(pressed(gallery)).toStrictEqual(['1']);
		applyRibbonGalleryItem('tablePenWeight', '3', ctx);
		gallery.open = true;
		expect(pressed(gallery)).toStrictEqual(['3']);
		// Away from the page it stops listening, and shows the current pen when it comes back.
		gallery.remove();
		applyRibbonGalleryItem('tablePenWeight', '6', ctx);
		document.body.append(gallery);
		gallery.open = true;
		expect(pressed(gallery)).toStrictEqual(['6']);
	});

	it('passes a footer colour command and a labelled list to the shared gallery', () => {
		const ctx: RibbonGalleryContext = { element: table, tablePen: createTableBorderPen() };
		const gallery = document.createElement('pptx-ui-ribbon-gallery');
		gallery.descriptor = buildRibbonGallery('tablePenColor', ctx);
		document.body.append(gallery);
		expect(gallery.querySelector('.footer-color-input')).not.toBeNull();
		gallery.descriptor = buildRibbonGallery('tableBorders', ctx);
		gallery.trigger.click();
		expect(gallery.querySelector('.section.list')).not.toBeNull();
		expect(gallery.querySelector('.tile-label')?.textContent).toBe('Bottom Border');
	});
});
