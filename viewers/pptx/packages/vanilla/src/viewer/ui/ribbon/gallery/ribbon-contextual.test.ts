import type { RibbonGalleryContext } from 'ooxml-ui/pptx';
import {
	EMPTY_RIBBON_TRANSITION_DRAFT,
	resolveCustomization,
	ribbonTab,
	ribbonTabButtons,
} from 'ooxml-ui/pptx';
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import { createTranslator } from '../../../i18n';
import { createRibbon } from '../ribbon';
import { mountRibbonCustomizationStyle } from '../ribbon-customization-style';
import type { RibbonHandlers, RibbonSelectionState } from '../ribbon-types';

/** Every method access returns a memoised `vi.fn()`. */
function fakeActions<T extends object>(overrides: Partial<T> = {}): T {
	const cache = new Map<string, ReturnType<typeof vi.fn>>();
	return new Proxy({} as T, {
		get(_target, prop) {
			if (typeof prop !== 'string') {
				return undefined;
			}
			// Optional data hosts, not commands: a stub function would read as one of them.
			if (prop === 'reviewComments' || prop === 'commentRead' || prop === 'designer') {
				return undefined;
			}
			if (prop in overrides) {
				return overrides[prop as keyof T];
			}
			if (prop === 'requestFormatPane') {
				return undefined;
			}
			let fn = cache.get(prop);
			if (!fn) {
				fn = vi.fn();
				cache.set(prop, fn);
			}
			return fn;
		},
	});
}

function handlers(nav: Partial<RibbonHandlers['nav']> = {}): RibbonHandlers {
	return {
		nav: fakeActions(nav),
		primary: fakeActions(),
		file: fakeActions<RibbonHandlers['file']>({ getRecentPresentationsCount: () => 10 }),
		slideShow: fakeActions<RibbonHandlers['slideShow']>({ showOptions: () => ({}) }),
		insert: fakeActions(),
		edit: fakeActions(),
		findReplace: fakeActions(),
		design: fakeActions(),
		transitions: fakeActions<RibbonHandlers['transitions']>({
			readDraft: () => ({ ...EMPTY_RIBBON_TRANSITION_DRAFT }),
			readTransition: () => undefined,
		}),
		draw: fakeActions(),
	};
}

function shape(): PptxElement {
	return {
		id: 's1',
		type: 'shape',
		x: 0,
		y: 0,
		width: 100,
		height: 50,
		shapeType: 'rect',
		shapeStyle: { fillColor: '#FF0000' },
	} as unknown as PptxElement;
}

function selection(element: PptxElement | undefined): RibbonSelectionState {
	const galleryContext: RibbonGalleryContext = {
		element: element ?? null,
		themeColorMap: { accent1: '#156082', dk1: '#000000', lt1: '#FFFFFF' },
	};
	return { hasClipboard: false, slideCount: 1, galleryContext };
}

function mount(nav?: Partial<RibbonHandlers['nav']>, actions = handlers(nav)) {
	const ribbon = createRibbon(document, createTranslator(), actions);
	// In the document, as in a viewer: a gallery builds its tiles once it is shown.
	document.body.append(ribbon.el);
	ribbon.setEditState({ editable: true, canUndo: false, canRedo: false });
	ribbon.setEditable(true);
	return ribbon;
}

const visiblePane = (root: HTMLElement): HTMLElement | undefined =>
	Array.from(root.querySelectorAll<HTMLElement>('.pptxv-ribbon-tab-content')).find(
		(pane) => !pane.hidden,
	);

describe('ribbon contextual tabs (vanilla)', () => {
	it('only mounts the shared Arrange row on a contextual Format tab', () => {
		const ribbon = mount();
		try {
			const element: PptxElement = { ...shape(), type: 'smartArt' };
			const selector = '[data-pptx-chrome="arrange-controls"]';
			expect(ribbon.el.querySelector(selector)).toBeNull();
			ribbon.updateSelection(element, selection(element));
			ribbonTab(ribbon.el, '[data-ribbon-contextual-tab="smartArtFormat"]')!.click();
			const arrange = ribbon.el.querySelector(selector);
			expect(arrange?.parentElement?.dataset.ribbonGroup).toBe('smartArtFormat.arrange');
			expect(arrange?.closest('[data-pptx-chrome="ribbon-content"]')).toBe(visiblePane(ribbon.el));
			ribbon.updateSelection(undefined, selection(undefined));
			expect(ribbon.el.querySelector(selector)).toBeNull();
		} finally {
			ribbon.destroy();
			ribbon.el.remove();
		}
	});

	it('passes the selected video to the shared Playback strip', () => {
		const ribbon = mount();
		try {
			const element: PptxElement = {
				type: 'media',
				mediaType: 'video',
				id: 'clip',
				x: 0,
				y: 0,
				width: 100,
				height: 50,
			};
			ribbon.updateSelection(element, selection(element));
			ribbonTab(ribbon.el, '[data-ribbon-contextual-tab="playback"]')?.click();
			const strip = visiblePane(ribbon.el)?.querySelector(
				'[data-ribbon-group="playback.options"] pptx-ui-contextual-ribbon',
			);
			expect(strip).toMatchObject({
				group: 'playback.options',
				state: { element, editable: true },
			});
		} finally {
			ribbon.destroy();
			ribbon.el.remove();
		}
	});

	it.each([true, false])('enables picture alt text only with a format pane (%s)', (hasPane) => {
		const requestFormatPane = vi.fn();
		const ribbon = mount(hasPane ? { requestFormatPane } : {});
		try {
			const picture: PptxElement = { id: 'pic', type: 'image', x: 0, y: 0, width: 100, height: 50 };
			ribbon.updateSelection(picture, selection(picture));
			ribbonTab(ribbon.el, '[data-ribbon-contextual-tab="pictureFormat"]')!.click();
			const button = visiblePane(ribbon.el)
				?.querySelector('[data-ribbon-control="pictureFormat.accessibility.altText"]')
				?.shadowRoot?.querySelector('button');
			expect(button?.disabled).toBe(!hasPane);
			button?.click();
			expect(requestFormatPane.mock.calls).toStrictEqual(hasPane ? [['picture']] : []);
		} finally {
			ribbon.destroy();
			ribbon.el.remove();
		}
	});

	it('mounts the picture commands and contextual Arrange', () => {
		const ribbon = mount();
		const picture: PptxElement = { id: 'pic', type: 'image', x: 0, y: 0, width: 100, height: 50 };
		ribbon.updateSelection(picture, selection(picture));
		ribbonTab(ribbon.el, '[data-ribbon-contextual-tab="pictureFormat"]')?.click();
		const pane = visiblePane(ribbon.el);
		expect(
			pane?.querySelector('[data-ribbon-control="pictureFormat.adjust.changePicture"]'),
		).not.toBeNull();
		expect(
			pane?.querySelector(
				'[data-ribbon-group="pictureFormat.arrange"] [data-ribbon-control="home.arrange.bringForward"]',
			),
		).not.toBeNull();
	});

	it('adds a chart title from the shared Chart Design menu', async () => {
		const chart: PptxElement = {
			id: 'c',
			type: 'chart',
			x: 20,
			y: 20,
			width: 300,
			height: 160,
			chartData: {
				chartType: 'bar',
				categories: ['A', 'B'],
				series: [{ name: 'Series', values: [3, 4] }],
			},
		};
		const actions = handlers();
		const ribbon = mount(undefined, actions);
		try {
			ribbon.updateSelection(chart, selection(chart));
			ribbonTab(ribbon.el, '[data-ribbon-contextual-tab="chartDesign"]')!.click();

			const title = await vi.waitFor(() => {
				const item = visiblePane(ribbon.el)!
					.querySelector('office-ui-menu-item[command="title"]')
					?.shadowRoot?.querySelector<HTMLElement>('[role="menuitemcheckbox"]');
				expect(item?.getAttribute('aria-checked')).toBe('false');
				return item!;
			});
			title.click();
			expect(actions.edit.applyRibbonGalleryResult).toHaveBeenCalledWith({
				kind: 'element',
				elementId: 'c',
				patch: {
					chartData: expect.objectContaining({
						style: expect.objectContaining({ hasTitle: true }),
					}),
				},
			});
		} finally {
			ribbon.destroy();
			ribbon.el.remove();
		}
	});

	it('applies one width to both selected shapes', async () => {
		const first = shape();
		const second = { ...first, id: 's2', width: 150 };
		let slides: PptxSlide[] = [
			{ id: 'slide', rId: 'rId1', slideNumber: 1, elements: [first, second] },
		];
		const updateSlides = vi.fn((update: (slides: PptxSlide[]) => PptxSlide[]) => {
			slides = update(slides);
		});
		const ribbon = mount();
		ribbon.updateSelection(first, {
			...selection(first),
			picture: { slides, slideIndex: 0, selectedIds: ['s1', 's2'], updateSlides },
		});
		ribbonTab(ribbon.el, '[data-ribbon-contextual-tab="shapeFormat"]')!.click();
		const width = await vi.waitFor(() => {
			const field = visiblePane(ribbon.el)!.querySelector<HTMLInputElement>(
				'[data-ribbon-control="shapeFormat.size.width"] input',
			);
			expect(field?.disabled).toBe(false);
			return field!;
		});
		expect(width.value).toBe('');
		width.value = '205';
		width.dispatchEvent(new Event('change'));

		expect(updateSlides).toHaveBeenCalledOnce();
		expect(slides[0]?.elements.map((shape) => shape.width)).toEqual([205, 205]);
		ribbon.destroy();
		ribbon.el.remove();
	});

	it('shows Shape Format for a shape selection without switching to it', () => {
		const ribbon = mount();
		expect(ribbonTab(ribbon.el, '[data-ribbon-contextual-tab]')).toBeNull();
		ribbon.updateSelection(shape(), selection(shape()));
		const tab = ribbonTab(ribbon.el, '[data-ribbon-contextual-tab="shapeFormat"]');
		expect(tab?.textContent).toBe('Shape Format');
		expect(visiblePane(ribbon.el)?.querySelector('[data-ribbon-group="home.font"]')).not.toBeNull();

		tab!.click();
		const pane = visiblePane(ribbon.el)!;
		expect(pane.querySelector('[data-ribbon-group="shapeFormat.shapeStyles"]')).not.toBeNull();
		expect(pane.querySelector('[data-ribbon-group="shapeFormat.wordArtStyles"]')).not.toBeNull();
		expect(
			pane.querySelectorAll(
				'[data-ribbon-control="shapeFormat.shapeStyles.gallery"] .strip [data-gallery-item]',
			),
		).toHaveLength(6);
		expect(tab!.getAttribute('aria-selected')).toBe('true');
	});

	it('builds a gallery on a hidden tab only once that tab is shown', () => {
		const ribbon = mount();
		try {
			const tiles = () =>
				ribbon.el.querySelectorAll(
					'[data-ribbon-control="shapeFormat.shapeStyles.gallery"] .strip [data-gallery-item]',
				);
			ribbon.updateSelection(shape(), selection(shape()));
			expect(tiles()).toHaveLength(0);
			ribbonTab(ribbon.el, '[data-ribbon-contextual-tab="shapeFormat"]')!.click();
			expect(tiles()).toHaveLength(6);
		} finally {
			ribbon.destroy();
			ribbon.el.remove();
		}
	});

	it('drops the contextual tab and falls back to Home on deselect', () => {
		const ribbon = mount();
		ribbon.updateSelection(shape(), selection(shape()));
		ribbonTab(ribbon.el, '[data-ribbon-contextual-tab="shapeFormat"]')!.click();
		ribbon.updateSelection(undefined, selection(undefined));
		expect(ribbonTab(ribbon.el, '[data-ribbon-contextual-tab]')).toBeNull();
		// The pane goes with it, as in the other bindings, not just hidden.
		expect(ribbon.el.querySelector('[data-ribbon-group="shapeFormat.shapeStyles"]')).toBeNull();
		expect(
			visiblePane(ribbon.el)?.querySelector('[data-ribbon-group="home.clipboard"]'),
		).not.toBeNull();
	});

	it('replaces the Shape Effects placeholder with the shared gallery', () => {
		const ribbon = mount();
		const t = createTranslator();
		const placeholder = t('pptx.drawing.shapeEffectsUnavailable');
		expect(ribbon.el.querySelector(`[aria-label="${placeholder}"]`)).toBeNull();
		const drawing = ribbon.el.querySelector('[data-ribbon-group="home.drawing"]')!;
		expect(
			drawing.querySelector('[data-ribbon-control="home.drawing.shapeEffects"]'),
		).not.toBeNull();
		expect(
			drawing.querySelector(
				'[data-ribbon-control="home.drawing.quickStyles"] [data-ribbon-gallery="shapeStyles"]',
			),
		).not.toBeNull();
		const paragraph = ribbon.el.querySelector('[data-ribbon-group="home.paragraph"]')!;
		expect(
			paragraph.querySelector(
				'[data-ribbon-control="home.paragraph.bullets"] [data-ribbon-gallery="bullets"]',
			),
		).not.toBeNull();
		expect(
			paragraph.querySelector(
				'[data-ribbon-control="home.paragraph.numbering"] [data-ribbon-gallery="numbering"]',
			),
		).not.toBeNull();
		// A tab's galleries draw once it shows.
		[...ribbonTabButtons(ribbon.el)].find((tab) => tab.textContent?.trim() === 'Design')!.click();
		const variants = ribbon.el.querySelector('[data-ribbon-group="design.variants"]')!;
		expect(variants.querySelector('[data-ribbon-gallery="themeColors"]')).not.toBeNull();
		expect(variants.querySelector('[data-ribbon-gallery="themeFonts"]')).not.toBeNull();
	});
});

describe('ribbon customisation (vanilla)', () => {
	it('renders one scoped style element hiding the named groups and controls', () => {
		const root = document.createElement('div');
		const resolved = resolveCustomization({
			ribbon: { hiddenGroups: ['home.font'], hiddenButtons: ['home.paragraph.bullets'] },
		});
		const style = mountRibbonCustomizationStyle(document, root, resolved);
		const token = root.getAttribute('data-pptx-ribbon-scope');
		expect(token).toBe(style.token);
		expect(root.querySelectorAll('style')).toHaveLength(1);
		const css = style.el.textContent ?? '';
		expect(css).toContain(`[data-pptx-ribbon-scope="${token}"] [data-ribbon-group="home.font"]`);
		expect(css).toContain(
			`[data-pptx-ribbon-scope="${token}"] [data-ribbon-control="home.paragraph.bullets"]`,
		);
		style.update(resolveCustomization({}));
		expect(style.el.textContent).toBe('');
	});

	it('tags the Home tab groups and controls with catalogue ids', () => {
		const ribbon = mount();
		for (const group of [
			'home.clipboard',
			'home.slides',
			'home.font',
			'home.paragraph',
			'home.drawing',
			'home.editing',
		]) {
			expect(ribbon.el.querySelector(`[data-ribbon-group="${group}"]`)).not.toBeNull();
		}
		for (const control of [
			'home.clipboard.paste',
			'home.font.bold',
			'home.paragraph.bullets',
			'home.drawing.arrange',
			'home.editing.find',
			'insert.tables.table',
			'view.show.ruler',
		]) {
			expect(ribbon.el.querySelector(`[data-ribbon-control="${control}"]`)).not.toBeNull();
		}
		expect(ribbon.el.querySelector('[data-ribbon-group="home.arrange"]')).toBeNull();
	});
});
