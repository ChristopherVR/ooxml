import { mount } from '@vue/test-utils';
import type { VueWrapper } from '@vue/test-utils';
import { isRibbonControlId, isRibbonGroupId, ribbonTab, TOOLBAR_TABS } from 'ooxml-ui/pptx';
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import { createRibbonPropsFixture } from './ribbon-props-fixture';
import type { RibbonProps, ToolbarSection } from './ribbon-types';
import RibbonToolbar from './RibbonToolbar.vue';

/**
 * The ribbon's gallery placements, contextual tabs and catalogue tagging.
 * Placement and visibility are decided in shared; these guard the Vue view
 * layer that maps them (the failure mode is template wiring no shared test
 * can see).
 */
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

/** The galleries load on first use; a busy machine needs longer than the default second. */
const WAIT = { timeout: 15_000 };

function mountRibbon(overrides: Partial<RibbonProps> = {}): VueWrapper {
	return mount(RibbonToolbar, { props: createRibbonPropsFixture(overrides) });
}

function attrValues(wrapper: VueWrapper, attr: string): string[] {
	return wrapper.findAll(`[${attr}]`).map((el) => el.attributes(attr) ?? '');
}

describe('ribbonToolbar contextual tabs', () => {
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
		const patch = vi.fn();
		const props = createRibbonPropsFixture({
			selectedElement: chart,
			toolbarSection: 'chartDesign',
		});
		const wrapper = mount(RibbonToolbar, {
			props: { ...props, picture: { element: chart, editable: true, patch } },
			attachTo: document.body,
		});
		try {
			const title = await vi.waitFor(() => {
				const item = wrapper.element
					.querySelector('office-ui-menu-item[command="title"]')
					?.shadowRoot?.querySelector<HTMLElement>('[role="menuitemcheckbox"]');
				expect(item?.getAttribute('aria-checked')).toBe('false');
				return item!;
			}, WAIT);
			title.click();
			expect(patch).toHaveBeenCalledWith('c', {
				chartData: expect.objectContaining({ style: expect.objectContaining({ hasTitle: true }) }),
			});
		} finally {
			wrapper.unmount();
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
		const props = createRibbonPropsFixture({
			selectedElement: first,
			toolbarSection: 'shapeFormat',
		});
		const wrapper = mount(RibbonToolbar, {
			props: {
				...props,
				picture: {
					element: first,
					slideIndex: 0,
					selectedIds: ['s1', 's2'],
					slides,
					updateSlides,
					editable: true,
					patch: vi.fn(),
				},
			},
			attachTo: document.body,
		});
		try {
			const width = await vi.waitFor(() => {
				const field = wrapper.element.querySelector<HTMLInputElement>(
					'[data-ribbon-control="shapeFormat.size.width"] input',
				);
				expect(field?.disabled).toBe(false);
				return field!;
			}, WAIT);
			expect(width.value).toBe('');
			width.value = '205';
			width.dispatchEvent(new Event('change'));

			expect(updateSlides).toHaveBeenCalledOnce();
			expect(slides[0]?.elements.map((shape) => shape.width)).toEqual([205, 205]);
		} finally {
			wrapper.unmount();
		}
	});

	it('shows Shape Format for a shape selection and falls back to Home without one', async () => {
		const onSetToolbarSection = vi.fn();
		const wrapper = mountRibbon({ selectedElement: shape(), onSetToolbarSection });
		const tab = () => ribbonTab(wrapper.element, '[data-ribbon-contextual-tab="shapeFormat"]')!;
		expect(tab().textContent).toBe('Shape Format');
		tab().click();
		expect(onSetToolbarSection).toHaveBeenCalledWith('shapeFormat');

		await wrapper.setProps({ toolbarSection: 'shapeFormat' });
		expect(tab().getAttribute('aria-selected')).toBe('true');
		expect(wrapper.find('[data-ribbon-group="shapeFormat.shapeStyles"]').exists()).toBeTruthy();
		expect(
			wrapper.find('[data-ribbon-control="shapeFormat.shapeStyles.gallery"]').exists(),
		).toBeTruthy();
		expect(wrapper.find('[data-ribbon-group="shapeFormat.wordArtStyles"]').exists()).toBeTruthy();

		onSetToolbarSection.mockClear();
		await wrapper.setProps({ selectedElement: null });
		expect(ribbonTab(wrapper.element, '[data-ribbon-contextual-tab]')).toBeNull();
		expect(onSetToolbarSection).toHaveBeenCalledWith('home');
		expect(wrapper.find('[data-ribbon-group="home.clipboard"]').exists()).toBeTruthy();
		expect(wrapper.find('[data-ribbon-group="shapeFormat.shapeStyles"]').exists()).toBeFalsy();
	});

	it('does not switch to a contextual tab on selection by itself', () => {
		const onSetToolbarSection = vi.fn();
		mountRibbon({ selectedElement: shape(), onSetToolbarSection });
		expect(onSetToolbarSection).not.toHaveBeenCalled();
	});
});

describe('ribbonToolbar fixed-tab galleries', () => {
	it('replaces the Shape Effects placeholder with the Shape Effects gallery', () => {
		const wrapper = mountRibbon({ selectedElement: shape() });
		expect(wrapper.find('[title="Shape Effects (not available)"]').exists()).toBeFalsy();
		const effects = wrapper.get('[data-ribbon-control="home.drawing.shapeEffects"]');
		expect(effects.find('[data-ribbon-gallery="shapeEffects"]').exists()).toBeTruthy();
		const quick = wrapper.get('[data-ribbon-control="home.drawing.quickStyles"]');
		expect(quick.find('[data-ribbon-gallery="shapeStyles"]').exists()).toBeTruthy();
	});

	it('puts the Bullets / Numbering library chevrons beside their toggles', () => {
		const wrapper = mountRibbon();
		for (const kind of ['bullets', 'numbering']) {
			const control = wrapper.get(`[data-ribbon-control="home.paragraph.${kind}"]`);
			expect(control.find('button[aria-pressed]').exists()).toBeTruthy();
			expect(control.find(`[data-ribbon-gallery="${kind}"]`).exists()).toBeTruthy();
		}
	});

	it('adds the Design > Variants group with the Colors and Fonts galleries', () => {
		const wrapper = mountRibbon({ toolbarSection: 'design' });
		const group = wrapper.get('[data-ribbon-group="design.variants"]');
		expect(group.attributes('label')).toBe('Variants');
		expect(
			group
				.find('[data-ribbon-control="design.variants.colors"] [data-ribbon-gallery="themeColors"]')
				.exists(),
		).toBeTruthy();
		expect(
			group
				.find('[data-ribbon-control="design.variants.fonts"] [data-ribbon-gallery="themeFonts"]')
				.exists(),
		).toBeTruthy();
	});
});

describe('ribbonToolbar catalogue tagging', () => {
	it('tags the Home tab groups', () => {
		const groups = new Set(attrValues(mountRibbon(), 'data-ribbon-group'));
		for (const id of ['clipboard', 'slides', 'font', 'paragraph', 'drawing', 'editing']) {
			expect(groups.has(`home.${id}`)).toBeTruthy();
		}
	});

	it('only ever uses catalogued group and control ids, on every tab', () => {
		const sections: ToolbarSection[] = [
			...TOOLBAR_TABS.map((tab) => tab.id).filter((id) => id !== 'file'),
			'shapeFormat',
		];
		for (const toolbarSection of sections) {
			const wrapper = mountRibbon({ toolbarSection, selectedElement: shape() });
			for (const id of attrValues(wrapper, 'data-ribbon-group')) {
				expect(isRibbonGroupId(id), `${toolbarSection}: group ${id}`).toBeTruthy();
			}
			for (const id of attrValues(wrapper, 'data-ribbon-control')) {
				expect(isRibbonControlId(id), `${toolbarSection}: control ${id}`).toBeTruthy();
			}
			wrapper.unmount();
		}
	});
});
