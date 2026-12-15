// @vitest-environment jsdom
import type { ChartPptxElement } from 'ooxml-core/pptx';
import { afterEach, beforeAll, expect, it, vi } from 'vitest';
import type { PictureRibbonState } from './picture-ribbon-state';
import { registerPptxWebControls } from './index';
import './contextual-ribbon-controls';

beforeAll(registerPptxWebControls);
afterEach(() => document.body.replaceChildren());

const chart: ChartPptxElement = {
	id: 'plot',
	type: 'chart',
	x: 0,
	y: 0,
	width: 320,
	height: 180,
	chartData: {
		chartType: 'bar',
		categories: ['Q1', 'Q2'],
		series: [
			{ name: 'North', values: [4, 5], idx: 0 },
			{ name: 'South', values: [2, 3], idx: 1 },
		],
	},
};

async function mount(
	group: 'chartDesign.chartLayouts' | 'chartDesign.data' | 'chartDesign.type',
	overrides: Partial<PictureRibbonState> = {},
) {
	const strip = document.createElement('pptx-ui-contextual-ribbon');
	const patch = vi.fn();
	strip.group = group;
	strip.state = { element: chart, editable: true, translate: (key) => key, patch, ...overrides };
	document.body.append(strip);
	await vi.waitFor(() => expect(strip.querySelector('[data-ribbon-control]')).toBeTruthy());
	return { strip, patch };
}

async function show(strip: HTMLElement, action: string) {
	strip
		.querySelector(`[data-ribbon-control$=".${action}"]`)!
		.dispatchEvent(new CustomEvent('command-request'));
	return vi.waitFor(
		() => {
			const dialog = document.querySelector<HTMLElement>(
				`office-ui-dialog[data-chart-design="${action}"]`,
			);
			expect(dialog).toBeTruthy();
			return dialog!;
		},
		{ timeout: 4000 },
	);
}

function footer(dialog: HTMLElement, action: 'insert' | 'cancel') {
	dialog
		.querySelector('office-ui-dialog-footer')!
		.shadowRoot!.querySelector<HTMLButtonElement>(`[data-action="${action}"]`)!
		.click();
}

it('adds a translated title and exposes the checked state of existing elements', async () => {
	const { strip, patch } = await mount('chartDesign.chartLayouts', {
		translate: (key) => (key === 'pptx.chart.designTitle' ? 'Titre' : key),
	});
	const title = strip.querySelector('office-ui-menu-item[command="title"]')!;
	expect(title.getAttribute('checked')).toBe('false');
	title.shadowRoot!.querySelector<HTMLElement>('[role="menuitemcheckbox"]')!.click();
	expect(patch).toHaveBeenCalledWith('plot', {
		chartData: expect.objectContaining({
			title: 'Titre',
			style: expect.objectContaining({ hasTitle: true }),
		}),
	});
	expect(chart.chartData?.title).toBeUndefined();
	strip.state = { ...strip.state!, element: { ...chart, ...patch.mock.calls[0]![1] } };
	await vi.waitFor(() => expect(title.getAttribute('checked')).toBe('true'));
	title.shadowRoot!.querySelector<HTMLElement>('[role="menuitemcheckbox"]')!.click();
	expect(patch.mock.calls[1]?.[1].chartData.style.hasTitle).toBe(false);
});

it.each([
	{ editable: false },
	{ selectedIds: ['plot', 'other'] },
	{ element: { ...chart, chartData: undefined } },
	{ element: { ...chart, locks: { noDrilldown: true } } },
	{ element: { ...chart, locks: { noChangeShapeType: true } } },
])('gates Change Chart Type for an ineligible selection %o', async (state) => {
	const { strip, patch } = await mount('chartDesign.type', state);
	const button = strip.querySelector('[data-ribbon-control]')!;
	expect(button.hasAttribute('disabled')).toBe(true);
	button.dispatchEvent(new CustomEvent('command-request'));
	expect(document.querySelector('[data-chart-design]')).toBeNull();
	expect(patch).not.toHaveBeenCalled();
});

it('edits a sheet and filters or restores series as one transaction', async () => {
	const { strip, patch } = await mount('chartDesign.data');
	const dialog = await show(strip, 'selectData');
	const sheet = dialog.querySelector('pptx-ui-chart-data-sheet')!;
	const input = sheet.shadowRoot!.querySelector<HTMLInputElement>('[data-row="1"][data-col="1"]')!;
	input.value = '42';
	input.dispatchEvent(new Event('change'));
	const south = dialog.querySelector<HTMLElement>('office-ui-checkbox[aria-label="South"]')!;
	south.click();
	expect(sheet.state.chartData?.series).toHaveLength(1);
	const north = dialog.querySelector<HTMLElement>('office-ui-checkbox[aria-label="North"]')!;
	expect(north).toHaveProperty('disabled', true);
	north.click();
	south.click();
	expect(sheet.state.chartData?.series).toHaveLength(2);
	south.click();
	expect(patch).not.toHaveBeenCalled();
	footer(dialog, 'insert');
	expect(patch).toHaveBeenCalledTimes(1);
	expect(patch.mock.calls[0]?.[1].chartData).toMatchObject({
		series: [{ name: 'North', values: [42, 5] }],
		filteredSeries: [{ name: 'South', values: [2, 3] }],
	});
	expect(chart.chartData?.series[0]?.values).toEqual([4, 5]);
	expect(dialog.isConnected).toBe(false);
});

it('discards edits on cancel, selection change or disconnect', async () => {
	const { strip, patch } = await mount('chartDesign.data');
	const dialog = await show(strip, 'editData');
	const input = dialog
		.querySelector('pptx-ui-chart-data-sheet')!
		.shadowRoot!.querySelector<HTMLInputElement>('[data-row="1"][data-col="1"]')!;
	input.value = '99';
	input.dispatchEvent(new Event('change'));
	footer(dialog, 'cancel');
	await vi.waitFor(() => expect(dialog.isConnected).toBe(false));
	const second = await show(strip, 'editData');
	strip.state = { ...strip.state!, selectedIds: ['plot', 'other'] };
	expect(second.isConnected).toBe(false);
	footer(second, 'insert');
	strip.state = { ...strip.state!, selectedIds: ['plot'] };
	await vi.waitFor(() => expect(strip.querySelector('[data-ribbon-control][disabled]')).toBeNull());
	const third = await show(strip, 'editData');
	strip.remove();
	expect(third.isConnected).toBe(false);
	expect(patch).not.toHaveBeenCalled();
});
