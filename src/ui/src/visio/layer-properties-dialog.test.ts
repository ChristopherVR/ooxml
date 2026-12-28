// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { cell, fixture, shape } from '../../../core/visio/test-fixtures';
import type { OfficeUiColorGrid } from '../controls';
import { setupFormattingViewer } from './__fixtures__/formatting-viewer';
import { LayerPropertiesDialog } from './layer-properties-dialog';
import { LAYER_STRINGS } from './locales/layers';

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const row = (index: number, name: string, extra = '') =>
	`<Row IX="${index}">${cell('Name', name)}${cell('Visible', 1)}${cell('Print', 1)}${cell('Lock', 0)}${extra}</Row>`;

async function setup() {
	const view = await setupFormattingViewer();
	await view.controller.load(
		await fixture({
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape('1', cell('LayerMember', '0'))}</Shapes>`,
					pageCells: `<Section N="Layer">${row(0, 'Flow')}${row(1, 'Notes', cell('Color', '#0000ff') + cell('ColorTrans', '0.25'))}</Section>`,
				},
			],
		}),
	);
	const announce = vi.fn();
	const dialog = new LayerPropertiesDialog(view.root, view.controller, announce);
	const line = (id: string) =>
		view.root.querySelector<HTMLElement>(`.layer-properties-dialog tr[data-layer-id="${id}"]`)!;
	const menu = (id: string) => line(id).querySelector<HTMLElement>('office-ui-menu-button')!;
	const transparency = (id: string) =>
		line(id).querySelector<HTMLInputElement>('.layer-transparency')!;
	const grid = (id: string) => {
		menu(id).shadowRoot!.querySelector<HTMLButtonElement>('.main')!.click();
		return menu(id).querySelector<OfficeUiColorGrid>('office-ui-color-grid')!;
	};
	const pick = (id: string, color: string) =>
		grid(id).dispatchEvent(
			new CustomEvent('office-color-pick', {
				detail: { color, source: 'standard', label: color },
				bubbles: true,
				composed: true,
			}),
		);
	const ok = () =>
		view.root
			.querySelector('[command="layer-properties-dialog-ok"]')!
			.dispatchEvent(new CustomEvent('office-command'));
	const layers = () => view.controller.state.document!.pages[0]!.layers!;
	return { ...view, announce, dialog, menu, transparency, grid, pick, ok, layers };
}

it('gives a layer a color and its transparency in one undo step', async () => {
	const view = await setup();
	view.dialog.open();
	expect(view.menu('0').getAttribute('label')).toBe('Flow: Color, No Color');
	expect(view.menu('1').getAttribute('label')).toBe('Notes: Color, #0000ff');
	expect(view.transparency('1').value).toBe('25');
	expect(view.grid('1').value).toBe('#0000ff');
	view.pick('0', '#C00000');
	expect(view.menu('0').getAttribute('label')).toBe('Flow: Color, #c00000');
	view.transparency('0').value = '40';
	view.pick('1', 'none');
	view.ok();
	await vi.waitFor(() => expect(view.dialog.dialog.open).toBe(false));
	expect(view.layers()[0]).toMatchObject({ color: '#c00000', colorOpacity: 0.6 });
	expect(view.layers()[1]!.color).toBeUndefined();
	expect(view.announce).toHaveBeenLastCalledWith('Updated 2 layers.');
	await view.controller.undo();
	expect(view.layers()[0]!.color).toBeUndefined();
	expect(view.layers()[1]!.color).toBe('#0000ff');
	view.dispose();
});

it('opens More Colors on the color of the layer and keeps the choice until OK', async () => {
	const view = await setup();
	view.dialog.open();
	view
		.grid('1')
		.dispatchEvent(new CustomEvent('office-color-more', { bubbles: true, composed: true }));
	const more = view.root.querySelectorAll<HTMLElement & { open: boolean }>('.more-colors-dialog');
	const open = [...more].find((item) => item.open)!;
	const custom = open.querySelector<HTMLElement & { value: string }>('office-ui-color-custom')!;
	expect(custom.value).toBe('#0000ff');
	custom.value = '#123456';
	open
		.querySelector('[command="more-colors-dialog-ok"]')!
		.dispatchEvent(new CustomEvent('office-command'));
	expect(view.menu('1').getAttribute('label')).toBe('Notes: Color, #123456');
	expect(view.layers()[1]!.color).toBe('#0000ff');
	view.dispose();
});

it('says which transparency it takes and saves nothing until it gets one', async () => {
	const view = await setup();
	view.dialog.open();
	view.transparency('1').value = '140';
	view.ok();
	expect(view.dialog.dialog.error.textContent).toBe('Enter a transparency from 0 to 100 percent.');
	expect(view.dialog.dialog.open).toBe(true);
	expect(view.layers()[1]!.colorOpacity).toBe(0.75);
	view.dispose();
});

it('has every text of the dialog in every language', () => {
	const [first, ...others] = Object.values(LAYER_STRINGS).map((strings) => Object.keys(strings));
	for (const keys of others) expect(keys).toEqual(first);
	const holes = (text: string) => (text.match(/\{\w+\}/g) ?? []).sort();
	for (const strings of Object.values(LAYER_STRINGS))
		for (const [english, text] of Object.entries(strings))
			expect(holes(text)).toEqual(holes(english));
});
