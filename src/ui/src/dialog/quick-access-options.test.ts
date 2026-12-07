// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { DocxEditorElement, registerDocxEditor } from '../docx';
import { XlsxEditorElement, defineXlsxEditor } from '../xlsx';
import type { OfficeUiOptionsDialog } from './options-dialog';
import type { OfficeUiTitleBar } from '../chrome/title-bar';

registerDocxEditor();
defineXlsxEditor();

afterEach(() => {
	document.body.replaceChildren();
	for (const product of ['docx', 'xlsx'])
		localStorage.removeItem(`ooxml.${product}.quickAccessToolbar`);
});

function mount(product: 'docx' | 'xlsx', canOpen = true) {
	const editor = document.createElement(`${product}-editor`);
	if (editor instanceof DocxEditorElement || editor instanceof XlsxEditorElement)
		editor.customization = { capabilities: { open: canOpen } };
	document.body.append(editor);
	const root = editor.shadowRoot!;
	const title = () => root.querySelector<OfficeUiTitleBar>('[part="title-bar"]')!;
	const below = () => root.querySelector<OfficeUiTitleBar>('[part="quick-access-toolbar"]');
	async function openOptions() {
		root.querySelector('office-ui-ribbon')!.dispatchEvent(new CustomEvent('office-ribbon-file'));
		root
			.querySelector('office-ui-backstage')!
			.shadowRoot!.querySelector<HTMLButtonElement>('[data-backstage-item="options"]')!
			.click();
		const dialog = await vi.waitFor(() => {
			const opened = root.querySelector<OfficeUiOptionsDialog>('office-ui-options-dialog[open]');
			expect(opened).not.toBeNull();
			return opened!;
		});
		dialog.shadowRoot!.querySelector<HTMLButtonElement>('[data-category="qat"]')!.click();
		return dialog.shadowRoot!;
	}
	return { editor, title, below, openOptions };
}

const ids = (title: OfficeUiTitleBar | null) =>
	title?.state.quickAccess?.items.map((item) => item.id) ?? [];
const action = (options: ShadowRoot, name: string) =>
	options.querySelector<HTMLButtonElement>(`[data-action="${name}"]`)!.click();

describe.each(['docx', 'xlsx'] as const)('%s Quick Access Toolbar', (product) => {
	it('applies the ordered command list, placement and labels on OK and restores them on reload', async () => {
		const app = mount(product);
		let options = await app.openOptions();
		const defaults = ['save', 'undo', 'redo'];
		expect(ids(app.title())).toEqual(defaults);
		expect(options.querySelector('.unavailable')).toBeNull();
		const edit = () => {
			const choose = options.querySelector<HTMLSelectElement>('#choices-qatCommands')!;
			choose.value = 'open';
			choose.parentElement!.querySelector('button')!.click();
			options.querySelector<HTMLButtonElement>('button[aria-label="Move Open up"]')!.click();
			options.querySelector<HTMLButtonElement>('button[aria-label="Remove Undo"]')!.click();
			const position = options.querySelector<HTMLSelectElement>('[data-key="qatPosition"] select')!;
			position.value = 'below';
			position.dispatchEvent(new Event('change'));
			options.querySelector<HTMLInputElement>('[data-key="qatShowLabels"] input')!.click();
		};
		edit();
		expect(ids(app.title())).toEqual(defaults);
		action(options, 'cancel');
		options = await app.openOptions();
		expect(ids(app.title())).toEqual(defaults);
		edit();
		action(options, 'ok');
		expect(ids(app.title())).toEqual([]);
		expect(ids(app.below())).toEqual(['save', 'open', 'redo']);
		expect(app.below()?.shadowRoot?.querySelector('[data-command="open"] small')?.textContent).toBe(
			'Open',
		);
		const calls: string[] = [];
		app.editor.addEventListener('file-command', (event) => {
			if (event instanceof CustomEvent) calls.push(event.detail.command);
			event.preventDefault();
		});
		app.below()!.shadowRoot!.querySelector<HTMLButtonElement>('[data-command="open"]')!.click();
		expect(calls).toEqual(['open']);

		app.editor.remove();
		const reloaded = mount(product);
		expect(ids(reloaded.below())).toEqual(['save', 'open', 'redo']);
		options = await reloaded.openOptions();
		options.querySelector<HTMLInputElement>('[data-key="qatVisible"] input')!.click();
		action(options, 'ok');
		expect(reloaded.below()).toBeNull();
		expect(ids(reloaded.title())).toEqual([]);
		options = await reloaded.openOptions();
		action(options, 'reset');
		action(options, 'ok');
		expect(ids(reloaded.title())).toEqual(defaults);
	});

	it('leaves host-disabled commands out of the toolbar and its settings', async () => {
		localStorage.setItem(`ooxml.${product}.quickAccessToolbar`, '{"qatCommands":"open,save"}');
		const app = mount(product, false);
		expect(ids(app.title())).toEqual(['save']);
		const options = await app.openOptions();
		expect(options.querySelector('button[aria-label="Remove Open"]')).toBeNull();
		expect(options.querySelector('#choices-qatCommands option[value="open"]')).toBeNull();
	});
});
