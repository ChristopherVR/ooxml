// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { setOfficeAddInCatalog } from '../../ribbon/add-in-settings';
import { createWorkbook } from 'ooxml-core/xlsx';
import { createBackstage, type Backstage, type BackstageHost, type EditorOptions } from './index';
import { loadEditorStrings, registerRibbonTabs, resetRibbonTabs } from 'ooxml-core/xlsx/ui';
import { shellFixture, spyCommand } from '../test-support/shell';
import { readCsvPreferences } from '../csv-preferences';

function setup(
	workbook = createWorkbook(),
	extra: Partial<EditorOptions> = {},
	hostExtra: Partial<BackstageHost> = {},
) {
	const { core } = shellFixture(workbook);
	const calls: unknown[][] = [];
	let hidden: string[] = [];
	const options: EditorOptions = {
		locale: 'en',
		theme: 'auto',
		author: 'Ada',
		calculation: 'automatic',
		iteration: undefined,
		...extra,
	};
	const host: BackstageHost = {
		ctx: core.ctx,
		fileName: () => 'Book1.xlsx',
		saveState: () => 'saved',
		fileCommand: (...args) => calls.push(['file', ...args]),
		newFromTemplate: (id) => calls.push(['template', id]),
		close: () => calls.push(['close']),
		options: () => options,
		setOption: (key, value) => calls.push(['option', key, value]),
		setProperty: (key, value) => calls.push(['property', key, value]),
		hiddenActions: () => hidden,
		setHiddenActions: (ids) => {
			hidden = ids;
			calls.push(['hidden', ids]);
		},
		...hostExtra,
	};
	const backstage = createBackstage(host);
	core.ctx.root.append(backstage.element);
	return { core, backstage, calls, el: backstage.element };
}
type OptionsDialog = HTMLElement & {
	category: string;
	open: boolean;
	updateComplete: Promise<unknown>;
};
function optionsDialog(backstage: Backstage): OptionsDialog | null {
	return (
		backstage.element.parentNode?.querySelector<OptionsDialog>('office-ui-options-dialog') ?? null
	);
}
async function openOptions(backstage: Backstage, page: 'options' | 'customize' = 'options') {
	await backstage.open(page);
	const dialog = optionsDialog(backstage);
	if (!dialog) throw new Error('Excel Options did not open');
	return dialog;
}
const dialogTabs = (dialog: HTMLElement) =>
	[...dialog.shadowRoot!.querySelectorAll('[role="tab"]')].map((tab) => tab.textContent);
const dialogField = <T extends HTMLElement>(dialog: HTMLElement, key: string) =>
	dialog.shadowRoot!.querySelector<T>(`[data-key="${key}"] input, [data-key="${key}"] select`)!;
const dialogAction = (dialog: HTMLElement, action: 'ok' | 'cancel' | 'reset') =>
	dialog.shadowRoot!.querySelector<HTMLButtonElement>(`[data-action="${action}"]`)!;
const button = (root: HTMLElement, text: string) =>
	[...root.querySelectorAll<HTMLButtonElement>('.xve-backstage-content button')].find(
		(b) => b.textContent?.trim() === text,
	)!;

afterEach(() => {
	resetRibbonTabs();
	localStorage.removeItem('ooxml.xlsx.csvImport');
});

describe('File backstage', () => {
	it('shows Info with properties, the xls compatibility note and the loader warnings', () => {
		const workbook = createWorkbook();
		workbook.format = 'xls';
		workbook.warnings.push('Pivot tables are kept but not shown.');
		const { backstage, el, calls } = setup(workbook);
		backstage.open();
		expect(el.getAttribute('part')).toBe('backstage');
		const notes = [...el.querySelectorAll('.xve-compatibility-notes li')].map(
			(li) => li.textContent,
		);
		expect(notes[0]).toContain('Excel 97-2003');
		expect(notes[1]).toBe('Pivot tables are kept but not shown.');
		const title = el.querySelector<HTMLInputElement>('input[aria-label="Title"]')!;
		title.value = 'Q3';
		title.dispatchEvent(new Event('change'));
		expect(calls).toContainEqual(['property', 'title', 'Q3']);
	});

	it('offers Protect Workbook unless the host hides file.encrypt or the workbook is read-only', () => {
		const protect = (hostExtra: Partial<BackstageHost>, readOnly = false) => {
			const { core, backstage, el } = setup(createWorkbook(), {}, hostExtra);
			core.setReadOnly(readOnly);
			backstage.open('info');
			const titles = [...el.querySelectorAll('.xve-backstage-card h3')].map((h) => h.textContent);
			el.remove();
			return titles.includes('Protect Workbook');
		};
		const setPassword = async () => undefined;
		expect(protect({ setPassword })).toBe(true);
		expect(protect({ setPassword, isHidden: (id) => id === 'file.encrypt' })).toBe(false);
		expect(protect({ setPassword }, true)).toBe(false);
	});

	it('lays Info out as Word does: short property list, Show all properties, Manage Workbook', () => {
		const { backstage, el, calls } = setup();
		backstage.open('info');
		const visible = () =>
			[...el.querySelectorAll<HTMLInputElement>('.xve-backstage-properties input[type="text"]')]
				.filter((input) => !input.closest('[hidden]'))
				.map((input) => input.getAttribute('aria-label'));
		expect(visible()).toEqual(['Title', 'Subject', 'Author', 'Tags', 'Comments']);
		const toggle = el.querySelector<HTMLButtonElement>('.xve-backstage-link')!;
		expect(toggle.getAttribute('aria-expanded')).toBe('false');
		toggle.click();
		expect(toggle.textContent).toBe('Show fewer properties');
		expect(visible()).toContain('Category');
		const company = el.querySelector<HTMLInputElement>('input[aria-label="Company"]')!;
		company.value = 'Contoso';
		company.dispatchEvent(new Event('change'));
		expect(calls).toContainEqual(['property', 'company', 'Contoso']);
		const terms = [...el.querySelectorAll('.xve-backstage-columns > div dt')].map(
			(dt) => dt.textContent,
		);
		expect(terms).toEqual([
			'Sheets',
			'Cells with content',
			'Formulas',
			'Defined names',
			'PivotTables',
		]);
		expect(el.textContent).not.toContain('Advanced PivotTables');
	});

	it('creates blank and template workbooks from New', () => {
		const { backstage, el, calls } = setup();
		backstage.open('new');
		el.querySelector<HTMLButtonElement>('[aria-label="Blank workbook"]')!.click();
		el.querySelector<HTMLButtonElement>('[aria-label="Invoice"]')!.click();
		expect(calls).toContainEqual(['file', 'new', undefined]);
		expect(calls).toContainEqual(['template', 'invoice']);
	});

	it('saves as xlsx or csv with the chosen name', () => {
		const { backstage, el, calls } = setup();
		backstage.open('saveAs');
		el.querySelector<HTMLInputElement>('input[aria-label="File name"]')!.value = 'Report';
		button(el, 'Save').click();
		backstage.open('saveAs');
		el.querySelector<HTMLInputElement>('input[aria-label="File name"]')!.value = 'Values';
		el.querySelector<HTMLSelectElement>('select[aria-label="Format"]')!.value = 'csv';
		button(el, 'Save').click();
		expect(calls).toContainEqual(['file', 'saveAs', 'Report.xlsx']);
		expect(calls).toContainEqual(['file', 'exportCsv', 'Values.csv']);
	});

	it('offers templates, add-ins and OpenDocument Spreadsheet in Save As with their extensions', () => {
		const { backstage, el, calls } = setup();
		backstage.open('saveAs');
		const format = el.querySelector<HTMLSelectElement>('select[aria-label="Format"]')!;
		expect([...format.options].map((o) => o.value)).toEqual([
			'xlsx',
			'xltx',
			'xlam',
			'ods',
			'fods',
			'csv',
		]);
		el.querySelector<HTMLInputElement>('input[aria-label="File name"]')!.value = 'Sheet';
		format.value = 'ods';
		button(el, 'Save').click();
		expect(calls).toContainEqual(['file', 'saveAs', 'Sheet.ods']);
		backstage.open('saveAs');
		el.querySelector<HTMLInputElement>('input[aria-label="File name"]')!.value = 'Budget';
		el.querySelector<HTMLSelectElement>('select[aria-label="Format"]')!.value = 'xltx';
		button(el, 'Save').click();
		expect(calls).toContainEqual(['file', 'saveAs', 'Budget.xltx']);
		backstage.open('saveAs');
		el.querySelector<HTMLInputElement>('input[aria-label="File name"]')!.value = 'Flat';
		el.querySelector<HTMLSelectElement>('select[aria-label="Format"]')!.value = 'fods';
		button(el, 'Save').click();
		expect(calls).toContainEqual(['file', 'saveAs', 'Flat.fods']);
	});

	it('offers Export and Options for language, theme, author and calculation', async () => {
		const { backstage, el, calls } = setup();
		backstage.open('export');
		button(el, 'Export as CSV').click();
		expect(calls).toContainEqual(['file', 'exportCsv', undefined]);
		const dialog = await openOptions(backstage);
		dialog.category = 'formulas';
		const calc = dialogField<HTMLSelectElement>(dialog, 'calculation');
		calc.value = 'manual';
		calc.dispatchEvent(new Event('change'));
		dialog.category = 'language';
		const language = dialogField<HTMLSelectElement>(dialog, 'locale');
		language.value = 'zh-CN';
		language.dispatchEvent(new Event('change'));
		expect(calls.filter((call) => call[0] === 'option')).toEqual([]);
		dialogAction(dialog, 'ok').click();
		expect(calls).toContainEqual(['option', 'calculation', 'manual']);
		expect(calls).toContainEqual(['option', 'locale', 'zh-CN']);
	});

	it('opens Options as a dialog over the workbook, in the Excel Options categories', async () => {
		const { backstage, el } = setup();
		backstage.open('info');
		expect(optionsDialog(backstage)).toBeNull();
		const pending = backstage.open('options');
		backstage.close();
		await pending;
		expect(optionsDialog(backstage)).toBeNull();
		backstage.open('info');
		const dialog = await openOptions(backstage);
		expect(backstage.isOpen).toBe(false);
		expect(el.querySelector('[data-backstage-page="options"]')).toBeNull();
		expect(dialog.open).toBe(true);
		expect(dialogTabs(dialog)).toEqual([
			'General',
			'Formulas',
			'Data',
			'Proofing',
			'Save',
			'Language',
			'Accessibility',
			'Advanced',
			'Customize Ribbon',
			'Quick Access Toolbar',
			'Add-ins',
			'Trust Center',
		]);
		dialog.category = 'data';
		expect(dialogField<HTMLInputElement>(dialog, 'leadingZeros').checked).toBe(true);
		expect(dialogField<HTMLInputElement>(dialog, 'reportConversions').checked).toBe(true);
		dialog.category = 'formulas';
		expect(dialogField<HTMLInputElement>(dialog, 'r1c1').disabled).toBe(false);
	});

	it('applies the R1C1 checkbox on OK', async () => {
		const { backstage, calls } = setup();
		const dialog = await openOptions(backstage);
		dialog.category = 'formulas';
		const toggle = dialogField<HTMLInputElement>(dialog, 'r1c1');
		expect(toggle.checked).toBe(false);
		toggle.click();
		dialogAction(dialog, 'ok').click();
		expect(calls).toContainEqual(['option', 'r1c1', true]);
	});

	it('saves CSV preferences on OK, discards Cancel and resets them to the defaults', async () => {
		const { backstage } = setup();
		const open = async () => {
			const dialog = await openOptions(backstage);
			dialog.category = 'data';
			return dialog;
		};
		const leadingZeros = (dialog: OptionsDialog) =>
			dialogField<HTMLInputElement>(dialog, 'leadingZeros');
		const dialog = await open();
		leadingZeros(dialog).click();
		dialogAction(dialog, 'cancel').click();
		expect(readCsvPreferences().leadingZeros).toBe(true);
		leadingZeros(await open()).click();
		dialogAction(dialog, 'ok').click();
		expect(leadingZeros(await open()).checked).toBe(false);
		dialogAction(dialog, 'reset').click();
		expect(leadingZeros(dialog).checked).toBe(true);
		dialogAction(dialog, 'ok').click();
		expect(readCsvPreferences().leadingZeros).toBe(true);
	});

	it('applies Proofing settings on OK and discards them on Cancel', async () => {
		const { backstage } = setup();
		const open = async () => {
			const dialog = await openOptions(backstage);
			dialog.category = 'proofing';
			return dialog;
		};
		const setTypos = (dialog: OptionsDialog, value: boolean) => {
			const field = dialogField<HTMLInputElement>(dialog, 'commonTypos');
			field.checked = value;
			field.dispatchEvent(new Event('change'));
		};
		const dialog = await open();
		expect(dialog.shadowRoot!.querySelector('.unavailable')).toBeNull();
		expect(dialogField<HTMLInputElement>(dialog, 'spellCheck').disabled).toBe(false);
		setTypos(dialog, true);
		dialogAction(dialog, 'cancel').click();
		expect(dialogField<HTMLInputElement>(await open(), 'commonTypos').checked).toBe(false);
		setTypos(dialog, true);
		dialogAction(dialog, 'ok').click();
		expect(dialogField<HTMLInputElement>(await open(), 'commonTypos').checked).toBe(true);
		dialogAction(dialog, 'reset').click();
		dialogAction(dialog, 'ok').click();
		expect(dialogField<HTMLInputElement>(await open(), 'commonTypos').checked).toBe(false);
	});

	it('resets the Excel options to their defaults from Reset all options', async () => {
		const { backstage, calls } = setup();
		const dialog = await openOptions(backstage);
		dialog.category = 'formulas';
		const calc = dialogField<HTMLSelectElement>(dialog, 'calculation');
		calc.value = 'manual';
		calc.dispatchEvent(new Event('change'));
		dialogAction(dialog, 'reset').click();
		expect(dialogField<HTMLSelectElement>(dialog, 'calculation').value).toBe('automatic');
		dialogAction(dialog, 'ok').click();
		expect(calls.filter((call) => call[0] === 'option')).toEqual([]);
	});

	it('hides ribbon commands from Customize Ribbon', async () => {
		const { backstage, calls, core } = setup();
		core.commands.registerAll([
			spyCommand('home.bold', { label: 'Bold' }),
			spyCommand('home.italic', { label: 'Italic' }),
		]);
		registerRibbonTabs([
			{
				id: 'home',
				label: 'Home',
				groups: [
					{
						id: 'font',
						label: 'Font',
						controls: [
							{ kind: 'toggle', command: 'home.bold' },
							{ kind: 'toggle', command: 'home.italic' },
						],
					},
				],
			},
		]);
		const dialog = await openOptions(backstage, 'customize');
		const boxes = () =>
			dialog
				.querySelector('office-ui-ribbon-customizer')
				?.shadowRoot?.querySelectorAll<HTMLInputElement>('label.name input');
		const open = (name: string) =>
			dialog
				.querySelector('office-ui-ribbon-customizer')!
				.shadowRoot!.querySelector<HTMLButtonElement>(`[aria-expanded][aria-label="${name}"]`)!
				.click();
		await vi.waitFor(() => open('Home'));
		await vi.waitFor(() => open('Font'));
		await vi.waitFor(() => expect(boxes()).toHaveLength(2));
		boxes()![0]!.click();
		expect(calls).toContainEqual(['hidden', ['home.bold']]);
	});

	it('turns iterative calculation on and off from the Formulas options', async () => {
		const { backstage, calls } = setup();
		const dialog = await openOptions(backstage);
		dialog.category = 'formulas';
		await dialog.updateComplete;
		const toggle = dialogField<HTMLInputElement>(dialog, 'iterate');
		const count = dialogField<HTMLInputElement>(dialog, 'iterationCount');
		const delta = dialogField<HTMLInputElement>(dialog, 'iterationDelta');
		expect(toggle.checked).toBe(false);
		expect([count.disabled, delta.disabled]).toEqual([true, true]);
		toggle.click();
		await dialog.updateComplete;
		expect(count.disabled).toBe(false);
		count.value = '50';
		count.dispatchEvent(new Event('change'));
		delta.value = '0.01';
		delta.dispatchEvent(new Event('change'));
		dialogAction(dialog, 'ok').click();
		expect(calls.at(-1)).toEqual(['option', 'iteration', { count: 50, delta: 0.01 }]);
		await backstage.open('options');
		dialog.category = 'formulas';
		await dialog.updateComplete;
		expect(dialogField<HTMLInputElement>(dialog, 'iterate').checked).toBe(false);
		dialogField<HTMLInputElement>(dialog, 'iterate').click();
		dialogAction(dialog, 'ok').click();
		expect(calls.at(-1)).toEqual(['option', 'iteration', { count: 100, delta: 0.001 }]);
	});

	it('opens the workbook’s add-in manager from Options and reports its macro policy', async () => {
		const { backstage, core } = setup();
		const { root, host } = core.ctx;
		setOfficeAddInCatalog(host, [{ id: 'notes', label: 'Team Notes', install() {} }]);
		const options = await openOptions(backstage);
		options.category = 'add-ins';
		const manage = options.shadowRoot!.querySelector<HTMLButtonElement>('.section-action')!;
		expect(manage.textContent).toBe('Manage Add-ins');
		manage.focus();
		manage.click();
		await vi.waitFor(() => {
			const manager = root.querySelector('office-ui-add-ins-dialog')?.shadowRoot;
			expect(manager?.querySelector('[aria-selected="true"]')?.textContent).toBe('My Add-ins');
		});
		const manager = root.querySelector('office-ui-add-ins-dialog')!.shadowRoot!;
		manager.querySelector<HTMLButtonElement>('#pivot-1')!.click();
		expect(manager.textContent).toContain('Team Notes');
		manager.querySelector<HTMLButtonElement>('button[slot="footer"]')!.click();
		expect(root.querySelector('office-ui-add-ins-dialog')).toBeNull();
		expect(options.shadowRoot?.activeElement).toBe(manage);

		options.category = 'trust';
		expect(options.shadowRoot!.textContent).toContain('select Enable Content');
		host.setAttribute('disable-macros', '');
		await backstage.open('options');
		options.category = 'trust';
		expect(options.shadowRoot!.textContent).toContain('this app has turned macros off');
		dialogAction(options, 'cancel').click();
		host.remove();
	});

	it('offers the Trust Center font download toggle, off by default', async () => {
		const { backstage, calls } = setup();
		const dialog = await openOptions(backstage);
		dialog.category = 'trust';
		await dialog.updateComplete;
		const toggle = dialogField<HTMLInputElement>(dialog, 'allowFontDownloads');
		expect(toggle.checked).toBe(false);
		expect(toggle.disabled).toBe(false);
		expect(dialog.shadowRoot!.textContent).toContain('Security settings');
		toggle.click();
		dialogAction(dialog, 'ok').click();
		expect(calls).toContainEqual(['option', 'allowFontDownloads', true]);
	});

	it('shows a host-set font download value read-only with the reason', async () => {
		const { backstage, calls } = setup(createWorkbook(), {
			allowFontDownloads: true,
			fontDownloadsLocked: true,
		});
		const dialog = await openOptions(backstage);
		dialog.category = 'trust';
		await dialog.updateComplete;
		const toggle = dialogField<HTMLInputElement>(dialog, 'allowFontDownloads');
		expect([toggle.checked, toggle.disabled]).toEqual([true, true]);
		expect(toggle.closest('[data-key]')!.getAttribute('title')).toBe(
			'This setting is managed by your organization',
		);
		dialogAction(dialog, 'reset').click();
		dialogAction(dialog, 'ok').click();
		expect(calls.filter((call) => call[1] === 'allowFontDownloads')).toEqual([]);
	});

	it('follows the display language', async () => {
		const { backstage, el, core } = setup();
		core.setLocale('fr');
		await loadEditorStrings('fr');
		backstage.relocalize();
		backstage.open();
		expect(el.querySelector('h2')!.textContent).toBe('Informations');
		expect(el.getAttribute('back-label')).toBe('Retour au classeur');
	});

	it('draws the navigation with the shared element and routes its events', async () => {
		const { backstage, el, calls } = setup();
		backstage.open();
		await (el as HTMLElement & { updateComplete: Promise<unknown> }).updateComplete;
		const nav = [...el.shadowRoot!.querySelectorAll<HTMLButtonElement>('[data-backstage-item]')];
		expect(nav.map((item) => item.dataset.backstageItem)).toEqual([
			'info',
			'new',
			'open',
			'save',
			'saveAs',
			'print',
			'share',
			'export',
			'close',
			'options',
		]);
		expect(backstage.isOpen).toBe(true);
		nav.find((item) => item.dataset.backstageItem === 'print')!.click();
		expect(el.querySelector<HTMLElement>('[data-backstage-page="print"]')!.hidden).toBe(false);
		expect(el.querySelector<HTMLElement>('[data-backstage-page="info"]')!.hidden).toBe(true);
		nav.find((item) => item.dataset.backstageItem === 'save')!.click();
		expect(calls).toContainEqual(['close']);
		expect(calls).toContainEqual(['file', 'save']);
		calls.length = 0;
		el.shadowRoot!.querySelector<HTMLButtonElement>('[data-backstage="back"]')!.click();
		expect(calls).toEqual([['close']]);
		expect(backstage.isOpen).toBe(false);
	});
});
