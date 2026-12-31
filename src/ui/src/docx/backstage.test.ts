// @vitest-environment jsdom
import type { OfficeUiRibbonCustomizer } from '../ribbon/customize/customizer';
import { COLLABORATION_OFF_STATE, type CollaborationState } from 'ooxml-core/collab/light';
import { createDocument } from 'ooxml-core/docx';
import type { CloudFileProvider } from 'ooxml-core/embedding';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createRibbon } from './ribbon';
import { applyRibbonVisibility } from './ribbon-visibility';
import { createBackstage, type BackstageHandlers } from './backstage';
import { documentStats } from 'ooxml-core/docx';
import { localizeElement } from './localization';
import { EMPTY_WORD_CUSTOMIZATION, resolveWordCustomization } from './customization';

afterEach(() => {
	document.body.innerHTML = '';
	localStorage.removeItem('ooxml.docx.recipientCsvDelimiter');
	localStorage.removeItem('ooxml.docx.ribbonLayout');
});

function setup(overrides: Partial<BackstageHandlers> = {}) {
	const model = createDocument();
	model.blocks = [{ type: 'paragraph', id: 'p', runs: [{ text: 'Hello there' }] }];
	const calls: Array<[string, string | undefined]> = [];
	const options: Array<[string, string]> = [];
	const properties: Array<[string, string]> = [];
	const handlers: BackstageHandlers = {
		fileCommand: (command, name) => calls.push([command, name]),
		close: vi.fn(),
		summary: () => ({
			fileName: 'Report.docx',
			model,
			words: 2,
			stats: documentStats(model),
			saveState: 'dirty',
		}),
		options: () => ({ locale: 'en', theme: 'auto', author: 'Ann' }),
		setProperty: (key, value) => properties.push([key, value]),
		setOption: (key, value) => options.push([key, value]),
		ribbon: () => undefined,
		hiddenActions: () => [],
		setHiddenActions: () => {},
		sharing: () => ({ state: () => COLLABORATION_OFF_STATE, stop: () => undefined }),
		customization: () => EMPTY_WORD_CUSTOMIZATION,
		fileProviders: () => [],
		openCloudFile: async () => undefined,
		locale: () => 'en',
		regionContext: (region) => ({
			region,
			editor: document.body,
			fileName: 'Report.docx',
			locale: 'en',
			canEdit: true,
			close: () => undefined,
		}),
		...overrides,
	};
	const backstage = createBackstage(handlers);
	document.body.append(backstage.element, backstage.optionsDialog);
	return { backstage, handlers, calls, options, properties, model };
}
type OptionsDialog = HTMLElement & { category: string; open: boolean };
const tabs = (dialog: HTMLElement) =>
	[...dialog.shadowRoot!.querySelectorAll('[role="tab"]')].map((tab) => tab.textContent);
const field = <T extends HTMLElement>(dialog: HTMLElement, key: string) =>
	dialog.shadowRoot!.querySelector<T>(`[data-key="${key}"] input, [data-key="${key}"] select`)!;
type Updating = HTMLElement & { updateComplete: Promise<unknown> };
/** The navigation buttons of the shared backstage, once it has rendered. */
const navButtons = async (root: HTMLElement) => {
	await (root as Updating).updateComplete;
	return [...root.shadowRoot!.querySelectorAll<HTMLButtonElement>('button')];
};
const nav = async (root: HTMLElement) => (await navButtons(root)).map((b) => b.textContent?.trim());
const click = (root: HTMLElement, label: string) =>
	[...root.querySelectorAll<HTMLButtonElement>('.dve-backstage-content button')]
		.find((b) => b.textContent === label)!
		.click();

describe('File backstage', () => {
	it('shows the Word AutoCorrect settings and applies them on OK', () => {
		const { backstage, options } = setup();
		backstage.open('options');
		const dialog = backstage.optionsDialog as OptionsDialog;
		dialog.category = 'proofing';
		const smartQuotes = field<HTMLInputElement>(dialog, 'smartQuotes');
		expect(smartQuotes.checked).toBe(true);
		smartQuotes.checked = false;
		smartQuotes.dispatchEvent(new Event('change'));
		expect(options).toEqual([]);
		dialog.shadowRoot!.querySelector<HTMLButtonElement>('[data-action="ok"]')!.click();
		expect(options).toEqual([['smartQuotes', 'false']]);
	});

	it('offers management for Office Add-ins and shows macro security without font options', () => {
		const manageAddIns = vi.fn();
		const { backstage } = setup({ manageAddIns });
		backstage.open('options');
		const dialog = backstage.optionsDialog as OptionsDialog;
		dialog.category = 'add-ins';
		const manage = dialog.shadowRoot!.querySelector<HTMLButtonElement>('.section-action')!;
		expect(manage.textContent).toBe('Manage Add-ins');
		manage.click();
		expect(manageAddIns).toHaveBeenCalledOnce();

		dialog.category = 'trust';
		expect(dialog.shadowRoot!.textContent).toContain('select Enable Content');
	});

	it('starts at Home with working local file actions', () => {
		const { backstage, calls } = setup();
		backstage.open();
		expect(backstage.element.querySelector('h2')?.textContent).toBe('Home');
		click(backstage.element, 'Open');
		expect(calls).toEqual([['open', undefined]]);
	});

	it('offers to save personal information again while each save removes it', async () => {
		const label = 'Allow this information to be saved in your file';
		const allow = vi.fn(async () => {
			delete model.packageInformation;
			return true;
		});
		let canAllow = false;
		const { backstage, model } = setup({
			personalInformation: { canAllow: () => canAllow, allow },
		});
		const button = () =>
			[...backstage.element.querySelectorAll<HTMLButtonElement>('.dve-backstage-card button')].find(
				(item) => item.textContent === label,
			);
		backstage.open('info');
		expect(button()).toBeUndefined();
		model.packageInformation = { removePersonalInformation: true };
		backstage.open('info');
		expect(button()?.disabled).toBe(true);
		canAllow = true;
		backstage.open('info');
		button()!.click();
		await vi.waitFor(() => expect(button()).toBeUndefined());
		expect(allow).toHaveBeenCalledOnce();
	});

	it('makes the editor inert while open and restores focus and prior inert state', () => {
		const opener = document.createElement('button');
		const disabledRegion = document.createElement('div');
		disabledRegion.inert = true;
		document.body.append(opener, disabledRegion);
		const { backstage } = setup();
		opener.focus();
		backstage.open('info');
		expect(opener.inert).toBe(true);
		backstage.close();
		expect(document.activeElement).toBe(opener);
		expect(opener.inert).toBe(false);
		expect(disabledRegion.inert).toBe(true);
	});
	it("lists Word's file actions in order", async () => {
		const { backstage } = setup();
		expect(await nav(backstage.element)).toEqual([
			'←',
			'Home',
			'Info',
			'New',
			'Open',
			'Save',
			'Save As',
			'Print',
			'Export',
			'Share',
			'Close',
			'Options',
		]);
	});

	it('adds Account with Connected services only when fileProviders is set', async () => {
		const provider: CloudFileProvider = {
			id: 'cloud',
			label: 'Cloud',
			account: () => ({ name: 'Ada' }),
			signIn: async () => ({ name: 'Ada' }),
			list: async () => ({ entries: [] }),
			open: async () => {
				throw new Error('unused');
			},
		};
		const without = setup();
		expect(await nav(without.backstage.element)).not.toContain('Account');
		without.backstage.open('account');
		expect(without.backstage.element.querySelector('office-ui-connected-services')).toBeNull();
		document.body.innerHTML = '';

		const { backstage } = setup({ fileProviders: () => [provider] });
		const labels = await nav(backstage.element);
		expect(labels.indexOf('Account')).toBe(labels.indexOf('Close') + 1);
		backstage.open('account');
		const list = backstage.element.querySelector<HTMLElement>('office-ui-connected-services')!;
		await (list as Updating).updateComplete;
		expect([...list.shadowRoot!.querySelectorAll('.service')].map((r) => r.textContent)).toEqual([
			expect.stringContaining('Cloud'),
		]);
		expect(list.shadowRoot!.textContent).toContain('Connected services');
		backstage.element.dataset.editorLocale = 'de';
		backstage.relocalize();
		const german = backstage.element.querySelector<HTMLElement>('office-ui-connected-services')!;
		await (german as Updating).updateComplete;
		expect(german.shadowRoot!.textContent).toContain('Verbundene Dienste');
	});

	it('Info shows the file, its state and the properties panel', () => {
		const { backstage } = setup();
		backstage.open('info');
		const text = backstage.element.textContent!;
		expect(text).toContain('Report.docx');
		expect(text).toContain('Unsaved changes');
		expect(text).toContain('Characters (with spaces)');
		expect(backstage.element.querySelector('.dve-backstage-properties')!.textContent).toContain(
			'11',
		);
		expect(text).toContain('Letter'.toUpperCase());
	});

	it('Save runs the save command and closes', async () => {
		const { backstage, calls, handlers } = setup();
		backstage.open();
		(await navButtons(backstage.element)).find((b) => b.textContent?.trim() === 'Save')!.click();
		expect(calls).toEqual([['save', undefined]]);
		expect(handlers.close).toHaveBeenCalled();
	});

	it('Save As sends the chosen file name, and ignores an empty one', () => {
		const { backstage, calls } = setup();
		backstage.open('saveAs');
		const name = backstage.element.querySelector<HTMLInputElement>(
			'input[aria-label="File name"]',
		)!;
		expect(name.value).toBe('Report.docx');
		name.value = 'Final draft';
		click(backstage.element, 'Save');
		// The chosen format's extension is added to a bare name.
		expect(calls).toEqual([['saveAs', 'Final draft.docx']]);
		backstage.open('saveAs');
		const again = backstage.element.querySelector<HTMLInputElement>(
			'input[aria-label="File name"]',
		)!;
		again.value = '   ';
		click(backstage.element, 'Save');
		expect(calls).toHaveLength(1);
	});

	it('Export offers PDF (via print), DOCX and plain text', () => {
		const { backstage, calls } = setup();
		backstage.open('export');
		click(backstage.element, 'Create PDF');
		backstage.open('export');
		click(backstage.element, 'Save a copy as DOCX');
		backstage.open('export');
		click(backstage.element, 'Export as plain text');
		expect(calls.map(([command]) => command)).toEqual(['exportPdf', 'export', 'exportText']);
	});

	it('Share says what the session is doing, opens the dialog and stops the session', () => {
		let state: CollaborationState = COLLABORATION_OFF_STATE;
		const stop = vi.fn();
		const { backstage, calls } = setup({ sharing: () => ({ state: () => state, stop }) });
		backstage.open('share');
		const page = backstage.element.querySelector('[data-backstage-page="share"]')!;
		expect(page.querySelector('[role="status"]')!.textContent).toBe('Not sharing.');
		expect(page.querySelector('[data-share="stop"]')).toBeNull();
		state = {
			active: true,
			roomId: 'doc-1',
			status: 'connected',
			synced: true,
			people: [{ clientId: 1, name: '<b>Ada</b>', color: '#112233', self: true }],
		};
		backstage.sharingChanged();
		expect(page.querySelector('[role="status"]')!.textContent).toBe('Connected.');
		expect(page.textContent).toContain('doc-1');
		expect(page.querySelector('b')).toBeNull();
		page.querySelector<HTMLButtonElement>('[data-share="stop"]')!.click();
		expect(stop).toHaveBeenCalledOnce();
		page.querySelector<HTMLButtonElement>('[data-share="open"]')!.click();
		expect(calls).toEqual([['share', undefined]]);
	});

	it('Close closes the File view and sends the command', async () => {
		const { backstage, calls, handlers } = setup();
		backstage.open('info');
		(await navButtons(backstage.element)).find((b) => b.textContent?.trim() === 'Close')!.click();
		expect(handlers.close).toHaveBeenCalled();
		expect(calls).toEqual([['close', undefined]]);
	});

	it('Print shows paper facts and prints', () => {
		const { backstage, calls } = setup();
		backstage.open('print');
		expect(backstage.element.textContent).toContain('Paper size');
		click(backstage.element, 'Print');
		expect(calls).toEqual([['print', undefined]]);
	});

	it('Options opens the shared dialog over the document, in the Word Options categories', () => {
		const { backstage } = setup();
		backstage.open('info');
		backstage.open('options');
		const dialog = backstage.optionsDialog as OptionsDialog;
		expect(backstage.isOpen).toBe(false);
		expect(dialog.open).toBe(true);
		expect(tabs(dialog)).toEqual([
			'General',
			'Display',
			'Proofing',
			'Save',
			'Data',
			'Language',
			'Accessibility',
			'Advanced',
			'Customize Ribbon',
			'Quick Access Toolbar',
			'Add-ins',
			'Trust Center',
		]);
		expect(dialog.getAttribute('heading')).toBe('Options');
	});

	it('Options reads the current values and applies them on OK', () => {
		const { backstage, options } = setup();
		backstage.open('options');
		const dialog = backstage.optionsDialog as OptionsDialog;
		const name = field<HTMLInputElement>(dialog, 'author');
		expect(name.value).toBe('Ann');
		name.value = 'Bea';
		name.dispatchEvent(new Event('input'));
		dialog.category = 'language';
		const language = field<HTMLSelectElement>(dialog, 'locale');
		expect(language.value).toBe('en');
		language.value = 'de';
		language.dispatchEvent(new Event('change'));
		expect(options).toEqual([]);
		dialog.shadowRoot!.querySelector<HTMLButtonElement>('[data-action="ok"]')!.click();
		expect(options).toEqual([
			['locale', 'de'],
			['author', 'Bea'],
		]);
		expect(dialog.open).toBe(false);
	});

	it('remembers the selected CSV field separator when Word Options reopens', () => {
		const { backstage } = setup();
		const dialog = backstage.optionsDialog as OptionsDialog;
		const open = () => {
			backstage.open('options');
			dialog.category = 'data';
			return field<HTMLSelectElement>(dialog, 'recipientCsvDelimiter');
		};
		const separator = open();
		expect(separator.value).toBe('auto');
		separator.value = ';';
		separator.dispatchEvent(new Event('change'));
		dialog.shadowRoot!.querySelector<HTMLButtonElement>('[data-action="ok"]')!.click();
		expect(open().value).toBe(';');
	});

	it('Options offers only the display settings the editor reports, and marks the rest', () => {
		const { backstage } = setup({
			options: () => ({
				locale: 'en',
				theme: 'dark',
				author: 'Ann',
				spellCheck: true,
				showRuler: false,
			}),
		});
		backstage.open('options');
		const dialog = backstage.optionsDialog as OptionsDialog;
		expect(field<HTMLSelectElement>(dialog, 'theme').value).toBe('dark');
		dialog.category = 'display';
		expect(field<HTMLInputElement>(dialog, 'showRuler')).toBeTruthy();
		expect(dialog.shadowRoot!.querySelector('[data-key="showMarks"]')).toBeNull();
		dialog.category = 'accessibility';
		expect(dialog.shadowRoot!.querySelector('.unavailable')).toBeNull();
		expect(field<HTMLInputElement>(dialog, 'reduceMotion').disabled).toBe(false);
		// The theme is on this page as well, one setting in two places.
		expect(field<HTMLSelectElement>(dialog, 'theme').value).toBe('dark');
		dialog.category = 'general';
		expect(field<HTMLInputElement>(dialog, 'miniToolbar').disabled).toBe(true);
	});

	it('follows the display language', async () => {
		const { backstage } = setup();
		backstage.element.dataset.editorLocale = 'fr';
		backstage.relocalize();
		backstage.open('saveAs');
		expect(backstage.element.querySelector('h2')!.textContent).toBe('Enregistrer sous');
		localizeElement(backstage.element, 'fr');
		expect(await nav(backstage.element)).toContain('Exporter');
	});
});

/** The Customize Ribbon pane loads when the dialog opens; every tab and group is opened here. */
async function customizeReady(dialog: HTMLElement): Promise<ShadowRoot> {
	await vi.waitFor(() =>
		expect(
			dialog.querySelector('office-ui-ribbon-customizer')?.shadowRoot?.querySelector('section'),
		).toBeTruthy(),
	);
	const customizer = dialog.querySelector(
		'office-ui-ribbon-customizer',
	) as OfficeUiRibbonCustomizer;
	customizer.open = new Set(
		customizer.catalog.flatMap(({ key, groups }) => [key, ...groups.map((group) => group.key)]),
	);
	await customizer.updateComplete;
	return customizer.shadowRoot!;
}
const EMPTY = { hidden: [], hiddenTabs: [], tabs: [], names: {}, groups: {}, commands: {} };

describe('Customize Ribbon', () => {
	it('lists every command with a checkbox and reports the unchecked ones as hidden', async () => {
		const ribbon = createRibbon();
		document.body.append(ribbon);
		const hidden: string[][] = [];
		const { backstage } = setup({
			ribbon: () => ribbon,
			hiddenActions: () => ['italic'],
			setHiddenActions: (ids) => hidden.push(ids),
		});
		backstage.open('customize');
		const pane = await customizeReady(backstage.optionsDialog);
		const dialog = backstage.optionsDialog as OptionsDialog;
		expect(dialog.category).toBe('ribbon');
		const boxes = [...pane.querySelectorAll<HTMLInputElement>('label.name input')];
		const named = (label: string) =>
			boxes.find((b) => b.parentElement!.textContent!.trim() === label)!;
		expect(boxes.length).toBeGreaterThan(40);
		expect(named('Bold').checked).toBe(true);
		expect(named('Italic').checked).toBe(false);
		expect(named('Select Recipients').checked).toBe(true);
		named('Select Recipients').click();
		named('Bold').click();
		expect(hidden.at(-1)).toEqual(expect.arrayContaining(['bold', 'italic', 'select-recipients']));
		pane.querySelector<HTMLButtonElement>('[data-focus="reset"]')!.click();
		expect(hidden.at(-1)).toEqual([]);
	});

	it('leaves out the commands a host capability removed', async () => {
		const ribbon = createRibbon();
		document.body.append(ribbon);
		const hidden: string[][] = [];
		const { backstage } = setup({
			ribbon: () => ribbon,
			setHiddenActions: (ids) => hidden.push(ids),
			customization: () =>
				resolveWordCustomization({ capabilities: { print: false, copy: false } }),
		});
		backstage.open('customize');
		const pane = await customizeReady(backstage.optionsDialog);
		const labels = [...pane.querySelectorAll('label.name')].map((row) => row.textContent!.trim());
		expect(labels).toContain('Bold');
		expect(labels).not.toContain('Print');
		expect(labels).not.toContain('Copy');
		pane.querySelector<HTMLButtonElement>('[data-focus="reset"]')!.click();
		expect(hidden.at(-1)).toEqual([]);
	});

	it('puts the ribbon back when the dialog is cancelled', async () => {
		const ribbon = createRibbon();
		document.body.append(ribbon);
		let hiddenNow: string[] = ['italic'];
		const { backstage } = setup({
			ribbon: () => ribbon,
			hiddenActions: () => hiddenNow,
			setHiddenActions: (ids) => (hiddenNow = ids),
		});
		backstage.open('customize');
		const pane = await customizeReady(backstage.optionsDialog);
		const dialog = backstage.optionsDialog as OptionsDialog;
		pane.querySelector<HTMLInputElement>('label.name input')!.click();
		expect(hiddenNow).not.toEqual(['italic']);
		dialog.shadowRoot!.querySelector<HTMLButtonElement>('[data-action="cancel"]')!.click();
		expect(hiddenNow).toEqual(['italic']);
	});

	it('reorders groups and commands, keeps the layout on this device and resets it', async () => {
		const ribbon = createRibbon();
		document.body.append(ribbon);
		let hiddenNow: string[] = [];
		const { backstage } = setup({
			ribbon: () => ribbon,
			hiddenActions: () => hiddenNow,
			setHiddenActions: (ids) => (hiddenNow = ids),
		});
		const homeGroups = () =>
			[...ribbon.querySelectorAll<HTMLElement>('#dve-panel-home > .ribbon-group')].map(
				(group) => group.dataset.label,
			);
		const fontCommands = () =>
			[
				...ribbon.querySelectorAll<HTMLElement>(
					'#dve-panel-home > .ribbon-group[data-label="Font"] [aria-label]',
				),
			].map((control) => control.getAttribute('aria-label'));
		const before = homeGroups();
		backstage.open('customize');
		const pane = await customizeReady(backstage.optionsDialog);
		const button = (label: string) =>
			pane.querySelector<HTMLButtonElement>(`button[aria-label="${label}"]`)!;
		expect(button('Move Clipboard up').disabled).toBe(true);
		button('Move Font up').click();
		expect(homeGroups().slice(0, 2)).toEqual(['Font', 'Clipboard']);
		// Focus stays on the group's buttons, now that Move up is off at the top.
		expect(pane.activeElement?.getAttribute('aria-label')).toBe('Move Font down');
		const italicBefore = fontCommands().indexOf('Italic');
		button('Move Italic up').click();
		expect(fontCommands().indexOf('Italic')).toBe(italicBefore - 1);
		pane.querySelector<HTMLInputElement>('label.name input')!.click();
		const stored = JSON.parse(localStorage.getItem('ooxml.docx.ribbonLayout')!);
		expect(stored.groups.home.slice(0, 2)).toEqual(['home:Font', 'home:Clipboard']);
		expect(stored.commands['home:Font']).toContain('italic');
		expect(stored.hidden).toEqual(hiddenNow);
		expect(hiddenNow.length).toBe(1);

		// A new ribbon (a later session) takes the saved order when its visibility applies.
		const next = createRibbon();
		applyRibbonVisibility(next, true, []);
		expect(next.querySelector('#dve-panel-home > .ribbon-group')!.getAttribute('data-label')).toBe(
			'Font',
		);

		pane.querySelector<HTMLButtonElement>('[data-focus="reset"]')!.click();
		expect(homeGroups()).toEqual(before);
		expect(fontCommands().indexOf('Italic')).toBe(italicBefore);
		expect(hiddenNow).toEqual([]);
		expect(JSON.parse(localStorage.getItem('ooxml.docx.ribbonLayout')!)).toEqual(EMPTY);
	});

	it('puts the order back when the dialog is cancelled', async () => {
		const ribbon = createRibbon();
		document.body.append(ribbon);
		const { backstage } = setup({ ribbon: () => ribbon });
		const first = () =>
			ribbon.querySelector('#dve-panel-home > .ribbon-group')!.getAttribute('data-label');
		backstage.open('customize');
		const pane = await customizeReady(backstage.optionsDialog);
		const dialog = backstage.optionsDialog as OptionsDialog;
		pane.querySelector<HTMLButtonElement>('button[aria-label="Move Font up"]')!.click();
		expect(first()).toBe('Font');
		dialog.shadowRoot!.querySelector<HTMLButtonElement>('[data-action="cancel"]')!.click();
		expect(first()).toBe('Clipboard');
		expect(localStorage.getItem('ooxml.docx.ribbonLayout')).toBe(JSON.stringify(EMPTY));
	});

	it('shows the Customize Ribbon page in the display language', async () => {
		const ribbon = createRibbon();
		document.body.append(ribbon);
		const { backstage } = setup({
			ribbon: () => ribbon,
			options: () => ({ locale: 'fr', theme: 'auto', author: 'Ann' }),
		});
		backstage.element.dataset.editorLocale = 'fr';
		backstage.relocalize();
		backstage.open('customize');
		const pane = await customizeReady(backstage.optionsDialog);
		const dialog = backstage.optionsDialog as OptionsDialog;
		expect(tabs(dialog)).toContain('Personnaliser le ruban');
		expect(dialog.shadowRoot!.querySelector('[data-action="cancel"]')!.textContent).toContain(
			'Annuler',
		);
		const text = pane.textContent!;
		expect(text).toContain('Réinitialiser toutes les personnalisations');
	});
});

it('edits document properties from Info', () => {
	const s = setup();
	s.model.properties = { title: 'Report' };
	s.backstage.open('info');
	const title = s.backstage.element.querySelector<HTMLInputElement>('[aria-label="Title"]')!;
	expect(title.value).toBe('Report');
	const author = s.backstage.element.querySelector<HTMLInputElement>('[aria-label="Author"]')!;
	author.value = 'Bo';
	author.dispatchEvent(new Event('change'));
	expect(s.properties).toEqual([['creator', 'Bo']]);
});

it('shows the document properties read-only on a read-only document', () => {
	const s = setup({ readOnly: () => true });
	s.backstage.open('info');
	const title = s.backstage.element.querySelector<HTMLInputElement>('[aria-label="Title"]')!;
	expect(title.readOnly).toBe(true);
});
