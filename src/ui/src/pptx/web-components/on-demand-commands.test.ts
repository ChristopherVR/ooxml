// @vitest-environment jsdom
// @vitest-fresh-modules: each test loads the on-demand commands as a new page would.
import type { PptxElement, TablePptxElement } from 'ooxml-core/pptx';
import { afterEach, beforeAll, beforeEach, expect, it, vi } from 'vitest';

import type { OfficeUiMessageDialog } from '../../dialog/message-dialog';
import { translationsEn } from '../i18n/translations-en';
import { onDemandSource, resetOnDemand } from '../on-demand-loader';
import {
	buildRibbonGallery,
	createTableBorderPen,
	homeGalleryControls,
	paragraphHomeControls,
	withHomeGalleries,
} from '../render';
import type { RibbonGalleryContext } from '../render';
import type { RibbonInsertState } from '../render';
import { createGraphicInsert } from './ribbon-graphic-insert';
import { registerPptxWebControls } from './index';
import type { PptxUiRibbonHomeElement } from './ribbon-home';
import type { PptxUiPdfExportDialogElement } from './index';

const translate = (key: string) => translationsEn[key] ?? key;
const load = onDemandSource.load;
let download: ReturnType<typeof vi.fn<typeof load>>;

beforeAll(async () => {
	registerPptxWebControls();
	// Have the code in the test runner's cache, so waiting for it is quick on a busy machine.
	await load();
}, 120_000);
beforeEach(() => {
	resetOnDemand();
	download = vi.fn(load);
	onDemandSource.load = download;
	download.mockRejectedValueOnce(new Error('offline'));
});
afterEach(() => {
	onDemandSource.load = load;
	document.body.replaceChildren();
});

const find = <T extends Element>(selector: string, root: ParentNode = document): T | null => {
	const hit = root.querySelector<T>(selector);
	if (hit) return hit;
	for (const element of root.querySelectorAll('*')) {
		const inner = element.shadowRoot && find<T>(selector, element.shadowRoot);
		if (inner) return inner;
	}
	return null;
};
const until = (check: () => unknown) => vi.waitFor(() => expect(check()).toBeTruthy(), 20_000);

/** The one failure message, for the command `title`; `retry` answers it. */
async function answer(title: string, retry: boolean) {
	await until(() => find('office-ui-message-dialog'));
	const dialog = find<OfficeUiMessageDialog>('office-ui-message-dialog')!;
	expect(dialog.heading).toBe(title);
	expect(dialog.message).toBe(translationsEn['pptx.common.loadFailed']);
	expect(dialog.confirmLabel).toBe('Retry');
	dialog.dispatchEvent(
		new CustomEvent((dialog.constructor as unknown as typeof OfficeUiMessageDialog).resultEvent, {
			detail: { confirmed: retry, value: '' },
		}),
	);
	await vi.waitFor(() => expect(find('office-ui-message-dialog')).toBeNull());
}

const table: TablePptxElement = {
	id: 't1',
	type: 'table',
	x: 0,
	y: 0,
	width: 200,
	height: 40,
	tableData: { columnWidths: [1], rows: [{ height: 40, cells: [{ text: '' }] }] },
};

function gallery(id: 'tableEffects' | 'tableDrawTable' | 'tableEraser', ctx: RibbonGalleryContext) {
	document.body.innerHTML = '<div data-pptx-editor-chrome></div>';
	const element = document.createElement('pptx-ui-ribbon-gallery');
	element.translateLabel = translate;
	element.descriptor = buildRibbonGallery(id, ctx);
	document.body.firstElementChild!.append(element);
	return element;
}

it('Table Effects: downloads on opening, and opens after a retry', async () => {
	const element = gallery('tableEffects', { element: table });
	expect(element.trigger.disabled).toBe(false);
	expect(download).not.toHaveBeenCalled();
	element.trigger.click();
	await answer('Effects', false);
	expect(element.open).toBe(false);
	download.mockRejectedValueOnce(new Error('offline'));
	element.trigger.click();
	await answer('Effects', true);
	await until(() => element.open);
	expect(element.popup.querySelectorAll('[data-gallery-item]').length).toBeGreaterThan(10);
	expect(element.popup.querySelector('[data-gallery-item="loading"]')).toBeNull();
	expect(download).toHaveBeenCalledTimes(3);
});

it.each([
	['tableDrawTable', 'Draw Table', 'draw'],
	['tableEraser', 'Eraser', 'erase'],
] as const)('%s: starts after a retry, and is let go when given up', async (id, title, tool) => {
	const tablePen = createTableBorderPen();
	const element = gallery(id, { element: table, tablePen });
	const root = document.querySelector('[data-pptx-editor-chrome]')!;
	tablePen.setTool(tool);
	expect(element.trigger.getAttribute('aria-pressed')).toBe('true');
	await answer(title, false);
	await vi.waitFor(() => expect(tablePen.tool()).toBeNull());
	expect(element.trigger.getAttribute('aria-pressed')).toBe('false');
	download.mockRejectedValueOnce(new Error('offline'));
	tablePen.setTool(tool);
	await answer(title, true);
	await until(() => root.getAttribute('data-pptx-table-tool') === tool);
	expect(tablePen.tool()).toBe(tool);
});

const homeState = (element: PptxElement | undefined) => ({
	controls: withHomeGalleries(
		paragraphHomeControls({ enabled: element !== undefined }),
		homeGalleryControls('paragraph', { element: element ?? null }, element !== undefined),
		element !== undefined,
	),
	translate,
});

function convertButton() {
	const element = {
		id: 't',
		type: 'text',
		x: 0,
		y: 0,
		width: 10,
		height: 10,
		textSegments: [{ text: 'One', style: {} }],
	} as PptxElement;
	const host = document.createElement('pptx-ui-ribbon-home-paragraph');
	host.state = homeState(element);
	document.body.append(host);
	const button = host.querySelector<HTMLButtonElement>(
		'button[data-ribbon-control="home.paragraph.convertToSmartArt"]',
	)!;
	return { host, button };
}

it('Convert to SmartArt: opens its picker after a retry', async () => {
	const { button } = convertButton();
	button.click();
	await answer('Convert to SmartArt', false);
	await vi.waitFor(() => expect(button.getAttribute('aria-expanded')).toBe('false'));
	expect(find('office-ui-smartart-picker')).toBeNull();
	download.mockRejectedValueOnce(new Error('offline'));
	button.click();
	await answer('Convert to SmartArt', true);
	await until(() => find('office-ui-smartart-picker'));
});

it.each([
	['the deck closes', (host: PptxUiRibbonHomeElement) => (host.state = homeState(undefined))],
	['the ribbon goes away', (host: PptxUiRibbonHomeElement) => host.remove()],
])('Convert to SmartArt: opens nothing when %s while it loads', async (_, leave) => {
	const { host, button } = convertButton();
	let arrive = () => {};
	download.mockReset();
	download.mockImplementation(async () => {
		await new Promise<void>((resolve) => (arrive = resolve));
		return load();
	});
	button.click();
	await vi.waitFor(() => expect(download).toHaveBeenCalledOnce());
	leave(host);
	arrive();
	await vi.waitFor(() => expect(button.getAttribute('aria-expanded')).toBe('false'));
	expect(find('office-ui-smartart-picker')).toBeNull();
	expect(find('office-ui-message-dialog')).toBeNull();
});

function notesPage() {
	const view = document.createElement('pptx-ui-notes-page');
	const closed = vi.fn();
	view.addEventListener('notes-page-close', closed);
	view.state = {
		slides: [{ id: '1', rId: '', slideNumber: 1, elements: [], notes: 'Kept notes' }],
		slideIndex: 0,
		canvasSize: { width: 960, height: 540 },
		canEdit: true,
		translate,
	};
	document.body.append(view);
	return { view, closed };
}

it('Notes Page: shows its page after a retry, and keeps keys to itself meanwhile', async () => {
	const { view, closed } = notesPage();
	const seen = vi.fn();
	document.addEventListener('keydown', seen);
	document.body.dispatchEvent(new KeyboardEvent('keydown', { key: 'Delete', bubbles: true }));
	view.commitNotes();
	document.removeEventListener('keydown', seen);
	expect(seen).not.toHaveBeenCalled();
	await answer('Notes Page', true);
	await until(() => find('.notes', view.shadowRoot!));
	expect(find('.notes', view.shadowRoot!)!.textContent).toBe('Kept notes');
	expect(closed).not.toHaveBeenCalled();
});

it('Notes Page: returns to Normal view when the load is given up', async () => {
	const { closed } = notesPage();
	await answer('Notes Page', false);
	await vi.waitFor(() => expect(closed).toHaveBeenCalledOnce());
});

it('Notes Page: asks nothing once it has been closed', async () => {
	const { view, closed } = notesPage();
	document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
	expect(closed).toHaveBeenCalledOnce();
	view.remove();
	await new Promise((resolve) => setTimeout(resolve, 20));
	expect(find('office-ui-message-dialog')).toBeNull();
});

it('PDF Options: an element made directly keeps what was set while its contents load', async () => {
	const host = document.createElement('pptx-ui-pdf-export-dialog') as PptxUiPdfExportDialogElement;
	const closed = vi.fn();
	host.addEventListener('dialog-close', closed);
	host.translateLabel = translate;
	document.body.append(host);
	expect(download).not.toHaveBeenCalled();
	host.open = true;
	host.slides = [{}, {}, {}];
	host.customShows = [{ id: 'c', name: 'Short show', slideIndexes: [1] }];
	host.sources = { selected: [2] };
	host.includeHiddenSlides = true;
	expect(host.childElementCount).toBe(0);
	await answer('PDF Options', true);
	await until(() => host.querySelector('office-ui-dialog[open]'));
	const byTestId = <T extends Element>(id: string) =>
		host.querySelector<T>(`[data-testid="${id}"]`)!;
	expect(byTestId<HTMLInputElement>('pptx-pdf-export-to').value).toBe('3');
	expect(byTestId('pptx-pdf-export-custom-show').textContent).toBe('Short show');
	const hidden = byTestId<HTMLInputElement>('pptx-pdf-export-include-hidden');
	expect(hidden.checked).toBe(true);
	expect(closed).not.toHaveBeenCalled();
});

it('PDF Options: giving up on the load closes it like Cancel', async () => {
	const host = document.createElement('pptx-ui-pdf-export-dialog') as PptxUiPdfExportDialogElement;
	const closed = vi.fn();
	host.addEventListener('dialog-close', closed);
	host.open = true;
	document.body.append(host);
	await answer('PDF Options', false);
	await vi.waitFor(() => expect(closed).toHaveBeenCalledOnce());
	expect(host.open).toBe(false);
});

it.each([
	[{ kind: 'zoom', value: 'slide' }, 'Zoom', 'Slide Zoom'],
	[{ kind: 'workflow', value: 'photoAlbum' }, 'Photo Album', 'Photo Album'],
	[{ kind: 'workflow', value: 'reuseSlides' }, 'Reuse Slides', 'Reuse Slides'],
	[{ kind: 'graphic', value: 'forms' }, 'Forms', 'Forms'],
] as const)('Insert %o: opens its dialog after a retry', async (intent, title, heading) => {
	const slides = ['1', '2'].map((id) => ({ id, rId: '', slideNumber: Number(id), elements: [] }));
	const state = {
		editable: true,
		translate,
		getGraphicTarget: () => ({
			slides,
			slideIndex: 0,
			canvasSize: { width: 960, height: 540 },
			insert: vi.fn(),
		}),
	} as unknown as RibbonInsertState;
	const host = document.body.appendChild(document.createElement('div'));
	const run = createGraphicInsert(host, () => state);
	const dialog = () => find<HTMLElement & { heading: string }>('office-ui-dialog[open]');
	run(intent);
	await answer(title, false);
	expect(dialog()).toBeNull();
	download.mockRejectedValueOnce(new Error('offline'));
	await vi.waitFor(() => {
		run(intent);
		expect(download).toHaveBeenCalledTimes(2);
	});
	await answer(title, true);
	await until(dialog);
	expect(dialog()!.heading).toBe(heading);
});
