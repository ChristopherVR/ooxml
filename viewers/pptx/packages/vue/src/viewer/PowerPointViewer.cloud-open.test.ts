import { flushPromises, mount } from '@vue/test-utils';
import type { VueWrapper } from '@vue/test-utils';
/**
 * File > Open > a cloud place, end to end through the real `PowerPointViewer.vue`: the opened file
 * loads like any open, File > Save goes to the file's own storage instead of the host's, and a file
 * the service leaves read-only stays read-only.
 */
import { BACKSTAGE_TEMPLATES, ribbonTabButtons } from 'ooxml-ui/pptx';
import type { CloudFileProvider, CloudOpenedFile, DocumentStorage } from 'ooxml-ui/pptx';
import { translationsEn } from 'ooxml-ui/pptx/i18n';
import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';

import PowerPointViewer from './PowerPointViewer.vue';
import type { PowerPointViewerExpose } from './types';

async function sampleDeck(slideCount: number): Promise<Uint8Array> {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: slideCount });
	// One element to try to change, move and delete.
	data.slides[0]!.elements = [
		{ id: 'title-0', type: 'text', text: 'Quarterly report', x: 67, y: 40, width: 400, height: 60 },
	];
	data.slides[0]!.isDirty = true;
	try {
		return await handler.save(data.slides);
	} finally {
		handler.dispose();
	}
}

const provider = {
	id: 'onedrive',
	label: 'OneDrive',
	account: () => null,
	signIn: vi.fn(),
	list: vi.fn(async () => ({ entries: [] })),
	open: vi.fn(),
} as unknown as CloudFileProvider;

let mounted: VueWrapper | undefined;
afterEach(() => {
	mounted?.unmount();
	mounted = undefined;
	localStorage.clear();
	vi.restoreAllMocks();
});

async function settle(done: () => boolean = () => false, attempts = 20): Promise<void> {
	for (let attempt = 0; attempt < attempts && !done(); attempt += 1) {
		await flushPromises();
		await new Promise((resolve) => {
			setTimeout(resolve, 20);
		});
	}
}

async function mountViewer(
	storage: DocumentStorage,
	onNewFile?: (templateId: string) => void,
): Promise<PowerPointViewerExpose> {
	const wrapper = mount(PowerPointViewer, {
		props: {
			content: await sampleDeck(2),
			canEdit: true,
			storage,
			...(onNewFile && { onNewFile }),
			fileName: 'Host.pptx',
			filePath: 'host/Host.pptx',
			fileProviders: [provider],
		},
		attachTo: document.body,
	});
	mounted = wrapper;
	const viewer = wrapper.vm as unknown as PowerPointViewerExpose;
	await settle(() => viewer.getSlideCount() > 0, 100);
	if (viewer.getSlideCount() === 0) {
		throw new Error('the viewer never finished loading its deck');
	}
	return viewer;
}

async function click(element: Element | null | undefined): Promise<void> {
	if (!element) {
		throw new Error('missing control');
	}
	(element as HTMLElement).click();
	await flushPromises();
}

/** File tab, New, the first template. */
async function newPresentation(): Promise<void> {
	const root = mounted!.element.parentElement ?? document.body;
	await click([...ribbonTabButtons(root)].find((tab) => tab.textContent?.trim() === 'File'));
	await click(
		[...document.querySelectorAll('button')].find((button) =>
			button.textContent?.includes(translationsEn[BACKSTAGE_TEMPLATES[0]!.nameKey]),
		),
	);
}

/** File tab, Open, the OneDrive place; then the place reports `file` as opened. */
async function openFromCloud(file: CloudOpenedFile): Promise<void> {
	const root = mounted!.element.parentElement ?? document.body;
	await click([...ribbonTabButtons(root)].find((tab) => tab.textContent?.trim() === 'File'));
	await click(
		[...document.querySelectorAll('[data-pptx-backstage-nav-item]')].find(
			(item) => item.textContent?.trim() === 'Open',
		),
	);
	document
		.querySelector('pptx-ui-open-places')!
		.dispatchEvent(
			new CustomEvent('office-cloud-file-open', { detail: { providerId: 'onedrive', file } }),
		);
	await settle();
}

/** The title bar's Save command (the quick-access toolbar lives in a shadow root), if rendered. */
function findSaveButton(): HTMLButtonElement | undefined {
	for (const host of document.querySelectorAll('*')) {
		const button = host.shadowRoot?.querySelector<HTMLButtonElement>('[data-command="save"]');
		if (button) {
			return button;
		}
	}
	return undefined;
}

function saveButton(): HTMLButtonElement {
	const button = findSaveButton();
	if (!button) {
		throw new Error('no Save command rendered');
	}
	return button;
}

async function cloudFile(
	storage: DocumentStorage,
	canEdit: boolean,
	slides: number,
): Promise<CloudOpenedFile> {
	return {
		entry: { id: 'drive!item', name: 'Cloud.pptx', type: 'file', kind: 'pptx' },
		kind: 'pptx',
		fileName: 'Cloud.pptx',
		bytes: await sampleDeck(slides),
		canEdit,
		storage,
	};
}

/** Answers the question about unsaved changes; without one this throws. */
function answer(button: 'cancel' | 'confirm'): void {
	const dialogs = document.querySelectorAll('office-ui-message-dialog');
	expect(dialogs).toHaveLength(1);
	dialogs[0]!.shadowRoot!.querySelector<HTMLButtonElement>(`button.${button}`)!.click();
}

describe('powerPointViewer opening from a cloud place', () => {
	it('loads the file and saves it to its own storage, not the host storage', async () => {
		const hostSave = vi.fn(async () => undefined);
		const cloudSave = vi.fn(async () => undefined);
		const viewer = await mountViewer({ save: hostSave });
		expect(viewer.getSlideCount()).toBe(2);
		await openFromCloud(await cloudFile({ save: cloudSave }, true, 4));
		await settle(() => viewer.getSlideCount() === 4, 100);
		expect(viewer.getSlideCount()).toBe(4);
		expect(document.querySelector('pptx-ui-open-places')).toBeNull();
		viewer.addSlide(0);
		await flushPromises();
		expect(viewer.isDirty()).toBe(true);
		saveButton().click();
		await settle(() => cloudSave.mock.calls.length > 0 && !viewer.isDirty());
		expect(cloudSave).toHaveBeenCalledOnce();
		expect(hostSave).not.toHaveBeenCalled();
		expect(viewer.isDirty()).toBe(false);
	});

	it('shows what was stored when others had edited the file too, saved, on the same slide', async () => {
		const combined = await cloudFile({ save: vi.fn() }, true, 6);
		const shown = vi.fn();
		const cloudSave = vi.fn(async () => ({
			fileName: 'Cloud.pptx',
			stored: { bytes: combined.bytes, fileName: 'Cloud.pptx', shown },
		}));
		const viewer = await mountViewer({ save: vi.fn(async () => undefined) });
		await openFromCloud(await cloudFile({ save: cloudSave }, true, 4));
		await settle(() => viewer.getSlideCount() === 4, 100);
		viewer.addSlide(0);
		viewer.setActiveSlideIndex(2);
		await flushPromises();
		saveButton().click();
		await settle(() => viewer.getSlideCount() === 6 && viewer.getActiveSlideIndex() === 2, 200);
		await settle(() => shown.mock.calls.length > 0, 100);
		expect(viewer.getSlideCount()).toBe(6);
		expect(viewer.getActiveSlideIndex()).toBe(2);
		expect(shown).toHaveBeenCalledOnce();
		expect(viewer.isDirty()).toBe(false);
		expect(viewer.canUndo()).toBe(false);
		// The notice loads on demand, so it can come just after the file.
		await vi.waitFor(() => expect(document.querySelector('[data-save-notice]')).not.toBeNull());
	});

	it('stays unsaved when the cloud save fails', async () => {
		vi.spyOn(console, 'error').mockImplementation(() => {});
		const cloudSave = vi.fn(() => Promise.reject(new Error('offline')));
		const viewer = await mountViewer({ save: vi.fn(async () => undefined) });
		await openFromCloud(await cloudFile({ save: cloudSave }, true, 3));
		await settle(() => viewer.getSlideCount() === 3, 100);
		viewer.addSlide(0);
		await flushPromises();
		saveButton().click();
		await settle(() => cloudSave.mock.calls.length > 0);
		await settle();
		expect(cloudSave).toHaveBeenCalledOnce();
		expect(viewer.isDirty()).toBe(true);
	});

	/** The Home tab's New Slide command (a button in the ribbon). */
	function newSlideButton(): HTMLButtonElement {
		const button = [...document.querySelectorAll<HTMLButtonElement>('button')].find(
			(candidate) => candidate.getAttribute('aria-label') === 'New Slide',
		);
		if (!button) {
			throw new Error('no New Slide command rendered');
		}
		return button;
	}

	/** Every edit the public handle offers, tried on the active slide. */
	async function tryHandleEdits(viewer: PowerPointViewerExpose): Promise<void> {
		viewer.addElement({ type: 'shape', id: 'probe', x: 0, y: 0, width: 50, height: 50 } as never);
		viewer.addSlide(0);
		viewer.updateElement('title-0', { x: 500 } as never);
		viewer.deleteElements(['title-0']);
		await settle();
	}

	it('opens a file the service leaves read-only: no edit through the handle or the ribbon', async () => {
		const viewer = await mountViewer({ save: vi.fn(async () => undefined) });
		await openFromCloud(await cloudFile({ save: vi.fn() }, false, 3));
		await settle(() => viewer.getSlideCount() === 3, 100);
		expect(viewer.getSlideCount()).toBe(3);
		expect(viewer.getMode()).toBe('preview');
		const before = viewer.getElements(0);
		expect(before).toHaveLength(1);
		expect(
			viewer.addElement({ type: 'shape', id: 'p', x: 0, y: 0, width: 5, height: 5 } as never),
		).toBeUndefined();
		await tryHandleEdits(viewer);
		expect(viewer.getSlideCount()).toBe(3);
		expect(viewer.getElements(0)).toStrictEqual(before);
		expect(viewer.isDirty()).toBe(false);
		// The ribbon: New Slide is disabled, and clicking it changes nothing.
		expect(newSlideButton().disabled).toBe(true);
		await click(newSlideButton());
		await settle();
		expect(viewer.getSlideCount()).toBe(3);
		expect(viewer.isDirty()).toBe(false);
	});

	it('edits again when a later cloud file is editable', async () => {
		const viewer = await mountViewer({ save: vi.fn(async () => undefined) });
		await openFromCloud(await cloudFile({ save: vi.fn() }, false, 3));
		await settle(() => viewer.getSlideCount() === 3, 100);
		await tryHandleEdits(viewer);
		expect(viewer.getSlideCount()).toBe(3);

		await openFromCloud(await cloudFile({ save: vi.fn() }, true, 4));
		await settle(() => viewer.getSlideCount() === 4, 100);
		expect(viewer.getSlideCount()).toBe(4);
		expect(viewer.getMode()).toBe('edit');
		expect(newSlideButton().disabled).toBe(false);
		await click(newSlideButton());
		await settle();
		expect(viewer.getSlideCount()).toBe(5);
		await tryHandleEdits(viewer);
		expect(viewer.getSlideCount()).toBe(6);
		expect(viewer.isDirty()).toBe(true);
	});

	it('asks before a cloud file replaces unsaved changes, and never for new content', async () => {
		const viewer = await mountViewer({ save: vi.fn(async () => undefined) });
		viewer.addSlide(0);
		await flushPromises();
		const file = await cloudFile({ save: vi.fn() }, true, 5);
		await openFromCloud(file);
		answer('cancel');
		await settle();
		expect(viewer.getSlideCount()).toBe(3);
		await openFromCloud(file);
		answer('confirm');
		await settle(() => viewer.getSlideCount() === 5, 100);
		expect(viewer.getSlideCount()).toBe(5);
		viewer.addSlide(0);
		await flushPromises();
		await mounted!.setProps({ content: await sampleDeck(4) });
		await settle(() => viewer.getSlideCount() === 4, 100);
		expect(document.querySelector('office-ui-message-dialog')).toBeNull();
		expect(viewer.getSlideCount()).toBe(4);
	});

	it('makes a new presentation editable when Protected View locks the open one', async () => {
		localStorage.setItem(
			'pptx-viewer-prefs',
			JSON.stringify({ options: { trust: { openInProtectedView: true } } }),
		);
		try {
			const viewer = await mountViewer({ save: vi.fn(async () => undefined) });
			viewer.addSlide(0);
			await flushPromises();
			expect(viewer.getSlideCount()).toBe(2);
			await newPresentation();
			await settle(() => viewer.getSlideCount() === 1, 100);
			viewer.addSlide(0);
			await flushPromises();
			expect(viewer.getSlideCount()).toBe(2);
		} finally {
			localStorage.removeItem('pptx-viewer-prefs');
		}
	});

	it.each(['host', 'cloud'])('never saves a new presentation over the %s file', async (from) => {
		const hostSave = vi.fn(async (_bytes: Uint8Array, _meta: unknown) => undefined);
		const cloudSave = vi.fn(async () => undefined);
		const viewer = await mountViewer({ save: hostSave });
		if (from === 'cloud') {
			await openFromCloud(await cloudFile({ save: cloudSave }, true, 4));
			await settle(() => viewer.getSlideCount() === 4, 100);
		}
		await newPresentation();
		await settle(() => viewer.getSlideCount() === 1);
		expect(viewer.getSlideCount()).toBe(1);
		saveButton().click();
		await settle(() => hostSave.mock.calls.length + cloudSave.mock.calls.length > 0, 100);
		expect(cloudSave).not.toHaveBeenCalled();
		expect(hostSave).toHaveBeenCalledWith(
			expect.any(Uint8Array),
			expect.objectContaining({ reason: 'saveAs', fileName: 'presentation.pptx' }),
		);
		// The host did not call that a copy, so it is the file of the presentation now.
		await flushPromises();
		saveButton().click();
		await settle(() => hostSave.mock.calls.length === 2, 100);
		expect(hostSave).toHaveBeenLastCalledWith(
			expect.any(Uint8Array),
			expect.objectContaining({ reason: 'save', fileName: 'presentation.pptx' }),
		);
	});

	it('takes an acknowledged save of a new presentation as its file', async () => {
		const viewer = await mountViewer({ save: vi.fn(async () => undefined) });
		const root = mounted!.element.parentElement ?? document.body;
		await click([...ribbonTabButtons(root)].find((tab) => tab.textContent?.trim() === 'File'));
		await click(
			[...document.querySelectorAll('button')].find((button) =>
				button.textContent?.includes(translationsEn[BACKSTAGE_TEMPLATES[0]!.nameKey]),
			),
		);
		await settle(() => viewer.getSlideCount() === 1);
		const { revision, keepOriginal } = await viewer.getSaveSnapshot();
		expect(keepOriginal).toBe(true);
		viewer.acknowledgeSave(revision);
		expect((await viewer.getSaveSnapshot()).keepOriginal).toBeUndefined();
	});

	it('leaves New to a host that opens it itself', async () => {
		const onNewFile = vi.fn();
		const viewer = await mountViewer({ save: vi.fn(async () => undefined) }, onNewFile);
		const root = mounted!.element.parentElement ?? document.body;
		await click([...ribbonTabButtons(root)].find((tab) => tab.textContent?.trim() === 'File'));
		await click(
			[...document.querySelectorAll('button')].find((button) =>
				button.textContent?.includes(translationsEn[BACKSTAGE_TEMPLATES[0]!.nameKey]),
			),
		);
		expect(onNewFile).toHaveBeenCalledExactlyOnceWith('blank');
		expect(viewer.getSlideCount()).toBe(2);
	});

	it('keeps a new presentation apart when the host echoes its content, until it is saved', async () => {
		const save = vi.fn(async (_bytes: Uint8Array, _meta: unknown) => ({ fileName: 'Mine.pptx' }));
		const viewer = await mountViewer({ save });
		const root = mounted!.element.parentElement ?? document.body;
		await click([...ribbonTabButtons(root)].find((tab) => tab.textContent?.trim() === 'File'));
		await click(
			[...document.querySelectorAll('button')].find((button) =>
				button.textContent?.includes(translationsEn[BACKSTAGE_TEMPLATES[0]!.nameKey]),
			),
		);
		await settle(() => viewer.getSlideCount() === 1);
		await mounted!.setProps({ content: await viewer.getContent() });
		await flushPromises();
		// The slide count is that of before until the content is loaded; Save is away meanwhile.
		await settle(() => viewer.getSlideCount() === 1 && findSaveButton() !== undefined, 100);
		saveButton().click();
		await settle(() => save.mock.calls.length === 1, 100);
		expect(save.mock.calls[0]?.[1]).toMatchObject({
			reason: 'saveAs',
			fileName: 'presentation.pptx',
		});
		await flushPromises();
		saveButton().click();
		await settle(() => save.mock.calls.length === 2, 100);
		expect(save.mock.calls[1]?.[1]).toMatchObject({ reason: 'save', fileName: 'Mine.pptx' });
	});
});
