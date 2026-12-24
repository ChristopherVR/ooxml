import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

/**
 * File > Open > a cloud place, end to end through the real `PowerPointViewer`: the opened file
 * loads like any open, File > Save goes to the file's own storage instead of the host's, and a file
 * the service leaves read-only stays read-only.
 */
import { ribbonTabButtons } from 'ooxml-ui/pptx';
import type {
	CloudFileProvider,
	CloudOpenedFile,
	DocumentStorage,
	PowerPointViewerAPI,
} from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';

import PowerPointViewer from './PowerPointViewer.svelte';

const FIXTURE = resolve(process.cwd(), '../../../../e2e/pptx/fixtures/sample-deck.pptx');

type ViewerInstance = Pick<
	PowerPointViewerAPI,
	| 'acknowledgeSave'
	| 'getSaveSnapshot'
	| 'getSlideCount'
	| 'addSlide'
	| 'isDirty'
	| 'canUndo'
	| 'setActiveSlideIndex'
	| 'getActiveSlideIndex'
	| 'addElement'
	| 'updateElement'
	| 'deleteElements'
	| 'getElements'
	| 'getMode'
>;

let cleanup: (() => void) | undefined;

afterEach(() => {
	cleanup?.();
	cleanup = undefined;
	vi.restoreAllMocks();
});

const provider = {
	id: 'onedrive',
	label: 'OneDrive',
	account: () => null,
	signIn: vi.fn(),
	list: vi.fn(async () => ({ entries: [] })),
	open: vi.fn(),
} as unknown as CloudFileProvider;

async function mountViewer(
	storage: DocumentStorage,
): Promise<{ target: HTMLElement; instance: ViewerInstance; props: { source: Uint8Array } }> {
	const target = document.createElement('div');
	document.body.appendChild(target);
	const onload = vi.fn();
	let source = $state.raw(new Uint8Array(readFileSync(FIXTURE)));
	const props = {
		get source() {
			return source;
		},
		set source(next) {
			source = next;
		},
		editable: true,
		storage,
		fileName: 'Host.pptx',
		filePath: 'host/Host.pptx',
		fileProviders: [provider],
		onload,
	};
	const instance = mount(PowerPointViewer, { target, props }) as unknown as ViewerInstance;
	flushSync();
	cleanup = () => {
		unmount(instance as unknown as Record<string, unknown>);
		target.remove();
	};
	await vi.waitFor(() => expect(onload).toHaveBeenCalledOnce(), { timeout: 15000 });
	flushSync();
	return { target, instance, props };
}

async function cloudFile(
	storage: DocumentStorage,
	canEdit: boolean,
	slides: number,
): Promise<CloudOpenedFile> {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: slides });
	// One element to try to change, move and delete.
	data.slides[0]!.elements = [
		{ id: 'title-0', type: 'text', text: 'Quarterly report', x: 67, y: 40, width: 400, height: 60 },
	];
	data.slides[0]!.isDirty = true;
	const bytes = await handler.save(data.slides);
	handler.dispose();
	return {
		entry: { id: 'drive!item', name: 'Cloud.pptx', type: 'file', kind: 'pptx' },
		kind: 'pptx',
		fileName: 'Cloud.pptx',
		bytes,
		canEdit,
		storage,
	};
}

function click(element: Element | null | undefined): void {
	if (!element) {
		throw new Error('missing control');
	}
	(element as HTMLElement).click();
	flushSync();
}

/** File tab, Open, the OneDrive place; then the place reports `file` as opened. */
async function openFromCloud(
	target: HTMLElement,
	instance: ViewerInstance,
	file: CloudOpenedFile,
	slides: number,
): Promise<void> {
	click([...ribbonTabButtons(target)].find((tab) => tab.textContent?.trim() === 'File'));
	click(
		[...target.querySelectorAll('[data-pptx-backstage-nav-item]')].find(
			(item) => item.textContent?.trim() === 'Open',
		),
	);
	target
		.querySelector('pptx-ui-open-places')!
		.dispatchEvent(
			new CustomEvent('office-cloud-file-open', { detail: { providerId: 'onedrive', file } }),
		);
	flushSync();
	// The backstage closed and the cloud deck replaced the host's.
	expect(target.querySelector('pptx-ui-open-places')).toBeNull();
	await vi.waitFor(() => expect(instance.getSlideCount()).toBe(slides), { timeout: 15000 });
	flushSync();
}

/** The title bar's Save command (the shared title bar renders into a shadow root). */
function saveButton(target: HTMLElement): HTMLButtonElement {
	for (const host of target.querySelectorAll('*')) {
		const button = host.shadowRoot?.querySelector<HTMLButtonElement>('[data-command="save"]');
		if (button) {
			return button;
		}
	}
	throw new Error('no Save command rendered');
}

/** Answers the question about unsaved changes; without one this throws. */
function answer(button: 'cancel' | 'confirm'): void {
	const dialogs = document.querySelectorAll('office-ui-message-dialog');
	expect(dialogs).toHaveLength(1);
	dialogs[0]!.shadowRoot!.querySelector<HTMLButtonElement>(`button.${button}`)!.click();
}

describe('PowerPointViewer opening from a cloud place', () => {
	it('loads the file and saves it to its own storage, not the host storage', async () => {
		const hostSave = vi.fn(async () => undefined);
		const cloudSave = vi.fn(async () => undefined);
		const { target, instance } = await mountViewer({ save: hostSave });
		expect(instance.getSlideCount()).not.toBe(4);
		await openFromCloud(target, instance, await cloudFile({ save: cloudSave }, true, 4), 4);
		instance.addSlide(0);
		flushSync();
		expect(instance.isDirty()).toBe(true);
		saveButton(target).click();
		await vi.waitFor(() => expect(cloudSave).toHaveBeenCalledOnce(), { timeout: 15000 });
		expect(hostSave).not.toHaveBeenCalled();
		await vi.waitFor(() => expect(instance.isDirty()).toBe(false));
	});

	it('shows what was stored when others had edited the file too, saved, on the same slide', async () => {
		const combined = await cloudFile({ save: vi.fn() }, true, 6);
		const shown = vi.fn();
		const cloudSave = vi.fn(async () => ({
			fileName: 'Cloud.pptx',
			stored: { bytes: combined.bytes, fileName: 'Cloud.pptx', shown },
		}));
		const { target, instance } = await mountViewer({ save: vi.fn(async () => undefined) });
		await openFromCloud(target, instance, await cloudFile({ save: cloudSave }, true, 4), 4);
		instance.addSlide(0);
		instance.setActiveSlideIndex(2);
		flushSync();
		saveButton(target).click();
		await vi.waitFor(() => expect(instance.getSlideCount()).toBe(6), { timeout: 15000 });
		await vi.waitFor(() => expect(instance.getActiveSlideIndex()).toBe(2));
		await vi.waitFor(() => expect(shown).toHaveBeenCalledOnce());
		expect(instance.isDirty()).toBe(false);
		expect(instance.canUndo()).toBe(false);
		// The notice loads on demand, so it can come just after the file.
		await vi.waitFor(() => expect(target.querySelector('[data-save-notice]')).not.toBeNull());
	});

	it('stays unsaved when the cloud save fails', async () => {
		vi.spyOn(console, 'error').mockImplementation(() => {});
		const cloudSave = vi.fn(() => Promise.reject(new Error('offline')));
		const { target, instance } = await mountViewer({ save: vi.fn(async () => undefined) });
		await openFromCloud(target, instance, await cloudFile({ save: cloudSave }, true, 3), 3);
		instance.addSlide(0);
		flushSync();
		saveButton(target).click();
		await vi.waitFor(() => expect(cloudSave).toHaveBeenCalledOnce(), { timeout: 15000 });
		await Promise.resolve();
		flushSync();
		expect(instance.isDirty()).toBe(true);
	});

	/** The Home tab's New Slide command (a button in the ribbon). */
	function newSlideButton(target: HTMLElement): HTMLButtonElement {
		const button = [...target.querySelectorAll<HTMLButtonElement>('button')].find(
			(candidate) => candidate.getAttribute('aria-label') === 'New Slide',
		);
		if (!button) {
			throw new Error('no New Slide command rendered');
		}
		return button;
	}

	/** Every edit the public handle offers, tried on the active slide. */
	async function tryHandleEdits(instance: ViewerInstance): Promise<void> {
		instance.addElement({ type: 'shape', id: 'probe', x: 0, y: 0, width: 50, height: 50 } as never);
		instance.addSlide(0);
		instance.updateElement('title-0', { x: 500 } as never);
		instance.deleteElements(['title-0']);
		flushSync();
		await new Promise((resolve) => {
			setTimeout(resolve, 50);
		});
		flushSync();
	}

	it('opens a file the service leaves read-only: no edit through the handle or the ribbon', async () => {
		const { target, instance } = await mountViewer({ save: vi.fn(async () => undefined) });
		await openFromCloud(target, instance, await cloudFile({ save: vi.fn() }, false, 3), 3);
		expect(instance.getMode()).toBe('preview');
		const before = instance.getElements(0);
		expect(before).toHaveLength(1);
		expect(
			instance.addElement({ type: 'shape', id: 'p', x: 0, y: 0, width: 5, height: 5 } as never),
		).toBeUndefined();
		await tryHandleEdits(instance);
		expect(instance.getSlideCount()).toBe(3);
		expect(instance.getElements(0)).toStrictEqual(before);
		expect(instance.isDirty()).toBe(false);
		// The ribbon: New Slide is disabled, and clicking it changes nothing.
		expect(newSlideButton(target).disabled).toBe(true);
		click(newSlideButton(target));
		expect(instance.getSlideCount()).toBe(3);
		expect(instance.isDirty()).toBe(false);
	});

	it('edits again when a later cloud file is editable', async () => {
		const { target, instance } = await mountViewer({ save: vi.fn(async () => undefined) });
		await openFromCloud(target, instance, await cloudFile({ save: vi.fn() }, false, 3), 3);
		await tryHandleEdits(instance);
		expect(instance.getSlideCount()).toBe(3);

		await openFromCloud(target, instance, await cloudFile({ save: vi.fn() }, true, 4), 4);
		expect(instance.getMode()).toBe('edit');
		expect(newSlideButton(target).disabled).toBe(false);
		click(newSlideButton(target));
		await vi.waitFor(() => expect(instance.getSlideCount()).toBe(5));
		await tryHandleEdits(instance);
		expect(instance.getSlideCount()).toBe(6);
		expect(instance.isDirty()).toBe(true);
	});

	it('asks before a cloud file replaces unsaved changes', async () => {
		const { target, instance } = await mountViewer({ save: vi.fn(async () => undefined) });
		const before = instance.getSlideCount();
		instance.addSlide(0);
		flushSync();
		const file = await cloudFile({ save: vi.fn() }, true, 4);
		// The slides on screen stay until the question is answered.
		await openFromCloud(target, instance, file, before + 1);
		answer('cancel');
		await new Promise((resolve) => setTimeout(resolve, 20));
		expect(instance.getSlideCount()).toBe(before + 1);
		await openFromCloud(target, instance, file, before + 1);
		answer('confirm');
		await vi.waitFor(() => expect(instance.getSlideCount()).toBe(4), { timeout: 15000 });
		flushSync();
		expect(instance.isDirty()).toBe(false);
	});

	it('never asks a host that hands over other content', async () => {
		const { instance, props } = await mountViewer({ save: vi.fn(async () => undefined) });
		instance.addSlide(0);
		flushSync();
		expect(instance.isDirty()).toBe(true);
		props.source = (await cloudFile({ save: vi.fn() }, true, 4)).bytes;
		flushSync();
		await vi.waitFor(() => expect(instance.getSlideCount()).toBe(4), { timeout: 15000 });
		expect(document.querySelector('office-ui-message-dialog')).toBeNull();
	});

	it('makes a new presentation editable when Protected View locks the open one', async () => {
		localStorage.setItem(
			'pptx-viewer-prefs',
			JSON.stringify({ options: { trust: { openInProtectedView: true } } }),
		);
		try {
			const { target, instance } = await mountViewer({ save: vi.fn(async () => undefined) });
			const slides = instance.getSlideCount();
			instance.addSlide(0);
			flushSync();
			expect(instance.getSlideCount()).toBe(slides);
			click([...ribbonTabButtons(target)].find((tab) => tab.textContent?.trim() === 'File'));
			click(target.querySelector('.templates button'));
			await vi.waitFor(() => expect(instance.getSlideCount()).toBe(1), { timeout: 15000 });
			flushSync();
			instance.addSlide(0);
			flushSync();
			expect(instance.getSlideCount()).toBe(2);
		} finally {
			localStorage.removeItem('pptx-viewer-prefs');
		}
	});

	it('takes the name a new presentation was saved under', async () => {
		const save = vi.fn(async (_bytes: Uint8Array, _meta: unknown) => ({ fileName: 'Mine.pptx' }));
		const { target, instance } = await mountViewer({ save });
		click([...ribbonTabButtons(target)].find((tab) => tab.textContent?.trim() === 'File'));
		click(target.querySelector('.templates button'));
		await vi.waitFor(() => expect(instance.getSlideCount()).toBe(1), { timeout: 15000 });
		flushSync();
		saveButton(target).click();
		await vi.waitFor(() => expect(save).toHaveBeenCalledOnce(), { timeout: 15000 });
		await new Promise((resolve) => {
			setTimeout(resolve, 0);
		});
		flushSync();
		saveButton(target).click();
		await vi.waitFor(() => expect(save).toHaveBeenCalledTimes(2), { timeout: 15000 });
		expect(save.mock.calls[1]?.[1]).toMatchObject({ reason: 'save', fileName: 'Mine.pptx' });
	});

	it.each(['host', 'cloud'])('never saves a new presentation over the %s file', async (from) => {
		const hostSave = vi.fn(async (_bytes: Uint8Array, _meta: unknown) => undefined);
		const cloudSave = vi.fn(async () => undefined);
		const { target, instance } = await mountViewer({ save: hostSave });
		if (from === 'cloud') {
			await openFromCloud(target, instance, await cloudFile({ save: cloudSave }, true, 4), 4);
		}
		click([...ribbonTabButtons(target)].find((tab) => tab.textContent?.trim() === 'File'));
		click(target.querySelector('.templates button'));
		await vi.waitFor(() => expect(instance.getSlideCount()).toBe(1), { timeout: 15000 });
		flushSync();
		saveButton(target).click();
		await vi.waitFor(() => expect(hostSave).toHaveBeenCalledOnce(), { timeout: 15000 });
		expect(cloudSave).not.toHaveBeenCalled();
		expect(hostSave).toHaveBeenCalledWith(
			expect.any(Uint8Array),
			expect.objectContaining({ reason: 'saveAs', fileName: 'presentation.pptx' }),
		);
		// The host did not call that a copy, so it is the file of the presentation now.
		await new Promise((resolve) => {
			setTimeout(resolve, 0);
		});
		flushSync();
		saveButton(target).click();
		await vi.waitFor(() => expect(hostSave).toHaveBeenCalledTimes(2), { timeout: 15000 });
		expect(hostSave).toHaveBeenLastCalledWith(
			expect.any(Uint8Array),
			expect.objectContaining({ reason: 'save', fileName: 'presentation.pptx' }),
		);
	});

	it('takes an acknowledged save of a new presentation as its file', async () => {
		const { target, instance } = await mountViewer({ save: vi.fn(async () => undefined) });
		click([...ribbonTabButtons(target)].find((tab) => tab.textContent?.trim() === 'File'));
		click(target.querySelector('.templates button'));
		await vi.waitFor(() => expect(instance.getSlideCount()).toBe(1), { timeout: 15000 });
		flushSync();
		const { revision, keepOriginal } = await instance.getSaveSnapshot();
		expect(keepOriginal).toBe(true);
		instance.acknowledgeSave(revision);
		expect((await instance.getSaveSnapshot()).keepOriginal).toBeUndefined();
	});
});
