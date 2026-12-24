// @vitest-environment happy-dom
/**
 * File > Open > a cloud place, end to end through the real `PowerPointViewer`: the opened file
 * loads like any open, File > Save goes to the file's own storage instead of the host's, and a file
 * the service leaves read-only stays read-only.
 */
import { BACKSTAGE_TEMPLATES, ribbonTabButtons } from 'ooxml-ui/pptx';
import type { CloudFileProvider, CloudOpenedFile, DocumentStorage } from 'ooxml-ui/pptx';
import { translationsEn } from 'ooxml-ui/pptx/i18n';
import React, { act, createRef, useState } from 'react';
import type { RefObject } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

// oxlint-disable-next-line prefer-ending-with-an-expect
vi.mock<typeof import('react-i18next')>(import('react-i18next'), () => ({
	useTranslation: () => ({
		t: (key: string) => translationsEn[key] ?? key,
		i18n: {
			language: 'en',
			languages: ['en'],
			options: { resources: { en: {} } },
			changeLanguage: () => Promise.resolve(),
		},
	}),
}));

const { PptxHandler } = await import('pptx-viewer-core');
const { PowerPointViewer } = await import('../index');
type ViewerHandle = import('../index').PowerPointViewerHandle;

async function sampleDeck(): Promise<Uint8Array> {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 2 });
	try {
		return await handler.save(data.slides);
	} finally {
		handler.dispose();
	}
}

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	window.happyDOM?.setViewport({ width: 1600, height: 950 });
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
});

afterEach(() => {
	act(() => {
		root.unmount();
	});
	container.remove();
	vi.restoreAllMocks();
	globalThis.IS_REACT_ACT_ENVIRONMENT = false;
});

async function settle(): Promise<void> {
	await act(async () => {
		await new Promise((resolve) => {
			setTimeout(resolve, 20);
		});
	});
}

/**
 * Settle until `condition` holds. A deck load imports its readers and renderers on first use, which
 * takes as long as the machine is busy, so each round first waits for the imports in flight: the
 * rounds left are the load's own event-loop turns, whose number does not depend on the load of the
 * machine. A fixed number of 20 ms rounds failed whenever the full suite ran beside other work.
 */
async function until(what: string, condition: () => boolean): Promise<void> {
	for (let round = 0; round < 200; round += 1) {
		if (condition()) {
			return;
		}
		await act(async () => {
			await vi.dynamicImportSettled();
		});
		await settle();
	}
	throw new Error(`gave up waiting for ${what}`);
}

/**
 * The live handle: `useImperativeHandle` publishes a new handle per render, so it is re-read on
 * every call instead of kept.
 */
type LiveHandle = () => ViewerHandle;

const provider = {
	id: 'onedrive',
	label: 'OneDrive',
	account: () => null,
	signIn: vi.fn(),
	list: vi.fn(async () => ({ entries: [] })),
	open: vi.fn(),
} as unknown as CloudFileProvider;

async function mount(
	storage: DocumentStorage,
	onNewFile?: (templateId: string) => void,
): Promise<LiveHandle & { ref: RefObject<ViewerHandle | null> }> {
	const ref = createRef<ViewerHandle>();
	await render(ref, await sampleDeck(), storage, onNewFile);
	await until('the viewer to load its deck', () => (ref.current?.getSlideCount() ?? 0) > 0);
	return Object.assign(() => ref.current!, { ref });
}

async function render(
	ref: RefObject<ViewerHandle | null>,
	content: Uint8Array,
	storage: DocumentStorage,
	onNewFile?: (templateId: string) => void,
): Promise<void> {
	await act(async () => {
		root.render(
			<PowerPointViewer
				ref={ref}
				content={content}
				canEdit
				onNewFile={onNewFile}
				storage={storage}
				fileName='Host.pptx'
				filePath='host/Host.pptx'
				fileProviders={[provider]}
			/>,
		);
	});
}

/** The title bar's Save command (the quick-access toolbar lives in a shadow root), if rendered. */
function findSaveButton(): HTMLButtonElement | undefined {
	for (const host of container.querySelectorAll('*')) {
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

function click(element: Element | null | undefined): void {
	if (!element) {
		throw new Error('missing control');
	}
	act(() => (element as HTMLElement).click());
}

/** File tab, New, the first template. */
function newPresentation(): void {
	click([...ribbonTabButtons(container)].find((tab) => tab.textContent === 'File'));
	click(
		[...container.querySelectorAll('button')].find((button) =>
			button.textContent?.includes(translationsEn[BACKSTAGE_TEMPLATES[0]!.nameKey]),
		),
	);
}

/** File tab, Open; then the place reports `file` as opened, and its slides load. */
async function openFromCloud(viewer: LiveHandle, file: TestCloudFile): Promise<void> {
	const slides = file.slides;
	click([...ribbonTabButtons(container)].find((tab) => tab.textContent === 'File'));
	click(
		[...container.querySelectorAll('[data-pptx-backstage-nav-item]')].find(
			(item) => item.textContent === translationsEn['pptx.backstage.nav.open'],
		),
	);
	await act(async () => {
		container
			.querySelector('pptx-ui-open-places')!
			.dispatchEvent(
				new CustomEvent('office-cloud-file-open', { detail: { providerId: 'onedrive', file } }),
			);
	});
	await until(`the cloud file's ${slides} slides`, () => viewer().getSlideCount() === slides);
	// Effects that follow the load (the file's read-only mode) flush with the next round.
	await settle();
}

/** A cloud file, with the slide count the viewer shows once it has loaded. */
type TestCloudFile = CloudOpenedFile & { slides: number };

async function cloudFile(
	storage: DocumentStorage,
	canEdit: boolean,
	slides: number,
): Promise<TestCloudFile> {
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
		slides,
	};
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
		const viewer = await mount({ save: hostSave });
		expect(viewer().getSlideCount()).toBe(2);
		await openFromCloud(viewer, await cloudFile({ save: cloudSave }, true, 4));
		expect(viewer().getSlideCount()).toBe(4);
		await act(async () => {
			viewer().addSlide(0);
			await Promise.resolve();
		});
		expect(viewer().isDirty()).toBe(true);
		await act(async () => {
			saveButton().click();
		});
		await until('the save to finish', () => cloudSave.mock.calls.length > 0 && !viewer().isDirty());
		expect(cloudSave).toHaveBeenCalledOnce();
		expect(hostSave).not.toHaveBeenCalled();
		expect(viewer().isDirty()).toBe(false);
	});

	it('shows what was stored when others had edited the file too, saved, on the same slide', async () => {
		const combined = await cloudFile({ save: vi.fn() }, true, 6);
		const shown = vi.fn();
		const cloudSave = vi.fn(async () => ({
			fileName: 'Cloud.pptx',
			stored: { bytes: combined.bytes, fileName: 'Cloud.pptx', shown },
		}));
		const viewer = await mount({ save: vi.fn(async () => undefined) });
		await openFromCloud(viewer, await cloudFile({ save: cloudSave }, true, 4));
		await act(async () => viewer().addSlide(0));
		await act(async () => viewer().setActiveSlideIndex(2));
		await act(async () => saveButton().click());
		await until('the stored version', () => viewer().getSlideCount() === 6);
		await until('the slide', () => viewer().getActiveSlideIndex() === 2);
		await until('the save to end', () => shown.mock.calls.length > 0);
		expect(viewer().isDirty()).toBe(false);
		expect(viewer().canUndo()).toBe(false);
		// The notice loads on demand, so it can come just after the file.
		await vi.waitFor(() => expect(container.querySelector('[data-save-notice]')).not.toBeNull());
	});

	it('stays unsaved when the cloud save fails', async () => {
		vi.spyOn(console, 'error').mockImplementation(() => {});
		const cloudSave = vi.fn(() => Promise.reject(new Error('offline')));
		const viewer = await mount({ save: vi.fn(async () => undefined) });
		await openFromCloud(viewer, await cloudFile({ save: cloudSave }, true, 3));
		await act(async () => {
			viewer().addSlide(0);
			await Promise.resolve();
		});
		await act(async () => {
			saveButton().click();
		});
		await until('the save to be attempted', () => cloudSave.mock.calls.length > 0);
		// Let the rejection reach the viewer before checking it left the deck unsaved.
		await settle();
		await settle();
		expect(cloudSave).toHaveBeenCalledOnce();
		expect(viewer().isDirty()).toBe(true);
	});

	/** The Home tab's New Slide command (a button in the ribbon). */
	function newSlideButton(): HTMLButtonElement {
		const button = [...container.querySelectorAll<HTMLButtonElement>('button')].find(
			(candidate) => candidate.getAttribute('aria-label') === 'New Slide',
		);
		if (!button) {
			throw new Error('no New Slide command rendered');
		}
		return button;
	}

	/** Every edit the public handle offers, tried on the active slide. */
	async function tryHandleEdits(viewer: LiveHandle): Promise<void> {
		const shape = { type: 'shape', id: 'probe', x: 0, y: 0, width: 50, height: 50 } as never;
		await act(async () => {
			viewer().addElement(shape);
			viewer().addSlide(0);
			viewer().updateElement('title-0', { x: 500 } as never);
			viewer().deleteElements(['title-0']);
			await Promise.resolve();
		});
		await settle();
	}

	it('opens a file the service leaves read-only: no edit through the handle or the ribbon', async () => {
		const viewer = await mount({ save: vi.fn(async () => undefined) });
		await openFromCloud(viewer, await cloudFile({ save: vi.fn() }, false, 3));
		expect(viewer().getSlideCount()).toBe(3);
		expect(viewer().getMode()).toBe('preview');
		const before = viewer().getElements(0);
		expect(before).toHaveLength(1);
		await act(async () => {
			expect(viewer().addElement({ type: 'shape', id: 'p', x: 0, y: 0 } as never)).toBeUndefined();
		});
		await tryHandleEdits(viewer);
		expect(viewer().getSlideCount()).toBe(3);
		expect(viewer().getElements(0)).toStrictEqual(before);
		expect(viewer().isDirty()).toBe(false);
		// The ribbon: New Slide is disabled, and clicking it changes nothing.
		expect(newSlideButton().disabled).toBe(true);
		click(newSlideButton());
		await settle();
		expect(viewer().getSlideCount()).toBe(3);
		expect(viewer().isDirty()).toBe(false);
	});

	it('edits again when a later cloud file is editable, and when the device deck is opened', async () => {
		const viewer = await mount({ save: vi.fn(async () => undefined) });
		await openFromCloud(viewer, await cloudFile({ save: vi.fn() }, false, 3));
		await tryHandleEdits(viewer);
		expect(viewer().getSlideCount()).toBe(3);

		await openFromCloud(viewer, await cloudFile({ save: vi.fn() }, true, 4));
		expect(viewer().getSlideCount()).toBe(4);
		expect(newSlideButton().disabled).toBe(false);
		click(newSlideButton());
		await settle();
		expect(viewer().getSlideCount()).toBe(5);
		await tryHandleEdits(viewer);
		expect(viewer().getSlideCount()).toBe(6);
		expect(viewer().getMode()).toBe('edit');
		expect(viewer().isDirty()).toBe(true);
	});

	it('asks before a cloud file replaces unsaved changes', async () => {
		const viewer = await mount({ save: vi.fn(async () => undefined) });
		await act(async () => {
			viewer().addSlide(0);
			await Promise.resolve();
		});
		const file = await cloudFile({ save: vi.fn() }, true, 5);
		// The three slides on screen stay until the question is answered.
		await openFromCloud(viewer, { ...file, slides: 3 });
		await act(async () => answer('cancel'));
		await settle();
		expect(viewer().getSlideCount()).toBe(3);
		await openFromCloud(viewer, { ...file, slides: 3 });
		await act(async () => answer('confirm'));
		await until('the cloud file', () => viewer().getSlideCount() === 5);
		await settle();
		expect(viewer().isDirty()).toBe(false);
	});

	it('never asks a host that hands over other content', async () => {
		const storage = { save: vi.fn(async () => undefined) };
		const viewer = await mount(storage);
		await act(async () => {
			viewer().addSlide(0);
			await Promise.resolve();
		});
		expect(viewer().isDirty()).toBe(true);
		const { bytes } = await cloudFile(storage, true, 5);
		await render(viewer.ref, bytes, storage);
		await until('the new content', () => viewer().getSlideCount() === 5);
		expect(document.querySelector('office-ui-message-dialog')).toBeNull();
	});

	it.each(['host', 'cloud'])('never saves a new presentation over the %s file', async (from) => {
		let answer: { keepOriginal: boolean } | undefined = { keepOriginal: true };
		const hostSave = vi.fn(async (_bytes: Uint8Array, _meta: unknown) => answer);
		const cloudSave = vi.fn(async () => undefined);
		const viewer = await mount({ save: hostSave });
		if (from === 'cloud') {
			await openFromCloud(viewer, await cloudFile({ save: cloudSave }, true, 4));
		}
		const save = async (times: number, reason = 'saveAs') => {
			act(() => saveButton().click());
			await until(
				'the save',
				() => hostSave.mock.calls.length + cloudSave.mock.calls.length >= times,
			);
			expect(cloudSave).not.toHaveBeenCalled();
			expect(hostSave).toHaveBeenLastCalledWith(
				expect.any(Uint8Array),
				expect.objectContaining({ reason, fileName: 'presentation.pptx' }),
			);
			await settle();
		};
		newPresentation();
		await until('the new presentation', () => viewer().getSlideCount() === 1);
		await settle();
		await save(1);

		// A clean document: Undo cannot bring slides back whose file is gone.
		act(() => viewer().undo());
		await settle();
		expect(viewer().getSlideCount()).toBe(1);

		// A save the host does not call a copy gives it that file, named or not.
		answer = undefined;
		await save(2);
		await save(3, 'save');
	});

	it('takes an acknowledged save of a new presentation as its file', async () => {
		const viewer = await mount({ save: vi.fn(async () => undefined) });
		newPresentation();
		await until('the new presentation', () => viewer().getSlideCount() === 1);
		await settle();
		const { revision, keepOriginal } = await viewer().getSaveSnapshot();
		expect(keepOriginal).toBe(true);
		await act(async () => void viewer().acknowledgeSave(revision));
		expect((await viewer().getSaveSnapshot()).keepOriginal).toBeUndefined();
	});

	it('asks before New leaves an edited file', async () => {
		const viewer = await mount({ save: vi.fn(async () => undefined) });
		await act(async () => {
			viewer().addSlide(0);
			await Promise.resolve();
		});
		const slides = viewer().getSlideCount();
		newPresentation();
		await act(async () => answer('cancel'));
		await settle();
		expect(viewer().getSlideCount()).toBe(slides);
		newPresentation();
		await act(async () => answer('confirm'));
		await until('the new presentation', () => viewer().getSlideCount() === 1);
		expect(viewer().isDirty()).toBe(false);
	});

	it('makes a new presentation editable when Protected View locks the open one', async () => {
		localStorage.setItem(
			'pptx-viewer-prefs',
			JSON.stringify({ options: { trust: { openInProtectedView: true } } }),
		);
		try {
			const viewer = await mount({ save: vi.fn(async () => undefined) });
			const slides = viewer().getSlideCount();
			await act(async () => {
				viewer().addSlide(0);
				await Promise.resolve();
			});
			expect(viewer().getSlideCount()).toBe(slides);
			newPresentation();
			await until('the new presentation', () => viewer().getSlideCount() === 1);
			await settle();
			await act(async () => {
				viewer().addSlide(0);
				await Promise.resolve();
			});
			expect(viewer().getSlideCount()).toBe(2);
		} finally {
			localStorage.removeItem('pptx-viewer-prefs');
		}
	});

	it('leaves New to a host that opens it itself', async () => {
		const onNewFile = vi.fn();
		const viewer = await mount({ save: vi.fn(async () => undefined) }, onNewFile);
		const slides = viewer().getSlideCount();
		newPresentation();
		await settle();
		expect(onNewFile).toHaveBeenCalledExactlyOnceWith('blank');
		expect(viewer().getSlideCount()).toBe(slides);
	});

	it('keeps a new presentation apart when the host echoes its content, until it is saved', async () => {
		const save = vi.fn(async (_bytes: Uint8Array, _meta: unknown) => ({ fileName: 'Mine.pptx' }));
		const ref = createRef<ViewerHandle>();
		const first = await sampleDeck();
		function Host() {
			// The quick start of the documentation.
			const [content, setContent] = useState<Uint8Array>(first);
			return (
				<PowerPointViewer
					ref={ref}
					content={content}
					onContentChange={setContent}
					canEdit
					storage={{ save }}
					fileName='Host.pptx'
					filePath='host/Host.pptx'
				/>
			);
		}
		await act(async () => root.render(<Host />));
		await until('the viewer to load its deck', () => (ref.current?.getSlideCount() ?? 0) > 0);
		newPresentation();
		await until('the new presentation', () => ref.current?.getSlideCount() === 1);
		await settle();
		await act(async () => void (await ref.current!.getContent()));
		await settle();
		// The echoed content is loaded like any other; Save is away meanwhile.
		await until('the echoed content', () => findSaveButton() !== undefined);
		act(() => saveButton().click());
		await until('the first save', () => save.mock.calls.length === 1);
		expect(save.mock.calls[0]?.[1]).toMatchObject({
			reason: 'saveAs',
			fileName: 'presentation.pptx',
		});
		await settle();
		await until('Save after the first save', () => findSaveButton() !== undefined);
		act(() => saveButton().click());
		await until('the second save', () => save.mock.calls.length === 2);
		expect(save.mock.calls[1]?.[1]).toMatchObject({ reason: 'save', fileName: 'Mine.pptx' });
	});
});
