// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { editVsdx, parseVsdx } from 'ooxml-core/visio';
import { demoDocument } from 'ooxml-core/visio/ui';
import type {
	DocumentRecoveryEntry,
	DocumentSaveMeta,
	DocumentStorage,
} from 'ooxml-core/embedding';
import type { ViewerController, ViewerState } from './controller';
import { mountViewer } from './binding';
import { ViewerAutoRecover, storageRecoveryStore } from './viewer-autorecover';
import { storageFileName } from './viewer-file-commands';
import { createVsdxFixture } from './__fixtures__/fixture.mjs';

afterEach(() => {
	vi.restoreAllMocks();
	document.body.replaceChildren();
});

function recording(result?: { fileName: string }) {
	const saves: Array<[Uint8Array, DocumentSaveMeta]> = [];
	const storage: DocumentStorage = {
		save: async (bytes, meta) => {
			saves.push([bytes, meta]);
			return result;
		},
	};
	return { storage, saves };
}

async function setup(options: Parameters<typeof mountViewer>[1] = {}) {
	const host = document.createElement('div');
	document.body.append(host);
	const viewer = mountViewer(host, { document: demoDocument, ...options });
	vi.spyOn(viewer.controller, 'parser').mockImplementation(parseVsdx);
	await viewer.createBlankDrawing();
	return { viewer, root: viewer.element.shadowRoot! };
}
const clickSave = (root: ShadowRoot) =>
	root.querySelector<HTMLButtonElement>('[data-backstage-action="download"]')!.click();

describe('<visio-viewer> file-command and host-owned storage', () => {
	it('saves to storage instead of downloading, and marks the drawing saved', async () => {
		const { storage, saves } = recording();
		const { viewer, root } = await setup({ storage });
		expect(viewer.element.storage).toBe(storage);
		const download = vi.spyOn(HTMLAnchorElement.prototype, 'click');
		const commands: string[] = [];
		viewer.element.addEventListener('file-command', (event) =>
			commands.push((event as CustomEvent<{ command: string }>).detail.command),
		);
		viewer.element.openBackstage('save-as');
		clickSave(root);
		await vi.waitFor(() => expect(saves).toHaveLength(1));
		expect(commands).toEqual(['save']);
		expect(download).not.toHaveBeenCalled();
		const [bytes, meta] = saves[0]!;
		expect(bytes.byteLength).toBeGreaterThan(0);
		expect(meta).toEqual({
			fileName: 'New drawing.vsdx',
			mimeType: 'application/vnd.ms-visio.drawing',
			reason: 'save',
			merge: expect.any(Function),
			onProgress: expect.any(Function),
		});
		viewer.destroy();
	});

	it('shows the storage progress in the title bar and then clears it', async () => {
		const statusOf = (root: ShadowRoot) =>
			(root.querySelector('office-ui-title-bar') as unknown as { state: { status: string } }).state
				.status;
		let root!: ShadowRoot;
		const seen: string[] = [];
		const storage: DocumentStorage = {
			save: async (_bytes, meta) => {
				meta.onProgress?.({ phase: 'uploading', loaded: 45, total: 100 });
				seen.push(statusOf(root));
				meta.onProgress?.({ phase: 'checking' });
				seen.push(statusOf(root));
				return undefined;
			},
		};
		const ctx = await setup({ storage });
		root = ctx.root;
		ctx.viewer.element.openBackstage('save-as');
		clickSave(root);
		await vi.waitFor(() => expect(seen).toHaveLength(2));
		expect(seen).toEqual(['Saving… 45%', 'Checking for changes…']);
		await vi.waitFor(() => expect(statusOf(root)).not.toMatch(/…/));
		ctx.viewer.destroy();
	});

	it('takes the name the host reports back', async () => {
		const { storage } = recording({ fileName: 'Plan.vsdx' });
		const { viewer, root } = await setup({ storage });
		viewer.element.openBackstage('save-as');
		clickSave(root);
		await vi.waitFor(() => expect(viewer.element.fileName).toBe('Plan.vsdx'));
		viewer.destroy();
	});

	it('stores a drawing from File > New as a new file, then saves to that one', async () => {
		const { storage, saves } = recording({ fileName: 'Plan.vsdx' });
		const { viewer, root } = await setup({ storage });
		await viewer.load(new File([new Uint8Array(await createVsdxFixture())], 'Old.vsdx'));
		expect((await viewer.element.saveDrawing()).keepOriginal).toBeUndefined();
		const drawing = viewer.element.document;
		viewer.element.openBackstage('new');
		root.querySelector<HTMLButtonElement>('[data-backstage-action="new-blank"]')!.click();
		await vi.waitFor(() => expect(viewer.element.fileName).toBe('New drawing.vsdx'));
		expect(viewer.element.document).not.toBe(drawing);
		await vi.waitFor(async () =>
			expect((await viewer.element.saveDrawing()).keepOriginal).toBe(true),
		);
		viewer.element.openBackstage('save-as');
		clickSave(root);
		await vi.waitFor(() => expect(viewer.element.fileName).toBe('Plan.vsdx'));
		expect(saves[0]![1]).toMatchObject({ fileName: 'New drawing.vsdx', reason: 'saveAs' });
		expect(saves[0]![1].keepOriginal).toBeUndefined();
		viewer.element.openBackstage('save-as');
		clickSave(root);
		await vi.waitFor(() => expect(saves).toHaveLength(2));
		expect(saves[1]![1]).toMatchObject({ fileName: 'Plan.vsdx', reason: 'save' });
		viewer.destroy();
	});

	it('still stores a new drawing as a new file after a copy was downloaded', async () => {
		const { viewer, root } = await setup();
		vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
		viewer.element.openBackstage('new');
		root.querySelector<HTMLButtonElement>('[data-backstage-action="new-blank"]')!.click();
		await vi.waitFor(async () =>
			expect((await viewer.element.saveDrawing()).keepOriginal).toBe(true),
		);
		viewer.element.openBackstage('save-as');
		clickSave(root);
		await vi.waitFor(() => expect(HTMLAnchorElement.prototype.click).toHaveBeenCalled());
		expect((await viewer.element.saveDrawing()).keepOriginal).toBe(true);
		viewer.element.markClean();
		expect((await viewer.element.saveDrawing()).keepOriginal).toBeUndefined();
		viewer.destroy();
	});

	it('treats a new drawing as new from its first event until its save is acknowledged', async () => {
		const { viewer, root } = await setup();
		await viewer.load(new File([new Uint8Array(await createVsdxFixture())], 'Old.vsdx'));
		const heard: unknown[] = [];
		viewer.element.addEventListener('document-load', () =>
			heard.push(viewer.element.exportVsdx().keepOriginal),
		);
		viewer.element.openBackstage('new');
		root.querySelector<HTMLButtonElement>('[data-backstage-action="new-blank"]')!.click();
		await vi.waitFor(() => expect(viewer.element.fileName).toBe('New drawing.vsdx'));
		expect(heard).toEqual([true]);
		expect(viewer.element.exportVsdx().keepOriginal).toBe(true);
		// The binding READMEs acknowledge a save on the controller.
		viewer.controller.markClean();
		expect(viewer.element.exportVsdx().keepOriginal).toBeUndefined();
		viewer.destroy();
	});

	it('keeps the state of the drawing shown when New fails', async () => {
		const { viewer, root } = await setup();
		await viewer.load(new File([new Uint8Array(await createVsdxFixture())], 'Old.vsdx'));
		const failing = vi
			.spyOn(viewer.element, 'createBlankDrawing')
			.mockRejectedValue(new Error('No drawing.'));
		viewer.element.openBackstage('new');
		root.querySelector<HTMLButtonElement>('[data-backstage-action="new-blank"]')!.click();
		await vi.waitFor(() => expect(failing).toHaveBeenCalled());
		expect(viewer.element.exportVsdx().keepOriginal).toBeUndefined();
		viewer.destroy();
	});

	it('leaves the shared room before it starts a new drawing', async () => {
		const { viewer, root } = await setup();
		viewer.element.collaboration = { roomId: 'drawing', intent: 'join' };
		let shared: unknown = 'not asked';
		const create = viewer.element.createBlankDrawing.bind(viewer.element);
		vi.spyOn(viewer.element, 'createBlankDrawing').mockImplementation((options) => {
			shared = viewer.element.collaboration;
			return create(options);
		});
		viewer.element.openBackstage('new');
		root.querySelector<HTMLButtonElement>('[data-backstage-action="new-blank"]')!.click();
		await vi.waitFor(() => expect(shared).toBeNull());
		viewer.destroy();
	});

	it('does nothing when a binding callback returns false or a listener cancels', async () => {
		const { storage, saves } = recording();
		const seen: unknown[] = [];
		const { viewer, root } = await setup({
			storage,
			events: {
				'file-command': (detail) => {
					seen.push(detail);
					return false;
				},
			},
		});
		const download = vi.spyOn(HTMLAnchorElement.prototype, 'click');
		viewer.element.openBackstage('save-as');
		clickSave(root);
		await Promise.resolve();
		expect(seen).toEqual([{ command: 'save' }]);
		expect(saves).toHaveLength(0);
		expect(download).not.toHaveBeenCalled();
		// Without storage a canceled Save does not download either.
		viewer.update({ events: {}, storage: null });
		viewer.element.addEventListener('file-command', (event) => event.preventDefault());
		clickSave(root);
		expect(download).not.toHaveBeenCalled();
		viewer.destroy();
	});

	it('lets a host cancel New, including Ctrl+N', async () => {
		const { viewer, root } = await setup();
		const create = vi.spyOn(viewer.element, 'createBlankDrawing');
		viewer.element.addEventListener('file-command', (event) => event.preventDefault());
		viewer.element.openBackstage('new');
		root.querySelector<HTMLButtonElement>('[data-backstage-action="new-blank"]')!.click();
		root
			.querySelector<HTMLElement>('.viewport')!
			.dispatchEvent(new KeyboardEvent('keydown', { key: 'n', ctrlKey: true, bubbles: true }));
		await Promise.resolve();
		expect(create).not.toHaveBeenCalled();
		viewer.destroy();
	});

	it('opens through storage.open instead of the file picker', async () => {
		const bytes = await createVsdxFixture();
		const click = vi.spyOn(HTMLInputElement.prototype, 'click');
		const { viewer, root } = await setup({
			storage: {
				save: async () => undefined,
				open: async () => ({ bytes, fileName: 'Opened.vsdx' }),
			},
		});
		viewer.element.openBackstage('open');
		root.querySelector<HTMLButtonElement>('[data-backstage-action="open"]')!.click();
		await vi.waitFor(() => expect(viewer.element.fileName).toBe('Opened.vsdx'));
		expect(click).not.toHaveBeenCalled();
		viewer.destroy();
	});

	it("looks for a recovery copy in the storage's recovery store", async () => {
		const readRecovery = vi.fn(async () => undefined);
		const bytes = await createVsdxFixture();
		const { viewer } = await setup({
			storage: {
				save: async () => undefined,
				readRecovery,
				writeRecovery: async () => undefined,
				clearRecovery: async () => undefined,
			},
		});
		await viewer.load(new File([new Uint8Array(bytes)], 'Plan.vsdx'));
		await vi.waitFor(() => expect(readRecovery).toHaveBeenCalledWith('Plan.vsdx'));
		viewer.destroy();
	});
});

describe('<visio-viewer> host saves that fail or race edits', () => {
	const rectangle = (shapeId: string) => ({
		type: 'create-rectangle' as const,
		pageId: '1',
		shapeId,
		x: 2,
		y: 2,
		width: 1,
		height: 1,
	});
	async function editable(storage?: DocumentStorage) {
		const { viewer, root } = await setup(storage ? { storage } : {});
		type Edit = (bytes: Uint8Array, commands: Parameters<typeof editVsdx>[1]) => Promise<unknown>;
		vi.spyOn(viewer.controller as unknown as { editor: Edit }, 'editor').mockImplementation(
			async (bytes, commands) => {
				const result = await editVsdx(bytes, commands);
				return { ...result, document: await parseVsdx(result.bytes) };
			},
		);
		await viewer.load(new File([new Uint8Array(await createVsdxFixture())], 'Plan.vsdx'));
		await viewer.applyEdits([rectangle('20')]);
		expect(viewer.controller.state.edit.dirty).toBe(true);
		viewer.element.openBackstage('save-as');
		return { viewer, root };
	}
	const deferred = () => {
		let settle!: { resolve: () => void; reject: (error: Error) => void };
		const promise = new Promise<void>((resolve, reject) => (settle = { resolve, reject }));
		return { promise, ...settle };
	};

	it('keeps the drawing dirty and its recovery copy when the host save fails', async () => {
		const clearRecovery = vi.fn(async () => undefined);
		const errors: unknown[] = [];
		const { viewer, root } = await editable({
			save: () => Promise.reject(new Error('offline')),
			readRecovery: async () => undefined,
			writeRecovery: async () => undefined,
			clearRecovery,
		});
		viewer.element.addEventListener('document-error', (event) =>
			errors.push((event as CustomEvent).detail),
		);
		clickSave(root);
		await vi.waitFor(() => expect(errors).toHaveLength(1));
		expect((errors[0] as Error).message).toBe('offline');
		expect(clearRecovery).not.toHaveBeenCalled();
		expect(viewer.controller.state.edit.dirty).toBe(true);
		viewer.destroy();
	});

	it('marks the drawing saved and clears recovery only after the host save succeeds', async () => {
		const pending = deferred();
		const kept = new Map<string, DocumentRecoveryEntry>();
		const writeRecovery = vi.fn(
			async (entry: DocumentRecoveryEntry) => void kept.set(entry.id, entry),
		);
		const clearRecovery = vi.fn(async (id: string) => void kept.delete(id));
		const save = vi.fn(() => pending.promise);
		// AutoRecover on, so the editor keeps (and owns) a copy of the unsaved edits. A save only
		// clears the copy this editor wrote, never an unrelated one under the same name.
		localStorage.setItem('ooxml-visio-options', JSON.stringify({ autoRecover: true }));
		const visibility = vi.spyOn(document, 'visibilityState', 'get').mockReturnValue('hidden');
		let viewer: Awaited<ReturnType<typeof editable>>['viewer'];
		let root: ShadowRoot;
		try {
			({ viewer, root } = await editable({
				save,
				readRecovery: async (id) => kept.get(id),
				writeRecovery,
				clearRecovery,
			}));
			document.dispatchEvent(new Event('visibilitychange'));
			await vi.waitFor(() => expect(writeRecovery).toHaveBeenCalledTimes(1));
		} finally {
			visibility.mockRestore();
			localStorage.removeItem('ooxml-visio-options');
		}
		expect(kept.has('Plan.vsdx')).toBe(true);
		clickSave(root);
		await vi.waitFor(() => expect(save).toHaveBeenCalledTimes(1));
		expect(clearRecovery).not.toHaveBeenCalled();
		// A second Save while the first is pending is ignored.
		clickSave(root);
		expect(save).toHaveBeenCalledTimes(1);
		pending.resolve();
		await vi.waitFor(() => expect(viewer.controller.state.edit.dirty).toBe(false));
		await vi.waitFor(() => expect(clearRecovery).toHaveBeenCalledWith('Plan.vsdx'));
		expect(kept.has('Plan.vsdx')).toBe(false);
		viewer.destroy();
	});

	const ask = (root: ShadowRoot) => root.querySelector('office-ui-message-dialog');
	const answer = async (root: ShadowRoot, button: 'cancel' | 'confirm') => {
		ask(root)!.shadowRoot!.querySelector<HTMLButtonElement>(`button.${button}`)!.click();
		await vi.waitFor(() => expect(ask(root)).toBeNull());
	};

	it.each(['new', 'open', 'close'] as const)(
		'asks before %s loses unsaved changes, also while a save runs',
		async (command) => {
			const save = vi.fn(() => new Promise<undefined>(() => {}));
			const open = vi.fn(async () => undefined);
			const { viewer, root } = await editable({ save, open });
			const drawing = viewer.element.document;
			const run = () => {
				if (command === 'close')
					root
						.querySelector('office-ui-backstage')!
						.dispatchEvent(new CustomEvent('office-backstage-select', { detail: { id: 'close' } }));
				else
					root
						.querySelector<HTMLButtonElement>(
							`[data-backstage-action="${command === 'new' ? 'new-blank' : 'open'}"]`,
						)!
						.click();
			};
			clickSave(root);
			await vi.waitFor(() => expect(save).toHaveBeenCalledTimes(1));
			run();
			expect(ask(root)!.shadowRoot!.textContent).toContain('Discard unsaved changes and');
			await answer(root, 'cancel');
			expect(viewer.element.document).toBe(drawing);
			expect(open).not.toHaveBeenCalled();
			run();
			await answer(root, 'confirm');
			if (command === 'open') await vi.waitFor(() => expect(open).toHaveBeenCalledTimes(1));
			else await vi.waitFor(() => expect(viewer.element.document).not.toBe(drawing));
			viewer.destroy();
		},
	);

	/** Types into the rectangle without ending the edit; returns how to read its stored text. */
	async function typing(viewer: Awaited<ReturnType<typeof editable>>['viewer'], root: ShadowRoot) {
		const stored = () =>
			viewer.controller.state.document!.pages[0]!.shapes.find((shape) => shape.id === '20');
		viewer.controller.selectShape(stored()!);
		viewer.element.focus();
		root
			.querySelector<HTMLElement>('.viewport')!
			.dispatchEvent(new KeyboardEvent('keydown', { key: 'F2', bubbles: true }));
		await vi.waitFor(() => expect(root.querySelector('#edit-text')).not.toBeNull());
		root.querySelector<HTMLTextAreaElement>('#edit-text')!.value = 'Typed';
		return () => stored()!.text.plainText;
	}
	const press = (root: ShadowRoot, action: string) =>
		root.querySelector<HTMLButtonElement>(`[data-backstage-action="${action}"]`)!.click();
	const downloads = () => {
		vi.spyOn(URL, 'createObjectURL').mockReturnValue('blob:copy');
		vi.spyOn(URL, 'revokeObjectURL').mockImplementation(() => {});
		const names: string[] = [];
		vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(function (
			this: HTMLAnchorElement,
		) {
			names.push(this.download);
		});
		return names;
	};

	it('is saved by a downloaded copy, so New does not ask', async () => {
		const names = downloads();
		const { viewer, root } = await editable();
		const drawing = viewer.element.document;
		clickSave(root);
		await vi.waitFor(() => expect(viewer.controller.state.edit.dirty).toBe(false));
		expect(root.querySelector('[data-info="state"]')!.textContent).toBe('Saved');
		clickSave(root);
		await vi.waitFor(() =>
			expect(names).toEqual(['Plan-edited-copy.vsdx', 'Plan-edited-copy.vsdx']),
		);
		press(root, 'new-blank');
		expect(ask(root)).toBeNull();
		await vi.waitFor(() => expect(viewer.element.document).not.toBe(drawing));
		viewer.destroy();
	});

	it('is still new to a host that hears of the downloaded copy', async () => {
		downloads();
		const { viewer, root } = await editable();
		const opened = viewer.element.document;
		press(root, 'new-blank');
		await vi.waitFor(() => expect(ask(root)).not.toBeNull());
		await answer(root, 'confirm');
		await vi.waitFor(() => expect(viewer.element.document).not.toBe(opened));
		await vi.waitFor(() => expect(viewer.element.fileName).toBe('New drawing.vsdx'));
		const page = viewer.element.document!.pages[0]!;
		await viewer.applyEdits([{ ...rectangle('90'), pageId: page.id }]);
		expect(viewer.controller.state.edit.dirty).toBe(true);
		const heard: unknown[] = [];
		viewer.element.addEventListener('document-change', (event) => {
			if ((event as CustomEvent<{ kind?: string }>).detail.kind !== 'save') return;
			heard.push(viewer.element.exportVsdx().keepOriginal);
			// The host has stored it: from now on the drawing has a file.
			viewer.element.markClean();
		});
		clickSave(root);
		await vi.waitFor(() => expect(heard).toEqual([true]));
		expect(viewer.element.exportVsdx().keepOriginal).toBeUndefined();
		viewer.destroy();
	});

	it('stays unsaved when it is edited while the copy is being made', async () => {
		const names = downloads();
		const { viewer, root } = await editable();
		const pending = deferred();
		const save = viewer.element.saveDrawing.bind(viewer.element);
		vi.spyOn(viewer.element, 'saveDrawing').mockImplementation(async () => {
			const result = await save();
			await pending.promise;
			return result;
		});
		clickSave(root);
		await viewer.applyEdits([rectangle('21')]);
		pending.resolve();
		await vi.waitFor(() => expect(names).toHaveLength(1));
		expect(viewer.controller.state.edit.dirty).toBe(true);
		viewer.destroy();
	});

	it('saves the next drawing while the save of a discarded one never ends', async () => {
		const ends: (() => void)[] = [];
		const save = vi.fn(
			() => new Promise<undefined>((done) => void ends.push(() => done(undefined))),
		);
		const { viewer, root } = await editable({ save });
		const drawing = viewer.element.document;
		clickSave(root);
		await vi.waitFor(() => expect(save).toHaveBeenCalledTimes(1));
		press(root, 'new-blank');
		await answer(root, 'confirm');
		await vi.waitFor(() => expect(viewer.element.document).not.toBe(drawing));
		await viewer.applyEdits([{ ...rectangle('1'), pageId: '0' }]);
		clickSave(root);
		await vi.waitFor(() => expect(save).toHaveBeenCalledTimes(2));
		// The old save ends late: the new drawing stays unsaved, and its save stays the only one.
		ends[0]!();
		await new Promise((done) => setTimeout(done));
		expect(viewer.controller.state.edit.dirty).toBe(true);
		clickSave(root);
		expect(save).toHaveBeenCalledTimes(2);
		ends[1]!();
		await vi.waitFor(() => expect(viewer.controller.state.edit.dirty).toBe(false));
		viewer.destroy();
	});

	it.each(['new-blank', 'open'])('counts text still being typed before %s', async (action) => {
		const open = vi.fn(async () => undefined);
		const { viewer, root } = await editable({ save: async () => undefined, open });
		clickSave(root);
		await vi.waitFor(() => expect(viewer.controller.state.edit.dirty).toBe(false));
		const text = await typing(viewer, root);
		press(root, action);
		await vi.waitFor(() => expect(ask(root)).not.toBeNull());
		await answer(root, 'cancel');
		expect(text()).toBe('Typed');
		expect(open).not.toHaveBeenCalled();
		viewer.destroy();
	});

	it('asks again about an edit made while the storage of the host is choosing', async () => {
		const bytes = await createVsdxFixture();
		let choose!: () => void;
		const open = vi.fn(
			() =>
				new Promise<{ bytes: Uint8Array; fileName: string }>(
					(done) => (choose = () => done({ bytes, fileName: 'Opened.vsdx' })),
				),
		);
		const { viewer, root } = await editable({ save: async () => undefined, open });
		root.querySelector<HTMLButtonElement>('[data-backstage-action="open"]')!.click();
		await answer(root, 'confirm');
		await vi.waitFor(() => expect(open).toHaveBeenCalledTimes(1));
		await viewer.applyEdits([rectangle('21')]);
		choose();
		await vi.waitFor(() => expect(ask(root)).not.toBeNull());
		await answer(root, 'cancel');
		expect(viewer.element.fileName).toBe('Plan.vsdx');
		viewer.destroy();
	});

	it('stays dirty when the drawing is edited while the host save runs', async () => {
		const pending = deferred();
		const save = vi.fn(() => pending.promise);
		const { viewer, root } = await editable({ save });
		clickSave(root);
		await vi.waitFor(() => expect(save).toHaveBeenCalledTimes(1));
		await viewer.applyEdits([rectangle('21')]);
		pending.resolve();
		await vi.waitFor(() =>
			expect(viewer.element.shadowRoot!.querySelector('[data-status]')!.textContent).toBe(
				'Saved the drawing.',
			),
		);
		expect(viewer.controller.state.edit.dirty).toBe(true);
		viewer.destroy();
	});
});

describe('storageRecoveryStore', () => {
	it('is undefined unless the storage has every recovery method', () => {
		expect(storageRecoveryStore(undefined)).toBeUndefined();
		expect(storageRecoveryStore({ save: async () => undefined })).toBeUndefined();
	});

	it('maps AutoRecover copies onto the recovery methods, keyed by file name', async () => {
		const kept = new Map<string, DocumentRecoveryEntry>();
		const store = storageRecoveryStore({
			save: async () => undefined,
			readRecovery: async (id) => kept.get(id),
			writeRecovery: async (entry) => void kept.set(entry.id, entry),
			clearRecovery: async (id) => void kept.delete(id),
		})!;
		const controller = {
			get state() {
				return {
					document: {},
					loading: false,
					edit: { dirty: true, sourceAvailable: true, busy: false },
				} as unknown as ViewerState;
			},
			exportVsdx: () => ({ bytes: Uint8Array.of(7), dirty: true }),
		} as unknown as ViewerController;
		const timers = { setInterval: () => 1, clearInterval: () => {} };
		const recover = new ViewerAutoRecover(
			controller,
			() => 'Plan.vsdx',
			() => store,
			() => {},
			() => 42,
			timers,
		);
		recover.configure(true, 5);
		expect(await recover.saveNow()).toBe(true);
		expect(kept.get('Plan.vsdx')).toEqual({
			id: 'Plan.vsdx',
			savedAt: 42,
			bytes: Uint8Array.of(7),
		});
		expect(await store.get('Plan.vsdx')).toEqual({
			name: 'Plan.vsdx',
			savedAt: 42,
			bytes: Uint8Array.of(7),
		});
		recover.saved();
		await vi.waitFor(() => expect(kept.size).toBe(0));
	});

	it('names saved drawings as .vsdx', () => {
		expect(storageFileName('Plan.vsd')).toBe('Plan.vsdx');
		expect(storageFileName('')).toBe('Drawing1.vsdx');
		expect(storageFileName('Plan.vstx')).toBe('Plan.vsdx');
		expect(storageFileName('Plan.vsdm')).toBe('Plan.vsdm');
		expect(storageFileName('Plan.vstm')).toBe('Plan.vsdm');
	});
});
