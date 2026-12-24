/**
 * Opening from a File > Open cloud place, wired the way `PowerPointViewerComponent` wires it: the
 * file loads through the normal open path (`contentOverride`, a user load), and while it is open
 * the viewer's storage, name, recovery key and edit right are the file's own (the component's
 * `documentView`, the shared `resolveCloudDocumentView`), until another document is loaded.
 *
 * Built in a throwaway injection context with a `DestroyRef` stub and the real loader, like
 * `save-encryption.test.ts`; no TestBed.
 */
import { DestroyRef, Injector } from '@angular/core';
import type { CloudOpenedFile, DocumentStorage } from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import { ExportService } from './export.service';
import { LoadContentService } from './load-content.service';
import { ViewerFileIOService } from './viewer-file-io.service';

async function deck(slideCount: number): Promise<Uint8Array> {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: slideCount });
	const bytes = await handler.save(data.slides);
	handler.dispose();
	return bytes;
}

async function cloudFile(storage: DocumentStorage, canEdit = true): Promise<CloudOpenedFile> {
	return {
		entry: { id: 'item-1', name: 'Cloud.pptx', kind: 'file' },
		kind: 'pptx',
		fileName: 'Cloud.pptx',
		bytes: await deck(4),
		canEdit,
		storage,
	} as unknown as CloudOpenedFile;
}

function harness(hostStorage: DocumentStorage, hostCanEdit = true, edited = false) {
	const destroyRef: Pick<DestroyRef, 'onDestroy'> = { onDestroy: () => () => {} };
	const injector = Injector.create({
		providers: [
			{ provide: DestroyRef, useValue: destroyRef },
			{ provide: LoadContentService, useClass: LoadContentService },
			{ provide: ExportService, useValue: { savePresentation: vi.fn() } },
			{ provide: ViewerFileIOService, useClass: ViewerFileIOService },
		],
	});
	const loader = injector.get(LoadContentService);
	const fileIO = injector.get(ViewerFileIOService);
	// The component's `documentView`: host inputs, or the open cloud file's.
	const view = () =>
		fileIO.documentView({
			storage: hostStorage,
			canEdit: hostCanEdit,
			fileName: 'Host.pptx',
			filePath: 'host/Host.pptx',
		});
	let dirty = true;
	const emitted: Uint8Array[] = [];
	const goToSlide = vi.fn();
	const onSaveError = vi.fn();
	fileIO.bind({
		canEdit: () => view().canEdit,
		content: () => null,
		onOpenFile: () => undefined,
		slides: () => loader.slides(),
		sections: () => [],
		templateElementsBySlideId: () => ({}),
		emitContentChange: (bytes) => emitted.push(bytes),
		activeSlide: () => 2,
		goToSlide,
		saveIntent: () => ({}),
		afterSuccessfulSave: () => {},
		onSaveError,
		storage: () => view().storage,
		hostStorage: () => hostStorage,
		fileName: () => view().fileName,
		changeSources: () => [],
		isDirty: () => edited,
		dialog: () => ({ t: (key) => key }),
		markSaved: () => {
			dirty = false;
		},
	});
	const load = async () => {
		const content = fileIO.activeContent();
		await loader.load(content);
	};
	return { loader, fileIO, view, load, onSaveError, isDirty: () => dirty, emitted, goToSlide };
}

describe('ViewerFileIOService opening from a cloud place', () => {
	it('loads the file and saves it to its own storage, not the host storage', async () => {
		const hostSave = vi.fn(async () => undefined);
		const cloudSave = vi.fn(async () => undefined);
		const { loader, fileIO, view, load, isDirty } = harness({ save: hostSave });
		fileIO.contentOverride.set(await deck(2));
		await load();
		expect(loader.slides()).toHaveLength(2);

		fileIO.openCloudFile(await cloudFile({ save: cloudSave }));
		await load();
		expect(loader.slides()).toHaveLength(4);
		expect(view().fileName).toBe('Cloud.pptx');
		expect(view().filePath).toBe('cloud:item-1');
		// Recent and Account keep listing the host storage's copies.
		expect(fileIO.storage()).toEqual({ save: hostSave });

		await fileIO.save();
		expect(cloudSave).toHaveBeenCalledOnce();
		expect(cloudSave.mock.calls[0]?.[1]).toMatchObject({ fileName: 'Cloud.pptx', reason: 'save' });
		expect(hostSave).not.toHaveBeenCalled();
		expect(isDirty()).toBe(false);
	}, 60_000);

	it('shows what was stored when others had edited the file too, saved, on the same slide', async () => {
		const stored = { bytes: await deck(6), fileName: 'Cloud.pptx', shown: vi.fn() };
		const cloudSave = vi.fn(async () => ({ fileName: 'Cloud.pptx', stored }));
		const { loader, fileIO, load, isDirty, emitted, goToSlide } = harness({ save: vi.fn() });
		fileIO.openCloudFile(await cloudFile({ save: cloudSave }));
		await load();
		const saving = fileIO.save();
		await vi.waitFor(() => expect(fileIO.contentOverride()).toBe(stored.bytes));
		expect(isDirty()).toBe(false);
		// The host gets the file as it is stored, and may hand it back without another load.
		expect(emitted).toEqual([stored.bytes]);
		fileIO.hostContent(stored.bytes);
		expect(fileIO.cloudFile()?.fileName).toBe('Cloud.pptx');
		fileIO.contentOverride.set(stored.bytes);
		fileIO.replacement.loadStarted();
		await load();
		fileIO.replacement.loaded();
		await saving;
		expect(loader.slides()).toHaveLength(6);
		expect(goToSlide).toHaveBeenCalledExactlyOnceWith(2);
		expect(stored.shown).toHaveBeenCalledOnce();
	});

	it('stays unsaved when the cloud save fails', async () => {
		vi.spyOn(console, 'error').mockImplementation(() => {});
		const hostSave = vi.fn(async () => undefined);
		const cloudSave = vi.fn(() => Promise.reject(new Error('conflict')));
		const { fileIO, load, onSaveError, isDirty } = harness({ save: hostSave });
		fileIO.openCloudFile(await cloudFile({ save: cloudSave }));
		await load();
		await fileIO.save();
		expect(cloudSave).toHaveBeenCalledOnce();
		expect(hostSave).not.toHaveBeenCalled();
		expect(onSaveError).toHaveBeenCalledOnce();
		expect(isDirty()).toBe(true);
		vi.restoreAllMocks();
	}, 60_000);

	it('opens a file the service leaves read-only without letting it be edited', async () => {
		const { loader, fileIO, view, load } = harness({ save: vi.fn() });
		expect(view().canEdit).toBe(true);
		fileIO.openCloudFile(await cloudFile({ save: vi.fn() }, false));
		await load();
		expect(loader.slides()).toHaveLength(4);
		expect(view().canEdit).toBe(false);
	}, 60_000);

	it('keeps a read-only host read-only for an editable cloud file', async () => {
		const { fileIO, view } = harness({ save: vi.fn() }, false);
		fileIO.openCloudFile(await cloudFile({ save: vi.fn() }));
		expect(view().canEdit).toBe(false);
	}, 60_000);

	it('saves to the host storage again once another document is loaded', async () => {
		const hostSave = vi.fn(async () => undefined);
		const cloudSave = vi.fn(async () => undefined);
		const { fileIO, view, load } = harness({ save: hostSave });
		fileIO.openCloudFile(await cloudFile({ save: cloudSave }));
		await load();
		fileIO.clearCloudFile();
		expect(view().fileName).toBe('Host.pptx');
		expect(view().canEdit).toBe(true);
		await fileIO.save();
		expect(hostSave).toHaveBeenCalledOnce();
		expect(cloudSave).not.toHaveBeenCalled();
	}, 60_000);

	it('asks before a cloud file replaces unsaved changes', async () => {
		const { fileIO, view } = harness({ save: vi.fn() }, true, true);
		const answer = (button: string) =>
			document
				.querySelector('office-ui-message-dialog')!
				.shadowRoot!.querySelector<HTMLButtonElement>(`button.${button}`)!
				.click();
		const file = await cloudFile({ save: vi.fn() });
		fileIO.openCloudFile(file);
		answer('cancel');
		await new Promise((resolve) => setTimeout(resolve, 0));
		expect(view().fileName).toBe('Host.pptx');
		expect(fileIO.contentOverride()).toBeNull();
		fileIO.openCloudFile(file);
		answer('confirm');
		await vi.waitFor(() => expect(view().fileName).toBe('Cloud.pptx'));
		expect(fileIO.contentOverride()).toBe(file.bytes);
	}, 60_000);

	it('knows the presentation the user created from a file the user opened', async () => {
		const { fileIO, view } = harness({ save: vi.fn() });
		expect(fileIO.isCreatedContent()).toBe(false);
		fileIO.openCreated(await deck(1), { fileName: 'Host.pptx', filePath: 'host/Host.pptx' });
		expect(view().newDocument).toBeDefined();
		expect(fileIO.isCreatedContent()).toBe(true);
		fileIO.openCloudFile(await cloudFile({ save: vi.fn() }));
		expect(fileIO.isCreatedContent()).toBe(false);
	}, 60_000);

	it.each(['host', 'cloud'])(
		'never saves a new presentation over the %s file',
		async (from) => {
			const hostSave = vi.fn(async () => undefined);
			const cloudSave = vi.fn(async () => undefined);
			const { fileIO, view, load } = harness({ save: hostSave });
			if (from === 'cloud') {
				fileIO.openCloudFile(await cloudFile({ save: cloudSave }));
			} else {
				fileIO.contentOverride.set(await deck(2));
			}
			await load();
			fileIO.startNewDocument({ fileName: 'Host.pptx', filePath: 'host/Host.pptx' });
			expect(view().fileName).toBeUndefined();
			expect(view().filePath).toMatch(/^new:/);
			await fileIO.save();
			expect(cloudSave).not.toHaveBeenCalled();
			expect(hostSave).toHaveBeenCalledWith(
				expect.any(Uint8Array),
				expect.objectContaining({ reason: 'saveAs', fileName: 'presentation.pptx' }),
			);
			// The host did not call that a copy, so it is the file of the presentation now.
			expect(view().fileName).toBe('presentation.pptx');
			await fileIO.save();
			expect(hostSave).toHaveBeenLastCalledWith(
				expect.any(Uint8Array),
				expect.objectContaining({ reason: 'save', fileName: 'presentation.pptx' }),
			);
			fileIO.clearCloudFile();
			expect(view().fileName).toBe('Host.pptx');
		},
		60_000,
	);

	it('keeps a new presentation apart when the host echoes its content, until it is saved', async () => {
		const hostSave = vi.fn(async () => ({ fileName: 'Mine.pptx' }));
		const { fileIO, view, load } = harness({ save: hostSave });
		fileIO.contentOverride.set(await deck(2));
		await load();
		fileIO.startNewDocument({ fileName: 'Host.pptx', filePath: 'host/Host.pptx' });
		fileIO.hostContent(await fileIO.getContent());
		expect(view().newDocument).toBeDefined();
		await fileIO.save();
		await fileIO.save();
		expect(hostSave.mock.calls.map((call) => (call as unknown[])[1])).toEqual([
			expect.objectContaining({ reason: 'saveAs', fileName: 'presentation.pptx' }),
			expect.objectContaining({ reason: 'save', fileName: 'Mine.pptx' }),
		]);
		fileIO.hostContent(await deck(3));
		expect(view().fileName).toBe('Host.pptx');
	}, 60_000);

	it('takes an acknowledged save of a new presentation as its file', async () => {
		const { fileIO, view, load } = harness({ save: vi.fn(async () => undefined) });
		fileIO.contentOverride.set(await deck(2));
		await load();
		fileIO.startNewDocument({ fileName: 'Host.pptx', filePath: 'host/Host.pptx' });
		const { revision, keepOriginal } = await fileIO.getSaveSnapshot();
		expect(keepOriginal).toBe(true);
		fileIO.acknowledgeSave(revision);
		expect(view().fileName).toBe('presentation.pptx');
		expect((await fileIO.getSaveSnapshot()).keepOriginal).toBeUndefined();
	}, 60_000);
});
