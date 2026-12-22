import { rememberSaveWarnings } from 'ooxml-ui/pptx';
import type { PptxSaveFormat } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { createEditingApi } from './editing-api';
import type { EditorState } from './editor-state.svelte';

/** A stub `EditorState` whose `save` and `serialize` return fixed bytes. */
function stubEditor(): EditorState {
	return {
		dirty: true,
		slides: [],
		whenDeckLoaded: () => undefined,
		templateElementsBySlideId: {},
		sections: [],
		save: (_format?: PptxSaveFormat) => Promise.resolve(new Uint8Array([1, 2, 3])),
		serialize: (_format?: PptxSaveFormat) => Promise.resolve(new Uint8Array([1, 2, 3])),
	} as unknown as EditorState;
}

afterEach(() => {
	vi.unstubAllGlobals();
});

describe('createEditingApi.downloadAs', () => {
	it('downloads a .ppt save as application/vnd.ms-powerpoint, not the OOXML MIME type', async () => {
		const createObjectURL = vi.fn(() => 'blob:x');
		vi.stubGlobal('URL', { createObjectURL, revokeObjectURL: vi.fn() });
		const clickSpy = vi.spyOn(HTMLAnchorElement.prototype, 'click').mockReturnValue(undefined);
		try {
			await createEditingApi(stubEditor()).downloadAs('ppt', 'deck.pptx');
			expect(createObjectURL).toHaveBeenCalledOnce();
			const blob = createObjectURL.mock.calls[0][0] as Blob;
			expect(blob.type).toBe('application/vnd.ms-powerpoint');
		} finally {
			clickSpy.mockRestore();
		}
	});

	it('still downloads .pptx/.pptm/.ppsx with their own OOXML-family MIME types', async () => {
		const createObjectURL = vi.fn(() => 'blob:x');
		vi.stubGlobal('URL', { createObjectURL, revokeObjectURL: vi.fn() });
		const clickSpy = vi.spyOn(HTMLAnchorElement.prototype, 'click').mockReturnValue(undefined);
		const expected: Record<Exclude<PptxSaveFormat, 'ppt'>, string> = {
			pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
			ppsx: 'application/vnd.openxmlformats-officedocument.presentationml.slideshow',
			pptm: 'application/vnd.ms-powerpoint.presentation.macroenabled.12',
		};
		try {
			for (const [format, mime] of Object.entries(expected) as [
				Exclude<PptxSaveFormat, 'ppt'>,
				string,
			][]) {
				createObjectURL.mockClear();
				await createEditingApi(stubEditor()).downloadAs(format, 'deck.pptx');
				const blob = createObjectURL.mock.calls[0][0] as Blob;
				expect(blob.type).toBe(mime);
			}
		} finally {
			clickSpy.mockRestore();
		}
	});
});

describe('createEditingApi with host-owned storage', () => {
	it('shows what a stored save lost', async () => {
		const notify = vi.fn();
		const save = async (bytes: Uint8Array) =>
			rememberSaveWarnings({}, bytes, [
				{ code: 'SAVE_UNREAD_PART_KEPT', severity: 'warning', scope: 'save' },
			]);
		await createEditingApi(
			stubEditor(),
			() => ({ save }),
			undefined,
			undefined,
			undefined,
			undefined,
			notify,
		).downloadPptx('deck.pptx');
		expect(notify.mock.calls.map(([toast]) => toast.code)).toEqual(['SAVE_UNREAD_PART_KEPT']);
	});

	it('hands downloadPptx and downloadAs to storage.save instead of downloading', async () => {
		const clickSpy = vi.spyOn(HTMLAnchorElement.prototype, 'click');
		const save = vi.fn(async () => undefined);
		try {
			const api = createEditingApi(stubEditor(), () => ({ save }));
			await api.downloadPptx('report.ppt');
			await api.downloadAs('ppsx', 'report.ppt');
			expect(save.mock.calls.map(([, meta]) => meta)).toEqual([
				{
					fileName: 'report.pptx',
					mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
					reason: 'save',
				},
				{
					fileName: 'report.ppsx',
					mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.slideshow',
					reason: 'saveAs',
				},
			]);
			expect(clickSpy).not.toHaveBeenCalled();
		} finally {
			clickSpy.mockRestore();
		}
	});
});

describe('createEditingApi without a name', () => {
	it.each([
		['Report.ppt', 'Report.pptx', 'Report.ppsx'],
		[undefined, 'presentation.pptx', 'presentation.ppsx'],
	])('saves %s under its own name', async (source, saved, savedAs) => {
		const save = vi.fn(async (_bytes: Uint8Array, _meta: unknown) => undefined);
		const api = createEditingApi(
			stubEditor(),
			() => ({ save }),
			() => undefined,
			() => undefined,
			() => source,
		);
		await api.downloadPptx();
		await api.downloadAs('ppsx');
		expect(save.mock.calls.map(([, meta]) => meta)).toMatchObject([
			{ fileName: saved },
			{ fileName: savedAs },
		]);
	});
});

describe('createEditingApi dirty state after a save', () => {
	it('marks the document clean once the host storage has stored it', async () => {
		const editor = stubEditor();
		const onSavedClean = vi.fn();
		await createEditingApi(
			editor,
			() => ({ save: async () => undefined }),
			onSavedClean,
		).downloadPptx('deck.pptx');
		expect(editor.dirty).toBe(false);
		expect(onSavedClean).toHaveBeenCalledOnce();
	});

	it('stays unsaved when the host storage rejects', async () => {
		const editor = stubEditor();
		const onSavedClean = vi.fn();
		const api = createEditingApi(
			editor,
			() => ({ save: () => Promise.reject(new Error('offline')) }),
			onSavedClean,
		);
		await expect(api.downloadPptx('deck.pptx')).rejects.toThrow('offline');
		expect(editor.dirty).toBe(true);
		expect(onSavedClean).not.toHaveBeenCalled();
	});

	it('stays unsaved when an edit lands while the upload is in flight', async () => {
		const editor = stubEditor();
		const onSavedClean = vi.fn();
		const api = createEditingApi(
			editor,
			() => ({
				save: async () => {
					(editor as { slides: unknown[] }).slides = [{ id: 'edited during upload' }];
				},
			}),
			onSavedClean,
		);
		await api.downloadPptx('deck.pptx');
		expect(editor.dirty).toBe(true);
		expect(onSavedClean).not.toHaveBeenCalled();
	});
});

describe('createEditingApi host-persisted save acknowledgement', () => {
	it('cleans the document only when the acknowledged revision is still current', async () => {
		const editor = stubEditor();
		const onSavedClean = vi.fn();
		const discardRecovery = vi.fn();
		const api = createEditingApi(editor, undefined, onSavedClean, discardRecovery);
		const snapshot = await api.getSaveSnapshot();
		expect([...snapshot.content]).toEqual([1, 2, 3]);
		// The snapshot itself never clears the dirty flag.
		expect(editor.dirty).toBe(true);
		(editor as { slides: unknown[] }).slides = [{ id: 'edited while saving' }];
		expect(api.acknowledgeSave(snapshot.revision).status).toBe('pending');
		expect(editor.dirty).toBe(true);
		expect(discardRecovery).not.toHaveBeenCalled();
		const latest = await api.getSaveSnapshot();
		expect(api.acknowledgeSave(latest.revision).status).toBe('clean');
		expect(editor.dirty).toBe(false);
		expect(onSavedClean).toHaveBeenCalledOnce();
		expect(discardRecovery).toHaveBeenCalledOnce();
		// A late acknowledgement of the older snapshot changes nothing.
		(editor as { slides: unknown[] }).slides = [{ id: 'edited again' }];
		editor.dirty = true;
		expect(api.acknowledgeSave(snapshot.revision).status).toBe('stale');
		expect(editor.dirty).toBe(true);
	});
});
