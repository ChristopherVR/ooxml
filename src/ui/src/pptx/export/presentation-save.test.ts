// @vitest-environment jsdom
import type { DocumentStorage } from 'ooxml-core/embedding';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { rememberSaveWarnings } from '../render/compatibility-warning-toasts';
import {
	deliverSavedPresentation,
	isCleanAfterSave,
	presentationSaveMimeType,
	savedPresentationRevision,
} from './presentation-save';

afterEach(() => vi.restoreAllMocks());

describe('deliverSavedPresentation', () => {
	it('hands the bytes to storage.save instead of downloading', async () => {
		const click = vi.spyOn(HTMLAnchorElement.prototype, 'click');
		const save = vi.fn(async () => undefined);
		const storage: DocumentStorage = { save };
		const bytes = new Uint8Array([1, 2]);
		expect(
			await deliverSavedPresentation({
				storage,
				bytes,
				format: 'pptx',
				fileName: 'deck.pptx',
				reason: 'save',
			}),
		).toBe('deck.pptx');
		expect(save).toHaveBeenCalledWith(bytes, {
			fileName: 'deck.pptx',
			mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
			reason: 'save',
		});
		expect(click).not.toHaveBeenCalled();
	});

	it('passes the command as the reason, the format MIME type, and keeps a host rename', async () => {
		const save = vi.fn(async () => ({ fileName: 'final.ppt' }));
		const name = await deliverSavedPresentation({
			storage: { save },
			bytes: new Uint8Array(),
			format: 'ppt',
			fileName: 'deck.ppt',
			reason: 'saveAs',
		});
		expect(name).toBe('final.ppt');
		expect(save.mock.calls[0]![1]).toMatchObject({
			mimeType: 'application/vnd.ms-powerpoint',
			reason: 'saveAs',
		});
	});

	it('rejects when the storage does', async () => {
		await expect(
			deliverSavedPresentation({
				storage: { save: () => Promise.reject(new Error('offline')) },
				bytes: new Uint8Array(),
				format: 'pptx',
				fileName: 'deck.pptx',
				reason: 'save',
			}),
		).rejects.toThrow('offline');
	});

	it('reports what the file lost once it is stored, and not when storing failed', async () => {
		const bytes = new Uint8Array([1]);
		rememberSaveWarnings({}, bytes, [
			{ code: 'SAVE_UNREAD_PART_KEPT', severity: 'warning', scope: 'save' },
		]);
		const notify = vi.fn();
		const input = { bytes, format: 'pptx', fileName: 'deck.pptx', reason: 'save', notify } as const;
		await expect(
			deliverSavedPresentation({
				...input,
				storage: { save: () => Promise.reject(new Error('offline')) },
			}),
		).rejects.toThrow('offline');
		expect(notify).not.toHaveBeenCalled();
		await deliverSavedPresentation({ ...input, storage: { save: async () => undefined } });
		await deliverSavedPresentation({ ...input, storage: { save: async () => undefined } });
		expect(notify.mock.calls.map(([toast]) => toast.code)).toEqual(['SAVE_UNREAD_PART_KEPT']);
	});

	it('downloads when there is no storage', async () => {
		const createObjectURL = vi.fn(() => 'blob:deck');
		const revoke = vi.fn();
		vi.stubGlobal('URL', { createObjectURL, revokeObjectURL: revoke });
		const click = vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
		try {
			await deliverSavedPresentation({
				bytes: new Uint8Array([1]),
				format: 'ppsx',
				fileName: 'deck.ppsx',
				reason: 'saveAs',
			});
			expect(click).toHaveBeenCalledTimes(1);
			const blob = (createObjectURL.mock.calls[0] as unknown as [Blob])[0];
			expect(blob.type).toBe(presentationSaveMimeType('ppsx'));
		} finally {
			vi.unstubAllGlobals();
		}
	});
});

describe('save failure notice', () => {
	it('puts the save-failed toast first, once', async () => {
		const { SAVE_FAILED_TOAST, withSaveFailureToast, saveFailureMessage } =
			await import('./presentation-save');
		const other = { id: 'x', code: 'X', severity: 'info' as const, messageKey: 'k' };
		expect(withSaveFailureToast([other, SAVE_FAILED_TOAST])).toEqual([SAVE_FAILED_TOAST, other]);
		expect(SAVE_FAILED_TOAST.messageKey).toBe('pptx.autosave.saveFailed');
		expect(saveFailureMessage(new Error('offline'))).toBe('Save failed: offline');
	});
});

describe('isCleanAfterSave', () => {
	it('is clean when nothing was edited while the save was in flight', () => {
		const slides = [{ id: 'a' }];
		const templates = new Map();
		const revision = savedPresentationRevision([slides, templates]);
		expect(isCleanAfterSave(revision, [slides, templates])).toBe(true);
	});

	it('stays unsaved when an edit replaced a source during the save', () => {
		const slides = [{ id: 'a' }];
		const templates = new Map();
		const revision = savedPresentationRevision([slides, templates]);
		expect(isCleanAfterSave(revision, [[...slides, { id: 'b' }], templates])).toBe(false);
		expect(isCleanAfterSave(revision, [slides, new Map()])).toBe(false);
	});
});
