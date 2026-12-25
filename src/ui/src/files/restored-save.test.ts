// The save of a restored recovery copy, without an editor: one letter stands for a document.
import { describe, expect, it, vi } from 'vitest';
import {
	storageConflictOf,
	type DocumentSaveMeta,
	type DocumentStorage,
	type StorageMerger,
} from 'ooxml-core/embedding';
import { restoredStorage, type RestoredCopy } from './restored-save';

const bytes = (text: string) => new TextEncoder().encode(text);
const text = (value: Uint8Array) => new TextDecoder().decode(value);

function setup({ base, live = true }: { base?: string; live?: boolean } = {}) {
	const saved: string[] = [];
	const merge = vi.fn<StorageMerger>(async (input) => ({
		status: 'merged',
		bytes: bytes(
			`${text(input.base.bytes)}+${text(input.local)}+${text(input.remote.bytes)}${input.choices ? ' chosen' : ''}`,
		),
	}));
	const storage: DocumentStorage = {
		save: async (value) => void saved.push(text(value)),
		...(live ? { live: { watch: () => () => {}, pull: async () => undefined } } : {}),
	};
	const copy: RestoredCopy = {
		base: base === undefined ? undefined : bytes(base),
		file: bytes('file'),
	};
	const save = (meta: Partial<DocumentSaveMeta> = {}) =>
		restoredStorage(storage, copy).save(bytes('mine'), {
			fileName: 'Plan.docx',
			mimeType: '',
			reason: 'save',
			merge,
			...meta,
		});
	/** The file that the open document still has to be combined with. */
	const isBehind = () => copy.file && text(copy.file);
	return { saved, merge, storage, isBehind, save };
}

describe('saving a restored recovery copy', () => {
	it('stores it as it is when the file is the one it was made from', async () => {
		const at = setup({ base: 'file' });
		await at.save();
		expect(at.saved).toEqual(['mine']);
		expect(at.merge).not.toHaveBeenCalled();
		expect(at.isBehind()).toBeUndefined();
	});

	it('combines it with a newer file, and needs that until it is shown', async () => {
		const at = setup({ base: 'old' });
		const result = await at.save();
		expect(at.saved).toEqual(['old+mine+file']);
		expect(text(result!.stored!.bytes)).toBe('old+mine+file');
		expect(at.isBehind()).toBe('old+mine+file');
		result!.stored!.shown();
		expect(at.isBehind()).toBeUndefined();
	});

	it('goes on from what the storage made of it', async () => {
		const at = setup({ base: 'old' });
		const shown = vi.fn();
		at.storage.save = async () => ({
			stored: { bytes: bytes('all'), fileName: 'Plan.docx', shown },
		});
		const result = await at.save();
		expect(at.isBehind()).toBe('all');
		result!.stored!.shown();
		expect(shown).toHaveBeenCalledOnce();
	});

	it('is a conflict where the versions do not go together, and stores nothing', async () => {
		const at = setup({ base: 'old' });
		at.merge.mockResolvedValueOnce({ status: 'unresolved', issues: ['no'] });
		const error = await at.save().catch((reason: unknown) => reason);
		expect(storageConflictOf(error)).toMatchObject({ local: bytes('mine'), issues: ['no'] });
		at.merge.mockRejectedValueOnce(new Error('broken'));
		await expect(at.save()).rejects.toMatchObject({ conflict: { issues: ['merge-failed'] } });
		expect([at.saved, at.isBehind()]).toEqual([[], 'file']);
		await at.save({ choices: { a: 'mine' } });
		expect(at.saved).toEqual(['old+mine+file chosen']);
	});

	it.each([
		['mine', 'mine'],
		['theirs', 'file'],
	] as const)(
		'asks which file to keep when it is not known what it was made from: %s',
		async (side, kept) => {
			const at = setup();
			const error = await at.save().catch((reason: unknown) => reason);
			const { overlaps } = storageConflictOf(error)!;
			expect(overlaps).toHaveLength(1);
			expect(at.saved).toEqual([]);
			await at.save({ choices: { [overlaps![0]!.id]: side } });
			expect(at.saved).toEqual([kept]);
		},
	);

	it('leaves it to a host without live changes to say that its copy is out of date', async () => {
		const at = setup({ live: false });
		await at.save();
		expect(at.saved).toEqual(['mine']);
	});

	it('writes a copy as it is, and still knows it for restored after a separate one', async () => {
		const at = setup({ base: 'old' });
		await at.save({ reason: 'saveAs', keepOriginal: true });
		expect(at.isBehind()).toBe('file');
		await at.save({ reason: 'saveAs' });
		expect(at.saved).toEqual(['mine', 'mine']);
		expect(at.isBehind()).toBeUndefined();
	});

	it('stays restored when the storage refuses', async () => {
		const at = setup({ base: 'old' });
		at.storage.save = async () => Promise.reject(new Error('offline'));
		await expect(at.save()).rejects.toThrow('offline');
		expect(at.isBehind()).toBe('file');
	});
});
