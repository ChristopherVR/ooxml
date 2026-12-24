// What an editor sees of a save that met somebody else's edits: its own merger, choices for
// overlaps, the stored version it does not show yet, and giving up its own edits.
import { describe, expect, it, vi } from 'vitest';
import { documentSaveMeta } from './storage';
import type { DocumentSaveMeta, DocumentSaveResult } from './storage';
import { createLazyMerger } from './storage-merge';
import { createStorageSession } from './storage-session';
import { storageConflictOf, StorageConflictError } from './versioned-storage';
import type { MergeChoices, StorageMerger, VersionedStorageProvider } from './versioned-storage';

const bytes = (value: string) => new TextEncoder().encode(value);
const text = (value: Uint8Array) => new TextDecoder().decode(value);
interface File {
	name: string;
	kind: string;
	revision: number;
}

/** Documents here are words; the merge keeps every word one side added and drops removed ones. */
const words = (value: Uint8Array) => text(value).split(' ').filter(Boolean);
const merger = (): StorageMerger & ReturnType<typeof vi.fn> =>
	vi.fn<StorageMerger>(({ base, local, remote }) => {
		const [old, mine, theirs] = [base.bytes, local, remote.bytes].map(words) as [
			string[],
			string[],
			string[],
		];
		const kept = theirs.filter((word) => mine.includes(word) || !old.includes(word));
		const added = mine.filter((word) => !old.includes(word) && !kept.includes(word));
		return { status: 'merged', bytes: bytes([...kept, ...added].join(' ')) };
	});

function setup(merge?: StorageMerger<File> | false) {
	let current = { file: { name: 'Report.docx', kind: 'docx', revision: 1 }, bytes: bytes('base') };
	const stale = new Error('stale');
	const provider: VersionedStorageProvider<File> = {
		read: vi.fn(async () => structuredClone(current)),
		save: vi.fn(async (file, data) => {
			if (file.revision !== current.file.revision) throw stale;
			current = { file: { ...file, revision: file.revision + 1 }, bytes: data.slice() };
			return structuredClone(current.file);
		}),
		isConflict: (error) => error === stale,
	};
	const session = createStorageSession(
		provider,
		structuredClone(current),
		merge === undefined ? {} : { merge },
	);
	return {
		session,
		provider,
		remote(value: string) {
			current = {
				file: { ...current.file, revision: current.file.revision + 1 },
				bytes: bytes(value),
			};
		},
		stored: () => text(current.bytes),
		save: (value: string, more: Partial<DocumentSaveMeta> = {}) =>
			session.storage.save(bytes(value), {
				...documentSaveMeta('Report.docx'),
				...more,
			}) as Promise<DocumentSaveResult>,
	};
}

describe('the merger an editor brings', () => {
	it('combines when the host configured none', async () => {
		const drive = setup();
		drive.remote('base theirs');
		await drive.save('base mine', { merge: merger() });
		expect(drive.stored()).toBe('base theirs mine');
	});
	it('gives way to the merger of the host', async () => {
		const own = vi.fn(() => ({ status: 'merged' as const, bytes: bytes('host') }));
		const editor = merger();
		const drive = setup(own);
		drive.remote('base theirs');
		await drive.save('base mine', { merge: editor });
		expect(drive.stored()).toBe('host');
		expect(editor).not.toHaveBeenCalled();
	});
	it('is not used when the host turned merging off', async () => {
		const editor = merger();
		const drive = setup(false);
		drive.remote('base theirs');
		await expect(drive.save('base mine', { merge: editor })).rejects.toBeInstanceOf(
			StorageConflictError,
		);
		expect(editor).not.toHaveBeenCalled();
		expect(drive.stored()).toBe('base theirs');
	});
	it('never writes over others when a later save brings no merger', async () => {
		const drive = setup();
		drive.remote('base theirs');
		await drive.save('base mine', { merge: merger() });
		await expect(drive.save('base mine more')).rejects.toBeInstanceOf(StorageConflictError);
		expect(drive.stored()).toBe('base theirs mine');
	});
});

describe('the stored version', () => {
	it('is reported only when it differs from what the editor saved', async () => {
		const drive = setup();
		expect(await drive.save('base mine', { merge: merger() })).toEqual({ fileName: 'Report.docx' });
		drive.remote('base mine theirs');
		const { stored } = await drive.save('base mine more', { merge: merger() });
		expect(stored!.fileName).toBe('Report.docx');
		expect(text(stored!.bytes)).toBe('base mine theirs more');
	});
	it('is what the next save edits, once shown', async () => {
		const drive = setup();
		drive.remote('base theirs');
		const { stored } = await drive.save('base mine', { merge: merger() });
		stored!.shown();
		const merge = merger();
		// The user removed the other author's word: that is an edit now, not a word they lack.
		await drive.save('base mine', { merge });
		expect(merge).not.toHaveBeenCalled();
		expect(drive.stored()).toBe('base mine');
	});
	it('stays when it is not shown because the user edited on', async () => {
		const drive = setup();
		drive.remote('base theirs');
		await drive.save('base mine', { merge: merger() });
		await drive.save('base mine more', { merge: merger() });
		expect(drive.stored()).toBe('base theirs mine more');
	});
	it('does not disturb a save that was already on its way when it is shown', async () => {
		const drive = setup();
		drive.remote('base theirs');
		const { stored } = await drive.save('base mine', { merge: merger() });
		const pending = drive.save('base mine more', { merge: merger() });
		stored!.shown();
		await pending;
		expect(drive.stored()).toBe('base theirs mine more');
		// The editor shows the first combined version: what the pending save added is newer than it.
		await drive.save('base theirs mine last', { merge: merger() });
		expect(words(bytes(drive.stored())).sort()).toEqual(['base', 'last', 'mine', 'more', 'theirs']);
	});
	it('can be read again to give up the edits, which counts only once it is shown', async () => {
		const drive = setup();
		drive.remote('base theirs');
		await expect(drive.save('base mine')).rejects.toBeInstanceOf(StorageConflictError);
		const latest = await drive.session.storage.reload!();
		expect(text(latest.bytes)).toBe('base theirs');
		// Not shown (the load failed, say): the next save still meets the newer version.
		await expect(drive.save('base mine')).rejects.toBeInstanceOf(StorageConflictError);
		expect(drive.stored()).toBe('base theirs');
		latest.shown();
		await drive.save('base theirs again');
		expect(drive.stored()).toBe('base theirs again');
	});
});

describe('choices through DocumentStorage', () => {
	it('saves again with the chosen versions', async () => {
		const asked: (MergeChoices | undefined)[] = [];
		const merge: StorageMerger = ({ choices }) => {
			asked.push(choices);
			return choices
				? { status: 'merged', bytes: bytes('chosen') }
				: {
						status: 'unresolved',
						issues: ['overlap'],
						overlaps: [
							{
								id: 'one',
								part: 'word/document.xml',
								kind: 'edited',
								where: 'Paragraph 1',
								place: [{ kind: 'paragraph', number: 1 }],
								base: null,
								mine: null,
								theirs: null,
							},
						],
					};
		};
		const drive = setup();
		drive.remote('theirs');
		const error = await drive.save('mine', { merge }).catch((cause: unknown) => cause);
		expect(storageConflictOf(error)?.overlaps).toHaveLength(1);
		await drive.save('mine', { merge, choices: { one: 'mine' } });
		expect(asked).toEqual([undefined, { one: 'mine' }]);
		expect(drive.stored()).toBe('chosen');
	});
});

describe('storageConflictOf', () => {
	const file = { file: { name: 'a.docx', kind: 'docx' }, bytes: bytes('a') };
	it('recognises any error that carries the three versions', () => {
		const conflict = { base: file, local: bytes('b'), remote: file };
		expect(storageConflictOf(Object.assign(new Error('host'), { conflict }))).toBe(conflict);
	});
	it.each([undefined, null, 'text', new Error('offline'), { conflict: { base: file } }])(
		'finds none in %s',
		(error) => expect(storageConflictOf(error)).toBeUndefined(),
	);
});

describe('createLazyMerger', () => {
	it('loads the format merger on first use and hands over the three versions', async () => {
		const merge = vi.fn(async () => ({ status: 'merged' as const, bytes: bytes('m') }));
		const load = vi.fn(async () => merge);
		const lazy = createLazyMerger(load);
		expect(load).not.toHaveBeenCalled();
		const file = { name: 'a.docx', kind: 'docx' };
		const input = {
			kind: 'docx',
			base: { file, bytes: bytes('b') },
			local: bytes('l'),
			remote: { file, bytes: bytes('r') },
		};
		await lazy({ ...input, choices: { one: 'mine' } });
		expect(merge).toHaveBeenCalledWith(bytes('b'), bytes('l'), bytes('r'), {
			choices: { one: 'mine' },
		});
		const cancelled = AbortSignal.abort(new Error('cancelled'));
		await expect(async () => lazy({ ...input, signal: cancelled })).rejects.toThrow('cancelled');
		expect(merge).toHaveBeenCalledOnce();
	});
});
