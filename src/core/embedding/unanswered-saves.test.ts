// A save may be stored although its answer never arrives. What the user takes back afterwards is
// an edit all the same, whoever wrote on top of the lost save by then.
import { describe, expect, it } from 'vitest';
import {
	createStorageSession,
	storageConflictOf,
	type MergeOverlap,
	type StorageMerger,
	type StorageSessionOptions,
	type VersionedFile,
} from './index';

type Values = Record<string, number>;
const encode = (values: Values) => new TextEncoder().encode(JSON.stringify(values));
const decode = (bytes: Uint8Array) => JSON.parse(new TextDecoder().decode(bytes)) as Values;
/** Three-way over the keys. As with Office files, what it writes has bytes of its own. */
const merge: StorageMerger = ({ base, local, remote, choices }) => {
	const [from, mine, theirs] = [decode(base.bytes), decode(local), decode(remote.bytes)];
	const result: Values = {};
	const overlaps: MergeOverlap[] = [];
	for (const key of new Set([...Object.keys(mine), ...Object.keys(theirs)])) {
		const isMine = mine[key] !== from[key];
		const isBoth = isMine && theirs[key] !== from[key] && mine[key] !== theirs[key];
		if (isBoth && !choices?.[key])
			overlaps.push({ id: key, part: key, kind: 'edited', where: key, place: [] } as never);
		result[key] = ((isBoth ? choices?.[key] === 'mine' : isMine) ? mine : theirs)[key]!;
	}
	return overlaps.length
		? { status: 'unresolved', issues: overlaps.map(({ id }) => id), overlaps }
		: { status: 'merged', bytes: encode({ ...result, merged: Math.random() }) };
};

function open(options: StorageSessionOptions<VersionedFile & { revision: number }> = {}) {
	const file: VersionedFile & { revision: number } = {
		name: 'Plan.xlsx',
		kind: 'xlsx',
		revision: 1,
	};
	let current = { file, bytes: encode({ a: 0, b: 0 }) };
	let answers: ('lost' | 'refused')[] = [];
	const stale = new Error('stale');
	const session = createStorageSession(
		{
			isConflict: (error) => error === stale,
			sameContent: (x, y) => x.revision === y.revision,
			latest: async () => structuredClone(current.file),
			read: async () => structuredClone(current),
			watch: () => () => {},
			async save(known, bytes) {
				const answer = answers.shift();
				if (answer === 'refused') throw new Error('unreachable');
				if (known.revision !== current.file.revision) throw stale;
				current = { file: { ...known, revision: known.revision + 1 }, bytes: bytes.slice() };
				if (answer === 'lost') throw new Error('no answer');
				return structuredClone(current.file);
			},
		},
		structuredClone(current),
		{ merge, live: true, ...options },
	);
	return {
		session,
		save: (values: Values) => session.save(encode(values)),
		answer: (...next: typeof answers) => (answers = next),
		stored() {
			const { merged: _merged, ...values } = decode(current.bytes);
			return values;
		},
		theirs(values: Values) {
			const bytes = encode({ ...decode(current.bytes), ...values });
			current = { file: { ...current.file, revision: current.file.revision + 1 }, bytes };
		},
	};
}

describe('a save whose answer was lost', () => {
	it('is recognized, so taking the edit back is stored', async () => {
		const { save, answer, stored } = open();
		answer('lost');
		await expect(save({ a: 1, b: 0 })).rejects.toThrow('no answer');
		await save({ a: 0, b: 0 });
		expect(stored()).toEqual({ a: 0, b: 0 });
	});

	it('is recognized when it was a combined version', async () => {
		const { save, answer, stored, theirs } = open();
		theirs({ b: 2 });
		answer('refused');
		await expect(save({ a: 1, b: 0 })).rejects.toThrow();
		answer(undefined as never, 'lost');
		await expect(save({ a: 1, b: 0 })).rejects.toThrow('no answer');
		expect(stored()).toEqual({ a: 1, b: 2 });
		await save({ a: 0, b: 0 });
		expect(stored()).toEqual({ a: 0, b: 2 });
	});

	it('is recognized after more failures', async () => {
		const { save, answer, stored } = open();
		answer('lost', 'refused', 'refused');
		for (const a of [1, 2, 3]) await expect(save({ a, b: 0 })).rejects.toThrow();
		await save({ a: 0, b: 0 });
		expect(stored()).toEqual({ a: 0, b: 0 });
	});

	it('counts although somebody else has written on top of it', async () => {
		const { save, answer, stored, theirs } = open();
		answer('lost');
		await expect(save({ a: 1, b: 0 })).rejects.toThrow();
		theirs({ b: 2 });
		await save({ a: 0, b: 0 });
		expect(stored()).toEqual({ a: 0, b: 2 });
	});

	it('changes nothing about the edits of others when it was not stored', async () => {
		const { save, answer, stored, theirs } = open();
		answer('refused');
		await expect(save({ a: 1, b: 0 })).rejects.toThrow();
		theirs({ b: 2 });
		await save({ a: 0, b: 0 });
		expect(stored()).toEqual({ a: 0, b: 2 });
	});

	it('is known to live changes too, with and without unsaved edits', async () => {
		const { session, save, answer, theirs } = open();
		answer('lost');
		await expect(save({ a: 1, b: 0 })).rejects.toThrow();
		await expect(session.storage.live!.pull(encode({ a: 1, b: 0 }))).resolves.toBeUndefined();
		theirs({ b: 2 });
		const version = await session.storage.live!.pull(encode({ a: 0, b: 0 }));
		expect(decode(version!.bytes)).toMatchObject({ a: 0, b: 2 });
		expect(version!.hasUnsaved).toBe(true);
	});

	it('can be from an earlier visit', async () => {
		const { save, stored, theirs } = open({ unanswered: encode({ a: 1, b: 0 }) });
		theirs({ a: 1 });
		await save({ a: 0, b: 0 });
		expect(stored()).toEqual({ a: 0, b: 0 });
	});

	it('shows the real versions where it conflicts with somebody else', async () => {
		const { save, answer, theirs } = open();
		answer('lost');
		await expect(save({ a: 1, b: 0 })).rejects.toThrow();
		theirs({ a: 7 });
		const conflict = storageConflictOf(await save({ a: 0, b: 5 }).catch((error) => error))!;
		expect(conflict.overlaps?.map(({ id }) => id)).toEqual(['a']);
		expect(decode(conflict.base.bytes)).toEqual({ a: 0, b: 0 });
		expect(decode(conflict.remote.bytes)).toEqual({ a: 7, b: 0 });
	});
});
