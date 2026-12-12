import { IDBFactory, IDBKeyRange } from 'fake-indexeddb';
import { afterAll, beforeAll, describe, it, expect, vi } from 'vitest';
import { SuiteDocumentStore, suiteFileKind } from './document-store';
import type { SuiteCloudSource, SuiteDocument, SuiteFileKind } from './document-store';

// A fake IndexedDB for this file only: Vitest shares workers between files, and a global left
// behind makes another file's "no IndexedDB" case see one.
beforeAll(() => {
	vi.stubGlobal('indexedDB', new IDBFactory());
	vi.stubGlobal('IDBKeyRange', IDBKeyRange);
});
afterAll(() => vi.unstubAllGlobals());

it('keeps recovery separate for same-name files and invalidates copies on a revision change', async () => {
	const store = new SuiteDocumentStore(`recovery-${crypto.randomUUID()}`);
	const first = await store.create('Same.docx', new Uint8Array([1]));
	const second = await store.create('Same.docx', new Uint8Array([2]));
	const firstRecovery = store.recovery(first.id, () => first.revision);
	const secondRecovery = store.recovery(second.id, () => second.revision);
	const snapshot = { id: first.name, bytes: new Uint8Array([3]), savedAt: Date.now() };
	await firstRecovery.writeRecovery(snapshot);
	await expect(firstRecovery.readRecovery(first.name)).resolves.toEqual(snapshot);
	await expect(secondRecovery.readRecovery(second.name)).resolves.toBeUndefined();
	await expect(store.get(first.id)).resolves.toEqual(first);
	await store.commit([{ document: { ...first, revision: 2 }, expected: 1 }]);
	// A writer still on the old revision is refused.
	await firstRecovery.writeRecovery({ ...snapshot, bytes: new Uint8Array([4]) });
	await expect(firstRecovery.readRecovery(first.name)).resolves.toBeUndefined();
	// A commit keeps the older snapshot, but it can only be recovered as a copy.
	const current = store.recovery(first.id, () => 2);
	await expect(current.readRecovery(first.name)).resolves.toEqual({
		...snapshot,
		requiresCopy: true,
	});
	await current.writeRecovery(snapshot);
	await expect(current.readRecovery(first.name)).resolves.toEqual(snapshot);
	await store.remove(first.id, 2);
	await expect(current.readRecovery(first.name)).resolves.toBeUndefined();
});

for (const kind of ['docx', 'xlsx', 'pptx', 'vsdx'] as SuiteFileKind[]) {
	it(`${kind} derives pending cloud state for direct writes and clears it only with an acknowledged baseline`, async () => {
		const store = new SuiteDocumentStore(`cloud-${crypto.randomUUID()}`);
		const baseline = new Uint8Array([1]);
		const source: SuiteCloudSource = {
			file: {
				driveId: 'drive',
				itemId: 'item',
				name: `File.${kind}`,
				kind,
				eTag: 'v1',
				access: 'write',
			},
			baseline,
			pending: false,
		};
		const doc = await store.create(`File.${kind}`, baseline, { cloud: source });
		const edited = { ...doc, bytes: new Uint8Array([2]), revision: 2 };
		await store.commit([{ document: edited, expected: 1 }]);
		expect((await store.get(doc.id)).cloud?.pending).toBe(true);
		await store.commit([
			{
				document: {
					...edited,
					revision: 3,
					cloud: { ...source, file: { ...source.file, eTag: 'v2' }, baseline: edited.bytes },
				},
				expected: 2,
			},
		]);
		expect((await store.get(doc.id)).cloud?.pending).toBe(false);
	});
}

it('does not persist cloud capabilities or allow direct edits of read-only connected files', async () => {
	const store = new SuiteDocumentStore(`safe-cloud-${crypto.randomUUID()}`);
	const source = {
		file: {
			driveId: 'drive',
			itemId: 'item',
			name: 'File.docx',
			kind: 'docx',
			eTag: 'v1',
			access: 'read',
			webUrl: 'secret-link',
			accessToken: 'secret',
		},
		baseline: new Uint8Array([1]),
		pending: false,
	} as SuiteCloudSource;
	const doc = await store.create('File.docx', source.baseline, { cloud: source });
	expect(JSON.stringify((await store.get(doc.id)).cloud)).not.toContain('secret');
	await expect(
		store.commit([{ document: { ...doc, bytes: new Uint8Array([2]), revision: 2 }, expected: 1 }]),
	).rejects.toThrow('read-only');
	expect(Array.from((await store.get(doc.id)).bytes)).toEqual([1]);
});

describe('suite document identity', () => {
	it('retains safe custom provider metadata across store instances and direct commits', async () => {
		const name = `custom-${crypto.randomUUID()}`;
		const store = new SuiteDocumentStore(name);
		const cloud: SuiteCloudSource = {
			providerId: 'company/account-1',
			providerLabel: 'Company Files',
			file: {
				key: 'report',
				revision: 9,
				name: 'File.docx',
				kind: 'docx',
				access: 'write',
				webUrl: 'private-link',
				accessToken: 'secret',
			},
			baseline: new Uint8Array([1]),
			pending: false,
		};
		const doc = await store.create('File.docx', cloud.baseline, { cloud });
		await store.commit([
			{ document: { ...doc, bytes: new Uint8Array([2]), revision: 2 }, expected: 1 },
		]);
		const restored = await new SuiteDocumentStore(name).get(doc.id);
		expect(restored.cloud?.providerId).toBe(cloud.providerId);
		expect(restored.cloud?.providerLabel).toBe(cloud.providerLabel);
		expect(restored.cloud?.file.key).toBe('report');
		expect(restored.cloud?.file.revision).toBe(9);
		expect(restored.cloud?.pending).toBe(true);
		expect(JSON.stringify(restored.cloud)).not.toMatch(/private-link|secret/u);
	});
	it('persists the same id across store instances and rejects stale writes', async () => {
		const name = `suite-${crypto.randomUUID()}`;
		const first = new SuiteDocumentStore(name),
			second = new SuiteDocumentStore(name);
		const doc = await first.create('brief.docx', new Uint8Array([1]));
		const edited = { ...doc, bytes: new Uint8Array([2]), revision: 2 };
		await first.commit([{ document: edited, expected: 1 }]);
		expect(Array.from((await second.get(doc.id)).bytes)).toEqual([2]);
		await expect(
			second.commit([{ document: { ...edited, bytes: new Uint8Array([3]) }, expected: 1 }]),
		).rejects.toThrow('changed');
		expect(Array.from((await first.get(doc.id)).bytes)).toEqual([2]);
	});
	it('rolls back the entire child/parent write if either revision is stale', async () => {
		const store = new SuiteDocumentStore(`suite-${crypto.randomUUID()}`);
		const parent = await store.create('report.docx', new Uint8Array([1]));
		const child = await store.create('chart.xlsx', new Uint8Array([2]), {
			parent: { id: parent.id, path: 'word/embeddings/chart.xlsx', revision: 1 },
		});
		await expect(
			store.commit([
				{ document: { ...child, revision: 2 }, expected: 1 },
				{ document: { ...parent, revision: 3 }, expected: 2 },
			]),
		).rejects.toThrow();
		expect((await store.get(child.id)).revision).toBe(1);
	});
	it('routes only supported native file types', () => {
		expect(suiteFileKind('Budget.XLSX')).toBe('xlsx');
		expect(suiteFileKind('Tools.XLAM')).toBe('xlsx');
		expect(suiteFileKind('Budget.xltm')).toBe('xlsx');
		expect(suiteFileKind('Budget.xltx')).toBe('xlsx');
		expect(() => suiteFileKind('legacy.doc')).toThrow();
	});
});

it('removes a parent with cached descendants and restores the same identities', async () => {
	const store = new SuiteDocumentStore(`remove-${crypto.randomUUID()}`);
	const parent = await store.create('parent.docx', new Uint8Array([1]));
	const child = await store.create('child.xlsx', new Uint8Array([2]), {
		parent: { id: parent.id, path: 'embedding', revision: 1 },
	});
	const other = await store.create('keep.docx', new Uint8Array([3]));
	await expect(store.remove(parent.id, 2)).rejects.toThrow('changed');
	expect((await store.list()).length).toBe(3);
	const removed = await store.remove(parent.id, 1);
	expect(removed.map((d) => d.id).sort()).toEqual([parent.id, child.id].sort());
	expect((await store.list()).map((d) => d.id)).toEqual([other.id]);
	await expect(store.get(child.id)).rejects.toThrow('not found');
	await store.commit(removed.map((document) => ({ document, expected: 0 })));
	expect((await store.get(child.id)).parent?.id).toBe(parent.id);
});

describe('connected document index', () => {
	const cloud = (itemId: string): SuiteCloudSource => ({
		file: { driveId: 'drive', itemId, name: 'F.docx', kind: 'docx', eTag: 'v1', access: 'write' },
		baseline: new Uint8Array([1]),
		pending: false,
	});
	it('lists connected documents without bytes and follows commit and remove', async () => {
		const store = new SuiteDocumentStore(`index-${crypto.randomUUID()}`);
		const local = await store.create('local.docx', new Uint8Array([9]));
		const a = await store.create('F.docx', new Uint8Array([1]), { cloud: cloud('a') });
		const b = await store.create('F.docx', new Uint8Array([1]), { cloud: cloud('b') });
		let listed = await store.listCloud();
		expect(listed.map((d) => d.id).sort()).toEqual([a.id, b.id].sort());
		expect(JSON.stringify(listed)).not.toContain('baseline');
		expect(listed.find((d) => d.id === a.id)?.cloud.file.itemId).toBe('a');
		await store.commit([
			{ document: { ...a, bytes: new Uint8Array([2]), revision: 2 }, expected: 1 },
		]);
		expect((await store.listCloud()).find((d) => d.id === a.id)).toMatchObject({
			revision: 2,
			cloud: { pending: true },
		});
		await store.remove(b.id, 1);
		listed = await store.listCloud();
		expect(listed.map((d) => d.id)).toEqual([a.id]);
		expect(listed.some((d) => d.id === local.id)).toBe(false);
	});
});

describe('library index', () => {
	it('lists the library without bytes and follows create, commit and remove', async () => {
		const store = new SuiteDocumentStore(`info-${crypto.randomUUID()}`);
		const parent = await store.create('parent.docx', new Uint8Array([1, 2, 3]), {
			sourceUrl: 'https://example.invalid/parent.docx',
		});
		const child = await store.create('child.xlsx', new Uint8Array([4]), {
			parent: { id: parent.id, path: 'embedding', revision: 1 },
		});
		let listed = await store.listInfo();
		expect(listed.map((d) => d.id).sort()).toEqual([parent.id, child.id].sort());
		expect(listed.some((d) => 'bytes' in d)).toBe(false);
		expect(listed.find((d) => d.id === parent.id)).toMatchObject({
			name: 'parent.docx',
			kind: 'docx',
			revision: 1,
			size: 3,
			sourceUrl: 'https://example.invalid/parent.docx',
		});
		await store.commit([
			{
				document: { ...parent, name: 'renamed.docx', bytes: new Uint8Array(5), revision: 2 },
				expected: 1,
			},
		]);
		expect((await store.listInfo()).find((d) => d.id === parent.id)).toMatchObject({
			name: 'renamed.docx',
			revision: 2,
			size: 5,
		});
		const removed = await store.remove(parent.id, 2);
		expect(removed.map((d) => d.id).sort()).toEqual([parent.id, child.id].sort());
		expect(Array.from(removed.find((d) => d.id === child.id)!.bytes)).toEqual([4]);
		expect(await store.listInfo()).toEqual([]);
		await store.commit(removed.map((document) => ({ document, expected: 0 })));
		listed = await store.listInfo();
		expect(listed.find((d) => d.id === child.id)?.parent?.id).toBe(parent.id);
	});
	it('keeps the connected source without its baseline', async () => {
		const store = new SuiteDocumentStore(`info-cloud-${crypto.randomUUID()}`);
		const cloud: SuiteCloudSource = {
			file: { driveId: 'd', itemId: 'i', name: 'F.docx', kind: 'docx', access: 'write' },
			baseline: new Uint8Array([1]),
			pending: false,
		};
		await store.create('F.docx', cloud.baseline, { cloud });
		const [info] = await store.listInfo();
		expect(info?.cloud).toMatchObject({ file: { itemId: 'i' }, pending: false });
		expect(JSON.stringify(info)).not.toContain('baseline');
	});

	/** A library written by an earlier version of the store, without the newer indexes. */
	async function legacyLibrary(name: string, version: 1 | 2, docs: SuiteDocument[]) {
		const db = await new Promise<IDBDatabase>((resolve, reject) => {
			const request = indexedDB.open(name, version);
			request.onupgradeneeded = () => {
				request.result.createObjectStore('documents', { keyPath: 'id' });
				if (version === 2) request.result.createObjectStore('cloud', { keyPath: 'id' });
			};
			request.onsuccess = () => resolve(request.result);
			request.onerror = () => reject(request.error);
		});
		await new Promise<void>((resolve, reject) => {
			const tx = db.transaction('documents', 'readwrite');
			for (const doc of docs) tx.objectStore('documents').put(doc);
			tx.oncomplete = () => resolve();
			tx.onerror = () => reject(tx.error);
		});
		db.close();
	}
	const legacy = (id: string, extra: Partial<SuiteDocument> = {}): SuiteDocument => ({
		id,
		name: `${id}.docx`,
		kind: 'docx',
		bytes: new Uint8Array(id.length),
		revision: 3,
		modified: 1700000000000,
		...extra,
	});

	for (const version of [1, 2] as const)
		it(`migrates a version ${version} library without losing a document`, async () => {
			const name = `legacy-${version}-${crypto.randomUUID()}`;
			const cloud: SuiteCloudSource = {
				file: { driveId: 'd', itemId: 'x', name: 'cloud.docx', kind: 'docx', access: 'write' },
				baseline: new Uint8Array(5),
				pending: false,
			};
			const docs = [
				legacy('a'),
				legacy('bb', { parent: { id: 'a', path: 'word/embeddings/x.docx', revision: 3 } }),
				legacy('cloud', { cloud }),
			];
			await legacyLibrary(name, version, docs);
			const store = new SuiteDocumentStore(name);
			const listed = await store.listInfo();
			expect(listed.map((d) => [d.id, d.size, d.revision]).sort()).toEqual([
				['a', 1, 3],
				['bb', 2, 3],
				['cloud', 5, 3],
			]);
			expect(listed.find((d) => d.id === 'bb')?.parent?.id).toBe('a');
			// The index also answers for the connected documents (version 2 kept them in `cloud`).
			expect((await store.listCloud()).map((d) => d.id)).toEqual(['cloud']);
			for (const doc of docs) expect(await store.get(doc.id)).toEqual(doc);
			// A second open of the migrated library changes nothing.
			expect((await new SuiteDocumentStore(name).listInfo()).length).toBe(3);
		});
});
