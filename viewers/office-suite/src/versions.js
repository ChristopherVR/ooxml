/**
 * Version history. Before a write replaces a document's bytes, the bytes it replaces are kept as
 * a version, with what replaced them ("Saved", "Assistant edits", "Restored"). Versions live on
 * this device beside the profile's library, at most `LIMIT` per document, oldest dropped first.
 */
import { VersionHistorySaveError } from './errors.js';
import { currentProfile } from './profile-state.js';

const LIMIT = 30;
/**
 * Live changes write every few seconds. One version of such writes in this time is kept, or they
 * would soon push out every version the user saved.
 */
const LIVE_INTERVAL = 10 * 60_000;
export const LIVE_REASONS = Object.freeze({ saved: 'AutoSaved', received: 'Changes by others' });
const databases = new Map();

function database() {
	const id = currentProfile().id;
	const name = id === 'default' ? 'ooxml-suite-versions' : `ooxml-suite-versions-${id}`;
	const existing = databases.get(name);
	if (existing) return existing;
	const pending = new Promise((resolve, reject) => {
		const request = indexedDB.open(name, 1);
		request.onupgradeneeded = () =>
			request.result
				.createObjectStore('versions', { keyPath: 'id' })
				.createIndex('documentId', 'documentId');
		request.onsuccess = () => resolve(request.result);
		request.onerror = () => reject(request.error);
	}).catch((error) => {
		databases.delete(name);
		throw error;
	});
	databases.set(name, pending);
	return pending;
}
async function run(mode, action) {
	const db = await database();
	return new Promise((resolve, reject) => {
		const tx = db.transaction('versions', mode);
		const request = action(tx.objectStore('versions'));
		tx.oncomplete = () => resolve(request?.result);
		tx.onabort = tx.onerror = () =>
			reject(tx.error ?? new Error('Version history did not finish.'));
	});
}
const same = (a, b) => a.length === b.length && a.every((byte, i) => byte === b[i]);

export const versions = {
	async list(documentId) {
		const all = await run('readonly', (s) => s.index('documentId').getAll(documentId));
		return (all ?? []).sort((a, b) => b.created - a.created);
	},
	get: (id) => run('readonly', (s) => s.get(id)),
	/** Keeps `doc` as it is now, labelled with what is about to replace it. */
	async keep(doc, reason) {
		if (Object.values(LIVE_REASONS).includes(reason)) {
			const [newest] = await this.list(doc.id);
			if (newest && Date.now() - newest.created < LIVE_INTERVAL) return newest.id;
		}
		const id = crypto.randomUUID();
		await run('readwrite', (s) =>
			s.put({
				id,
				documentId: doc.id,
				name: doc.name,
				revision: doc.revision,
				modified: doc.modified,
				created: Date.now(),
				reason,
				bytes: doc.bytes,
			}),
		);
		const old = (await this.list(doc.id)).slice(LIMIT);
		if (old.length) await run('readwrite', (s) => old.forEach((v) => s.delete(v.id)));
		return id;
	},
};

/**
 * Wraps the document store so every commit that changes a file's bytes keeps the old bytes as a
 * version first. `reason` describes the write; it defaults to an ordinary save.
 */
export function withVersions(store, enabled = () => true) {
	const commit = store.commit.bind(store);
	store.commit = async (changes, reason = 'Saved') => {
		if (enabled())
			for (const { document, expected } of changes) {
				if (!expected) continue; // A new file has no previous version.
				try {
					const current = await store.get(document.id);
					if (current.revision === expected && !same(current.bytes, document.bytes))
						await versions.keep(current, reason);
				} catch (error) {
					throw new VersionHistorySaveError(error);
				}
			}
		return commit(changes);
	};
	return store;
}

/** Load the dialog only when selected; saving continues to use the local history store. */
export async function showVersions(options) {
	const { openVersionHistory } = await import('./version-history-dialog.js').catch((cause) => {
		throw new Error('Office could not load Version history. Reload the workspace and try again.', {
			cause,
		});
	});
	return openVersionHistory({ ...options, versions });
}
