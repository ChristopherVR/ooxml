import { documentSaveReason } from './storage';
import type { DocumentLiveEvent, DocumentLiveSource, DocumentLiveVersion } from './storage';
import type { SentSave } from './unanswered-saves';
import type {
	StorageConflict,
	StorageMerger,
	StoredDocument,
	VersionedFile,
	VersionedStorageProvider,
} from './versioned-storage';

/** What the live source needs of the session it belongs to. */
export interface LiveSession<F extends VersionedFile> {
	client: VersionedStorageProvider<F>;
	/** Runs after the session's earlier requests, so no save is under way. */
	enqueue<T>(run: () => Promise<T>): Promise<T>;
	clone(value: StoredDocument<F>): StoredDocument<F>;
	equal(a: Uint8Array, b: Uint8Array): boolean;
	/** The stored version the next save builds on, and what the editor had when it was stored. */
	state(): {
		base: StoredDocument<F>;
		acknowledged: Uint8Array;
		/** Saves without an answer: a newer version may have one of them, and more. */
		sent: readonly SentSave[];
	};
	/** Only the revision moved. */
	refresh(file: F): void;
	/** `next` is what the editor's content is based on from now on. */
	adopt(next: StoredDocument<F>): void;
	/** Takes `remote` as the base when it is a save of this session that was never answered. */
	recall(remote: StoredDocument<F>): boolean;
	merge(
		value: StorageConflict<F>,
		merge: StorageMerger | undefined,
		signal: AbortSignal | undefined,
	): Promise<Uint8Array>;
	conflictError(value: StorageConflict<F>): Error;
}

/**
 * The changes others make to the file of a session. Reading them never writes the file. The caller
 * runs `pull` in turn with the session's other requests (see `lazyLiveSource`).
 */
export function createLiveSource<F extends VersionedFile>(
	session: LiveSession<F>,
): DocumentLiveSource {
	const { client, enqueue, clone, equal } = session;
	/** The last version read, so asking again while the user types does not download it again. */
	let latest: StoredDocument<F> | undefined;

	const isSame = (known: F, current: F) =>
		client.sameContent!(known, current) || JSON.stringify(known) === JSON.stringify(current);

	/** The newest version, from what is already here when its content did not change. */
	async function newest(signal: AbortSignal | undefined): Promise<StoredDocument<F>> {
		const options = signal ? { signal } : {};
		const { base } = session.state();
		const current = await client.latest!(base.file, options);
		for (const known of [latest, base])
			if (known && isSame(known.file, current)) return { file: current, bytes: known.bytes };
		return (latest = await client.read(base.file, options));
	}

	async function pull(
		bytes: Uint8Array | undefined,
		{ merge, signal }: { merge?: StorageMerger; signal?: AbortSignal } = {},
	): Promise<DocumentLiveVersion | undefined> {
		const remote = clone(await newest(signal));
		signal?.throwIfAborted();
		session.recall(remote);
		const { base, acknowledged, sent } = session.state();
		const local = bytes ?? acknowledged;
		const conflict: StorageConflict<F> = {
			base: { file: base.file, bytes: acknowledged },
			local,
			remote,
		};
		if (
			remote.file.kind !== base.file.kind ||
			documentSaveReason(base.file.name, remote.file.name) === 'saveAs'
		)
			throw session.conflictError({ ...conflict, issues: ['file-format-changed'] });
		if (equal(acknowledged, remote.bytes)) {
			// The editor has all of it. A save only needs the new revision.
			if (equal(base.bytes, remote.bytes)) session.refresh(remote.file);
			return undefined;
		}
		const combined =
			(equal(local, acknowledged) && !sent.length) || equal(local, remote.bytes)
				? remote.bytes.slice()
				: await session.merge(conflict, merge, signal);
		return {
			bytes: combined,
			fileName: remote.file.name,
			hasUnsaved: !equal(combined, remote.bytes),
			shown: () =>
				void enqueue(async () => {
					// A save that finished meanwhile knows more than this version. It stored the same edits:
					// an editor never shows a version after an edit that is not in it.
					if (session.state().base === base) session.adopt(remote);
				}),
		};
	}

	return {
		watch(listener) {
			let isStopped = false;
			/** What was told last: a listener that cannot take it now asks again by itself. */
			let told = '';
			const tell = (event: DocumentLiveEvent) => {
				if (!isStopped) listener(event);
			};
			const stop = client.watch!(session.state().base.file, {
				check: () =>
					enqueue(async () => {
						if (isStopped) return;
						const { base, acknowledged } = session.state();
						const current = await client.latest!(base.file);
						const isShown = equal(acknowledged, base.bytes);
						if (isShown && isSame(base.file, current)) return;
						const news = JSON.stringify([current, isShown]);
						if (news === told) return;
						told = news;
						tell({ type: 'changed' });
					}),
				connection: (connection) => tell({ type: 'connection', connection }),
			});
			return () => {
				isStopped = true;
				stop();
			};
		},
		pull,
	};
}
