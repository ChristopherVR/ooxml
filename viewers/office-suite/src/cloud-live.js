import { cloudDocumentName } from './cloud-files.js';

/** What live changes are doing, where that is more than being saved or not. */
const LIVE_LABELS = {
	receiving: (label) => `Getting changes from ${label}…`,
	saving: (label) => `Saving to ${label}…`,
	locked: (label) => `Kept on this device; waiting to save to ${label} while the file is in use`,
	conflict: () => 'You and someone else changed the same place. Save to choose a version',
	offline: (label) => `${label} cannot be reached; trying again`,
};
/** Empty where the usual text says it. */
export const liveLabel = (label, { state }) => LIVE_LABELS[state]?.(label) ?? '';

const extension = (name) => name.split('.').pop().toLowerCase();
const isEqual = (a, b) => a.length === b.length && a.every((value, index) => value === b[index]);
/** The app cannot do it now. Nothing is wrong: the editor asks again by itself. */
const notNow = (message, cause) => Object.assign(new Error(message, { cause }), { code: 'busy' });
const locked = (message) => Object.assign(new Error(message), { code: 'locked' });

/**
 * Live changes of a cloud file in the Office app. The editor shows what others store and saves its
 * own edits (`ooxml-ui`'s live document); this gives it the storage for that and keeps the library
 * in step. The library holds a file's bytes, the cloud version they are based on and that version's
 * revision. These three always change in one commit: bytes of before beside a newer version would
 * read, after a crash, as if the user had taken back what others wrote.
 *
 * Loaded only where live changes are on. It imports nothing: a module it shares with the app's
 * start-up code would become a file of its own there, which every page then downloads.
 */
export function liveStorage(cloud, sessions, session) {
	if (!cloud.live || !session.doc.cloud) return {};
	/** One connection for the open document, the app's own Save included. */
	let connection;
	/** The version the library had when `connection` was made or last agreed with it. */
	let basis;
	/** The content the editor had then: loading another one starts afresh (`session.loads`). */
	let content;
	/** The editor's, while it follows the file. */
	let listener;
	let unwatch;
	/** The bytes the cloud took last, by themselves or combined with a newer version. */
	let sent;
	/** The pending bytes of this tab that another one loaded. */
	let taken;
	/** What the editor shows and the library does not have yet: see `settle`. */
	let owed;

	/** A copy of the file can have the revision that the file itself had. */
	const versionOf = (file) => `${file.eTag} ${cloud.keyOf(file)}`;
	const connect = () => {
		const version = versionOf(session.doc.cloud.file);
		const isKnown = () => basis === version || versionOf(connection.getSnapshot().file) === version;
		if (!connection || content !== session.loads || !isKnown()) {
			connection = cloud.connection(session.doc, {
				live: cloud.live,
				// An earlier visit may have stored these without hearing of it.
				...(session.doc.cloud.pending ? { unanswered: session.doc.bytes } : {}),
			});
			content = session.loads;
			// The app's own Save goes through this.
			const { save } = connection;
			connection.save = async (bytes, options) => {
				const file = await save(bytes, options);
				sent = bytes;
				return file;
			};
			if (listener) follow();
		}
		basis = version;
		return connection;
	};
	/** Another connection can be of another file: Save made a copy, say. */
	function follow() {
		unwatch?.();
		unwatch = connection.storage.live.watch(listener);
	}
	// A provider without live changes (or a host's own session) leaves the file as it always was.
	try {
		if (!connect().storage?.live) return {};
	} catch {
		// Not signed in, or another provider's document: opening and saving say so.
		return {};
	}

	const isOpen = () => sessions.sessions.get(session.doc.id) === session && !session.loading;
	/** `loads`: of the content that the request is about. */
	const requireOpen = (loads) => {
		if (!isOpen() || session.preview || session.incomplete)
			throw notNow('This document cannot be saved by itself now.');
		if (session.loads !== loads) throw notNow('The document was replaced.');
		// An embedded document that is open in a tab of its own is saved into this very revision.
		const { id } = session.doc;
		if ([...sessions.sessions.values()].some(({ doc }) => doc.parent?.id === id))
			throw locked('An embedded document is open.');
	};
	/** The name for the bytes, or "not now" where only a copy of the file may be saved. */
	const nameToSave = async (bytes) => {
		try {
			return await sessions.nameToSave(session, bytes);
		} catch (error) {
			throw notNow('This document can only be saved as a copy.', error);
		}
	};

	/**
	 * Another tab wrote the document since. When the cloud has all of that, this tab goes on from
	 * there: true. Edits that only the other tab has stay in the library until it sent them.
	 */
	async function rebase() {
		const { doc } = session;
		const found = await cloud.store.get(doc.id);
		if (!found?.cloud) return false;
		if (cloud.keyOf(found.cloud.file) !== cloud.keyOf(doc.cloud.file)) return false;
		const isTheSame = found.revision === doc.revision;
		if (doc.cloud.pending && !found.cloud.pending) {
			// That tab sent what is pending here, so these are nobody's new edits any more.
			if (isEqual(found.bytes, doc.bytes)) {
				session.doc = found;
				connection = undefined;
				return !isTheSame;
			}
			if (session.version === session.saved) {
				await sessions.reload(found);
				return false;
			}
			const bytes = owed ? await owed.inherited() : doc.bytes;
			if (bytes && versionOf(found.cloud.file) !== versionOf(doc.cloud.file)) {
				// The edits since are made on those bytes. The file has moved on from the version noted
				// with them, so a save combines the two.
				const known = { ...doc.cloud, baseline: bytes, pending: false };
				session.doc = { ...doc, revision: found.revision, bytes, cloud: known };
				owed = connection = undefined;
				return true;
			}
		}
		if (isTheSame) return false;
		if (doc.cloud.pending && !owed && taken !== doc.bytes) {
			// That tab went on from what is pending here, so the cloud may get it from there: what the
			// user took back since is an edit. A new connection knows (`unanswered`).
			taken = doc.bytes;
			connection = undefined;
			connect();
		}
		if (found.cloud.pending || !isEqual(found.bytes, found.cloud.baseline))
			throw locked(
				'Another tab has changes of this file that are not saved yet. Your edits are still open.',
			);
		session.doc = { ...doc, revision: found.revision };
		return true;
	}
	/**
	 * `change` makes the changes of a record. New content is a new revision. That the cloud has it
	 * is not, as for the app's own Save.
	 */
	async function commit(change, reason) {
		const write = async (isMoved) => {
			const { doc } = session;
			const changes = change(doc);
			const isNew = isMoved || Boolean(changes.bytes);
			const revision = isNew ? doc.revision + 1 : doc.revision;
			const next = { ...doc, ...changes, revision, modified: Date.now() };
			await cloud.store.commit([{ document: next, expected: doc.revision }], reason, true);
			session.doc = next;
		};
		try {
			await write(false);
		} catch (error) {
			if (!(await rebase())) throw error;
			await write(true);
		}
	}
	/** The cloud has what the library calls pending: that may have failed to be written before. */
	async function acknowledge() {
		if (!connection || content !== session.loads || !session.doc.cloud.pending) return;
		await connection.idle();
		const { bytes } = session.doc;
		const known = versionOf(session.doc.cloud.file);
		const { file, baseBytes } = connection.getSnapshot();
		if (versionOf(file) === known) return;
		if (isEqual(baseBytes, bytes))
			owed = {
				bytes,
				from: connection,
				loads: content,
				known,
				isPending: false,
				isOwn: true,
				inherited: () => bytes,
			};
		else if (sent === bytes)
			// Stored with the changes of others, which are not shown yet. What the user edits from here
			// on is an edit of these bytes, and the version noted with them is out of date.
			await commit((now) => ({ cloud: { ...now.cloud, baseline: bytes, pending: false } }));
	}
	/** Otherwise other content was loaded, or the app's own Save knows a newer version. */
	const isDue = ({ loads, known }) =>
		session.loads === loads && versionOf(session.doc.cloud.file) === known;
	/**
	 * Writes what the editor was given to show, with the version it is based on, to the library.
	 * Until that worked, `session.doc` is of before and must not be combined with what is shown.
	 */
	async function settle() {
		if (owed && !isDue(owed)) owed = undefined;
		if (!owed) await acknowledge();
		if (session.doc.cloud.pending && !owed?.isOwn) await rebase();
		const due = owed;
		if (!due) return;
		await due.from.idle();
		if (isOpen() && isDue(due)) {
			const { file, baseBytes } = due.from.getSnapshot();
			// The app's own bytes are no new content, which would be a new revision.
			await commit(
				({ name, cloud: known }) => ({
					name: cloudDocumentName({ name, cloud: known }, file, cloud.keyOf),
					...(due.isOwn ? {} : { bytes: due.bytes }),
					cloud: {
						...known,
						file: cloud.serializeFile(file),
						baseline: baseBytes,
						pending: due.isPending,
					},
				}),
				due.isOwn ? undefined : 'Changes by others',
			);
			basis = versionOf(file);
			sessions.update();
		}
		if (owed === due) owed = undefined;
	}
	/**
	 * What of a combined version was not edited since `before`: `local` was made of that, so its
	 * edits are taken back in `combined`. Undefined where they cannot be told apart.
	 */
	async function withoutEdits(before, local, combined) {
		const from = await before();
		if (!from || !local) return from && combined;
		const { file } = session.doc.cloud;
		const { kind } = session.doc;
		const input = { kind, base: { file, bytes: local }, local: from };
		const result = await cloud.merge?.({ ...input, remote: { file, bytes: combined } });
		return result?.status === 'merged' ? result.bytes : undefined;
	}
	/**
	 * `version` for the editor, which tells when it shows it. `inherited` gives what in it is no
	 * edit of this tab since the library last had its content.
	 */
	function toShow(version, isPending, from, inherited) {
		const { loads } = session;
		const known = versionOf(session.doc.cloud.file);
		return {
			...version,
			shown() {
				version.shown();
				const { bytes } = version;
				owed = { bytes, isPending, from, loads, known, inherited };
				// The library then still has the older bytes with the older version they belong to.
				void sessions.queue(session, settle).catch(() => {});
			},
		};
	}

	/** The app's own Save starts: the library first gets what it is owed. */
	session.settle = async () => {
		try {
			await settle();
			await rebase();
		} catch (error) {
			if (session.version !== session.saved) throw error;
		}
	};
	/** The connection for the app's own Save, unless the library is not in step with it. */
	session.connection = () => (owed ? undefined : connect());
	return {
		label: cloud.label,
		live: {
			watch(next) {
				listener = next;
				connect();
				follow();
				return () => {
					listener = undefined;
					unwatch();
				};
			},
			pull(bytes, options) {
				const { loads } = session;
				return sessions.queue(session, async () => {
					requireOpen(loads);
					// Only a copy of these edits may be saved: they are not mixed with a newer version.
					if (bytes) await nameToSave(bytes);
					await settle().catch(() => {});
					requireOpen(loads);
					const from = connect();
					// Edits kept on this device are in the editor but in no version of the file.
					const kept = owed ?? { bytes: session.doc.bytes, isPending: session.doc.cloud.pending };
					const local = bytes ?? (kept.isPending ? kept.bytes : undefined);
					const version = await from.storage.live.pull(local, options);
					const { doc } = session;
					const before = owed?.inherited ?? (() => doc.bytes);
					const inherited = () => withoutEdits(before, bytes, version.bytes);
					return version && toShow(version, version.hasUnsaved, from, inherited);
				});
			},
		},
		liveStatus: (status, isClean) =>
			sessions.liveChanged(session, status, liveLabel(cloud.label, status), isClean),
		/** A save the editor makes by itself. It asks nothing: the editor tells what went wrong. */
		saveLive(bytes, meta) {
			const { loads } = session;
			return sessions.queue(session, async () => {
				requireOpen(loads);
				if (await sessions.readOnly(session.doc))
					throw notNow('This connected document is read-only.');
				const name = await nameToSave(bytes);
				// A file is replaced by its id, so its type must not change. Save explains that.
				if (extension(name) !== extension(session.doc.cloud.file.name))
					throw notNow('The file format changed.');
				await settle();
				requireOpen(loads);
				// On this device first, so a failed upload or a closed tab loses nothing.
				await commit(
					({ cloud: known }) => ({ name, bytes, cloud: { ...known, pending: true } }),
					'AutoSaved',
				);
				const from = connect();
				const result = await from.storage.save(bytes, { ...meta, fileName: name });
				sent = bytes;
				requireOpen(loads);
				if (result?.stored) return { stored: toShow(result.stored, false, from, () => undefined) };
				// It is stored, whether the library can be told so now or before its next use.
				await settle().catch(() => {});
				return {};
			});
		},
	};
}
