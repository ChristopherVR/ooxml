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
	/** The connection of the revision the library has; the app's own Save makes one of its own. */
	let connection;
	let basis;
	const connect = () => {
		const { eTag } = session.doc.cloud.file;
		if (!connection || basis !== eTag) {
			connection = cloud.connection(session.doc, { live: cloud.live });
			basis = eTag;
		}
		return connection;
	};
	// A provider without live changes (or a host's own session) leaves the file as it always was.
	let live;
	try {
		live = connect().storage?.live;
	} catch {
		// Not signed in, or another provider's document: opening and saving say so.
	}
	if (!live) return {};

	const isOpen = () => sessions.sessions.get(session.doc.id) === session && !session.loading;
	const requireOpen = () => {
		if (!isOpen() || session.preview || session.incomplete)
			throw new Error('This document cannot be saved by itself now.');
		// An embedded document that is open in a tab of its own is saved into this very revision.
		const { id } = session.doc;
		if ([...sessions.sessions.values()].some(({ doc }) => doc.parent?.id === id))
			throw Object.assign(new Error('An embedded document is open.'), { code: 'locked' });
	};
	/** New content is a new revision. That the cloud has it is not, as for the app's own Save. */
	async function commit(changes, reason) {
		const doc = session.doc;
		const revision = changes.bytes ? doc.revision + 1 : doc.revision;
		const next = { ...doc, ...changes, revision, modified: Date.now() };
		await cloud.store.commit([{ document: next, expected: doc.revision }], reason, true);
		session.doc = next;
	}
	/** The editor shows `bytes`, which are based on the version that `from` has now. */
	function shown(bytes, isPending, from) {
		const known = basis;
		void sessions
			.queue(session, async () => {
				await from.idle();
				// The app's own Save finished meanwhile: it knows a newer version than this one.
				if (!isOpen() || session.doc.cloud.file.eTag !== known) return;
				const { file, baseBytes } = from.getSnapshot();
				await commit(
					{
						name: file.name,
						bytes,
						cloud: {
							...session.doc.cloud,
							file: cloud.serializeFile(file),
							baseline: baseBytes,
							pending: isPending,
						},
					},
					'Changes by others',
				);
				basis = file.eTag;
				sessions.update();
			})
			// The library then still has the older bytes with the older version they belong to.
			.catch(() => {});
	}
	return {
		label: cloud.label,
		live: {
			watch: (listener) => live.watch(listener),
			pull: (bytes, options) =>
				sessions.queue(session, async () => {
					requireOpen();
					const { doc } = session;
					const from = connect();
					// Edits kept on this device are in the editor but in no version of the file.
					const local = bytes ?? (doc.cloud.pending ? doc.bytes : undefined);
					const version = await from.storage.live.pull(local, options);
					return (
						version && {
							...version,
							shown() {
								version.shown();
								shown(version.bytes, version.hasUnsaved, from);
							},
						}
					);
				}),
		},
		liveStatus: (status) => sessions.liveChanged(session, status, liveLabel(cloud.label, status)),
		/** A save the editor makes by itself. It asks nothing: the editor tells what went wrong. */
		saveLive: (bytes, meta) =>
			sessions.queue(session, async () => {
				requireOpen();
				if (await sessions.readOnly(session.doc))
					throw new Error('This connected document is read-only.');
				const name = await sessions.nameToSave(session, bytes);
				requireOpen();
				// A file is replaced by its id, so its type must not change. Save explains that.
				if (extension(name) !== extension(session.doc.cloud.file.name))
					throw new Error('The file format changed.');
				// On this device first, so a failed upload or a closed tab loses nothing.
				await commit({ name, bytes, cloud: { ...session.doc.cloud, pending: true } }, 'AutoSaved');
				const from = connect();
				const result = await from.storage.save(bytes, { ...meta, fileName: name });
				if (result?.stored)
					return {
						stored: {
							...result.stored,
							shown() {
								result.stored.shown();
								shown(result.stored.bytes, false, from);
							},
						},
					};
				const { file } = from.getSnapshot();
				await commit({
					name: file.name,
					cloud: {
						...session.doc.cloud,
						file: cloud.serializeFile(file),
						baseline: bytes,
						pending: false,
					},
				});
				basis = file.eTag;
				sessions.update();
				return {};
			}),
	};
}
