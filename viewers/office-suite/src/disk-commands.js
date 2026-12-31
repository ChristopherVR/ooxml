/**
 * The workspace's side of documents that save back to a file on disk: the commands in More, the
 * label in the document bar and the calls around opening, saving, renaming and removing. The work
 * is in disk-files.js, which loads with the first document that has such a file.
 */
import { locationRecords } from './disk-access.js';
import { canLinkFiles } from './local-files.js';
import { $, notify, task } from './ui.js';

const records = {
	get: (id) => locationRecords('sources', 'get', id),
	getAll: () => locationRecords('sources', 'getAll'),
	put: (record) => locationRecords('sources', 'put', record),
	delete: (id) => locationRecords('sources', 'delete', id),
};
/** Without Web Locks the comparison before each write still guards the file. */
const lock = (name, work) =>
	navigator.locks ? navigator.locks.request(name, () => work()) : work();

const command = (id, label) =>
	Object.assign(document.createElement('button'), { id, textContent: label, hidden: true });

export function mountDiskCommands({ store, sessions, refresh, render, active }) {
	let files, loading;
	const load = () =>
		(loading ??= Promise.all([
			import('./disk-files.js'),
			import('./disk-target.js'),
			import('./disk-dialogs.js'),
		])
			.then(([{ DiskFiles }, disk, { diskQuestions }]) => {
				files = new DiskFiles({
					store,
					sessions,
					records,
					disk,
					ask: diskQuestions,
					changed: render,
					lock,
				});
				return files;
			})
			.catch((cause) => {
				loading = undefined;
				throw new Error(
					'Office could not load saving to files on disk. Your documents are still saved in the library. Reload the app to try again.',
					{ cause },
				);
			}));

	const saveAs = command('save-as', 'Save as…');
	const allow = command('disk-allow', '');
	const unlink = command('disk-unlink', '');
	for (const button of [saveAs, allow, unlink]) button.toggleAttribute('data-menu', true);
	$('make-copy').after(saveAs, allow, unlink);

	async function finish(id, work) {
		const doc = await work();
		await refresh();
		notify(files?.label(doc) ?? 'Saved to this device', { fileStatus: active() === id });
	}
	saveAs.onclick = () => {
		const id = active();
		task(() => finish(id, async () => (await load()).saveAs(id)));
	};
	allow.onclick = () => {
		const id = active();
		task(() => finish(id, () => files.save(id, () => sessions.save(id), { again: true })));
	};
	unlink.onclick = () => task(() => stop(active()));
	async function stop(id) {
		const name = files?.name(id);
		await (await load()).unlink(id);
		if (name) notify(`Save no longer changes ${name}. The document stays in the library.`);
	}
	// Another window may have written the file, or stopped saving to it.
	window.addEventListener('focus', () => void files?.refresh().catch(() => {}));

	return {
		stop: (id) => task(() => stop(id)),
		name: (id) => files?.name(id),
		/** Call when a document opens: finds the file it is linked to. */
		async track(doc) {
			if (!canLinkFiles() || doc.cloud || doc.parent) return;
			const record = await records.get(doc.id).catch(() => undefined);
			if (record?.file) await (await load()).track(doc.id);
		},
		/** `saveLocal` writes the library; the linked file follows. */
		save: (id, saveLocal) => (files ? files.save(id, saveLocal) : saveLocal()),
		/** Where the last saved version of a linked document is, or undefined. */
		status: (doc) => files?.label(doc),
		/** What the document bar says about a saved document that no cloud service owns. */
		label(doc) {
			if (!doc || doc.cloud || doc.parent) return undefined;
			return files?.label(doc) ?? 'Saved to this device';
		},
		/** Shows the commands that fit the document on screen. */
		update(session) {
			const doc = session?.doc;
			const can = Boolean(doc && canLinkFiles() && !doc.cloud && !doc.parent);
			const name = can ? files?.name(doc.id) : undefined;
			$('save-state').title = name
				? $('save-state').textContent
				: can
					? 'Saved in the app library. Choose Save as in More to keep a file on disk too.'
					: '';
			saveAs.hidden = !can;
			unlink.hidden = !name;
			allow.hidden = !name || files.trouble(doc.id) !== 'access';
			unlink.textContent = `Stop saving to ${name}`;
			allow.textContent = `Allow saving to ${name}`;
		},
		/**
		 * The library document of a picked, dropped or connected file, created when it is new. An
		 * error that carries `doc` left that document in the library, but not linked to the file.
		 */
		async open(item, target, source) {
			if (!target || !canLinkFiles()) return store.create(item.name, item.bytes);
			const linked = await load().catch(async (cause) => {
				const doc = item.id ? await store.get(item.id) : await store.create(item.name, item.bytes);
				throw Object.assign(cause, { doc });
			});
			const id = item.id ?? (await linked.find(target));
			const doc = id ? await store.get(id) : await store.create(item.name, item.bytes);
			const { name, bytes, stamp } = item;
			return linked.open(doc, { target, name, bytes, stamp }, source).catch((cause) => {
				throw Object.assign(new Error('The file could not be linked.', { cause }), { doc });
			});
		},
		/** A message about the files that lack the last saved version of these documents, if any. */
		async behind(docs) {
			const names = [];
			for (const doc of docs)
				if (files?.name(doc.id) && !(await files.check(doc))) names.push(files.name(doc.id));
			return (
				names.length &&
				`Your changes are saved in the library. ${names.join(', ')} on disk ${names.length > 1 ? 'do' : 'does'} not have them yet: open the document and choose Save to update the file.`
			);
		},
		/** Forgets the files of removed documents; the returned function brings them back. */
		async forget(ids) {
			const removed = [];
			for (const id of ids) {
				const record = await records.get(id);
				if (!record) continue;
				removed.push(record);
				await records.delete(id);
				await files?.track(id);
			}
			return async () => {
				for (const record of removed) await records.put(record);
			};
		},
	};
}
