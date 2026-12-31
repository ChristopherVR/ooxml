/** What happens to a file found in a connected folder: opening it and saying where it is. */
import { locationRecords, native } from './disk-access.js';
import { canLinkFiles } from './local-files.js';
import { readLocalBytes } from './read-local-bytes.js';
import { $, choose, download, escape, notify, task } from './ui.js';

async function readConnectedFile(read) {
	try {
		return await read();
	} catch (error) {
		if (error?.name === 'AbortError')
			throw new Error('The file read was interrupted. Select the file again to retry.', {
				cause: error,
			});
		const message =
			error?.name === 'NotFoundError'
				? 'This file is no longer in the connected folder. Refresh folder search and try again.'
				: error?.name === 'NotAllowedError' || error?.name === 'SecurityError'
					? 'OOXML Office no longer has access to this file. Reconnect the folder and try again.'
					: 'This file could not be read. Refresh folder search or reconnect the folder and try again.';
		throw new Error(message, { cause: error });
	}
}

async function readEntry(folder, entry) {
	if (folder.type === 'native')
		return {
			name: entry.name,
			bytes: new Uint8Array(
				await readConnectedFile(() => native('disk_read', { root: folder.root, path: entry.path })),
			),
		};
	const file = entry.file ?? (await readConnectedFile(() => entry.handle.getFile()));
	if (file.size > 32 * 1024 * 1024) throw new Error('Choose a file smaller than 32 MB.');
	return {
		name: file.name,
		bytes: await readConnectedFile(() => readLocalBytes(file)),
		stamp: { size: file.size, modified: file.lastModified },
	};
}
/** What reaches a found file on disk again. A folder snapshot holds only what was read then. */
function entryTarget(folder, entry) {
	if (folder?.type === 'native') {
		const separator = folder.root.includes('\\') ? '\\' : '/';
		const path = [folder.root.replace(/[\\/]$/u, ''), ...entry.path.split('/')].join(separator);
		return { type: 'native', path };
	}
	return entry.handle ? { type: 'browser', handle: entry.handle } : undefined;
}

/** Says where a file is; `source` is a found file, or with an `id` a document from one. */
export function showLocation(source, folder, links) {
	const content = document.createElement('div');
	const linked = links.name(source.id);
	content.innerHTML = `${source.folderName ? `<p class="file-location">${escape(source.folderName + '/' + source.path)}</p>` : ''}<p>${
		linked
			? `Save writes ${escape(linked)} on disk and the copy in the library. Everything else, such as closing the tab, saves only the library copy.`
			: !source.id && canLinkFiles() && entryTarget(folder, source)
				? 'Open the file to edit it. Save then writes this file and a copy in the library.'
				: 'Editing saves the workspace copy. Use Download to export your changes.'
	}</p>`;
	if (linked) {
		const stop = document.createElement('button');
		stop.textContent = `Stop saving to ${linked}`;
		stop.onclick = () => {
			$('dialog').close();
			void links.stop(source.id);
		};
		content.append(stop);
	}
	if (folder?.type === 'native') {
		const button = document.createElement('button');
		button.textContent = navigator.userAgent.includes('Mac')
			? 'Show in Finder'
			: 'Show in Explorer';
		button.onclick = () =>
			task(() => native('disk_reveal', { root: folder.root, path: source.path }));
		content.append(button);
	} else
		content.insertAdjacentHTML(
			'beforeend',
			'<p>This browser does not expose an absolute disk path or a reveal-in-file-manager action.</p>',
		);
	choose('File location', content);
}

/** Shows where a library document came from. */
export async function locate(id, folders, links) {
	let source;
	try {
		source = await locationRecords('sources', 'get', id);
	} catch (cause) {
		throw new Error('Could not look up the file location. Choose File location to try again.', {
			cause,
		});
	}
	if (source?.file) await links.track({ id });
	if (source && (source.folderId || source.file))
		return showLocation(
			source,
			folders.find((f) => f.id === source.folderId),
			links,
		);
	const content = document.createElement('p');
	content.textContent =
		'This copy is in app storage for the current local workspace. It is not saved to a file on your disk. Download a copy, or connect the containing folder to find the original.';
	choose('File location', content);
}

/**
 * Opens a file found in a connected folder. `pending` keeps the documents of `key`s whose link
 * could not be stored, so that a retry reuses them.
 */
export async function openDiskEntry(entry, folder, key, pending, { store, open, refresh, links }) {
	const file = await readEntry(folder, entry);
	if (!/\.(docx|xlsx|pptx|vsdx)$/iu.test(file.name)) {
		download(file);
		return;
	}
	// After selection, an aborted workspace operation isn't a cancelled folder picker.
	let linked, doc;
	try {
		const sources = await locationRecords('sources', 'getAll');
		const docs = await store.listInfo();
		const exists = (id) => docs.some((candidate) => candidate.id === id);
		linked = sources.find(
			(s) => s.folderId === entry.folderId && s.path === entry.path && exists(s.id),
		);
		const earlier = pending.get(key);
		const previousId = linked?.id ?? (exists(earlier) ? earlier : undefined);
		if (previousId) doc = await store.get(previousId);
	} catch (cause) {
		throw new Error('Could not look up the workspace copy. Select the file again to retry.', {
			cause,
		});
	}
	const source = { folderId: entry.folderId, folderName: folder.name, path: entry.path };
	const target = canLinkFiles() ? entryTarget(folder, entry) : undefined;
	let linkFailed = false;
	try {
		if (target) doc = await links.open({ ...file, id: doc?.id }, target, source);
		else doc ??= await store.create(file.name, file.bytes);
	} catch (cause) {
		doc = cause?.doc;
		if (!doc)
			throw new Error('Could not save a workspace copy. Select the file again to retry.', {
				cause,
			});
		linkFailed = true;
	}
	if (!linked && !target)
		await locationRecords('sources', 'put', { ...source, id: doc.id }).catch(() => {
			linkFailed = true;
		});
	// The workspace copy is already committed. Reuse it if the source link is retried.
	if (linkFailed) pending.set(key, doc.id);
	else pending.delete(key);
	await open(doc.id, undefined, { focus: true });
	let homeStale = false;
	try {
		await refresh();
	} catch {
		homeStale = true;
	}
	if (linkFailed || homeStale) {
		const outcome = linkFailed
			? 'The workspace copy is open, but Office could not save its link to the original folder.'
			: 'The file is open, but the Home list did not refresh.';
		const recovery = homeStale
			? ' Save any open edits before reloading Office.'
			: ' You can open the copy from Home.';
		notify(new Error(outcome + recovery));
	}
}
