import { documentDatabase } from './profile-state.js';
import { readLocalBytes } from './read-local-bytes.js';

let opening;
function locationDatabase() {
	opening ??= new Promise((resolve, reject) => {
		const request = indexedDB.open(`${documentDatabase()}-locations`, 1);
		request.onupgradeneeded = () => {
			request.result.createObjectStore('folders', { keyPath: 'id' });
			request.result.createObjectStore('sources', { keyPath: 'id' });
		};
		request.onsuccess = () => resolve(request.result);
		request.onerror = () => reject(request.error);
	}).catch((error) => {
		opening = undefined;
		throw error;
	});
	return opening;
}
export async function locationRecords(store, action, value) {
	const database = await locationDatabase();
	return new Promise((resolve, reject) => {
		const tx = database.transaction(
			store,
			action === 'getAll' || action === 'get' ? 'readonly' : 'readwrite',
		);
		const request = tx.objectStore(store)[action](...(value === undefined ? [] : [value]));
		tx.oncomplete = () => resolve(request.result);
		tx.onabort = () => reject(tx.error);
		request.onerror = () => reject(request.error);
	});
}
// Keep the existing connection if the replacement cannot be stored.
export async function replaceFolderConnection(previous, folder) {
	const database = await locationDatabase();
	return new Promise((resolve, reject) => {
		const tx = database.transaction('folders', 'readwrite');
		tx.oncomplete = () => resolve();
		tx.onabort = () => reject(tx.error);
		const records = tx.objectStore('folders');
		try {
			if (folder.type !== 'snapshot') records.put(folder);
			records.delete(previous);
		} catch (error) {
			tx.abort();
			reject(error);
		}
	});
}
export const desktop = !!window.__TAURI_INTERNALS__;
export async function native(command, args = {}) {
	const { invoke } = await import('@tauri-apps/api/core');
	return invoke(command, args);
}
const snapshots = new Map();
export const forgetSnapshot = (id) => snapshots.delete(id);
export async function chooseFolder() {
	if (desktop) {
		const root = await native('disk_choose_folder');
		return root
			? { id: `native:${root}`, name: root.split(/[\\/]/).pop(), root, type: 'native' }
			: null;
	}
	if (window.showDirectoryPicker) {
		const handle = await window.showDirectoryPicker({ mode: 'read' });
		return { id: crypto.randomUUID(), name: handle.name, handle, type: 'browser' };
	}
	return new Promise((resolve) => {
		const input = document.createElement('input');
		input.type = 'file';
		input.multiple = true;
		input.setAttribute('webkitdirectory', '');
		input.oncancel = () => resolve(null);
		input.onchange = () => {
			const files = [...input.files];
			if (!files.length) return resolve(null);
			const id = crypto.randomUUID();
			snapshots.set(id, files);
			resolve({
				id,
				name: files[0].webkitRelativePath
					? files[0].webkitRelativePath.split('/')[0]
					: 'Selected files',
				type: 'snapshot',
			});
		};
		input.click();
	});
}
/** After the picker returns, reuse the saved identity of a matching browser folder. */
export async function savedFolderConnection(folder) {
	if (folder.type !== 'browser') return folder;
	for (const saved of await locationRecords('folders', 'getAll'))
		if (saved.handle && (await saved.handle.isSameEntry(folder.handle))) return saved;
	return folder;
}
function scanWarning(truncated, skipped, items) {
	const warning = truncated
		? 'Search limit reached. Connect a smaller folder to include remaining files.'
		: '';
	if (!skipped) return warning;
	const skippedWarning =
		skipped === 1
			? `1 inaccessible ${items === 'folders' ? 'folder' : 'folder or file'} was skipped.`
			: `${skipped} inaccessible ${items} were skipped.`;
	return warning ? `${warning} ${skippedWarning}` : skippedWarning;
}
export async function* entries(folder, signal) {
	if (folder.type === 'native') {
		const result = await native('disk_scan', { root: folder.root });
		folder.warning = scanWarning(result.truncated, result.skipped, 'folders or files');
		for (const item of result.files) {
			signal.throwIfAborted();
			yield { ...item, folderId: folder.id };
		}
	} else if (folder.type === 'snapshot') {
		for (const file of snapshots.get(folder.id) || []) {
			signal.throwIfAborted();
			yield {
				name: file.name,
				path: file.webkitRelativePath
					? file.webkitRelativePath.split('/').slice(1).join('/')
					: file.name,
				folderId: folder.id,
				file,
			};
		}
	} else {
		let count = 0,
			skipped = 0,
			visited = 0;
		let truncated = false;
		async function* walk(handle, prefix = '', depth = 0) {
			if (depth > 40) {
				skipped++;
				return;
			}
			try {
				for await (const child of handle.values()) {
					signal.throwIfAborted();
					if (++visited > 20000 || count >= 5000) {
						truncated = true;
						return;
					}
					if (child.kind === 'directory') yield* walk(child, prefix + child.name + '/', depth + 1);
					else {
						count++;
						yield {
							name: child.name,
							path: prefix + child.name,
							folderId: folder.id,
							handle: child,
						};
					}
					if (count % 50 === 0) await new Promise((resolve) => setTimeout(resolve, 0));
				}
			} catch (error) {
				if (signal.aborted || depth === 0 || error?.name === 'NotAllowedError') throw error;
				skipped++;
			}
		}
		yield* walk(folder.handle);
		folder.warning = scanWarning(truncated, skipped, 'folders');
	}
}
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

export async function readEntry(folder, entry) {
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
	};
}
