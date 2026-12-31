import { documentDatabase } from './profile-state.js';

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
export const desktop = !!globalThis.window?.__TAURI_INTERNALS__;
export async function native(command, args = {}) {
	const { invoke } = await import('@tauri-apps/api/core');
	return invoke(command, args);
}
/** Files of folders chosen without a persistent handle, by folder id. */
export const snapshots = new Map();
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
