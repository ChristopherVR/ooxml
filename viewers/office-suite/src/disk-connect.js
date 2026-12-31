/** Keeps a folder the user connected. Loads after the picker returns, so Home does not wait for it. */
import { locationDatabase, locationRecords } from './disk-access.js';

/** After the picker returns, reuse the saved identity of a matching browser folder. */
export async function savedFolderConnection(folder) {
	if (folder.type !== 'browser') return folder;
	for (const saved of await locationRecords('folders', 'getAll'))
		if (saved.handle && (await saved.handle.isSameEntry(folder.handle))) return saved;
	return folder;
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
