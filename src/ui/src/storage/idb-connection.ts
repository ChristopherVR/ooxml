/**
 * Opens version 1 of an on-device database. Resolves `undefined` where IndexedDB is missing or
 * blocked, so a caller can fall back to memory. `closed` runs when the connection ends (another
 * page deleted or upgraded the database), after which the next request must open it again.
 */
export function openIdbConnection(
	name: string,
	create: (db: IDBDatabase) => void,
	closed: () => void,
): Promise<IDBDatabase | undefined> {
	return new Promise<IDBDatabase | undefined>((resolve) => {
		const request = indexedDB.open(name, 1);
		let blocked = false;
		request.onupgradeneeded = () => create(request.result);
		request.onerror = () => resolve(undefined);
		request.onblocked = () => {
			blocked = true;
			resolve(undefined);
		};
		request.onsuccess = () => {
			const db = request.result;
			if (blocked) db.close();
			else {
				// A newer version elsewhere closes this connection; the next request reopens it.
				db.onversionchange = () => {
					db.close();
					closed();
				};
				db.onclose = closed;
				resolve(db);
			}
		};
	}).catch(() => undefined);
}
