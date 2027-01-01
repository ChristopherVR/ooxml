import { IDBFactory, IDBKeyRange } from 'fake-indexeddb';
import { vi } from 'vitest';

/** An empty tab and both of its real recovery stores, isolated for one viewer test. */
export function installSessionStore(): void {
	vi.stubGlobal('indexedDB', new IDBFactory());
	vi.stubGlobal('IDBKeyRange', IDBKeyRange);
	sessionStorage.clear();
}
