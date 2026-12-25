// Test-only: recovery copies in a real (in-memory) IndexedDB, as an editor without a host's store
// keeps them.
import { IDBFactory } from 'fake-indexeddb';
import { indexedDbRecoveryStore } from '../indexed-db-recovery';

/** For editors created from now on. Unstub the globals and clear `localStorage` afterwards. */
export function useRecoveryStore(product: 'docx' | 'xlsx'): void {
	vi.stubGlobal('indexedDB', new IDBFactory());
	// The arrays of Node's clone are not those of the page that jsdom makes.
	const clone = structuredClone;
	vi.stubGlobal('structuredClone', (value: unknown) => {
		const copy: unknown = clone(value);
		if (copy && typeof copy === 'object' && 'bytes' in copy)
			for (const [name, part] of Object.entries(copy))
				if (ArrayBuffer.isView(part))
					Object.assign(copy, { [name]: new Uint8Array(part as Uint8Array) });
		return copy;
	});
	localStorage.setItem(
		`ooxml.${product}.recoveryOptions`,
		JSON.stringify({ autoRecover: true, autoRecoverMinutes: 10 }),
	);
}

/** The page of `editor` is left with unsaved edits, and is gone then. */
export async function keepCopy(editor: HTMLElement, name = 'Plan'): Promise<void> {
	const product = editor.localName === 'docx-editor' ? 'docx' : 'xlsx';
	const store = indexedDbRecoveryStore(`ooxml-${product}-recovery`, 'files')!;
	const visibility = vi.spyOn(document, 'visibilityState', 'get').mockReturnValue('hidden');
	document.dispatchEvent(new Event('visibilitychange'));
	visibility.mockRestore();
	await vi.waitFor(
		async () => {
			if (!(await store.get(`${name}.${product}`))) throw new Error('No copy was kept.');
		},
		{ timeout: 10_000 },
	);
	editor.remove();
}
