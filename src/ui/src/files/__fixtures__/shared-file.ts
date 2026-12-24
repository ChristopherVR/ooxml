// Test-only: one stored file that somebody else can change, behind a real storage session, and what
// a test does in the conflict dialog.
import { createStorageSession } from 'ooxml-core/embedding';
import type {
	CloudFileKind,
	CloudOpenedFile,
	StorageWatcher,
	VersionedFile,
} from 'ooxml-core/embedding';

interface SharedFile extends VersionedFile {
	revision: number;
}

/** `isLive` turns live changes on: `changeRemotely` is then announced, as a service would. */
export function sharedFile(
	name: string,
	kind: CloudFileKind,
	bytes: Uint8Array,
	{ isLive = false } = {},
) {
	const watchers = new Set<StorageWatcher>();
	let isLocked = false;
	let saves = 0;
	let current = { file: { name, kind, revision: 1 } as SharedFile, bytes: bytes.slice() };
	const copies: { name: string; bytes: Uint8Array }[] = [];
	const stale = new Error('stale');
	const session = createStorageSession<SharedFile>(
		{
			read: async () => structuredClone(current),
			save: async (file, data) => {
				if (isLocked) throw Object.assign(new Error('locked'), { code: 'locked' });
				if (file.revision !== current.file.revision) throw stale;
				saves += 1;
				current = { file: { ...file, revision: file.revision + 1 }, bytes: data.slice() };
				return structuredClone(current.file);
			},
			isConflict: (error) => error === stale,
			latest: async () => structuredClone(current.file),
			sameContent: (known, now) => known.revision === now.revision,
			watch(_file, watcher) {
				watchers.add(watcher);
				watcher.connection('push');
				// As a service's: it may have changed before anybody listened.
				void watcher.check();
				return () => watchers.delete(watcher);
			},
			saveCopy: async (file, data, copyName) => {
				copies.push({ name: copyName!, bytes: data.slice() });
				current = { file: { ...file, name: copyName!, revision: 1 }, bytes: data.slice() };
				return structuredClone(current);
			},
		},
		structuredClone(current),
		{ live: isLive },
	);
	const opened: CloudOpenedFile = {
		entry: { id: 'drive!1', name, type: 'file', kind },
		kind,
		fileName: name,
		bytes,
		canEdit: true,
		storage: { ...session.storage, label: 'OneDrive' },
	};
	return {
		opened,
		copies,
		stored: () => current.bytes,
		/** Somebody else saves the file. */
		changeRemotely(next: Uint8Array) {
			current = {
				file: { ...current.file, revision: current.file.revision + 1 },
				bytes: next.slice(),
			};
			for (const watcher of watchers) void watcher.check();
		},
		/** As while Office has the file open: reading works, saving does not. */
		lock(value: boolean) {
			isLocked = value;
		},
		/** How many saves were stored. */
		saves: () => saves,
		/** How many editors follow the file now. */
		followers: () => watchers.size,
	};
}

// The code of live changes loads when it is first used. Loaded here, it is there in time for tests
// that hold the clock.
await sharedFile('Load.docx', 'docx', new Uint8Array(), { isLive: true }).opened.storage.live!.pull(
	undefined,
);

/** Waits for the conflict dialog of `host`; returns ways to use it. */
export async function conflictDialog(host: ParentNode | null | undefined) {
	const element = await vi.waitFor(
		() => {
			const found = host?.querySelector('office-ui-save-conflict');
			if (!found) throw new Error('The conflict dialog has not opened.');
			return found;
		},
		{ timeout: 10_000 },
	);
	const root = element.shadowRoot!;
	const click = (selector: string) => root.querySelector<HTMLElement>(selector)!.click();
	return {
		root,
		click,
		choose(side: 'mine' | 'theirs') {
			click('[data-action="choose"]');
			click(`[data-rest="${side}"]`);
			click('[data-apply]');
		},
	};
}
