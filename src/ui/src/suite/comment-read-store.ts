import type { CommentReadStore } from '../comments/read-state-store';

/**
 * Which comments one profile has read, in the IndexedDB database `name` on this device. Pass it to
 * an editor as `comments.readState.provider`. The code (`comments/read-state-store.ts`) downloads
 * on the first call.
 */
export function createCommentReadStore(name: string): CommentReadStore {
	let store: Promise<CommentReadStore> | undefined;
	const load = () =>
		(store ??= import('../comments/read-state-store')
			.then((idb) => idb.createCommentReadStore(name))
			.catch((error: unknown) => {
				// Offline before the first use, or no storage: the editor asks again later.
				store = undefined;
				throw error;
			}));
	return {
		read: async (keys) => (await load()).read(keys),
		markRead: async (keys) => (await load()).markRead(keys),
		clear: async () => (await load()).clear(),
		subscribe(onRead) {
			let stop: (() => void) | undefined;
			let stopped = false;
			load()
				.then((kept) => {
					if (!stopped) stop = kept.subscribe?.(onRead);
				})
				// Without it, other tabs are seen when the document opens again.
				.catch(() => {});
			return () => {
				stopped = true;
				stop?.();
			};
		},
	};
}
