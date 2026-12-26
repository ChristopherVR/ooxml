import { expect, it, vi } from 'vitest';

import { createCommentReadStore } from './comment-read-store';

const idb = vi.hoisted(() => ({ offline: true, opened: [] as string[] }));
vi.mock('../comments/read-state-store', () => ({
	createCommentReadStore: (name: string) => {
		idb.opened.push(name);
		if (idb.offline) throw new Error('offline');
		return {
			read: async (keys: readonly string[]) => keys,
			markRead: async () => {},
			clear: async () => {},
		};
	},
}));

it('loads its code on the first call and tries again after a failure', async () => {
	const store = createCommentReadStore('profile');
	expect(idb.opened).toEqual([]);
	await expect(store.read(['a'])).rejects.toThrow('offline');
	idb.offline = false;
	expect(await store.read(['a'])).toEqual(['a']);
	await store.markRead(['b']);
	expect(idb.opened).toEqual(['profile', 'profile']);
});
