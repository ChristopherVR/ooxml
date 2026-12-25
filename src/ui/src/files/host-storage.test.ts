import { describe, expect, it } from 'vitest';
import type { DocumentLiveSource, DocumentStorage } from 'ooxml-core/embedding';
import { HostStorage } from './host-storage';

const live = (): DocumentLiveSource => ({ watch: () => () => {}, pull: async () => undefined });
const storage = (source?: DocumentLiveSource): DocumentStorage => ({
	save: async () => undefined,
	...(source ? { live: source } : {}),
});
const task = () => new Promise((resolve) => setTimeout(resolve));

describe('the storage of the open file', () => {
	it('is the one of the load until another load or save', () => {
		const host = new HostStorage();
		const [first, next] = [storage(live()), storage(live())];
		host.opened(first);
		expect([host.has(first), host.has(next)]).toEqual([true, false]);
		host.opened(next);
		expect([host.has(first), host.has(next)]).toEqual([false, true]);
	});

	it('is the same one in a new object with the same live source', () => {
		const host = new HostStorage();
		const source = live();
		host.opened(storage(source));
		expect(host.has(storage(source))).toBe(true);
		// Without one, two objects may be two files.
		host.opened(storage());
		expect(host.has(storage())).toBe(false);
	});

	it('may be set after the load, but only the first one', async () => {
		const host = new HostStorage();
		const [first, next] = [storage(live()), storage(live())];
		host.opened(undefined);
		host.set(first, () => false);
		await task();
		host.set(next, () => false);
		await task();
		expect([host.has(first), host.has(next)]).toEqual([true, false]);
	});

	it('stays that one while none is set, and when another file does not open', () => {
		const host = new HostStorage();
		const [first, next] = [storage(live()), storage(live())];
		host.opened(first);
		host.set(undefined, () => false);
		host.kept();
		expect([host.has(first), host.has(next)]).toEqual([true, false]);
	});
});
