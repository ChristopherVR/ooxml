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
		host.set(first);
		await task();
		host.set(next);
		await task();
		expect([host.has(first), host.has(next)]).toEqual([true, false]);
	});

	it('is the one of its load, not one set for the next file since', async () => {
		const host = new HostStorage();
		const [first, next] = [storage(live()), storage(live())];
		host.loading({ storage: first });
		await task();
		host.set(next);
		host.opened(next);
		expect([host.has(first), host.has(next)]).toEqual([true, false]);
		// A second load takes over from the first, and a save of the open file ends neither.
		host.loading({ storage: first });
		host.loading({ storage: next });
		await task();
		host.stored(first);
		expect(host.has(first)).toBe(true);
		host.opened(next);
		expect(host.has(next)).toBe(true);
	});

	it('stays that one while none is set, and when another file does not open', () => {
		const host = new HostStorage();
		const [first, next] = [storage(live()), storage(live())];
		host.opened(first);
		host.set(undefined);
		host.loading({ storage: next });
		expect([host.has(first), host.has(next)]).toEqual([true, false]);
	});

	it('is unknown when the first one was set for a file that did not open', async () => {
		const host = new HostStorage();
		const next = storage(live());
		host.opened(undefined);
		host.set(next);
		host.loading({ storage: next });
		await task();
		host.set(next);
		await task();
		expect(host.has(next)).toBe(false);
	});

	it('is not the one of a load that failed when a file opens without a load', async () => {
		const host = new HostStorage();
		const [failed, next] = [storage(live()), storage(live())];
		host.loading({ storage: failed });
		await task();
		host.loading();
		await task();
		host.opened(next);
		expect([host.has(failed), host.has(next)]).toEqual([false, true]);
	});
});
