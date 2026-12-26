import { afterEach, expect, it, vi } from 'vitest';

/** The channel of one browser: every open one gets what another one posts. */
class Channel {
	static open = new Set<Channel>();
	static said: unknown[] = [];
	onmessage: ((event: { data: unknown }) => void) | null = null;
	constructor() {
		Channel.open.add(this);
	}
	postMessage(data: unknown): void {
		Channel.said.push(data);
		for (const other of Channel.open) if (other !== this) other.onmessage?.({ data });
	}
	close(): void {
		Channel.open.delete(this);
	}
}

/** The module as another window has it. */
const openWindow = async () => {
	vi.resetModules();
	return import('./element-copy-signal');
};

afterEach(() => {
	vi.unstubAllGlobals();
	vi.resetModules();
	Channel.open.clear();
	Channel.said = [];
});

it('tells windows that are open and those that open later, and nothing about what was copied', async () => {
	vi.stubGlobal('BroadcastChannel', Channel);
	const first = await openWindow();
	const second = await openWindow();
	const stop = first.listenForCopiedElements();
	second.listenForCopiedElements();
	expect(first.wereElementsCopied()).toBe(false);
	second.signalElementsCopied();
	expect(first.wereElementsCopied()).toBe(true);
	const third = await openWindow();
	third.listenForCopiedElements();
	expect(third.wereElementsCopied()).toBe(true);
	expect(new Set(Channel.said)).toStrictEqual(new Set(['asked', 'copied']));
	stop();
	expect(Channel.open.size).toBe(2);
});

it('works in one window alone where the browser has no channel', async () => {
	vi.stubGlobal('BroadcastChannel', undefined);
	const { listenForCopiedElements, signalElementsCopied, wereElementsCopied } = await openWindow();
	listenForCopiedElements()();
	signalElementsCopied();
	expect(wereElementsCopied()).toBe(true);
});
