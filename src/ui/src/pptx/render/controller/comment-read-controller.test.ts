// @vitest-environment happy-dom
import { IDBFactory, IDBKeyRange } from 'fake-indexeddb';
import type { CommentReadStateProvider } from 'ooxml-core/embedding';
import type { PptxComment } from 'ooxml-core/pptx';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { commentReadKey } from '../../../comments/read-state-key';
import {
	type CommentReadControllerDeps,
	type CommentReadSettings,
	type CommentReadSlide,
	createCommentReadController,
} from './comment-read-controller';

const now = Date.parse('2026-12-26T12:00:00Z');
const at = (minutes: number) => new Date(now + minutes * 60_000).toISOString();
const comment = (
	id: string,
	author: string,
	minutes = -60,
	replies?: PptxComment[],
): PptxComment => ({
	id,
	author,
	text: `${id} by ${author}`,
	createdAt: at(minutes),
	...(replies ? { replies } : {}),
});
const bob = comment('b', 'Bob', -60, [comment('r', 'Cara', -50)]);
const deck = (): CommentReadSlide[] => [
	{ id: 's1', comments: [comment('a', 'Ada'), bob] },
	{ id: 's2', comments: [comment('d', 'Dan')] },
	{ id: 's3' },
];

/** A host store that remembers and can be told to fail. */
function hostStore(read: string[] = []) {
	const known = new Set(read);
	let onRead: ((keys: readonly string[]) => void) | undefined;
	const provider = {
		failing: false,
		known,
		read: vi.fn(async (keys: readonly string[]) => {
			if (provider.failing) throw new Error('offline');
			return keys.filter((key) => known.has(key));
		}),
		markRead: vi.fn(async (keys: readonly string[]) => {
			if (provider.failing) throw new Error('offline');
			for (const key of keys) known.add(key);
		}),
		subscribe: vi.fn((listener: (keys: readonly string[]) => void) => {
			onRead = listener;
			return () => {
				onRead = undefined;
			};
		}),
		clear: vi.fn(async () => known.clear()),
		readElsewhere: (...keys: string[]) => onRead?.(keys),
	} satisfies CommentReadStateProvider & Record<string, unknown>;
	return provider;
}

type View = {
	slides: CommentReadSlide[];
	current: number;
	viewing: boolean;
	author: string | undefined;
	enabled: boolean;
	provider: CommentReadStateProvider | undefined;
	options: CommentReadSettings['options'];
};

const open: { dispose(): void }[] = [];

function start(changes: Partial<View> = {}, options: Partial<View['options']> = {}) {
	const provider = hostStore();
	const view: View = {
		slides: deck(),
		current: 2,
		viewing: true,
		author: 'Ada',
		enabled: true,
		provider,
		options: {
			showUnreadComments: true,
			commentReadTrigger: 'slide',
			rememberReadComments: true,
			...options,
		},
		...changes,
	};
	const announce = vi.fn();
	const deps: CommentReadControllerDeps = {
		slides: () => view.slides,
		currentSlide: () => view.current,
		viewing: () => view.viewing,
		settings: () => ({
			readState: {
				enabled: view.enabled,
				...(view.provider ? { provider: view.provider } : {}),
			},
			options: view.options,
			author: view.author,
		}),
		announce,
	};
	const controller = createCommentReadController(deps);
	open.push(controller);
	const set = (next: Partial<View>) => {
		Object.assign(view, next);
		controller.sync();
	};
	const unread = () => controller.getSnapshot().ribbon?.unread;
	return { controller, provider, view, set, unread, announce };
}

/** Lets the session load and the store answer. */
const settle = async () => {
	await vi.dynamicImportSettled();
	await vi.advanceTimersByTimeAsync(0);
};

beforeEach(() => {
	vi.useFakeTimers({ now, toFake: ['setTimeout', 'clearTimeout', 'Date'] });
	vi.stubGlobal('indexedDB', new IDBFactory());
	vi.stubGlobal('IDBKeyRange', IDBKeyRange);
});
afterEach(() => {
	for (const controller of open.splice(0)) controller.dispose();
	vi.useRealTimers();
	vi.unstubAllGlobals();
	vi.restoreAllMocks();
});

describe('what is unread', () => {
	it('counts others’ comments and replies, once the store has answered', async () => {
		const { controller, unread } = start();
		expect(controller.getSnapshot().ribbon).toBeUndefined();
		controller.sync();
		expect(unread()).toBe(0);
		await settle();
		const state = controller.getSnapshot();
		expect(state.ribbon).toEqual({ unread: 3, showBadge: true });
		expect(state.unreadBySlide).toEqual([2, 1, 0]);
		expect(state.isNew(deck()[0]!.comments![0]!)).toBe(false);
		expect(state.isNew(bob)).toBe(true);
	});

	it('leaves out what the store knows, and marks a read comment for its new reply', async () => {
		const provider = hostStore([commentReadKey(bob)!]);
		const { controller, unread } = start({ provider });
		controller.sync();
		await settle();
		expect(unread()).toBe(2);
		expect(controller.getSnapshot().isNew(bob)).toBe(false);
		expect(controller.getSnapshot().isNewThread(bob)).toBe(true);
	});

	it('asks nobody about a deck with only own, old or undated comments', async () => {
		const provider = hostStore();
		const slides = [
			{
				id: 's1',
				comments: [
					comment('a', 'Ada'),
					comment('o', 'Bob', -60 * 24 * 181),
					{ id: 'u', author: 'Bob', text: 'undated' },
				],
			},
		];
		const { controller, unread } = start({ provider, slides });
		controller.sync();
		await settle();
		expect(unread()).toBe(0);
		expect(provider.subscribe).not.toHaveBeenCalled();
	});

	it('marks a comment as new again when it is edited, not when it is resolved', async () => {
		const { controller, set, unread, view } = start({ current: 1 });
		controller.sync();
		await settle();
		await vi.advanceTimersByTimeAsync(1000);
		expect(unread()).toBe(2);
		const becomes = async (change: Partial<PptxComment>) => {
			const edited = { ...comment('d', 'Dan'), ...change };
			set({ slides: view.slides.map((s) => (s.id === 's2' ? { ...s, comments: [edited] } : s)) });
			await settle();
			return edited;
		};
		set({ current: 2 });
		await becomes({ resolved: true });
		expect(unread()).toBe(2);
		const edited = await becomes({ text: 'edited' });
		expect(unread()).toBe(3);
		expect(controller.getSnapshot().isNew(edited)).toBe(true);
		// Back to the words that were read, and it is read.
		await becomes({});
		expect(unread()).toBe(2);
	});

	it('keeps a comment read that was recorded before the words were', async () => {
		const provider = hostStore([commentReadKey(comment('d', 'Dan'))!]);
		const slides: CommentReadSlide[] = [
			{ id: 's1', comments: [{ ...comment('d', 'Dan'), text: 'since edited' }] },
		];
		const { controller, unread } = start({ slides, current: 0, provider });
		controller.sync();
		await settle();
		expect(unread()).toBe(0);
	});
});
describe('when a comment becomes read', () => {
	it('is after its slide was shown for a second, and it stays marked until the user leaves', async () => {
		const { controller, provider, set, unread } = start({ current: 0 });
		controller.sync();
		await settle();
		await vi.advanceTimersByTimeAsync(999);
		expect(unread()).toBe(3);
		await vi.advanceTimersByTimeAsync(1);
		expect(unread()).toBe(1);
		expect(provider.known.size).toBe(4);
		expect(controller.getSnapshot().isNew(bob)).toBe(true);
		expect(controller.getSnapshot().unreadBySlide).toEqual([0, 1, 0]);
		set({ current: 2 });
		expect(controller.getSnapshot().isNew(bob)).toBe(false);
	});

	it('is not while passing by, presenting or in a hidden window', async () => {
		const { controller, set, unread } = start({ current: 0 });
		controller.sync();
		await settle();
		await vi.advanceTimersByTimeAsync(900);
		set({ current: 1 });
		await vi.advanceTimersByTimeAsync(900);
		set({ current: 0, viewing: false });
		await vi.advanceTimersByTimeAsync(5000);
		expect(unread()).toBe(3);

		const visibility = vi.spyOn(document, 'visibilityState', 'get').mockReturnValue('hidden');
		set({ viewing: true });
		await vi.advanceTimersByTimeAsync(5000);
		expect(unread()).toBe(3);
		visibility.mockReturnValue('visible');
		document.dispatchEvent(new Event('visibilitychange'));
		await vi.advanceTimersByTimeAsync(1000);
		expect(unread()).toBe(1);
	});

	it('is on selection only, with that option, and for the whole thread', async () => {
		const { controller, unread } = start({ current: 0 }, { commentReadTrigger: 'comment' });
		controller.sync();
		await settle();
		await vi.advanceTimersByTimeAsync(5000);
		expect(unread()).toBe(3);
		controller.select('d');
		expect(unread()).toBe(3);
		controller.select('b');
		expect(unread()).toBe(1);
	});

	it('is never by itself, with the manual option', async () => {
		const { controller, unread } = start({ current: 0 }, { commentReadTrigger: 'manual' });
		controller.sync();
		await settle();
		controller.select('b');
		await vi.advanceTimersByTimeAsync(5000);
		expect(unread()).toBe(3);
		controller.markAllRead();
		expect(unread()).toBe(0);
	});
});

describe('Mark All as Read', () => {
	it('covers the whole deck at once, without touching it', async () => {
		const slides = deck();
		const before = structuredClone(slides);
		const { controller, provider, announce, unread } = start({ slides, current: 0 });
		controller.sync();
		await settle();
		controller.markAllRead();
		await settle();
		expect(unread()).toBe(0);
		expect(controller.getSnapshot().isNewThread(bob)).toBe(false);
		expect(provider.known.size).toBe(6);
		expect(announce).toHaveBeenCalledExactlyOnceWith('pptx.comments.allMarkedRead');
		expect(slides).toEqual(before);
	});
});

describe('comments that arrive while the deck is open', () => {
	it('are unread and read out, but not the ones written here', async () => {
		const { controller, set, unread, announce, view } = start({
			author: undefined,
			slides: [{ id: 's1', comments: [] }, { id: 's2' }],
			current: 1,
		});
		controller.sync();
		const mine = comment('m', 'You', 1);
		controller.wrote(mine);
		set({ slides: [{ ...view.slides[0]!, comments: [mine] }, view.slides[1]!] });
		await settle();
		expect(unread()).toBe(0);
		expect(announce).not.toHaveBeenCalled();
		// Someone else without a name is "You" in the file too.
		set({
			slides: [{ ...view.slides[0]!, comments: [mine, comment('p', 'You', 2)] }, view.slides[1]!],
		});
		await settle();
		expect(unread()).toBe(1);
		expect(announce).toHaveBeenCalledExactlyOnceWith('pptx.comments.newArrived');
	});

	it('follows what was read on another device', async () => {
		const { controller, provider, unread } = start();
		controller.sync();
		await settle();
		provider.readElsewhere(commentReadKey(bob)!);
		expect(unread()).toBe(2);
	});
});

describe('settings', () => {
	it('tracks nothing when the host turned it off', async () => {
		const { controller, provider } = start({ enabled: false });
		controller.sync();
		controller.wrote(comment('m', 'Ada'));
		await settle();
		expect(controller.getSnapshot().ribbon).toBeUndefined();
		expect(provider.read).not.toHaveBeenCalled();
		expect(provider.markRead).not.toHaveBeenCalled();
	});

	it('drops the cues, not the command, when the user hides them', async () => {
		const { controller } = start({}, { showUnreadComments: false });
		controller.sync();
		await settle();
		const state = controller.getSnapshot();
		expect(state.ribbon).toEqual({ unread: 3, showBadge: false });
		expect(state.unreadBySlide).toEqual([]);
		expect(state.isNewThread(bob)).toBe(false);
	});

	it('forgets when remembering is turned off, and keeps this session’s when turned on', async () => {
		const { controller, provider, set, unread, view } = start({ current: 0 });
		controller.sync();
		await settle();
		await vi.advanceTimersByTimeAsync(1000);
		expect(provider.known.size).toBe(4);
		set({ options: { ...view.options, rememberReadComments: false } });
		await settle();
		expect(provider.known.size).toBe(0);
		set({ current: 1 });
		await vi.advanceTimersByTimeAsync(1000);
		expect(unread()).toBe(0);
		expect(provider.known.size).toBe(0);
		set({ options: { ...view.options, rememberReadComments: true } });
		await settle();
		expect(provider.known.size).toBe(6);
	});

	it('goes on for the session when the store fails, and asks again later', async () => {
		const { controller, provider, set, unread } = start({ current: 1 });
		provider.failing = true;
		controller.sync();
		await settle();
		// Nothing is claimed to be new while it is not known.
		expect(unread()).toBe(0);
		provider.failing = false;
		set({ viewing: false });
		await settle();
		expect(provider.read).toHaveBeenCalledOnce();
		await vi.advanceTimersByTimeAsync(30_000);
		controller.sync();
		await settle();
		expect(unread()).toBe(3);
		provider.failing = true;
		controller.markAllRead();
		await settle();
		expect(unread()).toBe(0);
	});
});

it('does no work while nothing it reads changed', async () => {
	const { controller, provider } = start();
	controller.sync();
	await settle();
	const state = controller.getSnapshot();
	const listener = vi.fn();
	controller.subscribe(listener);
	for (let index = 0; index < 5; index++) controller.sync();
	await settle();
	expect(controller.getSnapshot()).toBe(state);
	expect(listener).not.toHaveBeenCalled();
	expect(provider.read).toHaveBeenCalledOnce();
});

it('keeps it on this device without a host store, for the next time the deck opens', async () => {
	vi.useRealTimers();
	const recent = [{ id: 's1', comments: [{ ...bob, createdAt: new Date().toISOString() }] }];
	const slides = [{ id: 's0' }, ...recent];
	const first = start({ provider: undefined, slides, current: 0 });
	first.controller.sync();
	await vi.waitFor(() => expect(first.unread()).toBe(2));
	first.controller.markAllRead();
	first.controller.dispose();

	// The same comments in a deck opened later, with one more.
	const later = {
		id: 's2',
		comments: [{ ...comment('d', 'Dan'), createdAt: new Date().toISOString() }],
	};
	const second = start({ provider: undefined, slides: [...slides, later], current: 0 });
	second.controller.sync();
	await vi.waitFor(() => expect(second.unread()).toBe(1));
	expect(second.controller.getSnapshot().unreadBySlide).toEqual([0, 0, 1]);
	const names = (await indexedDB.databases()).map(({ name }) => name);
	expect(names).toEqual(['ooxml-comment-read']);
});

it('starts again after a dispose, as when a framework mounts a component twice', async () => {
	const { controller, unread } = start();
	controller.sync();
	await settle();
	controller.dispose();
	controller.sync();
	await settle();
	expect(unread()).toBe(3);
	controller.markAllRead();
	expect(unread()).toBe(0);
});
