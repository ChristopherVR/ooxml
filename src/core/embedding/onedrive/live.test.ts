import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { DocumentLiveEvent } from '../storage';
import { createTestDrive } from './__fixtures__/graph';
import { createOneDriveSession, OneDriveConflictError } from './index';
import type { OneDriveLiveOptions, OneDriveMergeInput, OneDriveSocket } from './index';

type Values = Record<string, number>;
const encode = (value: Values) => new TextEncoder().encode(JSON.stringify(value));
const decode = (value: Uint8Array) => JSON.parse(new TextDecoder().decode(value)) as Values;
/** Three-way over the keys; the same key changed twice is a conflict. */
const merge = ({ base, local, remote }: Pick<OneDriveMergeInput, 'base' | 'local' | 'remote'>) => {
	const [from, mine, theirs] = [base.bytes, local, remote.bytes].map(decode) as [
		Values,
		Values,
		Values,
	];
	const result: Values = {};
	for (const key of new Set([...Object.keys(mine), ...Object.keys(theirs)])) {
		if (mine[key] !== from[key] && theirs[key] !== from[key] && mine[key] !== theirs[key])
			return { status: 'unresolved' as const, issues: [key] };
		result[key] = mine[key] === from[key] ? theirs[key]! : mine[key]!;
	}
	return { status: 'merged' as const, bytes: encode(result) };
};

let sockets: TestSocket[] = [];
class TestSocket implements OneDriveSocket {
	sent: string[] = [];
	isClosed = false;
	onclose: ((event: never) => void) | null = null;
	onerror: ((event: never) => void) | null = null;
	onmessage: ((event: { data: unknown }) => void) | null = null;
	constructor(readonly url: string) {
		sockets.push(this);
	}
	send(data: string) {
		this.sent.push(data);
	}
	close() {
		this.isClosed = true;
	}
	say(data: string) {
		this.onmessage?.({ data });
	}
	accept() {
		this.say('0{"sid":"s","pingInterval":25000,"pingTimeout":20000}');
		this.say('40/abc/callback,{"sid":"n"}');
	}
	notify() {
		this.say('42/abc/callback,["notification",{}]');
	}
}

const live: OneDriveLiveOptions = { WebSocket: TestSocket, pollMs: 10_000 };
const settle = (ms = 0) => vi.advanceTimersByTimeAsync(ms);

async function open(options: OneDriveLiveOptions | boolean = live, start: Values = { a: 0, b: 0 }) {
	const drive = createTestDrive({ bytes: encode(start), name: 'Report.docx' });
	const session = createOneDriveSession(drive.client, await drive.client.open(drive.shareUrl), {
		merge,
		live: options,
	});
	const events: DocumentLiveEvent[] = [];
	const count = (part: string) => drive.requests.filter(({ url }) => url.includes(part)).length;
	return {
		drive,
		session,
		live: session.storage.live!,
		events,
		news: () => events.filter(({ type }) => type === 'changed').length,
		connection: () =>
			events.flatMap((event) => (event.type === 'connection' ? [event.connection] : [])).at(-1),
		async watch() {
			const stop = session.storage.live!.watch((event) => events.push(event));
			await vi.waitFor(() => expect(events).not.toHaveLength(0));
			await settle();
			return stop;
		},
		asked: () => count('?$select=id,name,eTag'),
		downloads: () => count('/download/'),
		uploads: () => count('/createUploadSession'),
	};
}

beforeEach(() => {
	sockets = [];
	vi.useFakeTimers();
	vi.spyOn(Math, 'random').mockReturnValue(0.5);
});
afterEach(() => {
	vi.useRealTimers();
	vi.restoreAllMocks();
});

describe('the newest version, combined and never written', () => {
	it('is offered only when the host turned live changes on', async () => {
		expect((await open(false)).live).toBeUndefined();
		expect((await open(true)).live).toBeDefined();
	});

	it('says nothing when nobody changed the file', async () => {
		const file = await open();
		await expect(file.live.pull(undefined)).resolves.toBeUndefined();
		await expect(file.live.pull(encode({ a: 1, b: 0 }))).resolves.toBeUndefined();
		// OneDrive touched the file: a new revision, the same content.
		file.drive.touch();
		await expect(file.live.pull(undefined)).resolves.toBeUndefined();
		expect(file.downloads()).toBe(1);
		// The revision was taken over, so the next save is not refused once first.
		await file.session.save(encode({ a: 1, b: 0 }));
		expect(file.uploads()).toBe(1);
	});

	it('gives an unedited document the stored file as it is', async () => {
		const file = await open();
		file.drive.changeRemotely(encode({ a: 0, b: 2 }));
		const version = (await file.live.pull(undefined))!;
		expect(decode(version.bytes)).toEqual({ a: 0, b: 2 });
		expect(version).toMatchObject({ hasUnsaved: false, fileName: 'Report.docx' });
		version.shown();
		await expect(file.live.pull(undefined)).resolves.toBeUndefined();
		expect(file.uploads()).toBe(0);
	});

	it('combines unsaved edits, and saves them on top of what was shown', async () => {
		const file = await open();
		file.drive.changeRemotely(encode({ a: 0, b: 2 }));
		const version = (await file.live.pull(encode({ a: 1, b: 0 })))!;
		expect(decode(version.bytes)).toEqual({ a: 1, b: 2 });
		expect(version.hasUnsaved).toBe(true);
		expect(decode(file.drive.getBytes())).toEqual({ a: 0, b: 2 });
		version.shown();
		// The user takes the change of the other person back on purpose. That is an edit of theirs.
		await file.session.save(encode({ a: 1, b: 0 }));
		expect(decode(file.drive.getBytes())).toEqual({ a: 1, b: 0 });
		expect(file.uploads()).toBe(1);
	});

	it('keeps the edits of others when the editor could not show them', async () => {
		const file = await open();
		file.drive.changeRemotely(encode({ a: 0, b: 2 }));
		await file.live.pull(encode({ a: 1, b: 0 }));
		await file.session.save(encode({ a: 3, b: 0 }));
		expect(decode(file.drive.getBytes())).toEqual({ a: 3, b: 2 });
	});

	it('does not let a version shown late undo what a save learned', async () => {
		const file = await open();
		file.drive.changeRemotely(encode({ a: 0, b: 2 }));
		const version = (await file.live.pull(encode({ a: 1, b: 0 })))!;
		await file.session.save(encode({ a: 1, b: 0 }));
		version.shown();
		await file.session.save(encode({ a: 5, b: 2 }));
		expect(decode(file.drive.getBytes())).toEqual({ a: 5, b: 2 });
	});

	it('works while the file is locked, and reads a version once', async () => {
		const file = await open();
		file.drive.setLocked(true);
		file.drive.changeRemotely(encode({ a: 0, b: 2 }));
		await expect(file.session.save(encode({ a: 1, b: 0 }))).rejects.toBeDefined();
		const downloads = file.downloads();
		for (const a of [1, 2, 3])
			expect(decode((await file.live.pull(encode({ a, b: 0 })))!.bytes)).toEqual({ a, b: 2 });
		expect(file.downloads()).toBe(downloads + 1);
	});

	it('rejects with the conflict and keeps both versions', async () => {
		const file = await open();
		file.drive.changeRemotely(encode({ a: 7, b: 0 }));
		const failure: unknown = await file.live.pull(encode({ a: 1, b: 0 })).catch((e: unknown) => e);
		expect(failure).toBeInstanceOf(OneDriveConflictError);
		const { conflict } = failure as OneDriveConflictError;
		expect(decode(conflict.local)).toEqual({ a: 1, b: 0 });
		expect(decode(conflict.remote.bytes)).toEqual({ a: 7, b: 0 });
		expect(conflict.issues).toEqual(['a']);
	});
});

describe('noticing changes', () => {
	it('asks at an interval, once per newer version, and stops', async () => {
		const file = await open({ ...live, notifications: false });
		const stop = await file.watch();
		await settle(30_000);
		expect(file.asked()).toBe(3);
		expect(file.news()).toBe(0);
		file.drive.changeRemotely(encode({ a: 0, b: 1 }));
		await settle(30_000);
		expect(file.news()).toBe(1);
		file.drive.changeRemotely(encode({ a: 0, b: 2 }));
		await settle(10_000);
		expect(file.news()).toBe(2);
		stop();
		const asked = file.asked();
		await settle(600_000);
		expect(file.asked()).toBe(asked);
		expect(sockets).toHaveLength(0);
	});

	it('hears of a change at once from the notification service', async () => {
		const file = await open();
		const stop = await file.watch();
		await vi.waitFor(() => expect(sockets).toHaveLength(1));
		const [socket] = sockets as [TestSocket];
		expect(socket.url).toBe('wss://notify.test/socket.io/?key=1&EIO=4&transport=websocket');
		socket.accept();
		expect(socket.sent).toEqual(['40/abc/callback,']);
		expect(file.connection()).toBe('push');
		await settle(2_500);
		file.drive.changeRemotely(encode({ a: 0, b: 1 }));
		// A save makes several; more of them must not put the question off.
		for (let index = 0; index < 5; index++) {
			socket.notify();
			await settle(100);
		}
		expect(file.news()).toBe(1);
		socket.say('2');
		expect(socket.sent.at(-1)).toBe('3');
		// Nobody is asked every ten seconds any more.
		const asked = file.asked();
		await settle(40_000);
		expect(file.asked() - asked).toBeLessThanOrEqual(1);
		stop();
		expect(socket.isClosed).toBe(true);
	});

	it('never asks more than once in two seconds, however often it is notified', async () => {
		const file = await open();
		await file.watch();
		await vi.waitFor(() => expect(sockets).toHaveLength(1));
		sockets[0]!.accept();
		await settle(2_500);
		const asked = file.asked();
		for (let index = 0; index < 150; index++) {
			if (index % 100 === 0) sockets[0]!.say('2');
			sockets[0]!.notify();
			await settle(200);
		}
		expect(file.asked() - asked).toBeGreaterThan(10);
		expect(file.asked() - asked).toBeLessThanOrEqual(16);
	});

	it('loses no notification that comes while it asks', async () => {
		const file = await open();
		await file.watch();
		await vi.waitFor(() => expect(sockets).toHaveLength(1));
		sockets[0]!.accept();
		await settle(2_500);
		file.drive.setDelay(500);
		const asked = file.asked();
		sockets[0]!.notify();
		await vi.waitFor(() => expect(file.asked()).toBe(asked + 1));
		file.drive.changeRemotely(encode({ a: 0, b: 1 }));
		sockets[0]!.notify();
		await settle(3_500);
		expect(file.news()).toBe(1);
	});

	it('sends no token and no document content to the notification service', async () => {
		const file = await open();
		await file.watch();
		await vi.waitFor(() => expect(sockets).toHaveLength(1));
		sockets[0]!.accept();
		await settle(1_000);
		const seen = JSON.stringify([sockets[0]!.url, sockets[0]!.sent]);
		for (const secret of ['test-token', 'Report', 'item']) expect(seen).not.toContain(secret);
	});

	it('goes back to asking when the connection ends, and connects again', async () => {
		const file = await open();
		await file.watch();
		await vi.waitFor(() => expect(sockets).toHaveLength(1));
		sockets[0]!.accept();
		sockets[0]!.onclose?.({} as never);
		expect(file.connection()).toBe('poll');
		await settle(11_000);
		expect(sockets).toHaveLength(2);
		sockets[1]!.accept();
		expect(file.connection()).toBe('push');
		// A heartbeat that stays away ends it as well.
		await settle(46_000);
		expect(sockets[1]!.isClosed).toBe(true);
	});

	it.each([
		['refuses the namespace', '44/abc/callback,{"message":"Invalid namespace"}'],
		['speaks something else', '0not json'],
	])('only asks when the service %s every time', async (_name, answer) => {
		const file = await open();
		await file.watch();
		for (let index = 0; index < 8; index++) {
			for (const socket of sockets.filter(({ isClosed }) => !isClosed)) {
				socket.say('0{"sid":"s"}');
				socket.say(answer);
			}
			await settle(200_000);
		}
		expect(sockets.length).toBeLessThanOrEqual(4);
		expect(file.connection()).toBe('poll');
		file.drive.changeRemotely(encode({ a: 0, b: 1 }));
		await settle(11_000);
		expect(file.news()).toBe(1);
	});

	it('leaves Graph alone for as long as it asks, then goes on', async () => {
		const file = await open({ ...live, notifications: false });
		await file.watch();
		file.drive.failWith(new Response('{}', { status: 429, headers: { 'Retry-After': '90' } }));
		await settle(11_000);
		expect(file.connection()).toBe('offline');
		const { length } = file.drive.requests;
		await settle(85_000);
		expect(file.drive.requests).toHaveLength(length);
		file.drive.failWith(undefined);
		file.drive.changeRemotely(encode({ a: 0, b: 1 }));
		await settle(10_000);
		expect(file.connection()).toBe('poll');
		expect(file.news()).toBe(1);
	});
});
