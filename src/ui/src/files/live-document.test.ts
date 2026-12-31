import type { DocumentLiveVersion, StorageMerger } from 'ooxml-core/embedding';
import { sharedFile } from './__fixtures__/shared-file';
import { createLiveDocument, type LiveDocumentHost, type LiveStatus } from './live-document';
import { liveText } from './live-text';

type Values = Record<string, number>;
const encode = (value: Values) => new TextEncoder().encode(JSON.stringify(value));
const decode = (value: Uint8Array) => JSON.parse(new TextDecoder().decode(value)) as Values;
const merge: StorageMerger = ({ base, local, remote }) => {
	const [from, mine, theirs] = [decode(base.bytes), decode(local), decode(remote.bytes)];
	const result: Values = {};
	for (const key of new Set([...Object.keys(mine), ...Object.keys(theirs)])) {
		if (mine[key] !== from[key] && theirs[key] !== from[key] && mine[key] !== theirs[key])
			return { status: 'unresolved', issues: [key] };
		result[key] = mine[key] === from[key] ? theirs[key]! : mine[key]!;
	}
	return { status: 'merged', bytes: encode(result) };
};

beforeEach(() => void vi.useFakeTimers());
afterEach(() => void vi.useRealTimers());

/** A tiny editor of a JSON file that others can change. */
function setup(more: Partial<LiveDocumentHost> = {}) {
	const start = { a: 0, b: 0 };
	const file = sharedFile('Report.docx', 'docx', encode(start));
	const shared = sharedFile('Report.docx', 'docx', encode(start), { isLive: true });
	expect(file.opened.storage.live).toBeUndefined();
	const { storage } = shared.opened;
	const editor = { content: start as Values, dirty: false, revision: 0, busy: false };
	const states: LiveStatus['state'][] = [];
	const shown: DocumentLiveVersion[] = [];
	const host: LiveDocumentHost = {
		live: storage.live!,
		merge,
		isDirty: () => editor.dirty,
		isBusy: () => editor.busy,
		canSave: () => true,
		revision: () => editor.revision,
		snapshot: async () => encode(editor.content),
		async show(version) {
			shown.push(version);
			editor.content = decode(version.bytes);
			editor.dirty = version.hasUnsaved;
			editor.revision++;
		},
		async save() {
			const { revision } = editor;
			const result = await storage.save(encode(editor.content), {
				fileName: 'Report.docx',
				mimeType: '',
				reason: 'save',
				merge,
			});
			if (editor.revision !== revision) return false;
			editor.dirty = false;
			if (!result?.stored) return false;
			editor.content = decode(result.stored.bytes);
			editor.revision++;
			result.stored.shown();
			return true;
		},
		changed: ({ state }) => void states.push(state),
		...more,
	};
	const document = createLiveDocument(host);
	return {
		shared,
		host,
		editor,
		states,
		shown,
		document,
		edit(change: Values) {
			editor.content = { ...editor.content, ...change };
			editor.dirty = true;
			editor.revision++;
			document.edited();
		},
		stored: () => decode(shared.stored()),
	};
}
const pass = (ms: number) => vi.advanceTimersByTimeAsync(ms);

it('shows what others store in a document that is only read', async () => {
	const { shared, editor, document, shown } = setup();
	shared.changeRemotely(encode({ a: 0, b: 4 }));
	await pass(1_000);
	expect(editor.content).toEqual({ a: 0, b: 4 });
	expect(shown[0]!.hasUnsaved).toBe(false);
	expect(shared.saves()).toBe(0);
	expect(document.status).toEqual({
		state: 'live',
		connection: 'push',
		received: 1,
		waiting: false,
	});
});

it('saves after a pause, and at the latest after a while of steady typing', async () => {
	const { shared, edit, stored, document } = setup();
	edit({ a: 1 });
	expect(document.status.state).toBe('pending');
	await pass(1_900);
	expect(shared.saves()).toBe(0);
	await pass(200);
	expect(stored()).toEqual({ a: 1, b: 0 });
	expect(document.status.state).toBe('live');
	for (let index = 0; index < 32; index++) {
		edit({ a: index });
		await pass(500);
	}
	expect(shared.saves()).toBe(2);
});

it('brings two people together without either losing an edit', async () => {
	const { shared, edit, editor, stored } = setup();
	edit({ a: 1 });
	shared.changeRemotely(encode({ a: 0, b: 2 }));
	await pass(900);
	// Shown before the save, with the own edit still in it.
	expect(editor).toMatchObject({ content: { a: 1, b: 2 }, dirty: true });
	await pass(2_000);
	expect(stored()).toEqual({ a: 1, b: 2 });
	expect(editor.dirty).toBe(false);
});

it('counts a version that came with a save, once', async () => {
	const { shared, edit, editor, stored, document, host } = setup({
		changed({ state }) {
			// Others are faster than the save that starts now.
			if (state === 'saving' && !shared.saves()) shared.changeRemotely(encode({ a: 0, b: 2 }));
		},
	});
	const save = vi.spyOn(host, 'save');
	edit({ a: 1 });
	await pass(10_000);
	expect(stored()).toEqual({ a: 1, b: 2 });
	expect(editor).toMatchObject({ content: { a: 1, b: 2 }, dirty: false });
	expect(document.status).toMatchObject({ state: 'live', received: 1 });
	edit({ a: 3 });
	await pass(10_000);
	expect(save).toHaveBeenCalledTimes(2);
	expect(document.status).toMatchObject({ state: 'live', received: 1 });
});

it('never touches the document while the user types or is busy', async () => {
	const { shared, edit, editor, shown } = setup();
	shared.changeRemotely(encode({ a: 0, b: 2 }));
	for (let index = 0; index < 10; index++) {
		edit({ a: index });
		await pass(500);
	}
	expect(shown).toHaveLength(0);
	editor.busy = true;
	await pass(30_000);
	expect(shown).toHaveLength(0);
	expect(shared.saves()).toBe(0);
	editor.busy = false;
	await pass(3_000);
	expect(editor.content).toEqual({ a: 9, b: 2 });
});

it('asks for the version again when an edit came while it was read', async () => {
	const live = setup();
	const { shared, edit, editor, shown } = live;
	const pull = vi.spyOn(shared.opened.storage.live!, 'pull');
	pull.mockImplementationOnce(async (bytes, options) => {
		pull.mockRestore();
		const version = await shared.opened.storage.live!.pull(bytes, options);
		edit({ a: 8 });
		return version;
	});
	shared.changeRemotely(encode({ a: 0, b: 2 }));
	await pass(700);
	expect(shown).toHaveLength(0);
	await pass(5_000);
	expect(editor.content).toEqual({ a: 8, b: 2 });
	expect(live.stored()).toEqual({ a: 8, b: 2 });
});

it('keeps receiving while Office locks the file, and saves once it is free', async () => {
	const { shared, edit, editor, document, stored } = setup();
	shared.lock(true);
	edit({ a: 1 });
	await pass(2_500);
	expect(document.status.state).toBe('locked');
	shared.changeRemotely(encode({ a: 0, b: 2 }));
	await pass(1_000);
	expect(editor).toMatchObject({ content: { a: 1, b: 2 }, dirty: true });
	expect(document.status.state).toBe('locked');
	expect(stored()).toEqual({ a: 0, b: 2 });
	shared.lock(false);
	await pass(120_000);
	expect(stored()).toEqual({ a: 1, b: 2 });
	expect(document.status.state).toBe('live');
});

it('tells of a conflict once, and goes on after it is settled', async () => {
	const { shared, edit, editor, document, states } = setup();
	edit({ a: 1 });
	shared.changeRemotely(encode({ a: 5, b: 0 }));
	await pass(60_000);
	expect(document.status.state).toBe('conflict');
	expect(states.filter((state) => state === 'conflict')).toHaveLength(1);
	expect(editor.content).toEqual({ a: 1, b: 0 });
	expect(shared.saves()).toBe(0);
	// The user takes the edit back: the other version can be shown after all.
	edit({ a: 0 });
	await pass(12_000);
	expect(editor.content).toEqual({ a: 5, b: 0 });
	expect(document.status.state).toBe('live');
});

it('goes on after File > Save settled a conflict', async () => {
	const { shared, edit, editor, document } = setup();
	edit({ a: 1 });
	shared.changeRemotely(encode({ a: 5, b: 0 }));
	await pass(5_000);
	expect(document.status.state).toBe('conflict');
	editor.dirty = false;
	document.saved();
	expect(document.status.state).toBe('live');
});

it('does not store a document over and over that stays unsaved', async () => {
	const save = vi.fn(async () => {});
	const { edit } = setup({ save });
	edit({ a: 1 });
	await pass(300_000);
	expect(save).toHaveBeenCalledTimes(1);
	edit({ a: 2 });
	await pass(3_000);
	expect(save).toHaveBeenCalledTimes(2);
});

it('waits longer after each failed save, and keeps the edits', async () => {
	const save = vi.fn(async () => {
		throw new Error('unreachable');
	});
	const { edit, editor, document } = setup({ save });
	edit({ a: 1 });
	await pass(2_100);
	expect(document.status.state).toBe('offline');
	await pass(60_000);
	expect(save.mock.calls.length).toBeLessThanOrEqual(5);
	expect(editor).toMatchObject({ content: { a: 1 }, dirty: true });
});

it('never saves a read-only document but goes on showing changes', async () => {
	const { shared, edit, editor } = setup({ canSave: () => false });
	edit({ a: 1 });
	shared.changeRemotely(encode({ a: 0, b: 2 }));
	await pass(60_000);
	expect(shared.saves()).toBe(0);
	expect(editor.content).toEqual({ a: 1, b: 2 });
});

it('AutoSave off stops both ways, and on catches up', async () => {
	const { shared, edit, editor, document } = setup();
	document.setEnabled(false);
	expect(document.status.state).toBe('off');
	expect(shared.followers()).toBe(0);
	shared.changeRemotely(encode({ a: 0, b: 2 }));
	edit({ a: 1 });
	await pass(60_000);
	expect(shared.saves()).toBe(0);
	expect(editor.content).toEqual({ a: 1, b: 0 });
	document.setEnabled(true);
	await pass(5_000);
	expect(shared.followers()).toBe(1);
	expect(editor).toMatchObject({ content: { a: 1, b: 2 }, dirty: false });
});

it('does nothing after it was stopped', async () => {
	const { shared, edit, editor, document, states } = setup();
	edit({ a: 1 });
	document.stop();
	const { length } = states;
	shared.changeRemotely(encode({ a: 0, b: 2 }));
	await pass(60_000);
	expect(shared.saves()).toBe(0);
	expect(shared.followers()).toBe(0);
	expect(editor.content).toEqual({ a: 1, b: 0 });
	expect(states).toHaveLength(length);
});

it('is never up to date while there are unsaved edits, even where only the user can save', async () => {
	const { shared, edit, editor, document, states } = setup({ canSave: () => false });
	edit({ a: 1 });
	states.length = 0;
	shared.changeRemotely(encode({ a: 0, b: 2 }));
	await pass(5_000);
	expect(editor).toMatchObject({ content: { a: 1, b: 2 }, dirty: true });
	expect(states).not.toContain('live');
	expect(document.status.state).toBe('pending');
	// The user saved, and the editor says so.
	editor.dirty = false;
	document.refresh();
	expect(document.status.state).toBe('live');
});

it('saves for somebody who types on while every version comes too late', async () => {
	const { shared, edit, host, stored } = setup();
	const { pull } = host.live;
	vi.spyOn(host.live, 'pull').mockImplementation(async (...input) => {
		await new Promise((resolve) => setTimeout(resolve, 900));
		return pull(...input);
	});
	const pulls = () => vi.mocked(host.live.pull).mock.calls.length;
	for (let index = 0; index < 100; index++) {
		if (index % 10 === 0) shared.changeRemotely(encode({ ...stored(), b: index }));
		edit({ a: index });
		await pass(1_200);
	}
	expect(shared.saves()).toBeGreaterThanOrEqual(5);
	expect(pulls()).toBeLessThan(60);
});

it('leaves the storage alone for as long as it asks, for saving and for receiving', async () => {
	const save = vi.fn(async () => {
		throw Object.assign(new Error('busy'), { retryAfterMs: 600_000 });
	});
	const { shared, edit, document, host } = setup({ save });
	const pull = vi.spyOn(host.live, 'pull');
	edit({ a: 1 });
	await pass(2_100);
	expect(save).toHaveBeenCalledTimes(1);
	shared.changeRemotely(encode({ a: 0, b: 2 }));
	edit({ a: 2 });
	await pass(590_000);
	expect(save).toHaveBeenCalledTimes(1);
	expect(pull).not.toHaveBeenCalled();
	await pass(20_000);
	expect(pull).toHaveBeenCalled();
	// A save of the user that worked ends the wait.
	document.saved();
	await pass(2_100);
	expect(save.mock.calls.length).toBeGreaterThan(1);
});

it('waits without a word when the host cannot do it now', async () => {
	let isReady = false;
	const { shared, edit, states, host } = setup();
	const { save } = host;
	host.save = async () => {
		if (!isReady) throw Object.assign(new Error('not now'), { code: 'busy' });
		await save();
	};
	edit({ a: 1 });
	await pass(10_000);
	expect(states).not.toContain('offline');
	isReady = true;
	await pass(20_000);
	expect(shared.saves()).toBe(1);
});

it('is not locked any more once the edits of a locked file are gone', async () => {
	const { shared, edit, editor, document } = setup();
	shared.lock(true);
	edit({ a: 1 });
	await pass(2_100);
	expect(document.status.state).toBe('locked');
	shared.lock(false);
	// Somebody else stored the same.
	shared.changeRemotely(encode({ a: 1, b: 0 }));
	await pass(5_000);
	expect(editor.dirty).toBe(false);
	expect(document.status.state).toBe('live');
});

it('does not count a version that says nothing new', async () => {
	const { shared, document } = setup({ show: async () => false });
	shared.changeRemotely(encode({ a: 0, b: 2 }));
	await pass(2_000);
	expect(document.status).toMatchObject({ state: 'live', received: 0 });
});

it('speaks every language of the editors', () => {
	for (const locale of ['en', 'fr', 'es', 'de', 'zh-CN', 'ja', 'ko']) {
		const text = liveText(locale, 'Contoso');
		expect(text.lang).toBe(locale);
		expect(text.t('live')).toContain('Contoso');
		expect(
			text.notice({ state: 'locked', connection: 'push', received: 0, waiting: false }),
		).toContain('Contoso');
		expect(
			text.notice({ state: 'live', connection: 'push', received: 0, waiting: false }),
		).toBeUndefined();
	}
});

describe('while versions are held back', () => {
	function held(more: Partial<LiveDocumentHost> = {}) {
		const hold = { isOn: true };
		const statuses: LiveStatus[] = [];
		const editor = setup({
			isHeld: () => hold.isOn,
			changed: (status) => void statuses.push(status),
			...more,
		});
		return { ...editor, hold, statuses };
	}

	it('tells that one waits, and shows it as soon as the hold ends', async () => {
		const { shared, document, shown, statuses, hold } = held();
		await pass(5_000);
		expect(document.status.waiting).toBe(false);
		shared.changeRemotely(encode({ a: 0, b: 2 }));
		await pass(60_000);
		expect(shown).toHaveLength(0);
		expect(document.status).toMatchObject({ state: 'live', waiting: true, received: 0 });
		expect(statuses.filter(({ waiting }) => waiting)).toHaveLength(1);
		hold.isOn = false;
		await pass(900);
		expect(shown).toHaveLength(1);
		expect(document.status).toMatchObject({ waiting: false, received: 1 });
	});

	it('does not save, so nothing newer can be written over or stored unseen', async () => {
		const { shared, document, edit, editor, hold, stored } = held();
		edit({ a: 1 });
		shared.changeRemotely(encode({ a: 0, b: 2 }));
		await pass(120_000);
		expect(shared.saves()).toBe(0);
		expect(editor).toMatchObject({ content: { a: 1, b: 0 }, dirty: true });
		expect(document.status).toMatchObject({ state: 'pending', waiting: true });
		hold.isOn = false;
		await pass(5_000);
		expect(stored()).toEqual({ a: 1, b: 2 });
		expect(editor).toMatchObject({ content: { a: 1, b: 2 }, dirty: false });
		expect(shared.saves()).toBe(1);
	});

	it('lets through the one that is asked for, and holds back the next', async () => {
		const { shared, document, edit, editor, shown } = held();
		document.updateNow();
		edit({ a: 1 });
		shared.changeRemotely(encode({ a: 0, b: 2 }));
		await pass(2_000);
		expect(shown).toHaveLength(0);
		document.updateNow();
		await pass(1_000);
		expect(editor).toMatchObject({ content: { a: 1, b: 2 }, dirty: true });
		expect(document.status).toMatchObject({ waiting: false, received: 1 });
		shared.changeRemotely(encode({ a: 0, b: 3 }));
		await pass(60_000);
		expect(shown).toHaveLength(1);
		expect(document.status.waiting).toBe(true);
		expect(shared.saves()).toBe(0);
	});

	it('does not claim that one waits when it only may be so', async () => {
		const { document } = held();
		document.setEnabled(false);
		document.setEnabled(true);
		await pass(5_000);
		expect(document.status.waiting).toBe(false);
	});

	it('goes on holding what was asked for and cannot be shown', async () => {
		let isPossible = false;
		const { shared, document, shown, hold } = held({
			async show(version) {
				if (!isPossible) throw Object.assign(new Error('not now'), { code: 'busy' });
				shown.push(version);
			},
		});
		shared.changeRemotely(encode({ a: 0, b: 2 }));
		await pass(2_000);
		document.updateNow();
		await pass(2_000);
		expect(document.status).toMatchObject({ state: 'live', waiting: true });
		isPossible = true;
		await pass(30_000);
		expect(shown).toHaveLength(0);
		hold.isOn = false;
		await pass(1_000);
		expect(shown).toHaveLength(1);
	});

	it('asks again for one that a hold stopped halfway, without another word from the storage', async () => {
		const { shared, document, shown, hold, editor } = held({
			async show(version) {
				await new Promise((resolve) => setTimeout(resolve, 300));
				if (hold.isOn) throw new Error('a show began');
				shown.push(version);
				editor.content = decode(version.bytes);
			},
		});
		hold.isOn = false;
		shared.changeRemotely(encode({ a: 0, b: 2 }));
		await pass(100);
		hold.isOn = true;
		await pass(5_000);
		expect(shown).toHaveLength(0);
		expect(document.status).toMatchObject({ state: 'live', waiting: true });
		hold.isOn = false;
		await pass(1_000);
		expect(shown).toHaveLength(1);
		expect(editor.content).toEqual({ a: 0, b: 2 });
	});
});
