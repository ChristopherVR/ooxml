// @vitest-environment jsdom
/** What others store arrives in the open presentation, and the edits made here are stored. */
import { createPresentationFromOutline, mergePptxSnapshots } from 'ooxml-core/pptx';
import type { PptxElement } from 'ooxml-core/pptx';
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';

import { conflictDialog, sharedFile } from '../../files/__fixtures__/shared-file';
import { takeAutosaveRecovery } from '../render/autosave-recovery';
import { titleBarLiveView } from '../render/controller/live-document-controller';
import { presentationProjects } from '../render/vba-save';
import {
	edit,
	liveEditor,
	readSlides,
	remotely,
	shapeText,
	texts,
	withText,
	write,
} from './__fixtures__/live-editor';

type Editor = Awaited<ReturnType<typeof liveEditor>>;
let open: Editor[] = [];

// Both load on demand, which takes real time.
beforeAll(async () => {
	await import('./live-session');
	const bytes = new Uint8Array();
	await mergePptxSnapshots(bytes, bytes, bytes).catch(() => undefined);
});
beforeEach(() => void vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout', 'Date'] }));
afterEach(() => {
	for (const editor of open) editor.close();
	open = [];
	vi.useRealTimers();
});

const deck = () =>
	createPresentationFromOutline([
		{ title: 'One', bullets: ['First point'] },
		{ title: 'Two', bullets: ['Second point'] },
		{ title: 'Three', bullets: ['Third point'] },
	] as never);

/** Lets time pass, and the work that is not on a timer. */
async function pass(ms: number): Promise<void> {
	for (let left = ms; left > 0; left -= 100) {
		await vi.advanceTimersByTimeAsync(100);
		await new Promise((resume) => setImmediate(resume));
	}
}
async function until(isTrue: () => boolean, what = 'the condition'): Promise<void> {
	for (let tries = 0; tries < 600; tries += 1) {
		if (isTrue()) return;
		await pass(100);
	}
	throw new Error(`${what} was not met`);
}
async function start(...input: Parameters<typeof liveEditor> | []): Promise<Editor> {
	const editor = await liveEditor(input[0] ?? (await deck()), input[1]);
	open.push(editor);
	if (input[1]?.isLive !== false)
		await until(() => editor.live.getSnapshot().status !== undefined, 'the start');
	return editor;
}
const stateOf = (editor: Editor) => editor.live.getSnapshot().status?.state;
const received = (editor: Editor) => editor.live.getSnapshot().status?.received ?? 0;

describe('receiving', () => {
	it('shows a change by others and leaves everything else as it was', async () => {
		const editor = await start();
		const [first, second, third] = editor.slides;
		editor.file.changeRemotely(await remotely(editor.file.stored(), write(1, 0, 'Theirs')));
		await until(() => received(editor) === 1);
		expect(texts(editor.slides)[1]![0]).toBe('Theirs');
		expect(editor.slides[0]).toBe(first);
		expect(editor.slides[2]).toBe(third);
		expect(editor.slides[1]!.id).toBe(second!.id);
		expect(editor.slides[1]!.elements[0]!.id).toBe(second!.elements[0]!.id);
		expect(editor.slides[1]!.elements[1]).toBe(second!.elements[1]);
		expect(editor.state).toMatchObject({ dirty: false, loads: 1 });
		expect(editor.file.saves()).toBe(0);
	});

	it('keeps unsaved edits, and stores both together', async () => {
		const editor = await start();
		editor.edit(write(0, 0, 'Mine'));
		editor.file.changeRemotely(await remotely(editor.file.stored(), write(1, 0, 'Theirs')));
		await until(() => received(editor) === 1);
		expect(texts(editor.slides).map(([title]) => title)).toEqual(['Mine', 'Theirs', 'Three']);
		expect(editor.state.dirty).toBe(true);
		await until(() => !editor.state.dirty, 'the save');
		const stored = texts(await readSlides(editor.file.stored()));
		expect(stored.map(([title]) => title)).toEqual(['Mine', 'Theirs', 'Three']);
		expect(editor.state.loads).toBe(1);
	});

	it('undo and redo take back the own edit and never what others wrote', async () => {
		const editor = await start();
		editor.edit(write(0, 0, 'Mine'));
		editor.file.changeRemotely(await remotely(editor.file.stored(), write(1, 0, 'Theirs')));
		await until(() => received(editor) === 1);
		editor.undo();
		expect(texts(editor.slides).map(([title]) => title)).toEqual(['One', 'Theirs', 'Three']);
		editor.redo();
		expect(texts(editor.slides).map(([title]) => title)).toEqual(['Mine', 'Theirs', 'Three']);
		editor.undo();
		await until(() => !editor.state.dirty && stateOf(editor) === 'live', 'the save');
		expect(texts(await readSlides(editor.file.stored())).map(([title]) => title)).toEqual([
			'One',
			'Theirs',
			'Three',
		]);
	});

	it('shows one version after another, without writing the open deck in between', async () => {
		const editor = await start();
		for (const [index, text] of ['A', 'B', 'C'].entries()) {
			editor.file.changeRemotely(await remotely(editor.file.stored(), write(index, 0, text)));
			await until(() => received(editor) === index + 1);
		}
		expect(texts(editor.slides).map(([title]) => title)).toEqual(['A', 'B', 'C']);
	});

	it('reaches a presentation that may not be edited, which is never saved', async () => {
		const editor = await start(await deck(), { canEdit: false });
		editor.file.changeRemotely(await remotely(editor.file.stored(), write(0, 0, 'Theirs')));
		await until(() => received(editor) === 1);
		expect(texts(editor.slides)[0]![0]).toBe('Theirs');
		await pass(20_000);
		expect(editor.file.saves()).toBe(0);
	});

	it('waits while something is dragged, typed or asked', async () => {
		const editor = await start();
		const typing = document.createElement('div');
		typing.setAttribute('data-inline-editor', '');
		editor.root.append(typing);
		editor.file.changeRemotely(await remotely(editor.file.stored(), write(0, 0, 'Theirs')));
		await pass(5_000);
		expect(received(editor)).toBe(0);
		typing.remove();
		const dialog = document.createElement('div');
		dialog.setAttribute('aria-modal', 'true');
		document.body.append(dialog);
		await pass(5_000);
		expect(received(editor)).toBe(0);
		dialog.remove();
		editor.root.dispatchEvent(new MouseEvent('pointerdown', { bubbles: true }));
		await pass(5_000);
		expect(received(editor)).toBe(0);
		document.body.dispatchEvent(new MouseEvent('pointerup', { bubbles: true }));
		await until(() => received(editor) === 1);
	});

	it('does not lose an edit made while a version is read', async () => {
		const editor = await start();
		editor.file.changeRemotely(await remotely(editor.file.stored(), write(1, 0, 'Theirs')));
		await until(() => stateOf(editor) === 'receiving');
		editor.edit(write(0, 0, 'Mine'));
		// It may come with the save, and is told as an update all the same.
		await until(() => texts(editor.slides)[1]![0] === 'Theirs' && !editor.state.dirty);
		await until(() => received(editor) === 1);
		for (const slides of [editor.slides, await readSlides(editor.file.stored())])
			expect(texts(slides).map(([title]) => title)).toEqual(['Mine', 'Theirs', 'Three']);
	});

	it('opens the version afresh when it cannot be compared', async () => {
		const editor = await start();
		editor.edit(write(0, 0, 'Mine'));
		const { PptxHandler } = await import('ooxml-core/pptx');
		vi.spyOn(PptxHandler.prototype, 'copySource').mockReturnValue(undefined as never);
		try {
			editor.file.changeRemotely(await remotely(editor.file.stored(), write(1, 0, 'Theirs')));
			await until(() => editor.state.loads === 2, 'the load');
		} finally {
			vi.restoreAllMocks();
		}
		await until(() => editor.live.getSnapshot().status !== undefined);
		expect(texts(editor.slides).map(([title]) => title)).toEqual(['Mine', 'Theirs', 'Three']);
		// The edit is still not stored, and is saved as any other.
		await until(() => editor.file.saves() === 1 && !editor.state.dirty);
	});
});

describe('saving', () => {
	it('tells of a version that was stored while the save began', async () => {
		const editor = await start();
		const next = await remotely(editor.file.stored(), write(1, 0, 'Theirs'));
		const stop = editor.live.subscribe(() => {
			if (stateOf(editor) !== 'saving') return;
			stop();
			editor.file.changeRemotely(next);
		});
		editor.edit(write(0, 0, 'Mine'));
		await until(() => editor.file.saves() === 1 && stateOf(editor) === 'live', 'the save');
		expect(texts(editor.slides).map(([title]) => title)).toEqual(['Mine', 'Theirs', 'Three']);
		expect(received(editor)).toBe(1);
	});

	it('stores edits by itself, quietly', async () => {
		const editor = await start();
		editor.edit(write(0, 0, 'Mine'));
		expect(stateOf(editor)).toBe('pending');
		await until(() => editor.file.saves() === 1);
		await until(() => !editor.state.dirty);
		expect(stateOf(editor)).toBe('live');
		expect(texts(await readSlides(editor.file.stored()))[0]![0]).toBe('Mine');
		expect(editor.root.querySelector('[data-save-notice]')).toBeNull();
		await pass(20_000);
		expect(editor.file.saves()).toBe(1);
	});

	it('waits for a macro that has written half of its changes', async () => {
		const editor = await start();
		const handler = editor.handler!;
		const running = { whenIdle: () => Promise.resolve(), runs: 1 };
		presentationProjects.set(handler, running as never);
		const before = editor.statuses.length;
		editor.edit(write(0, 0, 'Half'));
		editor.file.changeRemotely(await remotely(editor.file.stored(), write(1, 0, 'Theirs')));
		await pass(8_000);
		// Neither a save nor taking their version has even begun; both take real time to end.
		const states = editor.statuses.slice(before).map(({ state }) => state);
		expect(states).not.toContain('receiving');
		expect(states).not.toContain('saving');
		editor.edit(write(0, 0, 'Whole'));
		presentationProjects.delete(handler);
		await until(() => editor.file.saves() === 1, 'the save');
		expect(texts(await readSlides(editor.file.stored()))[0]![0]).toBe('Whole');
	});

	it('stores an Undo, too', async () => {
		const editor = await start();
		const own = shapeText(editor.slides[0]!.elements[0]);
		editor.edit(write(0, 0, 'Mine'));
		await until(() => !editor.state.dirty);
		editor.undo();
		await until(() => !editor.state.dirty);
		expect(texts(await readSlides(editor.file.stored()))[0]![0]).toBe(own);
	});

	it('keeps edits of a locked file, says so, and stores them later', async () => {
		const editor = await start();
		editor.file.lock(true);
		editor.edit(write(0, 0, 'Mine'));
		await until(() => stateOf(editor) === 'locked');
		expect(editor.state.dirty).toBe(true);
		const notice = () => editor.root.querySelector('[data-live-notice]');
		expect(notice()?.previousElementSibling?.getAttribute('data-pptx-chrome')).toBe('ribbon');
		editor.file.lock(false);
		await until(() => editor.file.saves() === 1 && !editor.state.dirty);
		expect(notice()).toBeNull();
	});

	it('leaves a conflict to File > Save', async () => {
		const editor = await start();
		editor.edit(write(0, 0, 'Mine'));
		editor.file.changeRemotely(await remotely(editor.file.stored(), write(0, 0, 'Theirs')));
		await until(() => stateOf(editor) === 'conflict');
		expect(shapeText(editor.slides[0]!.elements[0])).toBe('Mine');
		expect(document.querySelector('office-ui-save-conflict')).toBeNull();
		expect(editor.root.querySelector('[data-live-notice]')).not.toBeNull();
		vi.useRealTimers();
		const saving = editor.save();
		(await conflictDialog(document)).choose('mine');
		await saving;
		await vi.waitFor(() => expect(stateOf(editor)).toBe('live'));
		expect(texts(await readSlides(editor.file.stored()))[0]![0]).toBe('Mine');
	});

	it('shows what File > Save combined as changes, and keeps the undo steps', async () => {
		const editor = await start();
		editor.edit(write(0, 0, 'Mine'));
		editor.file.changeRemotely(await remotely(editor.file.stored(), write(1, 0, 'Theirs')));
		vi.useRealTimers();
		await editor.save();
		expect(texts(editor.slides).map(([title]) => title)).toEqual(['Mine', 'Theirs', 'Three']);
		expect(editor.state).toMatchObject({ dirty: false, loads: 1 });
		editor.undo();
		expect(texts(editor.slides).map(([title]) => title)).toEqual(['One', 'Theirs', 'Three']);
	});

	it('opens what File > Save combined afresh while it is switched off', async () => {
		const editor = await start();
		editor.set({ enabled: false });
		editor.edit(write(0, 0, 'Mine'));
		editor.file.changeRemotely(await remotely(editor.file.stored(), write(1, 0, 'Theirs')));
		vi.useRealTimers();
		await editor.save();
		expect(texts(editor.slides).map(([title]) => title)).toEqual(['Mine', 'Theirs', 'Three']);
		expect(editor.state).toMatchObject({ dirty: false, loads: 2 });
	});

	it('never writes a file that File > Save would convert', async () => {
		const editor = await start(await deck(), { name: 'Deck.ppt' });
		editor.edit(write(0, 0, 'Mine'));
		await pass(20_000);
		expect(editor.file.saves()).toBe(0);
		expect(titleBarLiveView(editor.live.getSnapshot(), true)?.status).toBe('Unsaved changes');
	});
});

describe('start and stop', () => {
	it('does nothing for a storage without live changes', async () => {
		const editor = await start(await deck(), { isLive: false });
		await pass(1_000);
		expect(editor.live.getSnapshot()).toEqual({});
		expect(editor.live.isLive()).toBe(false);
		expect(titleBarLiveView(editor.live.getSnapshot(), false)).toBeUndefined();
	});

	it('stops with the switch, and catches up when it is on again', async () => {
		const editor = await start();
		editor.set({ enabled: false });
		expect(stateOf(editor)).toBe('off');
		expect(editor.file.followers()).toBe(0);
		editor.edit(write(0, 0, 'Mine'));
		editor.file.changeRemotely(await remotely(editor.file.stored(), write(1, 0, 'Theirs')));
		await pass(20_000);
		expect(received(editor)).toBe(0);
		expect(editor.file.saves()).toBe(0);
		editor.set({ enabled: true });
		await until(() => texts(editor.slides)[1]![0] === 'Theirs' && !editor.state.dirty);
		expect(texts(editor.slides).map(([title]) => title)).toEqual(['Mine', 'Theirs', 'Three']);
	});

	it('starts switched off when that was asked before it was there', async () => {
		const editor = await liveEditor(await deck());
		open.push(editor);
		editor.set({ enabled: false });
		await until(() => stateOf(editor) === 'off');
		expect(editor.file.followers()).toBe(0);
	});

	it.each([
		['a room', { shared: true }],
		['a password', { protected: true }],
	])('stops for %s and starts again after it', async (_name, change) => {
		const editor = await start();
		editor.set(change);
		expect(editor.file.followers()).toBe(0);
		expect(editor.live.getSnapshot()).toEqual({});
		editor.set({ shared: false, protected: false });
		await until(() => editor.file.followers() === 1);
	});

	it('never stores the presentation that goes in the file that is opened', async () => {
		const editor = await start();
		const bytes = await remotely(await deck(), write(0, 0, 'Other'));
		const other = sharedFile('Other.pptx', 'pptx', bytes, { isLive: true });
		await editor.replacement.open({
			read: () => other.opened,
			async load(file) {
				editor.cloud.open(file);
				editor.edit(write(0, 0, 'Mine'));
				await pass(10_000);
				await editor.load(file.bytes);
			},
		});
		expect(other.saves()).toBe(0);
		await until(() => editor.live.getSnapshot().status !== undefined);
		editor.edit(write(1, 0, 'Mine'));
		await until(() => !editor.state.dirty);
		const stored = texts(await readSlides(other.stored()));
		expect(stored.map(([title]) => title)).toEqual(['Other', 'Mine', 'Three']);
	});

	it('never stores a picked file over the one of the host, until File > Save did', async () => {
		const editor = await start(await deck(), { isHosts: true });
		const stored = editor.file.stored();
		await editor.replacement.open({
			read: async () => remotely(await deck(), write(0, 0, 'Picked')),
			load(bytes) {
				editor.cloud.clear();
				return editor.load(bytes);
			},
		});
		editor.edit(write(1, 0, 'Mine'));
		await pass(20_000);
		expect(editor.file.followers()).toBe(0);
		expect(editor.file.stored()).toBe(stored);

		const saving = editor.save();
		editor.edit(write(2, 0, 'Meanwhile'));
		await until(() => editor.file.saves() === 1);
		await saving;
		await until(() => !editor.state.dirty);
		const titles = texts(await readSlides(editor.file.stored())).map(([title]) => title);
		expect(titles).toEqual(['Picked', 'Mine', 'Meanwhile']);
	});

	it.each([
		['is stored', false],
		['is combined', true],
	])('leaves a file alone that is picked while a save %s', async (_name, isChanged) => {
		const editor = await start(await deck(), { isHosts: true });
		editor.edit(write(0, 0, 'Mine'));
		if (isChanged)
			editor.file.changeRemotely(await remotely(editor.file.stored(), write(1, 0, 'Theirs')));
		await editor.save(async () => {
			editor.cloud.clear();
			await editor.load(await remotely(await deck(), write(0, 0, 'Picked')));
		});
		const stored = editor.file.stored();
		expect(texts(await readSlides(stored))[0]![0]).toBe('Mine');
		editor.edit(write(2, 0, 'Later'));
		await pass(20_000);
		expect(texts(editor.slides).map(([title]) => title)).toEqual(['Picked', 'Two', 'Later']);
		expect(editor.state.dirty).toBe(true);
		expect(editor.cloud.isPicked()).toBe(true);
		expect(editor.file.stored()).toBe(stored);
		expect(editor.file.followers()).toBe(0);
	});

	it('neither changes nor stores a recovery copy, which File > Save keeps apart', async () => {
		const editor = await start(await deck(), { isHosts: true });
		const data = await remotely(await deck(), write(0, 0, 'Recovered'));
		await editor.load(takeAutosaveRecovery({ key: 'Deck.pptx', timestamp: 1, data }));
		const theirs = await remotely(editor.file.stored(), write(1, 0, 'Theirs'));
		editor.file.changeRemotely(theirs);
		editor.edit(write(2, 0, 'Mine'));
		await pass(20_000);
		expect(texts(editor.slides).map(([title]) => title)).toEqual(['Recovered', 'Two', 'Mine']);
		expect(editor.file.saves()).toBe(0);
		expect(editor.file.followers()).toBe(0);
	});

	it('follows a new presentation once File > Save gave it its file', async () => {
		const editor = await start(await deck(), { isHosts: true });
		editor.cloud.startNew({ fileName: 'Deck.pptx', filePath: undefined });
		editor.edit(write(0, 0, 'New'));
		await pass(20_000);
		expect(editor.file.saves() + editor.file.copies.length).toBe(0);
		await editor.save();
		await until(() => editor.file.followers() === 1);
		editor.edit(write(1, 0, 'Newer'));
		await until(() => editor.file.saves() === 1);
	});

	it('stops for File > New and when the viewer goes', async () => {
		const editor = await start();
		editor.cloud.startNew({ fileName: undefined, filePath: undefined });
		expect(editor.file.followers()).toBe(0);
		const other = await start();
		other.live.dispose();
		expect(other.file.followers()).toBe(0);
		expect(other.root.querySelector('[data-live-changes]')).toBeNull();
		await pass(1_000);
		expect(vi.getTimerCount()).toBe(0);
	});
});

describe('a host that sets the storage of the next file before its content', () => {
	async function replaced() {
		const editor = await start(await deck(), { isHosts: true });
		const bytes = await remotely(await deck(), write(0, 0, 'Next'));
		const next = sharedFile('Next.pptx', 'pptx', bytes, { isLive: true });
		const mine = { storage: editor.file.opened.storage, fileName: 'Deck.pptx' };
		const theirs = { storage: next.opened.storage, fileName: 'Next.pptx' };
		editor.edit(write(1, 0, 'Mine'));
		editor.setHost(theirs);
		await pass(20_000);
		expect(next.saves() + editor.file.saves()).toBe(0);
		expect(next.followers() + editor.file.followers()).toBe(0);
		expect(editor.live.isLive()).toBe(false);
		expect(editor.live.getSnapshot()).toEqual({});
		expect(editor.state.dirty).toBe(true);
		return { editor, next, mine, bytes };
	}
	const titlesOf = async (file: { stored(): Uint8Array }) =>
		texts(await readSlides(file.stored())).map(([title]) => title);

	it('follows that file once its content is open', async () => {
		const { editor, next, bytes } = await replaced();
		await editor.load(bytes);
		await until(() => next.followers() === 1);
		editor.edit(write(2, 0, 'Mine, there'));
		await until(() => !editor.state.dirty);
		expect(await titlesOf(next)).toEqual(['Next', 'Two', 'Mine, there']);
		expect(editor.file.saves()).toBe(0);
	});

	it('follows that file once File > Save has stored the presentation there', async () => {
		const { editor, next } = await replaced();
		await editor.save();
		expect(await titlesOf(next)).toEqual(['One', 'Mine', 'Three']);
		await until(() => next.followers() === 1);
		editor.edit(write(2, 0, 'Later'));
		await until(() => next.saves() === 2);
		expect(editor.file.saves()).toBe(0);
	});

	it('goes on with the former file when that is set again', async () => {
		const { editor, next, mine } = await replaced();
		editor.setHost(mine);
		await until(() => !editor.state.dirty);
		expect(await titlesOf(editor.file)).toEqual(['One', 'Mine', 'Three']);
		expect(next.saves()).toBe(0);
	});

	it('stores nothing after the content could not be loaded', async () => {
		const { editor, next } = await replaced();
		editor.replacement.loadStarted();
		editor.edit(write(0, 0, 'Still mine'));
		await pass(20_000);
		expect(next.saves() + editor.file.saves()).toBe(0);
	});

	it('is not misled by a save to the former file that lands later', async () => {
		const { editor, next, mine } = await replaced();
		editor.setHost(mine);
		await until(() => !editor.state.dirty);
		editor.edit(write(1, 0, 'Again'));
		await editor.save(() =>
			editor.setHost({ storage: next.opened.storage, fileName: 'Next.pptx' }),
		);
		editor.edit(write(1, 0, 'And again'));
		await pass(20_000);
		expect(next.saves() + next.followers()).toBe(0);
	});

	it('goes on when only the object of the storage is another', async () => {
		const editor = await start(await deck(), { isHosts: true });
		const count = editor.statuses.length;
		editor.setHost({ storage: { ...editor.file.opened.storage }, fileName: 'Deck.pptx' });
		await pass(1_000);
		expect(editor.file.followers()).toBe(1);
		expect(editor.statuses).toHaveLength(count);
	});

	it('follows the first storage of an open presentation', async () => {
		const editor = await liveEditor(await deck(), { isHosts: true });
		open.push(editor);
		const { storage } = editor.file.opened;
		editor.setHost({});
		await editor.load(await deck());
		await pass(1_000);
		expect(editor.file.followers()).toBe(0);
		editor.setHost({ storage, fileName: 'Deck.pptx' });
		await until(() => editor.file.followers() === 1);
	});
});

it('takes the first notes of a slide back out of the file, for everybody', async () => {
	const editor = await start();
	const { slides } = editor;
	editor.edit((all) =>
		all.map((slide, index) =>
			index === 0
				? { ...slide, notes: 'Secret', notesSegments: [{ text: 'Secret', style: {} }] }
				: slide,
		),
	);
	await until(() => !editor.state.dirty);
	expect((await readSlides(editor.file.stored()))[0]!.notes).toBe('Secret');
	editor.undo();
	expect(editor.slides[0]!.notes).toBe(slides[0]!.notes);
	await until(() => !editor.state.dirty);
	expect((await readSlides(editor.file.stored()))[0]!.notes ?? '').toBe('');
});

it('tells screen readers at most once in five seconds', async () => {
	const editor = await start();
	const region = editor.root.querySelector('[data-live-changes]')!;
	expect(region.getAttribute('aria-live')).toBe('polite');
	expect(region.textContent).toBe('');
	const spoken: number[] = [];
	const observer = new MutationObserver(() => {
		if (region.textContent) spoken.push(Date.now());
	});
	observer.observe(region, { childList: true });
	for (const text of ['A', 'B', 'C']) {
		editor.file.changeRemotely(await remotely(editor.file.stored(), write(0, 0, text)));
		const before = received(editor);
		await until(() => received(editor) > before);
	}
	await pass(6_000);
	observer.disconnect();
	expect(spoken.length).toBeGreaterThan(0);
	for (const [index, time] of spoken.entries())
		if (index) expect(time - spoken[index - 1]!).toBeGreaterThanOrEqual(5_000);
});

it('keeps a picture inserted here when another version arrives', async () => {
	const editor = await start();
	const picture = {
		id: 'mine',
		type: 'picture',
		x: 10,
		y: 10,
		width: 50,
		height: 50,
		imageData:
			'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
	} as PptxElement;
	editor.edit((slides) =>
		slides.map((slide, index) =>
			index ? slide : { ...slide, elements: [...slide.elements, picture] },
		),
	);
	editor.edit(edit(0, 1, (element) => withText(element, 'Mine')));
	editor.file.changeRemotely(await remotely(editor.file.stored(), write(0, 0, 'Theirs')));
	await until(() => received(editor) === 1 && !editor.state.dirty);
	const [slide] = await readSlides(editor.file.stored());
	expect(slide!.elements.map(({ type }) => type)).toContain('picture');
	expect(texts([slide!])[0]!.slice(0, 2)).toEqual(['Theirs', '• Mine']);
	editor.undo();
	editor.undo();
	expect(editor.slides[0]!.elements).toHaveLength(slide!.elements.length - 1);
	expect(shapeText(editor.slides[0]!.elements[0])).toBe('Theirs');
});
