// @vitest-environment jsdom
/** Keep Slides Updated: what others store while a slide show of the presentation runs. */
import { createPresentationFromOutline, mergePptxSnapshots } from 'ooxml-core/pptx';
import type { PptxSlide } from 'ooxml-core/pptx';
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';

import { liveEditor, readSlides, remotely, texts, write } from './__fixtures__/live-editor';

type Editor = Awaited<ReturnType<typeof liveEditor>>;
let editor: Editor;

// They load on demand, which takes real time.
beforeAll(async () => {
	await Promise.all([
		import('./live-session'),
		import('../../files/conflict-resolution'),
		import('../../notices/notice-bar'),
	]);
	const bytes = new Uint8Array();
	await mergePptxSnapshots(bytes, bytes, bytes).catch(() => undefined);
});
beforeEach(async () => {
	vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout', 'Date'] });
	const bytes = await createPresentationFromOutline(
		['One', 'Two', 'Three'].map((title) => ({ title, bullets: [`About ${title}`] })) as never,
	);
	editor = await liveEditor(bytes);
	await until(() => editor.live.getSnapshot().status !== undefined);
});
afterEach(() => {
	editor.close();
	vi.restoreAllMocks();
	vi.useRealTimers();
});

async function pass(ms: number): Promise<void> {
	for (let left = ms; left > 0; left -= 100) {
		await vi.advanceTimersByTimeAsync(100);
		await new Promise((resume) => setImmediate(resume));
	}
}
async function until(isTrue: () => boolean): Promise<void> {
	for (let tries = 0; tries < 600; tries += 1) {
		if (isTrue()) return;
		await pass(100);
	}
	throw new Error('It never happened');
}
const titles = (slides: readonly PptxSlide[] = editor.slides) =>
	texts(slides).map(([title]) => title);
const storedTitles = async () => titles(await readSlides(editor.file.stored()));
const they = async (change: (slides: PptxSlide[]) => PptxSlide[]) =>
	editor.file.changeRemotely(await remotely(editor.file.stored(), change));
const live = () => editor.live.getSnapshot();
const without = (at: number) => (slides: PptxSlide[]) => slides.filter((_, index) => index !== at);

describe('a show that is kept updated', () => {
	it('takes changes at once, also on the slide on screen', async () => {
		editor.present({ index: 1 });
		await they(write(1, 0, 'Two now'));
		await until(() => live().status?.received === 1);
		expect(titles()).toEqual(['One', 'Two now', 'Three']);
		expect(live()).toMatchObject({ canUpdateShow: false, status: { waiting: false } });
	});

	it('stays on its slide when slides before it come, go or move', async () => {
		editor.present({ index: 1 });
		const { id } = editor.slides[1]!;
		await they(([one, two, three]) => [three!, one!, two!]);
		await until(() => live().status?.received === 1);
		expect(titles()).toEqual(['Three', 'One', 'Two']);
		expect(editor.show!.index).toBe(2);
		expect(editor.slides[2]!.id).toBe(id);
		await they(without(0));
		await until(() => live().status?.received === 2);
		expect(editor.show!.index).toBe(1);
		expect(editor.slides[1]!.id).toBe(id);
	});

	it('waits with a removed slide until it is left', async () => {
		editor.present({ index: 1 });
		await they(without(1));
		await until(() => live().status?.waiting === true);
		await pass(30_000);
		expect(titles()).toEqual(['One', 'Two', 'Three']);
		expect(live().canUpdateShow).toBe(true);
		editor.present({ index: 2 });
		await until(() => live().status?.received === 1);
		expect(titles()).toEqual(['One', 'Three']);
		expect(editor.show!.index).toBe(1);
	});

	it('reads a version that has to wait only once for that slide', async () => {
		editor.present({ index: 1, isPlaying: true });
		await they(write(1, 0, 'Two now'));
		await until(() => live().status?.waiting === true);
		const { PptxHandler } = await import('ooxml-core/pptx');
		const load = vi.spyOn(PptxHandler.prototype, 'load');
		await pass(60_000);
		expect(load).not.toHaveBeenCalled();
	});

	it('changes nothing in a transition, and does right after', async () => {
		editor.present({ index: 0, isAtRest: false });
		await they(write(2, 0, 'Three now'));
		await pass(5_000);
		expect(editor.state.installs).toBe(0);
		editor.present({ isAtRest: true });
		await until(() => live().status?.received === 1);
		expect(titles()).toEqual(['One', 'Two', 'Three now']);
	});

	it('looks again when the presenter moved on while the version was read', async () => {
		editor.present({ index: 0 });
		await they(without(2));
		await until(() => live().status?.state === 'receiving');
		editor.present({ index: 2 });
		await until(() => live().status?.waiting === true);
		expect(titles()).toEqual(['One', 'Two', 'Three']);
	});

	it('stores an edit from before the show together with what others wrote', async () => {
		editor.edit(write(0, 0, 'Mine'));
		editor.present({ index: 0 });
		await they(write(2, 0, 'Theirs'));
		await until(() => !editor.state.dirty);
		await until(() => titles()[2] === 'Theirs');
		expect(titles()).toEqual(['Mine', 'Two', 'Theirs']);
		expect(await storedTitles()).toEqual(['Mine', 'Two', 'Theirs']);
	});
});

describe('a show that is not kept updated', () => {
	it('shows nothing and saves nothing until it ends', async () => {
		editor.edit(write(0, 0, 'Mine'));
		editor.present({ isKeptUpdated: false });
		await they(write(2, 0, 'Theirs'));
		const newest = editor.file.stored();
		await pass(120_000);
		expect(editor.file.stored()).toBe(newest);
		expect(editor.state.installs).toBe(0);
		expect(live()).toMatchObject({ canUpdateShow: true, status: { waiting: true } });
		editor.present(undefined);
		await until(() => !editor.state.dirty && live().status?.state === 'live');
		expect(titles()).toEqual(['Mine', 'Two', 'Theirs']);
		expect(await storedTitles()).toEqual(['Mine', 'Two', 'Theirs']);
		expect(live()).toMatchObject({ canUpdateShow: false, status: { waiting: false } });
	});

	it('takes what waits when the presenter asks, and then holds again', async () => {
		editor.present({ isKeptUpdated: false, index: 1 });
		await they(without(1));
		await until(() => live().canUpdateShow === true);
		editor.live.updateShow();
		await until(() => live().status?.received === 1);
		expect(titles()).toEqual(['One', 'Three']);
		expect(editor.show!.index).toBe(1);
		await they(write(0, 0, 'Later'));
		await pass(20_000);
		expect(titles()).toEqual(['One', 'Three']);
		expect(live().canUpdateShow).toBe(true);
	});

	it('does not show what File > Save combined, and keeps it for the end', async () => {
		editor.edit(write(0, 0, 'Mine'));
		await they(write(2, 0, 'Theirs'));
		editor.present({ isKeptUpdated: false });
		let isSaved = false;
		void editor.save().then(() => (isSaved = true));
		await until(() => isSaved);
		expect(titles()).toEqual(['Mine', 'Two', 'Three']);
		expect(await storedTitles()).toEqual(['Mine', 'Two', 'Theirs']);
		editor.present(undefined);
		await until(() => titles()[2] === 'Theirs');
		expect(titles()).toEqual(['Mine', 'Two', 'Theirs']);
		await pass(20_000);
		expect(await storedTitles()).toEqual(['Mine', 'Two', 'Theirs']);
		expect(editor.state).toMatchObject({ dirty: false, loads: 1 });
	});
});

it('never opens the presentation again under a show, not even when that is asked for', async () => {
	editor.present({ index: 1 });
	const { PptxHandler } = await import('ooxml-core/pptx');
	vi.spyOn(PptxHandler.prototype, 'copySource').mockReturnValue(undefined as never);
	await they(write(0, 0, 'Theirs'));
	await until(() => live().status?.waiting === true);
	expect(live().canUpdateShow).toBe(false);
	editor.live.updateShow();
	await pass(20_000);
	expect(editor.state.loads).toBe(1);
	expect(live()).toMatchObject({ canUpdateShow: false, status: { state: 'live', waiting: true } });
	editor.present(undefined);
	await until(() => titles()[0] === 'Theirs');
	expect(editor.state.loads).toBe(2);
	expect(titles()).toEqual(['Theirs', 'Two', 'Three']);
});

it('leaves a viewer that does not tell of its show as it was: busy, without a word', async () => {
	editor.set({ busy: true });
	await they(write(0, 0, 'Theirs'));
	await pass(20_000);
	expect(editor.state.installs).toBe(0);
	expect(live()).toMatchObject({ status: { waiting: false, received: 0 } });
	editor.set({ busy: false });
	await until(() => live().status?.received === 1);
});
