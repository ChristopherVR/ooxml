// @vitest-environment happy-dom
import JSZip from 'jszip';
import { PptxHandler, duplicateSlide } from 'ooxml-core/pptx';
import type { PptxDeckSettings, PptxSlide } from 'ooxml-core/pptx';
import { createSlidePaste, insertSlidePaste } from 'ooxml-core/pptx/editor/render/slide-operations';
import { afterEach, beforeAll, beforeEach, expect, it, vi } from 'vitest';

import { createTranslator } from '../i18n';
import { installSessionStore } from '../render/__fixtures__/session-store';
import { clearAutosaveSnapshots } from '../render/autosave-maintenance';
import { isRecoveredPresentation } from '../render/autosave-recovery';
import { saveAutosaveSnapshot } from '../render/autosave-store';
import { isPendingSlide } from '../render/controller/progressive-deck-controller';
import { sessionFor } from '../render/session-record';
import { rememberSessionDeck, restoreSessionDeck } from '../render/session-restore';
import type { IncompleteDeckCopy } from './incomplete-deck-copy';
import type { ProgressiveOpening } from './progressive-open-session';
import {
	PROGRESSIVE_OPEN_MIN_SLIDES,
	createProgressiveSlidePreview,
} from './progressive-slide-preview';

const total = PROGRESSIVE_OPEN_MIN_SLIDES;
let bytes: Uint8Array;
beforeAll(async () => {
	const { handler, createSlide } = await PptxHandler.create({ initialSlideCount: 0 });
	try {
		bytes = await handler.save(
			Array.from({ length: total }, (_, index) =>
				createSlide('Blank')
					.addText(`Slide ${index + 1}`, { x: 20, y: 20, width: 150, height: 50 })
					.build(),
			),
		);
	} finally {
		handler.dispose();
	}
});

const clean: (() => void)[] = [];
beforeEach(installSessionStore);
afterEach(() => {
	for (const release of clean.splice(0)) release();
	vi.restoreAllMocks();
	vi.unstubAllGlobals();
	sessionStorage.clear();
	document.body.replaceChildren();
});

async function open(
	source: Uint8Array,
	options: {
		fail?: boolean;
		enabled?: boolean;
		target?: Pick<IncompleteDeckCopy, 'intent' | 'storage'>;
	} = {},
) {
	const root = document.createElement('div');
	document.body.append(root);
	const handler = new PptxHandler();
	let opening: ProgressiveOpening;
	let slides: PptxSlide[] = [];
	let settings: PptxDeckSettings = {};
	let dirty = false;
	let release!: () => void;
	let start!: () => void;
	const pause = new Promise<void>((resolve) => (release = resolve));
	const entered = new Promise<void>((resolve) => (start = resolve));
	const preview = createProgressiveSlidePreview({
		getRoot: () => root,
		isCurrent: () => root.isConnected,
		translate: createTranslator(),
		source,
		editor: {
			blobUrls: [],
			allowed: () => true,
			isEdited: () => dirty,
			sessionRecovery: () => options.enabled !== false,
			copy: () => ({ slides, settings, sourceName: 'talk.pptx', ...options.target }),
			open(value) {
				opening = value;
				slides = value.slides;
				settings = value.settings;
				dirty = !!value.recovered;
			},
			fill(rewrite) {
				slides = rewrite(slides);
			},
		},
	});
	const done = handler
		.load(Uint8Array.from(source).buffer, {
			editableSlides: true,
			recoveryCopy: isRecoveredPresentation(source),
			async onSlideLoaded(progress) {
				await preview.show(handler, progress);
				if (progress.index === 4) {
					start();
					await pause;
					if (options.fail) throw new Error('Damaged slide');
				}
			},
		})
		.then(async (data) => {
			const settled = await preview.settle(data.slides);
			slides = settled!.rewrite(slides);
			settled!.controller.finish();
		})
		.catch(async (error: unknown) => {
			if (!(await preview.keep(() => handler.dispose()))) throw error;
		})
		.finally(preview.dispose);
	clean.push(() => {
		release();
		opening?.controller.drop();
		handler.dispose();
	});
	await Promise.race([entered, done]);
	function replace(next: PptxSlide[]) {
		dirty = true;
		slides = opening.controller.acceptSlides(slides, next);
	}
	/** As a binding on a busy machine: the edit is asked for now and committed `delay` later. */
	function editLate(note: string, delay: number) {
		const next = opening.controller.acceptSlides(slides, [
			{ ...slides[0]!, notes: note },
			...slides.slice(1),
		]);
		setTimeout(() => {
			dirty = true;
			slides = next;
		}, delay);
	}
	return {
		replace,
		editLate,
		slides: () => slides,
		settings: () => settings,
		dirty: () => dirty,
		controller: () => opening.controller,
		handler,
		root,
		edit(note: string) {
			settings = { ...settings, coreProperties: { title: note } };
			replace([{ ...slides[0]!, notes: note }, ...slides.slice(1)]);
		},
		finish() {
			release();
			return done;
		},
	};
}

async function recovered(edit: string) {
	return vi.waitFor(
		async () => {
			const deck = await restoreSessionDeck();
			expect(isRecoveredPresentation(deck?.data)).toBe(true);
			expect(sessionFor(deck?.data)?.progressive).toContain(edit);
			expect(deck!.data).toEqual(bytes);
			return deck!.data;
		},
		{ timeout: 3000 },
	);
}

it('reopens the original package with early edits and fills the remaining slides', async () => {
	await rememberSessionDeck('talk.pptx', bytes);
	const first = await open(bytes);
	try {
		first.edit('Before refresh');
		const source = await recovered('Before refresh');
		expect(isRecoveredPresentation(source.buffer)).toBe(true);
		expect(isRecoveredPresentation(new Uint8Array(source.buffer))).toBe(true);
		expect(isRecoveredPresentation(source.subarray(1))).toBe(false);
		const reopened = await open(source);
		await reopened.finish();
		expect(reopened.dirty()).toBe(true);
		expect(reopened.settings().coreProperties?.title).toBe('Before refresh');
		expect(reopened.slides()[0]!.notes).toBe('Before refresh');
		expect(reopened.slides()).toHaveLength(total);
		expect(reopened.slides().at(-1)!.elements.at(-1)).toMatchObject({ text: `Slide ${total}` });
		expect(reopened.slides().some(isPendingSlide)).toBe(false);
		expect(reopened.handler.requiresPresentationCopy()).toBe(true);
		const copy = await reopened.handler.save(reopened.slides());
		const read = new PptxHandler();
		try {
			const result = await read.load(Uint8Array.from(copy).buffer);
			expect(result.slides).toHaveLength(total);
			expect(result.slides[0]!.notes).toBe('Before refresh');
		} finally {
			read.dispose();
		}
	} finally {
		await first.finish();
	}
});

it('keeps duplicated and pasted slides and subsequent edits through refresh and save', async () => {
	await rememberSessionDeck('talk.pptx', bytes);
	const first = await open(bytes);
	try {
		const original = first.slides()[0]!;
		const duplicate = { ...duplicateSlide(original, total + 1), notes: 'Duplicate' };
		first.replace([original, duplicate, ...first.slides().slice(1)]);
		const paste = createSlidePaste([{ ...original, notes: 'Pasted' }], 1);
		first.replace(insertSlidePaste(first.slides(), paste));
		first.edit('After both copies');
		const reopened = await open(await recovered('After both copies'));
		await reopened.finish();
		const saved = await reopened.handler.save(reopened.slides());
		const read = new PptxHandler();
		try {
			const { slides } = await read.load(Uint8Array.from(saved).buffer);
			expect(slides).toHaveLength(total + 2);
			expect(new Set(slides.map((slide) => slide.id)).size).toBe(total + 2);
			expect(slides.slice(0, 3).map((slide) => slide.notes)).toEqual([
				'After both copies',
				'Pasted',
				'Duplicate',
			]);
			expect(slides.slice(0, 4).map((slide) => slide.elements.at(-1))).toMatchObject([
				{ text: 'Slide 1' },
				{ text: 'Slide 1' },
				{ text: 'Slide 1' },
				{ text: 'Slide 2' },
			]);
		} finally {
			read.dispose();
		}
	} finally {
		await first.finish();
	}
});

it('recovers edits made after a damaged slide, keeping missing slides and save gates', async () => {
	await rememberSessionDeck('talk.pptx', bytes);
	const first = await open(bytes, { fail: true });
	first.edit('Before failure');
	await first.finish();
	first.edit('After failure');
	const source = await recovered('After failure');
	const reopened = await open(source, { fail: true });
	await reopened.finish();
	expect(reopened.slides()[0]!.notes).toBe('After failure');
	expect(reopened.controller().getSnapshot()).toMatchObject({ kept: true, complete: false });
	expect(reopened.slides().filter(isPendingSlide)).toHaveLength(total - 5);
	await expect(reopened.controller().whenComplete(() => 'save')).rejects.toThrow(/did not finish/u);
	expect(reopened.root.querySelector('[data-pptx-deck-incomplete]')).not.toBeNull();
});

it('keeps Undo when it restores the last persisted state during an in-flight write', async () => {
	await rememberSessionDeck('talk.pptx', bytes);
	const first = await open(bytes);
	first.edit('Before');
	await recovered('Before');
	try {
		// Run both capture timers in the same task, before IndexedDB delivers either open.
		vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] });
		first.edit('Discarded');
		vi.advanceTimersByTime(200);
		first.edit('Before');
		vi.advanceTimersByTime(200);
	} finally {
		vi.useRealTimers();
	}
	const restored = await restoreSessionDeck();
	await first.finish();
	expect(sessionFor(restored?.data)?.progressive).toContain('Before');
	expect(sessionFor(restored?.data)?.progressive).not.toContain('Discarded');
});

it('keeps edits that the binding commits late', async () => {
	await rememberSessionDeck('talk.pptx', bytes);
	const first = await open(bytes);
	first.editLate('Slow start', 300);
	await recovered('Slow start');
	// The copy is there already, so an edit that is not committed looks like no change.
	first.editLate('Slow again', 300);
	await recovered('Slow again');
});

it('keeps an edit made just before the one before it is written', async () => {
	await rememberSessionDeck('talk.pptx', bytes);
	const first = await open(bytes);
	first.edit('First');
	await new Promise((resolve) => setTimeout(resolve, 60));
	first.editLate('Second', 120);
	await recovered('Second');
});

it('stops looking for an edit that never comes', async () => {
	await rememberSessionDeck('talk.pptx', bytes);
	const first = await open(bytes);
	try {
		vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] });
		first.controller().acceptSlides(first.slides(), [...first.slides()]);
		expect(vi.getTimerCount()).toBe(1);
		vi.advanceTimersByTime(10_000);
		expect(vi.getTimerCount()).toBe(0);
	} finally {
		vi.useRealTimers();
	}
	expect(isRecoveredPresentation((await restoreSessionDeck())?.data)).toBe(false);
});

async function missingLastSlide() {
	const zip = await JSZip.loadAsync(bytes);
	zip.remove(`ppt/slides/slide${total}.xml`);
	return zip.generateAsync({ type: 'uint8array' });
}

it('keeps a missing slide visible and Save blocked when the parser skipped its part', async () => {
	const damaged = await missingLastSlide();
	await rememberSessionDeck('talk.pptx', damaged);
	const first = await open(damaged);
	first.edit('Missing slide');
	await first.finish();
	expect(first.controller().getSnapshot()).toMatchObject({ kept: true, complete: false });
	expect(first.slides()).toHaveLength(total);
	expect(isPendingSlide(first.slides().at(-1))).toBe(true);
	await expect(first.controller().whenComplete(() => 'save')).rejects.toThrow(/did not finish/u);
});

it('hands the last early edit to recovery even when the parser finishes at once', async () => {
	await rememberSessionDeck('talk.pptx', bytes);
	const first = await open(bytes);
	first.edit('Last change');
	await first.finish();
	expect(first.controller().getSnapshot().complete).toBe(true);
	expect(first.handler.requiresPresentationCopy()).toBe(false);
	const source = await recovered('Last change');
	await rememberSessionDeck('talk.pptx', source);
	const reopened = await open(source, { enabled: false });
	await reopened.finish();
	expect(reopened.slides()[0]!.notes).not.toBe('Last change');
	expect(reopened.dirty()).toBe(false);
	await recovered('Last change');
});

it('keeps the original and draft over a corrupt autosave until a complete copy can reopen', async () => {
	await rememberSessionDeck('talk.pptx', bytes);
	const first = await open(bytes);
	first.edit('In progress');
	await first.finish();
	await recovered('In progress');
	await saveAutosaveSnapshot('talk.pptx', new Uint8Array([80, 75, 3, 4]));
	await recovered('In progress');
	await saveAutosaveSnapshot('talk.pptx', await missingLastSlide());
	await recovered('In progress');
	const full = await first.handler.save(first.slides());
	await saveAutosaveSnapshot('talk.pptx', full);
	const restored = await restoreSessionDeck();
	expect(restored?.data).toEqual(full);
	expect(isRecoveredPresentation(restored?.data)).toBe(true);
	expect(sessionFor(restored?.data)).toBeUndefined();
});

it('clears both the opening and its draft on deleting cached files', async () => {
	await rememberSessionDeck('talk.pptx', bytes);
	const first = await open(bytes);
	first.edit('Remove');
	await recovered('Remove');
	await clearAutosaveSnapshots();
	await first.finish();
	expect(await restoreSessionDeck()).toBeNull();
});

it('does not mark an ordinary untouched open as recovered', async () => {
	await rememberSessionDeck('talk.pptx', bytes);
	const first = await open(bytes);
	await first.finish();
	const restored = await restoreSessionDeck();
	expect(restored?.data).toEqual(bytes);
	expect(isRecoveredPresentation(restored?.data)).toBe(false);
});

it.each([
	{ name: 'opt-out', enabled: false },
	{ name: 'host storage', target: { storage: { save: vi.fn() } } },
	{
		name: 'password protection',
		target: { intent: { password: 'example', passwordProtected: true } },
	},
])('does not write local edits with $name', async (options) => {
	await rememberSessionDeck('talk.pptx', bytes);
	const first = await open(bytes, options);
	first.edit('Private notes');
	await first.finish();
	const deck = await restoreSessionDeck();
	expect(sessionFor(deck?.data)?.progressive).toBeUndefined();
	expect(isRecoveredPresentation(deck?.data)).toBe(false);
});

it('keeps an unrelated host open out of the remembered document', async () => {
	await rememberSessionDeck('talk.pptx', bytes);
	const host = await open(new Uint8Array(bytes));
	host.edit('Private notes');
	await host.finish();
	const deck = await restoreSessionDeck();
	expect(sessionFor(deck?.data)?.progressive).toBeUndefined();
	expect(isRecoveredPresentation(deck?.data)).toBe(false);
});
