/** Find and Replace in a deck that is still arriving: the session and its actions. */
import { describe, expect, it, vi } from 'vitest';
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';

import {
	createProgressiveDeckController,
	markMissingSlides,
	pendingSlide,
} from './controller/progressive-deck-controller';
import { INITIAL_FIND_REPLACE_SESSION, findReplaceStatus } from './find-replace-session';
import type { FindReplaceSession, FindReplaceTarget } from './find-replace-session';
import { findReplaceSessionActions } from './find-replace-session-actions';
import type { FindReplaceSessionHost } from './find-replace-session-actions';

const slide = (index: number, text: string): PptxSlide => ({
	id: `slide${index + 1}`,
	rId: `rId${index + 2}`,
	slideNumber: index + 1,
	elements: [
		{
			type: 'text',
			id: `el${index + 1}`,
			x: 0,
			y: 0,
			width: 100,
			height: 20,
			text,
			textSegments: [{ text, style: {} }],
		} as PptxElement,
	],
});

const settle = () => new Promise<void>((resolve) => setTimeout(resolve, 0));

/** A deck of `total` slides of which the first two have arrived, with an open Find bar. */
function loading(total = 4, editing: () => boolean = () => false) {
	let session: FindReplaceSession = INITIAL_FIND_REPLACE_SESSION;
	const controller = createProgressiveDeckController(total, undefined, editing);
	let slides: readonly PptxSlide[] = [
		slide(0, 'foo bar foo'),
		slide(1, 'a foo'),
		...Array.from({ length: total - 2 }, (_, at) => pendingSlide(at + 2)),
	];
	let editable = true;
	const navigate = vi.fn<(target: FindReplaceTarget) => void>();
	const commit = vi.fn<FindReplaceSessionHost['commit']>((next) => {
		slides = next;
	});
	const actions = findReplaceSessionActions(
		{ get: () => session, set: (next) => (session = next) },
		{
			slides: () => slides,
			commit,
			navigate,
			progressiveDeck: () => controller,
			canReplace: () => editable,
		},
	);
	return {
		controller,
		actions,
		navigate,
		commit,
		session: () => session,
		slides: () => slides,
		status: () => findReplaceStatus(session),
		lock: () => (editable = false),
		show(next: readonly PptxSlide[]) {
			slides = next;
			actions.slidesChanged();
		},
		arrive(index: number, text: string) {
			controller.arrive(index, slide(index, text));
			this.show(slides.map((one, at) => (at === index ? slide(index, text) : one)));
		},
	};
}

const texts = (slides: readonly PptxSlide[]) =>
	slides.map((one) => (one.elements[0] as { text?: string } | undefined)?.text);

describe('a search while slides arrive', () => {
	it('says that it is not complete, and counts the matches of each slide that arrives', () => {
		const deck = loading();
		deck.actions.search({ query: 'foo' });
		expect(deck.status()).toEqual({ current: 1, total: 3 });
		expect(deck.session().partial).toMatchObject({ waiting: 2, missing: false });
		deck.actions.next();
		deck.navigate.mockClear();

		deck.arrive(3, 'foo foo');
		expect(deck.status()).toEqual({ current: 2, total: 5 });
		expect(deck.session().partial).toMatchObject({ waiting: 1 });
		deck.arrive(2, 'foo');
		expect(deck.status()).toEqual({ current: 2, total: 6 });
		expect(deck.session().matches.map((match) => match.slideIndex)).toEqual([0, 0, 1, 2, 3, 3]);
		expect(deck.session().partial).toBeNull();
		// The user stays where they are.
		expect(deck.navigate).not.toHaveBeenCalled();
	});

	it('keeps the current match when an earlier slide arrives after it', () => {
		const deck = loading();
		deck.show([pendingSlide(0), slide(1, 'a foo'), slide(2, 'foo'), slide(3, 'x')]);
		deck.actions.search({ query: 'foo' });
		deck.actions.next();
		const before = deck.session().matches[deck.session().current]!;
		expect(before.slideIndex).toBe(2);
		deck.show([slide(0, 'foo foo'), ...deck.slides().slice(1)]);
		expect(deck.status()).toEqual({ current: 4, total: 4 });
		expect(deck.session().matches[3]).toMatchObject({ slideIndex: 2, elementId: 'el3' });
	});

	it('has no current match after the first results come in for a search that found none', () => {
		const deck = loading();
		deck.actions.search({ query: 'qux' });
		expect(deck.status()).toEqual({ current: 0, total: 0 });
		deck.arrive(2, 'qux qux');
		expect(deck.status()).toEqual({ current: 0, total: 2 });
		deck.actions.next();
		expect(deck.navigate).toHaveBeenLastCalledWith({ slideIndex: 2, elementId: 'el3' });
		expect(deck.status()).toEqual({ current: 1, total: 2 });
	});

	it('leaves the matches alone on an ordinary edit', () => {
		const deck = loading();
		deck.actions.search({ query: 'foo' });
		const before = deck.session();
		deck.show([slide(0, 'nothing'), ...deck.slides().slice(1)]);
		expect(deck.session()).toBe(before);
	});

	it('searches every slide of a long deck once', () => {
		const total = 400;
		const deck = loading(total);
		let reads = 0;
		const counted = (index: number): PptxSlide => {
			const one = slide(index, 'foo');
			const { elements } = one;
			return Object.defineProperty(one, 'elements', {
				enumerable: true,
				get: () => {
					reads++;
					return elements;
				},
			});
		};
		deck.actions.search({ query: 'foo' });
		for (let index = 2; index < total; index++) {
			deck.show(deck.slides().map((one, at) => (at === index ? counted(index) : one)));
		}
		expect(deck.status().total).toBe(3 + total - 2);
		// A search reads a slide's elements a few times; searching all of them again on every
		// arrival would read them about 80,000 times.
		expect(reads).toBeLessThan(total * 20);
	});

	it('says that the rest never comes when the load failed', () => {
		const deck = loading();
		deck.actions.search({ query: 'foo' });
		deck.controller.keep(() => undefined);
		deck.show(markMissingSlides(deck.slides()));
		expect(deck.session().partial).toMatchObject({ waiting: 2, missing: true });
		expect(deck.status()).toEqual({ current: 1, total: 3 });
	});
});

describe('Replace All while slides arrive', () => {
	const asked = (editing?: () => boolean) => {
		const deck = loading(3, editing);
		deck.actions.search({ query: 'foo' });
		deck.actions.setReplacement('baz');
		expect(deck.actions.replaceAll()).toBe(0);
		expect(deck.session().replaceAllWaiting).toBe(true);
		expect(deck.commit).not.toHaveBeenCalled();
		deck.navigate.mockClear();
		return deck;
	};

	it('runs once over the whole deck, as one edit, without moving the view', async () => {
		const deck = asked();
		deck.actions.replaceAll();
		deck.arrive(2, 'foo');
		await settle();
		expect(deck.commit).not.toHaveBeenCalled();
		deck.controller.finish();
		await settle();
		expect(deck.commit).toHaveBeenCalledExactlyOnceWith(expect.any(Array), 'all');
		expect(texts(deck.slides())).toEqual(['baz bar baz', 'a baz', 'baz']);
		expect(deck.session()).toMatchObject({ replaceAllWaiting: false, partial: null, matches: [] });
		expect(deck.navigate).not.toHaveBeenCalled();
	});

	it('waits for a host that shows the last slides after the load has finished', async () => {
		const deck = asked();
		deck.controller.arrive(2, slide(2, 'foo'));
		deck.controller.finish();
		await settle();
		expect(deck.commit).not.toHaveBeenCalled();
		deck.show([...deck.slides().slice(0, 2), slide(2, 'foo')]);
		await vi.waitFor(() => expect(deck.commit).toHaveBeenCalledOnce());
		expect(texts(deck.slides())).toEqual(['baz bar baz', 'a baz', 'baz']);
	});

	it.each<[string, (deck: ReturnType<typeof asked>) => void]>([
		['the button is pressed again', (deck) => deck.actions.pressReplaceAll()],
		['it is taken back', (deck) => deck.actions.cancelReplaceAll()],
		['the bar closes', (deck) => deck.actions.close()],
		['the query changes', (deck) => deck.actions.search({ query: 'fo' })],
		['a scope changes', (deck) => deck.actions.search({ options: { matchCase: true } })],
		['the replacement changes', (deck) => deck.actions.setReplacement('other')],
		['the deck becomes read-only', (deck) => deck.lock()],
		['the load fails', (deck) => deck.controller.fail()],
		['another deck is opened', (deck) => deck.controller.drop()],
	])('lapses when %s', async (_, lapse) => {
		const deck = asked();
		lapse(deck);
		await settle();
		deck.arrive(2, 'foo');
		deck.controller.finish();
		await settle();
		expect(deck.commit).not.toHaveBeenCalled();
		expect(deck.session().replaceAllWaiting).toBe(false);
	});

	it('takes its place among the other commands that wait', async () => {
		const deck = asked();
		const seen: unknown[] = [];
		deck.controller.ask('apply', 'Apply To All', () => void seen.push(texts(deck.slides())));
		deck.arrive(2, 'foo');
		deck.controller.finish();
		await vi.waitFor(() => expect(seen).toHaveLength(1));
		expect(seen).toEqual([['baz bar baz', 'a baz', 'baz']]);
		// Asked for while another command still waits, it goes behind it.
		let editing = true;
		const busy = asked(() => editing);
		busy.arrive(2, 'foo');
		busy.actions.cancelReplaceAll();
		busy.controller.ask('apply', 'Apply To All', () => {
			busy.show(busy.slides().map((one, at) => (at === 0 ? slide(0, 'foo and foo') : one)));
		});
		busy.controller.finish();
		await settle();
		expect(busy.actions.replaceAll()).toBe(0);
		editing = false;
		await vi.waitFor(() => expect(busy.commit).toHaveBeenCalledOnce());
		expect(texts(busy.slides())).toEqual(['baz and baz', 'a baz', 'baz']);
	});

	it.each<[string, (deck: ReturnType<typeof asked>) => void, boolean]>([
		['the deck has become read-only', (deck) => deck.lock(), true],
		['the load fails', (deck) => deck.controller.fail(), true],
		['the user takes it back', (deck) => deck.actions.cancelReplaceAll(), false],
	])('says that it did not run when %s', async (_, lapse, missed) => {
		const deck = asked();
		lapse(deck);
		deck.arrive(2, 'foo');
		deck.controller.finish();
		await settle();
		expect(deck.session().replaceAllMissed).toBe(missed);
		deck.actions.setReplacement('other');
		expect(deck.session().replaceAllMissed).toBe(false);
	});

	it('waits for text that is being edited', async () => {
		let editing = true;
		const deck = asked(() => editing);
		deck.arrive(2, 'foo');
		deck.controller.finish();
		await settle();
		expect(deck.commit).not.toHaveBeenCalled();
		editing = false;
		await vi.waitFor(() => expect(deck.commit).toHaveBeenCalledOnce());
	});

	it('is refused on the part of a deck whose load failed', () => {
		const deck = loading();
		deck.actions.search({ query: 'foo' });
		deck.controller.keep(() => undefined);
		deck.show(markMissingSlides(deck.slides()));
		expect(deck.actions.replaceAll()).toBe(0);
		expect(deck.commit).not.toHaveBeenCalled();
	});
});
