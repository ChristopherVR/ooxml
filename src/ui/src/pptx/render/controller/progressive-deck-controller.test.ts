import { describe, expect, it, vi } from 'vitest';
import type { PptxSlide } from 'ooxml-core/pptx';

import type { ProgressiveDeckController } from './progressive-deck-controller';
import {
	createProgressiveDeckController,
	decideProgressiveOperation,
	fillPendingSlides,
	isPendingSlide,
	markMissingSlides,
	pendingSlide,
	pendingSlidesIntact,
	runDeckCommand,
	settlePendingSlides,
	progressiveSearchScope,
	progressiveShowStep,
} from './progressive-deck-controller';

const parsed = (index: number, text = ''): PptxSlide => ({
	id: `slide${index + 1}`,
	rId: `rId${index + 2}`,
	slideNumber: index + 1,
	elements: [],
	notes: text,
});

describe('progressive deck rules', () => {
	it('fills only placeholders, wherever the user moved them', () => {
		const edited = { ...parsed(0), notes: 'edited' };
		// The user moved the third (pending) slide to the front and deleted the second.
		const slides = [pendingSlide(2), edited];
		const arrived = new Map([
			[0, parsed(0, 'stale parse')],
			[1, parsed(1)],
			[2, parsed(2)],
		]);
		const filled = fillPendingSlides(slides, arrived);
		expect(filled.map((slide) => slide.id)).toEqual(['slide3', 'slide1']);
		expect(filled[1]).toBe(edited);
		expect(fillPendingSlides(filled, arrived)).toBe(filled);
	});

	it('fills an undo snapshot taken before a slide arrived', () => {
		const controller = createProgressiveDeckController(2);
		const snapshot = [parsed(0), pendingSlide(1)];
		controller.arrive(1, parsed(1));
		expect(fillPendingSlides(snapshot, controller.arrived).every((s) => !isPendingSlide(s))).toBe(
			true,
		);
	});

	it('runs edits on parsed slides, blocks placeholders and queues deck work', () => {
		expect(decideProgressiveOperation({ kind: 'editSlide', slide: parsed(0) }, false)).toBe('run');
		expect(decideProgressiveOperation({ kind: 'editSlide', slide: pendingSlide(1) }, false)).toBe(
			'block',
		);
		expect(decideProgressiveOperation({ kind: 'arrangeSlides' }, false)).toBe('run');
		expect(
			decideProgressiveOperation(
				{ kind: 'copySlides', slides: [parsed(0), pendingSlide(1)] },
				false,
			),
		).toBe('queue');
		expect(decideProgressiveOperation({ kind: 'deck' }, false)).toBe('queue');
		expect(decideProgressiveOperation({ kind: 'editSlide', slide: pendingSlide(1) }, true)).toBe(
			'run',
		);
	});

	it('runs queued whole-deck work in order once the parse completes', async () => {
		const controller = createProgressiveDeckController(2);
		const order: string[] = [];
		const save = controller.whenComplete(() => order.push('save'));
		const replace = controller.whenComplete(() => order.push('replace'));
		expect(controller.getSnapshot()).toMatchObject({ queued: 2, complete: false });
		controller.arrive(0, parsed(0));
		controller.arrive(1, parsed(1));
		expect(order).toEqual([]);
		controller.finish();
		await Promise.all([save, replace]);
		expect(order).toEqual(['save', 'replace']);
		expect(controller.getSnapshot()).toMatchObject({ parsed: 2, complete: true, queued: 0 });
	});

	it('drops queued work when the load fails', async () => {
		const controller = createProgressiveDeckController(3);
		let ran = false;
		const save = controller.whenComplete(() => {
			ran = true;
		});
		controller.fail();
		await expect(save).rejects.toThrow();
		expect(ran).toBe(false);
		controller.arrive(0, parsed(0));
		expect(controller.getSnapshot().parsed).toBe(0);
	});

	it('searches parsed slides with their coverage and steps a show up to a placeholder', () => {
		const slides = [parsed(0), pendingSlide(1), parsed(2)];
		const scope = progressiveSearchScope(slides);
		expect(scope.slides.map(({ index }) => index)).toEqual([0, 2]);
		expect(scope).toMatchObject({ searched: 2, total: 3 });
		expect(progressiveShowStep(slides, 0)).toBe('ready');
		expect(progressiveShowStep(slides, 1)).toBe('wait');
		expect(progressiveShowStep(slides, 3)).toBe('end');
	});
});

describe('acceptSlides', () => {
	const deck = () => [parsed(0), pendingSlide(1), pendingSlide(2)];

	it('takes edits, moves and deletions', () => {
		const controller = createProgressiveDeckController(3);
		const [first, second, third] = deck() as [PptxSlide, PptxSlide, PptxSlide];
		const current = [first, second, third];
		const moved = [
			{ ...third, slideNumber: 1 },
			{ ...first, notes: 'edited' },
		];
		expect(controller.acceptSlides(current, moved)).toEqual(moved);
		expect(controller.getSnapshot().refused).toBe(0);
	});

	it('refuses a change that reaches a placeholder as a whole', () => {
		const controller = createProgressiveDeckController(3);
		const current = deck();
		const hidden = current.map((slide) => ({ ...slide, hidden: true }));
		expect(controller.acceptSlides(current, hidden)).toBe(current);
		const written = [current[0]!, { ...current[1]!, elements: [{ id: 'x' } as never] }];
		expect(controller.acceptSlides(current, written)).toBe(current);
		expect(controller.getSnapshot().refused).toBe(2);
	});

	it('refuses a copied placeholder, also under a new id and after the load', () => {
		const controller = createProgressiveDeckController(3);
		const current = deck();
		expect(pendingSlidesIntact([...current, pendingSlide(1)])).toBe(false);
		const copy = { ...structuredClone(current[1]!), id: 'slide-copy' };
		expect(controller.acceptSlides(current, [...current, copy])).toBe(current);
		controller.finish();
		expect(controller.acceptSlides(current, [parsed(0), copy])).toBe(current);
	});

	it('refuses to clear a field of a slide that has not arrived, which would vanish', () => {
		const controller = createProgressiveDeckController(3);
		const current = deck();
		const cleared = current.map((slide) => ({ ...slide, backgroundColor: undefined }));
		expect(controller.acceptSlides(current, cleared)).toBe(current);
	});

	it('takes a change of the sections, which moves onto the slide when it arrives', () => {
		const controller = createProgressiveDeckController(2);
		const outline = { rId: 'rId3', slideId: '257', sectionId: 'a', sectionName: 'A' };
		const current = [parsed(0), pendingSlide(1, outline)];
		const renamed = current.map((slide) => ({ ...slide, sectionId: 'b', sectionName: 'B' }));
		expect(controller.acceptSlides(current, renamed)).toEqual(renamed);
		const filled = fillPendingSlides(
			renamed,
			new Map([[1, { ...parsed(1), sectionId: 'a', sectionName: 'A' }]]),
		);
		expect(filled[1]).toMatchObject({ id: 'slide2', sectionId: 'b', sectionName: 'B' });
	});

	it('fills a list computed before a slide arrived', () => {
		const controller = createProgressiveDeckController(3);
		const stale = deck();
		controller.arrive(1, parsed(1, 'arrived'));
		const [, second] = controller.acceptSlides(stale, stale);
		expect(second?.notes).toBe('arrived');
	});
});

describe('a load that failed after the user had edited the deck', () => {
	it('keeps refusing whole-deck work, and frees the deck once', async () => {
		const controller = createProgressiveDeckController(2);
		const release = vi.fn();
		controller.arrive(0, parsed(0));
		const waiting = controller.whenComplete(() => 'saved');
		controller.keep(release);
		await expect(waiting).rejects.toThrow(/did not finish/u);
		expect(controller.getSnapshot()).toMatchObject({ failed: true, kept: true, complete: false });
		await expect(controller.whenComplete(() => 'saved')).rejects.toThrow(/did not finish/u);
		expect(release).not.toHaveBeenCalled();
		controller.drop();
		controller.drop();
		expect(release).toHaveBeenCalledOnce();
		expect(controller.getSnapshot()).toMatchObject({ failed: true, kept: false });
	});

	it('hides the slides that never came from a slide show, and takes edits of the others', () => {
		const controller = createProgressiveDeckController(2);
		controller.keep(() => undefined);
		const slides = markMissingSlides([parsed(0), pendingSlide(1)]);
		expect(slides[0]!.hidden).toBeUndefined();
		expect(slides[1]!.hidden).toBe(true);
		const edited = [{ ...slides[0]!, notes: 'edited' }, slides[1]!];
		expect(controller.acceptSlides(slides, edited)).toEqual(edited);
	});
});

describe('settlePendingSlides', () => {
	it('drops slides the parser skipped, keeps edits and adds the load warnings', () => {
		const edited = { ...parsed(0), notes: 'edited' };
		const warning = { code: 'X', message: 'x', severity: 'warning' } as never;
		const settled = settlePendingSlides(
			[edited, pendingSlide(1), pendingSlide(2)],
			new Map([[2, parsed(2)]]),
			[
				{ ...parsed(0), warnings: [warning] },
				{ ...parsed(2), warnings: [] },
			],
		);
		expect(settled.map((slide) => slide.id)).toEqual(['slide1', 'slide3']);
		expect(settled[0]).toMatchObject({ notes: 'edited', warnings: [warning] });
	});
});

describe('commands that change the whole deck', () => {
	const settle = () => new Promise<void>((resolve) => setTimeout(resolve, 0));
	const idle = (deck: ProgressiveDeckController) =>
		vi.waitFor(() => expect(deck.isWaiting()).toBe(false));

	it('run once, as asked last, in order, when the deck is whole', async () => {
		const controller = createProgressiveDeckController(2);
		const ran: string[] = [];
		expect(controller.ask('theme', 'Office', () => void ran.push('office'))).toBe(true);
		runDeckCommand(controller, 'apply', 'Apply To All', () => void ran.push('apply'));
		controller.ask('theme', 'Facet', () => void ran.push('facet'));
		await settle();
		expect(controller.getSnapshot()).toMatchObject({
			asked: ['Apply To All', 'Facet'],
			queued: 2,
		});
		controller.finish();
		await idle(controller);
		expect(ran).toEqual(['apply', 'facet']);
		expect(controller.getSnapshot()).toMatchObject({ asked: [], queued: 0, complete: true });
		// Nothing to wait for: the caller runs it.
		expect(controller.ask('theme', 'Ion', () => void ran.push('ion'))).toBe(false);
		runDeckCommand(controller, 'theme', 'Ion', () => void ran.push('now'));
		runDeckCommand(null, 'theme', 'Ion', () => void ran.push('no deck'));
		expect(ran.slice(2)).toEqual(['now', 'no deck']);
	});

	it('lapse when they are taken back, when the load fails and when the deck goes', async () => {
		const ran = vi.fn();
		const taken = createProgressiveDeckController(2);
		taken.ask('theme', 'Office', ran);
		taken.cancelAsked();
		await settle();
		expect(taken.getSnapshot()).toMatchObject({ asked: [], queued: 0 });
		taken.finish();

		const failed = createProgressiveDeckController(2);
		failed.ask('theme', 'Office', ran);
		failed.fail();
		await settle();
		expect(failed.getSnapshot().asked).toEqual([]);
		// Refused, and not left to the caller, who would run it on a part of the deck.
		expect(failed.ask('theme', 'Office', ran)).toBe(true);
		expect(failed.getSnapshot()).toMatchObject({ asked: [], refused: 1 });

		const dropped = createProgressiveDeckController(2);
		dropped.ask('theme', 'Office', ran);
		dropped.drop();
		await settle();
		dropped.finish();
		await settle();
		expect(ran).not.toHaveBeenCalled();
	});

	it('do not change the deck under text that is being edited, also once it is whole', async () => {
		let editing = true;
		const controller = createProgressiveDeckController(1, undefined, () => editing);
		const ran = vi.fn();
		const saved = controller.whenComplete(() => 'saved');
		controller.ask('theme', 'Office', ran);
		controller.finish();
		await expect(saved).resolves.toBe('saved');
		expect(ran).not.toHaveBeenCalled();
		expect(controller.getSnapshot()).toMatchObject({ complete: true, asked: ['Office'] });
		// Asked for while typing in a whole deck, it waits as well.
		expect(controller.ask('apply', 'Apply To All', ran)).toBe(true);
		editing = false;
		await idle(controller);
		expect(ran).toHaveBeenCalledTimes(2);
		expect(controller.getSnapshot()).toMatchObject({ asked: [], queued: 0 });
	});

	it('goes on with the others when one fails', async () => {
		const error = vi.spyOn(console, 'error').mockImplementation(() => undefined);
		const controller = createProgressiveDeckController(1);
		const ran = vi.fn();
		controller.ask('theme', 'Office', () => {
			throw new Error('no theme');
		});
		controller.ask('apply', 'Apply To All', ran);
		controller.finish();
		await idle(controller);
		expect(ran).toHaveBeenCalledOnce();
		expect(error).toHaveBeenCalledOnce();
		error.mockRestore();
		// The user is told which one did not run, until they have read it.
		expect(controller.getSnapshot().missed).toEqual(['Office']);
		controller.clearMissed();
		expect(controller.getSnapshot().missed).toEqual([]);
	});

	/** A host that shows, and saves, an edit some time after it was made, as React does. */
	function laterHost() {
		let logical: readonly string[] = [];
		let shown = logical;
		const edit = (name: string) => () => {
			logical = [...shown, name];
			setTimeout(() => (shown = logical), 30);
		};
		const deck = createProgressiveDeckController(2, undefined, undefined, () => shown === logical);
		const saves: string[] = [];
		const save = () => deck.whenSettled()?.then(() => saves.push(shown.join(' ')));
		return { deck, edit, save, saves, shown: () => shown.join(' ') };
	}

	it('run one after the other, each on the edit before it, and a save takes its place', async () => {
		const { deck, edit, save, saves, shown } = laterHost();
		deck.ask('theme', 'Facet', edit('theme'));
		void save();
		deck.ask('apply', 'Apply To All', edit('fade'));
		void deck.whenComplete(edit('replace'), { edit: true });
		void save();
		deck.finish();
		// The newer press takes the place of the last one asked for.
		deck.ask('apply', 'Apply To All', edit('push'));
		void save();
		await idle(deck);
		expect(shown()).toBe('theme replace push');
		expect(saves).toEqual(['theme', 'theme replace', 'theme replace push']);
		expect(deck.whenSettled()).toBeUndefined();
	});

	it('let the newest press win when typing held the older one back', async () => {
		let editing = true;
		const deck = createProgressiveDeckController(1, undefined, () => editing);
		const ran: string[] = [];
		deck.ask('apply', 'Apply To All', () => void ran.push('fade'));
		deck.finish();
		await settle();
		const changed = vi.fn();
		const unsubscribe = deck.subscribe(changed);
		await new Promise((resolve) => setTimeout(resolve, 250));
		// Looking whether the typing has ended is no news.
		expect(changed).not.toHaveBeenCalled();
		unsubscribe();
		editing = false;
		expect(deck.ask('apply', 'Apply To All', () => void ran.push('push'))).toBe(true);
		await idle(deck);
		expect(ran).toEqual(['push']);
	});

	it('hold a save back for a limited time only', async () => {
		vi.useFakeTimers();
		try {
			const deck = createProgressiveDeckController(1, undefined, () => true);
			const ran = vi.fn();
			const saved = vi.fn();
			deck.ask('apply', 'Apply To All', ran);
			void deck.whenSettled()?.then(saved);
			deck.finish();
			await vi.advanceTimersByTimeAsync(9_000);
			expect(saved).not.toHaveBeenCalled();
			await vi.advanceTimersByTimeAsync(1_500);
			expect(saved).toHaveBeenCalledOnce();
			// The command still waits for the typing to end.
			expect(ran).not.toHaveBeenCalled();
			expect(deck.getSnapshot().asked).toEqual(['Apply To All']);
			deck.drop();

			const stuck = createProgressiveDeckController(1);
			stuck.ask('theme', 'Facet', () => new Promise(() => undefined));
			void stuck.whenSettled()?.then(saved);
			stuck.finish();
			await vi.advanceTimersByTimeAsync(10_500);
			expect(saved).toHaveBeenCalledTimes(2);
		} finally {
			vi.useRealTimers();
		}
	});
});
